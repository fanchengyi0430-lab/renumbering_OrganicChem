r"""M1 desktop trial. Run from the repository root with .venv\Scripts\python.exe tests\m1_trial.py."""
from __future__ import annotations

from collections import Counter, defaultdict
from contextlib import ExitStack, contextmanager, nullcontext
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import re
import shutil
import time
import struct
import sys
from types import SimpleNamespace
from unittest.mock import patch
from zipfile import ZipFile

import olefile
import win32com.client
import win32process
import yaml
from docx.oxml.ns import qn
from lxml import etree
from pdfminer.high_level import extract_text
from PIL import Image, ImageChops
from rdkit import Chem
from cdxml_toolkit.chemdraw import cdx_converter
from cdxml_toolkit.mcp_runtime import native_io, office_objects
from cdxml_toolkit.mcp_runtime.extended_tools import inspect_chemdraw_objects_in_office, replace_chemdraw_objects_in_office
from cdxml_toolkit.mcp_runtime.resource_lock import native_resource_lock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "fixtures" / "pack_a"))
import build as pack

OUTPUT = ROOT / "records" / "m1"
ROUTES = ("package", "automation")
GROUPS = ("Text", "Standalone", "Stored", "Stereo", "Editable", "Open", "Display", "Integrity")
EPRINT = "\x03EPRINT"


def match(actual, expected, what):
    if actual != expected:
        raise ValueError(f"{what}: expected {expected!r}, got {actual!r}")


class Report:
    def __init__(self, route):
        self.data = dict(route=route, checks={g: [] for g in GROUPS}, storage={}, visibility={})

    @contextmanager
    def check(self, group, item):
        row = dict(item=item, ok=False, evidence={})
        self.data["checks"][group].append(row)
        try:
            yield row["evidence"]
            row["ok"] = True
        except Exception as exc:
            row["error"] = f"{type(exc).__name__}: {exc}"
        print(f"{self.data['route']} {group} {json.dumps(row, ensure_ascii=True)}", flush=True)

    def finish(self, folder):
        for group, rows in self.data["checks"].items():
            if not rows:
                with self.check(group, "prerequisite"):
                    raise RuntimeError("Check could not run; see earlier failures")
        status = {g: all(row["ok"] for row in rows) for g, rows in self.data["checks"].items()}
        self.data.update(status=status, passed=all(status.values()))
        pack.dump(folder / "result.json", self.data)
        return status


def check_originals(manifest, fingerprint, spec_bytes, evidence):
    folder = pack.BUILD
    actual = {p.relative_to(folder).as_posix(): pack.sha256(p) for p in folder.rglob("*") if p.is_file()}
    evidence.update(sha256=actual, spec_sha256=pack.sha256(pack.SPEC), build_spec_sha256=manifest["spec_sha256"])
    match(actual, {**manifest["sha256"], "manifest.json": fingerprint}, "source inventory/SHA-256")
    match(evidence["spec_sha256"], sha256(spec_bytes).hexdigest(), "trial specification SHA-256")


def reset_route(name):
    dest = OUTPUT / name
    pack.require(name in ROUTES and dest.resolve() == ROOT / "records" / "m1" / name,
                 f"Unsafe route directory {dest}")
    if dest.exists():
        shutil.rmtree(dest)
    (dest / "proof").mkdir(parents=True)
    return dest


def revised(value, mapping):
    """Build a separate oracle from tagged spec text; never search already revised text."""
    if isinstance(value, dict):
        return {k: revised(v, mapping) for k, v in value.items()}
    if isinstance(value, list):
        return [revised(v, mapping) for v in value]
    if isinstance(value, str):
        def replace(m):
            if m[1] in ("c", "cp") and not m[3] and m[2] in mapping:
                return "{" + m[1] + ":" + mapping[m[2]] + "}"
            return m[0]
        return pack.TAG.sub(replace, value)
    return value


def targets(key, filename, mapping):
    return [e for e in key["entries"] if e["container"] == filename and e["kind"] in ("c", "cp")
            and not e["members"] and e["text"] in mapping]


def edit_text(source, target, doc, entries, mapping):
    grouped = defaultdict(list)
    for e in entries:
        grouped[e["passage"]].append(e)
    with ZipFile(source) as zin, ZipFile(target, "w") as zout:
        root = etree.fromstring(zin.read("word/document.xml"))
        blocks = root.find(qn("w:body")).xpath("w:p|w:tbl", namespaces={"w": root.nsmap["w"]})
        refs = [n.get(qn("w:id")) for n in root.iter(qn("w:footnoteReference"))]
        numbers = [s.text for p in pack.document_passages(doc) for s in pack.spans(p.source) if s.kind == "fn"]
        notes = dict(zip(refs, numbers, strict=True))
        for group in grouped.values():
            loc = group[0]["location"]
            pack.require(loc["story"] in ("body", "table"), f"Unexpected in-scope story {loc}")
            p = blocks[loc["block"] - 1]
            if loc["story"] == "table":
                row = p.findall(qn("w:tr"))[loc["row"] - 1]
                p, = row.findall(qn("w:tc"))[loc["column"] - 1].findall(qn("w:p"))
            offsets, chunks, offset = {}, [], 0
            for run in p.iter(qn("w:r")):
                for span in pack.read_runs(run, note_numbers=notes):
                    offsets[offset, offset + len(span.text)] = (run, span)
                    chunks.append(span.text)
                    offset += len(span.text)
            for e in group:
                match("".join(chunks), e["context"], e["id"])
                run, span = offsets[e["start"], e["end"]]
                match((span.text, span.format), (e["text"], pack.Span(e["kind"], "").format), e["id"])
                first, *rest = run.findall(qn("w:t"))
                first.text = mapping[e["text"]]
                for node in rest:
                    node.text = ""
        zout.comment = zin.comment
        for member in zin.infolist():
            data = (etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    if member.filename == "word/document.xml" else zin.read(member))
            zout.writestr(member, data)
    with ZipFile(source) as old, ZipFile(target) as new:
        match(new.namelist(), old.namelist(), "DOCX members")
        match([n for n in old.namelist() if old.read(n) != new.read(n)], ["word/document.xml"], "changed parts")


def caption_changes(entries, mapping):
    changes = {e["context"]: (e["start"], e["end"], mapping[e["text"]]) for e in entries}
    match(len(changes), len(entries), "one target per unique Pack A caption")
    return changes


def edit_cdxml(source, target, changes):
    tree = etree.parse(str(source))
    seen = []
    for caption in tree.xpath("//t[not(ancestor::n)]"):
        runs = caption.findall("s")
        text = "".join(r.text or "" for r in runs)
        if text in changes:
            start, end, new = changes[text]
            offset = 0
            for run in runs:
                old = run.text or ""
                if offset <= start and end <= offset + len(old):
                    run.text = old[:start-offset] + new + old[end-offset:]
                    seen.append(text)
                    break
                offset += len(old)
    match(sorted(seen), sorted(changes), source.name + " caption matches")
    tree.write(str(target), encoding="UTF-8", xml_declaration=True)


@contextmanager
def toolkit_server():
    # Both backend converters borrow the PID-checked server. Only its owner may quit it.
    with pack.chemdraw_session() as session, ExitStack() as cleanup:
        app = session.application
        def open_drawing(path):
            doc = app.Documents.Open(path)
            guard = cleanup.enter_context(ExitStack())
            guard.callback(doc.Close, False)  # Also close our document if the converter's SaveAs fails.
            def close(*args):
                doc.Close(*args)
                guard.pop_all()
            return SimpleNamespace(SaveAs=doc.SaveAs, Close=close)
        lease = SimpleNamespace(Documents=SimpleNamespace(Open=open_drawing), Visible=bool(app.Visible), Quit=lambda: None)
        dispatch = win32com.client.DispatchEx
        def acquire(name, *args, **kwargs):
            return lease if name == "ChemDraw.Application" else dispatch(name, *args, **kwargs)
        with patch.object(cdx_converter, "_get_chemdraw", lambda: (lease, False)), \
             patch.object(win32com.client, "DispatchEx", acquire):
            yield


def package_edit(source, target, ids, changes, work):
    dest = work / (source.stem + "-inspection")
    with toolkit_server():
        found = inspect_chemdraw_objects_in_office(str(source), str(dest), render_previews=False)
        inventory = json.loads(Path(found["outputs"]["manifest"]).read_bytes())
        rows = []
        for i, (eid, obj) in enumerate(zip(ids, inventory["objects"], strict=True), 1):
            match((obj["ordinal"], obj["host_part"]), (i, "word/document.xml"), eid)
            if changes[eid]:
                cdxml = dest / (eid + ".cdxml")
                edit_cdxml(dest / obj["cdxml"], cdxml, changes[eid])
                rows.append(dict(object_id=obj["object_id"], replacement_cdxml=cdxml.name))
        job = dest / "replacement.json"
        pack.dump(job, dict(schema_version=1, source_sha256=inventory["source_sha256"], replacements=rows))
        result = replace_chemdraw_objects_in_office(str(source), str(job), str(target), render_pdf_preview=False)
    return dict(objects=[eid for eid in ids if changes[eid]], warnings=result["warnings"])


def caption_text(drawing):
    return sorted("".join(s.text for s in pack.spans(p.source)) for p in pack.drawing_passages(drawing))


SERVERS = []  # ChemDraw servers this trial hid. A hidden server outlives Word; quit_servers() ends it.


def cap_text(cap):
    # Lead's probe, 2026-12-02: Text returns UTF-8 bytes decoded as cp1252 ("80 Â°C"). Writing a
    # proper Unicode string stores correctly, so decode on read and write the decoded text.
    raw = str(cap.Text)
    try:
        return raw.encode("cp1252").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return raw


def quit_servers():
    # Call only after the Word instance that started them has quit.
    while SERVERS:
        app = SERVERS.pop()
        try:
            app.Quit()
        except Exception as exc:
            print(f"Could not quit a hidden ChemDraw server: {exc}", flush=True)
    time.sleep(1)


def emf_text(data):
    """Strings drawn by an EMF, in drawing order (EMR_EXTTEXTOUTW and EMR_SMALLTEXTOUT records)."""
    out, pos = [], 0
    if data[40:44] != b" EMF":
        start = data.find(b" EMF") - 40
        pack.require(start >= 0, "No EMF header found")
        data = data[start:]
    while pos + 8 <= len(data):
        rtype, size = struct.unpack_from("<II", data, pos)
        if size < 8:
            break
        if rtype == 84:
            n, off = struct.unpack_from("<II", data, pos + 44)
            out.append(data[pos + off: pos + off + 2 * n].decode("utf-16-le", "replace"))
        elif rtype == 108:
            n, opts = struct.unpack_from("<II", data, pos + 16)
            begin = pos + 36 + (0 if opts & 0x100 else 16)
            out.append(data[begin:begin + n].decode("latin-1") if opts & 0x200
                       else data[begin:begin + 2 * n].decode("utf-16-le", "replace"))
        pos += size
    return out


def caption_styles(cap):
    styles = cap.Styles
    return [(int(styles.Item(i).StartChar), int(styles.Item(i).Face)) for i in range(1, styles.Count + 1)]


def activate(doc, ordinal, changes, expected, baseline, evidence, visibility):
    shape = doc.InlineShapes.Item(ordinal)
    evidence.update(type=int(shape.Type), visibility=visibility)
    evidence["prog_id"] = pack.shape_identity(shape)
    ole = shape.OLEFormat
    ole.Activate()
    live = ole.Object
    app = live.Application
    own, pid = False, None
    visibility["hide_attempted"] = False
    try:
        visibility["before"] = bool(app.Visible)
        hwnd = int(app.MainWindow or 0)
        pid = win32process.GetWindowThreadProcessId(hwnd)[1] if hwnd else None
        own = pid is not None and pid not in baseline["ChemDraw"]
        visibility["pid"] = pid
        if own:
            visibility["hide_attempted"] = True
            app.Visible = False
            if not any(a is app for a in SERVERS):
                SERVERS.append(app)
            visibility["after"] = bool(app.Visible)
        else:
            visibility["reason"] = "Could not attribute this window to a trial-launched server"
    except Exception as exc:
        visibility["error"] = str(exc)  # Keep testing whether the caption edit saves.
    with pack.watch_dialogs(pid) if own else nullcontext():
        caps = live.Captions
        original = [(i, cap_text(caps.Item(i))) for i in range(1, caps.Count + 1)]
        if changes is not None:
            edits = evidence["edits"] = []
            for i, text in original:
                if text in changes:
                    cap = caps.Item(i)
                    start, end, new = changes[text]
                    styles = caption_styles(cap)
                    delta = len(new) - (end - start)
                    wanted = [(pos + (delta if pos >= end else 0), face) for pos, face in styles]
                    cap.Text = text[:start] + new + text[end:]
                    indices = range(len(styles))
                    for j in (reversed(indices) if delta > 0 else indices):
                        if styles[j][0] != wanted[j][0]:
                            cap.Styles.Item(j + 1).StartChar = wanted[j][0]
                    edits.append(dict(before=text, after=cap_text(cap), styles_before=styles, styles_after=caption_styles(cap)))
                    match(edits[-1]["styles_after"], wanted, "live style boundaries")
            match(sorted(e["before"] for e in edits), sorted(changes), "live target captions")
        evidence["captions"] = sorted(cap_text(caps.Item(i)) for i in range(1, caps.Count + 1))
        match(evidence["captions"], expected, "live captions")


def graph_inventory(path):
    return sorted((Chem.MolToSmiles(m, isomericSmiles=True), m.GetNumAtoms(), m.GetNumBonds())
                  for mol in Chem.MolsFromCDXMLFile(str(path)) for m in Chem.GetMolFrags(mol, asMols=True))


def same_picture(old, new):
    with Image.open(old) as a, Image.open(new) as b:
        match(a.size, b.size, "picture dimensions")
        match(ImageChops.difference(a.convert("RGB"), b.convert("RGB")).getbbox(), None, "picture pixels")


def drawing_check(old, new, expected, compounds, evidence, visibility=None):
    runs = evidence["caption_runs"] = [[(s.text or "", int(s.get("face", 0))) for s in t.findall("s")]
                                       for t in etree.parse(str(new)).xpath("//t[not(ancestor::n)]")]
    if visibility is not None:
        visibility["caption_text_persisted"] = sorted("".join(t for t, _ in r) for r in runs) == caption_text(expected)
    evidence["graphs_smiles_atoms_bonds"] = graph_inventory(new)
    match(evidence["graphs_smiles_atoms_bonds"], graph_inventory(old), "structure, atom and bond inventory")
    evidence.update(pack.verify_drawing(new, expected, compounds))
    pack.verify_layout(new, expected, compounds)  # Binds each caption to its specific structure.


def chemical_marks(path):
    root = etree.parse(str(path))
    nodes = {n.get("id"): n for n in root.xpath("//fragment/n")}
    neighbours = defaultdict(list)
    wedges = []
    for b in root.xpath("//fragment/b"):
        a, z = b.get("B"), b.get("E")
        neighbours[a].append(nodes[z].get("Element", "6"))
        neighbours[z].append(nodes[a].get("Element", "6"))
        if b.get("Display") in ("WedgeBegin", "WedgeEnd", "WedgedHashBegin", "WedgedHashEnd"):
            wedges.append(b.get("Display"))
    charged = sorted((n.get("Element"), int(n.get("Charge")), len(neighbours[i]))
                     for i, n in nodes.items() if int(n.get("Charge", "0")))
    deuterium = sorted(neighbours[i] for i, n in nodes.items() if n.get("Element") == "1" and n.get("Isotope") == "2")
    pack.require(wedges, f"{path.name}: no stereo wedge")
    match(charged, [("35", -1, 0), ("7", 1, 4)], "bromide and quaternary ammonium atoms")
    match(deuterium, [["6"]], "covalent deuterium–carbon bond")
    return dict(wedges=sorted(wedges), formal_ions=charged, deuterium_neighbours=deuterium)


def digest(data):
    return {"bytes": len(data), "sha256": sha256(data).hexdigest()}


def inventory(path, ids, folder, evidence):
    _, records = office_objects.scan_office_objects(path)
    folder.mkdir(exist_ok=True)
    emfs, storages, objects = {}, {}, {}
    evidence.update(emfs=emfs, storages=storages, objects=objects)
    with ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("word/media/") and name.lower().endswith(".emf"):
                emfs[name] = digest(z.read(name))
            if name.startswith("word/embeddings/") and not name.endswith("/"):
                with olefile.OleFileIO(BytesIO(z.read(name))) as ole:
                    storages[name] = {"/".join(s): digest(ole.openstream(s).read()) for s in ole.listdir()}
        for i, (eid, obj) in enumerate(zip(ids, records, strict=True), 1):
            match((obj["ordinal"], obj["host_part"]), (i, "word/document.xml"), eid)
            part, media = obj["embedding_part"], obj["preview_part"]
            streams = storages[part]
            objects[eid] = dict(ole=part, emf=media, contents=streams["CONTENTS"],
                                media=emfs[media], eprint=streams.get(EPRINT))
            with olefile.OleFileIO(BytesIO(z.read(part))) as ole:
                (folder / (eid + ".cdx")).write_bytes(ole.openstream("CONTENTS").read())
                if EPRINT in streams:
                    (folder / (eid + "-eprint.bin")).write_bytes(ole.openstream(EPRINT).read())
            (folder / (eid + ".emf")).write_bytes(z.read(media))
    match(sorted(storages), sorted(o["ole"] for o in objects.values()), "all OLE storages accounted for")


MARKERS = {"scheme2": ("7a, 91%", "12a, 91%"), "scheme3": ("(S)-6", "(S)-4")}


def pdf_captions(path, drawings, evidence):
    text = re.sub(r"\s+", "", extract_text(str(path)))
    counts = evidence["markers"] = {s: text.count(re.sub(r"\s+", "", s)) for pair in MARKERS.values() for s in pair}
    match({d: (counts[n] > 0, counts[o]) for d, (n, o) in MARKERS.items()},
          {d: (d in drawings, 0) for d in MARKERS}, path.name + " caption markers")


def picture_file(path, work):
    data = path.read_bytes()
    offset = data.find(b" EMF") - 40  # ENHMETAHEADER.dSignature, then nBytes at +48.
    if offset >= 0 and data[offset:offset+4] == b"\x01\0\0\0":
        size = int.from_bytes(data[offset+48:offset+52], "little")
        pack.require(88 <= size <= len(data) - offset, f"Invalid EMF length {size} in {path.name}")
        image = work / (path.stem + "-picture.emf")
        image.write_bytes(data[offset:offset+size])
        native_io.validate_native_output(image, "emf")
    elif data.startswith((bytes.fromhex("d7cdc69a"), bytes.fromhex("01000900"), bytes.fromhex("02000900"))):
        image = work / (path.stem + "-picture.wmf")
        image.write_bytes(data)
    else:
        raise ValueError(f"Unrecognized picture in {path.name}: {len(data)} bytes, prefix {data[:24].hex()}")
    return image


def picture_proof(path, drawing, cdx, work, evidence):
    # Word can select a different cached picture when exporting the full document.
    image = picture_file(path, work)
    pdf = image.with_suffix(".pdf")
    with pack.word_session() as word:
        doc = word.Documents.Add(Visible=False)
        try:
            doc.Range(0, 0).InlineShapes.AddPicture(FileName=str(image), LinkToFile=False, SaveWithDocument=True)
            doc.ExportAsFixedFormat(OutputFileName=str(pdf), ExportFormat=17, OpenAfterExport=False)
        finally:
            doc.Close(0)
    try:
        pdf_captions(pdf, [drawing], evidence)
    except ValueError:
        if "markers" not in evidence or any(evidence["markers"].values()):
            raise
        reference = work / (cdx.stem + "-native.emf")
        if not reference.exists():
            with pack.chemdraw_session() as session:
                session.render(cdx, reference)
        same_picture(image, reference)
        evidence["picture_pixels_equal_to_native_cdx"] = True


def verify_text(source, output, spec, desired, key, new_key, mapping, facts):
    counts = []
    for path, doc, k in ((source, spec, key), (output, desired, new_key)):
        pack.check_saved_text(path, doc, k)
        counts.append(Counter(e["text"] for e in k["entries"] if e["container"] == output.name
                              and e["kind"] in ("c", "cp") and not e["members"]))
    before, after = counts
    predicted = Counter()
    for label, count in before.items():
        predicted[mapping.get(label, label)] += count
    facts.update(before=dict(before), after=dict(after), entries=sum(e["container"] == output.name for e in key["entries"]))
    match(after, predicted, "verified single-label counts")


def automation_edit(source, target, ids, changes, captions, baseline, report):
    with pack.word_session() as word, pack.word_document(word, source, False) as doc:
        match(doc.InlineShapes.Count, len(ids), source.name + " inline object count")
        for i, eid in enumerate(ids, 1):
            if changes[eid]:
                with report.check("Stored", eid + " live edit") as edit:
                    vis = report.data["visibility"][eid] = {}
                    activate(doc, i, changes[eid], captions[eid], baseline, edit, vis)
        doc.SaveAs2(FileName=str(target), FileFormat=12, AddToRecentFiles=False)
    pack.neutral_last_author(target)  # Word wrote the name of whoever ran the trial
    quit_servers()


def export_document(path, pdf, report, facts):
    with pack.word_session() as word, pack.word_document(word, path, True) as doc:
        facts.update(word_version=str(word.Version), word_build=str(word.Build), open_and_repair=False)
        with report.check("Display", pdf.name + " export"):
            doc.ExportAsFixedFormat(OutputFileName=str(pdf), ExportFormat=17, OpenAfterExport=False)


def verify_activation(scratch, ids, i, captions, baseline, facts):
    with pack.word_session() as word, pack.word_document(word, scratch, False) as doc:
        match(doc.InlineShapes.Count, len(ids), "inline objects")
        activate(doc, i, None, captions, baseline, facts, {})
    quit_servers()


def run_trial(route, out, work, report, baseline, spec, key):
    mapping = spec["m1_trial"]["mapping"]
    match(key["entries"], pack.answer_key(spec)["entries"], "published answer key vs specification")
    desired = revised(spec, mapping)
    new_key = pack.answer_key(desired)
    compounds = {c["id"]: c for c in spec["compounds"]}
    docs, drawings, objects = spec["documents"], spec["drawings"], spec["embedded"]
    changes = {name: caption_changes(targets(key, d["file"], mapping), mapping) for name, d in drawings.items()}
    by_object = {eid: changes[obj["drawing"]] for eid, obj in objects.items()}
    captions = {eid: caption_text(desired["drawings"][obj["drawing"]]) for eid, obj in objects.items()}
    report.data.update(mapping=mapping, ranges_not_handled_in_M1=[
        {"id": e["id"], "text": e["text"]} for e in key["entries"] if e["members"]])
    for d in (*drawings.values(), *docs.values()):
        with report.check("Integrity", "copy " + d["file"]):
            shutil.copyfile(pack.BUILD / d["file"], out / d["file"])
    for name, d in drawings.items():
        source, output = pack.BUILD / d["file"], out / d["file"]
        if changes[name]:
            with report.check("Standalone", d["file"] + " XML edit"):
                edit_cdxml(source, output, changes[name])
        with report.check("Standalone", d["file"] + " readback") as facts:
            if not changes[name]:
                facts["byte_identical"] = pack.sha256(output) == pack.sha256(source)
                pack.require(facts["byte_identical"], "Untouched file SHA-256 differs")
            drawing_check(source, output, desired["drawings"][name], compounds, facts)
    for doc_name, d in docs.items():
        filename, ids = d["file"], pack.body_embeds(d)
        source, output, edited = pack.BUILD / filename, out / filename, work / filename
        with report.check("Text", filename + " XML edit") as facts:
            selected = targets(key, filename, mapping)
            pending = edited.with_suffix(".pending")
            edit_text(source, pending, d, selected, mapping)
            pending.rename(edited)
            facts["edited"] = [e["id"] for e in selected]
            shutil.copyfile(edited, output)
        with report.check("Stored", filename + " embedded edits") as facts:
            saved = work / ("saved-" + filename)
            if route == "package":
                facts.update(package_edit(edited, saved, ids, by_object, work))
            else:
                automation_edit(edited, saved, ids, by_object, captions, baseline, report)
            saved.replace(output)
        with report.check("Text", filename + " readback") as facts:
            verify_text(source, output, d, desired["documents"][doc_name], key, new_key, mapping, facts)
        for phase, path in (("before", source), ("after", output)):
            with report.check("Display", filename + " storage " + phase) as facts:
                report.data["storage"].setdefault(phase, {})[filename] = facts
                inventory(path, ids, work / phase, facts)
    for eid, obj in objects.items():
        name = obj["drawing"]
        filename = docs[obj["document"]]["file"]
        old, new = [work / phase / (eid + ".cdxml") for phase in ("before", "after")]
        for path in (old, new):
            with report.check("Stored", f"{eid} convert {path.parent.name}") as facts:
                cdx = path.with_suffix(".cdx")
                with pack.chemdraw_session() as session:
                    session.render(cdx, path)
                creator = etree.parse(str(path)).getroot().get("CreationProgram")
                facts.update(contents_sha256=pack.sha256(cdx), cdxml_bytes=path.stat().st_size, chemdraw=creator)
        vis = report.data["visibility"].get(eid)
        with report.check("Stored", eid + " saved CDX") as facts:
            if vis is not None:
                facts["visibility"] = vis
                vis["caption_text_persisted"] = None
            facts["contents_byte_identical"] = old.with_suffix(".cdx").read_bytes() == new.with_suffix(".cdx").read_bytes()
            drawing_check(old, new, desired["drawings"][name], compounds, facts, vis)
            pack.verify_drawing(old, drawings[name], compounds)
            if not by_object[eid] and not facts["contents_byte_identical"]:
                with pack.chemdraw_session() as session:
                    for path in (old, new):
                        session.render(path, path.with_suffix(".png"))
                same_picture(old.with_suffix(".png"), new.with_suffix(".png"))
                facts["untouched_native_pixels_identical"] = True
        with report.check("Display", eid + " cached pictures") as facts:
            a, b = [report.data["storage"][p][filename]["objects"][eid] for p in ("before", "after")]
            facts.update(contents_identical=a["contents"] == b["contents"], media_rewritten=a["media"] != b["media"],
                         eprint_before=a["eprint"], eprint_after=b["eprint"])
            facts["eprint_presence"] = f"{'present' if a['eprint'] else 'absent'} -> {'present' if b['eprint'] else 'absent'}"
            if by_object[eid]:
                emfs = report.data["storage"]["after"][filename]["emfs"]
                match([p for p, digest_info in emfs.items() if digest_info == a["media"]], [], "stale original EMF parts")
                if b["eprint"]:
                    pack.require(a["eprint"] != b["eprint"], "Stale EPRINT: bytes identical to original")
            else:
                media = work / "after" / (eid + ".emf")
                if facts["media_rewritten"]:
                    same_picture(work / "before" / media.name, media)
                if b["eprint"] and b["eprint"] not in (a["eprint"], b["media"]):
                    same_picture(picture_file(media.with_name(eid + "-eprint.bin"), work), media)
        for what, suffix in (("EMF part", ".emf"), ("EPRINT stream", "-eprint.bin")):
            before_file, after_file = [work / phase / (eid + suffix) for phase in ("before", "after")]
            if not after_file.exists():
                continue
            with report.check("Display", f"{eid} {what} text") as facts:
                # The reference is the original preview part: it exists for every object.
                reference = emf_text((work / "before" / (eid + ".emf")).read_bytes())
                wanted = [mapping.get(t, t) for t in reference] if by_object[eid] else reference
                facts["drawn_text"] = emf_text(after_file.read_bytes())
                match(facts["drawn_text"], wanted, f"text drawn by the {what}")
    for label, old, new in (("scheme3", pack.BUILD / "scheme3.cdxml", out / "scheme3.cdxml"),
                            ("S-E2", work / "before/S-E2.cdxml", work / "after/S-E2.cdxml")):
        with report.check("Stereo", label) as facts:
            facts.update(before=chemical_marks(old), after=chemical_marks(new))
            match(facts["after"], facts["before"], "wedge, ions and isotope")
    with report.check("Integrity", "processes before PDF proofs") as facts:
        facts["settled"] = pack.check_processes(baseline)
    for d in docs.values():
        path, ids = out / d["file"], pack.body_embeds(d)
        pdf = out / "proof" / (path.stem + ".pdf")
        with report.check("Open", path.name) as facts:
            export_document(path, pdf, report, facts)
    for d in docs.values():
        path, ids = out / d["file"], pack.body_embeds(d)
        for i, eid in enumerate(ids, 1):
            with report.check("Editable", eid) as facts:
                facts["processes_at_reopen"] = pack.check_processes(baseline)
                scratch = work / (eid + "-activation.docx")
                shutil.copyfile(path, scratch)
                verify_activation(scratch, ids, i, captions[eid], baseline, facts)


def main():
    statuses = {}
    pack.SCRATCH.mkdir(parents=True, exist_ok=True)
    os.environ["CHEMDRAW_NATIVE_TEMP"] = str(pack.SCRATCH)
    with native_resource_lock("chemdraw_com", 60), office_objects.com_apartment():
        baseline = pack.processes()
        fingerprint = manifest = spec_bytes = None
        for route in ROUTES:
            out, report = reset_route(route), Report(route)
            report.data["processes_before"] = baseline
            with report.check("Integrity", "originals before") as facts:
                if spec_bytes is None:
                    raw = (pack.BUILD / "manifest.json").read_bytes()
                    fingerprint, manifest = sha256(raw).hexdigest(), json.loads(raw)
                    spec_bytes = pack.SPEC.read_bytes()
                check_originals(manifest, fingerprint, spec_bytes, facts)
                report.data["fixture_versions"] = manifest["versions"]
            if report.data["checks"]["Integrity"][0]["ok"]:
                with report.check("Integrity", "trial setup and completion"):
                    with native_io.ascii_workspace(prefix="m1-") as work:
                        run_trial(route, out, work, report, baseline, yaml.safe_load(spec_bytes),
                                  json.loads((pack.BUILD / "answer_key.json").read_bytes()))
            with report.check("Integrity", "originals after") as facts:
                check_originals(manifest, fingerprint, spec_bytes, facts)
            with report.check("Integrity", "processes after") as facts:
                facts.update(before=baseline, observed=pack.processes())
                facts["settled"] = pack.check_processes(baseline)
            statuses[route] = report.finish(out)
    print("route      " + " ".join(f"{g:>10}" for g in GROUPS))
    for route, status in statuses.items():
        print(f"{route:10} " + " ".join(f"{('PASS' if status[g] else 'FAIL'):>10}" for g in GROUPS))
    for route, status in statuses.items():
        failed = [g for g in GROUPS if not status[g]]
        print(f"{route}: " + ("FAIL (" + ", ".join(failed) + ")" if failed else "PASS"))
    return int(not all(all(s.values()) for s in statuses.values()))


if __name__ == "__main__":
    sys.exit(main())
