"""Lead's independent check of a built Pack A against fixtures/pack_a/spec.yaml.

It shares no code with fixtures/pack_a/build.py. It reads the spec, reads the built files
straight from their packages, and compares.

Run:  .venv\\Scripts\\python.exe tests\\check_pack_a.py [build_dir]
Exit code 0 only if every check passes.
"""
import hashlib
import os
import io
import re
import sys
import zipfile
from pathlib import Path

import olefile
import yaml
from lxml import etree
from rdkit import Chem, RDLogger

RDLogger.DisableLog("rdApp.*")

ROOT = Path(__file__).resolve().parents[1]
# RENUMBER_PACK_DIR picks another pack written in Pack A's format (Pack C).
PACK = Path(os.environ.get("RENUMBER_PACK_DIR") or ROOT / "fixtures" / "pack_a").resolve()
SPEC = PACK / "spec.yaml"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W, "o": "urn:schemas-microsoft-com:office:office", "v": "urn:schemas-microsoft-com:vml",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
TAG = re.compile(r"\{(c|cp|p|pb|ps|fn):([^}=]*)(?:=([^}]*))?\}")
FMT = {"c": "b", "pb": "b", "ps": "s", "cp": "", "p": ""}

failures = []


def check(ok, message):
    print(("  ok    " if ok else "  FAIL  ") + message)
    if not ok:
        failures.append(message)


def segments(text):
    """Spec text -> list of (rendered text, format) with format in '', 'b', 's', and the tag list."""
    out, tags, pos = [], [], 0
    for m in TAG.finditer(text):
        if m.start() > pos:
            out.append((text[pos:m.start()], ""))
        kind, body, members = m.group(1), m.group(2), m.group(3)
        if kind == "fn":
            out.append(("\x02", "fn"))
        else:
            out.append((body, FMT[kind]))
            tags.append((kind, body, members.split(",") if members else None))
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:], ""))
    return merge(out), tags


def merge(segs):
    out = []
    for text, fmt in segs:
        if not text:
            continue
        if out and out[-1][1] == fmt and fmt != "fn":
            out[-1] = (out[-1][0] + text, fmt)
        else:
            out.append((text, fmt))
    return out


def para_segments(p):
    """A w:p element -> merged (text, format) segments, from run-level bold and superscript only."""
    segs = []
    for r in p.iter(f"{{{W}}}r"):
        rpr = r.find("w:rPr", NS)
        bold = sup = False
        if rpr is not None:
            b = rpr.find("w:b", NS)
            bold = b is not None and b.get(f"{{{W}}}val") not in ("0", "false")
            va = rpr.find("w:vertAlign", NS)
            sup = va is not None and va.get(f"{{{W}}}val") == "superscript"
        if r.find("w:footnoteReference", NS) is not None:
            segs.append(("\x02", "fn"))
            continue
        text = "".join(t.text or "" for t in r.findall("w:t", NS))
        text = text.replace(" ", " ")
        segs.append((text, "s" if sup else "b" if bold else ""))
    return merge(segs)


def body_items(body):
    """Body children in order -> ('p', element) / ('table', element) / ('object', progid)."""
    items = []
    for child in body:
        name = etree.QName(child).localname
        if name == "tbl":
            items.append(("table", child))
        elif name == "p":
            objs = child.findall(".//o:OLEObject", NS)
            if objs:
                for obj in objs:
                    items.append(("object", obj))
            elif "".join(child.itertext()).strip():
                items.append(("p", child))
    return items


def cdx_from_ole(data):
    ole = olefile.OleFileIO(io.BytesIO(data))
    try:
        return ole.openstream("CONTENTS").read() if ole.exists("CONTENTS") else None
    finally:
        ole.close()


def canon(smiles):
    mol = Chem.MolFromSmiles(smiles)
    return sorted(Chem.MolToSmiles(Chem.MolFromSmiles(part)) for part in Chem.MolToSmiles(mol).split("."))


def cdxml_structures(path_or_text, is_text=False):
    mols = (Chem.MolsFromCDXML(path_or_text) if is_text else Chem.MolsFromCDXMLFile(str(path_or_text)))
    out = []
    for mol in mols:
        if mol is not None and mol.GetNumAtoms():
            out.extend(Chem.MolToSmiles(mol).split("."))
    return sorted(Chem.MolToSmiles(Chem.MolFromSmiles(s)) for s in out)


def cdxml_captions(root):
    """All text objects that are not atom labels -> merged (text, format) segments each."""
    caps = []
    for t in root.iter("t"):
        if t.getparent() is not None and t.getparent().tag == "n":
            continue
        segs = []
        for s in t.findall("s"):
            face = int(s.get("face", "0") or 0)
            segs.append((s.text or "", "b" if face & 1 else ""))
        merged = merge(segs)
        if merged:
            caps.append(merged)
    return caps


def check_drawing(name, spec_drawing, compounds, root, structures, label):
    want = sorted(s for item in spec_drawing["structures"] for s in canon(compounds[item["compound"]]["smiles"]))
    check(structures == want, f"{label}: structures match the spec ({len(want)} fragments)"
          + ("" if structures == want else f"\n          want {want}\n          got  {structures}"))
    want_caps = [segments(item["caption"])[0] for item in spec_drawing["structures"]]
    want_caps += [segments(text)[0] for text in spec_drawing.get("text", [])]
    got_caps = cdxml_captions(root)
    norm = lambda caps: sorted(repr([(t.strip(), f) for t, f in c]) for c in caps)
    ok = norm(got_caps) == norm(want_caps)
    check(ok, f"{label}: {len(want_caps)} captions with the stated bold parts"
          + ("" if ok else f"\n          want {norm(want_caps)}\n          got  {norm(got_caps)}"))


def main():
    # --swap 7a=12a,12a=7a : check against the answer after that simultaneous swap. Every {c:X} or
    # {cp:X} tag whose text is exactly X gets its new label; range and protected tags are left alone.
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # the pack contains δ, Å, – and ×
    args = sys.argv[1:]
    swap = {}
    if "--swap" in args:
        i = args.index("--swap")
        swap = dict(pair.split("=") for pair in args[i + 1].split(","))
        del args[i:i + 2]
    with_ranges = "--ranges" in args
    if with_ranges:
        args.remove("--ranges")
    # --range-text "7–11={c:4}, {c:7–9=7,8,9} and {c:11}" : what the lead expects, in spec markup, for a
    # range the swap breaks up. The joining words are outside the tags, so they must not be bold.
    range_text = {}
    while "--range-text" in args:
        i = args.index("--range-text")
        old, new = args[i + 1].split("=", 1)
        range_text[old] = new
        del args[i:i + 2]
    build = Path(args[0]) if args else PACK / "build"
    raw = SPEC.read_text(encoding="utf-8").split("\nm1_trial:")[0]
    if swap:
        single = re.compile(r"\{(c|cp):([^}=]*)\}")
        changed = sum(1 for m in single.finditer(raw) if m.group(2) in swap)
        raw = single.sub(lambda m: "{%s:%s}" % (m.group(1), swap.get(m.group(2), m.group(2))), raw)
        print(f"Expected answer after swap {swap}: {changed} single-label tags rewritten (each drawing counted once)")
        if with_ranges:
            # --ranges: a lettered range such as {c:7a–c=7a,7b,7c} follows its members when they all
            # move to one number and keep their letters (the series swaps of the release test).
            def moved(m):
                kind, text, members = m.group(1), m.group(2), m.group(3).split(",")
                new = [swap.get(x, x) for x in members]
                if new == members:
                    return m.group(0)
                if text in range_text:
                    return range_text[text]
                old_no, new_no = {re.match(r"\d+", x)[0] for x in members}, {re.match(r"\d+", x)[0] for x in new}
                if len(old_no) != 1 or len(new_no) != 1 or [x[len(min(old_no)):] for x in members] != [x[len(min(new_no)):] for x in new]:
                    raise SystemExit(f"--ranges cannot express {text} -> {new}")
                return "{%s:%s=%s}" % (kind, text.replace(min(old_no), min(new_no)), ",".join(new))
            ranged = re.compile(r"\{(c|cp):([^}=]*)=([^}]*)\}")
            n = sum(1 for m in ranged.finditer(raw) if moved(m) != m.group(0))
            raw = ranged.sub(moved, raw)
            print(f"Range tags rewritten: {n}")
    spec = yaml.safe_load(raw)
    compounds = {c["id"]: c for c in spec["compounds"]}
    labels = sorted({c["label"] for c in spec["compounds"]}, key=len, reverse=True)
    token = re.compile(r"(?<![0-9A-Za-z])(?:" + "|".join(map(re.escape, labels)) + r")(?![0-9A-Za-z])")

    print("Spec")
    texts = []
    for doc in spec["documents"].values():
        for item in doc["body"]:
            if "text" in item:
                texts.append(item["text"])
            for row in item.get("table", []):
                texts.extend(row)
        texts.extend(doc.get("footnotes", {}).values())
    for d in spec["drawings"].values():
        texts.extend(s["caption"] for s in d["structures"])
        texts.extend(d.get("text", []))
    stray = [(t, m.group(0)) for t in texts for m in token.finditer(TAG.sub("\x00", t))]
    check(not stray, "completeness rule: no untagged label token" + "".join(f"\n          {tok!r} in {t!r}" for t, tok in stray))
    kinds = {}
    for t in texts:
        for kind, _, _ in segments(t)[1]:
            kinds[kind] = kinds.get(kind, 0) + 1
    print("        tags in spec text (drawings counted once):", dict(sorted(kinds.items())))

    print("Drawings")
    for name, d in spec["drawings"].items():
        path = build / d["file"]
        if not path.exists():
            check(False, f"{d['file']} exists")
            continue
        root = etree.parse(str(path)).getroot()
        check_drawing(name, d, compounds, root, cdxml_structures(path), d["file"])

    from cdxml_toolkit.chemdraw.cdx_converter import convert_cdx_to_cdxml

    for doc_key, doc in spec["documents"].items():
        path = build / doc["file"]
        print(doc["file"])
        if not path.exists():
            check(False, f"{doc['file']} exists")
            continue
        z = zipfile.ZipFile(path)
        document = etree.fromstring(z.read("word/document.xml"))
        rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        target = {r.get("Id"): r.get("Target") for r in rels}
        items = body_items(document.find("w:body", NS))

        want = []
        for item in doc["body"]:
            if "text" in item:
                want.append(("p", segments(item["text"])[0]))
            elif "table" in item:
                want.append(("table", [[segments(cell)[0] for cell in row] for row in item["table"]]))
            elif "embed" in item:
                want.append(("object", item["embed"]))
        check([k for k, _ in items] == [k for k, _ in want],
              f"body order: {len(want)} paragraphs, tables and objects in the spec's order"
              + ("" if [k for k, _ in items] == [k for k, _ in want] else f"\n          want {[k for k, _ in want]}\n          got  {[k for k, _ in items]}"))
        bad = 0
        for (kind, got), (wkind, exp) in zip(items, want):
            if kind != wkind:
                continue
            if kind == "p":
                segs = para_segments(got)
                if segs != exp:
                    bad += 1
                    print(f"          paragraph differs\n            want {exp}\n            got  {segs}")
            elif kind == "table":
                rows = [[merge([s for p in tc.findall("w:p", NS) for s in para_segments(p)])
                         for tc in tr.findall("w:tc", NS)] for tr in got.findall("w:tr", NS)]
                if rows != exp:
                    bad += 1
                    print(f"          table differs\n            want {exp}\n            got  {rows}")
            else:
                emb = spec["embedded"][exp]
                progid = got.get("ProgID", "")
                part = "word/" + target[got.get(f"{{{NS['r']}}}id")]
                cdx = cdx_from_ole(z.read(part))
                ok = progid.startswith("ChemDraw") and cdx is not None and cdx[:4] == b"VjCD"
                check(ok, f"{exp}: embedded OLE object, program ID {progid!r}, {part}, CDX data present")
                if ok:
                    cdxml = convert_cdx_to_cdxml(cdx, method="com")
                    root = etree.fromstring(cdxml.encode("utf-8"))
                    check_drawing(emb["drawing"], spec["drawings"][emb["drawing"]], compounds, root,
                                  cdxml_structures(cdxml, is_text=True), f"{exp} ({emb['made_by']})")
        check(bad == 0, f"text and formatting of every paragraph and table match the spec ({bad} differ)")

        if doc.get("footnotes"):
            notes = etree.fromstring(z.read("word/footnotes.xml"))
            got_notes = [merge([s for p in n.findall("w:p", NS) for s in para_segments(p)])
                         for n in notes.findall("w:footnote", NS) if n.get(f"{{{W}}}type") is None]
            got_notes = [[(t.strip(), f) for t, f in n if t.strip()] for n in got_notes]
            exp_notes = [[(t.strip(), f) for t, f in segments(v)[0]] for v in doc["footnotes"].values()]
            check(got_notes == exp_notes, "footnotes match the spec"
                  + ("" if got_notes == exp_notes else f"\n          want {exp_notes}\n          got  {got_notes}"))
        names = z.namelist()
        header = "".join("".join(etree.fromstring(z.read(n)).itertext()) for n in names if re.match(r"word/header\d*\.xml", n))
        footer_xml = b"".join(z.read(n) for n in names if re.match(r"word/footer\d*\.xml", n))
        check(doc["header"] in header, f"header text {doc['header']!r}")
        check(b"PAGE" in footer_xml and (b"fldChar" in footer_xml or b"fldSimple" in footer_xml), "footer has a PAGE field")
        print("        sha256", hashlib.sha256(path.read_bytes()).hexdigest()[:16])

    print()
    print("RESULT:", "PASS" if not failures else f"FAIL ({len(failures)} checks)")
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
