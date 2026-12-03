from __future__ import annotations

from collections import defaultdict
from contextlib import nullcontext
from io import BytesIO
import re
import shutil
from zipfile import ZipFile

from lxml import etree, html
import pytest

import keycheck
from revision_support import APPROVE, BUILD, prepare_pack, proof_report, revision, rewrite_part
from test_docx_reader import NS, W, package, para, read_docx, run
from test_mapping import invoke, ok, paper
from rc import store, word_bridge
from rc import chemdraw_bridge as chem
from rc.cdxml_reader import read_cdxml


@pytest.fixture(autouse=True)
def no_native_apps(monkeypatch):
    def unexpected(*args, **kwargs):
        pytest.fail("Unexpected native desktop call")
    monkeypatch.setattr(word_bridge, "word_session", nullcontext)
    monkeypatch.setattr(word_bridge, "_win32", unexpected)
    monkeypatch.setattr(chem, "convert_files", unexpected)


def report_at(rev):
    return store.read(rev / "record", "verification.json")


def compare_with_key(source, output, entries):
    """Locate independent keyed passages in the original and apply only the key's compound spans."""
    before, after = read_docx(source), read_docx(output)
    expected = [p.text for p in before.passages]
    groups = defaultdict(list)
    for entry in entries:
        if entry["container"] == source.name:
            groups[entry["passage"]].append(entry)
    changed_parts, changed_count = set(), 0
    for group in groups.values():
        first = group[0]
        loc = first["location"]
        hits = []
        for i, p in enumerate(before.passages):
            w = p.where
            if w["story"] != loc["story"]:
                continue
            if w["story"] == "body" and p.element.getparent().index(p.element) + 1 != loc["block"]:
                continue
            if w["story"] == "table" and (w["table"], w["row"], w["col"]) != (loc["table"], loc["row"], loc["column"]):
                continue
            if w["story"] == "footnote" and w["note"] != loc["number"]:
                continue
            aligned = keycheck._align(first["context"], {p.text})
            if aligned:
                hits.append((i, aligned[1]))
        assert len(hits) == 1, first
        i, offset = hits[0]
        for entry in sorted(group, key=lambda e: e["start"], reverse=True):
            a, b = offset(entry["start"]), offset(entry["end"])
            assert expected[i][a:b] == entry["text"]
            if entry["kind"] in ("c", "cp"):
                new = re.sub(r"(?<![\w])(7|12)(?=[abc])", lambda m: "12" if m[1] == "7" else "7", entry["text"])
                if new != entry["text"]:
                    changed_count += 1
                    changed_parts.add(before.passages[i].where["part"])
                    expected[i] = expected[i][:a] + new + expected[i][b:]
    assert [p.text for p in after.passages] == expected
    with ZipFile(source) as left, ZipFile(output) as right:
        assert left.namelist() == right.namelist()
        for info in left.infolist():
            if info.filename not in changed_parts:
                assert left.read(info) == right.read(info.filename)
                assert info.compress_type == right.getinfo(info.filename).compress_type
    return len(expected), changed_count


def test_pack_a_manual_embedded_against_answer_key(tmp_path):
    root, ws = prepare_pack(tmp_path)
    before = {p: p.read_bytes() for p in root.glob("*") if p.is_file()}
    out = ok(ws, "apply", "--no-word")
    rev = revision(root, ws)
    assert str(rev) in out and "verify" in out
    code, out, err = invoke(ws, "verify", "--no-word")
    assert code == 2 and not err and "not complete" in out
    report = report_at(rev)
    assert report["status"] == "not complete" and not report["accepted_layout"]
    assert {k: row["status"] for k, row in report["checks"].items()} == {
        f"V{i}": "skipped" if i in (8, 9) else "passed" for i in range(1, 12)}
    assert not (rev / "record/register.json").exists()
    manual = {r["id"] for r in report["manual"]}
    assert manual == {o["id"] for o in store.read(ws, "occurrences.json")["occurrences"]
                      if o["where"]["kind"] == "embedded" and o["class"] == "reference"}
    assert all(rid in (rev / "record/verification.md").read_text("utf-8") for rid in manual)
    for name in ("plan.json", "mapping.json", "decisions.json", "changes.csv", "changes.md", "preview.html", "approval.json"):
        assert (rev / "record" / name).read_bytes() == (ws / name).read_bytes()
    record = store.read(rev / "record", "revision.json")
    assert record["plan_sha256"] == report["plan_sha256"] and record["status"] == "applied, not verified"
    assert record["word"] is None and not record["embedded_reports"]
    entries = store.read(root, "answer_key.json")["entries"]
    for row in record["files"]:
        source, output = root / row["file"], rev / row["file"]
        assert row["source_sha256"] == store.digest(before[source])
        assert row["revised_sha256"] == store.digest(output.read_bytes())
        if source.suffix == ".docx":
            count, swaps = compare_with_key(source, output, entries)
            assert row["method"] == "text" and row["edits"] == swaps
            print(f"{source.name}: all {count} passages matched; {swaps} keyed spans swapped.")
        elif row["file"] == "scheme2.cdxml":
            raw, n = re.subn(rb">(7|12)([abc])</s>", lambda m: (b">12" if m[1] == b"7" else b">7") + m[2] + b"</s>",
                             before[source])
            assert n == 6 and raw == output.read_bytes() and row["method"] == "cdxml"
        else:
            assert row["method"] == "copied" and row["edits"] == 0 and output.read_bytes() == before[source]
    assert all(p.read_bytes() == data for p, data in before.items())


def test_copying_embedded_writer_is_detected(tmp_path, monkeypatch):
    root, ws = prepare_pack(tmp_path, manual=False)
    calls = []
    cache = root / "cdx_cache"
    def convert(blobs, cache_dirs, write_cache):
        return [(cache / (store.digest(b) + ".cdxml")).read_text("utf-8") for b in blobs]
    def captions(obj):
        xml, = convert([chem.ole_cdx(obj["data"])], [], None)
        return [t.text for t in read_cdxml(xml).texts]
    renders = {}
    for file in root.glob("*.docx"):
        with ZipFile(file) as z:
            for obj in read_docx(file).objects:
                renders[chem.ole_cdx(obj["data"])] = chem.emf_text(z.read(obj["preview"]))
    def copy_only(source, target, objects):
        assert ws / "staging" in source.parents and ws / "staging" in target.parents
        old = {o["where"]["inline_ordinal"]: o for o in read_docx(source).objects}
        for ordinal, spec in objects.items():
            assert type(ordinal) is int and spec["captions"] == captions(old[ordinal])
            assert all(e["caption"][e["start"]:e["end"]] != e["new"] for e in spec["edits"])
        calls.append((target.name, objects))
        shutil.copyfile(source, target)
        return dict(objects={}, word={"version": "fixture", "build": "23"}, dialogs=[], leftover_chemdraw=[])
    def read_actual(docx, pdf, read_objects):
        result = proof_report(docx, pdf, [])
        objects = {o["where"]["inline_ordinal"]: o for o in read_docx(docx).objects}
        result["objects"] = {n: {"captions": captions(objects[n])} for n in read_objects}
        return result
    monkeypatch.setattr(word_bridge, "edit_embedded", copy_only)
    monkeypatch.setattr(chem, "cdx_to_cdxml", convert)
    monkeypatch.setattr(chem, "render_text", lambda blobs: [renders[b] for b in blobs])
    monkeypatch.setattr(word_bridge, "proof", read_actual)
    ok(ws, "apply")
    rev = revision(root, ws)
    record = store.read(rev / "record", "revision.json")
    assert calls and set(record["embedded_reports"]) == {name for name, _ in calls}
    assert record["word"] == {"version": "fixture", "build": "23"}
    assert all(r["method"] == "text+embedded" for r in record["files"] if r["file"] in record["embedded_reports"])
    code, out, err = invoke(ws, "verify")
    report = report_at(rev)
    assert code == 2 and not err and "V7 drawings: failed" in out
    assert report["checks"]["V7"]["status"] == report["checks"]["V9"]["status"] == "failed"
    assert any("inline object" in d and "expected '12a'" in d and "found '7a'" in d
               for d in report["checks"]["V7"]["details"])
    assert report["checks"]["V8"]["status"] == "passed" and report["checks"]["V11"]["status"] == "passed"


@pytest.mark.parametrize("fault", ["no-word", "unavailable", "lost-word", "embedded-error"])
def test_embedded_apply_refusals(tmp_path, monkeypatch, fault):
    root, ws = prepare_pack(tmp_path, manual=False)
    def fail(*args):
        if fault in ("unavailable", "lost-word"):
            raise word_bridge.WordUnavailable("fixture Word unavailable")
        raise word_bridge.EmbeddedEditError("fixture caption mismatch")
    monkeypatch.setattr(word_bridge, "edit_embedded", fail)
    if fault == "unavailable":
        monkeypatch.setattr(word_bridge, "word_session", fail)
    code, _, err = invoke(ws, "apply", *(["--no-word"] if fault == "no-word" else []))
    n = sum(e["where"]["kind"] == "embedded" for e in store.read(ws, "plan.json")["edits"])
    assert code == 2 and not revision(root, ws).exists()
    if fault != "embedded-error":
        assert f"{n} embedded edits need Word and ChemDraw" in err and "manual" in err
    else:
        assert "fixture caption mismatch" in err
    if fault in ("no-word", "unavailable"):
        assert not (ws / "staging").exists()
    else:
        assert not list((ws / "staging").iterdir())


def test_three_run_range_textbox_twin_and_footnote(tmp_path, monkeypatch):
    props = "<w:b/><w:i/>"
    body = para(run("Series "), run("7a", props), run("–", props), run("c", props), run("."))
    box = "<w:txbxContent>" + para(run("Inside "), run("7b", props)) + "</w:txbxContent>"
    body += para('<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>' + box +
                 '</w:drawing></mc:Choice><mc:Fallback><w:pict>' + box + '</w:pict></mc:Fallback></mc:AlternateContent>')
    notes = '<w:footnotes %s><w:footnote w:id="2">%s</w:footnote></w:footnotes>' % (NS, para(run("Isolated "), run("7c", props)))
    source = tmp_path / "paper.docx"
    source.write_bytes(package(body, [("footnotes", "notes.xml", notes)]))
    ws = tmp_path / "work"
    ok(ws, "scan", str(source), "--no-chemdraw")
    ok(ws, "map", "--set", "7a=4a", "7b=4c", "7c=9b")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    ok(ws, "apply", "--no-word")
    rev = revision(tmp_path, ws)
    doc = read_docx(rev / source.name)
    p, _, textbox, foot = doc.passages
    assert p.text == "Series 4a, 4c and 9b."
    assert [(s.node.text, s.format.bold) for s in p.segments] == [
        ("Series ", False), ("4a", True), (", ", False), ("4c", True), (" and ", False), ("9b", True), (".", False)]
    assert all(s.format.italic for s in p.segments[1:-1])
    assert textbox.text == "Inside 4c" and foot.text == "Isolated 9b"
    twin = list(textbox.element.getroottree().getroot().iter(W + "p"))[textbox.where["twin_para"]]
    assert "".join(t.text for t in twin.iter(W + "t")) == textbox.text
    monkeypatch.setattr(word_bridge, "proof", proof_report)
    assert "V4 format: passed" in ok(ws, "verify")
    assert report_at(rev)["status"] == "complete"
    rewrite_part(rev / source.name, "word/article.xml", lambda b: b.replace(b"<w:b/>", b'<w:b w:val="0"/>', 1))
    assert invoke(ws, "verify")[0] == 2
    assert report_at(rev)["checks"]["V4"]["status"] == "failed" and not (rev / "record/register.json").exists()


def test_register_survives_swap_and_later_scan(tmp_path, monkeypatch):
    ws = paper(tmp_path, ["7", "12"])
    ok(ws, "map", "--swap", "7", "12")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    old = store.read(ws, "register.json")["ids"]
    ok(ws, "apply")
    monkeypatch.setattr(word_bridge, "proof", proof_report)
    ok(ws, "verify")
    rev = revision(tmp_path, ws)
    book = store.read(rev / "record", "register.json")
    assert {(r["previous_label"], r["label"], r["id"]) for r in book["rows"]} == {
        ("7", "12", old["7"]), ("12", "7", old["12"])}
    fresh = rev / ".renumber"
    ok(fresh, "scan", str(rev), "--no-chemdraw")
    assert store.read(fresh, "register.json")["ids"] == {"7": old["12"], "12": old["7"]}


def test_changed_bond_and_unrelated_damage_reported_together(tmp_path, monkeypatch):
    root, ws = prepare_pack(tmp_path)
    ok(ws, "apply", "--no-word")
    rev = revision(root, ws)
    scheme = rev / "scheme2.cdxml"
    raw = scheme.read_bytes()
    scheme.write_bytes(re.sub(rb"<b(?=\s)", b'<b Display="WedgeBegin"', raw, count=1))
    assert scheme.read_bytes() != raw
    (rev / "scheme1.cdxml").unlink()
    (rev / "unexpected.txt").write_bytes(b"extra")
    with ZipFile(root / "si.docx") as z:
        other_object = z.read("word/embeddings/oleObject2.bin")
    rewrite_part(rev / "si.docx", "word/embeddings/oleObject1.bin", lambda _: other_object)
    (root / "si.docx").write_bytes((root / "si.docx").read_bytes() + b"late edit")
    def dialogs(docx, pdf, read_objects):
        result = proof_report(docx, pdf, read_objects)
        result.update(dialogs=["fixture repair prompt"], leftover_chemdraw=[444])
        return result
    monkeypatch.setattr(word_bridge, "proof", dialogs)
    assert invoke(ws, "verify")[0] == 2
    failures = {k: r["details"] for k, r in report_at(rev)["checks"].items() if r["status"] == "failed"}
    assert set(failures) == {"V1", "V2", "V6", "V7", "V9", "V11"}
    assert "unedited CDX changed" in str(failures["V6"])
    assert "Display" in str(failures["V7"]) and "outside the edited style runs" in str(failures["V7"])
    assert "scheme1.cdxml" in str(failures["V2"]) and "unexpected.txt" in str(failures["V2"])
    assert "si.docx" in str(failures["V1"]) and "444" in str(failures["V11"])


def test_preview_groups_passages_and_trims_only_long_gaps(tmp_path):
    body = para(run("L" * 170 + " "), run("7", "<w:b/>"), run(" short "), run("7", "<w:b/>"),
                run(" " + "M" * 200 + " "), run("7", "<w:b/>"), run(" end"))
    body += para('<w:ins>' + run("Tracked ") + run("7", "<w:b/>") + "</w:ins>")
    ws = paper(tmp_path, extra=body)
    ok(ws, "map", "--set", "7=12")
    ok(ws, "preview")
    tree = html.fromstring((ws / "preview.html").read_bytes().decode("utf-8"))
    block, = tree.xpath("//article[.//ins]/p")
    assert block.text_content() == "L" * 80 + "…" + "L" * 79 + " 7 12 short 7 12 " + "M" * 79 + "…" + "M" * 79 + " 7 12 end"
    assert block.xpath(".//ins/b/text()") == ["12"] * 3
    assert tree.xpath("//article[.//mark]//code/text()") == [
        'decide o0004 --as %s --reason "…" --by agent|author' % choice for choice in ("exclude", "manual")]
    assert tree.xpath("//article[not(.//mark)]//code/text()") == [
        'decide i001 --as %s --reason "…" --by agent|author' % choice for choice in ("manual", "not-relevant")]


def object_package(path, body, rels, parts, related=()):
    with ZipFile(BytesIO(package(body, related, rels))) as base, ZipFile(path, "w") as z:
        for n in base.namelist():
            z.writestr(n.replace("article.xml", "document.xml"), base.read(n).replace(b"article.xml", b"document.xml"))
        for n, data in parts.items():
            z.writestr(n, data)


def test_scan_inline_ordinal_flags_and_all_caption_styles(tmp_path):
    ole = '<o:OLEObject ProgID="ChemDraw.Document" Type="Embed" r:id="rOle"/>'
    def obj(shape="", native=ole):
        return "<w:r><w:object>" + shape + native + "</w:object></w:r>"
    equation = obj(native='<o:OLEObject ProgID="Equation.3" Type="Embed"/>')
    floating = obj('<v:shape style="position: absolute"/>')
    textbox = "<w:r><w:pict><v:textbox><w:txbxContent>" + para(obj()) + "</w:txbxContent></v:textbox></w:pict></w:r>"
    body = para(equation, obj(), floating, textbox, obj())
    related = []
    for kind, root_tag in (("header", "hdr"), ("footer", "ftr"), ("footnotes", "footnotes"), ("endnotes", "endnotes")):
        content = para(obj())
        if kind.endswith("notes"):
            content = f'<w:{kind[:-1]} w:id="1">{content}</w:{kind[:-1]}>'
        related.append((kind, kind + ".xml", f"<w:{root_tag} {NS}>{content}</w:{root_tag}>"))
    rel = '<Relationship Id="rOle" Type="x/oleObject" Target="embeddings/drawing.bin"/>'
    source = tmp_path / "objects.docx"
    with ZipFile(BUILD / "manuscript.docx") as z:
        data = z.read("word/embeddings/oleObject2.bin")
    parts = {"word/_rels/" + name + ".rels": "<Relationships>" + rel + "</Relationships>" for _, name, _ in related}
    parts["word/embeddings/drawing.bin"] = data
    object_package(source, body, rel, parts, related)
    ws = tmp_path / "ws"
    cache = BUILD / "cdx_cache"
    ok(ws, "scan", str(source), "--cdx-cache", str(cache), "--no-chemdraw")
    inventory = store.read(ws, "occurrences.json")
    xml = etree.fromstring((cache / (store.digest(chem.ole_cdx(data)) + ".cdxml")).read_bytes())
    expected = []
    for t in xml.xpath("//t[not(ancestor::n)]"):
        text, bold = "", []
        for s in t.findall("s"):
            start = len(text)
            text += s.text or ""
            if int(s.get("face", "0")) & 1 and start != len(text):
                bold.append([start, len(text)])
        expected.append(dict(text_id=t.get("id"), text=text, bold_runs=bold))
    assert len(expected) > 1 and any(r["bold_runs"] for r in expected)
    locations = [(d["where"]["host_part"], d["where"]["object"], d["where"]["inline_ordinal"]) for d in inventory["drawings"]]
    assert [r[1:] for r in locations if r[0] == "word/document.xml"] == [(2, 2), (3, None), (4, None), (5, 3)]
    assert len(locations) == 8 and all(n is None for part, _, n in locations if part != "word/document.xml")
    assert all(d["text_objects"] == expected for d in inventory["drawings"])
    rows = inventory["occurrences"]
    assert all(("not_editable_object" in o["flags"]) == (o["where"]["inline_ordinal"] is None) for o in rows)
    flagged = [o for o in rows if "not_editable_object" in o["flags"]]
    assert flagged and all(o["class"] != "reference" for o in flagged)
    code, _, err = invoke(ws, "decide", flagged[0]["id"], "--as", "edit", "--reason", "test", "--by", "author")
    assert code == 2 and "not_editable_object" in err
    for choice in ("manual", "exclude"):
        ok(ws, "decide", flagged[0]["id"], "--as", choice, "--reason", "test", "--by", "author")


def test_layout_estimate_and_acceptance_without_file_damage(tmp_path):
    # Right justification makes the new caption grow left into the adjacent text.
    scheme = tmp_path / "drawing.cdxml"
    scheme.write_bytes(b'<CDXML><page BoundingBox="0 0 120 60">'
                       b'<t id="1" BoundingBox="20 20 30 30" Justification="Right"><s face="1">7a</s></t>'
                       b'<t id="2" BoundingBox="2 20 10 30"><s>Note</s></t></page></CDXML>')
    ws = tmp_path / "ws"
    ok(ws, "scan", str(scheme), "--no-chemdraw")
    ok(ws, "map", "--set", "7a=ABC999a")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    ok(ws, "apply", "--no-word")
    rev = revision(tmp_path, ws)
    assert invoke(ws, "verify")[0] == 2
    report = report_at(rev)
    assert [k for k, row in report["checks"].items() if row["status"] != "passed"] == ["V10"]
    details = " ".join(report["checks"]["V10"]["details"])
    assert "overlaps text 2" in details and "outside page" in details
    ok(ws, "verify", "--accept-layout", "Inspected both boxes")
    assert report_at(rev)["status"] == "complete" and (rev / "record/register.json").is_file()
    assert all(r["reason"] == "Inspected both boxes" for r in report_at(rev)["accepted_layout"])


def test_renamed_header_parts_then_field_and_picture_damage(tmp_path, monkeypatch):
    # The section references give the order, independently of ZIP paths or relationship order.
    refs = '<w:sectPr><w:headerReference r:id="r1"/><w:headerReference r:id="r0"/></w:sectPr>'
    field = '<w:fldSimple w:instr="REF keep">' + run("old result") + "</w:fldSimple>"
    picture = '<w:r><w:pict><v:shape><v:imagedata r:id="picture"/></v:shape></w:pict></w:r>'
    linked = '<w:r><w:drawing><pic:pic><a:blip r:link="link" r:embed="cache"/></pic:pic></w:drawing></w:r>'
    equation = '<w:r><w:object><o:OLEObject ProgID="Equation.3" r:id="equation"/></w:object></w:r>'
    body = para(run("Compound "), run("7", "<w:b/>")) + para(equation, picture, linked) + refs
    related = [("header", n, f"<w:hdr {NS}>" + para(text) + "</w:hdr>") for n, text in (
        ("first.xml", field), ("second.xml", run("A different header")))]
    rels = '<Relationship Id="picture" Type="x/image" Target="media/im"/><Relationship Id="equation" Type="x/oleObject" Target="eq"/>'
    rels += ('<Relationship Id="link" Type="x/image" Target="external.png" TargetMode="External"/>'
             '<Relationship Id="cache" Type="x/image" Target="media/cache"/>')
    source = tmp_path / "paper.docx"
    source.write_bytes(package(body, related, rels))
    with ZipFile(source, "a") as z:
        z.writestr("word/media/im", b"original image")
        z.writestr("word/media/cache", b"cached image")
        z.writestr("word/eq", b"equation")
    ws = tmp_path / "ws"
    ok(ws, "scan", str(source), "--no-chemdraw")
    ok(ws, "decide", "--where", "kind=picture", "--as", "manual", "--by", "author", "--reason", "Checked by hand")
    ok(ws, "decide", "--where", "kind=linked_object", "--as", "manual", "--by", "author", "--reason", "Checked by hand")
    ok(ws, "map", "--set", "7=21")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    ok(ws, "apply", "--no-word")
    rev = revision(tmp_path, ws)
    target = rev / source.name
    with ZipFile(target) as z:
        parts = [(n, z.read(n)) for n in z.namelist()]
    with ZipFile(target, "w") as z:
        for n, data in parts:
            if n.endswith(".rels") or n == "[Content_Types].xml":
                data = data.replace(b"first.xml", b"z.xml").replace(b"second.xml", b"a.xml")
            z.writestr(n.replace("first.xml", "z.xml").replace("second.xml", "a.xml"), data)
    monkeypatch.setattr(word_bridge, "proof", proof_report)
    ok(ws, "verify")
    rewrite_part(target, "word/z.xml", lambda data: data.replace(b"old result", b"bad result"))
    rewrite_part(target, "word/media/im", lambda data: data + b"changed")
    rewrite_part(target, "word/media/cache", lambda data: data + b"changed")
    assert invoke(ws, "verify")[0] == 2
    rows = report_at(rev)["checks"]
    assert [k for k in ("V3", "V5", "V6") if rows[k]["status"] == "failed"] == ["V3", "V5", "V6"]
    assert "header passage" in str(rows["V3"]["details"]) and "bad result" in str(rows["V5"]["details"])
    assert "picture bytes changed" in str(rows["V6"]["details"])
    assert "cached bytes changed" in str(rows["V6"]["details"])


def test_approved_unnumbered_drawing_text_and_untouched_run_bytes(tmp_path):
    source = tmp_path / "scheme.cdxml"
    source.write_bytes(b'<CDXML><page BoundingBox="0 0 100 100">'
                       b'<t BoundingBox="2 2 10 12"><s face="1">7</s></t>'
                       b'<t BoundingBox="40 40 50 50"><s>8</s></t></page></CDXML>')
    ws = tmp_path / "work"
    ok(ws, "scan", str(source), "--no-chemdraw")
    ok(ws, "map", "--set", "7=11")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    where = store.read(ws, "plan.json")["edits"][0]["where"]
    assert where["text_id"] is None and where["text_index"] == 1
    ok(ws, "apply")
    rev = revision(tmp_path, ws)
    ok(ws, "verify")
    actual = rev / source.name
    assert actual.read_bytes() == source.read_bytes().replace(b">7</s>", b">11</s>")
    actual.write_bytes(actual.read_bytes().replace(b">8</s>", b">&#56;</s>"))
    assert invoke(ws, "verify")[0] == 2
    assert "outside the edited style runs" in str(report_at(rev)["checks"]["V7"]["details"])


def test_embedded_only_bridge_contract_and_skipped_native_checks(tmp_path, monkeypatch):
    # The binary markers stand for two distinct CDX payloads only inside these fakes.
    before, after = b"original fixture payload", b"revised fixture payload"
    old_xml = (BUILD / "scheme2.cdxml").read_bytes()
    new_xml = old_xml.replace(b">7a</s>", b">11a</s>").replace(b'id="1038"', b'id="2000"')
    xml = {before: old_xml, after: new_xml}
    def texts(blob):
        return ["".join(s.text or "" for s in t.findall("s")) for t in
                etree.fromstring(xml[blob]).xpath(".//t[not(ancestor::n)]")]
    def rendered(blob):
        return " ".join(texts(blob)).encode("utf-8")
    rels = '<Relationship Id="o" Type="x/oleObject" Target="embeddings/obj"/><Relationship Id="p" Type="x/image" Target="media/pic"/>'
    body = para('<w:r><w:object><v:shape><v:imagedata r:id="p"/></v:shape>'
                '<o:OLEObject ProgID="ChemDraw.Document" Type="Embed" r:id="o"/></w:object></w:r>')
    source = tmp_path / "embedded.docx"
    ole, preview = "word/embeddings/obj", "word/media/pic"
    object_package(source, body, rels, {ole: before, preview: rendered(before)})
    cache = tmp_path / "cache"
    cache.mkdir()
    (cache / (store.digest(before) + ".cdxml")).write_bytes(old_xml)
    monkeypatch.setattr(chem, "ole_cdx", lambda b: b if b in xml else None)
    monkeypatch.setattr(chem, "ole_streams", lambda b: {"\x03EPRINT": rendered(b)})
    monkeypatch.setattr(chem, "emf_text", lambda b: [b.decode("utf-8")])
    monkeypatch.setattr(chem, "render_text", lambda blobs: [texts(b) for b in blobs])
    monkeypatch.setattr(chem, "cdx_to_cdxml", lambda blobs, cache_dirs, write_cache: [xml[b].decode("utf-8") for b in blobs])
    ws = tmp_path / "work"
    def edit(snapshot, target, objects):
        assert snapshot != source and snapshot.read_bytes() == source.read_bytes()
        assert objects == {1: {"captions": texts(before), "edits": [dict(caption="7a", start=0, end=2, new="11a")]}}
        object_package(target, body, rels, {ole: after, preview: rendered(after)})
        return dict(word={"version": "fixture", "build": "1"}, objects={1: []}, leftover_chemdraw=[], dialogs=[])
    def activate(docx, pdf, read_objects):
        assert read_objects == [1]
        result = proof_report(docx, pdf, [])
        with ZipFile(docx) as z:
            result["objects"] = {1: {"captions": texts(z.read(ole))}}
        return result
    monkeypatch.setattr(word_bridge, "edit_embedded", edit)
    monkeypatch.setattr(word_bridge, "proof", activate)
    ok(ws, "scan", str(source), "--cdx-cache", str(cache), "--no-chemdraw")
    ok(ws, "map", "--set", "7a=11a")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    ok(ws, "apply")
    rev = revision(tmp_path, ws)
    rec = store.read(rev / "record", "revision.json")
    assert rec["files"][0]["method"] == "embedded" and rec["files"][0]["edits"] == 1
    ok(ws, "verify")
    assert report_at(rev)["status"] == "complete" and (rev / "proof/embedded.pdf").exists()
    def no_render(blobs):
        raise chem.BridgeUnavailable("fixture renderer unavailable")
    def no_proof(*args, **kwargs):
        raise word_bridge.WordUnavailable("fixture Word unavailable")
    monkeypatch.setattr(chem, "render_text", no_render)
    monkeypatch.setattr(word_bridge, "proof", no_proof)
    code, out, _ = invoke(ws, "verify")
    assert code == 2 and "fixture renderer unavailable" in out and "fixture Word unavailable" in out
    assert {k for k, r in report_at(rev)["checks"].items() if r["status"] == "skipped"} == {"V8", "V9"}
    assert not (rev / "record/register.json").exists()
