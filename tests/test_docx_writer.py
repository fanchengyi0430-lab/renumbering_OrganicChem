from __future__ import annotations

from hashlib import sha256
from pathlib import Path
import shutil
import sys
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

from lxml import etree
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "renumber-compounds/scripts"))
from rc.docx_reader import MC, W, read_docx
from rc.docx_writer import WriteRefused, write_docx


MAIN = "word/article.xml"
NS = (f'xmlns:w="{W[1:-1]}" xmlns:mc="{MC[1:-1]}" '
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"')
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
LIST = [("4a", True), (", ", False), ("4c", True), (" and ", False), ("9b", True)]


def package(tmp_path, body, styles=""):
    path = tmp_path / "manuscript.docx"
    content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml."
    overrides = f'<Override PartName="/{MAIN}" ContentType="{content_type}document.main+xml"/>'
    with ZipFile(path, "x") as z:
        z.comment = b"package comment"
        z.writestr("word/media/image.bin", bytes(range(256)), compress_type=ZIP_STORED)
        z.writestr(MAIN, f'<?original keep?><w:document {NS} mc:Ignorable="w14"><w:body>{body}'
                         '</w:body></w:document><!--after root-->', compress_type=ZIP_DEFLATED)
        if styles:
            overrides += f'<Override PartName="/word/custom-styles.xml" ContentType="{content_type}styles+xml"/>'
            z.writestr("word/custom-styles.xml", f'<w:styles {NS}>{styles}</w:styles>')
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
                   f'content-types">{overrides}</Types>', compress_type=ZIP_DEFLATED)
    return path


def fixture_copy(tmp_path, pack, name="manuscript.docx"):
    return Path(shutil.copyfile(ROOT / "fixtures" / pack / "build" / name, tmp_path / name))


def edit(p, old, replacement, *, after="", name="manuscript.docx"):
    start = p.text.index(old, p.text.index(after) + len(after))
    parts = [(replacement, True)] if isinstance(replacement, str) else replacement
    return dict(occurrence=f"p{p.where['para']}-{start}", file=name, where=dict(p.where), context=p.text,
                start=start, end=start + len(old), old=old, new="".join(s for s, _ in parts),
                new_parts=[dict(text=s, label=is_label) for s, is_label in parts])


def check_package(source, target, source_hash, result, count, changed):
    assert sha256(source.read_bytes()).hexdigest() == source_hash
    with ZipFile(source) as original, ZipFile(target) as revised:
        assert revised.testzip() is None
        assert revised.namelist() == original.namelist()
        assert revised.comment == original.comment
        assert result == dict(file=source.name, edits=count,
                              parts_changed=[p for p in original.namelist() if p in changed],
                              sha256=sha256(target.read_bytes()).hexdigest())
        for entry in original.infolist():
            name = entry.filename
            assert revised.getinfo(name).compress_type == entry.compress_type
            before, after = original.read(name), revised.read(name)
            if name not in changed:
                assert before == after
                continue
            assert after.startswith(b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
            root, new_root = etree.fromstring(before), etree.fromstring(after)
            assert root.nsmap == new_root.nsmap
            ignorable = root.get(MC + "Ignorable", "")
            assert new_root.get(MC + "Ignorable", "") == ignorable
            assert all(prefix in new_root.nsmap for prefix in ignorable.split())
            # Preserve the original order, IDs and contents of Word's range
            # markers, field instructions, revision markup and note references.
            markers = ("bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd",
                       "fldChar", "instrText", "del", "delText", "ins", "footnoteReference", "endnoteReference")
            tags = [W + local for local in markers]
            assert [etree.tostring(n, method="c14n") for n in root.iter(*tags)] == [
                etree.tostring(n, method="c14n") for n in new_root.iter(*tags)]


def formatted(p):
    return [(c, s.format, s.flags, s.instructions) for s in p.segments for c in p.text[s.start:s.end]]


def check_simple_edits(before, after, edits):
    assert [p.where for p in before.passages] == [p.where for p in after.passages]
    for p, revised in zip(before.passages, after.passages):
        expected = formatted(p)
        matching = [e for e in edits if e["where"] == p.where]
        for e in sorted(matching, key=lambda e: e["start"], reverse=True):
            fmt = expected[e["start"]][1:]
            expected[e["start"]:e["end"]] = [(c, *fmt) for c in e["new"]]
        assert formatted(revised) == expected, p.where
        assert revised.text == "".join(row[0] for row in expected)


def test_pack_a_swap_and_package_fidelity(tmp_path):
    source = fixture_copy(tmp_path, "pack_a")
    target = tmp_path / "revised.docx"
    before = read_docx(source)
    p = next(p for p in before.passages if "Tolyl bromide" in p.text)
    assert len(list(p.element.iter(W + "bookmarkStart"))) > 0
    assert len(list(p.element.iter(W + "bookmarkEnd"))) > 0
    edits = [edit(p, "7a", "12a", after="Tolyl bromide"), edit(p, "12a", "7a", after="Tolyl bromide")]
    source_hash = sha256(source.read_bytes()).hexdigest()
    result = write_docx(source, edits, target)
    check_package(source, target, source_hash, result, 2, {p.where["part"]})
    revised = read_docx(target)
    check_simple_edits(before, revised, edits)
    assert any("Tolyl bromide 12a gave 7a in 91% yield" in p.text for p in revised.passages)


def test_pack_b_split_runs_notes_and_textbox_twins(tmp_path):
    source = fixture_copy(tmp_path, "pack_b")
    target = tmp_path / "revised.docx"
    before = read_docx(source)
    abstract = next(p for p in before.passages if p.text.startswith("We report"))
    body = next(p for p in before.passages if "Tolyl bromide" in p.text)
    box = next(p for p in before.passages if p.where["story"] == "textbox")
    foot = next(p for p in before.passages if p.where["story"] == "footnote" and "12c" in p.text)
    end = next(p for p in before.passages if p.where["story"] == "endnote" and "7a" in p.text)
    edits = [edit(abstract, "7a–c", "18a–c"), edit(body, "12a", "7a", after="Tolyl bromide"),
             edit(body, "7b", "112b", after="fluoride"), edit(foot, "12c", "6c"),
             edit(end, "7a", "12a"), edit(box, "10", "200"), edit(box, "11", "5")]
    for p, e, original_pieces in zip((abstract, body, body), edits, (["7a", "–", "c"], ["12", "a"], ["7", "b"])):
        spans = p.covering(e["start"], e["end"])
        assert [s.node.text for s in spans] == original_pieces
        assert all(s.format.bold for s in spans)
    assert body.covering(edits[2]["start"], edits[2]["end"])[0].run.getnext().tag == W + "proofErr"
    mixed = edit(body, "12b", "35b", after="fluoride")
    assert [s.format.bold for s in body.covering(mixed["start"], mixed["end"])] == [True, False]
    edits.append(mixed)
    source_hash = sha256(source.read_bytes()).hexdigest()
    result = write_docx(source, edits, target)
    check_package(source, target, source_hash, result, len(edits), {p.where["part"] for p in (body, foot, end)})
    revised = read_docx(target)
    check_simple_edits(before, revised, edits)
    new_box = next(p for p in revised.passages if p.where == box.where)
    assert new_box.text == "Note: 200 and 5 are new compounds."
    twin = list(new_box.element.getroottree().getroot().iter(W + "p"))[box.where["twin_para"]]
    assert "".join(t.text for t in twin.iter(W + "t")) == new_box.text


def test_pack_b_si_table_cell(tmp_path):
    source = fixture_copy(tmp_path, "pack_b", "si.docx")
    before = read_docx(source)
    p = next(p for p in before.passages if p.text == "12c" and p.where.get("row") == 5)
    assert (p.where["story"], p.where["col"]) == ("table", 1)
    assert [s.node.text for s in p.segments] == ["12", "c"]
    edits = [edit(p, "12c", "7c", name=source.name)]
    target = tmp_path / "revised.docx"
    source_hash = sha256(source.read_bytes()).hexdigest()
    result = write_docx(source, edits, target)
    check_package(source, target, source_hash, result, 1, {p.where["part"]})
    check_simple_edits(before, read_docx(target), edits)


@pytest.mark.parametrize("bold", ["direct", "Strong", "Strong plus direct", "paragraph"])
def test_range_expands_into_five_formatted_runs(tmp_path, bold):
    inherited = bold != "direct"
    style_props = '<w:rPr><w:b/><w:bCs/></w:rPr>'
    styles = (f'<w:style w:type="character" w:styleId="Strong">{style_props}</w:style>'
              f'<w:style w:type="paragraph" w:styleId="BoldPara">{style_props}</w:style>')
    paragraph_props = '<w:pPr><w:pStyle w:val="BoldPara"/></w:pPr>' if bold == "paragraph" else ""
    character_style = '<w:rStyle w:val="Strong"/>' if bold.startswith("Strong") else ""
    direct = "<w:b/><w:bCs/>" if "direct" in bold else ""
    props = f'<w:rPr>{character_style}{direct}<w:i/><w:color w:val="009933"/></w:rPr>'
    body = (f'<w:p>{paragraph_props}<w:r w:rsidR="00112233">{props}<w:tab/><w:t>left 7a</w:t></w:r>'
            '<w:proofErr w:type="spellStart"/><w:r><w:t>–</w:t></w:r><w:proofErr w:type="spellEnd"/>'
            '<w:r><w:t>c right</w:t><w:br/></w:r></w:p>')
    source = package(tmp_path, body, styles)
    p, = read_docx(source).passages
    target = tmp_path / "revised.docx"
    before_hash = sha256(source.read_bytes()).hexdigest()
    result = write_docx(source, [edit(p, "7a–c", LIST)], target)
    check_package(source, target, before_hash, result, 1, {MAIN})
    q, = read_docx(target).passages
    assert q.text == "\tleft 4a, 4c and 9b right\n"
    first = q.text.index("4a")
    spans = q.covering(first, first + len("4a, 4c and 9b"))
    assert [(s.node.text, s.format.bold) for s in spans] == LIST
    assert len({s.run for s in spans}) == 5
    original_props = p.covering(p.text.index("7a"), p.text.index("7a") + 1)[0].run.find(W + "rPr")
    for s in spans:
        assert s.format.italic and s.run.get(W + "rsidR") == "00112233"
        pr = s.run.find(W + "rPr")
        assert pr.find(W + "color").get(W + "val") == "009933"
        if s.format.bold:
            assert etree.tostring(pr, method="c14n") == etree.tostring(original_props, method="c14n")
        else:
            for tag in ("b", "bCs"):
                elements = pr.findall(W + tag)
                assert [e.get(W + "val") for e in elements] == (["0"] if inherited else [])
    for t in q.element.iter(W + "t"):
        if t.text and (t.text.startswith(" ") or t.text.endswith(" ")):
            assert t.get(XML_SPACE) == "preserve"
    assert not any(all(el.tag == W + "rPr" or (el.tag == W + "t" and not el.text) for el in run)
                   for run in q.element.iter(W + "r"))
    with ZipFile(target) as z:
        assert b'<?original keep?>' in z.read(MAIN) and z.read(MAIN).endswith(b"<!--after root-->")


def test_two_expansions_in_one_run_keep_siblings_and_bookmarks(tmp_path):
    source = package(tmp_path, '<w:p><w:bookmarkStart w:id="1" w:name="Span0001"/>'
                     '<w:r><w:rPr><w:b/></w:rPr><w:tab/><w:t>7a–c / 12a–c</w:t><w:t> after</w:t>'
                     '<w:br/></w:r><w:bookmarkEnd w:id="1"/></w:p>')
    p, = read_docx(source).passages
    target = tmp_path / "revised.docx"
    write_docx(source, [edit(p, "7a–c", LIST), edit(p, "12a–c", [("8", True), (" and ", False), ("9", True)])],
               target)
    q, = read_docx(target).passages
    assert q.text == "\t4a, 4c and 9b / 8 and 9 after\n"
    assert q.element[0].get(W + "name") == "Span0001"
    assert q.element[-1].tag == W + "bookmarkEnd"
    assert [s.node.text for s in q.segments if not s.format.bold] == [", ", " and ", " and "]
    assert len(list(q.element.iter(W + "tab"))) == len(list(q.element.iter(W + "br"))) == 1
    assert next(t for t in q.element.iter(W + "t") if t.text == " after").get(XML_SPACE) == "preserve"


def test_expansion_inside_inline_choice_stays_in_that_branch(tmp_path):
    source = package(tmp_path, '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>7 and </w:t><mc:AlternateContent>'
                     '<mc:Choice Requires="w14"><w:t>7a–c</w:t></mc:Choice>'
                     '<mc:Fallback><w:t>alternate text</w:t></mc:Fallback></mc:AlternateContent>'
                     '<w:t> after</w:t></w:r></w:p>')
    p, = read_docx(source).passages
    target = tmp_path / "new.docx"
    write_docx(source, [edit(p, "7", "12"), edit(p, "7a–c", LIST)], target)
    q, = read_docx(target).passages
    assert q.text == "12 and 4a, 4c and 9b after"
    choice = next(q.element.iter(MC + "Choice"))
    assert [t.text for t in choice.iter(W + "t")] == [s for s, _ in LIST]
    assert [s.format.bold for s in q.segments[1:-1]] == [label for _, label in LIST]
    fallback = next(q.element.iter(MC + "Fallback"))
    assert [t.text for t in fallback.iter(W + "t")] == ["alternate text"]


def test_token_uses_multiple_text_nodes_and_keeps_nontext_run(tmp_path):
    body = ('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>left </w:t><w:t>7a</w:t><w:noBreakHyphen/></w:r>'
            '<w:commentRangeStart w:id="3"/><w:r><w:t>c</w:t><w:footnoteReference w:id="2"/></w:r>'
            '<w:commentRangeEnd w:id="3"/><w:del><w:r><w:delText>7a</w:delText></w:r></w:del>'
            '<w:r><w:instrText>unused instruction</w:instrText><w:t> right</w:t></w:r></w:p>')
    source = package(tmp_path, body)
    p, = read_docx(source).passages
    e = edit(p, "7a‑c", "100")
    target = tmp_path / "revised.docx"
    before_hash = sha256(source.read_bytes()).hexdigest()
    result = write_docx(source, [e], target)
    check_package(source, target, before_hash, result, 1, {MAIN})
    q, = read_docx(target).passages
    assert q.text == "left 100 right"
    assert q.covering(5, 8)[0].format.bold
    assert [c.tag for c in q.element] == [W + n for n in
            ("r", "commentRangeStart", "r", "commentRangeEnd", "del", "r")]


@pytest.mark.parametrize("fault", ["context", "old", "overlap", "span", "embedded"])
def test_invalid_plan_refused_before_output(tmp_path, fault):
    source = package(tmp_path, '<w:p><w:r><w:t>7a and 12a</w:t></w:r></w:p>')
    p, = read_docx(source).passages
    edits = [edit(p, "7a", "12a"), edit(p, "12a", "7a")]
    e = edits[-1]
    if fault == "context":
        e["context"] = e["context"].replace("and", "AND")
    elif fault == "old":
        e["old"] = "12b"
    elif fault == "overlap":
        edits.append(edit(p, "12", "8"))
    elif fault == "span":
        e["end"] += 1
    else:
        e["where"] = {"kind": "embedded"}
    original = source.read_bytes()
    target = tmp_path / "revised.docx"
    with pytest.raises(WriteRefused) as refusal:
        write_docx(source, edits, target)
    reason = str(refusal.value)
    assert source.name in reason
    if fault != "embedded":
        assert MAIN in reason and "paragraph 0" in reason
    assert {"context": "context", "old": "12b", "overlap": "overlap", "span": "span", "embedded": "embedded"}[fault] in reason
    assert not target.exists() and source.read_bytes() == original


@pytest.mark.parametrize(("phrase", "old", "after", "reason"), [
    ("Under air", "12a", "", "tracked insertion"), ("are known", "12a", "Compounds", "field result")])
def test_pack_b_protected_occurrences(tmp_path, phrase, old, after, reason):
    source = fixture_copy(tmp_path, "pack_b")
    p = next(p for p in read_docx(source).passages if phrase in p.text)
    target = tmp_path / "revised.docx"
    with pytest.raises(WriteRefused, match=reason) as refusal:
        write_docx(source, [edit(p, old, "9", after=after)], target)
    assert source.name in str(refusal.value) and f"paragraph {p.where['para']}" in str(refusal.value)
    assert not target.exists()


@pytest.mark.parametrize("fault", ["different text", "field across paragraphs"])
def test_textbox_twin_is_validated_independently(tmp_path, fault):
    first = '<w:p><w:r><w:t>prefix</w:t></w:r></w:p>'
    second = '<w:p><w:r><w:t>box 7</w:t></w:r></w:p>'
    fallback = first + second.replace("box 7", "box 8")
    if fault == "field across paragraphs":
        fallback = (first.replace('</w:p>', '<w:r><w:fldChar w:fldCharType="begin"/>'
                                  '<w:instrText> REF x </w:instrText><w:fldChar w:fldCharType="separate"/>'
                                  '</w:r></w:p>') + second)
    body = ('<w:p><w:r><mc:AlternateContent><mc:Choice Requires="w14"><w:drawing><w:txbxContent>' +
            first + second + '</w:txbxContent></w:drawing></mc:Choice><mc:Fallback><w:pict><w:txbxContent>' +
            fallback + '</w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>')
    source = package(tmp_path, body)
    p = next(p for p in read_docx(source).passages if p.text == "box 7")
    target = tmp_path / "revised.docx"
    with pytest.raises(WriteRefused, match="context differs|field result") as refusal:
        write_docx(source, [edit(p, "7", "12")], target)
    assert f"twin paragraph {p.where['twin_para']}" in str(refusal.value)
    assert not target.exists()


def test_source_and_existing_target_refused(tmp_path):
    source = package(tmp_path, "<w:p/>")
    target = tmp_path / "existing.docx"
    target.write_bytes(b"existing")
    original = source.read_bytes()
    with pytest.raises(WriteRefused, match="already exists"):
        write_docx(source, [], target)
    with pytest.raises(WriteRefused, match="equals source"):
        write_docx(source, [], source)
    assert target.read_bytes() == b"existing" and source.read_bytes() == original
