from __future__ import annotations

import codecs
from hashlib import sha256
from pathlib import Path
import shutil
import sys

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "renumber-compounds/scripts"))
from rc.cdxml_reader import read_cdxml
from rc.cdxml_writer import WriteRefused, write_cdxml


def edit(name, p, old, replacement):
    parts = [(replacement, True)] if isinstance(replacement, str) else replacement
    start = p.text.index(old)
    return dict(occurrence=f"o{p.where['text_id']}-{start}", file=name, where=dict(p.where), context=p.text,
                start=start, end=start + len(old), old=old, new="".join(s for s, _ in parts),
                new_parts=[dict(text=s, label=label) for s, label in parts])


def check_byte_spans(original, revised, changes):
    """Compare each unchanged gap, the exact replacement bytes, and the final suffix."""
    old_pos = new_pos = 0
    for start, old, new in sorted(changes):
        assert original[start:start + len(old)] == old
        gap = start - old_pos
        assert revised[new_pos:new_pos + gap] == original[old_pos:start]
        new_pos += gap
        assert revised[new_pos:new_pos + len(new)] == new
        old_pos = start + len(old)
        new_pos += len(new)
    assert original[old_pos:] == revised[new_pos:]


@pytest.mark.parametrize(("filename", "replacements"), [
    ("scheme2.cdxml", [("7a", "7a", "12a"), ("12a, 91%", "12a", "7a")]),
    ("scheme3.cdxml", [("(S)-4", "4", "6")]),
    ("scheme1.cdxml", [("1", "1", "12a–c"), ("2", "2", "7 & 8")]),
])
def test_pack_a_only_selected_bytes_and_labels_change(tmp_path, filename, replacements):
    source = Path(shutil.copyfile(ROOT / "fixtures/pack_a/build" / filename, tmp_path / filename))
    target = tmp_path / "new.cdxml"
    original = source.read_bytes()
    source_hash = sha256(original).hexdigest()
    before = read_cdxml(original)
    expected = {p.where["text_id"]: p.text for p in before.texts}
    edits, changes = [], []
    for context, old, new in replacements:
        p, = [p for p in before.texts if p.text == context]
        e = edit(filename, p, old, new)
        edits.append(e)
        expected[p.where["text_id"]] = context[:e["start"]] + new + context[e["end"]:]
        # These fixture tokens occupy one entire styled run each.
        token = old.encode("utf-8")
        marker = b'face="1">' + token + b'</s>'
        assert original.count(marker) == 1
        start = original.index(marker) + len(b'face="1">')
        changes.append((start, token, new.replace("&", "&amp;").encode("utf-8")))
    result = write_cdxml(source, edits, target)
    revised = target.read_bytes()
    check_byte_spans(original, revised, changes)
    assert sha256(source.read_bytes()).hexdigest() == source_hash
    assert result == dict(file=filename, edits=len(edits), sha256=sha256(revised).hexdigest())
    after = read_cdxml(revised)
    assert {p.where["text_id"]: p.text for p in after.texts} == expected
    assert all(f.smiles for f in before.structures)
    assert [(f.id, f.smiles) for f in before.structures] == [(f.id, f.smiles) for f in after.structures]
    if filename == "scheme2.cdxml":
        caption = next(p for p in after.texts if p.text == "7a, 91%")
        assert [(s.node.text, s.format.bold) for s in caption.segments] == [("7a", True), (", 91%", False)]


@pytest.mark.parametrize(("declaration", "encoding", "bom"), [
    ("UTF-8", "utf-8", codecs.BOM_UTF8), ("windows-1252", "cp1252", b""),
    ("UTF-16", "utf-16-le", codecs.BOM_UTF16_LE), ("UTF-16", "utf-16-be", codecs.BOM_UTF16_BE),
    ("UTF-32", "utf-32-le", codecs.BOM_UTF32_LE), ("UTF-32", "utf-32-be", codecs.BOM_UTF32_BE),
])
def test_split_label_entities_line_endings_and_encoding(tmp_path, declaration, encoding, bom):
    source, target = tmp_path / "scheme.cdxml", tmp_path / "new.cdxml"
    xml = (f'<?xml version="1.0" encoding="{declaration}"?>\r\n<!DOCTYPE CDXML SYSTEM "unused.dtd">\r\n'
           '<CDXML><page><!-- <t id="12"><s>decoy</s></t> -->\r\n'
           '<n><t id="15"><s>7a</s></t></n><t\r\n title="x > y" id=\'12\'>'
           '<s face="1">é &#00065;\r\nx &#x37;</s><s face="3">a</s><s/>'
           '<s> / 12a &amp; &#xE9;</s></t></page></CDXML>\r\n')
    original = bom + xml.encode(encoding)
    source.write_bytes(original)
    p, = read_cdxml(original).texts
    assert p.text == "é A\nx 7a / 12a & é"
    parts = [("4a–c", True), (' &<>"\' ', False), ("9b", True)]
    edits = [edit(source.name, p, "7a", parts), edit(source.name, p, "12a", "7a")]
    write_cdxml(source, edits, target)
    revised = target.read_bytes()
    locations = [("&#x37;", "4a–c &amp;&lt;&gt;&quot;&apos; 9b", "&#x37;"),
                 ("a", "", 'a</s><s/>'), ("12a", "7a", "12a &amp;")]
    check_byte_spans(original, revised, [(original.index(marker.encode(encoding)), old.encode(encoding),
                                         new.encode(encoding)) for old, new, marker in locations])
    q, = read_cdxml(revised).texts
    assert q.text == 'é A\nx 4a–c &<>"\' 9b / 7a & é'
    assert [(s.node.text, s.node.get("face")) for s in q.segments] == [
        ('é A\nx 4a–c &<>"\' 9b', "1"), (None, "3"), (None, None), (" / 7a & é", None)]


def test_multibyte_legacy_encoding(tmp_path):
    source, target = tmp_path / "drawing.cdxml", tmp_path / "new.cdxml"
    xml = '<?xml version="1.0" encoding="Shift_JIS"?><CDXML><t id="1"><s>化合物 7a を得た</s></t></CDXML>'
    original = xml.encode("shift_jis")
    source.write_bytes(original)
    p, = read_cdxml(original).texts
    write_cdxml(source, [edit(source.name, p, "7a", "12b")], target)
    check_byte_spans(original, target.read_bytes(), [(original.index(b"7a"), b"7a", b"12b")])
    assert read_cdxml(target.read_bytes()).texts[0].text == "化合物 12b を得た"


def test_two_edits_in_one_run_preserve_nearby_entity_spellings(tmp_path):
    source, target = tmp_path / "swap.cdxml", tmp_path / "new.cdxml"
    original = (b'<CDXML><t id="1"><s>7a &amp; 12&#x61; (&#0070;)</s></t>'
                b'<t id="2"><s><![CDATA[7a & 12a]]></s></t></CDXML>')
    source.write_bytes(original)
    p, cdata = read_cdxml(original).texts
    edits = [edit(source.name, p, "7a", "12a"), edit(source.name, p, "12a", "7a"),
             edit(source.name, cdata, "7a", "8 & 9")]
    write_cdxml(source, edits, target)
    revised = target.read_bytes()
    check_byte_spans(original, revised, [(original.index(b"7a"), b"7a", b"12a"),
                     (original.index(b"12&#x61;"), b"12&#x61;", b"7a"),
                     (original.rindex(b"7a"), b"7a", b"]]>" + b"8 &amp; 9" + b"<![CDATA[")])
    assert [t.text for t in read_cdxml(revised).texts] == ["12a & 7a (F)", "8 & 9 & 12a"]


@pytest.mark.parametrize(("fault", "reason"), [
    ("context", "context differs"), ("old", "wrong"), ("unknown", "no such"), ("atom", "atom labels"),
    ("embedded", "embedded"), ("overlap", "overlap"), ("bounds", "invalid span"), ("parts", "new_parts"),
    ("null", "XML"),
])
def test_refusals_leave_source_and_target_intact(tmp_path, fault, reason):
    source, target = tmp_path / "drawing.cdxml", tmp_path / "out.cdxml"
    data = b'<CDXML><n><t id="9"><s>7a</s></t></n><t id="8"><s>7a</s></t><t id="10"><s>12</s></t></CDXML>'
    source.write_bytes(data)
    p, other = read_cdxml(data).texts
    e = edit(source.name, p, "7a", "8b")
    edits = [edit(source.name, other, "12", "3"), e]
    if fault == "context":
        e["context"] = "7b"
    elif fault == "old":
        e["old"] = "wrong"
    elif fault in ("unknown", "atom"):
        e["where"]["text_id"] = "9" if fault == "atom" else "100000"
    elif fault == "embedded":
        e["where"] = dict(kind="embedded", text_id="8")
    elif fault == "overlap":
        edits.append(edit(source.name, p, "7", "11"))
    elif fault == "bounds":
        e["start"] = -1
    elif fault == "parts":
        e["new"] += "x"
    else:
        e["new"] = e["new_parts"][0]["text"] = "8\x00"
    with pytest.raises(WriteRefused, match=reason) as refusal:
        write_cdxml(source, edits, target)
    assert source.name in str(refusal.value)
    if fault != "embedded":
        assert e["where"]["text_id"] in str(refusal.value)
    assert not target.exists() and source.read_bytes() == data


def test_source_existing_target_and_unencodable_replacement(tmp_path):
    source, target = tmp_path / "scheme.cdxml", tmp_path / "existing.cdxml"
    xml = b'<?xml version="1.0" encoding="ISO-8859-1"?><CDXML><t id="1"><s>7</s></t></CDXML>'
    source.write_bytes(xml)
    target.write_bytes(b"existing")
    with pytest.raises(WriteRefused, match="already exists"):
        write_cdxml(source, [], target)
    with pytest.raises(WriteRefused, match="equals source"):
        write_cdxml(source, [], source)
    p, = read_cdxml(xml).texts
    with pytest.raises(WriteRefused, match="ISO-8859-1"):
        write_cdxml(source, [edit(source.name, p, "7", "7a–c")], tmp_path / "new.cdxml")
    assert not (tmp_path / "new.cdxml").exists()
    assert source.read_bytes() == xml and target.read_bytes() == b"existing"
