from __future__ import annotations

from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "renumber-compounds/scripts"))
from rc.cdxml_reader import read_cdxml
from rc.labels import Format
from rc.scan import scan


def drawing(label, element="8", x=0):
    return ('<CDXML><page id="1"><fragment id="3" BoundingBox="%d 0 %d 10">'
            '<n id="4" Element="%s" p="%d 5"><t id="5"><s>atom</s></t></n></fragment>'
            '<t id="7" p="6 19" BoundingBox="4 14 8 20"><s face="1">%s</s></t></page></CDXML>'
            % (x, x + 10, element, x + 5, label))


def test_fragment_identity_distance_runs_and_unknown_structure():
    text = drawing("12").replace('12</s>', '1</s><s face="3">2</s><s face="32">x</s><s face="96">Y</s>')
    text = text.replace("</page>", '<fragment id="88" BoundingBox="30 0 45 10"/>'
                        '<t id="9" p="100 100"><s>far</s></t></page>')
    d = read_cdxml(text)
    assert [f.id for f in d.structures] == ["3", "88"]
    assert [f.smiles for f in d.structures] == ["O", None] and d.warnings
    p, far = d.texts
    assert p.text == "12xY" and (p.where["text_id"], p.where["role"]) == ("7", "caption")
    assert p.position == (6, 19) and p.box == (4, 14, 8, 20)
    assert p.structure == dict(fragment_id="3", smiles="O", distance=4)
    assert [(s.start, s.end, s.node.text) for s in p.segments] == [(0, 1, "1"), (1, 2, "2"), (2, 3, "x"), (3, 4, "Y")]
    assert p.segments[1].format == Format(bold=True, italic=True)
    assert p.segments[2].format.subscript and not p.segments[3].format.bold
    assert far.where["role"] == "text" and far.structure is None


def test_above_preferred_and_pages_independent():
    text = drawing("7").replace('<t id="7"', '<fragment id="20" BoundingBox="8 14 16 23">'
                                '<n id="21" Element="7" p="10 18"/></fragment><t id="7"')
    text = text.replace('</CDXML>', '<page id="50"><t id="51" p="5 13"><s>6</s></t></page></CDXML>')
    a, b = read_cdxml(text).texts
    assert a.structure["fragment_id"] == "3" and b.structure is None


def test_entity_is_not_loaded(tmp_path):
    secret = tmp_path / "external.txt"
    secret.write_text("unexpected", encoding="utf-8")
    text = ('<!DOCTYPE CDXML [<!ENTITY ext SYSTEM "%s">]>' % secret.as_uri()) + drawing("&ext;")
    assert "unexpected" not in read_cdxml(text).texts[0].text


def test_both_kinds_of_structure_conflict(tmp_path):
    for name, label, element in [("a","7","8"), ("b","7","7"), ("c","9","8"), ("d","7","8")]:
        (tmp_path / (name+".cdxml")).write_text(drawing(label, element), encoding="utf-8")
    _, _, result = scan([tmp_path], no_chemdraw=True)
    assert [i["kind"] for i in result["items"]] == ["duplicate_label", "two_labels_one_structure"]
    assert [s["structures"][0]["label"] for s in result["drawings"]] == ["7","7","9","7"]
