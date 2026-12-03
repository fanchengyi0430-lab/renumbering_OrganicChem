from __future__ import annotations

from pathlib import Path
import sys
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "renumber-compounds/scripts"))
from rc.classify import candidate, document_class, drawing_class, protection
from rc.labels import Format, Passage, Segment, tokens


def make(text, label="7", fmt=None, flags=(), fields=(), **kwargs):
    p = Passage({"kind": "docx"}, None, text=text, **kwargs)
    p.segments = [Segment(0, len(text), None, None, 0, fmt or Format(), flags, fields)]
    return candidate(p, next(t for t in tokens(text) if t.text == label))


@pytest.mark.parametrize("rule,yes,no", [
    ("P1", ("see 7", dict(fmt=Format(superscript=True))), ("see 7", {})),
    ("P2", ("gave 7\u00a0h", {}), ("gave 7 h", dict(fmt=Format(bold=True)))),
    ("P3", ("Schemes 1, 2 and 7", {}), ("Compounds 1, 2 and 7", {})),
    ("P4", ("7,8-trimethyl", {}), ("7, 8 products", {})),
    ("P5", ("Pd(PPh3)7", {}), ("Pd(PPh3) 7", {})),
    ("P6", ("(7) Smith, 2021.", {}), ("Smith (7), 2021.", {})),
    ("P7", ("m/z 7", {}), ("complex 7", {})),
    ("P8", ("7", dict(column_header="mass (mg)")), ("7", dict(column_header="product"))),
    ("P9", ("(7) Test", {}), ("(7)Test", {})),
    ("P10", ("7", dict(flags=("field_result",), fields=("SEQ",))), ("7", dict(flags=("field_result",), fields=("REF",)))),
])
def test_protecting_rules_and_near_misses(rule, yes, no):
    assert protection(make(yes[0], **yes[1]))[0] == rule
    assert protection(make(no[0], **no[1])) is None


@pytest.mark.parametrize("text,label,rule", [
    ("Figure S12","S12","P3"), ("Figs. 2, 5, and 7","7","P3"), ("Tables 7–9","7–9","P3"),
    ("4-Methoxybiphenyl","4","P4"), ("hex-2-ene","2","P4"), ("1,4-dioxane","1","P4"),
    ("2,4,6-trimethyl","4","P4"), ("7-fold","7","P2"), ("7%","7","P2"), ("3 x 10 mL","3","P2"),
    ("3 × 10 mL","10","P2"), ("7 μmol","7","P2"), ("δ 7","7","P7"),
    ("pp. 7","7","P3"), ("[7] Smith, 2024.","7","P6"), ("7. Explanations","7","P9")])
def test_protection_in_context(text, label, rule):
    assert protection(make(text, label))[0] == rule


def test_protection_order_and_reference_section():
    assert protection(make("Scheme 7 h"))[0] == "P2"
    assert protection(make("7", in_references=True))[0] == "P6"
    assert protection(make("7", column_header="T", fmt=Format(bold=True))) is None
    assert protection(make("7 mass", fmt=Format(subscript=True)))[0] == "P1"
    assert protection(make("7 minimum")) is None


def classify_text(c, drawn=frozenset({"7","8"}), universe=frozenset({"7","8"}), drawings=True):
    return document_class(c, drawn, universe, drawings, protection(c))


def test_reference_review_and_cues():
    bold = Format(bold=True)
    assert classify_text(make("compound 7", fmt=bold))[:2] == ("reference", "R1")
    assert classify_text(make("compound 7", fmt=bold), drawn=set(), drawings=False)[1] == "R2"
    decision = classify_text(make("gave 7–9", "7–9", fmt=bold))
    assert decision[:2] == ("uncertain", "U1") and "9" in decision[2]
    assert "compound" in classify_text(make("compound 7"))[2]
    assert "Biphenyl" in classify_text(make("Biphenyl (7)"))[2]
    assert classify_text(make("product 7", fmt=bold, all_bold=True))[1] == "U2"
    assert classify_text(make("unknown 5","5")) is None
    for flag in ("tracked_insert", "hidden", "comment", "locked", "field_result"):
        decision = classify_text(make("compound 7", fmt=bold, flags=(flag,)))
        assert decision[:2] == ("uncertain", "U3") and flag in decision[2]
    for text, flag in [("(S)-7","prefixed"),("ent-7","prefixed"),("7′","suffixed"),("7-d3","suffixed")]:
        assert flag in classify_text(make(text, fmt=bold))[2]
    assert classify_text(make("7a–9c", "7a–9c"))[0] == "uncertain"


def test_drawing_rules_and_protection_first():
    for text, role, bold, rule in [
        ("sample 7", "caption", True, "D1"), ("(S)-7", "caption", True, "D2"),
        ("7, 91%", "caption", False,"D2"), ("7 (isolated)", "text", False, "D2"),
        ("sample 7", "text", True, "D3"), ("Scheme 7", "caption", True, "P3")]:
        c = make(text, fmt=Format(bold=bold))
        c.passage.where = dict(kind="cdxml", role=role)
        assert drawing_class(c)[1] == rule


def test_table_rows_and_columns(tmp_path):
    from test_docx_reader import package, para, run
    from rc.scan import scan

    def row(values, bold):
        return "<w:tr>" + "".join("<w:tc>" + para(run(v, "<w:b/>" if b else "")) + "</w:tc>"
                                  for v, b in zip(values, bold)) + "</w:tr>"
    rows = [row(["entry", "compound", "yield (%)"], [False]*3),
            row(["1", "(7).", "8"], [False, True, True]),
            row(["1", "7", "8"], [True]*3),
            row(["", "7", "8"], [False, True, True])]
    doc = tmp_path / "table.docx"
    doc.write_bytes(package(para(run("Labels "), run("1", "<w:b/>"), run(" and "), run("8", "<w:b/>")) +
                            "<w:tbl>" + "".join(rows) + "</w:tbl>"))
    _, _, inv = scan([doc], no_chemdraw=True)
    rules = {(o["where"]["row"], o["where"]["col"]):o["rule"] for o in inv["occurrences"]
             if o["where"]["story"] == "table"}
    assert rules == {(2,1):"P8", (2,2):"R2", (2,3):"U4", (3,1):"P8", (3,2):"U2",
                     (3,3):"P8", (4,2):"U2", (4,3):"P8"}
    assert "yield (%)" in next(o["reason"] for o in inv["occurrences"] if o["rule"] == "U4")
