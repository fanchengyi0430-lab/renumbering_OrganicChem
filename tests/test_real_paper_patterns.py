"""Patterns first met in a real supporting information file, rewritten here with invented text.

The file itself is not in the repository. Each test states the pattern, not the paper's words.
"""
import json

import pytest

from test_docx_reader import package, para, read_docx, run
from test_mapping import build_plan, invoke, ok, paper
from rc import classify
from rc.scan import Inventory


BOLD = "<w:b/>"
ITALIC = "<w:i/>"
KNOWN = {"1", "2", "3", "3a", "3b", "4", "4a", "5", "5a", "6", "6a", "7", "8", "11", "13", "17", "30"}


def rules(*runs, known=KNOWN):
    passage, = read_docx(package(para(*runs))).passages
    out = []
    for c in Inventory().candidates("paper.docx", passage):
        decision = classify.document_class(c, set(), known, False, classify.protection(c))
        out.append((c.token.text, decision[1] if decision else None))
    return out


@pytest.mark.parametrize("name,expected", [
    # A list of locants that ends in a lettered locant.
    ("methyl 3-oxo-4,5,6,6a-tetrahydropentalene-1-carboxylate", ["P4", "P4", "P4", "P4", "P4", "P4"]),
    ("3a,3b,4,4a,5,5a-hexahydroindene", ["P4"] * 6),
    ("1,3a,4,5,6,6a-hexahydropentalen-2-ol", ["P4"] * 7),
    # A locant with indicated hydrogen.
    ("cyclopenta[c]pyrazol-1(3aH)-yl acetate", ["P4"]),
    ("3a,4-dihydroinden-6(1H)-one", ["P4", "P4", "P4"]),
    # Ring fusion and bridge descriptors.
    ("1H-cyclopropa[3,4]cyclopenta[1,2-c]pyrazole", ["P4", "P4", "P4", "P4"]),
    ("bicyclo[3.1.0]hex-3-en-2-one", ["P4", "P4"]),
])
def test_name_locants_in_a_bold_heading(name, expected):
    got = rules(run(name, BOLD))
    assert [rule for _, rule in got] == expected, got


def test_a_bracketed_label_after_a_space_is_not_a_ring_descriptor():
    assert rules(run("see compound [3] and ", BOLD), run("then "), run("4", BOLD)) == [("3", "R2"), ("4", "R2")]


@pytest.mark.parametrize("text", ["A [3+2] cycloaddition", "the (4+2) adduct", "formal [2+2+2] cyclization"])
def test_cycloaddition_descriptor_is_protected_bold_or_plain(text):
    for fmt in (BOLD, ""):
        got = rules(run(text, fmt))
        assert got and all(rule == "P13" for _, rule in got), got


def test_cycloaddition_descriptor_leaves_no_repair_item():
    doc = read_docx(package(para(run("General Procedure for [3+2] Cycloaddition", BOLD))
                            + para(run("Compound "), run("3", BOLD), run(" and "), run("2", BOLD))))
    inv = Inventory()
    inv.text([("paper.docx", doc)])
    assert [i for i in inv.items if i["kind"] == "unparsed_label"] == []
    assert [(o["text"], o["rule"]) for o in inv.occurrences] == [("3", "P13"), ("2", "P13"), ("3", "R2"), ("2", "R2")]


def test_a_plus_sign_after_a_bold_label_is_still_reviewed():
    # 3+ outside brackets is not a cycloaddition descriptor.
    assert rules(run("cation "), run("3", BOLD), run("+ was observed")) == [("3", "U3")]


@pytest.mark.parametrize("line,expected", [
    ("Materials and Methods\t3", [("3", "P14")]),
    ("Synthesis of the Substrates\t17", [("17", "P14")]),
    ("NMR Spectra .......... 30", [("30", "P14")]),
])
def test_page_number_of_a_contents_line(line, expected):
    assert rules(run(line, BOLD)) == expected
    assert rules(run(line)) == expected


def test_labels_under_a_row_of_structures_are_not_page_numbers():
    # Tab-separated labels under a row of pictures: nothing before the last tab reads as a title.
    assert rules(run("3a\t3b\t4", BOLD)) == [("3a", "U2"), ("3b", "U2"), ("4", "U2")]
    # A bold label after a tab in a plain line stays a reference.
    assert rules(run("Product of the reaction\t"), run("4", BOLD)) == [("4", "R2")]


@pytest.mark.parametrize("sentence,expected", [
    ("heated for 45 mins, then left for 3 hrs", [("45", "P2"), ("3", "P2")]),
    ("using styrene (11 µL, 0.10 mmol)", [("11", "P2")]),      # micro sign
    ("using styrene (11 μL, 0.10 mmol)", [("11", "P2")]),      # Greek mu
    ("cooled to 4 ºC for 17 sec", [("4", "P2"), ("17", "P2")]),
])
def test_units_as_authors_type_them(sentence, expected):
    got = [(text, rule) for text, rule in rules(run(sentence)) if text in {t for t, _ in expected}]
    assert got == expected


def test_journal_volume_after_a_year():
    got = rules(run("the known ketone (Smith, J. Tetrahedron 2006, "), run("17", ITALIC), run(", 252-258) and compound 17"))
    assert got[0] == ("17", "P6") and got[-1] == ("17", "U2")
    # A bold number after a year is not assumed to be a volume.
    assert rules(run("first made in 2006, "), run("17", BOLD), run(", 5 examples")) [0] == ("17", "R2")


def heading(name, label):
    return para(run(name + " (", BOLD), run(label, BOLD), run(")", BOLD))


def test_label_closing_an_all_bold_heading_has_its_own_rule():
    body = (heading("ethyl 2-(3-oxo-4,5-dihydrofuran-2-yl)acetate", "8")
            + para(run("Chromatography afforded "), run("8", BOLD), run(" in 90% yield."))
            + heading("ethyl 2-(4-oxo-4,5-dihydrofuran-2-yl)acetate", "8a"))
    inv = Inventory()
    inv.text([("paper.docx", read_docx(package(body)))])
    got = [(o["text"], o["rule"]) for o in inv.occurrences if o["class"] != "protected"]
    # 8 is established by the bold label in the sentence, so its heading gets U5.
    # 8a occurs only in a heading: bold says nothing there, and it stays an ordinary question.
    assert got == [("8", "U5"), ("8", "R2"), ("8a", "U2")]
    assert all(o["class"] == "uncertain" for o in inv.occurrences if o["rule"] in ("U5", "U2"))


def test_heading_labels_are_selected_with_one_command(tmp_path):
    ws = paper(tmp_path, ["8", "9"], heading("2-phenylfuran", "8") + heading("3-phenylfuran", "9"))
    out = ok(ws, "queue")
    assert out.count("rule U5") == 2
    ok(ws, "decide", "--where", "rule=U5", "--as", "edit", "--by", "agent", "--reason", "test")
    assert "Nothing is waiting" in ok(ws, "queue")


def test_a_label_confirmed_by_a_decision_joins_the_mapping(tmp_path):
    # 8a occurs only in an all-bold heading. Once it is confirmed, a swap of 8 and 9 must carry it.
    ws = paper(tmp_path, ["8", "9"], heading("2-phenylfuran", "8") + heading("4-phenylfuran", "8a"))
    code, out, err = invoke(ws, "map", "--set", "8a=9a")
    assert code == 2 and "Unknown label 8a" in err
    queued = json.loads((ws / "occurrences.json").read_text("utf-8"))["occurrences"]
    ids = [o["id"] for o in queued if o["class"] == "uncertain"]
    ok(ws, "decide", *ids, "--as", "edit", "--by", "agent", "--reason", "test")
    out = ok(ws, "map", "--swap", "8", "9")
    assert "8a -> 9a" in out and "8 -> 9" in out and "9 -> 8" in out
    plan = build_plan(ws)
    assert sorted((e["old"], e["new"]) for e in plan["edits"]) == [("8", "9"), ("8", "9"), ("8a", "9a"), ("9", "8")]
    ids = {r["old"]: r["id"] for r in plan["per_label"]}
    assert len(set(ids.values())) == len(ids) == 3
    register = json.loads((ws / "register.json").read_text("utf-8"))
    assert {r["label"]: r["id"] for r in register["rows"]} == ids
    assert "Preview: 4 edits, 0 unresolved" in ok(ws, "preview")
    assert "9a" in (ws / "changes.md").read_text("utf-8")


def test_a_confirmed_label_blocks_a_colliding_destination(tmp_path):
    ws = paper(tmp_path, ["8", "9"], heading("4-phenylfuran", "8a"))
    ok(ws, "map", "--set", "9=8a")           # 8a is unknown so far: nothing to collide with
    queued = json.loads((ws / "occurrences.json").read_text("utf-8"))["occurrences"]
    ids = [o["id"] for o in queued if o["class"] == "uncertain"]
    ok(ws, "decide", *ids, "--as", "edit", "--by", "agent", "--reason", "test")
    code, out, err = invoke(ws, "preview")
    assert code == 2 and "collides with 8a" in err


# ---- Patterns from a real ChemDraw figure file ----

from test_cdxml_reader import drawing  # noqa: E402
from rc.scan import scan as run_scan  # noqa: E402

PLAIN = '<s face="0">%s</s>'


def caption(text, bold=False):
    """One structure (an oxygen atom) with one text object beside it."""
    return drawing("@").replace('<s face="1">@</s>', ('<s face="1">%s</s>' if bold else PLAIN) % text)


def drawing_rows(xml):
    inv = Inventory()
    inv.drawing("figure.cdxml", {"kind": "cdxml"}, xml)
    return inv, [(o["text"], o["class"], o["rule"]) for o in inv.occurrences]


def test_plain_label_followed_by_a_yield_is_a_drawing_label():
    # In a scope figure the author made some labels bold and left others plain.
    inv, rows = drawing_rows(caption("17 64% yield"))
    assert rows == [("17", "reference", "D2"), ("64", "protected", "P2")]
    assert inv.drawn == {"17"}
    assert drawing_rows(caption("12 91% yield", bold=True))[1][0] == ("12", "reference", "D1")
    # A yield alone, and a column of numbers, give no label.
    assert drawing_rows(caption("43% yield"))[1] == [("43", "protected", "P2")]
    assert all(cls != "reference" for _, cls, _ in drawing_rows(caption("44\n7\n77"))[1])
    assert all(cls != "reference" for _, cls, _ in drawing_rows(caption("7\n29% yield"))[1])


def two_structures(first, second):
    """Two different structures, each with a text object beside it."""
    return (drawing("@1").replace("</page></CDXML>", "")
            + drawing("@2", element="7", x=200).replace('<CDXML><page id="1">', "")
            .replace('id="3"', 'id="13"').replace('id="4"', 'id="14"').replace('id="5"', 'id="15"')
            .replace('id="7"', 'id="17"').replace('p="6 19" BoundingBox="4 14 8 20"', 'p="206 19" BoundingBox="204 14 208 20"')
            ).replace('<s face="1">@1</s>', first).replace('<s face="1">@2</s>', second)


def conflicts(tmp_path, xml):
    (tmp_path / "figure.cdxml").write_text(xml, encoding="utf-8")
    _, _, result = run_scan([tmp_path], no_chemdraw=True)
    return [i["kind"] for i in result["items"]], result


BOLD_RUN = '<s face="1">%s</s>'


def test_reagent_lines_and_legends_are_not_linked_to_the_nearest_structure(tmp_path):
    # "10 (1.0 equiv)" over two different arrows, each beside another structure: not a duplicate label.
    kinds, result = conflicts(tmp_path, two_structures(BOLD_RUN % "10" + PLAIN % " (1.0 equiv)",
                                                       BOLD_RUN % "10" + PLAIN % " (20 mol%)"))
    assert kinds == []
    assert [o["rule"] for o in result["occurrences"] if o["text"] == "10"] == ["D1", "D1"]
    # A legend with two labels under one generic structure is not "two labels on one structure".
    kinds, _ = conflicts(tmp_path, two_structures(BOLD_RUN % "5" + PLAIN % ": X=N\n" + BOLD_RUN % "6" + PLAIN % ": X=O",
                                                  BOLD_RUN % "9"))
    assert kinds == []


def test_a_label_under_two_different_structures_is_still_reported(tmp_path):
    kinds, _ = conflicts(tmp_path, two_structures(BOLD_RUN % "7", BOLD_RUN % "7"))
    assert kinds == ["duplicate_label"]
    kinds, _ = conflicts(tmp_path, two_structures(PLAIN % "7 81% yield", PLAIN % "7 40% yield"))
    assert kinds == ["duplicate_label"]


def test_queue_shows_a_drawing_column_on_one_line(tmp_path):
    (tmp_path / "figure.cdxml").write_text(two_structures(BOLD_RUN % "8", PLAIN % "7\n8\n9"), encoding="utf-8")
    run_scan([tmp_path], tmp_path / ".renumber", no_chemdraw=True)
    out = ok(tmp_path / ".renumber", "queue")
    assert "7 / «8» / 9" in out


def test_a_structure_rdkit_cannot_read_is_compared_as_drawn():
    from rc.cdxml_reader import read_cdxml
    from rc.verify_drawings import compare, unreadable

    class Checks:
        def __init__(self):
            self.failed, self.notes = [], []

        def fail(self, key, message):
            self.failed.append((key, message))

        def note(self, key, message):
            self.notes.append((key, message))

    # A sketch RDKit refuses: a carbon drawn with five bonds, as in a mechanism or transition-state drawing.
    generic = ('<fragment id="88" BoundingBox="30 0 45 10"><n id="89" p="32 5"/>'
               + "".join('<n id="%d" p="%d 5" Element="7"/><b id="%d" B="89" E="%d" Order="1"/>' % (90 + k, 34 + k, 100 + k, 90 + k)
                         for k in range(5)) + "</fragment>")
    source = drawing("7").replace("</page>", generic + "</page>")
    before = read_cdxml(source)
    assert before.warnings and sum(unreadable(before).values()) == 1

    def result(revision_xml):
        checks = Checks()
        compare(checks, "figure.cdxml", before, read_cdxml(revision_xml), [[] for _ in before.texts])
        return checks

    same = result(source.replace('id="88"', 'id="188"').replace('p="32 5"', 'p="33 5"'))   # new ID, moved atom
    assert same.failed == [] and "compared as drawn" in same.notes[0][1]
    for damaged in (source.replace('B="89" E="90" Order="1"', 'B="89" E="90" Order="2"'),
                    source.replace('<n id="91" p="35 5" Element="7"/>', '<n id="91" p="35 5" Element="8"/>')):
        assert [key for key, _ in result(damaged).failed] == ["V7"]
