import csv
from collections import Counter

from lxml import html
import pytest

from test_cdxml_reader import drawing
from test_docx_reader import package, para, read_docx, run
from test_mapping import build_plan, invoke, ok, paper, store
from rc import classify
from rc.cdxml_reader import read_cdxml
from rc.labels import Format, collapse, expand, tokens
from rc.scan import Inventory
from rc.verify_drawings import structure_labels


BOLD = "<w:b/>"
SUP = '<w:vertAlign w:val="superscript"/>'
SUB = '<w:vertAlign w:val="subscript"/>'


def candidates(*runs):
    passage, = read_docx(package(para(*runs))).passages
    return Inventory().candidates("paper.docx", passage)


def document_rule(c, labels):
    return classify.document_class(c, labels, labels, bool(labels), classify.protection(c))


@pytest.mark.parametrize("runs,expected", [
    ([run("the known amine "), run("4", BOLD), run("7", SUP), run(" in one step")],
     [("4", 16, 17, Format(bold=True), "R1"), ("7", 17, 18, Format(superscript=True), "P1")]),
    ([run("12a", BOLD), run("b", SUP), run(" was")], [("12a", 0, 3, Format(bold=True), "R1")]),
    ([run("K"), run("2", SUB), run("CO"), run("3", SUB)],
     [("2", 1, 2, Format(subscript=True), "P1"), ("3", 4, 5, Format(subscript=True), "P1")]),
    ([run("10"), run("−3", SUP), run(" M")],
     [("10", 0, 2, Format(), "U2"), ("3", 3, 4, Format(superscript=True), "P1")]),
    ([run("7", BOLD), run("a", BOLD), run(" reacted")], [("7a", 0, 2, Format(bold=True), "R1")]),
])
def test_word_alignment_tokens(runs, expected):
    drawn = {"2", "3", "4", "7", "7a", "10", "12a"}
    result = []
    for c in candidates(*runs):
        fmt = Format(**{key: c.format[key] for key in ("bold", "italic", "superscript", "subscript")})
        result.append((c.token.text, c.token.start, c.token.end, fmt, document_rule(c, drawn)[1]))
    assert result == expected


def test_citation_on_prose_and_on_a_compound():
    body = para(run("Earlier work"), run("7", SUP), run(" identified "), run("12a", BOLD), run("7", SUP))
    doc = read_docx(package(body))
    inv = Inventory()
    inv.drawn.update(("7", "12a"))
    inv.drawings.append({})
    assert [(c.token.text, document_rule(c, inv.drawn)[1]) for c in inv.candidates("paper.docx", doc.passages[0])] == [
        ("7", "P1"), ("12a", "R1"), ("7", "P1")]
    inv.text([("paper.docx", doc)])
    assert [(o["text"], o["rule"]) for o in inv.occurrences] == [("12a", "R1"), ("7", "P1")]


def test_deletion_uses_aligned_tokens():
    doc = read_docx(package(para("<w:del>" + run("amine ") + run("4", BOLD) + run("7", SUP) + "</w:del>")))
    inv = Inventory()
    inv.document("paper.docx", doc, [])
    assert [i["detail"] for i in inv.items if i["kind"] == "tracked_deletion"] == ['Deleted text "amine 47" contains 4.']


def test_drawing_face_bits_and_verification_use_the_same_boundaries():
    styles = ('<s face="1">4</s><s face="64">7</s><s face="32">2</s><s> </s>'
              '<s face="1">1</s><s face="64"></s><s face="97">2</s><s face="17">a</s>')
    d = read_cdxml(drawing("4").replace('<s face="1">4</s>', styles))
    p, = d.texts
    assert [(s.format.superscript, s.format.subscript) for s in p.segments] == [
        (False, False), (True, False), (False, True), (False, False),
        (False, False), (True, False), (False, False), (False, False)]
    assert [(c.token.text, c.token.start, c.token.end, classify.drawing_class(c)[1])
            for c in Inventory().candidates("drawing.cdxml", p)] == [
                ("4", 0, 1, "D1"), ("7", 1, 2, "P1"), ("2", 2, 3, "P1"), ("12a", 4, 7, "D1")]
    assert structure_labels(d.structures, d.texts) == Counter({("O", ("12a", "4")): 1})


@pytest.mark.parametrize("sentence,drawn,expected", [
    ("4: 4-(Cyclohexylmethyl)morpholine. From 2 and 1.", {"1", "2", "4"},
     [("4", "U2"), ("4", "P4"), ("2", "U2"), ("1", "U2")]),
    ("13: 1-[2-(Benzyloxy)ethyl]piperidine", {"1", "2", "13"},
     [("13", "U2"), ("1", "P4"), ("2", "P4")]),
    ("2,6-di-tert-butylphenol", {"2", "6"}, [("2", "P4"), ("6", "P4")]),
    ("4: 4-(Cyclohexylmethyl)morpholine. Code 2.", {"2", "4"}, [("4", "U2"), ("4", "P4"), ("2", "U2")]),
])
def test_locants_in_fully_bold_names(sentence, drawn, expected):
    # Lead's amendment: where the whole paragraph is bold, bold says nothing. The locants are
    # protected and every label is queued; no rule turns one into a reference.
    assert [(c.token.text, document_rule(c, drawn)[1]) for c in candidates(run(sentence, BOLD))] == expected


def test_locants_in_a_bold_heading_followed_by_plain_text():
    # The usual form in an SI: a bold heading, then plain text with bold labels.
    runs = (run("4: 4-(Cyclohexylmethyl)morpholine.", BOLD), run(" From "), run("2", BOLD), run(" (1.46 g) and "),
            run("1", BOLD), run(" by the general procedure."))
    assert [(c.token.text, document_rule(c, {"1", "2", "4"})[1]) for c in candidates(*runs)] == [
        ("4", "R1"), ("4", "P4"), ("2", "R1"), ("1", "R1")]


@pytest.mark.parametrize("sentence,expected", [
    ("9:1 hexanes/EtOAc", [("9", "P11"), ("1", "P11")]),
    (">99:1 er", [("99", "P11"), ("1", "P11")]),
    ("98:2", [("98", "P11"), ("2", "P11")]),
    ("H-1, C-7, N-3 and Cl-4", [("1", "P12"), ("7", "P12"), ("3", "P12"), ("4", "P12")]),
    ("9 mmHg, 2 Torr, 3 mbar, 7 rpm", [("9", "P2"), ("2", "P2"), ("3", "P2"), ("7", "P2")]),
    ("3a:1 and 2:3b", [("3a", "U2"), ("1", "U2"), ("2", "U2"), ("3b", "U2")]),
])
def test_plain_measurements(sentence, expected):
    known = {label for label, _ in expected}
    assert [(c.token.text, document_rule(c, known)[1]) for c in candidates(run(sentence))] == expected


def test_atom_positions_and_stereo_prefixes():
    for text in ("ent-9", "(S)-9", "Ph-9"):
        c, = candidates(run(text))
        assert c.flags == {"prefixed"} and document_rule(c, {"9"})[:2] == ("uncertain", "U2")
    c, = candidates(run("Observed H-"), run("1", BOLD))
    assert c.flags == {"prefixed"} and document_rule(c, {"1"})[:2] == ("uncertain", "U3")


def test_new_measurements_preserve_bold_rules():
    cs = candidates(run("Compared "), run("3a:3b and 9:1", BOLD), run(" in solution."))
    assert [(c.token.text, document_rule(c, {"3a", "3b", "9", "1"})[1]) for c in cs] == [
        ("3a", "R1"), ("3b", "R1"), ("9", "R1"), ("1", "R1")]
    for unit in ("mmHg", "Torr", "mbar", "rpm"):
        c, = candidates(run("Measured "), run("7", BOLD), run(" " + unit))
        assert document_rule(c, {"7"})[:2] == ("reference", "R1")
    mixed, plain = candidates(run("Ratio "), run("9", BOLD), run("8:2"))
    assert mixed.format["mixed"] and document_rule(mixed, {"98", "2"})[1] == "U2"
    assert document_rule(plain, {"98", "2"})[1] == "P11"


@pytest.mark.parametrize("text,expected", [
    ("3a,b", [("3a,b", ["3a", "3b"])]),
    ("3a,b,d", [("3a,b,d", ["3a", "3b", "3d"])]),
    ("TS12a,c,d", [("TS12a,c,d", ["TS12a", "TS12c", "TS12d"])]),
    ("3a, b", [("3a", [])]), ("3a,3b", [("3a", []), ("3b", [])]),
    ("1,4-dioxane", [("1", []), ("4", [])]), ("1,234", []),
])
def test_shorthand_grammar(text, expected):
    found = list(tokens(text))
    assert [(t.text, t.members) for t in found] == expected
    assert all(text[t.start:t.end] == t.text and t.members == expand(t.text) for t in found)


@pytest.mark.parametrize("text,base", [
    ("3a/b", "3a"), ("7′", "7"), ("4·HCl", "4"), ("10a-d2", "10a"), ("10a‑d2", "10a"),
    ("4,c", "4"), ("3a,b/c", "3a,b"),
])
def test_unparsed_suffixes_are_reviewed_in_text_and_captions(text, base):
    for props in ("", BOLD):
        doc = read_docx(package(para(run("Found "), run(text, props))))
        inv = Inventory()
        inv.text([("paper.docx", doc)])
        o, = inv.occurrences
        assert (o["text"], o["class"], o["rule"], o["flags"]) == (base, "uncertain", "U3", ["suffixed"])
        assert [(i["kind"], i["where"]["start"], i["where"]["end"]) for i in inv.items] == (
            [("unparsed_label", 6, 6 + len(text))] if props else [])
    inv = Inventory()
    inv.drawing("scheme.cdxml", {"kind": "cdxml"}, drawing(text))
    o, = inv.occurrences
    assert (o["text"], o["class"], o["rule"], o["flags"]) == (base, "uncertain", "U3", ["suffixed"])
    assert not inv.drawn


@pytest.mark.parametrize("rows,expected,note,kept", [
    (["3a=10a", "3b=10b"], "10a,b", "", 1),
    (["3a=5", "3b=10b"], "5 and 10b", "shorthand became a list", 1),
    (["3a=5", "3b=6"], "5–6", "shorthand became a list", 1),
    (["8=9"], None, None, 3),
])
def test_shorthand_plan(tmp_path, rows, expected, note, kept):
    ws = paper(tmp_path, ["3a", "3b", "8"], para(run("only "), run("3a,b", BOLD), run(" are useful")))
    ok(ws, "map", "--set", *rows)
    plan = build_plan(ws)
    assert plan["kept"] == kept and plan["unresolved"] == []
    assert [(e["new"], e["note"]) for e in plan["edits"] if e["old"] == "3a,b"] == (
        [(expected, note)] if expected else [])


def test_shorthand_keeps_letter_order_and_numbering_scopes():
    assert collapse(["S12d", "S12a", "S12c"], like="3a,b,d") == [dict(text="S12a,c,d", label=True)]
    assert collapse(["L12a", "S12b"], like="3a,b") == [
        dict(text="L12a", label=True), dict(text=" and ", label=False), dict(text="S12b", label=True)]


def scheme(labels, cited=None):
    """Distinct structures with room for longer captions during offline verification."""
    elements = (6, 7, 8, 9, 14, 15, 16, 17, 35, 53, 5, 11)
    parts = ['<CDXML><page id="1" BoundingBox="0 0 1600 100">']
    for i, label in enumerate(labels):
        x, fid = 10 + 100 * i, 10 + 3 * i
        parts.append(f'<fragment id="{fid}" BoundingBox="{x} 10 {x+20} 22">'
                     f'<n id="{fid+1}" Element="{elements[i]}" p="{x+10} 15"/></fragment>')
        styles = f'<s face="1">{label}</s>'
        if label == cited:
            styles += '<s face="64">7</s>'
        parts.append(f'<t id="{fid+2}" BoundingBox="{x} 28 {x+12} 38">{styles}</t>')
    return "".join(parts) + "</page></CDXML>"


FAMILY = ["3a", "3b", "3c", "3d"]
OTHER = ["10a", "10b", "10c"]
TO_ELEVEN = ["3a=11a", "3b=11b", "3c=11c", "3d=11d"]


@pytest.mark.parametrize("mapping,expected,note", [
    (["--swap", "3", "10"], "10", ""),
    (["--set", *TO_ELEVEN], "11", ""),
    (["--set", "3a=10d"], "3b–d and 10d", "family number became a list"),
    (["--set", "3d=14"], "3a–c and 14", "family number became a list"),
    (["--set", "10a=12a"], None, None),
    (["--set", *TO_ELEVEN, "10a=11e"], "11a–d", "family number became a list"),
])
def test_exact_family_after_simultaneous_mapping(tmp_path, mapping, expected, note):
    source = tmp_path / "paper.docx"
    source.write_bytes(package(para(run("aldehydes "), run("3", BOLD)) + para(run("aldehydes 3"))))
    (tmp_path / "scheme.cdxml").write_text(scheme(FAMILY + OTHER), encoding="utf-8")
    ws = tmp_path / "work"
    ok(ws, "scan", str(tmp_path), "--no-chemdraw")
    inventory = store.read(ws, "occurrences.json")
    assert inventory["labels"] == dict(from_drawings=FAMILY + OTHER, from_text=FAMILY, universe=FAMILY + OTHER)
    o, = [o for o in inventory["occurrences"] if o["file"] == source.name]
    assert (o["text"], o["class"], o["rule"], o["members"], o["reason"]) == (
        "3", "reference", "R3", FAMILY, "family number: 3a, 3b, 3c and 3d are drawn")
    ok(ws, "map", *mapping)
    if mapping[0] == "--swap":
        assert store.read(ws, "mapping.json")["rows"] == [
            dict(old=a, new=b) for a, b in zip(FAMILY + OTHER, ["10a", "10b", "10c", "10d", "3a", "3b", "3c"])]
    plan = build_plan(ws)
    assert [(e["new"], e["note"]) for e in plan["edits"] if e["occurrence"] == o["id"]] == (
        [(expected, note)] if expected else [])
    if expected is None:
        assert plan["kept"] == 7


def test_family_scope_explicit_label_protection_and_flags():
    known = {"S3a", "S3c", "3a", "S30a"}
    def check(runs, drawn):
        c, = candidates(*runs)
        decision = document_rule(c, drawn)
        return decision[:2], c.token.members, c.flags
    mention = [run("aldehydes "), run("S3", BOLD)]
    assert check(mention, known) == (("reference", "R3"), ["S3a", "S3c"], set())
    assert check(mention, known | {"S3"}) == (("reference", "R1"), [], set())
    assert check([run("Scheme "), run("S3", BOLD)], known) == (("protected", "P3"), [], set())
    assert check([run("ent-"), run("S3", BOLD)], known) == (("uncertain", "U3"), ["S3a", "S3c"], {"prefixed"})
    assert check([run("aldehydes "), run("S3", BOLD + "<w:vanish/>")], known) == (
        ("uncertain", "U3"), ["S3a", "S3c"], {"hidden"})


@pytest.mark.parametrize("extra_row,expected", [("8=11e", "11a–d"), ("8=11", "11a–d")])
def test_text_only_label_also_counts_in_destination_family(tmp_path, extra_row, expected):
    source = tmp_path / "paper.docx"
    source.write_bytes(package(para(run("aldehydes "), run("3", BOLD)) + para(run("isolate "), run("8", BOLD))))
    (tmp_path / "scheme.cdxml").write_text(scheme(FAMILY), encoding="utf-8")
    ws = tmp_path / "work"
    ok(ws, "scan", str(tmp_path), "--no-chemdraw")
    ok(ws, "map", "--set", *TO_ELEVEN, extra_row)
    plan = build_plan(ws)
    edit, = [e for e in plan["edits"] if e["old"] == "3"]
    assert (edit["new"], edit["note"]) == (expected, "family number became a list")
    assert len(plan["unresolved"]) == 1  # The undrawn 8 still needs its own decision.


def test_all_five_amendments_through_revision(tmp_path):
    body = para(run("the known amine "), run("4", BOLD), run("7", SUP), run(" in one step."))
    body += para(run("4: 4-(Cyclohexylmethyl)morpholine.", BOLD), run(" From "), run("2", BOLD), run(" and "),
                 run("1", BOLD), run("."))
    measurements = "Eluted at 7:1 hexanes/EtOAc, 2 Torr and 4 rpm. H-1 and C-7."
    body += para(run(measurements)) + para(run("only "), run("3a,b", BOLD), run(" are useful."))
    body += para(run("aldehydes "), run("3", BOLD)) + para(run("aldehydes 3"))
    docx, cdxml = tmp_path / "paper.docx", tmp_path / "scheme.cdxml"
    docx.write_bytes(package(body))
    labels = ["1", "2", "4", "7"] + FAMILY + OTHER
    cdxml.write_text(scheme(labels, cited="4"), encoding="utf-8")
    originals = {p: p.read_bytes() for p in (docx, cdxml)}
    ws = tmp_path / "workspace"
    ok(ws, "scan", str(tmp_path), "--no-chemdraw")
    inv = store.read(ws, "occurrences.json")
    assert inv["items"] == []
    assert [(o["text"], o["rule"]) for o in inv["occurrences"] if o["file"] == docx.name] == [
        ("4", "R1"), ("7", "P1"), ("4", "R1"), ("4", "P4"), ("2", "R1"), ("1", "R1"),
        ("7", "P11"), ("1", "P11"), ("2", "P2"), ("4", "P2"), ("1", "P12"), ("7", "P12"),
        ("3a,b", "R1"), ("3", "R3")]
    ok(ws, "map", "--set", "1=11", "2=12", "4=14", "7=17", "3a=10d")
    ok(ws, "preview")
    plan = store.read(ws, "plan.json")
    assert plan["unresolved"] == plan["manual"] == []
    fallbacks = {"3a,b": ("3b and 10d", "shorthand became a list"), "3": ("3b–d and 10d", "family number became a list")}
    preview = html.fromstring((ws / "preview.html").read_text(encoding="utf-8"))
    with (ws / "changes.csv").open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    markdown = (ws / "changes.md").read_text(encoding="utf-8")
    for old, (new, note) in fallbacks.items():
        article, = preview.xpath("//article[.//del = $old]", old=old)
        assert article.xpath(".//ins")[0].text_content() == new and note in article.text_content()
        assert [(r["new"], r["note"]) for r in rows if r["old"] == old] == [(new, note)]
        assert any(old in line and new in line and note in line for line in markdown.splitlines())
    ok(ws, "approve", "--by", "Fixture reviewer", "--statement", "I reviewed these test edits.")
    ok(ws, "apply", "--no-word")
    code, output, err = invoke(ws, "verify", "--no-word")
    assert code == 2 and "not complete" in output and err == ""
    revised = tmp_path / ("renumbered-" + plan["plan_sha256"][:8])
    checks = store.read(revised / "record", "verification.json")["checks"]
    assert {k: v["status"] for k, v in checks.items()} == {
        f"V{i}": "skipped" if i in (8, 9) else "passed" for i in range(1, 12)}
    passages = read_docx(revised / docx.name).passages
    assert [p.text for p in passages] == [
        "the known amine 147 in one step.", "14: 4-(Cyclohexylmethyl)morpholine. From 12 and 11.",
        measurements, "only 3b and 10d are useful.", "aldehydes 3b–d and 10d", "aldehydes 3"]
    assert [(s.node.text, s.format) for s in passages[0].segments[1:3]] == [
        ("14", Format(bold=True)), ("7", Format(superscript=True))]
    captions = read_cdxml((revised / cdxml.name).read_bytes()).texts
    assert [p.text for p in captions] == ["11", "12", "147", "17", "10d", "3b", "3c", "3d", "10a", "10b", "10c"]
    assert [(s.node.text, s.format) for s in captions[2].segments] == [
        ("14", Format(bold=True)), ("7", Format(superscript=True))]
    assert all(p.read_bytes() == raw for p, raw in originals.items())
