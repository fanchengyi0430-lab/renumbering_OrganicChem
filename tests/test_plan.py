from collections import Counter
from copy import deepcopy

from lxml import html
import pytest

from test_mapping import build_plan, ok, pack_a, paper, para, run, store
from rc.labels import expand
from rc.mapping import document_order


def rendered(ws, source, expected):
    plan = build_plan(ws)
    edits = [e for e in plan["edits"] if e["old"] == source]
    assert edits and {e["new"] for e in edits} == {expected}
    ok(ws, "preview")
    tree = html.fromstring((ws / "preview.html").read_bytes(), parser=html.HTMLParser(encoding="utf-8"))
    live = [n.getnext().text_content() for n in tree.xpath("//del") if n.text_content() == source]
    assert live == [expected] * len(edits)
    for e in edits:
        actual = [l for p in e["new_parts"] if p["label"] for l in expand(p["text"]) or [p["text"]]]
        assert Counter(actual) == Counter(e["members_new"])
    return edits


def test_m3_expand_before_mapping(tmp_path):
    ws = paper(tmp_path, ["7–9"])
    ok(ws, "map", "--set", "7=11", "9=4")
    e, = rendered(ws, "7–9", "4, 8 and 11")
    assert e["members_old"] == ["7", "8", "9"] and e["members_new"] == ["11", "8", "4"]
    print("Range expansion: 7–9 -> [7, 8, 9] -> [11, 8, 4] -> " + e["new"])


def test_m3_split_range_in_preview(tmp_path):
    ws = pack_a(tmp_path)
    ok(ws, "map", "--set", "7a=4a", "7b=4c", "7c=9b")
    edits = rendered(ws, "7a–c", "4a, 4c and 9b")
    for e in edits:
        assert e["note"] == "range became a list"
        assert e["new_parts"] == [dict(text=t, label=b) for t, b in
                                  [("4a", True), (", ", False), ("4c", True), (" and ", False), ("9b", True)]]
    print("Pack A preview: 7a–c -> " + edits[0]["new"] + " (" + edits[0]["note"] + ")")


def test_m3_consecutive_range_in_preview(tmp_path):
    ws = paper(tmp_path, ["7a–c"])
    ok(ws, "map", "--set", "7a=4a", "7b=4b", "7c=4c")
    e, = rendered(ws, "7a–c", "4a–c")
    assert e["note"] == "" and e["new_parts"] == [dict(text="4a–c", label=True)]
    print("Consecutive range preview: 7a–c -> " + e["new"])


def test_plan_hash_input_bytes_determinism_and_partition(tmp_path):
    ws = paper(tmp_path, ["7", "12", "15"], para(run("Compound 7 reacted.")))
    ok(ws, "map", "--set", "7=4")
    ok(ws, "decide", "o0003", "--as", "manual", "--by", "author", "--reason", "Update the original")
    p = build_plan(ws)
    assert p == build_plan(ws)
    for key in ("manifest", "occurrences", "mapping", "decisions"):
        assert p["inputs"][key + "_sha256"] == store.digest((ws / (key + ".json")).read_bytes())
    assert p["sources"] == [dict(file="paper.docx", sha256=store.digest((tmp_path / "paper.docx").read_bytes()))]
    assert ([e["occurrence"] for e in p["edits"]], p["kept"], [e["id"] for e in p["manual"]],
            [e["id"] for e in p["unresolved"]]) == (["o0001"], 1, ["o0003"], ["o0004"])
    assert p["manual"][0]["reason"] == "Update the original" and 'update "15" by hand' in p["manual"][0]["detail"]
    assert p.pop("plan_sha256") == store.digest(store.json_bytes(p))
    ok(ws, "preview")
    first = (ws / "plan.json").read_bytes()
    ok(ws, "preview")
    assert first == (ws / "plan.json").read_bytes() == store.json_bytes(build_plan(ws))


def test_overlap_refused_even_when_occurrence_would_be_kept(tmp_path):
    ws = paper(tmp_path, ["7"])
    inventory = store.read(ws, "occurrences.json")
    dup = deepcopy(inventory["occurrences"][0])
    dup.update(id="o0002", **{"class": "protected"})
    inventory["occurrences"].append(dup)
    (ws / "occurrences.json").write_bytes(store.json_bytes(inventory))
    with pytest.raises(ValueError) as err:
        build_plan(ws)
    assert str(err.value) == "Overlapping occurrences o0001 and o0002 in paper.docx."


def test_document_order_includes_tables_drawings_then_notes():
    def occurrence(rid, index, kind, story, part, start=0, **extra):
        where = dict(kind=kind, para=index, story=story, **extra)
        where["host_part" if kind == "embedded" else "part"] = part
        return dict(file="paper.docx", where=where, start=start, id=rid)
    main = "word/article.xml"
    rows = [occurrence("drawing", 2, "embedded", "", main, object=1, text_id="15"),
            occurrence("body2", 3, "docx", "body", main, start=12),
            occurrence("note", 0, "docx", "footnote", "word/notes.xml"),
            occurrence("table", 1, "docx", "table", main, table=1, row=2, col=1),
            occurrence("body1", 3, "docx", "body", main, start=4)]
    assert [r["id"] for r in document_order(rows)] == ["table", "drawing", "body1", "body2", "note"]


def test_distinct_unnumbered_drawing_texts_have_distinct_passages(tmp_path):
    from rc import scan
    path = tmp_path / "drawing.cdxml"
    path.write_bytes(b"<CDXML><page><t><s>7</s></t><t><s>7</s></t></page></CDXML>")
    ws, _, _ = scan.scan([path], no_chemdraw=True)
    ok(ws, "map", "--set", "7=4")
    plan = build_plan(ws)
    assert [(e["where"]["text_index"], e["new"]) for e in plan["edits"]] == [(1, "4"), (2, "4")]
