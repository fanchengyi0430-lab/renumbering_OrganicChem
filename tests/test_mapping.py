from contextlib import redirect_stderr, redirect_stdout
import io
import json
from pathlib import Path
import shutil

import keycheck
from test_docx_reader import package, para, run
from test_scan_pack_a import BUILD, CACHE, PACK
import renumber
from rc import scan, store
from rc.plan import build_plan


def invoke(ws, *args):
    stdout, stderr = io.StringIO(), io.StringIO()
    with redirect_stdout(stdout), redirect_stderr(stderr):
        code = renumber.main([*args, "--workspace", str(ws)])
    return code, stdout.getvalue(), stderr.getvalue()


def ok(ws, *args):
    code, out, err = invoke(ws, *args)
    assert (code, err) == (0, ""), (out, err)
    return out


def compound(text):
    return para(run("Compound "), run(text, "<w:b/>"), run(" was isolated."))


def paper(tmp, labels=(), extra=""):
    path = tmp / "paper.docx"
    path.write_bytes(package("".join(compound(t) for t in labels) + extra))
    ws = tmp / "work"
    scan.scan([path], ws, no_chemdraw=True)
    return ws


def pack_a(tmp):
    src = tmp / "sources"
    src.mkdir()
    for path in BUILD.iterdir():
        if path.suffix in (".docx", ".cdxml"):
            shutil.copy2(path, src)
    ws = tmp / "workspace"
    scan.scan([src], ws, cdx_cache=[CACHE], no_chemdraw=True)
    return ws


def workspace_bytes(ws):
    return {p.name: p.read_bytes() for p in ws.iterdir() if p.is_file()}


def edited_pairs(ws):
    return [(e["old"], e["new"]) for e in build_plan(ws)["edits"]]


def test_m3_two_way_swap(tmp_path):
    ws = paper(tmp_path, ["7", "12"])
    out = ok(ws, "map", "--swap", "7", "12")
    assert out == "old -> new\n7 -> 12\n12 -> 7\n"
    assert edited_pairs(ws) == [("7", "12"), ("12", "7")]
    print("Two-way swap\n" + out.rstrip())


def test_m3_three_way_cycle(tmp_path):
    ws = paper(tmp_path, ["7", "9", "12"])
    out = ok(ws, "map", "--set", "7=9", "9=12", "12=7")
    assert out == "old -> new\n7 -> 9\n9 -> 12\n12 -> 7\n"
    assert edited_pairs(ws) == [("7", "9"), ("9", "12"), ("12", "7")]
    print("Three-way cycle\n" + out.rstrip())


def test_m3_full_lettered_series_pack_a(tmp_path):
    from collections import Counter
    ws = pack_a(tmp_path)
    out = ok(ws, "map", "--swap", "7", "12")
    assert out == "old -> new\n7a -> 12a\n7b -> 12b\n7c -> 12c\n12a -> 7a\n12b -> 7b\n12c -> 7c\n"
    plan = build_plan(ws)
    ranges = {(e["old"], e["new"]) for e in plan["edits"] if len(e["members_old"]) > 1}
    assert ranges == {("7a–c", "12a–c"), ("12a–c", "7a–c")}
    expected = Counter((l, e["file"]) for e in keycheck.expected(PACK)[0] if e["tag"] in {"c", "cp"}
                       for l in e["members"] or [e["text"]])
    changed = [r for r in plan["per_label"] if r["old"] != r["new"]]
    for row in changed:
        assert row["edits"] == {file: n for (l, file), n in expected.items() if l == row["old"]}
    print("Pack A series\n" + out.rstrip())
    print("Ranges: 7a–c -> 12a–c; 12a–c -> 7a–c")
    for row in changed:
        print("%s: %s" % (row["old"], ", ".join("%s=%d" % kv for kv in sorted(row["edits"].items()))))


def test_m3_collision_refused_without_writing(tmp_path):
    ws = paper(tmp_path, ["7a", "12a"])
    before = workspace_bytes(ws)
    code, out, err = invoke(ws, "map", "--set", "7a=12a")
    assert (code, out, err) == (2, "", "Refused: 7a -> 12a collides with 12a, which keeps its label. Add a row for 12a.\n")
    assert invoke(ws, "map", "--set", "7a=4a", "12a=4a") == (
        2, "", "Refused: 12a -> 4a collides with 7a -> 4a.\n")
    assert workspace_bytes(ws) == before
    print("Collision (exit 2)\n" + err.rstrip())


def test_mapping_import_version_identity_clear_and_errors(tmp_path):
    ws = paper(tmp_path, ["2", "3", "S3a"])
    csv = tmp_path / "map.csv"
    csv.write_bytes("old,new\n2,4\n3,3\n".encode("utf-8-sig"))
    assert ok(ws, "map", "--from", str(csv)) == "old -> new\n2 -> 4\n"
    data = store.read(ws, "mapping.json")
    assert data == dict(schema=1, version=1, rows=[dict(old="2", new="4")], note="")
    assert ok(ws, "map", "--set", "2=4") == ok(ws, "map", "--show")
    assert store.read(ws, "mapping.json") == data
    source = tmp_path / "table.json"
    source.write_text(json.dumps({"S3a": "T1b"}), encoding="utf-8")
    assert ok(ws, "map", "--from", str(source)) == "old -> new\n2 -> 4\nS3a -> T1b\n"
    assert ok(ws, "map", "--remove", "2") == "old -> new\nS3a -> T1b\n"
    before = workspace_bytes(ws)
    assert invoke(ws, "map", "--set", "42=43") == (2, "", "Refused: Unknown label 42 in 42 -> 43.\n")
    assert invoke(ws, "map", "--set", "2=3–4") == (
        2, "", "Refused: 2 -> 3–4: the destination must be a single compound label.\n")
    assert workspace_bytes(ws) == before
    assert ok(ws, "map", "--clear") == "old -> new\n"
    assert store.read(ws, "mapping.json")["version"] == 4
    assert (ws / "mapping.json").read_bytes() == store.json_bytes(store.read(ws, "mapping.json"))


def test_appearance_document_order_prefixes_and_unseen(tmp_path):
    ws = paper(tmp_path, ["12b", "7a", "S3", "12a", "S2"])
    (tmp_path / "z.docx").write_bytes(package(compound("4") + compound("2")))
    scan.scan([tmp_path], ws, no_chemdraw=True)
    before = workspace_bytes(ws)
    expected = "old -> new\n2 -> 3\n7a -> 2a\n12a -> 1a\n12b -> 1b\nS3 -> S1\n"
    assert ok(ws, "map", "--propose", "appearance") == expected
    assert workspace_bytes(ws) == before
    assert ok(ws, "map", "--propose", "appearance", "--write") == expected
    alternate = ok(ws, "map", "--propose", "appearance", "--file", "z.docx")
    assert alternate == "old -> new\n4 -> 1\n7a -> 3a\n12a -> 4a\n12b -> 4b\nS2 -> S1\nS3 -> S2\n"
    assert store.read(ws, "mapping.json")["version"] == 1


def test_register_ids_survive_disappearance_and_return(tmp_path):
    ws = paper(tmp_path, ["7a", "12", "7a"])
    rows = store.read(ws, "register.json")["rows"]
    assert rows == [dict(id="K001", label="7a", new_label=None, smiles=None, occurrences=2),
                    dict(id="K002", label="12", new_label=None, smiles=None, occurrences=1)]
    paper(tmp_path, ["2", "12"])
    assert [(r["label"], r["id"]) for r in store.read(ws, "register.json")["rows"]] == [("2", "K003"), ("12", "K002")]
    paper(tmp_path, ["7a", "12", "2"])
    ok(ws, "map", "--swap", "7", "S3")
    assert [(r["label"], r["id"], r["new_label"]) for r in store.read(ws, "register.json")["rows"]] == [
        ("2", "K003", None), ("7a", "K001", "S3a"), ("12", "K002", None)]
