import pytest

from test_mapping import compound, invoke, ok, package, paper, para, run, scan, store, workspace_bytes
from rc import decisions


@pytest.mark.parametrize("kind,default,allowed", [
    ("reference", "edit", {"exclude", "manual"}),
    ("protected", "exclude", {"edit"}),
    ("uncertain", "unresolved", {"edit", "exclude", "manual"}),
    ("picture", "open", {"manual", "not-relevant"}),
])
def test_decision_matrix(kind, default, allowed):
    row = {"id": "i001", "kind": kind} if kind == "picture" else {"id": "o0001", "class": kind}
    records = decisions.empty()
    assert decisions.effective(row, records) == default
    for value in ("edit", "exclude", "manual", "not-relevant"):
        records[decisions.group(row)][row["id"]] = dict(decision=value, reason="reviewed", by="author", at="now")
        if value in allowed:
            decisions.validate(row, value)
            assert decisions.effective(row, records) == value
        else:
            with pytest.raises(ValueError, match="cannot be"):
                decisions.validate(row, value)


@pytest.mark.parametrize("flag", sorted(decisions.RESTRICTED))
def test_every_restricted_flag_refuses_edit(flag):
    row = {"id": "o0002", "class": "uncertain", "flags": [flag]}
    with pytest.raises(ValueError) as err:
        decisions.validate(row, "edit")
    assert str(err.value) == "o0002 has %s; only exclude or manual is allowed in release 1." % flag
    for allowed in ("exclude", "manual"):
        decisions.validate(row, allowed)


def test_select_occurrences_items_and_batch_atomicity(tmp_path):
    ws = paper(tmp_path, ["7a–c"], para('<w:ins>' + run("7b", "<w:b/>") + '</w:ins>', run(" here.")))
    inv = store.read(ws, "occurrences.json")
    first, flagged = inv["occurrences"]
    assert [r["id"] for r in decisions.select(inv, [], "rule=R2,label=7b,story=body,file=paper.docx,class=reference")] == [first["id"]]
    assert [r["id"] for r in decisions.select(inv, [], "flag=tracked_insert")] == [flagged["id"]]
    assert [r["id"] for r in decisions.select(inv, [], "kind=tracked_changes")] == ["i001"]
    assert ok(ws, "decide", "--where", "label=7b", "--as", "manual", "--by", "agent", "--reason", "Check in Word") == (
        "Selected 2: o0001, o0002\nDecisions changed: 2\n")
    ok(ws, "decide", "--where", "kind=tracked_changes", "--as", "not-relevant", "--by", "author", "--reason", "Reviewed")
    saved = store.read(ws, "decisions.json")
    assert set(saved["occurrences"][first["id"]]) == {"decision", "reason", "by", "at"}
    before = workspace_bytes(ws)
    assert invoke(ws, "decide", first["id"], "i001", "--as", "exclude", "--by", "agent", "--reason", "skip")[0] == 2
    assert invoke(ws, "decide", flagged["id"], "--as", "edit", "--by", "author", "--reason", "change")[2] == (
        "Refused: o0002 has tracked_insert; only exclude or manual is allowed in release 1.\n")
    assert invoke(ws, "decide", first["id"], "--as", "exclude")[2] == "Refused: --reason and --by are required for a decision.\n"
    assert workspace_bytes(ws) == before
    assert ok(ws, "decide", first["id"], "--clear") == "Selected 1: o0001\nDecisions changed: 1\n"
    assert store.read(ws, "decisions.json")["items"] == saved["items"]


def test_wide_selection_requires_yes(tmp_path):
    ws = paper(tmp_path, ["7"] * 26)
    before = workspace_bytes(ws)
    args = ("decide", "--where", "class=reference", "--as", "manual", "--by", "agent", "--reason", "Check these")
    code, out, err = invoke(ws, *args)
    assert code == 2 and out.startswith("Selected 26: o0001, o0002") and "repeat with --yes" in err
    assert workspace_bytes(ws) == before
    assert ok(ws, *args, "--yes") == out + "Decisions changed: 26\n"


def test_rescan_rekeys_drops_and_preserves_decision_history(tmp_path, capsys):
    ws = paper(tmp_path, ["7", "12"])
    ok(ws, "decide", "o0001", "o0002", "--as", "exclude", "--by", "agent", "--reason", "Reviewed")
    before = store.read(ws, "decisions.json")["occurrences"]
    (tmp_path / "a.docx").write_bytes(package(compound("3")))
    (tmp_path / "paper.docx").write_bytes(package(compound("7") + compound("13")))
    scan.scan([tmp_path], ws, no_chemdraw=True)
    assert capsys.readouterr().out == ("Re-keyed decision o0001 -> o0002.\n"
                                       "Dropped decision o0002: no unique match after rescan.\n")
    assert store.read(ws, "decisions.json")["occurrences"] == {"o0002": before["o0001"]}


def test_matching_review_survives_rule_change_and_respects_new_flags(tmp_path, capsys):
    plain = para(run("Compound 7 was isolated."))
    ws = paper(tmp_path, ["7"], plain)
    ok(ws, "decide", "o0002", "--as", "edit", "--by", "author", "--reason", "Confirmed in the source")
    record = store.read(ws, "decisions.json")
    paper(tmp_path, ["7", "7"])
    assert store.read(ws, "decisions.json") == record
    assert store.read(ws, "occurrences.json")["occurrences"][1]["class"] == "reference"
    inserted = para(run("Compound "), '<w:ins>' + run("7", "<w:b/>") + '</w:ins>', run(" was isolated."))
    paper(tmp_path, ["7"], inserted)
    assert capsys.readouterr().out == "Dropped decision o0002: o0002 has tracked_insert; only exclude or manual is allowed in release 1.\n"
    assert store.read(ws, "decisions.json") == decisions.empty()
