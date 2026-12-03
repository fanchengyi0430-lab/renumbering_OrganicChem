import csv
import io
from pathlib import Path

from lxml import html
import pytest

from test_mapping import invoke, ok, pack_a, paper, para, run, scan, store, workspace_bytes
from test_scan_pack_a import cli
from rc import approval
from rc.plan import build_plan
from rc.preview import location


APPROVE = ("approve", "--by", "Ada", "--statement", "I reviewed these changes.")


def test_m3_unresolved_blocks_approval_until_review(tmp_path):
    ws = paper(tmp_path, ["7"], para(run("Compound 7 recurred.")))
    ok(ws, "map", "--set", "7=4")
    ok(ws, "preview")
    before = workspace_bytes(ws)
    code, out, err = invoke(ws, *APPROVE)
    assert (code, out, err) == (2, "", "Refused: Unresolved: o0002 in paper.docx, '7': Known label without "
                                "distinguishing bold formatting. It follows 'Compound'.\n")
    assert workspace_bytes(ws) == before
    ok(ws, "decide", "o0002", "--as", "edit", "--by", "author", "--reason", "Names the isolated compound")
    assert invoke(ws, *APPROVE) == (2, "", "Refused: Preview is stale; run preview again.\n")
    ok(ws, "preview")
    p = build_plan(ws)
    assert ok(ws, *APPROVE) == "Approved plan %s by Ada.\n" % p["plan_sha256"]
    assert approval.check(ws) == (True, [])
    record = store.read(ws, "approval.json")
    assert record.pop("at")
    assert record == dict(schema=1, plan_sha256=p["plan_sha256"], inputs=p["inputs"], sources=p["sources"],
                          approved_by="Ada", statement="I reviewed these changes.")
    print("Unresolved approval (exit 2)\n" + err.rstrip())
    print("After decide and a fresh preview: 2 edits; approval valid.")


def test_m3_new_decision_rebuilds_preview_and_voids_approval(tmp_path):
    ws = paper(tmp_path, ["7", "7"])
    ok(ws, "map", "--set", "7=4")
    ok(ws, "preview")
    original = store.read(ws, "plan.json")
    ok(ws, *APPROVE)
    out = ok(ws, "decide", "o0002", "--as", "exclude", "--by", "author", "--reason", "An equation index")
    assert out == ("Selected 1: o0002\nApproval voided by decide; saved as approval.void.json.\n"
                   "Decisions changed: 1\n")
    assert approval.check(ws) == (False, ["No current approval.json."])
    void = store.read(ws, "approval.void.json")
    assert void["voided_by"] == "decide" and void["voided_at"] and void["plan_sha256"] == original["plan_sha256"]
    assert invoke(ws, *APPROVE) == (2, "", "Refused: Preview is stale; run preview again.\n")
    ok(ws, "preview")
    updated = store.read(ws, "plan.json")
    assert len(original["edits"]) == 2 and [e["occurrence"] for e in updated["edits"]] == ["o0001"]
    assert original["plan_sha256"] != updated["plan_sha256"]
    assert [i for i in updated["inputs"] if updated["inputs"][i] != original["inputs"][i]] == ["decisions_sha256"]
    print("Changed decision\n" + out.rstrip())
    print("Approval check: No current approval.json.\nRebuilt preview: 2 edits -> 1 edit; plan hash changed.")


@pytest.mark.parametrize("command", ["map", "scan"])
def test_other_mutations_void_approval_and_noops_do_not(tmp_path, command, capsys):
    ws = paper(tmp_path, ["7", "12"])
    ok(ws, "map", "--swap", "7", "12")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    before = workspace_bytes(ws)
    ok(ws, "map", "--show")
    ok(ws, "map", "--set", "7=12")
    ok(ws, "map", "--propose", "appearance")
    ok(ws, "decide", "o0001", "--clear")
    assert workspace_bytes(ws) == before
    if command == "map":
        out = ok(ws, "map", "--clear")
    else:
        scan.scan([tmp_path / "paper.docx"], ws, no_chemdraw=True)
        out = capsys.readouterr().out
    assert "Approval voided by %s; saved as approval.void.json." % command in out
    assert store.read(ws, "approval.void.json")["voided_by"] == command
    assert approval.check(ws) == (False, ["No current approval.json."])


def test_source_change_blocks_approval_and_check_without_writing(tmp_path):
    ws = paper(tmp_path, ["7"])
    ok(ws, "map", "--set", "7=4")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    before = workspace_bytes(ws)
    with (tmp_path / "paper.docx").open("ab") as f:
        f.write(b"X")
    assert invoke(ws, *APPROVE) == (2, "", "Refused: Source changed or is missing: paper.docx; scan again.\n")
    assert approval.check(ws) == (False, ["Source changed or is missing: paper.docx; scan again."])
    state = ok(ws, "status")
    assert "paper.docx: changed or missing" in state and "Preview: stale\nApproval: invalid" in state
    assert workspace_bytes(ws) == before


def test_no_mapping_no_preview_zero_edits_tampered_preview(tmp_path):
    ws = paper(tmp_path, ["7"])
    before = workspace_bytes(ws)
    assert invoke(ws, "preview") == (2, "", "Refused: There is no mapping; add a mapping row before preview.\n")
    assert invoke(ws, *APPROVE) == (2, "", "Refused: No plan.json; run preview.\nThe plan has zero edits.\n")
    assert workspace_bytes(ws) == before
    ok(ws, "map", "--set", "7=4")
    ok(ws, "decide", "o0001", "--as", "exclude", "--by", "author", "--reason", "An index")
    ok(ws, "preview")
    assert invoke(ws, *APPROVE) == (2, "", "Refused: The plan has zero edits.\n")
    ok(ws, "decide", "o0001", "--clear")
    ok(ws, "preview")
    tampered = store.read(ws, "plan.json")
    tampered["edits"][0]["new"] = "other"
    (ws / "plan.json").write_bytes(store.json_bytes(tampered))
    assert invoke(ws, *APPROVE) == (2, "", "Refused: Preview is stale; run preview again.\n")
    assert not (ws / "approval.json").exists()


def test_preview_html_csv_md_formatting_and_escaping(tmp_path):
    unsafe = '&lt;script&gt;5&lt;/script&gt; &amp; a|b '
    ws = paper(tmp_path, extra=para(run("x" * 90 + unsafe), run("7a–c", "<w:b/>"), run(" " + "y" * 90))
               + para(run("Compound 7a? " + unsafe)) + para(run("Compound "), run("7b", "<w:b/>"), run(".")))
    ok(ws, "map", "--set", "7a=4a", "7b=4c", "7c=9b")
    ok(ws, "decide", "o0003", "--as", "manual", "--by", "author", "--reason", "<verify> in notes")
    ok(ws, "preview")
    source = (ws / "preview.html").read_text("utf-8")
    assert "http://" not in source and "https://" not in source and "<script>" not in source
    tree = html.fromstring(source)
    assert tree.xpath("//h2/text()") == ["Unresolved", "Mapping", "Edits", "Left for the author",
                                         "Not changed on purpose", "Source files"]
    assert "Not ready: 1 unresolved references, 0 open items" in tree.text_content()
    assert tree.xpath("//mark/text()") == ["7a"]
    assert tree.xpath("//article//code/text()") == [
        'decide o0002 --as %s --reason "…" --by agent|author' % choice for choice in ("edit", "exclude")]
    assert tree.xpath("//del/b/text()") == ["7a–c"] and tree.xpath("//ins/b/text()") == ["4a", "4c", "9b"]
    assert tree.xpath("//ins/text()") == [", ", " and "]
    assert tree.xpath("//del/parent::p")[0].text_content().startswith("x" * 90) and "y" * 90 + "</p>" in source
    assert "<verify> in notes" in tree.text_content() and 'update "7b" by hand' in tree.text_content()
    b = (ws / "changes.csv").read_bytes()
    assert b.startswith(b"\xef\xbb\xbf")
    rows = list(csv.reader(io.StringIO(b.decode("utf-8-sig"))))
    assert rows[0] == ["file", "location", "old", "new", "context"]
    assert rows[1] == ["paper.docx", "body, paragraph 1", "7a–c", "4a, 4c and 9b",
                       "x"*90 + "<script>5</script> & a|b 7a–c " + "y"*90]
    markdown = (ws / "changes.md").read_text("utf-8")
    assert r"a\|b" in markdown and "&lt;script&gt;" in markdown


def test_pack_a_html_self_contained_drawings_and_real_cli(tmp_path):
    ws = pack_a(tmp_path)
    assert cli("map", "--workspace", ws, "--swap", "7", "12").returncode == 0
    assert cli("preview", "--workspace", ws).returncode == 0
    src = (ws / "preview.html").read_text("utf-8")
    assert "http://" not in src and "https://" not in src
    tree = html.fromstring(src)
    plan = store.read(ws, "plan.json")
    assert len(tree.xpath("//svg")) == 6
    assert all(svg.xpath(".//path") for svg in tree.xpath("//svg"))
    assert len(tree.xpath("//ins")) == len(tree.xpath("//del")) == len(plan["edits"])
    assert len(tree.xpath("//article[.//ins]")) == len({(e["file"], store.json_bytes(e["where"])) for e in plan["edits"]})
    assert tree.xpath("//mark/text()") == ["9", "9"]
    assert not tree.xpath("//script | //link | //*[@src or @href]")
    assert plan["plan_sha256"] in tree.text_content()
    for f in store.read(ws, "manifest.json")["files"]:
        assert f["sha256"][:12] in tree.text_content()
    assert location("si.docx", {"kind": "embedded", "object": 2}) == "Scheme in si.docx, object 2"
    assert location("si.docx", {"story": "footnote", "note": "1", "para": 0}) == "footnote 1, paragraph 1"
    assert cli("decide", "--workspace", ws, "--where", "label=9,class=uncertain", "--as", "edit",
               "--by", "author", "--reason", "Fixture decision for the two keyed compound references.").returncode == 0
    assert cli("preview", "--workspace", ws).returncode == 0
    result = cli("approve", "--workspace", ws, "--by", "Fixture reviewer", "--statement", "Test approval for Pack A.")
    assert (result.returncode, result.stdout, result.stderr) == (
        0, "Approved plan %s by Fixture reviewer.\n" % build_plan(ws)["plan_sha256"], "")
    assert approval.check(ws) == (True, [])


def test_open_item_manual_repair_exclusion_and_status(tmp_path):
    ws = paper(tmp_path, ["7", "12"])
    (tmp_path / "drawing.cdx").write_bytes(b"unsupported")
    scan.scan([tmp_path], ws, no_chemdraw=True)
    ok(ws, "map", "--swap", "7", "12")
    ok(ws, "preview")
    assert invoke(ws, *APPROVE) == (2, "", "Refused: Unresolved: i001 in drawing.cdx, unsupported_file: "
                                      "The scanner does not read .cdx files.\n")
    ok(ws, "decide", "i001", "--as", "manual", "--by", "author", "--reason", "I have the binary original")
    ok(ws, "decide", "o0001", "--as", "exclude", "--by", "agent", "--reason", "A section number")
    ok(ws, "preview")
    tree = html.fromstring((ws / "preview.html").read_text("utf-8"))
    assert "Ready to approve" in tree.text_content()
    assert "open in ChemDraw, save as CDXML, scan again" in tree.text_content()
    assert tree.xpath("//details//li/text()") == ["o0001 · paper.docx, body, paragraph 1 · Compound 7 was isolated. · agent: A section number"]
    ok(ws, *APPROVE)
    assert ok(ws, "status") == (
        "drawing.cdx: hash matches\npaper.docx: hash matches\nClass: 2 reference, 0 protected, 0 uncertain\n"
        "Effective: 1 edit, 1 exclude, 0 manual, 0 unresolved\nOpen items: 0\nMapping: version 1, 2 rows\n"
        "Preview: current\nApproval: valid\nNext: the approved plan is ready for apply.\n")


def test_approval_check_rebuilds_independently_of_disposable_preview(tmp_path):
    ws = paper(tmp_path, ["7"])
    ok(ws, "map", "--set", "7=4")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    (ws / "plan.json").unlink()
    assert approval.check(ws) == (True, [])
    assert invoke(ws, *APPROVE) == (2, "", "Refused: No plan.json; run preview.\n")


def test_interrupted_publication_restores_decisions_and_approval(tmp_path, monkeypatch):
    ws = paper(tmp_path, ["7", "7"])
    ok(ws, "map", "--set", "7=4")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    before = workspace_bytes(ws)
    replace = Path.replace
    def fail_at_archive(source, target):
        if target == ws / "approval.void.json":
            raise OSError("archive unavailable")
        return replace(source, target)
    monkeypatch.setattr(Path, "replace", fail_at_archive)
    assert invoke(ws, "decide", "o0002", "--as", "exclude", "--by", "agent", "--reason", "Index") == (
        2, "Selected 1: o0002\n", "Refused: archive unavailable\n")
    assert workspace_bytes(ws) == before and approval.check(ws) == (True, [])


def test_pre_m3_workspace_gains_hashable_state_on_first_mapping_change(tmp_path):
    ws = paper(tmp_path, ["7"])
    for name in ("mapping.json", "decisions.json", "register.json"):
        (ws / name).unlink()
    inv = store.read(ws, "occurrences.json")
    del inv["register_ids"]
    (ws / "occurrences.json").write_bytes(store.json_bytes(inv))
    ok(ws, "map", "--set", "7=4")
    ok(ws, "preview")
    assert build_plan(ws)["inputs"]["decisions_sha256"] == store.digest((ws / "decisions.json").read_bytes())
    assert store.read(ws, "register.json")["rows"][0]["id"] == "K001"


def test_malformed_approval_is_reported_invalid(tmp_path):
    ws = paper(tmp_path, ["7"])
    ok(ws, "map", "--set", "7=4")
    ok(ws, "preview")
    (ws / "approval.json").write_bytes(b"[]\n")
    assert approval.check(ws) == (False, ["The approval record is incomplete."])
    assert "Preview: current\nApproval: invalid\n" in ok(ws, "status")
