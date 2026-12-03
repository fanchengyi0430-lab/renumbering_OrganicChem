"""Lead's regression tests for the defects found in the M4 run with Word and ChemDraw."""
from __future__ import annotations

import shutil

from test_docx_reader import package, para, run      # puts the skill's scripts on sys.path
from test_mapping import invoke
from test_scan_pack_a import BUILD

from rc import verify_docx
from rc.docx_reader import read_docx

AUTHOR = 'w:author="Coauthor B" w:date="2026-12-02T12:00:00Z"'


class Checks:
    def __init__(self):
        self.failed = []

    def fail(self, key, message):
        self.failed.append((key, message))


def compare(before, after):
    checks = Checks()
    verify_docx.compare_fields(checks, "paper.docx", read_docx(package(before)), read_docx(package(after)))
    return checks.failed


def ins(*runs):
    return "<w:ins %s>%s</w:ins>" % (AUTHOR, "".join(runs))


def dele(text):
    return "<w:del %s><w:r><w:delText>%s</w:delText></w:r></w:del>" % (AUTHOR, text)


SPLIT = para(run("Before. "), ins(run("Under air, the yield of ")), ins(run("12a", "<w:b/>")), ins(run(" fell.")),
             dele(" Compound "), dele("9"), dele(" was observed."))
JOINED = para(run("Before. "), ins(run("Under air, the yield of "), run("12a", "<w:b/>"), run(" fell.")),
              "<w:del %s><w:r><w:delText> Compound 9 was observed.</w:delText></w:r></w:del>" % AUTHOR)


def test_word_joining_neighbouring_revisions_is_not_a_change():
    # Word writes three insertions by one author as one when it saves the document.
    assert compare(SPLIT, JOINED) == []


def test_tracked_content_changes_are_still_reported():
    accepted = para(run("Before. "), run("Under air, the yield of "), run("12a", "<w:b/>"), run(" fell."),
                    dele(" Compound 9 was observed."))
    assert [k for k, m in compare(SPLIT, accepted) if "tracked-inserted text" in m] == ["V5"]
    shorter = JOINED.replace(" Compound 9 was observed.", " Compound 9 was.")
    assert [k for k, m in compare(SPLIT, shorter) if "tracked-deleted text" in m] == ["V5"]
    moved = para(run("Before. "), ins(run("Under air, ")), run("the yield of "), ins(run("12a", "<w:b/>"), run(" fell.")),
                 dele(" Compound 9 was observed."))
    assert [k for k, m in compare(SPLIT, moved) if "tracked-inserted text" in m] == ["V5"]


def test_tracked_paragraph_mark_is_compared():
    mark = "<w:p><w:pPr><w:rPr><w:ins %s/></w:rPr></w:pPr>%s</w:p>" % (AUTHOR, run("New paragraph."))
    plain = para(run("New paragraph."))
    assert [k for k, m in compare(mark, plain) if "paragraph and row marks" in m] == ["V5"]
    assert compare(mark, mark) == []


def test_copied_workspace_is_refused_until_scanned_again(tmp_path):
    first = tmp_path / "paper"
    shutil.copytree(BUILD, first, ignore=shutil.ignore_patterns("cdx_cache", "*.json"))
    scan = ("scan", str(first), "--no-chemdraw", "--cdx-cache", str(BUILD / "cdx_cache"))
    assert invoke(first / ".renumber", *scan)[0] == 0
    second = tmp_path / "copy"
    shutil.copytree(first, second)
    code, out, err = invoke(second / ".renumber", "status")
    assert code == 2 and "Run scan on the files here" in err and str(first.as_posix()) in err
    for command in (("map", "--swap", "7", "12"), ("preview",), ("apply",), ("verify",)):
        code, out, err = invoke(second / ".renumber", *command)
        # apply stops earlier, at the missing approval; every command must stop.
        assert code == 2 and ("Run scan on the files here" in err or command == ("apply",)), (command, out, err)
    assert not list(first.glob("renumbered-*")) and not list(second.glob("renumbered-*"))
    assert invoke(first / ".renumber", "status")[0] == 0
    rescan = ("scan", str(second), "--no-chemdraw", "--cdx-cache", str(BUILD / "cdx_cache"))
    assert invoke(second / ".renumber", *rescan)[0] == 0
    assert invoke(second / ".renumber", "status")[0] == 0


def test_queue_lists_the_unresolved_in_their_sentences(tmp_path):
    paper = tmp_path / "paper"
    shutil.copytree(BUILD, paper, ignore=shutil.ignore_patterns("cdx_cache", "*.json"))
    ws = paper / ".renumber"
    assert invoke(ws, "scan", str(paper), "--no-chemdraw", "--cdx-cache", str(BUILD / "cdx_cache"))[0] == 0
    code, out, err = invoke(ws, "queue")
    assert (code, err) == (0, "")
    assert "References that need a decision (2)" in out
    assert "Compound «9» was observed as a byproduct in 9% yield." in out
    assert "Biphenyl («9») was isolated" in out and "rule U2" in out
    ids = [line.split()[0] for line in out.splitlines() if line.startswith("o0")]
    assert len(ids) == 2
    assert invoke(ws, "decide", *ids, "--as", "edit", "--reason", "test", "--by", "agent")[0] == 0
    assert invoke(ws, "queue")[1].strip() == "Nothing is waiting for a decision."
    assert "Uncertain references (2)" in invoke(ws, "queue", "--all")[1]
