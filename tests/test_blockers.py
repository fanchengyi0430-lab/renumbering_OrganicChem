"""The seeded faults and stop conditions are owned by fixtures/blockers/spec.yaml."""
from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
import pytest
import yaml

from fixtures.pack_b import build as pack_b
from revision_support import APPROVE, PACK, SPEC, copy_pack, proof_report, revision, rewrite_part, scan_pack
from test_mapping import invoke, ok
from rc import docx_writer, store, word_bridge
from rc.docx_reader import W


def seed_pack_b(root, mutation_id):
    spec = yaml.safe_load((PACK.parent / "pack_b/spec.yaml").read_text("utf-8"))
    m, = [m for m in spec["mutations"] if m["id"] == mutation_id]
    entries = store.read(root, "answer_key.json")["entries"]
    path = root / m["file"]
    if m["what"] == "recaption":
        entry, = [e for e in entries if e["id"] == m["target"]]
        path.write_bytes(pack_b.recaption(path.read_bytes(), entry, m["new_text"]))
    else:
        objects = {o["id"]: o for o in store.read(root, "manifest.json")["embedded"]}
        editor = pack_b.WordEditor(path, entries, objects, spec["author_of_changes"])
        editor.apply(m)
        editor.save(path)


@dataclass
class Case:
    root: Path
    ws: Path
    variant: dict
    sources: dict

    def check_sources(self):
        assert all(path.read_bytes() == data for path, data in self.sources.items())

    def stopped(self, command, result):
        assert self.variant["stops_at"] == command
        code, stdout, stderr = result
        assert code == 2, (stdout, stderr)
        output = stdout + stderr
        revisions = list(self.root.glob("renumbered-*"))
        if command == "verify":
            rev, = revisions
            report = store.read(rev / "record", "verification.json")
            assert report["status"] == "not complete" and not (rev / "record/register.json").exists()
            failed = [k for k, row in report["checks"].items() if row["status"] == "failed"]
            assert self.variant["names"][0] in failed
            output = "\n".join(report["checks"][failed_id]["name"] + " " + failed_id + " " + detail
                               for failed_id in failed for detail in report["checks"][failed_id]["details"])
        else:
            assert not revisions
        for name in self.variant["names"]:
            assert name.lower() in output.lower(), output
        self.check_sources()


def prepare(tmp, name, manual=False):
    variant = SPEC["variants"][name]
    root, ws = copy_pack(tmp)
    if isinstance(variant["seed"], dict):
        seed_pack_b(root, variant["seed"]["pack_b_mutation"])
    case = Case(root, ws, variant, {p: p.read_bytes() for p in root.rglob("*") if p.is_file()})
    scan_pack(root, ws, manual)
    if "mapping_instead" in variant:
        code, _, err = invoke(ws, "map", "--set", variant["mapping_instead"])
        assert code == 2 and "single compound label" in err
        ok(ws, "map", "--set", "7a=ABC999a")
    else:
        ok(ws, "map", "--swap", "7", "12")
    ok(ws, "preview")
    if variant["stops_at"] != "approve":
        ok(ws, *APPROVE)
    if variant["stops_at"] == "verify":
        ok(ws, "apply", "--no-word")
    return case


def test_flattened_picture(tmp_path):
    case = prepare(tmp_path, "flattened_picture")
    case.stopped("approve", invoke(case.ws, *APPROVE))


def test_tracked_change_over_target(tmp_path):
    case = prepare(tmp_path, "tracked_change_over_target")
    case.stopped("approve", invoke(case.ws, *APPROVE))
    extra, = case.variant["also"]
    code, _, err = invoke(case.ws, *extra["command"].split())
    assert code == 2 and all(s.lower() in err.lower() for s in extra["names"])
    case.check_sources()


def test_duplicate_label(tmp_path):
    case = prepare(tmp_path, "duplicate_label")
    case.stopped("approve", invoke(case.ws, *APPROVE))


def test_stale_source(tmp_path):
    case = prepare(tmp_path, "stale_source")
    path = case.root / "manuscript.docx"
    def add_paragraph(data):
        doc = etree.fromstring(data)
        body = doc.find(W + "body")
        p = etree.Element(W + "p")
        etree.SubElement(etree.SubElement(p, W + "r"), W + "t").text = "The author added this after approval."
        body.insert(len(body) - 1, p)
        return etree.tostring(doc)
    rewrite_part(path, "word/document.xml", add_paragraph)
    assert case.sources[path] != path.read_bytes()
    case.sources[path] = path.read_bytes()  # Preserve the author's intentional edit, byte for byte.
    case.stopped("apply", invoke(case.ws, "apply", "--no-word"))
    assert not (case.ws / "staging").exists()


def test_locked_file(tmp_path, monkeypatch):
    case = prepare(tmp_path, "locked_file")
    path = case.root / "si.docx"
    if os.name == "nt":
        import msvcrt
        with path.open("r+b") as handle:
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            result = invoke(case.ws, "apply", "--no-word")
    else:
        read = Path.read_bytes
        def locked(p):
            if p == path:
                raise PermissionError(13, "Permission denied", str(path))
            return read(p)
        with monkeypatch.context() as patch:
            patch.setattr(Path, "read_bytes", locked)
            result = invoke(case.ws, "apply", "--no-word")
    case.stopped("apply", result)
    assert "Cannot read si.docx" in result[2] and "denied" in result[2].lower()
    assert not (case.ws / "staging").exists()


def test_interrupted_write(tmp_path, monkeypatch):
    """Decide editable embedded occurrences manual so the writer can reach file two without Word."""
    case = prepare(tmp_path, "interrupted_write", manual=True)
    rev = revision(case.root, case.ws)
    stage = case.ws / "staging" / rev.name.split("-")[-1]
    def interrupt(source, edits, target):
        assert target == stage / "manuscript.docx"
        assert (stage / "figure1.cdxml").read_bytes() == case.sources[case.root / "figure1.cdxml"]
        raise RuntimeError("interrupted after writing file one")
    with monkeypatch.context() as patch:
        patch.setattr(docx_writer, "write_docx", interrupt)
        result = invoke(case.ws, "apply", "--no-word")
    case.stopped("apply", result)
    assert not stage.exists()
    stage.mkdir()
    (stage / "abandoned.tmp").write_bytes(b"partial")
    ok(case.ws, "apply", "--no-word")
    assert list(case.root.glob("renumbered-*")) == [rev]
    assert not stage.exists() and not (rev / "abandoned.tmp").exists()
    files = {p: (p.read_bytes(), p.stat().st_mtime_ns) for p in rev.rglob("*") if p.is_file()}
    record = store.read(rev / "record", "revision.json")
    assert {f["file"] for f in record["files"]} == {e["file"] for e in store.read(case.ws, "manifest.json")["files"]}
    assert all(store.digest((rev / f["file"]).read_bytes()) == f["revised_sha256"] for f in record["files"])
    assert "already applied" in ok(case.ws, "apply", "--no-word")
    assert files == {p: (p.read_bytes(), p.stat().st_mtime_ns) for p in rev.rglob("*") if p.is_file()}
    case.check_sources()


@pytest.mark.skip(reason="The lead runs the stale preview variant with Word and ChemDraw.")
def test_stale_preview():
    pass


def test_damaged_field(tmp_path, monkeypatch):
    """Decide editable embedded occurrences manual; a fake Word proof isolates the field check."""
    case = prepare(tmp_path, "damaged_field", manual=True)
    path = revision(case.root, case.ws) / "manuscript.docx"
    with ZipFile(path) as z:
        footer, = [n for n in z.namelist() if "footer" in n and b"> PAGE <" in z.read(n)]
    rewrite_part(path, footer, lambda data: data.replace(b"> PAGE <", b"> PAGES <"))
    monkeypatch.setattr(word_bridge, "proof", proof_report)
    case.stopped("verify", invoke(case.ws, "verify"))


def test_clipped_label(tmp_path, monkeypatch):
    """Decide editable embedded occurrences manual; use the spec's legal label and widened-box fallback."""
    case = prepare(tmp_path, "clipped_label", manual=True)
    rev = revision(case.root, case.ws)
    path = rev / "scheme2.cdxml"
    raw = path.read_bytes()
    xml = etree.fromstring(raw)
    caption, = xml.xpath('.//t[s="ABC999a"]')
    old = caption.get("BoundingBox")
    obstacle = xml.xpath(".//fragment[not(ancestor::fragment)]")[1]
    x1, y1, _, _ = map(float, old.split())
    _, _, x2, y2 = map(float, obstacle.get("BoundingBox").split())
    widened = f"{x1} {y1} {x2 + 2} {y2 + 2}"
    old_box = f'BoundingBox="{old}"'.encode()
    assert raw.count(old_box) == 1
    path.write_bytes(raw.replace(old_box, f'BoundingBox="{widened}"'.encode()))
    monkeypatch.setattr(word_bridge, "proof", proof_report)
    case.stopped("verify", invoke(case.ws, "verify"))
    code, out, _ = invoke(case.ws, "verify", "--accept-layout", "checked by hand")
    report = store.read(rev / "record", "verification.json")
    assert report["checks"]["V10"]["status"] == "passed" and "Accepted:" in out
    assert any("structure" in r["finding"] and r["reason"] == "checked by hand" for r in report["accepted_layout"])
    assert code == 2 and report["checks"]["V7"]["status"] == "failed"  # The hand-edited XML bytes still differ.
    case.check_sources()
