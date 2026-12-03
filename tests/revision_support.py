"""Run the real CLI in process against private copies and substitute native proof only in tests."""
from __future__ import annotations

from pathlib import Path
import shutil
from zipfile import ZipFile

import yaml

from test_mapping import ok
from test_scan_pack_a import BUILD, PACK
from rc import store


SPEC = yaml.safe_load((PACK.parent / "blockers/spec.yaml").read_text("utf-8"))
APPROVE = ("approve", "--by", "Fixture reviewer", "--statement", "I reviewed this test preview.")


def copy_pack(tmp):
    return Path(shutil.copytree(BUILD, tmp / "paper")), tmp / "workspace"


def scan_pack(root, ws, manual=False):
    ok(ws, "scan", str(root), "--no-chemdraw", "--cdx-cache", str(root / "cdx_cache"))
    for d in SPEC["baseline_decisions"]:
        ok(ws, "decide", "--where", d["where"], "--as", d["as"], "--reason", d["reason"], "--by", d["by"])
    if manual:
        ids = [o["id"] for o in store.read(ws, "occurrences.json")["occurrences"]
               if o["where"]["kind"] == "embedded" and o["class"] != "protected"]
        ok(ws, "decide", *ids, "--as", "manual", "--by", "author",
           "--reason", "I will update the embedded captions by hand.", "--yes")


def prepare_pack(tmp, manual=True):
    root, ws = copy_pack(tmp)
    scan_pack(root, ws, manual)
    ok(ws, "map", "--swap", "7", "12")
    ok(ws, "preview")
    ok(ws, *APPROVE)
    return root, ws


def revision(root, ws):
    return root / ("renumbered-" + store.read(ws, "approval.json")["plan_sha256"][:8])


def rewrite_part(path, part, modify):
    with ZipFile(path) as original:
        contents = [(info, original.read(info)) for info in original.infolist()]
    assert part in [info.filename for info, _ in contents]
    with ZipFile(path, "w") as output:
        for info, data in contents:
            if info.filename == part:
                changed = modify(data)
                assert changed != data
                data = changed
            output.writestr(info, data)


def proof_report(docx, pdf, read_objects):
    assert not read_objects
    pdf.write_bytes(b"%PDF-1.4\n% fixture proof\n%%EOF")
    return dict(file=str(docx), opened=True, dialogs=[], leftover_chemdraw=[], pdf=str(pdf), objects={},
                word={"version": "fixture", "build": "fixture"})
