"""Reopen the approved revision and report each independent M4 check."""
from __future__ import annotations

from collections import defaultdict
from contextlib import contextmanager
from html import escape
import os
from pathlib import Path
from zipfile import ZipFile

from . import approval, chemdraw_bridge as chem, mapping, store, word_bridge
from . import verify_docx, verify_drawings
from .apply import revision_path
from .cdxml_reader import read_cdxml
from .docx_reader import read_docx
from .plan import build_plan


NAMES = ("sources", "set", "text", "format", "fields and changes", "objects", "drawings",
         "pictures", "opens", "layout", "leftovers")


class Checks:
    def __init__(self):
        self.rows = {f"V{i}": dict(name=name, status="passed", details=[]) for i, name in enumerate(NAMES, 1)}
        self.accepted = []

    def fail(self, check, detail):
        self.rows[check]["status"] = "failed"
        self.rows[check]["details"].append(detail)

    def note(self, check, detail):
        """Something the reader should know that does not change the result."""
        self.rows[check]["details"].append("Note: " + detail)

    def skip(self, check, detail):
        if self.rows[check]["status"] == "passed":
            self.rows[check]["status"] = "skipped"
        self.rows[check]["details"].append("Skipped: " + detail)

    @contextmanager
    def checking(self, ids, place):
        try:
            yield
        except (chem.BridgeUnavailable, word_bridge.WordUnavailable) as exc:
            for key in ids.split():
                self.skip(key, f"{place}: {exc}")
        except Exception as exc:
            for key in ids.split():
                self.fail(key, f"{place}: {type(exc).__name__}: {exc}")

    def layout_finding(self, finding, reason):
        if reason:
            self.accepted.append(dict(finding=finding, reason=reason))
            self.rows["V10"]["details"].append(f"Accepted: {finding}. Reason: {reason}")
        else:
            self.fail("V10", finding)

    def native_report(self, place, report):
        for field in ("leftover_chemdraw", "dialogs"):
            if report[field]:
                self.fail("V11", f"{place}, {field}: {report[field]}")


def file_set(checks, manifest, rev, plan):
    wanted = {f["file"] for f in manifest["files"]}
    found = {p.relative_to(rev).as_posix() for child in rev.iterdir()
             if not (child.name in ("record", "proof") and child.is_dir())
             for p in ([child] if child.is_file() else child.rglob("*")) if p.is_file()}
    missing = {file for file in wanted if not (rev / file).is_file()}
    for file in sorted(missing):
        checks.fail("V2", f"Missing revision file: {file}")
    for file in sorted(found - wanted):
        checks.fail("V2", f"Extra revision file: {file}")
    edited = {e["file"] for e in plan["edits"]}
    for entry in manifest["files"]:
        file = entry["file"]
        if file not in missing and file not in edited and store.digest((rev / file).read_bytes()) != entry["sha256"]:
            checks.fail("V2", f"{file}: the copied file differs from its manifest SHA-256")


def check_drawing(checks, place, scan, edits, source_data, revised_data, standalone, accept):
    after = None
    raw_before = before = None
    with checks.checking("V7 V10", place):
        if standalone and "text_objects" not in scan:
            # Pre-M4 plans already address standalone captions by ID or index.
            raw_before = source_data()
            before = read_cdxml(raw_before)
            scan = dict(scan, text_objects=[dict(text_id=p.where["text_id"], text=p.text) for p in before.texts])
        groups = verify_drawings.caption_edits(scan, edits)
        raw_after = revised_data()
        after = read_cdxml(raw_after)
    if after is None:
        return
    with checks.checking("V10", place):
        verify_drawings.layout(checks, place, after, scan, groups, standalone, accept)
    with checks.checking("V7", place):
        if before is None:
            raw_before = source_data()
            before = read_cdxml(raw_before)
        verify_drawings.compare(checks, place, before, after, groups)
        if standalone:
            verify_drawings.compare_bytes(checks, place, raw_before, raw_after, before, groups)


def cdx_of(obj):
    if obj is None:
        raise ValueError("The inline OLE object is missing")
    cdx = chem.ole_cdx(obj["data"])
    if cdx is None:
        raise ValueError("The inline object has no editable CDX")
    return cdx


def check_picture(checks, place, path, obj):
    cdx = cdx_of(obj)
    expected = chem.drawn_key(chem.render_text([cdx])[0])
    if not expected:
        raise ValueError("ChemDraw rendered no text for an edited drawing")
    with ZipFile(path) as package:
        pictures = {"preview": package.read(obj["preview"])}
    streams = chem.ole_streams(obj["data"])
    if "\x03EPRINT" in streams:
        pictures["EPRINT"] = streams["\x03EPRINT"]
    for name, data in pictures.items():
        found = chem.drawn_key(chem.emf_text(data))
        if found != expected:
            checks.fail("V8", f"{place}, {name}: expected rendered text {expected!r}, found {found!r}")


def proof(checks, file, revised, pdf, edited, report_store):
    if pdf.parent.resolve() != pdf.parent:
        raise ValueError("The proof directory is redirected: %s" % pdf.parent)
    pdf.parent.mkdir(parents=True, exist_ok=True)
    pdf.unlink(missing_ok=True)  # A previous export cannot satisfy this run.
    report = word_bridge.proof(revised, pdf=pdf, read_objects=sorted(edited))
    report_store[file] = report
    with checks.checking("V11", file):
        checks.native_report(file + " (proof)", report)
    if not report["opened"] or report.get("error") or report["dialogs"]:
        checks.fail("V9", f"{file}: opened={report['opened']}, dialogs={report['dialogs']}, error={report.get('error')}")
    if not report.get("pdf") or Path(report["pdf"]).resolve() != pdf.resolve() or not pdf.is_file():
        checks.fail("V9", f"{file}: Word did not write {pdf}")
    else:
        with pdf.open("rb") as stream:
            if stream.read(5) != b"%PDF-":
                checks.fail("V9", f"{file}: Word's output at {pdf} has no PDF header")
    for n, (scan, group) in edited.items():
        groups = verify_drawings.caption_edits(scan, group)
        expected = [verify_drawings.revised_text(t["text"], edits) for t, edits in zip(scan["text_objects"], groups)]
        obj = report["objects"].get(n, report["objects"].get(str(n), {}))
        if "error" in obj or sorted(expected) != sorted(obj.get("captions", [])):
            checks.fail("V9", f"{file}, activated object {n}: expected {expected!r}, found {obj!r}")


def check_document(checks, file, root, rev, edits, drawings, convert, no_word, accept, proofs):
    paths = root / file, rev / file
    embedded = defaultdict(list)
    for e in edits:
        if e["where"]["kind"] == "embedded":
            embedded[e["where"]["inline_ordinal"]].append(e)
    edited = {n: (drawings[file, n], group) for n, group in embedded.items()}
    docs, objects = [], []
    for path in paths:
        doc = None
        with checks.checking("V3 V4 V5 V6", str(path)):
            doc = read_docx(path, read_twins=True)
        docs.append(doc)
        objects.append({o["where"]["inline_ordinal"]: o for o in doc.objects} if doc else {})
    if all(docs):
        with checks.checking("V3 V4", file):
            verify_docx.compare_text(checks, file, *docs, [e for e in edits if e["where"]["kind"] == "docx"])
        with checks.checking("V5", file):
            verify_docx.compare_fields(checks, file, *docs)
        with checks.checking("V6", file):
            verify_docx.compare_objects(checks, file, paths, *docs, edited)
    for n, (drawing, group) in edited.items():
        place = f"{file}, inline object {n}"
        check_drawing(checks, place, drawing, group, lambda: convert(cdx_of(objects[0].get(n))),
                      lambda: convert(cdx_of(objects[1].get(n))), False, accept)
        if not no_word:
            with checks.checking("V8", place):
                check_picture(checks, place, paths[1], objects[1].get(n))
    if not no_word:
        with checks.checking("V9", file):
            proof(checks, file, paths[1], (rev / "proof" / file).with_suffix(".pdf"), edited, proofs)


def completed_register(ws, plan, inventory):
    labels = {r["old"]: r["new"] for r in plan["per_label"]}
    previous = store.read(ws, "register.json", {})
    book = mapping.register(inventory, {}, {"ids": {r["old"]: r["id"] for r in plan["per_label"]}},
                            [r["old"] for r in plan["per_label"]])
    active = {r["id"] for r in book["rows"]}
    history = {k: v for k, v in previous.get("ids", {}).items() if v not in active}
    for row in book["rows"]:
        old = row["label"]
        row.update(label=labels[old], previous_label=old, new_label=None)
        history[row["label"]] = row["id"]
    book["ids"] = history
    return book


def markdown(report):
    lines = ["# Revision verification", "", f"**{report['status']}**", "", f"Plan `{report['plan_sha256']}`"]
    for key, row in report["checks"].items():
        lines.extend(["", f"## {key} {row['name']} — {row['status']}"])
        for detail in row["details"]:
            lines.extend(["", "- " + escape(detail, quote=False)])
    if report["manual"]:
        lines.extend(["", "## Left for the author", "",
                      "The checks above cover the approved edits. These %d places were not edited." % len(report["manual"]), ""])
        for row in report["manual"]:
            lines.append("- %s · %s · %s · %s" % tuple(escape(row[k], quote=False)
                                                      for k in ("id", "file", "detail", "reason")))
    return ("\n".join(lines) + "\n").encode("utf-8")


def verify(workspace, no_word=False, accept_layout=None):
    ws = Path(workspace)
    if accept_layout is not None and not accept_layout.strip():
        raise ValueError("--accept-layout needs a nonempty review reason.")
    manifest, inventory = store.read_workspace(ws)
    plan = build_plan(ws)
    ok, reasons = approval.check_record(ws, plan, check_sources=False)  # V1 records live source drift.
    if not ok:
        raise ValueError("\n".join(reasons))
    rev = revision_path(manifest, plan)
    if not rev.is_dir():
        raise ValueError("No revision at %s. Run apply first." % rev)
    directory = rev / "record"
    if directory.resolve() != directory:
        raise ValueError("The revision record directory is redirected: %s" % directory)
    checks, proofs = Checks(), {}
    with checks.checking("V1", "manifest"):
        for _, problem in approval.inspect_sources(manifest):
            if problem:
                checks.fail("V1", problem)
    with checks.checking("V2", str(rev)):
        file_set(checks, manifest, rev, plan)
    record = {}
    with checks.checking("V2", "record/revision.json"):
        record = store.read(rev / "record", "revision.json")
        if record.get("plan_sha256") != plan["plan_sha256"]:
            checks.fail("V2", "record/revision.json does not identify the approved plan")
    with checks.checking("V11", "record/revision.json"):
        for file, report in record["embedded_reports"].items():
            checks.native_report(file + " (apply)", report)
    if no_word:
        checks.skip("V8", "--no-word disables ChemDraw picture rendering")
        checks.skip("V9", "--no-word disables Word open, activation and PDF proof")

    cache = ws / "cache" / "cdx"
    caches = [Path(d) for d in os.environ.get("RENUMBER_CDX_CACHE", "").split(os.pathsep) if d]
    conversions = {}
    def convert(blob):
        sha = store.digest(blob)
        if sha not in conversions:
            if no_word:
                for directory in [*caches, cache]:
                    hit = directory / (sha + ".cdxml")
                    if hit.is_file():
                        conversions[sha] = hit.read_text(encoding="utf-8")
                        break
                else:
                    raise chem.BridgeUnavailable(f"--no-word and no CDXML cache entry for {sha}")
            else:
                conversions[sha] = chem.cdx_to_cdxml([blob], caches, cache)[0]
        return conversions[sha]

    draws = {(d["file"], d["where"].get("inline_ordinal")): d for d in inventory["drawings"]}
    edits = defaultdict(list)
    for edit in plan["edits"]:
        edits[edit["file"]].append(edit)
    root = Path(manifest["root"])
    for entry in manifest["files"]:
        file = entry["file"]
        if entry["kind"] == "docx":
            check_document(checks, file, root, rev, edits[file], draws, convert, no_word, accept_layout, proofs)
        elif entry["kind"] == "cdxml" and edits[file]:
            check_drawing(checks, file, draws[file, None], edits[file], (root / file).read_bytes,
                          (rev / file).read_bytes, True, accept_layout)
    complete = all(row["status"] == "passed" for row in checks.rows.values())
    report = dict(schema=1, plan_sha256=plan["plan_sha256"], at=store.now(), status="complete" if complete else "not complete",
                  checks=checks.rows, accepted_layout=checks.accepted, manual=plan["manual"], proofs=proofs)
    register = store.json_bytes(completed_register(ws, plan, inventory)) if complete else None
    directory.mkdir(exist_ok=True)
    store.write_files(directory, {"verification.json": store.json_bytes(report), "verification.md": markdown(report),
                                  "register.json": register})
    print(f"{rev}: {report['status']}")
    for key, row in checks.rows.items():
        print(f"{key} {row['name']}: {row['status']}")
        for detail in row["details"]:
            print("  " + detail)
    if plan["manual"]:
        # "complete" covers the approved edits. Say what it does not cover.
        print("Left for the author: %d places the plan does not edit. They are listed in %s."
              % (len(plan["manual"]), directory / "verification.md"))
    return complete
