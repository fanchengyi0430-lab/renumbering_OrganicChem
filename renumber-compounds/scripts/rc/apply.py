"""Publish all the files of one approved revision in a single rename."""
from __future__ import annotations

from collections import defaultdict
import os
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory

from . import approval, cdxml_writer, docx_writer, store, word_bridge
from .plan import build_plan


RECORD_FILES = ("plan.json", "mapping.json", "decisions.json", "changes.csv", "changes.md", "preview.html", "approval.json")


def revision_path(manifest, plan):
    return Path(manifest["root"]) / ("renumbered-" + plan["plan_sha256"][:8])


def embedded_objects(drawings, edits):
    """Translate scanned text IDs to the caption strings understood by the Word bridge."""
    grouped = defaultdict(list)
    for edit in edits:
        n = edit["where"].get("inline_ordinal")
        if n is None:
            raise ValueError("%s: no editable inline ordinal for %s. Scan again." % (edit["file"], edit["occurrence"]))
        grouped[n].append(edit)
    objects = {}
    for n, group in grouped.items():
        drawing = drawings[n]
        if "text_objects" not in drawing:
            raise ValueError("%s object %d: scan again to record its captions." % (drawing["file"], n))
        by_text = defaultdict(list)
        for e in group:
            where = e["where"]
            by_text[where.get("text_id") or where["text_index"]].append(
                dict(caption=e["context"], start=e["start"], end=e["end"], new="".join(p["text"] for p in e["new_parts"])))
        changes = {}
        captions = []
        for index, obj in enumerate(drawing["text_objects"], 1):
            caption = obj["text"]
            captions.append(caption)
            spans = by_text.pop(obj["text_id"] or index, [])
            if caption in changes and changes[caption] != spans:
                raise ValueError("%s object %d: identical captions %r have different approved edits." %
                                 (drawing["file"], n, caption))
            changes[caption] = spans
        if by_text:
            raise ValueError("%s object %d: approved caption missing from the scan." % (drawing["file"], n))
        objects[n] = dict(captions=captions, edits=[e for spans in changes.values() for e in spans])
    return objects


def write_file(source, target, entry, edits, objects, stage):
    """Give each writer the exact bytes that passed the source hash check."""
    data = source.read_bytes()
    if store.digest(data) != entry["sha256"]:
        raise ValueError("Source changed: %s; scan again." % entry["file"])
    target.parent.mkdir(exist_ok=True, parents=True)
    if not edits:
        target.write_bytes(data)
        return "copied", None
    with TemporaryDirectory(dir=stage) as tmp:
        snapshot = Path(tmp) / source.name
        snapshot.write_bytes(data)
        if entry["kind"] == "cdxml":
            cdxml_writer.write_cdxml(snapshot, edits, target)
            return "cdxml", None
        text = [e for e in edits if e["where"]["kind"] == "docx"]
        if not objects:
            docx_writer.write_docx(snapshot, text, target)
            return "text", None
        intermediate = snapshot
        if text:
            intermediate = Path(tmp) / "word" / source.name
            intermediate.parent.mkdir()
            docx_writer.write_docx(snapshot, text, intermediate)
        report = word_bridge.edit_embedded(intermediate, target, objects)
        return ("text+embedded" if text else "embedded"), report


def apply(workspace, no_word=False):
    ws = Path(workspace).resolve()
    valid, reasons = approval.check(ws)
    if not valid:
        raise ValueError("\n".join(reasons))
    with store.locked(ws):
        manifest, inventory = store.read_workspace(ws)
        plan = build_plan(ws)
        valid, reasons = approval.check_record(ws, plan)
        if not valid:
            raise ValueError("\n".join(reasons))
        rev = revision_path(manifest, plan)
        if rev.exists():
            saved = store.read(rev / "record", "revision.json", {}) if rev.is_dir() else None
            if isinstance(saved, dict) and saved.get("plan_sha256") == plan["plan_sha256"]:
                print("already applied: %s. Run verify to check this revision." % rev)
                return
            raise ValueError("Revision path already exists without a matching record: %s" % rev)

        edits = defaultdict(list)
        for edit in plan["edits"]:
            edits[edit["file"]].append(edit)
        embedded = [e for e in plan["edits"] if e["where"]["kind"] == "embedded"]
        needs_word = "%d embedded edits need Word and ChemDraw. Decide those occurrences manual and approve a new preview." % len(embedded)
        if no_word and embedded:
            raise ValueError(needs_word)
        if not approval.preview_current(ws, plan):
            raise ValueError("The saved plan differs from the approved plan. Run preview again.")
        records = {name: (ws / name).read_bytes() for name in RECORD_FILES}
        files = {Path(f["file"]) for f in manifest["files"]}
        outputs = {Path("record") / n for n in (*records, "revision.json", "register.json", "verification.json", "verification.md")}
        outputs.update(Path("proof") / Path(f["file"]).with_suffix(".pdf") for f in manifest["files"] if f["kind"] == "docx")
        for output in outputs:
            if output in files or files.intersection(output.parents):
                raise ValueError("A manifest file occupies the required revision output path %s." % output)
        drawings = defaultdict(dict)
        for d in inventory["drawings"]:
            if d["where"]["kind"] == "embedded":
                drawings[d["file"]][d["where"].get("inline_ordinal")] = d
        objects = {file: embedded_objects(drawings[file], [e for e in group if e["where"]["kind"] == "embedded"])
                   for file, group in edits.items()}

        if embedded:
            # The documented private session checks Word availability before the
            # first staged byte. The editing bridge owns its subsequent sessions.
            try:
                with word_bridge.word_session():
                    pass
            except word_bridge.WordUnavailable as exc:
                raise ValueError("%s %s" % (needs_word, exc)) from exc

        stage = ws / "staging" / plan["plan_sha256"][:8]
        if stage.resolve() != stage:
            raise ValueError("Staging path is redirected: %s" % stage)
        if stage.exists():
            shutil.rmtree(stage)
        stage.mkdir(parents=True)
        record = dict(schema=1, plan_sha256=plan["plan_sha256"], status="applied, not verified",
                      files=[], tool=manifest["tool"], word=None, embedded_reports={})
        try:
            for entry in manifest["files"]:
                file = entry["file"]
                source, target = Path(manifest["root"]) / file, stage / file
                try:
                    method, report = write_file(source, target, entry, edits[file], objects.get(file), stage)
                except word_bridge.WordUnavailable as exc:
                    raise ValueError("%s: %s %s" % (file, needs_word, exc)) from exc
                except Exception as exc:
                    raise ValueError("%s: %s" % (file, exc)) from exc
                record["files"].append(dict(file=file, source_sha256=entry["sha256"], revised_sha256=store.digest(target.read_bytes()),
                                            edits=len(edits[file]), method=method))
                if report is not None:
                    record["embedded_reports"][file] = report
                    record["word"] = report.get("word")
            directory = stage / "record"
            directory.mkdir(exist_ok=True)
            records["revision.json"] = store.json_bytes(record)
            for name, data in records.items():
                (directory / name).write_bytes(data)
            problems = approval.source_problems(ws)
            if problems:
                raise ValueError("\n".join(problems))
            os.replace(stage, rev)
        finally:
            if stage.exists():
                shutil.rmtree(stage)
        print("Applied to %s. Run verify to check this revision." % rev)
