"""Compare Word stories, resolved formatting, fields and package objects on readback."""
from __future__ import annotations

from collections import defaultdict
from itertools import zip_longest
from zipfile import ZipFile

from . import chemdraw_bridge as bridge
from . import store


def story(doc, where):
    if where.get("story") == "textbox":
        return "textbox"
    return doc.part_stories[where.get("part") or where["host_part"]]


def stories(doc):
    groups = defaultdict(list)
    for passage in doc.passages:
        groups[story(doc, passage.where)].append(passage)
    return groups


def check_format(checks, place, old, new, edits):
    shift = 0
    for e in edits:
        first = old.covering(e["start"], e["end"])
        pos = e["start"] + shift
        if not first or new.text[pos:pos + len(e["new"])] != e["new"]:
            checks.fail("V4", f"{place}, {e['occurrence']}: cannot locate {e['new']!r} at offset {pos}")
        else:
            fmt = first[0].format  # The writer inherits the first character's run for a split token.
            for part in e["new_parts"]:
                end = pos + len(part["text"])
                runs = new.covering(pos, end)
                bad = (any(r.format != fmt for r in runs) if part["label"] else any(r.format.bold for r in runs))
                if not runs or bad:
                    wanted = str(fmt) if part["label"] else "plain separator"
                    checks.fail("V4", f"{place}, {part['text']!r} at {pos}: expected {wanted}, "
                                f"found {[s.format for s in runs]}")
                pos = end
        shift += len(e["new"]) - (e["end"] - e["start"])


def compare_text(checks, file, before, after, edits):
    addressed = defaultdict(list)
    for edit in edits:
        w = edit["where"]
        addressed[w["part"], w["para"]].append(edit)
    source, revised = stories(before), stories(after)
    for name in dict.fromkeys([*source, *revised]):
        for number, (old, new) in enumerate(zip_longest(source[name], revised[name]), 1):
            place = f"{file}, {name} passage {number}"
            expected = old.text if old is not None else None
            found = new.text if new is not None else None
            group = addressed.pop((old.where["part"], old.where["para"]), []) if old is not None else []
            for e in reversed(group):
                if old.text != e["context"]:
                    checks.fail("V3", f"{place}: approved passage {e['context']!r}, source {old.text!r}")
                expected = expected[:e["start"]] + e["new"] + expected[e["end"]:]
            if found != expected:
                checks.fail("V3", f"{place}: expected {expected!r}, found {found!r}")
            if new is not None and "twin_para" in new.where:
                twin = after.twins[new.where["part"], new.where["para"]]
                old_twin = before.twins.get((old.where["part"], old.where["para"])) if old is not None else None
                twin_text = old_twin.text if old_twin is not None and not group else expected
                if twin.text != twin_text:
                    checks.fail("V3", f"{place}, text box fallback: expected {twin_text!r}, found {twin.text!r}")
                if group:
                    check_format(checks, place + ", text box fallback", old_twin or old, twin, group)
            if group:
                if new is None:
                    checks.fail("V4", f"{place}: missing revised passage")
                else:
                    check_format(checks, place, old, new, group)
    for group in addressed.values():
        message = f"{file}: missing source passage for {group[0]['occurrence']}"
        checks.fail("V3", message)
        checks.fail("V4", message)


def field_state(doc):
    fields, deletions = defaultdict(list), defaultdict(list)
    for where, f in doc.fields:
        fields[story(doc, where)].append((f.instruction, f.result))
    for p in doc.deletions:
        deletions[story(doc, p.where)].append(p.text)
    # Word joins neighbouring revisions by one author when it saves, so the number of
    # revision elements is not stable. Compare what is tracked: each stretch of inserted
    # text, each paragraph's deleted text, and the tracked paragraph and row marks.
    inserted = defaultdict(list)
    for p in doc.passages:
        runs, last = [], None
        for s in p.segments:
            if "tracked_insert" in s.flags:
                if last == s.start:
                    runs[-1] += p.text[s.start:s.end]
                else:
                    runs.append(p.text[s.start:s.end])
                last = s.end
        if runs:
            inserted[story(doc, p.where)].append(runs)
    return {"field instructions and results": dict(fields), "tracked-deleted text": dict(deletions),
            "tracked-inserted text": dict(inserted), "tracked paragraph and row marks": dict(doc.mark_revisions)}


def compare_fields(checks, file, before, after):
    revised = field_state(after)
    for name, expected in field_state(before).items():
        if revised[name] != expected:
            checks.fail("V5", f"{file}, {name}: expected {expected!r}, found {revised[name]!r}")


def image_bytes(package, name):
    return package.read(name) if name is not None else None


def media_by_story(doc):
    groups = defaultdict(list)
    for kind, row in doc.media:
        groups[story(doc, row["where"])].append((kind, row))
    return groups


def compare_objects(checks, file, paths, before, after, edited):
    source, revised = media_by_story(before), media_by_story(after)
    with ZipFile(paths[0]) as left, ZipFile(paths[1]) as right:
        for name in dict.fromkeys([*source, *revised]):
            old_media, new_media = source[name], revised[name]
            for n, (old, new) in enumerate(zip_longest(old_media, new_media), 1):
                place = f"{file}, {name} object or picture {n}"
                if old is None or new is None or old[0] != new[0]:
                    checks.fail("V6", f"{place}: expected {old[0] if old else None}, found {new[0] if new else None}")
                    continue
                kind, a = old
                b = new[1]
                if kind == "picture":
                    if a["linked"] or b["linked"]:
                        if (a["linked"], a["target"]) != (b["linked"], b["target"]):
                            checks.fail("V6", f"{place}: linked picture target changed")
                        if image_bytes(left, a["cached"]) != image_bytes(right, b["cached"]):
                            checks.fail("V6", f"{place}: linked picture's cached bytes changed")
                    elif image_bytes(left, a["target"]) != image_bytes(right, b["target"]):
                        checks.fail("V6", f"{place}: picture bytes changed")
                    continue
                if any(a[k] != b[k] for k in ("prog_id", "inline", "linked")):
                    checks.fail("V6", f"{place}: OLE type, placement or linking changed")
                if a["where"].get("inline_ordinal") in edited:
                    continue
                if a["linked"]:
                    if a["where"]["ole_part"] != b["where"]["ole_part"]:
                        checks.fail("V6", f"{place}: linked object target changed")
                elif a["prog_id"].lower().startswith("chemdraw"):
                    old_cdx, new_cdx = bridge.ole_cdx(a["data"]), bridge.ole_cdx(b["data"])
                    if old_cdx is not None:
                        if new_cdx is None or store.digest(old_cdx) != store.digest(new_cdx):
                            checks.fail("V6", f"{place}: unedited CDX changed or is missing")
                    elif a["data"] != b["data"]:
                        checks.fail("V6", f"{place}: unrecognized object bytes changed")
                elif a["data"] != b["data"]:
                    checks.fail("V6", f"{place}: unedited OLE bytes changed")
                if image_bytes(left, a["preview"]) != image_bytes(right, b["preview"]):
                    checks.fail("V6", f"{place}: unedited object preview bytes changed")
