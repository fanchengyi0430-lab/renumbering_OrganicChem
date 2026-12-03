"""The lead's comparator: scan output against a pack's answer key.

Shares no code with the reader. Used by tests/test_accept_scan.py and by the milestone records.

Conventions settled here (2026-12-02):
- The Pack A/C builder counts a footnote callout's displayed number as one character of the
  paragraph, and does not count the tab Word stores after a footnote's own mark. The reader does
  the opposite (reference marks are not text; the tab is). The comparator accepts both: a key
  context matches a scanned passage if they are equal, equal after removing one digit from the key
  context, or equal after putting one tab in front of it. Offsets are shifted to match.
- A key entry may be longer than the scanned token ("Scheme 1", "12 h", "4-Methoxybiphenyl").
  For protected entries the test is overlap, not equality.
"""
from __future__ import annotations

import json
from collections import Counter, defaultdict
from pathlib import Path

import yaml

INTENDED = ("c", "cp")
PROTECTED = ("p", "pb", "ps")


def _embedded_order(spec):
    """Pack A format: embedded id -> (docx file, 1-based object position in that document)."""
    out = {}
    for doc in spec["documents"].values():
        n = 0
        for block in doc["body"]:
            if isinstance(block, dict) and "embed" in block:
                n += 1
                out[block["embed"]] = (doc["file"], n)
    return out


def expected(pack_dir: Path):
    """Normalise a pack's answer key to a flat list of expectations."""
    pack_dir = Path(pack_dir)
    key = json.loads((pack_dir / "build" / "answer_key.json").read_text(encoding="utf-8"))
    spec = yaml.safe_load((pack_dir / "spec.yaml").read_text(encoding="utf-8"))
    targets = defaultdict(list)          # key container -> [(file, kind, object)]
    if "drawings" in key:                # Pack B format
        for d in key["drawings"]:
            if d.get("standalone"):
                targets[d["container"]].append((d["standalone"], "cdxml", None))
            for e in d.get("embedded", []):
                targets[d["container"]].append((e["file"], "embedded", e["object"]))
    else:                                # Pack A format
        order = _embedded_order(spec)
        for name, drawing in spec["drawings"].items():
            targets[drawing["file"]].append((drawing["file"], "cdxml", None))
        for container, ids in key.get("embedded_copies", {}).items():
            for eid in ids:
                file, n = order[eid]
                targets[container].append((file, "embedded", n))
    entries = []
    for e in key["entries"]:
        story = e["location"].get("story")
        if e["container"] in targets:
            places = targets[e["container"]]
        else:
            places = [(e["container"], "docx", None)]
        for file, kind, obj in places:
            cell = None
            if kind == "docx" and story == "table":
                cell = (e["location"]["table"], e["location"]["row"], e["location"]["column"])
            entries.append(dict(key_id=e["id"], file=file, kind=kind, object=obj, story=story, cell=cell,
                                context=e["context"], start=e["start"], end=e["end"], text=e["text"],
                                tag=e["kind"], members=e.get("members") or [],
                                expect_class=e.get("expect_class"), expect_flags=e.get("expect_flags") or []))
    return entries, key.get("items", []), key


def _place(occ):
    w = occ["where"]
    if w["kind"] == "docx":
        cell = (w.get("table"), w.get("row"), w.get("col")) if w.get("story") == "table" else None
        return (occ["file"], "docx", None), cell
    if w["kind"] == "embedded":
        return (occ["file"], "embedded", w.get("object")), None
    return (occ["file"], "cdxml", None), None


def _align(context, scanned):
    """Return (scan_context, shift_fn) for a key context, or None. scanned: set of passage texts."""
    if context in scanned:
        return context, (lambda pos: pos)
    if "\t" + context in scanned:
        return "\t" + context, (lambda pos: pos + 1)
    # The key counts each footnote callout's number as a character of the paragraph; the reader
    # does not. A paragraph may hold several callouts (Pack D has one with two).
    for text in scanned:
        extra = len(context) - len(text)
        if not 0 < extra <= 6:
            continue
        dropped, j = [], 0
        for i, ch in enumerate(context):
            if j < len(text) and ch == text[j]:
                j += 1
            elif ch.isdigit():
                dropped.append(i)
            else:
                break
        else:
            if j == len(text) and len(dropped) == extra:
                return text, (lambda pos, dropped=tuple(dropped): pos - sum(1 for i in dropped if i < pos))
    return None


def compare(pack_dir: Path, occurrences_path: Path) -> dict:
    entries, want_items, key = expected(pack_dir)
    scan = json.loads(Path(occurrences_path).read_text(encoding="utf-8"))
    occs = scan["occurrences"]
    by_place = defaultdict(list)
    for o in occs:
        place, cell = _place(o)
        by_place[place].append((o, cell))
    contexts = {place: {o["context"] for o, _ in rows} for place, rows in by_place.items()}

    report = dict(missing=[], wrong_class=[], wrong_members=[], wrong_expectation=[], protected_as_reference=[],
                  unkeyed_reference=[], items_missing=[], items_unexpected=[], uncertain=[], counts=Counter())
    used = set()
    intended_spans = defaultdict(list)   # (place, context) -> [(start, end)]
    for e in entries:
        place = (e["file"], e["kind"], e["object"])
        aligned = _align(e["context"], contexts.get(place, set()))
        if aligned is None:
            if e["tag"] in INTENDED or e["tag"] == "u":
                report["missing"].append(dict(e, why="no scanned passage has this text"))
            else:
                report["counts"]["protected_not_listed"] += 1
            continue
        ctx, shift = aligned
        start, end = shift(e["start"]), shift(e["end"])
        rows = [(o, cell) for o, cell in by_place[place] if o["context"] == ctx
                and (e["cell"] is None or cell == e["cell"])]
        if e["tag"] in INTENDED or e["tag"] == "u":
            hits = [o for o, _ in rows if o["start"] == start and o["end"] == end and o["id"] not in used]
            if not hits:
                near = [(o["text"], o["start"], o["end"], o["class"]) for o, _ in rows
                        if o["start"] < end and start < o["end"]]
                report["missing"].append(dict(e, why="no token at this span", overlapping=near))
                continue
            o = hits[0]
            used.add(o["id"])
            intended_spans[(place, ctx, e["cell"])].append((start, end))
            report["counts"]["intended"] += 1
            if e["tag"] == "u":
                if o["class"] != "uncertain":
                    report["wrong_class"].append(dict(e, got=o["class"], rule=o["rule"], occ=o["id"]))
                continue
            if o["class"] not in ("reference", "uncertain"):
                report["wrong_class"].append(dict(e, got=o["class"], rule=o["rule"], occ=o["id"]))
            if sorted(e["members"]) != sorted(o.get("members") or []):
                report["wrong_members"].append(dict(e, got=o.get("members"), occ=o["id"]))
            if e["expect_class"] and o["class"] != e["expect_class"]:
                report["wrong_expectation"].append(dict(e, got=o["class"], rule=o["rule"], occ=o["id"]))
            if any(f not in o.get("flags", []) for f in e["expect_flags"]):
                report["wrong_expectation"].append(dict(e, got_flags=o.get("flags"), occ=o["id"]))
            report["counts"]["intended_" + o["class"]] += 1
            if o["class"] == "uncertain":
                report["uncertain"].append(dict(key_id=e["key_id"], file=e["file"], text=e["text"], rule=o["rule"],
                                                expected=bool(e["expect_class"] == "uncertain"), context=ctx[:80]))
        else:
            over = [o for o, _ in rows if o["start"] < end and start < o["end"]]
            report["counts"]["protected"] += 1
            if any(o["class"] == "reference" for o in over):
                report["protected_as_reference"].append(dict(e, got=[(o["id"], o["text"], o["rule"]) for o in over]))
            elif any(o["class"] == "uncertain" for o in over):
                report["counts"]["protected_uncertain"] += 1
                if e["expect_class"] == "protected":
                    report["wrong_expectation"].append(dict(e, got="uncertain"))
            else:
                report["counts"]["protected_ok"] += 1
    for o in occs:
        if o["class"] == "reference" and o["id"] not in used:
            report["unkeyed_reference"].append(dict(occ=o["id"], file=o["file"], where=o["where"], text=o["text"],
                                                    rule=o["rule"], context=o["context"][:100]))
    got_items = scan.get("items", [])
    matched = set()
    for want in want_items:
        hit = None
        for i, g in enumerate(got_items):
            if i in matched or g["kind"] != want["kind"]:
                continue
            if want.get("file") and g.get("file") != want["file"]:
                continue
            if want.get("detail_contains") and want["detail_contains"].lower() not in (g.get("detail") or "").lower():
                continue
            hit = i
            break
        if hit is None:
            report["items_missing"].append(want)
        else:
            matched.add(hit)
    wanted_kinds = {(w["kind"], w.get("file")) for w in want_items}
    for i, g in enumerate(got_items):
        if i not in matched and (g["kind"], g.get("file")) not in wanted_kinds \
                and (g["kind"], None) not in wanted_kinds:
            report["items_unexpected"].append(dict(kind=g["kind"], file=g.get("file"), detail=g.get("detail")))
    c = report["counts"]
    decided = c["intended_reference"] + c["intended_uncertain"]
    report["metrics"] = dict(
        intended=c["intended"], found=decided, missing=len(report["missing"]),
        by_rule_reference=c["intended_reference"], queued_uncertain=c["intended_uncertain"],
        pre_review_accuracy=round(c["intended_reference"] / max(1, len([e for e in entries if e["tag"] in INTENDED])), 4),
        protected=c["protected"] + c["protected_not_listed"], protected_kept=c["protected_ok"] + c["protected_not_listed"],
        protected_queued=c["protected_uncertain"], protected_as_reference=len(report["protected_as_reference"]))
    report["counts"] = dict(c)
    report["hard_failures"] = {k: len(report[k]) for k in ("missing", "wrong_class", "wrong_members",
                               "wrong_expectation", "protected_as_reference", "unkeyed_reference", "items_missing")
                               if report[k]}
    return report


def main(argv=None):
    import argparse
    import sys
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("pack_dir")
    ap.add_argument("occurrences")
    ap.add_argument("--json")
    a = ap.parse_args(argv)
    r = compare(Path(a.pack_dir), Path(a.occurrences))
    print(json.dumps(r["metrics"], indent=1))
    for k in ("missing", "wrong_class", "wrong_members", "wrong_expectation", "protected_as_reference",
              "unkeyed_reference", "items_missing", "items_unexpected"):
        print("%s: %d" % (k, len(r[k])))
        for row in r[k][:40]:
            slim = {x: row[x] for x in row if x in ("key_id", "file", "text", "tag", "got", "rule", "why", "overlapping",
                                                     "occ", "kind", "detail", "detail_contains", "context", "got_flags", "where")}
            if "context" in slim:
                slim["context"] = slim["context"][:70]
            print("   ", json.dumps(slim, ensure_ascii=False))
    print("uncertain intended (%d):" % len(r["uncertain"]))
    for row in r["uncertain"]:
        print("   ", json.dumps(row, ensure_ascii=False))
    if a.json:
        Path(a.json).write_text(json.dumps(r, indent=1, ensure_ascii=False, default=str), encoding="utf-8")
    return 1 if r["hard_failures"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
