from __future__ import annotations

from collections import defaultdict

from . import store


RESTRICTED = {"tracked_insert", "field_result", "comment", "hidden", "locked", "not_editable_object"}
DEFAULT = {"reference": "edit", "protected": "exclude", "uncertain": "unresolved"}
ALLOWED = {"reference": {"exclude", "manual"}, "protected": {"edit"},
           "uncertain": {"edit", "exclude", "manual"}}


def empty():
    return {"schema": 1, "occurrences": {}, "items": {}}


def group(row):
    return "occurrences" if "class" in row else "items"


def validate(row, choice, *, previously_decided=False):
    flags = RESTRICTED.intersection(row.get("flags", []))
    if flags:
        if choice not in {"exclude", "manual"}:
            raise ValueError("%s has %s; only exclude or manual is allowed in release 1." %
                             (row["id"], ", ".join(sorted(flags))))
        return
    if "class" in row:
        # A matching span keeps its review even when a new scan changes the rule.
        allowed = {"edit", "exclude", "manual"} if previously_decided else ALLOWED[row["class"]]
    else:
        allowed = {"manual", "not-relevant"}
    if choice not in allowed:
        raise ValueError("%s cannot be %s; choose %s." % (row["id"], choice, " or ".join(sorted(allowed))))


def effective(row, records):
    decision = records[group(row)].get(row["id"])
    if decision:
        validate(row, decision["decision"], previously_decided=True)
        return decision["decision"]
    status = DEFAULT[row["class"]] if "class" in row else "open"
    if status == "edit" and RESTRICTED.intersection(row.get("flags", [])):
        return "unresolved"
    return status


def select(inventory, ids, where):
    if bool(ids) == bool(where):
        raise ValueError("Select IDs or one --where expression.")
    if ids:
        rows = {r["id"]: r for key in ("occurrences", "items") for r in inventory[key]}
        missing = [i for i in ids if i not in rows]
        if missing:
            raise ValueError("Unknown IDs: " + ", ".join(missing))
        return [rows[i] for i in dict.fromkeys(ids)]
    filters = []
    for term in where.split(","):
        key, sep, value = term.partition("=")
        key, value = key.strip(), value.strip()
        if not sep or not value or key not in {"class", "rule", "label", "file", "story", "flag", "kind"}:
            raise ValueError("Invalid --where condition: %s" % term)
        filters.append((key, value))
    def matches(row, key, value):
        if key == "label":
            return value == row.get("text") or value in row.get("members", [])
        if key == "flag":
            return value in row.get("flags", [])
        if key == "story":
            return value == row["where"].get("story")
        return row.get(key) == value
    category = "items" if any(k == "kind" for k, _ in filters) else "occurrences"
    return [r for r in inventory[category] if all(matches(r, k, v) for k, v in filters)]


def change(ws, args):
    from .approval import publish_change

    _, inventory = store.read_workspace(ws)
    rows = select(inventory, args.ids, args.where)
    print("Selected %d: %s" % (len(rows), ", ".join(r["id"] for r in rows)))
    if not rows:
        raise ValueError("No IDs matched the selection.")
    if len(rows) > 25 and not args.yes:
        raise ValueError("More than 25 IDs selected; review the selection and repeat with --yes.")
    if not args.clear:
        if not args.reason or not args.reason.strip() or not args.by:
            raise ValueError("--reason and --by are required for a decision.")
        for row in rows:
            validate(row, args.choice)
    records = store.read(ws, "decisions.json", empty())
    changed = 0
    at = store.now()
    for row in rows:
        target, rid = records[group(row)], row["id"]
        if args.clear:
            changed += target.pop(rid, None) is not None
        else:
            fields = dict(decision=args.choice, reason=args.reason, by=args.by)
            if any(target.get(rid, {}).get(k) != v for k, v in fields.items()):
                target[rid] = dict(fields, at=at)
                changed += 1
    if changed:
        publish_change(ws, "decide", {"decisions.json": store.json_bytes(records)})
    print("Decisions changed: %d" % changed)


def identity(row):
    # The ordinal was added after M3. The original host/object address and CDX
    # digest already identify the object when reconciling an older review.
    where = {k: v for k, v in row["where"].items() if k != "inline_ordinal"}
    place = row["file"], store.json_bytes(where)
    if "class" in row:
        return place + (row["start"], row["end"], row["text"])
    return place + (row["kind"], row["detail"])


def reconcile(previous, current, records):
    kept, messages = empty(), []
    for category in ("occurrences", "items"):
        old = {r["id"]: r for r in previous[category]}
        matches = defaultdict(list)
        for row in current[category]:
            matches[identity(row)].append(row)
        for rid, decision in records[category].items():
            candidates = matches.get(identity(old[rid]), []) if rid in old else []
            if len(candidates) != 1:
                messages.append("Dropped decision %s: no unique match after rescan." % rid)
                continue
            new = candidates[0]
            try:
                validate(new, decision["decision"], previously_decided=True)
            except ValueError as exc:
                messages.append("Dropped decision %s: %s" % (rid, exc))
                continue
            kept[category][new["id"]] = decision
            if new["id"] != rid:
                messages.append("Re-keyed decision %s -> %s." % (rid, new["id"]))
    return kept, messages
