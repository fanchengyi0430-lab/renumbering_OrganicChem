from collections import defaultdict
import json
from pathlib import Path
import re

from . import decisions, mapping, store
from .labels import BASE, SHORTHAND, collapse, family_number, natural_key


def issue(row, status, records):
    is_item = "kind" in row
    detail = row["detail"] if is_item else row["context"]
    result = dict(id=row["id"], what="item" if is_item else "occurrence",
                  file=row["file"], where=row["where"], detail=detail)
    if status == "manual":
        result["reason"] = records[decisions.group(row)][row["id"]]["reason"]
        repair = row["repair"] if is_item else 'Check and update "%s" by hand at this location.' % row["text"]
        result["detail"] = detail + " " + repair
    return result


def render_members(old, members, mapped_families):
    if re.fullmatch(BASE, old):
        base = family_number(members[0])
        # A bare label that denotes an individual cannot also stand for its siblings.
        if set(members) == mapped_families[base] and (base not in members or len(members) == 1):
            return [dict(text=base, label=True)], ""
        return collapse(members, like=old), "family number became a list"

    parts = collapse(members, like=old)
    if SHORTHAND.fullmatch(old):
        note = "" if SHORTHAND.fullmatch(parts[0]["text"]) else "shorthand became a list"
    else:
        note = "range became a list" if len(parts) > 1 else ""
    return parts, note


def build_plan(workspace):
    ws = Path(workspace)
    raw = {key: (ws / (key + ".json")).read_bytes() for key in ("manifest", "occurrences")}
    for key, initial in (("decisions", decisions.empty), ("mapping", mapping.empty)):
        try:
            raw[key] = (ws / (key + ".json")).read_bytes()
        except FileNotFoundError:  # Workspaces produced before M3 had only the scan files.
            raw[key] = store.json_bytes(initial())
    manifest, inventory = store.decode_scan(raw["manifest"], raw["occurrences"])
    inputs = {key + "_sha256": store.digest(data) for key, data in raw.items()}
    records = json.loads(raw["decisions"])
    universe = mapping.known_labels(inventory, records)
    rows = mapping.validate(universe, mapping.table(json.loads(raw["mapping"])))
    mapped_families = defaultdict(set)
    for label in universe:
        new = rows.get(label, label)
        mapped_families[family_number(new)].add(new)
    # Stable identities: the scan's, then the register's for labels a decision confirmed, then new ones.
    book = store.read(ws, "register.json", {})
    ids = dict(book.get("ids", {}))
    ids.update((r["label"], r["id"]) for r in book.get("rows", []))
    ids.update(inventory.get("register_ids", {}))
    serial = max((int(v[1:]) for v in ids.values()), default=0)
    for label in universe:
        if label not in ids:
            serial += 1
            ids[label] = "K%03d" % serial
    per_label = {l: dict(id=ids[l], old=l, new=rows.get(l, l), edits={}) for l in universe}
    plan = dict(schema=1, inputs=inputs, sources=[dict(file=f["file"], sha256=f["sha256"]) for f in manifest["files"]],
                edits=[], kept=0, manual=[], unresolved=[], per_label=list(per_label.values()))
    last = {}
    for o in mapping.document_order(inventory["occurrences"]):
        passage = o["file"], store.json_bytes(o["where"])
        start, end, old = o["start"], o["end"], o["text"]
        if not (0 <= start < end <= len(o["context"])) or o["context"][start:end] != old:
            raise ValueError("%s has invalid text or offsets; rescan %s." % (o["id"], o["file"]))
        if passage in last and start < last[passage][0]:
            raise ValueError("Overlapping occurrences %s and %s in %s." % (last[passage][1], o["id"], o["file"]))
        last[passage] = end, o["id"]
        status = decisions.effective(o, records)
        if status in {"unresolved", "manual"}:
            plan[status].append(issue(o, status, records))
            continue
        old_members = o["members"] or [old]
        new_members = [rows.get(member, member) for member in old_members]
        if status == "exclude" or old_members == new_members:
            plan["kept"] += 1
            continue
        if o["members"]:
            parts, note = render_members(old, new_members, mapped_families)
        else:
            parts, note = [dict(text=new_members[0], label=True)], ""
        new = "".join(p["text"] for p in parts)
        if new == old:
            plan["kept"] += 1
            continue
        plan["edits"].append(dict(occurrence=o["id"], file=o["file"], where=o["where"], context=o["context"],
                                  start=start, end=end, old=old, new=new, new_parts=parts,
                                  members_old=old_members, members_new=new_members, note=note))
        for member in old_members:
            if member in rows:
                counts = per_label[member]["edits"]
                counts[o["file"]] = counts.get(o["file"], 0) + 1
    for item in inventory["items"]:
        status = decisions.effective(item, records)
        if status in {"open", "manual"}:
            plan["unresolved" if status == "open" else "manual"].append(issue(item, status, records))
    plan["plan_sha256"] = store.digest(store.json_bytes(plan))
    return plan
