from __future__ import annotations

from pathlib import Path

from . import decisions, mapping, store
from .plan import build_plan


def publish_change(ws, command, files):
    # Materialize the initial state on the first change to a pre-M3 workspace.
    if command != "scan":
        for name, factory in (("decisions.json", decisions.empty), ("mapping.json", mapping.empty)):
            if name not in files and not (ws / name).exists():
                files[name] = store.json_bytes(factory())
        if "register.json" not in files and not (ws / "register.json").exists():
            _, inventory = store.read_workspace(ws)
            rows = mapping.table(store.read(ws, "mapping.json", mapping.empty()))
            files["register.json"] = store.json_bytes(mapping.register(inventory, rows, {}))
    approved = (ws / "approval.json").is_file()
    if approved:
        record = store.read(ws, "approval.json")
        record.update(voided_by=command, voided_at=store.now())
        files.update({"approval.void.json": store.json_bytes(record), "approval.json": None})
    store.write_files(ws, files)
    if approved:
        print("Approval voided by %s; saved as approval.void.json." % command)


def inspect_sources(manifest):
    for entry in manifest["files"]:
        path = Path(manifest["root"]) / entry["file"]
        try:
            matches = store.digest(path.read_bytes()) == entry["sha256"]
        except OSError as exc:
            yield entry["file"], "Cannot read %s: %s" % (entry["file"], exc)
            continue
        yield entry["file"], None if matches else "Source changed or is missing: %s; scan again." % entry["file"]


def source_status(manifest):
    return ((file, problem is None) for file, problem in inspect_sources(manifest))


def preview_current(ws, plan):
    try:
        return (ws / "plan.json").read_bytes() == store.json_bytes(plan)
    except OSError:
        return False


def source_problems(ws):
    return [problem for _, problem in inspect_sources(store.read(ws, "manifest.json")) if problem]


def blockers(ws, plan):
    reasons = []
    if not (ws / "plan.json").exists():
        reasons.append("No plan.json; run preview.")
    elif not preview_current(ws, plan):
        reasons.append("Preview is stale; run preview again.")
    if plan["unresolved"]:
        _, inventory = store.read_workspace(ws)
        rows = {r["id"]: r for kind in ("occurrences", "items") for r in inventory[kind]}
        for issue in plan["unresolved"]:
            row = rows[issue["id"]]
            detail = ("%s: %s" % (row["kind"], row["detail"]) if "kind" in row else
                      "%r: %s" % (row["text"], row["reason"]))
            reasons.append("Unresolved: %s in %s, %s" % (row["id"], row["file"], detail))
    reasons.extend(source_problems(ws))
    if not plan["edits"]:
        reasons.append("The plan has zero edits.")
    return reasons


def approve(ws, by, statement):
    if not by.strip() or not statement.strip():
        raise ValueError("Supply --by and the author's own --statement.")
    plan = build_plan(ws)
    reasons = blockers(ws, plan)
    if reasons:
        raise ValueError("\n".join(reasons))
    record = dict(schema=1, plan_sha256=plan["plan_sha256"], inputs=plan["inputs"], sources=plan["sources"],
                  approved_by=by, statement=statement, at=store.now())
    store.write_files(ws, {"approval.json": store.json_bytes(record)})
    print("Approved plan %s by %s." % (plan["plan_sha256"], by))


def check_record(ws, plan, *, check_sources=True):
    if not (ws / "approval.json").is_file():
        return False, ["No current approval.json."]
    record = store.read(ws, "approval.json")
    if not isinstance(record, dict):
        return False, ["The approval record is incomplete."]
    reasons = source_problems(ws) if check_sources else []
    if any(record.get(key) != plan[key] for key in ("plan_sha256", "inputs", "sources")):
        reasons.append("Approval differs from the current plan.")
    if record.get("schema") != 1 or not all(isinstance(record.get(k), str) and record[k].strip()
                                           for k in ("approved_by", "statement", "at")):
        reasons.append("The approval record is incomplete.")
    if plan["unresolved"] or not plan["edits"]:
        reasons.append("The rebuilt plan has unresolved work or zero edits.")
    return not reasons, reasons


def check(workspace):
    ws = Path(workspace)
    try:
        with store.locked(ws):
            if not (ws / "approval.json").is_file():
                return False, ["No current approval.json."]
            return check_record(ws, build_plan(ws))
    except (OSError, ValueError, KeyError, TypeError) as exc:
        return False, [str(exc)]
