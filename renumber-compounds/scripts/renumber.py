from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path
import sys

from rc import approval, decisions, mapping, scan, store
from rc.plan import build_plan


def status(ws):
    manifest, inventory = store.read_workspace(ws)
    records = store.read(ws, "decisions.json", decisions.empty())
    mapped = store.read(ws, "mapping.json", mapping.empty())
    sources = list(approval.source_status(manifest))
    files_match = all(match for _, match in sources)
    for file, matches in sources:
        print("%s: %s" % (file, "hash matches" if matches else "changed or missing"))
    classes = Counter(o["class"] for o in inventory["occurrences"])
    effective = Counter(decisions.effective(o, records) for o in inventory["occurrences"])
    for title, counts, keys in (("Class", classes, ("reference", "protected", "uncertain")),
                                ("Effective", effective, ("edit", "exclude", "manual", "unresolved"))):
        print("%s: %s" % (title, ", ".join("%d %s" % (counts[k], k) for k in keys)))
    opened = sum(decisions.effective(i, records) == "open" for i in inventory["items"])
    print("Open items: %d" % opened)
    print("Mapping: version %d, %d rows" % (mapped["version"], len(mapped["rows"])))
    exists = (ws / "preview.html").is_file()
    try:
        plan = build_plan(ws)
    except ValueError as exc:
        plan, problem = None, str(exc)
    current = exists and files_match and plan is not None and approval.preview_current(ws, plan)
    try:
        approved = plan is not None and approval.check_record(ws, plan)[0]
    except (OSError, ValueError, TypeError, AttributeError):
        approved = False
    print("Preview: %s" % ("current" if current else "stale" if exists else "absent"))
    print("Approval: %s" % ("valid" if approved else "invalid" if (ws / "approval.json").exists() else "absent"))
    if not files_match:
        step = "scan the changed source files again."
    elif plan is None:
        step = "correct the workspace: %s" % problem
    elif opened or effective["unresolved"]:
        step = "decide the unresolved references and open items."
    elif not mapped["rows"]:
        step = "map the compound labels."
    elif not current:
        step = "run preview and review the changes."
    elif not plan["edits"]:
        step = "review the mapping; the plan has zero edits."
    elif not approved:
        step = "review the preview and approve it in the author's own words."
    else:
        step = "the approved plan is ready for apply."
    print("Next: " + step)
    if opened or effective["unresolved"]:
        print("Run queue to list them in their sentences.")


def main(argv=None):
    parser = argparse.ArgumentParser(prog="renumber.py", description="Scan, map and review compound labels.")
    commands = parser.add_subparsers(dest="command", required=True)
    inventory = commands.add_parser("scan")
    inventory.add_argument("paths", nargs="+", metavar="PATH")
    inventory.add_argument("--workspace", type=Path)
    inventory.add_argument("--cdx-cache", type=Path, action="append", default=[])
    inventory.add_argument("--no-chemdraw", action="store_true")
    decide = commands.add_parser("decide")
    decide.add_argument("ids", nargs="*")
    decide.add_argument("--where")
    choices = decide.add_mutually_exclusive_group(required=True)
    choices.add_argument("--as", dest="choice", choices=("edit", "exclude", "manual", "not-relevant"))
    choices.add_argument("--clear", action="store_true")
    decide.add_argument("--reason")
    decide.add_argument("--by", choices=("agent", "author"))
    decide.add_argument("--yes", action="store_true")
    map_cmd = commands.add_parser("map")
    modes = map_cmd.add_mutually_exclusive_group(required=True)
    modes.add_argument("--set", nargs="+", metavar="OLD=NEW")
    modes.add_argument("--swap", nargs=2, metavar=("A", "B"))
    modes.add_argument("--from", dest="from_file", type=Path)
    modes.add_argument("--propose", choices=["appearance"])
    modes.add_argument("--remove", nargs="+", metavar="OLD")
    modes.add_argument("--clear", action="store_true")
    modes.add_argument("--show", action="store_true")
    map_cmd.add_argument("--file")
    map_cmd.add_argument("--write", action="store_true")
    approve = commands.add_parser("approve")
    approve.add_argument("--by", required=True)
    approve.add_argument("--statement", required=True)
    apply_cmd = commands.add_parser("apply")
    verify_cmd = commands.add_parser("verify")
    for p in (apply_cmd, verify_cmd):
        p.add_argument("--no-word", action="store_true")
    verify_cmd.add_argument("--accept-layout", metavar="REASON")
    queue_cmd = commands.add_parser("queue", help="list what still needs a decision")
    queue_cmd.add_argument("--all", action="store_true", help="also show what has been decided")
    for p in (decide, map_cmd, commands.add_parser("preview"), approve, apply_cmd, verify_cmd, commands.add_parser("status"),
              queue_cmd):
        p.add_argument("--workspace", type=Path, default=Path(".renumber"))
    args = parser.parse_args(argv)
    try:
        if args.command == "scan":
            ws, manifest, result = scan.scan(args.paths, args.workspace, args.cdx_cache, args.no_chemdraw)
            scan.summary(ws, manifest, result)
        elif args.command == "apply":
            from rc.apply import apply
            apply(args.workspace, args.no_word)
        else:
            ws = args.workspace.resolve()
            with store.locked(ws):
                if args.command == "decide":
                    decisions.change(ws, args)
                elif args.command == "map":
                    mapping.command(ws, args)
                elif args.command == "preview":
                    from rc import preview
                    preview.write(ws)
                elif args.command == "approve":
                    approval.approve(ws, args.by, args.statement)
                elif args.command == "queue":
                    from rc import queue
                    queue.show(ws, args.all)
                elif args.command == "verify":
                    from rc.verify import verify
                    return 0 if verify(ws, args.no_word, args.accept_layout) else 2
                else:
                    status(ws)
    except (ValueError, OSError, KeyError) as exc:
        print("Refused: %s" % exc, file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
