from collections import Counter, defaultdict
import csv
import json
from pathlib import Path

from . import decisions, store
from .labels import PARTS, natural_key


def empty():
    return dict(schema=1, version=0, rows=[], note="")


def table(record):
    return distinct((r["old"], r["new"]) for r in record["rows"])


def validate(universe, proposed):
    universe = set(universe)
    for old, new in proposed.items():
        if old not in universe:
            raise ValueError("Unknown label %s in %s -> %s." % (old, old, new))
        if not isinstance(new, str) or not PARTS.fullmatch(new):
            raise ValueError("%s -> %s: the destination must be a single compound label." % (old, new))
    rows = {old: new for old, new in proposed.items() if old != new}
    owners = {}
    for old in sorted(rows, key=natural_key):
        new = rows[old]
        if new in universe and new not in rows:
            raise ValueError("%s -> %s collides with %s, which keeps its label. Add a row for %s." %
                             (old, new, new, new))
        if new in owners:
            raise ValueError("%s -> %s collides with %s -> %s." % (old, new, owners[new], new))
        owners[new] = old
    return {old: rows[old] for old in sorted(rows, key=natural_key)}


def known_labels(inventory, records):
    """Labels the scan established, plus the labels of references a decision has confirmed.

    A label that occurs only where the rules cannot settle it, such as a heading that is bold throughout,
    joins the mapping once the agent or the author decides that it is a reference.
    """
    known = set(inventory["labels"]["universe"])
    for o in inventory["occurrences"]:
        decision = records["occurrences"].get(o["id"])
        if decision and decision["decision"] in ("edit", "manual"):
            known.update(l for l in (o["members"] or [o["text"]]) if PARTS.fullmatch(l))
    return sorted(known, key=natural_key)


def register(inventory, rows, previous, universe=None):
    history = dict(previous.get("ids", {}))
    history.update((r["label"], r["id"]) for r in previous.get("rows", []))
    serial = max((int(v[1:]) for v in history.values()), default=0)
    linked = defaultdict(set)
    for drawing in inventory["drawings"]:
        for s in drawing["structures"]:
            if s["label"] and s["smiles"]:
                linked[s["label"]].add(s["smiles"])
    counts = Counter(label for o in inventory["occurrences"] for label in o["members"] or [o["text"]])
    current = []
    for label in sorted(universe or inventory["labels"]["universe"], key=natural_key):
        if label not in history:
            serial += 1
            history[label] = "K%03d" % serial
        smiles = next(iter(linked[label])) if len(linked[label]) == 1 else None
        current.append(dict(id=history[label], label=label, new_label=rows.get(label),
                            smiles=smiles, occurrences=counts[label]))
    return dict(schema=1, ids=history, rows=current)


def document_order(occurrences):
    """Body paragraph indices include table cells; drawing text follows its host anchor."""
    first = {}
    body_parts = {(o["file"], o["where"].get("part")) for o in occurrences if o["where"].get("story") == "body"}
    def position(o):
        w = o["where"]
        passage = o["file"], store.json_bytes(w)
        ordinal = first.setdefault(passage, len(first))
        part = w.get("host_part") or w.get("part", "")
        body = part == "word/document.xml" or (o["file"], part) in body_parts
        para = w.get("para")
        return (o["file"], 0 if body else 1, part, para if para is not None else float("inf"),
                w["kind"] == "embedded", w.get("object", 0), ordinal, o["start"])
    return sorted(occurrences, key=position)


def appearance(manifest, inventory, records, file):
    docs = [f["file"] for f in manifest["files"] if f["kind"] == "docx"]
    if file is None and docs:
        file = docs[0]
    if file not in docs:
        raise ValueError("Select a scanned DOCX for the appearance proposal: %s." % file)
    universe = known_labels(inventory, records)
    known = set(universe)
    seen = defaultdict(dict)
    def encounter(label):
        if label in known:
            prefix, number, _ = natural_key(label)
            order = seen[prefix]
            order.setdefault(number, len(order) + 1)
    for o in document_order([o for o in inventory["occurrences"] if o["file"] == file]):
        if decisions.effective(o, records) == "edit":
            for label in o["members"] or [o["text"]]:
                encounter(label)
    for label in universe:
        encounter(label)
    rows = {}
    for label in universe:
        prefix, number, letter = natural_key(label)
        rows[label] = prefix + str(seen[prefix][number]) + letter
    return rows


def swap(universe, a, b):
    for src in (a, b):
        if not PARTS.fullmatch(src) or natural_key(src)[2]:
            raise ValueError("Swap needs a number with optional prefix, got %r." % src)
    aims = {a: b, b: a}
    found, rows = set(), {}
    for label in universe:
        prefix, number, letter = natural_key(label)
        base = prefix + str(number)
        if base in aims:
            rows[label] = aims[base] + letter
            found.add(base)
    if not found:
        raise ValueError("No labels match either %s or %s." % (a, b))
    return rows


def distinct(pairs):
    rows = {}
    for old, new in pairs:
        if old in rows:
            raise ValueError("Repeated mapping row for %s." % old)
        rows[old] = new
    return rows


def imported(path):
    with Path(path).open(encoding="utf-8-sig", newline="") as f:
        if Path(path).suffix.lower() == ".json":
            rows = json.load(f, object_pairs_hook=distinct)
            if not isinstance(rows, dict):
                raise ValueError("Expected a JSON object mapping old labels to new labels.")
            return rows
        reader = csv.reader(f, strict=True)
        try:
            if next(reader, None) != ["old", "new"]:
                raise ValueError("Expected CSV columns old,new.")
            return distinct(reader)
        except csv.Error as exc:
            raise ValueError("Invalid mapping CSV: %s" % exc) from exc


def display(rows):
    print("old -> new")
    for old, new in rows.items():
        print("%s -> %s" % (old, new))


def command(ws, args):
    from .approval import publish_change

    manifest, inventory = store.read_workspace(ws)
    universe = known_labels(inventory, store.read(ws, "decisions.json", decisions.empty()))
    record = store.read(ws, "mapping.json", empty())
    before = table(record)
    rows = dict(before)
    if (args.write or args.file) and not args.propose:
        raise ValueError("--file and --write apply only to --propose appearance.")
    if args.show:
        display(rows)
        return
    if args.set:
        pairs = []
        for value in args.set:
            old, sep, new = value.partition("=")
            if not sep:
                raise ValueError("Expected OLD=NEW, got %r." % value)
            pairs.append((old, new))
        rows.update(distinct(pairs))
    elif args.swap:
        rows.update(swap(universe, *args.swap))
    elif args.from_file:
        rows.update(imported(args.from_file))
    elif args.propose:
        records = store.read(ws, "decisions.json", decisions.empty())
        rows = appearance(manifest, inventory, records, args.file)
    elif args.remove:
        for old in args.remove:
            if old not in universe and old not in before:
                raise ValueError("Unknown label %s." % old)
            rows.pop(old, None)
    elif args.clear:
        rows = {}
    rows = validate(universe, rows)
    display(rows)
    if (args.propose and not args.write) or rows == before:
        return
    record.update(version=record["version"] + 1, rows=[dict(old=k, new=v) for k, v in rows.items()])
    book = register(inventory, rows, store.read(ws, "register.json", {}), universe)
    publish_change(ws, "map", {"mapping.json": store.json_bytes(record), "register.json": store.json_bytes(book)})
