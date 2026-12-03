"""List what still needs a decision, in sentences an agent can read to the author."""
from __future__ import annotations

from . import decisions, store


def place(where):
    """A short human location. Paragraph, row and column numbers are one-based."""
    kind = where.get("kind")
    if kind == "cdxml":
        return "drawing text"
    if kind == "embedded":
        return "embedded drawing %s" % where.get("object", "?")
    story = where.get("story", "body")
    if story == "table":
        return "table %s, row %s, column %s" % (where.get("table"), where.get("row"), where.get("col"))
    if story in ("footnote", "endnote"):
        return "%s %s" % (story, where.get("note", ""))
    if story == "comment":
        return "comment"
    if story in ("header", "footer", "textbox"):
        return {"textbox": "text box"}.get(story, story)
    return "paragraph %d" % (where.get("para", 0) + 1)


def excerpt(row, width=110):
    """The sentence around the token, with the token between double angle marks."""
    text, start, end = row["context"], row["start"], row["end"]
    left = text[max(0, start - width):start]
    right = text[end:end + width]
    shown = "%s%s«%s»%s%s" % ("…" if start > width else "", left, text[start:end], right,
                                  "…" if end + width < len(text) else "")
    # A drawing text often has one entry per line; keep the excerpt on one line.
    return " / ".join(part.strip() for part in shown.splitlines() if part.strip())


def rows(ws, everything=False):
    _, inventory = store.read_workspace(ws)
    records = store.read(ws, "decisions.json", decisions.empty())
    occurrences, items = [], []
    for o in inventory["occurrences"]:
        status = decisions.effective(o, records)
        if status == "unresolved" or (everything and (status == "manual" or o["class"] == "uncertain")):
            occurrences.append((o, status))
    for i in inventory["items"]:
        status = decisions.effective(i, records)
        if status == "open" or everything:
            items.append((i, status))
    return occurrences, items


def show(ws, everything=False):
    occurrences, items = rows(ws, everything)
    if not occurrences and not items:
        print("Nothing is waiting for a decision.")
        return
    if occurrences:
        print("References that need a decision (%d). Choices: edit, exclude, manual." % len(occurrences)
              if not everything else "Uncertain references (%d)." % len(occurrences))
    for o, status in occurrences:
        flags = ", ".join(o["flags"])
        restricted = decisions.RESTRICTED.intersection(o["flags"])
        print("\n%s  %s, %s  [%s]" % (o["id"], o["file"], place(o["where"]), status))
        print("  " + excerpt(o))
        print("  rule %s: %s%s" % (o["rule"], o["reason"], "  flags: " + flags if flags else ""))
        if o.get("members"):
            print("  stands for: " + ", ".join(o["members"]))
        if restricted:
            print("  The scripts cannot edit this one (%s). Choices: exclude, manual." % ", ".join(sorted(restricted)))
    if items:
        print("\nItems that need a decision (%d). Choices: manual, not-relevant." % len(items)
              if not everything else "\nItems (%d)." % len(items))
    for i, status in items:
        print("\n%s  %s  %s  [%s]" % (i["id"], i["kind"], i["file"], status))
        print("  " + i["detail"])
        if i.get("repair"):
            print("  repair: " + i["repair"])
