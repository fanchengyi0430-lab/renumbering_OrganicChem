from __future__ import annotations

from collections import Counter
import csv
from functools import lru_cache
from html import escape
import io
from itertools import groupby
from pathlib import Path
import re

from lxml import etree
from rdkit import Chem
from rdkit.Chem.Draw import rdMolDraw2D

from . import approval, decisions, mapping, store
from .plan import build_plan


def location(file, w):
    if w.get("kind") == "embedded":
        place = "Scheme in %s, object %s" % (file, w["object"])
        text = w.get("text_id") or w.get("text_index")
        return place + (", text %s" % text if text else "")
    if w.get("kind") == "cdxml":
        return "Drawing text %s" % (w.get("text_id") or w.get("text_index") or "(unnumbered)")
    story = w.get("story")
    if story == "table":
        return "Table %s, row %s, column %s" % (w["table"], w["row"], w["col"])
    if story in ("footnote", "endnote", "comment"):
        return "%s %s, paragraph %s" % (story, w.get("note", w.get("comment")), w["para"] + 1)
    if w.get("para") is not None:
        return "%s, paragraph %s" % (story or "document", w["para"] + 1)
    return "Whole file"


@lru_cache(maxsize=256)
def structure_svg(smiles):
    if not smiles:
        return ""
    mol = Chem.MolFromSmiles(smiles)
    if mol is None:
        return ""
    drawer = rdMolDraw2D.MolDraw2DSVG(150, 90)
    rdMolDraw2D.PrepareAndDrawMolecule(drawer, mol)
    drawer.FinishDrawing()
    root = etree.fromstring(drawer.GetDrawingText().encode("utf-8"))
    # HTML5 supplies the inline SVG namespace. Remove the XML-only namespace declarations.
    for element in root.iter():
        if isinstance(element.tag, str):
            element.tag = etree.QName(element).localname
            for key in list(element.attrib):
                if key.startswith("{"):
                    element.set(etree.QName(key).localname, element.attrib.pop(key))
    etree.cleanup_namespaces(root)
    root.set("role", "img")
    root.set("aria-label", "Structure " + smiles)
    return etree.tostring(root, encoding="unicode")


def table(headers, rows):
    head = "".join("<th>%s</th>" % escape(h) for h in headers)
    body = "".join("<tr>%s</tr>" % "".join("<td>%s</td>" % c for c in row) for row in rows)
    return "<table><thead><tr>%s</tr></thead><tbody>%s</tbody></table>" % (head, body)


def passage_html(edits, lookup):
    def gap(text):
        return escape(text if len(text) <= 160 else text[:80] + "…" + text[-80:])

    def label(text, bold):
        return "<b>%s</b>" % escape(text) if bold else escape(text)

    text = edits[0]["context"]
    chunks, cursor = [], 0
    for edit in edits:
        bold = lookup[edit["occurrence"]]["format"]["bold"]
        new = "".join(label(part["text"], bold and part["label"]) for part in edit["new_parts"])
        chunks.extend([gap(text[cursor:edit["start"]]), "<del>%s</del> <ins>%s</ins>" % (label(edit["old"], bold), new)])
        cursor = edit["end"]
    return "".join(chunks) + gap(text[cursor:])


def unresolved_section(plan, lookup):
    html = ["<h2>Unresolved</h2>"]
    for entry in plan["unresolved"]:
        row = lookup[entry["id"]]
        place = "%s, %s" % (row["file"], location(row["file"], row["where"]))
        if entry["what"] == "item":
            detail, why, choices = escape(row["detail"]), row["repair"], ("manual", "not-relevant")
        else:
            text, start, end = row["context"], row["start"], row["end"]
            detail = escape(text[:start]) + "<mark>" + escape(text[start:end]) + "</mark>" + escape(text[end:])
            why = row["reason"]
            choices = ("exclude", "manual") if row["flags"] else ("edit", "exclude")
        commands = ['decide %s --as %s --reason "…" --by agent|author' % (row["id"], choice) for choice in choices]
        html.append("<article><h3>%s · %s</h3><p>%s</p><p>%s</p>%s</article>" %
                    (escape(row["id"]), escape(place), detail, escape(why),
                     "".join("<p><code>%s</code></p>" % escape(cmd) for cmd in commands)))
    return html


STYLE = """
body{font:16px/1.5 system-ui,sans-serif;color:#20282a;max-width:68rem;margin:2rem auto;padding:0 1rem}
h1,h2,h3{line-height:1.2}h2{margin-top:2rem;border-bottom:1px solid #acb8bb}h3{font-size:1rem}
table{border-collapse:collapse;width:100%}td,th{padding:.4rem;text-align:left;border-bottom:1px solid #ccd2d3}
del{color:#76362e}ins{color:#155e45}mark{background:#ffebaa}code{overflow-wrap:anywhere}
article{margin:.7rem 0}article p{margin:.25rem 0}small{color:#474e52}svg{vertical-align:middle}
@media print{body{font-size:10pt;margin:0;max-width:none}thead{display:table-header-group}
tr,article{break-inside:avoid}h2,h3{break-after:avoid}details>ul{display:block}}
"""


def render(ws, plan, manifest, inventory, records):
    lookup = {r["id"]: r for key in ("occurrences", "items") for r in inventory[key]}
    book = mapping.register(inventory, {}, {"ids": {r["old"]: r["id"] for r in plan["per_label"]}},
                            [r["old"] for r in plan["per_label"]])
    structures = {r["label"]: r["smiles"] for r in book["rows"]}
    pending = Counter(i["what"] for i in plan["unresolved"])
    problems = approval.source_problems(ws)
    if not plan["edits"]:
        problems.append("The plan has zero edits.")
    status = ("Not ready: %d unresolved references, %d open items" % (pending["occurrence"], pending["item"])
              if pending or problems else "Ready to approve")
    html = ['<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Compound renumbering preview</title>',
            "<style>%s</style></head><body><h1>Compound renumbering preview</h1>" % STYLE,
            "<p>%s · %s</p><p><strong>%s</strong></p>" % (store.now()[:10], escape(str(ws)), status)]
    html.extend("<p>%s</p>" % escape(problem) for problem in problems)
    if pending:
        html.extend(unresolved_section(plan, lookup))
    html.append("<h2>Mapping</h2>")
    changed, unchanged = [], []
    for r in plan["per_label"]:
        if r["old"] == r["new"]:
            unchanged.append(r["old"])
        else:
            counts = ", ".join("%s: %s" % item for item in r["edits"].items()) or "0"
            changed.append([escape(r["old"]), escape(r["new"]), structure_svg(structures[r["old"]]), escape(counts)])
    html.append(table(["Old label", "New label", "Structure", "Edits by file"], changed))
    html.append("<p>Unchanged labels: %s</p><h2>Edits</h2>" % escape(", ".join(unchanged) or "none"))
    for file, edits in groupby(plan["edits"], key=lambda e: e["file"]):
        html.append("<h3>%s</h3>" % escape(file))
        for where, group in groupby(edits, key=lambda edit: edit["where"]):
            passage = list(group)
            notes = dict.fromkeys(e["note"] for e in passage if e["note"])
            html.append("<article><small>%s</small><p>%s</p>%s</article>" %
                        (escape(location(file, where)), passage_html(passage, lookup),
                         "".join("<small>%s</small>" % escape(note) for note in notes)))
    html.append("<h2>Left for the author</h2>")
    for row in plan["manual"]:
        html.append("<article><h3>%s · %s, %s</h3><p>%s</p><p>%s</p></article>" %
                    tuple(escape(v) for v in (row["id"], row["file"], location(row["file"], row["where"]),
                                               row["detail"], row["reason"])))
    if not plan["manual"]:
        html.append("<p>None.</p>")
    html.append("<h2>Not changed on purpose</h2>")
    protected = [o for o in inventory["occurrences"] if o["class"] == "protected"]
    counts = Counter(o["rule"] for o in protected)
    kept = Counter(o["rule"] for o in protected if decisions.effective(o, records) == "exclude")
    html.append(table(["Protection rule", "Scanned", "Kept by exclusion"],
                      [(escape(k), str(v), str(kept[k])) for k, v in sorted(counts.items())]))
    excluded = [(lookup[rid], d) for rid, d in records["occurrences"].items() if d["decision"] == "exclude"]
    html.append("<details><summary>Explicit exclusions (%d)</summary><ul>" % len(excluded))
    for row, d in excluded:
        html.append("<li>%s · %s, %s · %s · %s: %s</li>" % tuple(escape(v) for v in (
            row["id"], row["file"], location(row["file"], row["where"]), row["context"], d["by"], d["reason"])))
    html.append("</ul></details><h2>Source files</h2>")
    html.append(table(["File", "Bytes", "SHA-256 (first 12)"],
                      [(escape(f["file"]), str(f["size"]), escape(f["sha256"][:12])) for f in manifest["files"]]))
    html.append("<p>Plan SHA-256: <code>%s</code></p></body></html>" % escape(plan["plan_sha256"]))
    return "\n".join(html) + "\n"


def change_lists(plan):
    include_notes = any(e["note"] in {"shorthand became a list", "family number became a list"}
                        for e in plan["edits"])
    header = ["file", "location", "old", "new", "context"]
    if include_notes:
        header.append("note")
    rows = [header]
    for edit in plan["edits"]:
        row = [edit["file"], location(edit["file"], edit["where"]), edit["old"], edit["new"], edit["context"]]
        if include_notes:
            row.append(edit["note"])
        rows.append(row)
    csv_text = io.StringIO(newline="")
    csv.writer(csv_text, lineterminator="\r\n").writerows(rows)
    def md(value):
        safe = re.sub(r"([\\|*_\x60\[\]~])", r"\\\1", escape(value, quote=False))
        return "<br>".join(safe.splitlines())
    md_rows = ["| " + " | ".join(md(v) for v in row) + " |" for row in rows]
    md_rows.insert(1, "| " + " | ".join(["---"] * len(header)) + " |")
    return csv_text.getvalue().encode("utf-8-sig"), ("\n".join(md_rows) + "\n").encode("utf-8")


def write(workspace):
    ws = Path(workspace).resolve()
    manifest, inventory = store.read_workspace(ws)
    if not store.read(ws, "mapping.json", mapping.empty())["rows"]:
        raise ValueError("There is no mapping; add a mapping row before preview.")
    plan = build_plan(ws)
    html = render(ws, plan, manifest, inventory, store.read(ws, "decisions.json", decisions.empty()))
    csv_data, markdown = change_lists(plan)
    store.write_files(ws, {"plan.json": store.json_bytes(plan), "preview.html": html.encode("utf-8"),
                           "changes.csv": csv_data, "changes.md": markdown})
    print("Preview: %d edits, %d unresolved, %d manual." %
          (len(plan["edits"]), len(plan["unresolved"]), len(plan["manual"])))
    print(ws / "preview.html")
