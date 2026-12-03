"""Rebuild the miniature paper with the project's Windows Python and desktop applications."""

from __future__ import annotations

from collections import Counter, defaultdict
from contextlib import contextmanager
import ctypes
from dataclasses import dataclass
import gc
import hashlib
import itertools
import json
import os
from pathlib import Path
import re
import sys
import threading
import time
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import psutil
import pythoncom
import pywintypes
import win32clipboard
import win32com.client
import win32con
import win32gui
import win32process
import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docx.text.paragraph import Paragraph
from lxml import etree
from PIL import Image
from rdkit import Chem
from rdkit.Chem import rdDepictor

from cdxml_toolkit.chemistry_semantics import read_fragments
from cdxml_toolkit.mcp_runtime import native_io, native_renderer, office_objects
from cdxml_toolkit.mcp_runtime.figure_tools import compose_chemical_figure
from cdxml_toolkit.mcp_runtime.resource_lock import native_resource_lock
from cdxml_toolkit.office import doc_from_template, ole_embedder


# Lead, 2026-12-02: the same builder renders any pack written in Pack A's format (Pack C, the
# holdout). RENUMBER_PACK_DIR names the pack folder; the default is this file's own folder.
PACK = Path(os.environ.get("RENUMBER_PACK_DIR") or Path(__file__).resolve().parent).resolve()
SPEC = PACK / "spec.yaml"
BUILD = PACK / "build"
SCRATCH = Path(__file__).resolve().parents[2] / "records" / "scratch"
KINDS = ("c", "cp", "p", "pb", "ps")
TAG = re.compile(r"\{(?:(c|cp|p|pb|ps|fn):([^{}=]+)(?:=([^{}]+))?|PAGE)\}")
# [^\W_] is a Unicode letter or digit. An underscore is a boundary in this spec.
LABEL = re.compile(r"(?<![^\W_])(?:1[0-2]|[1-9])[a-c]?(?![^\W_])")


def require(condition, message):
    if not condition:
        raise ValueError(message)


def dump(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha256(path):
    with path.open("rb") as handle:
        return hashlib.file_digest(handle, "sha256").hexdigest()


@dataclass(frozen=True)
class Span:
    kind: str
    text: str
    members: tuple[str, ...] = ()

    @property
    def format(self):
        return self.kind in ("c", "pb"), self.kind == "ps"


def spans(source):
    start = 0
    for match in TAG.finditer(source):
        if start < match.start():
            yield Span("", source[start:match.start()])
        kind, text, members = match.groups()
        if kind is None:
            yield Span("field", "{PAGE}")
        else:
            yield Span(kind, text, tuple(members.split(",")) if members else ())
        start = match.end()
    if start < len(source):
        yield Span("", source[start:])


@dataclass
class Passage:
    key: str
    location: dict
    source: str


def document_passages(doc):
    yield Passage("header", {"story": "header"}, doc["header"])
    para = table = 0
    for block, item in enumerate(doc["body"], 1):
        if "table" in item:
            table += 1
            for row, cells in enumerate(item["table"], 1):
                for col, cell in enumerate(cells, 1):
                    loc = dict(story="table", block=block, table=table, row=row, column=col)
                    yield Passage(f"t{table}.r{row}.c{col}", loc, cell)
        else:
            para += 1  # Inline drawings also occupy body paragraphs.
            if "text" in item:
                yield Passage(f"p{para}", dict(story="body", block=block, paragraph=para), item["text"])
    for number, text in doc.get("footnotes", {}).items():
        yield Passage(f"fn{number}", dict(story="footnote", number=number), text)
    yield Passage("footer", {"story": "footer"}, doc["footer"])


def drawing_passages(drawing):
    for item in drawing["structures"]:
        cid = item["compound"]
        yield Passage(cid, dict(story="caption", compound=cid), item["caption"])
    for line, text in enumerate(drawing.get("text", []), 1):
        yield Passage(f"above{line}", dict(story="conditions", line=line), text)


def containers(spec):
    for doc in spec["documents"].values():
        yield doc["file"], list(document_passages(doc))
    for drawing in spec["drawings"].values():
        yield drawing["file"], list(drawing_passages(drawing))


def label_pattern(spec):
    # Every number in use, with any letter in use: for Pack A this is 1-12 with an optional a-c.
    numbers, letters = set(), set()
    for compound in spec["compounds"]:
        m = re.fullmatch(r"(\d+)([a-z]?)", str(compound["label"]))
        require(m, f"Label {compound['label']!r} is not a number with an optional letter")
        numbers.add(m[1])
        letters.add(m[2])
    letters.discard("")
    suffix = f"[{''.join(sorted(letters))}]?" if letters else ""
    return re.compile(r"(?<![^\W_])(?:" + "|".join(sorted(numbers, key=lambda n: (-len(n), n))) + ")" + suffix + r"(?![^\W_])")


def lint(spec):
    global LABEL
    LABEL = label_pattern(spec)
    errors = []
    expected_counts = {}
    for filename, passages in containers(spec):
        counts = Counter()
        for p in passages:
            bare = TAG.sub(lambda m: " " * len(m[0]), p.source)
            for token in LABEL.finditer(bare):
                errors.append(f"{filename} {p.key}, column {token.start() + 1}: "
                              f"untagged {token[0]!r} in {p.source!r}")
            if "{" in bare or "}" in bare:
                errors.append(f"{filename} {p.key}: unrecognized markup in {p.source!r}")
            counts.update(m[1] for m in TAG.finditer(p.source) if m[1] in KINDS)
        expected_counts[filename] = counts
    if errors:
        raise ValueError("Specification lint failed:\n" + "\n".join(errors))
    print("Spec lint: 0 untagged label tokens.", flush=True)
    return expected_counts


def answer_key(spec):
    entries = []
    carriers = defaultdict(list)
    for eid, obj in spec["embedded"].items():
        carriers[spec["drawings"][obj["drawing"]]["file"]].append(eid)
    for filename, passages in containers(spec):
        notes = {p.key: p for p in passages if p.location["story"] == "footnote"}
        visited_notes = set()

        def enter(p):
            parts = list(spans(p.source))
            context = "".join(s.text for s in parts)
            offset = ordinal = 0
            for s in parts:
                if s.kind in KINDS:
                    ordinal += 1
                    entries.append(dict(id=f"{Path(filename).stem}.{p.key}.{ordinal}",
                                        container=filename, passage=p.key, location=p.location,
                                        kind=s.kind, text=s.text, members=list(s.members),
                                        start=offset, end=offset + len(s.text), context=context))
                elif s.kind == "fn":
                    key = f"fn{s.text}"
                    require(key in notes and key not in visited_notes, f"Invalid footnote callout {key}")
                    visited_notes.add(key)
                    enter(notes[key])
                offset += len(s.text)

        for p in passages:
            if p.key not in notes:
                enter(p)
        require(visited_notes == notes.keys(), f"{filename}: unreferenced footnote")
    by_container = {name: Counter(e["kind"] for e in entries if e["container"] == name)
                    for name, _ in containers(spec)}
    counts = Counter(e["kind"] for e in entries)
    return dict(entries=entries, embedded_copies=dict(carriers), totals=dict(
        total=len(entries), per_kind={k: counts[k] for k in KINDS},
        per_container={name: {**{k: c[k] for k in KINDS}, "total": c.total()}
                       for name, c in by_container.items()}))


def check_counts(path, expected):
    key = json.loads(path.read_text(encoding="utf-8"))
    entries = key["entries"]
    require(len({e["id"] for e in entries}) == len(entries), "Duplicate answer-key ID")
    require({e["container"] for e in entries} == expected.keys(), "Answer-key containers differ")
    for name, spec_counts in expected.items():
        got = Counter(e["kind"] for e in entries if e["container"] == name)
        require(got == spec_counts, f"{name}: spec {spec_counts}, answer key {got}")
        require(key["totals"]["per_container"][name] == {**{k: got[k] for k in KINDS}, "total": got.total()},
                f"{name}: incorrect container totals")
        print(f"{name}: spec = answer key {dict(sorted(got.items()))}")
    counts = sum(expected.values(), Counter())
    require(key["totals"]["per_kind"] == counts and key["totals"]["total"] == len(entries),
            "Incorrect overall answer-key totals")
    print(f"All containers: spec = answer key {dict(sorted(counts.items()))}, total {len(entries)}")
    return key


def components(smiles):
    mol = Chem.MolFromSmiles(smiles)
    require(mol is not None, f"Invalid SMILES {smiles!r}")
    return [Chem.MolToSmiles(m, isomericSmiles=True) for m in Chem.GetMolFrags(mol, asMols=True)]


def structure_scene(cid, smiles, center):
    # Give each ion its own molecular graph, with one caption centered under the salt.
    graphs = []
    for part in components(smiles):
        mol = Chem.MolFromSmiles(part)
        rdDepictor.Compute2DCoords(mol, useRingTemplates=True)
        points = [(p[0] * 9.6, -p[1] * 9.6) for p in mol.GetConformer().GetPositions()]
        xs, ys = zip(*points)
        # Extra width for terminal heteroatom labels and charge marks.
        width = max(xs) - min(xs) + 22
        graphs.append((part, points, width, min(xs), (min(ys) + max(ys)) / 2))
    x, y = center
    left = x - (sum(g[2] for g in graphs) + 9 * (len(graphs) - 1)) / 2
    objects = []
    bottom = y
    for i, (part, pts, width, xmin, ymid) in enumerate(graphs, 1):
        coords = [[left + 11 + px - xmin, y + py - ymid] for px, py in pts]
        objects.append(dict(type="molecule", id=f"{cid}-{i}", smiles=part, coordinates=coords))
        bottom = max(bottom, *(p[1] for p in coords))
        left += width + 9
    return objects, [x, bottom + 23]


def scene_width(smiles):
    """Width structure_scene will give this compound, salts included."""
    widths = []
    for part in components(smiles):
        mol = Chem.MolFromSmiles(part)
        rdDepictor.Compute2DCoords(mol, useRingTemplates=True)
        xs = [p[0] * 9.6 for p in mol.GetConformer().GetPositions()]
        widths.append(max(xs) - min(xs) + 22)
    return sum(widths) + 9 * (len(widths) - 1)


def drawing_text(name, source, position):
    runs = [dict(text=s.text, bold=s.format[0], superscript=s.format[1]) for s in spans(source)]
    return dict(type="text", id=name, position=position, runs=runs, align="Center")


def compose(drawing, compounds, work, path):
    items = drawing["structures"]
    ids = [s["compound"] for s in items]
    reactants = drawing.get("arrow_after", [])
    objects, steps = [], []
    if reactants:
        require(ids[:len(reactants)] == reactants, f"{path.name}: unexpected reaction order")
        products = ids[len(reactants):]
        row_count = max(len(reactants) - 1, len(products))
        mid = 62 + (row_count - 1) * 47
        # Lead: the columns keep Pack A's positions when the structures fit, and move right when a
        # structure is wider than its slot (Pack D's benzyl azides overlapped at the fixed positions).
        wide = lambda group: max((scene_width(compounds[c]["smiles"]) for c in group), default=0)
        left_w, last_w, prod_w = wide(reactants[:-1]), wide(reactants[-1:]), wide(products)
        x_left = max(57, left_w / 2 + 8)
        plus_x = max(113, x_left + left_w / 2 + 14)
        x_last = max(173, plus_x + 14 + last_w / 2) if len(reactants) > 1 else max(173, last_w / 2 + 8)
        arrow_x = max(227, x_last + last_w / 2 + 14)
        x_prod = max(arrow_x + 263, arrow_x + 198 + 14 + prod_w / 2)
        positions = ([(x_left, 62 + 94 * i) for i in range(len(reactants) - 1)] + [(x_last, mid)] +
                     [(x_prod, 62 + 94 * i) for i in range(len(products))])
        if len(reactants) > 1:  # Lead: a lone reactant gets no plus sign (ChemDraw flags a stray one).
            objects.append(dict(type="symbol", id="plus", symbol="Plus", start=[plus_x - 3, mid - 3],
                                end=[plus_x + 3, mid + 3]))
        objects.append(dict(type="arrow", id="arrow", start=[arrow_x, mid], end=[arrow_x + 198, mid]))
    else:
        columns = 2 if len(items) == 4 else 3
        positions = [(74 + 165 * (i % columns), 62 + 95 * (i // columns)) for i in range(len(items))]
    molecule_ids = {}
    for item, position in zip(items, positions, strict=True):
        cid = item["compound"]
        graphs, anchor = structure_scene(cid, compounds[cid]["smiles"], position)
        molecule_ids[cid] = [o["id"] for o in graphs]
        objects.extend(graphs)
        objects.append(drawing_text(f"cap-{cid}", item["caption"], anchor))
    if reactants:
        above = []
        lines = drawing.get("text", [])
        for i, source in enumerate(lines):
            name = f"conditions-{i + 1}"
            above.append(name)
            objects.append(drawing_text(name, source, [arrow_x + 99, mid - 12 - 15 * (len(lines) - i - 1)]))
        steps.append(dict(reactants=[s for cid in reactants for s in molecule_ids[cid]],
                          products=[s for cid in products for s in molecule_ids[cid]],
                          arrows=["arrow"], above=above))
    scene = work / f"{path.stem}-scene.json"
    dump(scene, dict(version=1, style="acs1996", objects=objects, steps=steps))
    result = compose_chemical_figure(str(scene), str(path))
    collisions = result["metadata"]["component_overlap_candidates"]
    require(not collisions, f"{path.name}: overlapping objects {collisions}")


def caption_signature(runs):
    return tuple((ch, bold, sup) for text, bold, sup in runs for ch in text)


def verify_drawing(path, drawing, compounds):
    expected = Counter(s for item in drawing["structures"]
                       for s in components(compounds[item["compound"]]["smiles"]))
    got = Counter()
    for mol in Chem.MolsFromCDXMLFile(str(path)):
        require(mol is not None, f"{path.name}: unreadable molecular graph")
        got.update(components(Chem.MolToSmiles(mol, isomericSmiles=True)))
    require(got == expected, f"{path.name}: expected {expected}, read {got}")
    root = etree.parse(str(path)).getroot()
    captions = Counter()
    for text in root.xpath(".//t[not(ancestor::n)]"):
        runs = [(s.text or "", bool(int(s.get("face", 0)) & 1), bool(int(s.get("face", 0)) & 64))
                for s in text.findall("s")]
        captions[caption_signature(runs)] += 1
    wanted = Counter(caption_signature((s.text, *s.format) for s in spans(p.source))
                     for p in drawing_passages(drawing))
    require(wanted == captions, f"{path.name}: caption text or formatting differs "
            f"(missing {list((wanted - captions).elements())}, extra {list((captions - wanted).elements())})")
    return dict(components=sorted(got.elements()), captions=wanted.total())


def verify_layout(path, drawing, compounds):
    """Measure the objects in ChemDraw's saved coordinate system, including its font metrics."""
    root = etree.parse(str(path)).getroot()
    nodes = root.xpath(".//fragment[not(ancestor::fragment)] | .//t[not(ancestor::fragment)] | "
                       ".//arrow | .//graphic[@GraphicType='Symbol' and not(ancestor::fragment)]")
    boxes = {}
    text_boxes = {}
    arrows = []
    for node in nodes:
        ident = node.get("id")
        box = tuple(map(float, node.get("BoundingBox", "").split()))
        require(len(box) == 4, f"{path.name}: missing native bounds for {node.tag} {ident}")
        boxes[ident] = box
        if node.tag == "t":
            text_boxes["".join(s.text or "" for s in node.findall("s"))] = box
        if node.tag == "arrow":
            arrows.append(box)
    for (a, u), (b, v) in itertools.combinations(boxes.items(), 2):
        overlap_x = min(u[2], v[2]) - max(u[0], v[0])
        overlap_y = min(u[3], v[3]) - max(u[1], v[1])
        require(min(overlap_x, overlap_y) <= 0.5, f"{path.name}: native objects {a}, {b} overlap")
    by_smiles = {}
    for ident, mol in read_fragments(path):
        for part in components(Chem.MolToSmiles(mol)):
            by_smiles[part] = boxes[ident]
    for item in drawing["structures"]:
        cid = item["compound"]
        group = [by_smiles[s] for s in components(compounds[cid]["smiles"])]
        caption = "".join(s.text for s in spans(item["caption"]))
        left, top, right, _ = text_boxes[caption]
        center = (left + right) / 2
        require(min(b[0] for b in group) - 6 <= center <= max(b[2] for b in group) + 6
                and -0.5 <= top - max(b[3] for b in group) <= 35,
                f"{path.name}: caption {caption!r} is not directly beneath {cid}")
    if drawing.get("text"):
        require(len(arrows) == 1, f"{path.name}: expected one reaction arrow")
        a = arrows[0]
        for line in drawing["text"]:
            b = text_boxes["".join(s.text for s in spans(line))]
            require(b[3] <= (a[1] + a[3]) / 2 and a[0] < (b[0] + b[2]) / 2 < a[2],
                    f"{path.name}: conditions are not above the arrow")


def element(tag, **attributes):
    node = OxmlElement("w:" + tag)
    for name, value in attributes.items():
        node.set(qn("w:" + name), str(value))
    return node


def add_page_field(paragraph):
    paragraph.add_run()._r.append(element("fldChar", fldCharType="begin"))
    instruction = element("instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    paragraph.add_run()._r.append(instruction)
    paragraph.add_run()._r.append(element("fldChar", fldCharType="separate"))
    paragraph.add_run("1")
    paragraph.add_run()._r.append(element("fldChar", fldCharType="end"))


def fill_paragraph(paragraph, source, sequence):
    for s in spans(source):
        if s.kind == "field":
            add_page_field(paragraph)
            continue
        if s.kind == "fn":
            reference = paragraph.add_run()
            reference.font.superscript = True
            reference._r.append(element("footnoteReference", id=s.text))
            continue
        # Word coalesces adjacent runs with the same formatting on SaveAs.
        # Give all spans neutral boundaries. The names encode no answer-key information.
        order = next(sequence)
        paragraph._p.append(element("bookmarkStart", id=order, name=f"Span{order:04}"))
        run = paragraph.add_run(s.text)
        run.bold, run.font.superscript = s.format
        run.italic = False
        run.font.no_proof = True
        paragraph._p.append(element("bookmarkEnd", id=order))


def add_footnotes(template, notes, sequence):
    if not notes:
        return
    root = element("footnotes")
    for number, kind in [(-1, "separator"), (0, "continuationSeparator")]:
        note, p, r = element("footnote", id=number, type=kind), element("p"), element("r")
        r.append(element(kind))
        p.append(r)
        note.append(p)
        root.append(note)
    if "Footnote Text" not in template.styles:
        style = template.styles.add_style("Footnote Text", WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = template.styles["Normal"]
    template.styles["Footnote Text"].font.size = Pt(9)
    for number, source in notes.items():
        note, p = element("footnote", id=number), element("p")
        paragraph = Paragraph(p, template)
        paragraph.style = "Footnote Text"
        mark = paragraph.add_run()
        mark.font.superscript = True
        mark._r.append(element("footnoteRef"))
        paragraph.add_run().add_tab()
        fill_paragraph(paragraph, source, sequence)
        note.append(p)
        root.append(note)
    part = XmlPart(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES, root, template.part.package)
    template.part.relate_to(part, RT.FOOTNOTES)


def placeholder(eid):
    return f"[[drawing-{eid}]]"


def word_template(doc, target):
    template = Document()
    seq = itertools.count(1)
    section = template.sections[0]
    section.left_margin = section.right_margin = Inches(0.8)
    for name in ("Normal", "Title", "Heading 1", "Caption", "Header", "Footer"):
        font = template.styles[name].font
        font.name, font.bold, font.italic = "Arial", False, False
    template.styles["Normal"].font.size = Pt(10)
    template.styles["Normal"].paragraph_format.space_after = Pt(5)
    fill_paragraph(section.header.paragraphs[0], doc["header"], seq)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fill_paragraph(footer, doc["footer"], seq)
    for item in doc["body"]:
        if "embed" in item:
            template.add_paragraph(placeholder(item["embed"]))
        elif "table" in item:
            rows = item["table"]
            table = template.add_table(rows=len(rows), cols=len(rows[0]), style="Table Grid")
            for cells, row in zip(table.rows, rows, strict=True):
                for cell, source in zip(cells.cells, row, strict=True):
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_after = Pt(2)
                    fill_paragraph(p, source, seq)
        else:
            p = template.add_paragraph(style=item.get("style", "Normal"))
            if p.style.name == "Caption":
                # Captions below drawings stay with the preceding object; table captions precede a table.
                p.paragraph_format.keep_with_next = item["text"].startswith("{pb:Table")
            fill_paragraph(p, item["text"], seq)
    add_footnotes(template, doc.get("footnotes", {}), seq)
    template.save(target)


def on_off(node, default=False):
    return default if node is None else node.get(qn("w:val"), "1").lower() not in ("false", "off", "0")


def read_runs(p, in_note=False, note_numbers=None):
    """Read final OOXML, treating an actual page field and a footnote callout as distinct events."""
    result, code = [], None
    after_reference = False

    def field(instruction):
        require(re.fullmatch(r"\s*PAGE(?:\s+\\\*\s+MERGEFORMAT)?\s*", instruction, re.I),
                f"Unexpected Word field {instruction!r}")
        result.append(Span("field", "{PAGE}"))

    for node in p.iter():
        if node.tag == qn("w:fldSimple"):
            field(node.get(qn("w:instr"), ""))
        if node.tag != qn("w:r") or any(a.tag == qn("w:fldSimple") for a in node.iterancestors()):
            continue
        pr = node.find(qn("w:rPr"))
        bold = pr is not None and on_off(pr.find(qn("w:b")))
        sup = pr is not None and pr.find(qn("w:vertAlign")) is not None and (
            pr.find(qn("w:vertAlign")).get(qn("w:val")) == "superscript")
        text = []
        for child in node:
            if child.tag == qn("w:fldChar"):
                kind = child.get(qn("w:fldCharType"))
                if kind == "begin":
                    require(code is None, "Nested field")
                    code = ""
                elif kind == "end":
                    require(code is not None, "Missing field begin")
                    field(code)
                    code = None
            elif child.tag == qn("w:instrText") and code is not None:
                code += child.text or ""
            elif code is not None:
                continue  # The saved page number changes when Word paginates.
            elif child.tag == qn("w:footnoteReference"):
                native_id = child.get(qn("w:id"))
                require(note_numbers is not None and native_id in note_numbers,
                        f"Unknown Word footnote ID {native_id}")
                result.append(Span("fn", note_numbers[native_id]))
            elif child.tag == qn("w:footnoteRef") and in_note:
                after_reference = True
            elif child.tag == qn("w:tab"):
                if not after_reference:
                    text.append("\t")
                after_reference = False
            elif child.tag == qn("w:t"):
                after_reference = False
                text.append(child.text or "")
            elif child.tag in (qn("w:br"), qn("w:cr")):
                text.append("\n")
        if text:
            require(not (bold and sup), "Unexpected run with bold and superscript")
            require(pr is None or not on_off(pr.find(qn("w:i"))), "Unexpected italic text")
            result.append(Span("c" if bold else "ps" if sup else "", "".join(text)))
    require(code is None, "Unterminated PAGE field")
    return result


def verify_passage(p, passage, entries, note_numbers):
    actual = read_runs(p, passage.location["story"] == "footnote", note_numbers)
    expected = list(spans(passage.source))
    context = "".join(s.text for s in actual)
    require(context == "".join(s.text for s in expected),
            f"{passage.key}: text differs, read {context!r}, expected {passage.source!r}")

    def signature(parts):
        return [(ch, s.kind if s.kind in ("fn", "field") else s.format)
                for s in parts for ch in s.text]

    require(signature(expected) == signature(actual), f"{passage.key}: formatting or reference differs")
    offset, bounds = 0, {}
    for s in actual:
        bounds[offset, offset + len(s.text)] = s.format
        offset += len(s.text)
    for entry in entries:
        start, end = entry["start"], entry["end"]
        # Lead: Word may split one tag over several runs when it saves (it did for "1 mol %" in
        # Pack D). The entry must begin and end on run boundaries and every run in it must carry
        # the tag's formatting.
        inside = [(k, v) for k, v in bounds.items() if start <= k[0] and k[1] <= end]
        tiled = (bool(inside) and inside[0][0][0] == start and inside[-1][0][1] == end and
                 all(a[0][1] == b[0][0] for a, b in zip(inside, inside[1:])) and
                 all(v == Span(entry["kind"], "").format for _, v in inside))
        require(context == entry["context"] and context[start:end] == entry["text"] and tiled,
                f"{entry['id']}: answer-key text or formatting differs: {entry['kind']} "
                f"{entry['text']!r} at {start}-{end}, read {context[start:end]!r}, runs near it "
                f"{[(k, v) for k, v in bounds.items() if k[0] <= end and start <= k[1]]}")


def body_embeds(doc):
    return [item["embed"] for item in doc["body"] if "embed" in item]


def check_saved_text(path, doc, key):
    saved = Document(path)
    passages = {p.key: p for p in document_passages(doc)}
    # Word may renumber internal part IDs. Resolve the actual callouts, then check
    # the bodies they point to against the spec's displayed numbers.
    refs = [n.get(qn("w:id")) for n in saved.element.body.iter(qn("w:footnoteReference"))]
    numbers = [s.text for p in passages.values() for s in spans(p.source) if s.kind == "fn"]
    require(len(refs) == len(set(refs)) == len(numbers), f"{path.name}: wrong footnote callouts")
    note_numbers = dict(zip(refs, numbers, strict=True))
    grouped = defaultdict(list)
    for e in key["entries"]:
        if e["container"] == path.name:
            grouped[e["passage"]].append(e)
    seen = set()

    def check(p, name):
        verify_passage(p, passages[name], grouped[name], note_numbers)
        seen.add(name)

    # Word adds body-level bookmark markers (_GoBack) when it saves; only paragraphs and tables are blocks.
    blocks = [n for n in saved.element.body if n.tag in (qn("w:p"), qn("w:tbl"))]
    require(len(blocks) == len(doc["body"]), f"{path.name}: wrong body length {len(blocks)}")
    para = table = 0
    order = []
    for i, (node, wanted) in enumerate(zip(blocks, doc["body"], strict=True), 1):
        if "table" in wanted:
            require(node.tag == qn("w:tbl"), f"{path.name} block {i}: missing table")
            table += 1
            rows = node.findall(qn("w:tr"))
            for r, (row, cells) in enumerate(zip(rows, wanted["table"], strict=True), 1):
                for c, (tc, _) in enumerate(zip(row.findall(qn("w:tc")), cells, strict=True), 1):
                    cell_p, = tc.findall(qn("w:p"))
                    check(cell_p, f"t{table}.r{r}.c{c}")
            continue
        para += 1
        require(node.tag == qn("w:p"), f"{path.name} block {i}: expected paragraph")
        objects = node.findall(".//{urn:schemas-microsoft-com:office:office}OLEObject")
        if "embed" in wanted:
            require(len(objects) == 1 and objects[0].get("Type") == "Embed",
                    f"{wanted['embed']}: missing embedded OLE at body block {i}")
            require(not read_runs(node), f"{wanted['embed']}: extra text at inline drawing")
            order.append(objects[0].get(qn("r:id")))
        else:
            require(not objects, f"{path.name} block {i}: unexpected object")
            require(Paragraph(node, saved).style.name == wanted.get("style", "Normal"),
                    f"{path.name} block {i}: paragraph style differs")
            check(node, f"p{para}")
    section, = saved.sections
    for name, story in [("header", section.header), ("footer", section.footer)]:
        p, = story.paragraphs
        check(p._p, name)
    notes = doc.get("footnotes", {})
    if notes:
        root = etree.fromstring(saved.part.part_related_by(RT.FOOTNOTES).blob)
        actual = {n.get(qn("w:id")): n for n in root if n.get(qn("w:type"), "normal") == "normal"}
        require(actual.keys() == note_numbers.keys(), f"{path.name}: missing or unreferenced footnote")
        for native_id, note in actual.items():
            number = note_numbers[native_id]
            p, = note.findall(qn("w:p"))
            require(len(p.findall(".//" + qn("w:footnoteRef"))) == 1, f"Footnote {number}: no reference mark")
            check(p, f"fn{number}")
    require(seen == passages.keys(), f"{path.name}: unread locations {passages.keys() - seen}")
    print(f"{path.name}: {len(blocks)} body blocks, {table} tables, {len(notes)} footnotes, "
          f"header and PAGE footer; {sum(map(len, grouped.values()))} tags in order, one run each.")
    return order


def processes():
    names = {"winword.exe": "Word", "chemdraw.exe": "ChemDraw"}
    result = {v: [] for v in names.values()}
    for process in psutil.process_iter(["pid", "name"]):
        name = (process.info["name"] or "").lower()
        if name in names:
            result[names[name]].append(process.pid)
    return {k: sorted(v) for k, v in result.items()}


def check_processes(before):
    # COM servers can release their last window a little after Quit returns.
    gc.collect()
    deadline = time.monotonic() + 12
    after = processes()
    while after != before and time.monotonic() < deadline:
        pythoncom.PumpWaitingMessages()
        time.sleep(0.25)
        after = processes()
    print(f"Processes after: {after}", flush=True)
    require(after == before, f"Application processes differ: before {before}, after {after}")
    return after


@contextmanager
def watch_dialogs(pid):
    """Cancel and report modal warnings only on an application process we own."""
    stopped, dialogs = threading.Event(), {}

    def observe(hwnd, unused):
        if (win32process.GetWindowThreadProcessId(hwnd)[1] != pid or not win32gui.IsWindowVisible(hwnd)
                or not (win32gui.GetClassName(hwnd) in ("#32770", "NUIDialog")  # NUIDialog: Word's own message boxes
                        or win32gui.GetClassName(hwnd).startswith("bosa_sdm_"))):
            return True
        if hwnd not in dialogs:
            labels = [win32gui.GetWindowText(hwnd)]
            def label(child, _):
                if win32gui.GetClassName(child) == "Static":
                    labels.append(win32gui.GetWindowText(child))
                return True
            win32gui.EnumChildWindows(hwnd, label, None)
            dialogs[hwnd] = " ".join(filter(None, labels))
        win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
        return True

    def watch():
        while not stopped.wait(0.15):
            try:
                win32gui.EnumWindows(observe, None)
            except pywintypes.error:
                pass  # A window can disappear between enumeration and inspection.

    thread = threading.Thread(target=watch, daemon=True)
    thread.start()
    try:
        yield
    finally:
        stopped.set()
        thread.join()
        require(not dialogs, f"Native application displayed a dialog: {list(dialogs.values())}")


@contextmanager
def chemdraw_session():
    # The standard session assumes DispatchEx owns a new process. Check MainWindow
    # before allowing its cleanup to Quit: some COM servers reuse an existing PID.
    before = processes()["ChemDraw"]
    app, launched = native_renderer._acquire_application()
    with native_renderer.NativeRenderSession() as session:
        session.application = app
        hwnd = int(app.MainWindow or 0)
        if not hwnd:
            probe = app.Documents.Add()
            try:
                hwnd = int(app.MainWindow or 0)
            finally:
                probe.Close(False)
        pid = win32process.GetWindowThreadProcessId(hwnd)[1] if hwnd else None
        session.launched = bool(launched and pid is not None and pid not in before)
        session.was_visible = bool(app.Visible)
        prefs = app.Preferences
        session.original_transparent_pngs = prefs.TransparentPNGs
        session.original_png_resolution = prefs.PNGResolution
        if session.launched:
            app.Visible = False
        try:
            prefs.TransparentPNGs = False
            if session.launched:
                with watch_dialogs(pid):
                    yield session
            else:
                yield session
        finally:
            # PNG preferences can be shared across application instances.
            prefs.PNGResolution = session.original_png_resolution
            prefs.TransparentPNGs = session.original_transparent_pngs


@contextmanager
def drawing_document(session, path):
    doc = session.application.Documents.Open(str(path))
    try:
        yield doc
    finally:
        doc.Close(False)


@contextmanager
def word_session():
    word = win32com.client.DispatchEx("Word.Application")
    try:
        word.Visible = False
        word.DisplayAlerts = -1  # wdAlertsAll; a repair dialog must be observable.
        blank = word.Documents.Add(Visible=False)
        try:
            pid = win32process.GetWindowThreadProcessId(blank.Windows.Item(1).Hwnd)[1]
        finally:
            blank.Close(0)
        with watch_dialogs(pid):
            yield word
    finally:
        word.Quit(0)


@contextmanager
def word_document(word, path, read_only):
    doc = word.Documents.Open(FileName=str(path), ConfirmConversions=False, ReadOnly=read_only,
                              AddToRecentFiles=False, Visible=False, OpenAndRepair=False,
                              NoEncodingDialog=True)
    try:
        yield doc
    finally:
        doc.Close(0)


def native_drawings(spec, compounds, session, work, stage):
    native_files, version = {}, None
    for name, drawing in spec["drawings"].items():
        source = work / f"{name}-composed.cdxml"
        compose(drawing, compounds, work, source)
        verify_drawing(source, drawing, compounds)
        native_io.normalize_cdxml_staging(source)
        path = stage / drawing["file"]
        # Save a new native CDXML, then open the actual result and inspect it.
        session.render(source, path)
        root = etree.parse(str(path)).getroot()
        creator = root.get("CreationProgram")
        require(creator and "chemdraw" in creator.lower() and re.search(r"\d", creator),
                f"{path.name}: no version in ChemDraw's CreationProgram {creator!r}")
        require(version is None or version == creator, f"Inconsistent ChemDraw versions: {version}, {creator}")
        version = creator
        with drawing_document(session, path) as doc:
            warnings = int(doc.NumChemicalWarnings)
            require(warnings == 0, f"{path.name}: ChemDraw reports {warnings} chemical warnings")
        result = verify_drawing(path, drawing, compounds)
        verify_layout(path, drawing, compounds)
        session.render(path, stage / "proof" / f"{name}.png")
        with Image.open(stage / "proof" / f"{name}.png") as image:
            require(image.convert("L").getextrema()[0] < 128, f"{name}: blank native PNG")
        cdx = work / f"{name}.cdx"
        session.render(path, cdx)
        native_files[name] = dict(cdxml=path, cdx=cdx)
        print(f"{path.name}: native reopen/resave, {len(result['components'])} chemical components, "
              f"{result['captions']} captions, {warnings} chemical warnings, PNG rendered.", flush=True)
    return native_files, version


def fill_toolkit_objects(doc, embedded, files, session, work, methods):
    template = work / f"{Path(doc['file']).stem}-template.docx"
    word_template(doc, template)
    slots, items = [], {}
    for eid in body_embeds(doc):
        obj = embedded[eid]
        if obj["made_by"] != "toolkit":
            continue
        paths = files[obj["drawing"]]
        src = str(paths["cdxml"])
        slots.append({"placeholder": placeholder(eid), "file": src})
        if src not in items:
            preview = work / f"{eid}.emf"
            session.render(paths["cdxml"], preview)
            width, height = ole_embedder.content_size_emu({"path": src})
            items[src] = dict(ole_data=ole_embedder.build_ole_compound_file(paths["cdx"].read_bytes()),
                              emf_data=preview.read_bytes(), width_emu=width, height_emu=height)
    output = work / f"{Path(doc['file']).stem}-with-objects.docx"
    count, filled = doc_from_template.pass2_docx(str(template), str(output), slots, items)
    require(count == len(slots) and filled == {s["placeholder"] for s in slots},
            f"{doc['file']}: toolkit filled {filled}, expected {slots}")
    for eid in body_embeds(doc):
        if embedded[eid]["made_by"] == "toolkit":
            methods[eid] = dict(made_by="toolkit", method="cdxml_toolkit template embedder", attempts=[])
    return output


class PasteUnavailable(Exception):
    """The native copy or paste could not supply an editable inline object."""


@contextmanager
def open_clipboard(hwnd):
    deadline = time.monotonic() + 2
    while True:
        try:
            win32clipboard.OpenClipboard(hwnd)
            break
        except pywintypes.error:
            if time.monotonic() >= deadline:
                raise
            time.sleep(0.05)
    try:
        yield
    finally:
        win32clipboard.CloseClipboard()


def clipboard_snapshot(hwnd, handles=None):
    # These formats are byte-addressable HGLOBALs. An owner's private/delayed
    # objects or GDI handles cannot be restored by copying their handle values.
    memory_formats = {win32con.CF_TEXT, win32con.CF_OEMTEXT, win32con.CF_UNICODETEXT,
                      win32con.CF_LOCALE, win32con.CF_DIB, 17}  # CF_DIBV5
    with open_clipboard(hwnd):
        formats = []
        fmt = win32clipboard.EnumClipboardFormats(0)
        while fmt:
            formats.append(fmt)
            fmt = win32clipboard.EnumClipboardFormats(fmt)
        if not set(formats) <= memory_formats:
            raise PasteUnavailable(f"Cannot losslessly snapshot clipboard format(s) {sorted(set(formats) - memory_formats)}")
        data = {}
        for fmt in formats:
            handle = win32clipboard.GetClipboardDataHandle(fmt)
            data[fmt] = win32clipboard.GetGlobalMemory(handle)
            if handles is not None:
                # Preserve the native bytes, including terminators and the source locale.
                # SetClipboardData can later transfer the duplicate without re-encoding text.
                duplicate = ctypes.windll.ole32.OleDuplicateData
                duplicate.argtypes = (ctypes.c_void_p, ctypes.c_ushort, ctypes.c_uint)
                duplicate.restype = ctypes.c_void_p
                clone = duplicate(handle, fmt, 2)  # GMEM_MOVEABLE
                if not clone:
                    raise PasteUnavailable(f"Could not duplicate native clipboard format {fmt}")
                handles[fmt] = clone
        return data


@contextmanager
def saved_clipboard(hwnd):
    handles = {}
    try:
        try:
            snapshot = clipboard_snapshot(hwnd, handles)
        except pywintypes.error as e:
            raise PasteUnavailable(f"Clipboard snapshot unavailable: {e}") from e
        try:
            yield
        finally:
            # A failed restoration must never fall through to the file-insertion route.
            try:
                with open_clipboard(hwnd):
                    win32clipboard.EmptyClipboard()
                    for fmt in snapshot:
                        win32clipboard.SetClipboardData(fmt, handles[fmt])
                        del handles[fmt]  # Windows now owns this HGLOBAL.
                require(clipboard_snapshot(hwnd) == snapshot, "Restored clipboard bytes differ")
            except Exception as e:
                raise RuntimeError(f"Could not restore original clipboard: {e}") from e
    finally:
        for handle in handles.values():
            ctypes.windll.kernel32.GlobalFree(ctypes.c_void_p(handle))


def shape_identity(shape):
    require(shape.Type == 1, f"InlineShape.Type={shape.Type}, expected wdInlineShapeEmbeddedOLEObject (1)")
    progid = str(shape.OLEFormat.ProgID)
    # 64-bit Word with 64-bit ChemDraw reports "ChemDraw_x64.Document.6.0".
    require(progid.lower().startswith(("chemdraw.", "chemdraw_x64.")), f"Unexpected OLE program ID {progid!r}")
    return progid


def insert_application_object(doc, eid, paths, session):
    marker = doc.Content.Duplicate
    require(marker.Find.Execute(FindText=placeholder(eid), MatchWildcards=False, Wrap=0),
            f"{eid}: placeholder missing")
    start = marker.Start
    marker.Text = ""
    attempts = []
    try:
        with drawing_document(session, paths["cdx"]) as drawing:
            with saved_clipboard(doc.Windows.Item(1).Hwnd):
                try:
                    drawing.Objects.Copy()
                    doc.Range(start, start).PasteSpecial(Link=False, DataType=0, Placement=0, DisplayAsIcon=False)
                    inserted = doc.Range(start, start + 1).InlineShapes.Item(1)
                    shape_identity(inserted)
                except (pywintypes.com_error, AttributeError, TypeError, ValueError, IndexError) as e:
                    raise PasteUnavailable(str(e)) from e
        method = "ChemDraw Objects.Copy / Word PasteSpecial (OLE)"
    except PasteUnavailable as e:
        attempts.append({"method": "clipboard OLE", "reason": str(e)})
        print(f"{eid}: clipboard route unavailable: {e}", flush=True)
        # The placeholder occupied this entire paragraph. Remove any partial paste there.
        slot = doc.Range(start, start).Paragraphs.Item(1).Range.Duplicate
        slot.End -= 1
        if slot.End > slot.Start:
            slot.Delete()
        # Without ClassType, Word fails here with "The server application, source file, or item
        # cannot be found" (probe on 2026-12-02, Word 16.0.20625 x64, ChemDraw 23.1.1 x64).
        # Call it on the range's own collection: doc.InlineShapes.AddOLEObject(Range=...) ignores
        # Range for ChemDraw objects and inserts at the start of the document (same probe).
        inserted = doc.Range(start, start).InlineShapes.AddOLEObject(
            ClassType="ChemDraw.Document.6.0", FileName=str(paths["cdx"]),
            LinkToFile=False, DisplayAsIcon=False)
        shape_identity(inserted)
        method = "Word InlineShapes.AddOLEObject from native CDX"
    print(f"{eid}: created by {method}", flush=True)
    return dict(made_by="applications", method=method, attempts=attempts)


def save_with_word(word, doc_spec, embedded, files, session, work, stage, methods):
    template = fill_toolkit_objects(doc_spec, embedded, files, session, work, methods)
    output = stage / doc_spec["file"]
    ids = body_embeds(doc_spec)
    with word_document(word, template, False) as doc:
        for eid in ids:
            obj = embedded[eid]
            if obj["made_by"] == "applications":
                methods[eid] = insert_application_object(doc, eid, files[obj["drawing"]], session)
        require(doc.InlineShapes.Count == len(ids), f"{output.name}: incorrect count before save")
        width = doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin
        for i in range(1, len(ids) + 1):
            shape = doc.InlineShapes.Item(i)
            shape_identity(shape)
            if shape.Width > width:
                shape.LockAspectRatio = -1
                shape.Width = width
            shape.Range.ParagraphFormat.Alignment = 1  # wdAlignParagraphCenter
            shape.Range.ParagraphFormat.KeepWithNext = -1
        doc.Repaginate()
        doc.Sections.Item(1).Footers.Item(1).Range.Fields.Update()
        doc.SaveAs2(FileName=str(output), FileFormat=12, AddToRecentFiles=False)
    neutral_last_author(output)  # before Word reopens it below, and before any hash is taken
    pdf = stage / "proof" / (output.stem + ".pdf")
    facts = []
    with word_document(word, output, True) as reopened:
        require(reopened.InlineShapes.Count == len(ids), f"{output.name}: wrong count after reopening")
        for i, eid in enumerate(ids, 1):
            shape = reopened.InlineShapes.Item(i)
            facts.append(dict(id=eid, ordinal=i, prog_id=shape_identity(shape), inline_type=int(shape.Type),
                              width_pt=float(shape.Width), height_pt=float(shape.Height)))
        reopened.ExportAsFixedFormat(OutputFileName=str(pdf), ExportFormat=17, OpenAfterExport=False)
    native_io.validate_native_output(pdf, "pdf")
    return facts


NEUTRAL_AUTHOR = "Fixture builder"
LAST_AUTHOR = re.compile(rb"<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>")


def neutral_last_author(path):
    """Word writes the name of whoever saved the file. A fixture names nobody: replace it."""
    path, core = Path(path), "docProps/core.xml"
    with ZipFile(path) as package:
        members = [(info, package.read(info.filename)) for info in package.infolist()]
    require([info.filename for info, _ in members].count(core) == 1, f"{path.name}: no single {core}")
    temp = path.with_name(path.name + ".neutral")
    with ZipFile(temp, "w", ZIP_DEFLATED) as out:
        for info, data in members:
            if info.filename == core:
                data, count = LAST_AUTHOR.subn(b"<cp:lastModifiedBy>" + NEUTRAL_AUTHOR.encode() +
                                               b"</cp:lastModifiedBy>", data)
                require(count == 1, f"{path.name}: {count} last-modified-by fields")
            fresh = ZipInfo(info.filename, info.date_time)
            fresh.compress_type = ZIP_DEFLATED
            out.writestr(fresh, data)
    with ZipFile(temp) as package:
        require(package.testzip() is None and [i.filename for i in package.infolist()] ==
                [i.filename for i, _ in members], f"{path.name}: rewritten package differs")
    os.replace(temp, path)


def preview_info(package, part, work, eid):
    require(part is not None, f"{eid}: no linked preview in the Word package")
    data = package.read(part)
    ext = Path(part).suffix.lower()
    types = etree.fromstring(package.read("[Content_Types].xml"))
    types_by_ext = {n.get("Extension", "").lower(): n.get("ContentType") for n in types if n.get("Extension")}
    overrides = {n.get("PartName"): n.get("ContentType") for n in types if n.get("PartName")}
    content_type = overrides.get("/" + part, types_by_ext.get(ext[1:], ""))
    require(content_type.startswith("image/") and data, f"{eid}: invalid preview type {content_type!r}")
    if ext == ".emf":
        preview = work / f"{eid}-stored.emf"
        preview.write_bytes(data)
        native_io.validate_native_output(preview, "emf")
    elif ext == ".wmf":
        require(data.startswith((bytes.fromhex("d7cdc69a"), bytes.fromhex("01000900"),
                                 bytes.fromhex("02000900"))), f"{eid}: invalid WMF header")
    else:
        from io import BytesIO
        with Image.open(BytesIO(data)) as preview:
            preview.verify()
    return dict(preview_part=part, preview_content_type=content_type, preview_bytes=len(data))


def inspect_saved_objects(path, spec, doc, key, methods, facts, session, compounds, work):
    order = check_saved_text(path, doc, key)
    # This is the inventory/extraction stage of the toolkit's Office inspector.
    # Convert the stored CDX in the same controlled native session as the standalone files.
    source_hash, records = office_objects.scan_office_objects(path)
    require(source_hash == sha256(path), f"{path.name}: file changed during inspection")
    require([r["relationship_id"] for r in records] == order,
            f"{path.name}: toolkit inspection and Word package disagree on object count/order")
    results = []
    with ZipFile(path) as package:
        for eid, native, record in zip(body_embeds(doc), facts, records, strict=True):
            expected = spec["embedded"][eid]
            require(native["id"] == eid and native["ordinal"] == record["ordinal"]
                    and methods[eid]["made_by"] == expected["made_by"], f"{eid}: provenance or order differs")
            require(record["host_part"] == "word/document.xml", f"{eid}: wrong OLE host")
            drawing = spec["drawings"][expected["drawing"]]
            require(eid in key["embedded_copies"][drawing["file"]], f"{eid}: missing from answer key")
            cdx = work / f"{eid}-stored.cdx"
            cdx.write_bytes(record["_cdx_data"])
            native_io.validate_native_output(cdx, "cdx")
            readback = cdx.with_suffix(".cdxml")
            session.render(cdx, readback)
            chemistry = verify_drawing(readback, drawing, compounds)
            pic = preview_info(package, record["preview_part"], work, eid)
            info = {**native, **methods[eid], "document": path.name, "drawing": drawing["file"],
                    "toolkit_object_id": record["object_id"], "relationship_id": record["relationship_id"],
                    "embedding_part": record["embedding_part"],
                    "embedding_bytes": package.getinfo(record["embedding_part"]).file_size,
                    "embedding_sha256": record["embedding_sha256"], "cdx_bytes": cdx.stat().st_size,
                    **pic, "preview_sha256": record["preview_sha256"], "readback": chemistry,
                    "checks_passed": ["Word reopened with OpenAndRepair=False", "inline ChemDraw OLE in Word",
                                      "correct body position and creation method", "linked image preview",
                                      "toolkit-extracted CDX matches canonical isomeric SMILES and captions"]}
            results.append(info)
            print(f"{eid} {info['method']} | {native['prog_id']} | {record['embedding_part']} "
                  f"{info['embedding_bytes']} B (CDX {info['cdx_bytes']} B) | {pic['preview_part']} "
                  f"{pic['preview_content_type']} {pic['preview_bytes']} B | "
                  f"{native['width_pt']:.1f} x {native['height_pt']:.1f} pt | "
                  f"{len(chemistry['components'])} components, {chemistry['captions']} captions.", flush=True)
    return results


def run_native(spec, key, work, stage):
    compounds = {c["id"]: c for c in spec["compounds"]}
    methods, objects = {}, []
    print("Opening ChemDraw through the toolkit.", flush=True)
    with chemdraw_session() as session:
        files, cd_version = native_drawings(spec, compounds, session, work, stage)
        print(f"ChemDraw reports {cd_version}. Starting Word via DispatchEx.", flush=True)
        with word_session() as word:
            versions = dict(ChemDraw=cd_version, Word=dict(version=str(word.Version), build=str(word.Build)))
            print(f"Word reports version {word.Version}, build {word.Build}.", flush=True)
            for doc_name, doc in spec["documents"].items():
                expected = [eid for eid, obj in spec["embedded"].items() if obj["document"] == doc_name]
                require(Counter(body_embeds(doc)) == Counter(expected), f"{doc_name}: inconsistent embed list")
                facts = save_with_word(word, doc, spec["embedded"], files, session, work, stage, methods)
                objects.extend(inspect_saved_objects(stage / doc["file"], spec, doc, key, methods,
                                                     facts, session, compounds, work))
    return versions, objects


def publish(stage, work):
    # The only replaceable directory is the fixed Pack A build directory. Do not
    # follow a redirected build directory, even for a from-scratch rebuild.
    require(BUILD.resolve() == PACK / "build" and not BUILD.is_symlink() and not BUILD.is_junction(),
            f"Refusing to replace redirected directory {BUILD}")
    require(stage.resolve() == work.resolve() / "pack" and work.resolve().is_relative_to(SCRATCH.resolve()),
            f"Unexpected staging directory {stage}")
    backup = work / "previous-build"
    if BUILD.exists():
        require(BUILD.is_dir(), f"Expected a build directory at {BUILD}")
        BUILD.rename(backup)
    try:
        stage.rename(BUILD)
    except BaseException:
        if backup.exists():
            backup.rename(BUILD)
        raise


def main():
    fingerprint = sha256(SPEC)
    spec = yaml.safe_load(SPEC.read_text(encoding="utf-8"))
    counts = lint(spec)
    SCRATCH.mkdir(parents=True, exist_ok=True)
    os.environ["CHEMDRAW_NATIVE_TEMP"] = str(SCRATCH)
    with native_resource_lock("chemdraw_com", 60), native_io.ascii_workspace(prefix="pack-a-") as work:
        require(work.resolve().is_relative_to(SCRATCH.resolve()), "Native scratch is outside records/scratch")
        stage = work / "pack"
        (stage / "proof").mkdir(parents=True)
        key_path = stage / "answer_key.json"
        dump(key_path, answer_key(spec))
        key = check_counts(key_path, counts)
        before = processes()
        print(f"Processes before: {before}", flush=True)
        with office_objects.com_apartment():
            try:
                versions, objects = run_native(spec, key, work, stage)
            finally:
                after = check_processes(before)
        require(fingerprint == sha256(SPEC), "Specification changed during build")
        payload = {"answer_key.json"}
        for drawing in spec["drawings"].values():
            payload.update((drawing["file"], f"proof/{Path(drawing['file']).stem}.png"))
        for doc in spec["documents"].values():
            payload.update((doc["file"], f"proof/{Path(doc['file']).stem}.pdf"))
        actual = {p.relative_to(stage).as_posix() for p in stage.rglob("*") if p.is_file()}
        require(actual == payload, f"Output inventory differs: missing {payload - actual}, extra {actual - payload}")
        hashes = {name: sha256(stage / name) for name in sorted(payload)}
        dump(stage / "manifest.json", dict(pack=spec["pack"], spec_sha256=fingerprint, versions=versions,
                                           sha256=hashes, embedded=objects,
                                           processes=dict(before=before, after=after)))
        publish(stage, work)
        print(f"Published {len(hashes)} payload files and manifest.json.")
        print(f"manifest.json SHA-256 {sha256(BUILD / 'manifest.json')}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as error:
        # Include the original native error even when a subsequent cleanup check also failed.
        import traceback
        traceback.print_exception(error)
        sys.exit(1)
