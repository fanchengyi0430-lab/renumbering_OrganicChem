from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass
from math import hypot
from typing import Optional

from lxml import etree
from rdkit import Chem, RDLogger

# RDKit prints a line for every structure it cannot read. The reader records those itself.
RDLogger.DisableLog("rdApp.*")

from .labels import Format, Passage, Segment


def coordinates(element, attribute, size):
    try:
        values = tuple(map(float, element.get(attribute, "").split()))
        return values if len(values) == size else None
    except ValueError:
        return None


@dataclass
class Fragment:
    id: Optional[str]
    box: Optional[tuple]
    smiles: Optional[str]
    page: object


@dataclass
class DrawingText(Passage):
    position: Optional[tuple] = None
    box: Optional[tuple] = None
    distance: Optional[float] = None


@dataclass
class Drawing:
    structures: list
    texts: list
    warnings: list
    root: object = None


def fragment_smiles(root, frag):
    # RDKit may emit several molecules for one fragment. Isolate the fragment before
    # conversion so a failed molecule cannot shift the IDs of subsequent molecules.
    wrapper = etree.Element("CDXML", attrib=root.attrib)
    page = etree.SubElement(wrapper, "page")
    page.append(deepcopy(frag))
    try:
        mols = Chem.MolsFromCDXML(etree.tostring(wrapper))
        if mols and all(m is not None and m.GetNumAtoms() for m in mols):
            components = [s for m in mols for s in Chem.MolToSmiles(m, isomericSmiles=True).split(".")]
            return ".".join(sorted(components))
    except (ValueError, RuntimeError, OverflowError):
        pass
    return None


def nearest(box, fragments):
    if not box:
        return None, None
    left, top, right, bottom = box
    centre = (left + right) / 2
    ranked = []
    for frag in fragments:
        if frag.box is None:
            continue
        x1, y1, x2, y2 = frag.box
        above = x1 <= centre <= x2 and top >= y2
        distance = hypot(max(x1 - right, left - x2, 0), max(y1 - bottom, top - y2, 0))
        ranked.append((not above, distance, frag))
    if not ranked:
        return None, None
    # A distant object on a higher row must not mask a neighbour within the caption threshold.
    near = [r for r in ranked if r[1] <= 30]
    _, distance, frag = min(near or ranked, key=lambda r: r[:2])
    return frag, distance


def read_cdxml(data, where=None):
    where = where or {"kind": "cdxml"}
    if isinstance(data, str):
        data = data.encode("utf-8")
    parser = etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)
    root = etree.fromstring(data, parser)
    if root.tag != "CDXML":
        raise ValueError("Expected a CDXML root element")
    fragments, texts, warnings = [], [], []
    for node in root.xpath(".//fragment[not(ancestor::fragment) and not(ancestor::n)]"):
        box = coordinates(node, "BoundingBox", 4)
        if box is None:
            points = [p for n in node.iter("n") for p in [coordinates(n, "p", 2)] if p]
            if points:
                xs, ys = zip(*points)
                box = min(xs), min(ys), max(xs), max(ys)
        smiles = fragment_smiles(root, node)
        if smiles is None:
            warnings.append("RDKit could not read fragment %s." % node.get("id"))
        fragments.append(Fragment(node.get("id"), box, smiles, next(node.iterancestors("page"), None)))
    for node in root.xpath(".//t[not(ancestor::n)]"):
        position = coordinates(node, "p", 2)
        box = coordinates(node, "BoundingBox", 4)
        page = next(node.iterancestors("page"), None)
        frag, dist = nearest(box or (position + position if position else None),
                             [f for f in fragments if f.page is page])
        role = "caption" if dist is not None and dist <= 30 else "text"
        passage = DrawingText(dict(where, text_id=node.get("id"), role=role), node,
                              position=position, box=box, distance=dist)
        if role == "caption":
            passage.structure = dict(fragment_id=frag.id, smiles=frag.smiles, distance=round(dist, 4))
        chunks, start = [], 0
        for run in node.iterchildren("s"):
            text = run.text or ""
            face = int(run.get("face", "0"))
            alignment = face & 96  # Both bits together select chemical formula styling.
            fmt = Format(bool(face & 1), bool(face & 2), superscript=alignment == 64, subscript=alignment == 32)
            passage.segments.append(Segment(start, start + len(text), run, run, 0, fmt))
            chunks.append(text)
            start += len(text)
        passage.text = "".join(chunks)
        texts.append(passage)
    return Drawing(fragments, texts, warnings, root)
