"""Independent text, chemistry, byte and layout comparisons for saved drawings."""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import replace
from itertools import groupby
import re
from xml.parsers import expat

from . import cdxml_writer, classify
from .cdxml_reader import coordinates
from .labels import Segment


def caption_edits(drawing, edits):
    """Use scan order to address a fresh conversion whose XML IDs can be reassigned."""
    by_id = defaultdict(list)
    for e in edits:
        w = e["where"]
        by_id[w.get("text_id") or w["text_index"]].append(e)
    groups = [sorted(by_id.pop(t["text_id"] or i, []), key=lambda e: e["start"])
              for i, t in enumerate(drawing["text_objects"], 1)]
    if by_id:
        raise ValueError("An edited caption is missing from the scanned drawing")
    return groups


def revised_text(text, edits):
    out = text
    for e in reversed(edits):
        if text != e["context"] or text[e["start"]:e["end"]] != e["old"]:
            raise ValueError(f"Source caption {text!r} differs from the approved caption {e['context']!r}")
        out = out[:e["start"]] + e["new"] + out[e["end"]:]
    return out


def expected_passage(p, edits):
    if not edits:
        return p
    text = revised_text(p.text, edits)
    formats = [s.format for s in p.segments for _ in range(s.end - s.start)]
    for e in reversed(edits):
        a, b = e["start"], e["end"]
        formats[a:b] = [formats[a]] * len(e["new"])
    result = replace(p, text=text, segments=[])
    start = 0
    for fmt, items in groupby(formats):
        end = start + sum(1 for _ in items)
        result.segments.append(Segment(start, end, None, None, 0, fmt))
        start = end
    return result


def bold_spans(p):
    spans = []
    for s in p.segments:
        if s.format.bold and s.end > s.start:
            if spans and spans[-1][1] == s.start:
                spans[-1][1] = s.end
            else:
                spans.append([s.start, s.end])
    return spans


def structure_labels(structures, texts):
    attached = defaultdict(set)
    for p in texts:
        if p.structure:
            for token in p.tokens():
                if classify.drawing_class(classify.candidate(p, token))[0] == "reference":
                    attached[p.structure["fragment_id"]].update(token.labels)
    return Counter((f.smiles, tuple(sorted(attached[f.id]))) for f in structures)


def drawn_identity(fragment):
    """A structure as drawn, without IDs or coordinates: its atoms and the bonds between them.

    Used for a structure RDKit cannot read, such as one with R' groups or a mechanism sketch.
    """
    def atom(n):
        return (n.get("Element", "6"), n.get("NodeType", ""), n.get("Charge", ""), n.get("Isotope", ""),
                n.get("NumHydrogens", ""), "".join(n.itertext()).strip())
    atoms = {n.get("id"): atom(n) for n in fragment.iter("n")}
    nobody = ("", "", "", "", "", "")
    bonds = Counter((b.get("Order", "1"), b.get("Display", ""), b.get("Display2", ""),
                     tuple(sorted((atoms.get(b.get("B"), nobody), atoms.get(b.get("E"), nobody)))))
                    for b in fragment.iter("b"))
    return tuple(sorted(Counter(atoms.values()).items())), tuple(sorted(bonds.items()))


def unreadable(drawing):
    ids = {f.id for f in drawing.structures if f.smiles is None}
    return Counter(drawn_identity(n) for n in drawing.root.iter("fragment") if n.get("id") in ids)


def compare(checks, place, before, after, groups):
    if len(before.texts) != len(groups):
        raise ValueError("The source text object count differs from the scan")
    expected = [expected_passage(p, edits) for p, edits in zip(before.texts, groups)]
    if len(expected) != len(after.texts):
        checks.fail("V7", f"{place}: expected {len(expected)} text objects, found {len(after.texts)}")
    for n, (old, new) in enumerate(zip(expected, after.texts), 1):
        if (old.text, bold_spans(old)) != (new.text, bold_spans(new)):
            checks.fail("V7", f"{place}, text {n}: expected {old.text!r} bold {bold_spans(old)}, "
                        f"found {new.text!r} bold {bold_spans(new)}")
    if before.warnings or after.warnings:
        left, right = unreadable(before), unreadable(after)
        if left != right or len(before.warnings) != len(after.warnings):
            checks.fail("V7", f"{place}: a structure that RDKit cannot read differs between source and revision: "
                        + " ".join(before.warnings + after.warnings))
        else:
            checks.note("V7", "%s: %d structures cannot be read by RDKit (R groups or sketches). Their atoms and bonds "
                        "were compared as drawn and are unchanged." % (place, sum(left.values())))
    if Counter(f.smiles for f in before.structures) != Counter(f.smiles for f in after.structures):
        checks.fail("V7", f"{place}: the multiset of canonical SMILES changed")
    for tag, attr in (("b", "Display"), ("n", "Charge"), ("n", "Isotope")):
        def values(root):
            return Counter(n.get(attr) for n in root.iter(tag) if attr in n.attrib)
        left, right = values(before.root), values(after.root)
        if left != right:
            checks.fail("V7", f"{place}, {tag} {attr}: expected {dict(left)}, found {dict(right)}")
    wanted = structure_labels(before.structures, expected)
    found = structure_labels(after.structures, after.texts)
    if wanted != found:
        checks.fail("V7", f"{place}, structure labels: missing {dict(wanted-found)}, unexpected {dict(found-wanted)}")


# Expat supplies the offsets of the tags. Keep the tags themselves, including
# attribute spelling, and compare the raw gaps between the selected run interiors.
START_TAG = re.compile(rb"""<(?:[^>"']|"[^"]*"|'[^']*')*>""")


def outside_runs(data, selected):
    encoding = cdxml_writer._file_encoding(data)
    view = data.decode(encoding).encode("utf-8")
    parser = expat.ParserCreate("UTF-8")
    stack, interiors = [], []
    text_index = 0

    def start(tag, attrs):
        nonlocal text_index
        parent = stack[-1] if stack else None
        if tag == "t" and not any(s[0] == "n" for s in stack):
            text_index += 1
            stack.append([tag, text_index, 0])
        elif tag == "s" and parent and parent[0] == "t":
            start_byte = None
            if (parent[1], parent[2]) in selected:
                match = START_TAG.match(view, parser.CurrentByteIndex)
                if not match.group().endswith(b"/>"):
                    start_byte = match.end()
            parent[2] += 1
            stack.append((tag, start_byte, 0))
        else:
            stack.append([tag, None, 0])

    def end(tag):
        _, begin, _ = stack.pop()
        if tag == "s" and begin is not None:
            interiors.append((begin, parser.CurrentByteIndex))

    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.Parse(view, True)
    if data != view and interiors:
        cuts = {n for span in interiors for n in span}
        offsets = cdxml_writer._source_offsets(data, encoding, cuts)
        interiors = [(offsets[a], offsets[b]) for a, b in interiors]
    cursor, gaps = 0, []
    for a, b in interiors:
        gaps.append(data[cursor:a])
        cursor = b
    gaps.append(data[cursor:])
    return gaps


def compare_bytes(checks, place, raw_before, raw_after, before, groups):
    selected = {(index, i) for index, (p, edits) in enumerate(zip(before.texts, groups), 1)
                for i, s in enumerate(p.segments) if s.start < s.end and any(
                    s.start < e["end"] and e["start"] < s.end for e in edits)}
    if outside_runs(raw_before, selected) != outside_runs(raw_after, selected):
        checks.fail("V7", f"{place}: bytes outside the edited style runs changed")


def estimated_box(p, old_text):
    x1, y1, x2, y2 = p.box
    delta = (x2 - x1) * (len(p.text) / len(old_text) - 1)
    justify = p.element.get("Justification") or p.element.getroottree().getroot().get("CaptionJustification", "Left")
    share_left = {"center": 0.5, "right": 1}.get(justify.lower(), 0)
    return x1 - share_left * delta, y1, x2 + (1 - share_left) * delta, y2


def intersects(a, b):
    # Inset both boxes by one point, ignoring contact along an edge.
    return (max(a[0], b[0]) + 1 < min(a[2], b[2]) - 1 and
            max(a[1], b[1]) + 1 < min(a[3], b[3]) - 1)


def layout(checks, place, drawing, scanned, groups, standalone, accept):
    if len(drawing.texts) != len(groups):
        raise ValueError("Cannot locate all caption boxes in the revised drawing")
    boxes, pages = [], []
    for p, t, group in zip(drawing.texts, scanned["text_objects"], groups):
        boxes.append(estimated_box(p, t["text"]) if standalone and group and p.box is not None else p.box)
        pages.append(next(p.element.iterancestors("page"), None))
    for i, group in enumerate(groups):
        if not group:
            continue
        p, box, page = drawing.texts[i], boxes[i], pages[i]
        name = f"{place}, caption {p.text!r} (text {i + 1})"
        if box is None or page is None:
            checks.fail("V10", f"{name}: missing caption or page geometry")
            continue
        bounds = coordinates(page, "BoundingBox", 4)
        if bounds is None and page.get("Width") and page.get("Height"):
            bounds = (0, 0, float(page.get("Width")), float(page.get("Height")))
        if bounds is None:
            checks.fail("V10", f"{name}: missing page bounds")
        elif not (bounds[0] <= box[0] <= box[2] <= bounds[2] and bounds[1] <= box[1] <= box[3] <= bounds[3]):
            checks.layout_finding(f"{name}, box {box} extends outside page {bounds}", accept)
        obstacles = [(f"structure {f.id}", f.box) for f in drawing.structures if f.page is page]
        obstacles.extend((f"text {j + 1} {q.text!r}", boxes[j]) for j, q in enumerate(drawing.texts)
                         if j != i and pages[j] is page)
        for other, rect in obstacles:
            if rect is None:
                checks.fail("V10", f"{name}: missing bounding box for {other}")
            elif intersects(box, rect):
                checks.layout_finding(f"{name}, box {box} overlaps {other}, box {rect}", accept)
