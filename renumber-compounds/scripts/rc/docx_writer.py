"""Write approved Word text edits against the DOCX reader's original node map."""

from __future__ import annotations

from collections import defaultdict
from copy import copy, deepcopy
from io import BytesIO
from itertools import chain
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from . import docx_reader as reader
from .cdxml_writer import WriteRefused, _check_target, _checked_edits, _publish
from .docx_reader import MC, W


XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
DECLARATION = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _read_styles(package):
    # read_docx uses the styles relationship first, then the content-type override.
    types = reader.xml(package.read("[Content_Types].xml"))
    main = next(e.get("PartName").lstrip("/") for e in types if e.get("PartName")
                and e.get("ContentType", "").endswith("wordprocessingml.document.main+xml"))
    part = next((p for kind, p, external in reader.relationships(package, main).values()
                 if kind == "styles" and not external), None)
    if part is None:
        part = next((e.get("PartName").lstrip("/") for e in types if e.get("PartName")
                     and e.get("ContentType", "").endswith("wordprocessingml.styles+xml")), None)
    return reader.Styles(reader.xml(package.read(part)) if part else None)


def _twin_passage(primary, number, styles, paragraphs, fallback):
    part = primary.where["part"]
    if part not in paragraphs:
        root = primary.element.getroottree().getroot()
        paragraphs[part] = list(root.iter(W + "p"))
    element = paragraphs[part][number]
    if element not in fallback:
        # The public reader omits the fallback. Read its whole text box so even a
        # field beginning in an earlier paragraph contributes the correct flags.
        box = reader.ancestor(element, W + "txbxContent")
        doc = reader.Document()
        reader.read_part(box, part, "textbox", styles, doc)
        fallback.update((p.element, p) for p in doc.passages)
    return fallback[element]


def _node_spans(passage, edit, location):
    start, end = edit["start"], edit["end"]
    spans = []
    for seg in passage.covering(start, end):
        for flag, reason in (("tracked_insert", "tracked insertion"), ("field_result", "field result")):
            if flag in seg.flags:
                raise WriteRefused(f"{location}: {edit['old']!r} intersects a {reason}")
        left = seg.offset + max(start, seg.start) - seg.start
        right = seg.offset + min(end, seg.end) - seg.start
        spans.append((seg, left, right))
    if sum(right - left for _, left, right in spans) != end - start:
        raise WriteRefused(f"{location}: incomplete text-node map for {edit['old']!r}")
    if len(edit["new_parts"]) > 1:
        first = spans[0][0]
        parent = first.node.getparent()
        while parent is not first.run:
            if parent.tag not in (MC + "Choice", MC + "Fallback") or parent.getparent().tag != MC + "AlternateContent":
                raise WriteRefused(f"{location}: unexpected markup inside the run containing {edit['old']!r}")
            parent = parent.getparent().getparent()
    return spans


def _plan(doc, edits, styles, name):
    passages = {(p.where["part"], p.where["para"]): p for p in doc.passages}
    groups = defaultdict(list)
    for edit in edits:
        where = edit["where"]
        if where["kind"] != "docx":
            raise WriteRefused(f"{name}: cannot apply a {where['kind']!r} edit to Word text")
        groups[where["part"], where["para"]].append(edit)

    pending, trees = [], {}
    paragraphs, fallback = {}, {}
    for address, group in groups.items():
        part, para = address
        location = f"{name}, {part} paragraph {para}"
        if address not in passages:
            raise WriteRefused(f"{location}: passage no longer exists at the scanned address")
        primary = passages[address]
        twin = primary.where.get("twin_para")
        for edit in group:
            scanned = edit["where"].get("twin_para")
            if twin != scanned:
                raise WriteRefused(f"{location}: expected text box twin {scanned}, found {twin}")
        copies = [(primary, location)]
        if twin is not None:
            copies.append((_twin_passage(primary, twin, styles, paragraphs, fallback),
                           f"{location}, twin paragraph {twin}"))
        for passage, loc in copies:
            for edit in _checked_edits(loc, passage.text, group):
                pending.append((_node_spans(passage, edit, loc), edit["new_parts"], passage.style_id))
        trees[part] = primary.element.getroottree()
    return pending, trees, fallback.values()


def _preserve_space(node):
    text = node.text or ""
    if text.startswith(" ") or text.endswith(" "):
        node.set(XML_SPACE, "preserve")


def _set_text(node, text):
    node.text = text
    _preserve_space(node)


def _replace_slice(node, left, right, new):
    if node.tag == W + "t":
        _set_text(node, node.text[:left] + new + node.text[right:])
    else:
        # The reader also maps literal run children, e.g. w:noBreakHyphen in a range.
        parent = node.getparent()
        if new:
            text_node = parent.makeelement(W + "t")
            _set_text(text_node, new)
            parent.replace(node, text_node)
        else:
            parent.remove(node)


def _has_content(run):
    return any(child.tag != W + "rPr" and (child.tag != W + "t" or child.text) for child in run)


def _run_shell(run):
    shell = run.makeelement(run.tag, attrib=run.attrib, nsmap=run.nsmap)
    props = run.find(W + "rPr")
    if props is not None:
        shell.append(deepcopy(props))
    return shell


def _run_for_split(child):
    parent = child.getparent()
    if parent.tag == W + "r":
        return parent
    # An inline compatibility choice can wrap text *inside* a run. Lift its
    # branches to run level so each replacement remains in the selected branch.
    alternate = parent.getparent()
    outer = _run_for_split(alternate)
    suffix = _run_shell(outer)
    for sibling in list(alternate.itersiblings()):
        suffix.append(sibling)
    outer.addnext(alternate)
    if _has_content(suffix):
        alternate.addnext(suffix)
    for branch in alternate.iterchildren(MC + "Choice", MC + "Fallback"):
        if len(branch):
            run = _run_shell(outer)
            for content in list(branch):
                run.append(content)
            branch.append(run)
    if not _has_content(outer):
        outer.getparent().remove(outer)
    return child.getparent()


def _inherits_bold(run, style_id, styles):
    char = reader.value(run.find(W + "rPr"), W + "rStyle", styles.default.get("character"))
    layers = [*styles.chain(char), *styles.chain(style_id), styles.defaults]
    for prop in ("b", "bCs"):
        for layer in layers:
            child = layer.find(W + prop) if layer is not None else None
            if child is not None:
                if child.get(W + "val", "true").lower() not in reader.OFF:
                    return True
                break
    return False


def _unbold(run, inherited):
    props = run.find(W + "rPr")
    if props is not None:
        for child in list(props):
            if child.tag in (W + "b", W + "bCs"):
                props.remove(child)
    if inherited:
        if props is None:
            props = etree.SubElement(run, W + "rPr")
        pos = next((i for i, p in enumerate(props) if p.tag not in (W + "rStyle", W + "rFonts")), len(props))
        for i, tag in enumerate(("b", "bCs"), pos):
            props.insert(i, props.makeelement(W + tag, {W + "val": "0"}))


def _insert_parts(run, first, parts, style_id, styles):
    seg, left, right = first
    node = seg.node
    suffix = _run_shell(run)
    if node.tag == W + "t":
        text = node.text
        if text[right:]:
            tail = deepcopy(node)
            _set_text(tail, text[right:])
            suffix.append(tail)
        _set_text(node, text[:left])
    # Moving the original siblings keeps other text nodes, fields and objects
    # on the correct side of the split, without cloning any of their contents.
    for child in list(node.itersiblings()):
        suffix.append(child)
    if node.tag != W + "t":
        node.getparent().remove(node)

    inherited = _inherits_bold(run, style_id, styles)
    after = run
    for part in parts:
        new_run = _run_shell(run)
        if not part["label"]:
            _unbold(new_run, inherited)
        _set_text(etree.SubElement(new_run, W + "t"), part["text"])
        if _has_content(new_run):
            after.addnext(new_run)
            after = new_run
    if _has_content(suffix):
        after.addnext(suffix)


def _apply(spans, parts, style_id, styles):
    # Later edits may already have changed the suffix of the first node. Its
    # original prefix and every reference needed by edits to the left still exist.
    first, left, right = spans[0]
    run = _run_for_split(first.node) if len(parts) > 1 else reader.ancestor(first.node, W + "r")
    runs = {reader.ancestor(seg.node, W + "r") for seg, _, _ in spans}
    for seg, start, end in reversed(spans[1:]):
        _replace_slice(seg.node, start, end, "")
    if len(parts) == 1:
        _replace_slice(first.node, left, right, parts[0]["text"])
    else:
        _insert_parts(run, spans[0], parts, style_id, styles)
    for touched in runs:
        if not _has_content(touched):
            touched.getparent().remove(touched)


def write_docx(source: Path, edits: list, target: Path) -> dict:
    """Write a new package after validating every edit, including text box twins."""
    source, target = Path(source), Path(target)
    _check_target(source, target)
    data = source.read_bytes()
    doc = reader.read_docx(data)
    changed = []
    if edits:
        stream = BytesIO()
        with ZipFile(BytesIO(data)) as original:
            styles = _read_styles(original)
            pending, trees, twins = _plan(doc, edits, styles, source.name)
            # Also preserve edge spaces on existing text which may become the
            # first or last child of a split run. Follow the reader's visibility
            # and protection flags for the original nodes in rewritten parts.
            for passage in chain(doc.passages, twins):
                if passage.where["part"] in trees:
                    for seg in passage.segments:
                        if seg.node.tag == W + "t" and not seg.flags:
                            _preserve_space(seg.node)
            for spans, parts, style_id in pending:
                _apply(spans, parts, style_id, styles)
            with ZipFile(stream, "w") as output:
                output.comment = original.comment
                for entry in original.infolist():
                    if entry.filename in trees:
                        content = DECLARATION + etree.tostring(trees[entry.filename], encoding="UTF-8",
                                                               xml_declaration=False, pretty_print=False)
                        changed.append(entry.filename)
                    else:
                        content = original.read(entry)
                    output.writestr(copy(entry), content)
        data = stream.getvalue()
    return {"file": source.name, "edits": len(edits), "parts_changed": changed, "sha256": _publish(target, data)}
