from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from io import BytesIO
import posixpath
from urllib.parse import unquote
from zipfile import ZipFile

from lxml import etree

from .labels import Format, Passage, Segment


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
VML = "{urn:schemas-microsoft-com:vml}"
O = "{urn:schemas-microsoft-com:office:office}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
STORIES = {"footnotes": "footnote", "endnotes": "endnote", "header": "header",
           "footer": "footer", "comments": "comment"}
OFF = {"0", "false", "off", "no"}


def xml(data):
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True))


def value(node, path, default=None):
    child = node.find(path) if node is not None else None
    return child.get(W + "val", default) if child is not None else default


def ancestor(node, tag):
    return next(node.iterancestors(tag), None)


def relationships(z, part):
    parent, name = posixpath.split(part)
    rels = posixpath.join(parent, "_rels", name + ".rels")
    if rels not in z.namelist():
        return {}
    result = {}
    for rel in xml(z.read(rels)):
        target = rel.get("Target", "")
        external = rel.get("TargetMode") == "External"
        if not external:
            target = posixpath.normpath(posixpath.join(parent, unquote(target))).lstrip("/")
        result[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], target, external)
    return result


class Styles:
    def __init__(self, root):
        self.styles, self.default = {}, {}
        self.defaults = None
        if root is not None:
            self.defaults = root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")
            for style in root.iter(W + "style"):
                sid = style.get(W + "styleId")
                self.styles[sid] = style
                if style.get(W + "default", "0").lower() not in OFF:
                    self.default[style.get(W + "type")] = sid

    def chain(self, sid):
        seen = set()
        while sid in self.styles and sid not in seen:
            seen.add(sid)
            style = self.styles[sid]
            yield style.find(W + "rPr")
            sid = value(style, W + "basedOn")

    def resolve(self, run, sid):
        pr = run.find(W + "rPr")
        char = value(pr, W + "rStyle", self.default.get("character"))
        layers = [pr, *self.chain(char), *self.chain(sid), self.defaults]

        def setting(name, default):
            for layer in layers:
                child = layer.find(W + name) if layer is not None else None
                if child is not None:
                    return child.get(W + "val", "true")
            return default

        align = setting("vertAlign", "baseline")
        return (Format(setting("b", "0").lower() not in OFF, setting("i", "0").lower() not in OFF,
                       align == "superscript", align == "subscript"), setting("vanish", "0").lower() not in OFF)


@dataclass
class Document:
    passages: list = field(default_factory=list)
    objects: list = field(default_factory=list)
    pictures: list = field(default_factory=list)
    deletions: list = field(default_factory=list)
    revisions: Counter = field(default_factory=Counter)
    mark_revisions: Counter = field(default_factory=Counter)
    protected: bool = False
    fields: list = field(default_factory=list)
    part_stories: dict = field(default_factory=dict)
    media: list = field(default_factory=list)
    twins: dict = field(default_factory=dict)


@dataclass
class Field:
    instruction: str = ""
    result: str = ""
    separated: bool = False


def children_in_paragraph(p):
    """Do not descend into embedded shapes or other paragraphs' stories."""
    skip = {W + n for n in ("p", "drawing", "pict", "object", "txbxContent", "pPr", "rPr")}
    def walk(el):
        for child in el:
            if child.tag in skip or ignored_branch(child):
                continue
            yield child
            yield from walk(child)
    return walk(p)


def ignored_branch(node):
    if node.tag not in (MC + "Choice", MC + "Fallback"):
        return False
    first = node.getparent().find(MC + "Choice")
    return first is not None and node is not first


def field_words(text):
    return tuple(text.strip().upper().split()[:1])


def read_paragraph(passage, styles, fields, doc):
    chunks = []
    deleted = Passage(passage.where, passage.element)
    offset = 0
    run_info = {}
    simple_fields = {}
    if all(f.separated for f in fields):
        for f in fields:
            f.result += "\n"
    literal = {W + "tab": "\t", W + "br": "\n", W + "cr": "\n", W + "noBreakHyphen": "\u2011"}
    for node in children_in_paragraph(passage.element):
        tag = node.tag
        deletion = next((a for a in node.iterancestors() if a.tag in (W + "del", W + "moveFrom")), None)
        if deletion is not None:
            if tag in (W + "delText", W + "t") or tag in literal:
                text = literal.get(tag, node.text or "")
                run = ancestor(node, W + "r")
                if run is not None and text:
                    start = len(deleted.text)
                    deleted.text += text
                    fmt, _ = styles.resolve(run, passage.style_id)
                    deleted.segments.append(Segment(start, start + len(text), run, node, 0, fmt))
            continue
        if tag == W + "fldSimple":
            item = Field(instruction=node.get(W + "instr", ""), separated=True)
            simple_fields[node] = item
            doc.fields.append((passage.where, item))
            continue
        if tag == W + "fldChar":
            mark = node.get(W + "fldCharType")
            if mark == "begin":
                fields.append(Field())
                doc.fields.append((passage.where, fields[-1]))
            elif fields and mark == "separate":
                fields[-1].separated = True
            elif fields and mark == "end":
                fields.pop()
            continue
        if tag == W + "instrText":
            if fields and not fields[-1].separated:
                fields[-1].instruction += node.text or ""
            continue
        if (tag != W + "t" and tag not in literal) or any(not f.separated for f in fields):
            continue
        run = ancestor(node, W + "r")
        if run is None:
            continue
        if run not in run_info:
            fmt, hidden = styles.resolve(run, passage.style_id)
            flags = set()
            if hidden:
                flags.add("hidden")
            for a in run.iterancestors():
                if a.tag in (W + "ins", W + "moveTo"):
                    flags.add("tracked_insert")
                if a.tag == W + "comment":
                    flags.add("comment")
                if a.tag == W + "sdt" and value(a, f"{W}sdtPr/{W}lock", "unlocked") != "unlocked":
                    flags.add("locked")
            run_info[run] = fmt, flags
        fmt, base = run_info[run]
        flags = set(base)
        simple = list(node.iterancestors(W + "fldSimple"))
        instructions = tuple(word for f in simple for word in field_words(f.get(W + "instr", "")))
        instructions += tuple(word for f in fields for word in field_words(f.instruction))
        if fields or simple:
            flags.add("field_result")
        text = literal.get(tag, node.text or "")
        if text:
            for f in fields:
                f.result += text
            for node_field in simple:
                if node_field in simple_fields:
                    simple_fields[node_field].result += text
            passage.segments.append(Segment(offset, offset + len(text), run, node, 0, fmt,
                                            tuple(sorted(flags)), instructions))
            chunks.append(text)
            offset += len(text)
    passage.text = "".join(chunks)
    visible = [s for s in passage.segments if passage.text[s.start:s.end].strip()]
    passage.all_bold = bool(visible) and all(s.format.bold for s in visible)
    if deleted.text:
        doc.deletions.append(deleted)


def table_cells(root):
    """Map the outer cell to its table, row, first grid column and grid-span width."""
    cells = {}
    tables = [t for t in root.iter(W + "tbl") if ancestor(t, W + "tbl") is None]
    for ti, table in enumerate(tables, 1):
        rows = [r for r in table.iter(W + "tr") if ancestor(r, W + "tbl") is table]
        for ri, row in enumerate(rows, 1):
            col = 1 + int(value(row, f"{W}trPr/{W}gridBefore", "0"))
            for cell in row.iter(W + "tc"):
                if ancestor(cell, W + "tr") is row:
                    width = int(value(cell, f"{W}tcPr/{W}gridSpan", "1"))
                    cells[cell] = (ti, ri, col, width)
                    col += width
    return cells


def textbox_twins(root, indices):
    twins, excluded = {}, set()
    for alt in root.iter(MC + "AlternateContent"):
        path = f".//{W}txbxContent//{W}p"
        branches = [(b, list(b.iterfind(path))) for b in alt if b.tag in (MC + "Choice", MC + "Fallback")]
        usable = [(b, ps) for b, ps in branches if ps]
        if not usable:
            continue
        _, primary = usable[0]
        for branch, other in usable[1:]:
            excluded.update(other)
            if branch.tag == MC + "Fallback":
                twins.update((p, indices[q]) for p, q in zip(primary, other))
    return twins, excluded


def read_part(root, part, story, styles, doc):
    indices = {p: i for i, p in enumerate(root.iter(W + "p"))}
    twins, excluded = textbox_twins(root, indices)
    cells = table_cells(root)
    headers, cell_passages = defaultdict(list), defaultdict(list)
    field_stacks, references = defaultdict(list), defaultdict(bool)
    for el in root.iter(W + "ins", W + "del", W + "moveTo", W + "moveFrom"):
        if not any(ignored_branch(a) for a in el.iterancestors()):
            kind = "insertions" if el.tag in (W + "ins", W + "moveTo") else "deletions"
            doc.revisions[kind] += 1
            if len(el) == 0:
                # A childless mark tracks a paragraph mark or a table row, never a stretch of text.
                doc.mark_revisions[kind] += 1
    for p, idx in indices.items():
        box = ancestor(p, W + "txbxContent")
        if p in excluded or (box is None and any(ignored_branch(a) or a.tag in
                             (W + "drawing", W + "pict", W + "object") for a in p.iterancestors())):
            continue
        where = dict(kind="docx", part=part, para=idx, story=story)
        container = next((a for a in p.iterancestors() if a.tag in
                          (W + "footnote", W + "endnote", W + "comment")), None)
        if container is not None:
            where["note" if story != "comment" else "comment"] = container.get(W + "id")
        cell = next((a for a in p.iterancestors(W + "tc") if a in cells), None)
        if cell is not None:
            table, row, col, width = cells[cell]
            where.update(story="table", table=table, row=row, col=col)
        if box is not None:
            where["story"] = "textbox"
        if p in twins:
            where["twin_para"] = twins[p]
        scope = box if box is not None else container
        sid = value(p, f"{W}pPr/{W}pStyle", styles.default.get("paragraph", ""))
        name = value(styles.styles.get(sid), W + "name", sid)
        passage = Passage(where, p, style_id=sid, style_name=name, heading=name.lower().startswith(("heading", "title")))
        read_paragraph(passage, styles, field_stacks[scope], doc)
        if passage.heading:
            references[scope] = passage.text.strip().casefold() in {
                "references", "notes", "references and notes", "bibliography", "literature"}
        passage.in_references = references[scope]
        doc.passages.append(passage)
        if cell is not None and box is None:
            cell_passages[cell].append(passage)
            if row == 1 and ancestor(p, W + "tc") is cell and box is None:
                for c in range(col, col + width):
                    headers[table, c].append(passage.text)
    rows = defaultdict(list)
    for cell, (table, row, col, _) in cells.items():
        rows[table, row].append(cell)
    for (table, row), row_cells in rows.items():
        entirely_bold = len(row_cells) >= 3 and all(
            p.all_bold for cell in row_cells for p in cell_passages[cell] if p.text.strip())
        for cell in row_cells:
            ps = cell_passages[cell]
            text = " ".join(p.text for p in ps if p.text.strip())
            for p in ps:
                p.cell_text = text
                p.row_all_bold = entirely_bold
                if row != 1:
                    p.column_header = " ".join(headers[table, cells[cell][2]])
    return indices


def read_objects(z, root, part, indices, doc):
    rels = relationships(z, part)
    positions = {node: n for n, node in enumerate(root.iter(W + "object", PIC + "pic", VML + "imagedata"))}
    media = []
    ordinal = 0
    def relationship(rid):
        return rels.get(rid, ("", None, False))
    def image_ref(node):
        return node.get(R + "link") or node.get(R + "embed") or node.get(R + "id")
    def alternate_copy(image):
        for branch in image.iterancestors(MC + "Choice", MC + "Fallback"):
            options = list(branch.getparent())
            if any(b is not branch and b.find(".//" + W + "object") is not None for b in options):
                return True
            first = next((b for b in options if next(b.iter(PIC + "pic", VML + "imagedata"), None) is not None), None)
            if first is not branch:
                return True
        return False
    for i, obj in enumerate(root.iter(W + "object"), 1):
        ole = obj.find(".//" + O + "OLEObject")
        attrs = ole.attrib if ole is not None else {}
        _, target, external = relationship(attrs.get(R + "id"))
        im = next(obj.iter(VML + "imagedata", A + "blip"), None)
        preview = relationship(im.get(R + "embed") or image_ref(im))[1] if im is not None else None
        shapes = list(obj.iter(VML + "shape")) + list(obj.iterancestors(VML + "shape"))
        floating = (ancestor(obj, WP + "anchor") is not None or obj.find(".//" + WP + "anchor") is not None
                    or any("position:absolute" in "".join(s.get("style", "").lower().split()) for s in shapes))
        main_inline = part == "word/document.xml" and not floating and ancestor(obj, W + "txbxContent") is None
        if main_inline:
            ordinal += 1
        loc = dict(kind="embedded", host_part=part, object=i, ole_part=target, para=indices.get(ancestor(obj, W + "p")),
                   inline_ordinal=ordinal if main_inline else None)
        linked = external or attrs.get("Type", "").lower() == "link"
        data = z.read(target) if target in z.namelist() and not linked else None
        doc.objects.append(dict(where=loc, prog_id=attrs.get("ProgID", ""), type=attrs.get("Type"),
                                linked=linked, inline=not floating, preview=preview, data=data))
        media.append((positions[obj], "object", doc.objects[-1]))
    for shape in root.iter(W + "drawing", W + "pict"):
        if ancestor(shape, W + "object") is not None:
            continue
        pictures = shape.iter(PIC + "pic") if shape.tag == W + "drawing" else shape.iter(VML + "imagedata")
        for picture in pictures:
            owner = next(picture.iterancestors(W + "drawing", W + "pict"), None)
            if owner is not shape or ancestor(picture, W + "object") is not None or alternate_copy(picture):
                continue
            im = picture.find(".//" + A + "blip") if picture.tag == PIC + "pic" else picture
            rid = image_ref(im) if im is not None else None
            _, target, external = relationship(rid)
            _, cached, cache_external = relationship(im.get(R + "embed") if im is not None else None)
            doc.pictures.append(dict(where=dict(kind="docx", part=part, para=indices.get(ancestor(shape, W + "p"))),
                                     target=target, cached=None if cache_external else cached,
                                     linked=external or (im is not None and R + "link" in im.attrib)))
            media.append((positions[picture], "picture", doc.pictures[-1]))
    doc.media.extend((kind, row) for _, kind, row in sorted(media, key=lambda item: item[0]))


def read_docx(data, *, read_twins=False):
    doc = Document()
    with ZipFile(BytesIO(data) if isinstance(data, bytes) else data) as z:
        types = {e.get("PartName", "").lstrip("/"): e.get("ContentType", "")
                 for e in xml(z.read("[Content_Types].xml")) if e.get("PartName")}
        mains = [p for p, kind in types.items() if kind.endswith("wordprocessingml.document.main+xml")]
        if len(mains) != 1:
            raise ValueError("Not a DOCX with one Word main document part")
        main = mains[0]
        parts = defaultdict(list)
        main_xml = xml(z.read(main))
        rels = relationships(z, main)
        # Section references retain their order when Word renames header and footer parts.
        referenced = [n.get(R + "id") for n in main_xml.iter(W + "headerReference", W + "footerReference")]
        for rid in dict.fromkeys(referenced + list(rels)):
            if rid not in rels:
                continue
            kind, target, external = rels[rid]
            if not external and target not in parts[kind]:
                parts[kind].append(target)
        for part, content in types.items():
            for kind in ("footnotes", "endnotes", "comments", "settings", "styles"):
                if content.endswith("wordprocessingml." + kind + "+xml") and part not in parts[kind]:
                    parts[kind].append(part)
        styles = Styles(xml(z.read(parts["styles"][0])) if parts["styles"] else None)
        for settings in parts["settings"]:
            doc.protected |= any(n.get(W + "enforcement", "0").lower() not in OFF
                                 for n in xml(z.read(settings)).iter(W + "documentProtection"))
        stories = [(main, "body")] + [(p, story) for kind, story in STORIES.items() for p in parts[kind]]
        for part, story in stories:
            doc.part_stories[part] = story
            root = main_xml if part == main else xml(z.read(part))
            if part == main and root.tag != W + "document":
                raise ValueError("Word main part has no w:document root")
            indices = read_part(root, part, story, styles, doc)
            if read_twins:
                by_index = {idx: p for p, idx in indices.items()}
                twins = {p.where["para"]: by_index[p.where["twin_para"]] for p in doc.passages
                         if p.where["part"] == part and "twin_para" in p.where}
                fallback = Document()
                for box in dict.fromkeys(ancestor(t, W + "txbxContent") for t in twins.values()):
                    read_part(box, part, "textbox", styles, fallback)
                passages = {p.element: p for p in fallback.passages}
                doc.twins.update({(part, para): passages[t] for para, t in twins.items()})
            read_objects(z, root, part, indices, doc)
    return doc
