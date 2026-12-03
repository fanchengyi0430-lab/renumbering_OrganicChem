"""Build the coauthored fixture from saved Pack A packages, without Office automation."""

import hashlib
import io
import json
import posixpath
import re
import shutil
import struct
import sys
import zipfile
from collections import Counter, defaultdict
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote, urlsplit
from xml.sax.saxutils import escape

import olefile
import yaml
from lxml import etree as ET


PACK = Path(__file__).resolve().parent
OUT = PACK / "build"
DOC = "word/document.xml"
RELS = "word/_rels/document.xml.rels"
TYPES = "[Content_Types].xml"
STYLES = "word/styles.xml"
ENDNOTES = "word/endnotes.xml"
COMMENTS = "word/comments.xml"
DATE = "2026-12-02T12:00:00Z"
OXML = "http://schemas.openxmlformats.org/"
REL = OXML + "officeDocument/2006/relationships/"
NS = {
    "w": OXML + "wordprocessingml/2006/main",
    "r": REL.rstrip("/"),
    "ct": OXML + "package/2006/content-types",
    "pr": OXML + "package/2006/relationships",
    "mc": OXML + "markup-compatibility/2006",
    "wp": OXML + "drawingml/2006/wordprocessingDrawing",
    "a": OXML + "drawingml/2006/main",
    "pic": OXML + "drawingml/2006/picture",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "w10": "urn:schemas-microsoft-com:office:word",
    "xml": "http://www.w3.org/XML/1998/namespace",
}
TAG = re.compile(r"\{(c|cp|p|pb|ps|u):([^{}=]+)(?:=([^{}]+))?\}")
# A Unicode letter or digit on either side disqualifies a whole token.
LABEL = re.compile(r"(?<![^\W_])(?:1[0-2]|[1-9])[a-c]?(?![^\W_])")
KINDS = ("c", "cp", "p", "pb", "ps", "u")


class BuildError(ValueError):
    pass


def require(condition, message):
    if not condition:
        raise BuildError(message)


def one(values, description):
    values = list(values)
    require(len(values) == 1, f"{description}: expected one match, found {len(values)}")
    return values[0]


def q(name):
    prefix, local = name.split(":")
    return "{%s}%s" % (NS[prefix], local)


def w(tag, **attrs):
    return ET.Element(q("w:" + tag), {q("w:" + k): str(v) for k, v in attrs.items()})


def xp(node, path):
    return node.xpath(path, namespaces=NS)


def fragment(xml):
    declarations = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items() if k != "xml")
    return ET.fromstring(f"<root {declarations}>{xml}</root>",
                         ET.XMLParser(remove_blank_text=True))[0]


def in_run(child, style=None):
    run = w("r")
    if style:
        props = w("rPr")
        props.append(w("rStyle", val=style))
        run.append(props)
    run.append(child)
    return run


def set_text(node, text):
    node.text = text
    if text.startswith(" ") or text.endswith(" "):
        node.set(q("xml:space"), "preserve")
    else:
        node.attrib.pop(q("xml:space"), None)


def text_run(text, kind=""):
    node = w("t")
    set_text(node, text)
    run = in_run(node)
    if kind in ("c", "pb", "ps"):
        props = w("rPr")
        props.append(w("vertAlign", val="superscript") if kind == "ps" else w("b"))
        run.insert(0, props)
    return run


def tagged_paragraph(m, source, story="body", style=None, style_only=False):
    p = w("p")
    if style:
        props = w("pPr")
        props.append(w("pStyle", val=style))
        p.append(props)
    entries = []
    cursor = offset = 0
    for match in TAG.finditer(source):
        plain = source[cursor:match.start()]
        if plain:
            p.append(text_run(plain))
        offset += len(plain)
        kind, text, members = match.groups()
        p.append(text_run(text, "" if style_only else kind))
        entries.append(dict(id=f"{m['id']}.{len(entries) + 1}", container=m["file"],
                            passage=m["id"], location={"story": story}, kind=kind, text=text,
                            members=members.split(",") if members else [],
                            start=offset, end=offset + len(text), mutation=m["id"]))
        offset += len(text)
        cursor = match.end()
    if source[cursor:]:
        p.append(text_run(source[cursor:]))
    context = TAG.sub(lambda match: match[2], source)
    require("{" not in context and "}" not in context, f"{m['id']}: unknown inline tag")
    for entry in entries:
        entry["context"] = context
        expectations(entry, m)
    return p, entries


def expectations(entry, mutation):
    expected = mutation.get("expect")
    if isinstance(expected, dict):
        for key in ("expect_class", "expect_flags"):
            if key in expected:
                entry[key] = expected[key]
        if "story" in expected:
            entry["location"]["story"] = expected["story"]


@dataclass
class ParagraphText:
    text: str
    pieces: list       # (leaf element, visible start, visible end)
    bookmarks: dict   # bookmark name -> (start, end)


def read_paragraph(p):
    """Read one story, excluding nested text boxes, deleted runs and field codes."""
    skip = {q(n) for n in ("w:pPr", "w:rPr", "w:del", "w:drawing", "w:pict", "w:object")}

    def leaves(parent):
        for child in parent:
            if child.tag not in skip:
                if len(child):
                    yield from leaves(child)
                else:
                    yield child

    chunks, pieces, fields = [], [], []
    starts, marks = {}, {}
    offset = 0
    after_note_mark = False
    for node in leaves(p):
        if node.tag == q("w:fldChar"):
            role = node.get(q("w:fldCharType"))
            if role == "begin":
                fields.append(False)
            elif role == "separate" and fields:
                fields[-1] = True
            elif role == "end" and fields:
                fields.pop()
        elif node.tag == q("w:bookmarkStart"):
            starts[node.get(q("w:id"))] = (node.get(q("w:name")), offset)
        elif node.tag == q("w:bookmarkEnd"):
            mark = starts.get(node.get(q("w:id")))
            if mark:
                marks[mark[0]] = (mark[1], offset)
        elif all(fields):
            if node.tag == q("w:t"):
                text = node.text or ""
            elif node.tag == q("w:footnoteReference"):
                # Pack A includes the displayed callout in its character offsets.
                text = node.get(q("w:id"))
            elif node.tag in (q("w:footnoteRef"), q("w:endnoteRef")):
                after_note_mark = True
                continue
            elif node.tag == q("w:tab"):
                text = "" if after_note_mark else "\t"
            elif node.tag in (q("w:br"), q("w:cr")):
                text = "\n"
            else:
                # B11's body callout and comment anchors have zero width in the key.
                continue
            after_note_mark = False
            chunks.append(text)
            pieces.append((node, offset, offset + len(text)))
            offset += len(text)
    return ParagraphText("".join(chunks), pieces, marks)


def split_run(run, parts):
    original = one(run.findall("w:t", NS), "plain run to split")
    require("".join(parts) == original.text and all(parts), f"Invalid split of {original.text!r}")
    copies = []
    for part in parts:
        clone = deepcopy(run)
        set_text(clone.find("w:t", NS), part)
        run.addprevious(clone)
        copies.append(clone)
    run.getparent().remove(run)
    return copies


def boundary(p, offset):
    """Split a plain run if needed. Return the run immediately before the boundary."""
    for node, start, end in read_paragraph(p).pieces:
        if end == offset:
            return node.getparent()
        if start < offset < end:
            require(node.tag == q("w:t"), "Cannot split an automatic mark")
            i = offset - start
            return split_run(node.getparent(), [node.text[:i], node.text[i:]])[0]
    raise BuildError(f"No run boundary at character {offset}")


def distinct_offset(text, needle):
    require(text.count(needle) == 1, f"Expected one {needle!r} in {text!r}")
    return text.index(needle)


def read_parts(path):
    with zipfile.ZipFile(path) as z:
        return {name: z.read(name) for name in z.namelist()}


def is_xml(name):
    return name.endswith((".xml", ".rels"))


def contents(data):
    with olefile.OleFileIO(io.BytesIO(data)) as ole:
        return ole.openstream("CONTENTS").read()


# Word names an embedded object from the class id of its storage, not from the ProgID
# written in the document. A storage that still carries ChemDraw's class id is renamed
# to ChemDraw the next time Word saves the document. A foreign object has its own class id.
FOREIGN_CLSID = bytes.fromhex("0e6f1f7ca4520e4b9d5e6a3f8f1b2c4d")     # registered to no program


def root_clsid_span(data):
    sector = 1 << struct.unpack_from("<H", data, 30)[0]
    start = (struct.unpack_from("<I", data, 48)[0] + 1) * sector + 80
    return start, start + 16


def foreign_binary(data):
    original = contents(data)
    require(original.startswith(b"VjCD0100"), "Source CONTENTS lacks the ChemDraw signature")
    stream = io.BytesIO(data)
    with olefile.OleFileIO(stream, write_mode=True) as ole:
        ole.write_stream("CONTENTS", b"XXXX" + original[4:])
    patched = stream.getvalue()
    a, b = root_clsid_span(patched)
    patched = patched[:a] + FOREIGN_CLSID + patched[b:]
    require(foreign_patch_only(data, patched), "Foreign OLE patch changed bytes outside the CONTENTS signature and the class id")
    return patched


def foreign_patch_only(old, new):
    """True when new is old with the CONTENTS signature and the storage class id replaced, and nothing else."""
    if len(old) != len(new):
        return False
    a, b = root_clsid_span(old)
    outside = sum(x != y for i, (x, y) in enumerate(zip(old, new)) if not a <= i < b)
    previous = contents(old)
    return (outside == 4 and new[a:b] == FOREIGN_CLSID and old[a:b] != FOREIGN_CLSID
            and previous.startswith(b"VjCD0100") and contents(new) == b"XXXX" + previous[4:])


def target_path(owner, target):
    path = unquote(urlsplit(target).path)
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner), path)).lstrip("/")


def rel_owner(name):
    if name == "_rels/.rels":
        return ""
    parent, relfile = posixpath.split(name)
    return posixpath.join(posixpath.dirname(parent), relfile[:-5])


def sha(data):
    return hashlib.sha256(data).hexdigest()


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def dump(path, data):
    path.write_bytes((json.dumps(data, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))


def field_spec(m):
    # The two bookmark names and destination entry IDs are supplied in the prose detail.
    detail = m["detail"]
    name = one(set(re.findall(r"\b_Ref\d+\b", detail)), "REF bookmark name")
    target = one(re.findall(r"\(([\w]+\.[\w.]+)\)", detail), "REF destination entry")
    code = re.search(r"instrText '([^']+)'", detail)
    return name, target, code[1] if code else f" REF {name} "


class WordEditor:
    def __init__(self, path, entries, objects, author):
        self.path = path
        self.parts = read_parts(path)
        self.xml = {n: ET.fromstring(v) for n, v in self.parts.items() if is_xml(n)}
        self.original_xml = {n: ET.tostring(root) for n, root in self.xml.items()}
        old = self.xml[DOC]
        # Preserve even the prefixes used only as tokens in mc:Ignorable or Requires.
        self.doc = ET.Element(old.tag, dict(old.attrib), nsmap={**old.nsmap,
                              **{k: NS[k] for k in ("a", "pic", "wps")}})
        self.doc.extend(list(old))
        self.xml[DOC] = self.doc
        self.body = self.doc.find("w:body", NS)
        self.rels = self.xml[RELS]
        self.types = self.xml[TYPES]
        self.author = author
        self.objects = objects
        self.allowed = {DOC}
        self.changed_marks = {}  # Look these up again in the saved document.
        self.deletions = []
        self.added = []
        self.entries = {e["id"]: e for e in entries if e["container"] == path.name}
        self.paragraphs = {}
        for e in self.entries.values():
            if e["passage"] in self.paragraphs:
                continue
            loc = e["location"]
            if loc["story"] == "body":
                p = self.body[loc["block"] - 1]
            elif loc["story"] == "table":
                table = self.body[loc["block"] - 1]
                row = table.findall("w:tr", NS)[loc["row"] - 1]
                cell = row.findall("w:tc", NS)[loc["column"] - 1]
                p = one(cell.findall("w:p", NS), e["passage"])
            else:
                continue
            require(p.tag == q("w:p") and read_paragraph(p).text == e["context"],
                    f"{e['id']}: Pack A paragraph differs from key")
            self.paragraphs[e["passage"]] = p
        ids = [int(i) for root in self.xml.values() for i in xp(root, "//@w:id")]
        self.next_markup_id = max(ids, default=0) + 1

    def new_id(self):
        value = self.next_markup_id
        self.next_markup_id += 1
        return value

    def para(self, entry_id):
        return self.paragraphs[self.entries[entry_id]["passage"]]

    def run(self, entry_id):
        e = self.entries[entry_id]
        p = read_paragraph(self.para(entry_id))
        return one((n.getparent() for n, a, b in p.pieces if n.tag == q("w:t") and
                    (a, b, n.text) == (e["start"], e["end"], e["text"])), entry_id)

    def remember_marks(self, entry_id, m):
        passage = self.entries[entry_id]["passage"]
        marks = read_paragraph(self.para(entry_id)).bookmarks
        for e in self.entries.values():
            if e["passage"] == passage and e["id"] not in m.get("removes", []):
                name = one((k for k, span in marks.items() if k.startswith("Span")
                            and span == (e["start"], e["end"])), f"{e['id']} bookmark")
                self.changed_marks[e["id"]] = name
                e["mutation"] = m["id"]

    def new_paragraph(self, m, source, **options):
        p, entries = tagged_paragraph(m, source, **options)
        self.added.extend(entries)
        return p

    def revision(self, tag):
        return w(tag, id=self.new_id(), author=self.author, date=DATE)

    def split_runs(self, m):
        runs = split_run(self.run(m["target"]), m["runs"])
        detail = m.get("detail", "")
        if "w:rsidR" in detail:
            default = runs[1].getparent().get(q("w:rsidRDefault"))
            rsids = xp(self.xml["word/settings.xml"], "w:rsids/w:rsid/@w:val")
            runs[1].set(q("w:rsidR"), next(i for i in rsids if i not in
                                           (default, runs[0].get(q("w:rsidR")))))
            lang = re.search(r"w:lang w:val='([^']+)'", detail)[1]
            runs[1].find("w:rPr", NS).append(w("lang", val=lang))
        elif "w:proofErr" in detail:
            runs[1].addprevious(w("proofErr", type="spellStart"))
            runs[1].addnext(w("proofErr", type="spellEnd"))
        elif "not bold" in detail:
            props = runs[1].find("w:rPr", NS)
            props.remove(props.find("w:b", NS))
        else:
            require(not detail, f"{m['id']}: unknown split detail")

    def tracked_insert_paragraph(self, m):
        p = self.new_paragraph(m, m["text"])
        props, mark = w("pPr"), w("rPr")
        mark.append(self.revision("ins"))
        props.append(mark)
        p.insert(0, props)
        for run in p.findall("w:r", NS):
            revision = self.revision("ins")
            p.replace(run, revision)
            revision.append(run)
        self.para(m["after_paragraph_of"]).addnext(p)

    def tracked_delete_text(self, m):
        target = m["target_paragraph_of"]
        self.remember_marks(target, m)
        p = self.para(target)
        text = read_paragraph(p).text
        start = distinct_offset(text, m["delete_from"])
        if start:
            boundary(p, start)
        for node, a, _ in read_paragraph(p).pieces:
            if a >= start:
                require(node.tag == q("w:t"), "Expected plain or superscript text in deletion")
                run = node.getparent()
                node.tag = q("w:delText")
                rev = self.revision("del")
                p.replace(run, rev)
                rev.append(run)
        self.deletions.append((text[:start], text[start:]))

    def field(self, m):
        name, destination, instruction = field_spec(m)
        dest = self.run(destination)
        bookmark_id = self.new_id()
        dest.addprevious(w("bookmarkStart", id=bookmark_id, name=name))
        dest.addnext(w("bookmarkEnd", id=bookmark_id))
        result = self.run(m["target"])
        instr = w("instrText")
        set_text(instr, instruction)
        for node in (w("fldChar", fldCharType="begin"), instr, w("fldChar", fldCharType="separate")):
            result.addprevious(in_run(node))
        result.addnext(in_run(w("fldChar", fldCharType="end")))

    def replace_text(self, m):
        self.remember_marks(m["target"], m)
        set_text(self.run(m["target"]).find("w:t", NS), m["new_text"])
        self.entries[m["target"]]["members"] = m["members"]

    def style(self, style_id):
        return self.xml[STYLES].find(f"w:style[@w:styleId='{style_id}']", NS)

    def add_style(self, style_id, name, kind, base, prop=None):
        if self.style(style_id) is None:
            style = w("style", type=kind, styleId=style_id)
            style.extend((w("name", val=name), w("basedOn", val=base)))
            if prop is not None:
                rpr = w("rPr")
                rpr.append(prop)
                style.append(rpr)
            self.xml[STYLES].append(style)
            self.allowed.add(STYLES)

    def restyle_run(self, m):
        self.add_style("Strong", "Strong", "character", "DefaultParagraphFont", w("b"))
        props = self.run(m["target"]).find("w:rPr", NS)
        props.remove(props.find("w:b", NS))
        props.insert(0, w("rStyle", val="Strong"))

    def insert_paragraph(self, m):
        require(m["style"] == "bold_heading", f"Unknown heading style {m['style']}")
        heading = "Heading2"
        base_id = heading if self.style(heading) is not None else "Normal"
        style = self.style(base_id)
        bold = False
        while style is not None:
            b = style.find("w:rPr/w:b", NS)
            if b is not None and b.get(q("w:val")) not in ("0", "false", "off"):
                bold = not bold
            base = style.find("w:basedOn", NS)
            style = self.style(base.get(q("w:val"))) if base is not None else None
        if base_id != heading or not bold:
            heading = "PackBBoldHeading"
            self.add_style(heading, "Pack B bold heading", "paragraph", base_id, None if bold else w("b"))
            style = self.style(heading)
            ppr = w("pPr")
            ppr.append(w("outlineLvl", val="1"))
            rpr = style.find("w:rPr", NS)
            if rpr is None:
                style.append(ppr)
            else:
                rpr.addprevious(ppr)
        p = self.new_paragraph(m, m["text"], style=heading, style_only=True)
        self.para(m["before_paragraph_of"]).addprevious(p)

    def endnote(self, m):
        notes = self.xml[ENDNOTES]
        self.allowed.add(ENDNOTES)
        number = max(int(i) for i in xp(notes, "w:endnote/@w:id")) + 1
        self.add_style("EndnoteText", "endnote text", "paragraph", "Normal")
        self.add_style("EndnoteReference", "endnote reference", "character", "DefaultParagraphFont",
                       w("vertAlign", val="superscript"))
        p = self.para(m["after_text_in_paragraph_of"])
        offset = distinct_offset(read_paragraph(p).text, m["after_text"]) + len(m["after_text"])
        boundary(p, offset).addnext(in_run(w("endnoteReference", id=number), "EndnoteReference"))
        p = self.new_paragraph(m, m["text"], story="endnote", style="EndnoteText")
        p.insert(1, in_run(w("endnoteRef"), "EndnoteReference"))
        p.insert(2, in_run(w("tab")))
        note = w("endnote", id=number)
        note.append(p)
        notes.append(note)

    def add_rel(self, kind, target, external=False):
        used = {r.get("Id") for r in self.rels}
        i = max((int(v[3:]) for v in used if re.fullmatch(r"rId\d+", v)), default=0) + 1
        rel = ET.SubElement(self.rels, q("pr:Relationship"), Id=f"rId{i}", Type=REL + kind,
                            Target=target)
        if external:
            rel.set("TargetMode", "External")
        self.allowed.add(RELS)
        return rel.get("Id")

    def content_type(self, kind, attr, value, mime):
        if not any(e.get(attr) == value for e in self.types):
            ET.SubElement(self.types, q("ct:" + kind), {attr: value, "ContentType": mime})
            self.allowed.add(TYPES)

    def comment(self, m):
        if COMMENTS not in self.xml:
            self.xml[COMMENTS] = ET.Element(q("w:comments"), nsmap={"w": NS["w"]})
            self.add_rel("comments", "comments.xml")
            self.content_type("Override", "PartName", "/" + COMMENTS,
                              "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")
        self.allowed.add(COMMENTS)
        cid = self.new_id()
        p = self.para(m["anchor_text_in_paragraph_of"])
        word = m["anchor_text"]
        start = distinct_offset(read_paragraph(p).text, word)
        if start:
            boundary(p, start)
        run = boundary(p, start + len(word))
        require(run.findtext("w:t", namespaces=NS) == word, "Comment must cover its anchor word")
        run.addprevious(w("commentRangeStart", id=cid))
        end = w("commentRangeEnd", id=cid)
        run.addnext(end)
        end.addnext(in_run(w("commentReference", id=cid)))
        note = w("comment", id=cid, author=self.author, date=DATE)
        note.append(self.new_paragraph(m, m["text"], story="comment"))
        self.xml[COMMENTS].append(note)

    def drawing_id(self):
        return max((int(v) for root in self.xml.values() for v in xp(root, ".//wp:docPr/@id")),
                   default=0) + 1

    def shape_id(self, prefix):
        ids = xp(self.doc, "//v:shape/@id")
        numbers = [int(match[1]) for v in ids for match in [re.fullmatch(r"_x0000_[is](\d+)", v)]
                   if match]
        return f"_x0000_{prefix}{max(numbers, default=1024) + 1}"

    def text_box(self, m):
        # Both representations describe the same paragraph-relative rectangle, in EMUs / points.
        alt = fragment(f"""
          <mc:AlternateContent>
            <mc:Choice Requires="wps"><w:drawing>
              <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"
                         relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                <wp:simplePos x="0" y="0"/>
                <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
                <wp:extent cx="3657600" cy="381000"/><wp:wrapTopAndBottom/>
                <wp:docPr id="{self.drawing_id()}" name="Coauthor note"/><wp:cNvGraphicFramePr/>
                <a:graphic><a:graphicData uri="{NS['wps']}"><wps:wsp>
                  <wps:cNvSpPr txBox="1"/>
                  <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="381000"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln>
                  </wps:spPr>
                  <wps:txbx><w:txbxContent/></wps:txbx><wps:bodyPr wrap="square"/>
                </wps:wsp></a:graphicData></a:graphic>
              </wp:anchor>
            </w:drawing></mc:Choice>
            <mc:Fallback><w:pict>
              <v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"
                           path="m,l,21600r21600,l21600,xe">
                <v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/>
              </v:shapetype>
              <v:shape id="{self.shape_id('s')}" type="#_x0000_t202" filled="f" stroked="f"
                       style="position:absolute;width:288pt;height:30pt;mso-position-horizontal-relative:text;mso-position-vertical-relative:text">
                <v:textbox><w:txbxContent/></v:textbox><w10:wrap type="topAndBottom"/>
              </v:shape>
            </w:pict></mc:Fallback>
          </mc:AlternateContent>""")
        p = self.new_paragraph(m, m["text"], story="textbox")
        modern, fallback = xp(alt, ".//w:txbxContent")
        modern.append(p)
        fallback.append(deepcopy(p))
        holder = w("p")
        holder.append(in_run(alt))
        self.para(m["after_paragraph_of"]).addnext(holder)

    def picture(self, name, rid, cx, cy, linked=False):
        drawing = fragment(f"""
          <w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">
            <wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{self.drawing_id()}" name="Picture"/>
            <wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>
            <a:graphic><a:graphicData uri="{NS['pic']}"><pic:pic>
              <pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
            </pic:pic></a:graphicData></a:graphic>
          </wp:inline></w:drawing>""")
        drawing.find(".//wp:docPr", NS).set("name", name)
        drawing.find(".//pic:cNvPr", NS).set("name", name)
        drawing.find(".//a:blip", NS).set(q("r:link" if linked else "r:embed"), rid)
        return drawing

    def object(self, object_id):
        record = self.objects[object_id]
        require(record["document"] == self.path.name, f"Wrong container for {object_id}")
        return one((ob for ob in self.doc.iter(q("w:object"))
                    if ob.find("o:OLEObject", NS).get(q("r:id")) == record["relationship_id"]),
                   object_id)

    def relationship(self, rid):
        return one((r for r in self.rels if r.get("Id") == rid), f"{self.path.name} {rid}")

    def remove_unused(self, rid):
        if rid in xp(self.doc, "//@r:*"):
            return
        rel = self.relationship(rid)
        part = target_path(DOC, rel.get("Target"))
        self.rels.remove(rel)
        self.allowed.add(RELS)
        for n, root in self.xml.items():
            if n.endswith(".rels") and any(r.get("TargetMode") != "External" and
                    target_path(rel_owner(n), r.get("Target")) == part for r in root):
                return
        self.allowed.add(part)
        del self.parts[part]
        for override in self.types.findall("ct:Override", NS):
            if override.get("PartName") == "/" + part:
                self.types.remove(override)
                self.allowed.add(TYPES)

    def object_to_picture(self, m):
        oid = m["target_object"]
        obj = self.object(oid)
        old_rids = xp(obj, ".//@r:id")
        name = Path(self.objects[oid]["drawing"]).with_suffix(".png").name
        png = (self.path.parent / "proof" / name).read_bytes()
        require(png[:8] == b"\x89PNG\r\n\x1a\n" and png[12:16] == b"IHDR", f"Invalid {name}")
        width, height = struct.unpack(">II", png[16:24])
        cx = round(self.objects[oid]["width_pt"] * 12700)
        part = "word/media/" + name
        require(part not in self.parts, f"Image part already exists: {part}")
        self.parts[part] = png
        self.allowed.add(part)
        self.content_type("Default", "Extension", "png", "image/png")
        rid = self.add_rel("image", posixpath.relpath(part, "word"))
        obj.getparent().replace(obj, self.picture(name, rid, cx, round(cx * height / width)))
        for old in old_rids:
            self.remove_unused(old)

    def copy_object_part(self, node, kind, transform=None):
        old_rel = self.relationship(node.get(q("r:id")))
        old = target_path(DOC, old_rel.get("Target"))
        match = re.fullmatch(r"(.+?)(\d+)(\.[^./]+)", old)
        require(match, f"Unnumbered object part {old}")
        i = int(match[2]) + 1
        new = f"{match[1]}{i}{match[3]}"
        while new in self.parts:
            i += 1
            new = f"{match[1]}{i}{match[3]}"
        data = self.parts[old]
        self.parts[new] = transform(data) if transform else data
        self.allowed.add(new)
        for override in self.types.findall("ct:Override", NS):
            if override.get("PartName") == "/" + old:
                self.content_type("Override", "PartName", "/" + new, override.get("ContentType"))
        node.set(q("r:id"), self.add_rel(kind, posixpath.relpath(new, "word")))

    def foreign_object(self, spec):
        obj = deepcopy(self.object(spec["from_object"]))
        shape = obj.find("v:shape", NS)
        ole = obj.find("o:OLEObject", NS)
        sid = self.shape_id("i")
        shape.set("id", sid)
        ole.set("ShapeID", sid)
        ole.set("ProgID", spec["progid"])
        ids = xp(self.doc, "//o:OLEObject/@ObjectID")
        ole.set("ObjectID", "_" + str(max(int(i.lstrip("_")) for i in ids) + 1))
        if q("w14:anchorId") in obj.attrib:
            anchors = xp(self.doc, "//@w14:anchorId")
            obj.set(q("w14:anchorId"), f"{max(int(i, 16) for i in anchors) + 1:08X}")
        # S-E2 uses a previously defined VML shape type. Reuse that definition on a clone.
        for shape_type in obj.findall("v:shapetype", NS):
            obj.remove(shape_type)
        self.copy_object_part(shape.find("v:imagedata", NS), "image")
        self.copy_object_part(ole, "oleObject", foreign_binary)
        return obj

    def append_paragraphs(self, m):
        sect = self.body.find("w:sectPr", NS)
        for block in m["blocks"]:
            if "text" in block:
                p = self.new_paragraph(m, block["text"], style=block["style"])
            else:
                p = w("p")
                if "linked_picture" in block:
                    uri = block["linked_picture"]
                    rid = self.add_rel("image", uri, external=True)
                    shape = self.picture(posixpath.basename(uri), rid, 3657600, 2286000, linked=True)
                else:
                    shape = self.foreign_object(block["foreign_object"])
                p.append(in_run(shape))
            if sect is None:
                self.body.append(p)
            else:
                sect.addprevious(p)

    def apply(self, m):
        getattr(self, m["what"])(m)
        if "target" in m:
            entry = self.entries[m["target"]]
            entry["mutation"] = m["id"]
            expectations(entry, m)

    def save(self, path):
        for name, root in self.xml.items():
            if self.original_xml.get(name) != ET.tostring(root):
                self.parts[name] = ET.tostring(root, encoding="UTF-8", xml_declaration=True,
                                               standalone=True)
        with zipfile.ZipFile(path, "w") as z:
            for name in [TYPES] + sorted(self.parts.keys() - {TYPES}):
                info = zipfile.ZipInfo(name)  # Fixed ZIP timestamp makes repeat runs comparable.
                z.writestr(info, self.parts[name], compress_type=zipfile.ZIP_DEFLATED)


def caption_text(node):
    return "".join(s.text or "" for s in node.findall("s"))


def recaption(data, entry, replacement):
    """Identify the caption in XML, then splice its text into the original bytes."""
    page_text = ET.fromstring(data).xpath(".//page/t")
    t = one((t for t in page_text if caption_text(t) == entry["context"]), entry["id"])
    offset = 0
    for index, s in enumerate(t.findall("s")):
        value = s.text or ""
        if offset <= entry["start"] < entry["end"] <= offset + len(value):
            break
        offset += len(value)
    else:
        raise BuildError(f"{entry['id']}: target must be inside one styled caption run")
    start, end = entry["start"] - offset, entry["end"] - offset
    require(value[start:end] == entry["text"], f"{entry['id']}: source caption differs")
    tid = re.escape(t.attrib["id"].encode("ascii"))
    pattern = rb'<t\s+(?=[^>]*\bid="' + tid + rb'")[^>]*>(.*?)</t>'
    block = one(re.finditer(pattern, data, re.S), "CDXML caption bytes")
    run = list(re.finditer(rb"<s\b[^>]*>([^<]*)</s>", block[1]))[index]
    at = block.start(1) + run.start(1)
    require(run[1] == escape(value).encode("utf-8"), "Unsupported CDXML caption encoding")
    escaped = escape(value[:start] + replacement + value[end:]).encode("utf-8")
    return data[:at] + escaped + data[at + len(run[1]):]


def drawing_sets(spec, base_spec, base_entries, objects, mutations):
    drawings, entries = [], []
    for name, drawing in spec["drawings"].items():
        source = re.fullmatch(r"Pack A (\S+\.cdxml)(?: with (B\d+))?", drawing["entries"])
        require(source and source[1] in {d["file"] for d in base_spec["drawings"].values()},
                f"{name}: unknown source {drawing['entries']}")
        filename, variant = source.groups()
        container = drawing["standalone"] or "embedded:" + name
        copies = [objects[oid] for oid in drawing["embedded"]]
        require(all(obj["drawing"] == filename for obj in copies), f"{name}: wrong source object")
        drawings.append(dict(name=name, container=container, standalone=drawing["standalone"],
                             embedded=[dict(file=o["document"], object=o["ordinal"]) for o in copies]))
        for e in base_entries:
            if e["container"] != filename:
                continue
            row = deepcopy(e)
            row["container"] = container
            if variant:
                # The original IDs identify the unchanged embedded drawing. The standalone
                # variant takes its prefix from the drawing name in the Pack B spec.
                row["id"] = name + "." + e["id"].split(".", 1)[1]
                m = mutations[variant]
                if e["id"] == m["target"]:
                    value = m["new_text"]
                    row.update(text=value, end=e["start"] + len(value), mutation=variant,
                               context=e["context"][:e["start"]] + value + e["context"][e["end"]:])
            entries.append(row)
    return drawings, entries


class Checks:
    def __init__(self):
        self.errors = []

    def check(self, condition, message):
        if not condition:
            self.errors.append(message)

    def unique(self, values, label):
        for value, count in Counter(values).items():
            self.check(value is not None and count == 1, f"{label}: {value!r} occurs {count} times")

    def finish(self):
        if self.errors:
            raise BuildError("\n".join(self.errors))


def check_identifiers(roots, label, checks):
    def values(path):
        return [v for root in roots.values() for v in xp(root, path)]

    for path, kind in (
        (".//w:bookmarkStart/@w:id", "bookmark ID"),
        (".//w:bookmarkStart/@w:name", "bookmark name"),
        (".//w:ins/@w:id | .//w:del/@w:id", "tracked-change ID"),
        (".//wp:docPr/@id", "drawing ID"),
        (".//v:shape/@id | .//v:shapetype/@id", "VML shape ID"),
        (".//o:OLEObject/@ObjectID", "OLE object ID"),
        (".//w:comment/@w:id", "comment ID"),
    ):
        checks.unique(values(path), f"{label} {kind}")
    for part, root in roots.items():
        starts = Counter(xp(root, ".//w:bookmarkStart/@w:id"))
        ends = Counter(xp(root, ".//w:bookmarkEnd/@w:id"))
        checks.check(starts == ends, f"{label}/{part}: unpaired bookmark IDs")
        for change in xp(root, ".//w:ins | .//w:del"):
            checks.check(all(change.get(q("w:" + a)) for a in ("id", "author", "date")),
                         f"{label}/{part}: incomplete tracked-change attributes")
        for shape in xp(root, ".//w:object"):
            checks.check(xp(shape, "v:shape/@id") == xp(shape, "o:OLEObject/@ShapeID"),
                         f"{label}/{part}: OLE ShapeID differs from its VML shape")
    comments = Counter(values(".//w:comment/@w:id"))
    for kind in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        checks.check(comments == Counter(values(f".//w:{kind}/@w:id")),
                     f"{label}: comment IDs do not match w:{kind}")
    for kind in ("footnote", "endnote"):
        notes = values(f"self::w:{kind}s/w:{kind}[not(@w:type)]/@w:id")
        checks.check(Counter(notes) == Counter(values(f".//w:{kind}Reference/@w:id")),
                     f"{label}: {kind} IDs do not match references")


def inspect_package(path, base_path, allowed, checks):
    """Reopen the ZIP. Verify relationships, content types and unmodified part payloads."""
    parts, roots = {}, {}
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            checks.check(names[:1] == [TYPES], f"{path.name}: content types must come first")
            checks.unique(names, f"{path.name} ZIP member")
            for info in z.infolist():
                try:
                    data = z.read(info)  # zipfile also checks the CRC on read.
                    parts[info.filename] = data
                    if is_xml(info.filename):
                        roots[info.filename] = ET.fromstring(data)
                except (ValueError, zipfile.BadZipFile, ET.XMLSyntaxError) as exc:
                    checks.errors.append(f"{path.name}/{info.filename}: {exc}")
    except (OSError, zipfile.BadZipFile) as exc:
        checks.errors.append(f"{path.name}: {exc}")
        return parts, roots

    original = read_parts(base_path)
    for name in (original.keys() | parts.keys()) - allowed:
        checks.check(original.get(name) == parts.get(name), f"{path.name}: unexpected change to {name}")
    if TYPES in roots:
        defaults = {n.get("Extension").lower(): n.get("ContentType")
                    for n in roots[TYPES].findall("ct:Default", NS)}
        overrides = {n.get("PartName").lstrip("/"): n.get("ContentType")
                     for n in roots[TYPES].findall("ct:Override", NS)}
        for name in parts.keys() - {TYPES}:
            checks.check(overrides.get(name) or defaults.get(name.rsplit(".", 1)[-1].lower()),
                         f"{path.name}: missing content type for {name}")
        for name in overrides:
            checks.check(name in parts, f"{path.name}: content type override for absent {name}")
    else:
        checks.errors.append(f"{path.name}: missing or unreadable {TYPES}")

    ids_by_owner = {}
    for name, root in roots.items():
        if not name.endswith(".rels"):
            continue
        owner = rel_owner(name)
        ids = [r.get("Id") for r in root]
        checks.unique(ids, f"{path.name}/{name} relationship ID")
        ids_by_owner[owner] = set(ids)
        for r in root:
            if r.get("TargetMode") != "External":
                dest = target_path(owner, r.get("Target"))
                checks.check(dest in parts, f"{path.name}/{name}: {r.get('Id')} points to absent {dest}")
    for name, root in roots.items():
        for rid in set(xp(root, "//@r:*")):
            checks.check(rid in ids_by_owner.get(name, ()), f"{path.name}/{name}: unresolved {rid}")
        for node in xp(root, "//*[@mc:Ignorable or @Requires]"):
            prefixes = (node.get(q("mc:Ignorable"), "") + " " + node.get("Requires", "")).split()
            checks.check(all(p in node.nsmap for p in prefixes), f"{path.name}/{name}: undeclared MC prefix")
    check_identifiers(roots, path.name, checks)
    return parts, roots


def story_paragraphs(roots):
    for part, root in roots.items():
        if part == DOC:
            for p in root.iter(q("w:p")):
                if xp(p, "ancestor::mc:Fallback"):
                    continue
                if xp(p, "ancestor::w:txbxContent"):
                    story = "textbox"
                elif xp(p, "ancestor::w:tc"):
                    story = "table"
                else:
                    story = "body"
                yield story, p
        elif part in (ENDNOTES, "word/footnotes.xml", COMMENTS):
            for note in root:
                if note.get(q("w:type")) is None:
                    for p in note.iter(q("w:p")):
                        yield ET.QName(note).localname, p
        elif re.fullmatch(r"word/(header|footer)\d+\.xml", part):
            for p in root.iter(q("w:p")):
                yield re.search(r"(header|footer)", part)[1], p


def check_text(entries, readings, checks, filename):
    by_context = defaultdict(list)
    available = {(story, r.text) for story, _, r in readings}
    for e in entries:
        loc = e["location"]["story"], e["context"]
        checks.check(loc in available, f"{filename} {e['id']}: paragraph missing from {loc[0]}")
        checks.check(0 <= e["start"] < e["end"] <= len(e["context"]) and
                     e["context"][e["start"]:e["end"]] == e["text"], f"{e['id']}: wrong span")
        by_context[loc].append((e["start"], e["end"]))
    for story, _, r in readings:
        if story in ("header", "footer"):
            continue  # Unchanged parts; the PAGE field is not an inline tag.
        cover = list(r.text)
        spans = by_context[story, r.text] + [
            (a, b) for n, a, b in r.pieces if n.tag == q("w:footnoteReference")]
        for a, b in spans:
            cover[a:b] = " " * (b - a)
        for token in LABEL.finditer("".join(cover)):
            checks.errors.append(f"{filename} {story}: untagged {token[0]!r} at {token.start()} in {r.text!r}")


def check_foreign_object(parts, roots, source, spec, checks):
    """Reopen the saved foreign object independently of the OLE writer."""
    try:
        obj = one((o for o in xp(roots[DOC], "//w:object") if
                   xp(o, "o:OLEObject/@ProgID") == [spec["progid"]]), spec["progid"])
        targets = {r.get("Id"): target_path(DOC, r.get("Target")) for r in roots[RELS]}
        saved_bin = targets[one(xp(obj, "o:OLEObject/@r:id"), "foreign binary relationship")]
        saved_preview = targets[one(xp(obj, "v:shape/v:imagedata/@r:id"), "foreign preview relationship")]
        with zipfile.ZipFile(source.path) as z:
            record = source.objects[spec["from_object"]]
            old = z.read(record["embedding_part"])
            preview = z.read(record["preview_part"])
        data = parts[saved_bin]
        checks.check(saved_bin != record["embedding_part"] and foreign_patch_only(old, data),
                     "Saved foreign CONTENTS patch or class id differs")
        checks.check(saved_preview != record["preview_part"] and parts[saved_preview] == preview,
                     "Saved foreign preview differs from its source")
    except (KeyError, OSError, ValueError) as exc:
        checks.errors.append(f"{source.path.name} {spec['progid']}: {exc}")


def check_word(path, editor, entries, applied, checks):
    parts, roots = inspect_package(path, editor.path, editor.allowed, checks)
    readings = [(story, p, read_paragraph(p)) for story, p in story_paragraphs(roots)]
    marks = {k: (r.text, *v) for _, _, r in readings for k, v in r.bookmarks.items()}
    for e in entries:
        if e["id"] in editor.changed_marks:
            mark = editor.changed_marks[e["id"]]
            if mark not in marks:
                checks.errors.append(f"{e['id']}: missing saved bookmark {mark}")
                continue
            context, start, end = marks[mark]
            e.update(context=context, start=start, end=end, text=context[start:end])
    check_text(entries, readings, checks, path.name)
    for visible, deleted in editor.deletions:
        found = [p for story, p, r in readings if story == "body" and r.text == visible]
        checks.check(any("".join(xp(p, ".//w:del//w:delText/text()")) == deleted for p in found)
                     and deleted not in visible, f"{path.name}: tracked deletion or its citation differs")
    if DOC in roots:
        for alt in xp(roots[DOC], "//mc:AlternateContent[mc:Choice//wps:txbx]"):
            modern = xp(alt, "mc:Choice[@Requires='wps']//wps:txbx/w:txbxContent/w:p")
            fallback = xp(alt, "mc:Fallback//v:textbox/w:txbxContent/w:p")
            checks.check(len(modern) == len(fallback) == 1 and
                         ET.tostring(modern[0], method="c14n", exclusive=True) ==
                         ET.tostring(fallback[0], method="c14n", exclusive=True),
                         f"{path.name}: text box branches differ")
    for m in applied:
        for block in m.get("blocks", []):
            if "foreign_object" in block:
                check_foreign_object(parts, roots, editor, block["foreign_object"], checks)
    return parts, roots


def check_drawings(drawings, entries, packages, checks):
    checked = 0
    for drawing in drawings:
        sources = []
        if drawing["standalone"]:
            sources.append((OUT / drawing["standalone"], drawing["standalone"]))
        for where in drawing["embedded"]:
            parts, roots = packages[where["file"]]
            label = f"{where['file']} object {where['object']}"
            try:
                obj = xp(roots[DOC], "//w:object")[where["object"] - 1]
                rid = one(xp(obj, "o:OLEObject/@r:id"), label)
                target = one((r.get("Target") for r in roots[RELS] if r.get("Id") == rid), label)
                stream = contents(parts[target_path(DOC, target)])
                sources.append((OUT / "cdx_cache" / (sha(stream) + ".cdxml"), label))
                checked += 1
            except (IndexError, KeyError, OSError, ValueError) as exc:
                checks.errors.append(f"{label}: {exc}")
        for path, label in sources:
            try:
                texts = [caption_text(t) for t in ET.fromstring(path.read_bytes()).xpath(".//page/t")]
            except (OSError, ET.XMLSyntaxError) as exc:
                checks.errors.append(f"{label}: {exc}")
                continue
            applicable = [e for e in entries if e["container"] == drawing["container"]]
            for e in applicable:
                checks.check(any(t == e["context"] and t[e["start"]:e["end"]] == e["text"]
                                 for t in texts), f"{label}: missing caption span {e['id']}")
            for text in texts:
                masked = list(text)
                for e in applicable:
                    if e["context"] == text:
                        masked[e["start"]:e["end"]] = " " * (e["end"] - e["start"])
                checks.check(not LABEL.search("".join(masked)), f"{label}: untagged caption token in {text!r}")
    return checked


def check_inheritance(base_entries, entries, mutations, checks):
    by_id = {e["id"]: e for e in entries}
    removed = {eid for m in mutations for eid in m.get("removes", [])}
    targeted = {m["target"] for m in mutations if "target" in m}
    by_source = {e["id"]: e for e in base_entries}
    changed = set()
    for m in mutations:
        if m["what"] in ("tracked_delete_text", "replace_text"):
            e = by_source[m.get("target_paragraph_of") or m["target"]]
            changed.add((e["container"], e["passage"]))
    for e in base_entries:
        eid = e["id"]
        if eid in removed:
            checks.check(eid not in by_id, f"{eid}: removed entry still in key")
            continue
        row = by_id.get(eid, {})
        checks.check(bool(row), f"{eid}: inherited entry missing")
        if eid not in targeted and (e["container"], e["passage"]) not in changed:
            for k in e:
                if k != "container" or e["container"].endswith(".docx"):
                    checks.check(e[k] == row.get(k), f"{eid}: unrequested change to {k}")


def items_for(spec):
    items = []
    for m in spec["mutations"]:
        for item in m.get("expect_items", []):
            items.append(dict({"file": None, "detail_contains": None}, **item, mutation=m["id"]))
    for item in spec["expect_items"]:
        changes = [m["id"] for m in spec["mutations"] if m["file"] == item["file"]
                   and m["what"].startswith("tracked_")]
        require(item["kind"] == "tracked_changes" and changes, f"No source for item {item}")
        items.append(dict(item, detail_contains=None, mutation=changes[0], mutations=changes))
    return items


def totals(entries):
    per_kind = Counter(e["kind"] for e in entries)
    per_container = defaultdict(Counter)
    for e in entries:
        per_container[e["container"]][e["kind"]] += 1
    return dict(total=len(entries), per_kind={k: per_kind[k] for k in KINDS}, per_container={
        n: dict({k: counts[k] for k in KINDS}, total=sum(counts.values()))
        for n, counts in per_container.items()})


def need_files(paths):
    missing = sorted({str(path) for path in paths if not path.is_file()})
    if missing:
        raise BuildError("Missing required input file(s):\n" + "\n".join(missing))


def preflight(base, base_spec, spec):
    documents = [doc["file"] for doc in base_spec["documents"].values()]
    required = [base / n for n in ["answer_key.json", "manifest.json"] + documents]
    required.extend(base / d["standalone"] for d in spec["drawings"].values() if d["standalone"])
    need_files(required)
    objects = {o["id"]: o for o in read_json(base / "manifest.json")["embedded"]}
    required = []
    for m in spec["mutations"]:
        if m["what"] == "object_to_picture":
            png = Path(objects[m["target_object"]]["drawing"]).with_suffix(".png")
            required.append(base / "proof" / png)
        elif m["what"] == "deliver_as_cdx":
            required.append(PACK / "assets" / Path(m["file"]).with_suffix(".cdx"))
    for filename in documents:
        with zipfile.ZipFile(base / filename) as z:
            for obj in objects.values():
                if obj["document"] == filename:
                    stream = contents(z.read(obj["embedding_part"]))
                    required.append(base / "cdx_cache" / (sha(stream) + ".cdxml"))
    need_files(required)
    return documents, objects


def reset_output():
    require(OUT.resolve() == PACK / "build" and not OUT.is_symlink(),
            f"Refusing to replace redirected output directory {OUT}")
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir()


def manifest_files(paths):
    files = []
    for path in sorted(paths):
        data = path.read_bytes()
        files.append(dict(name=path.relative_to(OUT).as_posix(), size=len(data), sha256=sha(data)))
    return files


def build():
    spec = yaml.safe_load((PACK / "spec.yaml").read_text(encoding="utf-8"))
    base_pack = PACK.parent / spec["base"]
    base = base_pack / "build"
    base_spec = yaml.safe_load((base_pack / "spec.yaml").read_text(encoding="utf-8"))
    documents, objects = preflight(base, base_spec, spec)
    base_entries = read_json(base / "answer_key.json")["entries"]
    mutations = {m["id"]: m for m in spec["mutations"]}
    require(len(mutations) == len(spec["mutations"]), "Duplicate mutation ID")
    reset_output()
    require(not any(OUT.iterdir()), f"Expected an empty output directory: {OUT}")
    print("Clean build: fixtures/pack_b/build/ is empty.")
    print(f"Applying {len(mutations)} mutations from Pack B to Pack A.")
    checks = Checks()
    entries, packages = [], {}
    for filename in documents:
        editor = WordEditor(base / filename, deepcopy(base_entries), objects, spec["author_of_changes"])
        applied = [m for m in mutations.values() if m["file"] == filename]
        for m in applied:
            try:
                editor.apply(m)
            except (BuildError, IndexError, KeyError, AttributeError, TypeError) as exc:
                raise BuildError(f"{m['id']} in {filename}: {exc}") from exc
        path = OUT / filename
        editor.save(path)
        removed = {eid for m in applied for eid in m.get("removes", [])}
        rows = [e for eid, e in editor.entries.items() if eid not in removed] + editor.added
        packages[filename] = check_word(path, editor, rows, applied, checks)
        for m in applied:
            if m["what"] == "replace_text":
                checks.check(editor.entries[m["target"]]["text"] == m["expect"]["text"],
                             f"{m['id']}: wrong saved replacement")
        entries.extend(rows)
        print(f"{filename}: " + " ".join(m["id"] for m in applied))

    drawings, drawing_entries = drawing_sets(spec, base_spec, base_entries, objects, mutations)
    entries.extend(drawing_entries)
    shutil.copytree(base / "cdx_cache", OUT / "cdx_cache")
    payload = {path.relative_to(base).as_posix() for path in (base / "cdx_cache").rglob("*") if path.is_file()}
    for name in sorted(payload):
        checks.check((base / name).read_bytes() == (OUT / name).read_bytes(), f"{name}: cache differs")
    for drawing in drawings:
        name = drawing["standalone"]
        if name:
            shutil.copyfile(base / name, OUT / name)
            payload.add(name)
    for m in mutations.values():
        if m["file"] in documents:
            continue
        name = m["file"]
        if m["what"] == "deliver_as_cdx":
            dest = Path(name).with_suffix(".cdx").name
            asset = PACK / "assets" / dest
            shutil.copyfile(asset, OUT / dest)
            payload.add(dest)
            checks.check(asset.read_bytes() == (OUT / dest).read_bytes(), f"{dest}: asset differs")
            print(f"{dest}: {m['id']}")
        elif m["what"] == "recaption":
            e = one((e for e in base_entries if e["id"] == m["target"]), m["target"])
            data = recaption((base / name).read_bytes(), e, m["new_text"])
            (OUT / name).write_bytes(data)
            checks.check((OUT / name).read_bytes() == data, f"{name}: recaption differs")
            print(f"{name}: {m['id']}")
        else:
            raise BuildError(f"{m['id']}: unknown drawing mutation {m['what']}")
    recaptioned = {m["file"] for m in mutations.values() if m["what"] == "recaption"}
    for name in {d["standalone"] for d in drawings} - recaptioned - {None}:
        checks.check((base / name).read_bytes() == (OUT / name).read_bytes(), f"{name}: copy differs")
    embedded = check_drawings(drawings, drawing_entries, packages, checks)
    checks.unique([e["id"] for e in entries], "answer-key ID")
    check_inheritance(base_entries, entries, mutations.values(), checks)
    payload.update(documents)
    checks.check(payload == {p.relative_to(OUT).as_posix() for p in OUT.rglob("*") if p.is_file()},
                 "Unexpected output file set")
    checks.finish()  # Publish the answer key only after checking the files on disk.

    counts = totals(entries)
    items = items_for(spec)
    key = dict(pack=spec["pack"], stale_location=True, entries=entries,
               items=items, drawings=drawings, totals=counts)
    dump(OUT / "answer_key.json", key)
    payload.add("answer_key.json")
    files = manifest_files(OUT / n for n in payload)
    dump(OUT / "manifest.json", dict(pack=spec["pack"], files=files))
    require(read_json(OUT / "answer_key.json") == key, "Answer-key JSON readback differs")
    require(read_json(OUT / "manifest.json")["files"] == manifest_files(OUT / n for n in payload),
            "Manifest size or SHA-256 readback differs")
    print(f"Checks passed: {len(documents)} DOCX packages, {sum(bool(d['standalone']) for d in drawings)} "
          f"standalone CDXML files, {embedded} embedded drawings.")
    print(f"Answer key: {counts['total']} entries, {len(items)} items, {len(drawings)} drawings.")
    print("Per kind: " + ", ".join(f"{k}={n}" for k, n in counts["per_kind"].items()))
    for name, row in counts["per_container"].items():
        print(f"  {name}: {row['total']}")
    print(f"Manifest verified: {len(files)} payload files (name, bytes, SHA-256).")


if __name__ == "__main__":
    try:
        build()
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, ET.XMLSyntaxError, yaml.YAMLError) as error:
        for line in str(error).splitlines():
            print("FAIL: " + line, file=sys.stderr)
        sys.exit(1)
