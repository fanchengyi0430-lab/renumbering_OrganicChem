from __future__ import annotations

from io import BytesIO
from pathlib import Path
import sys
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "renumber-compounds/scripts"))
from rc.classify import candidate, protection
from rc.docx_reader import W, read_docx
from rc.labels import tokens


NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')


def package(body, related=(), extra_rels=""):
    """A DOCX with deliberately nonstandard part names. related = (type, basename, XML)."""
    main = "word/article.xml"
    types = [('application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', main)]
    rels = extra_rels
    stream = BytesIO()
    with ZipFile(stream, "w") as z:
        z.writestr(main, '<w:document %s><w:body>%s</w:body></w:document>' % (NS, body))
        for i, (kind, name, source) in enumerate(related):
            rels += ('<Relationship Id="r%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                     'relationships/%s" Target="%s"/>' % (i, kind, name))
            types.append(('application/vnd.openxmlformats-officedocument.wordprocessingml.%s+xml' % kind, "word/" + name))
            z.writestr("word/" + name, source)
        z.writestr("word/_rels/article.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/'
                   'package/2006/relationships">%s</Relationships>' % rels)
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
                   ''.join('<Override PartName="/%s" ContentType="%s"/>' % (name, typ) for typ, name in types) + '</Types>')
    return stream.getvalue()


def run(text, props=""):
    return "<w:r><w:rPr>%s</w:rPr><w:t>%s</w:t></w:r>" % (props, text)


def para(*runs):
    return "<w:p>" + "".join(runs) + "</w:p>"


def test_split_runs_and_addresses():
    doc = read_docx(package(para(run("Compound "), run("1", "<w:b/>"), run("2", "<w:b/>"), run("a"))))
    p, = doc.passages
    t, = tokens(p.text)
    c = candidate(p, t)
    assert (t.text, t.start, p.where["part"], p.where["para"]) == ("12a", 9, "word/article.xml", 0)
    assert c.format["mixed"] and not c.format["bold"]
    assert [(s.start, s.end, s.offset, s.node.text, s.run.tag) for s in p.covering(t.start, t.end)] == [
        (9, 10, 0, "1", W+"r"), (10, 11, 0, "2", W+"r"), (11, 12, 0, "a", W+"r")]


def test_styles_and_direct_off():
    styles = ('<w:styles %s><w:docDefaults><w:rPrDefault><w:rPr><w:i/></w:rPr></w:rPrDefault></w:docDefaults>'
              '<w:style w:styleId="Base"><w:rPr><w:b/></w:rPr></w:style>'
              '<w:style w:styleId="Head"><w:name w:val="Heading X"/><w:basedOn w:val="Base"/></w:style>'
              '<w:style w:styleId="Strong"><w:basedOn w:val="Base"/></w:style></w:styles>') % NS
    pp = '<w:pPr><w:pStyle w:val="Head"/></w:pPr>'
    body = para(pp, run("Title 12")) + para(run("3", '<w:rStyle w:val="Strong"/>'),
          run("x", '<w:rStyle w:val="Strong"/><w:b w:val="0"/><w:i w:val="false"/><w:bCs/>'))
    h, p = read_docx(package(body, [("styles", "font-choices.xml", styles)])).passages
    assert h.heading and h.all_bold and h.style_id == "Head" and h.style_name == "Heading X"
    assert h.segments[0].format.bold and p.segments[0].format.bold
    assert p.segments[0].format.italic and not p.segments[1].format.italic
    assert not p.all_bold and not p.segments[1].format.bold


def test_revisions_field_stacks_and_visibility():
    def mark(which):
        return '<w:r><w:fldChar w:fldCharType="%s"/></w:r>' % which
    body = para('<w:ins>' + run("7") + '</w:ins>', '<w:del><w:r><w:delText>12a</w:delText></w:r></w:del>',
                mark("begin"), '<w:r><w:instrText> R</w:instrText><w:instrText>EF abc </w:instrText></w:r>')
    body += para(mark("separate"), run("9 "), mark("begin"), '<w:r><w:instrText>PAGE</w:instrText></w:r>',
                 mark("separate"), run("3"), mark("end"), run(" tail"), mark("end"), run(" 8", "<w:vanish/>"))
    body += para('<w:fldSimple w:instr="DATE">' + run("5") + "</w:fldSimple>")
    doc = read_docx(package(body))
    a, b, d = doc.passages
    assert doc.revisions == {"insertions": 1, "deletions": 1}
    assert [(d.where, d.text) for d in doc.deletions] == [(a.where, "12a")]
    assert a.text == "7" and a.segments[0].flags == ("tracked_insert",)
    assert b.text == "9 3 tail 8"
    assert [s.instructions for s in b.segments] == [("REF",), ("REF", "PAGE"), ("REF",), ()]
    assert b.segments[-1].flags == ("hidden",)
    assert protection(candidate(d, next(tokens(d.text))))[0] == "P10"


def test_textbox_twins_and_literal_characters():
    textbox = "<w:txbxContent>" + para(run("box 8")) + para(run("box 9")) + "</w:txbxContent>"
    box = ('<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>%s</w:drawing></mc:Choice>'
           '<mc:Fallback><w:pict><v:textbox>%s</v:textbox></w:pict></mc:Fallback></mc:AlternateContent>') % (textbox,textbox)
    body = para(run("outer"), '<w:r>' + box + '</w:r>', '<w:r><w:tab/><w:br/><w:cr/><w:noBreakHyphen/>'
                '<w:softHyphen/><w:footnoteReference w:id="3"/></w:r>') + para(run("last"))
    ps = read_docx(package(body)).passages
    assert [p.text for p in ps] == ["outer\t\n\n\u2011", "box 8", "box 9", "last"]
    assert [p.where["para"] for p in ps] == [0, 1, 2, 5]
    assert [(p.where["story"], p.where["twin_para"]) for p in ps[1:3]] == [("textbox", 3), ("textbox", 4)]


def test_notes_comments_headers_and_lock():
    related = [(kind, "x%d.xml" % i, '<w:%s %s><w:%s w:id="8">%s</w:%s></w:%s>' %
                (kind, NS, element, para(run("9")), element, kind))
               for i, (kind, element) in enumerate([("footnotes","footnote"),("endnotes","endnote"),("comments","comment")])]
    related.extend((kind, kind+"Odd.xml", '<w:%s %s>%s</w:%s>' % (tag,NS,para(run(kind)),tag))
                   for kind,tag in [("header","hdr"),("footer","ftr")])
    related.append(("settings", "settingsX.xml", '<w:settings %s><w:documentProtection w:enforcement="1"/></w:settings>' % NS))
    body = '<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>' + para(run("7")) + '</w:sdtContent></w:sdt>'
    doc = read_docx(package(body, related))
    by_story = {p.where["story"]:p for p in doc.passages}
    assert set(by_story) == {"body","footnote","endnote","comment","header","footer"}
    assert by_story["footnote"].where["note"] == by_story["endnote"].where["note"] == "8"
    assert by_story["comment"].segments[0].flags == ("comment",)
    assert doc.protected and by_story["body"].segments[0].flags == ("locked",)


def test_nested_table_grid_and_header():
    def cell(body, span=""):
        return '<w:tc>' + span + body + '</w:tc>'
    def table(*rows):
        return '<w:tbl>' + ''.join('<w:tr>'+r+'</w:tr>' for r in rows) + '</w:tbl>'
    nested = table(cell(para(run("7"))))
    body = table(cell(para(run("entry"))) + cell(para(run("mass (mg)")), '<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>'),
                 cell(para(run("A"))) + cell(para(run("B"))) + cell(nested))
    p = read_docx(package(body)).passages[-1]
    assert (p.where["table"], p.where["row"], p.where["col"], p.column_header) == (1, 2, 3, "mass (mg)")


def test_reference_section_ends_at_next_heading_and_move_revisions_count():
    styles = '<w:styles %s><w:style w:styleId="H"><w:name w:val="heading 2"/></w:style></w:styles>' % NS
    pp = '<w:pPr><w:pStyle w:val="H"/></w:pPr>'
    body = para(pp, run("Literature")) + para(run("series 7")) + para(pp, run("Supplement")) + para(
        '<w:moveFrom>' + run("5") + '</w:moveFrom><w:moveTo>' + run("8") + '</w:moveTo>')
    doc = read_docx(package(body, [("styles","style.xml",styles)]))
    assert [p.in_references for p in doc.passages] == [True, True, False, False]
    p = doc.passages[-1]
    assert p.text == "8" and p.segments[0].flags == ("tracked_insert",)
    assert [(d.where, d.text) for d in doc.deletions] == [(p.where, "5")]
    assert doc.revisions == {"insertions":1, "deletions":1}


def test_alternate_fallback_when_it_holds_the_only_text_or_picture():
    box = '<w:txbxContent>' + para(run("7")) + '</w:txbxContent>'
    body = para('<w:r><mc:AlternateContent><mc:Choice Requires="other"><w:drawing/></mc:Choice>'
                '<mc:Fallback><w:pict><v:textbox>%s</v:textbox><v:imagedata r:id="photo"/>'
                '</w:pict></mc:Fallback></mc:AlternateContent></w:r>' % box)
    doc = read_docx(package(body))
    assert [(p.where["story"], p.text) for p in doc.passages] == [("body", ""), ("textbox", "7")]
    assert len(doc.pictures) == 1


def test_alternate_ole_preview_is_not_reported_as_a_separate_picture():
    body = para('<w:r><mc:AlternateContent><mc:Choice Requires="a"><w:drawing><pic:pic><a:blip r:embed="im"/>'
                '</pic:pic></w:drawing></mc:Choice><mc:Fallback><w:object><v:shape><v:imagedata r:id="im"/>'
                '</v:shape><o:OLEObject ProgID="ChemDraw.Document.6" Type="Embed" r:id="ole"/></w:object>'
                '</mc:Fallback></mc:AlternateContent></w:r>')
    rels = '<Relationship Id="im" Type="x/image" Target="media/preview.emf"/>'
    doc = read_docx(package(body, extra_rels=rels))
    obj, = doc.objects
    assert obj["inline"] and obj["preview"] == "word/media/preview.emf" and doc.pictures == []
