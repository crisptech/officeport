"""HTML written from the document model (officeport.html): one test per rule, each on a small .docx built in code.
The controls script that breaks each rule in the writer and shows its test failing is kept outside the repo."""

from __future__ import annotations

import base64
import re
from html.parser import HTMLParser
from xml.sax.saxutils import escape

import pytest
from fixtures import DOC_RELS, NS, write_docx

import officeport
from officeport import html as ohtml

PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==")
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"

STYLES = (f'<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
          '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>'
          '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Pre"><w:name w:val="Preformatted Text"/><w:basedOn w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="BlockQ"><w:name w:val="Block Quotation"/><w:basedOn w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Quotations"><w:name w:val="Quotations"/><w:basedOn w:val="Normal"/></w:style>'
          '<w:style w:type="character" w:styleId="StrgEmph"><w:name w:val="Strong Emphasis"/></w:style>'
          '<w:style w:type="character" w:styleId="Tele"><w:name w:val="Teletype"/></w:style>'
          '<w:style w:type="character" w:styleId="Emph"><w:name w:val="Emphasis"/></w:style>'
          '<w:style w:type="character" w:styleId="Strg"><w:name w:val="Strong"/></w:style>'
          '<w:style w:type="character" w:styleId="Src"><w:name w:val="Source Text"/></w:style>'
          '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:u w:val="single"/></w:rPr></w:style>'
          '</w:styles>')

NUMBERS = (f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0">'
           '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
           '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/></w:lvl></w:abstractNum>'
           '<w:abstractNum w:abstractNumId="1">'
           '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/></w:lvl>'
           '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/></w:lvl></w:abstractNum>'
           '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
           '</w:numbering>')


def rels(*items: str) -> str:
    base = DOC_RELS.replace("</Relationships>", "")
    return base + "".join(items) + "</Relationships>"


def make(tmp_path, body: str, extra: dict | None = None, name: str = "t.docx"):
    parts = {"word/styles.xml": '<?xml version="1.0" encoding="UTF-8"?>' + STYLES,
             "word/numbering.xml": '<?xml version="1.0" encoding="UTF-8"?>' + NUMBERS}
    parts.update(extra or {})
    return write_docx(tmp_path / name, body, extra=parts)


def convert(tmp_path, body: str, extra: dict | None = None) -> str:
    path = make(tmp_path, body, extra)
    fragment, _ = ohtml.body(officeport.read_document(path), path)
    return fragment


def run(text: str, rpr: str = "") -> str:
    return f'<w:r>{"<w:rPr>" + rpr + "</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def p(*runs: str, ppr: str = "") -> str:
    return f'<w:p>{"<w:pPr>" + ppr + "</w:pPr>" if ppr else ""}{"".join(runs)}</w:p>'


def style(sid: str) -> str:
    return f'<w:pStyle w:val="{sid}"/>'


def numbered(num: int, level: int = 0) -> str:
    return f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr>'


# --- headings ---------------------------------------------------------------------------------------------------

def test_word_headings_become_h1_to_h3_and_the_title_h1(tmp_path):
    out = convert(tmp_path, p(run("One"), ppr=style("Heading1")) + p(run("Two"), ppr=style("Heading2"))
                  + p(run("Three"), ppr=style("Heading3")) + p(run("Name"), ppr=style("Title")) + p(run("Body")))
    assert "<h1>One</h1>" in out and "<h2>Two</h2>" in out and "<h3>Three</h3>" in out
    assert "<h1>Name</h1>" in out
    assert "<p>Body</p>" in out


def test_a_heading_style_that_is_bold_adds_no_strong(tmp_path):
    out = convert(tmp_path, p(run("One"), ppr=style("Heading1")) + p(run("Bold", "<w:b/>")))
    assert "<h1>One</h1>" in out
    assert "<p><strong>Bold</strong></p>" in out


# --- inline formatting -------------------------------------------------------------------------------------------

def test_bold_italic_underline_strike_superscript_subscript(tmp_path):
    body = p(run("b", "<w:b/>"), run("i", "<w:i/>"), run("u", '<w:u w:val="single"/>'), run("s", "<w:strike/>"),
             run("p", '<w:vertAlign w:val="superscript"/>'), run("q", '<w:vertAlign w:val="subscript"/>'))
    out = convert(tmp_path, body)
    for tag, letter in (("strong", "b"), ("em", "i"), ("u", "u"), ("s", "s"), ("sup", "p"), ("sub", "q")):
        assert f"<{tag}>{letter}</{tag}>" in out, tag


def test_runs_with_the_same_formatting_share_one_element(tmp_path):
    out = convert(tmp_path, p(run("one ", '<w:b/><w:color w:val="FF0000"/>'), run("two", "<w:b/>"), run(" three")))
    assert out.count("<strong>") == 1 and "<strong>one two</strong> three" in out


@pytest.mark.parametrize("sid, tag", [("Emph", "em"), ("Strg", "strong"), ("StrgEmph", "strong"), ("Src", "code"), ("Tele", "code")])
def test_character_style_names_become_emphasis_strong_and_code(tmp_path, sid, tag):
    out = convert(tmp_path, p(run("x", f'<w:rStyle w:val="{sid}"/>')))
    assert f"<p><{tag}>x</{tag}></p>" in out


def test_preformatted_paragraphs_make_one_pre(tmp_path):
    body = p(run("line1"), ppr=style("Pre")) + p(run("line2"), ppr=style("Pre")) + p(run("between")) + p(run("line3"), ppr=style("Pre"))
    out = convert(tmp_path, body)
    assert out.count("<pre>") == 2 and "<pre>line1" + chr(10) + "line2</pre>" in out and "<pre>line3</pre>" in out


@pytest.mark.parametrize("sid", ["Quote", "BlockQ", "Quotations"])
def test_quotation_paragraphs_make_one_blockquote(tmp_path, sid):
    out = convert(tmp_path, p(run("q1"), ppr=style(sid)) + p(run("q2"), ppr=style(sid)) + p(run("after")))
    assert "<blockquote><p>q1</p><p>q2</p></blockquote>" in out and "<p>after</p>" in out


def test_line_and_page_breaks(tmp_path):
    body = p(run("a"), '<w:r><w:br/></w:r>', run("b"), '<w:r><w:br w:type="page"/></w:r>', run("c")) \
        + p('<w:r><w:br w:type="page"/></w:r>')
    out = convert(tmp_path, body)
    assert "a<br />b" in out
    assert 'b<br class="page-break"' in out
    assert '<div class="page-break"' in out


def test_text_and_attributes_are_escaped(tmp_path):
    hostile = '<script>alert("x")</script> & <b onclick=1>'
    out = convert(tmp_path, p(run(hostile)))
    assert "<script" not in out and "&lt;script&gt;" in out and "&amp;" in out
    assert "<b onclick" not in out


# --- links -------------------------------------------------------------------------------------------------------

LINK = f'<Relationship Id="rId20" Type="{REL}hyperlink" Target="https://example.org/a?x=1&amp;y=2" TargetMode="External"/>'
BAD = f'<Relationship Id="rId21" Type="{REL}hyperlink" Target="javascript:alert(1)" TargetMode="External"/>'


def test_external_internal_and_field_hyperlinks(tmp_path):
    body = (p(f'<w:hyperlink r:id="rId20">{run("web")}</w:hyperlink>')
            + p(f'<w:hyperlink w:anchor="_Toc1">{run("toc")}</w:hyperlink>')
            + p('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "http://f.example/" </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run("field") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'))
    out = convert(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK)})
    assert '<a href="https://example.org/a?x=1&amp;y=2">web</a>' in out
    assert '<a href="#_Toc1">toc</a>' in out
    assert '<a href="http://f.example/">field</a>' in out


def test_a_link_around_formatted_runs_is_one_link(tmp_path):
    body = p(f'<w:hyperlink r:id="rId20">{run("a", "<w:b/>")}{run("b")}{run("c", "<w:i/>")}</w:hyperlink>')
    out = convert(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK)})
    assert out.count("<a ") == 1 and "<strong>a</strong>b<em>c</em></a>" in out


def test_a_script_link_keeps_its_text_but_not_its_address(tmp_path):
    out = convert(tmp_path, p(f'<w:hyperlink r:id="rId21">{run("click")}</w:hyperlink>'), {"word/_rels/document.xml.rels": rels(BAD)})
    assert "click" in out and "javascript" not in out and "<a " not in out


def test_the_underline_of_a_link_is_not_written(tmp_path):
    link_style = '<w:rStyle w:val="Hyperlink"/>'
    body = p(f'<w:hyperlink r:id="rId20">{run("web", link_style)}</w:hyperlink>')
    out = convert(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK)})
    assert "<u>" not in out and ">web</a>" in out


def test_bookmarks_become_anchors(tmp_path):
    out = convert(tmp_path, p('<w:bookmarkStart w:id="1" w:name="mark1"/>', run("here"), '<w:bookmarkEnd w:id="1"/>'))
    assert '<a id="mark1"></a>' in out and "here" in out


# --- lists -------------------------------------------------------------------------------------------------------

def test_numbered_and_bulleted_lists_nest_by_level(tmp_path):
    body = (p(run("one"), ppr=numbered(1)) + p(run("sub"), ppr=numbered(1, 1)) + p(run("two"), ppr=numbered(1))
            + p(run("plain")) + p(run("dot"), ppr=numbered(2)) + p(run("dot2"), ppr=numbered(2, 1)))
    out = convert(tmp_path, body)
    assert out.startswith("<ol><li>one<ol><li>sub</li></ol></li><li>two</li></ol>\n")
    assert "<p>plain</p>\n<ul><li>dot<ul><li>dot2</li></ul></li></ul>" in out


def test_a_list_that_goes_on_after_text_keeps_its_number(tmp_path):
    body = (p(run("a"), ppr=numbered(1)) + p(run("b"), ppr=numbered(1)) + p(run("text")) + p(run("c"), ppr=numbered(1)))
    out = convert(tmp_path, body)
    assert '<ol start="3">' in out


# --- tables ------------------------------------------------------------------------------------------------------

def cell(text: str, extra: str = "", width: int = 2000) -> str:
    return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{extra}</w:tcPr>{p(run(text))}</w:tc>'


def table(rows: list[str], grid: int = 2) -> str:
    cols = "".join('<w:gridCol w:w="2000"/>' for _ in range(grid))
    return f"<w:tbl><w:tblPr/><w:tblGrid>{cols}</w:tblGrid>{''.join(rows)}</w:tbl>"


def test_a_table_is_rows_and_cells_with_a_header_row(tmp_path):
    rows = ['<w:tr><w:trPr><w:tblHeader/></w:trPr>' + cell("H1") + cell("H2") + "</w:tr>", "<w:tr>" + cell("a") + cell("b") + "</w:tr>"]
    out = convert(tmp_path, table(rows))
    assert "<thead>" in out and "<th><p>H1</p></th>" in out and "<td><p>b</p></td>" in out


def test_merged_cells_become_colspan_and_rowspan(tmp_path):
    rows = ["<w:tr>" + cell("wide", '<w:gridSpan w:val="2"/>', 4000) + "</w:tr>",
            "<w:tr>" + cell("tall", '<w:vMerge w:val="restart"/>') + cell("x") + "</w:tr>",
            "<w:tr>" + cell("", "<w:vMerge/>") + cell("y") + "</w:tr>"]
    out = convert(tmp_path, table(rows))
    assert '<td colspan="2"><p>wide</p></td>' in out
    assert '<td rowspan="2"><p>tall</p></td>' in out
    assert out.count("<td") == 4  # wide, tall, x, y: the covered cell is not written


# --- pictures ----------------------------------------------------------------------------------------------------

IMAGE = f'<Relationship Id="rId30" Type="{REL}image" Target="media/image1.png"/>'


def drawing(alt: str) -> str:
    return ('<w:r><w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/>'
            f'<wp:docPr id="1" name="Picture 1" descr="{escape(alt, {chr(34): "&quot;"})}"/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData>'
            '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill>'
            '<a:blip r:embed="rId30"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


def test_a_picture_is_embedded_as_a_data_uri_with_its_alt_text(tmp_path):
    out = convert(tmp_path, p(drawing('a "quoted" <b>')), {"word/_rels/document.xml.rels": rels(IMAGE), "word/media/image1.png": PNG})
    found = re.search(r'<img src="data:image/png;base64,([A-Za-z0-9+/=]+)" alt="([^"]*)" />', out)
    assert found and base64.b64decode(found.group(1)) == PNG
    assert found.group(2) == "a &quot;quoted&quot; &lt;b&gt;"


# --- notes -------------------------------------------------------------------------------------------------------

NOTES = {
    "word/footnotes.xml": f'<w:footnotes {NS}><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>{run(" First note")}</w:p></w:footnote></w:footnotes>',
    "word/endnotes.xml": f'<w:endnotes {NS}><w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r>{run(" The end note")}</w:p></w:endnote></w:endnotes>',
    "word/_rels/document.xml.rels": rels(f'<Relationship Id="rId40" Type="{REL}footnotes" Target="footnotes.xml"/>',
                                         f'<Relationship Id="rId41" Type="{REL}endnotes" Target="endnotes.xml"/>'),
}


def test_footnotes_and_endnotes_are_linked_lists_at_the_end(tmp_path):
    body = p(run("Text"), '<w:r><w:footnoteReference w:id="1"/></w:r>', run(" more"), '<w:r><w:endnoteReference w:id="1"/></w:r>')
    out = convert(tmp_path, body, NOTES)
    assert '<sup><a href="#footnote-1" id="footnote-ref-1">[1]</a></sup>' in out
    assert '<li id="footnote-1"><p>First note <a href="#footnote-ref-1">&#8593;</a></p></li>' in out
    assert 'href="#endnote-1" id="endnote-ref-1"' in out
    assert '<li id="endnote-1"><p>The end note <a href="#endnote-ref-1">&#8593;</a></p></li>' in out
    assert out.index("footnote-1\">") > out.index("more")  # the lists come after the body


# --- the whole thing ---------------------------------------------------------------------------------------------

class Scan(HTMLParser):
    def __init__(self):
        super().__init__()
        self.bad = []

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "iframe", "object", "embed", "form", "link", "meta", "style", "base"):
            self.bad.append(tag)
        for name, value in attrs:
            if name.startswith("on") or (name in ("src", "href") and value and not value.startswith(("data:image/", "#", "http", "mailto"))):
                self.bad.append(f"{name}={value[:20]}")


def test_a_hostile_document_gives_a_page_with_nothing_that_runs_or_fetches(tmp_path):
    bad_rels = f'<Relationship Id="rId22" Type="{REL}hyperlink" Target="data:text/html,x" TargetMode="External"/>'
    body = (p(f'<w:hyperlink r:id="rId21">{run("a")}</w:hyperlink>') + p(f'<w:hyperlink r:id="rId22">{run("b")}</w:hyperlink>')
            + p(run('<img src="http://tracker.example/x.gif" onerror="x()"><iframe src=//e>')))
    out = convert(tmp_path, body, {"word/_rels/document.xml.rels": rels(BAD, bad_rels)})
    scan = Scan()
    scan.feed(out)
    assert scan.bad == []


def test_write_document_writes_a_page_with_its_title_and_the_body(tmp_path):
    path = make(tmp_path, p(run("Hello"), ppr=style("Heading1")))
    target = tmp_path / "out.html"
    report = officeport.write_document(path, target)
    page = target.read_text(encoding="utf-8")
    assert page.startswith("<!doctype html>") and "<title>t</title>" in page and "<h1>Hello</h1>" in page
    assert report["not_written"] == {}


def test_text_is_the_same_as_the_plain_text_writer(tmp_path):
    body = p(run("Alpha beta"), ppr=style("Heading1")) + p(run("gamma ", "<w:b/>"), run("delta")) + table(["<w:tr>" + cell("c1") + cell("c2") + "</w:tr>"])
    path = make(tmp_path, body)
    fragment, _ = ohtml.body(officeport.read_document(path), path)
    words = re.sub(r"<[^>]+>", " ", fragment).split()
    txt = tmp_path / "t.txt"
    officeport.write_document(path, txt)
    assert words == txt.read_text(encoding="utf-8").split()


def test_the_reader_keeps_where_links_go_and_the_names_of_styles(tmp_path):
    path = make(tmp_path, p(f'<w:hyperlink r:id="rId20">{run("web")}</w:hyperlink>', ppr=style("Heading1")),
                {"word/_rels/document.xml.rels": rels(LINK)})
    doc = officeport.read_document(path)
    assert doc.blocks[0].items[0].link == "https://example.org/a?x=1&y=2"
    assert doc.style_names["Heading1"] == "heading 1"


def test_right_to_left_paragraphs_say_so(tmp_path):
    out = convert(tmp_path, p(run("abc"), ppr="<w:bidi/>") + p(run("def")))
    assert '<p dir="rtl">abc</p>' in out and "<p>def</p>" in out


WPS = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
GROUP_IMAGES = {"word/_rels/document.xml.rels": rels(IMAGE, f'<Relationship Id="rId31" Type="{REL}image" Target="media/image2.png"/>'),
                "word/media/image1.png": PNG, "word/media/image2.png": PNG}


def box(text: str) -> str:
    return f'<wps:wsp {WPS}><wps:txbx><w:txbxContent>{p(run(text))}</w:txbxContent></wps:txbx></wps:wsp>'


def test_the_text_of_every_box_in_a_drawing_is_written(tmp_path):
    drawing_xml = ('<w:r><w:drawing><wp:anchor><wp:extent cx="952500" cy="476250"/>'
                   '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData>'
                   + box("first box") + box("second box") + "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>")
    out = convert(tmp_path, p(run("body"), drawing_xml))
    assert "body" in out and "first box" in out and "second box" in out


def test_every_picture_of_a_group_is_written(tmp_path):
    blips = '<a:blip r:embed="rId30"/><a:blip r:embed="rId31"/>'
    group = ('<w:r><w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/><wp:docPr id="1" name="G"/>'
             '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData>'
             f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill>{blips}</pic:blipFill></pic:pic>'
             '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
    out = convert(tmp_path, p(group), GROUP_IMAGES)
    assert out.count("<img ") == 2


def test_the_pictures_of_a_drawing_with_text_boxes_are_written_too(tmp_path):
    drawing_xml = ('<w:r><w:drawing><wp:anchor><wp:extent cx="952500" cy="476250"/>'
                   '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData>'
                   + box("caption") + '<a:blip r:embed="rId30"/>' + "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>")
    out = convert(tmp_path, p(run("body"), drawing_xml), GROUP_IMAGES)
    assert "caption" in out and out.count("<img ") == 1


def test_a_label_without_a_list_is_kept_as_text(tmp_path):
    from officeport.model import Document, Paragraph

    doc = Document()
    labelled = Paragraph({}, [], {}, label=officeport.model.Inline("t", "(a)", {}, ("space", "left")))
    labelled.items.append(officeport.model.Inline("t", "text", {}))
    doc.blocks = [labelled]
    out, _ = ohtml.body(doc)
    assert out == "<p>(a) text</p>"
