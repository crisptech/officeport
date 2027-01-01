"""What a written Word, OpenDocument or RTF file says about its headings, its spacing and its right-to-left tables."""

import re
import zipfile
from itertools import pairwise

import pypdfium2 as pdfium
import pytest
import typeport
from docmake import DocMake, sprm
from fixtures import NS, write_docx
from test_html import STYLES as HTML_STYLES
from test_html import make, p, run, style
from test_m16f_doc import tdef

import officeport
from officeport import odt
from officeport.model import Document, Paragraph, heading_level

APPENDIX = ('<w:style w:type="paragraph" w:styleId="Appx"><w:name w:val="Appendix Heading"/><w:basedOn w:val="Heading2"/>'
            '<w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>')
STYLES = {"word/styles.xml": HTML_STYLES.replace("</w:styles>", APPENDIX)}


@pytest.fixture(autouse=True)
def arial():
    if typeport.find_font("Times New Roman") is None:
        pytest.skip("Times New Roman is not installed")


def part(path, name: str) -> str:
    return zipfile.ZipFile(path).read(name).decode()


def headings(path) -> list:
    """(level, text) of the headings, as our own reader of the file finds them."""
    doc = officeport.read_document(path)
    return [(level, "".join(i.text for i in b.items)) for b in doc.blocks
            if isinstance(b, Paragraph) and (level := heading_level(doc, b))]


# --- headings -----------------------------------------------------------------------------------------------------------

BODY = p(run("One"), ppr=style("Heading1")) + p(run("text")) + p(run("Two"), ppr=style("Heading2")) \
    + p(run("Annex"), ppr=style("Appx")) + p(run("not one"), ppr='<w:outlineLvl w:val="9"/>')
FOUND = [(1, "One"), (2, "Two"), (2, "Annex")]


@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
def test_headings_stay_headings_through_every_format(tmp_path, ext):
    first = make(tmp_path, BODY, STYLES)
    officeport.write_document(first, tmp_path / f"a.{ext}")
    assert headings(tmp_path / f"a.{ext}") == FOUND
    for again in ("docx", "odt", "rtf"):
        officeport.write_document(tmp_path / f"a.{ext}", tmp_path / f"b.{again}")
        assert headings(tmp_path / f"b.{again}") == FOUND, (ext, again)


def test_the_files_name_the_heading_styles(tmp_path):
    """What Word's navigation pane, its tables of contents and LibreOffice go by."""
    first = make(tmp_path, BODY, STYLES)
    for ext in ("docx", "odt", "rtf"):
        officeport.write_document(first, tmp_path / f"a.{ext}")
    assert part(tmp_path / "a.docx", "word/document.xml").count('<w:pPr><w:pStyle w:val="Heading2"/>') == 2
    styles = part(tmp_path / "a.docx", "word/styles.xml")
    assert '<w:name w:val="heading 1"/>' in styles and '<w:outlineLvl w:val="1"/>' in styles and "Heading3" not in styles
    content, styles = part(tmp_path / "a.odt", "content.xml"), part(tmp_path / "a.odt", "styles.xml")
    assert content.count("<text:h ") == 3 and 'style:parent-style-name="Heading_20_1"' in content
    assert 'style:display-name="Heading 2"' in styles and 'style:default-outline-level="2"' in styles
    rtf = (tmp_path / "a.rtf").read_text("ascii")
    assert "{\\s2\\outlinelevel1\\sbasedon0\\snext0 heading 2;}" in rtf and rtf.count("\\pard\\plain\\s2") == 2


def test_a_document_without_headings_has_no_heading_styles(tmp_path):
    first = make(tmp_path, p(run("text")))
    for ext in ("docx", "odt", "rtf"):
        officeport.write_document(first, tmp_path / f"a.{ext}")
    assert "eading" not in part(tmp_path / "a.docx", "word/styles.xml") + part(tmp_path / "a.odt", "styles.xml")
    assert "stylesheet" not in (tmp_path / "a.rtf").read_text("ascii")


def test_an_rtf_heading_is_known_by_its_styles_name_alone(tmp_path):
    """LibreOffice writes no \\outlinelevel for its heading styles."""
    (tmp_path / "a.rtf").write_bytes(b"{\\rtf1\\ansi{\\stylesheet{\\s0 Normal;}{\\s7\\b heading 3;}{\\*\\cs8 heading 4;}}"
                                     b"\\pard\\plain\\s7 Head\\par\\pard\\plain\\s0 text\\par"
                                     b"\\pard\\plain\\s7\\outlinelevel9 plain again\\par}")
    assert headings(tmp_path / "a.rtf") == [(3, "Head")]


def test_an_opendocument_paragraph_in_a_heading_style_is_a_heading_only_as_text_h(tmp_path):
    officeport.write_document(make(tmp_path, BODY, STYLES), tmp_path / "a.odt")
    with zipfile.ZipFile(tmp_path / "a.odt") as src, zipfile.ZipFile(tmp_path / "b.odt", "w") as out:
        for n in src.namelist():
            data = src.read(n)
            if n == "content.xml":
                data = re.sub(rb'<text:h ([^>]*) text:outline-level="1">(.*?)</text:h>', rb"<text:p \1>\2</text:p>", data)
            out.writestr(n, data)
    assert headings(tmp_path / "b.odt") == FOUND[1:]


@pytest.mark.parametrize(("outline", "name", "level"), [(0, "", 1), (8, "", 9), (9, "", 0), (None, "heading 4", 4), (None, "Heading 4", 4),
                                                        (None, "heading 10", 0), (None, "my heading 1", 0), ("1", "", 0), (9, "heading 1", 0)])
def test_the_level_of_a_heading(outline, name, level):
    doc = Document([])
    doc.style_names["X"] = name
    assert heading_level(doc, Paragraph({"pStyle": "X", **({} if outline is None else {"outline": outline})}, [], {})) == level


def test_an_old_word_files_styles_one_to_nine_are_headings(tmp_path):
    m = DocMake()
    for istd in range(3):
        m.style(istd, name=("Normal", "heading 1", "heading 2")[istd])
    m.para("One", istd=1)
    m.para("text")
    m.para("Two", istd=2)
    m.para("body level", istd=2, papx=sprm(0x2640, b"\x09"))
    m.write(tmp_path / "a.doc")
    assert headings(tmp_path / "a.doc") == [(1, "One"), (2, "Two")]


# --- spacing between paragraphs -------------------------------------------------------------------------------------------

def test_libreoffice_can_read_the_layout_settings(tmp_path):
    """The settings' names start with a prefix that has to be declared: without it LibreOffice passes over all of them."""
    officeport.write_document(make(tmp_path, p(run("x"))), tmp_path / "a.odt")
    text = part(tmp_path / "a.odt", "settings.xml")
    assert 'config:name="ooo:configuration-settings"' in text and 'xmlns:ooo="http://openoffice.org/2004/office"' in text
    assert '<config:config-item config:name="AddParaTableSpacing" config:type="boolean">false<' in text


def test_the_spreadsheets_settings_are_declared_too(tmp_path):
    from test_links_slides import book

    from officeport.sheet import ods
    ods.write(book(), tmp_path / "a.ods")
    text = part(tmp_path / "a.ods", "settings.xml")
    assert '"ooo:view-settings"' in text and 'xmlns:ooo="http://openoffice.org/2004/office"' in text


def gap(path, tmp_path) -> float:
    officeport.convert(path, tmp_path / "gap.pdf")
    doc = pdfium.PdfDocument(tmp_path / "gap.pdf")
    try:
        page = doc[0].get_textpage()
        text = page.get_text_range()
        return page.get_charbox(text.index("A"))[1] - page.get_charbox(text.index("B"))[1]
    finally:
        doc.close()


@pytest.mark.parametrize("adds", [False, True])
@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
def test_whether_two_spaces_add_up_is_said_in_every_format(tmp_path, adds, ext):
    settings = (f'<?xml version="1.0"?><w:settings {NS}><w:compat>{"<w:doNotUseHTMLParagraphAutoSpacing/>" if adds else ""}'
                '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>'
                "</w:compat></w:settings>")
    space = '<w:spacing w:before="400" w:after="200"/>'
    write_docx(tmp_path / "a.docx", p(run("A"), ppr=space) + p(run("B"), ppr=space), extra={"word/settings.xml": settings})
    officeport.write_document(tmp_path / "a.docx", tmp_path / f"b.{ext}")
    if ext == "docx":
        assert ("doNotUseHTMLParagraphAutoSpacing" in part(tmp_path / "b.docx", "word/settings.xml")) == adds
    elif ext == "odt":
        assert f'"AddParaTableSpacing" config:type="boolean">{"true" if adds else "false"}<' in part(tmp_path / "b.odt", "settings.xml")
    else:
        assert ("\\htmautsp" in (tmp_path / "b.rtf").read_text("ascii")) != adds
    assert gap(tmp_path / "a.docx", tmp_path) == pytest.approx(gap(tmp_path / f"b.{ext}", tmp_path), abs=0.2)


def test_an_opendocument_text_that_says_nothing_adds_its_spaces_up(tmp_path):
    """LibreOffice's own default, asked of LibreOffice: 10 pt after and 20 pt before make 30, and "false" makes them 20."""
    space = '<w:spacing w:before="400" w:after="200"/>'
    officeport.write_document(make(tmp_path, p(run("A"), ppr=space) + p(run("B"), ppr=space)), tmp_path / "a.odt")
    with zipfile.ZipFile(tmp_path / "a.odt") as src, zipfile.ZipFile(tmp_path / "b.odt", "w") as out:
        for n in src.namelist():
            if n != "settings.xml":
                out.writestr(n, src.read(n))
    assert gap(tmp_path / "b.odt", tmp_path) - gap(tmp_path / "a.odt", tmp_path) == pytest.approx(10, abs=0.2)


@pytest.mark.parametrize("bits", [0x00, 0x04, 0xFB])
def test_an_old_word_file_says_whether_its_spaces_add_up(tmp_path, bits):
    m = DocMake()
    m.para("A")
    m.tables[31] = b"\0" * 512 + bytes([bits]) + b"\0" * 31  # Dop2000: its Copts start at byte 508
    assert officeport.read_document(m.write(tmp_path / "a.doc")).add_spacing == (bits == 0x04)
    m.tables = {31: b"\xff" * 512, 32: b"\xff" * 8}  # Word 97's shorter settings do not hold it
    assert not officeport.read_document(m.write(tmp_path / "b.doc")).add_spacing


# --- right-to-left tables -------------------------------------------------------------------------------------------------

EDGE = ('<w:tcBorders><w:left w:val="single" w:sz="24" w:space="0" w:color="FF0000"/></w:tcBorders>'
        '<w:tcMar><w:left w:w="600" w:type="dxa"/></w:tcMar>')


def table(props: str) -> str:
    def cell(text, width, more=""):
        return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{more}</w:tcPr>{p(run(text))}</w:tc>'
    return (f'<w:tbl><w:tblPr>{props}<w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
            f'<w:gridCol w:w="4000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{cell("first", 4000, EDGE)}{cell("second", 2000)}</w:tr>'
            "</w:tbl>") + p(run("after"))


def places(path, tmp_path) -> dict:
    """Where the words start and where the red edge is, in points from the page's left."""
    officeport.convert(path, tmp_path / "t.pdf")
    doc = pdfium.PdfDocument(tmp_path / "t.pdf")
    try:
        page = doc[0]
        text = page.get_textpage()
        found = {w: text.get_charbox(text.get_text_range().index(w))[0] for w in ("first", "second")}
        picture = page.render(scale=2).to_numpy()  # blue, green, red
        red = (picture[..., 2] > 200) & (picture[..., 1] < 80) & (picture[..., 0] < 80)
        found["red"] = red.any(axis=0).nonzero()[0].mean() / 2
        return found
    finally:
        doc.close()


@pytest.mark.parametrize(("props", "right"), [("", 523.3), ('<w:tblInd w:w="720" w:type="dxa"/>', 487.3), ('<w:jc w:val="right"/>', 372),
                                              ('<w:jc w:val="center"/>', 447.6)])
def test_a_right_to_left_table_starts_at_the_right_in_every_format(tmp_path, props, right):
    make(tmp_path, table("<w:bidiVisual/>" + props))
    first = places(tmp_path / "t.docx", tmp_path)
    assert first["red"] == pytest.approx(right, abs=2.5)
    assert first["second"] < first["first"] < first["red"]
    for ext in ("docx", "odt", "rtf"):
        officeport.write_document(tmp_path / "t.docx", tmp_path / f"b.{ext}")
        again = places(tmp_path / f"b.{ext}", tmp_path)
        assert all(again[k] == pytest.approx(first[k], abs=1.0) for k in first), (ext, first, again)


def test_a_left_to_right_table_stays_one(tmp_path):
    make(tmp_path, table(""))
    found = places(tmp_path / "t.docx", tmp_path)
    assert found["red"] < found["first"] < found["second"]
    for ext, name in (("docx", "word/document.xml"), ("odt", "content.xml")):
        officeport.write_document(tmp_path / "t.docx", tmp_path / f"b.{ext}")
        assert "bidiVisual" not in part(tmp_path / f"b.{ext}", name)
    officeport.write_document(tmp_path / "t.docx", tmp_path / "b.html", into="html")
    assert "dir=" not in (tmp_path / "b.html").read_text("utf-8").split("<table", 1)[1][:20]
    make(tmp_path, table("<w:bidiVisual/>"))
    officeport.write_document(tmp_path / "t.docx", tmp_path / "b.html", into="html")
    assert '<table dir="rtl">' in (tmp_path / "b.html").read_text("utf-8")


def test_a_table_style_can_say_right_to_left_and_the_table_take_it_back(tmp_path):
    rtl = ('<w:style w:type="table" w:styleId="R"><w:name w:val="R"/><w:tblPr><w:bidiVisual/></w:tblPr></w:style></w:styles>')
    extra = {"word/styles.xml": HTML_STYLES.replace("</w:styles>", rtl)}
    doc = officeport.read_document(make(tmp_path, table('<w:tblStyle w:val="R"/>')
                                        + table('<w:tblStyle w:val="R"/><w:bidiVisual w:val="0"/>'), extra))
    assert [b.rtl for b in doc.blocks if hasattr(b, "rtl")] == [True, False]


def test_an_rtf_row_says_its_direction(tmp_path):
    row = "\\trowd\\trleft0\\{}\\cellx2000\\cellx4000\\pard\\intbl a\\cell b\\cell\\row\\pard x\\par "
    (tmp_path / "a.rtf").write_text("{\\rtf1\\ansi " + "".join(map(row.format, ("ltrrow", "rtlrow", "irow0"))) + "}", "ascii")
    assert [b.rtl for b in officeport.read_document(tmp_path / "a.rtf").blocks if hasattr(b, "rtl")] == [False, True, False]


@pytest.mark.parametrize("op", [0x560B, 0x5664])
@pytest.mark.parametrize("on", [0, 1])
def test_an_old_word_table_says_its_direction(tmp_path, op, on):
    m = DocMake()
    cell = sprm(0x2416, b"\x01")
    m.para("a", papx=cell, mark="\x07")
    m.para("b", papx=cell, mark="\x07")
    m.para("", papx=cell + sprm(0x2417, b"\x01") + sprm(op, bytes([on, 0])) + tdef([1440, 2880]), mark="\x07")
    m.para("after")
    found = [b.rtl for b in officeport.read_document(m.write(tmp_path / "a.doc")).blocks if hasattr(b, "rtl")]
    assert found == [bool(on)]


# ---- no space between paragraphs of the same style ------------------------------------------------------------------

LISTED = ('<w:style w:type="paragraph" w:default="1" w:styleId="Std"><w:name w:val="Normal"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Li"><w:name w:val="List &amp; Paragraph"/><w:pPr><w:contextualSpacing/>'
          '</w:pPr></w:style><w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/></w:style>')


def close_document(tmp_path, styles: list, own: str = ""):
    """One paragraph per style named (None: none said), each asking for 20 pt after it."""
    body = "".join(f'<w:p><w:pPr>{f"<w:pStyle w:val={chr(34)}{s}{chr(34)}/>" if s else ""}<w:spacing w:before="0" w:after="400"/>{own}</w:pPr>'
                   f'<w:r><w:t>Line{k}</w:t></w:r></w:p>' for k, s in enumerate(styles))
    return write_docx(tmp_path / "in.docx", body, extra={"word/styles.xml": f"<w:styles {NS}>{LISTED}</w:styles>"})


def steps(path, tmp_path) -> list:
    """How far each line of the page stands below the one before it."""
    officeport.convert(path, tmp_path / "o.pdf")
    page = pdfium.PdfDocument(tmp_path / "o.pdf")[0].get_textpage()
    tops = sorted((page.get_rect(k)[1] for k in range(page.count_rects())), reverse=True)
    return [round(a - b, 1) for a, b in pairwise(tops)]


@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
@pytest.mark.parametrize("styles, own, close", [
    (["Li", "Li", None, "Other", "Other"], "", [True, False, False, False]),
    ([None, "Std", "Other", None], "<w:contextualSpacing/>", [True, False, False]),  # unsaid and Normal are one style
], ids=["a list's style", "every paragraph"])
def test_only_paragraphs_of_one_style_stand_close(tmp_path, styles, own, close, ext):
    source = close_document(tmp_path, styles, own)
    want = steps(source, tmp_path)
    assert [step < 15 for step in want] == close and max(want) - min(want) == pytest.approx(20, abs=0.3)
    out = tmp_path / f"o.{ext}"
    officeport.write_document(source, out)
    assert steps(out, tmp_path) == pytest.approx(want, abs=0.2)


@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
def test_a_plain_paragraph_that_stands_close_only_to_plain_ones_and_a_list_in_a_cell(tmp_path, ext):
    def para(name: str, style: str, close: bool) -> str:
        return (f'<w:p><w:pPr>{f"<w:pStyle w:val={chr(34)}{style}{chr(34)}/>" if style else ""}<w:spacing w:before="0" w:after="400"/>'
                f'{"<w:contextualSpacing/>" if close else ""}</w:pPr><w:r><w:t>{name}</w:t></w:r></w:p>')
    cell = para("a", "Li", False) + para("b", "Li", False) + para("c", "Other", False) + para("d", "Other", False)
    styles = {"word/styles.xml": f"<w:styles {NS}>{LISTED}</w:styles>"}
    for k, body in enumerate((para("a", "", True) + para("b", "Other", False) + para("c", "", True) + para("d", "", True),
                              ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" '
                               f'w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl><w:p/>'))):
        source = write_docx(tmp_path / f"in{k}.docx", body, extra=styles)
        want = steps(source, tmp_path)
        assert [step < 15 for step in want] == [[False, False, True], [True, False, False]][k]
        officeport.write_document(source, tmp_path / f"o.{ext}")
        assert steps(tmp_path / f"o.{ext}", tmp_path) == pytest.approx(want, abs=0.2)


def test_the_files_name_the_styles_that_stand_close(tmp_path):
    source = close_document(tmp_path, ["Li", "Li", "Other"])
    for ext in ("docx", "odt", "rtf"):
        officeport.write_document(source, tmp_path / f"o.{ext}")
    styles = part(tmp_path / "o.docx", "word/styles.xml")
    assert '<w:name w:val="List &amp; Paragraph"/>' in styles and "Other" not in styles  # only those that are needed
    assert 'style:display-name="List &amp; Paragraph"' in part(tmp_path / "o.odt", "styles.xml")
    rtf = (tmp_path / "o.rtf").read_text("ascii")
    assert "{\\s10\\sbasedon0 List & Paragraph;}" in rtf and rtf.count("\\pard\\plain\\s10\\") == 2
    used = re.findall(r'<w:pStyle w:val="(\w+)"', part(tmp_path / "o.docx", "word/document.xml"))
    assert len(used) == 2 and all(f'w:styleId="{name}"' in styles for name in used)
    plain = close_document(tmp_path, ["Other", "Other"])
    officeport.write_document(plain, tmp_path / "p.rtf")
    assert "stylesheet" not in (tmp_path / "p.rtf").read_text("ascii")


def test_no_kerning_below_the_size_word_names_and_letters_as_wide_as_the_font_says(tmp_path):
    body = "".join(f'<w:p><w:r><w:rPr><w:kern w:val="28"/><w:sz w:val="{size}"/></w:rPr><w:t>AVA</w:t></w:r></w:p>' for size in (20, 28))
    officeport.write_document(write_docx(tmp_path / "in.docx", body), tmp_path / "o.odt")
    content, styles = part(tmp_path / "o.odt", "content.xml"), part(tmp_path / "o.odt", "styles.xml")
    kerned = [s for s in re.findall(r"<style:style .*?</style:style>", content) if 'letter-kerning="true"' in s]
    assert kerned and all('fo:font-size="14pt"' in s for s in kerned)
    assert 'style:letter-kerning="false"' in re.search(r"<style:default-style .*?</style:default-style>", styles)[0]
    assert re.search(r'config:name="PrinterIndependentLayout" config:type="string">high-resolution<', part(tmp_path / "o.odt", "settings.xml"))


def test_a_heading_with_a_hanging_first_line_gets_no_tab_of_libreoffices(tmp_path):
    officeport.write_document(make(tmp_path, p(run("One"), ppr=style("Heading1"))), tmp_path / "o.odt")
    assert re.search(r'<style:style style:name="Heading_20_1"[^>]* style:list-style-name=""', part(tmp_path / "o.odt", "styles.xml"))


# ---- what LibreOffice needs to be told in an .odt -------------------------------------------------------------------


def test_a_right_to_left_paragraph_names_the_pages_side(tmp_path):
    body = "".join(f'<w:p><w:pPr>{bidi}<w:jc w:val="{jc}"/></w:pPr><w:r><w:t>{name}</w:t></w:r></w:p>' for bidi, jc, name in (
        ("<w:bidi/>", "left", "one"), ("<w:bidi/>", "right", "two"), ("<w:bidi/>", "both", "three"), ("", "left", "four")))
    source = write_docx(tmp_path / "in.docx", body)
    officeport.write_document(source, tmp_path / "o.odt")
    content = part(tmp_path / "o.odt", "content.xml")
    found = []
    for name in ("one", "two", "three", "four"):
        style = re.findall(r'<text:p text:style-name="(\w+)"', content[:content.index(f">{name}<")])[-1]
        found.append(re.search(rf'<style:style style:name="{style}".*?fo:text-align="(\w+)"', content, re.DOTALL)[1])
    assert found == ["end", "start", "justify", "start"]  # LibreOffice takes start and end for the page's left and right
    assert [p.pp.get("jc") or "left" for p in odt.read(tmp_path / "o.odt").blocks] == ["left", "right", "both", "left"]


def test_neighbouring_cells_share_their_line(tmp_path):
    officeport.write_document(write_docx(tmp_path / "in.docx", table("")), tmp_path / "o.odt")
    assert re.search(r'<style:default-style style:family="table"><style:table-properties table:border-model="collapsing"',
                     part(tmp_path / "o.odt", "styles.xml"))


BREAK = ('<w:p><w:pPr>{mark}<w:sectPr>{kind}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
         'w:left="1440"/></w:sectPr></w:pPr>{run}</w:p>')


@pytest.mark.parametrize("next_kind, run, before, kept", [
    ("nextPage", "", "<w:p><w:r><w:t>A</w:t></w:r></w:p>", 2),
    ("continuous", "", "<w:p><w:r><w:t>A</w:t></w:r></w:p>", 3),  # an empty line in the middle of a page
    ("nextPage", "<w:r><w:t>B</w:t></w:r>", "<w:p><w:r><w:t>A</w:t></w:r></w:p>", 3),
    ("nextPage", '<w:bookmarkStart w:id="0" w:name="here"/><w:bookmarkEnd w:id="0"/>', "<w:p><w:r><w:t>A</w:t></w:r></w:p>", 3),
    ("nextPage", "", "", 2),  # all there is in its section
], ids=["dropped", "continuous", "has text", "has a bookmark", "alone"])
def test_an_empty_paragraph_that_only_ends_a_section_starts_no_page(tmp_path, next_kind, run, before, kept):
    last = (f'<w:sectPr><w:type w:val="{next_kind}"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" '
            'w:bottom="1440" w:left="1440"/></w:sectPr>')
    body = before + BREAK.format(mark="", kind="", run=run) + "<w:p><w:r><w:t>C</w:t></w:r></w:p>"
    officeport.write_document(write_docx(tmp_path / "in.docx", body, last), tmp_path / "o.odt")
    assert len(re.findall(r"<text:p\b", part(tmp_path / "o.odt", "content.xml"))) == kept
