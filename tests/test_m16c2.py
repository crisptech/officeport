"""The rules of M16 16c-2, each on a small file built in code: the OpenDocument text reader (styles and their
inheritance, tab stops, lengths, page styles with headers, lists, right-to-left alignment, tables, frames around tables,
notes, fields, sections, lines in the text, fonts' kinds), the RTF reader (groups and styles, Unicode and code pages,
tables, list labels, notes, sections and headers, pictures, fields, run direction, line spacing), the .docm / .dotx
package rewrite, and the layout's text columns and document grid."""

from __future__ import annotations

import base64
import zipfile

import pytest
import typeport
from fixtures import SECTION, para, write_docx

import officeport
from officeport import layout, odt, repack, rtf
from officeport.errors import OfficeportError
from officeport.model import Paragraph, Table

NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
      'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
      'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
      'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
      'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
      'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
      'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
      'xmlns:xlink="http://www.w3.org/1999/xlink" '
      'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"')
PAGE = ('<style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="8.5in" fo:page-height="11in" '
        'fo:margin-top="0.5in" fo:margin-bottom="0.5in" fo:margin-left="1in" fo:margin-right="1in"/>'
        '<style:header-style><style:header-footer-properties fo:min-height="0.5in" fo:margin-bottom="0.3in"/>'
        '</style:header-style></style:page-layout>')
PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC")


def write_odt(path, body: str, auto: str = "", styles: str = "", masters: str = "", page_auto: str = PAGE,
              lists: str = "", fonts: str = "", pictures: dict | None = None):
    default = ('<style:default-style style:family="paragraph"><style:paragraph-properties style:tab-stop-distance="0.5in"/>'
               '<style:text-properties style:font-name="Arial" fo:font-size="12pt"/></style:default-style>')
    font_decls = ('<office:font-face-decls><style:font-face style:name="Arial" svg:font-family="Arial" '
                  'style:font-family-generic="swiss"/>' + fonts + '</office:font-face-decls>')
    master = masters or ('<style:master-page style:name="Standard" style:page-layout-name="pm1">'
                         '<style:header><text:p>Head of every page</text:p></style:header></style:master-page>')
    content = (f'<?xml version="1.0" encoding="UTF-8"?><office:document-content {NS}>{font_decls}'
               f'<office:automatic-styles>{auto}</office:automatic-styles><office:body><office:text>{body}'
               '</office:text></office:body></office:document-content>')
    styles_xml = (f'<?xml version="1.0" encoding="UTF-8"?><office:document-styles {NS}>{font_decls}<office:styles>{default}'
                  f'{styles}{lists}</office:styles><office:automatic-styles>{page_auto}</office:automatic-styles>'
                  f'<office:master-styles>{master}</office:master-styles></office:document-styles>')
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles_xml)
        for name, data in (pictures or {}).items():
            z.writestr(name, data)
    return path


def paragraphs(doc) -> list:
    out = []

    def walk(blocks):
        for b in blocks:
            if isinstance(b, Paragraph):
                out.append(b)
            elif isinstance(b, Table):
                for r in b.rows:
                    for c in r.cells:
                        walk(c.blocks)
    walk(doc.blocks)
    return out


def text(p: Paragraph) -> str:
    return "".join(i.text for i in p.items if i.kind == "t")


def need(family: str) -> None:
    if typeport.find_font(family) is None:
        pytest.skip(f"{family} is not installed")


# --- OpenDocument text -----------------------------------------------------------------------------------------------

def test_odt_styles_inherit_from_the_default_style_a_common_style_and_an_automatic_one(tmp_path):
    styles = ('<style:style style:name="Base" style:family="paragraph"><style:paragraph-properties fo:margin-bottom="0.1in" '
              'fo:text-align="center"/><style:text-properties fo:font-weight="bold" fo:font-size="14pt"/></style:style>'
              '<style:style style:name="Child" style:family="paragraph" style:parent-style-name="Base">'
              '<style:text-properties fo:font-style="italic" fo:font-size="150%"/></style:style>')
    auto = ('<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Child">'
            '<style:paragraph-properties fo:margin-left="0.5in"/></style:style>')
    doc = odt.read(write_odt(tmp_path / "a.odt", '<text:p text:style-name="P1">Styled</text:p>', auto, styles))
    p = doc.blocks[0]
    assert p.pp["ind_left"] == 36.0 and p.pp["sp_after"] == 7.2 and p.pp["jc"] == "center"
    assert p.pp["pStyle"] == "Child"  # the common style, for spacing between paragraphs of the same style
    rp = p.items[0].rp
    assert rp["b"] and rp["i"] and rp["sz"] == 21.0 and rp["font_ascii"] == "Arial"  # 150 % of the parent's 14 pt


def test_odt_a_styles_tab_stops_replace_the_ones_it_inherits(tmp_path):
    styles = ('<style:style style:name="Base" style:family="paragraph"><style:paragraph-properties><style:tab-stops>'
              '<style:tab-stop style:position="3in" style:type="center"/></style:tab-stops></style:paragraph-properties>'
              '</style:style>')
    auto = ('<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Base"><style:paragraph-properties>'
            '<style:tab-stops><style:tab-stop style:position="3.25in" style:type="right" style:leader-style="dotted" '
            'style:leader-text="."/></style:tab-stops></style:paragraph-properties></style:style>')
    doc = odt.read(write_odt(tmp_path / "a.odt", '<text:p text:style-name="P1">a<text:tab/>b</text:p>', auto, styles))
    assert doc.blocks[0].pp["tabs"] == ((234.0, "right", "dot"),)


def test_odt_lengths_are_taken_to_whole_twentieths_of_a_point(tmp_path):
    auto = ('<style:style style:name="T1" style:family="text"><style:text-properties fo:letter-spacing="0.0028in"/>'
            '</style:style>')
    doc = odt.read(write_odt(tmp_path / "a.odt", '<text:p><text:span text:style-name="T1">spaced</text:span></text:p>', auto))
    assert doc.blocks[0].items[0].rp["spacing"] == 0.2  # 0.2016 pt as written: Word's 4 twips


def test_odt_a_page_style_with_a_header_starts_the_text_below_the_headers_height(tmp_path):
    doc = odt.read(write_odt(tmp_path / "a.odt", "<text:p>Body</text:p>"))
    s = doc.final_section
    assert s.header == 36.0 and s.top == 72.0  # 0.5 in to the header, its minimum height 0.5 in; the spacing is not added
    assert s.page_width == 612.0 and s.left == 72.0 and s.bottom == 36.0
    assert text(s.headers["default"][0]) == "Head of every page"


def test_odt_list_numbers_follow_their_level_and_continue_across_lists(tmp_path):
    lists = ('<text:list-style style:name="L1"><text:list-level-style-number text:level="1" style:num-format="1" '
             'style:num-suffix="."><style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
             '<style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="0.5in" '
             'fo:text-indent="-0.25in" fo:margin-left="0.5in"/></style:list-level-properties></text:list-level-style-number>'
             '<text:list-level-style-number text:level="2" style:num-format="a" style:num-prefix="(" style:num-suffix=")" '
             'text:display-levels="1"/></text:list-style>')
    body = ('<text:list text:style-name="L1"><text:list-item><text:p>one</text:p><text:list><text:list-item><text:p>sub'
            '</text:p></text:list-item></text:list></text:list-item><text:list-item><text:p>two</text:p></text:list-item>'
            '</text:list><text:p>between</text:p>'
            '<text:list text:continue-numbering="true" text:style-name="L1"><text:list-item><text:p>three</text:p>'
            '</text:list-item></text:list>'
            '<text:list text:style-name="L1"><text:list-item><text:p>again one</text:p></text:list-item></text:list>')
    ps = paragraphs(odt.read(write_odt(tmp_path / "a.odt", body, lists=lists)))
    labels = [(text(p), p.label.text if p.label else None) for p in ps]
    assert labels == [("one", "1."), ("sub", "(a)"), ("two", "2."), ("between", None), ("three", "3."), ("again one", "1.")]
    assert ps[0].pp["ind_left"] == 36.0 and ps[0].pp["ind_first"] == -18.0 and ps[0].label.data == ("tab", "left")


def test_odt_a_list_labels_character_style_brings_only_what_it_sets(tmp_path):
    styles = ('<style:style style:name="Body" style:family="paragraph"><style:text-properties fo:font-size="10pt"/>'
              '</style:style><style:style style:name="Bullets" style:family="text"><style:text-properties '
              'style:font-name="Symbol"/></style:style>')
    lists = ('<text:list-style style:name="L1"><text:list-level-style-bullet text:level="1" text:style-name="Bullets" '
             'text:bullet-char="•"/></text:list-style>')
    body = '<text:list text:style-name="L1"><text:list-item><text:p text:style-name="Body">item</text:p></text:list-item></text:list>'
    p = odt.read(write_odt(tmp_path / "a.odt", body, styles=styles, lists=lists)).blocks[0]
    assert p.label.text == "•" and p.label.rp["sz"] == 10.0  # the paragraph's size, not a text style's default


def test_odt_the_paragraph_marks_own_style_sizes_an_empty_paragraph_and_the_list_number(tmp_path):
    auto = ('<style:style style:name="T1" style:family="text"><style:text-properties fo:font-size="1pt"/></style:style>'
            '<style:style style:name="T2" style:family="text"><style:text-properties fo:font-size="8pt"/></style:style>')
    lists = '<text:list-style style:name="L1"><text:list-level-style-bullet text:level="1" text:bullet-char="•"/></text:list-style>'
    body = ('<text:p loext:marker-style-name="T1"/><text:list text:style-name="L1"><text:list-item>'
            '<text:p loext:marker-style-name="T2">item</text:p></text:list-item></text:list>')
    doc = odt.read(write_odt(tmp_path / "a.odt", body, auto, lists=lists))
    assert doc.blocks[0].mark_rp["sz"] == 1.0 and doc.blocks[1].label.rp["sz"] == 8.0
    assert doc.blocks[1].items[0].rp["sz"] == 12.0  # the text keeps the paragraph's size


def test_odt_start_and_end_in_a_right_to_left_paragraph_are_read_as_word_wrote_them(tmp_path):
    auto = ('<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-align="end" '
            'style:writing-mode="rl-tb"/></style:style><style:style style:name="P2" style:family="paragraph">'
            '<style:paragraph-properties fo:text-align="end"/></style:style>')
    doc = odt.read(write_odt(tmp_path / "a.odt", '<text:p text:style-name="P1">a</text:p><text:p text:style-name="P2">b</text:p>',
                             auto))
    assert doc.blocks[0].pp["bidi"] and doc.blocks[0].pp["jc"] == "left"  # Word's start: the right margin
    assert doc.blocks[1].pp["jc"] == "right"


def test_odt_tables_spans_and_cells_covered_from_above(tmp_path):
    auto = ('<style:style style:name="Tb" style:family="table"><style:table-properties style:width="4in"/></style:style>'
            '<style:style style:name="Tb.A" style:family="table-column"><style:table-column-properties style:column-width="1in"/>'
            '</style:style><style:style style:name="Tb.C" style:family="table-cell"><style:table-cell-properties '
            'fo:padding-left="0.1in" fo:border="0.5pt solid #000000" fo:background-color="#ff0000"/></style:style>')
    body = ('<table:table table:style-name="Tb"><table:table-column table:style-name="Tb.A" table:number-columns-repeated="4"/>'
            '<table:table-row><table:table-cell table:style-name="Tb.C" table:number-columns-spanned="2" '
            'table:number-rows-spanned="2"><text:p>big</text:p></table:table-cell><table:covered-table-cell/>'
            '<table:table-cell><text:p>c</text:p></table:table-cell><table:table-cell><text:p>d</text:p></table:table-cell>'
            '</table:table-row><table:table-row><table:covered-table-cell/><table:covered-table-cell/>'
            '<table:table-cell><text:p>e</text:p></table:table-cell><table:table-cell><text:p>f</text:p></table:table-cell>'
            '</table:table-row></table:table>')
    t = odt.read(write_odt(tmp_path / "a.odt", body, auto)).blocks[0]
    assert t.grid == [72.0] * 4
    first, second = t.rows
    assert [(c.width, c.span, c.vmerge) for c in first.cells] == [(144.0, 2, "restart"), (72.0, 1, None), (72.0, 1, None)]
    assert [(c.width, c.span, c.vmerge) for c in second.cells] == [(144.0, 2, "continue"), (72.0, 1, None), (72.0, 1, None)]
    assert first.cells[0].fill == "FF0000" and first.cells[0].margins["left"] == 7.2
    assert first.cells[0].borders["top"][0] == "single" and first.cells[1].borders["top"][0] == "none"


def test_odt_a_table_as_wide_as_the_text_takes_the_text_width_of_its_page_style(tmp_path):
    auto = ('<style:style style:name="Tb" style:family="table"><style:table-properties style:rel-width="50%"/></style:style>'
            '<style:style style:name="Tb.A" style:family="table-column"><style:table-column-properties '
            'style:rel-column-width="1*"/></style:style><style:style style:name="Tb.B" style:family="table-column">'
            '<style:table-column-properties style:rel-column-width="3*"/></style:style>')
    body = ('<table:table table:style-name="Tb"><table:table-column table:style-name="Tb.A"/>'
            '<table:table-column table:style-name="Tb.B"/><table:table-row><table:table-cell><text:p>a</text:p>'
            '</table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table>')
    t = odt.read(write_odt(tmp_path / "a.odt", body, auto)).blocks[0]
    assert t.grid == [58.5, 175.5]  # half of 468 pt, shared 1 : 3


def test_odt_a_frame_around_a_table_placed_against_its_paragraph_is_laid_out_in_the_flow(tmp_path):
    auto = ('<style:style style:name="fr1" style:family="graphic"><style:graphic-properties style:vertical-rel="paragraph" '
            'style:horizontal-rel="paragraph"/></style:style>')
    table = ('<table:table><table:table-column/><table:table-row><table:table-cell><text:p>in the frame</text:p>'
             '</table:table-cell></table:table-row></table:table>')
    body = (f'<text:p><draw:frame draw:style-name="fr1" text:anchor-type="paragraph" svg:width="3in" svg:height="1in">'
            f'<draw:text-box>{table}</draw:text-box></draw:frame>after</text:p>')
    doc = odt.read(write_odt(tmp_path / "a.odt", body, auto))
    assert isinstance(doc.blocks[0], Table) and text(doc.blocks[1]) == "after"
    assert not any(i.kind == "anchor" for i in doc.blocks[1].items)


def test_odt_notes_numbers_and_fields(tmp_path):
    body = ('<text:p>See<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body>'
            '<text:p>The note.</text:p></text:note-body></text:note> and<text:note text:note-class="endnote">'
            '<text:note-citation>i</text:note-citation><text:note-body><text:p>The end.</text:p></text:note-body>'
            '</text:note> page <text:page-number>3</text:page-number> of <text:page-count>9</text:page-count></text:p>')
    doc = odt.read(write_odt(tmp_path / "a.odt", body))
    kinds = [(i.kind, i.text) for i in doc.blocks[0].items]
    assert ("fn", "1") in kinds and ("page", "1") in kinds and ("pages", "1") in kinds and ("t", "i") in kinds
    note = next(iter(doc.footnotes.values()))[0]
    assert note.items[0].text == "1" and note.items[0].rp["vert"] == "superscript" and text(note).endswith("The note.")
    assert text(doc.endnotes[0][0]) == "iThe end."


def test_odt_a_paragraph_naming_a_page_style_starts_a_section_and_a_first_page_header_makes_a_title_page(tmp_path):
    masters = ('<style:master-page style:name="Standard" style:page-layout-name="pm1"><style:header><text:p>every</text:p>'
               '</style:header><style:header-first><text:p>first</text:p></style:header-first></style:master-page>'
               '<style:master-page style:name="Wide" style:page-layout-name="pm2"/>')
    page_auto = PAGE + ('<style:page-layout style:name="pm2"><style:page-layout-properties fo:page-width="11in" '
                        'fo:page-height="8.5in"/></style:page-layout>')
    auto = '<style:style style:name="P1" style:family="paragraph" style:master-page-name="Wide"/>'
    doc = odt.read(write_odt(tmp_path / "a.odt", '<text:p>one</text:p><text:p text:style-name="P1">two</text:p>', auto,
                             masters=masters, page_auto=page_auto))
    first = doc.blocks[0].section
    assert first is not None and first.title_page and text(first.headers["first"][0]) == "first"
    assert doc.final_section.page_width == 792.0 and doc.blocks[1].section is None


def test_odt_a_line_in_the_text_is_drawn_where_it_stands(tmp_path):
    body = '<text:p>a<draw:line text:anchor-type="as-char" svg:x1="0in" svg:y1="0in" svg:x2="-2in" svg:y2="0in"/></text:p>'
    p = odt.read(write_odt(tmp_path / "a.odt", body)).blocks[0]
    pic = next(i.data for i in p.items if i.kind == "img")
    assert pic.kind == "line" and pic.width == 144.0


def test_odt_a_missing_font_takes_a_stand_in_of_its_kind(tmp_path):
    fonts = '<style:font-face style:name="NoSuchSans" svg:font-family="No Such Sans Font" style:font-family-generic="swiss"/>'
    doc = odt.read(write_odt(tmp_path / "a.odt", "<text:p>x</text:p>", fonts=fonts))
    assert doc.font_table["No Such Sans Font"]["family"] == "swiss"


def test_odt_pictures_come_from_the_package(tmp_path):
    body = ('<text:p><draw:frame text:anchor-type="as-char" svg:width="1in" svg:height="0.5in"><draw:image '
            'xlink:href="Pictures/dot.png"/></draw:frame></text:p>')
    src = write_odt(tmp_path / "a.odt", body, pictures={"Pictures/dot.png": PNG})
    report = officeport.convert(src, tmp_path / "a.pdf")
    assert report["pages"] == 1 and b"/Subtype /Image" in (tmp_path / "a.pdf").read_bytes().replace(b"/Subtype/Image", b"/Subtype /Image")


def test_odt_a_text_document_that_is_not_one_is_refused(tmp_path):
    good = write_odt(tmp_path / "good.odt", "<text:p>text</text:p>")
    assert text(odt.read(good).blocks[0]) == "text"
    path = tmp_path / "a.odt"  # the same parts, but a spreadsheet's mimetype
    with zipfile.ZipFile(good) as zin, zipfile.ZipFile(path, "w") as z:
        for name in zin.namelist():
            data = zin.read(name)
            z.writestr(name, b"application/vnd.oasis.opendocument.spreadsheet" if name == "mimetype" else data)
    with pytest.raises(OfficeportError):
        odt.read(path)


# --- RTF --------------------------------------------------------------------------------------------------------------

HEAD = (r"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fswiss\fcharset0 Arial;}{\f1\froman\fcharset2 Symbol;}"
        r"{\f2\fnil\fcharset204 Times New Roman;}}{\colortbl;\red255\green0\blue0;}"
        r"{\stylesheet{\s0\fs20 Normal;}{\s1\sbasedon0\b\fs32\sa240 heading 1;}{\s2\sbasedon1\i Sub;}}")


def write_rtf(path, body: str):
    path.write_bytes((HEAD + body + "}").encode("latin-1"))
    return path


def test_rtf_styles_apply_with_what_they_are_based_on_and_direct_formatting_wins(tmp_path):
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", r"\pard\plain\s2\sa60\cf1 Heading text\par"))
    p = doc.blocks[0]
    rp = p.items[0].rp
    assert rp["b"] and rp["i"] and rp["sz"] == 16.0 and rp["color"] == "FF0000" and rp["font_ascii"] == "Arial"
    assert p.pp["sp_after"] == 3.0 and p.pp["pStyle"] == "2"


def test_rtf_unicode_with_its_fallback_skipped_and_code_page_bytes(tmp_path):
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", r"\pard\uc1 caf\u233\'e9 {\f2 \'c4\'e0}{\f1 \'b7}\par"))
    assert text(doc.blocks[0]) == "café Да"


def test_rtf_a_table_with_merged_cells_and_words_paddings(tmp_path):
    row = (r"\trowd\trleft0\trpaddl108\trpaddfl3\clvmgf\clbrdrt\brdrs\brdrw10\cellx2880\clpadt200\clpadft3\cellx5760")
    row2 = r"\trowd\trleft0\clvmrg\cellx2880\cellx5760"
    body = (row + r"\pard\intbl first\cell\pard\intbl second\cell\row" + row2 + r"\pard\intbl\cell\pard\intbl fourth\cell\row"
            r"\pard after\par")
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", body))
    t, after = doc.blocks
    assert isinstance(t, Table) and text(after) == "after"
    a, b = t.rows[0].cells
    assert (a.width, a.vmerge, b.width) == (144.0, "restart", 144.0)
    assert t.rows[1].cells[0].vmerge == "continue"
    assert a.borders["top"][0] == "single" and a.borders["top"][1] == 0.5
    assert a.margins["left"] == 5.4 and b.margins["left"] == 10.0  # \clpadt is the cell's left padding, as Word writes it


def test_rtf_the_list_label_is_the_text_the_writer_put_in_listtext(tmp_path):
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", r"\pard{\listtext\pard\plain 3.\tab}\ls1\fi-360\li360 Third item\par"
                                                 r"\pard{\listtext\pard\plain \u61623\'3f\tab}\ls2 Bullet\par"))
    first, second = doc.blocks
    assert first.label.text == "3." and first.label.data == ("tab", "left") and first.pp["ind_first"] == -18.0
    assert second.label.text == "" and second.label.rp["symbol"]  # a Symbol bullet written with the text's font


def test_rtf_footnotes_and_endnotes(tmp_path):
    body = (r"\pard Text{\super\chftn}{\footnote\pard\plain{\super\chftn} The note.}"
            r" more{\super\chftn}{\footnote\ftnalt\pard\plain\chftn  End note.}\par")
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", body))
    items = doc.blocks[0].items
    assert [(i.kind, i.text) for i in items if i.kind in ("fn", "t")][1:3] == [("fn", "1"), ("t", " more")]
    assert any(i.kind == "t" and i.text == "i" for i in items)
    assert text(doc.footnotes["rtf1"][0]) == "1 The note." and text(doc.endnotes[0][0]) == "i End note."


def test_rtf_sections_headers_and_the_title_page(tmp_path):
    body = (r"\sectd\pgwsxn12240\pghsxn15840\margtsxn1440\headery720\titlepg{\header\pard Every page\par}"
            r"{\headerf\pard First page\par}\pard one\par\sect\sectd\sbkpage\pgwsxn15840\pghsxn12240 \pard two\par")
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", body))
    first = doc.blocks[0].section
    assert first.title_page and first.header == 36.0 and text(first.headers["first"][0]) == "First page"
    assert doc.final_section.page_width == 792.0 and text(doc.final_section.headers["default"][0]) == "Every page"


def test_rtf_a_picture_is_kept_for_the_pdf(tmp_path):
    body = r"\pard {\pict\pngblip\picw1\pich1\picwgoal1440\pichgoal720 " + PNG.hex() + r"}\par"
    src = write_rtf(tmp_path / "a.rtf", body)
    doc = rtf.read(src)
    pic = next(i.data for i in doc.blocks[0].items if i.kind == "img")
    assert (pic.width, pic.height) == (72.0, 36.0) and doc.pictures[pic.part] == PNG
    officeport.convert(src, tmp_path / "a.pdf")
    assert b"Image" in (tmp_path / "a.pdf").read_bytes()


def test_rtf_fields_page_numbers_and_link_results(tmp_path):
    body = (r"\pard Page {\field{\*\fldinst PAGE }{\fldrslt 7}} of {\field{\*\fldinst NUMPAGES}{\fldrslt 9}}"
            r" {\field{\*\fldinst HYPERLINK \"https://example.org\"}{\fldrslt the link}}\par")
    items = rtf.read(write_rtf(tmp_path / "a.rtf", body)).blocks[0].items
    assert [i.kind for i in items if i.kind in ("page", "pages")] == ["page", "pages"]
    assert "the link" in "".join(i.text for i in items if i.kind == "t") and "7" not in "".join(i.text for i in items)


def test_rtf_run_direction_and_line_spacing(tmp_path):
    body = r"\pard\rtlpar\sl-280\slmult0{\ltrch\rtlch \u1605\'3f\u1585\'3f}\par\pard\sl360\slmult1 x\par\pard\sl300\slmult0 y\par"
    a, b, c = rtf.read(write_rtf(tmp_path / "a.rtf", body)).blocks
    assert a.pp["bidi"] and a.items[0].rp["rtl"] and (a.pp["line"], a.pp["line_rule"]) == (280, "exact")
    assert (b.pp["line"], b.pp["line_rule"]) == (360, "auto") and (c.pp["line"], c.pp["line_rule"]) == (300, "atLeast")


def test_rtf_deep_groups_and_non_rtf_are_refused(tmp_path):
    with pytest.raises(OfficeportError):
        rtf.read(write_rtf(tmp_path / "a.rtf", "{" * 5000 + "x" + "}" * 5000))
    (tmp_path / "b.rtf").write_bytes(b"not rtf at all")
    with pytest.raises(OfficeportError):
        rtf.read(tmp_path / "b.rtf")


# --- .docm and .dotx to .docx --------------------------------------------------------------------------------------

def macro_file(tmp_path, kind: str):
    src = write_docx(tmp_path / "a.docx", para("Body text"))
    out = tmp_path / f"a.{kind}"
    main = {"docm": "application/vnd.ms-word.document.macroEnabled.main+xml",
            "dotx": "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"}[kind]
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info)
            if info.filename == "[Content_Types].xml":
                data = data.replace(b"</Types>", f'<Override PartName="/word/document.xml" ContentType="{main}"/>'
                                    '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'.encode())
            if info.filename == "word/_rels/document.xml.rels" and kind == "docm":
                data = data.replace(b"</Relationships>", b'<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/'
                                    b'2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
            zout.writestr(info, data)
        if kind == "docm":
            zout.writestr("word/vbaProject.bin", b"no code")
            zout.writestr("word/_rels/vbaProject.bin.rels", b'<Relationships xmlns="http://schemas.openxmlformats.org/'
                          b'package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/'
                          b'2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>')
            zout.writestr("word/vbaData.xml", b"<x/>")
    return out


@pytest.mark.parametrize("kind", ["docm", "dotx"])
def test_repack_keeps_every_part_but_the_macro_project_byte_for_byte(tmp_path, kind):
    src = macro_file(tmp_path, kind)
    report = repack.to_docx(src, tmp_path / "out.docx")
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(tmp_path / "out.docx") as b:
        before = {n: a.read(n) for n in a.namelist()}
        after = {n: b.read(n) for n in b.namelist()}
    gone = {"word/vbaProject.bin", "word/_rels/vbaProject.bin.rels", "word/vbaData.xml"} if kind == "docm" else set()
    assert set(before) - set(after) == gone and set(report["removed"]) == gone
    for name, data in after.items():
        if name in ("[Content_Types].xml", "word/_rels/document.xml.rels"):
            continue
        assert data == before[name], name
    types = after["[Content_Types].xml"].decode()
    assert "wordprocessingml.document.main+xml" in types and "macroEnabled" not in types and "template.main" not in types
    assert "vbaProject" not in types  # the .bin default goes with the last .bin part
    assert b"vbaProject" not in after["word/_rels/document.xml.rels"]
    assert report["kind"] == kind


def test_repack_leaves_out_a_macro_project_nothing_points_to(tmp_path):
    src = macro_file(tmp_path, "dotx")
    with zipfile.ZipFile(src, "a") as z:
        z.writestr("word/vbaProject.bin", b"no code, no relationship")
        z.writestr("word/extra.bin", b"a .bin of the macro project's content type")
    report = repack.to_docx(src, tmp_path / "out.docx")
    with zipfile.ZipFile(tmp_path / "out.docx") as b:
        assert "word/vbaProject.bin" not in b.namelist() and "word/extra.bin" not in b.namelist()
        assert "vbaProject" not in b.read("[Content_Types].xml").decode()
    assert set(report["removed"]) == {"word/vbaProject.bin", "word/extra.bin"}


def test_repack_refuses_what_is_not_a_word_package(tmp_path):
    (tmp_path / "a.docm").write_bytes(b"PK\x03\x04 broken")
    with pytest.raises(OfficeportError):
        repack.to_docx(tmp_path / "a.docm", tmp_path / "out.docx")


# --- layout: text columns and the document grid -------------------------------------------------------------------------

def test_layout_runs_on_odt_and_rtf_alike(tmp_path):
    need("Arial")
    a = officeport.convert(write_odt(tmp_path / "a.odt", "<text:p>Hello</text:p>"), tmp_path / "a.pdf")
    b = officeport.convert(write_rtf(tmp_path / "b.rtf", r"\pard Hello\par"), tmp_path / "b.pdf")
    assert a["pages"] == b["pages"] == 1
    pages, _engine = layout.layout(odt.read(tmp_path / "a.odt"))
    assert any(op[0] == "T" for op in pages[0]["ops"])


# --- layout: text columns, column breaks and East Asian spacing (added) ---

def text_ops(pages: list, page: int = 0) -> list:
    """(x, y, text) of the text operations of a page."""
    return [(op[1], op[2], "".join(op[6])) for op in pages[page]["ops"] if op[0] == "T"]


def columns_section(cols: str, kind: str = "") -> str:
    return SECTION.replace("</w:sectPr>", (f'<w:type w:val="{kind}"/>' if kind else "") + cols + "</w:sectPr>")


EXACT = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>'  # every line 20 pt


def test_text_columns_fill_one_column_then_the_next_on_the_same_page(tmp_path):
    need("Arial")
    body = "".join(para(f"Line {k}", EXACT) for k in range(50))  # 50 lines of 20 pt: two columns of 34 lines
    pages, _engine = layout.layout(officeport.docx.read(write_docx(tmp_path / "a.docx", body,
                                                                      columns_section('<w:cols w:num="2" w:space="720"/>'))))
    assert len(pages) == 1
    xs = sorted({round(x) for x, _y, t in text_ops(pages) if t.startswith("Line")})
    assert xs == [72, 72 + round((451.3 - 36) / 2 + 36)]  # A4 text width 451.3 pt, 36 pt between the columns


def test_columns_of_their_own_widths_take_those_widths_and_spaces(tmp_path):
    cols = '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="2000" w:space="1000"/><w:col w:w="4000"/></w:cols>'
    doc = officeport.docx.read(write_docx(tmp_path / "a.docx", para("x"), columns_section(cols)))
    assert doc.final_section.column_widths == ((100.0, 50.0), (200.0, 0.0))
    assert layout.Layout.columns_of(doc.final_section) == [(0.0, 100.0), (150.0, 200.0)]


def test_a_column_break_goes_on_in_the_next_column_and_is_a_page_break_without_columns(tmp_path):
    need("Arial")
    body = para("First") + '<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>After</w:t></w:r></w:p>'
    two = layout.layout(officeport.docx.read(write_docx(tmp_path / "a.docx", body, columns_section('<w:cols w:num="2"/>'))))[0]
    one = layout.layout(officeport.docx.read(write_docx(tmp_path / "b.docx", body)))[0]
    assert len(two) == 1 and len(one) == 2
    where = {t: (x, y) for x, y, t in text_ops(two)}
    assert where["After"][0] > where["Before"][0] + 100 and where["After"][1] == where["First"][1]


def test_columns_before_a_continuous_break_are_made_even_and_the_text_goes_on_below_them(tmp_path):
    need("Arial")
    # Intro ends the first section; the columned section starts continuous and ends at Item 5; the last section
    # (Below) starts continuous too. A section's own type says how it starts.
    columned = SECTION.replace("<w:sectPr>", '<w:sectPr><w:type w:val="continuous"/><w:cols w:num="2"/>')
    body = (para("Intro", EXACT + SECTION)
            + "".join(para(f"Item {k}", EXACT) for k in range(5))
            + para("Item 5", EXACT + columned)
            + para("Below", EXACT))
    final = SECTION.replace("<w:sectPr>", '<w:sectPr><w:type w:val="continuous"/>')
    pages = layout.layout(officeport.docx.read(write_docx(tmp_path / "a.docx", body, final)))[0]
    assert len(pages) == 1
    where = {t: (round(x), round(y)) for x, y, t in text_ops(pages)}
    left = [where[f"Item {k}"] for k in range(6) if where[f"Item {k}"][0] == 72]
    right = [where[f"Item {k}"] for k in range(6) if where[f"Item {k}"][0] > 72]
    assert len(left) == len(right) == 3  # 3 and 3, not 6 and 0
    assert where["Below"][1] == max(y for _x, y in left) + 20 and where["Below"][0] == 72


def test_an_empty_line_that_ends_in_a_page_break_stays_at_the_foot_of_the_full_page(tmp_path):
    need("Arial")
    body = "".join(para(f"Line {k}", EXACT) for k in range(34))  # 34 x 20 pt of the 697.9 pt page body
    body += f'<w:p><w:pPr>{EXACT}</w:pPr><w:r><w:br w:type="page"/></w:r><w:r><w:t>Next</w:t></w:r></w:p>'
    pages = layout.layout(officeport.docx.read(write_docx(tmp_path / "a.docx", body)))[0]
    assert len(pages) == 2 and [t for _x, _y, t in text_ops(pages, 1)] == ["Next"]


def test_odt_a_section_with_columns_is_a_section_of_its_own_between_continuous_breaks(tmp_path):
    auto = ('<style:style style:name="Sect1" style:family="section"><style:section-properties '
            'text:dont-balance-text-columns="true"><style:columns fo:column-count="2">'
            '<style:column style:rel-width="1*" fo:start-indent="0in" fo:end-indent="0.25in"/>'
            '<style:column style:rel-width="1*" fo:start-indent="0.25in" fo:end-indent="0in"/>'
            '</style:columns></style:section-properties></style:style>')
    body = ('<text:p>Before</text:p><text:section text:style-name="Sect1" text:name="S"><text:p>One</text:p>'
            '<text:p>Two</text:p></text:section><text:p>After</text:p>')
    doc = odt.read(write_odt(tmp_path / "a.odt", body, auto))
    ends = [(text(p), p.section) for p in doc.blocks if isinstance(p, Paragraph) and p.section is not None]
    assert [t for t, _s in ends] == ["Before", "Two"]
    columned = ends[1][1]
    assert columned.columns == 2 and columned.kind == "continuous" and not columned.balance
    assert columned.column_widths == ((216.0, 36.0), (216.0, 0.0))  # 6.5 in of text in two halves less 0.25 in each
    assert doc.final_section.kind == "continuous" and doc.final_section.columns == 1


def test_rtf_columns_of_their_own_widths(tmp_path):
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", r"\sectd\cols2\colno1\colw2000\colsr1000\colno2\colw4000 \pard x\par"))
    s = doc.final_section
    assert s.columns == 2 and s.column_widths == ((100.0, 50.0), (200.0, 0.0))


def cjk_gap(tmp_path, name: str, doc) -> float:
    pages = layout.layout(doc)[0]
    ops = [(x, t) for x, _y, t in text_ops(pages)]
    han = next(x for x, t in ops if t.startswith("中文"))
    latin = next(x for x, t in ops if t.startswith("abc"))
    return latin - han


def test_east_asian_text_and_latin_letters_get_a_quarter_of_the_size_between_them(tmp_path):
    need("SimSun")
    rpr = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="SimSun"/><w:sz w:val="24"/>'
    on = officeport.docx.read(write_docx(tmp_path / "a.docx", para("中文abc", "", rpr)))
    off = officeport.docx.read(write_docx(tmp_path / "b.docx", para("中文abc", '<w:autoSpaceDE w:val="0"/>', rpr)))
    assert off.blocks[0].pp["autoSpaceDE"] is False
    assert cjk_gap(tmp_path, "a", on) - cjk_gap(tmp_path, "b", off) == pytest.approx(3.0, abs=0.01)


def test_odt_and_rtf_space_east_asian_text_only_where_asked(tmp_path):
    styles = ('<style:style style:name="Wide" style:family="paragraph"><style:paragraph-properties '
              'style:text-autospace="ideograph-alpha"/></style:style>')
    doc = odt.read(write_odt(tmp_path / "a.odt", '<text:p text:style-name="Wide">x</text:p><text:p>y</text:p>', styles=styles))
    assert [p.pp["autoSpaceDE"] for p in doc.blocks] == [True, False]
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", r"\pard\aspalpha\aspnum x\par\pard y\par"))
    assert [(p.pp["autoSpaceDE"], p.pp["autoSpaceDN"]) for p in doc.blocks] == [(True, True), (False, False)]


@pytest.mark.parametrize("inside, cells", [("<text:p/>", 2), ("<text:p>kept</text:p>", 3)], ids=["empty", "with text"])
def test_an_empty_cell_past_the_last_column_is_none(tmp_path, inside, cells):
    """LibreOffice writes one where a Word table had a last column too narrow to see."""
    cell = "<table:table-cell><text:p>x</text:p></table:table-cell>"
    path = write_odt(tmp_path / "t.odt", '<table:table table:style-name="Tb"><table:table-column table:style-name="Tb.A" '
                     f'table:number-columns-repeated="2"/><table:table-row>{cell}{cell}<table:table-cell>{inside}</table:table-cell>'
                     f'</table:table-row><table:table-row><table:table-cell/>{cell}</table:table-row></table:table>',
                     auto='<style:style style:name="Tb.A" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>')
    rows = odt.read(path or tmp_path / "t.odt").blocks[0].rows
    assert [len(row.cells) for row in rows] == [cells, 2]
