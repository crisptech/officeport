"""Layout rules found by measuring Microsoft Word's own PDFs, each on a small document built in code.
The numbers in the comments are what Word's PDFs of the test corpus show."""

from __future__ import annotations

import pytest
import typeport
from fixtures import NS, SECTION, para, write_docx

from officeport import docx, layout
from officeport.fonts import FontBook


def texts(page: dict) -> list[tuple[float, float, str]]:
    """(x, baseline, text) of each text operation on a page."""
    return [(op[1], op[2], "".join(op[6])) for op in page["ops"] if op[0] == "T"]


@pytest.fixture
def arial():
    found = typeport.find_font("Arial")
    if found is None:
        pytest.skip("Arial is not installed")
    return typeport.Font(found.path, found.index)


def line_height(font, size: float = 12.0) -> float:
    m = font.metrics
    return (m.ascender - m.descender + m.line_gap) * size / m.units_per_em


def first_baseline(font, size: float = 12.0) -> float:
    m = font.metrics
    return (m.line_gap + m.ascender) * size / m.units_per_em


def pages_of(tmp_path, body: str, **extra) -> list:
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body, **extra)))
    return pages


BORDERS = ('<w:pBdr><w:top w:val="single" w:sz="4" w:space="3" w:color="auto"/>'
           '<w:bottom w:val="single" w:sz="4" w:space="3" w:color="auto"/></w:pBdr>')


def test_a_border_takes_its_space_and_its_width(tmp_path, arial):
    # A half-point line 3 points from the text: Word's lines sit 3.5 points lower below it,
    # and the paragraph after the frame another 3.5 points lower.
    a, b, c = texts(pages_of(tmp_path, para("A") + para("B", BORDERS) + para("C"))[0])
    line = line_height(arial)
    assert b[1] - a[1] == pytest.approx(line + 3.5, abs=0.001)
    assert c[1] - b[1] == pytest.approx(line + 3.5, abs=0.001)


def test_paragraphs_with_the_same_borders_share_one_frame(tmp_path, arial):
    page = pages_of(tmp_path, para("A", BORDERS) + para("B", BORDERS) + para("C"))[0]
    a, b, c = texts(page)
    line = line_height(arial)
    assert a[1] == pytest.approx(72 + 3.5 + first_baseline(arial), abs=0.001)
    assert b[1] - a[1] == pytest.approx(line, abs=0.001)  # no line and no room between the two
    assert c[1] - b[1] == pytest.approx(line + 3.5, abs=0.001)
    assert len([op for op in page["ops"] if op[0] == "L"]) == 2  # one line above the first, one below the second


def test_shading_is_drawn_behind_the_paragraph(tmp_path, arial):
    page = pages_of(tmp_path, para("A", '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>'))[0]
    fills = [op for op in page["ops"] if op[0] == "R"]
    assert len(fills) == 1
    _kind, x, y, width, height, colour = fills[0]
    assert (x, y, colour) == (72.0, 72.0, "D9D9D9")
    assert width == pytest.approx(595.3 - 144, abs=0.001) and height == pytest.approx(line_height(arial), abs=0.001)
    assert page["ops"].index(fills[0]) < next(k for k, op in enumerate(page["ops"]) if op[0] == "T")  # under the text


def test_page_break_before_drops_the_space_before(tmp_path, arial):
    # A heading with 24 points before and "page break before" starts at the top of the text area.
    pages = pages_of(tmp_path, para("one") + para("two", '<w:pageBreakBefore/><w:spacing w:before="480"/>'))
    assert len(pages) == 2
    assert texts(pages[1])[0][1] == pytest.approx(72 + first_baseline(arial), abs=0.001)


def test_a_manual_page_break_drops_the_space_before_of_what_follows(tmp_path, arial):
    # A heading with 12 points before, after a paragraph that holds only a page break: Word's
    # baseline is at the top of the text area (86.42 in a document with a 70.9 point top).
    body = para("one") + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + para("two", '<w:spacing w:before="240"/>')
    pages = pages_of(tmp_path, body)
    assert len(pages) == 2
    assert texts(pages[1])[0][1] == pytest.approx(72 + first_baseline(arial), abs=0.001)


FOOTNOTES = (f'<?xml version="1.0" encoding="UTF-8"?><w:footnotes {NS}>'
             '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
             '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>note</w:t></w:r></w:p></w:footnote></w:footnotes>')
FOOTNOTE_RELS = ('<?xml version="1.0" encoding="UTF-8"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                 'Target="styles.xml"/>'
                 '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" '
                 'Target="settings.xml"/>'
                 '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" '
                 'Target="footnotes.xml"/></Relationships>')


def test_above_footnotes_a_paragraph_needs_room_for_its_space_after(tmp_path, arial):
    # Without footnotes the 50th line fits and its 12 points after hang over the edge. With a
    # footnote on the page (the separator and one line of note take two lines) 48 lines fit, and
    # the paragraph that would be the 48th moves to the next page because its space after does not.
    line = line_height(arial)
    room = 841.9 - 144
    assert 50 * line < room < 50 * line + 12 and 48 * line < room - 2 * line < 48 * line + 12
    after = para("last", '<w:spacing w:after="240"/>') + para("next")
    plain = pages_of(tmp_path, "".join(para(f"line{k}") for k in range(49)) + after)
    assert [len(texts(p)) for p in plain] == [50, 1]
    noted = ('<w:p><w:r><w:t>line0</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
             '<w:footnoteReference w:id="1"/></w:r></w:p>')
    body = noted + "".join(para(f"line{k}") for k in range(1, 47)) + after
    pages = pages_of(tmp_path, body, extra={"word/footnotes.xml": FOOTNOTES, "word/_rels/document.xml.rels": FOOTNOTE_RELS})
    assert [t for _x, _y, t in texts(pages[1])] == ["last", "next"]


def test_a_section_starts_with_the_space_before_less_the_space_after_before_it(tmp_path, arial):
    # 24 points before, after a section that ends with 4 points after: 20 points (Word: 115.46 - 95.42).
    end = f'<w:p><w:pPr><w:spacing w:after="80"/>{SECTION}</w:pPr><w:r><w:t>one</w:t></w:r></w:p>'
    pages = pages_of(tmp_path, end + para("two", '<w:spacing w:before="480"/>'))
    assert len(pages) == 2
    assert texts(pages[1])[0][1] == pytest.approx(72 + 20 + first_baseline(arial), abs=0.001)


def test_an_empty_paragraph_with_a_break_does_not_take_a_page_of_its_own(tmp_path, arial):
    # 50 lines fill the page; the empty paragraph that ends the section does not fit under them.
    # Word leaves it at the foot of the page: the next section starts on page 2, not on page 3.
    assert 50 * line_height(arial) < 841.9 - 144 < 51 * line_height(arial)
    full = "".join(para(f"line{k}") for k in range(50))
    for ending in (f"<w:p><w:pPr>{SECTION}</w:pPr></w:p>", '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'):
        pages = pages_of(tmp_path, full + ending + para("after"))
        assert [len(texts(p)) for p in pages] == [50, 1]
        assert texts(pages[1])[0][2] == "after"


def test_a_justified_line_squeezes_its_spaces_to_take_one_more_word(tmp_path, arial):
    # Word 2013 and later: every space of a justified line can give up a quarter of its width (Arial 12: 0.834 points),
    # up to 0.249 in its PDFs and no more from 0.251 on.
    words = ["alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta"]
    text = " ".join(words)
    natural = arial.width(text, 12)
    give = 6 * arial.width(" ", 12) / 4  # six spaces
    column = 595.3 - 144

    def lines(alignment: str, short_by: float) -> list:
        right = round((column - natural + short_by) * 20)  # the line is `short_by` points too narrow for the text
        ppr = f'<w:ind w:right="{right}"/><w:jc w:val="{alignment}"/>'
        return texts(pages_of(tmp_path, para(text + " and more words follow here", ppr))[0]), 72 + column - right / 20

    left, _limit = lines("left", give / 2)
    assert left[0][2].split() == words[:-1]  # not justified: the last word does not fit and goes down
    squeezed, limit = lines("both", give / 2)
    first = [t for t in squeezed if t[1] == squeezed[0][1]]
    assert "".join(t[2] for t in first).split() == words  # justified: it fits with narrower spaces
    last_x, _y, last = [t for t in first if t[2].strip()][-1]
    assert last_x + arial.width(last.strip(), 12) == pytest.approx(limit, abs=0.01)  # and ends at the edge
    squeezed, _limit = lines("both", give - 0.05)
    assert "".join(t[2] for t in squeezed if t[1] == squeezed[0][1]).split() == words
    too_much, _limit = lines("both", give + 0.05)
    first = [t for t in too_much if t[1] == too_much[0][1]]
    assert "".join(t[2] for t in first).split() == words[:-1]  # more than a quarter of each space: no


def test_text_with_a_character_scale_is_measured_at_the_device_size(tmp_path, arial):
    # 10 points are 83 device units to the em, 9.96 points: Word's words of scaled or spaced text
    # are as wide as the font's advances at 9.96 points, scaled, plus the spacing after each glyph.
    rpr = '<w:sz w:val="20"/><w:w w:val="103"/><w:spacing w:val="4"/>'
    ops = texts(pages_of(tmp_path, para("have the honour", rpr=rpr))[0])
    starts = {t.strip(): x for x, _y, t in ops if t.strip()}

    def width(text: str) -> float:
        return arial.width(text, 9.96) * 1.03 + 0.2 * len(text)

    assert starts["have"] == pytest.approx(72.0)
    assert starts["the"] == pytest.approx(72 + width("have "), abs=0.001)
    assert starts["honour"] == pytest.approx(72 + width("have the "), abs=0.001)
    plain = texts(pages_of(tmp_path, para("have the honour", rpr='<w:sz w:val="20"/>'))[0])
    assert len(plain) == 1  # without scale and spacing: one run at the size asked for


def test_symbol_font_characters_say_what_they_mean_in_the_text_layer(tmp_path):
    # Documents address the Symbol font as U+F020 to U+F0FF; Word's PDFs say "−" and "•" for
    # them, so that the text can be read and found.
    if typeport.find_font("Symbol") is None or FontBook().face("Symbol", False, False).symbol is None:
        pytest.skip("the Symbol font is not installed")
    body = '<w:p><w:r><w:sym w:font="Symbol" w:char="F02D"/></w:r><w:r><w:t>one</w:t></w:r></w:p>'
    assert [t for _x, _y, t in texts(pages_of(tmp_path, body)[0])] == ["−", "one"]


def test_a_missing_east_asian_font_gets_an_east_asian_stand_in():
    # A family that is not installed, classed "modern" by the document: its Chinese text must
    # not come out in Courier New, which has no Chinese characters.
    book = FontBook({"No Such Kai 7f3a": {"alt": "", "family": "modern"}})
    if not any(typeport.find_font(name) for name in ("SimSun", "Microsoft YaHei", "MS Gothic", "Malgun Gothic")):
        pytest.skip("no East Asian font is installed")
    face = book.face("No Such Kai 7f3a", False, False, "eastAsia")
    assert face.has("中")
    assert book.missing["No Such Kai 7f3a"] != "Courier New"
    assert not book.face("No Such Kai 7f3a", False, False).has("中")  # for Latin text the document's class still decides


WPS = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
DML = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'


def anchor_xml(inner: str, width: float, height: float, h: str, v: str, wrap: str = "<wp:wrapNone/>", behind: int = 0) -> str:
    """A floating object of the given size in points; h and v are (relativeFrom, offset in points)."""
    def pos(name, spec):
        return (f'<wp:{name} relativeFrom="{spec[0]}"><wp:posOffset>{round(spec[1] * 12700)}</wp:posOffset></wp:{name}>')
    return (f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" behindDoc="{behind}">'
            f'{pos("positionH", h)}{pos("positionV", v)}<wp:extent cx="{round(width * 12700)}" cy="{round(height * 12700)}"/>'
            f'{wrap}<a:graphic {DML}><a:graphicData>{inner}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')


def text_box(text: str) -> str:
    return (f'<wps:wsp {WPS}><wps:txbx><w:txbxContent>{para(text)}</w:txbxContent></wps:txbx>'
            '<wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720"/></wps:wsp>')


def test_a_text_box_sits_where_its_anchor_says_and_leaves_the_text_alone(tmp_path, arial):
    box = anchor_xml(text_box("boxed"), 144, 36, ("page", 300), ("page", 400))
    plain = texts(pages_of(tmp_path, para("before") + para("after"))[0])
    with_box = texts(pages_of(tmp_path, para("before") + f"<w:p>{box}<w:r><w:t>after</w:t></w:r></w:p>")[0])
    assert [t for t in with_box if t[2] != "boxed"] == plain  # the text flows as if the box were not there
    x, y, _text = next(t for t in with_box if t[2] == "boxed")
    assert x == pytest.approx(300 + 7.2) and y == pytest.approx(400 + 3.6 + first_baseline(arial), abs=0.001)  # the insets


def test_a_wide_object_that_text_may_not_pass_pushes_the_lines_below_it(tmp_path, arial):
    # 300 points wide in a text area of 451, 15 points under the top of its paragraph, 100 high,
    # wrapped "top and bottom": the first line stays, the next starts under the object.
    shape = anchor_xml(text_box("boxed"), 300, 100, ("margin", 0), ("paragraph", 15), "<wp:wrapTopAndBottom/>")
    body = f'<w:p>{shape}<w:r><w:t>first</w:t></w:r></w:p>' + para("second")
    lines = {t: y for _x, y, t in texts(pages_of(tmp_path, body)[0])}
    assert lines["first"] == pytest.approx(72 + first_baseline(arial), abs=0.001)
    assert lines["second"] == pytest.approx(72 + 15 + 100 + first_baseline(arial), abs=0.001)
    assert lines["boxed"] == pytest.approx(72 + 15 + 3.6 + first_baseline(arial), abs=0.001)


def test_a_frame_at_the_bottom_stands_at_the_foot_of_the_text_area(tmp_path, arial):
    # A note in a text frame aligned to the bottom: out of the flow, its last line ends at the
    # bottom margin (Word: 732.46 on a page whose text area ends at 734.4).
    frame = '<w:framePr w:w="4000" w:hAnchor="page" w:x="2000" w:yAlign="bottom"/>'
    page = pages_of(tmp_path, para("one") + para("note", frame) + para("two"))[0]
    lines = {t: (x, y) for x, y, t in texts(page)}
    line = line_height(arial)
    assert lines["two"][1] - lines["one"][1] == pytest.approx(line, abs=0.001)  # the frame takes no line in the flow
    assert lines["note"][0] == pytest.approx(100.0)
    assert lines["note"][1] == pytest.approx(841.9 - 72 - line + first_baseline(arial), abs=0.001)


def test_a_tab_does_not_make_a_line_taller(tmp_path, arial):
    # Tables of contents: the tab between number and title is in another, larger font, and Word's
    # lines stay 14.52 points apart all the same.
    tabbed = '<w:p><w:r><w:t>B</w:t></w:r><w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:tab/></w:r><w:r><w:t>b</w:t></w:r></w:p>'
    a, b, _b2, c = texts(pages_of(tmp_path, para("A") + tabbed + para("C"))[0])
    line = line_height(arial)
    assert b[1] - a[1] == pytest.approx(line, abs=0.001)
    assert c[1] - b[1] == pytest.approx(line, abs=0.001)


def numbering_xml(levels: str, nums: str = '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>') -> str:
    return (f'<?xml version="1.0" encoding="UTF-8"?><w:numbering {NS}><w:abstractNum w:abstractNumId="0">{levels}'
            f'</w:abstractNum>{nums}</w:numbering>')


def test_a_list_label_raises_the_line_but_its_descent_is_not_counted(tmp_path, arial):
    # A dash in another font before the text: Word's line sits lower by what the dash's font
    # needs above the baseline, and the next line follows at the text's own distance.
    levels = ('<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="-"/>'
              '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:sz w:val="48"/></w:rPr></w:lvl>')
    body = para("item", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + para("next")
    lines = texts(pages_of(tmp_path, body, extra={"word/numbering.xml": numbering_xml(levels)})[0])
    item = next(t for t in lines if t[2] == "item")
    after = next(t for t in lines if t[2] == "next")
    assert item[1] == pytest.approx(72 + first_baseline(arial, 24), abs=0.001)  # the 24 point dash sets the baseline
    m = arial.metrics
    assert after[1] - item[1] == pytest.approx(-m.descender * 12 / m.units_per_em + first_baseline(arial), abs=0.001)


def test_fonts_in_one_line_each_bring_leading_and_ascent_together(tmp_path):
    book = FontBook()
    arial, times = book.face("Arial", False, False), book.face("Times New Roman", False, False)
    if book.missing:
        pytest.skip("Arial and Times New Roman are not both installed")
    mixed = ('<w:p><w:r><w:t>A</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/></w:rPr>'
             '<w:t>B</w:t></w:r></w:p>')
    a, _b, c = texts(pages_of(tmp_path, mixed + para("C"))[0])
    above = max(arial.ascent + arial.gap, times.ascent + times.gap) * 12
    assert a[1] == pytest.approx(72 + above, abs=0.001)  # not the larger leading over the larger ascent
    below = max(arial.descent, times.descent) * 12
    assert c[1] - a[1] == pytest.approx(below + (arial.ascent + arial.gap) * 12, abs=0.001)


def table_xml(rows: list[str], borders: bool = True, extra: str = "") -> str:
    edges = "".join(f'<w:{e} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                    for e in ("top", "left", "bottom", "right", "insideH", "insideV")) if borders else ""
    cells = "".join(f'<w:tr>{extra}<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{row}</w:tc></w:tr>' for row in rows)
    return (f'<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblBorders>{edges}</w:tblBorders></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>{cells}</w:tbl>')


def test_the_line_above_a_table_row_takes_its_width(tmp_path, arial):
    # A glossary table with half-point lines: each of Word's rows is half a point taller.
    a, b, c = texts(pages_of(tmp_path, table_xml([para("a"), para("b"), para("c")]) + para(""))[0])
    line = line_height(arial)
    assert a[1] == pytest.approx(72 + 0.5 + first_baseline(arial), abs=0.001)
    assert b[1] - a[1] == pytest.approx(line + 0.5, abs=0.001)
    assert c[1] - b[1] == pytest.approx(line + 0.5, abs=0.001)
    plain = texts(pages_of(tmp_path, table_xml([para("a"), para("b")], borders=False) + para(""))[0])
    assert plain[1][1] - plain[0][1] == pytest.approx(line, abs=0.001)


def test_header_rows_come_again_on_every_page_of_the_table(tmp_path, arial):
    rows = [para("Term")] + [para(f"row{k}") for k in range(70)]
    table = table_xml(rows).replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>", 1)
    pages = pages_of(tmp_path, table + para(""))
    assert len(pages) == 2
    first, second = ([t for _x, _y, t in texts(p)] for p in pages)
    assert first[0] == "Term" and second[0] == "Term"  # the header row again, then the table goes on
    assert second[1] == f"row{len(first) - 1}"
    assert len(first) + len(second) == 72
    plain = pages_of(tmp_path, table_xml(rows) + para(""))  # not marked as a header: it comes once
    assert [t for p in plain for _x, _y, t in texts(p)].count("Term") == 1


def test_a_numbered_style_takes_the_indents_of_its_level(tmp_path):
    # Heading 3 is based on Heading 2, which sets a left indent; Heading 3 brings its own list
    # level, and that level's indents replace the inherited one (Word: the number at the margin).
    styles = (f'<?xml version="1.0" encoding="UTF-8"?><w:styles {NS}>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
              '<w:style w:type="paragraph" w:styleId="H2"><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="1"/>'
              '<w:numId w:val="1"/></w:numPr><w:ind w:left="576"/></w:pPr></w:style>'
              '<w:style w:type="paragraph" w:styleId="H3"><w:basedOn w:val="H2"/><w:pPr><w:numPr><w:ilvl w:val="2"/></w:numPr>'
              '</w:pPr></w:style></w:styles>')
    levels = "".join(f'<w:lvl w:ilvl="{k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%{k + 1}"/>'
                     f'<w:pPr><w:ind w:left="{left}" w:hanging="{left}"/></w:pPr></w:lvl>'
                     for k, left in enumerate((432, 576, 720)))
    body = para("two", '<w:pStyle w:val="H2"/>') + para("three", '<w:pStyle w:val="H3"/>')
    doc = docx.read(write_docx(tmp_path / "a.docx", body, extra={"word/styles.xml": styles,
                                                                 "word/numbering.xml": numbering_xml(levels)}))
    two, three = doc.blocks
    assert (two.pp["ind_left"], two.pp["ind_first"]) == (28.8, -28.8)  # the style's own indent stays
    assert (three.pp["ind_left"], three.pp["ind_first"]) == (36.0, -36.0)  # the level's, not Heading 2's 28.8


def test_a_level_override_that_says_nothing_starts_at_zero(tmp_path):
    numbering = (f'<?xml version="1.0" encoding="UTF-8"?><w:numbering {NS}><w:abstractNum w:abstractNumId="0">'
                 '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>'
                 '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>'
                 '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
                 '<w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="1"/></w:num></w:numbering>')

    def item(text, level, num):
        return para(text, f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr>')

    body = item("Introduction", 0, 1) + item("Policy", 1, 2) + item("Terminology", 1, 1)
    doc = docx.read(write_docx(tmp_path / "a.docx", body, extra={"word/numbering.xml": numbering}))
    assert [p.label.text for p in doc.blocks] == ["1", "1.0", "1.1"]  # Word shows "1.0 IPR Policy", then 1.1


@pytest.mark.parametrize(("rpr", "share"), [("", 0.51), ('<w:w w:val="103"/><w:spacing w:val="4"/>', 0.4)], ids=["plain", "spaced"])
def test_a_line_that_is_better_filled_than_squeezed_is_filled(tmp_path, arial, rpr, share):
    """A short last word is left to the next line when squeezing it in would take more than half (0.4 in spaced text) of
    what the line lacks without it: of 264 lines in Word's PDFs none went the other way."""
    text = " ".join(["mmmmmm"] * 5 + ["ii"])

    def first(right: float) -> list:
        ppr = f'<w:ind w:right="{round(right * 20)}"/><w:jc w:val="both"/>'
        shown = texts(pages_of(tmp_path, para(text + " and more words follow here", ppr, rpr))[0])
        return "".join(t[2] for t in shown if t[1] == shown[0][1]).split()

    def ends(words: str) -> float:
        more = f'<w:r><w:rPr>{rpr}<w:color w:val="FF0000"/></w:rPr><w:t>x</w:t></w:r></w:p>'
        return texts(pages_of(tmp_path, para(words, "", rpr).removesuffix("</w:p>") + more)[0])[-1][0] - 72

    whole, without = ends(text), ends(" ".join(["mmmmmm"] * 5))
    column = 595.3 - 144
    turning = (whole + share * without) / (1 + share)  # where the excess is `share` of the lack
    assert first(column - turning - 0.35)[-1] == "ii"
    assert first(column - turning + 0.35)[-1] == "mmmmmm"


def test_leader_dots_stand_above_each_other(tmp_path, arial):
    """The dots stand on a grid from the page's left edge, whole units of 1/600 inch apart, wherever the text before ends."""
    stop = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8000"/></w:tabs>'
    body = "".join(f"<w:p><w:pPr>{stop}</w:pPr><w:r><w:t>{t}</w:t><w:tab/><w:t>7</w:t></w:r></w:p>" for t in ("One", "Another one", "I"))
    dots = [op for op in pages_of(tmp_path, body)[0]["ops"] if op[0] == "T" and set(op[6]) == {"."}]
    step = round(arial.width(".", 100) / 100 * 100) * 72 / 600  # 12 pt are 100 units
    assert len(dots) == 3
    assert len({round(op[1], 2) for op in dots}) == 3
    for op in dots:
        assert (op[1] / step) % 1 == pytest.approx(0, abs=1e-6) or (op[1] / step) % 1 == pytest.approx(1, abs=1e-6)
        assert arial.width(".", 12) + op[8] == pytest.approx(step, abs=1e-6)
    texts_ = {t: x for x, _y, t in texts(pages_of(tmp_path, body)[0])}
    assert texts_["Another one"] + arial.width("Another one", 12) <= dots[1][1] < texts_["Another one"] + arial.width("Another one", 12) + step
    end = dots[0][1] + step * len(dots[0][6])
    assert texts_["7"] - step < end <= texts_["7"] + 1e-6


@pytest.mark.parametrize("numbered", [False, True])
def test_numbered_lines_keep_the_space_above_a_pages_first(tmp_path, arial, numbered):
    """A heading that starts its page loses the space above it (Word 2013 on), but not where the lines are numbered."""
    section = SECTION.replace("</w:sectPr>", '<w:lnNumType w:countBy="1"/></w:sectPr>') if numbered else SECTION
    body = para("a") + para("heading", '<w:pageBreakBefore/><w:spacing w:before="480"/>')
    y = next(t[1] for t in texts(pages_of(tmp_path, body, section=section)[1]) if t[2] == "heading")
    assert y == pytest.approx(72 + first_baseline(arial) + (24 if numbered else 0), abs=0.001)


HEADED = {"word/header1.xml": f'<w:hdr {NS}>{para("H", "", "<w:sz w:val=" + chr(34) + "72" + chr(34) + "/>")}{para()}</w:hdr>',
          "word/_rels/document.xml.rels": '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
          'relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
          'Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
          'settings" Target="settings.xml"/><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
          'relationships/header" Target="header1.xml"/></Relationships>'}


def test_a_headers_last_line_can_count_by_its_letters_alone(tmp_path, arial):
    """suppressTopSpacing: a header taller than its margin pushes the text down by its last line's ascent only."""
    section = SECTION.replace("<w:pgSz", '<w:headerReference w:type="default" r:id="rId7"/><w:pgSz')
    settings = (f'<w:settings {NS}><w:compat>{{}}<w:compatSetting w:name="compatibilityMode" '
                'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>')

    def top(option: str) -> float:
        page = pages_of(tmp_path, para("text"), section=section, extra={**HEADED, "word/settings.xml": settings.format(option)})[0]
        return next(t[1] for t in texts(page) if t[2] == "text")

    m = arial.metrics
    below = (m.line_gap - m.descender) * 12 / m.units_per_em
    assert top("") > 72 + first_baseline(arial) + 5
    assert top("") - top("<w:suppressTopSpacing/>") == pytest.approx(below, abs=0.001)


NOTES_RELS = ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
              '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" '
              'Target="footnotes.xml"/></Relationships>')


def noted(tmp_path, separator: str, body: str) -> dict:
    notes = (f'<?xml version="1.0"?><w:footnotes {NS}>{separator}<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r>'
             f'<w:t xml:space="preserve"> first note</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r>'
             f'<w:r><w:t xml:space="preserve"> second note</w:t></w:r></w:p></w:footnote></w:footnotes>')
    return pages_of(tmp_path, body, extra={"word/footnotes.xml": notes, "word/_rels/document.xml.rels": NOTES_RELS})[0]


CITED = '<w:p><w:r><w:t>text</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>'


def test_the_documents_own_separator_stands_above_the_footnotes(tmp_path):
    """Its text, or its plain line, which is two inches long and stands at the right in a right-to-left paragraph."""
    def between(content: str) -> tuple:
        page = noted(tmp_path, f'<w:footnote w:type="separator" w:id="-1">{content}</w:footnote>' if content else "", CITED)
        foot = next(op[2] for op in page["ops"] if op[0] == "T" and "note" in "".join(op[6]))
        return ([(round(op[1], 1), round(op[3], 1)) for op in page["ops"] if op[0] == "L" and 300 < op[2] < foot],
                [t for _x, y, t in texts(page) if 300 < y < foot - 1])

    line = "<w:r><w:separator/></w:r>"
    assert between(f"<w:p>{line}</w:p>") == between("") == ([(72.0, 216.0)], [])
    assert between(f'<w:p><w:pPr><w:bidi/></w:pPr>{line}</w:p>') == ([(379.3, 523.3)], [])
    assert between(para("_________")) == ([], ["_________"])


def test_a_note_with_a_mark_of_its_own_is_not_counted(tmp_path):
    body = ('<w:p><w:r><w:t>one</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows="1" w:id="2"/><w:t>†</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>two</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p>')
    rows: dict = {}
    for x, y, t in texts(noted(tmp_path, "", body)):
        rows.setdefault(round(y), []).append((x, t))
    assert ["".join(t for _x, t in sorted(r)) for _y, r in sorted(rows.items())] == ["one†", "two1", "† first note", "1 second note"]
