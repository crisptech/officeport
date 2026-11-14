"""Layout rules found by measuring Microsoft Word's own PDFs, each on a small document built in code.
The numbers in the comments are what Word's PDFs of the test corpus show."""

from __future__ import annotations

import pytest
import typeport
from fixtures import NS, SECTION, para, write_docx

from deskport import docx, layout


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


def test_a_section_starts_with_the_space_before_less_the_space_after_before_it(tmp_path, arial):
    # 24 points before, after a section that ends with 4 points after: 20 points (Word: 115.46 - 95.42).
    end = f'<w:p><w:pPr><w:spacing w:after="80"/>{SECTION}</w:pPr><w:r><w:t>one</w:t></w:r></w:p>'
    pages = pages_of(tmp_path, end + para("two", '<w:spacing w:before="480"/>'))
    assert len(pages) == 2
    assert texts(pages[1])[0][1] == pytest.approx(72 + 20 + first_baseline(arial), abs=0.001)


def test_a_tab_does_not_make_a_line_taller(tmp_path, arial):
    # Tables of contents: the tab between number and title is in another, larger font, and Word's
    # lines stay 14.52 points apart all the same.
    tabbed = '<w:p><w:r><w:t>B</w:t></w:r><w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:tab/></w:r><w:r><w:t>b</w:t></w:r></w:p>'
    a, b, _b2, c = texts(pages_of(tmp_path, para("A") + tabbed + para("C"))[0])
    line = line_height(arial)
    assert b[1] - a[1] == pytest.approx(line, abs=0.001)
    assert c[1] - b[1] == pytest.approx(line, abs=0.001)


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
