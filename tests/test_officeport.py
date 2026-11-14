"""The reader, the layout and the PDF, on small documents built in code, against values worked
from ECMA-376 and from the font's own numbers. Tests that need Arial report themselves as
skipped on a computer without it."""

from __future__ import annotations

import itertools
import zipfile

import pytest
import typeport
from fixtures import SECTION, para, write_docx

import officeport
from officeport import docx, layout
from officeport.docx import format_number
from officeport.errors import OfficeportError
from officeport.model import Paragraph, Table


def texts(page: dict) -> list[tuple[float, float, str]]:
    """(x, baseline, text) of each text operation on a page."""
    return [(op[1], op[2], "".join(op[6])) for op in page["ops"] if op[0] == "T"]


@pytest.fixture
def arial():
    found = typeport.find_font("Arial")
    if found is None:
        pytest.skip("Arial is not installed")
    return typeport.Font(found.path, found.index)


def test_styles_inherit_and_direct_formatting_wins(tmp_path):
    body = para("Styled", '<w:pStyle w:val="Child"/><w:jc w:val="right"/>', '<w:rStyle w:val="Strong"/>') + para("Plain")
    doc = docx.read(write_docx(tmp_path / "a.docx", body))
    styled, plain = doc.blocks
    # Child is based on Base: spacing after 200 twips and the tab from Base (cleared by Child, which adds its own),
    # the indent from Child, the alignment from the paragraph itself.
    assert styled.pp["sp_after"] == 10.0
    assert styled.pp["jc"] == "right"
    assert (styled.pp["ind_left"], styled.pp["ind_first"]) == (36.0, -18.0)
    assert layout.Layout(doc).tab_stops(styled.pp) == [(144.0, "right", "none")]
    rp = styled.items[0].rp
    # 14 points and bold from Base, italic from Child, red from the character style, Arial from the defaults.
    assert (rp["sz"], rp["b"], rp["i"], rp["color"], rp["font_ascii"]) == (14.0, True, True, "FF0000", "Arial")
    assert plain.items[0].rp["sz"] == 12.0 and "jc" not in plain.pp


def test_number_formats():
    assert format_number(4, "lowerRoman") == "iv"
    assert format_number(1994, "upperRoman") == "MCMXCIV"
    assert format_number(1, "lowerLetter") == "a"
    assert format_number(27, "lowerLetter") == "aa"
    assert format_number(3, "upperLetter") == "C"
    assert format_number(7, "decimalZero") == "07"
    assert format_number(12, "decimal") == "12"


def test_lists_count(tmp_path):
    def item(text, level, num="1"):
        return para(text, f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr>')

    body = item("one", 0) + item("sub", 1) + item("sub", 1) + item("two", 0) + item("sub", 1) + item("restart", 0, "2")
    doc = docx.read(write_docx(tmp_path / "a.docx", body))
    assert [p.label.text for p in doc.blocks] == ["1.", "(a)", "(b)", "2.", "(a)", "5."]
    # The level's indent (720 twips, hanging 360) reaches the paragraph.
    assert (doc.blocks[0].pp["ind_left"], doc.blocks[0].pp["ind_first"]) == (36.0, -18.0)


def test_first_line_sits_where_the_font_says(tmp_path, arial):
    doc = docx.read(write_docx(tmp_path / "a.docx", para("First") + para("Second")))
    pages, _engine = layout.layout(doc)
    assert len(pages) == 1 and (pages[0]["width"], pages[0]["height"]) == (595.3, 841.9)
    m = arial.metrics
    first, second = texts(pages[0])
    # Top margin 72; the line is the line gap, the ascent and the descent from the top.
    assert first[0] == 72.0
    assert first[1] == pytest.approx(72 + (m.line_gap + m.ascender) * 12 / m.units_per_em, abs=0.001)
    assert second[1] - first[1] == pytest.approx((m.ascender - m.descender + m.line_gap) * 12 / m.units_per_em, abs=0.001)
    assert first[2] == "First" and second[2] == "Second"


def test_lines_break_at_spaces_and_fit(tmp_path, arial):
    words = [f"word{k}" for k in range(120)]
    doc = docx.read(write_docx(tmp_path / "a.docx", para(" ".join(words), '<w:ind w:left="1440" w:right="1440"/>')))
    pages, _engine = layout.layout(doc)
    lines = texts(pages[0])
    assert len(lines) > 5
    assert " ".join(t.strip() for _x, _y, t in lines).split() == words  # nothing lost, nothing doubled, in order
    limit = 595.3 - 72 - 72  # the right margin and the right indent of 72 points each
    for x, _y, text in lines:
        assert x == pytest.approx(144.0)
        assert x + arial.width(text.rstrip(), 12) <= limit + 0.01
    # Greedy: the first word of each next line would not have fitted on the line before it.
    for (x, _y, text), (_x2, _y2, following) in itertools.pairwise(lines):
        assert x + arial.width(text + following.split()[0], 12) > limit


def test_space_between_paragraphs_is_the_larger_one(tmp_path, arial):
    body = para("A", '<w:spacing w:after="240"/>') + para("B", '<w:spacing w:before="240"/>') + para("C", '<w:spacing w:before="480"/>')
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body)))
    a, b, c = texts(pages[0])
    line = (arial.metrics.ascender - arial.metrics.descender + arial.metrics.line_gap) * 12 / arial.metrics.units_per_em
    assert b[1] - a[1] == pytest.approx(line + 12, abs=0.001)  # 12 after and 12 before: 12, not 24
    assert c[1] - b[1] == pytest.approx(line + 24, abs=0.001)


def test_page_breaks(tmp_path):
    body = para("one") + para("two", "<w:pageBreakBefore/>") + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + para("three")
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body)))
    assert [[t for _x, _y, t in texts(p)] for p in pages] == [["one"], ["two"], ["three"]]


def test_no_widows_or_orphans(tmp_path, arial):
    filler = "".join(para("x") for _ in range(49))  # 49 lines of 13.8 points leave room for one more line
    long = para(" ".join(["word"] * 60))  # four lines
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", filler + long)))
    assert len(pages) == 2
    assert len(texts(pages[0])) == 49  # not one line of the paragraph alone at the foot of the page
    assert len(texts(pages[1])) >= 4
    off = para(" ".join(["word"] * 60), '<w:widowControl w:val="0"/>')
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "b.docx", filler + off)))
    assert len(texts(pages[0])) == 50  # with the control off, the line that fits stays


def test_keep_with_next(tmp_path, arial):
    filler = "".join(para("x") for _ in range(49))
    body = filler + para("Heading", "<w:keepNext/>") + para(" ".join(["word"] * 60))
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body)))
    assert texts(pages[1])[0][2] == "Heading"


def test_tables(tmp_path):
    cell = '<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>{}</w:tc>'
    table = ('<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders>'
             '</w:tblPr><w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid>'
             f'<w:tr>{cell.format(para("left"))}{cell.format(para("right"))}</w:tr></w:tbl>')
    doc = docx.read(write_docx(tmp_path / "a.docx", table + para("after")))
    assert isinstance(doc.blocks[0], Table) and isinstance(doc.blocks[1], Paragraph)
    assert doc.blocks[0].grid == [144.0, 144.0]
    pages, _engine = layout.layout(doc)
    left, right, after = texts(pages[0])
    # Cells are 144 points wide with 5.4 points of padding at the left.
    assert (left[0], right[0]) == (pytest.approx(72 + 5.4), pytest.approx(72 + 144 + 5.4))
    assert left[1] == right[1] < after[1]
    assert sum(op[0] == "L" for op in pages[0]["ops"]) >= 3  # the top border of both cells and the line between them


def test_what_is_not_done_is_counted(tmp_path):
    body = (para("text") + '<w:p><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>'
            + '<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="1" cy="1"/></wp:anchor></w:drawing></w:r></w:p>')
    section = SECTION.replace("</w:sectPr>", '<w:cols w:num="2"/></w:sectPr>')
    report = officeport.convert(write_docx(tmp_path / "a.docx", body, section))
    assert report["unsupported"] == {"floating shape or chart (not drawn)": 1, "mathematics": 1, "text columns": 1}
    assert report["pages"] == 1


def test_missing_fonts_are_named(tmp_path):
    report = officeport.convert(write_docx(tmp_path / "a.docx", para("x", rpr='<w:rFonts w:ascii="No Such Font 7f3a"/>')))
    assert "No Such Font 7f3a" in report["fonts_missing"]
    assert "No Such Font 7f3a" in report["fonts_asked"]


def test_pdf_has_the_text(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    target = tmp_path / "out.pdf"
    body = para("Hello page one") + para("Second page", "<w:pageBreakBefore/>")
    report = officeport.convert(write_docx(tmp_path / "a.docx", body), target)
    assert target.read_bytes().startswith(b"%PDF-")
    pdf = pdfium.PdfDocument(str(target))
    assert len(pdf) == report["pages"] == 2
    assert pdf[0].get_textpage().get_text_range().strip() == "Hello page one"
    assert pdf[1].get_textpage().get_text_range().strip() == "Second page"
    pdf.close()


def test_command_line(tmp_path):
    from officeport.__main__ import main
    source = write_docx(tmp_path / "a.docx", para("x"))
    assert main([str(source), str(tmp_path / "a.pdf")]) == 0
    assert (tmp_path / "a.pdf").stat().st_size > 500
    assert main([str(tmp_path / "missing.docx"), str(tmp_path / "b.pdf")]) == 1
    assert main([]) == 2


def test_files_that_are_not_documents(tmp_path):
    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"this is not a zip file")
    with pytest.raises(OfficeportError):
        officeport.convert(bad)
    empty = tmp_path / "empty.docx"
    with zipfile.ZipFile(empty, "w") as z:
        z.writestr("hello.txt", "hi")
    with pytest.raises(OfficeportError):
        officeport.convert(empty)
    doctype = write_docx(tmp_path / "doctype.docx", para("x"), extra={
        "word/styles.xml": '<?xml version="1.0"?><!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>'})
    with pytest.raises(OfficeportError, match="document type"):
        officeport.convert(doctype)
