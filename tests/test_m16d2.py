"""M16 16d-2: sheets printed as pages (officeport.sheet.pages, shown.py, drawing.py), one test per rule."""

from __future__ import annotations

import datetime as dt
import zipfile

import pytest

from officeport.sheet import pages as P
from officeport.sheet.model import (
    Align,
    Border,
    Cell,
    Drawing,
    Fill,
    Font,
    Name,
    Sheet,
    Side,
    Style,
    Workbook,
)
from officeport.sheet.shown import general, shown


def book(*sheets: Sheet, styles=None, names=()) -> Workbook:
    wb = Workbook(sheets=list(sheets))
    if styles:
        wb.styles = [Style(), *styles]
    wb.names = list(names)
    return wb


def fill(sheet: Sheet, rows: int, cols: int, text: str = "c", style: int = 0) -> Sheet:
    for r in range(rows):
        for c in range(cols):
            sheet.set(r, c, Cell(f"{text}{r}_{c}", "s", style=style))
    return sheet


def texts(page: dict) -> list[tuple[str, float, float]]:
    out = []
    for op in page["ops"]:
        if op[0] == "T":
            out.append(("".join(op[6]), op[1], op[2]))
    return out


def joined(page: dict) -> str:
    return " ".join(t for t, _x, _y in texts(page))


def lay(wb: Workbook, kind: str = "xlsx"):
    pages, notes = P.layout(wb, kind=kind, name="book.xlsx")
    return pages, notes


# ---- geometry

COL, ROW = 430 * 0.12, 126 * 0.12  # a column of 64 pixels and a row of 20 on paper: 429.7 and 125 dots of a 600th of an inch, and more


def test_column_widths_are_whole_pixels_of_the_default_fonts_digit():
    s = Sheet("S")
    s.col_widths[0] = 10 * P.CHAR_PT  # 10 digit widths in the file
    s.default_width = None
    engine = P.Pages(book(s), P_fonts())
    geo = engine.geometry(s, 1, 2)
    assert engine.mdw == 7
    paper = 47 * 0.12 / (7 * 0.75)  # the digit of the printer's Calibri 11, 92 dots high, is 47 wide; the screen's 7 pixels
    assert geo.col_w(0) == pytest.approx(70 * 0.75 * paper)  # trunc((2560 + 18) / 256 * 7) = 70 px
    assert geo.col_w(1) == pytest.approx(64 * 0.75 * paper)  # 8 digits and 5 px, up to a multiple of 8 px
    s.default_width = 8.7109375 * P.CHAR_PT  # a file's baseColWidth 8: 61 px, up to 64
    assert engine.geometry(s, 1, 2).col_w(1) == pytest.approx(64 * 0.75 * paper)
    plain = P.Pages(book(s), P_fonts(), "ods").geometry(s, 1, 2)
    assert plain.col_w(0) == pytest.approx(10 * P.CHAR_PT, abs=0.4)  # an OpenDocument file states lengths, not digits


@pytest.mark.parametrize(("size", "scale", "dots"), [(17, 32, 35), (17, 39, 42), (14, 57, 51), (14, 60, 53), (14, 69, 61), (15.95 / 0.75, 39, 53), (15.95 / 0.75, 32, 43)])
def test_rows_on_paper_take_the_dots_excel_gives_them(size, scale, dots):
    """Read off the PDFs Excel made of four workbooks: pixels of a row, the print scale, 600ths of an inch."""
    geo = P._Geo({}, {0: size * 0.75, 1: 0.0}, 48.0, 15.0, 1, 2).printed(scale / 100)
    assert geo.row_h(0) * scale / 100 / 0.12 == pytest.approx(dots)
    assert geo.row_h(1) == 0.0  # a hidden row stays hidden


def test_a_usual_row_height_in_whole_pixels_goes_before_the_fonts():
    def rows(usual: float | None, **more) -> float:
        s = fill(Sheet("S"), 2, 1)
        s.usual_height = usual
        for k, v in more.items():
            setattr(s, k, v)
        return P.Pages(book(s), P_fonts()).geometry(s, 2, 1).row_h(0)
    assert rows(None) == 15.0 and rows(14.25) == 14.25
    assert rows(14.4) == 15.0  # 19.2 pixels: from a screen of another scale
    assert rows(30.0) == 15.0  # no such font: a writer's own idea
    assert rows(14.25, default_height=21.0) == 21.0  # set by hand


def test_row_heights_fit_the_biggest_font_and_wrapped_lines():
    s = Sheet("S")
    s.set(0, 0, Cell("big", "s", style=1))
    s.set(1, 0, Cell("one two three four five six seven eight nine ten", "s", style=2))
    s.set(2, 0, Cell("plain", "s"))
    s.set(3, 0, Cell("small", "s", style=3))
    engine = P.Pages(book(s, styles=[Style(font=Font(size=20)), Style(align=Align(wrap=True)), Style(font=Font(size=8))]),
                     P_fonts())
    geo = engine.geometry(s, 4, 1)
    assert geo.row_h(2) == pytest.approx(15.0)  # Calibri 11: 20 px
    assert geo.row_h(3) == pytest.approx(15.0)  # one smaller font doesn't make the row lower than standard
    assert geo.row_h(0) == pytest.approx(35 * 0.75)  # Calibri 20: 27 px em, 26 + 7 + 2
    lines = len(engine.wrap(s.cell(1, 0).value, Font(), 64 * 0.75 - 5 * 0.75))
    assert lines > 1 and geo.row_h(1) == pytest.approx(lines * 15.0)


def test_hidden_rows_and_columns_are_not_printed():
    s = fill(Sheet("S"), 3, 3)
    s.row_hidden.add(1)
    s.col_hidden.add(1)
    pages, _ = lay(book(s))
    text = joined(pages[0])
    assert "c0_0" in text and "c2_2" in text
    assert "c1_0" not in text and "c0_1" not in text


# ---- what prints, and where it breaks

def test_the_print_area_is_all_that_prints():
    s = fill(Sheet("S"), 6, 6)
    pages, _ = lay(book(s, names=[Name("_xlnm.Print_Area", "S!$B$2:$C$3", 0)]))
    found = {t for t, _x, _y in texts(pages[0])}
    assert found == {"c1_1", "c1_2", "c2_1", "c2_2"}


def test_rows_break_into_pages_and_print_titles_repeat():
    s = fill(Sheet("S"), 120, 2)
    s.rows[0] = {0: Cell("Head", "s")}
    pages, _ = lay(book(s, names=[Name("_xlnm.Print_Titles", "S!$1:$1", 0)]))
    assert len(pages) == 3  # 9 in of 15 pt rows: 43 a page, 42 under the title
    for p in pages:
        assert texts(p)[0][0] == "Head"
    assert "c43_0" in joined(pages[1])


def test_a_manual_break_starts_a_page_but_not_when_fitting_to_pages():
    s = fill(Sheet("S"), 10, 2)
    s.page.row_breaks = (4,)
    pages, _ = lay(book(s))
    assert len(pages) == 2 and texts(pages[1])[0][0] == "c4_0"
    s.page.fit = (1, 1)
    pages, _ = lay(book(s))
    assert len(pages) == 1


def test_fit_to_one_page_takes_the_largest_whole_percent_that_fits():
    s = fill(Sheet("S"), 200, 2)
    s.page.fit = (1, 1)
    pages, _ = lay(book(s))
    assert len(pages) == 1
    sizes = {op[4] for op in pages[0]["ops"] if op[0] == "T"}
    assert len(sizes) == 1
    size = sizes.pop()
    assert 11 * 0.20 < size < 11 * 0.23  # 200 rows of 15 pt into 648 pt: 21 %


def test_the_fit_to_a_page_counts_the_dots_the_rows_take():
    s = fill(Sheet("S"), 152, 1)
    s.page.fit = (1, 1)
    pages, _ = lay(book(s))
    assert len(pages) == 1
    size, = {op[4] for op in pages[0]["ops"] if op[0] == "T"}
    assert size == pytest.approx(11 * 0.27)  # 28 % would do for rows of 15 pt, but not for ones of 36 dots


def test_page_order_down_then_over_or_over_then_down():
    s = fill(Sheet("S"), 100, 20)
    down, _ = lay(book(s))
    s.page.over_then_down = True
    over, _ = lay(book(s))
    assert texts(down[1])[0][0] == "c42_0"  # the second page continues down
    assert texts(over[1])[0][0].startswith("c0_")  # the second page goes across
    assert len(down) == len(over)


def test_centred_on_the_page_and_right_to_left_from_the_right_margin():
    s = fill(Sheet("S"), 1, 2)
    pages, _ = lay(book(s))
    x_left = texts(pages[0])[0][1]
    assert x_left == pytest.approx(0.75 * 72 + 3 * 0.75)
    s.page.center = (True, False)
    pages, _ = lay(book(s))
    assert texts(pages[0])[0][1] == pytest.approx(0.75 * 72 + (612 - 1.5 * 72 - 2 * COL) / 2 + 3 * 0.75)
    s.page.center = (False, False)
    s.right_to_left = True
    pages, _ = lay(book(s))
    a = next(x for t, x, _y in texts(pages[0]) if t == "c0_0")
    b = next(x for t, x, _y in texts(pages[0]) if t == "c0_1")
    assert a > b and a > 612 - 0.75 * 72 - 48  # column A at the right


# ---- the cells

def test_general_numbers_fit_their_column_and_too_wide_numbers_show_hashes():
    assert general(1234567.891, 11) == "1234567.891"
    assert general(1234567.891, 8) == "1234568"
    assert general(123456789012, 11) == "1.23457E+11"
    s = Sheet("S")
    s.set(0, 0, Cell(1234567.891, "n"))
    s.set(1, 0, Cell(12345678.5, "n", style=1))
    s.col_widths[0] = 6 * P.CHAR_PT  # 42 px
    pages, _ = lay(book(s, styles=[Style(numfmt="#,##0.00")]))
    found = [t for t, _x, _y in texts(pages[0])]
    assert found[0] == "1E+06"  # 42 px less 5 of padding: five 7 px digits
    assert set(found[1]) == {"#"}


def test_text_runs_over_empty_neighbours_and_is_cut_at_a_full_one():
    s = Sheet("S")
    s.set(0, 0, Cell("a long text that is wider than its cell", "s"))
    s.set(1, 0, Cell("a long text that is wider than its cell", "s"))
    s.set(1, 2, Cell("x", "s"))
    pages, _ = lay(book(s))
    clips = [op for op in pages[0]["ops"] if op[0] == "Q+"]
    widths = sorted(round(op[3], 1) for op in clips if op[3] > 40)
    assert 48 * 3 - 1 < widths[-1]  # row 1: runs over B, C and on
    assert any(abs(w - 2 * COL) < 0.5 for w in widths)  # row 2: A and B, cut at C


def test_merged_cells_centre_their_text_across_the_range():
    s = Sheet("S")
    s.set(0, 0, Cell("T", "s", style=1))
    s.merges.append((0, 0, 0, 3))
    pages, _ = lay(book(s, styles=[Style(align=Align(horizontal="center"))]))
    (_t, x, _y), = texts(pages[0])
    assert x == pytest.approx(54 + 2 * COL, abs=4)  # the middle of four columns


def test_fills_borders_gridlines_and_headings():
    s = fill(Sheet("S"), 2, 2, style=1)
    style = Style(fill=Fill("solid", "FFC000"), border=Border(bottom=Side("double", "FF0000")))
    pages, _ = lay(book(s, styles=[style]))
    ops = pages[0]["ops"]
    assert any(op[0] == "R" and op[5] == "FFC000" for op in ops)
    assert sum(1 for op in ops if op[0] == "L" and op[6] == "FF0000") == 8  # 4 cells, two lines each
    s.page.grid = True
    s.page.headings = True
    pages, _ = lay(book(s, styles=[style]))
    text = joined(pages[0])
    assert "A" in text.split() and "B" in text.split() and "1" in text.split() and "2" in text.split()
    assert sum(1 for op in pages[0]["ops"] if op[0] == "L" and op[6] == "000000") > 6


def test_turned_and_stacked_text():
    s = Sheet("S")
    s.set(0, 0, Cell("Up", "s", style=1))
    s.set(0, 1, Cell("ABC", "s", style=2))
    pages, _ = lay(book(s, styles=[Style(align=Align(rotation=90)), Style(align=Align(rotation=255))]))
    turned = [op for op in pages[0]["ops"] if op[0] == "T" and len(op) > 10]
    assert turned and turned[0][10] == 90
    stacked = [op for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]) in ("A", "B", "C")]
    assert len(stacked) == 3 and stacked[0][2] < stacked[1][2] < stacked[2][2]


def test_headers_and_footers_with_their_codes():
    s = fill(Sheet("Data"), 100, 1)
    s.page.header = '&L&"Arial,Bold"&A&CPage &P of &N'
    s.page.footer = "&R&F"
    pages, _ = lay(book(s))
    first = [t for t, _x, _y in texts(pages[0])]
    assert "Data" in first and "Page 1 of 3" in first and "book.xlsx" in first
    assert "Page 3 of 3" in joined(pages[2])
    head = next(op for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]) == "Data")
    assert head[3].font.metrics and head[2] < 72  # in the header margin
    assert head[1] == pytest.approx(0.7 * 72) or head[1] == pytest.approx(0.75 * 72)


def test_number_formats_as_shown():
    def f(v, code, kind="n"):
        return shown(Cell(v, kind), code)
    assert f(1234567.891, "#,##0.00") == ("1,234,567.89", None)
    assert f(-1234.5, "$#,##0.00_);[Red]($#,##0.00)") == ("($1,234.50)", "FF0000")
    assert f(0.1234, "0.0%")[0] == "12.3%"
    assert f(123456789, "0.00E+00")[0] == "1.23E+08"
    assert f(1.5, "# ?/?")[0] == "1 1/2"
    assert f(1234567, '#,##0.0,"K"')[0] == "1,234.6K"
    assert f(42, "000000")[0] == "000042"
    d = dt.datetime(2024, 3, 5, 14, 7, 9)  # noqa: DTZ001 - sheet dates have no zone
    assert f(d, "d-mmm-yy", "d")[0] == "5-Mar-24"
    assert f(d, "h:mm AM/PM", "d")[0] == "2:07 PM"
    assert f(d, "dddd, mmmm d", "d")[0] == "Tuesday, March 5"
    assert f(dt.timedelta(hours=27, minutes=5), "[h]:mm", "t")[0] == "27:05"
    assert f(True, "General", "b")[0] == "TRUE"
    assert f(12345, "@")[0] == "12345"  # a number under the text format shows as General


def test_chart_values_come_from_the_cells_when_the_file_has_no_cache(tmp_path):
    import xml.etree.ElementTree as ET

    from officeport.sheet import drawing
    s = Sheet("S")
    for k, (cat, v) in enumerate([("Jan", 5), ("Feb", 7)]):
        s.set(k, 0, Cell(cat, "s"))
        s.set(k, 1, Cell(v, "n"))
    wb = book(s)
    c = drawing.C
    root = ET.fromstring(
        f'<c:chartSpace xmlns:c="{c[1:-1]}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser>'
        "<c:cat><c:strRef><c:f>S!$A$1:$A$2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>S!$B$1:$B$2</c:f></c:numRef>"
        "</c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>")
    drawing.fill_caches(root, wb)
    from officeport import chart as charts
    ch = charts.read(root)
    assert ch.series[0].vals == [5.0, 7.0] and ch.series[0].cats == ["Jan", "Feb"]
    s.drawings.append(Drawing("chart", (2, 0, 0, 0), None, (200, 100), chart=ch))
    pages, _ = lay(wb)
    assert "Jan" in joined(pages[0]) and any(op[0] == "R" and op[3] > 100 for op in pages[0]["ops"])


def test_pictures_are_drawn_where_they_are_anchored():
    s = fill(Sheet("S"), 1, 1)
    s.drawings.append(Drawing("picture", (2, 0.0, 1, 0.0), (4, 0.0, 3, 0.0), None, part="xl/media/image1.png"))
    pages, _ = lay(book(s))
    (pic,) = [op for op in pages[0]["ops"] if op[0] == "I"]
    assert pic[1] == pytest.approx(54 + COL) and pic[2] == pytest.approx(72 + 2 * ROW)
    assert pic[3] == pytest.approx(2 * COL) and pic[4] == pytest.approx(2 * ROW)


def test_a_workbook_prints_to_a_pdf_with_searchable_text(tmp_path):
    import pypdfium2 as pdfium

    import officeport
    s = fill(Sheet("S"), 3, 2)
    s.set(5, 0, Cell("مرحبا بك", "s"))
    s.set(6, 0, Cell("你好世界", "s"))
    s.set(7, 0, Cell("Up", "s", style=1))
    s.set(9, 0, Cell("a long text cut by the next cell", "s"))
    s.set(9, 1, Cell("full", "s"))
    report = officeport.convert_workbook(book(s, styles=[Style(align=Align(rotation=45))]), tmp_path / "a.pdf")
    assert report["pages"] == 1
    doc = pdfium.PdfDocument(str(tmp_path / "a.pdf"))
    page = doc[0]
    tp = page.get_textpage()
    text = tp.get_text_range()
    assert "c2_1" in text and "你好世界" in text and "Up" in text
    # the turned text is drawn turned, and a cut text has a clip
    from pypdfium2 import raw
    k = text.index("Up")
    assert abs(raw.FPDFText_GetCharAngle(tp.raw, k)) > 0.5
    clipped = 0
    for obj in page.get_objects():
        if obj.type == raw.FPDF_PAGEOBJ_TEXT:
            clip = raw.FPDFPageObj_GetClipPath(obj.raw)
            if clip and raw.FPDFClipPath_CountPaths(clip) > 0:
                clipped += 1
    assert clipped >= 1
    tp.close()
    page.close()
    doc.close()


def test_a_spreadsheet_file_goes_through_convert(tmp_path):
    import officeport
    from officeport import sheet
    s = fill(Sheet("S"), 2, 2)
    sheet.write(book(s), tmp_path / "a.xlsx")
    with zipfile.ZipFile(tmp_path / "a.xlsx") as z:
        assert "xl/workbook.xml" in z.namelist()
    report = officeport.convert(tmp_path / "a.xlsx", tmp_path / "a.pdf")
    assert report["pages"] == 1 and (tmp_path / "a.pdf").read_bytes().startswith(b"%PDF")


def P_fonts():
    from officeport.fonts import FontBook
    return FontBook()


def test_an_ods_header_and_footer_print_with_their_room_in_the_margins(tmp_path):
    from officeport import sheet
    ns = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
          'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
          'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
          'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
          'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"')
    content = (f'<office:document-content {ns}><office:body><office:spreadsheet><table:table table:name="Data" '
               'table:style-name="ta1"><table:table-row><table:table-cell office:value-type="string"><text:p>cell</text:p>'
               '</table:table-cell></table:table-row><table:table-row table:style-name="ro1"><table:table-cell '
               'office:value-type="string"><text:p>next</text:p></table:table-cell></table:table-row></table:table>'
               '</office:spreadsheet></office:body></office:document-content>')
    auto = (f'<office:document-content {ns}><office:automatic-styles><style:style style:name="ta1" style:family="table" '
            'style:master-page-name="Default"/><style:style style:name="ro1" style:family="table-row">'
            '<style:table-row-properties fo:break-before="page" style:use-optimal-row-height="true"/></style:style>'
            '</office:automatic-styles></office:document-content>')
    styles = (f'<office:document-styles {ns}><office:automatic-styles><style:page-layout style:name="pm1">'
              '<style:page-layout-properties fo:margin-top="0.5in" fo:margin-bottom="0.5in" fo:margin-left="0.75in" '
              'fo:margin-right="0.75in" style:print-page-order="ltr"/><style:header-style><style:header-footer-properties '
              'fo:min-height="0.5in"/></style:header-style><style:footer-style><style:header-footer-properties '
              'fo:min-height="0.25in"/></style:footer-style></style:page-layout></office:automatic-styles>'
              '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm1"><style:header>'
              '<style:region-left><text:p><text:sheet-name>?</text:sheet-name></text:p></style:region-left>'
              '<style:region-right><text:p>Page <text:page-number>1</text:page-number> of <text:page-count>9'
              '</text:page-count></text:p></style:region-right></style:header><style:footer><text:p>A &amp; B</text:p>'
              '</style:footer></style:master-page></office:master-styles></office:document-styles>')
    path = tmp_path / "h.ods"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", content.replace("<office:body>", auto.split("<office:document-content " + ns + ">")[1]
                                                  .split("</office:document-content>")[0] + "<office:body>"))
        z.writestr("styles.xml", styles)
    wb = sheet.read(path)
    page = wb.sheets[0].page
    assert page.header == "&L&A&RPage &P of &N" and page.footer == "&CA && B"
    assert page.margins == pytest.approx((0.75, 0.75, 1.0, 0.75, 0.5, 0.5)) and page.over_then_down
    assert page.row_breaks == (1,)  # the second row's style starts a page
    pages, _ = lay(wb, kind="ods")
    found = [t for t, _x, _y in texts(pages[0])]
    assert "Data" in found and "Page 1 of 2" in found and "A & B" in found
    assert "next" in joined(pages[1])


def test_a_dbase_tables_columns_fit_their_contents():
    s = Sheet("S")
    s.set(0, 0, Cell("a name much wider than a column", "s"))
    s.set(0, 1, Cell("x", "s"))
    for kind, wide in (("dbf", True), ("csv", False)):
        engine = P.Pages(book(s), P_fonts(), kind)
        geo = engine.geometry(s, 1, 2)
        assert (geo.col_w(0) > 100) is wide
        assert geo.col_w(1) == pytest.approx(48.0)  # never narrower than the default


def test_a_csvs_dates_show_in_the_pcs_own_formats():
    assert P._windows_code("M/d/yyyy") == "m/d/yyyy"
    assert P._windows_code("dd.MM.yyyy") == "dd.mm.yyyy"
    assert P._windows_code("h:mm:ss tt") == "h:mm:ss AM/PM"
    codes = P.local_codes()
    s = Sheet("S")
    s.set(0, 0, Cell(dt.datetime(2020, 10, 13), "d", style=1))  # noqa: DTZ001 - sheet dates have no zone
    s.col_widths[0] = 20 * P.CHAR_PT
    wb = book(s, styles=[Style(numfmt="yyyy-mm-dd")])
    pages, _ = lay(wb, kind="csv")
    assert joined(pages[0]) == shown(Cell(dt.datetime(2020, 10, 13), "d"), codes["yyyy-mm-dd"])[0]  # noqa: DTZ001
    pages, _ = lay(wb, kind="xlsx")
    assert joined(pages[0]) == "2020-10-13"


def test_a_line_chart_with_no_data_labels_is_read():
    """A line chart's series with no c:dLbls (and none shared) read without an error (16d-2: openpyxl writes them so)."""
    import xml.etree.ElementTree as ET

    from officeport import chart as charts
    c = charts.C[1:-1]
    root = ET.fromstring(
        f'<c:chartSpace xmlns:c="{c}"><c:chart><c:plotArea><c:lineChart><c:ser><c:val><c:numLit><c:ptCount val="2"/>'
        '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart>'
        "</c:plotArea></c:chart></c:chartSpace>")
    ch = charts.read(root)
    assert ch.kind == "line" and ch.series[0].vals == [1.0, 3.0]
