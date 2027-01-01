"""officeport.sheet: the workbook model, its readers (xlsx, xlsm, xltx, xlsb, ods, csv, dbf) and writers (xlsx,
ods, csv).

Writers are checked by a reader that isn't officeport's (openpyxl for xlsx, the XML itself for ods, the text for
csv); readers by files another writer made (openpyxl for xlsx, tests/xlsbmake.py from [MS-XLSB] for xlsb, XML
and bytes written here for ods, csv and dbf)."""

from __future__ import annotations

import datetime as dt
import struct
import zipfile
from dataclasses import replace
from pathlib import Path

import pytest

from officeport import sheet
from officeport.errors import OfficeportError
from officeport.sheet import formula, numfmt
from officeport.sheet.model import (
    Align,
    Border,
    Cell,
    Fill,
    Font,
    Name,
    Sheet,
    Side,
    Style,
    StyleTable,
    Workbook,
    col_letter,
    col_number,
    datetime_to_serial,
    naive,
    serial_to_datetime,
)

openpyxl = pytest.importorskip("openpyxl")


# ---- the model

def test_equal_styles_share_one_index():
    wb = Workbook()
    table = StyleTable(wb)
    a = table.index(Style(font=Font(bold=True)))
    b = table.index(Style(font=Font(bold=True)))
    c = table.index(Style(font=Font(italic=True)))
    assert a == b != c
    assert table.index(Style()) == 0
    assert len(wb.styles) == 3


def test_serial_days_follow_excel_including_its_1900_leap_day():
    assert serial_to_datetime(1) == naive(1900, 1, 1)
    assert serial_to_datetime(59) == naive(1900, 2, 28)
    assert serial_to_datetime(61) == naive(1900, 3, 1)
    assert serial_to_datetime(45292.5) == naive(2024, 1, 1, 12)
    assert serial_to_datetime(0, date1904=True) == naive(1904, 1, 1)
    for d in (naive(1900, 1, 1), naive(1900, 2, 28), naive(1900, 3, 1), naive(2024, 2, 29, 6, 30), naive(9999, 12, 31)):
        assert serial_to_datetime(datetime_to_serial(d)) == d
    assert datetime_to_serial(naive(1900, 3, 1)) == 61


def test_column_letters_and_numbers():
    for c, s in ((0, "A"), (25, "Z"), (26, "AA"), (701, "ZZ"), (702, "AAA"), (16383, "XFD")):
        assert col_letter(c) == s
        assert col_number(s) == c


def test_a_sheets_extent_counts_cells_and_merges():
    s = Sheet("S")
    assert s.extent() == (0, 0)
    s.set(2, 1, Cell(1, "n"))
    s.merges.append((4, 0, 5, 3))
    assert s.extent() == (6, 4)
    with pytest.raises(ValueError):
        s.set(1_048_576, 0, Cell(1, "n"))


# ---- formulas and number formats

def test_a_shared_formula_moves_its_relative_references_only():
    assert formula.shift("A1+$B$2+C$3+$D4", 2, 1) == "B3+$B$2+D$3+$D6"
    assert formula.shift("SUM(Data!A1:B2)*'My Sheet'!C3", 1, 0) == "SUM(Data!A2:B3)*'My Sheet'!C4"
    assert formula.shift('"A1"&A1', 1, 1) == '"A1"&B2'  # text in quotes is not a reference


def test_formulas_go_to_openformula_and_back():
    for f, odf in (("SUM(A1:B2)", "of:=SUM([.A1:.B2])"),
                   ("IF(A1>0,Data!$B$2,TRUE)", "of:=IF([.A1]>0;[$Data.$B$2];TRUE())"),
                   ("'My Sheet'!A1*2", "of:=[$'My Sheet'.A1]*2")):
        assert formula.to_odf(f) == odf
        assert formula.from_odf(odf) == f
    assert formula.from_odf("oooc:=[.A1]") is None or formula.from_odf("oooc:=[.A1]") == "A1"


def test_date_formats_are_told_from_number_formats():
    for code in ("yyyy-mm-dd", "d/m/yy h:mm", "[$-409]mmmm d, yyyy", "mmm yyyy", "mmmm", "mm:ss", "[h]:mm:ss"):
        assert numfmt.is_date(code) or numfmt.is_time(code) or numfmt.is_duration(code), code
    for code in ("0.00", "#,##0", '"mm"0', "0%", "General", "[Red]0.00"):
        assert not numfmt.is_date(code), code


def test_number_formats_go_to_ods_data_styles_and_back():
    import xml.etree.ElementTree as ET
    for code in ("0.00", "#,##0", "0%", "0.00E+00", "yyyy-mm-dd", "hh:mm:ss", "[h]:mm:ss", '#,##0.00;[Red]-#,##0.00',
                 '$#,##0.00', '0.0" kg"', "@", "d mmm yyyy"):
        xml = numfmt.to_ods("N1", code)
        root = ET.fromstring(f'<r xmlns:number="{numfmt.NS_NUMBER}" xmlns:style="urn:oasis:names:tc:opendocument:'
                             'xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">'
                             f"{xml}</r>")
        styles = {el.get("{urn:oasis:names:tc:opendocument:xmlns:style:1.0}name"): el for el in root}
        assert numfmt.from_ods(styles, "N1") == code, code


# ---- a workbook made here, written and read back

def _workbook() -> Workbook:
    wb = Workbook()
    t = StyleTable(wb)
    bold = t.index(Style(font=Font(name="Arial", size=12, bold=True, color="C00000"),
                         fill=Fill("solid", "FFFF00"), border=Border(bottom=Side("medium", "0000FF")),
                         align=Align(horizontal="center", wrap=True)))
    money = t.index(Style(numfmt="#,##0.00"))
    date = t.index(Style(numfmt="yyyy-mm-dd"))
    s = Sheet("Data")
    s.rows[0] = {0: Cell("Name", "s", style=bold), 1: Cell("Amount", "s", style=bold), 2: Cell("Day", "s", style=bold)}
    s.rows[1] = {0: Cell("Ünïcødé 数据", "s"), 1: Cell(1234.5, "n", style=money), 2: Cell(naive(2024, 2, 29), "d", style=date)}
    s.rows[2] = {0: Cell("Total", "s"), 1: Cell(1234.5, "n", formula="SUM(B2:B2)", style=money), 2: Cell(True, "b")}
    s.rows[3] = {0: Cell("#DIV/0!", "e", formula="1/0"), 1: Cell(dt.timedelta(hours=1, minutes=30), "t",
                                                                   style=t.index(Style(numfmt="hh:mm:ss")))}
    s.merges.append((5, 0, 6, 2))
    s.rows[5] = {0: Cell("merged", "s")}
    s.col_widths[0] = 120.0
    s.row_heights[0] = 30.0
    s.row_hidden.add(4)
    s.rows[4] = {0: Cell("hidden row", "s")}
    s.freeze = (1, 1)
    wb.sheets.append(s)
    h = Sheet("Hidden Sheet", state="hidden")
    h.rows[0] = {0: Cell(7, "n")}
    wb.sheets.append(h)
    wb.names.append(Name("Amounts", "Data!$B$2:$B$3"))
    return wb


def test_xlsx_written_reads_the_same_in_openpyxl(tmp_path):
    out = tmp_path / "out.xlsx"
    sheet.write(_workbook(), out)
    book = openpyxl.load_workbook(out)
    ws = book["Data"]
    assert book.sheetnames == ["Data", "Hidden Sheet"]
    assert book["Hidden Sheet"].sheet_state == "hidden"
    assert ws["A2"].value == "Ünïcødé 数据"
    assert ws["B2"].value == 1234.5 and ws["B2"].number_format == "#,##0.00"
    assert ws["C2"].value == dt.datetime(2024, 2, 29)  # noqa: DTZ001 - openpyxl gives naive datetimes
    assert ws["B3"].value == "=SUM(B2:B2)"
    assert ws["C3"].value is True
    assert ws["A1"].font.b and ws["A1"].font.name == "Arial" and ws["A1"].font.sz == 12
    assert ws["A1"].font.color.rgb.endswith("C00000")
    assert ws["A1"].fill.fgColor.rgb.endswith("FFFF00")
    assert ws["A1"].border.bottom.style == "medium"
    assert ws["A1"].alignment.horizontal == "center" and ws["A1"].alignment.wrap_text
    assert [str(r) for r in ws.merged_cells.ranges] == ["A6:C7"]
    assert ws.freeze_panes == "B2"
    assert ws.row_dimensions[5].hidden
    assert ws.row_dimensions[1].height == 30
    assert abs(ws.column_dimensions["A"].width - 120 / 5.55) < 0.01
    assert book.defined_names["Amounts"].attr_text == "Data!$B$2:$B$3"


def test_xlsx_round_trip_keeps_the_model(tmp_path):
    wb = _workbook()
    sheet.write(wb, tmp_path / "a.xlsx")
    back = sheet.read(tmp_path / "a.xlsx")
    s, b = wb.sheets[0], back.sheets[0]
    for r, cells in s.rows.items():
        for c, cell in cells.items():
            got = b.cell(r, c)
            assert (got.value, got.kind, got.formula) == (cell.value, cell.kind, cell.formula), (r, c)
            want, have = wb.styles[cell.style], back.styles[got.style]
            if want.font.color is None:  # automatic text is written as the theme's text colour, as Excel writes it
                assert have.font.color in (None, "000000")
                have = replace(have, font=replace(have.font, color=None))
            assert have == want, (r, c)
    assert b.merges == s.merges and b.freeze == s.freeze and b.row_hidden == s.row_hidden
    assert abs(b.col_widths[0] - 120) < 0.05 and b.row_heights[0] == 30
    assert [x.name for x in back.sheets] == ["Data", "Hidden Sheet"] and back.sheets[1].state == "hidden"
    assert [(n.name, n.formula) for n in back.names] == [("Amounts", "Data!$B$2:$B$3")]


def _openpyxl_book():
    from openpyxl.styles import Alignment, PatternFill
    from openpyxl.styles import Font as OFont
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "One"
    ws["A1"] = "text"
    ws["A1"].font = OFont(name="Arial", bold=True, italic=True, size=14, color="FF0000FF")
    ws["B1"] = 3.25
    ws["B1"].number_format = "0.000"
    ws["C1"] = dt.datetime(2023, 7, 14, 9, 30)  # noqa: DTZ001
    ws["C1"].number_format = "yyyy-mm-dd hh:mm"
    ws["D1"] = "=B1*2"
    ws["A2"] = False
    ws["B2"] = "wrapped"
    ws["B2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["B2"].fill = PatternFill("solid", fgColor="FF00FF00")
    ws.merge_cells("A4:B5")
    ws.freeze_panes = "A2"
    ws.column_dimensions["B"].width = 20
    ws.row_dimensions[3].hidden = True
    ws.row_dimensions[2].height = 40
    two = book.create_sheet("Two words")
    two["A1"] = "=One!B1+1"
    for r in range(1, 6):
        two.cell(row=r + 1, column=1, value=r)
        two.cell(row=r + 1, column=2, value=f"=A{r + 1}*2")
    return book


def test_xlsx_from_openpyxl_is_read(tmp_path):
    p = tmp_path / "o.xlsx"
    _openpyxl_book().save(p)
    wb = sheet.read(p)
    one, two = wb.sheets
    assert [s.name for s in wb.sheets] == ["One", "Two words"]
    a1 = one.cell(0, 0)
    assert (a1.value, a1.kind) == ("text", "s")
    f = wb.styles[a1.style].font
    assert (f.name, f.bold, f.italic, f.size, f.color) == ("Arial", True, True, 14, "0000FF")
    b1 = one.cell(0, 1)
    assert (b1.value, wb.styles[b1.style].numfmt) == (3.25, "0.000")
    assert one.cell(0, 2).value == naive(2023, 7, 14, 9, 30) and one.cell(0, 2).kind == "d"
    assert one.cell(0, 3).formula == "B1*2"
    assert one.cell(1, 0).value is False and one.cell(1, 0).kind == "b"
    st = wb.styles[one.cell(1, 1).style]
    assert st.align.wrap and st.align.vertical == "top" and st.fill.fg == "00FF00"
    assert one.merges == [(3, 0, 4, 1)] and one.freeze == (1, 0)
    assert abs(one.col_widths[1] - 20 * 5.55) < 0.6
    assert 2 in one.row_hidden and one.row_heights[1] == 40
    assert two.cell(0, 0).formula == "One!B1+1"
    assert [two.cell(r, 1).formula for r in range(1, 6)] == [f"A{r}*2" for r in range(2, 7)]


def test_xlsm_macros_are_left_out_with_a_note_and_xltx_reads(tmp_path):
    src = tmp_path / "o.xlsx"
    _openpyxl_book().save(src)
    xlsm = tmp_path / "m.xlsm"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(xlsm, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("xl/vbaProject.bin", b"\xd0\xcf\x11\xe0" + b"\0" * 508)
    wb = sheet.read(xlsm)
    assert wb.lost["Macros (VBA) left out"] == 1
    assert wb.sheets[0].cell(0, 1).value == 3.25
    out = tmp_path / "back.xlsx"
    sheet.write(wb, out)
    with zipfile.ZipFile(out) as z:
        assert not any("vba" in n.lower() for n in z.namelist())
    xltx = tmp_path / "t.xltx"
    xltx.write_bytes(src.read_bytes())
    assert sheet.read(xltx).sheets[0].cell(0, 0).value == "text"


def test_xlsb_from_the_specification_is_read(tmp_path):
    import xlsbmake
    book = _openpyxl_book()
    p = tmp_path / "b.xlsb"
    xlsbmake.write(book, p, {("One", "D1"): 6.5, **{("Two words", f"B{r + 1}"): r * 2.0 for r in range(1, 6)},
                             ("Two words", "A1"): 4.25})
    wb = sheet.read(p)
    one, two = wb.sheets
    assert [s.name for s in wb.sheets] == ["One", "Two words"]
    assert one.cell(0, 0).value == "text" and one.cell(0, 1).value == 3.25
    assert wb.styles[one.cell(0, 1).style].numfmt == "0.000"
    f = wb.styles[one.cell(0, 0).style].font
    assert (f.name, f.bold, f.italic, f.size) == ("Arial", True, True, 14)
    assert one.cell(0, 2).value == naive(2023, 7, 14, 9, 30)
    d1 = one.cell(0, 3)
    assert (d1.formula, d1.value) == ("B1*2", 6.5)
    assert one.cell(1, 0).value is False
    assert one.merges == [(3, 0, 4, 1)] and one.freeze == (1, 0)
    assert 2 in one.row_hidden and one.row_heights[1] == 40
    assert two.cell(0, 0).formula == "One!B1+1"
    assert [two.cell(r, 1).formula for r in range(1, 6)] == [f"A{r}*2" for r in range(2, 7)]


def test_xlsb_page_setup_is_read(tmp_path):
    import openpyxl
    import xlsbmake
    from openpyxl.worksheet.properties import PageSetupProperties
    book = openpyxl.Workbook()
    ws = book.active
    ws["A1"] = 1
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins.left, ws.page_margins.top, ws.page_margins.footer = 0.25, 1.5, 0.2
    ws.print_options.gridLines = ws.print_options.horizontalCentered = True
    ws.oddHeader.center.text = "Report &P"
    p = tmp_path / "page.xlsb"
    xlsbmake.write(book, p, {})
    assert sheet.read(p).sheets[0].usual_height == 15.0 and sheet.read(p).sheets[0].default_height is None
    page = sheet.read(p).sheets[0].page
    assert page.landscape and page.paper == (595.3, 841.9) and page.fit == (1, 0)  # A4
    assert page.margins == (0.25, 0.75, 1.5, 1.0, 0.5, 0.2)
    assert page.grid and page.center == (True, False)
    assert page.header == "&CReport &P" and page.footer == ""


# ---- OpenDocument

_ODS_NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
           'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
           'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
           'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
           'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
           'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" '
           'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"')


def _ods(path: Path, body: str, auto: str = "") -> Path:
    content = (f'<?xml version="1.0" encoding="UTF-8"?><office:document-content {_ODS_NS} office:version="1.3">'
               f"<office:automatic-styles>{auto}</office:automatic-styles><office:body><office:spreadsheet>{body}"
               "</office:spreadsheet></office:body></office:document-content>")
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", content)
        z.writestr("META-INF/manifest.xml", '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:'
                   'tc:opendocument:xmlns:manifest:1.0"/>')
    return path


def test_ods_repeats_spans_styles_and_formulas_are_read(tmp_path):
    auto = ('<number:number-style style:name="N1"><number:number number:decimal-places="2" number:min-integer-digits="1"'
            ' number:grouping="true"/></number:number-style>'
            '<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1">'
            '<style:text-properties fo:font-weight="bold"/></style:style>'
            '<style:style style:name="co1" style:family="table-column"><style:table-column-properties '
            'style:column-width="1in"/></style:style>')
    body = ('<table:table table:name="T"><table:table-column table:style-name="co1" table:number-columns-repeated="2"/>'
            '<table:table-row><table:table-cell office:value-type="float" office:value="1.5" table:style-name="ce1"'
            ' table:number-columns-repeated="3"/><table:table-cell office:value-type="string"><text:p>a</text:p>'
            '<text:p>b</text:p></table:table-cell></table:table-row>'
            '<table:table-row table:number-rows-repeated="2"><table:table-cell office:value-type="boolean"'
            ' office:boolean-value="true"/></table:table-row>'
            '<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2"'
            ' office:value-type="date" office:date-value="2024-03-01T12:00:00"/><table:covered-table-cell/>'
            '<table:table-cell table:formula="of:=SUM([.A1:.C1])" office:value-type="float" office:value="4.5"/>'
            "</table:table-row></table:table>")
    wb = sheet.read(_ods(tmp_path / "a.ods", body, auto))
    s = wb.sheets[0]
    assert [s.cell(0, c).value for c in range(3)] == [1.5, 1.5, 1.5]
    st = wb.styles[s.cell(0, 2).style]
    assert st.font.bold and st.numfmt == "#,##0.00"
    assert s.cell(0, 3).value == "a\nb"
    assert s.cell(1, 0).value is True and s.cell(2, 0).value is True and s.cell(3, 0) is not None
    assert s.cell(3, 0).value == naive(2024, 3, 1, 12)
    assert s.merges == [(3, 0, 4, 1)]
    c = s.cell(3, 2)
    assert (c.formula, c.value) == ("SUM(A1:C1)", 4.5)
    assert abs(s.col_widths[0] - 72) < 0.1 and abs(s.col_widths[1] - 72) < 0.1


def test_ods_written_holds_the_cells_in_its_xml(tmp_path):
    import xml.etree.ElementTree as ET
    out = tmp_path / "out.ods"
    sheet.write(_workbook(), out)
    with zipfile.ZipFile(out) as z:
        assert z.namelist()[0] == "mimetype" and z.getinfo("mimetype").compress_type == zipfile.ZIP_STORED
        root = ET.fromstring(z.read("content.xml"))
    t = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
    o = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
    tables = root.findall(f".//{t}table")
    assert [x.get(f"{t}name") for x in tables] == ["Data", "Hidden Sheet"]
    rows = tables[0].findall(f"{t}table-row")
    second = rows[1].findall(f"{t}table-cell")
    assert second[1].get(f"{o}value") == "1234.5" and second[1].get(f"{o}value-type") == "float"
    assert second[2].get(f"{o}date-value") == "2024-02-29"
    third = rows[2].findall(f"{t}table-cell")
    assert third[1].get(f"{t}formula") == "of:=SUM([.B2:.B2])"
    assert third[2].get(f"{o}value-type") == "boolean"
    merged = [c for c in tables[0].iter(f"{t}table-cell") if c.get(f"{t}number-columns-spanned")]
    assert [(c.get(f"{t}number-columns-spanned"), c.get(f"{t}number-rows-spanned")) for c in merged] == [("3", "2")]


def test_ods_round_trip_keeps_the_model(tmp_path):
    wb = _workbook()
    sheet.write(wb, tmp_path / "a.ods")
    back = sheet.read(tmp_path / "a.ods")
    s, b = wb.sheets[0], back.sheets[0]
    for r, cells in s.rows.items():
        for c, cell in cells.items():
            got = b.cell(r, c)
            assert (got.value, got.kind, got.formula) == (cell.value, cell.kind, cell.formula), (r, c)
            want, have = wb.styles[cell.style], back.styles[got.style]
            assert (want.numfmt, want.font.bold, want.fill, want.align) == (have.numfmt, have.font.bold, have.fill,
                                                                            have.align), (r, c)
    assert b.merges == s.merges and b.freeze == s.freeze and b.row_hidden == s.row_hidden
    assert abs(b.col_widths[0] - 120) < 0.1
    assert back.sheets[1].state == "hidden"
    assert [(n.name, n.formula) for n in back.names] == [("Amounts", "Data!$B$2:$B$3")]


# ---- comma-separated text

def test_csv_finds_its_delimiter_and_encoding_and_types_its_values(tmp_path):
    p = tmp_path / "a.csv"
    p.write_bytes("name;amount;day;ok\r\nCafé;1,5;2024-01-02;TRUE\r\n\"a;b\";12;10:30:00;\r\n".encode("cp1252"))
    s = sheet.read(p).sheets[0]
    assert s.cell(1, 0).value == "Café"
    assert s.cell(1, 1).value == "1,5"  # a decimal comma stays text: the file says nothing of its locale
    assert s.cell(1, 2).value == naive(2024, 1, 2) and s.cell(1, 3).value is True
    assert s.cell(2, 0).value == "a;b" and s.cell(2, 1).value == 12
    assert s.cell(2, 2).value == dt.timedelta(hours=10, minutes=30)
    p.write_bytes("﻿x,y\n1e3,0012345678901234567890\n".encode())
    s = sheet.read(p).sheets[0]
    assert s.cell(0, 0).value == "x"
    assert s.cell(1, 0).value == 1000.0
    assert s.cell(1, 1).value == "0012345678901234567890"  # more digits than a number keeps: text


def test_csv_written_is_utf8_with_the_values_themselves(tmp_path):
    out = tmp_path / "out.csv"
    wb = _workbook()
    sheet.write(wb, out)
    data = out.read_bytes()
    assert data.startswith(b"\xef\xbb\xbf")
    lines = data[3:].decode("utf-8").split("\r\n")
    assert lines[0] == "Name,Amount,Day"
    assert lines[1] == "Ünïcødé 数据,1234.5,2024-02-29"
    assert lines[2] == "Total,1234.5,TRUE"
    assert lines[3] == "#DIV/0!,01:30:00"
    assert lines[5] == "merged"


# ---- dBASE

def _dbf(path: Path, fields, records, version=0x03, ldid=0x57) -> Path:
    header_len = 32 + 32 * len(fields) + 1
    record_len = 1 + sum(f[2] for f in fields)
    head = struct.pack("<BBBBIHH", version, 124, 1, 1, len(records), header_len, record_len) + b"\0" * 17
    head += bytes([ldid]) + b"\0\0"
    for name, typ, flen, dec in fields:
        head += name.encode().ljust(11, b"\0") + typ.encode() + b"\0" * 4 + bytes([flen, dec]) + b"\0" * 14
    head += b"\r"
    body = b"".join(rec for rec in records)
    path.write_bytes(head + body + b"\x1a")
    return path


def test_dbf_types_code_page_and_deleted_records(tmp_path):
    fields = [("NAME", "C", 10, 0), ("QTY", "N", 6, 0), ("PRICE", "N", 8, 2), ("DAY", "D", 8, 0), ("OK", "L", 1, 0)]
    recs = [b" " + "Crème".encode("cp1252").ljust(10) + b"    12" + b"   19.95" + b"20240229" + b"T",
            b"*" + b"gone".ljust(10) + b"     1" + b"    1.00" + b"20240101" + b"F",
            b" " + b"blank".ljust(10) + b"      " + b"        " + b"        " + b"?"]
    wb = sheet.read(_dbf(tmp_path / "t.dbf", fields, recs))
    s = wb.sheets[0]
    assert [s.cell(0, c).value for c in range(5)] == ["NAME", "QTY", "PRICE", "DAY", "OK"]
    assert wb.styles[s.cell(0, 0).style].font.bold
    assert [s.cell(1, c).value for c in range(5)] == ["Crème", 12, 19.95, naive(2024, 2, 29), True]
    assert wb.styles[s.cell(1, 2).style].numfmt == "0.00"
    assert s.cell(2, 0).value == "blank" and s.cell(2, 1) is None and s.cell(2, 4) is None
    assert s.extent() == (3, 5)
    assert wb.lost["Deleted records left out"] == 1


# ---- damaged and hostile files

def test_damaged_files_give_officeport_errors(tmp_path):
    cases = {"empty.xlsx": b"", "text.xlsx": b"not a zip", "empty.ods": b"PK\x05\x06" + b"\0" * 18,
             "short.dbf": b"\x03\0\0", "bad.xlsb": b"PK\x03\x04junk"}
    for name, data in cases.items():
        p = tmp_path / name
        p.write_bytes(data)
        with pytest.raises(OfficeportError):
            sheet.read(p)
    p = tmp_path / "bin.csv"
    p.write_bytes(b"\0\1\2" * 100)
    with pytest.raises(OfficeportError):
        sheet.read(p)


def test_a_doctype_in_a_part_is_refused(tmp_path):
    src = tmp_path / "o.xlsx"
    sheet.write(_workbook(), src)
    bad = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(bad, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b"?>", b'?><!DOCTYPE x [<!ENTITY a "aaaaaaaaaa">]>', 1)
            zout.writestr(item, data)
    with pytest.raises(OfficeportError):
        sheet.read(bad)


def test_a_huge_repeat_is_cut_short_quickly(tmp_path):
    import time
    body = ('<table:table table:name="T"><table:table-row table:number-rows-repeated="1048576">'
            '<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="16384"/>'
            "</table:table-row></table:table>")
    t = time.perf_counter()
    wb = sheet.read(_ods(tmp_path / "huge.ods", body))  # 17 billion cells asked for
    assert time.perf_counter() - t < 5
    assert sum(len(r) for r in wb.sheets[0].rows.values()) <= 1_000_000
    assert any("left out" in line for line in wb.lost)


@pytest.mark.parametrize("ref", [b"XFE1", b"A1048577", b"XFE99999999", b"A0"])
def test_a_cell_outside_the_sheet_is_refused(tmp_path, ref):
    src = tmp_path / "o.xlsx"
    sheet.write(_workbook(), src)
    bad = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(bad, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b'<c r="A1"', b'<c r="' + ref + b'"', 1)
            zout.writestr(item, data)
    with pytest.raises(OfficeportError):
        sheet.read(bad)


def test_a_data_style_with_absurd_digit_counts_still_reads(tmp_path):
    auto = ('<number:number-style style:name="N1"><number:number number:decimal-places="4294967296"'
            ' number:min-integer-digits="1:1048576"/></number:number-style>'
            '<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>')
    body = ('<table:table table:name="T"><table:table-row><table:table-cell table:style-name="ce1"'
            ' office:value-type="float" office:value="2.5"/></table:table-row></table:table>')
    wb = sheet.read(_ods(tmp_path / "a.ods", body, auto))
    c = wb.sheets[0].cell(0, 0)
    assert c.value == 2.5
    assert wb.styles[c.style].numfmt == "0." + "0" * 30


def test_a_readers_own_error_on_a_damaged_value_becomes_an_officeport_error(tmp_path, monkeypatch):
    from officeport.sheet import xlsx

    def broken(path):
        raise ValueError("a value the reader didn't expect")

    monkeypatch.setattr(xlsx, "read", broken)
    p = tmp_path / "a.xlsx"
    sheet.write(_workbook(), p)
    with pytest.raises(OfficeportError, match="can't be read"):
        sheet.read(p)


def test_a_row_with_wrapped_text_gets_the_height_of_its_lines(tmp_path):
    import re

    from officeport.sheet import rowheight
    if rowheight.measure() is None:
        pytest.skip("no installed font to measure with")
    wb = Workbook()
    t = StyleTable(wb)
    wrap = t.index(Style(align=Align(wrap=True)))
    s = Sheet("S")
    s.col_widths[0] = 100.0
    s.rows[0] = {0: Cell("short", "s", style=wrap)}
    s.rows[1] = {0: Cell("words " * 30, "s", style=wrap)}
    s.rows[2] = {0: Cell("市场海洋道路" * 8, "s", style=wrap)}
    wb.sheets.append(s)
    out = tmp_path / "w.ods"
    sheet.write(wb, out)
    with zipfile.ZipFile(out) as z:
        x = z.read("content.xml").decode()
    heights = dict(re.findall(r'style:name="(ro\d+)" style:family="table-row"><style:table-row-properties '
                              r'style:row-height="([\d.]+)in"', x))
    rows = re.findall(r'<table:table-row table:style-name="(ro\d+)"', x)
    h = [round(float(heights[r]) * 72, 1) for r in rows[:3]]
    assert h[0] == 15.0  # one line fits the default height
    lines = (h[1] - rowheight.EXTRA) / (11 * rowheight.LEADING)
    assert 8 <= lines <= 12, h  # 30 words of about 27 pt each, three to a 96 pt line
    assert h[2] > h[1] * 0.5 and h[2] > 40  # East Asian text breaks between characters
