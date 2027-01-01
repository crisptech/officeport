"""Grouped rows and columns, tab colours and a workbook whose sheets are locked in place, between SpreadsheetML,
OpenDocument and the binary format. What LibreOffice makes of the same groups was the measure of the .ods form."""

from __future__ import annotations

import re
import struct
import zipfile

import openpyxl
import pytest
import xlsbmake
from test_ods_print_settings import ods, row, table, text
from xlsbkit import insert
from xlsmake import XlsMake, colinfo, label, rec
from xlsxcheck import check

from officeport import sheet
from officeport.sheet import outline, protection
from officeport.sheet.model import Cell, Name, Outline, Sheet, Workbook


def grouped() -> Workbook:
    s = Sheet("T", tab_color="FF8000")
    for r in range(20):
        for c in range(10):
            s.set(r, c, Cell(r * c, "n"))
    s.row_outline = Outline([(2, 3, 1), (4, 5, 2), (6, 7, 1), (11, 13, 1), (14, 15, 3)], {6, 16})
    s.row_hidden = {4, 5, 11}
    s.col_outline = Outline([(1, 3, 1), (5, 6, 1)], {7})
    s.col_hidden = {5, 6}
    return Workbook([s, Sheet("U", rows={0: {0: Cell(1, "n")}})])


def body(path) -> str:
    x = zipfile.ZipFile(path).read("content.xml").decode()
    t = re.search(r"<table:table .*?</table:table>", x, re.DOTALL)[0]
    t = re.sub(r"<table:(covered-)?table-cell.*?(/>|</table:table-cell>)", "", t)
    return re.sub(r' table:(style-name|default-cell-style-name)="\w+"', "", t).replace("table:", "").replace("></table-row>", "/>")


def test_groups_and_tab_colours_stay_in_xlsx(tmp_path):
    wb = grouped()
    wb.locked = True
    wb.sheets[0].row_outline.before = wb.sheets[0].col_outline.before = True
    sheet.write(wb, tmp_path / "a.xlsx")
    assert check(tmp_path / "a.xlsx") == []
    x = zipfile.ZipFile(tmp_path / "a.xlsx").read("xl/worksheets/sheet1.xml").decode()
    assert '<sheetPr><tabColor rgb="FFFF8000"/><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr>' in x
    assert ' outlineLevelRow="3" outlineLevelCol="1"' in x
    back = sheet.read(tmp_path / "a.xlsx")
    s, was = back.sheets[0], wb.sheets[0]
    assert (s.tab_color, s.row_outline, s.col_outline, s.row_hidden, s.col_hidden) == \
        (was.tab_color, was.row_outline, was.col_outline, was.row_hidden, was.col_hidden)
    assert (back.sheets[1].tab_color, back.sheets[1].row_outline, back.locked, back.lost) == (None, Outline(), True, {})


def test_groups_are_nested_in_ods_and_cut_the_header_rows(tmp_path):
    wb = grouped()
    wb.names = [Name("_xlnm.Print_Titles", "T!$A:$B,T!$2:$4", 0)]
    sheet.write(wb, tmp_path / "a.ods")
    t = body(tmp_path / "a.ods")
    r, h = "<table-row/>", '<table-row visibility="collapse"/>'
    assert t[t.index("<table-row"):t.index("</table>")] == (
        f"{r}<table-header-rows>{r}</table-header-rows><table-row-group><table-header-rows>{r}{r}</table-header-rows>"
        f'<table-row-group display="false">{h}{h}</table-row-group>{r}{r}</table-row-group>{r}{r}{r}'
        f'<table-row-group display="false">{h}{r}{r}<table-row-group><table-row-group>{r}{r}</table-row-group></table-row-group></table-row-group>{r}{r}{r}{r}')
    c = "<table-column/>"
    assert t[t.index("<table-header-columns"):t.index("<table-row")] == (
        f"<table-header-columns>{c}</table-header-columns><table-column-group><table-header-columns>{c}</table-header-columns>"
        f'<table-column number-columns-repeated="2"/></table-column-group>{c}<table-column-group display="false">'
        f'<table-column number-columns-repeated="2" visibility="collapse"/></table-column-group><table-column number-columns-repeated="3"/>')
    back = sheet.read(tmp_path / "a.ods").sheets[0]
    was = wb.sheets[0]
    assert (back.tab_color, back.row_outline, back.col_outline, back.col_hidden) == (was.tab_color, was.row_outline, was.col_outline, was.col_hidden)
    assert back.row_hidden == {4, 5, *range(11, 16)}  # all of a closed group
    assert not wb.lost


def test_a_group_closed_from_above_is_closed_in_ods_and_the_side_named(tmp_path):
    wb = grouped()
    s = wb.sheets[0]
    s.row_outline = Outline([(4, 5, 1)], {3}, before=True)
    sheet.write(wb, tmp_path / "a.ods")
    assert '<table-row-group display="false">' in body(tmp_path / "a.ods")
    assert wb.lost == {outline.SIDE: 1}
    s.row_outline = Outline([(4, 5, 1)], {4})  # no flag of its own beside it: open, its rows hidden by hand
    sheet.write(wb, tmp_path / "b.ods")
    assert "<table-row-group>" in body(tmp_path / "b.ods")
    s.row_outline = Outline([(4, 5, 1), (6, 7, 2), (8, 9, 1)], {10})  # the outer one alone
    s.row_hidden = set(range(4, 10))
    sheet.write(wb, tmp_path / "c.ods")
    assert re.findall(r"<table-row-group[^>]*>", body(tmp_path / "c.ods")) == ['<table-row-group display="false">', "<table-row-group>"]


def test_groups_past_the_cells_are_written(tmp_path):
    wb = grouped()
    wb.sheets[1].row_outline.runs = [(3, 4, 1)]
    wb.sheets[1].col_outline.runs = [(3, 4, 2)]
    wb.sheets[1].row_outline.closed = {40}
    for name in ("a.ods", "a.xlsx"):
        sheet.write(wb, tmp_path / name)
        back = sheet.read(tmp_path / name).sheets[1]
        assert (back.row_outline.runs, back.col_outline.runs) == ([(3, 4, 1)], [(3, 4, 2)])
    assert back.row_outline.closed == {40}


def test_a_gap_after_the_header_rows_is_not_in_them(tmp_path):
    s = Sheet("T", rows={r: {0: Cell("x", "s")} for r in (0, 30)})
    wb = Workbook([s], names=[Name("_xlnm.Print_Titles", "T!$1:$2", 0)])
    sheet.write(wb, tmp_path / "a.ods")
    assert body(tmp_path / "a.ods").endswith('<table-header-rows><table-row/><table-row/></table-header-rows><table-row number-rows-repeated="28"/><table-row/></table>')


def test_a_group_shown_as_closed_hides_its_rows(tmp_path):
    rows = ('<table:table-column/><table:table-column-group table:display="false"><table:table-column table:number-columns-repeated="2"/></table:table-column-group>'
            + row(text("a")) + '<table:table-row-group table:display="false">' + row(text("b"), ' table:number-rows-repeated="3"')
            + "</table:table-row-group>" + row(text("c")))
    s = sheet.read(ods(tmp_path / "a.ods", table("T", rows))).sheets[0]
    assert (s.row_hidden, s.row_outline.runs, s.row_outline.closed) == ({1, 2, 3}, [(1, 3, 1)], {4})
    assert (s.col_hidden, s.col_outline) == ({1, 2}, Outline([(1, 2, 1)], {3}))


def test_a_huge_group_does_not_become_a_row_each_without_end(tmp_path, monkeypatch):
    rows = "<table:table-row-group>" + row(text("a")) + row("", ' table:number-rows-repeated="1048575"') + "</table:table-row-group>"
    wb = sheet.read(ods(tmp_path / "a.ods", table("T", rows)))
    assert wb.sheets[0].row_outline.runs == [(0, 1048575, 1)]
    sheet.write(wb, tmp_path / "b.ods")
    assert sheet.read(tmp_path / "b.ods").sheets[0].row_outline.runs == [(0, 1048575, 1)]
    monkeypatch.setattr(outline, "MOST", 1000)
    sheet.write(wb, tmp_path / "b.xlsx")
    assert wb.lost[outline.MANY] == 1


@pytest.mark.parametrize("deep", [8, 3000])
def test_more_levels_than_excel_s_seven(tmp_path, deep):
    rows = "<table:table-row-group>" * deep + row(text("a")) + "</table:table-row-group>" * deep + row(text("b"))
    s = sheet.read(ods(tmp_path / "a.ods", table("T", rows))).sheets[0]
    assert s.row_outline.runs == [(0, 0, 7)]


def test_runs_out_of_order_are_left_out():
    o = Outline()
    for run in ((5, 6, 1), (7, 7, 1), (3, 4, 1), (7, 9, 2), (8, 8, 0), (9, 9, 2), (10, 11, -1)):
        outline.add(o, *run)
    assert o.runs[:2] == [(5, 7, 1), (9, 9, 2)]


def rowrec(r: int, flags: int) -> bytes:
    return rec(0x0208, struct.pack("<8H", r, 0, 1, 255, 0, 0, flags, 0x0F))


def tab(icv: int) -> bytes:
    return rec(0x0862, struct.pack("<HHQII", 0x0862, 0, 0, 0x14, icv))


def test_groups_colours_and_protection_of_xls(tmp_path):
    col = colinfo(1, 2, 2048)
    col = col[:-4] + struct.pack("<H", 0x0201) + col[-2:]
    cells = [label(0, 0, 0), rowrec(1, 0x01), rowrec(2, 0x02 | 0x20), rowrec(3, 0x10), col, rec(0x0081, struct.pack("<H", 0x04C1 & ~0x80)), tab(10)]
    x = XlsMake()
    x.s("x")
    x.sheet("T", cells)
    x.write(tmp_path / "a.xls")
    wb = sheet.read(tmp_path / "a.xls")
    s = wb.sheets[0]
    assert (s.row_outline, s.col_outline) == (Outline([(1, 1, 1), (2, 2, 2)], {3}), Outline([(1, 2, 2)], set(), True))
    assert (s.row_hidden, s.col_hidden, s.tab_color, wb.locked) == ({2}, {1, 2}, "FF0000", False)
    x.more = [rec(0x0012, b"\1\0"), rec(0x0013, b"\x34\x12")]
    x.sheets[0] = ("T", [*cells[:-1], tab(0x7F)])
    x.write(tmp_path / "a.xls")
    wb = sheet.read(tmp_path / "a.xls")
    assert (wb.locked, wb.lost[protection.BOOK], wb.sheets[0].tab_color) == (True, 1, None)


def test_the_exact_tab_colour_of_xls_counts_over_the_palette_s_nearest(tmp_path):
    x = XlsMake()
    x.s("x")
    x.sheet("T", [label(0, 0, 0), rec(0x0862, struct.pack("<HHQIII", 0x0862, 0, 0, 0x28, 10, 0) + struct.pack("<I", 2) + b"\x33\x66\x99\xff" + b"\0" * 8)])
    x.write(tmp_path / "a.xls")
    assert sheet.read(tmp_path / "a.xls").sheets[0].tab_color == "336699"


def test_a_locked_workbook_stays_locked_without_its_password(tmp_path):
    wb = grouped()
    wb.locked = True
    sheet.write(wb, tmp_path / "a.ods")
    assert sheet.read(tmp_path / "a.ods").locked
    sheet.write(wb, tmp_path / "a.xlsx")
    with zipfile.ZipFile(tmp_path / "a.xlsx") as z, zipfile.ZipFile(tmp_path / "b.xlsx", "w") as out:
        for n in z.namelist():
            out.writestr(n, z.read(n).replace(b"<workbookProtection ", b'<workbookProtection workbookPassword="CC1A" '))
    back = sheet.read(tmp_path / "b.xlsx")
    assert (back.locked, back.lost) == (True, {protection.BOOK: 1})


def test_groups_colours_and_the_lock_of_xlsb(tmp_path):
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "T"
    for r in range(1, 12):
        for c in range(1, 9):
            ws.cell(r, c, r * c)
    ws.sheet_properties.tabColor = "336699"
    ws.row_dimensions.group(3, 5, outline_level=1)
    ws.row_dimensions.group(6, 7, outline_level=2, hidden=True)
    ws.row_dimensions[8].collapsed = True
    ws.column_dimensions.group("B", "C", outline_level=1, hidden=True)
    ws.column_dimensions["D"].collapsed = True
    xlsbmake.write(book, tmp_path / "a.xlsb")
    wb = sheet.read(tmp_path / "a.xlsb")
    s = wb.sheets[0]
    assert (s.row_outline, s.col_outline) == (Outline([(2, 4, 1), (5, 6, 2)], {7}), Outline([(1, 2, 1)], {3}))
    assert (s.row_hidden, s.col_hidden, s.tab_color, wb.locked, wb.lost) == ({5, 6}, {1, 2}, "336699", False, {})
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.tabColor = None
    book.security = openpyxl.workbook.protection.WorkbookProtection(lockStructure=True)
    xlsbmake.write(book, tmp_path / "b.xlsb")
    wb = sheet.read(tmp_path / "b.xlsb")
    s = wb.sheets[0]
    assert (s.row_outline.before, s.col_outline.before, s.tab_color, wb.locked, wb.lost) == (True, False, None, True, {})


@pytest.mark.parametrize(("data", "locked", "noted"), [
    ((534, struct.pack("<HHH", 0x1234, 0, 1)), True, 1), ((534, struct.pack("<HHH", 0, 0, 2)), False, 0),
    ((677, struct.pack("<IIH", 100000, 0, 1) + b"\0" * 12), True, 1)])
def test_the_password_of_a_locked_xlsb_is_named(tmp_path, data, locked, noted):
    book = openpyxl.Workbook()
    xlsbmake.write(book, tmp_path / "a.xlsb")
    with zipfile.ZipFile(tmp_path / "a.xlsb") as z, zipfile.ZipFile(tmp_path / "b.xlsb", "w") as out:
        for n in z.namelist():
            part = z.read(n)
            out.writestr(n, insert(part, (xlsbmake.R["BEGIN_BOOK_VIEWS"],), xlsbmake.record(*data)) if n == "xl/workbook.bin" else part)
    wb = sheet.read(tmp_path / "b.xlsb")
    assert (wb.locked, wb.lost[protection.BOOK]) == (locked, noted)
