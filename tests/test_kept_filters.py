"""AutoFilter ranges, their plain criteria and the sort state are read from .xlsx, .xls and .ods and written to .xlsx and .ods."""

from __future__ import annotations

import struct
import zipfile

import openpyxl
import pytest
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn, Filters, SortCondition, SortState, Top10
from test_kept_notes import rewrite
from test_m16f_xls import book
from xlsmake import XlsMake, label, rec
from xlsxcheck import check

import officeport
from officeport.sheet import filters, ods
from officeport.sheet.model import AutoFilter, Sort
from officeport.sheet.model import FilterColumn as Col


def custom(*pairs, both=False):
    return CustomFilters(_and=both, customFilter=[CustomFilter(operator=o, val=v) for o, v in pairs])


COLUMNS = [
    FilterColumn(colId=0, filters=Filters(filter=["n2", 'a "<b>" & c'], blank=True)),
    FilterColumn(colId=1, customFilters=custom(("greaterThan", "1"), ("lessThanOrEqual", "9.5"), both=True)),
    FilterColumn(colId=2, customFilters=custom(("lessThan", "4"), ("greaterThanOrEqual", "8"))),
    FilterColumn(colId=3, top10=Top10(top=False, percent=True, val=25)),
    FilterColumn(colId=4, customFilters=custom(("equal", "*ab*"), ("notEqual", "cd*"), both=True)),
    FilterColumn(colId=5, customFilters=custom(("equal", "*z"), ("notEqual", " "), both=True)),
    FilterColumn(colId=6, filters=Filters(blank=True)),
    FilterColumn(colId=7, customFilters=custom(("notEqual", "n3"))),
    FilterColumn(colId=8, top10=Top10(top=True, percent=False, val=3)),
]
MODEL = [
    Col(0, ("n2", 'a "<b>" & c'), True),
    Col(1, custom=(("greaterThan", "1"), ("lessThanOrEqual", "9.5")), both=True),
    Col(2, custom=(("lessThan", "4"), ("greaterThanOrEqual", "8"))),
    Col(3, top=(False, True, 25.0)),
    Col(4, custom=(("equal", "*ab*"), ("notEqual", "cd*")), both=True),
    Col(5, custom=(("equal", "*z"), ("notEqual", " ")), both=True),
    Col(6, blank=True),
    Col(7, custom=(("notEqual", "n3"),)),
    Col(8, top=(True, False, 3.0)),
]


def source(tmp_path, filtered=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "My data"
    for r in range(1, 6):
        ws.append([f"n{r}", r, r * 2, "x"])
    ws.row_dimensions[3].hidden = True
    second = wb.create_sheet("Two")
    second["A1"] = 1
    if filtered:
        ws.auto_filter.ref = "A1:I5"
        ws.auto_filter.filterColumn = COLUMNS
        ws.auto_filter.sortState = SortState(ref="A2:I5", caseSensitive=True, sortCondition=[
            SortCondition(ref="B2:B5", descending=True), SortCondition(ref="C2:C5")])
        second.auto_filter.ref = "A1:A1"
    p = tmp_path / "in.xlsx"
    wb.save(p)
    return p


SORT = Sort((1, 0, 4, 8), (((1, 1, 4, 1), True), ((1, 2, 4, 2), False)), True)


def test_read_from_xlsx(tmp_path):
    wb = officeport.sheet.read(source(tmp_path))
    f = wb.sheets[0].autofilter
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    assert f.ref == (0, 0, 4, 8) and f.columns == MODEL and f.sort == SORT
    assert wb.sheets[1].autofilter == AutoFilter((0, 0, 0, 0))
    assert wb.sheets[0].row_hidden == {2}


@pytest.mark.parametrize("kind", ["xlsx", "ods"])
def test_written_and_read_back_the_same(tmp_path, kind):
    wb = officeport.sheet.read(source(tmp_path))
    out = tmp_path / f"out.{kind}"
    officeport.sheet.write(wb, out)
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    back = officeport.sheet.read(out)
    assert not back.lost
    f = back.sheets[0].autofilter
    assert f.ref == (0, 0, 4, 8) and f.columns == MODEL and f.sort == SORT
    assert back.sheets[1].autofilter == AutoFilter((0, 0, 0, 0))
    assert back.sheets[0].row_hidden == {2}
    if kind == "xlsx":
        assert check(out) == []
        other = openpyxl.load_workbook(out)
        got = other["My data"].auto_filter
        assert got.ref == "A1:I5" and len(got.filterColumn) == 9 and got.filterColumn[0].filters.filter == ["n2", 'a "<b>" & c']
        with zipfile.ZipFile(out) as z:
            names = z.read("xl/workbook.xml").decode()
        assert names.count("_xlnm._FilterDatabase") == 2
        assert "'My data'!$A$1:$I$5</definedName>" in names
    else:
        with zipfile.ZipFile(out) as z:
            content = z.read("content.xml").decode()
        assert "_xlnm._FilterDatabase" not in content
        assert "table:target-range-address=\"'My data'.A1:'My data'.I5\"" in content
        assert 'table:operator="contains" table:value="ab"' in content and 'table:operator="does-not-begin-with" table:value="cd"' in content
        assert 'table:operator="ends-with" table:value="z"' in content and 'table:operator="!empty"' in content
        assert 'table:operator="bottom percent" table:value="25" table:data-type="number"' in content


def test_a_name_the_file_already_has_is_not_written_twice(tmp_path):
    wb = officeport.sheet.read(source(tmp_path))
    officeport.sheet.write(wb, tmp_path / "a.xlsx")
    again = officeport.sheet.read(tmp_path / "a.xlsx")
    officeport.sheet.write(again, tmp_path / "b.xlsx")
    with zipfile.ZipFile(tmp_path / "b.xlsx") as z:
        assert z.read("xl/workbook.xml").decode().count("_xlnm._FilterDatabase") == 2


def test_without_any_nothing_is_written_or_named(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, filtered=False))
    for name in ("out.xlsx", "out.ods", "out.csv"):
        officeport.sheet.write(wb, tmp_path / name)
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        text = z.read("xl/worksheets/sheet1.xml").decode() + z.read("xl/workbook.xml").decode()
    assert "autoFilter" not in text and "sortState" not in text and "_Filter" not in text
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        assert "database-range" not in z.read("content.xml").decode()


def test_pages_and_csv_name_them(tmp_path):
    p = source(tmp_path)
    assert officeport.convert(p, tmp_path / "o.pdf")["unsupported"]["Filters left out"] == 2
    assert officeport.write_workbook(p, tmp_path / "o.csv")["not_written"]["Filters left out"] == 2
    assert officeport.write_workbook(p, tmp_path / "o.ods")["not_written"] == {}


def part(tmp_path, body: str):
    src = source(tmp_path, filtered=False)
    with zipfile.ZipFile(src) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    return officeport.sheet.read(rewrite(src, tmp_path / "p.xlsx", {
        "xl/worksheets/sheet1.xml": sheet.replace("</sheetData>", "</sheetData>" + body).encode()}))


def test_criteria_and_sorts_that_are_not_plain_are_named_and_the_range_kept(tmp_path):
    wb = part(tmp_path, '<autoFilter ref="A1:C5"><filterColumn colId="0"><colorFilter dxfId="0"/></filterColumn>'
              '<filterColumn colId="1"><dynamicFilter type="today"/></filterColumn><filterColumn colId="9"><filters/></filterColumn>'
              '<filterColumn colId="2" hiddenButton="1"><filters><dateGroupItem year="2020" dateTimeGrouping="year"/></filters></filterColumn>'
              '<sortState ref="A2:C5"><sortCondition ref="A2:A5" sortBy="cellColor"/><sortCondition ref="B2:B5" customList="a,b"/></sortState></autoFilter>')
    f = wb.sheets[0].autofilter
    assert f.ref == (0, 0, 4, 2) and f.columns == [Col(2, button=False)]
    assert f.sort.keys == (((1, 1, 4, 1), False),)
    assert wb.lost[filters.CRITERIA] == 4 and wb.lost[filters.SORT_BY] == 2
    officeport.sheet.write(wb, tmp_path / "o.xlsx")
    assert officeport.sheet.read(tmp_path / "o.xlsx").sheets[0].autofilter == f
    officeport.sheet.write(wb, tmp_path / "o.ods")
    assert wb.lost["Hidden filter buttons shown again"] == 1


def test_a_sort_state_of_the_sheets_own(tmp_path):
    wb = part(tmp_path, '<sortState ref="A2:C5"><sortCondition descending="1" ref="C2:C5"/></sortState>')
    want = Sort((1, 0, 4, 2), (((1, 2, 4, 2), True),))
    assert wb.sheets[0].sort == want and wb.sheets[0].autofilter is None
    for name in ("o.xlsx", "o.ods"):
        officeport.sheet.write(wb, tmp_path / name)
        back = officeport.sheet.read(tmp_path / name)
        assert back.sheets[0].sort == want and back.sheets[0].autofilter is None, name
    assert check(tmp_path / "o.xlsx") == []
    wb.sheets[0].autofilter = AutoFilter((0, 0, 4, 2))
    officeport.sheet.write(wb, tmp_path / "o.ods")
    assert wb.lost["A sheet's second sort state left out"] == 1


def test_sorting_from_left_to_right_is_xlsx_only(tmp_path):
    wb = part(tmp_path, '<autoFilter ref="A1:C5"><sortState columnSort="1" ref="A2:C5"><sortCondition ref="A2:C2"/></sortState></autoFilter>')
    officeport.sheet.write(wb, tmp_path / "o.xlsx")
    assert officeport.sheet.read(tmp_path / "o.xlsx").sheets[0].autofilter.sort.across
    officeport.sheet.write(wb, tmp_path / "o.ods")
    assert wb.lost[filters.ACROSS] == 1


# ---- .xls

def doper(vt: int = 0, sign: int = 2, value: bytes = b"") -> bytes:
    return struct.pack("<BB", vt, sign) + value.ljust(8, b"\0")


def string(s: str) -> bytes:
    return b"\0\0\0\0" + bytes([len(s)])


def autofilter(col: int, flags: int, one: bytes = b"", two: bytes = b"", strings=()) -> bytes:
    return rec(0x009E, struct.pack("<HH", col, flags) + (one or doper()) + (two or doper())
               + b"".join(b"\0" + s.encode("latin-1") for s in strings))


def database(sheet: int, r1: int, r2: int, c1: int, c2: int) -> bytes:
    rgce = struct.pack("<BHHHHH", 0x3B, 0, r1, r2, c1, c2)
    return rec(0x0018, struct.pack("<HBBHHH", 0x21, 0, 1, len(rgce), 0, sheet + 1) + b"\0" * 4 + b"\0\x0d" + rgce)


def xls_book(tmp_path, *records, names=None, info=True):
    m = XlsMake()
    m.sheet("Data", [label(0, 0, m.s("x")), *([rec(0x009D, b"\x04\0")] if info else []), *records])
    m.more.extend([database(0, 0, 9, 1, 8)] if names is None else names)
    return book(tmp_path, m)


def test_xls_filters(tmp_path):
    wb = xls_book(
        tmp_path,
        autofilter(0, 1, doper(6, 2, string("ab")), doper(0x0C), ("ab",)),
        autofilter(1, 0, doper(4, 4, struct.pack("<d", 1.5)), doper(2, 3, struct.pack("<I", 9 << 2 | 2))),
        autofilter(2, 1, doper(2, 1, struct.pack("<I", 450 << 2 | 3)), doper(6, 6, string("zz")), ("zz",)),
        autofilter(3, 0x10 | 0x40 | 25 << 7),
        autofilter(4, 0x10 | 0x20 | 3 << 7),
        autofilter(5, 0, doper(6, 5, string("n3")), strings=("n3",)),
        autofilter(6, 0, doper(0x0E)),
        autofilter(7, 0, doper(6, 2, string("*1*")), strings=("*1*",)),
        autofilter(30, 0, doper(0x0C)))
    f = wb.sheets[0].autofilter
    assert not wb.lost and f.ref == (0, 1, 9, 8)
    assert f.columns == [
        Col(0, ("ab",), True),
        Col(1, custom=(("greaterThan", "1.5"), ("lessThanOrEqual", "9")), both=True),
        Col(2, custom=(("lessThan", "4.5"), ("greaterThanOrEqual", "zz"))),
        Col(3, top=(False, True, 25.0)),
        Col(4, top=(True, False, 3.0)),
        Col(5, custom=(("notEqual", "n3"),)),
        Col(6, custom=(("notEqual", " "),)),
        Col(7, custom=(("equal", "*1*"),))]
    officeport.sheet.write(wb, tmp_path / "o.xlsx")
    assert check(tmp_path / "o.xlsx") == []
    assert openpyxl.load_workbook(tmp_path / "o.xlsx")["Data"].auto_filter.ref == "B1:I10"


def test_xls_range_without_filter_and_filter_without_range(tmp_path):
    wb = xls_book(tmp_path, info=False)
    assert wb.sheets[0].autofilter is None and not wb.lost
    wb = xls_book(tmp_path, names=[])
    assert wb.sheets[0].autofilter is None and wb.lost[filters.LEFT_OUT] == 1


def test_xls_what_is_not_read_is_named(tmp_path):
    wb = xls_book(tmp_path, autofilter(0, 0, doper(9, 2)), rec(0x087E, b"\0" * 30), rec(0x009E, b"\0\0"))
    assert wb.sheets[0].autofilter.columns == [] and wb.lost[filters.CRITERIA] == 3


# ---- .ods as others write it

def made(tmp_path, ranges: str):
    p = tmp_path / "h.ods"
    content = ('<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
               'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:spreadsheet>'
               f'<table:table table:name="S"><table:table-row><table:table-cell/></table:table-row></table:table>'
               f"<table:database-ranges>{ranges}</table:database-ranges></office:spreadsheet></office:body></office:document-content>")
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("mimetype", ods.MIME)
        z.writestr("content.xml", content)
    return ods.read(p)


def ranged(body: str, address: str = "S.A1:S.C5", more: str = 'table:display-filter-buttons="true"') -> str:
    return f'<table:database-range table:target-range-address="{address}" {more}>{body}</table:database-range>'


def cond(field: int, op: str, value: str) -> str:
    return f'<table:filter-condition table:field-number="{field}" table:operator="{op}" table:value="{value}"/>'


def test_ods_conditions_side_by_side_and_across_columns(tmp_path):
    wb = made(tmp_path, ranged("<table:filter><table:filter-and>" + cond(0, "&gt;", "1") + cond(0, "&lt;", "5")
                               + cond(2, "=", "a") + "</table:filter-and></table:filter>"))
    assert wb.sheets[0].autofilter.columns == [Col(0, custom=(("greaterThan", "1"), ("lessThan", "5")), both=True), Col(2, ("a",))]
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    wb = made(tmp_path, ranged("<table:filter><table:filter-or>" + cond(0, "=", "1") + cond(1, "=", "5") + "</table:filter-or></table:filter>"))
    assert wb.sheets[0].autofilter.columns == [] and wb.lost[filters.JOINED] == 1
    wb = made(tmp_path, ranged("<table:filter><table:filter-and>" + cond(0, "match", "a.") + cond(7, "=", "x") + "</table:filter-and></table:filter>"))
    assert wb.sheets[0].autofilter.columns == [] and wb.lost[filters.CRITERIA] == 2


def test_ods_ranges_that_are_no_autofilter(tmp_path):
    body = "<table:filter>" + cond(0, "=", "1") + "</table:filter>"
    wb = made(tmp_path, ranged(body, more="") + ranged(body, "Nowhere.A1:Nowhere.B2"))
    assert wb.sheets[0].autofilter is None and wb.lost[filters.LEFT_OUT] == 2
    wb = made(tmp_path, ranged("", more="") + ranged("", "junk"))
    assert wb.sheets[0].autofilter is None and wb.sheets[0].sort is None and not wb.lost
    wb = made(tmp_path, ranged('<table:sort><table:sort-by table:field-number="9"/></table:sort>'))
    assert wb.sheets[0].autofilter.sort.keys == () and wb.lost[filters.SORT_BY] == 1


@pytest.mark.parametrize("kind", ["ods", "xls"])
def test_a_filter_from_a_file_without_the_name_gets_it_in_xlsx(tmp_path, kind):
    if kind == "ods":
        officeport.write_workbook(source(tmp_path), tmp_path / "mid.ods")
        wb = officeport.sheet.read(tmp_path / "mid.ods")
    else:
        wb = xls_book(tmp_path)
    assert not wb.names
    officeport.sheet.write(wb, tmp_path / "o.xlsx")
    names = openpyxl.load_workbook(tmp_path / "o.xlsx").worksheets[0].defined_names
    assert "_xlnm._FilterDatabase" not in names  # openpyxl takes them into auto_filter
    with zipfile.ZipFile(tmp_path / "o.xlsx") as z:
        text = z.read("xl/workbook.xml").decode()
    assert '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">' in text
    assert ("'My data'!$A$1:$I$5" if kind == "ods" else "Data!$B$1:$I$10") in text


def test_ticked_values_with_blanks_stay_one_ods_condition(tmp_path):
    wb = officeport.sheet.read(source(tmp_path))
    wb.sheets[0].autofilter.columns = [Col(0, ("n2",), True), Col(1, ("2", "3"), True), Col(2, blank=True)]
    officeport.sheet.write(wb, tmp_path / "out.ods")
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        content = z.read("content.xml").decode()
    assert "filter-or" not in content
    assert content.count('<table:filter-set-item table:value=""/>') == 2
    assert officeport.sheet.read(tmp_path / "out.ods").sheets[0].autofilter.columns == wb.sheets[0].autofilter.columns


def test_xls_sort_state_is_named(tmp_path):
    assert "Sort states left out" not in xls_book(tmp_path).lost
    assert xls_book(tmp_path, rec(0x0895, bytes(30))).lost["Sort states left out"] == 1
