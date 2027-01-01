"""Rows hidden all the way to the sheet's end: .xlsx, .xlsb and .xls hide every row they don't name, .ods says it of a run"""

from __future__ import annotations

import re
import struct
import zipfile

import openpyxl
import pytest
from xlsmake import XlsMake, number, rec
from xlsxcheck import check

from officeport.sheet import pages, read, write
from officeport.sheet.model import MAX_COLS, MAX_ROWS, Cell, Note, Sheet, Workbook

LAST = MAX_ROWS - 1


def book(rows: int = 5, rest: int | None = 8, hidden=(2,)) -> Workbook:
    s = Sheet("S")
    for r in range(rows):
        s.set(r, 0, Cell(float(r + 1), "n"))
    s.row_hidden, s.rest_hidden = set(hidden), rest
    return Workbook(sheets=[s])


@pytest.mark.parametrize("fmt", ["xlsx", "ods"])
@pytest.mark.parametrize("rest", [None, 5, 8, 2000])
def test_written_and_read(tmp_path, fmt, rest):
    path = tmp_path / f"a.{fmt}"
    write(book(rest=rest), path)
    if fmt == "xlsx":
        assert check(path) == []
    s = read(path).sheets[0]
    assert (s.row_hidden, s.rest_hidden) == ({2}, rest)
    assert [r for r in range(12) if s.hides(r)] == [2] + [r for r in range(12) if rest is not None and r >= rest]
    assert s.hides(LAST) is (rest is not None) and s.extent() == (5, 1)
    assert path.stat().st_size < 20_000


def test_what_lies_in_the_hidden_rows_stays_and_is_hidden(tmp_path):
    for fmt in ("xlsx", "ods"):
        wb = book()
        s = wb.sheets[0]
        s.set(20, 1, Cell(7.0, "n"))
        s.notes[(30, 0)] = Note("far down")
        s.merges.append((40, 0, 41, 1))
        write(wb, tmp_path / f"a.{fmt}")
        back = read(tmp_path / f"a.{fmt}").sheets[0]
        assert back.cell(20, 1).value == 7 and back.notes[(30, 0)].text == "far down" and back.merges == [(40, 0, 41, 1)]
        assert [r for r in (*range(60), LAST) if not back.hides(r)] == [0, 1, 3, 4, 5, 6, 7]


def test_a_merge_across_the_edge(tmp_path):
    wb = book()
    wb.sheets[0].merges.append((6, 0, 12, 0))
    write(wb, tmp_path / "a.ods")
    back = read(tmp_path / "a.ods").sheets[0]
    assert [r for r in range(20) if not back.hides(r)] == [0, 1, 3, 4, 5, 6, 7] and back.merges == [(6, 0, 12, 0)]


def hiding(tmp_path, listed: str):
    """An .xlsx as Excel writes it: zeroHeight, and the rows still shown named."""
    wb = openpyxl.Workbook()
    wb.save(tmp_path / "b.xlsx")
    with zipfile.ZipFile(tmp_path / "b.xlsx") as src, zipfile.ZipFile(tmp_path / "c.xlsx", "w") as out:
        for i in src.infolist():
            data = src.read(i)
            if i.filename == "xl/worksheets/sheet1.xml":
                head, rest = data.decode().split("<sheetFormatPr", 1)
                data = (head + '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/><sheetData>' + listed + "</sheetData>"
                        + re.split(r"<sheetData ?/>|</sheetData>", rest, maxsplit=1)[1]).encode()
            out.writestr(i, data)
    return read(tmp_path / "c.xlsx").sheets[0]


def test_xlsx_rows_that_are_not_named_are_hidden(tmp_path):
    one = '<c r="A1"><v>1</v></c>'
    s = hiding(tmp_path, f'<row r="1">{one}</row><row r="2"/><row r="5"/>')
    assert (s.row_hidden, s.rest_hidden) == ({2, 3}, 5)
    s = hiding(tmp_path, f'<row r="1">{one}</row><row r="2" hidden="1"/><row r="900" hidden="1"/>')  # nothing shown after the first
    assert (s.row_hidden, s.rest_hidden) == (set(), 1)
    s = hiding(tmp_path, "")
    assert (s.row_hidden, s.rest_hidden) == (set(), 0)


def test_xls(tmp_path):
    def row(r: int, flags: int = 0) -> bytes:
        return rec(0x0208, struct.pack("<HHHHHHHH", r, 0, 1, 255, 0, 0, flags | 0x100, 15))

    for zero in (0, 2):
        m = XlsMake()
        m.sheet("S", [rec(0x0225, struct.pack("<HH", zero, 255)), row(0), row(3), row(4, 0x20), number(0, 0, 1.0), number(6, 0, 2.0)])
        m.write(tmp_path / "a.xls")
        s = read(tmp_path / "a.xls").sheets[0]
        assert (s.row_hidden, s.rest_hidden) == (({1, 2, 4, 5}, 7) if zero else ({4}, None))


ODS = ('<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
       'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
       'office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S">{}</table:table></office:spreadsheet>'
       "</office:body></office:document-content>")


def ods(tmp_path, *rows, columns: str = "") -> Sheet:
    """rows: (how many, hidden, a value or None)."""
    said = columns
    for n, hidden, v in rows:
        cell = "<table:table-cell/>" if v is None else f'<table:table-cell office:value-type="float" office:value="{v}"/>'
        said += (f'<table:table-row table:number-rows-repeated="{n}"' + (' table:visibility="collapse"' if hidden else "")
                 + f">{cell}</table:table-row>")
    with zipfile.ZipFile(tmp_path / "a.ods", "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", ODS.format(said))
    return read(tmp_path / "a.ods").sheets[0]


def test_ods_as_libreoffice_writes_it(tmp_path):
    s = ods(tmp_path, (1, False, 1), (LAST - 1, True, None), (1, True, None))  # the last row stands apart
    assert (s.row_hidden, s.rest_hidden) == (set(), 1)
    s = ods(tmp_path, (1, False, 1), (LAST - 1, True, None), (1, False, None))
    assert (s.row_hidden, s.rest_hidden) == (set(), 1)
    s = ods(tmp_path, (1, False, 1), (LAST - 1, False, None), (1, False, None))
    assert (s.row_hidden, s.rest_hidden) == (set(), None)
    s = ods(tmp_path, (1, False, 1), (5000, True, None), (1, False, 2))  # a long run in the middle: it was forgotten
    assert (s.row_hidden, s.rest_hidden) == (set(range(1, 5001)), None)
    s = ods(tmp_path, (1, False, 1), (LAST - 1, True, None), (1, False, 9))  # the very last row holds something
    assert len(s.row_hidden) == LAST - 1 and not s.hides(LAST) and s.rest_hidden is None


def test_ods_columns_hidden_to_the_edge(tmp_path):
    s = ods(tmp_path, (1, False, 1), columns='<table:table-column/><table:table-column table:visibility="collapse" '
            f'table:number-columns-repeated="{MAX_COLS - 1}"/>')
    assert len(s.col_hidden) == MAX_COLS - 1 and 0 not in s.col_hidden


def test_they_take_no_room():
    """Where the pages and the writers of drawings take a row to begin."""
    from officeport.sheet.drawwrite import Line

    geo = pages._Geo({}, {2: 0.0, 4: 30.0}, 50.0, 10.0, 2, 6, 8)
    line = Line({4: 30.0}, {2}, 10.0, MAX_ROWS, 8)
    for at in (geo.row_y, line.start):
        assert [at(r) for r in (0, 3, 5, 8, 9, 5000, LAST)] == [0, 20, 60, 90, 90, 90, 90]
    assert geo.row_h(9) == line.size(9) == 0 and geo.row_h(7) == line.size(7) == 10
    assert geo.printed(1).row_y(LAST) == geo.printed(1).row_y(8) > 0
    assert line.find(85) == (7, 5) and line.find(200) == (7, 120)
    assert Line({}, set(), 10.0, MAX_ROWS).start(5000) == 50_000 == pages._Geo({}, {}, 50.0, 10.0, 2, 6).row_y(5000)
