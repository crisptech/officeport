"""The rules formulas are worked out by: said in every .ods, whose own defaults are not Excel's; circular formulas and
"precision as displayed" kept between the formats; an .ods with rules Excel has not named in the report."""

from __future__ import annotations

import re
import struct
import zipfile

import openpyxl
import pytest
import xlsbmake
from test_ods_print_settings import ods, row, table, text
from xlsbkit import walk
from xlsmake import XlsMake, label, rec

from officeport import sheet
from officeport.sheet import calc
from officeport.sheet.model import Cell, Sheet, Workbook


def book(**more) -> Workbook:
    return Workbook([Sheet("T", rows={0: {0: Cell(1, "n")}})], **more)


def settings(path) -> str:
    return re.search(r"<table:calculation-settings.*?(?:/>|</table:calculation-settings>)", zipfile.ZipFile(path).read("content.xml").decode())[0]


def test_an_ods_says_excel_s_rules(tmp_path):
    sheet.write(book(), tmp_path / "a.ods")
    said = settings(tmp_path / "a.ods")
    for name, value in (("case-sensitive", "false"), ("use-regular-expressions", "false"), ("use-wildcards", "true"), ("automatic-find-labels", "false")):
        assert f' table:{name}="{value}"' in said
    assert "precision-as-shown" not in said
    x = zipfile.ZipFile(tmp_path / "a.ods").read("content.xml").decode()
    assert "<office:spreadsheet><table:calculation-settings" in x
    sheet.write(book(date1904=True), tmp_path / "b.ods")
    x = zipfile.ZipFile(tmp_path / "b.ods").read("content.xml").decode()
    assert '<table:null-date table:date-value="1904-01-01"/></table:calculation-settings>' in x


@pytest.mark.parametrize("ext", ["ods", "xlsx"])
def test_circles_and_shown_precision_are_kept(tmp_path, ext):
    sheet.write(book(circles=(50, 0.01), as_shown=True), tmp_path / f"a.{ext}")
    back = sheet.read(tmp_path / f"a.{ext}")
    assert (back.circles, back.as_shown, back.lost) == ((50, 0.01), True, {})
    sheet.write(book(), tmp_path / f"b.{ext}")
    back = sheet.read(tmp_path / f"b.{ext}")
    assert (back.circles, back.as_shown) == (None, False)


def test_an_xlsx_that_says_only_iterate_has_excel_s_numbers(tmp_path):
    wb = openpyxl.Workbook()
    wb.calculation.iterate = True
    wb.save(tmp_path / "a.xlsx")
    data = {n: zipfile.ZipFile(tmp_path / "a.xlsx").read(n) for n in zipfile.ZipFile(tmp_path / "a.xlsx").namelist()}
    with zipfile.ZipFile(tmp_path / "b.xlsx", "w") as z:
        for n, x in data.items():
            z.writestr(n, re.sub(rb"<calcPr[^>]*>", b'<calcPr iterate="1"/>', x))
    assert sheet.read(tmp_path / "b.xlsx").circles == (100, 0.001)


def test_circles_and_precision_of_xls(tmp_path):
    x = XlsMake()
    x.s("x")
    x.more = [rec(0x000E, b"\0\0")]
    x.sheet("T", [rec(0x000C, struct.pack("<H", 7)), rec(0x0010, struct.pack("<d", 0.5)), rec(0x0011, b"\1\0"), label(0, 0, 0)])
    x.write(tmp_path / "a.xls")
    wb = sheet.read(tmp_path / "a.xls")
    assert (wb.circles, wb.as_shown) == ((7, 0.5), True)
    x.more = [rec(0x000E, b"\1\0")]
    x.sheets[0] = ("T", [rec(0x000C, struct.pack("<H", 7)), rec(0x0011, b"\0\0"), label(0, 0, 0)])
    x.write(tmp_path / "a.xls")
    wb = sheet.read(tmp_path / "a.xls")
    assert (wb.circles, wb.as_shown) == (None, False)


@pytest.mark.parametrize(("flags", "circles", "shown"), [(0x0A, None, False), (0x0E, (9, 0.25), False), (0x02, None, True)])
def test_circles_and_precision_of_xlsb(tmp_path, flags, circles, shown):
    xlsbmake.write(openpyxl.Workbook(), tmp_path / "a.xlsb")
    with zipfile.ZipFile(tmp_path / "a.xlsb") as z, zipfile.ZipFile(tmp_path / "b.xlsb", "w") as out:
        for n in z.namelist():
            part = z.read(n)
            if n == "xl/workbook.bin":
                at, end = next((a, b) for a, b, t in walk(part) if t == 157)
                part = part[:at] + xlsbmake.record(157, struct.pack("<IIIdiH", 191029, 1, 9, 0.25, 1, flags)) + part[end:]
            out.writestr(n, part)
    wb = sheet.read(tmp_path / "b.xlsb")
    assert (wb.circles, wb.as_shown) == (circles, shown)


FORMULAS = "".join(f'<table:table-cell table:formula="of:={f}" office:value-type="float" office:value="1"/>' for f in (
    "[.A1]&gt;1", "COUNTIF([.A1:.A9];&quot;a.*&quot;)", "IF([.A1]=&quot;x&quot;;1;0)", "SUM([.A1:.A2])"))


@pytest.mark.parametrize(("said", "lost"), [
    ("", {}), (' table:use-regular-expressions="true"', {calc.PATTERNS: 1}),
    (' table:use-regular-expressions="true" table:use-wildcards="true"', {}),
    (' table:search-criteria-must-apply-to-whole-cell="false"', {calc.PATTERNS: 1}),
    (' table:case-sensitive="true"', {calc.CASE: 1}), (' table:case-sensitive="false" table:use-regular-expressions="false"', {})])
def test_rules_excel_has_not_are_named(tmp_path, said, lost):
    f = ods(tmp_path / "a.ods", f"<table:calculation-settings{said}/>" + table("T", row(text("a") + FORMULAS)))
    assert sheet.read(f).lost == lost


@pytest.mark.parametrize(("inside", "circles"), [
    ('table:status="enable" table:steps="x" table:maximum-difference="nan"', (100, 0.001)), ('table:status="disable" table:steps="5"', None),
    ('table:status="enable" table:steps="999999999" table:maximum-difference="1e400"', (32767, 0.001)), ('table:steps="5"', None),
    ('table:status="enable" table:steps="0" table:maximum-difference="-1"', (1, 0.001))])
def test_circles_that_make_no_sense_have_excel_s_numbers(tmp_path, inside, circles):
    f = ods(tmp_path / "a.ods", f"<table:calculation-settings><table:iteration {inside}/></table:calculation-settings>" + table("T", row(text("a"))))
    assert sheet.read(f).circles == circles
