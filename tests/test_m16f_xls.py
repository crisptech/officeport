"""Excel 97-2003 workbooks (.xls): officeport.sheet.xls, written from [MS-XLS] (M16 16f)."""

from __future__ import annotations

import pytest
from xlsmake import XlsMake, colinfo, font, formula_string, label, number, rec, xf

import officeport
from officeport.errors import OfficeportError
from officeport.fonts import FontBook
from officeport.sheet import pages, xls


def book(tmp_path, m: XlsMake, name: str = "b.xls"):
    p = tmp_path / name
    m.write(p)
    return xls.read(p)


def test_cells_keep_their_values_and_a_formula_its_cached_text(tmp_path):
    m = XlsMake()
    m.sheet("Data", [label(0, 0, m.s("Region")), number(1, 1, 2.5), *formula_string(2, 0, "made by a formula")])
    s = book(tmp_path, m).sheets[0]
    assert s.name == "Data"
    assert s.cell(0, 0).value == "Region"
    assert s.cell(1, 1).value == 2.5
    assert s.cell(2, 0).value == "made by a formula"


def test_the_usual_height_of_a_row(tmp_path):
    m = XlsMake()
    m.sheet("S", [rec(0x0225, b"\0\0" + (255).to_bytes(2, "little")), label(0, 0, m.s("x"))])
    assert book(tmp_path, m).sheets[0].usual_height == 12.75


def test_a_shared_string_cut_by_a_continue_record_reads_its_flag_again(tmp_path):
    m = XlsMake()
    i = m.s("Emission factors")
    m.sst_split = 8 + 3 + 5  # the counts, the string's header, then 5 characters
    m.sheet("S", [label(0, 0, i)])
    assert book(tmp_path, m).sheets[0].cell(0, 0).value == "Emission factors"


def test_a_print_area_written_twice_counts_once(tmp_path):
    m = XlsMake()
    m.sheet("S", [label(r, 0, m.s(f"row {r}")) for r in range(4)])
    m.print_area(0, 0, 3, 0, 0)
    m.print_area(0, 0, 3, 0, 0)
    wb = book(tmp_path, m)
    assert [(n.name, n.formula) for n in wb.names] == [("_xlnm.Print_Area", "S!$A$1:$A$4")]
    out = officeport.convert(tmp_path / "b.xls", tmp_path / "b.pdf")
    assert out["pages"] == 1


def test_the_default_cell_format_is_style_0(tmp_path):
    m = XlsMake()
    m.fonts = [font("Arial", 10)] * 4 + [font("Arial", 10, bold=True)]
    m.xfs[15] = xf(ifnt=0)
    m.xfs.append(xf(ifnt=5))  # 16: bold
    m.sheet("S", [label(0, 0, m.s("plain")), label(0, 1, m.s("bold"), ixfe=16)])
    wb = book(tmp_path, m)
    s = wb.sheets[0]
    assert wb.styles[0].font.name == "Arial" and wb.styles[0].font.size == 10
    assert s.cell(0, 0).style == 0
    assert wb.styles[s.cell(0, 1).style].font.bold


def test_column_widths_are_counted_in_excel_units_as_for_xlsx(tmp_path):
    m = XlsMake()
    m.sheet("S", [colinfo(0, 0, 30 * 256), colinfo(1, 1, 9 * 256), label(0, 0, m.s("a")), label(0, 1, m.s("b"))])
    wb = book(tmp_path, m)
    s = wb.sheets[0]
    fonts = FontBook()
    as_xls = pages.Pages(wb, fonts, "xls").geometry(s, 2, 2)
    as_xlsx = pages.Pages(wb, fonts, "xlsx").geometry(s, 2, 2)
    assert [as_xls.col_w(c) for c in range(3)] == [as_xlsx.col_w(c) for c in range(3)]


def test_a_solid_fill_in_the_system_colour_is_no_fill(tmp_path):
    m = XlsMake()
    m.xfs.append(xf(fls=1, fore=64))  # 16: solid, the system foreground
    m.xfs.append(xf(fls=1, fore=10))  # 17: solid red
    m.sheet("S", [label(0, 0, m.s("x"), ixfe=16), label(0, 1, m.s("y"), ixfe=17)])
    wb = book(tmp_path, m)
    s = wb.sheets[0]
    assert wb.styles[s.cell(0, 0).style].fill is None
    assert wb.styles[s.cell(0, 1).style].fill.fg == "FF0000"


def test_an_encrypted_workbook_is_refused_with_a_reason(tmp_path):
    m = XlsMake()
    m.encrypted = True
    m.sheet("S", [])
    with pytest.raises(OfficeportError, match="encrypted"):
        book(tmp_path, m)


def test_excel_95_and_other_streams_are_refused(tmp_path):
    m = XlsMake()
    m.sheet("S", [])
    m.write(tmp_path / "old.xls", stream="Book")
    with pytest.raises(OfficeportError, match="Excel 5.0/95"):
        xls.read(tmp_path / "old.xls")
    m.write(tmp_path / "other.xls", stream="Other")
    with pytest.raises(OfficeportError, match="no Workbook stream"):
        xls.read(tmp_path / "other.xls")


def test_damaged_records_raise_an_error_not_a_crash(tmp_path):
    m = XlsMake()
    m.sheet("S", [rec(0x0203, b"\0\0\0\0\x0f\0")])  # a NUMBER with no number
    s = book(tmp_path, m).sheets[0]
    assert s.cell(0, 0) is None or s.cell(0, 0).value is None
    m = XlsMake()
    m.sheet("S", [label(4, 0xFFFF, 0)])  # a column past the end of any sheet
    m.s("x")
    with pytest.raises(OfficeportError, match="damaged"):
        book(tmp_path, m)
    (tmp_path / "cut.xls").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100)
    with pytest.raises(OfficeportError):
        xls.read(tmp_path / "cut.xls")


def test_convert_lays_an_xls_out_as_a_pdf(tmp_path):
    m = XlsMake()
    m.sheet("S", [label(r, 0, m.s(f"line {r}")) for r in range(10)])
    m.write(tmp_path / "b.xls")
    out = officeport.convert(tmp_path / "b.xls", tmp_path / "b.pdf")
    assert out["pages"] == 1
    assert (tmp_path / "b.pdf").read_bytes()[:5] == b"%PDF-"
