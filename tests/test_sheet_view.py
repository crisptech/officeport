"""How a sheet is shown (frozen rows and columns, gridlines, zoom, the active sheet), read and written in every format."""

import struct
import zipfile

import openpyxl
import pytest
import xlsbmake
from xlsmake import XlsMake, label, rec

import officeport
from officeport import sheet as sheets
from officeport.sheet import ods, xls, xlsb, xlsx


@pytest.fixture
def source(tmp_path):
    wb = openpyxl.Workbook()
    one, two, three = wb.active, wb.create_sheet("Two"), wb.create_sheet("Three")
    for ws in wb:
        ws["A1"] = "x"
        ws["C9"] = 3
    one.title, one.freeze_panes = "One", "B3"
    two.sheet_view.showGridLines, two.sheet_view.zoomScale = False, 150
    three.freeze_panes, three.sheet_view.zoomScale = "A2", 70
    wb.active = 1
    wb.save(tmp_path / "in.xlsx")
    return tmp_path / "in.xlsx"


SHOWN = [("One", (2, 1), True, 100), ("Two", None, False, 150), ("Three", (1, 0), True, 70)]


def shown(wb) -> list:
    return [(s.name, s.freeze, s.show_grid, s.zoom) for s in wb.sheets]


@pytest.mark.parametrize("ext", ["ods", "xlsx"])
def test_the_view_goes_through_the_file(tmp_path, source, ext):
    officeport.write_workbook(source, tmp_path / f"a.{ext}")
    wb = (ods if ext == "ods" else xlsx).read(tmp_path / f"a.{ext}")
    assert shown(wb) == SHOWN and wb.active == 1
    officeport.write_workbook(tmp_path / f"a.{ext}", tmp_path / "b.xlsx")
    again = openpyxl.load_workbook(tmp_path / "b.xlsx")
    assert [(s.freeze_panes, s.sheet_view.showGridLines, s.sheet_view.zoomScale) for s in again] == [
        ("B3", None, None), (None, False, 150), ("A2", None, 70)]
    assert again.active.title == "Two"


def test_an_ods_with_only_an_active_sheet(tmp_path, source):
    """Other programs may say nothing about a sheet: it is then shown with its gridlines, whole, at 100 %."""
    officeport.write_workbook(source, tmp_path / "a.ods")
    with zipfile.ZipFile(tmp_path / "a.ods") as src, zipfile.ZipFile(tmp_path / "b.ods", "w") as out:
        for n in src.namelist():
            data = src.read(n)
            if n == "settings.xml":
                start, end = data.index(b"<config:config-item-map-named"), data.index(b"</config:config-item-map-named>")
                data = data[:start] + data[end + len(b"</config:config-item-map-named>"):]
            out.writestr(n, data)
    wb = ods.read(tmp_path / "b.ods")
    assert wb.active == 1 and shown(wb) == [(n, None, True, 100) for n in ("One", "Two", "Three")]


@pytest.mark.parametrize(("typ", "value", "zoom"), [("0", "85", 85), ("0", "5", 100), ("0", "999", 100), ("0", "x", 100), ("1", "85", 100)])
def test_an_ods_zoom_that_is_no_zoom(tmp_path, source, typ, value, zoom):
    """ZoomType 0 is a percentage; the others fit the window and have no lasting number."""
    officeport.write_workbook(source, tmp_path / "a.ods")
    with zipfile.ZipFile(tmp_path / "a.ods") as src, zipfile.ZipFile(tmp_path / "b.ods", "w") as out:
        for n in src.namelist():
            data = src.read(n)
            if n == "settings.xml":
                data = data.replace(b'"ZoomType" config:type="short">0<', b'"ZoomType" config:type="short">%s<' % typ.encode()) \
                    .replace(b">150<", b">%s<" % value.encode())
            out.writestr(n, data)
    assert ods.read(tmp_path / "b.ods").sheets[1].zoom == zoom


def test_the_page_break_preview_has_a_zoom_of_its_own(tmp_path):
    wb = openpyxl.Workbook()
    view = wb.active.sheet_view
    view.view, view.zoomScale, view.zoomScaleNormal = "pageBreakPreview", 60, 125
    wb.save(tmp_path / "a.xlsx")
    assert xlsx.read(tmp_path / "a.xlsx").sheets[0].zoom == 125


@pytest.mark.parametrize(("view", "now", "normal", "zoom"), [(0, 150, 0, 150), (1, 60, 125, 125), (1, 60, 0, 100), (0, 5, 0, 100), (0, 900, 0, 100)])
def test_an_xlsb_view(tmp_path, view, now, normal, zoom):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    xlsbmake.write(wb, tmp_path / "a.xlsb")
    old = struct.pack("<HIIIBBHHHHHI", 0x35C, 0, 0, 0, 64, 0, 0, 100, 0, 0, 0, 0)
    new = struct.pack("<HIIIBBHHHHHI", 0x35C & ~4, view, 0, 0, 64, 0, 0, now, normal, 0, 0, 0)
    with zipfile.ZipFile(tmp_path / "a.xlsb") as src, zipfile.ZipFile(tmp_path / "b.xlsb", "w") as out:
        for n in src.namelist():
            data = src.read(n)
            if n.endswith("sheet1.bin"):
                assert data.count(old) == 1
                data = data.replace(old, new)
            out.writestr(n, data)
    s = xlsb.read(tmp_path / "b.xlsb").sheets[0]
    assert (s.zoom, s.show_grid) == (zoom, False)


@pytest.mark.parametrize(("flags", "fraction", "normal", "zoom"), [(0x02, (3, 2), 0, 150), (0x802, (3, 5), 125, 125), (0x02, (1, 0), 0, 100),
                                                                   (0x02, (9, 1), 0, 100), (0x802, (3, 5), 0, 100)])
def test_an_xls_view(tmp_path, flags, fraction, normal, zoom):
    m = XlsMake()
    window = struct.pack("<HHHIHHI", flags, 0, 0, 64, 60 if flags & 0x800 else 0, normal, 0)
    m.sheet("One", [label(0, 0, m.s("x")), rec(0x023E, window), rec(0x00A0, struct.pack("<HH", *fraction))])
    m.write(tmp_path / "a.xls")
    assert xls.read(tmp_path / "a.xls").sheets[0].zoom == zoom


def test_a_sheet_at_100_per_cent_is_written_as_before(tmp_path, source):
    officeport.write_workbook(source, tmp_path / "a.xlsx")
    text = zipfile.ZipFile(tmp_path / "a.xlsx").read("xl/worksheets/sheet1.xml").decode()
    assert "zoomScale" not in text and sheets.Sheet("x").zoom == 100
