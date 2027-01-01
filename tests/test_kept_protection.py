"""Sheet protection is read from .xlsx, .xls and .ods and written to .xlsx and .ods; a password only from xlsx to xlsx."""

from __future__ import annotations

import struct
import zipfile

import openpyxl
import pytest
from openpyxl.worksheet.protection import SheetProtection
from test_m16f_xls import book
from xlsmake import XlsMake, label, rec
from xlsxcheck import check

import officeport
from officeport.sheet import ods, protection
from officeport.sheet.model import Drawing, Protection

OPEN = frozenset(("objects", "scenarios", "selectLockedCells", "selectUnlockedCells"))
# what ODF can say
SAID = frozenset(("selectLockedCells", "selectUnlockedCells", "insertColumns", "insertRows", "deleteColumns", "deleteRows"))


def source(tmp_path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, kw in sheets:
        ws = wb.create_sheet(name)
        ws["A1"] = 1
        if kw is not None:
            ws.protection = SheetProtection(**kw)
    p = tmp_path / "in.xlsx"
    wb.save(p)
    return p


SHEETS = [("Some", {"sheet": True, "formatCells": False, "insertRows": False, "sort": False, "selectLockedCells": True}),
          ("Usual", {"sheet": True, "objects": True, "scenarios": True}),
          ("Open", None),
          ("Off", {"sheet": False, "formatCells": False})]
SOME = (OPEN | {"formatCells", "insertRows", "sort"}) - {"selectLockedCells"}
USUAL = frozenset(("selectLockedCells", "selectUnlockedCells"))


def got(wb):
    return [s.protection and s.protection.allowed for s in wb.sheets]


def test_read_and_written_to_xlsx(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, SHEETS))
    assert got(wb) == [SOME, USUAL, None, None]
    assert not wb.lost and not wb.sheets[0].protection.keyed
    out = tmp_path / "out.xlsx"
    officeport.sheet.write(wb, out)
    assert not wb.lost and check(out) == []
    assert got(officeport.sheet.read(out)) == [SOME, USUAL, None, None]
    back = openpyxl.load_workbook(out)
    p = back["Some"].protection
    assert (p.sheet, p.formatCells, p.insertRows, p.sort, p.selectLockedCells, p.deleteRows) == (True, False, False, False, True, True)
    assert back["Usual"].protection.objects and back["Usual"].protection.scenarios
    assert not back["Open"].protection.sheet


def test_a_password_stays_from_xlsx_to_xlsx_and_is_named_elsewhere(tmp_path):
    p = source(tmp_path, [("A", {"sheet": True, "password": "secret"}),
                          ("B", {"sheet": True, "algorithmName": "SHA-512", "hashValue": "aGFzaA==", "saltValue": "c2FsdA==", "spinCount": 100000})])
    wb = officeport.sheet.read(p)
    officeport.sheet.write(wb, tmp_path / "out.xlsx")
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    back = openpyxl.load_workbook(tmp_path / "out.xlsx")
    assert back["A"].protection.password == openpyxl.load_workbook(p)["A"].protection.password
    b = back["B"].protection
    assert (b.algorithmName, b.hashValue, b.saltValue, b.spinCount) == ("SHA-512", "aGFzaA==", "c2FsdA==", 100000)
    report = officeport.write_workbook(p, tmp_path / "out.ods")
    assert report["not_written"][protection.PASSWORD] == 2
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        content = z.read("content.xml").decode()
    assert "protection-key" not in content and content.count('table:protected="true"') == 2
    again = officeport.sheet.read(tmp_path / "out.ods")
    assert all(s.protection and not s.protection.keyed for s in again.sheets)


def test_written_to_ods_and_back(tmp_path):
    p = source(tmp_path, [("Rows", {"sheet": True, "objects": True, "insertRows": False, "deleteColumns": False, "selectUnlockedCells": True}),
                          ("Plain", {"sheet": True, "objects": True}), ("Open", None)])
    wb = officeport.sheet.read(p)
    officeport.sheet.write(wb, tmp_path / "out.ods")
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    back = officeport.sheet.read(tmp_path / "out.ods")
    assert not back.lost
    assert got(back) == [frozenset(("insertRows", "deleteColumns", "selectLockedCells")), USUAL, None]
    assert back.sheets[0].cell(0, 0).value == 1
    officeport.sheet.write(back, tmp_path / "out.xlsx")
    assert got(officeport.sheet.read(tmp_path / "out.xlsx")) == got(back)


@pytest.mark.parametrize("action", ["formatCells", "formatColumns", "formatRows", "insertHyperlinks", "sort", "autoFilter", "pivotTables"])
def test_what_ods_cannot_say_is_named(tmp_path, action):
    wb = officeport.sheet.read(source(tmp_path, [("A", {"sheet": True, "objects": True, action: False})]))
    officeport.sheet.write(wb, tmp_path / "out.ods")
    assert wb.lost[protection.UNSAID] == 1


def test_open_objects_are_named_only_where_there_are_some(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, [("A", {"sheet": True})]))
    officeport.sheet.write(wb, tmp_path / "out.ods")
    assert protection.UNSAID not in wb.lost
    wb.sheets[0].drawings = [Drawing("shape", (0, 0, 0, 0), (1, 0, 1, 0))]
    protection.odf_xml(wb.sheets[0], wb)
    assert wb.lost[protection.UNSAID] == 1
    wb.lost.clear()
    wb.sheets[0].protection = Protection(USUAL)
    protection.odf_xml(wb.sheets[0], wb)
    assert protection.UNSAID not in wb.lost


def test_without_any_nothing_is_written_or_named(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, [("Open", None), ("Off", {"sheet": False})]))
    for name in ("out.xlsx", "out.ods", "out.csv"):
        officeport.sheet.write(wb, tmp_path / name)
    assert not wb.lost.keys() - {"Sheets left out"} and got(wb) == [None, None]
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        assert "sheetProtection" not in z.read("xl/worksheets/sheet1.xml").decode()
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        content = z.read("content.xml").decode()
    assert "table:protected=" not in content and "table-protection" not in content


def test_pages_and_csv_name_it(tmp_path):
    p = source(tmp_path, SHEETS)
    assert officeport.convert(p, tmp_path / "o.pdf")["unsupported"]["Sheet protection left out"] == 2
    assert officeport.write_workbook(p, tmp_path / "o.csv")["not_written"]["Sheet protection left out"] == 2


# ---- .xls

def word(typ: int, value: int) -> bytes:
    return rec(typ, struct.pack("<H", value))


def feature(bits: int, kind: int = 2) -> bytes:
    return rec(0x0867, struct.pack("<HH8xHBII", 0x0867, 0, kind, 1, 0xFFFFFFFF, bits))


def xls_book(tmp_path, *records):
    m = XlsMake()
    m.sheet("Data", [label(0, 0, m.s("x")), *records])
    m.sheet("Next", [label(0, 0, m.s("y"))])
    return book(tmp_path, m)


@pytest.mark.parametrize(("records", "want", "keyed"), [
    ((word(0x12, 1),), OPEN, False),
    ((word(0x12, 1), word(0x63, 1), word(0xDD, 1)), USUAL, False),
    ((word(0x12, 1), word(0x63, 1)), USUAL | {"scenarios"}, False),
    ((word(0x12, 1), word(0x13, 0xCF75)), OPEN, True),
    ((word(0x12, 1), word(0x13, 0)), OPEN, False),
    ((word(0x12, 1), word(0x63, 1), feature(0x4847)), (OPEN | {"formatCells", "insertRows", "sort"}) - {"selectLockedCells"}, False),
    ((word(0x12, 1), feature(1 << 12 | 1 << 14)), frozenset(("autoFilter", "selectUnlockedCells")), False),
    ((word(0x12, 1), feature(0, kind=3)), OPEN, False),
])


def test_xls_protection(tmp_path, records, want, keyed):
    wb = xls_book(tmp_path, *records)
    assert wb.sheets[0].protection == Protection(want, keyed=keyed)
    assert wb.sheets[1].protection is None


def test_xls_without_the_switch_is_not_protected(tmp_path):
    wb = xls_book(tmp_path, word(0x12, 0), word(0x13, 7), word(0x63, 1), feature(0x4400), rec(0x12, b""))
    assert wb.sheets[0].protection is None
    wb = xls_book(tmp_path, word(0x12, 1), word(0x13, 7))
    officeport.sheet.write(wb, tmp_path / "out.xlsx")
    assert wb.lost[protection.PASSWORD] == 1
    assert openpyxl.load_workbook(tmp_path / "out.xlsx")["Data"].protection.password is None


# ---- .ods as others write it

def made(tmp_path, attrs: str, child: str = ""):
    p = tmp_path / "h.ods"
    content = ('<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
               'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
               'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"><office:body><office:spreadsheet>'
               f'<table:table table:name="S" {attrs}>{child}<table:table-row><table:table-cell/></table:table-row></table:table>'
               '<table:table table:name="T"><table:table-row><table:table-cell/></table:table-row></table:table>'
               "</office:spreadsheet></office:body></office:document-content>")
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("mimetype", ods.MIME)
        z.writestr("content.xml", content)
    return ods.read(p)


def test_ods_protected_tables(tmp_path):
    wb = made(tmp_path, 'table:protected="true" table:protection-key="abc"')
    assert wb.sheets[0].protection == Protection(USUAL, keyed=True) and wb.sheets[1].protection is None
    wb = made(tmp_path, 'table:protected="true"', '<table:table-protection table:select-unprotected-cells="true" table:insert-rows="false"/>')
    assert wb.sheets[0].protection == Protection(frozenset(("selectUnlockedCells",))) and wb.sheets[1].protection is None
    wb = made(tmp_path, 'table:protected="false"', "<loext:table-protection/>")
    assert got(wb) == [None, None]


@pytest.mark.parametrize("off", ['sheet="0"', 'sheet="false"', 'objects="1"'])
def test_an_element_that_is_not_switched_on_protects_nothing(tmp_path, off):
    src = source(tmp_path, [("A", None)])
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(tmp_path / "p.xlsx", "w") as w:
        for name in z.namelist():
            data = z.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b"</sheetData>", f"</sheetData><sheetProtection {off}/>".encode())
            w.writestr(name, data)
    assert got(officeport.sheet.read(tmp_path / "p.xlsx")) == [None]
