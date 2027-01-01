"""M16 16f-3: the page fields the workbook model holds (headings, page order, first page number, manual page breaks,
first-page and even-page headers and footers) are written to .xlsx (and the order, number and breaks to .ods), so a
sheet keeps its pages. One round trip per field; the XML order of CT_Worksheet; files without the fields write none of
the new elements; a reader that isn't officeport's (openpyxl) and LibreOffice agree."""

from __future__ import annotations

import os
import re
import subprocess
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest

import officeport
from officeport import sheet
from officeport.sheet.model import Cell, Sheet, Workbook

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def book(**page) -> Workbook:
    wb = Workbook()
    s = Sheet("Data")
    for r in range(130):
        s.set(r, 0, Cell(f"row {r}", "s"))
        s.set(r, 12, Cell(r, "n"))
    for k, v in page.items():
        setattr(s.page, k, v)
    wb.sheets.append(s)
    return wb


def roundtrip(tmp_path, ext="xlsx", **page):
    sheet.write(book(**page), tmp_path / f"a.{ext}")
    return sheet.read(tmp_path / f"a.{ext}").sheets[0].page


def sheet_xml(path) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml").decode("utf-8")


@pytest.mark.parametrize(("field", "value"), [
    ("headings", True),
    ("over_then_down", True),
    ("first_page", 5),
    ("first_page", -3),
    ("row_breaks", (20, 61, 100)),
    ("col_breaks", (3, 9)),
    ("first_header", "&CFirst"),
    ("first_footer", "&RFirst page &P"),
    ("even_header", "&LEven"),
    ("even_footer", "&CEven &P"),
])
def test_each_page_field_comes_back_from_an_xlsx(tmp_path, field, value):
    assert getattr(roundtrip(tmp_path, **{field: value}), field) == value


def test_a_different_first_page_keeps_its_empty_footer_apart_from_the_odd_one(tmp_path):
    page = roundtrip(tmp_path, header="&CAll", first_header="&CFirst", first_footer="")
    assert (page.header, page.first_header, page.first_footer, page.even_header) == ("&CAll", "&CFirst", "", None)


def test_every_field_at_once_keeps_the_worksheets_element_order(tmp_path):
    sheet.write(book(headings=True, over_then_down=True, first_page=3, row_breaks=(10,), col_breaks=(2,), header="&Ch",
                     footer="&Cf", first_header="&Cfh", even_footer="&Cef", grid=True, landscape=True), tmp_path / "a.xlsx")
    root = ET.fromstring(sheet_xml(tmp_path / "a.xlsx"))
    order = [c.tag.removeprefix(NS) for c in root]
    assert order == ["sheetViews", "sheetFormatPr", "sheetData", "printOptions", "pageMargins", "pageSetup",
                     "headerFooter", "rowBreaks", "colBreaks"] or order[-6:] == [
        "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks"]
    footer = root.find(NS + "headerFooter")
    assert [c.tag.removeprefix(NS) for c in footer] == ["oddHeader", "oddFooter", "evenFooter", "firstHeader"]
    assert footer.get("differentFirst") == "1" and footer.get("differentOddEven") == "1"
    brk = root.find(NS + "rowBreaks")[0]
    assert (brk.get("id"), brk.get("max"), brk.get("man")) == ("10", "16383", "1")
    assert root.find(NS + "colBreaks")[0].get("max") == "1048575"


def test_a_file_that_openpyxl_reads_agrees(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    sheet.write(book(headings=True, over_then_down=True, first_page=7, row_breaks=(20, 61), col_breaks=(3,),
                     first_header="&CFirst", even_footer="&CEven"), tmp_path / "a.xlsx")
    ws = openpyxl.load_workbook(tmp_path / "a.xlsx").active
    assert ws.print_options.headings is True
    assert (ws.page_setup.pageOrder, ws.page_setup.firstPageNumber, ws.page_setup.useFirstPageNumber) == ("overThenDown", 7, True)
    assert [b.id for b in ws.row_breaks.brk] == [20, 61] and [b.id for b in ws.col_breaks.brk] == [3]
    assert ws.HeaderFooter.differentFirst is True and ws.HeaderFooter.differentOddEven is True
    assert ws.HeaderFooter.firstHeader.center.text == "First" and ws.HeaderFooter.evenFooter.center.text == "Even"


def test_a_sheet_without_the_fields_writes_none_of_the_new_elements(tmp_path):
    sheet.write(book(header="&CHead", footer="&CFoot", grid=True, landscape=True), tmp_path / "a.xlsx")
    xml = sheet_xml(tmp_path / "a.xlsx")
    for word in ("headings", "pageOrder", "firstPageNumber", "useFirstPageNumber", "rowBreaks", "colBreaks",
                 "differentFirst", "differentOddEven", "firstHeader", "evenHeader"):
        assert word not in xml, word


def test_the_breaks_make_the_pages_of_the_written_file_as_they_were(tmp_path):
    wb = book(row_breaks=(10, 20, 30))
    sheet.write(wb, tmp_path / "a.xlsx")
    sheet.write(book(), tmp_path / "b.xlsx")
    with_breaks = officeport.convert(tmp_path / "a.xlsx", tmp_path / "a.pdf")["pages"]
    without = officeport.convert(tmp_path / "b.xlsx", tmp_path / "b.pdf")["pages"]
    assert with_breaks > without


@pytest.mark.parametrize(("field", "value"), [("over_then_down", True), ("first_page", 4), ("row_breaks", (20, 61)),
                                              ("col_breaks", (3, 9))])
def test_the_page_order_first_number_and_breaks_come_back_from_an_ods(tmp_path, field, value):
    assert getattr(roundtrip(tmp_path, "ods", **{field: value}), field) == value


def test_an_ods_without_the_fields_has_no_page_breaks_and_the_old_order(tmp_path):
    sheet.write(book(), tmp_path / "a.ods")
    with zipfile.ZipFile(tmp_path / "a.ods") as z:
        xml = z.read("content.xml").decode("utf-8") + z.read("styles.xml").decode("utf-8")
    assert 'break-before="page"' not in xml
    assert 'print-page-order="ttb"' in xml and 'first-page-number="continue"' in xml


def soffice() -> Path | None:
    for var in ("ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(var)
        if base and (Path(base) / "LibreOffice" / "program" / "soffice.com").is_file():
            return Path(base) / "LibreOffice" / "program" / "soffice.com"
    return None


@pytest.mark.skipif(soffice() is None, reason="LibreOffice is not installed")
def test_libreoffice_opens_a_file_with_breaks_and_keeps_them(tmp_path):
    sheet.write(book(row_breaks=(50, 90), col_breaks=(5,)), tmp_path / "a.xlsx")
    ours = officeport.convert(tmp_path / "a.xlsx", tmp_path / "ours.pdf")["pages"]
    cmd = [str(soffice()), "--headless", "--norestore", "--nolockcheck", "--nodefault",
           f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}", "--convert-to", "pdf", "--outdir", str(tmp_path / "lo"),
           str(tmp_path / "a.xlsx")]
    proc = subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL)
    try:
        proc.wait(timeout=180)
    except subprocess.TimeoutExpired:
        subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"], capture_output=True, check=False)
        raise
    data = (tmp_path / "lo" / "a.pdf").read_bytes()
    assert len(re.findall(rb"/Type\s*/Page[^s]", data)) == ours
    assert ours >= 6  # 3 row bands by 2 column bands: the breaks are in the pages


def test_an_ods_break_in_a_run_of_empty_rows_is_kept(tmp_path):
    wb = Workbook()
    s = Sheet("Data")
    s.set(0, 0, Cell("top", "s"))
    s.set(100, 0, Cell("bottom", "s"))
    s.page.row_breaks = (50,)
    wb.sheets.append(s)
    sheet.write(wb, tmp_path / "a.ods")
    assert sheet.read(tmp_path / "a.ods").sheets[0].page.row_breaks == (50,)
