"""Sheets that are only a chart (.xlsx chartsheets, .xls chart sheets): a page of their own, lying, in their place."""

from __future__ import annotations

import struct
import zipfile

import pytest
from test_m16f_xls import book
from test_xls_drawings import BAR, CELLS, chart, link
from xlsmake import XlsMake, label, number, rec

import officeport
from officeport.sheet import pages, read, write

openpyxl = pytest.importorskip("openpyxl")
pdfium = pytest.importorskip("pypdfium2")
from openpyxl.chart import BarChart, Reference

NOTE = "Chart sheets and dialog sheets left out"


def made(tmp_path, set_up=None, order=("Data", "Graph", "After")):
    """A workbook with a data sheet, a chart sheet of it and another sheet, in the given order."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sheets = {}
    for name in order:
        if name == "Graph":
            sheets[name] = wb.create_chartsheet(name)
        else:
            sheets[name] = wb.create_sheet(name)
    data = sheets["Data"]
    for row in (["m", "sold"], ["jan", 3], ["feb", 4]):
        data.append(row)
    sheets["After"]["A1"] = "after the chart"
    bars = BarChart()
    bars.title = "Sales"
    bars.add_data(Reference(data, min_col=2, min_row=1, max_row=3), titles_from_data=True)
    bars.set_categories(Reference(data, min_col=1, min_row=2, max_row=3))
    sheets["Graph"].add_chart(bars)
    for sheet in sheets.values():
        footer = sheet.HeaderFooter.oddFooter if hasattr(sheet, "HeaderFooter") else sheet.oddFooter
        footer.center.text = "&A p&P of &N"
    if set_up:
        set_up(wb, sheets)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    return path


def printed(path, tmp_path) -> list:
    """(width, height, words) of each page of the PDF."""
    out = tmp_path / "out.pdf"
    officeport.convert(path, out)
    doc = pdfium.PdfDocument(out)
    return [(*doc[k].get_size(), " ".join(doc[k].get_textpage().get_text_range().split())) for k in range(len(doc))]


def patched(tmp_path, path, part: str, old: str, new: str):
    out = tmp_path / "patched.xlsx"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item)
            if item.filename == part:
                assert old.encode() in data, data
                data = data.replace(old.encode(), new.encode())
            zout.writestr(item, data)
    return out


def test_a_chart_sheet_has_a_lying_page_of_its_own_in_its_place(tmp_path):
    path = made(tmp_path)
    got = printed(path, tmp_path)
    assert len(got) == 3
    (dw, dh, data), (gw, gh, graph), (_w, _h, after) = got
    assert dw < dh and gw > gh
    assert "Sales" in graph and "jan" in graph and "sold" in graph and "Graph p2 of 3" in graph
    assert "Data p1 of 3" in data and "after the chart" in after and "Sales" not in data + after
    assert officeport.convert(path)["unsupported"] == {}
    # no hairline round a chart sheet's chart, as there is round a chart over cells that says nothing of a frame
    assert not [o for o in pages.layout(read(path))[0][1]["ops"] if o[0] == "L" and o[6] == "D9D9D9"]


def test_pages_are_numbered_on_from_sheet_to_sheet_until_one_names_its_own(tmp_path):
    def tall(_wb, sheets):
        for r in range(5, 120):
            sheets["Data"].cell(r, 1, r)
    feet = [words.split(" of ")[0].split()[-2:] + [words.split(" of ")[-1].split()[0]] for _w, _h, words in printed(made(tmp_path, tall), tmp_path)]
    n = len(feet)
    assert n > 4 and feet == [["Data", f"p{k}", str(n)] for k in range(1, n - 1)] + [["Graph", f"p{n - 1}", str(n)], ["After", f"p{n}", str(n)]]

    def named(wb, sheets):
        tall(wb, sheets)
        sheets["Data"].page_setup.firstPageNumber, sheets["Data"].page_setup.useFirstPageNumber = 5, True
        sheets["After"].page_setup.firstPageNumber, sheets["After"].page_setup.useFirstPageNumber = 1, True
    got = " ".join(words for _w, _h, words in printed(made(tmp_path, named), tmp_path))
    assert "Data p5 of" in got and f"Graph p{n + 3} of" in got and "After p1 of" in got


@pytest.mark.parametrize(("order", "want"), [(("Graph", "Data", "After"), [1, 0, 0]), (("Data", "After", "Graph"), [0, 0, 1])])
def test_the_page_order_is_the_sheet_order(tmp_path, order, want):
    got = printed(made(tmp_path, order=order), tmp_path)
    assert [int("Graph p" in words) for _w, _h, words in got] == want


def test_a_hidden_chart_sheet_is_neither_printed_nor_named(tmp_path):
    def hide(_wb, sheets):
        sheets["Graph"].sheet_state = "hidden"
    path = made(tmp_path, hide)
    assert len(printed(path, tmp_path)) == 2 and officeport.convert(path)["unsupported"] == {}


def test_a_chart_sheet_stands_when_it_says_so_and_takes_its_own_paper_and_margins(tmp_path):
    path = made(tmp_path)
    part = "xl/chartsheets/sheet1.xml"
    path = patched(tmp_path, path, part, "<headerFooter>", '<pageMargins left="1" right="2" top="1" bottom="1" header="0.3" footer="0.3"/>'
                   '<pageSetup paperSize="9" orientation="portrait"/><headerFooter>')
    wb = read(path)
    (before, sheet), = wb.chart_sheets
    assert (before, sheet.name, sheet.page.landscape) == (1, "Graph", False)
    page = pages.layout(wb)[0][1]
    assert (page["width"], page["height"]) == (595.3, 841.9)
    # the chart's white ground is the room between the margins
    ground = next(o for o in page["ops"] if o[0] == "R" and o[5] == "FFFFFF")
    assert ground[1:5] == pytest.approx((72, 72, 595.3 - 3 * 72, 841.9 - 2 * 72))


def test_a_chart_sheet_lies_when_its_setup_names_no_orientation(tmp_path):
    path = patched(tmp_path, made(tmp_path), "xl/chartsheets/sheet1.xml", "<headerFooter>", '<pageSetup paperSize="1"/><headerFooter>')
    page = pages.layout(read(path))[0][1]
    assert (page["width"], page["height"]) == (792.0, 612.0)


def test_a_chart_sheet_whose_chart_cannot_be_read_stays_named(tmp_path):
    path = patched(tmp_path, made(tmp_path), "xl/chartsheets/_rels/sheet1.xml.rels", "relationships/drawing", "relationships/nothing")
    said = officeport.convert(path)["unsupported"]
    assert said == {NOTE: 1} and len(printed(path, tmp_path)) == 2


def test_writers_still_name_the_chart_sheet_and_write_the_others(tmp_path):
    path = made(tmp_path)
    wb = read(path)
    assert [s.name for s in wb.sheets] == ["Data", "After"] and wb.lost[NOTE] == 1
    assert "Charts, pictures and shapes left out" not in wb.lost
    write(wb, tmp_path / "back.xlsx")
    assert [s.title for s in openpyxl.load_workbook(tmp_path / "back.xlsx")] == ["Data", "After"]


def test_a_print_area_behind_a_chart_sheet_stays_with_its_sheet(tmp_path):
    def area(_wb, sheets):
        sheets["After"]["C3"] = "outside"
        sheets["After"].print_area = "A1:B2"
    # openpyxl counts worksheets only; the standard counts every sheet, as Excel does
    path = patched(tmp_path, made(tmp_path, area, order=("Graph", "Data", "After")), "xl/workbook.xml", 'localSheetId="1"',
                   'localSheetId="2"')
    wb = read(path)
    names = [n for n in wb.names if n.name == "_xlnm.Print_Area"]
    assert [wb.sheets[n.sheet].name for n in names] == ["After"]
    assert "outside" not in " ".join(w for _a, _b, w in printed(path, tmp_path))


# ---- .xls


def graph(body: bytes | None = None) -> bytes:
    """The records of a chart sheet's substream: a chart's without its BOF and EOF."""
    whole = body or chart(BAR)
    return whole[20:-4]


def setup(flags: int, paper: int = 1) -> bytes:
    return rec(0x00A1, struct.pack("<HHHHHHHHddH", paper, 100, 1, 1, 1, flags, 300, 300, 0.3, 0.3, 1))


def xls(tmp_path, chart_records: list, first: str = "data", footer: bool = True, extern_tab: int = 0):
    m = XlsMake()
    foot = [rec(0x0015, b"\x08\0\0&A p&P..")] if footer else []
    m.kinds = {"Graph": 2}
    m.extern = False
    m.more = [rec(0x0017, struct.pack("<HHHH", 1, 0, extern_tab, extern_tab))]
    data = [label(0, 0, m.s("x")), *CELLS, *foot]
    tabs = [("Data", data), ("Graph", chart_records)] if first == "data" else [("Graph", chart_records), ("Data", data)]
    for name, records in tabs:
        m.sheet(name, records)
    return book(tmp_path, m)


def test_xls_chart_sheet_is_read_and_drawn_lying(tmp_path):
    wb = xls(tmp_path, [graph()])
    (before, sheet), = wb.chart_sheets
    assert (before, sheet.name, [d.chart.series[0].vals for d in sheet.drawings]) == (1, "Graph", [[3.0, 5.0, 4.0]])
    assert [s.name for s in wb.sheets] == ["Data"] and wb.lost[NOTE] == 1
    got = pages.layout(wb)[0]
    assert len(got) == 2 and got[1]["width"] > got[1]["height"] and got[0]["width"] < got[0]["height"]
    report = officeport.convert(tmp_path / "b.xls")
    assert NOTE not in report["unsupported"] and report["pages"] == 2


@pytest.mark.parametrize(("flags", "lying"), [(0x0, True), (0x2, False), (0x4, True), (0x6, True), (0x42, True)])
def test_xls_chart_sheet_orientation(tmp_path, flags, lying):
    wb = xls(tmp_path, [setup(flags), graph()])
    assert wb.chart_sheets[0][1].page.landscape is lying


def test_xls_chart_sheet_takes_its_page_setup(tmp_path):
    margins = [rec(k, struct.pack("<d", v)) for k, v in ((0x26, 1.0), (0x27, 2.0), (0x28, 1.0), (0x29, 1.0))]
    wb = xls(tmp_path, [*margins, setup(0x2, paper=9), graph()])
    page = pages.layout(wb)[0][1]
    ground = next(o for o in page["ops"] if o[0] == "R" and o[5] == "FFFFFF")
    assert (page["width"], page["height"]) == (595.3, 841.9)
    assert ground[1:5] == pytest.approx((72, 72, 595.3 - 3 * 72, 841.9 - 2 * 72))


def test_xls_chart_sheet_before_the_data_it_draws(tmp_path):
    # the chart's cells are named by the file's sheet number, which counts the chart sheet too
    wb = xls(tmp_path, [graph()], first="graph", extern_tab=1)
    (before, sheet), = wb.chart_sheets
    assert before == 0 and sheet.drawings[0].chart.series[0].vals == [3.0, 5.0, 4.0]
    got = pages.layout(wb)[0]
    assert got[0]["width"] > got[0]["height"]
    # a number that names the chart sheet names no cells
    wb = xls(tmp_path, [graph(chart(BAR, links=link(0) + link(1, (1, 3, 1, 1)) + link(2)))], first="graph", extern_tab=0)
    assert not wb.chart_sheets or not wb.chart_sheets[0][1].drawings[0].chart.series[0].vals


def test_xls_print_area_behind_a_chart_sheet_stays_with_its_sheet(tmp_path):
    m = XlsMake()
    m.kinds = {"Graph": 2}
    m.extern = False
    m.more = [rec(0x0017, struct.pack("<HHHH", 1, 0, 1, 1))]
    m.print_area(1, 0, 0, 0, 0)  # the file's second sheet
    m.sheet("Graph", [graph()])
    m.sheet("Data", [label(0, 0, m.s("x")), number(5, 5, 1.0)])
    wb = book(tmp_path, m)
    assert [(n.name, n.sheet) for n in wb.names] == [("_xlnm.Print_Area", 0)]


@pytest.mark.parametrize("records", [[], [rec(0x1002, bytes(16))], [graph(chart(rec(0x103F, bytes(2))))], [graph()[:40]]])
def test_xls_chart_sheet_with_nothing_to_draw_stays_named(tmp_path, records):
    wb = xls(tmp_path, records)
    assert not wb.chart_sheets and len(pages.layout(wb)[0]) == 1
    assert officeport.convert(tmp_path / "b.xls")["unsupported"][NOTE] == 1


def test_xls_hidden_chart_sheet_is_not_printed(tmp_path):
    xls(tmp_path, [graph()])
    data = bytearray((tmp_path / "b.xls").read_bytes())
    at = data.index(b"Graph") - 4  # BoundSheet: the state byte before the kind
    assert data[at:at + 2] == b"\0\x02"
    data[at] = 1
    (tmp_path / "h.xls").write_bytes(data)
    report = officeport.convert(tmp_path / "h.xls")
    assert report["pages"] == 1 and NOTE not in report["unsupported"]


def test_xls_damaged_chart_sheets_never_raise(tmp_path):
    whole = graph()
    for cut in range(0, len(whole), 7):
        xls(tmp_path, [whole[:cut]])
        officeport.convert(tmp_path / "b.xls")
