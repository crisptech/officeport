"""Charts over the cells of .xlsx workbooks and the lines round merged cells: the workbook's own theme, names that a file links as
numbers, drawings that count for the size of the page, and no lines through a merged cell."""

from __future__ import annotations

import itertools

import pytest

import officeport
from officeport.sheet import xlsx

openpyxl = pytest.importorskip("openpyxl")
pdfium = pytest.importorskip("pypdfium2")


def workbook(rows: int = 3):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Month", "Rain"])
    for k in range(rows):
        ws.append([f"M{k}", (k + 1) * 0.125])
    return wb, ws


def bars(ws, at: str = "D2", width: float = 8, height: float = 5, code: str | None = None):
    from openpyxl.chart import BarChart, Reference
    if code:
        for row in ws["B2:B4"]:
            row[0].number_format = code
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=4))
    ch.width, ch.height = width, height
    ws.add_chart(ch, at)
    return ch


def test_a_chart_has_its_workbooks_colours(tmp_path):
    from openpyxl.writer.theme import theme_xml
    wb, ws = workbook()
    ch = bars(ws)
    ch.series[0].graphicalProperties.solidFill = openpyxl.drawing.colors.ColorChoice(schemeClr=openpyxl.drawing.colors.SchemeColor(val="accent2"))
    wb.loaded_theme = theme_xml.replace("C0504D", "12AB34").encode()
    wb.save(tmp_path / "b.xlsx")
    drawing, = xlsx.read(tmp_path / "b.xlsx").sheets[0].drawings
    assert drawing.chart.series[0].color == "12AB34"


def test_names_that_are_linked_as_numbers_and_values_in_the_cells_format(tmp_path):
    """openpyxl links the names as numbers and keeps no copy of anything."""
    wb, ws = workbook()
    bars(ws, code="0.0%")
    wb.save(tmp_path / "b.xlsx")
    ch = xlsx.read(tmp_path / "b.xlsx").sheets[0].drawings[0].chart
    assert ch.series[0].cats == ["M0", "M1", "M2"] and ch.series[0].vals == [0.125, 0.25, 0.375]
    officeport.convert(tmp_path / "b.xlsx", tmp_path / "b.pdf")
    said = pdfium.PdfDocument(tmp_path / "b.pdf")[0].get_textpage().get_text_range()
    assert "M1" in said and "40.0%" in said


def test_the_usual_height_of_a_row_is_told_from_one_set_by_hand(tmp_path):
    wb, ws = workbook()
    ws.sheet_format.defaultRowHeight = 12.75
    wb.save(tmp_path / "b.xlsx")
    s = xlsx.read(tmp_path / "b.xlsx").sheets[0]
    assert (s.usual_height, s.default_height) == (12.75, None)
    ws.sheet_format.customHeight = True
    wb.save(tmp_path / "b.xlsx")
    s = xlsx.read(tmp_path / "b.xlsx").sheets[0]
    assert (s.usual_height, s.default_height) == (None, 12.75)


def test_a_chart_beside_the_cells_counts_for_the_fit_to_a_page(tmp_path):
    wb, ws = workbook()
    bars(ws, at="J2", width=20)
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    wb.save(tmp_path / "b.xlsx")
    assert officeport.convert(tmp_path / "b.xlsx", tmp_path / "b.pdf")["pages"] == 1
    page = pdfium.PdfDocument(tmp_path / "b.pdf")[0]
    im = page.render(scale=1).to_pil().convert("RGB")
    blue = [[im.getpixel((x, y))[2] - im.getpixel((x, y))[0] > 80 for x in range(im.width)] for y in range(im.height)]
    assert max(sum(b and not a for a, b in itertools.pairwise(row)) for row in blue) >= 3  # all three columns are on the page


def test_no_line_runs_through_a_merged_cell(tmp_path):
    from openpyxl.styles import Border, Side
    wb, ws = workbook()
    side = Side(style="thick", color="FF0000")
    for row in ws["B8:D10"]:
        for cell in row:
            cell.border = Border(left=side, right=side, top=side, bottom=side)
    wb.save(tmp_path / "plain.xlsx")
    ws.merge_cells("B8:D10")
    for row in ws["B8:D10"]:  # openpyxl keeps only the outer ones: put them all back, as Excel's own files have them
        for cell in row:
            cell.border = Border(left=side, right=side, top=side, bottom=side)
    wb.save(tmp_path / "merged.xlsx")
    lines = {}
    for name in ("plain", "merged"):
        officeport.convert(tmp_path / f"{name}.xlsx", tmp_path / f"{name}.pdf")
        im = pdfium.PdfDocument(tmp_path / f"{name}.pdf")[0].render(scale=2).to_pil().convert("RGB")
        red = {(x, y) for x in range(im.width) for y in range(im.height) if im.getpixel((x, y))[0] - im.getpixel((x, y))[1] > 110}
        left, right = min(x for x, _y in red), max(x for x, _y in red)
        top, foot = min(y for _x, y in red), max(y for _x, y in red)

        def crossed(along: list) -> int:
            return sum(1 for a, b in zip([False, *along], along, strict=False) if b and not a)
        lines[name] = (crossed([(x, (3 * top + foot) // 4 - 3) in red for x in range(left, right + 1)]), crossed([((5 * left + right) // 6 - 5, y) in red for y in range(top, foot + 1)]))
    assert lines == {"plain": (4, 4), "merged": (2, 2)}
