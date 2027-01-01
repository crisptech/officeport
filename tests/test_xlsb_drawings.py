"""Drawings over the cells of binary workbooks and their chart sheets: the drawing parts are SpreadsheetML's, only the
sheet's pointer to them is a record (BrtDrawing)."""

from __future__ import annotations

import struct
import zipfile

import drawbook
import pytest
import xlsbkit as kit
import xlsbmake

import officeport
from officeport.sheet import read, write

openpyxl = pytest.importorskip("openpyxl")
pdfium = pytest.importorskip("pypdfium2")
from openpyxl.chart import BarChart, Reference

SHEETS_NOTE = "Chart sheets and dialog sheets left out"


def drawn(tmp_path, drawing: bytes | None = None, name: str = "d.xlsb"):
    """A sheet of numbers with drawbook's drawing over it."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "My sheet"
    for r in range(1, 31):
        ws.cell(r, 1, r)
        ws.cell(r, 12, r * 2)
    path = tmp_path / name
    xlsbmake.write(wb, path)
    made = kit.parts(path)
    kit.take_drawing(made, drawing or drawbook.as_bytes())
    return kit.save(made, path, kit.drawing_types(made))


def shape_of(sheet) -> list:
    return [(d.kind, d.start, d.end, d.size, d.link, d.inside) for d in sheet.drawings]


def pages(path, tmp_path) -> list:
    out = tmp_path / "out.pdf"
    result = officeport.convert(path, out)
    doc = pdfium.PdfDocument(out)
    got = [(*doc[k].get_size(), " ".join(doc[k].get_textpage().get_text_range().split()),
            sum(o.type == 3 for o in doc[k].get_objects())) for k in range(len(doc))]
    return [got, result["unsupported"]]


def test_the_drawing_of_a_sheet_is_the_one_spreadsheetml_reads(tmp_path):
    want = tmp_path / "d.xlsx"
    drawbook.build(want)
    got, wanted = read(drawn(tmp_path)), read(want)
    assert shape_of(got.sheets[0]) == shape_of(wanted.sheets[0])
    assert len(got.sheets[0].drawings) == 11 and got.media == wanted.media and got.media
    assert got.unprinted == wanted.unprinted == 1  # the hidden one


def test_pictures_charts_and_text_boxes_print(tmp_path):
    got, unsupported = pages(drawn(tmp_path), tmp_path)
    assert unsupported == {}
    words = " ".join(p[2] for p in got)
    assert "Sales by quarter" in words and "A text box" in words
    assert sum(p[3] for p in got) >= 6  # image objects: the pictures really are drawn


def test_a_sheet_without_a_drawing_has_none(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    path = tmp_path / "p.xlsb"
    xlsbmake.write(wb, path)
    got = read(path)
    assert got.sheets[0].drawings == [] and not got.media and "Charts, pictures and shapes left out" not in got.lost


def test_a_pointer_to_nothing_leaves_the_cells(tmp_path):
    path = drawn(tmp_path)
    made = kit.parts(path)
    made[kit.sheet_part(1)] = made[kit.sheet_part(1)].replace(
        kit.record(550, kit.wstr("rId1")), kit.record(550, kit.wstr("rId9")))
    got = read(kit.save(made, tmp_path / "n.xlsb"))
    assert got.sheets[0].drawings == [] and got.sheets[0].cell(29, 11).value == 60


def charted(tmp_path, sheets=("Data", "Graph", "After"), landscape=True, footer="&CSheet &A", drawn_on="chart",
            names=()):
    """openpyxl's bar chart of a data sheet, on a chart sheet (or, "cells", over the sheet "Graph")."""
    def book(chart: bool):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        made = {n: wb.create_chartsheet(n) if n == "Graph" and chart and drawn_on == "chart" else wb.create_sheet(n)
                for n in sheets}
        data = made["Data"]
        for row in (["m", "sold"], ["jan", 3], ["feb", 4]):
            data.append(row)
        made["After"]["A1"] = "after the chart"
        if chart:
            bars = BarChart()
            bars.title = "Sales"
            bars.add_data(Reference(data, min_col=2, min_row=1, max_row=3), titles_from_data=True)
            bars.set_categories(Reference(data, min_col=1, min_row=2, max_row=3))
            made["Graph"].add_chart(bars, *(["C2"] if drawn_on == "cells" else []))
        return wb, made

    source = tmp_path / "src.xlsx"
    book(True)[0].save(source)
    plain, _made = book(False)
    for name, text, sheet in names:
        from openpyxl.workbook.defined_name import DefinedName
        plain.defined_names[name] = DefinedName(name, attr_text=text, localSheetId=plain.sheetnames.index(sheet))
    path = tmp_path / "c.xlsb"
    xlsbmake.write(plain, path)
    parts = kit.parts(path)
    n = sheets.index("Graph") + 1
    types = {}
    if drawn_on == "chart":
        types = kit.make_chartsheet(parts, n, source, landscape, footer)
    else:
        kit.take_drawing(parts, source, n)
    return kit.save(parts, path, {**kit.drawing_types(parts), **types})


def test_a_chart_sheet_has_a_lying_page_of_its_own_in_its_place(tmp_path):
    got, unsupported = pages(charted(tmp_path), tmp_path)
    assert unsupported == {} and len(got) == 3
    (dw, dh, data, _), (gw, gh, graph, _), (_w, _h, after, _) = got
    assert dw < dh and gw > gh
    assert "Sales" in graph and "jan" in graph and "Sheet Graph" in graph
    assert "sold" in data and "after the chart" in after and "Sales" not in data + after


@pytest.mark.parametrize("landscape, lying", [(False, False), (None, True)])
def test_a_chart_sheet_stands_only_when_it_says_so(tmp_path, landscape, lying):
    got, _ = pages(charted(tmp_path, landscape=landscape), tmp_path)
    w, h = got[1][:2]
    assert (w > h) == lying


def test_a_chart_over_cells_is_written_linked_to_them(tmp_path):
    wb = read(charted(tmp_path, drawn_on="cells"))
    for ext, mark in (("xlsx", "'Data'!$B$2:$B$3"), ("ods", "Data.$B$2:.$B$3")):
        out = tmp_path / f"w.{ext}"
        write(wb, out)
        with zipfile.ZipFile(out) as z:
            said = "".join(z.read(n).decode() for n in z.namelist() if n.endswith(".xml"))
        said = said.replace("&apos;", "'")
        assert mark.replace("'", "") in said.replace("'", ""), (ext, said[:200])


def test_pictures_are_written(tmp_path):
    wb = read(drawn(tmp_path))
    for ext in ("xlsx", "ods"):
        out = tmp_path / f"w.{ext}"
        write(wb, out)
        with zipfile.ZipFile(out) as z:
            assert drawbook.png() in [z.read(n) for n in z.namelist() if n.endswith(".png")], ext
    assert "Charts, pictures and shapes left out" not in wb.lost  # the writers took the reader's note back


def test_a_dialog_sheet_is_named_and_has_no_page(tmp_path):
    path = charted(tmp_path, drawn_on="cells")
    made = kit.parts(path)
    rels = made["xl/_rels/workbook.bin.rels"].decode()
    made["xl/_rels/workbook.bin.rels"] = rels.replace(
        'worksheet" Target="worksheets/sheet2.bin"', 'dialogsheet" Target="worksheets/sheet2.bin"')
    wb = read(kit.save(made, tmp_path / "x.xlsb"))
    assert [s.name for s in wb.sheets] == ["Data", "After"] and not wb.chart_sheets and wb.lost[SHEETS_NOTE] == 1


def test_names_count_the_chart_sheets(tmp_path):
    path = charted(tmp_path, sheets=("Graph", "Data", "After"), names=(("after_cell", "After!$A$1", "After"),))
    wb = read(path)
    assert [(n.name, n.sheet) for n in wb.names] == [("after_cell", 1)]
    assert [s.name for s in wb.sheets] == ["Data", "After"] and wb.chart_sheets[0][0] == 0


@pytest.mark.parametrize("record", [550, 652])
def test_damaged_pointers_and_setups_never_raise(tmp_path, record):
    path = charted(tmp_path) if record == 652 else drawn(tmp_path)
    part = "xl/chartsheets/sheet2.bin" if record == 652 else kit.sheet_part(1)
    made = kit.parts(path)
    data = made[part]
    start, end = next((a, b) for a, b, t in kit.walk(data) if t == record)
    payload = data[start:end][3:]
    cases = [payload[:k] for k in range(len(payload))]
    cases += [payload[:k] + bytes([payload[k] ^ 0xFF]) + payload[k + 1:] for k in range(len(payload))]
    cases += [struct.pack("<I", 0xFFFFFFFF) + payload]
    for one in cases:
        made[part] = data[:start] + kit.record(record, one) + data[end:]
        try:
            officeport.convert(kit.save(made, tmp_path / "bad.xlsb"), tmp_path / "bad.pdf")
        except officeport.OfficeportError:
            continue  # said, not crashed


def test_the_drawing_of_a_cut_part_never_raises(tmp_path):
    path = drawn(tmp_path)
    made = kit.parts(path)
    data = made[kit.sheet_part(1)]
    for k in range(len(data) - 40, len(data)):
        made[kit.sheet_part(1)] = data[:k]
        try:
            read(kit.save(made, tmp_path / "cut.xlsb"))
        except officeport.OfficeportError:
            continue
