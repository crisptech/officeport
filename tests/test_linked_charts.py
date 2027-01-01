"""Charts written to .xlsx and .ods stay tied to their cells, and only where the cells hold what the chart shows."""

from __future__ import annotations

import datetime as dt
import struct
import zipfile
from xml.etree import ElementTree as ET

import pytest
from test_m16f_xls import book
from test_xls_drawings import BAR, CELLS, HERE, chart, drawings, link, obj, shape
from xlsmake import XlsMake, label, rec

from officeport import chart as charts
from officeport import pptxwrite, sheet
from officeport.piechart import with_the_clock
from officeport.sheet import chartrefs
from officeport.sheet.model import Cell, Drawing, Sheet, Style, Workbook

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
ODF_CHART = "{urn:oasis:names:tc:opendocument:xmlns:chart:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
XLINK = "{http://www.w3.org/1999/xlink}"
NOTE = "Charts written with their values, not linked to the cells"
ROWS = (("M", "Sales", "Cost", "Size"), ("Jan", 4.0, 1.0, 3.0), ("Feb", 7.0, 2.0, 1.0), ("Mar", 5.0, 3.0, 2.0))


def data(name: str = "Data 1") -> Workbook:
    wb, s = Workbook(), Sheet(name)
    for r, row in enumerate(ROWS):
        for c, v in enumerate(row):
            s.set(r, c, Cell(v, "s" if isinstance(v, str) else "n"))
    wb.sheets.append(s)
    return wb


def quoted(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def series(col: str = "B", k: int = 1, sheet_name: str = "Data 1", **more) -> charts.Series:
    at = quoted(sheet_name)
    given = {"name": ROWS[0][k], "name_ref": f"{at}!${col}$1", "cats": ["Jan", "Feb", "Mar"], "cat_ref": f"{at}!$A$2:$A$4",
             "vals": [row[k] for row in ROWS[1:]], "val_ref": f"{at}!${col}$2:${col}$4"}
    return charts.Series(**{**given, **more})


def add(wb: Workbook, *ser, kind: str = "col", **more) -> Workbook:
    ch = charts.Chart(kind=kind, series=list(ser), **more)
    wb.sheets[0].drawings.append(Drawing("chart", (6, 0, 0, 0), (20, 0, 8, 0), chart=ch))
    return wb


def xlsx(wb: Workbook, tmp_path) -> tuple[list, dict]:
    """(each series as {tag: (formula or None, cached texts)}, the notes) of the written .xlsx."""
    p = tmp_path / "o.xlsx"
    sheet.write(wb, p)
    with zipfile.ZipFile(p) as z:
        root = ET.fromstring(z.read("xl/charts/chart1.xml"))
    out = []
    for ser in root.iter(C + "ser"):
        parts = {}
        for tag in ("tx", "cat", "xVal", "val", "yVal", "bubbleSize"):
            el = ser.find(C + tag)
            if el is not None:
                f = next(el.iter(C + "f"), None)
                parts[tag] = (None if f is None else f.text, [v.text for v in el.iter(C + "v")])
        out.append(parts)
    return out, dict(wb.lost)


def refs(parts: dict) -> dict:
    return {tag: formula for tag, (formula, _values) in parts.items()}


def ods(wb: Workbook, tmp_path):
    p = tmp_path / "o.ods"
    sheet.write(wb, p)
    with zipfile.ZipFile(p) as z:
        body = ET.fromstring(z.read("content.xml"))
        inner = ET.fromstring(z.read("Object 1/content.xml"))
    return body, inner, dict(wb.lost)


# ---- .xlsx

def test_name_categories_and_values_are_tied_to_their_cells(tmp_path):
    (one, two), lost = xlsx(add(data(), series("B", 1), series("C", 2)), tmp_path)
    assert refs(one) == {"tx": "'Data 1'!$B$1", "cat": "'Data 1'!$A$2:$A$4", "val": "'Data 1'!$B$2:$B$4"}
    assert refs(two)["val"] == "'Data 1'!$C$2:$C$4"
    assert one["tx"][1] == ["Sales"] and one["cat"][1] == ["Jan", "Feb", "Mar"] and one["val"][1] == ["4.0", "7.0", "5.0"]
    assert NOTE not in lost


def test_what_is_read_back_is_the_chart_that_was_written(tmp_path):
    add_to = add(data(), series())
    sheet.write(add_to, tmp_path / "o.xlsx")
    s, = sheet.read(tmp_path / "o.xlsx").sheets[0].drawings[0].chart.series
    assert (s.name, s.cats, s.vals) == ("Sales", ["Jan", "Feb", "Mar"], [4.0, 7.0, 5.0])
    assert (s.name_ref, s.val_ref) == ("'Data 1'!$B$1", "'Data 1'!$B$2:$B$4")


def test_scatter_and_bubble_values_and_sizes(tmp_path):
    wb = data()
    for r, x in enumerate((1.0, 2.0, 4.0), 1):
        wb.sheets[0].set(r, 0, Cell(x, "n"))
    s = series(cats=[], xs=[1.0, 2.0, 4.0], sizes=[3.0, 1.0, 2.0], size_ref="'Data 1'!$D$2:$D$4")
    (one,), lost = xlsx(add(wb, s, kind="bubble"), tmp_path)
    assert refs(one) == {"tx": "'Data 1'!$B$1", "xVal": "'Data 1'!$A$2:$A$4", "yVal": "'Data 1'!$B$2:$B$4",
                         "bubbleSize": "'Data 1'!$D$2:$D$4"}
    assert NOTE not in lost
    s.size_ref = "'Data 1'!$C$2:$C$4"
    (one,), lost = xlsx(wb, tmp_path)
    assert refs(one)["bubbleSize"] is None and refs(one)["yVal"] and lost[NOTE] == 1


@pytest.mark.parametrize("ref", [
    "'Data 1'!$C$2:$C$4",  # other cells' values
    "'Data 1'!$B$2:$B$3",  # too short
    "'Data 1'!$B$2:$B$5",  # too long
    "'Data 1'!$A$2:$B$4",  # a block
    "Elsewhere!$B$2:$B$4",
    "'[1]Data 1'!$B$2:$B$4",  # another workbook's
    "('Data 1'!$B$2,'Data 1'!$B$3:$B$4)",
    "Sales_range",
])
def test_a_reference_that_does_not_fit_stays_a_value(tmp_path, ref):
    (one, two), lost = xlsx(add(data(), series(val_ref=ref), series("C", 2)), tmp_path)
    assert one["val"] == (None, ["4.0", "7.0", "5.0"])
    assert refs(two)["val"] == "'Data 1'!$C$2:$C$4" and lost[NOTE] == 1


def test_wrong_name_or_categories_stay_values(tmp_path):
    s = series(name_ref="'Data 1'!$C$1", cat_ref="'Data 1'!$B$2:$B$4")
    (one,), lost = xlsx(add(data(), s), tmp_path)
    assert refs(one) == {"tx": None, "cat": None, "val": "'Data 1'!$B$2:$B$4"}
    assert one["tx"][1] == ["Sales"] and one["cat"][1] == ["Jan", "Feb", "Mar"] and lost[NOTE] == 1


def test_a_name_of_two_cells_stays_a_value(tmp_path):
    (one,), _lost = xlsx(add(data(), series(name_ref="'Data 1'!$B$1:$C$1")), tmp_path)
    assert refs(one)["tx"] is None


@pytest.mark.parametrize(("hide", "what"), [("row_hidden", 2), ("col_hidden", 1)])
def test_hidden_cells_are_not_linked_as_a_chart_would_drop_them(tmp_path, hide, what):
    wb = add(data(), series())
    getattr(wb.sheets[0], hide).add(what)
    (one,), lost = xlsx(wb, tmp_path)
    assert refs(one)["val"] is None and lost[NOTE] == 1


@pytest.mark.parametrize(("name", "said"), [
    ("Plain", "Plain"), ("O'Brien 2", "'O''Brien 2'"), ("A1", "'A1'"), ("R1C1", "'R1C1'"), ("2024", "'2024'"), ("a!b", "'a!b'")])
def test_sheet_names_are_quoted(tmp_path, name, said):
    (one,), _lost = xlsx(add(data(name), series(sheet_name=name)), tmp_path)
    if name == "a!b":  # no reader of ours takes a "!" inside a name apart: it stays a value
        assert refs(one)["val"] in (None, f"{said}!$B$2:$B$4")
    else:
        assert refs(one)["val"] == f"{said}!$B$2:$B$4"


def test_a_reference_follows_the_sheets_own_name(tmp_path):
    (one,), _lost = xlsx(add(data(), series(sheet_name="DATA 1")), tmp_path)
    assert refs(one)["val"] == "'Data 1'!$B$2:$B$4"


def test_rounding_of_a_cached_value_is_allowed_and_no_more(tmp_path):
    wb = data()
    wb.sheets[0].set(1, 1, Cell(1 / 3, "n"))
    s = series(vals=[0.333333333333333, 7.0, 5.0])
    (one,), _lost = xlsx(add(wb, s), tmp_path)
    assert refs(one)["val"]
    s.vals = [0.3333, 7.0, 5.0]
    (one,), _lost = xlsx(wb, tmp_path)
    assert refs(one)["val"] is None


def test_blank_and_text_cells(tmp_path):
    wb = data()
    del wb.sheets[0].rows[2][1]
    s = series(vals=[4.0, None, 5.0])
    (one,), _lost = xlsx(add(wb, s), tmp_path)
    assert refs(one)["val"] and one["val"][1] == ["4.0", "5.0"]
    s.vals = [4.0, 7.0, 5.0]  # a number where the cell is empty
    (one,), _lost = xlsx(wb, tmp_path)
    assert refs(one)["val"] is None
    wb.sheets[0].set(2, 1, Cell("n/a", "s"))
    s.vals = [4.0, 0.0, 5.0]
    (one,), _lost = xlsx(wb, tmp_path)
    assert refs(one)["val"]
    s.vals = [4.0, 7.0, 5.0]
    (one,), _lost = xlsx(wb, tmp_path)
    assert refs(one)["val"] is None


def test_categories_that_are_dates(tmp_path):
    wb = data()
    wb.styles.append(Style(numfmt="d-mmm"))
    for r in range(1, 4):
        wb.sheets[0].set(r, 0, Cell(dt.datetime(2026, 1, r), "d", style=1))  # noqa: DTZ001
    s = series(cats=["1-Jan", "2-Jan", "3-Jan"])
    (one,), _lost = xlsx(add(wb, s), tmp_path)
    assert refs(one)["cat"]
    # a day each side by side, not a date axis with room for the days between
    with zipfile.ZipFile(tmp_path / "o.xlsx") as z:
        part = ET.fromstring(z.read("xl/charts/chart1.xml"))
    assert [a.get("val") for a in part.iter(C + "auto")] == ["0"]
    s.cats = ["2-Jan", "3-Jan", "4-Jan"]
    (one,), _lost = xlsx(wb, tmp_path)
    assert refs(one)["cat"] is None


def test_a_formula_without_a_result_cannot_be_compared(tmp_path):
    wb = data()
    wb.sheets[0].set(2, 1, Cell(None, None, formula="1+6"))
    (one,), _lost = xlsx(add(wb, series()), tmp_path)
    assert refs(one)["val"]


def test_a_pie_turned_the_other_way_round_is_not_linked(tmp_path):
    ch = charts.Chart(kind="pie", series=[series()], backwards=True)
    turned = with_the_clock(ch, ["4472C4"])
    assert (turned.series[0].val_ref, turned.series[0].cat_ref) == ("", "")
    assert turned.series[0].name_ref


def test_charts_of_slides_and_documents_are_written_as_values():
    root = pptxwrite.chart_space(charts.Chart(series=[series()]), [])
    assert not list(root.iter(C + "f"))


# ---- .ods

def test_an_ods_chart_reads_its_document_s_cells(tmp_path):
    body, inner, lost = ods(add(data(), series("B", 1), series("C", 2)), tmp_path)
    top = next(inner.iter(ODF_CHART + "chart"))
    assert top.get(XLINK + "href") == ".."
    one, two = inner.iter(ODF_CHART + "series")
    assert one.get(ODF_CHART + "values-cell-range-address") == "$'Data 1'.$B$2:.$B$4"
    assert one.get(ODF_CHART + "label-cell-address") == "$'Data 1'.$B$1"
    assert two.get(ODF_CHART + "values-cell-range-address") == "$'Data 1'.$C$2:.$C$4"
    cats, = inner.iter(ODF_CHART + "categories")
    assert cats.get(TABLE + "cell-range-address") == "$'Data 1'.$A$2:.$A$4"
    assert "local-table" not in (next(inner.iter(ODF_CHART + "plot-area")).get(TABLE + "cell-range-address") or "")
    watched = next(body.iter(DRAW + "object")).get(DRAW + "notify-on-update-of-ranges")
    assert "$'Data 1'.$C$2:.$C$4" in watched and "local-table" not in watched
    assert NOTE not in lost


def test_one_series_that_cannot_be_linked_leaves_the_whole_ods_chart_as_values(tmp_path):
    body, inner, lost = ods(add(data(), series("B", 1), series("C", 2, val_ref="'Data 1'!$B$2:$B$4")), tmp_path)
    assert next(inner.iter(ODF_CHART + "chart")).get(XLINK + "href") is None
    assert all(s.get(ODF_CHART + "values-cell-range-address").startswith("local-table") for s in inner.iter(ODF_CHART + "series"))
    assert next(body.iter(DRAW + "object")).get(DRAW + "notify-on-update-of-ranges") is None
    assert lost[NOTE] == 1


@pytest.mark.parametrize("more", [{"name_ref": ""}, {"cat_ref": ""}, {"val_ref": ""}])
def test_an_ods_chart_with_a_typed_part_stays_a_copy(tmp_path, more):
    _body, inner, lost = ods(add(data(), series(**more)), tmp_path)
    assert next(inner.iter(ODF_CHART + "chart")).get(XLINK + "href") is None and lost[NOTE] == 1


def test_an_ods_scatter_and_bubble_chart_say_their_domains(tmp_path):
    wb = data()
    for r, x in enumerate((1.0, 2.0, 4.0), 1):
        wb.sheets[0].set(r, 0, Cell(x, "n"))
    add(wb, series(cats=[], xs=[1.0, 2.0, 4.0], sizes=[3.0, 1.0, 2.0], size_ref="'Data 1'!$D$2:$D$4"), kind="bubble")
    _body, inner, _lost = ods(wb, tmp_path)
    ser, = inner.iter(ODF_CHART + "series")
    assert ser.get(ODF_CHART + "values-cell-range-address") == "$'Data 1'.$D$2:.$D$4"
    assert [d.get(TABLE + "cell-range-address") for d in ser.findall(ODF_CHART + "domain")] == ["$'Data 1'.$B$2:.$B$4",
                                                                                                "$'Data 1'.$A$2:.$A$4"]


def test_error_bars_of_their_own_values_keep_an_ods_chart_a_copy(tmp_path):
    from officeport.xychart import ErrorBars

    s = series()
    s.errors = [ErrorBars(kind="cust", more=[1.0, 1.0, 1.0], less=[1.0, 1.0, 1.0])]
    _body, inner, _lost = ods(add(data(), s), tmp_path)
    assert next(inner.iter(ODF_CHART + "chart")).get(XLINK + "href") is None


# ---- .xls

def xls_chart(tmp_path, records: bytes, sups: bool = False) -> Workbook:
    m = XlsMake()
    if sups:  # the one supporting book is another file's
        m.more = [rec(0x01AE, struct.pack("<HH", 1, 1) + b"\0x")]
    m.sheet("S", [label(0, 0, m.s("x")), *CELLS, label(3, 0, m.s("y")), *drawings((shape(201, HERE), obj(5) + records))])
    return book(tmp_path, m)


def test_a_chart_of_an_old_workbook_keeps_its_references(tmp_path):
    wb = xls_chart(tmp_path, chart(BAR, name="x", links=link(0, (1, 1, 0, 0)) + link(1, (1, 3, 1, 1)) + link(2, (1, 3, 0, 0))))
    s, = wb.sheets[0].drawings[0].chart.series
    assert (s.name_ref, s.cat_ref, s.val_ref) == ("S!$A$2", "S!$A$2:$A$4", "S!$B$2:$B$4")
    (one,), lost = xlsx(wb, tmp_path)
    assert refs(one) == {"tx": "S!$A$2", "cat": "S!$A$2:$A$4", "val": "S!$B$2:$B$4"}
    assert NOTE not in lost


def test_a_copy_that_differs_from_the_cells_is_not_linked(tmp_path):
    kept = rec(0x1065, b"\1\0") + b"".join(rec(0x0203, struct.pack("<HHHd", k, 0, 0, v)) for k, v in enumerate((7.0, 8.0, 9.0)))
    wb = xls_chart(tmp_path, chart(BAR, kept=kept))
    (one,), lost = xlsx(wb, tmp_path)
    assert refs(one)["val"] is None and one["val"][1] == ["7.0", "8.0", "9.0"] and lost[NOTE] == 1


def test_another_workbooks_cells_are_not_references(tmp_path):
    wb = xls_chart(tmp_path, chart(BAR), sups=True)
    s, = wb.sheets[0].drawings[0].chart.series
    assert (s.val_ref, s.cat_ref) == ("", "")


def test_a_union_is_not_a_reference(tmp_path):
    tokens = struct.pack("<BHHHHH", 0x3B, 0, 1, 3, 1, 1) * 2 + b"\x10"
    union = rec(0x1051, struct.pack("<BBHHH", 1, 2, 0, 0, len(tokens)) + tokens)
    wb = xls_chart(tmp_path, chart(BAR, links=link(0) + union + link(2, (1, 3, 0, 0))))
    s, = wb.sheets[0].drawings[0].chart.series
    assert s.val_ref == "" and s.cat_ref


def test_the_cells_of_a_formula(tmp_path):
    linker = chartrefs.Linker(data())
    assert linker.cells("'Data 1'!$B$2:$B$4")[2] == (1, 1, 3, 1)
    assert linker.cells("'Data 1'!$B$1048576:$B$1048577") is None
    assert linker.cells("") is None


def test_a_block_is_no_series_even_when_its_values_fit(tmp_path):
    s = series(vals=[4.0, 1.0, 7.0, 2.0], cats=[], val_ref="'Data 1'!$B$2:$C$3")
    (one,), _lost = xlsx(add(data(), s), tmp_path)
    assert refs(one)["val"] is None


def test_large_values_and_dates_as_values_are_compared_as_numbers(tmp_path):
    wb = data()
    wb.styles.append(Style(numfmt="d-mmm"))
    wb.sheets[0].set(1, 1, Cell(1e6 / 3, "n"))
    wb.sheets[0].set(1, 2, Cell(dt.datetime(2026, 1, 1), "d", style=1))  # noqa: DTZ001
    s = series(vals=[333333.333333333, 7.0, 5.0])
    d = series("C", 2, name_ref="", vals=[46023.0, 2.0, 3.0])
    (one, two), _lost = xlsx(add(wb, s, d), tmp_path)
    assert refs(one)["val"] and refs(two)["val"]


def test_a_scatter_chart_read_back_knows_where_its_places_are(tmp_path):
    wb = data()
    for r, x in enumerate((1.0, 2.0, 4.0), 1):
        wb.sheets[0].set(r, 0, Cell(x, "n"))
    sheet.write(add(wb, series(cats=[], xs=[1.0, 2.0, 4.0]), kind="scatter"), tmp_path / "s.xlsx")
    s, = sheet.read(tmp_path / "s.xlsx").sheets[0].drawings[0].chart.series
    assert (s.cat_ref, s.val_ref, s.xs) == ("'Data 1'!$A$2:$A$4", "'Data 1'!$B$2:$B$4", [1.0, 2.0, 4.0])


def test_values_typed_into_the_chart_are_no_reference(tmp_path):
    tokens = struct.pack("<BHHHHH", 0x3B, 0, 1, 3, 1, 1)
    typed = rec(0x1051, struct.pack("<BBHHH", 1, 1, 0, 0, len(tokens)) + tokens)
    kept = rec(0x1065, b"\1\0") + b"".join(rec(0x0203, struct.pack("<HHHd", k, 0, 0, v)) for k, v in enumerate((3.0, 5.0, 4.0)))
    wb = xls_chart(tmp_path, chart(BAR, links=link(0) + typed + link(2, (1, 3, 0, 0)), kept=kept))
    s, = wb.sheets[0].drawings[0].chart.series
    assert s.vals == [3.0, 5.0, 4.0] and not s.val_ref
