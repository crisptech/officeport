"""The charts over the cells of an OpenDocument spreadsheet: chart objects (ODF 1.3 Part 3, 11) read by the slides' reader
(odp.read_chart), with the values of the cells their ranges name, and with those ranges kept, so that a written chart stays
connected to its cells.

A chart object keeps a small table of its own beside the ranges; where a range can't be followed (another file, a name, a
list of ranges) the table's values are used."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from collections import Counter
from types import SimpleNamespace

from .. import odp
from ..errors import OfficeportError
from . import formula as fx
from .chartrefs import Linker
from .drawing import _REF
from .model import MAX_COLS, MAX_ROWS, Workbook, col_letter, col_number, datetime_to_serial, timedelta_to_days
from .shown import shown

CHART = odp.CHART
TABLE, TEXT, OFFICE, XLINK, STYLE = odp.TABLE, odp.TEXT, odp.OFFICE, odp.XLINK, odp.STYLE
SVG = odp.SVG
DRAW = odp.DRAW
LABEL_STRING = "{urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0}label-string"
LEFT_OUT = "Charts over cells of .ods files that can't be read left out"
KINDS_LEFT_OUT = "Charts of kinds not drawn over cells of .ods files left out"
MAX_CELLS = 20000  # as many cells of one range as are read
NOT_A_CHART = object()  # an object of another kind


def read(pkg, wb: Workbook, href: str):
    """officeport.chart's Chart of the chart object in the folder `href`; NOT_A_CHART for another object, None with a note
    for a chart that can't be read."""
    if not href or not pkg.has(href + "/content.xml"):
        return NOT_A_CHART
    deck = SimpleNamespace(unsupported=Counter(), pkg=pkg)
    try:
        root = pkg.xml(href + "/content.xml")
        if root.find(".//" + CHART + "chart") is None:
            return NOT_A_CHART
        refs = prepare(root, wb)
        found, points = odp.read_chart(root, deck, odp.chart_looks(pkg, href), linked=refs.linked)
    except (OfficeportError, ValueError, TypeError, AttributeError, IndexError, KeyError, ArithmeticError, LookupError, RecursionError):
        wb.note(LEFT_OUT)
        return None
    if found is None:
        kind = next((k for k in deck.unsupported if k.startswith("chart kinds")), None)
        named = kind and not kind.endswith("(?)")  # a chart that says no kind is a damaged one
        wb.note(f"{KINDS_LEFT_OUT} {kind[kind.find('('):]}" if named else LEFT_OUT)
        return None
    if points and all(points):
        found.colors = tuple(points)
    refs.formats(found)
    return found


class Ranges:
    """The ranges the series of one chart are read from."""

    def __init__(self, wb: Workbook):
        self.wb = wb
        self.of: dict = {}  # id(series element) -> {"values", "label", "cat", "xs", "sizes"} -> formula
        self.formats_of: dict = {}  # id(series element) -> the number format of its values' cells
        self.made: list = []  # (series, series element)
        self.linked_to_source = True

    def linked(self, series, element) -> None:
        found = self.of.get(id(element), {})
        series.name_ref = found.get("label", "")
        series.cat_ref = found.get("cat", "")
        series.val_ref = found.get("values", "")
        series.size_ref = found.get("sizes", "")
        self.made.append((series, element))

    def formats(self, chart) -> None:
        """A chart linked to its source takes the numbers' formats from the cells where it names none itself."""
        for series, element in self.made:
            fmt = self.formats_of.get(id(element))
            if fmt and series.fmt == "General":
                series.fmt = fmt
        said = {s.fmt for s in chart.series if not s.second}
        if chart.val_fmt == "General" and chart.grouping != "percentStacked" and len(said) == 1 and self.linked_to_source:
            chart.val_fmt = said.pop()


def formula(address: str | None) -> str | None:
    """An ODF cell range address ("Col.B2:Col.B5", "$'a b'.$A$1") as a formula of SpreadsheetML; None for the chart's own
    table or a list of ranges."""
    a = (address or "").strip()
    if not a or a.startswith("local-table"):
        return None
    out = fx.from_odf(f"of:=[{a}]")
    return out if out and _REF.match(out) else None


def cells_of(wb: Workbook, address: str | None, hidden: bool):
    """(formula, [cell or None, ...]) of a range on a sheet of this workbook, its hidden rows and columns left out unless
    `hidden`; None for what can't be followed."""
    found = formula(address)
    if found is None:
        return None
    m = _REF.match(found)
    name = (m.group(1) or "").replace("''", "'") or m.group(2)
    sheet = next((s for s in wb.sheets if s.name == name), None)
    if sheet is None:
        return None
    c1, r1 = col_number(m.group(3)), int(m.group(4)) - 1
    c2, r2 = (col_number(m.group(5)), int(m.group(6)) - 1) if m.group(5) else (c1, r1)
    if not (0 <= r1 <= r2 < MAX_ROWS and 0 <= c1 <= c2 < MAX_COLS) or (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_CELLS:
        return None
    out = [sheet.cell(r, c) for r in range(r1, r2 + 1) if hidden or not sheet.hides(r)
           for c in range(c1, c2 + 1) if hidden or c not in sheet.col_hidden]
    return Linker.formula(sheet, (r1, c1, r2, c2)), out


def prepare(root, wb: Workbook) -> Ranges:
    """Fills the chart's own table from the cells its ranges name, and remembers those ranges. The addresses are rewritten
    to that table, which is what odp.read_chart reads."""
    refs = Ranges(wb)
    chart = root.find(".//" + CHART + "chart")
    plot = chart.find(CHART + "plot-area") if chart is not None else None
    if plot is None:
        return refs
    hidden = next((el.get(CHART + "include-hidden-cells") == "true" for el in root.iter(STYLE + "chart-properties")
                   if el.get(CHART + "include-hidden-cells")), False)
    refs.linked_to_source = not any(el.get(CHART + "link-data-style-to-source") == "false" for el in root.iter(STYLE + "chart-properties"))
    cats_el = next((el.find(CHART + "categories") for el in plot.findall(CHART + "axis")
                    if el.get(CHART + "dimension") == "x" and el.find(CHART + "categories") is not None), None)
    series = plot.findall(CHART + "series")[:odp.charts.MAX_SERIES]
    paired = (chart.get(CHART + "class") or "").rpartition(":")[2] in ("scatter", "bubble")
    bubble = (chart.get(CHART + "class") or "").endswith("bubble")

    def get(address):
        return cells_of(wb, address, hidden)

    cats = get(cats_el.get(TABLE + "cell-range-address")) if cats_el is not None else None
    if cats:
        cat_ref = cats[0]
    else:
        cat_ref = formula(cats_el.get(TABLE + "cell-range-address")) if cats_el is not None else None
    columns: list = []  # (element to rewrite, attribute, header text, [cells])
    shared: list = []  # the domains' formulas, for the series that name none of their own
    complete = cats_el is None or cats is not None
    heads: list = []
    for ser in series:
        values = get(ser.get(CHART + "values-cell-range-address"))
        complete = complete and values is not None
        label = get(ser.get(CHART + "label-cell-address"))
        literal = (ser.get(LABEL_STRING) or "").strip('"')
        name = " ".join(_text(c, wb) for c in label[1] if c is not None) if label else literal
        heads.append(name)
        domains = ser.findall(CHART + "domain")
        found = [get(d.get(TABLE + "cell-range-address")) for d in domains]
        complete = complete and all(found)
        own = [f[0] if f else formula(d.get(TABLE + "cell-range-address")) for d, f in zip(domains, found, strict=True)]
        shared = own or shared
        kept = {}
        if paired:
            if bubble:
                kept["sizes"] = values[0] if values else None
                kept["values"] = shared[0] if shared else None
            else:
                kept["values"] = values[0] if values else None
            kept["cat"] = shared[-1] if shared else None
        else:
            kept["values"] = values[0] if values else None
            kept["cat"] = cat_ref
        kept["label"] = label[0] if label else None
        refs.of[id(ser)] = {k: v for k, v in kept.items() if v}
        if values:
            first = next((c for c in values[1] if c is not None and c.kind == "n"), None)
            fmt = wb.styles[first.style].numfmt if first is not None and 0 <= first.style < len(wb.styles) else "General"
            if fmt != "General":
                refs.formats_of[id(ser)] = fmt
        columns.append((ser, CHART + "values-cell-range-address", name, values[1] if values else []))
        columns += [(d, TABLE + "cell-range-address", "", f[1] if f else []) for d, f in zip(domains, found, strict=True)]
    if complete and series:
        _rebuild(chart, wb, cats_el, cats[1] if cats else [], columns)
    else:
        _follow_table(chart, cats_el, series, heads)
    return refs


def _text(cell, wb: Workbook) -> str:
    if cell is None or cell.kind is None:
        return ""
    style = wb.styles[cell.style] if 0 <= cell.style < len(wb.styles) else wb.styles[0]
    return shown(cell, style.numfmt, wb.date1904)[0]


def _number(cell, wb: Workbook) -> float | None:
    if cell is None:
        return None
    if cell.kind == "n":
        return float(cell.value)
    if cell.kind == "d":
        return datetime_to_serial(cell.value, wb.date1904)
    if cell.kind == "t":
        return timedelta_to_days(cell.value)
    if cell.kind == "b":
        return float(bool(cell.value))
    return None


def _rebuild(chart, wb: Workbook, cats_el, cats: list, columns: list) -> None:
    """The chart's table anew from the cells: the categories in its first column, then a column for each range."""
    for old in chart.findall(TABLE + "table"):
        chart.remove(old)
    longest = max([len(cats), *(len(c[3]) for c in columns)], default=0)
    table = ET.SubElement(chart, TABLE + "table", {TABLE + "name": "local-table"})

    def put(row, number: float | None, words: str) -> None:
        cell = ET.SubElement(row, TABLE + "table-cell", {OFFICE + "value": repr(number)} if number is not None else {})
        ET.SubElement(cell, TEXT + "p").text = words

    head = ET.SubElement(table, TABLE + "table-row")
    put(head, None, "")
    for _el, _attr, name, _cells in columns:
        put(head, None, name)
    for k in range(longest):
        row = ET.SubElement(table, TABLE + "table-row")
        put(row, None, _text(cats[k], wb) if k < len(cats) else "")
        for _el, _attr, _name, cells in columns:
            cell = cells[k] if k < len(cells) else None
            put(row, _number(cell, wb), _text(cell, wb))
    for i, (el, attr, _name, cells) in enumerate(columns, 1):
        el.set(attr, f"local-table.${col_letter(i)}$2:.${col_letter(i)}${len(cells) + 1}")
    if cats_el is not None:
        cats_el.set(TABLE + "cell-range-address", "local-table.$A$2")


def _follow_table(chart, cats_el, series: list, heads: list) -> None:
    """Addresses that name sheet cells point at the columns of the chart's own table instead: the one its cell says it
    stands for (svg:desc), else in the order such tables are written (categories, then domains, then values)."""
    where: dict = {}  # a range as written -> column of the table
    table = chart.find(TABLE + "table")
    if table is not None:
        for tr in list(table.iter(TABLE + "table-row"))[:2]:
            for column, cell in enumerate(tr):
                for desc in cell.iter(SVG + "desc"):
                    where.setdefault((desc.text or "").strip(), column)
    elif heads:
        return
    next_column = 1

    def point(el, attr) -> None:
        nonlocal next_column
        address = el.get(attr)
        if not address or address.startswith("local-table"):
            return
        column = where.get(address.strip())
        if column is None:
            column = next_column
        next_column = column + 1
        el.set(attr, f"local-table.${col_letter(column)}$2")

    if cats_el is not None and cats_el.get(TABLE + "cell-range-address"):
        address = cats_el.get(TABLE + "cell-range-address")
        if not address.startswith("local-table"):
            cats_el.set(TABLE + "cell-range-address", f"local-table.${col_letter(where.get(address.strip(), 0))}$2")
    for ser in series:
        for domain in ser.findall(CHART + "domain"):
            point(domain, TABLE + "cell-range-address")
        point(ser, CHART + "values-cell-range-address")
