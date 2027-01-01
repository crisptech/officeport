"""The cells a chart's series come from. A writer keeps a reference only when its sheet is written and what stands in
the cells agrees with the values the chart holds; otherwise the values are written as they are."""

from __future__ import annotations

import math
import re

from .. import chart as charts
from ..xychart import xs_of
from .drawing import _REF
from .formula import quote_sheet, to_odf
from .model import MAX_COLS, MAX_ROWS, Cell, Workbook, col_letter, col_number, datetime_to_serial, timedelta_to_days
from .shown import shown

_MAX = 2000  # as many points as a writer puts into a chart
_R1C1 = re.compile(r"[Rr]\d*([Cc]\d*)?|[Cc]\d*")


def _same(a: float, b: float) -> bool:
    return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-12)


def _address(formula: str | None) -> str | None:
    """"Sheet1!$A$1:$A$3" as "$Sheet1.$A$1:.$A$3"."""
    return None if formula is None else to_odf(formula)[5:-1]


class Linker:
    """`left` is set when something a chart would have linked stays a value."""

    def __init__(self, wb: Workbook):
        self.wb = wb
        self.sheets = {s.name.lower(): s for s in reversed(wb.sheets)}
        self.left = False

    def cells(self, formula: str) -> tuple | None:
        """(sheet, [cell or None, ...], (first row, first column, last row, last column)) of one row or column of cells
        that are all shown; None for anything else: another workbook's, a name, a union, a block."""
        m = _REF.match((formula or "").strip())
        if not m:
            return None
        sheet = self.sheets.get(((m.group(1) or "").replace("''", "'") or m.group(2)).lower())
        if sheet is None:
            return None
        c1, r1 = col_number(m.group(3)), int(m.group(4)) - 1
        c2, r2 = (col_number(m.group(5)), int(m.group(6)) - 1) if m.group(5) else (c1, r1)
        if not (0 <= r1 <= r2 < MAX_ROWS and 0 <= c1 <= c2 < MAX_COLS) or (r1 != r2 and c1 != c2):
            return None
        if (r2 - r1 + 1) * (c2 - c1 + 1) > _MAX:
            return None
        rows, cols = range(r1, r2 + 1), range(c1, c2 + 1)
        # a chart leaves out what is hidden: linked, it would lose points it shows now
        if any(map(sheet.hides, rows)) or any(c in sheet.col_hidden for c in cols):
            return None
        return sheet, [sheet.cell(r, c) for r in rows for c in cols], (r1, c1, r2, c2)

    @staticmethod
    def formula(sheet, area: tuple) -> str:
        r1, c1, r2, c2 = area
        name = quote_sheet(sheet.name)
        if name == sheet.name and _R1C1.fullmatch(name):
            name = f"'{name}'"
        first = f"${col_letter(c1)}${r1 + 1}"
        return f"{name}!{first}" if (r1, c1) == (r2, c2) else f"{name}!{first}:${col_letter(c2)}${r2 + 1}"

    def _number(self, cell: Cell) -> float | None:
        if cell.kind == "n":
            return float(cell.value)
        if cell.kind == "d":
            return datetime_to_serial(cell.value, self.wb.date1904)
        if cell.kind == "t":
            return timedelta_to_days(cell.value)
        return None

    def _text(self, cell: Cell) -> str:
        style = self.wb.styles[cell.style] if 0 <= cell.style < len(self.wb.styles) else self.wb.styles[0]
        return shown(cell, style.numfmt, self.wb.date1904)[0]

    def _value_fits(self, value, cell: Cell | None) -> bool:
        if cell is None or cell.kind is None:
            return value is None or cell is not None and cell.formula is not None  # no result kept: nothing to compare
        x = self._number(cell)
        if x is not None:
            return value is not None and _same(float(value), x)
        if cell.kind == "b":
            return value is None or float(value) in (0.0, float(bool(cell.value)))
        return value is None or float(value) == 0.0  # text and errors count as nothing

    def _word_fits(self, word: str, cell: Cell | None, fmt: str) -> bool:
        if cell is None or cell.kind is None:
            return not word or cell is not None and cell.formula is not None
        said = self._text(cell)
        if word in (said, said.strip(), str(cell.value)):
            return True
        x = self._number(cell)
        if x is None:
            return False
        try:
            if _same(float(word), x):
                return True
        except ValueError:
            pass
        return word in (charts.number(x, fmt), f"{x:g}")

    def odf(self, ch) -> dict | None:
        """The cells of a whole chart as OpenDocument addresses: {"categories": address or None, "series": [(values,
        label or None, [domains])]}. A chart linked to its document takes nothing from its own table, so it is None
        unless every part it has can be linked."""
        paired = ch.kind in ("scatter", "bubble")
        if any(bars.kind == "cust" for s in ch.series for bars in s.errors):
            return None  # their values are in the chart's own table only
        series = []
        for s in ch.series:
            values = (self.numbers(s.size_ref, s.sizes, True) if ch.kind == "bubble"
                      else self.numbers(s.val_ref, s.vals, True))
            domains = []
            if paired:
                if ch.kind == "bubble":
                    domains.append(self.numbers(s.val_ref, s.vals, True))
                if any(x is not None for x in s.xs):
                    domains.append(self.numbers(s.cat_ref, xs_of(s), True))
                elif ch.kind == "bubble":
                    return None
            label = self.name(s.name_ref, s.name) if s.name else None
            if values is None or None in domains or s.name and label is None:
                return None
            series.append((_address(values), _address(label), [_address(d) for d in domains]))
        categories = None
        cats = [] if paired or not ch.series else ["" if c is None else str(c) for c in ch.series[0].cats]
        if cats:
            categories = self.words(ch.series[0].cat_ref, cats, ch.series[0].cat_fmt)
            if categories is None:
                return None
        return {"categories": _address(categories), "series": series} if series else None

    def numbers(self, ref: str, values: list, wanted: bool) -> str | None:
        """The formula for a series' values when the cells agree. `wanted`: these are the series' own values, which
        are missed when they stay as they are."""
        found = self.cells(ref) if ref else None
        if found is not None and len(found[1]) == len(values):
            try:
                if all(self._value_fits(v, cell) for v, cell in zip(values, found[1], strict=True)):
                    return self.formula(found[0], found[2])
            except (TypeError, ValueError, ArithmeticError, AttributeError):
                pass
        self.left = self.left or wanted or bool(ref)
        return None

    def words(self, ref: str, words: list, fmt: str = "General") -> str | None:
        """The formula for categories when the cells agree."""
        if not ref:
            return None
        found = self.cells(ref)
        if found is not None and len(found[1]) == len(words):
            try:
                if all(self._word_fits(w, cell, fmt) for w, cell in zip(words, found[1], strict=True)):
                    return self.formula(found[0], found[2])
            except (TypeError, ValueError, ArithmeticError, AttributeError):
                pass
        self.left = True
        return None

    def name(self, ref: str, name: str) -> str | None:
        """The formula for a series' name: one cell that says it."""
        if not ref:
            return None
        found = self.cells(ref)
        if found is not None and len(found[1]) == 1 and found[1][0] is not None and self._word_fits(name, found[1][0], "General"):
            return self.formula(found[0], found[2])
        self.left = True
        return None
