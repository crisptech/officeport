"""How a workbook's formulas are worked out, where the formats start from other rules: OpenDocument compares text by case
and reads search criteria as regular expressions unless a document says otherwise (ODF 1.3 9.4.1), Excel never does."""

from __future__ import annotations

import math
import re

from .model import Workbook

STEPS, CHANGE = 100, 0.001  # Excel's own, when formulas may go in circles
PATTERNS = "Formulas searching by regular expressions or parts of cells: Excel searches by whole cells and * and ?"
CASE = "Formulas comparing text by upper and lower case: Excel takes both as the same"
_SEARCHING = re.compile(r"\b(?:COUNTIFS?|SUMIFS?|AVERAGEIFS?|MAXIFS|MINIFS|X?MATCH|[HVX]?LOOKUP|SEARCH|D(?:SUM|COUNTA?|GET|MAX|MIN|AVERAGE))\(")


def circles(steps, change) -> tuple:
    """(how many rounds, the change they stop at), within what Excel takes."""
    steps = min(max(int(steps), 1), 32767) if steps is not None else STEPS
    return steps, change if change is not None and math.isfinite(change) and 0 <= change < 1e9 else CHANGE


def odf_xml(wb: Workbook) -> str:
    inside = '<table:null-date table:date-value="1904-01-01"/>' if wb.date1904 else ""
    if wb.circles:
        inside += f'<table:iteration table:status="enable" table:steps="{wb.circles[0]}" table:maximum-difference="{wb.circles[1]:.12g}"/>'
    return ('<table:calculation-settings table:case-sensitive="false" table:automatic-find-labels="false" '
            'table:use-regular-expressions="false" table:use-wildcards="true"'
            + (' table:precision-as-shown="true"' if wb.as_shown else "") + (f">{inside}</table:calculation-settings>" if inside else "/>"))


def read_odf(wb: Workbook, el, q) -> tuple:
    """The settings element; whether it searches in a way Excel can't, and whether it compares by case."""
    said = {name: el.get(q("table", name)) for name in ("use-regular-expressions", "use-wildcards", "case-sensitive",
                                                        "search-criteria-must-apply-to-whole-cell", "precision-as-shown")}
    wb.as_shown = said["precision-as-shown"] == "true"
    turns = el.find(q("table", "iteration"))
    if turns is not None and turns.get(q("table", "status")) == "enable":
        steps, change = turns.get(q("table", "steps")) or "", turns.get(q("table", "maximum-difference"))
        try:
            change = float(change)
        except (TypeError, ValueError):
            change = None
        wb.circles = circles(int(steps) if re.fullmatch(r"[0-9]{1,9}", steps) else None, change)
    return (said["use-regular-expressions"] == "true" and said["use-wildcards"] != "true"
            or said["search-criteria-must-apply-to-whole-cell"] == "false"), said["case-sensitive"] == "true"


def told(wb: Workbook, patterns: bool, case: bool) -> None:
    """Names the formulas that Excel would work out by other rules."""
    if not patterns and not case:
        return
    for sheet in wb.sheets:
        for cells in sheet.rows.values():
            for cell in cells.values():
                f = cell.formula
                if f and patterns and _SEARCHING.search(f):
                    wb.note(PATTERNS)
                elif f and case and '"' in f and re.search(r"[=<>]", f):
                    wb.note(CASE)
