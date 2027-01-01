"""What the workbook model holds beside the cells that a CSV file or a page cannot: named for the report."""

from __future__ import annotations

from collections import Counter

from .model import Workbook


def held(wb: Workbook) -> Counter:
    """By the line that names it, how much of it the workbook holds."""
    counts = Counter()
    for s in wb.sheets:
        counts["Comments left out"] += len(s.notes)
        counts["Data validation left out"] += bool(s.validations)
        counts["Filters left out"] += s.autofilter is not None or s.sort is not None
        counts["Sheet protection left out"] += s.protection is not None
    return +counts
