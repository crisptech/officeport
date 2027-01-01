"""Grouped rows and columns. Kept as runs (first, last, level) in order, with the rows or columns a closed group's button
stands at (SpreadsheetML's collapsed); OpenDocument has nested groups instead (ODF 1.3 9.2.4, 9.2.10)."""

from __future__ import annotations

from .model import MAX_COLS, MAX_ROWS, Outline, Sheet, Workbook

LEVELS = 7  # Excel's most
SIDE = "Totals above or before their groups: .ods has no word for it"
MANY = "Groups of rows past two million left out"
MOST = 2 * MAX_ROWS  # rows written for their group alone


def add(o: Outline, first: int, last: int, level: int) -> None:
    """The next run; what comes out of order is left out."""
    runs = o.runs
    if not level or last < first or runs and first <= runs[-1][1]:
        return
    if runs and runs[-1][1] == first - 1 and runs[-1][2] == min(level, LEVELS):
        runs[-1] = (runs[-1][0], last, runs[-1][2])
    else:
        runs.append((first, last, min(level, LEVELS)))


def bounds(o: Outline) -> set:
    """Where a run begins, or the first past one."""
    return {b for first, last, _level in o.runs for b in (first, last + 1)}


def rows(sheet: Sheet, wb: Workbook, left: list) -> set:
    """The rows that must be written for their group; left: [how many may still be]."""
    out: set = set()
    for first, last, _level in sheet.row_outline.runs:
        if last - first >= left[0]:
            wb.note(MANY)
            break
        left[0] -= last - first + 1
        out.update(range(first, last + 1))
    return out


class Levels:
    """The level of rows or columns asked for in order."""

    def __init__(self, o: Outline):
        self.runs, self.k = o.runs, 0

    def at(self, i: int) -> int:
        while self.k < len(self.runs) and self.runs[self.k][1] < i:
            self.k += 1
        return self.runs[self.k][2] if self.k < len(self.runs) and self.runs[self.k][0] <= i else 0


class Read:
    """The groups of an OpenDocument table's rows or columns, as they begin and end."""

    def __init__(self):
        self.o, self.open = Outline(), []

    def begin(self, shown: bool) -> None:
        self.open.append(shown)

    def end(self, at: int, most: int) -> None:
        if self.open and not self.open.pop() and at < most:
            self.o.closed.add(at)

    @property
    def hidden(self) -> bool:
        return not all(self.open)

    def add(self, first: int, last: int) -> None:
        add(self.o, first, last, len(self.open))


class Write:
    """The tags of an OpenDocument table's groups, and of its header rows or columns, which they may cut in parts."""

    def __init__(self, kind: str, o: Outline, hidden: set, titles: tuple, out: list):
        self.kind, self.o, self.hidden, self.titles, self.out = kind, o, hidden, titles, out
        self.levels, self.level, self.titled = Levels(o), 0, False

    def _shut(self, level: int) -> bool:
        """Whether the group of this level that begins with the run asked for last is closed."""
        runs, k = self.o.runs, self.levels.k
        first = runs[k][0]
        while k + 1 < len(runs) and runs[k + 1][0] == runs[k][1] + 1 and runs[k + 1][2] >= level:
            k += 1
        return first in self.hidden and not self.o.closed.isdisjoint((first - 1, runs[k][1] + 1))  # (some writers mark the other side)

    def at(self, i: int | None) -> None:
        """Before what begins at i, or with nothing more to come."""
        level = 0 if i is None else self.levels.at(i)
        titled = i is not None and self.titles[0] <= i <= self.titles[1]
        if self.titled and (level != self.level or not titled):
            self.out.append(f"</table:table-header-{self.kind}s>")
            self.titled = False
        while self.level > level:
            self.out.append(f"</table:table-{self.kind}-group>")
            self.level -= 1
        while self.level < level:
            self.level += 1
            self.out.append(f"<table:table-{self.kind}-group" + (' table:display="false">' if self._shut(self.level) else ">"))
        if titled and not self.titled:
            self.out.append(f"<table:table-header-{self.kind}s>")
            self.titled = True


def limits(sheet: Sheet) -> int:
    """How many columns the groups reach to."""
    return min(max((last + 1 for _f, last, _l in sheet.col_outline.runs), default=0), MAX_COLS)
