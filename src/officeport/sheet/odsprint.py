"""What is printed of an OpenDocument sheet, between its own attributes and the defined names SpreadsheetML has for it:
table:print-ranges and _xlnm.Print_Area; table:table-header-rows and -columns, the rows and columns on every page, and
_xlnm.Print_Titles; table:print="false", a sheet that is not printed (ODF 1.3 19.692, 19.693, 9.2.3, 9.2.7)."""

from __future__ import annotations

import re

from . import formula as fx
from .model import MAX_COLS, MAX_ROWS, Name, Sheet, Workbook, col_letter, col_number

AREA, TITLES = "_xlnm.Print_Area", "_xlnm.Print_Titles"
MAX_AREAS = 1024
_ADDRESS = re.compile(r"(?:'(?:[^']|'')*'|[^\s'])+")


def split(v: str) -> list[str]:
    """The addresses of a list, apart by spaces; a sheet's name in quotes may hold some."""
    return _ADDRESS.findall(v)


def ranges(formula: str) -> list:
    """Ranges of a print area or print titles on one sheet: (r1, c1, r2, c2), whole rows or columns as -1."""
    out = []
    for part in re.split(r",(?=(?:[^']*'[^']*')*[^']*$)", formula):
        part = part.strip()
        if "!" in part:
            part = part.rsplit("!", 1)[1]
        part = part.replace("$", "")
        m = re.fullmatch(r"([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?", part)
        if m:
            c1, r1 = col_number(m.group(1)), int(m.group(2)) - 1
            c2, r2 = (col_number(m.group(3)), int(m.group(4)) - 1) if m.group(3) else (c1, r1)
            if 0 <= r1 <= r2 < MAX_ROWS and 0 <= c1 <= c2 < MAX_COLS:
                out.append((r1, c1, r2, c2))
            continue
        m = re.fullmatch(r"(\d+):(\d+)", part)
        if m:
            out.append((int(m.group(1)) - 1, -1, int(m.group(2)) - 1, -1))
            continue
        m = re.fullmatch(r"([A-Z]{1,3}):([A-Z]{1,3})", part)
        if m:
            out.append((-1, col_number(m.group(1)), -1, col_number(m.group(2))))
    return out


def _cells(r1: int, c1: int, r2: int, c2: int) -> str:
    first, last = f"${col_letter(c1)}${r1 + 1}", f"${col_letter(c2)}${r2 + 1}"
    return first if first == last else f"{first}:{last}"


class Read:
    """One table's, as its elements come."""

    def __init__(self, said: str | None, printed: bool):
        self.said, self.printed = said, printed
        self.rows: list = []  # the first and the last of the header rows
        self.cols: list = []

    def titles(self, rows: bool, first: int, after: int) -> None:
        held = self.rows if rows else self.cols
        if after > first:
            held[:] = [min(first, *held[:1]), max(after - 1, *held[1:])] if held else [first, after - 1]

    def names(self, sheet: Sheet) -> list:
        """(name, formula) for the sheet."""
        own, out = fx.quote_sheet(sheet.name) + "!", []
        areas = []
        for part in split(self.said or "")[:MAX_AREAS]:
            areas += ranges(fx.from_odf("of:=[" + part + "]") or "")
        if areas:
            out.append((AREA, ",".join(own + _cells(max(r1, 0), max(c1, 0), r2 if r2 >= 0 else MAX_ROWS - 1, c2 if c2 >= 0 else MAX_COLS - 1)
                                       for r1, c1, r2, c2 in areas)))
        titles = []
        if self.cols and self.cols[1] < MAX_COLS:
            titles.append(f"{own}${col_letter(self.cols[0])}:${col_letter(self.cols[1])}")
        if self.rows and self.rows[1] < MAX_ROWS:
            titles.append(f"{own}${self.rows[0] + 1}:${self.rows[1] + 1}")
        if titles:
            out.append((TITLES, ",".join(titles)))
        return out


def finish(wb: Workbook, read: list) -> None:
    """The sheets' names; read: a Read for each sheet. A workbook that came from SpreadsheetML has the names as well: what
    the table says counts."""
    for i, (sheet, one) in enumerate(zip(wb.sheets, read, strict=True)):
        said = one.names(sheet)
        told = {name for name, _f in said}
        if said:
            wb.names = [n for n in wb.names if n.sheet != i or n.name not in told]
            wb.names += [Name(name, f, i) for name, f in said]
        sheet.printed = one.printed or any(n.sheet == i and n.name == AREA for n in wb.names)
    if not any(sheet.printed for sheet in wb.sheets):  # none is: then all are
        for sheet in wb.sheets:
            sheet.printed = True


class Write:
    """What a table says of a sheet; left: its names that have no words here."""

    def __init__(self, wb: Workbook, index: int):
        sheet = wb.sheets[index]
        self.told = set()  # the names said this way
        areas, self.rows, self.cols = [], None, None
        for n in wb.names:
            if n.sheet != index or n.name not in (AREA, TITLES):
                continue
            found = ranges(n.formula)
            if n.name == AREA and found and all(r[0] >= 0 and r[1] >= 0 for r in found):
                areas += found
                self.told.add(AREA)
            elif n.name == TITLES:
                for r1, c1, r2, c2 in found:
                    if c1 < 0 and 0 <= r1 <= r2 < MAX_ROWS:
                        self.rows = (r1, r2)
                        self.told.add(TITLES)
                    elif r1 < 0 and 0 <= c1 <= c2 < MAX_COLS:
                        self.cols = (c1, c2)
                        self.told.add(TITLES)
        own = "'" + sheet.name.replace("'", "''") + "'" if re.search(r"[^\w¡-￿]", sheet.name) else sheet.name
        said = " ".join(f"{own}.{col_letter(c1)}{r1 + 1}:{own}.{col_letter(c2)}{r2 + 1}" for r1, c1, r2, c2 in areas)
        self.ranges = said
        self.printed = sheet.printed
