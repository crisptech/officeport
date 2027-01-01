"""Spreadsheets on one workbook model: .xlsx, .xlsm and .xltx (SpreadsheetML), .xlsb ([MS-XLSB]), .ods
(OpenDocument), .csv and .dbf read; .xlsx, .ods and .csv written.

    wb = officeport.sheet.read("in.xlsb")
    officeport.sheet.write(wb, "out.ods")
    wb.lost  # what the source had that the model doesn't keep, by line, with counts

Damaged or hostile files give an OfficeportError, within bounded time and memory."""

from __future__ import annotations

import os
import struct
import zlib
from pathlib import Path

from ..errors import OfficeportError
from .condwrite import LEFT_OUT as CONDITIONS
from .model import RICH, Align, Border, Cell, Fill, Font, Name, Page, Sheet, Side, Style, Workbook

__all__ = ["READS", "WRITES", "Align", "Border", "Cell", "Fill", "Font", "Name", "Page", "Sheet", "Side", "Style",
           "Workbook", "read", "write"]

READS = ("xlsx", "xlsm", "xltx", "xltm", "xlsb", "ods", "ots", "csv", "tsv", "dbf", "xls", "xlt")
WRITES = ("xlsx", "ods", "csv", "tsv")


def _kind(path: Path, fmt: str | None) -> str:
    fmt = (fmt or path.suffix.lstrip(".")).lower()
    if fmt not in READS and fmt not in WRITES:
        raise OfficeportError(f"Not a spreadsheet kind officeport reads or writes: {fmt or '(none)'}")
    return fmt


def read(path: str | Path, fmt: str | None = None) -> Workbook:
    """The workbook in a file; fmt is the file's kind (taken from its extension when None)."""
    path = Path(path)
    kind = _kind(path, fmt)
    try:
        if kind in ("xlsx", "xlsm", "xltx", "xltm"):
            from . import xlsx
            return xlsx.read(path)
        if kind == "xlsb":
            from . import xlsb
            return xlsb.read(path)
        if kind in ("xls", "xlt"):
            from . import xls
            return xls.read(path)
        if kind in ("ods", "ots"):
            from . import ods
            return ods.read(path)
        if kind in ("csv", "tsv"):
            from . import textsheet
            return textsheet.read(path, "\t" if kind == "tsv" else None)
        if kind == "dbf":
            from . import dbf
            return dbf.read(path)
    except OfficeportError:
        raise
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, zlib.error, UnicodeError) as e:
        # values in a damaged file the reader can't work with: an error for the person, not a crash
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The spreadsheet can't be read ({type(e).__name__})") from None
    raise OfficeportError(f"officeport doesn't read {kind} files")


def write(wb: Workbook, path: str | Path, fmt: str | None = None) -> None:
    path = Path(path)
    kind = _kind(path, fmt)
    rich = sum(len(s.rich) for s in wb.sheets)
    if rich and kind not in ("xlsx", "ods"):
        wb.lost[RICH] = max(wb.lost[RICH], rich)
    if kind in ("csv", "tsv"):
        from .kept import held
        if len(wb.sheets) > 1:
            wb.lost["Sheets left out"] = max(wb.lost["Sheets left out"], len(wb.sheets) - 1)
        for line, count in held(wb).items():
            wb.lost[line] = max(wb.lost[line], count)
    if kind == "xlsx":
        from . import xlsx
        xlsx.write(wb, path)
    elif kind == "ods":
        from . import ods
        ods.write(wb, path)
    elif kind in ("csv", "tsv"):
        from . import textsheet
        blocks = sum(len(s.conditions) for s in wb.sheets)
        if blocks:  # a writer before this one may have taken the readers' note back
            wb.lost[CONDITIONS] = max(wb.lost[CONDITIONS], blocks)
        drawn = sum(len(s.drawings) for s in wb.sheets)
        if drawn:
            line = "Charts, pictures and shapes left out"  # drawwrite.LEFT_OUT, without loading what draws
            wb.lost[line] = max(wb.lost[line], drawn)
        textsheet.write(wb, path, delimiter="\t" if kind == "tsv" else ",")
    else:
        raise OfficeportError(f"officeport doesn't write {kind} files")
