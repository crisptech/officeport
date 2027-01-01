"""Hyperlinks of cells: Sheet.links holds (first row, first column, last row, last column, where it goes), where it goes
being an address or a place in the workbook as SpreadsheetML writes it, with "#" before it ("#'Sheet 1'!A1").

Sources: ECMA-376 Part 1 18.3.1.47 (hyperlink), [MS-XLSB] 2.4.703 (BrtHLink), [MS-XLS] 2.4.140 (HLink) with the Hyperlink
Object of [MS-OSHARED] 2.3.7, OpenDocument 1.3 6.1.8 (text:a)."""

from __future__ import annotations

import re
import struct

from ..model import kept_link
from .formula import quote_sheet
from .model import MAX_COLS, MAX_ROWS, col_number

MAX_LINKS = 65530  # what Excel takes on a sheet
_FORMULA = re.compile(r'\s*HYPERLINK\(\s*"((?:[^"]|"")*)"\s*[,)]', re.IGNORECASE)
_PLACE = re.compile(r"(?:('(?:[^']|'')+'|[^'!]+)!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::.*)?$")
_URL_MONIKER = bytes.fromhex("E0C9EA79F9BACE118C8200AA004BA90B")
_FILE_MONIKER = bytes.fromhex("0303000000000000C000000000000046")


def add(sheet, r1: int, c1: int, r2: int, c2: int, target: str | None) -> None:
    if target and len(sheet.links) < MAX_LINKS and 0 <= r1 <= r2 < MAX_ROWS and 0 <= c1 <= c2 < MAX_COLS:
        sheet.links.append((r1, c1, r2, c2, target))


def joined(address: str | None, place: str | None) -> str:
    """An address and the place in it."""
    return (address or "") + (f"#{place.removeprefix('#')}" if place else "")


def kept(sheet) -> list:
    """The links another file may hold: any but those that run something."""
    return [link for link in sheet.links if kept_link(link[4])]


def of_formula(formula: str | None) -> str | None:
    """Where =HYPERLINK("address", ...) goes, when the address is written out."""
    m = _FORMULA.match(formula) if formula else None
    return m.group(1).replace('""', '"') or None if m else None


def place(target: str, names=()) -> tuple | None:
    """A place in the workbook: (sheet's name or None for the same sheet, row, column), 0-based; `names` are the
    workbook's defined names."""
    where = target.removeprefix("#").removeprefix("=")
    m = _PLACE.match(where)
    if m is None:
        named = next((n.formula for n in names if n.name.lower() == where.lower()), None)
        m = _PLACE.match(named) if named else None
        if m is None:
            return None
    sheet, col, row = m.groups()
    if sheet and sheet[0] == "'":
        sheet = sheet[1:-1].replace("''", "'")
    r, c = int(row) - 1, col_number(col.upper())
    return (sheet, r, c) if 0 <= r < MAX_ROWS and 0 <= c < MAX_COLS else None


def from_odf(address: str) -> str:
    """OpenDocument's address of a link: "#Sheet1.A1" for a place, one level up for the document's own folder."""
    m = re.match(r"#\$?('(?:[^']|'')+'|[^'.]+)\.(\$?[A-Za-z]{1,3}\$?\d+.*)$", address)
    return f"#{m.group(1)}!{m.group(2)}" if m else address.removeprefix("../")


def to_odf(target: str, names=()) -> str:
    if target.startswith("#"):
        found = place(target, names)
        if found is None:
            return target
        sheet, r, c = found
        letters, n = "", c + 1
        while n:
            n, k = divmod(n - 1, 26)
            letters = chr(65 + k) + letters
        return f"#{quote_sheet(sheet)}.{letters}{r + 1}" if sheet else f"#{letters}{r + 1}"
    if not target.startswith("/") and not re.match(r"[A-Za-z][A-Za-z0-9+.-]*:", target):
        return "../" + target.replace("\\", "/")
    return target


def _string(d: bytes, p: int) -> tuple[str, int]:
    n = struct.unpack_from("<I", d, p)[0]
    end = p + 4 + 2 * n
    if end > len(d):
        raise ValueError
    return d[p + 4:end].decode("utf-16-le", "replace").split("\0", 1)[0], end


def hlink_object(d: bytes, p: int = 0) -> str | None:
    """Where a Hyperlink Object ([MS-OSHARED] 2.3.7.1) goes; None when it can't be read."""
    try:
        version, flags = struct.unpack_from("<II", d, p)
        if version != 2:
            return None
        p += 8
        address, where = None, None
        for bit in (0x10, 0x80):  # its text, the frame it opens in
            if flags & bit:
                _text, p = _string(d, p)
        if flags & 1 and flags & 0x100:
            address, p = _string(d, p)
        elif flags & 1:
            kind, p = d[p:p + 16], p + 16
            if kind == _URL_MONIKER:
                size = struct.unpack_from("<I", d, p)[0]
                address = d[p + 4:p + 4 + size].decode("utf-16-le", "replace").split("\0", 1)[0]
                p += 4 + size
            elif kind == _FILE_MONIKER:
                up, size = struct.unpack_from("<HI", d, p)
                address = d[p + 6:p + 6 + size].split(b"\0", 1)[0].decode("cp1252", "replace")
                p += 6 + size + 24
                more = struct.unpack_from("<I", d, p)[0]
                if more:  # the path again in Unicode, when the code page couldn't hold it
                    size = struct.unpack_from("<I", d, p + 4)[0]
                    address = d[p + 10:p + 10 + size].decode("utf-16-le", "replace")
                p += 4 + more
                address = "../" * min(up, 32) + address.replace("\\", "/")
            else:
                return None  # another kind of moniker: what follows it can't be found
        if flags & 8:
            where, p = _string(d, p)
    except (struct.error, ValueError):
        return None
    return joined(address, where) or None
