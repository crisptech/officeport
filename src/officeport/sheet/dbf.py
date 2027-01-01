"""dBASE tables (.dbf: dBASE III to 7, FoxPro and Visual FoxPro): the field names as a header row, the records
below with their types (text, numbers, dates, logicals, Visual FoxPro integers, doubles, currency and times),
text in the table's code page. Deleted records are left out; memo fields (kept in a .dbt or .fpt beside the
table) are left out with a note."""

from __future__ import annotations

import datetime as dt
import math
import struct
from pathlib import Path

from ..errors import OfficeportError
from .model import MAX_CELLS, MAX_COLS, MAX_ROWS, Cell, Font, Sheet, Style, StyleTable, Workbook, naive

MAX_BYTES = 1 << 30

# the language driver id at byte 29 -> code page (dBASE and Visual FoxPro tables)
LDID = {
    0x01: "cp437", 0x02: "cp850", 0x03: "cp1252", 0x04: "mac_roman", 0x08: "cp865", 0x09: "cp437", 0x0A: "cp850",
    0x0B: "cp437", 0x0D: "cp437", 0x0E: "cp850", 0x0F: "cp437", 0x10: "cp850", 0x11: "cp437", 0x12: "cp850",
    0x13: "cp932", 0x14: "cp850", 0x15: "cp437", 0x16: "cp850", 0x17: "cp865", 0x18: "cp437", 0x19: "cp437",
    0x1A: "cp850", 0x1B: "cp437", 0x1C: "cp863", 0x1D: "cp850", 0x1F: "cp852", 0x22: "cp852", 0x23: "cp852",
    0x24: "cp860", 0x25: "cp850", 0x26: "cp866", 0x37: "cp850", 0x40: "cp852", 0x4D: "cp936", 0x4E: "cp949",
    0x4F: "cp950", 0x50: "cp874", 0x57: "cp1252", 0x58: "cp1252", 0x59: "cp1252", 0x64: "cp852", 0x65: "cp866",
    0x66: "cp865", 0x67: "cp861", 0x6A: "cp737", 0x6B: "cp857", 0x6C: "cp863", 0x78: "cp950", 0x79: "cp949",
    0x7A: "cp936", 0x7B: "cp932", 0x7C: "cp874", 0x7D: "cp1255", 0x7E: "cp1256", 0x86: "cp737", 0x87: "cp852",
    0x88: "cp857", 0x96: "mac_cyrillic", 0x97: "mac_latin2", 0x98: "mac_greek", 0xC8: "cp1250", 0xC9: "cp1251",
    0xCA: "cp1254", 0xCB: "cp1253", 0xCC: "cp1257",
}


def read(path: str | Path, encoding: str | None = None) -> Workbook:
    path = Path(path)
    try:
        if path.stat().st_size > MAX_BYTES:
            raise OfficeportError("The table is too large")
        data = path.read_bytes()
    except OSError as e:
        raise OfficeportError(f"The file cannot be read ({type(e).__name__})") from None
    if len(data) < 33:
        raise OfficeportError("Not a dBASE table: too short")
    version = data[0]
    if version & 0x07 not in (2, 3, 4, 5) and version not in (0x30, 0x31, 0x32, 0xF5, 0xFB, 0x43, 0x63, 0x83, 0x8B,
                                                             0xCB, 0xE5):
        raise OfficeportError("Not a dBASE table")
    n_records, header_len, record_len = struct.unpack_from("<IHH", data, 4)
    if header_len < 33 or header_len > len(data) or record_len < 1:
        raise OfficeportError("Not a dBASE table: the header doesn't fit")
    enc = encoding or LDID.get(data[29], "cp1252")
    level7 = version & 0x07 == 4 and version != 0x30
    field_start, field_size = (68, 48) if level7 else (32, 32)
    fields = []
    pos = field_start
    offset = 1
    while pos + field_size <= header_len and data[pos] != 0x0D:
        if level7:
            name = data[pos:pos + 32].split(b"\0")[0]
            ftype = chr(data[pos + 32])
            flen, fdec = data[pos + 33], data[pos + 34]
        else:
            name = data[pos:pos + 11].split(b"\0")[0]
            ftype = chr(data[pos + 11])
            flen, fdec = data[pos + 16], data[pos + 17]
        fields.append((name.decode(enc, "replace").strip(), ftype.upper(), flen, fdec, offset))
        offset += flen
        pos += field_size
        if len(fields) > 2048:
            raise OfficeportError("Not a dBASE table: too many fields")
    if not fields:
        raise OfficeportError("The table has no fields")
    if offset > record_len + 1 or offset > record_len and record_len < offset - 1:
        raise OfficeportError("The table's fields don't fit its records")
    fields = [f for f in fields if f[0] != "_NullFlags" and f[1] != "0"]
    wb = Workbook()
    table = StyleTable(wb)
    head = table.index(Style(font=Font(bold=True)))
    styles = {"D": table.index(Style(numfmt="yyyy-mm-dd")), "T": table.index(Style(numfmt="yyyy-mm-dd hh:mm:ss")),
              "Y": table.index(Style(numfmt="#,##0.0000"))}
    num_styles: dict[int, int] = {}
    sheet = Sheet(name=(path.stem or "Sheet1")[:31])
    if len(fields) > MAX_COLS:
        raise OfficeportError("The table has more fields than a sheet has columns")
    sheet.rows[0] = {c: Cell(f[0], "s", style=head) for c, f in enumerate(fields)}
    memo = sum(1 for f in fields if f[1] in ("M", "G", "P") or (f[1] == "B" and version not in (0x30, 0x31, 0x32)))
    if memo:
        wb.note("Memo, picture and binary fields left out (they are kept in a file beside the table)")
    r = 1
    pos = header_len
    deleted = 0
    cells = 0
    for _ in range(n_records):
        if pos + record_len > len(data):
            wb.note("The table ends before its last records")
            break
        rec = data[pos:pos + record_len]
        pos += record_len
        if rec[0] == 0x1A:
            break
        if rec[0] == 0x2A:  # "*": deleted
            deleted += 1
            continue
        if r >= MAX_ROWS:
            wb.note(f"Records past {MAX_ROWS - 1:,} left out")
            break
        row = {}
        for c, (_name, ftype, flen, fdec, off) in enumerate(fields):
            raw = rec[off:off + flen]
            cell = _value(raw, ftype, fdec, enc, version)
            if cell is None:
                continue
            if ftype in styles:
                cell.style = styles[ftype]
            elif ftype in ("N", "F") and cell.kind == "n" and fdec:
                st = num_styles.get(fdec)
                if st is None:
                    st = num_styles[fdec] = table.index(Style(numfmt="0." + "0" * min(fdec, 30)))
                cell.style = st
            row[c] = cell
        if row:
            sheet.rows[r] = row
            cells += len(row)
            if cells > MAX_CELLS:
                raise OfficeportError("The table has too many cells")
        r += 1
    if deleted:
        wb.note("Deleted records left out", deleted)
    wb.sheets.append(sheet)
    return wb


def _value(raw: bytes, ftype: str, fdec: int, enc: str, version: int) -> Cell | None:
    if ftype in ("C", "V"):
        s = raw.decode(enc, "replace").rstrip(" \0")
        return Cell(s, "s") if s else None
    if ftype in ("N", "F"):
        s = raw.decode("ascii", "replace").strip(" \0")
        if not s or set(s) <= {"*", "?"}:
            return None
        try:
            x = float(s)
        except ValueError:
            return Cell(s, "s")
        if not fdec and "." not in s and "e" not in s.lower() and abs(x) < 2**53:
            return Cell(int(x), "n")
        return Cell(x, "n")
    if ftype == "D":
        s = raw.decode("ascii", "replace").strip(" \0")
        if len(s) != 8 or not s.isdigit() or s == "00000000":
            return None
        try:
            return Cell(naive(int(s[:4]), int(s[4:6]), int(s[6:])), "d")
        except ValueError:
            return Cell(s, "s")
    if ftype == "L":
        ch = raw[:1].upper()
        if ch in (b"T", b"Y"):
            return Cell(True, "b")
        if ch in (b"F", b"N"):
            return Cell(False, "b")
        return None
    if ftype in ("I", "+") and len(raw) == 4:
        v = struct.unpack("<i", raw)[0]
        if ftype == "+" or version in (0x30, 0x31, 0x32):
            return Cell(v, "n")
        return Cell(v, "n")
    if ftype in ("B", "O") and len(raw) == 8 and (ftype == "O" or version in (0x30, 0x31, 0x32)):
        x = struct.unpack("<d", raw)[0]
        return Cell(x, "n") if math.isfinite(x) else None
    if ftype == "Y" and len(raw) == 8:
        return Cell(struct.unpack("<q", raw)[0] / 10000, "n")
    if ftype == "T" and len(raw) == 8:  # Visual FoxPro: Julian day and milliseconds
        day, ms = struct.unpack("<ii", raw)
        if day <= 0:
            return None
        try:
            d = dt.datetime.fromordinal(day - 1721425) + dt.timedelta(milliseconds=ms)
        except (ValueError, OverflowError):
            return None
        return Cell(d, "d")
    return None
