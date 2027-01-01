"""Comma-separated text (RFC 4180, and the semicolon, tab and bar kinds): read with its encoding and delimiter
found, values typed (numbers, ISO dates and times, TRUE/FALSE); written as UTF-8 with the values themselves."""

from __future__ import annotations

import codecs
import csv
import datetime as dt
import io
import re
from pathlib import Path

from ..errors import OfficeportError
from .model import MAX_CELLS, MAX_COLS, MAX_ROWS, Cell, Sheet, Style, StyleTable, Workbook, naive

MAX_BYTES = 512 << 20
_INT = re.compile(r"[-+]?(?:0|[1-9]\d{0,14})$")
_FLOAT = re.compile(r"[-+]?(?:(?:0|[1-9]\d*)\.\d+|\.\d+|(?:0|[1-9]\d*)(?:\.\d*)?[eE][-+]?\d{1,3})$")
_DATE = re.compile(r"(\d{4})-(\d{2})-(\d{2})$")
_DATETIME = re.compile(r"(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2})(\.\d{1,6})?)?$")
_TIME = re.compile(r"(\d{1,2}):(\d{2}):(\d{2})$")


def decode(data: bytes) -> str:
    """Text of a file: a byte order mark decides; else UTF-8 when it is valid, else Windows-1252."""
    if data.startswith(codecs.BOM_UTF8):
        return data[3:].decode("utf-8", "replace")
    if data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return data.decode("utf-16", "replace")
    if len(data) >= 4 and data[1] == 0 and data[3] == 0 and data[0] != 0:
        return data.decode("utf-16-le", "replace")
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode("cp1252", "replace")


def sniff(text: str) -> str:
    """The delimiter: the candidate found the same number of times (and most often) on the first lines."""
    lines = []
    quoted = False
    cur = []
    for ch in text[:65536]:
        if ch == '"':
            quoted = not quoted
        if ch == "\n" and not quoted:
            lines.append("".join(cur))
            cur = []
            if len(lines) >= 50:
                break
        elif not quoted:
            cur.append(ch)
    if cur and len(lines) < 50:
        lines.append("".join(cur))
    lines = [ln for ln in lines if ln.strip()]
    best, best_score = ",", (0, 0)
    for d in (",", ";", "\t", "|"):
        counts = [ln.count(d) for ln in lines]
        if not counts or max(counts) == 0:
            continue
        common = max(set(counts), key=counts.count)
        score = (counts.count(common) if common else 0, common)
        if score > best_score:
            best, best_score = d, score
    return best


_FIRST = frozenset("0123456789+-.TtFf")


def typed(s: str, styles: dict) -> Cell | None:
    if s == "":
        return None
    t = s.strip()
    if not t or t[0] not in _FIRST:
        return Cell(s, "s")
    if _INT.match(t):
        return Cell(int(t), "n")
    if _FLOAT.match(t):
        mantissa = t.split("e")[0].split("E")[0]
        digits = len(mantissa.replace("+", "").replace("-", "").replace(".", "").lstrip("0"))
        if digits <= 15:
            try:
                return Cell(float(t), "n")
            except ValueError:
                pass
    if ":" not in t and "-" not in t:
        if t.upper() in ("TRUE", "FALSE"):
            return Cell(t.upper() == "TRUE", "b")
        return Cell(s, "s")
    m = _DATE.match(t)
    if m:
        try:
            return Cell(naive(int(m.group(1)), int(m.group(2)), int(m.group(3))), "d", style=styles["date"])
        except ValueError:
            pass
    m = _DATETIME.match(t)
    if m:
        try:
            frac = m.group(7)
            d = naive(*(int(m.group(i)) for i in range(1, 6)), int(m.group(6) or 0),
                      int((frac or ".0")[1:].ljust(6, "0")))
            return Cell(d, "d", style=styles["datetime"])
        except ValueError:
            pass
    m = _TIME.match(t)
    if m and int(m.group(2)) < 60 and int(m.group(3)) < 60 and int(m.group(1)) < 24:
        return Cell(dt.timedelta(hours=int(m.group(1)), minutes=int(m.group(2)), seconds=int(m.group(3))), "t",
                    style=styles["time"])
    if t.upper() in ("TRUE", "FALSE"):
        return Cell(t.upper() == "TRUE", "b")
    return Cell(s, "s")


def read(path: str | Path, delimiter: str | None = None, text: str | None = None) -> Workbook:
    path = Path(path)
    if text is None:
        try:
            size = path.stat().st_size
            if size > MAX_BYTES:
                raise OfficeportError("The text file is too large")
            data = path.read_bytes()
        except OSError as e:
            raise OfficeportError(f"The file cannot be read ({type(e).__name__})") from None
        text = decode(data)
    if "\0" in text[:4096]:
        raise OfficeportError("Not a text file")
    delim = delimiter or sniff(text)
    wb = Workbook()
    table = StyleTable(wb)
    styles = {"date": table.index(Style(numfmt="yyyy-mm-dd")),
              "datetime": table.index(Style(numfmt="yyyy-mm-dd hh:mm:ss")),
              "time": table.index(Style(numfmt="hh:mm:ss"))}
    sheet = Sheet(name=(path.stem or "Sheet1")[:31])
    total = 0
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delim)
    try:
        for r, row in enumerate(reader):
            if r >= MAX_ROWS:
                wb.note(f"Rows past {MAX_ROWS:,} left out")
                break
            cells = {}
            for c, value in enumerate(row[:MAX_COLS]):
                cell = typed(value, styles)
                if cell is not None:
                    cells[c] = cell
            if len(row) > MAX_COLS:
                wb.note(f"Columns past {MAX_COLS:,} left out")
            if cells:
                sheet.rows[r] = cells
                total += len(cells)
                if total > MAX_CELLS:
                    raise OfficeportError("The file has too many cells")
    except csv.Error as e:
        raise OfficeportError(f"The text can't be read as a table ({e})") from None
    wb.sheets.append(sheet)
    return wb


def _number(x) -> str:
    if isinstance(x, bool):
        return "TRUE" if x else "FALSE"
    if isinstance(x, int):
        return str(x)
    if x.is_integer() and abs(x) < 1e15:
        return str(int(x))
    s = f"{x:.15g}"
    return s


def value_text(cell: Cell) -> str:
    v, k = cell.value, cell.kind
    if k is None or v is None:
        return ""
    if k == "n":
        return _number(v)
    if k == "b":
        return "TRUE" if v else "FALSE"
    if k == "d":
        if isinstance(v, dt.datetime) and (v.hour or v.minute or v.second or v.microsecond):
            return v.isoformat(sep=" ", timespec="seconds")
        return (v.date() if isinstance(v, dt.datetime) else v).isoformat()
    if k == "t":
        total = round(v.total_seconds())
        sign = "-" if total < 0 else ""
        total = abs(total)
        return f"{sign}{total // 3600:02d}:{total % 3600 // 60:02d}:{total % 60:02d}"
    return str(v)


def write(wb: Workbook, path: str | Path, sheet: int | None = None, delimiter: str = ",") -> None:
    """The first sheet (or the one asked for), as UTF-8 with a byte order mark (so Excel reads its accents)."""
    if not wb.sheets:
        raise OfficeportError("A workbook needs at least one sheet")
    s: Sheet = wb.sheets[sheet if sheet is not None else 0]
    path = Path(path)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=delimiter, lineterminator="\r\n")
        last = -1
        for r, cells in s.sorted_rows():
            for _ in range(r - last - 1):
                w.writerow([])
            width = cells[-1][0] + 1 if cells else 0
            row = [""] * width
            for c, cell in cells:
                row[c] = value_text(cell)
            while row and row[-1] == "":
                row.pop()
            w.writerow(row)
            last = r
