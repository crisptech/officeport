"""Excel 97-2003 workbooks (.xls, .xlt) read into the workbook model.

Written from Microsoft's [MS-XLS] specification (BIFF8), the compound file read by officeport.cfb ([MS-CFB]). The
Workbook stream is a run of records: the globals (sheets, shared strings with their CONTINUE records, fonts, number
formats, cell formats, the palette, the date system, defined names such as the print area and titles), then one
substream per sheet (rows, column widths, cells, merged cells, the page setup, margins, header and footer, page
breaks, the window's gridlines and frozen panes). Cells keep their values; a formula keeps its cached result and its
text, read from its tokens (sheet.ptg), and one that can't be said rightly (another workbook's, say) keeps only the
result, which the report counts. Pictures, shapes and charts over the cells: sheet.xlsdraw.

Encrypted workbooks (FILEPASS) are refused with a reason, as are Excel 5.0/95 workbooks (BIFF5); macros are never
read. Every length is checked against its record, so a damaged file raises OfficeportError.
"""

from __future__ import annotations

import math
import struct
from dataclasses import replace
from pathlib import Path

from ..cfb import CompoundFile
from ..errors import OfficeportError
from . import bincf, calc, filters, ftab, links, notes, numfmt, outline, protection, ptg, validation, xfext
from .formula import quote_sheet
from .model import (
    MAX_COLS,
    MAX_ROWS,
    MAX_RUNS,
    PAPER,
    Align,
    AutoFilter,
    Border,
    Cell,
    Fill,
    Font,
    Name,
    Note,
    Sheet,
    Side,
    Style,
    StyleTable,
    Workbook,
    col_letter,
    split_runs,
)
from .xlsb import ERR, _rk
from .xlsx import GRADIENTS, INDEXED, _fmt_kind, _number, chars_to_points

# the records of a chart sheet that say how it prints (header, footer, margins, centring, setup)
_PAGE_RECORDS = frozenset((0x0014, 0x0015, 0x0026, 0x0027, 0x0028, 0x0029, 0x0083, 0x0084, 0x00A1, 0x089C))
MAX_SIZE = 256 << 20
MAX_CELLS = 20_000_000
MAX_TOKENS = 64 << 20  # bytes of formula tokens decoded in one workbook: many cells may share one long formula
_H = {1: "left", 2: "center", 3: "right", 4: "fill", 5: "justify", 6: "centerContinuous", 7: "distributed"}
_V = {0: "top", 1: "center", 3: "justify", 4: "distributed"}
_LINE = {1: "thin", 2: "medium", 3: "dashed", 4: "dotted", 5: "thick", 6: "double", 7: "hair", 8: "mediumDashed",
         9: "dashDot", 10: "mediumDashDot", 11: "dashDotDot", 12: "mediumDashDotDot", 13: "slantDashDot"}
_FILL = {2: "mediumGray", 3: "darkGray", 4: "lightGray", 5: "darkHorizontal", 6: "darkVertical", 7: "darkDown",
         8: "darkUp", 9: "darkGrid", 10: "darkTrellis", 11: "lightHorizontal", 12: "lightVertical", 13: "lightDown",
         14: "lightUp", 15: "lightGrid", 16: "lightTrellis", 17: "gray125", 18: "gray0625"}
_UNDERLINE = {1: "single", 2: "double", 0x21: "singleAccounting", 0x22: "doubleAccounting"}
_DRAWN = "Charts, pictures and shapes left out"  # the note for the writers of other kinds, as for .xlsx: the pages draw them
_FORMULAS = "Formulas kept as their values (they use something that is not read, such as another workbook)"
_NAMES = "Defined names that can't be read left out"
_TABLES = "What-if data tables kept as their values"
_FUTURE = ("_xlfn.", "_xlws.")  # the names that stand for functions newer than the file format
_UNREAD = (ptg.Unread, ValueError, IndexError, KeyError, struct.error, OfficeportError, RecursionError)


def _bad(what: str) -> OfficeportError:
    return OfficeportError(f"The workbook is damaged ({what})")


def _u16(b, o):
    if o + 2 > len(b):
        raise _bad("short record")
    return struct.unpack_from("<H", b, o)[0]


def _u32(b, o):
    if o + 4 > len(b):
        raise _bad("short record")
    return struct.unpack_from("<I", b, o)[0]


def _f64(b, o):
    if o + 8 > len(b):
        raise _bad("short record")
    return struct.unpack_from("<d", b, o)[0]


def _records(b: bytes) -> list:
    out, pos = [], 0
    while pos + 4 <= len(b):
        typ, ln = struct.unpack_from("<HH", b, pos)
        if pos + 4 + ln > len(b):
            raise _bad("record past the end")
        out.append((pos, typ, b[pos + 4:pos + 4 + ln]))
        pos += 4 + ln
    return out


def _ustr(b: bytes, o: int, cch: int | None = None) -> tuple[str, int]:
    """An XLUnicodeString (cch u16, flags, characters) or, with cch given, the rest of one; returns (text, end)."""
    if cch is None:
        cch = _u16(b, o)
        o += 2
    if o >= len(b):
        return "", o
    high = b[o] & 1
    o += 1
    n = cch * (2 if high else 1)
    return b[o:o + n].decode("utf-16-le" if high else "latin-1", "replace"), o + n


class _Cont:
    """Bytes across a record and its CONTINUE records; characters re-read the high-byte flag at each seam."""

    def __init__(self, parts: list):
        self.parts, self.k, self.o = parts, 0, 0

    def take(self, n: int) -> bytes:
        out = b""
        while n > 0:
            while self.k < len(self.parts) and self.o >= len(self.parts[self.k]):
                self.k, self.o = self.k + 1, 0
            if self.k >= len(self.parts):
                raise _bad("shared strings end early")
            got = self.parts[self.k][self.o:self.o + n]
            out += got
            self.o += len(got)
            n -= len(got)
        return out

    def chars(self, cch: int, high: bool) -> str:
        out = []
        while cch > 0:
            if self.k >= len(self.parts):
                raise _bad("shared strings end early")
            p = self.parts[self.k]
            room = (len(p) - self.o) // (2 if high else 1)
            if room <= 0:
                self.k, self.o = self.k + 1, 0
                if self.k >= len(self.parts) or not self.parts[self.k]:
                    raise _bad("shared strings end early")
                high = bool(self.parts[self.k][0] & 1)
                self.o = 1
                continue
            m = min(room, cch)
            seg = p[self.o:self.o + m * (2 if high else 1)]
            out.append(seg.decode("utf-16-le" if high else "latin-1", "replace"))
            self.o += len(seg)
            cch -= m
        return "".join(out)


def _marks(raw: bytes) -> list:
    """FormatRuns ([MS-XLS] 2.5.132): (first character, font index) pairs."""
    return [struct.unpack_from("<HH", raw, k) for k in range(0, len(raw) - 3, 4)]


def _sst(parts: list, marks: dict) -> list:
    """The strings; the formatting runs of the ones that have them go into marks, by index.""" 
    r = _Cont(parts)
    unique = _u32(r.take(8), 4)
    out = []
    for _ in range(min(unique, 4_000_000)):
        cch = _u16(r.take(2), 0)
        flags = r.take(1)[0]
        runs = _u16(r.take(2), 0) if flags & 8 else 0
        ext = _u32(r.take(4), 0) if flags & 4 else 0
        out.append(r.chars(cch, bool(flags & 1)))
        if runs:
            marks[len(out) - 1] = _marks(r.take(4 * runs))
        r.take(ext)
    return out


def read(path: str | Path) -> Workbook:
    data = Path(path).read_bytes()
    if len(data) > MAX_SIZE:
        raise OfficeportError("The workbook is too large")
    cf = CompoundFile(data)
    if not cf.exists("Workbook"):
        if cf.exists("Book"):
            raise OfficeportError("Excel 5.0/95 workbooks are not read (only Excel 97-2003 and later)")
        raise OfficeportError("Not an Excel workbook (no Workbook stream)")
    return _Reader(cf.read("Workbook")).read()


class _Refs:
    """What a formula on sheet `at` (an index into the workbook's sheets; None: a name of the whole workbook) may name."""

    def __init__(self, book: _Reader, at: int | None):
        self.book, self.at = book, at

    def _link(self, ixti: int) -> tuple:
        if ixti >= len(self.book.xti):
            raise ptg.Unread("external sheet")
        return self.book.xti[ixti]

    def prefix(self, ixti: int) -> str | None:
        link, first, last = self._link(ixti)
        if self.book.sups and not self.book.own_book(link):
            raise ptg.Unread("another workbook")
        if first == 0xFFFF or last == 0xFFFF:
            return None
        name = self.book.sheet_name(first)
        if last == first:
            return quote_sheet(name) + "!"
        both = name + ":" + self.book.sheet_name(last)
        return "'" + both.replace("'", "''") + "'!"

    def name(self, index: int) -> str:
        book = self.book
        if not 1 <= index <= len(book.names):
            raise ptg.Unread("name")
        d = book.names[index - 1]
        flags, itab = _u16(d, 0), _u16(d, 8)
        name = _ustr(d, 14, d[3])[0]
        if name.startswith(_FUTURE):  # a function newer than the format; one the table has needs no prefix in .xlsx
            return name[6:] if name[6:] in ftab.BY_NAME else name
        if flags & 0x2E or not name:  # built in, or a macro's
            raise ptg.Unread("name")
        if not itab:
            if self.at is not None and self._tab_of(name):  # the sheet has a name of its own that hides this one
                raise ptg.Unread("a hidden name")
        elif self.book.tab(itab - 1) is None:
            raise ptg.Unread("name")
        if book.defined(index - 1) is None:
            raise ptg.Unread("name")
        if itab and book.tab(itab - 1) != self.at:
            return quote_sheet(book.sheet_name(itab - 1)) + "!" + name
        return name

    def _tab_of(self, name: str) -> bool:
        book = self.book
        if not book.local_names:
            book.local_names = {(_u16(d, 8), _ustr(d, 14, d[3])[0].lower()) for d in book.names if _u16(d, 8)} or {(0, "")}
        return any(book.tab(itab - 1) == self.at for itab, said in book.local_names if said == name.lower() and itab)

    def external(self, ixti: int, index: int) -> str:
        link = self._link(ixti)[0]
        if self.book.own_book(link):
            return self.name(index)
        said = self.book.addins[link] if link < len(self.book.addins) else None
        if said is None or not 1 <= index <= len(said):
            raise ptg.Unread("another workbook's name")
        name = said[index - 1]
        if name.upper() not in ftab.BY_NAME and name not in ftab.FUTURE:
            raise ptg.Unread("an add-in's function")
        return name

    def callable(self, name: str) -> bool:
        return False


def _more_headers(page, d: bytes) -> None:
    """The headers and footers of even pages and of the first, and how all of them are printed."""
    flags = _u16(d, 28)
    page.hf_scale, page.hf_margins = bool(flags & 4), bool(flags & 8)
    at, said = 38, []
    for k in range(4):
        text = ""
        if _u16(d, 30 + 2 * k):
            text, at = _ustr(d, at)
        said.append(text)
    if flags & 1:
        page.even_header, page.even_footer = said[:2]
    if flags & 2:
        page.first_header, page.first_footer = said[2:]


class _Reader:
    def __init__(self, stream: bytes):
        self.recs = _records(stream)
        self.by_pos = {pos: k for k, (pos, _t, _d) in enumerate(self.recs)}
        self.wb = Workbook()
        self.table = StyleTable(self.wb)
        self.palette = list(INDEXED)
        self.theme: tuple = (1, [])  # its kind and its package in parts
        self.colors: list = []
        self.fonts: list = []
        self.formats: dict = dict(numfmt.BUILTIN)
        self.xfs: list = []
        self.sst: list = []
        self.marks: dict = {}  # a shared string's formatting runs, by its index
        self.runs: dict = {}  # and made into runs, when a cell first has the string
        self.sheets: list = []  # (stream position, state, name)
        self.tabs: list = []  # every sheet in the file's order: an index into self.sheets, None for one that is no worksheet
        self.charts: list = []  # chart sheets: (stream position, state, name, the number of worksheets before it)
        self.names: list = []  # (builtin code or name, sheet index or None, rgce)
        self.xti: list = []
        self.sups: list = []  # per SupBook record: whether it is this workbook
        self.addins: list = []  # per SupBook record: the names of an add-in's functions, None when it is no add-in
        self.formulas: list = []  # (sheet, cell, row, col, tokens, what follows them, the sheet's shared formulas)
        self.name_said: dict = {}  # a defined name's number (from 0) -> its text, None when it can't be read
        self.local_names: set = set()  # (sheet number from 1, name in lower case) of the names of one sheet
        self.ruled: list = []  # (sheet, its records of conditional formatting)
        self.filtered: list = []  # (sheet, its autofilter's columns): the range is in a defined name
        self.cells = 0
        self.store: list = []  # the workbook's pictures (MsoDrawingGroup)
        self.drawn: list = []  # (sheet, its drawing records, their objects)
        self.book = None  # xlsdraw.Book, once a sheet has a drawing

    def color(self, icv: int) -> str | None:
        if 0 <= icv < len(self.palette):
            return self.palette[icv]
        return None

    def read(self) -> Workbook:
        recs = self.recs
        if not recs or recs[0][1] != 0x0809 or _u16(recs[0][2], 0) != 0x0600:
            raise OfficeportError("Not an Excel 97-2003 workbook (the stream does not start with a BIFF8 BOF)")
        i = 0
        raw_xf = []
        exact: dict = {}  # a cell format's number -> what an XFExt adds to it
        counted = None  # how many formats there were when the XFExt records were written
        while i < len(recs):
            _pos, typ, d = recs[i]
            if typ == 0x000A:
                break
            if typ == 0x002F:
                raise OfficeportError("The workbook is encrypted (password protected); officeport cannot open it")
            if typ == 0x0085:
                cch = d[6] if len(d) > 6 else 0
                name, _end = _ustr(d, 7, cch)
                state = {0: "visible", 1: "hidden"}.get(d[4] & 3, "veryHidden") if len(d) > 4 else "visible"
                if (d[5] if len(d) > 5 else 0) == 0:
                    self.tabs.append(len(self.sheets))
                    self.sheets.append((_u32(d, 0), state, name))
                else:
                    self.tabs.append(None)
                    if d[5] == 2:
                        self.wb.note("Chart sheets and dialog sheets left out")
                        self.charts.append((_u32(d, 0), state, name, len(self.sheets)))
            elif typ == 0x00FC:
                parts, j = [d], i + 1
                while j < len(recs) and recs[j][1] == 0x003C:
                    parts.append(recs[j][2])
                    j += 1
                self.sst = _sst(parts, self.marks)
            elif typ == 0x0031 and len(d) >= 16:
                name, _end = _ustr(d, 15, d[14])
                weight, sss, uls = _u16(d, 6), _u16(d, 8), d[10]
                icv = _u16(d, 4)
                self.fonts.append((name or "Arial", _u16(d, 0) / 20.0, weight >= 700, bool(d[2] & 2), _UNDERLINE.get(uls),
                                   bool(d[2] & 8), icv, {1: "superscript", 2: "subscript"}.get(sss)))
            elif typ == 0x041E and len(d) >= 5:
                code, _end = _ustr(d, 2)
                self.formats[_u16(d, 0)] = code
            elif typ == 0x00E0 and len(d) >= 20:
                raw_xf.append(d)
            elif typ == 0x0092 and len(d) >= 2:
                for k in range(min(_u16(d, 0), 56)):
                    if 2 + 4 * k + 3 <= len(d):
                        self.palette[8 + k] = f"{d[2 + 4 * k]:02X}{d[3 + 4 * k]:02X}{d[4 + 4 * k]:02X}"
            elif typ == 0x0022 and len(d) >= 2:
                self.wb.date1904 = bool(_u16(d, 0))
            elif typ == 0x000E and len(d) >= 2:  # CalcPrecision
                self.wb.as_shown = not _u16(d, 0)
            elif typ == 0x0012 and len(d) >= 2 and _u16(d, 0):  # Protect
                self.wb.locked = True
            elif typ == 0x0013 and len(d) >= 2 and _u16(d, 0):  # Password
                self.wb.note(protection.BOOK)
            elif typ == 0x003D and len(d) >= 12:
                self.wb.active = _u16(d, 10)
            elif typ == 0x0017 and len(d) >= 2:
                n = _u16(d, 0)
                self.xti = [struct.unpack_from("<HHH", d, 2 + 6 * k) for k in range(n) if 2 + 6 * k + 6 <= len(d)]
            elif typ == 0x01AE:
                self.sups.append(d[2:4] == b"\x01\x04")
                self.addins.append([] if d[2:4] == b"\x01\x3a" else None)
            elif typ == 0x0023 and self.addins and self.addins[-1] is not None and len(d) >= 8:  # ExternName
                self.addins[-1].append(_ustr(d, 7, d[6])[0])
            elif typ == 0x087C and len(d) >= 16:  # XFCRC
                counted = _u16(d, 14)
            elif typ == 0x087D:  # XFExt
                ixfe, said = xfext.read(d)
                exact[ixfe] = said
            elif typ == 0x0896 and len(d) >= 16:  # Theme, going on in ContinueFrt12 records
                self.theme = (_u32(d, 12), [d[16:]])
                while i + 1 < len(recs) and recs[i + 1][1] == 0x087F:
                    self.theme[1].append(recs[i + 1][2][12:])
                    i += 1
            elif typ == 0x0018 and len(d) >= 14:
                self.names.append(d)
            elif typ == 0x00EB:  # MsoDrawingGroup: the pictures of all sheets
                self.store.append(d)
                while i + 1 < len(recs) and recs[i + 1][1] in (0x003C, 0x00EB):
                    self.store.append(recs[i + 1][2])
                    i += 1
            i += 1
        if exact and counted in (None, len(raw_xf)):  # else something that knows no such colours has changed the formats
            self.colors = xfext.theme(self.theme[0], b"".join(self.theme[1]))
        else:
            exact = {}
        self.xfs = [self.style(d, exact.get(k, {})) for k, d in enumerate(raw_xf)]
        # the default cell format (XF 15 in BIFF8, after the 15 style formats) becomes the workbook's style 0,
        # whose font sets the column width unit and the default row height
        normal = self.xfs[15] if len(self.xfs) > 15 else (self.xfs[0] if self.xfs else 0)
        if normal:
            styles = self.wb.styles
            styles[0], styles[normal] = styles[normal], styles[0]
            self.xfs = [0 if i == normal else (normal if i == 0 else i) for i in self.xfs]
        self.kinds = {s: _fmt_kind(self.wb.styles[s].numfmt) for s in set(self.xfs)}
        for index, (pos, state, name) in enumerate(self.sheets):
            sheet = Sheet(name or f"Sheet{index + 1}", state)
            self.wb.sheets.append(sheet)
            k = self.by_pos.get(pos)
            if k is not None:
                self.sheet(sheet, k + 1)
        for sheet, art, objects in self.drawn:  # once every sheet is in: a chart may name any sheet's cells
            from . import xlsdraw

            try:
                sheet.drawings = self.drawings().sheet(b"".join(art), objects)
            except (struct.error, IndexError, ValueError, KeyError, TypeError):
                self.wb.note(xlsdraw.LEFT_OUT)
            if sheet.drawings:
                self.wb.note(_DRAWN, len(sheet.drawings))
        for pos, state, name, before in self.charts:  # once every worksheet is in: its chart names their cells
            k = self.by_pos.get(pos)
            if k is not None:
                self.chart_sheet(Sheet(name or "Chart", state), k + 1, before)
        self.read_names()
        self.read_formulas()
        for sheet, records in self.ruled:
            at = next((i for i, s in enumerate(self.wb.sheets) if s is sheet), None)
            rules = bincf.XlsRules(sheet, self.wb, self.color, _Refs(self, at))
            for typ, d in records:
                rules.feed(typ, d)
        for sheet, columns in self.filtered:
            at = next((i for i, s in enumerate(self.wb.sheets) if s is sheet), None)
            ref = self.database_ranges.get(at)
            if ref is None:
                self.wb.note(filters.LEFT_OUT)
                continue
            sheet.autofilter = AutoFilter(ref, [c for c in columns if c.col <= ref[3] - ref[1]])
        if not self.wb.sheets:
            raise OfficeportError("The workbook has no worksheets")
        self.wb.active = min(self.wb.active, len(self.wb.sheets) - 1)
        return self.wb

    def rich(self, text: str, marks: list) -> tuple | None:
        def font(ifnt: int) -> Font | None:  # None: the cell's own
            at = ifnt - 1 if ifnt >= 4 else ifnt
            return self.font(self.fonts[at]) if at < len(self.fonts) else None
        return split_runs(text, [(at, font(ifnt)) for at, ifnt in marks[:MAX_RUNS]])

    def style(self, d: bytes, more: dict) -> int:
        ifnt, ifmt, flags = _u16(d, 0), _u16(d, 2), _u16(d, 4)
        f = self.fonts[ifnt - 1 if ifnt >= 4 else ifnt] if (ifnt - 1 if ifnt >= 4 else ifnt) < len(self.fonts) else None
        font = self.font(f) if f is not None else Font()

        def exact(kind: int, near: str | None) -> str | None:
            return xfext.exact(more.get(kind), near, self.colors, self.color)

        if xfext.TEXT in more:
            meant = exact(xfext.TEXT, font.color or "000000")
            if font.color or meant != "000000":
                font = replace(font, color=meant)
        alc, rot, ind = d[6], d[7], d[8]
        steps = min(more.get(xfext.INDENT, 0), 250) or ind & 0xF
        align = Align(_H.get(alc & 7), _V.get((alc >> 4) & 7), bool(alc & 8), steps, rot if rot <= 180 or rot == 255 else 0,
                      bool(ind & 0x10))
        if align == Align():
            align = None
        b1, b2, b3 = _u32(d, 10), _u32(d, 14), _u16(d, 18)

        def side(style, icv, kind):
            return Side(_LINE[style], exact(kind, self.color(icv) if icv not in (64, 0x7F) else None)) if style in _LINE else None

        border = Border(side(b1 & 0xF, (b1 >> 16) & 0x7F, xfext.LEFT), side((b1 >> 4) & 0xF, (b1 >> 23) & 0x7F, xfext.RIGHT),
                        side((b1 >> 8) & 0xF, b2 & 0x7F, xfext.TOP), side((b1 >> 12) & 0xF, (b2 >> 7) & 0x7F, xfext.BOTTOM))
        if border == Border():
            border = None
        fls, fore, back = (b2 >> 26) & 0x3F, b3 & 0x7F, (b3 >> 7) & 0x7F
        fill = None
        if more.get(xfext.GRADIENT, (4,))[0] != 4:
            self.wb.note(GRADIENTS)
            fill = Fill("solid", exact(xfext.GRADIENT, self.color(fore)))
        elif fls == 1:
            if fore not in (64, 65):  # a solid fill in the system colours is no fill
                fill = Fill("solid", exact(xfext.FORE, self.color(fore)))
        elif fls in _FILL:
            fill = Fill(_FILL[fls], exact(xfext.FORE, self.color(fore) if fore not in (64,) else "000000"),
                        exact(xfext.BACK, self.color(back) if back not in (65,) else "FFFFFF"))
        style = Style(font, fill, border, align, self.formats.get(ifmt, "General"), bool(flags & 1), bool(flags & 2))
        return self.table.index(style)

    def sheet(self, sheet: Sheet, k: int, records: list | None = None) -> None:
        """A sheet's substream, from record k of the stream (or of `records`)."""
        recs, wb = self.recs if records is None else records, self.wb
        page = sheet.page
        fit = False
        no_pls = False
        setup = None
        last_formula = None
        listed: set | None = None  # the rows the file names, where it hides all others
        last_cell = (0, 0)  # where the last FORMULA record stands: a shared or array formula follows it
        shared: dict = {}  # a PtgExp's (row, column) -> ((rows, columns), tokens, what follows them, is an array's)
        art: list = []  # the sheet's drawings
        objects: list = []
        noted: list = []  # NoteSh records: the comments, their text in an object each
        columns = None  # the autofilter's, once AutoFilterInfo says the sheet has one
        locks = protection.Xls()
        frozen = preview = False
        turns: dict = {}  # the records on formulas in circles
        ruled: list = []  # the records of conditional formatting: read at the end, when their formulas can name all there is
        while k < len(recs):
            _pos, typ, d = recs[k]
            k += 1
            if typ == 0x000A:
                break
            if typ == 0x0809:  # a stream of its own inside the sheet's: a chart's, behind its object
                depth, begun = 1, k
                while k < len(recs) and depth:
                    depth += {0x0809: 1, 0x000A: -1}.get(recs[k][1], 0)
                    k += 1
                if objects:
                    objects[-1].recs = [r[1:] for r in recs[begun:k]]
                continue
            if typ in (0x00FD, 0x0203, 0x027E, 0x0204, 0x00D6, 0x0201, 0x0205, 0x0006) and len(d) >= 6:
                row, col, ixfe = _u16(d, 0), _u16(d, 2), _u16(d, 4)
                if row >= MAX_ROWS or col >= MAX_COLS:
                    raise _bad("a cell outside the sheet")
                style = self.xfs[ixfe] if ixfe < len(self.xfs) else 0
                cell = Cell(style=style)
                kind = self.kinds.get(style)
                if typ == 0x00FD and len(d) >= 10:
                    isst = _u32(d, 6)
                    cell.value, cell.kind = (self.sst[isst] if isst < len(self.sst) else ""), "s"
                    if isst in self.marks:
                        if isst not in self.runs:
                            self.runs[isst] = self.rich(cell.value, self.marks[isst])
                        if self.runs[isst]:
                            sheet.rich[(row, col)] = self.runs[isst]
                elif typ == 0x0203 and len(d) >= 14:
                    x = _f64(d, 6)
                    if math.isfinite(x):
                        _number(cell, x, kind, wb.date1904)
                elif typ == 0x027E and len(d) >= 10:
                    _number(cell, _rk(_u32(d, 6)), kind, wb.date1904)
                elif typ == 0x0204:
                    cell.value, cell.kind = _ustr(d, 6)[0], "s"
                elif typ == 0x00D6:  # RString: the text, then its formatting runs
                    cell.value, end = _ustr(d, 6)
                    cell.kind = "s"
                    if end + 2 <= len(d):
                        found = self.rich(cell.value, _marks(d[end + 2:end + 2 + 4 * _u16(d, end)]))
                        if found:
                            sheet.rich[(row, col)] = found
                elif typ == 0x0205 and len(d) >= 8:
                    if d[7]:
                        cell.value, cell.kind = ERR.get(d[6], "#VALUE!"), "e"
                    else:
                        cell.value, cell.kind = bool(d[6]), "b"
                elif typ == 0x0006 and len(d) >= 20:
                    last_cell = (row, col)
                    if d[12:14] == b"\xff\xff":
                        what = d[6]
                        if what == 0:
                            last_formula = cell
                        elif what == 1:
                            cell.value, cell.kind = bool(d[8]), "b"
                        elif what == 2:
                            cell.value, cell.kind = ERR.get(d[8], "#VALUE!"), "e"
                        elif what == 3:
                            cell.value, cell.kind = "", "s"
                    else:
                        x = _f64(d, 6)
                        if math.isfinite(x):
                            _number(cell, x, kind, wb.date1904)
                if cell.kind is None and not style and cell is not last_formula:
                    if typ == 0x0006:
                        wb.note(_FORMULAS)
                    continue
                self.put(sheet, row, col, cell)
                if typ == 0x0006:
                    self.formula_record(sheet, cell, row, col, d, recs, k, shared)
            elif typ in (0x00BD, 0x00BE) and len(d) >= 6:  # MULRK, MULBLANK
                row, first = _u16(d, 0), _u16(d, 2)
                size = 6 if typ == 0x00BD else 2
                n = (len(d) - 6) // size
                for j in range(n):
                    col = first + j
                    if row >= MAX_ROWS or col >= MAX_COLS:
                        raise _bad("a cell outside the sheet")
                    ixfe = _u16(d, 4 + size * j)
                    style = self.xfs[ixfe] if ixfe < len(self.xfs) else 0
                    cell = Cell(style=style)
                    if typ == 0x00BD:
                        _number(cell, _rk(_u32(d, 6 + size * j)), self.kinds.get(style), wb.date1904)
                    elif not style:
                        continue
                    self.put(sheet, row, col, cell)
            elif typ in (0x04BC, 0x0221):  # ShrFmla, Array: the tokens the cells that point here share
                array = typ == 0x0221
                head = 14 if array else 10
                if len(d) >= head:
                    r1, r2, c1, c2 = struct.unpack_from("<HHBB", d)
                    cce = _u16(d, head - 2)
                    if head + cce <= len(d):
                        found = ((r1, r2, c1, c2), d[head:head + cce], d[head + cce:], array)
                        shared[last_cell] = found
                        shared.setdefault((r1, c1), found)
            elif typ == 0x0207 and last_formula is not None:
                last_formula.value, last_formula.kind = _ustr(d, 0)[0], "s"
                last_formula = None
            elif typ == 0x0208 and len(d) >= 16:
                row, height, flags = _u16(d, 0), _u16(d, 6) & 0x7FFF, _u16(d, 12)
                if row < MAX_ROWS:
                    if listed is not None:
                        listed.add(row)
                    if flags & 0x40 and 0 < height <= 8192:
                        sheet.row_heights[row] = height / 20.0
                    if flags & 0x20:
                        sheet.row_hidden.add(row)
                    if flags & 0x10:
                        sheet.row_outline.closed.add(row)
                    outline.add(sheet.row_outline, row, row, flags & 7)
            elif typ == 0x007D and len(d) >= 10:
                first, last, width, ixfe, flags = _u16(d, 0), _u16(d, 2), _u16(d, 4), _u16(d, 6), _u16(d, 8)
                if first < MAX_COLS:
                    outline.add(sheet.col_outline, first, min(last, MAX_COLS - 1), flags >> 8 & 7)
                    if flags & 0x1000:
                        sheet.col_outline.closed.add(first)
                for c in range(first, min(last, MAX_COLS - 1, first + 16384) + 1):
                    sheet.col_widths[c] = chars_to_points(width / 256)
                    if flags & 1:
                        sheet.col_hidden.add(c)
                    if ixfe < len(self.xfs) and self.xfs[ixfe]:
                        sheet.col_styles[c] = self.xfs[ixfe]
            elif typ == 0x0099 and len(d) >= 2:  # STANDARDWIDTH, 1/256 of a character
                sheet.default_width = chars_to_points(_u16(d, 0) / 256)
            elif typ == 0x0055 and len(d) >= 2 and sheet.default_width is None:  # DEFCOLWIDTH, characters
                sheet.default_width = chars_to_points(_u16(d, 0) + 0.71)
            elif typ == 0x0225 and len(d) >= 4:
                h = _u16(d, 2)
                if _u16(d, 0) & 2:
                    listed = set()
                if 0 < h <= 8192:
                    sheet.default_height = sheet.usual_height = h / 20.0
            elif typ == 0x00E5 and len(d) >= 2:
                for j in range(_u16(d, 0)):
                    if 2 + 8 * j + 8 > len(d):
                        break
                    r1, r2, c1, c2 = struct.unpack_from("<HHHH", d, 2 + 8 * j)
                    if r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS:
                        sheet.merges.append((r1, c1, r2, c2))
            elif typ == 0x01B8 and len(d) >= 32:  # HLINK
                r1, r2, c1, c2 = struct.unpack_from("<HHHH", d, 0)
                links.add(sheet, r1, c1, r2, c2, links.hlink_object(d, 24))
            elif typ == 0x023E and len(d) >= 2:
                g = _u16(d, 0)
                sheet.show_grid, sheet.right_to_left = bool(g & 2), bool(g & 0x40)
                frozen = bool(g & 8)
                preview = bool(g & 0x0800)  # the page break preview has a zoom of its own; Window2 holds the normal one
                if preview and len(d) >= 14 and 10 <= _u16(d, 12) <= 400:
                    sheet.zoom = _u16(d, 12)
            elif typ == 0x00A0 and len(d) >= 4 and _u16(d, 2) and not preview:  # Scl: a fraction
                zoom = round(100 * _u16(d, 0) / _u16(d, 2))
                sheet.zoom = zoom if 10 <= zoom <= 400 else 100
            elif typ == 0x0041 and len(d) >= 4:
                if frozen:
                    cols, rows = _u16(d, 0), _u16(d, 2)
                    if rows or cols:
                        sheet.freeze = (rows, cols)
            elif typ == 0x00A1 and len(d) >= 34:
                setup = d
                no_pls = bool(_u16(d, 10) & 4)
            elif typ == 0x0081 and len(d) >= 2:
                fit = bool(_u16(d, 0) & 0x100)
                sheet.row_outline.before, sheet.col_outline.before = not d[0] & 0x40, not d[0] & 0x80
            elif typ in (0x000C, 0x0010, 0x0011) and len(d) >= (8 if typ == 0x0010 else 2):  # CalcCount, CalcDelta, CalcIter
                turns[typ] = _f64(d, 0) if typ == 0x0010 else _u16(d, 0)
                if turns.get(0x0011):
                    wb.circles = calc.circles(turns.get(0x000C), turns.get(0x0010))
            elif typ == 0x0862 and len(d) >= 20:  # SheetExt
                exact = bincf.cf_color(d, 24, self.color) if len(d) >= 40 and d[24] else None  # beside the nearest of the palette
                sheet.tab_color = exact or self.color(d[16] & 0x7F)
            elif typ in (0x0026, 0x0027, 0x0028, 0x0029) and len(d) >= 8:
                x = _f64(d, 0)
                if math.isfinite(x) and 0 <= x < 50:
                    m = list(page.margins)
                    m[{0x26: 0, 0x27: 1, 0x28: 2, 0x29: 3}[typ]] = x
                    page.margins = tuple(m)
            elif typ in (0x0014, 0x0015) and len(d) >= 3:
                text = _ustr(d, 0)[0]
                if typ == 0x0014:
                    page.header = text
                else:
                    page.footer = text
            elif typ == 0x089C and len(d) >= 38 and not any(d[12:28]):  # HeaderFooter, of the sheet itself
                _more_headers(page, d)
            elif typ in bincf.XLS_RECORDS:
                ruled.append((typ, d))
            elif typ == 0x002B and len(d) >= 2:
                page.grid = bool(_u16(d, 0))
            elif typ == 0x002A and len(d) >= 2:
                page.headings = bool(_u16(d, 0))
            elif typ == 0x0083 and len(d) >= 2:
                page.center = (bool(_u16(d, 0)), page.center[1])
            elif typ == 0x0084 and len(d) >= 2:
                page.center = (page.center[0], bool(_u16(d, 0)))
            elif typ in (0x001B, 0x001A) and len(d) >= 2:
                at = tuple(_u16(d, 2 + 6 * j) for j in range(_u16(d, 0)) if 2 + 6 * j + 2 <= len(d))
                if typ == 0x001B:
                    page.row_breaks = at
                else:
                    page.col_breaks = at
            elif typ == 0x00EC:  # MsoDrawing: the shapes, in pieces between their objects
                art.append(d)
                while k < len(recs) and recs[k][1] == 0x003C:
                    art.append(recs[k][2])
                    k += 1
            elif typ == 0x005D:  # Obj: what stands behind a shape
                from . import xlsdraw  # only a workbook with drawings needs what draws them

                objects.append(xlsdraw.Object(_u16(d, 4) if len(d) >= 6 else 0, _u16(d, 6) if len(d) >= 8 else 0))
            elif typ in protection.XLS_RECORDS:
                locks.record(typ, d)
            elif typ == 0x009D:
                columns = []
                self.filtered.append((sheet, columns))
            elif typ == 0x009E and columns is not None:
                filters.xls_record(d, columns, wb)
            elif typ == 0x0895:  # SortData, the sort state: not read
                wb.note("Sort states left out")
            elif typ == 0x087E:  # AutoFilter12: what BIFF8's own record cannot say
                wb.note(filters.CRITERIA)
            elif typ == 0x01BE:
                validation.xls_record(d, sheet, wb, self.name_texts(), self.prefix)
            elif typ == 0x001C:
                found = notes.note_record(d, _ustr)
                if found:
                    noted.append(found)
            elif typ == 0x01B6 and objects:  # TxO: its words, in the records after it
                from . import xlsdraw

                begun = k
                while k < len(recs) and recs[k][1] == 0x003C:
                    k += 1
                xlsdraw.text_object(objects[-1], d, [r[2] for r in recs[begun:k]])
        if setup is not None:
            paper, scale, start, fw, fh, flags = struct.unpack_from("<HHHHHH", setup, 0)
            if not no_pls:
                page.paper = PAPER.get(paper)
                page.landscape = not flags & 2
                if 10 <= scale <= 400:
                    page.scale = scale
            page.over_then_down = bool(flags & 1)
            if flags & 0x80:
                page.first_page = start
            page.black_and_white = bool(flags & 8)
            page.draft = bool(flags & 0x10)
            hdr, ftr = _f64(setup, 16), _f64(setup, 24)
            m = list(page.margins)
            if math.isfinite(hdr) and 0 <= hdr < 50:
                m[4] = hdr
            if math.isfinite(ftr) and 0 <= ftr < 50:
                m[5] = ftr
            page.margins = tuple(m)
            if fit:
                page.fit = (fw, fh)
        locks.apply(sheet)
        if listed is not None:
            sheet.hide_unlisted(listed)
        if ruled:
            self.ruled.append((sheet, ruled))
        if art:
            self.drawn.append((sheet, art, objects))
        if noted:
            self.comments(sheet, noted, objects)

    def formula_record(self, sheet: Sheet, cell: Cell, row: int, col: int, d: bytes, recs: list, k: int,
                       shared: dict) -> None:
        """Keep a FORMULA record's tokens (its cell's parsed formula at byte 20) until every name is known."""
        cce = _u16(d, 20) if len(d) >= 22 else 0
        body = d[22:]
        while len(body) < cce and k < len(recs) and recs[k][1] == 0x003C:
            body += recs[k][2]
            k += 1
        if not cce or len(body) < cce:
            self.wb.note(_FORMULAS)
            return
        self.formulas.append((sheet, cell, row, col, body[:cce], body[cce:], shared))

    def read_formulas(self) -> None:
        number_of = {id(s): i for i, s in enumerate(self.wb.sheets)}
        left = MAX_TOKENS
        for sheet, cell, row, col, rgce, rgcb, shared in self.formulas:
            refs = _Refs(self, number_of[id(sheet)])
            try:
                if left < 0:
                    raise ptg.Unread("too much to decode")
                if rgce[0] == 0x02 and len(rgce) >= 5:  # PtgTbl: a cell of a data table
                    if (row, col) == struct.unpack_from("<HH", rgce, 1):
                        self.wb.note(_TABLES)
                    continue
                if rgce[0] != 0x01:
                    left -= len(rgce) + len(rgcb)
                    cell.formula = ptg.decode(rgce, rgcb, ptg.BIFF8, refs, row, col)
                    continue
                key = struct.unpack_from("<HH", rgce, 1)  # PtgExp
                (r1, r2, c1, c2), tokens, extra, array = shared[key]
                if not (r1 <= row <= r2 and c1 <= col <= c2):
                    raise ptg.Unread("outside the shared formula")
                left -= len(tokens) + len(extra)
                if not array:
                    cell.formula = ptg.decode(tokens, extra, ptg.BIFF8, refs, row, col, relative=True)
                elif (row, col) == (r1, c1):  # an array formula stands on its top left cell alone
                    cell.formula = ptg.decode(tokens, extra, ptg.BIFF8, refs, row, col)
                    cell.array = f"{col_letter(c1)}{r1 + 1}:{col_letter(c2)}{r2 + 1}"
            except _UNREAD:
                self.wb.note(_FORMULAS)
        self.formulas = []

    def sheet_name(self, number: int) -> str:
        """A sheet of the file's order as a formula writes it; Unread when it is no worksheet."""
        at = self.tabs[number] if number < len(self.tabs) else None
        if at is None:
            raise ptg.Unread("no such sheet")
        return self.sheets[at][2] or f"Sheet{at + 1}"

    def defined(self, number: int) -> str | None:
        """The text of the defined name of record `number` (from 0), None when it can't be read."""
        if number not in self.name_said:
            self.name_said[number] = None  # a name that names itself ends here
            d = self.names[number]
            end = _ustr(d, 14, d[3])[1]
            cce, itab = _u16(d, 4), _u16(d, 8)
            try:
                self.name_said[number] = ptg.decode(d[end:end + cce], d[end + cce:], ptg.BIFF8,
                                                    _Refs(self, self.tab(itab - 1) if itab else None), relative=True)
            except _UNREAD:
                pass
        return self.name_said[number]

    def comments(self, sheet: Sheet, noted: list, objects: list) -> None:
        said = {o.ident: o for o in objects if o.kind == 0x19}  # ot: a note
        for row, col, shown, ident, author in noted:
            o = said.get(ident)
            if o is None:
                self.wb.note(notes.LEFT_OUT)
                continue
            text = o.text.replace("\r\n", "\n").replace("\r", "\n")
            runs = self.rich(text, o.runs) if o.runs else None
            notes.add(self.wb, sheet, row, col, Note(text, author, runs, shown))

    def chart_sheet(self, sheet: Sheet, k: int, before: int) -> None:
        """A chart sheet's substream: a page setup as a worksheet's, then the records of its chart."""
        from . import xlsdraw

        begun, depth, setup = k, 1, None
        head: list = []  # its own records, without those of streams inside it
        while k < len(self.recs) and depth:
            typ = self.recs[k][1]
            depth += {0x0809: 1, 0x000A: -1}.get(typ, 0)
            if depth == 1 and typ in _PAGE_RECORDS:
                head.append(self.recs[k])
                if typ == 0x00A1 and len(self.recs[k][2]) >= 34:
                    setup = self.recs[k][2]
            k += 1
        self.sheet(sheet, 0, head)
        flags = _u16(setup, 10) if setup is not None else 4
        sheet.page.landscape = bool(flags & 0x44) or not flags & 2  # it prints lying unless its setup says standing
        records = [r[1:] for r in self.recs[begun:k]]
        try:
            made = xlsdraw.chart(self.drawings(), records)
        except (struct.error, IndexError, ValueError, KeyError, TypeError):
            made = None
        if made is None:
            return  # it stays among the chart sheets left out
        sheet.drawings = [made]
        self.wb.chart_sheets.append((before, sheet))

    def name_texts(self) -> list:
        """The defined names as formulas name them, None for a built-in one."""
        return [None if _u16(d, 0) & 0x20 else _ustr(d, 14, d[3])[0] for d in self.names]

    def prefix(self, ixti: int) -> str:
        """The sheet name before a formula's reference; ValueError for another workbook's and for a span of sheets."""
        link, first, last = self.xti[ixti] if ixti < len(self.xti) else (None, None, None)
        if link is None or first != last or (self.sups and not (link < len(self.sups) and self.sups[link])):
            raise ValueError("external reference")
        at = self.tabs[first] if first < len(self.tabs) else None
        if at is None:
            raise ValueError("no such sheet")
        return quote_sheet(self.sheets[at][2]) + "!"

    def own_book(self, link: int) -> bool:
        return link < len(self.sups) and self.sups[link]

    def area(self, tokens: bytes) -> tuple | None:
        """The cells a formula names that is nothing but a reference to another sheet's: (sheet, first and last row, first and
        last column)."""
        if len(tokens) >= 7 and tokens[0] in (0x3A, 0x5A, 0x7A):
            ixti, r1, c1 = struct.unpack_from("<HHH", tokens, 1)
            r2, c2 = r1, c1
        elif len(tokens) >= 11 and tokens[0] in (0x3B, 0x5B, 0x7B):
            ixti, r1, r2, c1, c2 = struct.unpack_from("<HHHHH", tokens, 1)
        else:
            return None
        at = self.tab(self.xti[ixti][1]) if ixti < len(self.xti) else None
        c1, c2 = c1 & 0x3FFF, c2 & 0x3FFF  # above them, whether the reference moves when it is copied
        return (self.wb.sheets[at], r1, r2, c1, c2) if at is not None and r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS else None

    def reference(self, tokens: bytes) -> str:
        """The cells a chart's formula names, when it is one reference to cells of this workbook and nothing else."""
        if len(tokens) not in (7, 11):
            return ""
        found = self.area(tokens)
        if found is None:
            return ""
        try:
            prefix = self.prefix(struct.unpack_from("<H", tokens, 1)[0])
        except ValueError:  # another workbook's, or a span of sheets
            return ""
        _sheet, r1, r2, c1, c2 = found
        first = f"${col_letter(c1)}${r1 + 1}"
        return prefix + (first if (r1, c1) == (r2, c2) else f"{first}:${col_letter(c2)}${r2 + 1}")

    def tab(self, number: int) -> int | None:
        """The worksheet (index into wb.sheets) a sheet number of the file names, None when it names none."""
        at = self.tabs[number] if number < len(self.tabs) else None
        return at if at is not None and at < len(self.wb.sheets) else None

    def drawings(self):
        """What reads the drawings of this workbook's sheets."""
        from . import xlsdraw

        if self.book is None:
            def font(index: int) -> Font | None:
                at = index - 1 if index >= 4 else index
                return self.font(self.fonts[at]) if at < len(self.fonts) else None
            self.book = xlsdraw.Book(self.wb, b"".join(self.store), font, self.color, lambda k: self.formats.get(k, "General"), self.area,
                                     self.reference)
        return self.book

    def font(self, f: tuple) -> Font:
        return Font(f[0], f[1] or 10.0, f[2], f[3], f[4], f[5], None if f[6] in (0x7FFF, 64) else self.color(f[6]), f[7])

    def put(self, sheet: Sheet, row: int, col: int, cell: Cell) -> None:
        sheet.set(row, col, cell)
        self.cells += 1
        if self.cells > MAX_CELLS:
            raise OfficeportError("The workbook has too many cells")

    def read_names(self) -> None:
        self.database_ranges: dict = {}  # a sheet's index -> the range of its _FilterDatabase name
        for number, d in enumerate(self.names):
            flags, cch, cce, itab = _u16(d, 0), d[3], _u16(d, 4), _u16(d, 8)
            name, end = _ustr(d, 14, cch)
            if flags & 0x20 and name[:1] == "\x0d":
                at = self.tab(itab - 1) if itab else None
                if at is not None and len(d) >= end + 11 and d[end] in (0x3B, 0x5B, 0x7B):
                    r1, r2, c1, c2 = struct.unpack_from("<HHHH", d, end + 3)
                    c1, c2 = c1 & 0x3FFF, c2 & 0x3FFF
                    if r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS:
                        self.database_ranges[at] = (r1, c1, r2, c2)
                continue
            if not flags & 0x20:  # a name of the workbook's own: its formula's text
                if flags & 0x0E or not name or name.startswith(_FUTURE):  # a macro's, or a newer function's
                    continue
                sheet_index = self.tab(itab - 1) if itab else None
                if itab and sheet_index is None:
                    continue  # a name of a chart sheet or dialog sheet
                text = self.defined(number)
                if text is None:
                    self.wb.note(_NAMES)
                elif not any(n.name == name and n.sheet == sheet_index for n in self.wb.names):
                    self.wb.names.append(Name(name, text, sheet_index, bool(flags & 1)))
                continue
            name = {"\x06": "_xlnm.Print_Area", "\x07": "_xlnm.Print_Titles"}.get(name[:1], "")
            if not name:
                continue
            rgce = d[end:end + cce]
            areas = []
            i = 0
            while i < len(rgce):
                ptg = rgce[i]
                if ptg in (0x3B, 0x5B, 0x7B) and i + 11 <= len(rgce):
                    ixti, r1, r2, c1, c2 = struct.unpack_from("<HHHHH", rgce, i + 1)
                    areas.append((ixti, r1, r2, c1 & 0x3FFF, c2 & 0x3FFF))
                    i += 11
                elif ptg in (0x3A, 0x5A, 0x7A) and i + 7 <= len(rgce):
                    ixti, r1, c1 = struct.unpack_from("<HHH", rgce, i + 1)
                    areas.append((ixti, r1, r1, c1 & 0x3FFF, c1 & 0x3FFF))
                    i += 7
                elif ptg in (0x29, 0x49, 0x69):  # ptgMemFunc: its size, then the areas inside it
                    i += 3
                elif ptg == 0x10:  # ptgUnion
                    i += 1
                else:
                    break
            if not areas:
                continue
            parts = []
            if any(a[0] >= len(self.xti) or (self.sups and not self.own_book(self.xti[a[0]][0])) for a in areas):
                self.wb.note(_NAMES)  # another workbook's cells
                continue
            sheet_index = self.tab(itab - 1) if itab else None
            if itab and sheet_index is None:
                continue  # a name of a chart sheet or dialog sheet
            for ixti, r1, r2, c1, c2 in areas:
                if ixti < len(self.xti) and sheet_index is None:
                    sheet_index = self.tab(self.xti[ixti][1])
                prefix = quote_sheet(self.wb.sheets[sheet_index].name) + "!" if sheet_index is not None else ""
                if c1 == 0 and c2 >= 255:
                    parts.append(f"{prefix}${r1 + 1}:${r2 + 1}")
                elif r1 == 0 and r2 >= 65535:
                    parts.append(f"{prefix}${col_letter(c1)}:${col_letter(c2)}")
                else:
                    parts.append(f"{prefix}${col_letter(c1)}${r1 + 1}:${col_letter(c2)}${r2 + 1}")
            if any(n.name == name and n.sheet == sheet_index for n in self.wb.names):
                continue  # a name written twice (some writers repeat the print area): the first one counts
            self.wb.names.append(Name(name, ",".join(parts), sheet_index, bool(flags & 1)))
