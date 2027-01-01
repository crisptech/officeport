"""Excel binary workbooks (.xlsb, [MS-XLSB]): read. Records of the workbook, styles, shared strings and sheet
parts and chart sheets; formulas are turned back into text from their parsed tokens (Rgce). The drawing parts are the
same XML as .xlsx's and are read by the same code; comments, validation, filters, protection and page breaks are read by
xlsbkept, the conditional formatting of Excel 2010 by xlsbcf14."""

from __future__ import annotations

import math
import struct
from pathlib import Path

from ..errors import OfficeportError
from ..package import Package
from . import bincf, calc, links, numfmt, outline, protection, ptg, xlsbcf14, xlsbkept
from .formula import quote_sheet
from .model import (
    MAX_CELLS,
    MAX_COLS,
    MAX_ROWS,
    MAX_RUNS,
    PAPER,
    Align,
    Border,
    Cell,
    Fill,
    Font,
    Name,
    Sheet,
    Side,
    Style,
    StyleTable,
    Workbook,
    col_letter,
    split_runs,
)
from .xlsx import (
    _DROPPED,
    INDEXED,
    REL_BASE,
    THEME_ORDER,
    _drawings,
    _fmt_kind,
    _number,
    _point_at,
    _theme,
    _without_drawing_note,
    chars_to_points,
    tint,
)

MAX_PART = 512 << 20

# record types ([MS-XLSB] 2.3.2)
ROW_HDR, CELL_BLANK, CELL_RK, CELL_ERROR, CELL_BOOL, CELL_REAL, CELL_ST, CELL_ISST = 0, 1, 2, 3, 4, 5, 6, 7
FMLA_STRING, FMLA_NUM, FMLA_BOOL, FMLA_ERROR = 8, 9, 10, 11
SST_ITEM, NAME, FONT, FMT, FILL, BORDER, XF = 19, 39, 43, 44, 45, 46, 47
COL_INFO, CELL_RSTRING = 60, 62
BEGIN_WS_VIEW, END_WS_VIEW, WS_PROP, WS_DIM, PANE = 137, 138, 147, 148, 151
WB_PROP, BUNDLE_SH, BOOK_VIEW = 153, 156, 158
CALC_PROP, BOOK_PROTECTION, BOOK_PROTECTION_ISO = 157, 534, 677
MERGE_CELL = 176
BEGIN_EXTERNALS, END_EXTERNALS, SUP_SELF, SUP_SAME, EXTERN_SHEET = 353, 354, 357, 358, 362
ARR_FMLA, SHR_FMLA = 426, 427
INDEXED_COLOR, WS_FMT_INFO, HLINK = 475, 485, 494
MARGINS, PRINT_OPTIONS, PAGE_SETUP, BEGIN_HEADER_FOOTER = 476, 477, 478, 479
BEGIN_CELL_XFS, END_CELL_XFS = 617, 618
DRAWING = 550
CS_PAGE_SETUP = 652

ERR = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?", 0x24: "#NUM!", 0x2A: "#N/A",
       0x2B: "#GETTING_DATA"}
BORDER_DG = {1: "thin", 2: "medium", 3: "dashed", 4: "dotted", 5: "thick", 6: "double", 7: "hair", 8: "mediumDashed",
             9: "dashDot", 10: "mediumDashDot", 11: "dashDotDot", 12: "mediumDashDotDot", 13: "slantDashDot"}
FILL_FLS = {1: "solid", 2: "mediumGray", 3: "darkGray", 4: "lightGray", 5: "darkHorizontal", 6: "darkVertical",
            7: "darkDown", 8: "darkUp", 9: "darkGrid", 10: "darkTrellis", 11: "lightHorizontal", 12: "lightVertical",
            13: "lightDown", 14: "lightUp", 15: "lightGrid", 16: "lightTrellis", 17: "gray125", 18: "gray0625"}
HALIGN = {1: "left", 2: "center", 3: "right", 4: "fill", 5: "justify", 6: "centerContinuous", 7: "distributed"}
VALIGN = {0: "top", 1: "center", 3: "justify", 4: "distributed"}


def records(data: bytes):
    """(type, payload) of each record (2.1.4: type in 1-2 bytes, size in 1-4, 7 bits each)."""
    pos, n = 0, len(data)
    while pos < n:
        b = data[pos]
        pos += 1
        rtype = b & 0x7F
        if b & 0x80:
            if pos >= n:
                raise OfficeportError("A record is cut off")
            rtype |= (data[pos] & 0x7F) << 7
            pos += 1
        size = 0
        for k in range(4):
            if pos >= n:
                raise OfficeportError("A record is cut off")
            b = data[pos]
            pos += 1
            size |= (b & 0x7F) << (7 * k)
            if not b & 0x80:
                break
        if pos + size > n:
            raise OfficeportError("A record runs past the end of its part")
        yield rtype, data[pos:pos + size]
        pos += size


class _Buf:
    __slots__ = ("d", "p")

    def __init__(self, d: bytes, p: int = 0):
        self.d, self.p = d, p

    def take(self, n: int) -> bytes:
        if n < 0 or self.p + n > len(self.d):
            raise OfficeportError("A record is shorter than its fields")
        b = self.d[self.p:self.p + n]
        self.p += n
        return b

    def u8(self) -> int:
        return self.take(1)[0]

    def u16(self) -> int:
        return struct.unpack("<H", self.take(2))[0]

    def i16(self) -> int:
        return struct.unpack("<h", self.take(2))[0]

    def u32(self) -> int:
        return struct.unpack("<I", self.take(4))[0]

    def i32(self) -> int:
        return struct.unpack("<i", self.take(4))[0]

    def f64(self) -> float:
        return struct.unpack("<d", self.take(8))[0]

    def wstr(self, nullable: bool = False) -> str | None:
        n = self.u32()
        if nullable and n == 0xFFFFFFFF:
            return None
        if n > 0x7FFFFFFF // 2:
            raise OfficeportError("A string is longer than its record")
        return self.take(2 * n).decode("utf-16-le", "replace")

    def rich(self) -> tuple[str, list]:
        """A RichStr ([MS-XLSB] 2.5.121): the text and its StrRuns, (first character, font index)."""
        flags = self.u8()
        s = self.wstr() or ""
        marks = []
        if flags & 1:
            raw = self.take(4 * self.u32())
            marks = [struct.unpack_from("<HH", raw, k) for k in range(0, len(raw), 4)]
        return s, marks

    def left(self) -> int:
        return len(self.d) - self.p


def _color(b: _Buf, theme: dict, indexed: list) -> str | None:
    first = b.u8()
    kind = first >> 1
    index = b.u8()
    t = b.i16()
    r, g, bl, _a = b.take(4)
    rgb = None
    if kind == 1:
        rgb = indexed[index] if index < len(indexed) else None
    elif kind == 2:
        rgb = f"{r:02X}{g:02X}{bl:02X}"
    elif kind == 3:
        rgb = theme.get(THEME_ORDER[index]) if index < len(THEME_ORDER) else None
    if rgb and t:
        rgb = tint(rgb, t / 32767)
    return rgb


def read(path: str | Path) -> Workbook:
    pkg = Package(path)
    try:
        return _read(pkg)
    finally:
        pkg.close()


def _part(pkg: Package, name: str) -> bytes:
    info = pkg.members.get(name.lower())
    if info is None:
        raise OfficeportError(f"The workbook lacks the part {name}")
    if info.file_size > MAX_PART:
        raise OfficeportError(f"The part {name} is too large")
    import zipfile
    import zlib
    try:
        with pkg.zip.open(info) as f:
            data = f.read(MAX_PART + 1)
    except (zipfile.BadZipFile, zlib.error, OSError, ValueError, EOFError, NotImplementedError, RuntimeError,
            OverflowError) as e:
        raise OfficeportError(f"The part {name} cannot be unpacked ({type(e).__name__})") from None
    if len(data) > MAX_PART:
        raise OfficeportError(f"The part {name} is too large")
    return data


def _read(pkg: Package) -> Workbook:
    wb_part = None
    for typ, target in pkg.rels("").values():
        if typ.endswith("/officeDocument"):
            wb_part = target
    if wb_part is None or not wb_part.lower().endswith(".bin") or not pkg.has(wb_part):
        raise OfficeportError("Not a binary workbook (.xlsb)")
    rels = pkg.rels(wb_part)
    wb = Workbook()
    theme = wb.theme = _theme(pkg, wb_part)
    indexed = list(INDEXED)
    sheets = []  # (name, state, rel id)
    names_raw = []
    xti: list[tuple[int, int, int]] = []
    sups: list[str] = []
    active = 0
    in_ext = False
    try:
        for rt, payload in records(_part(pkg, wb_part)):
            b = _Buf(payload)
            if rt == BUNDLE_SH:
                state = b.u32()
                b.u32()
                rid = b.wstr(nullable=True)
                name = b.wstr() or f"Sheet{len(sheets) + 1}"
                sheets.append((name, {0: "visible", 1: "hidden", 2: "veryHidden"}.get(state, "visible"), rid))
            elif rt == WB_PROP:
                wb.date1904 = bool(b.u32() & 1)
            elif rt in (BOOK_PROTECTION, BOOK_PROTECTION_ISO):
                iso = rt == BOOK_PROTECTION_ISO
                keyed = b.u32()  # two passwords' checks, or the first one's number of rounds
                if iso:
                    b.u32()
                if b.u16() & 1:
                    wb.locked = True
                    if iso or keyed & 0xFFFF:
                        wb.note(protection.BOOK)
            elif rt == CALC_PROP:
                b.take(8)
                turns, change = b.u32(), b.f64()
                b.u32()
                flags = b.u16()
                wb.circles, wb.as_shown = calc.circles(turns, change) if flags & 4 else None, not flags & 8
            elif rt == BOOK_VIEW:
                b.take(24)
                active = b.u32()
            elif rt == NAME:
                flags = b.u32()
                b.u8()
                itab = b.u32()
                name = b.wstr() or ""
                cce = b.u32()
                rgce = b.take(cce)
                cb = b.u32()
                rgcb = b.take(cb)
                names_raw.append((name, flags, itab, rgce, rgcb))
            elif rt == BEGIN_EXTERNALS:
                in_ext = True
            elif rt == END_EXTERNALS:
                in_ext = False
            elif in_ext and rt == SUP_SELF:
                sups.append("self")
            elif in_ext and rt == SUP_SAME:
                sups.append("same")
            elif in_ext and rt == EXTERN_SHEET:
                for _ in range(min(b.u32(), 65535)):
                    xti.append((b.u32(), b.i32(), b.i32()))
            elif in_ext:
                sups.append("other")
    except struct.error:
        raise OfficeportError("A workbook record can't be read") from None
    if not sheets:
        raise OfficeportError("The workbook has no sheets")
    if any(n.endswith("vbaproject.bin") for n in pkg.members):
        wb.note("Macros (VBA) left out")
    styles_part = sst_part = None
    for typ, target in rels.values():
        if typ == REL_BASE + "styles":
            styles_part = target
        elif typ == REL_BASE + "sharedStrings":
            sst_part = target
    fonts: list = []
    xf = _styles(pkg, styles_part, wb, theme, indexed, fonts)
    sst, marks = _sst(pkg, sst_part)
    rich = {}
    for i, found in marks.items():
        runs = _runs(sst[i], found, fonts)
        if runs:
            rich[i] = runs
    ctx = _Ctx([s[0] for s in sheets], xti, sups, names_raw)
    count = [0]
    local: list = []  # the sheets as a name's itab counts them: an index into wb.sheets, None for one that is no worksheet

    def filled(sheet: Sheet, target: str) -> Sheet:
        rules = bincf.XlsbRules(sheet, wb, lambda x: _color(x, theme, indexed), ctx.decode)
        _sheet(pkg, target, sheet, wb, xf, sst, rich, fonts, ctx, count, rules)
        return sheet

    for name, state, rid in sheets:
        typ, target = rels.get(rid or "", ("", ""))
        if not typ.endswith("/worksheet"):
            wb.note("Chart sheets and dialog sheets left out")
            local.append(None)
            if typ.endswith("/chartsheet") and pkg.has(target):
                before = wb.lost[_DROPPED["drawing"]]
                chart = Sheet(name=name, state=state)
                chart.page.landscape = True  # unless its page setup says standing
                wb.chart_sheets.append((len(wb.sheets), filled(chart, target)))
                _without_drawing_note(wb, before)
            continue
        sheet = filled(Sheet(name=name, state=state), target)
        xlsbkept.comments(pkg, target, sheet, wb, records, _Buf, lambda text, marks: _runs(text, marks, fonts))
        local.append(len(wb.sheets))
        wb.sheets.append(sheet)
    if not wb.sheets:
        raise OfficeportError("The workbook has no worksheets")
    wb.active = active if 0 <= active < len(wb.sheets) else 0
    _drawings(pkg, wb)
    for name, flags, itab, rgce, rgcb in names_raw:
        if flags & (1 << 17) or flags & 0x2:  # a future function's name, a macro function
            continue
        sheet = None
        if itab != 0xFFFFFFFF:
            if itab < len(local) and local[itab] is None:
                continue  # a name of a chart sheet or dialog sheet
            sheet = local[itab] if itab < len(local) else None
        try:
            text = ctx.decode(rgce, rgcb, 0, 0, in_name=True)
        except (ptg.Unread, OfficeportError, struct.error, IndexError, KeyError):
            wb.note("Defined names that can't be read left out")
            continue
        if flags & 0x20 and not name.startswith("_xlnm."):  # fBuiltin
            name = "_xlnm." + name
        wb.names.append(Name(name, text, sheet, bool(flags & 1)))
    return wb


def _styles(pkg: Package, part: str | None, wb: Workbook, theme: dict, indexed: list, fonts: list) -> list[int]:
    table = StyleTable(wb)
    if part is None or not pkg.has(part):
        return [0]
    fmts = dict(numfmt.BUILTIN)
    fills, borders, xfs = [], [], []
    in_xfs = False
    try:
        for rt, payload in records(_part(pkg, part)):
            b = _Buf(payload)
            if rt == bincf.DXF:
                wb.dxfs.append(bincf.xlsb_dxf(b, lambda x: _color(x, theme, indexed), BORDER_DG, FILL_FLS))
            elif rt == FMT:
                ifmt = b.u16()
                fmts[ifmt] = b.wstr() or "General"
            elif rt == FONT:
                height = b.u16()
                grbit = b.u16()
                weight = b.u16()
                sss = b.u16()
                uls = b.u8()
                b.take(3)
                color = _color(b, theme, indexed)
                b.u8()
                name = b.wstr() or "Calibri"
                fonts.append(Font(name=name, size=height / 20, bold=weight >= 0x02BC, italic=bool(grbit & 2),
                                  underline={1: "single", 2: "double", 0x21: "singleAccounting",
                                             0x22: "doubleAccounting"}.get(uls), strike=bool(grbit & 8), color=color,
                                  vert={1: "superscript", 2: "subscript"}.get(sss)))
            elif rt == FILL:
                fls = b.u32()
                fg = _color(b, theme, indexed)
                bg = _color(b, theme, indexed)
                if fls == 0x28:
                    wb.note("Gradient fills kept as their first colour")
                    fills.append(Fill("solid", fg))
                elif fls in FILL_FLS:
                    fills.append(Fill(FILL_FLS[fls], fg, bg))
                else:
                    fills.append(None)
            elif rt == BORDER:
                flags = b.u8()
                sides = {}
                for side in ("top", "bottom", "left", "right", "diagonal"):
                    dg = b.u8()
                    b.u8()
                    color = _color(b, theme, indexed)
                    if dg in BORDER_DG:
                        sides[side] = Side(BORDER_DG[dg], color)
                if "diagonal" in sides and not flags & 3:
                    del sides["diagonal"]
                borders.append(Border(**sides, diagonal_down=bool(flags & 1), diagonal_up=bool(flags & 2))
                               if sides else None)
            elif rt == BEGIN_CELL_XFS:
                in_xfs = True
            elif rt == END_CELL_XFS:
                in_xfs = False
            elif rt == XF and in_xfs:
                b.u16()
                ifmt, ifont, ifill, iborder = b.u16(), b.u16(), b.u16(), b.u16()
                trot, indent = b.u8(), b.u8()
                bits = b.u32()
                font = fonts[ifont] if ifont < len(fonts) else (fonts[0] if fonts else Font())
                align = Align(horizontal=HALIGN.get(bits & 7), vertical=VALIGN.get((bits >> 3) & 7),
                              wrap=bool(bits & 0x40), indent=indent, rotation=trot if trot <= 180 or trot == 255 else 0,
                              shrink=bool(bits & 0x100))
                xfs.append(table.index(Style(font=font, fill=fills[ifill] if ifill < len(fills) else None,
                                             border=borders[iborder] if iborder < len(borders) else None,
                                             align=None if align == Align() else align,
                                             numfmt=fmts.get(ifmt, "General"), locked=bool(bits & 0x1000),
                                             hidden=bool(bits & 0x2000))))
    except struct.error:
        raise OfficeportError("A style record can't be read") from None
    if xfs and xfs[0] != 0:
        k = xfs[0]
        wb.styles[0], wb.styles[k] = wb.styles[k], wb.styles[0]
        xfs = [0 if i == k else (k if i == 0 else i) for i in xfs]
    return xfs or [0]


def _sst(pkg: Package, part: str | None) -> tuple[list[str], dict]:
    """The strings, and the formatting runs of the ones that have them by index."""
    if part is None or not pkg.has(part):
        return [], {}
    out, marks = [], {}
    for rt, payload in records(_part(pkg, part)):
        if rt == SST_ITEM:
            s, found = _Buf(payload).rich()
            if found:
                marks[len(out)] = found
            out.append(s)
    return out, marks


def _runs(text: str, marks: list, fonts: list) -> tuple | None:
    return split_runs(text, [(at, fonts[i] if i < len(fonts) else None) for at, i in marks[:MAX_RUNS]])


def _rk(v: int) -> float:
    if v & 2:
        x = float(struct.unpack("<i", struct.pack("<I", v))[0] >> 2)
    else:
        x = struct.unpack("<d", struct.pack("<Q", (v & 0xFFFFFFFC) << 32))[0]
    return x / 100 if v & 1 else x


def _sheet(pkg: Package, part: str, sheet: Sheet, wb: Workbook, xf: list, sst: list, rich: dict, fonts: list, ctx: _Ctx,
           count: list, conditions: bincf.XlsbRules) -> None:
    if not pkg.has(part):
        raise OfficeportError(f"The worksheet {sheet.name} is missing")
    data = _part(pkg, part)
    addresses = None
    row = -1
    row_cells: dict = {}
    listed: set | None = None  # the rows the file names, where it hides all others
    kinds = [_fmt_kind(st.numfmt) for st in wb.styles]
    shared_wait = []  # (cell, row, col, base row, base col)
    shared = {}
    page_fit = [(1, 1), False]
    drawing_rid = None
    kept = xlsbkept.Kept(sheet, wb, _Buf, ctx.decode_loose)
    newer = xlsbcf14.Rules14(conditions)
    try:
        for rt, payload in records(data):
            if rt <= FMLA_ERROR or rt == CELL_RSTRING:
                if rt == ROW_HDR:
                    b = _Buf(payload)
                    r = b.u32()
                    if r >= MAX_ROWS:
                        raise OfficeportError("A row lies outside the sheet")
                    b.u32()
                    height = b.u16()
                    flags = b.u16()
                    if listed is not None:
                        listed.add(r)
                    if flags & (1 << 12):
                        sheet.row_hidden.add(r)
                    if flags & (1 << 13) and height <= 8192:
                        sheet.row_heights[r] = height / 20
                    outline.add(sheet.row_outline, r, r, flags >> 8 & 7)
                    if flags & (1 << 11):
                        sheet.row_outline.closed.add(r)
                    row = r
                    row_cells = sheet.rows.setdefault(r, {})
                    continue
                if row < 0:
                    raise OfficeportError("A cell comes before its row")
                b = _Buf(payload)
                col = b.u32()
                if col >= MAX_COLS:
                    raise OfficeportError("A cell lies outside the sheet")
                si = b.u32() & 0xFFFFFF
                style = xf[si] if si < len(xf) else 0
                cell = Cell(style=style)
                fmt = kinds[style]
                if rt == CELL_RK:
                    _number(cell, _rk(b.u32()), fmt, wb.date1904)
                elif rt in (CELL_REAL, FMLA_NUM):
                    x = b.f64()
                    if math.isfinite(x):
                        _number(cell, x, fmt, wb.date1904)
                elif rt in (CELL_ST, FMLA_STRING):
                    cell.value, cell.kind = b.wstr() or "", "s"
                elif rt == CELL_ISST:
                    i = b.u32()
                    if i < len(sst):
                        cell.value, cell.kind = sst[i], "s"
                        if rich and i in rich:
                            sheet.rich[(row, col)] = rich[i]
                elif rt == CELL_RSTRING:
                    cell.value, found = b.rich()
                    cell.kind = "s"
                    runs = _runs(cell.value, found, fonts) if found else None
                    if runs:
                        sheet.rich[(row, col)] = runs
                elif rt in (CELL_BOOL, FMLA_BOOL):
                    cell.value, cell.kind = bool(b.u8()), "b"
                elif rt in (CELL_ERROR, FMLA_ERROR):
                    cell.value, cell.kind = ERR.get(b.u8(), "#VALUE!"), "e"
                if FMLA_STRING <= rt <= FMLA_ERROR:
                    b.u16()
                    cce = b.u32()
                    if cce > 16384:
                        raise OfficeportError("A formula is longer than allowed")
                    rgce = b.take(cce)
                    rgcb = b.take(b.u32())
                    if rgce[:1] == b"\x01" and len(rgce) >= 5:
                        base_row = struct.unpack_from("<I", rgce, 1)[0]
                        base_col = struct.unpack_from("<I", rgcb, 0)[0] if len(rgcb) >= 4 else col
                        shared_wait.append((cell, row, col, base_row, base_col))
                    else:
                        try:
                            cell.formula = ctx.decode(rgce, rgcb, row, col)
                        except (ptg.Unread, struct.error, IndexError, KeyError, OfficeportError):
                            wb.note("Formulas that can't be read kept as their values")
                if cell.kind is None and not style and cell.formula is None and rt != FMLA_STRING:
                    continue
                row_cells[col] = cell
                count[0] += 1
                if count[0] > MAX_CELLS:
                    raise OfficeportError("The workbook has too many cells")
            elif rt == SHR_FMLA:
                b = _Buf(payload)
                r1, r2, c1, c2 = b.u32(), b.u32(), b.u32(), b.u32()
                cce = b.u32()
                rgce = b.take(cce)
                rgcb = b.take(b.u32())
                shared[(r1, c1)] = (rgce, rgcb)
            elif rt == ARR_FMLA:
                b = _Buf(payload)
                r1, r2, c1, c2 = b.u32(), b.u32(), b.u32(), b.u32()
                b.u8()
                cce = b.u32()
                rgce = b.take(cce)
                rgcb = b.take(b.u32())
                top = sheet.cell(r1, c1)
                if top is not None:
                    try:
                        top.formula = ctx.decode(rgce, rgcb, r1, c1)
                        top.array = f"{col_letter(c1)}{r1 + 1}:{col_letter(c2)}{r2 + 1}"
                    except (ptg.Unread, struct.error, IndexError, KeyError, OfficeportError):
                        wb.note("Formulas that can't be read kept as their values")
            elif rt == COL_INFO:
                b = _Buf(payload)
                first, lastc, width, ixfe, flags = b.u32(), b.u32(), b.u32(), b.u32(), b.u16()
                if first > lastc or lastc >= MAX_COLS:
                    continue
                if lastc - first >= 1024:
                    if not flags & 1:
                        sheet.default_width = chars_to_points(width / 256)
                    continue
                outline.add(sheet.col_outline, first, lastc, flags >> 8 & 7)
                if flags & (1 << 12):
                    sheet.col_outline.closed.add(first)
                for c in range(first, lastc + 1):
                    sheet.col_widths[c] = chars_to_points(width / 256)
                    if flags & 1:
                        sheet.col_hidden.add(c)
                    if ixfe and ixfe < len(xf) and xf[ixfe]:
                        sheet.col_styles[c] = xf[ixfe]
            elif rt == WS_FMT_INFO:
                b = _Buf(payload)
                dx = b.u32()
                b.u16()
                height = b.u16()
                flags = b.u16()
                if flags & 2:
                    listed = set()
                if dx != 0xFFFFFFFF and 0 < dx <= 65535:
                    sheet.default_width = chars_to_points(dx / 256)
                if flags & 1 and 0 < height <= 8192:
                    sheet.default_height = height / 20
                elif 0 < height <= 8192:
                    sheet.usual_height = height / 20
            elif rt == BEGIN_WS_VIEW:
                b = _Buf(payload)
                flags = b.u16()
                sheet.show_grid = bool(flags & 4)
                if len(payload) >= 26:  # BrtBeginWsView: xlView, rwTop, colLeft, icvHdr, reserved, wScale, wScaleNormal
                    preview = b.u32() != 0
                    b.take(12)
                    zoom, normal = b.u16(), b.u16()
                    zoom = normal if preview else zoom
                    sheet.zoom = zoom if 10 <= zoom <= 400 else 100
                sheet.right_to_left = bool(flags & 0x20)
            elif rt == PANE:
                b = _Buf(payload)
                xs, ys = b.f64(), b.f64()
                b.take(12)
                flags = b.u8()
                if flags & 3 and math.isfinite(xs) and math.isfinite(ys):
                    cols_, rows_ = int(xs), int(ys)
                    if 0 <= rows_ < MAX_ROWS and 0 <= cols_ < MAX_COLS and (rows_ or cols_):
                        sheet.freeze = (rows_, cols_)
            elif rt == MERGE_CELL:
                b = _Buf(payload)
                r1, r2, c1, c2 = b.u32(), b.u32(), b.u32(), b.u32()
                if r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS and (r1 != r2 or c1 != c2):
                    sheet.merges.append((r1, c1, r2, c2))
            elif rt == WS_PROP:
                b = _Buf(payload)
                flags = b.u16()
                page_fit[1] = bool(flags & 0x100)  # fFitToPage
                sheet.row_outline.before, sheet.col_outline.before = not flags & 0x40, not flags & 0x80
                b.u8()
                sheet.tab_color = conditions.color(b)
            elif rt == MARGINS:
                b = _Buf(payload)
                m = [b.f64() for _ in range(6)]  # left, right, top, bottom, header, footer (inches)
                if all(math.isfinite(x) and 0 <= x < 49 for x in m):
                    sheet.page.margins = tuple(m)
            elif rt == PRINT_OPTIONS:
                flags = _Buf(payload).u16()
                sheet.page.center = (bool(flags & 1), bool(flags & 2))
                sheet.page.grid = bool(flags & 8)
            elif rt == CS_PAGE_SETUP:
                b = _Buf(payload)
                paper = b.u32()
                b.take(14)  # resolutions, copies, first page number
                flags = b.u16()
                if paper in PAPER:
                    sheet.page.paper = PAPER[paper]
                sheet.page.landscape = bool(flags & 0x0B)  # fLandscape, or settings that say nothing of it
            elif rt == PAGE_SETUP:
                b = _Buf(payload)
                paper, scale = b.u32(), b.u32()
                b.take(16)  # resolutions, copies, first page number
                fit_w, fit_h = b.u32(), b.u32()
                flags = b.u16()
                if paper in PAPER:
                    sheet.page.paper = PAPER[paper]
                sheet.page.scale = scale if 10 <= scale <= 400 else 100
                page_fit[0] = (min(fit_w, 32767), min(fit_h, 32767))
                sheet.page.landscape = bool(flags & 2) and not flags & 0x40  # fLandscape, unless fNoOrient
            elif rt == BEGIN_HEADER_FOOTER:
                b = _Buf(payload)
                b.u16()
                sheet.page.header = b.wstr(nullable=True) or ""
                sheet.page.footer = b.wstr(nullable=True) or ""
            elif rt == HLINK:
                b = _Buf(payload)
                r1, r2, c1, c2 = b.u32(), b.u32(), b.u32(), b.u32()
                rid, where = b.wstr(nullable=True), b.wstr(nullable=True)
                if rid and addresses is None:
                    addresses = pkg.hyperlinks(part)
                links.add(sheet, r1, c1, r2, c2, links.joined(addresses.get(rid) if rid else None, where))
            elif rt in xlsbkept.RECORDS:
                kept.feed(rt, payload)
            elif rt == DRAWING:
                drawing_rid = _Buf(payload).wstr()
                wb.note(_DROPPED["drawing"])  # for the writers; the pages draw what they can
            elif rt in bincf.XLSB_RECORDS:
                conditions.feed(rt, _Buf(payload))
            elif rt in xlsbcf14.RECORDS:
                newer.feed(rt, _Buf(payload))
    except struct.error:
        raise OfficeportError("A worksheet record can't be read") from None
    kept.finish()
    if listed is not None:
        sheet.hide_unlisted(listed)
    newer.finish()
    if page_fit[1]:
        sheet.page.fit = page_fit[0]
    for cell, r, c, br, bc in shared_wait:
        got = shared.get((br, bc))
        if got is None:
            wb.note("Formulas that can't be read kept as their values")
            continue
        try:
            cell.formula = ctx.decode(got[0], got[1], r, c)
        except (ptg.Unread, struct.error, IndexError, KeyError, OfficeportError):
            wb.note("Formulas that can't be read kept as their values")
    for r in [r for r, cells in sheet.rows.items() if not cells]:
        del sheet.rows[r]
    if drawing_rid:
        _point_at(pkg, part, drawing_rid, sheet)


class _Ctx:
    """What formulas refer to: the sheets by index, the external sheet table and the defined names."""

    def __init__(self, sheet_names: list, xti: list, sups: list, names: list):
        self.sheet_names, self.xti, self.sups, self.names = sheet_names, xti, sups, names

    def decode_loose(self, rgce: bytes, rgcb: bytes, br: int, bc: int) -> str:
        """decode, raising ValueError for what it can't read."""
        try:
            return self.decode(rgce, rgcb, br, bc)
        except ptg.Unread as e:
            raise ValueError(str(e)) from None

    def sheet_prefix(self, ixti: int) -> str:
        if ixti >= len(self.xti):
            raise ptg.Unread("external sheet")
        link, first, last = self.xti[ixti]
        if link < len(self.sups) and self.sups[link] != "self":
            raise ptg.Unread("another workbook")
        if first == -2:
            return ""
        if first < 0 or first >= len(self.sheet_names):
            return "#REF!"
        name = quote_sheet(self.sheet_names[first])
        if last != first and 0 <= last < len(self.sheet_names):
            both = self.sheet_names[first] + ":" + self.sheet_names[last]
            name = quote_sheet(both) if not name.startswith("'") else "'" + both.replace("'", "''") + "'"
        return name + "!"

    def prefix(self, ixti: int) -> str:
        return self.sheet_prefix(ixti)

    def name(self, index: int) -> str:
        if not 1 <= index <= len(self.names):
            raise ptg.Unread("name")
        return self.names[index - 1][0]

    def external(self, ixti: int, index: int) -> str:
        raise ptg.Unread("external name")

    def callable(self, name: str) -> bool:
        return True

    def decode(self, rgce: bytes, rgcb: bytes, br: int, bc: int, in_name: bool = False) -> str:
        return ptg.decode(rgce, rgcb, ptg.BIFF12, self, br, bc, in_name)
