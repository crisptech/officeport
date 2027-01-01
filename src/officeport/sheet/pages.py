"""Sheets laid out on pages the way a spreadsheet application prints them, from the workbook model.

    pages, notes = layout(wb, fonts)   # pages for pdf.PdfOut.write; notes: what isn't drawn, with counts

Sources: ECMA-376 Part 1 (18.3.1.13 column widths in digit widths with 2 pixels of padding a side and a pixel of
gridline; 18.3.1.62 page setup; 18.3.1.46 headers and footers and their codes; 18.2.5 the _xlnm.Print_Area and
_xlnm.Print_Titles names; 18.3.1.73 row breaks) and [MS-OI29500]. Lengths on the sheet are counted in pixels of
96 to the inch as the application draws them (a column of 8.43 digits is 64 pixels), then in points.

Per visible sheet: the print range (print areas, else the used cells, merged ranges and drawings), its rows and
columns cut into pages (heights and widths of rows and columns that are not hidden, manual breaks, print titles on
every page, headings), scaled (the scale, or the largest whole percent that fits the pages asked for, when manual
breaks don't count), placed on the paper (margins, centring) in page order (down then over, or over then down).
On a page: fills, printed gridlines, borders, the cells' shown text (number formats, General fitted to the column,
#### for a number too wide, text running over into empty neighbours and cut at full ones, alignment, indent, wrap,
rotation, stacked text, conditional formatting (conditional.py, icons.py), right-to-left sheets, mixed formatting inside a cell run by run), merged ranges, pictures and charts, headers and footers."""

from __future__ import annotations

import datetime as dt
import math
import re
import unicodedata
from bisect import bisect_right
from collections import Counter
from dataclasses import replace
from itertools import pairwise

import typeport

from ..errors import OfficeportError
from . import hfcode, links, odsprint
from .icons import icon_ops
from .model import MAX_COLS, MAX_ROWS, RICH, Border, Cell, Font, Style, Workbook, col_letter
from .shown import shown

PX = 0.75  # points in a pixel at 96 dpi
ICON = 16 * PX  # the side of an icon of conditional formatting
FADE_END = 0.9  # how much of a fading data bar's far end is white
CHAR_PT = 5.55  # the model's points per width unit of xlsx-family files (16d-1: xlsx.CHAR_PT)
LETTER = (612.0, 792.0)
MAX_PAGES = 2000
# superscript and subscript in a run, as Excel's own PDFs draw them (measured on the EPA workbooks of the test set):
# two thirds of the size, the baseline raised or lowered by these shares of the full size
SCRIPT_SIZE, SUPER_RISE, SUB_DROP = 2 / 3, 0.48, 0.18
EPS = 1e-6
_RTL = re.compile("[֐-ࣿיִ-﷿ﹰ-﻿]")
_CJK = re.compile("[⺀-鿿가-힯豈-﫿＀-￯]")
_JOINING = frozenset("\u200d\u094d\u09cd\u0a4d\u0acd\u0b4d\u0c4d\u0ccd\u0d4d\u0dca\u1039\u17d2")  # the next letter goes with the one before
_BREAKABLE = re.compile(r" +|[⺀-鿿가-힯豈-﫿＀-￯]|[^ ⺀-鿿가-힯豈-﫿＀-￯]+")


def _tokens(text: str) -> list[str]:
    """What a wrapped cell's text can be broken into: spaces, words, East Asian characters; the words of Thai, Lao, Khmer
    and Burmese, which are written without spaces."""
    out = []
    for token in _BREAKABLE.findall(text):
        if token.isascii() or not any(map(typeport.is_unspaced, token)):
            out.append(token)
            continue
        start = 0
        for k, b in enumerate(typeport.line_breaks(token, words=True), 1):
            if b and typeport.is_unspaced(token[k - 1]) or k == len(token):
                out.append(token[start:k])
                start = k
    return out


def _letters(text: str) -> list[str]:
    """The characters of a word that a line may end between: marks and joined letters stay with the letter before."""
    out: list[str] = []
    for ch in text:
        if out and not ch.isascii() and (ch in _JOINING or unicodedata.category(ch)[0] == "M" or out[-1][-1] in _JOINING):
            out[-1] += ch
        else:
            out.append(ch)
    return out
FILL_SHARE = {"gray125": 0.125, "gray0625": 0.0625, "lightGray": 0.25, "mediumGray": 0.5, "darkGray": 0.75,
              "lightHorizontal": 0.25, "lightVertical": 0.25, "lightDown": 0.25, "lightUp": 0.25, "lightGrid": 0.4,
              "lightTrellis": 0.4, "darkHorizontal": 0.5, "darkVertical": 0.5, "darkDown": 0.5, "darkUp": 0.5,
              "darkGrid": 0.6, "darkTrellis": 0.6}
BORDER_PX = {"hair": 0.5, "thin": 1, "dotted": 1, "dashed": 1, "dashDot": 1, "dashDotDot": 1, "medium": 2,
             "mediumDashed": 2, "mediumDashDot": 2, "mediumDashDotDot": 2, "slantDashDot": 2, "thick": 3, "double": 1}


def _mix(fg: str, bg: str, share: float) -> str:
    out = ""
    for i in (0, 2, 4):
        a, b = int(fg[i:i + 2], 16), int(bg[i:i + 2], 16)
        out += f"{round(a * share + b * (1 - share)):02X}"
    return out


class _Rich:
    """A cell's text in runs of fonts, cut by offsets into it. A run's part is (text, font drawn, how far up in points at
    100 %, its full font): the full one counts for the height of its line."""

    def __init__(self, runs: tuple, cell_font: Font):
        self.runs = runs
        self.text = "".join(t for t, _f in runs)
        self.starts, self.looks = [], []
        at = 0
        for t, font in runs:
            if not t:
                continue
            font = font or cell_font
            drawn, rise = font, 0.0
            if font.vert:
                drawn = replace(font, size=font.size * SCRIPT_SIZE, vert=None)
                rise = font.size * (SUPER_RISE if font.vert == "superscript" else -SUB_DROP)
            self.starts.append(at)
            self.looks.append((drawn, rise, font))
            at += len(t)

    def cut(self, a: int, b: int) -> list:
        k = max(bisect_right(self.starts, a) - 1, 0)
        out = []
        while a < b:
            end = min(b, self.starts[k + 1]) if k + 1 < len(self.starts) else b
            out.append((self.text[a:end], *self.looks[k]))
            a, k = end, k + 1
        return out

    def looks_in(self, a: int, b: int) -> list:
        """(font drawn, rise, full font) of [a, b); for nothing, of the run at a."""
        return [part[1:] for part in self.cut(a, b)] or [self.looks[max(bisect_right(self.starts, a) - 1, 0)]]


class _Seg:
    """A rectangle of the sheet (rows r0..r1, columns c0..c1) drawn at (x, y) on the page at scale s."""

    def __init__(self, geo, r0: int, r1: int, c0: int, c1: int, x: float, y: float, s: float, rtl: bool):
        self.geo, self.r0, self.r1, self.c0, self.c1 = geo, r0, r1, c0, c1
        self.x, self.y, self.s, self.rtl = x, y, s, rtl
        self.sx0, self.sy0 = geo.col_x(c0), geo.row_y(r0)
        self.w = (geo.col_x(c1 + 1) - self.sx0) * s
        self.h = (geo.row_y(r1 + 1) - self.sy0) * s

    def rect(self, sx: float, sy: float, sw: float, sh: float) -> tuple:
        """A rectangle of the sheet (points at 100 %) on the page."""
        y = self.y + (sy - self.sy0) * self.s
        if self.rtl:
            x = self.x + self.w - (sx - self.sx0 + sw) * self.s
        else:
            x = self.x + (sx - self.sx0) * self.s
        return x, y, sw * self.s, sh * self.s

    def clip(self) -> tuple:
        return ("Q+", self.x, self.y, self.w, self.h)


EXCEL = ("xlsx", "xlsm", "xltx", "xltm", "xlsb", "xls", "xlt")
DOT = 72 / 600  # a dot of the printer's, in points


class _Geo:
    """Column widths and row heights of one sheet, in points at 100 %."""

    def __init__(self, widths: dict, heights: dict, default_w: float, default_h: float, cols: int, rows: int,
                 rest: int | None = None):
        self.widths, self.heights = widths, heights
        self.rest = MAX_ROWS if rest is None else rest  # the first of the rows hidden to the sheet's end
        self.default_w, self.default_h = default_w, default_h
        self.ncols, self.nrows = cols, rows
        self._cx = [0.0]
        for c in range(cols + 2):
            self._cx.append(self._cx[-1] + widths.get(c, default_w))
        self._ry = [0.0]
        for r in range(rows + 2):
            self._ry.append(self._ry[-1] + self.row_h(r))

    def printed(self, s: float) -> _Geo:
        """The sheet as Excel puts it on paper at a scale: every column and row takes whole dots of the printer's, always
        a little more than its own size. How much more was measured in nine workbooks printed at 32 to 94 %."""
        def up(size: float, more: float) -> float:
            return math.floor(size * s / DOT + more + 0.001) * DOT / s if size > 0 else size
        return _Geo({c: up(w, 1.0) for c, w in self.widths.items()}, {r: up(h, 1.3) for r, h in self.heights.items()},
                    up(self.default_w, 1.0), up(self.default_h, 1.3), self.ncols, self.nrows, self.rest)

    def col_w(self, c: int) -> float:
        return self.widths.get(c, self.default_w)

    def row_h(self, r: int) -> float:
        return self.heights.get(r, self.default_h) if r < self.rest else 0.0

    def col_x(self, c: int) -> float:
        if c < len(self._cx):
            return self._cx[c]
        return self._cx[-1] + (c - len(self._cx) + 1) * self.default_w

    def row_y(self, r: int) -> float:
        if r < len(self._ry):
            return self._ry[r]
        return self._ry[-1] + max(min(r, self.rest) - len(self._ry) + 1, 0) * self.default_h


class Pages:
    def __init__(self, wb: Workbook, fonts, kind: str = "xlsx", name: str = ""):
        self.wb, self.fonts, self.kind, self.name = wb, fonts, kind, name
        self.notes: Counter = Counter()
        self._row_cache: dict = {}
        self.linked: dict = {}  # see find_links
        self._conditions: dict = {}  # id(sheet) -> its rules, see conditions
        self.wanted: dict = {}
        self.aimed: dict = {}  # id(drawing) -> where it goes
        self.areas: list = []  # the places of the text drawn last
        self.unrich: set = set()  # cells whose runs can't be drawn, noted once each
        base = wb.styles[0].font if wb.styles else Font()
        self.base = base
        face = self.face(base)
        digit = max(face.measure(d)[0] for d in "0123456789") * base.size / face.upm  # points
        self.mdw = max(1, round(digit / PX))  # the maximum digit width in pixels
        # On paper a column is as wide as that many digits of the printer's, whose font is a whole number of dots high, not
        # of the screen's: a Verdana 10 digit is 8 pixels (6 pt) there and 53 dots (6.36 pt) here
        dots = max(1, round(digit / max(base.size, 0.1) * round(base.size / DOT)))
        self.stretch = dots * DOT / (self.mdw * PX) if kind in EXCEL else 1.0
        self.default_row_px = self.font_row_px(base)
        # a CSV has no formats: its dates and times show in the PC's own (textsheet reads them as ISO formats)
        self.local_codes = local_codes() if kind in ("csv", "tsv") else {}

    def code(self, st: Style) -> str:
        return self.local_codes.get(st.numfmt, st.numfmt)

    # ---- fonts and text

    def face(self, font: Font, ch: str = ""):
        return self.fonts.face(font.name or "Calibri", font.bold, font.italic)

    def font_row_px(self, font: Font) -> int:
        """The height in pixels a row takes for one line of a font: the font's ascent and descent at its whole
        pixel size, each rounded, and a pixel above and below."""
        key = (font.name, font.size, font.bold, font.italic)
        found = self._row_cache.get(key)
        if found is None:
            face = self.face(font)
            em = round(font.size * 96 / 72)
            found = round(em * face.ascent) + round(em * face.descent) + 2
            self._row_cache[key] = found
        return found

    def pieces(self, text: str, font: Font, rtl_base: bool) -> list:
        """[(face, glyphs, chars, width in points at the font's size)] in display order."""
        result = []
        for face, glyphs, chars, units, adv in self.fonts.line(text, self.face(font), font.bold, font.italic, rtl_base):
            px = font.size * 96 / 72 / face.upm
            result.append((face, glyphs, chars, units * font.size / face.upm, sum(round(a * px) for a in adv) * PX))
        return result

    def width(self, pieces: list, size_scale: float = 1.0) -> float:
        return sum(p[3] for p in pieces) * size_scale

    @staticmethod
    def fit_width(pieces: list) -> float:
        """The width the application weighs a text by when it decides whether it fits: whole pixels a character at
        96 dpi (a Calibri 11 digit is 7 pixels, not 7.43), in points."""
        return sum(p[4] for p in pieces)

    def text_ops(self, pieces: list, font: Font, x: float, baseline: float, s: float, color, angle: float = 0.0) -> list:
        ops = []
        size = font.size * s
        rad = math.radians(angle)
        for face, glyphs, chars, w, _fit in pieces:
            ops.append(("T", x, baseline, face, size, glyphs, chars, color, 0.0, 1.0, angle) if angle else
                       ("T", x, baseline, face, size, glyphs, chars, color, 0.0, 1.0))
            adv = w * s
            x_from, y_from = x, baseline
            x += adv * math.cos(rad)
            baseline -= adv * math.sin(rad)
            up, down = face.ascent * size, face.descent * size
            across, along = abs(math.sin(rad)), math.cos(rad)
            self.areas.append((min(x_from, x) - up * across, min(y_from, baseline) - up * along,
                               max(x_from, x) + down * across, max(y_from, baseline) + down * along))
        if font.underline or font.strike:
            face = self.face(font)
            total = sum(p[3] for p in pieces) * s
            x0 = x - total * math.cos(rad)
            y0 = baseline + total * math.sin(rad)
            if not angle:
                if font.underline:
                    pos, thick = face.underline
                    y = y0 - pos * size
                    ops.append(("L", x0, y, x0 + total, y, max(thick * size, 0.5), color))
                    if font.underline.startswith("double"):
                        ops.append(("L", x0, y + 2 * thick * size, x0 + total, y + 2 * thick * size,
                                    max(thick * size, 0.5), color))
                if font.strike:
                    pos, thick = face.strike
                    ops.append(("L", x0, y0 - pos * size, x0 + total, y0 - pos * size, max(thick * size, 0.5), color))
        return ops

    # ---- geometry

    def geometry(self, sheet, rows: int, cols: int) -> _Geo:
        xlsx_family = self.kind in EXCEL
        mdw = self.mdw

        def to_px(points: float, default: bool = False) -> float:
            if xlsx_family:
                chars = points / CHAR_PT
                px = math.trunc((256 * chars + math.trunc(128 / mdw)) / 256 * mdw)
            else:
                px = round(points / PX)
            if default:
                px = math.ceil(px / 8) * 8
            return px

        if sheet.default_width is not None:
            default_w = to_px(sheet.default_width, default=True) * PX * self.stretch
        else:
            default_w = math.ceil((8 * mdw + 5) / 8) * 8 * PX * self.stretch
        widths = {}
        for c, w in sheet.col_widths.items():
            if c <= cols + 64:
                widths[c] = to_px(w) * PX * self.stretch
        if self.kind == "dbf":
            widths.update(self.fitted_widths(sheet, default_w))
        for c in sheet.col_hidden:
            widths[c] = 0.0
        # The usual height was measured by the application for its base font. In whole pixels it holds for a line of that
        # font or a lower one; another was measured on a screen of another scale, and the font tells better
        usual = sheet.usual_height / PX if sheet.usual_height and xlsx_family else 0.0
        lowest = round(usual) if abs(usual - round(usual)) < 0.01 and abs(usual - self.default_row_px) < 2.5 else self.default_row_px
        default_h = sheet.default_height if sheet.default_height else lowest * PX
        heights = {}
        merged_cells = set()
        for r1, c1, r2, c2 in sheet.merges:
            if (r2 - r1 + 1) * (c2 - c1 + 1) <= 200_000:
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        merged_cells.add((r, c))
        styles = self.wb.styles
        for r in range(rows + 1):
            if sheet.hides(r):
                heights[r] = 0.0
                continue
            if r in sheet.row_heights:
                heights[r] = sheet.row_heights[r]
                continue
            cells = sheet.rows.get(r)
            if not cells:
                continue
            # a row is never lower than the standard height for one cell's smaller font: its other cells keep
            # the default font (only a row formatted as a whole, or a height set by hand, goes lower)
            px = round(default_h / PX)
            for c, cell in cells.items():
                st = styles[cell.style] if 0 <= cell.style < len(styles) else styles[0]
                f = st.font
                if f == self.base and cell.kind is None:
                    continue
                rich = self.rich_of(sheet, r, c, cell, st) if sheet.rich else None
                line = round(self.rich_tall(rich, 0, len(rich.text))[2] / PX) if rich else self.font_row_px(f)
                if line <= self.default_row_px:
                    line = min(line, lowest)
                need = line
                al = st.align
                if al is not None and cell.kind is not None and (r, c) not in merged_cells:
                    if al.rotation == 255:
                        need = line * max(1, len(str(cell.value)))
                    elif al.rotation:
                        text = shown(cell, self.code(st), self.wb.date1904)[0]
                        w = (self.rich_width(rich, 0, len(text)) if rich else self.width(self.pieces(text, f, False))) / PX
                        a = math.radians(al.rotation if al.rotation <= 90 else al.rotation - 90)
                        need = max(line, math.ceil(w * math.sin(a) + line * math.cos(a)) + 2)
                    elif al.wrap or al.horizontal in ("justify", "distributed"):
                        text = shown(cell, self.code(st), self.wb.date1904)[0]
                        inner = (widths.get(c, default_w) / PX) - 5 - (al.indent * 10 if al.indent else 0)
                        if rich:
                            spans = self.rich_lines(rich, True, max(inner * PX, 1.0))
                            need = max(line, round(sum(self.rich_tall(rich, a, b)[2] for a, b in spans) / PX))
                        else:
                            need = max(line, len(self.wrap(text, f, max(inner * PX, 1.0))) * line)
                px = max(px, need)
            if px and abs(px * PX - default_h) > EPS:
                heights[r] = min(px * PX, 409.5)
        return _Geo(widths, heights, default_w, default_h, cols, rows, sheet.rest_hidden)

    def fitted_widths(self, sheet, least: float) -> dict:
        """Columns as wide as their widest shown text and its padding (in whole pixels), at least `least`."""
        styles = self.wb.styles
        out: dict = {}
        for cells in sheet.rows.values():
            for c, cell in cells.items():
                if cell.kind is None:
                    continue
                st = styles[cell.style] if 0 <= cell.style < len(styles) else styles[0]
                text = shown(cell, self.code(st), self.wb.date1904)[0]
                need = math.ceil(self.width(self.pieces(text, st.font, False)) / PX + 12) * PX
                if need > out.get(c, least):
                    out[c] = min(need, 255 * 7 * PX)
        return out

    def wrap(self, text: str, font: Font, width: float) -> list[str]:
        """Lines of a wrapped cell: broken at spaces and between East Asian characters, a word wider than the
        line broken between characters."""
        lines = []
        for para in text.split("\n"):
            if not para:
                lines.append("")
                continue

            def size_of(a: int, b: int, para=para) -> float:
                return self.fit_width(self.pieces(para[a:b], font, False))
            lines += [para[a:b].rstrip() for a, b in self.breaks(para, size_of, width)]
        return lines or [""]

    @staticmethod
    def breaks(para: str, size_of, width: float) -> list:
        """wrap's lines of one paragraph as (from, to) in it; size_of(from, to) weighs a part of it."""
        spans: list = []
        start = at = 0  # the line being filled is para[start:at]
        cur_w = 0.0
        pos = 0
        for tok in _tokens(para):
            end = pos + len(tok)
            w = size_of(pos, end)
            if at > start and cur_w + w > width + EPS and not tok.isspace():
                spans.append((start, at))
                start = at = pos
                cur_w = 0.0
            if at == start and tok.isspace():
                start = at = pos = end
                continue
            if w > width and at == start:
                off = start = pos
                for ch in _letters(tok):
                    if off > start and size_of(start, off + len(ch)) > width:
                        spans.append((start, off))
                        start = off
                    off += len(ch)
                at = pos = end
                cur_w = size_of(start, end)
                continue
            at = pos = end
            cur_w += w
        spans.append((start, at))
        return spans

    # ---- a cell's text in runs of several fonts

    def rich_of(self, sheet, r: int, c: int, cell: Cell, st: Style, over: dict | None = None):
        """The cell's runs ready to draw; None when it has none, False when they are there but not drawn (stacked text,
        right-to-left text or sheets, a number format that changes the text)."""
        runs = sheet.rich.get((r, c))
        if not runs or cell.kind != "s" or "".join(t for t, _f in runs) != cell.value:
            return None
        al = st.align
        if (al is not None and al.rotation == 255) or sheet.right_to_left or _RTL.search(cell.value) \
                or shown(cell, self.code(st), self.wb.date1904)[0] != cell.value:
            return False
        if over:  # a rule's font is over the runs' own too
            runs = tuple((t, None if f is None else replace(f, **over)) for t, f in runs)
        return _Rich(runs, st.font)

    def rich_fit(self, rich: _Rich, a: int, b: int) -> float:
        return sum(self.fit_width(self.pieces(t, f, False)) for t, f, _rise, _full in rich.cut(a, b))

    def rich_width(self, rich: _Rich, a: int, b: int) -> float:
        return sum(self.width(self.pieces(t, f, False)) for t, f, _rise, _full in rich.cut(a, b))

    def rich_tall(self, rich: _Rich, a: int, b: int) -> tuple:
        """(ascent, descent, line height) of a line: of its largest font. Raised and lowered text leaves the baseline
        where it is, as in Excel's PDFs, and makes the line higher only where it reaches past a whole row."""
        looks = rich.looks_in(a, b)
        asc = max(self.face(f).ascent * f.size for _d, _rise, f in looks)
        desc = max(self.face(f).descent * f.size for _d, _rise, f in looks)
        reach = max(asc, max(self.face(d).ascent * d.size + rise for d, rise, _f in looks)) \
            + max(desc, max(self.face(d).descent * d.size - rise for d, rise, _f in looks))
        # without the pixels above and below: CO2 in the default font must not make its row higher, as none does
        high = max(max(self.font_row_px(f) for _d, _rise, f in looks), int(reach / PX))
        return asc, desc, high * PX

    def rich_lines(self, rich: _Rich, wrap: bool, width: float) -> list:
        """The lines as (from, to) in the cell's text."""
        out: list = []
        at = 0
        for para in rich.text.split("\n"):
            if wrap and para:
                def size_of(a: int, b: int, at=at) -> float:
                    return self.rich_fit(rich, at + a, at + b)
                out += [(at + a, at + a + len(para[a:b].rstrip())) for a, b in self.breaks(para, size_of, width)]
            else:
                out.append((at, at + len(para)))
            at += len(para) + 1
        return out

    def rich_ops(self, parts: list, x: float, baseline: float, s: float, color, angle: float = 0.0) -> list:
        """One line's runs from (x, baseline) on the page; color: the number format's, over the fonts'."""
        ops: list = []
        cos, sin = math.cos(math.radians(angle)), math.sin(math.radians(angle))
        for text, font, rise, _full in parts:
            pieces = self.pieces(text, font, False)
            ops += self.text_ops(pieces, font, x - rise * s * sin, baseline - rise * s * cos, s, color or font.color, angle)
            x += self.width(pieces) * s * cos
            baseline -= self.width(pieces) * s * sin
        return ops

    # ---- what is printed

    def names(self, sheet_index: int, name: str) -> list[str]:
        out = []
        for n in self.wb.names:
            if n.name.lower() in (f"_xlnm.{name}".lower(), name.lower()) and n.sheet == sheet_index:
                out.append(n.formula)
        return out

    def used(self, sheet, geo_rows: int) -> tuple | None:
        styles = self.wb.styles
        r1 = c1 = 10**9
        r2 = c2 = -1
        for r, cells in sheet.rows.items():
            for c, cell in cells.items():
                if cell.kind is None and cell.formula is None:
                    st = styles[cell.style] if 0 <= cell.style < len(styles) else styles[0]
                    if st.fill is None and st.border is None:
                        continue
                r1, r2, c1, c2 = min(r1, r), max(r2, r), min(c1, c), max(c2, c)
        for a, b, c, d in sheet.merges:
            r1, c1, r2, c2 = min(r1, a), min(c1, b), max(r2, c), max(c2, d)
        for d in sheet.drawings:
            if d.start[0] == "abs":
                continue
            end = d.end
            r1, c1 = min(r1, d.start[0]), min(c1, d.start[2])
            if end is not None:
                r2, c2 = max(r2, end[0] - (1 if end[1] == 0 and end[0] > d.start[0] else 0)), \
                    max(c2, end[2] - (1 if end[3] == 0 and end[2] > d.start[2] else 0))
            else:
                r2, c2 = max(r2, d.start[0]), max(c2, d.start[2])
        if r2 < 0:
            return None
        return r1, c1, r2, c2

    def reach(self, sheet, used):
        """The used range with the cells under the drawings that give a size, not the cell they end in."""
        sized = [d for d in sheet.drawings if d.end is None and d.size]
        if used is None or not sized:
            return used
        r1, c1, r2, c2 = used
        geo = self.geometry(sheet, r2 + 1, c2 + 64)

        def past(first: int, length: float, size_of, last: int) -> int:
            while length > size_of(first) + EPS and first < last:
                length -= size_of(first)
                first += 1
            return first
        last_row = max(geo.rest - 1, 0)
        for d in sized:
            row, down, col, along = (0, d.start[1], 0, d.start[3]) if d.start[0] == "abs" else d.start
            r2 = max(r2, past(row, down + d.size[1], geo.row_h, last_row))
            c2 = max(c2, past(col, along + d.size[0], geo.col_w, MAX_COLS - 1))
            if d.start[0] == "abs":
                r1, c1 = min(r1, past(0, down, geo.row_h, last_row)), min(c1, past(0, along, geo.col_w, MAX_COLS - 1))
        return r1, c1, r2, c2

    # ---- pages

    def sheet_pages(self, index: int, sheet) -> list:
        page = sheet.page
        areas = []
        for f in self.names(index, "Print_Area"):
            areas += odsprint.ranges(f)
        used = self.reach(sheet, self.used(sheet, 0))
        # whole rows or columns, or cells to the sheet's end, reach as far as something is
        areas = [(max(r1, 0), max(c1, 0), used[2] if used and used[2] > r1 and not 0 <= r2 < MAX_ROWS - 1 else r2,
                  used[3] if used and used[3] > c1 and not 0 <= c2 < MAX_COLS - 1 else c2) for r1, c1, r2, c2 in areas]
        areas = [a for a in areas if a[0] <= a[2] < MAX_ROWS - 1 and a[1] <= a[3] < MAX_COLS - 1]
        if not areas:
            if used is None:
                return []
            areas = [used]
        titles_r = titles_c = None
        for f in self.names(index, "Print_Titles"):
            for r1, c1, r2, c2 in odsprint.ranges(f):
                if c1 < 0:
                    titles_r = (r1, r2)
                elif r1 < 0:
                    titles_c = (c1, c2)
        rows = max(a[2] for a in areas) + 1
        cols = max(a[3] for a in areas) + 1
        if used:
            rows, cols = max(rows, used[2] + 1), max(cols, used[3] + 1)
        plain = self.geometry(sheet, rows + 1, cols + 64)
        paper = page.paper or LETTER
        pw, ph = (paper[1], paper[0]) if page.landscape else paper
        ml, mr, mt, mb, mh, mf = (m * 72 for m in page.margins)
        avail_w, avail_h = max(pw - ml - mr, 36.0), max(ph - mt - mb, 36.0)
        heading_w = heading_h = 0.0
        if page.headings:
            digits = len(str(rows + 1))
            heading_w = (digits * self.mdw + 9) * PX
            heading_h = self.default_row_px * PX
        manual = not page.fit

        def at(s: float) -> _Geo:
            return plain.printed(s) if self.kind in EXCEL else plain

        def paginate(geo: _Geo, s: float, area) -> tuple[list, list]:
            r1, c1, r2, c2 = area
            tr = [r for r in range(titles_r[0], titles_r[1] + 1)] if titles_r else []
            tc = [c for c in range(titles_c[0], titles_c[1] + 1)] if titles_c else []
            th = sum(geo.row_h(r) for r in tr) * s
            tw = sum(geo.col_w(c) for c in tc) * s
            row_blocks = self.cut(range(r1, r2 + 1), geo.row_h, avail_h - heading_h * s, s,
                                  set(page.row_breaks) if manual else set(), tr, th)
            col_blocks = self.cut(range(c1, c2 + 1), geo.col_w, avail_w - heading_w * s, s,
                                  set(page.col_breaks) if manual else set(), tc, tw)
            return row_blocks, col_blocks

        s = page.scale / 100 if not page.fit else 1.0
        if page.fit:
            fw, fh = page.fit
            lo, hi = 10, 100
            best = 10
            while lo <= hi:
                mid = (lo + hi) // 2
                ok = True
                geo = at(mid / 100)
                for area in areas:
                    rb, cb = paginate(geo, mid / 100, area)
                    if (fw and len(cb) > fw) or (fh and len(rb) > fh):
                        ok = False
                        break
                if ok:
                    best = mid
                    lo = mid + 1
                else:
                    hi = mid - 1
            s = best / 100
        geo = at(s)
        out = []
        for area in areas:
            row_blocks, col_blocks = paginate(geo, s, area)
            order = [(rb, cb) for rb in row_blocks for cb in col_blocks] if page.over_then_down else \
                [(rb, cb) for cb in col_blocks for rb in row_blocks]
            for rb, cb in order:
                if len(out) >= MAX_PAGES:
                    self.notes["pages past the 2000th left out"] += 1
                    break
                out.append(self.draw_page(sheet, geo, s, rb, cb, titles_r, titles_c, (pw, ph),
                                          (ml, mr, mt, mb, mh, mf), (avail_w, avail_h), (heading_w, heading_h), area))
        if out and (sheet.conditions or sheet.extended_rules):
            from .conditional import left_out
            self.notes.update(left_out(sheet, self.wb) + self.conditions(sheet).notes())
        for k, p in enumerate(out):
            p["margins"] = (sheet, k, s, (pw, ph), (ml, mr, mt, mb, mh, mf))  # what `number` needs
        return out

    @staticmethod
    def cut(items, size, avail: float, s: float, breaks: set, titles: list, titles_size: float) -> list:
        """Rows (or columns) cut into pages: [(first, last, with titles)]."""
        blocks = []
        start = None
        used = 0.0
        title_end = max(titles) if titles else -1
        for i in items:
            h = size(i) * s
            room = avail - (titles_size if titles and (start if start is not None else i) > title_end else 0.0)
            if start is None:
                start, used = i, h
                continue
            if i in breaks or (h > 0 and used + h > room + EPS):
                blocks.append((start, i - 1))
                start, used = i, h
                continue
            used += h
        if start is not None:
            blocks.append((start, items[-1] if isinstance(items, range) else start))
        return [(a, b, bool(titles) and a > title_end) for a, b in blocks]

    def draw_page(self, sheet, geo, s, rb, cb, titles_r, titles_c, paper, margins, avail, heading, area) -> dict:
        pw, ph = paper
        ml, _mr, mt, _mb, _mh, _mf = margins
        r0, r1, with_tr = rb
        c0, c1, with_tc = cb
        tr = titles_r if titles_r and with_tr else None
        tc = titles_c if titles_c and with_tc else None
        hw, hh = heading[0] * s, heading[1] * s
        width = (geo.col_x(c1 + 1) - geo.col_x(c0)) * s + ((geo.col_x(tc[1] + 1) - geo.col_x(tc[0])) * s if tc else 0) + hw
        height = (geo.row_y(r1 + 1) - geo.row_y(r0)) * s + ((geo.row_y(tr[1] + 1) - geo.row_y(tr[0])) * s if tr else 0) + hh
        x0, y0 = ml, mt
        if sheet.page.center[0]:
            x0 += max(0.0, (avail[0] - width) / 2)
        elif sheet.right_to_left:  # a right-to-left sheet is printed from the right margin
            x0 += max(0.0, avail[0] - width)
        if sheet.page.center[1]:
            y0 += max(0.0, (avail[1] - height) / 2)
        rtl = sheet.right_to_left
        row_parts = ([tr] if tr else []) + [(r0, r1)]
        col_parts = ([tc] if tc else []) + [(c0, c1)]
        ops: list = []
        y = y0 + hh
        segs = []
        for ra, rbb in row_parts:
            x = x0 + hw
            if rtl:
                x = x0 + width - hw
            for ca, cbb in col_parts:
                seg_w = (geo.col_x(cbb + 1) - geo.col_x(ca)) * s
                if rtl:
                    x -= seg_w
                segs.append(_Seg(geo, ra, rbb, ca, cbb, x, y, s, rtl))
                if not rtl:
                    x += seg_w
            y += (geo.row_y(rbb + 1) - geo.row_y(ra)) * s
        for seg in segs:
            drawn = self.draw_seg(sheet, geo, seg, area)
            # a leaning cell at the side of the part may reach past it
            ops.append(("Q+", 0.0, seg.y, pw, seg.h) if self.leaned else seg.clip())
            ops += drawn
            ops.append(("Q-",))
        if hw or hh:
            ops += self.headings(geo, segs, s, x0, y0, width, hw, hh, rtl)
        return {"width": pw, "height": ph, "ops": ops}

    def headings(self, geo, segs, s, x0, y0, width, hw, hh, rtl) -> list:
        ops = []
        font = self.base
        line = 0.5
        for seg in segs:
            if seg is segs[0] or seg.r0 == segs[0].r0:
                for c in range(seg.c0, seg.c1 + 1):
                    w = geo.col_w(c)
                    if w <= 0:
                        continue
                    x, _y, pw, _h = seg.rect(geo.col_x(c), seg.sy0, w, 0)
                    ops.append(("L", x, y0, x, y0 + hh, line, "000000"))
                    ops.append(("L", x + pw, y0, x + pw, y0 + hh, line, "000000"))
                    ops += self.centered(col_letter(c), font, x, y0, pw, hh, s)
            if seg.c0 == segs[0].c0 or (rtl and seg is segs[0]):
                for r in range(seg.r0, seg.r1 + 1):
                    h = geo.row_h(r)
                    if h <= 0:
                        continue
                    _x, y, _w, ph = seg.rect(seg.sx0, geo.row_y(r), 0, h)
                    hx = x0 if not rtl else x0 + width - hw
                    ops.append(("L", hx, y, hx + hw, y, line, "000000"))
                    ops.append(("L", hx, y + ph, hx + hw, y + ph, line, "000000"))
                    ops += self.centered(str(r + 1), font, hx, y, hw, ph, s)
        hx = x0 if not rtl else x0 + width - hw
        ops.append(("L", x0, y0, x0 + width, y0, line, "000000"))
        ops.append(("L", hx, y0, hx, y0 + hh + sum(sg.h for sg in segs if sg.c0 == segs[0].c0), line, "000000"))
        ops.append(("L", hx + hw, y0, hx + hw, y0 + hh, line, "000000"))
        ops.append(("L", x0, y0 + hh, x0 + width, y0 + hh, line, "000000"))
        return ops

    def centered(self, text: str, font: Font, x: float, y: float, w: float, h: float, s: float) -> list:
        pieces = self.pieces(text, font, False)
        tw = self.width(pieces) * s
        face = self.face(font)
        asc, desc = face.ascent * font.size * s, face.descent * font.size * s
        return self.text_ops(pieces, font, x + (w - tw) / 2, y + (h - asc - desc) / 2 + asc, s, None)

    def draw_seg(self, sheet, geo, seg: _Seg, area) -> list:
        styles = self.wb.styles
        fills, grid, borders, texts, drawn = [], [], [], [], []
        leaning: list = []  # fills of cells that lean, over their neighbours' fills
        self.leaned = False
        bars, ruled = [], []  # data bars, and borders that conditional formatting adds (over the cells' own)
        cond = self.conditions(sheet) if sheet.conditions else None
        merges = [m for m in sheet.merges if m[0] <= seg.r1 and m[2] >= seg.r0 and m[1] <= seg.c1 and m[3] >= seg.c0]
        in_merge: dict = {}
        for m in merges:
            if (m[2] - m[0] + 1) * (m[3] - m[1] + 1) > 200_000:
                continue
            for r in range(max(m[0], seg.r0), min(m[2], seg.r1) + 1):
                for c in range(max(m[1], seg.c0), min(m[3], seg.c1) + 1):
                    in_merge[(r, c)] = m
        # fills, borders and text of the cells of this part of the sheet; text running over from a cell off the part
        # (another page, outside the print area) is not printed here: the application cuts it at the edge
        lo_c, hi_c = seg.c0, seg.c1
        rows = [r for r in range(seg.r0, seg.r1 + 1) if geo.row_h(r) > 0]
        for r in rows:
            cells = sheet.rows.get(r, {})
            for c, cell in cells.items():
                if not lo_c <= c <= hi_c:
                    continue
                st = styles[cell.style] if 0 <= cell.style < len(styles) else styles[0]
                m = in_merge.get((r, c))
                visible = seg.c0 <= c <= seg.c1 and geo.col_w(c) > 0
                look = None
                if cond is not None:
                    look = cond.at(*((r, c) if m is None else m[:2]))
                    if look is not None:
                        st = look.style(st)
                slant = 0.0
                if m is None and st.align is not None and st.align.rotation:  # (only turned text can lean)
                    slant = self.lean(sheet, st, geo.row_h(r) * seg.s)
                    self.leaned = self.leaned or bool(slant)
                if visible and st.fill is not None and m is None:
                    color = self.fill_color(st)
                    if color:
                        rect = seg.rect(geo.col_x(c), geo.row_y(r), geo.col_w(c), geo.row_h(r))
                        if slant:
                            px, py, pw, ph = rect
                            leaning.append(("P", px, py, [(slant, 0.0), (slant + pw, 0.0), (pw, ph), (0.0, ph)], color, None, 0.0))
                        else:
                            fills.append(("R", *rect, color))
                if visible and look is not None and look.bar is not None and (m is None or (r, c) == m[:2]):
                    bars += self.bar_op(look.bar, geo, seg, r, c, m)
                icon_room = 0.0
                if look is not None and look.icon is not None and look.icon[0] != "NoIcons":
                    icon_room = ICON
                    if visible and (m is None or (r, c) == m[:2]):
                        bars += self.icon_op(look.icon, geo, seg, r, c, m, st)
                if visible and st.border is not None:
                    own = st.border
                    if m is not None:  # a merged range is one cell: lines inside it, which some writers leave, are not drawn
                        own = replace(own, left=own.left if c == m[1] else None, right=own.right if c == m[3] else None, top=own.top if r == m[0] else None,
                                     bottom=own.bottom if r == m[2] else None)
                    (ruled if look is not None and look.sides else borders).extend(self.border_ops(own, seg, geo, r, c, slant))
                if cell.kind is None or (m is not None and (m[0], m[1]) != (r, c)):
                    continue
                if m is None and not visible and not (st.align is None or not st.align.wrap):
                    continue
                if look is None or not look.hide:
                    texts += self.linked_text(sheet, geo, seg, r, c, cell, st, m, cells, in_merge, look and look.font, icon_room)
        if cond is not None:
            for r, c in self.empty_places(cond, sheet, geo, seg, merges):
                m = in_merge.get((r, c))
                look = cond.at(*((r, c) if m is None else m[:2]))
                if look is None:
                    continue
                st = look.style(styles[0])
                if m is None and st.fill is not None:
                    color = self.fill_color(st)
                    if color:
                        fills.append(("R", *seg.rect(geo.col_x(c), geo.row_y(r), geo.col_w(c), geo.row_h(r)), color))
                if look.sides:
                    own = Border(**{side: s for side, s in look.sides.items()
                                    if m is None or {"left": c == m[1], "right": c == m[3], "top": r == m[0], "bottom": r == m[2]}[side]})
                    ruled += self.border_ops(own, seg, geo, r, c)
        for m in merges:
            cell = sheet.cell(m[0], m[1])
            st = styles[cell.style] if cell is not None and 0 <= cell.style < len(styles) else styles[0]
            look = cond.at(*m[:2]) if cond is not None else None
            if look is not None:
                st = look.style(st)
            color = self.fill_color(st) if st.fill is not None else None
            x, y = geo.col_x(m[1]), geo.row_y(m[0])
            w, h = geo.col_x(m[3] + 1) - x, geo.row_y(m[2] + 1) - y
            if color:
                fills.insert(0, ("R", *seg.rect(x, y, w, h), color))
            # a merged range whose first cell is on another page or outside the print area: its text from here
            if cell is not None and cell.kind is not None and not (seg.r0 <= m[0] <= seg.r1 and seg.c0 <= m[1] <= seg.c1) \
                    and (look is None or not look.hide):
                texts += self.linked_text(sheet, geo, seg, m[0], m[1], cell, st, m, sheet.rows.get(m[0], {}), in_merge,
                                          look and look.font)
        if sheet.page.grid:
            grid = self.gridlines(geo, seg, in_merge)
        for d in sheet.drawings:
            drawn += self.drawing(d, geo, seg)
        for r, c in sorted(self.wanted.get(id(sheet), ())):
            if seg.r0 <= r <= seg.r1 and seg.c0 <= c <= seg.c1:
                drawn.append(("N", *seg.rect(geo.col_x(c), geo.row_y(r), 0, 0)[:2], self.cell_place(sheet, r, c)))
        return fills + leaning + bars + grid + borders + ruled + texts + drawn

    # ---- conditional formatting

    def conditions(self, sheet):
        """The sheet's rules, ready to be asked (kept for all its pages)."""
        found = self._conditions.get(id(sheet))
        if found is None:
            from .conditional import Conditions
            found = self._conditions[id(sheet)] = Conditions(self.wb, sheet)
        return found

    @staticmethod
    def empty_places(cond, sheet, geo, seg: _Seg, merges: list) -> list:
        """The places of this part with no stored cell that a rule may still format."""
        found: set = set()
        for r1, c1, r2, c2 in cond.blank_ranges:
            cols = [c for c in range(max(c1, seg.c0), min(c2, seg.c1) + 1) if geo.col_w(c) > 0]
            if not cols:
                continue
            for r in range(max(r1, seg.r0), min(r2, seg.r1) + 1):
                if geo.row_h(r) <= 0:
                    continue
                cells = sheet.rows.get(r, {})
                found.update((r, c) for c in cols if c not in cells)
        for r1, c1, r2, c2 in merges:  # a border from the top left cell goes round the whole merged range
            look = cond.at(r1, c1)
            if look is not None and look.sides:
                found.update((r, c) for r in range(max(r1, seg.r0), min(r2, seg.r1) + 1) if geo.row_h(r) > 0
                             for c in range(max(c1, seg.c0), min(c2, seg.c1) + 1)
                             if geo.col_w(c) > 0 and sheet.cell(r, c) is None)
        return sorted(found)

    @staticmethod
    def bar_op(bar: tuple, geo, seg: _Seg, r: int, c: int, merge) -> list:
        """A data bar, a pixel inside its cell (see conditional.Look.bar)."""
        start, end, color, fade, border, axis = bar
        r1, c1, r2, c2 = merge or (r, c, r, c)
        x, y = geo.col_x(c1), geo.row_y(r1)
        w, h = geo.col_x(c2 + 1) - x, geo.row_y(r2 + 1) - y
        inner = max(w - 2 * PX, 0.0)
        px, py, pw, ph = seg.rect(x + PX + inner * start, y + PX, inner * (end - start), max(h - 2 * PX, 0.0))
        box = [("m", px, py), ("l", px + pw, py), ("l", px + pw, py + ph), ("l", px, py + ph), ("z",)]
        out = []
        if pw > 0 and ph > 0:
            if fade is None:
                out.append(("R", px, py, pw, ph, color))
            else:  # fading away from where the bar starts, which a right-to-left sheet mirrors
                stops = [(0.0, color), (1.0, _mix(color, "FFFFFF", 1 - FADE_END))]
                if (fade == "left") != seg.rtl:
                    stops = [(1 - p, c) for p, c in reversed(stops)]
                out.append(("SH", box, "axial", [px, py, px + pw, py], stops, 1.0))
            if border is not None:
                out.append(("PATH", box, None, border, PX * 0.75, (), 1.0, 1.0, 0, 0))
        if axis is not None:
            ax = seg.rect(x + PX + inner * axis[0], y, 0, 0)[0]
            top, bottom = py - PX * seg.s, py + ph + PX * seg.s
            out.append(("PATH", [("m", ax, top), ("l", ax, bottom)], None, axis[1], PX * 0.75 * seg.s,
                        (2 * PX * seg.s, 2 * PX * seg.s), 1.0, 1.0, 0, 0))
        return out

    @staticmethod
    def icon_op(icon: tuple, geo, seg: _Seg, r: int, c: int, merge, st: Style) -> list:
        """An icon of an icon set: 16 pixels square at the start of its cell, standing where the cell's text stands."""
        r1, c1, r2, c2 = merge or (r, c, r, c)
        x, y = geo.col_x(c1), geo.row_y(r1)
        w, h = geo.col_x(c2 + 1) - x, geo.row_y(r2 + 1) - y
        size = min(ICON, h, w - 2 * PX)
        if size <= 0:
            return []
        vertical = st.align.vertical if st.align is not None else None
        top = y if vertical == "top" else y + (h - size) / 2 if vertical in ("center", "justify", "distributed") else y + h - size
        px, py, pw, _ph = seg.rect(x + PX, top, size, size)
        return icon_ops(icon[0], icon[1], px, py, pw)

    # ---- links

    @staticmethod
    def cell_place(sheet, r: int, c: int) -> str:
        return f"{sheet.name}!{r + 1},{c + 1}"

    def find_links(self) -> None:
        """Where the cells' links go, and the cells they go to."""
        self.linked = {}  # id(sheet) -> ({(row, column): where}, [(range, where)])
        self.wanted = {}  # id(sheet) -> {(row, column)}
        sheets = {s.name.lower(): s for s in reversed(self.wb.sheets)}
        for sheet in self.wb.sheets:
            cells, ranges = {}, []

            def aim(target: str, own=sheet) -> str | None:
                if not target.startswith("#"):
                    return target
                found = links.place(target, self.wb.names)
                to = sheets.get(found[0].lower()) if found and found[0] else own if found else None
                if to is None:
                    return None
                self.wanted.setdefault(id(to), set()).add(found[1:])
                return "#" + self.cell_place(to, *found[1:])

            for r1, c1, r2, c2, target in sheet.links:
                target = aim(target)
                if target is None:
                    continue
                if (r2 - r1 + 1) * (c2 - c1 + 1) <= 256:
                    for r in range(r1, r2 + 1):
                        for c in range(c1, c2 + 1):
                            cells[(r, c)] = target  # of two links on a cell the later one counts, as in Excel's PDFs
                else:
                    ranges.insert(0, (r1, c1, r2, c2, target))
            for d in sheet.drawings:
                target = aim(d.link) if d.link else None
                if target:
                    self.aimed[id(d)] = target
            for r, row in sheet.rows.items():
                for c, cell in row.items():
                    if cell.formula and "HYPERLINK" in cell.formula and (r, c) not in cells:
                        target = links.of_formula(cell.formula)
                        target = aim(target) if target else None
                        if target:
                            cells[(r, c)] = target
            if cells or ranges:
                self.linked[id(sheet)] = (cells, ranges)

    def cell_link(self, sheet, r: int, c: int) -> str | None:
        found = self.linked.get(id(sheet))
        if found is None:
            return None
        return found[0].get((r, c)) or next((t for r1, c1, r2, c2, t in found[1] if r1 <= r <= r2 and c1 <= c <= c2), None)

    def linked_text(self, sheet, geo, seg: _Seg, r: int, c: int, *rest) -> list:
        """A cell's text, and the place of its link: the text as it is drawn, as Excel's own PDFs have it."""
        self.areas = []
        ops = self.cell_text(sheet, geo, seg, r, c, *rest)
        target = self.cell_link(sheet, r, c) if ops and self.areas else None
        if target:
            _q, x, y, w, h = ops[0]  # what shows of it
            x0, y0 = max(x, min(a[0] for a in self.areas)), max(y, min(a[1] for a in self.areas))
            x1, y1 = min(x + w, max(a[2] for a in self.areas)), min(y + h, max(a[3] for a in self.areas))
            if x1 > x0 and y1 > y0:
                ops.append(("U", x0, y0, x1 - x0, y1 - y0, target))
        return ops

    @staticmethod
    def land(pages: list, first: dict) -> None:
        """A link to a cell that isn't printed goes to the first page of its sheet; to none when the sheet has none."""
        places = {op[3] for page in pages for op in page["ops"] if op[0] == "N"}
        for name, page in first.items():
            page["ops"].append(("N", 0.0, 0.0, f"{name}!"))
        for page in pages:
            page["ops"] = [(*op[:5], f"#{op[5][1:].rsplit('!', 1)[0]}!") if op[0] == "U" and op[5][0] == "#"
                           and op[5][1:] not in places else op for op in page["ops"]]

    def fill_color(self, st: Style) -> str | None:
        f = st.fill
        if f is None or f.pattern == "none":
            return None
        fg = f.fg or "000000"
        if f.pattern == "solid":
            return f.fg or "000000"  # a solid fill with no colour given is the automatic foreground, black
        share = FILL_SHARE.get(f.pattern, 0.5)
        return _mix(fg, f.bg or "FFFFFF", share)

    def gridlines(self, geo, seg: _Seg, in_merge: dict) -> list:
        ops = []
        color, width = "000000", 0.25
        x_top, y_top = seg.x, seg.y
        cols = [c for c in range(seg.c0, seg.c1 + 1) if geo.col_w(c) > 0]
        rows = [r for r in range(seg.r0, seg.r1 + 1) if geo.row_h(r) > 0]
        for r in rows + [seg.r1 + 1]:
            _x, y, _w, _h = seg.rect(seg.sx0, geo.row_y(r), 0, 0)
            ops.append(("L", x_top, y, x_top + seg.w, y, width, color))
        for c in cols + [seg.c1 + 1]:
            x, _y, _w, _h = seg.rect(geo.col_x(c), seg.sy0, 0, 0)
            ops.append(("L", x, y_top, x, y_top + seg.h, width, color))
        return ops

    @staticmethod
    def lean(sheet, st: Style, height: float) -> float:
        """How far the top of a cell is moved sideways: a cell with turned text and borders or a fill leans with its
        text, the bottom edge staying where it is (height: the row's on the page). 0: it stands upright."""
        al = st.align
        if al is None or not 0 < al.rotation < 180 or al.rotation == 90 or sheet.right_to_left:
            return 0.0
        b = st.border
        filled = st.fill is not None and st.fill.pattern != "none"
        if not filled and (b is None or not (b.left or b.right or b.top or b.bottom or b.diagonal)):
            return 0.0
        angle = al.rotation if al.rotation < 90 else 90 - al.rotation
        return height / math.tan(math.radians(angle))

    def border_ops(self, b, seg: _Seg, geo, r: int, c: int, slant: float = 0.0) -> list:
        """slant: how far the top edge of a leaning cell lies to the right of the bottom one."""
        x, y, w, h = seg.rect(geo.col_x(c), geo.row_y(r), geo.col_w(c), geo.row_h(r))
        ops = []
        left, right = (x + w, x) if seg.rtl else (x, x + w)
        sides = (("top", (x + slant, y, x + w + slant, y)), ("bottom", (x, y + h, x + w, y + h)),
                 ("left", (left + slant, y, left, y + h)), ("right", (right + slant, y, right, y + h)))
        for name, (x1, y1, x2, y2) in sides:
            side = getattr(b, name)
            if side is None:
                continue
            lw = BORDER_PX.get(side.style, 1) * PX
            color = side.color or "000000"
            if side.style == "double":
                dx, dy = (0, PX) if y1 == y2 else (PX, 0)
                ops.append(("L", x1 - dx, y1 - dy, x2 - dx, y2 - dy, PX * 0.75, color))
                ops.append(("L", x1 + dx, y1 + dy, x2 + dx, y2 + dy, PX * 0.75, color))
            else:
                ops.append(("L", x1, y1, x2, y2, lw, color))
        if b.diagonal is not None and (b.diagonal_down or b.diagonal_up):
            lw = BORDER_PX.get(b.diagonal.style, 1) * PX
            if b.diagonal_down:
                ops.append(("L", x + slant, y, x + w, y + h, lw, b.diagonal.color or "000000"))
            if b.diagonal_up:
                ops.append(("L", x, y + h, x + w + slant, y, lw, b.diagonal.color or "000000"))
        return ops

    def cell_text(self, sheet, geo, seg: _Seg, r: int, c: int, cell: Cell, st: Style, merge, row_cells: dict,
                  in_merge: dict, over: dict | None = None, icon: float = 0.0) -> list:
        """over: the font properties conditional formatting set (st has them already); icon: the room its icon takes at
        the start of the cell."""
        wb = self.wb
        s = seg.s
        al = st.align
        font = st.font
        if merge is not None:
            x, y = geo.col_x(merge[1]), geo.row_y(merge[0])
            w, h = geo.col_x(merge[3] + 1) - x, geo.row_y(merge[2] + 1) - y
        else:
            x, y, w, h = geo.col_x(c), geo.row_y(r), geo.col_w(c), geo.row_h(r)
        if w <= 0 or h <= 0:
            return []
        kind = cell.kind
        numeric = kind in ("n", "d", "t")
        face = self.face(font)
        indent_pt = (al.indent if al else 0) * 3 * face.measure(" ")[0] * font.size / face.upm
        inner = w - 5 * PX - indent_pt - icon
        digit = max(self.fit_width(self.pieces("0", font, False)), 0.1)
        if font.vert:  # a number is written out as far as its smaller digits reach
            digit *= SCRIPT_SIZE
        rotation = al.rotation if al else 0
        wrap = bool(al and (al.wrap or al.horizontal in ("justify", "distributed")))
        shrink = bool(al and al.shrink and not wrap and not rotation)  # the text is made to fit: a number stays whole
        width_chars = max(inner / digit, 1.0) if st.numfmt.lower() == "general" and not shrink else None
        text, color = shown(cell, self.code(st), wb.date1904, width_chars if numeric else None)
        if not text:
            return []
        rich = self.rich_of(sheet, r, c, cell, st, over) if sheet.rich else None
        if rich is False:
            self.unrich.add((id(sheet), r, c))
        if over and "color" in over:  # a rule's color wins over the number format's and every run's
            color = None
        said, color = color, color or font.color  # said: the number format's colour, over every run's
        # left and right are the cell's start and end: on a right-to-left sheet the cell is mirrored, so text starts at
        # its right edge and numbers end at its left
        horizontal = (al.horizontal if al else None) or ("right" if numeric else "center" if kind in ("b", "e") else "left")
        vertical = (al.vertical if al else None) or "bottom"
        rtl_base = sheet.right_to_left
        shrink = shrink and "\n" not in text
        full = font  # sizes the line; a cell that is all super- or subscript is drawn smaller, raised or lowered
        if font.vert and not rich:
            font = replace(font, size=font.size * SCRIPT_SIZE, vert=None)
        if shrink:
            if rich:
                wide = max(self.rich_fit(rich, 0, len(text)), self.rich_width(rich, 0, len(text)))
            else:
                pieces = self.pieces(text, font, rtl_base)
                wide = max(self.fit_width(pieces), self.width(pieces))
            shrink = wide > inner > 0
            if shrink:
                full = replace(full, size=full.size * inner / wide)
                font = replace(font, size=font.size * inner / wide)
                if rich:
                    rich = _Rich(tuple((t, None if f is None else replace(f, size=f.size * inner / wide)) for t, f in rich.runs),
                                 font)
        asc, desc = face.ascent * full.size, face.descent * full.size
        line_h = self.font_row_px(full) * PX
        rise = 0.0
        if full.vert and not rich:
            rise = full.size * (SUPER_RISE if full.vert == "superscript" else -SUB_DROP)
        ops: list = []
        if rotation == 255:  # stacked: a character a line
            chars = [ch for ch in text if ch != "\n"]
            total = line_h * len(chars)
            top = y + PX + (h - total - 2 * PX) * {"top": 0, "center": 0.5}.get(vertical, 1.0)
            for k, ch in enumerate(chars):
                pieces = self.pieces(ch, font, False)
                tw = self.width(pieces)
                px, py, pw, _ph = seg.rect(x, y, w, h)
                cx = px + (pw - tw * s) / 2
                base_y = seg.rect(x, top + k * line_h + (line_h - asc - desc) / 2 + asc - rise, 0, 0)[1]
                ops += self.text_ops(pieces, font, cx, base_y, s, color)
            return [("Q+", *seg.rect(x, y, w, h)), *ops, ("Q-",)]
        if rotation:
            angle = rotation if rotation <= 90 else -(rotation - 90)
            if rich:
                parts = [(t.replace("\n", " "), *look) for t, *look in rich.cut(0, len(text))]
                tw = sum(self.width(self.pieces(t, f, False)) for t, f, _rise, _full in parts)
                asc, desc, _high = self.rich_tall(rich, 0, len(text))
            else:
                pieces = self.pieces(text.replace("\n", " "), font, rtl_base)
                tw = self.width(pieces)
            a = math.radians(angle)
            slanted = merge is None and bool(self.lean(sheet, st, 1.0))
            bw = abs(tw * math.cos(a)) + (asc + desc) * abs(math.sin(a))
            bh = abs(tw * math.sin(a)) + (asc + desc) * abs(math.cos(a))
            px, py, pw, ph = seg.rect(x, y, w, h)
            pad = 2 * PX * s
            fx = {"left": 0.0, "center": 0.5, "centerContinuous": 0.5, "right": 1.0}.get(horizontal, 0.0 if angle > 0 else 1.0)
            if horizontal not in ("left", "right", "center", "centerContinuous"):
                fx = 1.0 if angle < 0 and not numeric else (1.0 if numeric else 0.0)
            fy = {"top": 0.0, "center": 0.5}.get(vertical, 1.0)
            bx = px + pad + (pw - 2 * pad - bw * s) * fx
            by = py + pad + (ph - 2 * pad - bh * s) * fy
            # the start of the baseline inside the turned box
            if angle > 0:
                sx = bx + desc * math.sin(a) * s
                sy = by + bh * s - desc * math.cos(a) * s
            else:
                sx = bx + asc * abs(math.sin(a)) * s
                sy = by + asc * math.cos(a) * s
            clip = (px, py, pw, ph)
            if slanted:  # the line lies along the slant: only its thickness is placed across the cell
                across = (asc + desc) * s / abs(math.sin(a))
                fx = {"center": 0.5, "centerContinuous": 0.5, "right": 1.0}.get(horizontal, 0.0)
                sx = px + pad + (pw - 2 * pad - across) * fx + (asc if angle > 0 else desc) * s / abs(math.sin(a)) \
                    + (py + ph - sy) / math.tan(a)
                clip = (seg.x - seg.w, py, 3 * seg.w, ph)  # it may leave the cell sideways, not above or below
            sx, sy = sx - rise * s * math.sin(a), sy - rise * s * math.cos(a)
            ops += self.rich_ops(parts, sx, sy, s, said, angle) if rich else \
                self.text_ops(pieces, font, sx, sy, s, color, angle)
            return [("Q+", *clip), *ops, ("Q-",)]
        if rich:  # lines are (from, to) here, each as high as its own largest font
            lines = self.rich_lines(rich, wrap, max(inner, 1.0))
            talls = [self.rich_tall(rich, a, b) for a, b in lines]
            downs = [0.0]  # each baseline under the first
            for (a0, d0, h0), (a1, d1, h1) in pairwise(talls):
                downs.append(downs[-1] + (h0 - a0 - d0) / 2 + d0 + (h1 - a1 - d1) / 2 + a1)
            asc, desc = talls[0][0], talls[-1][1]
        else:
            lines = self.wrap(text, font, max(inner, 1.0)) if wrap else text.split("\n")
            downs = [0.0] if len(lines) == 1 else [k * line_h for k in range(len(lines))]
        total_h = downs[-1] + asc + desc
        if vertical == "top":
            first = y + PX + asc
        elif vertical in ("center", "justify", "distributed"):
            first = y + (h - total_h) / 2 + asc
        else:
            first = y + h - PX - desc - downs[-1]
        clip_x, clip_w = x, w
        if not wrap and not shrink and len(lines) == 1 and not numeric and merge is None and horizontal not in ("fill", "justify", "distributed"):
            tw = self.rich_fit(rich, *lines[0]) if rich else self.fit_width(self.pieces(lines[0], font, rtl_base))
            if tw > inner:
                clip_x, clip_w = self.overflow(sheet, geo, r, c, horizontal, tw - inner, row_cells, in_merge, x, w)
        if numeric and not wrap and not shrink:
            tw = self.fit_width(self.pieces(text, font, rtl_base))
            if tw > inner + EPS:
                hashes = max(1, int(max(inner, 0) / max(self.fit_width(self.pieces("#", font, False)), 0.1)))
                lines = ["#" * hashes]
                horizontal = "left" if horizontal not in ("center",) else horizontal
                if not hashes:
                    return []
        for k, line in enumerate(lines):
            if rich:
                tw = self.rich_width(rich, *line)
            else:
                pieces = self.pieces(line, font, rtl_base)
                tw = self.width(pieces)
            base_sheet_y = first + downs[k]
            if horizontal in ("center", "centerContinuous"):
                lx = x + (w - tw) / 2
            elif horizontal == "right":
                lx = x + w - 2 * PX - indent_pt - tw
            else:
                lx = x + 3 * PX + indent_pt + icon
            # on the page (right-to-left sheets mirror the cell, not the text)
            px, py, _pw, _ph = seg.rect(lx, base_sheet_y - rise, tw, 0)
            ops += self.rich_ops(rich.cut(*line), px, py, s, said) if rich else \
                self.text_ops(pieces, font, px, py, s, color)
        clip = seg.rect(clip_x, y, clip_w, h)
        return [("Q+", *clip), *ops, ("Q-",)]

    def overflow(self, sheet, geo, r, c, horizontal, extra, row_cells, in_merge, x, w) -> tuple:
        """The columns a text wider than its cell runs into (empty neighbours), as (x, width) on the sheet."""
        def free(cc):
            cell = row_cells.get(cc)
            return cc >= 0 and (cell is None or cell.kind is None) and (r, cc) not in in_merge

        left_x, right_x = x, x + w
        if horizontal in ("left", None, "general") or horizontal == "left":
            need, cc = extra, c + 1
            while need > 0 and free(cc) and cc < c + 256:
                need -= geo.col_w(cc)
                right_x += geo.col_w(cc)
                cc += 1
        elif horizontal == "right":
            need, cc = extra, c - 1
            while need > 0 and free(cc):
                need -= geo.col_w(cc)
                left_x -= geo.col_w(cc)
                cc -= 1
        else:  # centred: half each way, only while both sides are free
            need, a, b = extra / 2, c - 1, c + 1
            while need > 0 and free(a) and free(b):
                need -= min(geo.col_w(a), geo.col_w(b))
                left_x -= geo.col_w(a)
                right_x += geo.col_w(b)
                a, b = a - 1, b + 1
        return left_x, right_x - left_x

    def drawing(self, d, geo, seg: _Seg) -> list:
        s = seg.s
        if d.start[0] == "abs":
            x, y = d.start[3], d.start[1]
        else:
            x, y = self.corner(d.start, geo, d.shares)
        if d.end is not None:
            x2, y2 = self.corner(d.end, geo, d.shares)
            w, h = x2 - x, y2 - y
        else:
            w, h = d.size
        if d.inside is not None:
            x, y, w, h = x + d.inside[0] * w, y + d.inside[1] * h, d.inside[2] * w, d.inside[3] * h
        if (w <= 0 or h <= 0) and (d.kind != "shape" or w < 0 or h < 0 or w == h == 0):  # a line may have no height
            return []
        px, py, pw, ph = seg.rect(x, y, w, h)
        if px > seg.x + seg.w or py > seg.y + seg.h or px + pw < seg.x or py + ph < seg.y:
            return []
        target = self.aimed.get(id(d))
        place = [("U", px, py, pw, ph, target)] if target else []
        if d.kind == "picture":
            if d.turn:
                turned, cx, cy = math.radians(d.turn), px + pw / 2, py + ph / 2
                cos, sin = math.cos(turned), math.sin(turned)
                if 45 <= d.turn % 180 < 135:  # its anchor is the box it covers lying down
                    pw, ph = ph, pw
                return [("X+", cos, sin, -sin, cos, cx, cy), ("I", -pw / 2, -ph / 2, pw, ph, d.part), ("X-",), *place]
            return [("I", px, py, pw, ph, d.part), *place]
        if d.kind == "shape":
            from .. import shapes

            ops = shapes.ops(d.shape, 0.0, 0.0, w, h, self.notes) if d.shape is not None else []
            ops = [("X+", s, 0.0, 0.0, s, px, py), *ops, ("X-",)] if ops else []
            return ops + (self.words_over(d, s, px, py, w, h) if d.words is not None else []) + place
        if d.kind == "chart" and d.chart is not None:
            return self.chart_ops(d, px, py, w, h, s) + place
        return []

    def chart_ops(self, d, px: float, py: float, w: float, h: float, s: float) -> list:
        """A chart of w by h points, drawn at (px, py) at scale s."""
        from .. import chart as charts

        pw, ph = w * s, h * s
        ops = [("R", px, py, pw, ph, "FFFFFF")]
        try:
            with charts.themed(d.chart.colors):
                inner = charts.draw(d.chart, w, h, self.chart_text)
        except (ArithmeticError, ValueError, TypeError, IndexError):
            self.notes["charts with values that can't be drawn"] += 1
            inner = []
        ops += _transform(inner, s, px, py)
        for x1, y1, x2_, y2_ in () if not d.frame else ((px, py, px + pw, py), (px, py + ph, px + pw, py + ph), (px, py, px, py + ph),
                                 (px + pw, py, px + pw, py + ph)):
            ops.append(("L", x1, y1, x2_, y2_, 0.75 * s, "D9D9D9"))
        return ops

    def chart_sheet_pages(self, sheet) -> list:
        """A sheet that is only a chart: one page, the chart filling what the margins leave."""
        page = sheet.page
        d = next((d for d in sheet.drawings if d.kind == "chart" and d.chart is not None), None)
        if d is None:
            return []
        paper = page.paper or LETTER
        pw, ph = (paper[1], paper[0]) if page.landscape else paper
        ml, mr, mt, mb, mh, mf = (m * 72 for m in page.margins)
        w, h = max(pw - ml - mr, 36.0), max(ph - mt - mb, 36.0)
        ops = self.chart_ops(replace(d, frame=False), ml, mt, w, h, 1.0)
        return [{"width": pw, "height": ph, "ops": ops, "margins": (sheet, 0, 1.0, (pw, ph), (ml, mr, mt, mb, mh, mf))}]

    @staticmethod
    def corner(place: tuple, geo, shares: bool) -> tuple:
        """Where a corner of a drawing's anchor lies on the sheet; offsets past the cell's edge count as its edge."""
        row, down, col, along = place
        wide, high = geo.col_w(col), geo.row_h(row)
        return geo.col_x(col) + (along * wide if shares else min(along, wide)), geo.row_y(row) + (down * high if shares else min(down, high))

    def words_over(self, d, s: float, px: float, py: float, w: float, h: float) -> list:
        """The text of a shape on the page, turned with it and in it."""
        turn = (d.turn + d.words.turn) % 360.0
        across, down = (h, w) if d.words.turn else (w, h)
        ops = self.shape_words(d.words, across, down)
        if not turn:
            return _transform(ops, s, px, py)
        a = math.radians(turn)
        cos, sin = math.cos(a) * s, math.sin(a) * s
        cx, cy = px + w * s / 2, py + h * s / 2
        return [("X+", cos, sin, -sin, cos, cx - (across * cos - down * sin) / 2, cy - (across * sin + down * cos) / 2), *ops, ("X-",)]

    def shape_words(self, words, w: float, h: float) -> list:
        """The text of a shape, from its top left corner: lines ended at words, each as high as its largest font."""
        left, top, right, foot = words.insets
        room = max(w - left - right, 1.0)
        lines: list = []  # ([(pieces, font, width)], width, ascent, height, side)
        for runs, side in words.paragraphs:
            row: list = []
            across = 0.0

            def done(row=row, side=side, runs=runs) -> None:
                faces = [(self.face(f), f.size) for _p, f, _w in row] or [(self.face(runs[0][1] if runs else Font()), runs[0][1].size if runs else 10.0)]
                up = max(face.ascent * size for face, size in faces)
                lines.append((list(row), sum(one[2] for one in row), up, up + max((face.descent + face.gap) * size for face, size in faces), side))
                row.clear()
            for text, font in runs:
                for word in re.findall(r"[^ ]* *", text) if words.wrap else [text]:
                    if not word:
                        continue
                    pieces = self.pieces(word, font, False)
                    wide, bare = self.width(pieces), self.width(self.pieces(word.rstrip(" "), font, False))
                    if row and words.wrap and across + bare > room + 0.01:
                        done()
                        across = 0.0
                    row.append((pieces, font, wide))
                    across += wide
            done()
        tall = sum(one[3] for one in lines)
        y = {"center": top + (h - top - foot - tall) / 2, "bottom": h - foot - tall}.get(words.down, top)
        out: list = []
        for row, wide, up, high, side in lines:
            x = left + {"center": (room - wide) / 2, "right": room - wide}.get(side, 0.0)
            for pieces, font, own in row:
                out += self.text_ops(pieces, font, x, y + up, 1.0, font.color)
                x += own
            y += high
        return out

    def chart_text(self, text: str, style) -> tuple:
        font = Font(name=style.font or "Calibri", size=style.size, bold=style.bold)
        pieces = self.pieces(text, font, False)
        face = self.face(font)
        w = self.width(pieces)

        def emit(x: float, baseline: float) -> list:
            return self.text_ops(pieces, font, x, baseline, 1.0, style.color)

        return w, face.ascent * style.size, face.descent * style.size, emit

    # ---- headers and footers

    def number(self, pages: list) -> None:
        """Headers and footers, once every page is known: the numbers run on from sheet to sheet, unless a sheet says what
        its first is, and "of N" counts them all."""
        n = 0
        for p in pages:
            sheet, k, *_rest = p["margins"]
            n = sheet.page.first_page if k == 0 and sheet.page.first_page is not None else n + 1
            p["number"] = n
        start = pages[0]["number"] - 1 if pages else 0
        for p in pages:
            sheet, k, s, paper, margins = p.pop("margins")
            p["ops"] += self.header_footer(sheet, k, p.pop("number"), len(pages) + start, s, paper, margins)

    def header_footer(self, sheet, k: int, number: int, total: int, s: float, paper, margins) -> list:
        """k: the page's place in its sheet; number, total: what the page number codes say."""
        page = sheet.page
        pw, ph = paper
        ml, mr, _mt, _mb, mh, mf = margins
        header, footer = page.header, page.footer
        if k == 0 and page.first_header is not None:
            header, footer = page.first_header, page.first_footer or ""
        elif k % 2 == 1 and page.even_header is not None:
            header, footer = page.even_header, page.even_footer or ""
        hs = s if page.hf_scale else 1.0
        left, right = (ml, pw - mr) if page.hf_margins else (0.75 * 72, pw - 0.75 * 72)
        ops = []
        for code, top in ((header, True), (footer, False)):
            if not code:
                continue
            for part, (text_runs) in self.hf_parts(code, sheet, number, total).items():
                if not text_runs:
                    continue
                lines = self.hf_lines(text_runs)
                heights = []
                for line in lines:
                    a = max((self.face(f).ascent * f.size for f, _t in line), default=self.base.size * 0.75) * hs
                    dsc = max((self.face(f).descent * f.size for f, _t in line), default=self.base.size * 0.25) * hs
                    heights.append((a, dsc))
                if top:
                    y = mh
                    baselines = []
                    for a, dsc in heights:
                        baselines.append(y + a)
                        y += a + dsc
                else:
                    y = ph - mf
                    baselines = []
                    for a, dsc in reversed(heights):
                        baselines.append(y - dsc)
                        y -= a + dsc
                    baselines.reverse()
                for line, base in zip(lines, baselines, strict=True):
                    runs = [(f, self.pieces(t, f, False)) for f, t in line if t]
                    tw = sum(self.width(p) for _f, p in runs) * hs
                    x = left if part == "L" else right - tw if part == "R" else (pw - tw) / 2
                    for f, pieces in runs:
                        ops += self.text_ops(pieces, f, x, base, hs, f.color)
                        x += self.width(pieces) * hs
        return ops

    def hf_parts(self, code: str, sheet, number: int, total: int) -> dict:
        """The left, centre and right parts of a header or footer code, as runs [(font, text)]."""
        out = {}
        for part, runs in hfcode.parse(code, self.base).items():
            out[part] = said = []
            for font, kind, text in runs:
                if kind == "P":
                    text = str(number)
                elif kind == "N":
                    text = str(total)
                elif kind == "A":
                    text = sheet.name
                elif kind == "F":
                    text = self.name
                elif kind == "D":
                    d = dt.datetime.now().astimezone().date()  # the printing PC's own date, as the application prints it
                    text = f"{d.month}/{d.day}/{d.year}"
                elif kind == "T":
                    t = dt.datetime.now().astimezone()
                    text = f"{t.hour % 12 or 12}:{t.minute:02d} {'AM' if t.hour < 12 else 'PM'}"
                elif kind == "G":
                    self.notes["pictures in headers and footers left out"] += 1
                if text and said and said[-1][0] == font:
                    said[-1] = (font, said[-1][1] + text)
                elif text:
                    said.append((font, text))
        return out

    @staticmethod
    def hf_lines(runs: list) -> list:
        lines = [[]]
        for f, t in runs:
            pieces = t.split("\n")
            for k, p in enumerate(pieces):
                if k:
                    lines.append([])
                if p:
                    lines[-1].append((f, p))
        return lines

    # ---- the workbook

    def all(self) -> list:
        self.find_links()
        pages = []
        first = {}  # sheet's name -> its first page
        order = [(k, 1, sheet) for k, sheet in enumerate(self.wb.sheets)]
        order += [(before, 0, sheet) for before, sheet in self.wb.chart_sheets]  # before the worksheet it stands before
        for k, worksheet, sheet in sorted(order, key=lambda x: x[:2]):
            if sheet.state != "visible" or not sheet.printed:
                continue
            made = self.sheet_pages(k, sheet) if worksheet else self.chart_sheet_pages(sheet)
            pages += made
            if made and sheet.name not in first:
                first[sheet.name] = made[0]
            if len(pages) > MAX_PAGES:
                raise OfficeportError("The workbook prints more pages than officeport lays out (2,000)")
        self.number(pages)
        if not pages:
            pages.append({"width": LETTER[0], "height": LETTER[1], "ops": []})
            self.notes["nothing to print (an empty page made)"] += 1
        if self.linked or self.aimed:
            self.land(pages, first)
        if self.unrich:
            self.notes[RICH] += len(self.unrich)
        return pages


def _windows_code(pattern: str) -> str:
    """A Windows date or time picture (M/d/yyyy, h:mm:ss tt) as an Excel format code."""
    out, i = [], 0
    while i < len(pattern):
        ch = pattern[i]
        j = i
        while j < len(pattern) and pattern[j] == ch:
            j += 1
        run = pattern[i:j]
        if ch == "M":
            out.append(run.lower())
        elif ch == "t":
            out.append("AM/PM")
        elif ch == "'":
            k = pattern.find("'", i + 1)
            k = len(pattern) if k < 0 else k
            out.append('"' + pattern[i + 1:k] + '"')
            j = k + 1
        else:
            out.append(run)
        i = j
    return "".join(out)


def local_codes() -> dict:
    """Format codes for CSV dates and times in this PC's short date and long time formats (Windows), else US."""
    date, time_ = "M/d/yyyy", "h:mm:ss tt"
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(80)
        k32 = ctypes.windll.kernel32
        if k32.GetLocaleInfoEx(None, 0x1F, buf, 80):  # LOCALE_SSHORTDATE
            date = buf.value or date
        if k32.GetLocaleInfoEx(None, 0x1003, buf, 80):  # LOCALE_STIMEFORMAT
            time_ = buf.value or time_
    except (AttributeError, OSError, ValueError):
        pass
    d, t = _windows_code(date), _windows_code(time_)
    short_time = t.replace(":ss", "")
    return {"yyyy-mm-dd": d, "yyyy-mm-dd hh:mm:ss": f"{d} {short_time.replace(' AM/PM', '')}" if "AM/PM" in t
            else f"{d} {short_time}", "hh:mm:ss": t}


def _transform(ops: list, s: float, dx: float, dy: float) -> list:
    out = []
    for op in ops:
        k = op[0]
        if k == "T":
            out.append(("T", dx + op[1] * s, dy + op[2] * s, op[3], op[4] * s, *op[5:]))
        elif k == "R":
            out.append(("R", dx + op[1] * s, dy + op[2] * s, op[3] * s, op[4] * s, op[5]))
        elif k == "L":
            out.append(("L", dx + op[1] * s, dy + op[2] * s, dx + op[3] * s, dy + op[4] * s, op[5] * s, op[6]))
        elif k == "P":
            out.append(("P", dx + op[1] * s, dy + op[2] * s, [(px * s, py * s) for px, py in op[3]], op[4], op[5],
                        op[6] * s))
        elif k == "I":
            out.append(("I", dx + op[1] * s, dy + op[2] * s, op[3] * s, op[4] * s, op[5]))
        elif k == "X+":  # what it turns is moved and scaled too
            _k, a, b, c, d, e, f = op
            out.append(("X+", a, b, c, d, dx + e * s - a * dx - c * dy, dy + f * s - b * dx - d * dy))
        else:
            out.append(op)
    return out


def layout(wb: Workbook, fonts=None, kind: str = "xlsx", name: str = "") -> tuple[list, Counter]:
    from ..fonts import FontBook
    engine = Pages(wb, fonts or FontBook(), kind, name)
    pages = engine.all()
    return pages, engine.notes
