"""Laying a document out into pages.

Paragraphs become lines, tables become rows, and both are stacked into pages under the rules of
the paragraph and section properties (ECMA-376 Part 1, 17.3.1 and 17.6). Where the standard does
not say how an application places things (most of it), the behaviour follows what Microsoft
Word's own PDFs of the test documents show; those findings are listed in the README.

The result is a list of pages, each a list of drawing operations in points from the page's top
left corner:

    ("T", x, baseline, face, size, glyph ids, text of each glyph, colour, character spacing, horizontal scale)
    ("R", x, y, width, height, colour)                 a filled rectangle
    ("L", x1, y1, x2, y2, line width, colour)          a line
    ("I", x, y, width, height, part name or None)      a picture
"""

from __future__ import annotations

import copy
import math
import re
import unicodedata
from typing import NamedTuple

import typeport
from bookport.metafile.shape import MIRRORED as _MIRROR
from bookport.metafile.shape import display_order
from bookport.metafile.shape import levels as levels_of
from bookport.metafile.shape import shape as arabic_shape

from . import borders as rules
from . import chart as charts
from . import shapes
from .fonts import SYMBOL_STAND_INS, FontBook, Shaped
from .model import Document, Floating, Inline, Paragraph, Section, Table, spaces
from .model import east_asian as _east_asian
from .numbering import format_number

EPS = 0.01
SUPER_SCALE = 0.65
SMALL_CAPS = 0.8
_CHUNKS = re.compile(r" +|[^ ]+")
_CASE = re.compile(r"[a-zß-ÿ]+|[^a-zß-ÿ]+")
_DASHES = "-‐‒–—"
_ARABIC = re.compile("[ء-ي]")
_RTL_LETTER = re.compile("[֐-ࣿיִ-﷿ﹰ-﻿]")
MAX_PAGES = 5000


_HANGING = "、。，．､｡"
# characters both scripts use, which a run with w:hint="eastAsia" takes from its East Asian font (17.3.2.26)
_SHARED = frozenset("¡¤§¨ª\u00ad¯°±²³´¶·¸¹º¼½¾¿×÷")


def _ideograph(ch: str) -> bool:
    """Han, kana and hangul: the East Asian text that takes room next to Latin letters and digits (not its
    punctuation, which has room of its own)."""
    c = ord(ch)
    return 0x3040 <= c <= 0x30FF or 0x3400 <= c <= 0x9FFF or 0xAC00 <= c <= 0xD7AF or 0xF900 <= c <= 0xFAFF or c >= 0x20000


def letters(glyphs: tuple) -> int:
    """How many letters character spacing sets apart: glyphs, or syllables where letters join into them."""
    return sum(glyphs.starts) if isinstance(glyphs, Shaped) else len(glyphs)


def device_advance(advance: int, size: float, scale: float, upm: int) -> float:
    """The advance of a glyph in text with a character scale or character spacing. Word places
    such text glyph by glyph in device units of 1/600 inch, with the font at a whole number of
    units to the em: 10 points are 83 units, which is 9.96 points (measured in Word's PDFs: the
    words of Times New Roman at 10 points and 103 % are as wide as the font's advances at 9.96
    points say, 0.4 % narrower than at 10). Text without scale and spacing keeps the size asked for."""
    return advance * max(round(size * 600 / 72), 1) * 72 / 600 * scale / upm


_AT = {"T", "R", "I", "P", "U", "N", "Q+"}  # the operations that have their place as their first two numbers
# "D" (x0, y, x1, face, size, character, colour), a tab's leader, only exists until its line is on the page: see LineFrag.leader


def move_path(segments: list, dx: float, dy: float) -> list:
    return [(seg[0], *(v + (dy if k % 2 else dx) for k, v in enumerate(seg[1:]))) for seg in segments]


def move_op(op: tuple, dx: float, dy: float) -> tuple:
    """A drawing operation (pdf.py lists them) moved by (dx, dy)."""
    kind = op[0]
    if kind in _AT:
        return (kind, op[1] + dx, op[2] + dy, *op[3:])
    if kind == "L":
        return ("L", op[1] + dx, op[2] + dy, op[3] + dx, op[4] + dy, op[5], op[6])
    if kind == "D":
        return ("D", op[1] + dx, op[2] + dy, op[3] + dx, *op[4:])
    if kind == "PATH" or kind == "C+":
        return (kind, move_path(op[1], dx, dy), *op[2:])
    if kind == "SH":
        c = op[3]
        c = [c[0] + dx, c[1] + dy, c[2] + dx, c[3] + dy] if len(c) == 4 else [c[0] + dx, c[1] + dy, c[2], c[3] + dx, c[4] + dy, c[5]]
        return ("SH", move_path(op[1], dx, dy), op[2], c, *op[4:])
    if kind == "X+":  # what it turns moves too: (x, y) -> M(x - dx, y - dy) + (dx, dy)
        _k, a, b, c, d, e, f = op
        return ("X+", a, b, c, d, e + dx - a * dx - c * dy, f + dy - b * dx - d * dy)
    return op  # A+, Q-, X-: no place


def _moved(ops: list, dx: float, dy: float) -> list:
    return [move_op(op, dx, dy) for op in ops]


def _complex(ch: str) -> bool:
    c = ord(ch)
    return c >= 0x0590 and (c <= 0x08FF or 0xFB1D <= c <= 0xFDFF or 0xFE70 <= c <= 0xFEFF or typeport.is_complex(ch))


class Format:
    """What the layout needs of a run's properties, worked out once per distinct set."""

    __slots__ = (
        "bold",
        "bold_cs",
        "caps",
        "color",
        "device",
        "faces",
        "hint_ea",
        "italic",
        "italic_cs",
        "kern",
        "liga",
        "raise_",
        "rp",
        "rtl",
        "scale",
        "size",
        "size_cs",
        "small_caps",
        "spacing",
        "strike",
        "underline",
        "vert",
    )

    def __init__(self, rp: dict):
        self.rp = rp
        self.size = min(max(rp.get("sz", 10.0), 1.0), 1638.0)
        self.bold = bool(rp.get("b"))
        self.italic = bool(rp.get("i"))
        # Complex script text (Arabic, Hebrew) takes its own size, bold and italic (17.3.2.39, 17.3.2.2, 17.3.2.17),
        # and a run marked right-to-left takes them for all of its text (17.3.2.30).
        self.size_cs = min(max(rp.get("szCs", self.size), 1.0), 1638.0)
        self.bold_cs = bool(rp.get("bCs"))
        self.italic_cs = bool(rp.get("iCs"))
        self.rtl = bool(rp.get("rtl") or rp.get("cs"))
        self.color = rp.get("color")
        self.underline = bool(rp.get("u"))
        self.strike = bool(rp.get("strike") or rp.get("dstrike"))
        self.caps = bool(rp.get("caps"))
        self.small_caps = bool(rp.get("smallCaps")) and not self.caps
        self.vert = rp.get("vert") if rp.get("vert") in ("superscript", "subscript") else None
        self.spacing = rp.get("spacing", 0.0)
        kern = rp.get("kern", 0.0)
        self.kern = bool(kern) and self.size >= kern
        self.liga = bool(rp.get("liga"))
        self.scale = min(max(rp.get("scale", 100), 1), 600) / 100.0
        self.device = self.scale != 1.0 or self.spacing != 0.0  # placed glyph by glyph in device units
        self.raise_ = rp.get("position", 0.0)
        self.faces: dict = {}
        self.hint_ea = rp.get("hint") == "eastAsia"


# the places a footnote's and an endnote's mark link to (no bookmark has such a name: they hold no spaces)
NOTE_PLACE, ENDNOTE_PLACE = "note ", "endnote "


# How much a justified line may be too long, against what it would lack without its last word, before Word leaves the
# word to the next line: of 264 lines of Word's PDFs that could have gone either way 0.510 was taken and 0.513 was not,
# and in text with character spacing or scale 0.400 was and 0.406 was not.
SQUEEZE, SQUEEZE_SPACED = 0.51, 0.4


def bidi_levels(chars: list, marks: list | None, rtl: bool) -> list:
    """The level of each character of a line: odd ones read from right to left, and higher ones lie inside lower ones.

    With `marks` (whether the character's run is marked right-to-left, w:rtl) the way Word does it: letters and digits
    read their own way, and everything else follows its run, not the text around it as UAX #9 has it; only a full stop
    or comma between two digits belongs to the number, while a slash or hyphen parts it (497 of 515 lines of Word's PDFs
    in Word's own order, against 325 with the rule of UAX #9). Without marks (OpenDocument has none): UAX #9."""
    if marks is None:
        return levels_of(chars, rtl)
    base = 1 if rtl else 0
    kinds = []
    for ch in chars:
        if not ch or unicodedata.category(ch) == "Mn":
            kinds.append(kinds[-1] if kinds else "W")
        elif ch.isdigit():
            kinds.append("N")
        elif _RTL_LETTER.match(ch) and ch.isalpha():
            kinds.append("R")
        else:
            kinds.append("L" if ch.isalpha() else "T" if ch == "\t" else "W")
    for k in range(1, len(chars) - 1):
        if kinds[k] == "W" and chars[k] in ".," and kinds[k - 1] == "N" and kinds[k + 1] == "N":
            kinds[k] = "N"
    levels = []
    for kind, marked in zip(kinds, marks, strict=True):
        if kind == "T":
            levels.append(base)
        elif kind == "R" or (kind == "W" and marked):
            levels.append(1)
        else:
            levels.append(2 if rtl or marked else 0)
    return levels


class Atom:
    """An unbreakable piece of a line: a word ("w"), spaces ("s"), a tab, a break ("br"), a picture ("img") or a
    part of an equation ("math")."""

    __slots__ = ("advances", "brk", "chars", "extra", "face", "fmt", "gap", "glyphs", "kind", "link", "rise", "size", "text", "width")

    def __init__(self, kind, text="", width=0.0, face=None, size=0.0, fmt=None, glyphs=(), advances=(), brk=False,
                 extra=None, rise=0.0, chars=()):
        self.chars = chars  # the text of each glyph
        self.kind = kind
        self.text = text
        self.width = width
        self.face = face
        self.size = size
        self.fmt = fmt
        self.glyphs = glyphs
        self.advances = advances
        self.brk = brk
        self.extra = extra
        self.rise = rise
        self.link = None  # where the hyperlink it is part of goes
        self.gap = 0.0  # how much of the width is the room between East Asian text and Latin letters after it


class Cut(NamedTuple):
    """A footnote that goes on at the foot of the next page: the lines of it that stay."""

    note: object
    count: int


class Beside:
    """What text keeps clear of beside floating objects: on a page, or in one cell."""

    def __init__(self, doc: Document):
        self.least, self.margin_objects = doc.least_beside, doc.margin_objects
        self.zones: list = []  # (left, right, top, bottom, on which sides text may go, space kept below, the object's own width)

    def add(self, fl: Floating, box: tuple, kept: float = 0.0) -> tuple:
        x, y, width, height = box
        sides = "none" if fl.wrap == "topAndBottom" or fl.kind == "table" and fl.wrap == "none" else fl.sides
        self.zones.append((x - fl.apart[0], x + width + fl.apart[1], y - fl.dist[0], y + height + fl.dist[1], sides, kept, (x, x + width)))
        return self.zones[-1]

    def rooms(self, top: float, foot: float, x: float, width: float) -> list:
        """The free parts of a line from top to foot in a column at x: [(from, to)], counted from the column's edge."""
        out = [(0.0, width)]
        for left, right, up, down, sides, _kept, own in self.zones:
            if foot <= up + EPS or top >= down - EPS:
                continue
            if sides == "none":
                return []
            left, right = left - x, right - x
            if right <= EPS or left >= width - EPS or not self.margin_objects and (own[1] <= x + EPS or own[0] >= x + width - EPS):
                continue
            if sides == "largest":
                sides = "left" if left > width - right else "right"
            out = [part for a, b in out for part in ((a, min(b, left)) if sides != "right" else None, (max(a, right), b) if sides != "left"
                                                     else None) if part is not None and part[1] - part[0] >= self.least - EPS]
        return out

    def below(self, top: float, foot: float) -> float:
        """Where a line that has no room may be tried next."""
        return min((down + kept for _left, _right, up, down, _sides, kept, _own in self.zones if foot > up + EPS and top < down - EPS), default=top)


class LineFrag:
    """One line of a paragraph, ready to be placed. Beside a floating object it may be one of several parts of a line (`follows`:
    not the first of them)."""

    __slots__ = (
        "after",
        "baseline",
        "before",
        "break_before",
        "breaks",
        "count",
        "extent",
        "floats",
        "follows",
        "grid",
        "height",
        "index",
        "keep_lines",
        "keep_next",
        "line",
        "lines",
        "loose",
        "notes",
        "ops",
        "para",
        "pushed",
        "reach",
        "rooms",
        "section_after",
        "source",
        "top_before",
        "unnumbered",
        "widow",
    )
    splittable = False
    headers = ()

    @property
    def hangs(self) -> bool:
        """An empty paragraph that only carries a page or section break never starts a page of its
        own: Word leaves it at the foot of the page it does not fit on. So does an empty line that ends in a page
        or column break (one at the start of a paragraph)."""
        return ((self.section_after is not None and self.count == 1) or self.breaks) and not any(
            op[0] in "TI" for op in self.ops)

    def __init__(self, height: float, baseline: float, ops: list):
        self.height = height
        self.reach = None  # how far its equations go above and below the baseline
        self.baseline = baseline
        self.before = 0.0
        self.top_before = None  # the space before when a break puts this line at a page's or column's top
        self.after = 0.0
        self.ops = ops
        self.para = 0
        self.index = 0
        self.count = 1
        self.widow = True
        self.keep_lines = False
        self.keep_next = False
        self.break_before = False
        self.breaks = False
        self.notes: list = []
        self.floats: tuple = ()  # the floating objects anchored in this line
        self.section_after = None
        self.unnumbered = False
        self.extent = (0.0, 0.0)  # where the line's content starts and ends as drawn (slides without wrap)
        self.follows = False
        self.line = 0  # which line of its paragraph it is (in), of how many
        self.lines = 1
        self.source: tuple | None = None  # what its paragraph was laid out from, for doing it again: paragraph()'s arguments
        self.rooms: list | None = None  # the free parts of its line it was made for; None: the whole width
        self.grid = 0.0  # the pitch of the grid its line was made for
        self.loose = 0.0  # what a line spacing above single adds under the letters
        self.pushed = 0.0  # how far floating objects moved it down

    @staticmethod
    def leader(out: list, x0: float, y: float, x1: float, face, size: float, ch: str, color) -> None:
        """The dots of a tab from x0 to x1. They stand on a grid that begins at the page's left edge, so that the dots of
        one line are above those of the next, and are whole device units of 1/600 inch apart, as wide as the
        character is in a font of a whole number of those units (every contents table in 11 of Word's PDFs)."""
        units, glyphs, _advances, _chars = face.measure(ch)
        step = round(units * round(size * 600 / 72) / face.upm) * 72 / 600
        if step <= 0:
            return
        first = math.ceil((x0 - EPS) / step)
        count = math.floor((x1 + EPS) / step) - first
        if count > 0:
            face.used.setdefault(glyphs[0], ch)
            out.append(("T", first * step, y, face, size, glyphs * count, (ch,) * count, color, step - units * size / face.upm, 1.0))

    def emit(self, out: list, x: float, y: float) -> None:
        for op in self.ops:
            kind = op[0]
            if kind == "T":
                out.append((kind, op[1] + x, op[2] + y, *op[3:]))
            elif kind == "D":
                self.leader(out, op[1] + x, op[2] + y, op[3] + x, *op[4:])
            else:
                out.append(move_op(op, x, y))


def turned(degrees: float, cx: float, cy: float) -> tuple:
    """The operation after which everything is drawn turned clockwise about (cx, cy), until an "X-"."""
    t = math.radians(degrees)
    cos, sin = math.cos(t), math.sin(t)
    return ("X+", cos, sin, -sin, cos, cx - cos * cx + sin * cy, cy - sin * cx - cos * cy)


class RowFrag:
    """One table row: cells side by side, each a stack of fragments."""

    __slots__ = (
        "above",
        "after",
        "before",
        "bottom_edge",
        "break_before",
        "cant_split",
        "cells",
        "count",
        "exact",
        "foot",
        "headers",
        "height",
        "index",
        "keep_lines",
        "keep_next",
        "min_height",
        "notes",
        "para",
        "section_after",
        "spans",
        "top_edge",
        "top_width",
        "widow",
        "x",
    )

    def __init__(self, x: float, cells: list, min_height: float, exact: bool, cant_split: bool, spans: dict | None = None,
                 above: tuple = ()):
        self.x = x
        self.cells = cells  # (x offset, width, frags, cell, borders, margins)
        # Cells merged down over the rows below (17.4.85): cell index -> the height of all the rows they span,
        # filled in once those rows are measured. Their text does not make this row taller.
        self.spans = spans or {}
        self.min_height = min_height
        self.exact = exact
        self.cant_split = cant_split
        self.before = self.after = 0.0
        self.keep_next = False
        self.break_before = False
        self.section_after = None
        self.para = 0
        self.index = 0
        self.count = 1
        self.widow = False
        self.keep_lines = False
        self.top_edge = self.bottom_edge = True
        self.foot = None  # the table's outer line below, for where a page ends inside this row
        self.headers: list = []  # the table's header rows, when this row is not one of them (17.4.50)
        self.notes = [n for c in cells for f in c[2] for n in f.notes]
        # The line above a row takes its width: Word's rows are that much taller (0.5 pt a row
        # in a table with half-point lines). `above`: the lines the row before draws there, (from, to, width), for rows
        # that say nothing of them.
        self.above = above
        self.top_width = max((rules.width(c[4]["top"]) for c in cells if c[4].get("top") and c[4]["top"][0] != "none"), default=0.0)
        self.top_width = max(self.top_width, max((line[2] for line in above), default=0.0))
        self.height = self.measure()

    @staticmethod
    def stack_height(frags: list) -> float:
        return sum(f.before + f.height + f.after for f in frags)

    def measure(self) -> float:
        tallest = 0.0
        for k, (_x, _w, frags, _cell, _borders, margins) in enumerate(self.cells):
            if k in self.spans:
                continue
            tallest = max(tallest, self.stack_height(frags) + margins["top"] + margins["bottom"])
        if self.exact and self.min_height > 0:
            return self.min_height
        return max(tallest, self.min_height) + self.top_width

    hangs = False
    floats = ()

    @property
    def splittable(self) -> bool:
        return not self.cant_split and not self.exact

    def split(self, room: float, force: bool = False):
        """The part of the row that fits in `room` and the rest, or None when nothing fits or the row asks for a height of
        its own that does not: Word moves such a row whole. A paragraph's last line needs room for the space below it.
        `force` is for a row that is taller than a page: it breaks wherever the page ends."""
        if self.min_height > room + EPS and not force:
            return None
        tops, rests = [], []
        moved = False
        for x, w, frags, cell, borders, margins in self.cells:
            used = margins["top"] + margins["bottom"] + self.top_width
            k = 0
            while k < len(frags) and used + frags[k].before + frags[k].height + (
                    frags[k].after if isinstance(frags[k], LineFrag) else 0.0) <= room + EPS:
                used += frags[k].before + frags[k].height + frags[k].after
                k += 1
            within = frags[k] if k < len(frags) else None
            if isinstance(within, RowFrag) and within.splittable:  # a table in the cell breaks inside its rows too
                parts = within.split(room - used - within.before, force)
                if parts is not None:
                    frags = [*frags[:k], *parts, *frags[k + 1:]]
                    k += 1
            full = k
            while 0 < k < len(frags) and not Layout.may_break_before(frags, k):
                k -= 1  # two lines at least on either side, lines and paragraphs kept together, as outside tables
            if force and not k:
                k = full
            if k > 0:
                moved = True
            # A cell without a line of its own below is closed with the table's outer line where the page ends.
            closed = borders if "bottom" in cell.borders or self.foot is None else {**borders, "bottom": self.foot}
            tops.append((x, w, frags[:k], cell, closed, margins))
            rests.append((x, w, frags[k:], cell, borders, margins))
        if not moved or not any(c[2] for c in rests):
            return None
        top = RowFrag(self.x, tops, 0.0, False, True, above=self.above)
        rest = RowFrag(self.x, rests, 0.0, False, self.cant_split, above=self.above)
        top.height = min(max(top.height, 0.0), room)
        rest.foot = self.foot
        # Word closes the row at the foot of the page and opens it again, with its line, on the next.
        rest.section_after, rest.keep_next = self.section_after, self.keep_next
        rest.headers, rest.after = self.headers, self.after
        return top, rest

    def line_above(self, x: float, w: float, borders: dict) -> float:
        """How wide the line over a cell is."""
        own = borders.get("top")
        if own and own[0] != "none":
            return own[1]
        return max((width for start, end, width in self.above if start < x + w - 0.5 and end > x + 0.5), default=0.0)

    def inside(self, k: int, y: float) -> float:
        """Where cell k's text begins in a row at y."""
        _cx, _w, frags, cell, _borders, margins = self.cells[k]
        room = (self.spans.get(k) or self.height) - margins["top"] - margins["bottom"] - self.top_width
        spare = max(0.0, room - self.stack_height(frags))
        return y + margins["top"] + self.top_width + (
            spare / 2 if cell.valign == "center" else spare if cell.valign == "bottom" else 0.0)

    def anchors(self, x: float, y: float):
        """The lines in the row's cells that hold floating objects: (line, its y, its paragraph's y, the cell's text from,
        how wide), for a row at (x, y)."""
        for k, (cx, w, frags, _cell, _borders, margins) in enumerate(self.cells):
            cy = para_top = self.inside(k, y)
            left = x + self.x + cx + margins["left"]
            for f in frags:
                cy += f.before
                if isinstance(f, RowFrag):
                    yield from f.anchors(left, cy)
                else:
                    if f.index == 0:
                        para_top = cy - f.pushed
                    if f.floats:
                        yield f, cy, para_top, left, w - margins["left"] - margins["right"]
                cy += f.height + f.after

    def emit(self, out: list, x: float, y: float) -> None:
        x += self.x
        for k, (cx, w, frags, cell, borders, margins) in enumerate(self.cells):
            if cell.fill:  # under the line above it, which is drawn already
                over = self.line_above(cx, w, borders) / 2
                out.append(("R", x + cx, y + over, w, (self.spans.get(k) or self.height) - over, cell.fill))
        for k, (cx, w, frags, cell, borders, margins) in enumerate(self.cells):
            cy = self.inside(k, y)
            for f in frags:
                cy += f.before
                f.emit(out, x + cx + margins["left"], cy)
                cy += f.height + f.after
            for edge, (x1, y1, x2, y2) in (("top", (cx, 0, cx + w, 0)), ("bottom", (cx, self.height, cx + w, self.height)),
                                           ("left", (cx, 0, cx, self.height)), ("right", (cx + w, 0, cx + w, self.height))):
                border = borders.get(edge)
                if border is None or border[0] == "none":
                    continue
                if (edge == "top" and not self.top_edge) or (edge == "bottom" and not self.bottom_edge):
                    continue
                out.extend(rules.draw(border, x + x1, y + y1, x + x2, y + y2, 1.0 if edge in ("top", "left") else -1.0))


class Layout:
    def __init__(self, doc: Document, fonts: FontBook | None = None):
        self.doc = doc
        self.fonts = fonts or FontBook()
        self.formats: dict[int, Format] = {}
        self.maths = None  # what sets equations, once there is one
        self.page_number = 1
        self.page_format = "decimal"
        self.page_count = 1
        self.wraps = any(fl.wrap != "none" and not fl.behind and fl.kind != "line" for fl in self.anchored(doc.blocks)) or any(
            b.floating for b in doc.blocks if isinstance(b, Table))
        self.section: Section | None = None  # the section of the page whose floating objects are being drawn
        self.para_counter = 0
        self.line_number = 0
        self.numbered_section: Section | None = None
        self.grid = 0.0  # the pitch of the grid that lines are laid on now (17.6.5); 0: none
        self.pages: list[dict] = []
        self.note_cache: dict = {}
        self.unsupported = doc.unsupported

    # --- fonts and text ----------------------------------------------------------------------------

    @staticmethod
    def anchored(blocks: list):
        """The floating objects of the text's own paragraphs (not those in cells)."""
        return (i.data for b in blocks if isinstance(b, Paragraph) for i in b.items if i.kind == "anchor")

    def format(self, rp: dict) -> Format:
        fmt = self.formats.get(id(rp))
        if fmt is None:
            fmt = self.formats[id(rp)] = Format(rp)
        return fmt

    def face_for(self, fmt: Format, slot: str):
        face = fmt.faces.get(slot)
        if face is None:
            rp = fmt.rp
            family = rp.get("font_" + slot) or rp.get("font_ascii") or rp.get("font_hAnsi") or "Times New Roman"
            bold, italic = (fmt.bold_cs, fmt.italic_cs) if slot == "cs" else (fmt.bold, fmt.italic)
            face = fmt.faces[slot] = self.fonts.face(family, bold, italic, slot if slot in ("eastAsia", "cs") else "")
        return face

    def pieces(self, text: str, fmt: Format) -> list:
        """A word cut where the font changes: (text, face, slot)."""
        family = fmt.rp.get("font_ascii") or ""
        stand_in = SYMBOL_STAND_INS.get(family.lower())
        if stand_in and self.face_for(fmt, "ascii") and family in self.fonts.missing:
            text = text.translate(stand_in)
        if text.isascii() and not fmt.rtl:
            return [(text, self.face_for(fmt, "ascii"), "ascii")]
        out: list = []
        for ch in text:
            if ch in "\u200c\u200d" and out and out[-1][2] == "cs":
                out[-1][0] += ch  # keeps letters apart or joins them: part of the word
                continue
            if _east_asian(ch) or (fmt.hint_ea and ("\u2010" <= ch <= "\u203a" or ch in _SHARED)):
                slot = "eastAsia"
            elif fmt.rtl or _complex(ch):
                slot = "cs"
                if 0x0700 <= ord(ch) <= 0x08FF:  # Syriac, Thaana, N'Ko and the rest: not joined
                    self.unsupported["complex script characters not shaped"] += 1
            elif ch < "\u0080":
                slot = "ascii"
            else:
                slot = "hAnsi"
            face = self.face_for(fmt, slot)
            if ch > " " and not face.has(ch):
                bold, italic = (fmt.bold_cs, fmt.italic_cs) if slot == "cs" else (fmt.bold, fmt.italic)
                other = self.fonts.fallback(ch, bold, italic)
                if other is not None:
                    face = other
                else:
                    self.unsupported["characters no installed font has"] += 1
            if out and out[-1][1] is face and out[-1][2] == slot:
                out[-1][0] += ch
            else:
                out.append([ch, face, slot])
        return out

    def word_atoms(self, text: str, fmt: Format, out: list, kind: str = "w", extra=None) -> None:
        size, rise = fmt.size, fmt.raise_
        if "‑" in text:
            text = text.replace("‑", "-")  # the non-breaking hyphen is drawn as a hyphen
        if fmt.vert:
            rise += fmt.size * (0.33 if fmt.vert == "superscript" else -0.14)
            size = fmt.size * SUPER_SCALE
        if fmt.caps:
            text = text.upper()
            parts = [(text, size)]
        elif fmt.small_caps and kind == "w":
            parts = [(m.group().upper(), size * SMALL_CAPS if m.group()[0].islower() else size) for m in _CASE.finditer(text)]
        else:
            parts = [(text, size)]
        for part, size_asked in parts:
            for piece, face, slot in self.pieces(part, fmt):
                part_size = size_asked * fmt.size_cs / fmt.size if slot == "cs" else size_asked
                if _ARABIC.search(piece):
                    # Arabic letters joined: each in its form for its place in the word (Presentation Forms-B,
                    # lam-alef ligatures), measured as joined; the text layer keeps the letters themselves.
                    shaped, _adv, source = arabic_shape(piece, [0.0] * len(piece))
                    if not shaped.isalpha():  # what only says how letters join is drawn as nothing (some fonts have a sign for it)
                        kept = [(form, said) for form, said in zip(shaped, source, strict=True) if form not in "\u200c\u200d\u200e\u200f"]
                        shaped, source = "".join(form for form, _said in kept), [said for _form, said in kept]
                    if all(face.has(ch) for ch in shaped if ch > " "):
                        units, glyphs, advances, _chars = face.measure(shaped)
                        chars = tuple(source)
                    else:
                        units, glyphs, advances, chars = face.measure(piece)
                        self.unsupported["Arabic letters not joined (the font has no joined forms)"] += 1
                else:
                    units, glyphs, advances, chars = face.measure(piece, fmt.kern, fmt.liga)
                if face.symbol and not piece.isascii():
                    chars = tuple(face.symbol.get(ord(ch) & 0xFF, ch) if "\uf020" <= ch <= "\uf0ff" else ch for ch in chars)
                if fmt.device:
                    width = sum(device_advance(adv, part_size, fmt.scale, face.upm) for adv in advances) + fmt.spacing * letters(glyphs)
                else:
                    width = units * part_size / face.upm
                out.append(Atom(kind, piece, width, face, part_size, fmt, glyphs, advances, False, extra, rise, chars))

    @staticmethod
    def part_width(a: Atom, start: int, end: int) -> float:
        """The width of glyphs start..end of a word."""
        fmt = a.fmt
        if fmt.device:
            return sum(device_advance(adv, a.size, fmt.scale, a.face.upm) for adv in a.advances[start:end]) \
                + fmt.spacing * letters(a.glyphs[start:end])
        return sum(a.advances[start:end]) * a.size / a.face.upm

    def atoms(self, para: Paragraph) -> list:
        items = para.items
        if not items:
            return []
        texts = []
        for it in items:
            if it.kind == "page":
                it.text = format_number(self.page_number, it.data or self.page_format)
            elif it.kind == "pages":
                it.text = format_number(self.page_count, it.data or "decimal")
            texts.append(it.text)
        full = "".join(texts)
        raw = typeport.line_breaks(full, words=True)
        out: list = []
        pos = 0
        for it in items:
            kind = it.kind
            fmt = self.format(it.rp)
            n = len(it.text)
            first = len(out)
            if kind in ("t", "fn", "page", "pages"):
                extra = it.data if kind == "fn" else None
                for m in _CHUNKS.finditer(it.text):
                    chunk = m.group()
                    start = pos + m.start()
                    end = start + len(chunk)
                    if chunk[0] == " ":
                        self.word_atoms(chunk, fmt, out, "s")
                        out[-1].brk = raw[end - 1] != 0
                        continue
                    # Cut the word where a line may break inside it.
                    cut = start
                    while True:
                        k = cut
                        while k < end - 1 and not (raw[k] and self.may_break(full, k)):
                            k += 1
                        self.word_atoms(full[cut:k + 1], fmt, out, "w", extra)
                        out[-1].brk = raw[k] != 0 and self.may_break(full, k)
                        cut = k + 1
                        if cut >= end:
                            break
            elif kind == "tab":
                out.append(Atom("tab", "\t", 0.0, self.face_for(fmt, "ascii"), fmt.size, fmt, brk=True))
            elif kind == "br":
                out.append(Atom("br", "", 0.0, self.face_for(fmt, "ascii"), fmt.size, fmt, extra=it.data))
            elif kind == "img":
                out.append(Atom("img", "", it.data.width, self.face_for(fmt, "ascii"), fmt.size, fmt, brk=True, extra=it.data))
            elif kind == "math":
                self.equation(it, fmt, out)
                out[-1].brk = n > 0 and raw[pos + n - 1] != 0 and self.may_break(full, pos + n - 1)
            elif kind == "anchor":
                out.append(Atom("anchor", "", 0.0, self.face_for(fmt, "ascii"), fmt.size, fmt, extra=it.data))
            link = it.link
            if not link and kind == "fn":
                link = f"#{NOTE_PLACE}{it.data}"
            elif not link and kind == "t" and type(it.data) is tuple and it.data[0] == "endnote":
                link = f"#{ENDNOTE_PLACE}{it.data[1]}"
            if link and kind != "anchor":
                for a in out[first:]:
                    a.link = link
            pos += n
        return out

    def equation(self, it: Inline, fmt: Format, out: list) -> None:
        """An equation's parts: a line may end between them."""
        if self.maths is None:
            from .maths import setter

            self.maths = setter(self.fonts)
        for box in self.maths.pieces(it.data, fmt.size, fmt.color) or [self.maths.set(it.data, fmt.size)]:
            for op in box.ops:
                if op[0] == "T":
                    for g, ch in zip(op[5], op[6], strict=True):
                        if ch or g not in op[3].used:
                            op[3].used[g] = ch
            out.append(Atom("math", "", box.width, self.maths.words, fmt.size, fmt, brk=True, extra=box))

    @staticmethod
    def auto_space(atoms: list, pp: dict) -> None:
        """A quarter of the East Asian text's size between it and Latin letters (autoSpaceDE, 17.3.1.2) or digits
        (autoSpaceDN, 17.3.1.3) that touch it, on by default (measured in Word's PDFs: 2.6 to 2.8 pt at 11 pt)."""
        for k in range(len(atoms) - 1):
            a, b = atoms[k], atoms[k + 1]
            if a.kind != "w" or b.kind != "w" or not a.text or not b.text:
                continue
            left, right = a.text[-1], b.text[0]
            if _ideograph(left) and right.isascii() and right.isalnum():
                latin, size = right, a.size
            elif _ideograph(right) and left.isascii() and left.isalnum():
                latin, size = left, b.size
            else:
                continue
            if pp.get("autoSpaceDN" if latin.isdigit() else "autoSpaceDE", True):
                a.gap = size / 4
                a.width += a.gap

    @staticmethod
    def squeezes(over: float, gaps: float, at_break: tuple | None) -> bool:
        """Whether a justified line takes one more piece by squeezing the room between East Asian text and Latin letters,
        which gives up to half of itself: only when that bends it clearly less than filling the line without the piece
        would, up to twice itself (what Word did and didn't on 38 lines: taken at 1.75 pt over 5 gaps against 9.25 to
        fill, declined at 4.5 over 4 against 6.5; the two nearest calls put the turning point between 0.580 and 0.588)."""
        if at_break is None:
            return False
        free, without = at_break
        if without <= 0:  # nothing to fill the line with but the characters themselves
            return over <= gaps / 2 * 1.35
        return over <= gaps / 2 * 1.1 and over / (gaps / 2) < 0.585 * free / without

    def hanging(self, a: Atom) -> float:
        """The width of the closing mark a piece ends in that may stand past the line's end (w:overflowPunct, 17.3.1.21;
        in Word's PDFs a justified line then ends one full character past the margin)."""
        if a.kind != "w" or not a.text or a.text[-1] not in _HANGING or len(a.glyphs) != len(a.text):
            return 0.0
        return self.part_width(a, len(a.glyphs) - 1, len(a.glyphs))

    @staticmethod
    def ends_east_asian(a: Atom) -> bool:
        return a.kind == "w" and bool(a.text) and _east_asian(a.text[-1])

    @staticmethod
    def may_break(text: str, k: int) -> bool:
        """Whether Word breaks a line after character k where UAX #14 allows it: after spaces and
        dashes, and next to East Asian characters; not after other punctuation inside a word."""
        ch = text[k]
        if ch in " \t\n￼" or ch in _DASHES:
            return True
        return bool(_east_asian(ch) or typeport.is_unspaced(ch) or k + 1 < len(text) and (_east_asian(text[k + 1]) or text[k + 1] == "￼"))

    def bidi_places(self, atoms: list, line: list, visible: int, shift: float, stretch: float, first_space: int,
                    width: float, rtl: bool) -> list:
        """Where the pieces of a line go when the line holds right-to-left text: for each piece its parts from left to
        right, [x, glyph ids, their text, width]. A piece comes in more than one part when its characters are parted."""
        chars, marks, owner, widths = [], [], [], []
        for k, entry in enumerate(line[:visible]):
            a = atoms[entry[0]]
            extra = 0.0
            if stretch and k >= first_space:
                if a.kind == "s":
                    extra = stretch * len(a.text)
                elif k < visible - 1 and self.ends_east_asian(a):
                    extra = stretch
            marked = bool(a.fmt.rp.get("rtl"))
            if a.kind == "w" and isinstance(a.glyphs, Shaped):  # a word of Hindi or Thai in a right-to-left line: whole
                chars.append(a.text[:1])
                owner.append((k, -2))
                marks.append(marked)
                widths.append(entry[2] + extra)
            elif a.kind == "w" and a.glyphs:
                each = [self.part_width(a, i, i + 1) for i in range(len(a.glyphs))]
                each[-1] += entry[2] - sum(each) + extra
                for i, w in enumerate(each):
                    chars.append(a.chars[i][:1])
                    owner.append((k, i))
                    marks.append(marked)
                    widths.append(w)
            else:
                chars.append(" " if a.kind == "s" else "\t" if a.kind == "tab" else "\ufffc")
                owner.append((k, -1))
                marks.append(marked)
                widths.append(entry[2] + extra)
        start = (line[0][1] if line else 0.0) + shift
        x = width - start - sum(widths) if rtl else start
        levels = bidi_levels(chars, marks if any(a.fmt.rp.get("rtl") for a in atoms) else None, rtl)
        places: list = [[] for _ in line]
        last = None
        for c in display_order(levels):
            k, i = owner[c]
            if k != last:
                places[k].append([x, (), (), 0.0])
                last = k
            part = places[k][-1]
            part[3] += widths[c]
            x += widths[c]
            if i == -2:
                a = atoms[line[k][0]]
                part[1:3] = a.glyphs, a.chars
            elif i >= 0:
                a = atoms[line[k][0]]
                glyph, text = a.glyphs[i], a.chars[i]
                if levels[c] % 2 and text in _MIRROR:  # UAX #9, L4
                    turned = a.face.char(_MIRROR[text])[0]
                    if turned:
                        glyph, text = turned, _MIRROR[text]
                part[1] += (glyph,)
                part[2] += (text,)
        for k in range(len(line)):
            if not places[k]:
                places[k].append([x, (), (), 0.0])
        return places

    # --- paragraphs --------------------------------------------------------------------------------

    def tab_stops(self, pp: dict) -> list:
        stops: dict = {}
        for pos, kind, leader in pp.get("tabs", ()):
            if kind == "clear":
                stops.pop(round(pos, 2), None)
            elif kind != "bar":
                stops[round(pos, 2)] = (pos, kind, leader)
        return sorted(stops.values())

    def paragraph(self, para: Paragraph, width: float, top_edge: bool = True, bottom_edge: bool = True, plan: dict | None = None) -> list | None:
        """A paragraph's lines. `plan`: the free parts of the lines that have a floating object beside them (Beside.rooms), by the
        line's place in the list; None comes back when the last of these is too narrow for the word to go there."""
        pp = para.pp
        left = pp.get("ind_left", 0.0)
        first = left + pp.get("ind_first", 0.0)
        limit = width - pp.get("ind_right", 0.0)
        if limit - max(left, first) < 18.0:  # indents that leave no room: ignore them
            left = first = 0.0
            limit = max(width, 18.0)
        atoms = self.atoms(para)
        if pp.get("autoSpaceDE", True) or pp.get("autoSpaceDN", True):
            self.auto_space(atoms, pp)
        stops = self.tab_stops(pp)
        if self.doc.compat >= 15:  # from Word 2013 on a right tab past the column's edge stops at that edge
            stops = [(min(stop, width), kind, leader) if kind in ("right", "end") else (stop, kind, leader)
                     for stop, kind, leader in stops]
        default_tab = self.doc.default_tab
        hanging = left if first < left else None
        jc = pp.get("jc", "left")
        if any(i.kind == "math" for i in para.items):
            from .maths import alone

            jc = alone(para.items) or jc
        # A right-to-left paragraph (17.3.1.6) is laid out from its start, the right edge: its alignment and indents
        # are logical (left is the start; measured in Word's PDFs: "right" puts a line at the left margin), and each
        # line is turned around when it is placed.
        rtl = bool(pp.get("bidi"))
        box = width
        # A justified line takes one more word when it fits once every space has given up a quarter
        # of its width (Word 2013 and later; in Word's PDFs lines are taken up to 0.249 and left from 0.251 on; in whole
        # device units of 1/600 inch where the text is placed by them), and when that takes no more than SQUEEZE of the
        # room the line would have to fill without the word.
        squeeze = jc == "both" and self.doc.compat >= 15
        overflow = pp.get("overflowPunct", True)
        # Lines that the source program placed itself (Hangul documents keep where each line starts): a line ends
        # only at a break, and a line that comes out longer than the column is pressed into it by its spaces
        fixed = bool(pp.get("fixed_lines"))
        mark = self.format(para.mark_rp)
        mark_face = self.face_for(mark, "ascii")
        label, opening = [], 0  # opening: the lines above the one with the label
        if para.label is not None and (para.label.text or para.label.data[0] == "tab"):
            suffix = para.label.data[0]
            if len(para.label.data) == 2:
                self.word_atoms(para.label.text, self.format(para.label.rp), label)
            else:  # a picture
                fmt = self.format(para.label.rp)
                pic = para.label.data[2]
                label.append(Atom("img", "", pic.width, self.face_for(fmt, "ascii"), fmt.size, fmt, extra=pic))
            if suffix == "tab":
                label.append(Atom("tab", "\t", 0.0, mark_face, mark.size, self.format(para.label.rp), brk=False))
            elif suffix == "space":
                self.word_atoms(" ", self.format(para.label.rp), label, "s")
            # A paragraph that begins with a page break has its number after it, where its text is (Word's PDFs of an old .doc
            # and a new .docx)
            if atoms and atoms[0].kind == "br" and atoms[0].extra == "page" and len(atoms) > 1:
                opening = 1
            atoms = atoms[:opening] + label + atoms[opening:]
        lines = []  # (entries, start x, end of content x, how the line ended, how many entries show, where it must end, follows)
        i, n = 0, len(atoms)
        edge, free_parts, follows = limit, [], False
        while True:
            start = first if len(lines) <= opening else left
            if plan:
                if free_parts:
                    follows = True
                else:
                    follows = False
                    free_parts = list(plan.get(len(lines), ()))
                    if rtl:
                        free_parts = [(width - b, width - a) for a, b in reversed(free_parts)]
                limit = edge
                if free_parts:  # the indents count from the object's edge
                    a, b = free_parts.pop(0)
                    start = a if follows else a + start
                    limit = min(edge, b)
                    if limit - start < 1.0:
                        start, limit = a, b
            x = start
            line: list = []  # [atom index, x, width]
            last_break = -1
            pending = None  # (stop, kind, first entry, x where the tab began, tab entry)
            ended = "end"
            content = False
            give = 0.0  # how much the spaces of a justified line can be squeezed so far
            gaps = 0.0  # the room next to Latin letters so far
            at_break = None  # what a line ending at the last break leaves to fill, and the room next to Latin in it
            unfilled = 0.0  # what a line ending at the last break leaves to fill

            def settle(pending, line, x):
                stop, kind, k0, x0, tab_entry = pending
                seg = x - x0
                if kind == "center":
                    shift = stop - seg / 2 - x0
                elif kind == "decimal":
                    before = 0.0
                    for idx, _ex, ew in line[k0:]:
                        text = atoms[idx].text
                        if "." in text and atoms[idx].kind == "w":
                            a = atoms[idx]
                            cut = text.index(".")
                            before += self.part_width(a, 0, cut) - a.fmt.spacing * cut
                            break
                        before += ew
                    shift = stop - before - x0
                else:
                    shift = stop - seg - x0
                shift = max(0.0, shift)
                tab_entry[2] += shift
                for entry in line[k0:]:
                    entry[1] += shift
                return x + shift

            while i < n:
                a = atoms[i]
                kind = a.kind
                if kind == "br":
                    line.append([i, x, 0.0])
                    i += 1
                    ended = a.extra
                    break
                if kind == "tab":
                    if pending is not None:
                        x = settle(pending, line, x)
                        pending = None
                    stop = None
                    for s in stops:
                        if s[0] > x + EPS:
                            stop = s
                            break
                    if hanging is not None and x < hanging - EPS and (stop is None or hanging < stop[0]):
                        stop = (hanging, "left", "none")
                    if stop is None:
                        pos = (math.floor(x / default_tab + 1e-6) + 1) * default_tab
                        if pos > limit + EPS and content:
                            # No stop left on this line: the tab ends it.
                            line.append([i, x, 0.0])
                            i += 1
                            ended = "wrap"
                            break
                        stop = (pos, "left", "none")
                    entry = [i, x, 0.0, stop[2]]
                    line.append(entry)
                    if stop[1] in ("left", "num", "start"):
                        entry[2] = max(0.0, stop[0] - x)
                        x = max(x, stop[0])
                    else:
                        pending = (stop[0], stop[1], len(line), x, entry)
                    last_break = len(line) - 1 if a.brk else last_break
                    content = True
                    give = 0.0
                    i += 1
                    continue
                if kind == "anchor":
                    line.append([i, x, 0.0])
                    i += 1
                    continue
                if kind == "s":
                    line.append([i, x, a.width])
                    x += a.width
                    if squeeze and content:
                        quarter = a.width / len(a.text) / 4
                        if a.fmt.device:
                            quarter = math.floor(quarter * 600 / 72 + 1e-6) * 72 / 600
                        give += quarter * len(a.text)
                    if a.brk:
                        last_break = len(line) - 1
                        unfilled = limit - x + a.width
                        at_break = (unfilled, gaps) if gaps else None
                    i += 1
                    continue
                over = x + a.width - a.gap - give - limit
                if give and not gaps and last_break >= 0 and over <= EPS and over + give > EPS + (SQUEEZE_SPACED if a.fmt.device else SQUEEZE) * unfilled:
                    over += give  # filling the line without this word bends its spaces less
                if over > EPS and overflow:
                    over -= self.hanging(a)
                if over > EPS and not fixed and not (squeeze and content and self.squeezes(over, gaps, at_break)):
                    if last_break >= 0 and content:
                        i = line[last_break][0] + 1
                        del line[last_break + 1:]
                        ended = "wrap"
                        break
                    if plan and not content and (free_parts or limit < edge - EPS or start > left + EPS and start > first + EPS):
                        ended = "narrow"
                        break
                    if kind == "w" and len(a.glyphs) > 1:
                        # One word wider than the line: cut it at the last character that fits.
                        room = limit - x
                        used, k = 0.0, 0
                        for adv in a.advances:
                            step = (device_advance(adv, a.size, a.fmt.scale, a.face.upm) if a.fmt.device
                                    else adv * a.size / a.face.upm) + a.fmt.spacing * letters(a.glyphs[k:k + 1])
                            if used + step > room + EPS:
                                break
                            used += step
                            k += 1
                        if isinstance(a.glyphs, Shaped):  # never inside a syllable
                            k = a.glyphs.cut(k) if k or not content else 0
                            if content and self.part_width(a, 0, k) > room + EPS:
                                k = 0
                        elif k == 0 and not content:
                            k = 1
                        if k == 0:
                            ended = "wrap"
                            break
                        if k < len(a.glyphs):
                            head = Atom("w", "".join(a.chars[:k]), self.part_width(a, 0, k),
                                        a.face, a.size, a.fmt, a.glyphs[:k], a.advances[:k], True, a.extra, a.rise, a.chars[:k])
                            rest = len(a.glyphs) - k
                            tail = Atom("w", "".join(a.chars[k:]), self.part_width(a, k, k + rest),
                                        a.face, a.size, a.fmt, a.glyphs[k:], a.advances[k:], a.brk, a.extra, a.rise, a.chars[k:])
                            head.link = tail.link = a.link
                            atoms[i:i + 1] = [head, tail]
                            n += 1
                            line.append([i, x, head.width])
                            x += head.width
                            i += 1
                            ended = "wrap"
                            break
                    elif content:
                        ended = "wrap"
                        break
                line.append([i, x, a.width])
                x += a.width
                content = True
                gaps += a.gap
                if a.brk:
                    last_break = len(line) - 1
                    unfilled = limit - x + a.gap
                    if a.gap or self.ends_east_asian(a):
                        at_break = (limit - x + a.gap, gaps - a.gap)
                    else:
                        at_break = None
                i += 1
            if ended == "narrow":  # a word wider than the room beside an object goes on after it, or below
                if not free_parts and not follows:
                    return None
                lines.append((line, start, start, "wrap", 0, limit, follows))
                continue
            if ended != "wrap":
                free_parts = []
            if pending is not None:
                x = settle(pending, line, x)
            # Spaces at the end of a line hang past the edge.
            k = len(line)
            while k > 0 and atoms[line[k - 1][0]].kind in ("s", "br"):
                k -= 1
            content_end = line[k - 1][1] + line[k - 1][2] - atoms[line[k - 1][0]].gap if k > 0 else start
            lines.append((line, start, content_end, ended, k, limit, follows))
            if i >= n:
                # A paragraph that ends in a page break keeps its mark on the page it leaves
                # (Word 2013 and later); earlier versions start the next page with an empty line.
                if (ended in ("page", "column") and self.doc.compat < 15) or ended == "line":
                    lines.append(([], left, left, "end", 0, edge, False))  # a line break at the very end leaves an empty line
                break
            if len(lines) > 20000:
                break
        frags = []
        self.para_counter += 1
        line_rule = pp.get("line_rule", "auto")
        boxes = pp.get("line_boxes") or ()  # (height, baseline from the top) per line, as the source laid them out
        line_value = pp.get("line", 240)
        break_next = False
        for number, (line, start, content_end, ended, visible, limit, follows) in enumerate(lines):
            free = limit - content_end
            if free < -EPS and overflow and visible:
                free += self.hanging(atoms[line[visible - 1][0]])
            last = number == len(lines) - 1
            shift = 0.0
            stretch = 0.0
            widen = 0.0  # what each room next to Latin letters gets, as a share of itself
            first_space = len(line)
            every = by_words = False  # the room after every word or character / between words only
            if jc == "center":
                shift = free / 2
            elif jc == "right":
                shift = free
            elif jc in ("both", "distribute") and (free < -EPS or (free > 0 and (
                    jc == "distribute" or pp.get("justify_last")
                    or (ended in ("wrap", "line") and not last and number not in pp.get("ragged_lines", ()))))):
                # "distribute" fills every line, its last too, by room between the characters. pp "fill_by" "words":
                # by room between the words only, when the line has spaces (Hangul's justified and divided
                # alignments). pp "justify_last": a justified paragraph's last line is filled as well.
                first_space = 0
                for k in range(visible):
                    if atoms[line[k][0]].kind == "tab":
                        first_space = k + 1
                gaps = sum(atoms[e[0]].gap for e in line[first_space:visible - 1])
                if gaps and jc == "both" and not fixed:
                    # That room gives way first, and takes what is left over first, up to twice itself (measured in
                    # Word's PDFs: 1.41 to 5.52 pt at 11 pt, with the characters 11.0 pt apart until it is at an end).
                    widen = min(max(free / gaps, -0.5), 1.0)
                    free -= widen * gaps
                spaces = sum(len(atoms[e[0]].text) for e in line[first_space:visible] if atoms[e[0]].kind == "s")
                by_words = pp.get("fill_by") == "words" and spaces > 0
                every = jc == "distribute" and not by_words
                if every:
                    spaces += sum(1 for e in line[first_space:visible - 1] if atoms[e[0]].kind == "w")
                elif not by_words:
                    # East Asian text has no spaces: the room goes after each of its characters (but the line's last).
                    spaces += sum(1 for e in line[first_space:visible - 1] if self.ends_east_asian(atoms[e[0]]))
                if spaces and abs(free) > EPS:
                    stretch = free / spaces
            reach = None  # how far the line's equations go above and below the baseline
            above = descent = floor = 0.0  # above the baseline: external leading and ascent together
            ops: list = []
            notes = []
            floats = []
            run = None  # the text operation being built: [x, face, size, color, rise, spacing, glyphs, text, end x]
            moved = 0.0
            links = []  # [start, end, height above the baseline, below it, where it goes]
            places = None
            if rtl or any(a.kind == "w" and _RTL_LETTER.search(a.text) for a in (atoms[e[0]] for e in line)):
                places = self.bidi_places(atoms, line, visible, shift, stretch, first_space, box, rtl)
            for k, entry in enumerate(line):
                a = atoms[entry[0]]
                x = entry[1] + shift + moved if places is None else places[k][0][0]
                kind = a.kind
                face = a.face
                if kind == "anchor":
                    floats.append(a.extra)
                    continue
                if a.link and entry[2] > 0:
                    up, down = (a.extra.height, 0.0) if kind == "img" else (face.ascent * a.size + a.rise, face.descent * a.size - a.rise)
                    links.append([x, x + entry[2], up, down, a.link])
                if kind == "img":
                    above = max(above, a.extra.height + face.gap * a.size)
                    if a.extra.kind == "line" and a.extra.chart is None:  # a line whose look isn't known: across its box
                        ops.append(("L", x, -a.extra.height / 2, x + a.extra.width, -a.extra.height / 2, 0.75, None))
                    elif a.extra.kind == "box":
                        ops.append(("I", x, -a.extra.height, a.extra.width, a.extra.height, None))
                    else:
                        ops.extend(self.drawing(a.extra.kind, a.extra.chart, x, -a.extra.height, a.extra.width,
                                                a.extra.height, a.extra.part))
                    run = None
                    # A picture adds its height above the baseline and nothing below; a line is
                    # never lower than a line of text in the picture's own run would be.
                    floor = max(floor, (face.ascent + face.descent + face.gap) * a.size)
                    continue
                if kind == "math":
                    above, descent = max(above, a.extra.up, (face.ascent + face.gap) * a.size), max(descent, a.extra.down, face.descent * a.size)
                    reach = (max(reach[0], a.extra.up), max(reach[1], a.extra.down)) if reach else (a.extra.up, a.extra.down)
                    ops += a.extra.at(x)
                    run = None
                    continue
                # A tab does not make a line taller: Word leaves its font out of the line's height.
                if kind != "tab" and (not a.fmt.vert or len(line) == 1):
                    # Each font brings its leading and ascent as one height above the baseline. A list
                    # number or bullet raises the line that way, but its descent is not counted
                    # (measured: a Calibri dash before Arial text, 0.12 pt above and nothing below).
                    above = max(above, (face.ascent + face.gap) * a.size)
                    if not (number == 0 and entry[0] < len(label) < len(line)):
                        descent = max(descent, face.descent * a.size)
                if kind == "br":
                    continue
                if kind == "tab":
                    run = None
                    leader = entry[3] if len(entry) > 3 else "none"
                    if leader in ("dot", "hyphen", "underscore", "middleDot") and entry[2] > 0:
                        ch = {"dot": ".", "hyphen": "-", "underscore": "_", "middleDot": "·"}[leader]
                        ops.append(("D", x, 0.0, x + entry[2], face, a.size, ch, a.fmt.color))
                    if a.fmt.underline and entry[2] > 0:
                        ops.append(("L", x, -face.underline[0] * a.size, x + entry[2], -face.underline[0] * a.size,
                                    face.underline[1] * a.size, a.fmt.color))
                    continue
                if a.extra is not None and kind == "w":
                    notes.append(a.extra)
                width = entry[2]
                fmt = a.fmt
                if places is not None:
                    run = None
                    for x, glyphs, chars, width in places[k]:
                        ops.append([x, face, a.size, fmt.color, a.rise, fmt.spacing, glyphs, chars, x + width, fmt.scale])
                        for on, (offset, thick) in ((fmt.underline, face.underline), (fmt.strike, face.strike)):
                            if on:
                                ops.append(("L", x, -offset * a.size, x + width, -offset * a.size, thick * a.size, fmt.color))
                    continue
                if isinstance(a.glyphs, Shaped):
                    run = None
                if run is not None and run[1] is face and run[2] == a.size and run[3] == fmt.color and run[4] == a.rise \
                        and run[5] == fmt.spacing and run[9] == fmt.scale and abs(run[8] - x) < 0.005:
                    run[6] += a.glyphs
                    run[7] += a.chars
                    run[8] = x + width - a.gap  # the room after a piece is not in its glyphs' widths
                else:
                    run = [x, face, a.size, fmt.color, a.rise, fmt.spacing, a.glyphs, a.chars, x + width - a.gap, fmt.scale]
                    ops.append(run)
                    if isinstance(a.glyphs, Shaped):
                        run = None
                if fmt.underline or fmt.strike:
                    for on, (offset, thick) in ((fmt.underline, face.underline), (fmt.strike, face.strike)):
                        if on:
                            ops.append(("L", x, -offset * a.size, x + width, -offset * a.size, thick * a.size, fmt.color))
                if stretch and kind == "s" and first_space <= k < visible:
                    moved += stretch * len(a.text)
                    run = None
                elif stretch and kind == "w" and first_space <= k < visible - 1 and (
                        every or (not by_words and self.ends_east_asian(a))):
                    moved += stretch
                    run = None
                if widen and a.gap and first_space <= k < visible - 1:
                    moved += widen * a.gap
                    run = None
                if fmt.device:
                    run = None  # each word at its own place: the font's advances are not the device's
            if above == 0.0 and descent == 0.0:
                above = (mark_face.ascent + mark_face.gap) * mark.size
                descent = mark_face.descent * mark.size
            if floor > above + descent:
                descent = floor - above
            # A line is the font's external leading, its ascent and its descent, in that order
            # from the top; what a line spacing above "single" adds goes below.
            natural = above + descent
            # On a grid a line is so many whole steps high, its letters in the middle; line spacing multiplies that (measured
            # in LibreOffice's pages; the steps and the place of the letters in two of Word's PDFs too)
            grid = self.grid if pp.get("snapToGrid", True) else 0.0
            step = max(math.ceil((natural - 0.01) / grid), 1) * grid if grid else natural
            if line_rule == "exact":
                height = max(line_value, 1) / 20.0
                baseline = height - descent
            elif line_rule == "atLeast":
                height = max(step, line_value / 20.0)
                baseline = above + (height - natural) / 2 if grid else height - descent
            else:
                height = step * max(line_value, 240 if grid else 24) / 240.0
                baseline = above + (step - natural) / 2
            if boxes:
                height, baseline = boxes[min(number, len(boxes) - 1)]
            final = []
            for op in ops:
                if isinstance(op, list):
                    face = op[1]
                    for g, ch in zip(op[6], op[7], strict=False):
                        if g not in face.used:
                            face.used[g] = ch
                    final.append(("T", op[0], baseline - op[4], face, op[2], op[6], op[7], op[3], op[5], op[9]))
                else:
                    final.append(move_op(op, 0.0, baseline))
            final += self.link_areas(links, baseline)
            if number == 0:
                final += [("N", 0.0, 0.0, name) for name in para.anchors]
            frag = LineFrag(height, baseline, final)
            frag.para = self.para_counter
            frag.grid = self.grid
            frag.loose = max(height - step, 0.0) if line_rule == "auto" and not boxes else 0.0
            frag.index = number
            frag.count = len(lines)
            frag.follows = follows
            frag.line = number if not plan else frags[-1].line + (not follows) if frags else 0
            frag.source = (para, box, top_edge, bottom_edge, plan)
            frag.rooms = plan.get(number) if plan else None
            frag.widow = pp.get("widowControl", True)
            frag.keep_lines = pp.get("keepLines", False)
            frag.notes = notes
            frag.floats = tuple(floats)
            frag.reach = reach
            frag.extent = (start + shift, content_end + shift)  # where the content was drawn
            if break_next:
                frag.break_before = break_next
            break_next = ended if ended in ("page", "column") else False
            frag.breaks = bool(break_next) and number + 1 < len(lines)
            frags.append(frag)
        for k, frag in enumerate(frags):
            frag.lines = frags[-1].line + 1
            if frag.follows and not (k + 1 < len(frags) and frags[k + 1].follows):  # the last part of a line: all on one baseline
                first_part = next(j for j in range(k, -1, -1) if not frags[j].follows)
                parts = frags[first_part:k + 1]
                baseline = max(part.baseline for part in parts)
                for part in parts:
                    part.ops = _moved(part.ops, 0.0, baseline - part.baseline)
                    part.height += baseline - part.baseline
                    part.baseline = baseline
                height = max(part.height for part in parts)
                for part in parts:
                    part.height = height
                    if part.follows:
                        part.before, part.unnumbered = -height, True
        frags[0].before, frags[-1].after = pp.get("sp_before", 0.0), pp.get("sp_after", 0.0)
        frags[-1].keep_next = pp.get("keepNext", False)
        frags[0].top_before = pp.get("sp_before_top")
        if pp.get("no_line_numbers"):
            for frag in frags:
                frag.unnumbered = True
        if pp.get("pageBreakBefore"):
            frags[0].break_before = "para"
        elif pp.get("softPageBreak"):  # where the source program started a page (Hangul documents)
            frags[0].break_before = "soft"
        elif pp.get("columnBreakBefore"):
            frags[0].break_before = "column"
        elif pp.get("softColumnBreak"):  # where the source program started a column (Hangul documents)
            frags[0].break_before = "softcolumn"
        if pp.get("borders_wide"):  # borders and shading across the whole width, whatever the indents
            self.decorate(para, frags, 0.0, width, top_edge, bottom_edge)
        else:
            self.decorate(para, frags, min(left, first), edge, top_edge, bottom_edge)
        if break_next:
            frags[-1].section_after = frags[-1].section_after or break_next
        return frags

    @staticmethod
    def link_areas(links: list, baseline: float) -> list:
        """The places of a line that hyperlinks cover: ("U", x, y, width, height, where it goes), one for each stretch."""
        out: list = []
        for x0, x1, up, down, link in sorted(links, key=lambda a: a[0]):
            last = out[-1] if out else None
            if last is not None and last[4] == link and x0 - last[1] < up + down:  # the next word, or a stretched space
                last[1], last[2], last[3] = max(last[1], x1), max(last[2], up), max(last[3], down)
            else:
                out.append([x0, x1, up, down, link])
        return [("U", x0, baseline - up, x1 - x0, up + down, link) for x0, x1, up, down, link in out]

    def decorate(self, para: Paragraph, frags: list, left: float, limit: float, top_edge: bool, bottom_edge: bool) -> None:
        """Paragraph borders and shading (17.3.1.24, 17.3.1.31). A border above takes its space and its
        width above the first line, a border below the same below the last line (measured in Word's
        PDFs: 3.5 pt for a half-point line 3 pt from the text). Between paragraphs with the same
        borders there is no line (`top_edge`, `bottom_edge` are off), or the "between" border."""
        borders = para.pp.get("borders") or {}
        fill = para.pp.get("shd")

        def on(edge: str):
            border = borders.get(edge)
            return border if border and border[0] != "none" else None

        top = on("top") if top_edge else None
        bottom = on("bottom") if bottom_edge else on("between")
        side_left, side_right = on("left"), on("right")
        if not (top or bottom or side_left or side_right or fill):
            return
        wide = {id(b): rules.width(b) for b in (top, bottom, side_left, side_right) if b}
        x0 = left - (side_left[2] + wide[id(side_left)] if side_left else 0.0)
        x1 = limit + (side_right[2] + wide[id(side_right)] if side_right else 0.0)
        # borders that take no room (a Hangul document's lines are placed already): drawn over the lines' edges
        flat = bool(para.pp.get("borders_flat"))
        if top and not flat:
            room = top[2] + wide[id(top)]
            first = frags[0]
            first.ops = _moved(first.ops, 0.0, room)
            first.height += room
            first.baseline += room
        if bottom and not flat:
            frags[-1].height += bottom[2] + wide[id(bottom)]
        for frag in frags:
            extra = []
            if fill:
                extra.append(("R", x0, 0.0, x1 - x0, frag.height, fill))
            if side_left:
                x = x0 + wide[id(side_left)] / 2
                extra += rules.draw(side_left, x, 0.0, x, frag.height)
            if side_right:
                x = x1 - wide[id(side_right)] / 2
                extra += rules.draw(side_right, x, 0.0, x, frag.height, -1.0)
            if extra:
                frag.ops = extra + frag.ops
        if top:
            y = wide[id(top)] / 2
            frags[0].ops += rules.draw(top, x0, y, x1, y)
        if bottom:
            y = frags[-1].height - wide[id(bottom)] / 2
            frags[-1].ops += rules.draw(bottom, x0, y, x1, y, -1.0)

    # --- blocks and tables -------------------------------------------------------------------------

    @staticmethod
    def same_frame(a, b) -> bool:
        """Whether two neighbours are paragraphs with the same borders and indents: one frame."""
        if not (isinstance(a, Paragraph) and isinstance(b, Paragraph)):
            return False
        pa, pb = a.pp, b.pp
        return bool(pa.get("borders")) and pa.get("borders") == pb.get("borders") \
            and pa.get("ind_left", 0.0) == pb.get("ind_left", 0.0) and pa.get("ind_right", 0.0) == pb.get("ind_right", 0.0)

    def blocks(self, blocks: list, width: float, cell: bool = False) -> list:
        out: list = []
        previous = None
        for k, block in enumerate(blocks):
            if isinstance(block, Paragraph):
                pp = block.pp
                if pp.get("borders"):
                    frags = self.paragraph(block, width, not (k > 0 and self.same_frame(blocks[k - 1], block)),
                                           not (k + 1 < len(blocks) and self.same_frame(block, blocks[k + 1])))
                else:
                    frags = self.paragraph(block, width)
                frags[0].before, frags[-1].after = spaces(self.doc, blocks, k, cell)
                if previous is not None and pp.get("pStyle") == previous.pp.get("pStyle"):
                    if pp.get("contextualSpacing"):
                        frags[0].before = 0.0
                    if previous.pp.get("contextualSpacing") and out:
                        out[-1].after = 0.0
                if out and previous is not None and not self.doc.add_spacing:
                    # Between two paragraphs the larger of "after" and "before" counts, not their sum.
                    frags[0].before = max(0.0, frags[0].before - out[-1].after)
                if block.section is not None:
                    frags[-1].section_after = block.section
                out.extend(frags)
                previous = block
            elif isinstance(block, Table):
                out.extend(self.table(block, width))
                previous = None
        return out

    def beside(self, frags: list, i: int, y: float, x: float, near: Beside) -> float:
        """Breaks the lines from line i on again where floating objects leave it less room, or more, than it was made for.
        Gives where the line goes: y, or below what leaves it none."""
        for _turn in range(200):
            f = frags[i]
            para, width, top_edge, bottom_edge, plan = f.source
            rooms = near.rooms(y, y + f.height, x, width)
            if rooms == [(0.0, width)]:
                rooms = None
            if rooms == f.rooms:
                break
            made = None
            if rooms != []:
                plan = {k: v for k, v in (plan or {}).items() if k < f.index}
                if rooms:
                    plan[f.index] = rooms
                self.grid = f.grid
                made = self.paragraph(para, width, top_edge, bottom_edge, plan)
                self.grid = 0.0
            if made is None:  # no room for a word here
                further = near.below(y, y + f.height)
                if further <= y:
                    break
                y = further
                continue
            last = frags[i + f.count - f.index - 1]
            for frag in made:
                frag.para = f.para
            if f.index == 0:
                made[0].before, made[0].break_before = f.before, f.break_before
            made[-1].after, made[-1].keep_next, made[-1].section_after = last.after, last.keep_next, last.section_after
            frags[i:i + f.count - f.index] = made[f.index:]
            for k in range(i - f.index, i):  # these stay as they were made, of a paragraph that now has other lines
                frags[k] = copy.copy(frags[k])
                frags[k].count, frags[k].lines = made[0].count, made[0].lines
        return y

    def body(self, blocks: list, section: Section) -> list:
        """The lines and rows of a section."""
        blocks = self.beside_tables(blocks, section)
        self.grid = section.grid_pitch
        frags = self.blocks(blocks, self.columns_of(section)[0][1])
        self.grid = 0.0
        return frags

    def leaves_one(self, frags: list, i: int) -> bool:
        """Whether the lines from line i on, made for the room beside an object, come to a single one at the whole width: the
        next page then begins with a paragraph's last line."""
        f = frags[i]
        if not (isinstance(f, LineFrag) and f.index and f.widow and f.source is not None and f.source[4]):
            return False
        para, width, top_edge, bottom_edge, plan = f.source
        made = self.paragraph(para, width, top_edge, bottom_edge, {k: v for k, v in plan.items() if k < f.index})
        return made is not None and made[0].lines - f.line < 2

    def flow(self, blocks: list, width: float, page: tuple | None = None, cell: bool = False) -> list:
        """The lines and rows of blocks that stand by themselves, in a cell or a page's header, text beside floating objects
        broken to the room it has. `page`: (section, how far down the page they begin) for objects placed against the page."""
        frags = self.blocks(blocks, width, cell)
        if not any(isinstance(f, LineFrag) and f.floats for f in frags):
            return frags
        section, top = page or (Section(), 0.0)
        near, y, i, left = Beside(self.doc), 0.0, 0, section.left if page else 0.0
        while i < len(frags):
            f = frags[i]
            y += f.before
            if isinstance(f, LineFrag) and f.source is not None:
                if f.index == 0:
                    for fl in (fl for line in frags[i:i + f.count] for fl in line.floats):
                        if fl.wrap != "none" and not fl.behind and fl.kind != "line" and (
                                page or fl.v_rel in ("paragraph", "line") and fl.h_rel in ("column", "character")):
                            box = self.float_box(fl, section, top + y, top + y, self.float_height(fl, section), (left, width))
                            box = self.capital(fl, f, box)
                            near.add(fl, (box[0], box[1] - top, *box[2:]))
                if near.zones and not f.follows:
                    at = self.beside(frags, i, y, left, near)
                    f = frags[i]
                    f.pushed = at - y
                    f.before += f.pushed
                    y = at
            y += f.height + f.after
            i += 1
        if cell and near.zones:  # it is as high as what stands in it
            frags[-1].after += max(max(zone[3] for zone in near.zones) - y, 0.0)
        return frags

    @staticmethod
    def stack_height_of(frags: list) -> float:
        return RowFrag.stack_height(frags)

    @staticmethod
    def merged_rows(table: Table, r: int, x: float, before: float) -> int:
        """How many rows a cell merged down from row r spans: it and the continuing cells below it that start
        at the same place in the grid."""
        count = 1
        for row in table.rows[r + 1:]:
            cx = row.before
            found = False
            for cell in row.cells:
                if abs(cx - x) < 0.5 and cell.vmerge == "continue":
                    found = True
                    break
                cx += cell.width
            if not found:
                break
            count += 1
        return count

    def turned_cell(self, cell, row, margins: dict) -> LineFrag:
        """The place of a cell's turned text in its row: a row whose height is not given makes room for the longest line."""
        frags = self.blocks(cell.blocks, 2000.0, True)
        longest = max((f.extent[1] - f.extent[0] for f in frags if isinstance(f, LineFrag)), default=0.0)
        if row.height:  # the text breaks into lines as long as the row is high
            longest = min(longest, max(row.height - margins["top"] - margins["bottom"], 0.0))
        out = LineFrag(longest, 0.0, [])
        out.notes = [n for f in frags for n in f.notes]
        return out

    def turned_text(self, cell, across: float, along: float) -> list:
        """The operations of a cell's text whose lines run up or down the page, in a box `across` wide and `along` high."""
        if along < 1.0:
            return []
        frags = self.blocks(cell.blocks, along, True)
        spare = across - RowFrag.stack_height(frags)
        y = max(spare, 0.0) / 2 if cell.valign == "center" else max(spare, 0.0) if cell.valign == "bottom" else 0.0
        ops: list = [("X+", 0.0, -1.0, 1.0, 0.0, 0.0, along) if cell.turn == 270 else ("X+", 0.0, 1.0, -1.0, 0.0, across, 0.0)]
        for frag in frags:
            y += frag.before
            frag.emit(ops, 0.0, y)
            y += frag.height + frag.after
        return [*ops, ("X-",)]

    def table(self, table: Table, width: float) -> list:
        rows = []
        merged = []  # (row, cell, rows spanned, height of its content)
        across: list = []  # cells whose text is turned, laid out once the height of their rows is known
        above: tuple = ()  # the lines under the row before
        if self.doc.compat >= 15:
            x0 = table.indent
        else:
            x0 = table.indent - table.margins.get("left", 5.4)
        total = sum(table.grid) or max((sum(c.width for c in r.cells) for r in table.rows), default=0.0)
        if table.align == "center":
            x0 = (width - total) / 2
        elif (table.align == "right") != table.rtl:
            x0 = width - total - (x0 if table.rtl else 0.0)
        # a right-to-left table that ends at the left edge: its indent counts from there
        count = len(table.rows)
        leads = True
        for r, row in enumerate(table.rows):
            cells = []
            cx = row.before
            for c, cell in enumerate(row.cells):
                margins = {**table.margins, **cell.margins}
                inner = max(cell.width - margins["left"] - margins["right"], 4.0)
                if cell.vmerge == "continue":
                    frags = []
                elif cell.turn:
                    frags = [self.turned_cell(cell, row, margins)]
                    across.append((r, c, frags[0], cell, inner, margins))
                else:
                    grid, self.grid = self.grid, self.grid if self.doc.grid_in_tables else 0.0
                    frags = self.flow(cell.blocks, inner, cell=True)
                    self.grid = grid
                    if cell.hide_mark and isinstance(cell.blocks[-1], Paragraph) and not cell.blocks[-1].items \
                            and cell.blocks[-1].label is None:
                        frags[-1].height = frags[-1].before = frags[-1].after = 0.0
                borders = {}
                for edge in ("top", "bottom", "left", "right"):
                    outer = (edge == "top" and r == 0) or (edge == "bottom" and r == count - 1) \
                        or (edge == "left" and c == 0) or (edge == "right" and c == len(row.cells) - 1)
                    inherited = table.borders.get(edge if outer else ("insideH" if edge in ("top", "bottom") else "insideV"))
                    borders[edge] = cell.borders.get(edge, inherited)
                if cell.vmerge == "continue":
                    borders["top"] = None
                if cell.vmerge and r + 1 < count:
                    below = table.rows[r + 1].cells
                    if c < len(below) and below[c].vmerge == "continue":
                        borders["bottom"] = None
                cells.append((cx, cell.width, frags, cell, borders, margins))
                cx += cell.width
            spans = {}
            for c, (cx_c, _w, frags, cell, _b, margins) in enumerate(cells):
                if cell.vmerge == "restart":
                    count_down = self.merged_rows(table, r, cx_c, row.before)
                    if count_down > 1:
                        spans[c] = 0.0
                        merged.append((r, c, count_down, self.stack_height_of(frags) + margins["top"] + margins["bottom"]))
            if table.rtl:
                cells = [(total - cx_c - w, w, frags, cell, {**b, "left": b["right"], "right": b["left"]},
                          {**m, "left": m["right"], "right": m["left"]}) for cx_c, w, frags, cell, b, m in cells]
            frag = RowFrag(x0, cells, row.height, row.exact, row.cant_split, spans, above)
            frag.foot = table.borders.get("bottom")
            above = tuple((c[0], c[0] + c[1], rules.width(c[4]["bottom"])) for c in cells if c[4].get("bottom") and c[4]["bottom"][0] != "none")
            first = row.cells[0].blocks[0] if row.cells and row.cells[0].blocks else None
            frag.keep_next = isinstance(first, Paragraph) and bool(first.pp.get("keepNext"))
            leads = leads and row.header
            if leads and r + 1 < count:  # the header rows stay together, and with the row they head
                frag.keep_next = True
            rows.append(frag)
        if rows:  # the line that closes the table takes its width too
            rows[-1].after = max((line[2] for line in above), default=0.0)
        # A merged cell's text that is taller than the rows it spans makes the last of them taller (Word's way).
        for r, c, n, need in merged:
            group = rows[r:r + n]
            have = sum(f.height for f in group)
            if need + group[0].top_width > have + EPS and not group[-1].exact:
                group[-1].height += need + group[0].top_width - have
            rows[r].spans[c] = sum(f.height for f in group)
        for r, c, frag, cell, inner, margins in across:
            frag.height = max((rows[r].spans.get(c) or rows[r].height) - margins["top"] - margins["bottom"] - rows[r].top_width, 0.0)
            frag.ops = self.turned_text(cell, inner, frag.height)
        # Header rows are the rows from the top that are marked so; they come again at the top
        # of every page the table continues on.
        lead = 0
        while lead < count and table.rows[lead].header:
            lead += 1
        if 0 < lead < count and sum(f.height for f in rows[:lead]) < 216:
            for frag in rows[lead:]:
                frag.headers = rows[:lead]
        return rows

    # --- pages -------------------------------------------------------------------------------------

    @staticmethod
    def may_break_before(frags: list, i: int) -> bool:
        f = frags[i]
        if f.break_before:
            return True
        if f.index > 0:
            if f.keep_lines or f.follows:
                return False
            if f.widow:
                return 2 <= f.line <= f.lines - 2
            return True
        return not frags[i - 1].keep_next

    @staticmethod
    def name_place(frags: list, name: str) -> None:
        """Marks where these lines start, for links to them."""
        if frags and isinstance(frags[0], LineFrag):
            frags[0].ops.append(("N", 0.0, 0.0, name))

    def note_frags(self, note_id, width: float) -> list:
        found = self.note_cache.get(note_id)
        if found is None:
            found = self.note_cache[note_id] = self.blocks(self.doc.footnotes.get(note_id, []), width)
            self.name_place(found, f"{NOTE_PLACE}{note_id}")
        return found

    def fresh_notes(self, f, seen, width: float) -> tuple[list, float]:
        """The footnotes this line or row brings to a page that has those of `seen` already, and the room they take."""
        fresh = [note for note in f.notes if note not in seen]
        extra = sum(RowFrag.stack_height(self.note_frags(note, width)) for note in fresh)
        if fresh and not seen:
            extra += RowFrag.stack_height(self.note_rule(width))
        return fresh, extra

    def cut_notes(self, fresh: list, seen, width: float, room: float) -> tuple[list, float] | None:
        """As much of a line's footnotes as there is room for, the rest to go on at the foot of the next page; None when
        not even the beginning of the first one fits."""
        out: list = []
        used = 0.0 if seen else RowFrag.stack_height(self.note_rule(width))
        for k, note in enumerate(fresh):
            frags = self.note_frags(note, width)
            count, y, high = 0, 0.0, 0.0
            for j, frag in enumerate(frags):
                if j and self.may_break_before(frags, j):
                    count, high = j, y - frags[j - 1].after
                y += frag.before + frag.height
                if used + y > room + EPS:
                    break
                y += frag.after
            else:
                out.append(note)
                used += y
                continue
            if not count:
                return None
            return [*out, Cut(note, count), *(Cut(later, 0) for later in fresh[k + 1:])], used + high
        return out, used

    def margin_blocks(self, section: Section, which: str, first_of_section: bool, number: int) -> list | None:
        group = section.headers if which == "header" else section.footers
        if section.title_page and first_of_section:
            return group.get("first")
        if self.doc.even_and_odd and number % 2 == 0:
            return group.get("even")
        return group.get("default")

    def run(self) -> list:
        doc = self.doc
        sections = [b.section for b in doc.blocks if isinstance(b, Paragraph) and b.section is not None]
        sections.append(doc.final_section)
        # The body is laid out section by section, since the text width belongs to the section.
        frags = []
        start = 0
        index = 0
        for k, block in enumerate(doc.blocks):
            if isinstance(block, Paragraph) and block.section is not None:
                s = sections[index]
                part = self.body(doc.blocks[start:k + 1], s)
                self.join_sections(frags, part)
                frags.extend(part)
                start = k + 1
                index += 1
        s = sections[index]
        part = self.body(doc.blocks[start:], s)
        self.join_sections(frags, part)
        frags.extend(part)
        if doc.endnotes:
            # Endnotes follow the document's last line (17.11.4, endnote position "end of document"), after a
            # separator as the footnotes have one.
            s = sections[-1]
            width = s.page_width - s.left - s.right
            sep = self.note_separator()
            rule = LineFrag(sep, sep * 0.6, [("L", 0.0, sep * 0.6, min(144.0, width), sep * 0.6, 0.5, None)])
            rule.para = self.para_counter = self.para_counter + 1
            rule.keep_next = True
            frags.append(rule)
            for k, blocks in enumerate(doc.endnotes):
                note = self.blocks(blocks, width)
                if k < len(doc.endnote_ids):
                    self.name_place(note, f"{ENDNOTE_PLACE}{doc.endnote_ids[k]}")
                frags.extend(note)
        self.laid = pages = self.paginate(frags, sections)
        self.page_count = sum(not page.get("blank") for page in pages)
        out = []
        for page in pages:
            out.append(self.finish(page))
        return out

    def number_notes(self) -> bool:
        """Gives footnotes that begin again on each page their numbers. Whether any of them changed."""
        if not any(page["section"].note_restart == "eachPage" for page in self.laid):
            return False
        labels: dict = {}
        for page in self.laid:
            section = page["section"]
            number = section.note_start
            begun = [note for placed in page["placed"] for note in placed[2]] if section.note_restart == "eachPage" else []
            for note in begun:
                nid = note.note if isinstance(note, Cut) else note
                if nid not in self.doc.own_marks and nid not in labels:
                    labels[nid] = format_number(number, section.note_format)
                    number += 1
        changed = False
        for item in _references(self.doc.blocks):
            label = labels.get(item.data)
            if label is None or label == item.text:
                continue
            first = next(iter(self.doc.footnotes.get(item.data) or ()), None)
            said = next((i for i in first.items if i.kind == "t" and i.text), None) if isinstance(first, Paragraph) else None
            if said is not None and said.text.startswith(item.text):  # the note's own mark, at its start
                said.text = label + said.text[len(item.text):]
            item.text = label
            changed = True
        return changed

    def capital(self, fl: Floating, line: LineFrag, box: tuple) -> tuple:
        """Stands a drop capital on the baseline of the last of its lines (of the text whose first line is given), and gives the
        room text leaves it: those lines."""
        if not fl.cap:
            return box
        own = self.blocks(fl.blocks, 2000.0)
        if own and isinstance(own[0], LineFrag):
            raised = next((i.rp.get("position", 0.0) for i in fl.blocks[0].items if i.kind == "t"), 0.0)
            fl.v_off = line.baseline + (fl.cap - 1) * line.height - own[0].baseline + raised
        return box[0], box[1], box[2], fl.cap * line.height

    def beside_tables(self, blocks: list, section: Section) -> list:
        """Blocks with the narrow tables that float in the text (17.4.57 tblpPr) as objects of the paragraph after them: text goes
        beside them. The others stay in the flow, where a long one breaks across pages."""
        width, out, waiting = self.columns_of(section)[0][1], [], []
        for block in blocks:
            if isinstance(block, Table) and block.floating and block.floating.get("vertAnchor") == "text" and (
                    table := self.floating_table(block, width, (section.page_height - abs(section.top) - abs(section.bottom)) / 2)):
                waiting.append(table)
                continue
            if waiting and isinstance(block, Paragraph):
                again = copy.copy(block)
                again.items = [*(Inline("anchor", "", block.mark_rp, fl) for fl in waiting), *block.items]
                block, waiting = again, []
            elif waiting:
                out, waiting = [*out, *(fl.blocks[0] for fl in waiting)], []
            out.append(block)
        return [*out, *(fl.blocks[0] for fl in waiting)]

    def floating_table(self, table: Table, width: float, most: float) -> Floating | None:
        def far(name: str) -> float:
            try:
                return max(min(int(table.floating.get(name, 0)) / 20.0, 1584.0), -1584.0)
            except ValueError:
                return 0.0

        wide = sum(table.grid)
        if not 0 < wide <= width - self.doc.least_beside - far("leftFromText") - far("rightFromText"):
            return None
        side = table.floating.get("tblpXSpec")
        alone = copy.copy(table)
        alone.indent, alone.align = 0.0, "left"
        made = Floating(wide, 0.0, "table", {"page": "page", "margin": "margin"}.get(table.floating.get("horzAnchor"), "column"),
                        far("tblpX"), side if side in ("left", "center", "right", "inside", "outside") else None, "paragraph", far("tblpY"),
                        None, wrap="square", dist=(far("topFromText"), far("bottomFromText")),
                        apart=(far("leftFromText"), far("rightFromText")), blocks=[alone], insets=(0.0, 0.0, 0.0, 0.0))
        return made if RowFrag.stack_height(self.blocks([alone], wide)) <= most else None

    def join_sections(self, done: list, part: list) -> None:
        """Between two sections, as between two paragraphs, the larger of "after" and "before" counts."""
        if done and part and not self.doc.add_spacing and isinstance(done[-1], LineFrag) and isinstance(part[0], LineFrag):
            part[0].before = max(0.0, part[0].before - done[-1].after)

    def paginate(self, frags: list, sections: list) -> list:
        pages = []
        i, n = 0, len(frags)
        section_index = 0
        section = sections[0]
        number = section.page_start if section.page_start is not None else 1
        first_of_section = True
        natural = False
        overflowed = False  # this page began because the last one was full (not at a break)
        known: dict = {}  # objects placed against the page that text before their paragraph keeps clear of too, and their room
        refused: set = set()  # those whose paragraph went to the next page when it did
        late: set = set()  # those whose place in the text is on the next page, though their paragraph begins on this one
        again = None  # how this page began, for laying it out once more
        heights: dict = {}

        def margin_height(which: str, first: bool, num: int) -> float:
            """How far a page's header or footer reaches from its edge; nothing when it has none."""
            blocks = self.margin_blocks(section, which, first, num)
            if not blocks:
                return 0.0
            distance = section.header if which == "header" else section.footer
            key = (id(blocks), section.page_width - section.left - section.right)
            if key not in heights:
                laid = self.flow(blocks, key[1], (section, section.header) if which == "header" else None)
                heights[key] = RowFrag.stack_height(laid)
                if which == "header" and self.doc.tight_header and laid and isinstance(laid[-1], LineFrag):
                    # Measured in Word's PDFs: the text starts 2.3 pt higher under an empty 8.5 pt line, 0.2 under a 1 pt one
                    mark = self.format(blocks[-1].mark_rp)
                    heights[key] -= laid[-1].height - laid[-1].baseline + self.face_for(mark, "ascii").gap * mark.size
            return distance + heights[key]

        carry: list = []  # the lines of footnotes that go on from the page before
        while i < n or not pages or carry:
            if again is None:
                known, refused, late = {}, set(), set()
            else:
                i, section_index, natural, before_page = again
                frags[:] = before_page
                n = len(frags)
            again = (i, section_index, natural, list(frags)) if self.wraps else None
            width = section.page_width - section.left - section.right
            top = abs(section.top)
            bottom = section.page_height - abs(section.bottom)
            if section.top >= 0:
                top = max(top, margin_height("header", first_of_section, number))
            if section.bottom >= 0:
                bottom = min(bottom, section.page_height - margin_height("footer", first_of_section, number))
            if bottom - top < 36:
                top, bottom = abs(section.top), section.page_height - abs(section.bottom)
            page = {"section": section, "number": number, "first": first_of_section, "placed": [], "top": top,
                    "bottom": bottom, "notes": [], "from": []}  # from: (how many are placed, the section that begins there)
            placed = page["placed"]  # (frag, y, note ids first used here, their height, x from the left margin)
            y = top
            start = i
            # Text columns (17.6.4): the text fills each column from col_top down, then the next one.
            current = section
            cols = self.columns_of(current)
            col = 0
            col_top = top
            col_from = 0  # where in placed this column began
            sec_from = 0  # where in placed the columns in force began on this page
            notes_height = 0.0
            seen: set = set()
            waiting: list = []  # lines of them this page has no room for either
            if carry:
                over = RowFrag.stack_height(self.note_rule(width, True))
                room = bottom - top - over - (frags[i].height if i < n else 0.0)
                fit = 1
                while fit < len(carry) and RowFrag.stack_height(carry[:fit + 1]) <= room:
                    fit += 1
                page["carried"], waiting = carry[:fit], carry[fit:]
                page["carried_height"] = notes_height = over + RowFrag.stack_height(page["carried"])
                seen.add(None)  # no second line above the page's own notes
            near = Beside(self.doc)
            near.zones += known.values()
            met: set = set()  # the floating objects whose room is kept on this page
            restart = False
            next_natural = False
            next_dropped = False
            spilled = overflowed  # the column in use began because the one before was full
            new_section = None
            while i < n:
                f = frags[i]
                if i == start and f.headers and not placed and (
                        y + sum(h.height for h in f.headers) + f.height <= bottom or f.height > bottom - y and not f.exact):
                    for header in f.headers:  # a table that continues: its header rows first
                        placed.append((header, y, [], 0.0, cols[col][0]))
                        y += header.height
                # A "soft" break (where a Hangul document's own layout began a page) is not taken on a page that
                # this layout began early, while little has come onto it: the source's page is already under way
                little = y - col_top < 0.35 * (bottom - col_top)
                soft_skip = spilled and little and (f.break_before == "softcolumn" or f.break_before == "soft" and col == 0)
                if f.break_before and i > start and not soft_skip:
                    if f.break_before in ("column", "softcolumn") and col + 1 < len(cols):
                        col, y, start, col_from, natural = col + 1, col_top, i, len(placed), True
                        spilled = False
                        continue
                    # (a section with numbered lines keeps that space: 15 chapter headings of one of Word's PDFs, where four
                    # documents with the same heading style and no line numbers drop it)
                    next_dropped = (self.doc.compat >= 15 or f.break_before in ("para", "soft", "softcolumn")) \
                        and not section.line_numbers
                    break
                before = f.before if (i > start or not natural) else 0.0
                if self.wraps and isinstance(f, LineFrag) and f.source is not None and not f.follows:
                    at, across = y + (f.top_before if i == start and f.top_before is not None and f.break_before else before), (
                        section.left + cols[col][0], f.source[1])
                    todo = [fl for line in frags[i:i + f.count - f.index] for fl in line.floats if fl.v_rel != "line"] \
                        if f.index == 0 or not placed else []
                    for fl in (*todo, *(fl for fl in f.floats if fl.v_rel == "line")):
                        if fl.wrap == "none" or fl.behind or fl.kind == "line" or id(fl) in met or id(fl) in late:
                            continue
                        met.add(id(fl))
                        if id(fl) in known:
                            continue
                        # below a table or a text frame the paragraph's own space is kept as well
                        kept = before if fl.kind == "table" or fl.frame else 0.0
                        box = self.float_box(fl, new_section or section, at, at, self.float_height(fl, section),
                                             across if len(cols) > 1 else None)
                        zone = near.add(fl, self.capital(fl, f, box), kept)
                        if fl.v_rel not in ("paragraph", "line") and id(fl) not in refused and any(
                                p[1] < zone[3] and p[1] + p[0].height > zone[2] for p in placed):
                            known[id(fl)] = zone
                            restart = True
                    if restart:
                        break
                    f.pushed = 0.0
                    if near.zones or f.rooms is not None:
                        shifted = self.beside(frags, i, at, across[0], near)
                        n, f = len(frags), frags[i]
                        f.pushed = shifted - at
                if i == start and getattr(f, "top_before", None) is not None and f.break_before:
                    before = f.top_before  # the source's own room above its page's first line (Hangul documents)
                fresh, extra = self.fresh_notes(f, seen, width)
                # Above footnotes, the last line of a paragraph needs room for the paragraph's space
                # after as well (measured: two lines moved to the next page with 30 pt left above the
                # separator, 11 pt after); without footnotes the space after may hang over the edge.
                tail = f.after if notes_height + extra > 0 and isinstance(f, LineFrag) else 0.0
                at = y + before + (f.pushed if isinstance(f, LineFrag) else 0.0)
                if isinstance(f, RowFrag):
                    for zone in near.zones:  # a table's row goes below what no text stands beside
                        if zone[4] == "none" and at < zone[3] - EPS and at + f.height > zone[2] + EPS:
                            at = zone[3] + zone[5]
                too_tall = i == start and isinstance(f, RowFrag) and not f.exact and at + f.height > bottom + EPS
                # (five of Word's PDFs of .doc files, 24 to 48 pt lines: only the letters have to fit)
                loose = f.loose if isinstance(f, LineFrag) else 0.0
                ends = at + f.height - loose + tail + notes_height
                if ends + extra > bottom + EPS and fresh and isinstance(f, LineFrag):
                    fresh, extra = self.cut_notes(fresh, seen, width, bottom - ends) or (fresh, extra)
                if ends + extra > bottom + EPS and (i > start or too_tall) and not f.hangs:
                    if f.splittable or too_tall:
                        room = bottom - notes_height - at
                        parts = f.split(room, too_tall)
                        own, taken = self.fresh_notes(parts[0], seen, width) if parts is not None else ([], 0.0)
                        if taken and parts[0].height + taken > room + EPS:  # its notes stand on this page as well
                            parts = f.split(room - taken, too_tall) or parts
                            own, taken = self.fresh_notes(parts[0], seen, width)
                        if parts is not None:
                            frags[i:i + 1] = parts
                            n += 1
                            placed.append((parts[0], at, own, taken, cols[col][0]))
                            seen.update(own)
                            notes_height += taken
                            i += 1
                            if col + 1 < len(cols):
                                col, y, start, col_from, natural = col + 1, col_top, i, len(placed), True
                                spilled = True
                                continue
                            next_natural = True
                            break
                    if i > start:
                        j = i
                        while j > start and (not self.may_break_before(frags, j) or self.leaves_one(frags, j)):
                            j -= 1
                        if j == start:
                            j = i
                        del placed[col_from + j - start:]
                        i = j
                        if col + 1 < len(cols):
                            col, y, start, col_from, natural = col + 1, col_top, i, len(placed), True
                            spilled = True
                            continue
                        next_natural = True
                        break
                placed.append((f, at, fresh, extra, cols[col][0]))
                seen.update(note.note if isinstance(note, Cut) else note for note in fresh)
                notes_height += extra
                y = at + f.height + f.after
                i += 1
                if f.section_after is not None:
                    if f.section_after == "column" and col + 1 < len(cols):
                        col, y, start, col_from, natural = col + 1, col_top, i, len(placed), True
                        spilled = True
                        continue
                    if f.section_after in ("page", "column"):
                        next_dropped = self.doc.compat >= 15
                        break
                    section_index = min(section_index + 1, len(sections) - 1)
                    new_section = sections[section_index]
                    same = (new_section.page_width, new_section.page_height) == (section.page_width, section.page_height)
                    if new_section.kind == "continuous" and same:
                        page["from"].append((len(placed), new_section))
                        if (new_section.left, new_section.right) != (section.left, section.right):
                            self.unsupported["margins that change inside a page"] += 1
                        if len(cols) > 1 or new_section.columns > 1:
                            # the next section starts below the longest column (the columns made even first)
                            y = self.end_columns(placed, sec_from, cols, col_top, y, current.balance)
                            current = new_section
                            cols = self.columns_of(current)
                            col, col_top, start, col_from, sec_from = 0, y, i, len(placed), len(placed)
                        continue
                    break
            if not restart:
                lines = [p[0] for p in placed if isinstance(p[0], LineFrag)]
                there = {id(fl) for line in lines for fl in line.floats}
                gone = set(known) - there  # its paragraph is on the next page now
                refused |= gone
                for key in gone:
                    del known[key]
                begun = {id(fl) for line in frags[i:i + frags[i].count] for fl in line.floats} if (
                    i < n and lines and isinstance(frags[i], LineFrag) and frags[i].index) else set()
                gone |= (met & begun) - there - late
                late |= gone
                restart = bool(gone)
            if restart:
                continue
            again = None
            carry = waiting + [line for entry in placed for note in entry[2] if isinstance(note, Cut)
                               for line in self.note_frags(note.note, width)[note.count:]]
            pages.append(page)
            natural = next_natural or next_dropped
            overflowed = next_natural
            number += 1
            first_of_section = False
            if new_section is not None and not next_natural:
                if new_section is not section:
                    if not (new_section.kind == "continuous" and (new_section.page_width, new_section.page_height)
                            == (section.page_width, section.page_height)):
                        first_of_section = True
                    before, section = section, new_section
                    if section.page_start is not None:
                        number = section.page_start
                    if section.kind in ("evenPage", "oddPage"):  # a left or a right page: an empty one goes before it
                        if section.page_start is None:
                            missing = number % 2 != (section.kind == "oddPage")
                            number += missing
                        else:
                            missing = page["number"] % 2 == number % 2
                        if missing:
                            pages.append({"section": before, "number": page["number"] + 1, "placed": [], "blank": True})
            elif new_section is not None:
                section = new_section
            if len(pages) > MAX_PAGES:
                break
        return pages

    @staticmethod
    def columns_of(section: Section) -> list:
        """[(x from the left margin, width)] of a section's text columns (17.6.4): equal ones with the space
        between them, or each of its own width and space; columns wider than the text are made to fit."""
        width = section.page_width - section.left - section.right
        n = max(1, min(section.columns, 12))
        if n == 1:
            return [(0.0, width)]
        if len(section.column_widths) == n:
            own = [(max(w, 1.0), max(space, 0.0)) for w, space in section.column_widths]
            total = sum(w for w, _ in own) + sum(space for _, space in own[:-1])
            scale = width / total if total > width + EPS else 1.0
            out, x = [], 0.0
            for w, space in own:
                out.append((x, w * scale))
                x += (w + space) * scale
            return out
        space = min(max(section.column_space, 0.0), width / n)
        w = max((width - space * (n - 1)) / n, 1.0)
        return [(k * (w + space), w) for k in range(n)]

    @staticmethod
    def end_columns(placed: list, first: int, cols: list, col_top: float, y: float, balance: bool) -> float:
        """Where the text goes on below columns that end at a continuous section break: below the longest column,
        after the lines are spread over the columns so they come out as even as they can (Word balances columns
        before a continuous break). Column breaks are kept. Returns the y below them."""
        items = placed[first:]
        if len(cols) < 2 or not items:
            return y

        def lowest(entries: list) -> float:
            return max(at + f.height + f.after for f, at, _fresh, _extra, _dx in entries)

        if not balance:
            return max(y, lowest(items))

        def fill(limit: float):
            out, col, at, count = [], 0, col_top, 0
            for k, (f, at0, fresh, extra, _dx) in enumerate(items):
                forced = k > 0 and (f.break_before == "column" or items[k - 1][0].section_after == "column")
                gap = (at0 - col_top) if k == 0 else (0.0 if count == 0 else f.before)
                if forced or (count and at + gap + f.height > col_top + limit + EPS):
                    col, at, count, gap = col + 1, col_top, 0, 0.0
                    if col >= len(cols):
                        return None
                out.append((f, at + gap, fresh, extra, cols[col][0]))
                at += gap + f.height + f.after
                count += 1
            return out

        low = max(f.height for f, *_rest in items)
        high = sum(f.before + f.height + f.after for f, *_rest in items) + (items[0][1] - col_top)
        if fill(high) is None:
            return max(y, lowest(items))
        for _ in range(24):
            mid = (low + high) / 2
            if fill(mid) is None:
                low = mid
            else:
                high = mid
        placed[first:] = fill(high)
        return lowest(placed[first:])

    def frame_width(self, fl: Floating) -> float:
        """How wide a text frame is: without a width of its own as its longest line (on this page: it may be the number)."""
        if fl.width or not fl.frame:
            return fl.width
        lines = max((f.extent[1] - f.extent[0] for f in self.blocks(fl.blocks, 2000.0) if isinstance(f, LineFrag)), default=0.0)
        return lines + 0.01 + max((b.pp.get("ind_left", 0.0) + b.pp.get("ind_right", 0.0) for b in fl.blocks if isinstance(b, Paragraph)),
                                  default=0.0)

    def float_box(self, fl: Floating, section: Section, line_top: float, para_top: float, height: float,
                  column: tuple | None = None) -> tuple:
        """(x, y, width, height) of a floating object on its page (20.4.3.4, 20.4.3.5)."""
        page_width, page_height = section.page_width, section.page_height
        text_width = page_width - section.left - section.right
        top, bottom = abs(section.top), abs(section.bottom)
        width = fl.width or (0.0 if fl.kind == "line" else self.frame_width(fl) if fl.frame else text_width)
        left, across = {"page": (0.0, page_width), "leftMargin": (0.0, section.left), "insideMargin": (0.0, section.left),
                        "rightMargin": (page_width - section.right, section.right),
                        "outsideMargin": (page_width - section.right, section.right)}.get(fl.h_rel, column or (section.left, text_width))
        up, down = {"page": (0.0, page_height), "margin": (top, page_height - top - bottom), "topMargin": (0.0, top),
                    "insideMargin": (0.0, top), "bottomMargin": (page_height - bottom, bottom),
                    "outsideMargin": (page_height - bottom, bottom), "line": (line_top, 0.0)}.get(fl.v_rel, (para_top, 0.0))
        if fl.h_align:
            x = left + {"center": (across - width) / 2, "right": across - width, "outside": across - width,
                        "before": -width - fl.apart[1]}.get(fl.h_align, 0.0)
        else:
            x = left + fl.h_off
        if fl.v_align:
            y = up + {"center": (down - height) / 2, "bottom": down - height, "outside": down - height}.get(fl.v_align, 0.0)
        else:
            y = up + fl.v_off
        return x, y, width, height

    def float_height(self, fl: Floating, section: Section) -> float:
        """A floating object's height: its own, or a text box's or a table's content with its insets."""
        if fl.height or fl.kind not in ("textbox", "table"):
            return fl.height
        left, top, right, bottom = fl.insets
        width = max((self.frame_width(fl) or section.page_width - section.left - section.right) - left - right, 4.0)
        return max(RowFrag.stack_height(self.blocks(fl.blocks, width)) + top + bottom, fl.least)

    def emit_floats(self, frag, section: Section, line_top: float, para_top: float, under: list, over: list,
                    column: tuple | None = None) -> None:
        """Draws the floating objects anchored in a line: behind the text or in front of it. `column`: from where to where
        the text runs, in a cell."""
        for fl in frag.floats:
            out = under if fl.behind else over
            height = fl.height
            if not height and fl.kind in ("textbox", "table"):
                height = self.float_height(fl, section)
            self.section = section
            self.put(out, fl, *self.float_box(fl, section, line_top, para_top, height, column))

    def emit_held(self, row: RowFrag, section: Section, x: float, y: float, under: list, over: list) -> None:
        for line, line_top, para_top, left, width in row.anchors(x, y):
            self.emit_floats(line, section, line_top, para_top, under, over, (left, width))

    def put(self, out: list, fl: Floating, x: float, y: float, width: float, height: float) -> None:
        """Draws an object in its box at (x, y)."""
        if fl.kind in ("textbox", "table"):
            if fl.chart is not None:
                out.extend(shapes.ops(fl.chart, x, y, width, height, self.unsupported))
            if fl.turn:
                out.append(turned(fl.turn, x + width / 2, y + height / 2))
            area = shapes.text_rect(fl.chart, width, height)
            x, y, width, height = x + area[0], y + area[1], area[2] - area[0], area[3] - area[1]
            if fl.text_turn:  # the text's own box lies across the shape's
                out.append(turned(fl.text_turn, x + width / 2, y + height / 2))
                x, y, width, height = x + (width - height) / 2, y + (height - width) / 2, height, width
            left, top, right, bottom = fl.insets
            if fl.text_turn == 90:  # the insets are the shape's sides: its top is where such text's lines begin
                left, top, right, bottom = top, right, bottom, left
            elif fl.text_turn == 270:
                left, top, right, bottom = bottom, left, top, right
            room = max(width - left - right, 4.0)
            if fl.nowrap:
                x += self.unwrapped(fl.blocks, room)
                room += 2000.0
            frags = self.blocks(fl.blocks, room)
            room_across = room
            room, content = height - top - bottom, RowFrag.stack_height(frags)
            y += top + (max(0.0, (room - content) / 2) if fl.valign == "center" else
                        max(0.0, room - content) if fl.valign == "bottom" else 0.0)
            para_top = y
            for inner in frags:
                y += inner.before
                if isinstance(inner, RowFrag):
                    held = list(inner.anchors(x + left, y))
                else:
                    para_top = y if inner.index == 0 else para_top
                    held = [(inner, y, para_top, x + left, room_across)] if inner.floats else []
                for line, line_top, top_of, start, across in held if self.section is not None else ():
                    self.emit_floats(line, self.section, line_top, top_of, out, out, (start, across))
                inner.emit(out, x + left, y)
                y += inner.height + inner.after
            out.extend([("X-",)] * (bool(fl.turn) + bool(fl.text_turn)))
        else:
            # a shape's element says itself how it is turned; anything else is turned here
            turn = fl.turn if not isinstance(fl.chart, shapes.Shape) else 0.0
            if turn:
                out.append(turned(turn, x + width / 2, y + height / 2))
            out.extend(self.drawing(fl.kind, fl.chart, x, y, width, height, fl.part))
            if turn:
                out.append(("X-",))

    @staticmethod
    def unwrapped(blocks: list, room: float) -> float:
        """How far left lines that are 2,000 points wider than their box begin, so that they still start, end or are centred
        where the box has them."""
        para = next((b for b in blocks if isinstance(b, Paragraph) and b.items), None)
        align = (para.pp.get("jc") or "") if para is not None else ""
        if para is not None and para.pp.get("bidi"):
            align = {"left": "right", "right": "left", "end": "left"}.get(align, align if align == "center" else "right")
        return -2000.0 if align in ("right", "end") else -1000.0 if align == "center" else 0.0

    def word_art(self, shape, x: float, y: float, width: float, height: float) -> list:
        """Text stretched over a box (WordArt, watermarks), in the shape's fill; one line, upright letters."""
        from . import pptx

        words, props = shape.words, shape.sp.find(shapes.P + "spPr")
        fill = pptx.fill_of(props, shape.look.colors, shape.look.rels)
        if fill is None or not isinstance(fill, tuple) or fill[0] != "solid" or not words.text.strip() or not width or not height:
            return []
        face = self.fonts.face(words.font or "Arial", words.bold, words.italic)
        size = 100.0
        pieces = self.fonts.line(words.text, face, words.bold, words.italic)
        w = sum(p[3] * size / p[0].upm for p in pieces)
        if not w:
            return []
        above, below = face.ascent * size, face.descent * size
        out = []
        xfrm = props.find(shapes.A + "xfrm")
        rot = int(xfrm.get("rot") or 0) / 60000.0 if xfrm is not None else 0.0
        if rot:
            out.append(turned(rot, x + width / 2, y + height / 2))
        if fill[2] < 0.999:
            out.append(("A+", fill[2]))
        out.append(("X+", width / w, 0.0, 0.0, height / (above + below), x, y))
        at = 0.0
        for own, glyphs, chars, units, _advances in pieces:
            out.append(("T", at, above, own, size, glyphs, chars, fill[1], 0.0, 1.0))
            at += units * size / own.upm
        return out + [("X-",)] + [("Q-",)] * (fill[2] < 0.999) + [("X-",)] * bool(rot)

    def drawing(self, kind: str, what, x: float, y: float, width: float, height: float, part: str | None = None) -> list:
        """The operations of a picture, shape, line, group or chart in a box at (x, y)."""
        if isinstance(what, shapes.Shape) and what.words is not None:
            return self.word_art(what, x, y, width, height)
        if isinstance(what, shapes.Shape):
            return shapes.ops(what, x, y, width, height, self.unsupported)
        if kind == "group":
            out: list = []
            for member in what:
                self.put(out, member, x + member.h_off, y + member.v_off, member.width, member.height)
            return out
        if kind == "line":
            return [("L", x, y, x + width, y + height, 0.75, None)]
        if kind != "chart":
            return [("I", x, y, width, height, part)] if kind == "picture" else []
        ops = [("R", x, y, width, height, "FFFFFF")]
        try:
            with charts.themed(what.colors):
                ops += _moved(charts.draw(what, width, height, self.chart_text), x, y)
        except (ArithmeticError, ValueError, IndexError, OverflowError):
            self.unsupported["chart with values that cannot be drawn"] += 1
        return ops

    def chart_text(self, text: str, style) -> tuple:
        """(width, ascent, descent, emit) of a chart's string; emit(x, baseline) gives its operations."""
        face = self.fonts.face(style.font or "Calibri", style.bold, False)
        size = style.size
        pieces = self.fonts.line(text, face, style.bold)

        def emit(x: float, baseline: float) -> list:
            out = []
            for own, glyphs, chars, units, _advances in pieces:
                out.append(("T", x, baseline, own, size, glyphs, chars, style.color, 0.0, 1.0))
                x += units * size / own.upm
            return out

        return sum(p[3] * size / p[0].upm for p in pieces), face.ascent * size, face.descent * size, emit

    def note_rule(self, width: float, going_on: bool = False) -> list:
        """What stands between the text and the footnotes, laid out: what the document has there (17.11.23: text, or
        the plain line, which is two inches long), else that line in a line of the document's default text. Above a note
        that goes on from the page before (`going_on`) the line is as wide as the text."""
        frags = self.note_cache.get(("separator", width, going_on))
        long = width if going_on else min(144.0, width)
        if frags is None:
            blocks, ruled = self.doc.footnote_separator or ((), None)
            frags = self.blocks(list(blocks), width)
            if not frags:
                height = self.note_separator()
                frags = [LineFrag(height, height * 0.6, [("L", 0.0, height * 0.6, long, height * 0.6, 0.5, None)])]
            elif ruled is not None and ruled < len(frags) and isinstance(frags[ruled], LineFrag):
                line, pp = frags[ruled], blocks[ruled].pp
                x = 0.0 if going_on else pp.get("ind_left", 0.0)
                if pp.get("bidi"):
                    x = max(width - x - long, 0.0)
                line.ops = [*line.ops, ("L", x, line.height * 0.6, min(x + long, width), line.height * 0.6, 0.5, None)]
            self.note_cache["separator", width, going_on] = frags
        return frags

    def note_separator(self) -> float:
        """The room the footnote separator takes: one line of the document's default text."""
        fmt = self.format(self.doc.blocks[0].mark_rp) if self.doc.blocks and isinstance(self.doc.blocks[0], Paragraph) else None
        if fmt is None:
            return 12.0
        face = self.face_for(fmt, "ascii")
        return (face.ascent + face.descent + face.gap) * fmt.size

    def number_lines(self, page: dict, ops: list, x: float) -> None:
        """Line numbers in the margin (17.6.8): the lines of body paragraphs, not of tables."""
        section = page["section"]
        step, distance, restart = section.line_numbers
        if restart == "newPage" or restart == "newSection" and section is not self.numbered_section:
            self.line_number = 0
        self.numbered_section = section
        rp = self.doc.blocks[0].mark_rp if self.doc.blocks and isinstance(self.doc.blocks[0], Paragraph) else {}
        fmt = self.format(self.doc.line_number_rp or rp)
        face = self.face_for(fmt, "ascii")
        for frag, y, _fresh, _extra, dx in page["placed"]:
            if not isinstance(frag, LineFrag) or frag.unnumbered:
                continue
            self.line_number += 1
            if self.line_number % step:
                continue
            text = str(self.line_number)
            units, glyphs, _advances, chars = face.measure(text)
            for g, ch in zip(glyphs, chars, strict=True):
                face.used.setdefault(g, ch)
            width = units * fmt.size / face.upm
            ops.append(("T", x + dx - distance - width, y + frag.baseline, face, fmt.size, glyphs, chars, fmt.color, 0.0, 1.0))

    def finish(self, page: dict) -> dict:
        """The drawing operations of a page: body, footnotes, header and footer."""
        section = page["section"]
        if page.get("blank"):
            return {"width": section.page_width, "height": section.page_height, "ops": []}
        ops: list = []
        x = section.left
        width = section.page_width - section.left - section.right
        note_ids = []
        carried = page.get("carried", [])
        notes_height = page.get("carried_height", 0.0)
        under: list = []
        over: list = []
        para_top = (0, page["top"])
        own = section  # an object placed against the margins keeps to those of its own section, wherever the page's are
        starts = dict(page["from"])
        for k, (frag, y, fresh, extra, dx) in enumerate(page["placed"]):
            own = starts.get(k, own)
            if isinstance(frag, LineFrag):
                if frag.index == 0:
                    para_top = (frag.para, y - frag.pushed)
                if frag.floats:
                    self.emit_floats(frag, own, y, para_top[1] if para_top[0] == frag.para else page["top"], under, over,
                                     (own.left + dx, frag.source[1]) if own.columns > 1 else None)
            else:
                self.emit_held(frag, own, x + dx, y, under, over)
            frag.emit(ops, x + dx, y)
            note_ids.extend(fresh)
            notes_height += extra
        if note_ids or carried:
            y = page["bottom"] - notes_height
            for frags in (self.note_rule(width, bool(carried)), carried, *(
                    self.note_frags(note.note, width)[:note.count] if isinstance(note, Cut) else self.note_frags(note, width)
                    for note in note_ids)):
                for frag in frags:
                    y += frag.before
                    frag.emit(ops, x, y)
                    y += frag.height + frag.after
        if section.line_numbers:
            self.number_lines(page, ops, x)
        self.page_number, self.page_format = page["number"], section.page_format
        for which in ("header", "footer"):
            blocks = self.margin_blocks(section, which, page["first"], page["number"])
            if not blocks:
                continue
            frags = self.flow(blocks, width, (section, section.header) if which == "header" else None)
            height = RowFrag.stack_height(frags)
            y = section.header if which == "header" else section.page_height - section.footer - height
            para_top = y
            for frag in frags:
                y += frag.before
                if isinstance(frag, LineFrag):
                    if frag.index == 0:
                        para_top = y - frag.pushed
                    if frag.floats:
                        self.emit_floats(frag, section, y, para_top, under, over)
                else:
                    self.emit_held(frag, section, x, y, under, over)
                frag.emit(ops, x, y)
                y += frag.height + frag.after
        return {"width": section.page_width, "height": section.page_height, "ops": under + ops + over}


def _references(blocks: list):
    """The footnote references of a document's text and tables."""
    for block in blocks:
        if isinstance(block, Paragraph):
            yield from (item for item in block.items if item.kind == "fn")
        elif isinstance(block, Table):
            for row in block.rows:
                for cell in row.cells:
                    yield from _references(cell.blocks)


def layout(doc: Document, fonts: FontBook | None = None) -> tuple[list, Layout]:
    """Lays the document out. Returns (pages, the layout object with fonts and counts)."""
    engine = Layout(doc, fonts)
    pages = engine.run()
    for _again in range(2):  # other numbers may move a note to another page
        if not engine.number_notes():
            break
        engine = Layout(doc, engine.fonts)
        pages = engine.run()
    return pages, engine
