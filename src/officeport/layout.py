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

import math
import re

import typeport

from .fonts import FontBook
from .model import Document, Floating, Paragraph, Section, Table

EPS = 0.01
SUPER_SCALE = 0.65
SMALL_CAPS = 0.8
_CHUNKS = re.compile(r" +|[^ ]+")
_CASE = re.compile(r"[a-zß-ÿ]+|[^a-zß-ÿ]+")
_DASHES = "-‐‒–—"
MAX_PAGES = 5000


def _east_asian(ch: str) -> bool:
    c = ord(ch)
    return (0x2E80 <= c <= 0x9FFF or 0xAC00 <= c <= 0xD7AF or 0xF900 <= c <= 0xFAFF or 0xFE30 <= c <= 0xFE4F
            or 0xFF00 <= c <= 0xFFEF or c >= 0x20000)


def device_advance(advance: int, size: float, scale: float, upm: int) -> float:
    """The advance of a glyph in text with a character scale or character spacing. Word places
    such text glyph by glyph in device units of 1/600 inch, with the font at a whole number of
    units to the em: 10 points are 83 units, which is 9.96 points (measured in Word's PDFs: the
    words of Times New Roman at 10 points and 103 % are as wide as the font's advances at 9.96
    points say, 0.4 % narrower than at 10). Text without scale and spacing keeps the size asked for."""
    return advance * max(round(size * 600 / 72), 1) * 72 / 600 * scale / upm


def _shifted(ops: list, down: float) -> list:
    """Line operations moved down."""
    out = []
    for op in ops:
        if op[0] == "L":
            out.append(("L", op[1], op[2] + down, op[3], op[4] + down, op[5], op[6]))
        else:
            out.append((op[0], op[1], op[2] + down, *op[3:]))
    return out


def _complex(ch: str) -> bool:
    c = ord(ch)
    return 0x0590 <= c <= 0x08FF or 0xFB1D <= c <= 0xFDFF or 0xFE70 <= c <= 0xFEFF


class Format:
    """What the layout needs of a run's properties, worked out once per distinct set."""

    __slots__ = (
        "bold",
        "caps",
        "color",
        "device",
        "faces",
        "hint_ea",
        "italic",
        "kern",
        "liga",
        "raise_",
        "rp",
        "scale",
        "size",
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


class Atom:
    """An unbreakable piece of a line: a word ("w"), spaces ("s"), a tab, a break ("br") or a picture ("img")."""

    __slots__ = ("advances", "brk", "chars", "extra", "face", "fmt", "glyphs", "kind", "rise", "size", "text", "width")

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


class LineFrag:
    """One line of a paragraph, ready to be placed."""

    __slots__ = (
        "after",
        "baseline",
        "before",
        "break_before",
        "count",
        "floats",
        "height",
        "index",
        "keep_lines",
        "keep_next",
        "notes",
        "ops",
        "para",
        "section_after",
        "unnumbered",
        "widow",
    )
    splittable = False
    headers = ()

    @property
    def hangs(self) -> bool:
        """An empty paragraph that only carries a page or section break never starts a page of its
        own: Word leaves it at the foot of the page it does not fit on."""
        return self.section_after is not None and self.count == 1 and not any(op[0] in "TI" for op in self.ops)

    def __init__(self, height: float, baseline: float, ops: list):
        self.height = height
        self.baseline = baseline
        self.before = 0.0
        self.after = 0.0
        self.ops = ops
        self.para = 0
        self.index = 0
        self.count = 1
        self.widow = True
        self.keep_lines = False
        self.keep_next = False
        self.break_before = False
        self.notes: list = []
        self.floats: tuple = ()  # the floating objects anchored in this line
        self.section_after = None
        self.unnumbered = False

    def emit(self, out: list, x: float, y: float) -> None:
        for op in self.ops:
            kind = op[0]
            if kind == "L":
                out.append(("L", op[1] + x, op[2] + y, op[3] + x, op[4] + y, op[5], op[6]))
            else:
                out.append((kind, op[1] + x, op[2] + y, *op[3:]))


class RowFrag:
    """One table row: cells side by side, each a stack of fragments."""

    __slots__ = (
        "after",
        "before",
        "bottom_edge",
        "break_before",
        "cant_split",
        "cells",
        "count",
        "exact",
        "headers",
        "height",
        "index",
        "keep_lines",
        "keep_next",
        "min_height",
        "notes",
        "para",
        "section_after",
        "top_edge",
        "top_width",
        "widow",
        "x",
    )

    def __init__(self, x: float, cells: list, min_height: float, exact: bool, cant_split: bool):
        self.x = x
        self.cells = cells  # (x offset, width, frags, cell, borders, margins)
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
        self.headers: list = []  # the table's header rows, when this row is not one of them (17.4.50)
        self.notes = [n for c in cells for f in c[2] for n in f.notes]
        # The line above a row takes its width: Word's rows are that much taller (0.5 pt a row
        # in a table with half-point lines).
        self.top_width = max((c[4]["top"][1] for c in cells if c[4].get("top") and c[4]["top"][0] != "none"), default=0.0)
        self.height = self.measure()

    @staticmethod
    def stack_height(frags: list) -> float:
        return sum(f.before + f.height + f.after for f in frags)

    def measure(self) -> float:
        tallest = 0.0
        for _x, _w, frags, _cell, _borders, margins in self.cells:
            tallest = max(tallest, self.stack_height(frags) + margins["top"] + margins["bottom"])
        if self.exact and self.min_height > 0:
            return self.min_height
        return max(tallest, self.min_height) + self.top_width

    hangs = False
    floats = ()

    @property
    def splittable(self) -> bool:
        return not self.cant_split and not self.exact

    def split(self, room: float):
        """The part of the row that fits in `room` and the rest, or None when nothing fits."""
        tops, rests = [], []
        moved = False
        for x, w, frags, cell, borders, margins in self.cells:
            used = margins["top"] + margins["bottom"] + self.top_width
            k = 0
            while k < len(frags) and used + frags[k].before + frags[k].height <= room + EPS:
                used += frags[k].before + frags[k].height + frags[k].after
                k += 1
            if k > 0:
                moved = True
            tops.append((x, w, frags[:k], cell, borders, margins))
            rests.append((x, w, frags[k:], cell, borders, margins))
        if not moved or not any(c[2] for c in rests):
            return None
        top = RowFrag(self.x, tops, 0.0, False, True)
        rest = RowFrag(self.x, rests, 0.0, False, self.cant_split)
        top.height = min(max(top.height, 0.0), room)
        # Word closes the row at the foot of the page and opens it again, with its line, on the next.
        rest.section_after, rest.keep_next = self.section_after, self.keep_next
        rest.headers = self.headers
        return top, rest

    def emit(self, out: list, x: float, y: float) -> None:
        x += self.x
        for cx, w, frags, cell, borders, margins in self.cells:
            if cell.fill:
                out.append(("R", x + cx, y, w, self.height, cell.fill))
        for cx, w, frags, cell, borders, margins in self.cells:
            content = self.stack_height(frags)
            room = self.height - margins["top"] - margins["bottom"] - self.top_width
            offset = self.top_width
            if cell.valign == "center":
                offset += max(0.0, (room - content) / 2)
            elif cell.valign == "bottom":
                offset += max(0.0, room - content)
            cy = y + margins["top"] + offset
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
                out.append(("L", x + x1, y + y1, x + x2, y + y2, border[1], border[3]))


class Layout:
    def __init__(self, doc: Document, fonts: FontBook | None = None):
        self.doc = doc
        self.fonts = fonts or FontBook()
        self.formats: dict[int, Format] = {}
        self.page_number = 1
        self.page_count = 1
        self.para_counter = 0
        self.line_number = 0
        self.pages: list[dict] = []
        self.note_cache: dict = {}
        self.unsupported = doc.unsupported

    # --- fonts and text ----------------------------------------------------------------------------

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
            face = fmt.faces[slot] = self.fonts.face(family, fmt.bold, fmt.italic, slot if slot in ("eastAsia", "cs") else "")
        return face

    def pieces(self, text: str, fmt: Format) -> list:
        """A word cut where the font changes: (text, face)."""
        if text.isascii():
            return [(text, self.face_for(fmt, "ascii"))]
        out: list = []
        for ch in text:
            if ch < "\u0080":
                slot = "ascii"
            elif _east_asian(ch) or (fmt.hint_ea and "‐" <= ch <= "›"):
                slot = "eastAsia"
            elif _complex(ch):
                slot = "cs"
                self.unsupported["complex script characters (no joining, no right-to-left order)"] += 1
            else:
                slot = "hAnsi"
            face = self.face_for(fmt, slot)
            if ch > " " and not face.has(ch):
                other = self.fonts.fallback(ch, fmt.bold, fmt.italic)
                if other is not None:
                    face = other
                else:
                    self.unsupported["characters no installed font has"] += 1
            if out and out[-1][1] is face:
                out[-1][0] += ch
            else:
                out.append([ch, face])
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
        for part, part_size in parts:
            for piece, face in self.pieces(part, fmt):
                units, glyphs, advances, chars = face.measure(piece, fmt.kern, fmt.liga)
                if face.symbol and not piece.isascii():
                    chars = tuple(face.symbol.get(ord(ch) & 0xFF, ch) if "\uf020" <= ch <= "\uf0ff" else ch for ch in chars)
                if fmt.device:
                    width = sum(device_advance(adv, part_size, fmt.scale, face.upm) for adv in advances) + fmt.spacing * len(glyphs)
                else:
                    width = units * part_size / face.upm
                out.append(Atom(kind, piece, width, face, part_size, fmt, glyphs, advances, False, extra, rise, chars))

    @staticmethod
    def part_width(a: Atom, start: int, end: int) -> float:
        """The width of glyphs start..end of a word."""
        fmt = a.fmt
        if fmt.device:
            return sum(device_advance(adv, a.size, fmt.scale, a.face.upm) for adv in a.advances[start:end]) \
                + fmt.spacing * (end - start)
        return sum(a.advances[start:end]) * a.size / a.face.upm

    def atoms(self, para: Paragraph) -> list:
        items = para.items
        if not items:
            return []
        texts = []
        for it in items:
            if it.kind == "page":
                it.text = str(self.page_number)
            elif it.kind == "pages":
                it.text = str(self.page_count)
            texts.append(it.text)
        full = "".join(texts)
        raw = typeport.line_breaks(full)
        out: list = []
        pos = 0
        for it in items:
            kind = it.kind
            fmt = self.format(it.rp)
            n = len(it.text)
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
            elif kind == "anchor":
                out.append(Atom("anchor", "", 0.0, self.face_for(fmt, "ascii"), fmt.size, fmt, extra=it.data))
            pos += n
        return out

    @staticmethod
    def may_break(text: str, k: int) -> bool:
        """Whether Word breaks a line after character k where UAX #14 allows it: after spaces and
        dashes, and next to East Asian characters; not after other punctuation inside a word."""
        ch = text[k]
        if ch in " \t\n￼" or ch in _DASHES:
            return True
        return bool(_east_asian(ch) or k + 1 < len(text) and (_east_asian(text[k + 1]) or text[k + 1] == "￼"))

    # --- paragraphs --------------------------------------------------------------------------------

    def tab_stops(self, pp: dict) -> list:
        stops: dict = {}
        for pos, kind, leader in pp.get("tabs", ()):
            if kind == "clear":
                stops.pop(round(pos, 2), None)
            elif kind != "bar":
                stops[round(pos, 2)] = (pos, kind, leader)
        return sorted(stops.values())

    def paragraph(self, para: Paragraph, width: float, top_edge: bool = True, bottom_edge: bool = True) -> list:
        pp = para.pp
        left = pp.get("ind_left", 0.0)
        first = left + pp.get("ind_first", 0.0)
        limit = width - pp.get("ind_right", 0.0)
        if limit - max(left, first) < 18.0:  # indents that leave no room: ignore them
            left = first = 0.0
            limit = max(width, 18.0)
        atoms = self.atoms(para)
        stops = self.tab_stops(pp)
        default_tab = self.doc.default_tab
        hanging = left if first < left else None
        jc = pp.get("jc", "left")
        # A justified line takes one more word when it fits once every space has given up a quarter
        # of its width, in whole device units of 1/600 inch (Word 2013 and later; measured: spaces of
        # 2.5 pt drawn 1.92 pt wide, never less).
        squeeze = jc == "both" and self.doc.compat >= 15
        mark = self.format(para.mark_rp)
        mark_face = self.face_for(mark, "ascii")
        label = []
        if para.label is not None and (para.label.text or para.label.data[0] == "tab"):
            self.word_atoms(para.label.text, self.format(para.label.rp), label)
            suffix, _align = para.label.data
            if suffix == "tab":
                label.append(Atom("tab", "\t", 0.0, mark_face, mark.size, self.format(para.label.rp), brk=False))
            elif suffix == "space":
                self.word_atoms(" ", self.format(para.label.rp), label, "s")
            atoms = label + atoms
        lines = []  # (entries, start x, end of content x, how the line ended)
        i, n = 0, len(atoms)
        while True:
            start = first if not lines else left
            x = start
            line: list = []  # [atom index, x, width]
            last_break = -1
            pending = None  # (stop, kind, first entry, x where the tab began, tab entry)
            ended = "end"
            content = False
            give = 0.0  # how much the spaces of a justified line can be squeezed so far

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
                        give += math.floor(a.width / len(a.text) * 600 / 72 / 4 + 1e-6) * 72 / 600 * len(a.text)
                    if a.brk:
                        last_break = len(line) - 1
                    i += 1
                    continue
                if x + a.width - give > limit + EPS:
                    if last_break >= 0 and content:
                        i = line[last_break][0] + 1
                        del line[last_break + 1:]
                        ended = "wrap"
                        break
                    if kind == "w" and len(a.glyphs) > 1:
                        # One word wider than the line: cut it at the last character that fits.
                        room = limit - x
                        used, k = 0.0, 0
                        for adv in a.advances:
                            step = (device_advance(adv, a.size, a.fmt.scale, a.face.upm) if a.fmt.device
                                    else adv * a.size / a.face.upm) + a.fmt.spacing
                            if used + step > room + EPS:
                                break
                            used += step
                            k += 1
                        if k == 0 and not content:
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
                if a.brk:
                    last_break = len(line) - 1
                i += 1
            if pending is not None:
                x = settle(pending, line, x)
            # Spaces at the end of a line hang past the edge.
            k = len(line)
            while k > 0 and atoms[line[k - 1][0]].kind in ("s", "br"):
                k -= 1
            content_end = line[k - 1][1] + line[k - 1][2] if k > 0 else start
            lines.append((line, start, content_end, ended, k))
            if i >= n:
                # A paragraph that ends in a page break keeps its mark on the page it leaves
                # (Word 2013 and later); earlier versions start the next page with an empty line.
                if (ended in ("page", "column") and self.doc.compat < 15) or ended == "line":
                    lines.append(([], left, left, "end", 0))  # a line break at the very end leaves an empty line
                break
            if len(lines) > 20000:
                break
        frags = []
        self.para_counter += 1
        line_rule = pp.get("line_rule", "auto")
        line_value = pp.get("line", 240)
        break_next = False
        for number, (line, start, content_end, ended, visible) in enumerate(lines):
            free = limit - content_end
            last = number == len(lines) - 1
            shift = 0.0
            stretch = 0.0
            first_space = len(line)
            if jc == "center":
                shift = free / 2
            elif jc == "right":
                shift = free
            elif jc == "both" and (free < -EPS or (free > 0 and ended in ("wrap", "line") and not last)):
                first_space = 0
                for k in range(visible):
                    if atoms[line[k][0]].kind == "tab":
                        first_space = k + 1
                spaces = sum(len(atoms[e[0]].text) for e in line[first_space:visible] if atoms[e[0]].kind == "s")
                if spaces:
                    stretch = free / spaces
            above = descent = floor = 0.0  # above the baseline: external leading and ascent together
            ops: list = []
            notes = []
            floats = []
            run = None  # the text operation being built: [x, face, size, color, rise, spacing, glyphs, text, end x]
            moved = 0.0
            for k, entry in enumerate(line):
                a = atoms[entry[0]]
                x = entry[1] + shift + moved
                kind = a.kind
                face = a.face
                if kind == "anchor":
                    floats.append(a.extra)
                    continue
                if kind == "img":
                    above = max(above, a.extra.height + face.gap * a.size)
                    if a.extra.kind == "line":
                        ops.append(("L", x, -a.extra.height / 2, x + a.extra.width, -a.extra.height / 2, 0.75, None))
                    else:
                        ops.append(("I", x, -a.extra.height, a.extra.width, a.extra.height, a.extra.part))
                    run = None
                    # A picture adds its height above the baseline and nothing below; a line is
                    # never lower than a line of text in the picture's own run would be.
                    floor = max(floor, (face.ascent + face.descent + face.gap) * a.size)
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
                        units, glyphs, _advances, _chars = face.measure(ch)
                        # Word spaces leader characters in whole device units of 1/600 inch.
                        step = round(units * a.size / face.upm * 600 / 72) * 72 / 600
                        count = int((entry[2] + EPS) / step) if step > 0 else 0
                        if count > 0:
                            face.used.setdefault(glyphs[0], ch)
                            ops.append(("T", x + entry[2] - count * step, 0.0, face, a.size, glyphs * count, (ch,) * count,
                                        a.fmt.color, step - units * a.size / face.upm, 1.0))
                    if a.fmt.underline and entry[2] > 0:
                        ops.append(("L", x, -face.underline[0] * a.size, x + entry[2], -face.underline[0] * a.size,
                                    face.underline[1] * a.size, a.fmt.color))
                    continue
                if a.extra is not None and kind == "w":
                    notes.append(a.extra)
                width = entry[2]
                fmt = a.fmt
                if run is not None and run[1] is face and run[2] == a.size and run[3] == fmt.color and run[4] == a.rise \
                        and run[5] == fmt.spacing and run[9] == fmt.scale and abs(run[8] - x) < 0.005:
                    run[6] += a.glyphs
                    run[7] += a.chars
                    run[8] = x + width
                else:
                    run = [x, face, a.size, fmt.color, a.rise, fmt.spacing, a.glyphs, a.chars, x + width, fmt.scale]
                    ops.append(run)
                if fmt.underline or fmt.strike:
                    for on, (offset, thick) in ((fmt.underline, face.underline), (fmt.strike, face.strike)):
                        if on:
                            ops.append(("L", x, -offset * a.size, x + width, -offset * a.size, thick * a.size, fmt.color))
                if stretch and kind == "s" and first_space <= k < visible:
                    moved += stretch * len(a.text)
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
            if line_rule == "exact":
                height = max(line_value / 20.0, 1.0)
                baseline = height - descent
            elif line_rule == "atLeast":
                height = max(natural, line_value / 20.0)
                baseline = height - descent
            else:
                height = natural * max(line_value, 24) / 240.0
                baseline = above
            final = []
            for op in ops:
                if isinstance(op, list):
                    face = op[1]
                    for g, ch in zip(op[6], op[7], strict=False):
                        if g not in face.used:
                            face.used[g] = ch
                    final.append(("T", op[0], baseline - op[4], face, op[2], op[6], op[7], op[3], op[5], op[9]))
                elif op[0] == "L":
                    final.append(("L", op[1], op[2] + baseline, op[3], op[4] + baseline, op[5], op[6]))
                else:
                    final.append((op[0], op[1], op[2] + baseline, *op[3:]))
            frag = LineFrag(height, baseline, final)
            frag.para = self.para_counter
            frag.index = number
            frag.count = len(lines)
            frag.widow = pp.get("widowControl", True)
            frag.keep_lines = pp.get("keepLines", False)
            frag.notes = notes
            frag.floats = tuple(floats)
            if break_next:
                frag.break_before = True
            break_next = ended in ("page", "column")
            frags.append(frag)
        frags[0].before = 14.0 if pp.get("auto_before") else pp.get("sp_before", 0.0)
        frags[-1].after = 14.0 if pp.get("auto_after") else pp.get("sp_after", 0.0)
        frags[-1].keep_next = pp.get("keepNext", False)
        if pp.get("no_line_numbers"):
            for frag in frags:
                frag.unnumbered = True
        if pp.get("pageBreakBefore"):
            frags[0].break_before = "para"
        self.decorate(para, frags, min(left, first), limit, top_edge, bottom_edge)
        if break_next:
            frags[-1].section_after = frags[-1].section_after or "page"
        return frags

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
        x0 = left - (side_left[2] + side_left[1] if side_left else 0.0)
        x1 = limit + (side_right[2] + side_right[1] if side_right else 0.0)
        if top:
            room = top[2] + top[1]
            first = frags[0]
            first.ops = _shifted(first.ops, room)
            first.height += room
            first.baseline += room
        if bottom:
            frags[-1].height += bottom[2] + bottom[1]
        for frag in frags:
            extra = []
            if fill:
                extra.append(("R", x0, 0.0, x1 - x0, frag.height, fill))
            if side_left:
                extra.append(("L", x0 + side_left[1] / 2, 0.0, x0 + side_left[1] / 2, frag.height, side_left[1], side_left[3]))
            if side_right:
                extra.append(("L", x1 - side_right[1] / 2, 0.0, x1 - side_right[1] / 2, frag.height, side_right[1], side_right[3]))
            if extra:
                frag.ops = extra + frag.ops
        if top:
            frags[0].ops.append(("L", x0, top[1] / 2, x1, top[1] / 2, top[1], top[3]))
        if bottom:
            y = frags[-1].height - bottom[1] / 2
            frags[-1].ops.append(("L", x0, y, x1, y, bottom[1], bottom[3]))

    # --- blocks and tables -------------------------------------------------------------------------

    @staticmethod
    def same_frame(a, b) -> bool:
        """Whether two neighbours are paragraphs with the same borders and indents: one frame."""
        if not (isinstance(a, Paragraph) and isinstance(b, Paragraph)):
            return False
        pa, pb = a.pp, b.pp
        return bool(pa.get("borders")) and pa.get("borders") == pb.get("borders") \
            and pa.get("ind_left", 0.0) == pb.get("ind_left", 0.0) and pa.get("ind_right", 0.0) == pb.get("ind_right", 0.0)

    def blocks(self, blocks: list, width: float) -> list:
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

    def table(self, table: Table, width: float) -> list:
        rows = []
        if self.doc.compat >= 15:
            x0 = table.indent
        else:
            x0 = table.indent - table.margins.get("left", 5.4)
        total = sum(table.grid) or max((sum(c.width for c in r.cells) for r in table.rows), default=0.0)
        if table.align == "center":
            x0 = (width - total) / 2
        elif table.align == "right":
            x0 = width - total
        count = len(table.rows)
        for r, row in enumerate(table.rows):
            cells = []
            cx = row.before
            for c, cell in enumerate(row.cells):
                margins = {**table.margins, **cell.margins}
                inner = max(cell.width - margins["left"] - margins["right"], 4.0)
                frags = [] if cell.vmerge == "continue" else self.blocks(cell.blocks, inner)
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
            frag = RowFrag(x0, cells, row.height, row.exact, row.cant_split)
            first = row.cells[0].blocks[0] if row.cells and row.cells[0].blocks else None
            frag.keep_next = isinstance(first, Paragraph) and bool(first.pp.get("keepNext"))
            if row.header and r == 0 and count > 1:
                frag.keep_next = True
            rows.append(frag)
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
            if f.keep_lines:
                return False
            if f.widow:
                return 2 <= f.index <= f.count - 2
            return True
        return not frags[i - 1].keep_next

    def note_frags(self, note_id, width: float) -> list:
        found = self.note_cache.get(note_id)
        if found is None:
            found = self.note_cache[note_id] = self.blocks(self.doc.footnotes.get(note_id, []), width)
        return found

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
                part = self.blocks(doc.blocks[start:k + 1], s.page_width - s.left - s.right)
                self.join_sections(frags, part)
                frags.extend(part)
                start = k + 1
                index += 1
        s = sections[index]
        part = self.blocks(doc.blocks[start:], s.page_width - s.left - s.right)
        self.join_sections(frags, part)
        frags.extend(part)
        pages = self.paginate(frags, sections)
        self.page_count = len(pages)
        out = []
        for page in pages:
            out.append(self.finish(page))
        return out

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
        heights: dict = {}

        def margin_height(which: str, first: bool, num: int) -> float:
            blocks = self.margin_blocks(section, which, first, num)
            if not blocks:
                return 0.0
            key = (id(blocks), section.page_width - section.left - section.right)
            if key not in heights:
                heights[key] = RowFrag.stack_height(self.blocks(blocks, key[1]))
            return heights[key]

        while i < n or not pages:
            width = section.page_width - section.left - section.right
            top = abs(section.top)
            bottom = section.page_height - abs(section.bottom)
            if section.top >= 0:
                top = max(top, section.header + margin_height("header", first_of_section, number))
            if section.bottom >= 0:
                bottom = min(bottom, section.page_height - section.footer - margin_height("footer", first_of_section, number))
            if bottom - top < 36:
                top, bottom = abs(section.top), section.page_height - abs(section.bottom)
            page = {"section": section, "number": number, "first": first_of_section, "placed": [], "top": top,
                    "bottom": bottom, "notes": []}
            placed = page["placed"]  # (frag, y, note ids first used here, their height)
            y = top
            start = i
            notes_height = 0.0
            seen: set = set()
            zones: list = []  # (top, bottom) that text keeps clear of on this page
            para_top = (0, top)
            next_natural = False
            next_dropped = False
            new_section = None
            while i < n:
                f = frags[i]
                if i == start and f.headers and not placed and y + sum(h.height for h in f.headers) + f.height <= bottom:
                    for header in f.headers:  # a table that continues: its header rows first
                        placed.append((header, y, [], 0.0))
                        y += header.height
                if f.break_before and i > start:
                    next_dropped = self.doc.compat >= 15 or f.break_before == "para"
                    break
                before = f.before if (i > start or not natural) else 0.0
                fresh = [note for note in f.notes if note not in seen]
                extra = 0.0
                if fresh:
                    for note in fresh:
                        extra += RowFrag.stack_height(self.note_frags(note, width))
                    if not seen:
                        extra += self.note_separator()
                # Above footnotes, the last line of a paragraph needs room for the paragraph's space
                # after as well (measured: two lines moved to the next page with 30 pt left above the
                # separator, 11 pt after); without footnotes the space after may hang over the edge.
                tail = f.after if notes_height + extra > 0 and isinstance(f, LineFrag) else 0.0
                at = y + before
                for zone_top, zone_bottom in zones:
                    if at < zone_bottom - EPS and at + f.height > zone_top + EPS:
                        at = zone_bottom
                if at + f.height + tail + notes_height + extra > bottom + EPS and i > start and not f.hangs:
                    if f.splittable:
                        parts = f.split(bottom - notes_height - at)
                        if parts is not None:
                            frags[i:i + 1] = parts
                            n += 1
                            placed.append((parts[0], at, [], 0.0))
                            i += 1
                            next_natural = True
                            break
                    j = i
                    while j > start and not self.may_break_before(frags, j):
                        j -= 1
                    if j == start:
                        j = i
                    del placed[j - start:]
                    i = j
                    next_natural = True
                    break
                placed.append((f, at, fresh, extra))
                seen.update(fresh)
                notes_height += extra
                y = at + f.height + f.after
                i += 1
                if f.floats:
                    if f.index == 0:
                        para_top = (f.para, at)
                    for fl in f.floats:
                        if fl.wrap == "none" or fl.behind or fl.kind == "line":
                            continue
                        if fl.width < width / 2:
                            self.unsupported["text beside a floating object"] += 1
                            continue
                        _x, top_edge, _w, height = self.float_box(fl, section, at, para_top[1] if para_top[0] == f.para else top,
                                                                  fl.height)
                        zones.append((top_edge - fl.dist[0], top_edge + height + fl.dist[1]))
                elif f.index == 0 and isinstance(f, LineFrag):
                    para_top = (f.para, at)
                if f.section_after is not None:
                    if f.section_after == "page":
                        next_dropped = self.doc.compat >= 15
                        break
                    section_index = min(section_index + 1, len(sections) - 1)
                    new_section = sections[section_index]
                    same = (new_section.page_width, new_section.page_height) == (section.page_width, section.page_height)
                    if new_section.kind == "continuous" and same:
                        if (new_section.left, new_section.right) != (section.left, section.right):
                            self.unsupported["margins that change inside a page"] += 1
                        continue
                    break
            pages.append(page)
            natural = next_natural or next_dropped
            number += 1
            first_of_section = False
            if new_section is not None and not next_natural:
                if new_section is not section:
                    if new_section.kind in ("evenPage", "oddPage"):
                        self.unsupported["even and odd page section breaks"] += 1
                    if not (new_section.kind == "continuous" and (new_section.page_width, new_section.page_height)
                            == (section.page_width, section.page_height)):
                        first_of_section = True
                    section = new_section
                    if section.page_start is not None:
                        number = section.page_start
            elif new_section is not None:
                section = new_section
            if len(pages) > MAX_PAGES:
                break
        return pages

    @staticmethod
    def float_box(fl: Floating, section: Section, line_top: float, para_top: float, height: float) -> tuple:
        """(x, y, width, height) of a floating object on its page (20.4.3.4, 20.4.3.5)."""
        page_width, page_height = section.page_width, section.page_height
        text_width = page_width - section.left - section.right
        top, bottom = abs(section.top), abs(section.bottom)
        width = fl.width or text_width
        left, across = {"page": (0.0, page_width), "leftMargin": (0.0, section.left), "insideMargin": (0.0, section.left),
                        "rightMargin": (page_width - section.right, section.right),
                        "outsideMargin": (page_width - section.right, section.right)}.get(fl.h_rel, (section.left, text_width))
        up, down = {"page": (0.0, page_height), "margin": (top, page_height - top - bottom), "topMargin": (0.0, top),
                    "insideMargin": (0.0, top), "bottomMargin": (page_height - bottom, bottom),
                    "outsideMargin": (page_height - bottom, bottom), "line": (line_top, 0.0)}.get(fl.v_rel, (para_top, 0.0))
        if fl.h_align:
            x = left + {"center": (across - width) / 2, "right": across - width, "outside": across - width}.get(fl.h_align, 0.0)
        else:
            x = left + fl.h_off
        if fl.v_align:
            y = up + {"center": (down - height) / 2, "bottom": down - height, "outside": down - height}.get(fl.v_align, 0.0)
        else:
            y = up + fl.v_off
        return x, y, width, height

    def emit_floats(self, frag, section: Section, line_top: float, para_top: float, under: list, over: list) -> None:
        """Draws the floating objects anchored in a line: behind the text or in front of it."""
        for fl in frag.floats:
            out = under if fl.behind else over
            if fl.kind == "textbox":
                left, top, right, bottom = fl.insets
                frags = self.blocks(fl.blocks, max((fl.width or section.page_width - section.left - section.right) - left - right, 4.0))
                content = RowFrag.stack_height(frags)
                x, y, _width, height = self.float_box(fl, section, line_top, para_top, fl.height or content + top + bottom)
                room = height - top - bottom
                y += top + (max(0.0, (room - content) / 2) if fl.valign == "center" else
                            max(0.0, room - content) if fl.valign == "bottom" else 0.0)
                for inner in frags:
                    y += inner.before
                    inner.emit(out, x + left, y)
                    y += inner.height + inner.after
                continue
            x, y, width, height = self.float_box(fl, section, line_top, para_top, fl.height)
            if fl.kind == "picture":
                out.append(("I", x, y, width, height, fl.part))
            elif fl.kind == "line":
                out.append(("L", x, y, x + width, y + height, 0.75, None))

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
        if restart == "newPage":
            self.line_number = 0
        rp = self.doc.blocks[0].mark_rp if self.doc.blocks and isinstance(self.doc.blocks[0], Paragraph) else {}
        fmt = self.format(self.doc.line_number_rp or rp)
        face = self.face_for(fmt, "ascii")
        for frag, y, _fresh, _extra in page["placed"]:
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
            ops.append(("T", x - distance - width, y + frag.baseline, face, fmt.size, glyphs, chars, fmt.color, 0.0, 1.0))

    def finish(self, page: dict) -> dict:
        """The drawing operations of a page: body, footnotes, header and footer."""
        section = page["section"]
        ops: list = []
        x = section.left
        width = section.page_width - section.left - section.right
        note_ids = []
        notes_height = 0.0
        under: list = []
        over: list = []
        para_top = (0, page["top"])
        for frag, y, fresh, extra in page["placed"]:
            if isinstance(frag, LineFrag):
                if frag.index == 0:
                    para_top = (frag.para, y)
                if frag.floats:
                    self.emit_floats(frag, section, y, para_top[1] if para_top[0] == frag.para else page["top"], under, over)
            frag.emit(ops, x, y)
            note_ids.extend(fresh)
            notes_height += extra
        if note_ids:
            y = page["bottom"] - notes_height
            sep = self.note_separator()
            ops.append(("L", x, y + sep * 0.6, x + min(144.0, width), y + sep * 0.6, 0.5, None))
            y += sep
            for note in note_ids:
                for frag in self.note_frags(note, width):
                    y += frag.before
                    frag.emit(ops, x, y)
                    y += frag.height + frag.after
        if section.line_numbers:
            self.number_lines(page, ops, x)
        self.page_number = page["number"]
        for which in ("header", "footer"):
            blocks = self.margin_blocks(section, which, page["first"], page["number"])
            if not blocks:
                continue
            frags = self.blocks(blocks, width)
            height = RowFrag.stack_height(frags)
            y = section.header if which == "header" else section.page_height - section.footer - height
            para_top = y
            for frag in frags:
                y += frag.before
                if isinstance(frag, LineFrag):
                    if frag.index == 0:
                        para_top = y
                    if frag.floats:
                        self.emit_floats(frag, section, y, para_top, under, over)
                frag.emit(ops, x, y)
                y += frag.height + frag.after
        return {"width": section.page_width, "height": section.page_height, "ops": under + ops + over}


def layout(doc: Document, fonts: FontBook | None = None) -> tuple[list, Layout]:
    """Lays the document out. Returns (pages, the layout object with fonts and counts)."""
    engine = Layout(doc, fonts)
    return engine.run(), engine
