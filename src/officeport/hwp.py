"""Reading a Hangul word processor document (HWP 5 .hwp, and .hwpx) into the document model.

Written from Hancom's published HWP 5.0 and OWPML (HWPX) format documents. An HWP 5 file is a compound file
(officeport.cfb): FileHeader says the version and whether the streams are compressed (raw deflate), password
protected or a distribution (copy-protected) document; DocInfo holds the shared tables (fonts by language, character
shapes, paragraph shapes, border fills, tab stops, numbering, bullets, styles, pictures); each BodyText/SectionN
stream holds the paragraphs as records (a 32-bit header: tag, level, size). A paragraph is a PARA_HEADER with its
text (UTF-16, where characters under 32 are controls: one unit, or eight units for inline and extended controls),
its character shape runs, its line segments (where Hancom's own layout put each line) and one CTRL_HEADER per
extended control (section and column definitions, tables, drawing objects and pictures, headers and footers,
footnotes, automatic numbers). An HWPX file is a zip: Contents/header.xml holds the same tables, Contents/section*.xml
the same paragraphs as XML.

Both are read into one set of tables and paragraphs, then into officeport's Word model. The line segments are kept:
each line starts where Hancom started it, at the height and baseline Hancom gave it, and a page or column starts
where Hancom started one (pp "fixed_lines", "line_boxes"), so the pages follow the program's own layout when the
fonts differ. Master pages (HWP 5) are drawn behind each page through the headers; drawn lines, rectangles and
ellipses (groups part by part) with their line and fill. Not read: HWP 3 and earlier, password and distribution
documents (refused with the reason), equations, OLE objects, polygons, arcs and curves, rotation (drawn unrotated),
HWPX master pages.
"""

from __future__ import annotations

import bisect
import os
import re
import struct
import zipfile
import zlib
from pathlib import Path

from .cfb import CompoundFile, is_cfb
from .errors import OfficeportError
from .model import Cell, Document, Floating, Inline, Paragraph, Picture, Row, Section, Table
from .shapes import Shape

MAX_SIZE = 256 << 20
MAX_BLOCKS = 400_000
MAX_DEPTH = 40
MAX_PICTURES = 5000
LANGS = ("hangul", "latin", "hanja", "japanese", "other", "symbol", "user")
_LINE_MM = (0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1.0, 1.5, 2.0, 3.0, 4.0, 5.0)
_LINE_STYLE = {0: "none", 1: "single", 2: "dashed", 3: "dotted", 4: "dotDash", 5: "dotDotDash", 6: "dashed",
               7: "dotted", 8: "double", 9: "double", 10: "double", 11: "triple", 12: "wave", 13: "doubleWave",
               14: "single", 15: "single", 16: "single", 17: "single"}
_XLINE = {"NONE": 0, "SOLID": 1, "DASH": 2, "DOT": 3, "DASH_DOT": 4, "DASH_DOT_DOT": 5, "LONG_DASH": 6,
          "CIRCLE": 7, "DOUBLE_SLIM": 8, "SLIM_THICK": 9, "THICK_SLIM": 10, "SLIM_THICK_SLIM": 11, "WAVE": 12,
          "DOUBLEWAVE": 13, "THICK_3D": 14, "THICK_3D_REVERSAL": 15, "3D": 16, "3D_REVERSAL": 17}
# 4 distributed (배분: every line, its last too, filled by room between the characters), 5 divided (나눔: the same,
# by room between the words)
_ALIGN = {0: "both", 1: "left", 2: "right", 3: "center", 4: "distribute", 5: "distribute"}
_XALIGN = {"JUSTIFY": 0, "LEFT": 1, "RIGHT": 2, "CENTER": 3, "DISTRIBUTE": 4, "DISTRIBUTE_SPACE": 5}
# character controls take one unit of the text, inline and extended controls eight
_CHAR_CTRL = {0, 10, 13, 24, 25, 26, 27, 28, 29, 30, 31}
_INLINE_CTRL = {4, 5, 6, 7, 8, 9, 19, 20}
_NUM_FORMATS = ("digit", "circled", "ROMAN", "roman", "LATIN", "latin", "circledLatin", "circledlatin", "hangul",
                "circledHangul", "jamo", "circledJamo", "hangulDigit", "ideograph", "circledIdeograph", "gapeul",
                "gapeulIdeograph")
_XNUM = {"DIGIT": 0, "CIRCLED_DIGIT": 1, "ROMAN_CAPITAL": 2, "ROMAN_SMALL": 3, "LATIN_CAPITAL": 4, "LATIN_SMALL": 5,
         "CIRCLED_LATIN_CAPITAL": 6, "CIRCLED_LATIN_SMALL": 7, "HANGUL_SYLLABLE": 8, "CIRCLED_HANGUL_SYLLABLE": 9,
         "HANGUL_JAMO": 10, "CIRCLED_HANGUL_JAMO": 11, "HANGUL_PHONETIC": 12, "IDEOGRAPH": 13,
         "CIRCLED_IDEOGRAPH": 14, "DECAGON_CIRCLE": 15, "DECAGON_CIRCLE_HANJA": 16}
_SYLLABLES = "가나다라마바사아자차카타파하"
_JAMO = "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ"
_GAPEUL = "갑을병정무기경신임계"
_GAPEUL_H = "甲乙丙丁戊己庚辛壬癸"
_KO_DIGITS = "영일이삼사오육칠팔구"
_IDEO_DIGITS = "〇一二三四五六七八九"
# fonts Hancom documents name that are seldom installed: drawn with what Windows has for Korean text
KOREAN_STAND_IN = "Malgun Gothic"


def _bad(what: str) -> OfficeportError:
    return OfficeportError(f"The Hangul document is damaged ({what})")


def _u16(b, o):
    if o + 2 > len(b):
        raise _bad("record too short")
    return struct.unpack_from("<H", b, o)[0]


def _i16(b, o):
    if o + 2 > len(b):
        raise _bad("record too short")
    return struct.unpack_from("<h", b, o)[0]


def _u32(b, o):
    if o + 4 > len(b):
        raise _bad("record too short")
    return struct.unpack_from("<I", b, o)[0]


def _i32(b, o):
    if o + 4 > len(b):
        raise _bad("record too short")
    return struct.unpack_from("<i", b, o)[0]


def _get(b, o, fn, default=0):
    """A field that newer versions added: the default when the record ends before it."""
    try:
        return fn(b, o)
    except OfficeportError:
        return default


def _wstr(b, o) -> tuple[str, int]:
    """A length-prefixed UTF-16 string (WCHAR array) and the offset after it."""
    n = _u16(b, o)
    end = o + 2 + 2 * n
    if end > len(b):
        raise _bad("string past the record")
    return b[o + 2:end].decode("utf-16-le", "replace"), end


def _colorref(v: int) -> str | None:
    """COLORREF 0x00BBGGRR as RRGGBB; None for 'no colour' (the top byte set)."""
    if v >> 24:
        return None
    return f"{v & 0xFF:02X}{(v >> 8) & 0xFF:02X}{(v >> 16) & 0xFF:02X}"


def _xcolor(s: str | None) -> str | None:
    if not s or not s.startswith("#") or len(s) < 7:
        return None
    return s[1:7].upper()


def number_text(n: int, fmt: int) -> str:
    """A counter in one of Hancom's number formats."""
    if n < 1 and fmt not in (0,):
        return str(n)
    if fmt == 1 and n <= 20:
        return chr(0x2460 + n - 1)
    if fmt in (2, 3):
        out = ""
        k = n if 0 < n < 4000 else 0
        for value, digits in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"),
                              (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
            while k >= value:
                out += digits
                k -= value
        out = out or str(n)
        return out if fmt == 2 else out.lower()
    if fmt in (4, 5, 6, 7):
        s = chr(ord("A") + (n - 1) % 26) * ((n - 1) // 26 + 1)
        if fmt == 6 and n <= 26:
            return chr(0x24B6 + n - 1)
        if fmt == 7 and n <= 26:
            return chr(0x24D0 + n - 1)
        return s if fmt == 4 else s.lower()
    if fmt in (8, 9):
        s = _SYLLABLES[(n - 1) % 14]
        if fmt == 9 and n <= 14:
            return chr(0x326E + n - 1)
        return s
    if fmt in (10, 11):
        if fmt == 11 and n <= 14:
            return chr(0x3260 + n - 1)
        return _JAMO[(n - 1) % 14]
    if fmt == 12:
        return "".join(_KO_DIGITS[int(d)] for d in str(n))
    if fmt in (13, 14):
        return "".join(_IDEO_DIGITS[int(d)] for d in str(n))
    if fmt == 15:
        return _GAPEUL[(n - 1) % 10]
    if fmt == 16:
        return _GAPEUL_H[(n - 1) % 10]
    return str(n)


# --- the neutral tables both formats are read into -------------------------------------------------------------


class Info:
    """DocInfo (HWP 5) or header.xml (HWPX): every table by its id."""

    def __init__(self):
        self.faces: dict[str, list[str]] = {lang: [] for lang in LANGS}
        self.char_shapes: dict[int, dict] = {}
        self.para_shapes: dict[int, dict] = {}
        self.border_fills: dict[int, dict] = {}
        self.tabs: dict[int, list] = {}
        self.numberings: dict[int, list] = {}  # id -> [(format text, number format, start)] per level
        self.bullets: dict[int, str] = {}
        self.bin_data: dict[int, str] = {}  # id -> stream or part name
        self.default_tab = 40.0


class Seg:
    """A line as Hancom laid it out: where its text starts (in units of the paragraph's text), its top in the
    list (vpos), its height, the text height, the baseline's distance from the top, the spacing below, its left
    edge and width in the column, and its flags; HWPUNIT (1/7200 inch) except start and flags."""

    __slots__ = ("baseline", "flags", "height", "spacing", "start", "text_height", "vpos", "width", "x")

    def __init__(self, start, vpos, height, text_height, baseline, spacing, x, width, flags):
        self.start, self.vpos, self.height, self.text_height = start, vpos, height, text_height
        self.baseline, self.spacing, self.x, self.width, self.flags = baseline, spacing, x, width, flags


class HPara:
    """A paragraph of either format: its shape and style, its break bits (1 section, 4 page, 8 column), its pieces
    in order ("t", text, char shape, pos), ("tab", cs, pos), ("br", cs, pos), ("ctl", object, cs, pos), and its
    line segments."""

    __slots__ = ("brk", "items", "segs", "shape", "style")

    def __init__(self, shape: int, style: int, brk: int):
        self.shape, self.style, self.brk = shape, style, brk
        self.items: list = []
        self.segs: list[Seg] = []


class HObj:
    """A control: kind "table", "shape" (text box, picture, line, group), "header", "footer", "footnote",
    "endnote", "autonum", "pagenum", "secdef", "coldef", "newnum"; `props` the common object properties of
    tables and shapes (treat as character, positions, size, wrap, margins), `lists` its paragraph lists."""

    __slots__ = ("cells", "data", "kind", "lists", "props")

    def __init__(self, kind: str, props: dict | None = None, data: dict | None = None):
        self.kind = kind
        self.props = props or {}
        self.data = data or {}
        self.lists: list = []  # [(list attributes dict, [HPara])]
        self.cells: list = []  # tables: (cell dict, [HPara])


# --- HWP 5 ----------------------------------------------------------------------------------------------------


class Rec:
    __slots__ = ("data", "kids", "level", "tag")

    def __init__(self, tag, level, data):
        self.tag, self.level, self.data = tag, level, data
        self.kids: list[Rec] = []


def records(data: bytes) -> list[Rec]:
    """The stream's records as a tree by level: each record's children are the deeper records that follow it."""
    roots: list[Rec] = []
    stack: list[Rec] = []
    pos, n = 0, len(data)
    count = 0
    while pos + 4 <= n:
        h = struct.unpack_from("<I", data, pos)[0]
        pos += 4
        tag, level, size = h & 0x3FF, (h >> 10) & 0x3FF, h >> 20
        if size == 0xFFF:
            if pos + 4 > n:
                raise _bad("record header")
            size = struct.unpack_from("<I", data, pos)[0]
            pos += 4
        if pos + size > n:
            raise _bad("record past the end of its stream")
        rec = Rec(tag, level, data[pos:pos + size])
        pos += size
        count += 1
        if count > 4 * MAX_BLOCKS:
            raise OfficeportError("The Hangul document has too many records")
        while stack and stack[-1].level >= level:
            stack.pop()
        if stack:
            # a level that jumps (a damaged header) makes the record a child of the last one, as the next level down
            if len(stack) > MAX_DEPTH * 4:
                raise _bad("records nested too deep")
            rec.level = min(level, stack[-1].level + 1)
            stack[-1].kids.append(rec)
        else:
            roots.append(rec)
        stack.append(rec)
    return roots


def _inflate(raw: bytes) -> bytes:
    d = zlib.decompressobj(-15)
    out = d.decompress(raw, MAX_SIZE)
    if d.unconsumed_tail:
        raise OfficeportError("The Hangul document is too large")
    return out


class Hwp5:
    def __init__(self, data: bytes):
        self.cf = CompoundFile(data)
        if not self.cf.exists("FileHeader"):
            raise OfficeportError("Not a Hangul document (no FileHeader stream)")
        head = self.cf.read("FileHeader")
        if len(head) < 40 or not head.startswith(b"HWP Document File"):
            raise OfficeportError("Not a Hangul document (FileHeader)")
        self.version = struct.unpack_from("<I", head, 32)[0]
        flags = struct.unpack_from("<I", head, 36)[0]
        if flags & 0x2:
            raise OfficeportError("The Hangul document is password protected")
        if flags & 0x4:
            raise OfficeportError("The Hangul document is a distribution document (copy protected), which is not read")
        if flags & 0x10 or flags & 0x100:
            raise OfficeportError("The Hangul document is protected (DRM or certificate encryption)")
        self.compressed = bool(flags & 0x1)
        self.info = Info()
        self.unsupported: dict[str, int] = {}

    def stream(self, name: str) -> bytes:
        raw = self.cf.read(name)
        return _inflate(raw) if self.compressed else raw

    def note(self, what: str) -> None:
        self.unsupported[what] = self.unsupported.get(what, 0) + 1

    # DocInfo ---------------------------------------------------------------------------------------------------

    def read_info(self) -> None:
        info = self.info
        roots = records(self.stream("DocInfo"))
        recs = []
        for r in roots:
            recs.append(r)
            recs.extend(r.kids)
        counts = None
        faces: list[str] = []
        fills = cs = ps = tabs = nums = buls = bins = 0
        for r in recs:
            d = r.data
            if r.tag == 0x11:
                counts = [_i32(d, 4 * k) for k in range(min(len(d) // 4, 18))]
            elif r.tag == 0x12:
                attr = _u16(d, 0)
                kind = attr & 0xF
                bins += 1
                if kind in (1, 2):
                    bid = _u16(d, 2)
                    ext = _wstr(d, 4)[0].lower() if kind == 1 else "ole"
                    info.bin_data[bins] = f"BinData/BIN{bid:04X}.{ext}"
                    self.bin_compress = (attr >> 4) & 3
            elif r.tag == 0x13:
                name, _end = _wstr(d, 1)
                faces.append(name)
            elif r.tag == 0x14:
                fills += 1
                info.border_fills[fills] = self.border_fill(d)
            elif r.tag == 0x15:
                info.char_shapes[cs] = self.char_shape(d)
                cs += 1
            elif r.tag == 0x16:
                info.tabs[tabs] = self.tab_def(d)
                tabs += 1
            elif r.tag == 0x17:
                nums += 1
                info.numberings[nums] = self.numbering(d)
            elif r.tag == 0x18:
                buls += 1
                info.bullets[buls] = chr(_u16(d, 12)) if len(d) >= 14 and _u16(d, 12) else "•"
            elif r.tag == 0x19:
                info.para_shapes[ps] = self.para_shape(d)
                ps += 1
        # fonts are listed language by language, as many as ID_MAPPINGS counts for each
        if counts and len(counts) >= 8:
            at = 0
            for k, lang in enumerate(LANGS):
                n = max(0, counts[1 + k])
                info.faces[lang] = faces[at:at + n]
                at += n
        else:
            for lang in LANGS:
                info.faces[lang] = faces

    @staticmethod
    def border_fill(d: bytes) -> dict:
        out = {"borders": {}, "fill": None}
        for k, edge in enumerate(("left", "right", "top", "bottom")):
            o = 2 + 6 * k
            out["borders"][edge] = (d[o], d[o + 1], _colorref(_u32(d, o + 2)))
        o = 32
        kind = _get(d, o, _u32)
        if kind & 1:
            out["fill"] = _colorref(_get(d, o + 4, _u32, 0xFFFFFFFF))
        return out

    @staticmethod
    def char_shape(d: bytes) -> dict:
        if len(d) < 56:
            raise _bad("character shape")
        attr = _u32(d, 46)
        return {
            "faces": struct.unpack_from("<7H", d, 0),
            "ratio": tuple(d[14:21]),
            "spacing": struct.unpack_from("<7b", d, 21),
            "rel": tuple(d[28:35]),
            "offset": struct.unpack_from("<7b", d, 35),
            "size": _i32(d, 42) / 100.0,
            "italic": bool(attr & 1),
            "bold": bool(attr & 2),
            "underline": (attr >> 2) & 3,
            "super": bool(attr & (1 << 15)),
            "sub": bool(attr & (1 << 16)),
            "strike": bool((attr >> 18) & 7),
            "color": _colorref(_u32(d, 52)) or "000000",
            "shade": _colorref(_get(d, 60, _u32, 0xFFFFFFFF)),
        }

    @staticmethod
    def tab_def(d: bytes) -> list:
        n = _get(d, 4, _i32)
        out = []
        for k in range(max(0, min(n, 256))):
            o = 8 + 8 * k
            if o + 8 > len(d):
                break
            out.append((_u32(d, o) / 100.0, d[o + 4], d[o + 5]))
        return out

    @staticmethod
    def numbering(d: bytes) -> list:
        levels = []
        o = 0
        for _k in range(7):
            if o + 12 > len(d):
                break
            attr = _u32(d, o)
            text, o = _wstr(d, o + 12)
            levels.append([text, (attr >> 5) & 0xF, 1])
        start = _get(d, o, _u16, 1)
        for k in range(len(levels)):
            levels[k][2] = _get(d, o + 2 + 4 * k, _u32, start) or 1
        return [tuple(level) for level in levels]

    @staticmethod
    def para_shape(d: bytes) -> dict:
        if len(d) < 42:
            raise _bad("paragraph shape")
        a1 = _u32(d, 0)
        a3 = _get(d, 46, _u32)
        old = _i32(d, 24)
        spacing = _get(d, 50, _u32, None)
        if spacing is None or len(d) < 54:
            kind, value = a1 & 3, old
        else:
            kind, value = a3 & 0x1F, spacing
        return {
            "align": (a1 >> 2) & 7,
            "char_break": bool(a1 & (1 << 7)),
            "widow": bool(a1 & (1 << 16)),
            "keep_next": bool(a1 & (1 << 17)),
            "keep_lines": bool(a1 & (1 << 18)),
            "page_before": bool(a1 & (1 << 19)),
            "head": (a1 >> 23) & 3,
            "level": (a1 >> 25) & 7,
            "left": _i32(d, 4) / 2,
            "right": _i32(d, 8) / 2,
            "indent": _i32(d, 12) / 2,
            "prev": _i32(d, 16) / 2,
            "next": _i32(d, 20) / 2,
            "line_kind": kind,
            "line": value if kind == 0 else value / 2,
            "tabs": _u16(d, 28),
            "numbering": _u16(d, 30),
            "fill": _u16(d, 32),
            "fill_offsets": struct.unpack_from("<4h", d, 34),
            "border_wide": bool(a1 & (1 << 28)),  # the border at the column's edges, not the indents'
        }

    # sections ----------------------------------------------------------------------------------------------------

    def sections(self) -> list[list[HPara]]:
        out = []
        k = 0
        while self.cf.exists(f"BodyText/Section{k}"):
            roots = records(self.stream(f"BodyText/Section{k}"))
            out.append(self.paras([r for r in roots if r.tag == 0x42], 0))
            k += 1
            if k > 1000:
                break
        if not out:
            raise OfficeportError("The Hangul document has no body text")
        return out

    def paras(self, recs: list[Rec], depth: int) -> list[HPara]:
        if depth > MAX_DEPTH:
            raise _bad("objects nested too deep")
        return [self.para(r, depth) for r in recs if r.tag == 0x42]

    def para(self, r: Rec, depth: int) -> HPara:
        d = r.data
        nchars = _u32(d, 0) & 0x7FFFFFFF
        p = HPara(_u16(d, 8), d[10] if len(d) > 10 else 0, d[11] if len(d) > 11 else 0)
        text = b""
        runs: list = []
        ctrls: list[Rec] = []
        for k in r.kids:
            if k.tag == 0x43:
                text = k.data
            elif k.tag == 0x44:
                runs = [struct.unpack_from("<II", k.data, 8 * j) for j in range(len(k.data) // 8)]
            elif k.tag == 0x45:
                for j in range(len(k.data) // 36):
                    p.segs.append(Seg(*struct.unpack_from("<Iiiiiiii", k.data, 36 * j), _u32(k.data, 36 * j + 32)))
            elif k.tag == 0x47:
                ctrls.append(k)
        units = struct.unpack_from(f"<{len(text) // 2}H", text) if text else ()
        del nchars
        starts = [s for s, _ in runs] or [0]
        ids = [c for _, c in runs] or [0]
        ci = 0
        buf: list[str] = []
        buf_at = 0

        def shape_at(pos: int) -> int:
            return ids[max(bisect.bisect_right(starts, pos) - 1, 0)]

        def flush():
            nonlocal buf
            if buf:
                p.items.append(("t", "".join(buf), shape_at(buf_at), buf_at))
                buf = []

        i, n = 0, len(units)
        while i < n:
            c = units[i]
            if 0xD800 <= c <= 0xDFFF:
                # UTF-16 surrogates: a pair is one character, a lone one is not text
                if c < 0xDC00 and i + 1 < n and 0xDC00 <= units[i + 1] <= 0xDFFF:
                    ch = chr(0x10000 + ((c - 0xD800) << 10) + (units[i + 1] - 0xDC00))
                    step = 2
                else:
                    ch, step = "\ufffd", 1
                if not buf:
                    buf_at = i
                buf.append(ch)
                i += step
                continue
            if c >= 32:
                if not buf:
                    buf_at = i
                elif shape_at(i) != shape_at(buf_at):
                    flush()
                    buf_at = i
                buf.append(chr(c))
                i += 1
                continue
            if c in _CHAR_CTRL:
                if c == 10:
                    flush()
                    p.items.append(("br", shape_at(i), i))
                elif c in (24, 30, 31):
                    if not buf:
                        buf_at = i
                    buf.append({24: "-", 30: " ", 31: " "}[c])
                i += 1
                continue
            flush()
            if c in _INLINE_CTRL:
                if c == 9:
                    p.items.append(("tab", shape_at(i), i))
                i += 8
                continue
            # an extended control: its CTRL_HEADER comes next in order
            if ci < len(ctrls):
                obj = self.control(ctrls[ci], depth)
                ci += 1
                if obj is not None:
                    p.items.append(("ctl", obj, shape_at(i), i))
            i += 8
        flush()
        return p

    def lists(self, kids: list[Rec], depth: int) -> list:
        """The paragraph lists among a control's children: each LIST_HEADER with the paragraphs after it."""
        out: list = []
        cur = None
        for k in kids:
            if k.tag == 0x48:
                cur = (k.data, [])
                out.append(cur)
            elif k.tag == 0x42 and cur is not None:
                cur[1].append(k)
        return [(data, self.paras(recs, depth + 1)) for data, recs in out]

    @staticmethod
    def common(d: bytes) -> dict:
        """The common object properties of tables and drawing objects (after the control id)."""
        attr = _u32(d, 4)
        return {
            "inline": bool(attr & 1),
            "v_rel": (attr >> 3) & 3,
            "v_align": (attr >> 5) & 7,
            "h_rel": (attr >> 8) & 3,
            "h_align": (attr >> 10) & 7,
            "wrap": (attr >> 21) & 7,
            "v_off": _i32(d, 8) / 100.0,
            "h_off": _i32(d, 12) / 100.0,
            "width": _u32(d, 16) / 100.0,
            "height": _u32(d, 20) / 100.0,
            "margins": tuple(v / 100.0 for v in struct.unpack_from("<4H", d, 28)) if len(d) >= 36 else (0.0,) * 4,
        }

    def control(self, r: Rec, depth: int) -> HObj | None:
        d = r.data
        if len(d) < 4:
            return None
        cid = d[:4][::-1].decode("latin-1")
        if cid == "secd":
            page = next((k.data for k in r.kids if k.tag == 0x49), None)
            data = {"gap": _get(d, 8, _i16), "tab": _get(d, 14, _u32), "page_start": _get(d, 20, _u16),
                    "hide": _get(d, 4, _u32) & 4}
            if page is not None and len(page) >= 36:
                vals = struct.unpack_from("<9I", page, 0)
                data["page"] = vals
                data["landscape"] = bool(_u32(page, 36) & 1) if len(page) >= 40 else False
            obj = HObj("secdef", data=data)
            # the master pages (바탕쪽): one paragraph list each after the page definitions, in the order both,
            # odd, even (those the section has)
            obj.lists = self.lists(r.kids, depth)[:3]
            return obj
        if cid == "cold":
            attr = _u16(d, 4)
            return HObj("coldef", data={"count": max(1, (attr >> 2) & 0xFF), "gap": _get(d, 6, _i16) / 100.0})
        if cid == "tbl ":
            return self.table(r, depth)
        if cid == "gso ":
            return self.shape(r, depth)
        if cid in ("head", "foot"):
            obj = HObj("header" if cid == "head" else "footer", data={"which": _get(d, 4, _u32) & 3})
            obj.lists = self.lists(r.kids, depth)
            return obj
        if cid in ("fn  ", "en  "):
            obj = HObj("footnote" if cid == "fn  " else "endnote")
            obj.lists = self.lists(r.kids, depth)
            return obj
        if cid == "atno":
            attr = _get(d, 4, _u32)
            return HObj("autonum", data={"type": attr & 0xF, "format": (attr >> 4) & 0xFF, "number": _get(d, 8, _u16)})
        if cid == "pgnp":
            attr = _get(d, 4, _u32)
            dash = _get(d, 14, _u16)
            return HObj("pagenum", data={"format": attr & 0xFF, "pos": (attr >> 8) & 0xF,
                                         "dash": chr(dash) if 32 < dash < 0xD800 else ""})
        if cid == "nwno":
            attr = _get(d, 4, _u32)
            return HObj("newnum", data={"type": attr & 0xF, "number": _get(d, 8, _u16)})
        if cid == "eqed":
            self.note("equations (not drawn)")
        elif cid == "tdut" or cid == "tcps":
            self.note("dutmal and overlapping characters (not drawn)")
        return None

    def table(self, r: Rec, depth: int) -> HObj:
        obj = HObj("table", self.common(r.data))
        tab = next((k.data for k in r.kids if k.tag == 0x4D), None)
        if tab is None or len(tab) < 18:
            raise _bad("table")
        rows, cols = _u16(tab, 4), _u16(tab, 6)
        obj.data = {"rows": rows, "cols": cols, "spacing": _i16(tab, 8) / 100.0,
                    "inner": tuple(v / 100.0 for v in struct.unpack_from("<4H", tab, 10)),
                    "fill": _get(tab, 18 + 2 * rows, _u16), "repeat": bool(_u32(tab, 0) & 4)}
        for data, paras in self.lists(r.kids, depth):
            if len(data) < 34:
                obj.data.setdefault("caption", []).extend(paras)  # a caption's list, not a cell's
                continue
            cell = {"valign": (_u32(data, 4) >> 5) & 3, "col": _u16(data, 8), "row": _u16(data, 10),
                    "colspan": max(1, _u16(data, 12)), "rowspan": max(1, _u16(data, 14)),
                    "width": _u32(data, 16) / 100.0, "height": _u32(data, 20) / 100.0,
                    "margins": tuple(obj.data["inner"][j] if v >= 0x8000 else v / 100.0
                                     for j, v in enumerate(struct.unpack_from("<4H", data, 24))),
                    "fill": _u16(data, 32)}
            obj.cells.append((cell, paras))
        return obj

    def shape(self, r: Rec, depth: int) -> HObj | None:
        obj = HObj("shape", self.common(r.data))
        comp = next((k for k in r.kids if k.tag == 0x4C), None)
        if comp is None:
            return None
        self.shape_component(obj, comp, depth, top=True)
        return obj

    def shape_component(self, obj: HObj, comp: Rec, depth: int, top: bool = False, origin=(0, 0)) -> None:
        if depth > MAX_DEPTH:
            raise _bad("objects nested too deep")
        d = comp.data
        sub = d[:4][::-1].decode("latin-1")
        obj.data.setdefault("kind", sub)
        o = 8 if top else 4  # a group's top component names its control twice
        if top and len(d) >= 36:
            obj.data["group"] = (abs(_i32(d, 28)), abs(_i32(d, 32)))  # the drawing's own size: its parts' scale
        if not top and len(d) >= o + 8:
            origin = (origin[0] + _i32(d, o), origin[1] + _i32(d, o + 4))  # where it sits in its group
        if sub in ("$lin", "$rec", "$ell"):
            drawn = self.drawn(sub, d, o, comp.kids, origin)
            if drawn is not None and len(obj.data.setdefault("draws", [])) < 2000:
                obj.data["draws"].append(drawn)
        if sub == "$con":
            obj.data["kind"] = "$con"
            for k in comp.kids:
                if k.tag == 0x4C:
                    self.shape_component(obj, k, depth + 1, origin=origin)
            return
        for data, paras in self.lists(comp.kids, depth):
            margins = tuple(v / 100.0 for v in struct.unpack_from("<4H", data, 8)) if len(data) >= 16 else (0.0,) * 4
            obj.lists.append(({"valign": (_get(data, 4, _u32) >> 5) & 3, "margins": margins}, paras))
        if sub == "$pic":
            pic = next((k.data for k in comp.kids if k.tag == 0x55), None)
            if pic is not None and len(pic) >= 73:
                obj.data.setdefault("pictures", []).append(_u16(pic, 71))
        elif sub == "$lin":
            obj.data["kind"] = obj.data.get("kind") if obj.data.get("kind") != "$lin" else "$lin"
        elif sub not in ("$rec", "$ell") and not obj.lists:
            self.note("drawing objects (not drawn)")

    def drawn(self, sub: str, d: bytes, o: int, kids: list, origin) -> dict | None:
        """A line, rectangle or ellipse from its shape component: its place in its group and its size (points), its
        flips and rotation, its line (RRGGBB and width in points; None when the line kind is none) and its fill (a
        plain colour fill only); from its own record a line's two ends (0 to 1 across its box) and a rectangle's
        corner curvature (percent of its shorter side)."""
        if len(d) < o + 44:
            return None
        ow, oh = _u32(d, o + 12), _u32(d, o + 16)
        cw, ch = abs(_i32(d, o + 20)), abs(_i32(d, o + 24))
        attr, rot, count = _u32(d, o + 28), _i16(d, o + 32), _u16(d, o + 42)
        p = o + 44 + 48 + 96 * count  # after the translation matrix and a scale and a rotation matrix per step
        line = fill = None
        if len(d) >= p + 12:
            color, thick, kind = _u32(d, p), _i32(d, p + 4), _u32(d, p + 8)
            if kind & 0x3F:
                line = (_colorref(color & 0xFFFFFF), min(max(thick / 100.0, 0.1), 50.0))
        if len(d) >= p + 21 and _u32(d, p + 13) & 1:
            fill = _colorref(_u32(d, p + 17))
        out = {"geom": {"$lin": "line", "$rec": "rect", "$ell": "ellipse"}[sub], "x": origin[0] / 100.0,
               "y": origin[1] / 100.0, "w": cw / 100.0, "h": ch / 100.0, "flip": attr & 3, "rot": rot % 360,
               "line": line, "fill": fill}
        own = next((k.data for k in kids if k.tag == {"$lin": 0x4E, "$rec": 0x4F, "$ell": 0x50}[sub]), b"")
        if sub == "$lin" and len(own) >= 16:
            sx, sy, ex, ey = struct.unpack_from("<4i", own, 0)
            ends = [min(max(v / span, 0.0), 1.0) if span else 0.0 for v, span in ((sx, ow), (sy, oh), (ex, ow), (ey, oh))]
            if attr & 1:
                ends[0], ends[2] = 1 - ends[0], 1 - ends[2]
            if attr & 2:
                ends[1], ends[3] = 1 - ends[1], 1 - ends[3]
            out["ends"] = tuple(ends)
        elif sub == "$lin":
            out["ends"] = (0.0, 0.0, 1.0, 1.0)
        elif sub == "$rec" and own:
            out["ratio"] = min(own[0], 50)
        return out

    def picture_bytes(self, bid: int) -> tuple[str, bytes] | None:
        name = self.info.bin_data.get(bid)
        if not name or not self.cf.exists(name):
            return None
        raw = self.cf.read(name)
        if self.compressed:
            try:
                raw = _inflate(raw)
            except zlib.error:
                pass
        return name.split(".")[-1], raw


# --- HWPX -------------------------------------------------------------------------------------------------------

HP = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"
HH = "{http://www.hancom.co.kr/hwpml/2011/head}"
HC = "{http://www.hancom.co.kr/hwpml/2011/core}"
_NS = re.compile(r"^\{[^}]*\}")


def _local(tag: str) -> str:
    return _NS.sub("", tag)


def _int(v, default=0) -> int:
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return default


def _mm(v: str | None) -> float:
    try:
        return float((v or "0.1 mm").split()[0])
    except ValueError:
        return 0.1


class Hwpx:
    def __init__(self, path):
        from .package import Package
        self.pkg = Package(path)
        if not self.pkg.has("Contents/header.xml"):
            raise OfficeportError("Not a Hangul document (no Contents/header.xml)")
        self.info = Info()
        self.unsupported: dict[str, int] = {}
        self.parts: dict[str, str] = {}

    def note(self, what: str) -> None:
        self.unsupported[what] = self.unsupported.get(what, 0) + 1

    def read_info(self) -> None:
        info = self.info
        root = self.pkg.xml("Contents/header.xml")
        for el in root.iter():
            name = _local(el.tag)
            if name == "fontface":
                lang = (el.get("lang") or "").lower()
                if lang in info.faces:
                    info.faces[lang] = [f.get("face") or "" for f in el if _local(f.tag) == "font"]
            elif name == "borderFill":
                out = {"borders": {}, "fill": None}
                for child in el.iter():
                    cn = _local(child.tag)
                    if cn in ("leftBorder", "rightBorder", "topBorder", "bottomBorder"):
                        mm = _mm(child.get("width"))
                        width = min(range(len(_LINE_MM)), key=lambda k: abs(_LINE_MM[k] - mm))
                        out["borders"][cn[:-6]] = (_XLINE.get(child.get("type") or "NONE", 1), width,
                                                   _xcolor(child.get("color")))
                    elif cn == "winBrush":
                        out["fill"] = _xcolor(child.get("faceColor"))
                info.border_fills[_int(el.get("id"))] = out
            elif name == "charPr":
                cs = {"size": _int(el.get("height"), 1000) / 100.0, "color": _xcolor(el.get("textColor")) or "000000",
                      "shade": _xcolor(el.get("shadeColor")), "bold": False, "italic": False, "underline": 0,
                      "super": False, "sub": False, "strike": False,
                      "faces": (0,) * 7, "ratio": (100,) * 7, "spacing": (0,) * 7, "rel": (100,) * 7, "offset": (0,) * 7}
                for child in el:
                    cn = _local(child.tag)
                    if cn in ("fontRef", "ratio", "spacing", "relSz", "offset"):
                        key = {"fontRef": "faces", "relSz": "rel"}.get(cn, cn)
                        cs[key] = tuple(_int(child.get(lang), cs[key][0]) for lang in LANGS)
                    elif cn in ("bold", "italic"):
                        cs[cn] = True
                    elif cn == "underline":
                        cs["underline"] = 0 if child.get("type") in (None, "NONE") else 1
                    elif cn == "strikeout":
                        cs["strike"] = child.get("shape") not in (None, "NONE", "3D")
                    elif cn == "supscript":
                        cs["super"] = True
                    elif cn == "subscript":
                        cs["sub"] = True
                info.char_shapes[_int(el.get("id"))] = cs
            elif name == "paraPr":
                info.para_shapes[_int(el.get("id"))] = self.para_pr(el)
            elif name == "tabPr":
                tabs = []
                for item in el.iter():
                    if _local(item.tag) == "tabItem":
                        pos = _int(item.get("pos"))
                        if item.get("unit") != "HWPUNIT" and not _in_case(el, item):
                            pos //= 2
                        tabs.append((pos / 100.0, {"LEFT": 0, "RIGHT": 1, "CENTER": 2, "DECIMAL": 3}.get(
                            item.get("type") or "LEFT", 0), 0 if item.get("leader") in (None, "NONE") else 1))
                info.tabs[_int(el.get("id"))] = _dedupe(tabs)
            elif name == "numbering":
                levels = []
                for head in el:
                    if _local(head.tag) == "paraHead":
                        levels.append((head.text or "", _XNUM.get(head.get("numFormat") or "DIGIT", 0),
                                       _int(head.get("start"), 1)))
                info.numberings[_int(el.get("id"))] = levels
            elif name == "bullet":
                info.bullets[_int(el.get("id"))] = (el.get("char") or "•")[:1]
        for el in self.pkg.xml("Contents/content.hpf").iter() if self.pkg.has("Contents/content.hpf") else ():
            if _local(el.tag) == "item" and el.get("id") and el.get("href"):
                self.parts[el.get("id")] = el.get("href")

    @staticmethod
    def para_pr(el) -> dict:
        ps = {"align": 0, "char_break": False, "widow": False, "keep_next": False, "keep_lines": False,
              "page_before": False, "head": 0, "level": 0, "left": 0, "right": 0, "indent": 0, "prev": 0, "next": 0,
              "line_kind": 0, "line": 160, "tabs": _int(el.get("tabPrIDRef")), "numbering": 0, "fill": 0,
              "fill_offsets": (0, 0, 0, 0)}
        margin = spacing = None
        for child in el.iter():
            cn = _local(child.tag)
            if cn == "align":
                ps["align"] = _XALIGN.get(child.get("horizontal") or "JUSTIFY", 0)
            elif cn == "heading":
                ps["head"] = {"NONE": 0, "OUTLINE": 1, "NUMBER": 2, "BULLET": 3}.get(child.get("type") or "NONE", 0)
                ps["numbering"] = _int(child.get("idRef"))
                ps["level"] = _int(child.get("level"))
            elif cn == "breakSetting":
                ps["char_break"] = child.get("breakNonLatinWord") == "BREAK_WORD"
                ps["widow"] = child.get("widowOrphan") == "1"
                ps["keep_next"] = child.get("keepWithNext") == "1"
                ps["keep_lines"] = child.get("keepLines") == "1"
                ps["page_before"] = child.get("pageBreakBefore") == "1"
            elif cn == "border":
                ps["fill"] = _int(child.get("borderFillIDRef"))
                ps["fill_offsets"] = tuple(_int(child.get(k)) for k in ("offsetLeft", "offsetRight", "offsetTop",
                                                                         "offsetBottom"))
        # margins and line spacing: the hp:case branch holds HWPUNIT values; hp:default (and a file without the
        # switch) holds them as HWP 5 does, doubled
        for child in el:
            cn = _local(child.tag)
            if cn == "switch":
                for branch in child:
                    if _local(branch.tag) == "case":
                        for g in branch:
                            if _local(g.tag) == "margin":
                                margin = (g, 1)
                            elif _local(g.tag) == "lineSpacing":
                                spacing = (g, 1)
                    elif _local(branch.tag) == "default" and margin is None:
                        for g in branch:
                            if _local(g.tag) == "margin":
                                margin = (g, 2)
                            elif _local(g.tag) == "lineSpacing":
                                spacing = (g, 2)
            elif cn == "margin":
                margin = (child, 2)
            elif cn == "lineSpacing":
                spacing = (child, 2)
        if margin is not None:
            g, div = margin
            for v in g:
                key = {"intent": "indent"}.get(_local(v.tag), _local(v.tag))
                if key in ps:
                    ps[key] = _int(v.get("value")) / div
        if spacing is not None:
            g, div = spacing
            kind = {"PERCENT": 0, "FIXED": 1, "BETWEEN_LINES": 2, "AT_LEAST": 3}.get(g.get("type") or "PERCENT", 0)
            ps["line_kind"] = kind
            ps["line"] = _int(g.get("value"), 160) / (1 if kind == 0 else div)
        return ps

    def sections(self) -> list[list[HPara]]:
        names = sorted((n for n in self.pkg.members if re.fullmatch(r"contents/section\d+\.xml", n)),
                       key=lambda n: int(re.findall(r"\d+", n)[0]))
        if not names:
            raise OfficeportError("The Hangul document has no body text")
        return [self.paras(self.pkg.xml(n), 0) for n in names]

    def paras(self, parent, depth: int) -> list[HPara]:
        if depth > MAX_DEPTH:
            raise _bad("objects nested too deep")
        return [self.para(p, depth) for p in parent if _local(p.tag) == "p"]

    def para(self, el, depth: int) -> HPara:
        brk = (4 if el.get("pageBreak") == "1" else 0) | (8 if el.get("columnBreak") == "1" else 0)
        p = HPara(_int(el.get("paraPrIDRef")), _int(el.get("styleIDRef")), brk)
        pos = 0
        for run in el:
            rn = _local(run.tag)
            if rn == "linesegarray":
                for s in run:
                    g = s.get
                    p.segs.append(Seg(_int(g("textpos")), _int(g("vertpos")), _int(g("vertsize")),
                                      _int(g("textheight")), _int(g("baseline")), _int(g("spacing")),
                                      _int(g("horzpos")), _int(g("horzsize")), _int(g("flags"))))
                continue
            if rn != "run":
                continue
            cs = _int(run.get("charPrIDRef"))
            for child in run:
                cn = _local(child.tag)
                if cn == "t":
                    pos = self.text(child, p, cs, pos)
                    continue
                obj = None
                if cn == "secPr":
                    obj = self.sec_pr(child)
                elif cn == "ctrl":
                    for c in child:
                        o = self.ctrl(c, depth)
                        if o is not None:
                            p.items.append(("ctl", o, cs, pos))
                        pos += 8
                    continue
                elif cn == "tbl":
                    obj = self.table(child, depth)
                elif cn in ("pic", "rect", "container", "line", "ellipse", "polygon", "curve", "arc", "connectLine"):
                    obj = self.shape(child, depth)
                elif cn in ("equation", "ole", "chart", "textart"):
                    self.note({"equation": "equations (not drawn)"}.get(cn, "drawing objects (not drawn)"))
                if obj is not None:
                    p.items.append(("ctl", obj, cs, pos))
                pos += 8
        return p

    def text(self, t, p: HPara, cs: int, pos: int) -> int:
        if t.text:
            p.items.append(("t", t.text, cs, pos))
            pos += len(t.text)
        for child in t:
            cn = _local(child.tag)
            if cn == "tab":
                p.items.append(("tab", cs, pos))
                pos += 8
            elif cn == "lineBreak":
                p.items.append(("br", cs, pos))
                pos += 1
            elif cn in ("nbSpace", "fwSpace", "hyphen"):
                p.items.append(("t", {"nbSpace": " ", "fwSpace": " ", "hyphen": "-"}[cn], cs, pos))
                pos += 1
            elif cn in ("markpenBegin", "markpenEnd", "titleMark", "insertBegin", "insertEnd", "deleteBegin",
                        "deleteEnd"):
                pos += 8
            if child.tail:
                p.items.append(("t", child.tail, cs, pos))
                pos += len(child.tail)
        return pos

    def sec_pr(self, el) -> HObj:
        data = {"gap": _int(el.get("spaceColumns")), "tab": _int(el.get("tabStop")), "page_start": 0}
        for child in el.iter():
            cn = _local(child.tag)
            if cn == "pagePr":
                m = next((g for g in child if _local(g.tag) == "margin"), None)
                gm = (lambda k, m=m: _int(m.get(k))) if m is not None else (lambda k: 0)
                data["page"] = (_int(child.get("width")), _int(child.get("height")), gm("left"), gm("right"),
                                gm("top"), gm("bottom"), gm("header"), gm("footer"), gm("gutter"))
                data["landscape"] = child.get("landscape") == "NARROWLY"
            elif cn == "startNum":
                data["page_start"] = _int(child.get("page"))
        return HObj("secdef", data=data)

    def ctrl(self, c, depth: int) -> HObj | None:
        cn = _local(c.tag)
        if cn == "colPr":
            return HObj("coldef", data={"count": max(1, _int(c.get("colCount"), 1)), "gap": _int(c.get("sameGap")) / 100.0})
        if cn in ("header", "footer"):
            which = {"BOTH": 0, "EVEN": 1, "ODD": 2}.get(c.get("applyPageType") or "BOTH", 0)
            obj = HObj(cn, data={"which": which})
            for sub in c:
                if _local(sub.tag) == "subList":
                    obj.lists.append(({"valign": 0, "margins": (0.0,) * 4}, self.paras(sub, depth + 1)))
            return obj
        if cn in ("footNote", "endNote"):
            obj = HObj("footnote" if cn == "footNote" else "endnote")
            for sub in c:
                if _local(sub.tag) == "subList":
                    obj.lists.append(({"valign": 0, "margins": (0.0,) * 4}, self.paras(sub, depth + 1)))
            return obj
        if cn == "autoNum":
            kinds = {"PAGE": 0, "FOOTNOTE": 1, "ENDNOTE": 2, "PICTURE": 3, "TABLE": 4, "EQUATION": 5}
            return HObj("autonum", data={"type": kinds.get(c.get("numType") or "PAGE", 0), "format": 0,
                                         "number": _int(c.get("num"))})
        if cn == "pageNum":
            pos = {"NONE": 0, "TOP_LEFT": 1, "TOP_CENTER": 2, "TOP_RIGHT": 3, "BOTTOM_LEFT": 4, "BOTTOM_CENTER": 5,
                   "BOTTOM_RIGHT": 6, "OUTSIDE_TOP": 7, "OUTSIDE_BOTTOM": 8, "INSIDE_TOP": 9, "INSIDE_BOTTOM": 10}
            side = c.get("sideChar") or ""
            return HObj("pagenum", data={"format": _XNUM.get(c.get("formatType") or "DIGIT", 0),
                                         "pos": pos.get(c.get("pos") or "NONE", 0), "dash": side[:1]})
        if cn == "newNum":
            return HObj("newnum", data={"type": 0 if (c.get("numType") or "PAGE") == "PAGE" else 9,
                                        "number": _int(c.get("num"))})
        return None

    @staticmethod
    def common(el) -> dict:
        props = {"inline": False, "v_rel": 2, "v_align": 0, "h_rel": 2, "h_align": 0, "wrap": 1, "v_off": 0.0,
                 "h_off": 0.0, "width": 0.0, "height": 0.0, "margins": (0.0,) * 4}
        wraps = {"SQUARE": 0, "TOP_AND_BOTTOM": 1, "BEHIND_TEXT": 2, "IN_FRONT_OF_TEXT": 3}
        props["wrap"] = wraps.get(el.get("textWrap") or "TOP_AND_BOTTOM", 1)
        for child in el:
            cn = _local(child.tag)
            if cn == "sz":
                props["width"] = _int(child.get("width")) / 100.0
                props["height"] = _int(child.get("height")) / 100.0
            elif cn == "pos":
                props["inline"] = child.get("treatAsChar") == "1"
                props["v_rel"] = {"PAPER": 0, "PAGE": 1, "PARA": 2}.get(child.get("vertRelTo") or "PARA", 2)
                props["h_rel"] = {"PAPER": 0, "PAGE": 1, "COLUMN": 2, "PARA": 3}.get(child.get("horzRelTo") or "COLUMN", 2)
                props["v_align"] = {"TOP": 0, "CENTER": 1, "BOTTOM": 2, "INSIDE": 3, "OUTSIDE": 4}.get(
                    child.get("vertAlign") or "TOP", 0)
                props["h_align"] = {"LEFT": 0, "CENTER": 1, "RIGHT": 2, "INSIDE": 3, "OUTSIDE": 4}.get(
                    child.get("horzAlign") or "LEFT", 0)
                props["v_off"] = _int(child.get("vertOffset")) / 100.0
                props["h_off"] = _int(child.get("horzOffset")) / 100.0
            elif cn == "outMargin":
                props["margins"] = tuple(_int(child.get(k)) / 100.0 for k in ("left", "right", "top", "bottom"))
        return props

    def table(self, el, depth: int) -> HObj:
        obj = HObj("table", self.common(el))
        inner = (0.0,) * 4
        for child in el:
            if _local(child.tag) == "inMargin":
                inner = tuple(_int(child.get(k)) / 100.0 for k in ("left", "right", "top", "bottom"))
        obj.data = {"rows": _int(el.get("rowCnt")), "cols": _int(el.get("colCnt")),
                    "spacing": _int(el.get("cellSpacing")) / 100.0, "inner": inner,
                    "fill": _int(el.get("borderFillIDRef")), "repeat": el.get("repeatHeader") == "1"}
        for tr in el:
            if _local(tr.tag) != "tr":
                continue
            for tc in tr:
                if _local(tc.tag) != "tc":
                    continue
                cell = {"valign": 0, "col": 0, "row": 0, "colspan": 1, "rowspan": 1, "width": 0.0, "height": 0.0,
                        "margins": inner, "fill": _int(tc.get("borderFillIDRef"))}
                paras: list = []
                for g in tc:
                    gn = _local(g.tag)
                    if gn == "subList":
                        cell["valign"] = {"TOP": 0, "CENTER": 1, "BOTTOM": 2}.get(g.get("vertAlign") or "TOP", 0)
                        paras = self.paras(g, depth + 1)
                    elif gn == "cellAddr":
                        cell["col"], cell["row"] = _int(g.get("colAddr")), _int(g.get("rowAddr"))
                    elif gn == "cellSpan":
                        cell["colspan"] = max(1, _int(g.get("colSpan"), 1))
                        cell["rowspan"] = max(1, _int(g.get("rowSpan"), 1))
                    elif gn == "cellSz":
                        cell["width"], cell["height"] = _int(g.get("width")) / 100.0, _int(g.get("height")) / 100.0
                    elif gn == "cellMargin" and tc.get("hasMargin") == "1":
                        cell["margins"] = tuple(_int(g.get(k)) / 100.0 for k in ("left", "right", "top", "bottom"))
                obj.cells.append((cell, paras))
        return obj

    def shape(self, el, depth: int) -> HObj | None:
        if depth > MAX_DEPTH:
            raise _bad("objects nested too deep")
        obj = HObj("shape", self.common(el))
        kind = "$" + {"pic": "pic", "rect": "rec", "container": "con", "line": "lin"}.get(_local(el.tag), "etc")
        obj.data["kind"] = kind
        self.shape_parts(obj, el, depth)
        if kind == "$etc" and not obj.lists:
            self.note("drawing objects (not drawn)")
        return obj

    def shape_parts(self, obj: HObj, el, depth: int) -> None:
        for child in el:
            cn = _local(child.tag)
            if cn == "drawText":
                margins = (0.0,) * 4
                for g in child:
                    if _local(g.tag) == "textMargin":
                        margins = tuple(_int(g.get(k)) / 100.0 for k in ("left", "right", "top", "bottom"))
                for g in child:
                    if _local(g.tag) == "subList":
                        valign = {"TOP": 0, "CENTER": 1, "BOTTOM": 2}.get(g.get("vertAlign") or "TOP", 0)
                        obj.lists.append(({"valign": valign, "margins": margins}, self.paras(g, depth + 1)))
            elif cn == "img":
                ref = child.get("binaryItemIDRef")
                if ref:
                    obj.data.setdefault("pictures", []).append(ref)
            elif cn in ("pic", "rect", "container", "line", "ellipse", "polygon", "curve", "arc"):
                if depth + 1 > MAX_DEPTH:
                    raise _bad("objects nested too deep")
                self.shape_parts(obj, child, depth + 1)

    def picture_bytes(self, ref) -> tuple[str, bytes] | None:
        href = self.parts.get(ref) or f"BinData/{ref}"
        for name in (href, f"BinData/{ref}"):
            if self.pkg.has(name):
                return name.rsplit(".", 1)[-1].lower(), self.pkg.read(name)
        for name in self.pkg.members:
            if name.startswith("bindata/") and name.rsplit("/", 1)[-1].split(".")[0] == str(ref).lower():
                return name.rsplit(".", 1)[-1], self.pkg.read(name)
        return None


def _in_case(_parent, _item) -> bool:
    return False


def _dedupe(tabs: list) -> list:
    seen = set()
    out = []
    for t in tabs:
        if t[0] not in seen:
            seen.add(t[0])
            out.append(t)
    return out


# --- into the Word model ----------------------------------------------------------------------------------------


class Builder:
    def __init__(self, src, doc: Document):
        self.src = src
        self.info: Info = src.info
        self.doc = doc
        self.blocks_read = 0
        self.pictures = 0
        self.counters: dict = {}  # numbering id -> [count per level]
        self.auto: dict[int, int] = {}  # automatic number kind -> last number
        self.notes = 0
        self.rp_cache: dict[int, dict] = {}
        self.section: Section | None = None
        self.columns = (1, 36.0)
        self.col_index = 0  # the column Hancom's lines are in, on the current page
        self.outline = min(self.info.numberings) if self.info.numberings else 0
        self.current_note: int | None = None
        self.outer: dict = {}  # id(table) -> its height with its outer margins above and below
        self.reach: dict = {}  # id(table) -> its height as its cells' own lines reach
        self.masters: list = []  # the current section's master pages (both, odd, even): header blocks
        self.hide_master = False

    def note(self, what: str) -> None:
        self.doc.unsupported[what] += 1

    # character and paragraph properties ------------------------------------------------------------------------

    def face(self, lang: int, cs: dict) -> str:
        names = self.info.faces[LANGS[lang]]
        k = cs["faces"][lang]
        return names[k] if 0 <= k < len(names) else ""

    def rp(self, cs_id: int) -> dict:
        rp = self.rp_cache.get(cs_id)
        if rp is not None:
            return rp
        cs = self.info.char_shapes.get(cs_id) or next(iter(self.info.char_shapes.values()), None)
        rp = {}
        if cs is not None:
            size = max(1.0, min(cs["size"], 4096.0))
            rel = cs["rel"][0] or 100
            rp["sz"] = round(size * rel / 100.0, 2)
            rp["szCs"] = rp["sz"]
            hangul, latin = self.face(0, cs), self.face(1, cs)
            if hangul:
                rp["font_eastAsia"] = hangul
            if latin:
                rp["font_ascii"] = rp["font_hAnsi"] = latin
            if cs["bold"]:
                rp["b"] = rp["bCs"] = True
            if cs["italic"]:
                rp["i"] = rp["iCs"] = True
            if cs["underline"]:
                rp["u"] = "single"
            if cs["strike"]:
                rp["strike"] = True
            if cs["super"]:
                rp["vert"] = "superscript"
            elif cs["sub"]:
                rp["vert"] = "subscript"
            if cs["color"] and cs["color"] != "000000":
                rp["color"] = cs["color"]
            ratio = cs["ratio"][0]
            if ratio and ratio != 100:
                rp["scale"] = ratio
            if cs["spacing"][0]:
                rp["spacing"] = round(cs["spacing"][0] * rp["sz"] / 100.0, 3)
        rp.setdefault("sz", 10.0)
        rp.setdefault("szCs", rp["sz"])
        self.rp_cache[cs_id] = rp
        return rp

    def border(self, entry) -> tuple:
        kind, width, color = entry
        style = _LINE_STYLE.get(kind, "single")
        if style == "none":
            return ("none", 0.0, 0.0, None)
        mm = _LINE_MM[width] if 0 <= width < len(_LINE_MM) else 0.1
        parts = {"double": 3, "triple": 5, "doubleWave": 3}.get(style, 1)  # the width is that of all its lines and gaps
        return (style, round(mm * 72 / 25.4 / parts, 3), 0.0, color or "000000")

    def pp(self, shape_id: int) -> tuple[dict, dict]:
        ps = self.info.para_shapes.get(shape_id) or next(iter(self.info.para_shapes.values()), None) or {}
        pp: dict = {"jc": _ALIGN.get(ps.get("align", 0), "both")}
        if ps.get("align") == 5:
            pp["fill_by"] = "words"
        left, indent = ps.get("left", 0) / 100.0, ps.get("indent", 0) / 100.0
        if indent < 0:
            pp["ind_left"], pp["ind_first"] = left - indent, indent
        else:
            pp["ind_left"], pp["ind_first"] = left, indent
        pp["ind_right"] = ps.get("right", 0) / 100.0
        pp["sp_before"] = max(0.0, ps.get("prev", 0) / 100.0)
        pp["sp_after"] = max(0.0, ps.get("next", 0) / 100.0)
        if ps.get("keep_next"):
            pp["keepNext"] = True
        if ps.get("keep_lines"):
            pp["keepLines"] = True
        pp["widowControl"] = bool(ps.get("widow"))
        if ps.get("page_before"):
            pp["pageBreakBefore"] = True
        tabs = self.info.tabs.get(ps.get("tabs", 0)) or []
        if tabs:
            kinds = {0: "left", 1: "right", 2: "center", 3: "decimal"}
            pp["tabs"] = tuple((pos, kinds.get(kind, "left"), "dot" if fill else "none") for pos, kind, fill in tabs)
        fill = self.info.border_fills.get(ps.get("fill", 0))
        if fill is not None:
            borders = {edge: self.border(v) for edge, v in fill["borders"].items() if v[0]}
            if borders:
                pp["borders"] = borders
                pp["borders_flat"] = True
                if ps.get("border_wide"):
                    pp["borders_wide"] = True
            if fill.get("fill") and fill["fill"] != "FFFFFF":
                pp["shd"] = fill["fill"]
        pp["autoSpaceDE"] = pp["autoSpaceDN"] = pp["overflowPunct"] = False
        return pp, ps

    def label(self, ps: dict, rp: dict) -> Inline | None:
        head = ps.get("head", 0)
        if head == 3:
            char = self.info.bullets.get(ps.get("numbering", 0), "•")
            return Inline("t", char + " ", rp, ("nothing", "left"))
        if head not in (1, 2):
            return None
        nid = ps.get("numbering", 0) if head == 2 else self.outline
        levels = self.info.numberings.get(nid)
        if not levels:
            return None
        level = min(ps.get("level", 0), len(levels) - 1)
        counts = self.counters.setdefault(nid, [0] * 10)
        if counts[level] == 0:
            counts[level] = levels[level][2] - 1
        counts[level] += 1
        for k in range(level + 1, len(counts)):
            counts[k] = 0
        text, _fmt, _start = levels[level]

        def put(m):
            k = int(m.group(1)) - 1
            if not 0 <= k < len(levels):
                return ""
            value = counts[k] or levels[k][2]
            return number_text(value, levels[k][1])

        text = re.sub(r"\^([1-9])", put, text)
        if not text:
            return None
        return Inline("t", text + " ", rp, ("nothing", "left"))

    # paragraphs ------------------------------------------------------------------------------------------------

    def para_list(self, paras: list[HPara], body: bool = False, width: float | None = None) -> list:
        out: list = []
        # two positions in Hancom's units, from the top of the list (or of the page or column in the body): where
        # the previous line ended (`last`, to see where Hancom began a page or a column) and where this flow has got
        # to (`flow`, which tables and leaving out empty table paragraphs move differently)
        state = {"last": 0, "flow": 0}
        for k, p in enumerate(paras):
            self.blocks_read += 1
            if self.blocks_read > MAX_BLOCKS:
                raise OfficeportError("The Hangul document has too many paragraphs")
            self.paragraph(p, out, body, state, not body and k == len(paras) - 1)
        return out

    def paragraph(self, p: HPara, out: list, body: bool, state: dict, closing: bool = False) -> None:
        """One paragraph into the model. `closing`: the last of a cell's or a box's list, whose last line takes no
        line spacing below it (Hancom's cell heights leave it out). A table placed as a character takes its own line
        in Hancom's layout: the paragraph is cut there into the part before, the table, and the part after."""
        pp, ps = self.pp(p.shape)
        pp["pStyle"] = str(p.style)
        first_cs = next((it[2] for it in p.items if it[0] == "t"), None)
        if first_cs is None:
            first_cs = p.items[0][-2] if p.items else 0
        mark_rp = self.rp(first_cs if isinstance(first_cs, int) else 0)
        before: list = []  # tables placed at the paragraph's top, the text below them
        segs = [s for s in p.segs if 0 <= s.start] if len(p.segs) <= 20000 else []
        seg_starts = sorted({s.start for s in segs[1:]})
        new_page_at: set = set()
        new_col_at: set = set()
        # where Hancom started a page or a column: a line placed higher than the one before it (the next column
        # while the page has one, else the next page)
        last = top_at = state["last"]
        sec = self.section
        room = (sec.page_height - sec.top - sec.bottom) * 100 if body and sec is not None else 0
        for k, s in enumerate(segs):
            if body and k == 0 and p.brk & 12:
                # a page or column break of the writer's own: the line that drops back up is that break, not
                # another one of Hancom's (a column break in the last column starts the next page)
                if not p.brk & 4 and self.col_index + 1 < self.columns[0]:
                    new_col_at.add(0)
                    self.col_index += 1
                else:
                    new_page_at.add(0)
                    self.col_index = 0
            elif body and s.vpos < last - 1:
                # after a line taller than the room left (a table Hancom split), the next column or page is where
                # the split part went: this layout splits the table there itself, so no break of its own
                spilled = state.get("spilled", False)
                if self.col_index + 1 < self.columns[0]:
                    if not spilled:
                        new_col_at.add(k)
                    self.col_index += 1
                else:
                    if not spilled:
                        new_page_at.add(k)
                    self.col_index = 0
            last = s.vpos + s.height + s.spacing
            state["spilled"] = bool(room) and s.vpos < room < s.vpos + s.height - 50
        state["last"] = last
        # the pieces in order: ("chunk", items, floats, first line, visible) and ("table", Table, its line)
        pieces: list = []
        cur = {"items": [], "floats": [], "first": 0, "visible": False}

        def seg_of(pos: int) -> int:
            k = 0
            while k + 1 < len(segs) and segs[k + 1].start <= pos:
                k += 1
            return k

        for idx, it in enumerate(p.items):
            kind = it[0]
            pos = it[-1]
            items = cur["items"]
            if kind == "ctl":
                obj, cs = it[1], it[2]
                made = self.control(obj, self.rp(cs), before, cur["floats"], items, body)
                if isinstance(made, Table):
                    k = seg_of(pos) if segs else 0
                    if items and items[-1].kind == "br" and items[-1].data == "line":
                        items.pop()
                    # the line before a table placed as a character is not the paragraph's last: Hancom fills it
                    # out as it does any line it wrapped, unless a line break ended it
                    cur["wrapped"] = idx > 0 and p.items[idx - 1][0] != "br"
                    pieces.append(("chunk", cur))
                    pieces.append(("table", made, k))
                    cur = {"items": [], "floats": [], "first": k + 1, "visible": False}
                    if k + 1 < len(segs):
                        nxt = segs[k + 1].start
                        seg_starts[:] = [s for s in seg_starts if s > nxt]
                continue
            cur["visible"] = True
            self.mark_lines(items, seg_starts, pos, mark_rp)
            if kind == "t":
                text = it[1]
                rp = self.rp(it[2])
                # line starts inside this text: cut it there
                cuts = [s - pos for s in seg_starts if pos < s < pos + len(text)]
                at = 0
                for c in cuts:
                    if c > at:
                        self.add_text(items, text[at:c], rp)
                    items.append(Inline("br", "", rp, "line"))
                    at = c
                    seg_starts.remove(c + pos)
                self.add_text(items, text[at:], rp)
            elif kind == "tab":
                items.append(Inline("tab", "", self.rp(it[1])))
            elif kind == "br":
                # a line ended by the writer's own line break is not filled out in a justified paragraph
                cur.setdefault("ragged", set()).add(sum(1 for x in items if x.kind == "br"))
                items.append(Inline("br", "", self.rp(it[1]), "line"))
                # Hancom starts the next line here as well: no second break
                seg_starts[:] = [s for s in seg_starts if s > pos + 1]
        pieces.append(("chunk", cur))
        label = self.label(ps, mark_rp)
        starts_page = 0 in new_page_at or bool(p.brk & 4)
        flow = 0 if starts_page or 0 in new_col_at else state["flow"]
        if before:
            fresh = starts_page or 0 in new_col_at
            if fresh:
                # Hancom began a page or column with this paragraph's table: so does this flow
                out.append(self.breaker("pageBreakBefore" if p.brk & 4 else "softPageBreak" if starts_page
                                        else "softColumnBreak", mark_rp))
                starts_page = False
                new_col_at.discard(0)
                new_page_at.discard(0)
            out.extend(before)
            flow += sum(self.block_height(b) for b in before) * 100
            tall = sum(max(self.reach.get(id(b), 0.0), self.block_height(b)) for b in before) * 100
            top = 0 if fresh else min(top_at, room)
            if room and top + tall > room + 50:
                state["spilled"] = True  # a table that runs past the page: Hancom split it (see above)
        first_piece = True
        for n, piece in enumerate(pieces):
            if piece[0] == "table":
                table, k = piece[1], piece[2]
                if k in new_page_at or k in new_col_at:
                    out.append(self.breaker("softPageBreak" if k in new_page_at else "softColumnBreak", mark_rp))
                    flow = 0
                out.append(table)
                flow += self.block_height(table) * 100
                continue
            chunk = piece[1]
            items = chunk["items"]
            visible = chunk["visible"] or any(it.kind == "img" for it in items)
            lo = chunk["first"]
            hi = pieces[n + 1][2] if n + 1 < len(pieces) else len(segs)
            mine = segs[lo:hi]
            show_label = first_piece and label is not None
            if not visible and not chunk["floats"] and not show_label and (len(pieces) > 1 or before):
                continue  # only tables in it: their lines are the tables'
            pq = dict(pp) if not first_piece else pp
            if chunk.get("wrapped") and pq.get("jc") == "both":
                # filled with room between its words (measured on Hancom's pages); other justified lines keep room
                # after East Asian characters as well, since the stand-in fonts' widths are not Hancom's
                pq["justify_last"] = True
                pq["fill_by"] = "words"
            if chunk.get("ragged"):
                pq["ragged_lines"] = frozenset(chunk["ragged"])
            if not first_piece:
                pq.pop("pageBreakBefore", None)
                pq["ind_first"] = 0.0 if pq.get("ind_first", 0.0) > 0 else pq.get("ind_first", 0.0)
            if mine:
                boxes = [(max((s.height + s.spacing) / 100.0, 0.5), s.baseline / 100.0) for s in mine]
                if closing and hi == len(segs):
                    boxes[-1] = (max(mine[-1].height / 100.0, 0.5), boxes[-1][1])
                pq["line_boxes"] = tuple(boxes)
                pq["fixed_lines"] = True
                pq["sp_before"] = max(0.0, (mine[0].vpos - flow) / 100.0)
                pq["sp_after"] = 0.0
                if lo in new_page_at or (first_piece and starts_page) or lo in new_col_at:
                    # a page's or column's first line: Hancom keeps the room above it (space before included),
                    # carried in the line's own box since a layout drops space before at a page's top
                    if first_piece and p.brk & 4:
                        pq["pageBreakBefore"] = True
                    else:
                        pq["softPageBreak" if lo not in new_col_at else "softColumnBreak"] = True
                    pq["sp_before_top"] = max(0.0, mine[0].vpos / 100.0)
                    pq["sp_before"] = max(0.0, ps.get("prev", 0) / 100.0)
                flow = mine[-1].vpos + mine[-1].height + mine[-1].spacing
                if body:
                    self.mid_breaks(items, {k - lo for k in new_page_at if lo < k < hi},
                                    {k - lo for k in new_col_at if lo < k < hi})
            else:
                if items or show_label:
                    size = max([it.rp.get("sz", 10.0) for it in items if it.rp] or [mark_rp.get("sz", 10.0)])
                    if ps.get("line_kind", 0) == 0:
                        pq["line_boxes"] = ((size * ps.get("line", 160) / 100.0, size * 0.85),)
                    elif ps.get("line_kind") == 1:
                        pq["line_rule"], pq["line"] = "exact", ps.get("line", 1000) / 100.0 * 20
                if first_piece and p.brk & 4:
                    pq["pageBreakBefore"] = True
            for f in chunk["floats"]:
                items.insert(0, Inline("anchor", "", mark_rp, f))
            para = Paragraph(pq, items, mark_rp)
            if show_label:
                para.label = label
            out.append(para)
            first_piece = False
        state["flow"] = flow

    @staticmethod
    def breaker(key: str, rp: dict) -> Paragraph:
        """An empty paragraph of no height that starts a page or a column (before a table that Hancom put there)."""
        return Paragraph({key: True, "line_boxes": ((0.01, 0.0),), "fixed_lines": True}, [], rp)

    @staticmethod
    def mark_lines(items, seg_starts, pos, rp) -> None:
        if seg_starts and seg_starts[0] <= pos and items:
            while seg_starts and seg_starts[0] <= pos:
                seg_starts.pop(0)
            if items[-1].kind != "br":
                items.append(Inline("br", "", rp, "line"))

    @staticmethod
    def mid_breaks(items: list, pages: set, cols: set) -> None:
        """Turns the line breaks that begin Hancom's new pages or columns into page or column breaks."""
        k = 0
        for it in items:
            if it.kind == "br" and it.data == "line":
                k += 1
                if k in pages:
                    it.data = "page"
                elif k in cols:
                    it.data = "column"

    @staticmethod
    def add_text(items: list, text: str, rp: dict) -> None:
        if not text:
            return
        if items and items[-1].kind == "t" and items[-1].rp is rp:
            items[-1].text += text
        else:
            items.append(Inline("t", text, rp))

    def block_height(self, b) -> float:
        """A table's height as Hancom laid it out (its size and its outer margins above and below)."""
        if isinstance(b, Table):
            return self.outer.get(id(b)) or sum(max(r.height, 0.0) for r in b.rows)
        return 0.0

    # controls ----------------------------------------------------------------------------------------------------

    def control(self, obj: HObj, rp: dict, before: list, floats: list, items: list, body: bool):
        kind = obj.kind
        if kind in ("secdef", "coldef") and not body:
            return None
        if kind == "secdef":
            self.section_def(obj)
            self.masters = [self.master_blocks(paras) for _attrs, paras in obj.lists]
            self.hide_master = bool(obj.data.get("hide"))
            return None
        if kind == "coldef":
            self.columns = (obj.data["count"], obj.data["gap"] or 36.0)
            if self.section is not None:
                self.section.columns = min(obj.data["count"], 12)
                self.section.column_space = obj.data["gap"] or 36.0
            return None
        if kind == "table":
            table = self.table(obj)
            if table is None:
                return None
            props = obj.props
            if not props["inline"] and (props["wrap"] in (2, 3) or props["v_rel"] in (0, 1)):
                fl = self.floating(obj, "table")
                fl.blocks = [table]
                floats.append(fl)
                return None
            caption = self.para_list(obj.data.get("caption") or [])
            if props["inline"]:
                if caption:
                    self.note("captions of tables placed as characters (left out)")
                return table
            before.append(table)
            before.extend(caption)
            return None
        if kind == "shape":
            self.shape(obj, rp, floats, items)
            return None
        if kind in ("header", "footer"):
            if self.section is None:
                return None
            blocks = []
            for _attrs, paras in obj.lists:
                blocks += self.para_list(paras)
            which = {0: "default", 1: "even", 2: "default"}.get(obj.data["which"], "default")
            if which == "even":
                self.doc.even_and_odd = True
            group = self.section.headers if kind == "header" else self.section.footers
            group[which] = blocks
            if obj.data["which"] == 0 and self.doc.even_and_odd:
                group["even"] = blocks
            return None
        if kind in ("footnote", "endnote"):
            self.notes += 1
            number = self.notes if kind == "footnote" else len(self.doc.endnotes) + 1
            self.current_note = number
            blocks = []
            for _attrs, paras in obj.lists:
                blocks += self.para_list(paras)
            self.current_note = None
            if kind == "footnote":
                nid = f"hwpf{self.notes}"
                self.doc.footnotes[nid] = blocks
                items.append(Inline("fn", str(number), {**rp, "vert": "superscript"}, nid))
            else:
                if len(self.doc.endnotes) < 10000:
                    self.doc.endnotes.append(blocks)
                items.append(Inline("t", str(number), {**rp, "vert": "superscript"}))
            return None
        if kind == "autonum":
            t = obj.data["type"]
            if t == 0:
                items.append(Inline("page", "", rp))
            elif t in (1, 2) and self.current_note is not None:
                items.append(Inline("t", str(self.current_note), rp))
            else:
                n = self.auto.get(t, 0) + 1
                self.auto[t] = n
                items.append(Inline("t", number_text(n, obj.data.get("format", 0)), rp))
            return None
        if kind == "pagenum":
            self.page_number(obj, rp)
            return None
        if kind == "newnum" and obj.data["type"] == 0 and self.section is not None and obj.data["number"]:
            self.section.page_start = obj.data["number"]
        return None

    def section_def(self, obj: HObj) -> None:
        s = Section()
        page = obj.data.get("page")
        if page:
            w, h, left, right, top, bottom, header, footer, gutter = (v / 100.0 for v in page)
            if obj.data.get("landscape") and w < h:
                w, h = h, w
            s.page_width = min(max(w, 72.0), 14400.0)
            s.page_height = min(max(h, 72.0), 14400.0)
            s.left, s.right = left + gutter, right
            s.top, s.bottom = top + header, bottom + footer
            s.header, s.footer = top, bottom
            if s.left + s.right > s.page_width - 36 or s.top + s.bottom > s.page_height - 36:
                s.left = s.right = s.top = s.bottom = 72.0
        if obj.data.get("tab"):
            self.doc.default_tab = max(obj.data["tab"] / 100.0, 1.0)
        if obj.data.get("page_start"):
            s.page_start = obj.data["page_start"]
        s.columns, s.column_space = 1, 36.0
        self.section = s
        self.columns = (1, 36.0)
        self.col_index = 0

    def master_blocks(self, paras: list) -> list:
        """A master page's content as header paragraphs that take no room: only its objects, drawn behind the page's
        text; one placed against its paragraph is placed against the text area's top (where the master's paragraph
        starts)."""
        out = []
        for b in self.para_list(paras):
            if not isinstance(b, Paragraph):
                self.note("tables on master pages (left out)")
                continue
            anchors = [it for it in b.items if it.kind == "anchor"]
            if any(it.kind == "t" and it.text.strip() for it in b.items):
                self.note("text on master pages outside boxes (left out)")
            for it in anchors:
                it.data.behind = True
                if it.data.v_rel == "paragraph":
                    it.data.v_rel = "margin"
            if anchors:
                out.append(Paragraph({"jc": "left", "line_boxes": ((0.01, 0.0),), "fixed_lines": True}, anchors,
                                     b.mark_rp))
        return out

    def masters_into(self, s: Section) -> None:
        """The section's master pages under its headers: both pages', or odd and even pages' apart; on the first
        page none when the section hides it there."""
        if not any(self.masters):
            return
        both = self.masters[0]
        odd = self.masters[1] if len(self.masters) > 1 else both
        even = self.masters[2] if len(self.masters) > 2 else both
        hd = s.headers
        default = hd.get("default", [])
        if odd is not even or "even" in hd:
            self.doc.even_and_odd = True
            hd["even"] = even + hd.get("even", default)
        hd["default"] = odd + default
        if self.hide_master and not s.title_page:
            s.title_page = True
            hd["first"] = default
            if "default" in s.footers:
                s.footers["first"] = s.footers["default"]

    def page_number(self, obj: HObj, rp: dict) -> None:
        pos = obj.data["pos"]
        if pos == 0 or self.section is None:
            return
        dash = obj.data.get("dash") or ""
        rp = {**rp, "sz": 10.0, "szCs": 10.0}  # Hancom draws the page number at 10 pt, whatever the control's run
        items = []
        if dash:
            items.append(Inline("t", dash + " ", rp))
        items.append(Inline("page", "", rp))
        if dash:
            items.append(Inline("t", " " + dash, rp))
        jc = {1: "left", 2: "center", 3: "right", 4: "left", 5: "center", 6: "right"}.get(pos, "center")
        para = Paragraph({"jc": jc}, items, rp)
        group = self.section.headers if pos in (1, 2, 3, 7, 9) else self.section.footers
        group.setdefault("default", []).append(para)

    def floating(self, obj: HObj, kind: str) -> Floating:
        pr = obj.props
        h_rel = {0: "page", 1: "margin", 2: "column", 3: "column"}.get(pr["h_rel"], "column")
        v_rel = {0: "page", 1: "margin", 2: "paragraph"}.get(pr["v_rel"], "paragraph")
        h_align = {1: "center", 2: "right", 3: "inside", 4: "outside"}.get(pr["h_align"])
        v_align = {1: "center", 2: "bottom"}.get(pr["v_align"]) if v_rel != "paragraph" else None
        # Hancom's line segments already keep the text clear of the object: nothing more to wrap around
        wrap = "none"
        m = pr["margins"]
        fl = Floating(pr["width"], pr["height"], kind, h_rel, pr["h_off"], h_align, v_rel, pr["v_off"], v_align, wrap,
                      pr["wrap"] == 2, (m[2], m[3]))
        return fl

    def shape(self, obj: HObj, rp: dict, floats: list, items: list) -> None:
        pr = obj.props
        pictures = obj.data.get("pictures") or []
        if obj.data.get("kind") == "$pic" and pictures:
            got = self.src.picture_bytes(pictures[0])
            if got is None or self.pictures >= MAX_PICTURES:
                self.note("pictures that could not be read")
                return
            ext, blob = got
            self.pictures += 1
            name = f"hwp-picture-{self.pictures}.{ext}"
            self.doc.pictures[name] = blob
            w, h = max(pr["width"], 1.0), max(pr["height"], 1.0)
            if pr["inline"]:
                items.append(Inline("img", "￼", rp, Picture(min(w, 14000.0), min(h, 14000.0), name)))
            else:
                fl = self.floating(obj, "picture")
                fl.part = name
                floats.append(fl)
            return
        if obj.lists:
            blocks = []
            for _attrs, paras in obj.lists:
                blocks += self.para_list(paras)
            if pr["inline"]:
                fl = self.floating(obj, "textbox")
                fl.h_rel, fl.v_rel, fl.h_off, fl.v_off = "column", "paragraph", 0.0, 0.0
            else:
                fl = self.floating(obj, "textbox")
            fl.blocks = blocks
            m = obj.lists[0][0].get("margins", (0.0,) * 4)
            fl.insets = (m[0], m[2], m[1], m[3])
            fl.valign = {1: "center", 2: "bottom"}.get(obj.lists[0][0].get("valign", 0), "top")
            draws = obj.data.get("draws") or []
            if obj.data.get("kind") == "$con":
                floats.extend(self.draw_floats(obj))  # the group's drawn parts, then its text over them
            elif draws:
                fl.chart = self.outline_shape(draws[0])  # the box's own line and fill
            floats.append(fl)
            return
        if obj.data.get("draws"):
            floats.extend(self.draw_floats(obj))
            return
        if obj.data.get("kind") == "$lin":
            return
        self.note("drawing objects (not drawn)")

    def draw_floats(self, obj: HObj) -> list:
        """The drawn lines, rectangles and ellipses of a drawing object (a group's parts each at its place, scaled
        from the group's own size to the object's)."""
        pr = obj.props
        gw, gh = obj.data.get("group") or (0, 0)
        sx = pr["width"] / (gw / 100.0) if gw else 1.0
        sy = pr["height"] / (gh / 100.0) if gh else 1.0
        out = []
        for d in obj.data.get("draws") or []:
            shape = self.outline_shape(d)
            if shape is None:
                continue
            if d["rot"] % 180:
                self.note("rotated drawing objects (drawn unrotated)")
            fl = self.floating(obj, "shape")
            if pr["inline"]:
                fl.h_rel, fl.v_rel, fl.h_off, fl.v_off = "column", "paragraph", 0.0, 0.0
            fl.h_off += d["x"] * sx
            fl.v_off += d["y"] * sy
            fl.width = min(max(d["w"] * sx, 0.01), 14400.0)  # a width of 0 would mean the text area's
            fl.height = min(d["h"] * sy, 14400.0)
            fl.chart = shape
            out.append(fl)
        return out

    @staticmethod
    def outline_shape(d: dict) -> Shape | None:
        """The outline a drawn part is painted with: None when it has neither a line nor a fill."""
        if d["line"] is None and d["fill"] is None:
            return None
        color, width = d["line"] or (None, 0.75)
        shape = Shape("rect", d["fill"], color, width)
        if d["geom"] == "line":
            u0, v0, u1, v1 = d.get("ends", (0.0, 0.0, 1.0, 1.0))
            shape.geometry, shape.points, shape.fill = "line", ((u0, v0), (u1, v1)), None
        elif d["geom"] == "ellipse":
            shape.geometry = "ellipse"
        elif d.get("ratio"):
            shape.geometry, shape.radius = "roundRect", d["ratio"] / 100.0
        return shape

    def table(self, obj: HObj) -> Table | None:
        cells = obj.cells
        if not cells:
            return None
        ncols = max(max(c["col"] + c["colspan"] for c, _ in cells), 1)
        nrows = max(max(c["row"] + c["rowspan"] for c, _ in cells), 1)
        if ncols > 256 or nrows > 20000:
            raise _bad("table size")
        # column widths: from cells one column wide, then the rest of the wider cells shared out
        widths: list = [None] * ncols
        for c, _ in cells:
            if c["colspan"] == 1 and widths[c["col"]] is None:
                widths[c["col"]] = c["width"]
        for c, _ in sorted(cells, key=lambda x: x[0]["colspan"]):
            span = range(c["col"], c["col"] + c["colspan"])
            unknown = [k for k in span if widths[k] is None]
            if unknown:
                known = sum(widths[k] for k in span if widths[k] is not None)
                share = max(c["width"] - known, 0.0) / len(unknown)
                for k in unknown:
                    widths[k] = share
        grid = [w if w else 10.0 for w in widths]
        at: dict = {}
        for c, paras in cells:
            at[(c["row"], c["col"])] = (c, paras)
        rows = []
        covered: dict = {}
        for r in range(nrows):
            row_cells = []
            height = 0.0
            col = 0
            while col < ncols:
                found = at.get((r, col))
                if found is not None:
                    c, paras = found
                    blocks = self.para_list(paras, width=sum(grid[col:col + c["colspan"]]))
                    if not blocks:
                        blocks = [Paragraph({}, [], {"sz": 10.0})]
                    cell = Cell(blocks, sum(grid[col:col + c["colspan"]]), c["colspan"],
                                "restart" if c["rowspan"] > 1 else None)
                    self.cell_look(cell, c, obj)
                    for k in range(1, c["rowspan"]):
                        covered[(r + k, col)] = (c, cell)
                    if c["rowspan"] == 1:
                        height = max(height, c["height"])
                    row_cells.append(cell)
                    col += c["colspan"]
                    continue
                cov = covered.get((r, col))
                if cov is not None:
                    c, first = cov
                    cell = Cell([Paragraph({}, [], {"sz": 1.0})], first.width, first.span, "continue",
                                dict(first.borders), first.fill, first.valign, dict(first.margins))
                    row_cells.append(cell)
                    col += c["colspan"]
                    continue
                row_cells.append(Cell([Paragraph({}, [], {"sz": 1.0})], grid[col], 1))
                col += 1
            rows.append(Row(row_cells, height, False, False, obj.data.get("repeat", False) and r == 0))
        m = obj.props["margins"]
        h_align = obj.props.get("h_align", 0) if not obj.props.get("inline") else 0
        indent = obj.props["h_off"] if obj.props.get("h_rel") in (2, 3) and not h_align else 0.0
        table = Table(rows, grid, indent + m[0], {1: "center", 2: "right"}.get(h_align, "left"), {},
                      {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0})
        self.outer[id(table)] = obj.props.get("height", 0.0) + m[2] + m[3]
        # its height as its cells' lines reach (Hancom's stored size can be older than a cell that grew): what says
        # whether Hancom had to split it across pages
        reach: dict = {}
        for c, paras in cells:
            if c["rowspan"] == 1:
                lines = max((s.vpos + s.height for p in paras[:2000] for s in p.segs[:2000]), default=0) / 100.0
                reach[c["row"]] = max(reach.get(c["row"], 0.0), lines + c["margins"][2] + c["margins"][3], c["height"])
        self.reach[id(table)] = sum(reach.values()) + m[2] + m[3]
        return table

    def cell_look(self, cell: Cell, c: dict, obj: HObj) -> None:
        fill = self.info.border_fills.get(c["fill"])
        if fill is not None:
            for edge, v in fill["borders"].items():
                cell.borders[edge] = self.border(v)
            if fill.get("fill") and fill["fill"] != "FFFFFF":
                cell.fill = fill["fill"]
        cell.valign = {1: "center", 2: "bottom"}.get(c["valign"], "top")
        m = c["margins"]
        cell.margins = {"left": m[0], "right": m[1], "top": m[2], "bottom": m[3]}

    # the document ------------------------------------------------------------------------------------------------

    def build(self, sections: list[list[HPara]]) -> None:
        doc = self.doc
        blocks: list = []
        last_section = None
        made: list = []  # (section, its master pages, hidden on its first page)
        for paras in sections:
            self.section = None
            self.masters, self.hide_master = [], False
            body = self.para_list(paras, body=True)
            if self.section is not None and self.section is not last_section:
                made.append((self.section, self.masters, self.hide_master))
            if self.section is None:
                self.section = last_section or Section()
            elif self.section is not last_section:
                # Hancom lets a page's last line keep its line spacing below the text area: so does this layout
                spacing = max((s.spacing for p in paras for s in p.segs[:200]), default=0)
                self.section.bottom = max(self.section.bottom - min(max(spacing, 0) / 100.0, 30.0), 0.0)
            if last_section is not None and blocks:
                # the paragraph that ends the previous section carries it
                for b in reversed(blocks):
                    if isinstance(b, Paragraph):
                        b.section = last_section
                        break
            for which in ("default", "first", "even"):
                if last_section is not None:
                    for group, before in ((self.section.headers, last_section.headers),
                                          (self.section.footers, last_section.footers)):
                        if which not in group and which in before:
                            group[which] = before[which]
            blocks += body
            last_section = self.section
        # master pages after the headers have passed from section to section: each section keeps its own
        for section, masters, hide in made:
            self.masters, self.hide_master = masters, hide
            self.masters_into(section)
        if doc.even_and_odd:
            for section, _m, _h in made:
                for group in (section.headers, section.footers):
                    if "default" in group and "even" not in group:
                        group["even"] = group["default"]
        doc.blocks = blocks
        doc.final_section = last_section or Section()


def _font_table(info: Info) -> dict:
    table = {}
    for lang in LANGS:
        for name in info.faces[lang]:
            if name and name not in table:
                serif = any(k in name for k in ("바탕", "명조", "Batang", "Myeongjo", "Gungsuh", "궁서"))
                table[name] = {"alt": KOREAN_STAND_IN, "family": "roman" if serif else "swiss"}
    return table


def read(path: str | Path) -> Document:
    try:
        data = Path(path).read_bytes() if os.path.getsize(path) <= MAX_SIZE else None
    except OSError as e:
        raise OfficeportError(f"The Hangul document can't be opened ({type(e).__name__})") from None
    if data is None:
        raise OfficeportError("The Hangul document is too large")
    if data.startswith(b"HWP Document File V"):
        raise OfficeportError("HWP 3.0 and earlier Hangul documents are not read")
    try:
        if is_cfb(data):
            src = Hwp5(data)
        elif data[:2] == b"PK":
            src = Hwpx(path)
        else:
            raise OfficeportError("Not a Hangul document")
        src.read_info()
        sections = src.sections()
        doc = Document()
        doc.compat = 15
        doc.font_table = _font_table(src.info)
        Builder(src, doc).build(sections)
        for k, v in src.unsupported.items():
            doc.unsupported[k] += v
        return doc
    except OfficeportError:
        raise
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, zlib.error, UnicodeError, zipfile.BadZipFile) as e:
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The Hangul document can't be read ({type(e).__name__})") from None
