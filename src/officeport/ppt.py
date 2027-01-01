"""PowerPoint 97-2003 presentations (.ppt, .pps, .pot) drawn as pages: one slide a page, at the slide size.

From [MS-PPT] and, for the shapes, [MS-ODRAW]; the container is read by officeport.cfb. The "Current User" stream
points at the last UserEditAtom; the chain of edits and their PersistDirectoryAtoms give where each persist object
lies in the "PowerPoint Document" stream (the newest edit wins). The DocumentContainer gives the slide size
(DocumentAtom), the fonts (FontCollection), the default text style, the slides and masters in order
(SlideListWithText), the footers (HeadersFootersContainer) and the picture store (OfficeArtBStoreContainer, its
pictures in the "Pictures" stream: PNG, JPEG, DIB, TIFF, EMF, WMF). Each slide and master holds its colour scheme,
text styles (TextMasterStyleAtom), background and shapes (OfficeArtDgContainer: groups with their child coordinates,
shapes with their anchors, flips, rotation, preset type or vertices and segments, fills, lines, pictures and text).
Text comes from TextCharsAtom or TextBytesAtom with its paragraph and character runs (StyleTextPropAtom) and ruler.

The reader writes each slide as the PresentationML elements officeport.pptx draws (spTree, spPr, txBody), as
officeport.odp does, so all three share the painter, the text layout and the PDF writer. Hidden slides and notes are
left out; what a deck needs that isn't drawn is counted by name.
"""

from __future__ import annotations

import copy
import math
import re
import struct
import xml.etree.ElementTree as ET
import zlib
from collections import Counter
from pathlib import Path

from . import pptx
from .cfb import CompoundFile
from .errors import OfficeportError
from .fonts import FontBook
from .pptx import A, P, R

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
UNIT = 914400 / 576  # EMU in a master unit (1/576 inch)
MAX_SLIDES = 2000
MAX_DEPTH = 32
MAX_EDITS = 4096
MAX_PICTURE = 256 * 1024 * 1024
MAX_TEXT_RUNS = 100000
NUL = chr(0)

# record types ([MS-PPT] 2.13.24, [MS-ODRAW] 2.2)
RT_DOCUMENT, RT_DOCUMENT_ATOM, RT_SLIDE, RT_SLIDE_ATOM, RT_ENVIRONMENT = 0x03E8, 0x03E9, 0x03EE, 0x03EF, 0x03F2
RT_SLIDE_PERSIST, RT_MAIN_MASTER, RT_SHOW_INFO, RT_DRAWING_GROUP, RT_DRAWING = 0x03F3, 0x03F8, 0x03F9, 0x040B, 0x040C
RT_FONTS, RT_FONT, RT_SCHEME, RT_SLWT = 0x07D5, 0x0FB7, 0x07F0, 0x0FF0
RT_OUTLINE_REF, RT_TEXT_HEADER, RT_CHARS, RT_STYLE, RT_MASTER_STYLE, RT_BYTES = 0x0F9E, 0x0F9F, 0x0FA0, 0x0FA1, 0x0FA3, 0x0FA8
RT_CF_DEFAULT, RT_PF_DEFAULT, RT_RULER, RT_CSTRING = 0x0FA4, 0x0FA5, 0x0FA6, 0x0FBA
RT_PLACEHOLDER, RT_HF, RT_HF_ATOM, RT_USER_EDIT, RT_PERSIST_DIR = 0x0BC3, 0x0FD9, 0x0FDA, 0x0FF5, 0x1772
RT_SLIDE_NUMBER, RT_DATETIME, RT_GENERIC_DATE, RT_HEADER_FIELD, RT_FOOTER_FIELD = 0x0FD8, 0x0FF7, 0x0FF8, 0x0FF9, 0x0FFA
RT_CRYPT = 0x2F14
RT_LIST, RT_PROG_TAGS, RT_PROG_BINARY_TAG, RT_BINARY_TAG_DATA = 0x07D0, 0x1388, 0x138A, 0x138B
RT_STYLE9, RT_OUTLINE_STYLE9, RT_OUTLINE_HEADER9 = 0x0FAC, 0x0FAE, 0x0FAF
RT_BULLETS9, RT_BULLET9 = 0x07F8, 0x07F9
RT_EX_OBJ_LIST, RT_EX_HYPERLINK, RT_EX_HYPERLINK_ATOM = 0x0409, 0x0FD7, 0x0FD3
RT_INTERACTIVE, RT_INTERACTIVE_ATOM, RT_TX_INTERACTIVE = 0x0FF2, 0x0FF3, 0x0FDF
OA_DGG, OA_BSTORE, OA_DG, OA_SPGR, OA_SP, OA_FBSE = 0xF000, 0xF001, 0xF002, 0xF003, 0xF004, 0xF007
OA_FSPGR, OA_FSP, OA_FOPT, OA_TEXTBOX, OA_CHILD_ANCHOR, OA_CLIENT_ANCHOR, OA_CLIENT_DATA = \
    0xF009, 0xF00A, 0xF00B, 0xF00D, 0xF00F, 0xF010, 0xF011
OA_FOPT2, OA_FOPT3 = 0xF121, 0xF122

# properties that hold an IMsoArray ([MS-ODRAW] 2.3.6: vertices, segments, connection sites, handles, guides,
# inscribed rectangles, ...)
ARRAYS = {0x0145, 0x0146, 0x0151, 0x0152, 0x0153, 0x0154, 0x0155, 0x0156, 0x0157, 0x0158, 0x0197}
NO_COLOR = {0xFFFFFFFF, 0xFEFFFFFF}  # no colour at all: the second is how LibreOffice writes a clear fill to .rtf
# shape types ([MS-ODRAW] 2.4.24 MSOSPT) drawn by the DrawingML preset of the same shape
PRESETS = {1: "rect", 2: "roundRect", 3: "ellipse", 4: "diamond", 5: "triangle", 6: "rtTriangle", 7: "parallelogram",
           8: "trapezoid", 9: "hexagon", 10: "octagon", 11: "plus", 12: "star5", 13: "rightArrow", 15: "homePlate",
           16: "cube", 17: "wedgeRoundRectCallout", 19: "arc", 20: "line", 21: "plaque", 22: "can", 23: "donut", 32: "straightConnector1",
           33: "bentConnector2", 34: "bentConnector3", 35: "bentConnector4", 36: "bentConnector5",
           37: "curvedConnector2", 38: "curvedConnector3", 39: "curvedConnector4", 40: "curvedConnector5",
           41: "callout1", 42: "callout2", 43: "callout3", 44: "accentCallout1", 45: "accentCallout2",
           46: "accentCallout3", 47: "borderCallout1", 48: "borderCallout2", 49: "borderCallout3",
           50: "accentBorderCallout1", 51: "accentBorderCallout2", 52: "accentBorderCallout3", 53: "ribbon",
           54: "ribbon2", 55: "chevron", 56: "pentagon", 57: "noSmoking", 58: "star8", 59: "star16", 60: "star32",
           61: "wedgeRectCallout", 62: "wedgeRoundRectCallout", 63: "wedgeEllipseCallout", 64: "wave",
           65: "foldedCorner", 66: "leftArrow", 67: "downArrow", 68: "upArrow", 69: "leftRightArrow",
           70: "upDownArrow", 71: "irregularSeal1", 72: "irregularSeal2", 73: "lightningBolt", 74: "heart",
           75: "rect", 76: "quadArrow", 77: "leftArrowCallout", 78: "rightArrowCallout", 79: "upArrowCallout",
           80: "downArrowCallout", 81: "leftRightArrowCallout", 82: "upDownArrowCallout", 83: "quadArrowCallout",
           84: "bevel", 85: "leftBracket", 86: "rightBracket", 87: "leftBrace", 88: "rightBrace",
           89: "leftUpArrow", 90: "bentUpArrow", 91: "bentArrow", 92: "star24", 93: "stripedRightArrow",
           94: "notchedRightArrow", 95: "blockArc", 96: "smileyFace", 97: "verticalScroll", 98: "horizontalScroll",
           99: "circularArrow", 101: "uturnArrow", 102: "curvedRightArrow", 103: "curvedLeftArrow",
           104: "curvedUpArrow", 105: "curvedDownArrow", 106: "cloudCallout", 107: "ellipseRibbon",
           108: "ellipseRibbon2", 109: "flowChartProcess", 110: "flowChartDecision", 111: "flowChartInputOutput",
           112: "flowChartPredefinedProcess", 113: "flowChartInternalStorage", 114: "flowChartDocument",
           115: "flowChartMultidocument", 116: "flowChartTerminator", 117: "flowChartPreparation",
           118: "flowChartManualInput", 119: "flowChartManualOperation", 120: "flowChartConnector",
           121: "flowChartPunchedCard", 122: "flowChartPunchedTape", 123: "flowChartSummingJunction",
           124: "flowChartOr", 125: "flowChartCollate", 126: "flowChartSort", 127: "flowChartExtract",
           128: "flowChartMerge", 130: "flowChartOnlineStorage", 131: "flowChartMagneticTape",
           132: "flowChartMagneticDisk", 133: "flowChartMagneticDrum", 134: "flowChartDisplay", 135: "flowChartDelay",
           176: "flowChartAlternateProcess", 177: "flowChartOffpageConnector", 178: "callout1",
           179: "accentCallout1", 180: "borderCallout1", 181: "accentBorderCallout1", 182: "leftRightUpArrow",
           183: "sun", 184: "moon", 185: "bracketPair", 186: "bracePair", 187: "star4", 188: "doubleWave",
           189: "actionButtonBlank", 190: "actionButtonHome", 191: "actionButtonHelp", 192: "actionButtonInformation",
           193: "actionButtonForwardNext", 194: "actionButtonBackPrevious", 195: "actionButtonEnd",
           196: "actionButtonBeginning", 197: "actionButtonReturn", 198: "actionButtonDocument",
           199: "actionButtonSound", 200: "actionButtonMovie", 202: "rect"}
FORMULA_REFS = 1024 - (1 << 31)  # a smaller coordinate names a formula: 0x80000000 and its number
LINES = {20, 32, 33, 34, 35, 36, 37, 38, 39, 40}
DASHES = ("solid", "sysDash", "sysDot", "sysDashDot", "sysDashDotDot", "dot", "dash", "lgDash", "dashDot",
          "lgDashDot", "lgDashDotDot")
ARROWS = {1: "triangle", 2: "stealth", 3: "diamond", 4: "oval", 5: "arrow"}
ALIGN = ("l", "ctr", "r", "just", "dist", "thaiDist", "justLow")
ANCHOR = {0: ("t", None), 1: ("ctr", None), 2: ("b", None), 3: ("t", "1"), 4: ("ctr", "1"), 5: ("b", "1"),
          6: ("t", None), 7: ("b", None), 8: ("t", "1"), 9: ("b", "1")}
FOOTERS = {7: 0x1, 8: 0x8, 9: 0x20, 10: 0x10}  # master placeholder -> its HeadersFootersAtom flag
TITLE_TYPES = {0, 6}
BODY_TYPES = {1, 5, 7, 8}
DEFAULT_SCHEME = ["FFFFFF", "000000", "808080", "000000", "BBE0E3", "333399", "009999", "99CC00"]


def _bad(what: str) -> OfficeportError:
    return OfficeportError(f"The presentation is damaged ({what})")


class Rec:
    __slots__ = ("a", "b", "inst", "type", "ver")

    def __init__(self, ver, inst, typ, a, b):
        self.ver, self.inst, self.type, self.a, self.b = ver, inst, typ, a, b


def records(data: bytes, a: int, b: int) -> list:
    """The records between a and b: each an 8-byte header (version and instance, type, length) and its body; a
    length past the end is cut at the end."""
    out = []
    b = min(b, len(data))
    while a + 8 <= b:
        vi, typ, ln = struct.unpack_from("<HHI", data, a)
        end = min(a + 8 + ln, b)
        out.append(Rec(vi & 0xF, vi >> 4, typ, a + 8, end))
        a = end
    return out


class Doc:
    """The stream and its record helpers."""

    def __init__(self, data: bytes):
        self.data = data

    def kids(self, rec: Rec) -> list:
        return records(self.data, rec.a, rec.b) if rec.ver == 0xF else []

    def find(self, rec: Rec, typ: int, inst: int | None = None):
        for k in self.kids(rec):
            if k.type == typ and (inst is None or k.inst == inst):
                return k
        return None

    def body(self, rec: Rec) -> bytes:
        return self.data[rec.a:rec.b]

    def at(self, offset: int) -> Rec:
        if offset < 0 or offset + 8 > len(self.data):
            raise _bad("an object lies past the end of the stream")
        return records(self.data, offset, len(self.data))[0]


def adjusts(props: dict) -> list:
    """A shape's eight adjustments, None where it has none of its own."""
    return [_signed(v) if isinstance(v, int) else None for v in (props.get(0x0147 + k) for k in range(8))]


# --- text properties ([MS-PPT] 2.9) -----------------------------------------------------------------------------

def _color_index(data: bytes, p: int):
    r, g, b, index = data[p], data[p + 1], data[p + 2], data[p + 3]
    if index == 0xFE:
        return f"{r:02X}{g:02X}{b:02X}"
    if index < 8:
        return ("scheme", index)
    return None


def read_pf(data: bytes, p: int) -> tuple[dict, int]:
    """A TextPFException: (the paragraph properties it sets, where it ends)."""
    masks = struct.unpack_from("<I", data, p)[0]
    p += 4
    out: dict = {}
    if masks & 0xF:
        flags = struct.unpack_from("<H", data, p)[0]
        p += 2
        for bit, key in ((1, "bullet"), (2, "buHasFont"), (4, "buHasColor"), (8, "buHasSize")):
            if masks & bit:
                out[key] = bool(flags & bit)
    if masks & 0x80:
        out["buChar"] = struct.unpack_from("<H", data, p)[0]
        p += 2
    if masks & 0x10:
        out["buFont"] = struct.unpack_from("<H", data, p)[0]
        p += 2
    if masks & 0x40:
        out["buSize"] = struct.unpack_from("<h", data, p)[0]
        p += 2
    if masks & 0x20:
        out["buColor"] = _color_index(data, p)
        p += 4
    if masks & 0x800:
        out["align"] = struct.unpack_from("<H", data, p)[0]
        p += 2
    for bit, key in ((0x1000, "lnSpc"), (0x2000, "spcBef"), (0x4000, "spcAft"), (0x100, "marL"), (0x400, "indent"),
                     (0x8000, "defTab")):
        if masks & bit:
            out[key] = struct.unpack_from("<h", data, p)[0]
            p += 2
    if masks & 0x100000:
        n = struct.unpack_from("<H", data, p)[0]
        p += 2 + 4 * n
    if masks & 0x10000:
        p += 2
    if masks & 0xE0000:
        p += 2
    if masks & 0x200000:
        p += 2
    if p > len(data):
        raise _bad("paragraph properties")
    return out, p


def read_cf(data: bytes, p: int) -> tuple[dict, int]:
    """A TextCFException: (the character properties it sets, where it ends)."""
    masks = struct.unpack_from("<I", data, p)[0]
    p += 4
    out: dict = {}
    if masks & 0xFFFF:
        style = struct.unpack_from("<H", data, p)[0]
        p += 2
        for bit, key in ((1, "b"), (2, "i"), (4, "u")):
            if masks & bit:
                out[key] = bool(style & bit)
        if masks & 0x3C00:
            out["extra"] = style >> 10 & 15
    for bit, key in ((0x10000, "font"), (0x200000, None), (0x400000, None), (0x800000, "symbol")):
        if masks & bit:
            if key:
                out[key] = struct.unpack_from("<H", data, p)[0]
            p += 2
    if masks & 0x20000:
        out["size"] = struct.unpack_from("<H", data, p)[0]
        p += 2
    if masks & 0x40000:
        out["color"] = _color_index(data, p)
        p += 4
    if masks & 0x80000:
        out["position"] = struct.unpack_from("<h", data, p)[0]
        p += 2
    if p > len(data):
        raise _bad("character properties")
    return out, p


# TextAutoNumberSchemeEnum as DrawingML calls the schemes
NUMBERS = (
    "alphaLcPeriod", "alphaUcPeriod", "arabicParenR", "arabicPeriod", "romanLcParenBoth", "romanLcParenR",
    "romanLcPeriod", "romanUcPeriod", "alphaLcParenBoth", "alphaLcParenR", "alphaUcParenBoth", "alphaUcParenR",
    "arabicParenBoth", "arabicPlain", "romanUcParenBoth", "romanUcParenR", "ea1ChsPlain", "ea1ChsPeriod",
    "circleNumDbPlain", "circleNumWdWhitePlain", "circleNumWdBlackPlain", "ea1ChtPlain", "ea1ChtPeriod",
    "arabic1Minus", "arabic2Minus", "hebrew2Minus", "ea1JpnKorPlain", "ea1JpnKorPeriod", "arabicDbPlain",
    "arabicDbPeriod", "thaiAlphaPeriod", "thaiAlphaParenR", "thaiAlphaParenBoth", "thaiNumPeriod",
    "thaiNumParenR", "thaiNumParenBoth", "hindiAlphaPeriod", "hindiNumPeriod", "ea1JpnChsDbPeriod",
    "hindiNumParenR", "hindiAlpha1Period")


def read_numbers(data: bytes, rec: Rec) -> list:
    """A StyleTextProp9Atom, what PowerPoint 2000 added to a text's runs: the (scheme, first number) of each run,
    ("picture", which of the document's) or None. A character run's "extra" says which it is."""
    p, out = rec.a, []

    def u(size: int) -> int:
        nonlocal p
        p += size
        return int.from_bytes(data[p - size:p], "little")

    while p + 12 <= rec.b and len(out) < MAX_TEXT_RUNS:
        masks = u(4)
        picture = u(2) if masks & 0x800000 else 0xFFFF
        numbered = bool(u(2)) if masks & 0x1000000 else False
        scheme, start = (u(2), u(2)) if masks & 0x2000000 else (3, 1)
        out.append((NUMBERS[scheme] if scheme < len(NUMBERS) else "arabicPeriod", max(start, 1)) if numbered
                   else ("picture", picture) if picture != 0xFFFF else None)
        masks = u(4)
        p += 4 * bool(masks & 0x100000) + 4 * bool(masks & 0x4000000)
        masks = u(4)
        p += sum(size for bit, size in ((0x1, 2), (0x2, 2), (0x4, 2), (0x20, 4), (0x40, 2)) if masks & bit)
        if masks & 0x200:  # smart tags
            tags = u(4)
            p += 4 * tags
    return out


def read_master_style(data: bytes, rec: Rec) -> list:
    """A TextMasterStyleAtom: its levels, each (paragraph properties, character properties)."""
    p = rec.a
    n = min(struct.unpack_from("<H", data, p)[0], 5)
    p += 2
    out = [None] * 5
    for k in range(n):
        level = k
        if rec.inst >= 5:
            level = min(struct.unpack_from("<H", data, p)[0], 4)
            p += 2
        pf, p = read_pf(data, p)
        cf, p = read_cf(data, p)
        out[level] = (pf, cf)
        if p > rec.b:
            raise _bad("text styles")
    return out


def read_ruler(data: bytes, rec: Rec) -> dict:
    """A TextRulerAtom: {level: {"marL": .., "indent": ..}} in master units."""
    p = rec.a
    masks = struct.unpack_from("<I", data, p)[0]
    p += 4
    if masks & 0x2:
        p += 2
    if masks & 0x1:
        p += 2
    if masks & 0x4:
        n = struct.unpack_from("<H", data, p)[0]
        p += 2 + 4 * n
    out: dict = {}
    for k in range(5):
        for bit, key in ((0x8 << k, "marL"), (0x100 << k, "indent")):
            if masks & bit:
                out.setdefault(k, {})[key] = struct.unpack_from("<h", data, p)[0]
                p += 2
    if p > rec.b:
        raise _bad("text ruler")
    return out


def read_style_runs(data: bytes, rec: Rec, length: int) -> tuple[list, list]:
    """A StyleTextPropAtom over text of `length` characters: paragraph runs (count, level, props) then character
    runs (count, props), each covering the text and its final paragraph mark."""
    p, end = rec.a, rec.b
    pfs, cfs = [], []
    total = 0
    while total < length + 1 and p + 6 <= end and len(pfs) < MAX_TEXT_RUNS:
        count, level = struct.unpack_from("<IH", data, p)
        pf, p = read_pf(data, p + 6)
        pfs.append((max(count, 1), min(level, 4), pf))
        total += max(count, 1)
    total = 0
    while total < length + 1 and p + 4 <= end and len(cfs) < MAX_TEXT_RUNS:
        count = struct.unpack_from("<I", data, p)[0]
        cf, p = read_cf(data, p + 4)
        cfs.append((max(count, 1), cf))
        total += max(count, 1)
    return pfs, cfs


# --- shape properties ([MS-ODRAW] 2.3) --------------------------------------------------------------------------

def read_props(data: bytes, rec: Rec, out: dict) -> None:
    """An OfficeArtFOPT (or its secondary and tertiary kin): {property id: value or complex bytes}."""
    p, end = rec.a, rec.b
    entries = []
    for _ in range(rec.inst):
        if p + 6 > end:
            break
        opid, op = struct.unpack_from("<HI", data, p)
        entries.append((opid & 0x3FFF, op, opid & 0x8000))
        p += 6
    for pid, op, complex_ in entries:
        if complex_:
            if pid in ARRAYS and p + 6 <= end:
                # an IMsoArray whose length leaves out its own 6-byte header (as some writers save it)
                n, _alloc, cb = struct.unpack_from("<HHH", data, p)
                if 6 + n * (4 if cb == 0xFFF0 else cb) == op + 6:
                    op += 6
            out[pid] = data[p:min(p + op, end)]
            p += op
        elif (pid & 0x3F) == 0x3F and pid in out and isinstance(out[pid], int):
            out[pid] = merge_bools(out[pid], op)
        else:
            out[pid] = op


def merge_bools(old: int, new: int) -> int:
    use = (new >> 16) & 0xFFFF
    low = ((old & 0xFFFF) & ~use) | (new & use)
    return ((((old >> 16) & 0xFFFF) | use) << 16) | (low & 0xFFFF)


def flag(props: dict, pid: int, bit: int, default: bool) -> bool:
    v = props.get(pid)
    if not isinstance(v, int):
        return default
    use = (v >> 16) & 0xFFFF
    if not use & bit:  # a value bit counts only when its fUse bit is set
        return default
    return bool(v & bit)


def _signed(v: int) -> int:
    return v - (1 << 32) if v >= 1 << 31 else v


def _fixed(v: int) -> float:
    return _signed(v) / 65536.0


def along(shades: list, focus: float) -> list:
    """A gradient's colours (where from 0 to 1, colour), given from its first colour to its second, as they lie across the shape:
    the focus (-1 to 1) is where the second colour stands, the first at the far side of it; below 0 the two change places."""
    shades = sorted(shades, key=lambda one: one[0])
    if focus < 0:
        shades, focus = [(1 - at, one) for at, one in reversed(shades)], -focus
    focus = min(focus, 1.0)
    before = [(at * focus, one) for at, one in shades] if focus > 0.001 else []
    after = [(1 - at * (1 - focus), one) for at, one in reversed(shades)] if focus < 0.999 else []
    return before + after[bool(before):]


def _picture_effects(props: dict) -> list:
    """A picture's colour effects from its blip properties (MS-ODRAW 2.3.23) as DrawingML blip children, which
    pptx.recolor reads: grayscale and black and white from the Blip Boolean Properties (0x013F; each flag counts only
    with its fUse bit), brightness (0x0109, signed, 32768 = 100 %) and contrast (0x0108, 16.16 fixed, 1 = unchanged;
    under 1 lowers it, c = scale - 1, over 1 raises it, c = 1 - 1 / scale) as a:lum, in whole percent as PowerPoint
    sets them. LibreOffice's .ppt copies keep grayscale and brightness/contrast this way (duotone and black and white
    of a metafile it leaves out)."""
    out = []
    flags = props.get(0x013F)
    if isinstance(flags, int):
        if flags & 0x40000 and flags & 0x4:
            out.append(E(A + "grayscl"))
        elif flags & 0x20000 and flags & 0x2:
            out.append(E(A + "biLevel", {"thresh": 50000}))
    bright = props.get(0x0109)
    bright = _signed(bright) / 32768.0 if isinstance(bright, int) else 0.0
    scale = props.get(0x0108)
    scale = scale / 65536.0 if isinstance(scale, int) and scale > 0 else 1.0
    contrast = scale - 1 if scale <= 1 else 1 - 1 / scale
    bright, contrast = (round(min(max(v, -1.0), 1.0) * 100) for v in (bright, contrast))
    if bright or contrast:
        out.append(E(A + "lum", {"bright": bright * 1000, "contrast": contrast * 1000}))
    return out

def _array(blob) -> list:
    """An IMsoArray of points or 16-bit values."""
    if not isinstance(blob, bytes | bytearray) or len(blob) < 6:
        return []
    n, _alloc, cb = struct.unpack_from("<HHH", blob, 0)
    if cb == 0xFFF0:
        cb = 4
    if cb not in (2, 4, 8) or n == 0:
        return []
    n = min(n, (len(blob) - 6) // cb)
    fmt = {2: "<H", 4: "<hh", 8: "<ii"}[cb]
    return [struct.unpack_from(fmt, blob, 6 + k * cb) for k in range(n)]


# --- pictures ([MS-ODRAW] 2.2.23 OfficeArtBlip) --------------------------------------------------------------------

def read_blip(data: bytes, offset: int) -> tuple[str, bytes] | None:
    if offset < 0 or offset + 8 > len(data):
        return None
    vi, typ, ln = struct.unpack_from("<HHI", data, offset)
    inst = vi >> 4
    a, b = offset + 8, min(offset + 8 + ln, len(data))
    uids = 16 * (2 if inst & 1 else 1)
    if typ in (0xF01A, 0xF01B, 0xF01C):
        h = a + uids
        if h + 34 > b:
            return None
        compression = data[h + 32]
        raw = data[h + 34:b]
        if compression == 0:
            try:
                raw = zlib.decompressobj().decompress(raw, MAX_PICTURE)
            except zlib.error:
                return None
        return ({0xF01A: "emf", 0xF01B: "wmf", 0xF01C: "pict"}[typ], raw)
    kinds = {0xF01D: "jpeg", 0xF02A: "jpeg", 0xF01E: "png", 0xF01F: "bmp", 0xF029: "tiff"}
    if typ not in kinds:
        return None
    raw = data[a + uids + 1:b]
    if typ == 0xF01F and len(raw) >= 40:
        size, bits, compression, used = (struct.unpack_from("<I", raw, 0)[0], struct.unpack_from("<H", raw, 14)[0],
                                         struct.unpack_from("<I", raw, 16)[0], struct.unpack_from("<I", raw, 32)[0])
        colors = used or (1 << bits if bits <= 8 else 0)
        start = 14 + size + 4 * colors + (12 if compression == 3 and size == 40 else 0)
        raw = b"BM" + struct.pack("<IHHI", 14 + len(raw), 0, 0, start) + raw
    return (kinds[typ], raw)


# --- the deck -----------------------------------------------------------------------------------------------------

class Master:
    def __init__(self):
        self.scheme = list(DEFAULT_SCHEME)
        self.styles: dict = {}
        self.shapes: list = []  # top-level shape records (OfficeArtSpContainer / OfficeArtSpgrContainer)
        self.background = None
        self.placeholders: dict = {}  # placement id -> (props, anchor)
        self.parent = None  # a title master's main master
        self.flags = 0x7
        self.part = ""


class PptDeck(pptx.Deck):
    """A PowerPoint 97-2003 presentation read into PresentationML parts that officeport.pptx.Painter draws."""

    todays: bool | None = None  # LibreOffice wrote it: whether adjustments that could be old or today's are today's

    def __init__(self, path: str | Path):
        self.cache: dict = {}
        self.themes: dict = {}
        self.unsupported: Counter = Counter()
        self.table_styles: dict = {}
        self.default_style_el = None
        self.blobs: dict = {}
        self.pkg = _Blobs(self.blobs)
        self.slides = []
        self.main = "ppt/presentation.xml"
        self.width, self.height = 720.0, 540.0
        cf = CompoundFile(Path(path).read_bytes())
        if not cf.exists("PowerPoint Document"):
            raise OfficeportError("Not a PowerPoint 97-2003 presentation (no PowerPoint Document stream)")
        if cf.exists("EncryptedSummary"):
            raise OfficeportError("The presentation is encrypted (password protected); it cannot be read")
        self.d = Doc(cf.read("PowerPoint Document"))
        self.pictures = cf.read("Pictures") if cf.exists("Pictures") else b""
        current = cf.read("Current User") if cf.exists("Current User") else b""
        if len(current) >= 20 and struct.unpack_from("<I", current, 12)[0] == 0xF3D1C4DF:
            raise OfficeportError("The presentation is encrypted (password protected); it cannot be read")
        self.persist, doc_ref = self.read_persist(current)
        if doc_ref not in self.persist:
            raise _bad("no document")
        doc = self.d.at(self.persist[doc_ref])
        if doc.type != RT_DOCUMENT:
            raise _bad("the document record")
        self.rid = 0
        self.spids: dict = {}
        self.todays = self.measure() if current[28:40] == b"Current User" else None  # the name LibreOffice puts there
        self.read_document(doc)

    def measure(self) -> bool:
        """Whether the shapes of a file LibreOffice wrote hold today's adjustments where they could be either: as most of
        those that can only be one of them."""
        from . import guides

        votes = {True: 0, False: 0}
        within = records(self.d.data, 0, len(self.d.data))
        while within:
            rec = within.pop()
            kids = self.d.kids(rec)
            if rec.type == OA_SP:
                kind = next((k.inst for k in kids if k.type == OA_FSP), 0)
                props = self.props_of(rec) if kind == 17 or kind in guides.OLD_DEFAULTS else {}
                said = guides.in_todays_measure(kind, adjusts(props))
                if said is not None:
                    votes[said] += 1
            else:
                within += kids
        return votes[True] >= votes[False]

    # --- persist objects -----------------------------------------------------------------------------------

    def read_persist(self, current: bytes) -> tuple[dict, int]:
        data = self.d.data
        start = struct.unpack_from("<I", current, 16)[0] if len(current) >= 20 else None
        if start is None or start + 8 > len(data) or struct.unpack_from("<H", data, start + 2)[0] != RT_USER_EDIT:
            edits = [r.a - 8 for r in records(data, 0, len(data)) if r.type == RT_USER_EDIT]
            if not edits:
                raise OfficeportError("Not a PowerPoint 97-2003 presentation (no edit record)")
            start = edits[-1]
        persist: dict = {}
        doc_ref = None
        seen: set = set()
        off = start
        while off and off not in seen and len(seen) < MAX_EDITS:
            seen.add(off)
            rec = self.d.at(off)
            if rec.type != RT_USER_EDIT or rec.b - rec.a < 28:
                raise _bad("the edit chain")
            last_edit, dir_off, ref = struct.unpack_from("<III", data, rec.a + 8)
            if doc_ref is None:
                doc_ref = ref
            dr = self.d.at(dir_off)
            if dr.type != RT_PERSIST_DIR:
                raise _bad("the persist directory")
            p = dr.a
            while p + 4 <= dr.b:
                w = struct.unpack_from("<I", data, p)[0]
                pid, n = w & 0xFFFFF, w >> 20
                p += 4
                for k in range(n):
                    if p + 4 > dr.b:
                        break
                    persist.setdefault(pid + k, struct.unpack_from("<I", data, p)[0])
                    p += 4
            off = last_edit
        return persist, doc_ref

    def object(self, ref: int, types: tuple):
        off = self.persist.get(ref)
        if off is None:
            return None
        try:
            rec = self.d.at(off)
        except OfficeportError:
            return None
        return rec if rec.type in types else None

    # --- the document ----------------------------------------------------------------------------------------

    def read_document(self, doc: Rec) -> None:
        d = self.d
        data = d.data
        self.fonts: list = []
        self.families: dict = {}  # font -> its lfPitchAndFamily family (1 roman, 2 swiss, 3 modern)
        self.env_styles: dict = {}
        self.env_pf: dict = {}
        self.env_cf: dict = {}
        self.blips: list = []
        self.bullets: dict = {}  # the pictures that paragraphs have as bullets, by number
        self.hf = (0, {})
        self.links: dict = {}  # the presentation's hyperlinks: id -> where it goes
        self.first_number = 1
        slide_list, master_list = [], []
        numbered: list = []  # an outline text's slide and type, and then its StyleTextProp9Atom
        self.outline: dict = {}  # slide persist id -> its outline text groups
        for rec in d.kids(doc):
            if rec.type == RT_DOCUMENT_ATOM and rec.b - rec.a >= 8:
                x, y = struct.unpack_from("<ii", data, rec.a)
                self.width = min(max(x / 8.0, 72.0), 14400.0)
                self.height = min(max(y / 8.0, 72.0), 14400.0)
                if rec.b - rec.a >= 34:
                    self.first_number = struct.unpack_from("<H", data, rec.a + 32)[0]
            elif rec.type == RT_ENVIRONMENT:
                for e in d.kids(rec):
                    if e.type == RT_FONTS:
                        for f in d.kids(e):
                            if f.type == RT_FONT:
                                name = data[f.a:min(f.a + 64, f.b)].decode("utf-16-le", "replace")
                                name = name.split(NUL)[0].strip() or "Arial"
                                self.fonts.append(name)
                                if f.b - f.a >= 68:
                                    self.families[name] = data[f.a + 67] >> 4
                    elif e.type == RT_MASTER_STYLE:
                        self.env_styles[e.inst] = read_master_style(data, e)
                    elif e.type == RT_CF_DEFAULT:
                        self.env_cf = read_cf(data, e.a)[0]
                    elif e.type == RT_PF_DEFAULT:
                        self.env_pf = read_pf(data, e.a + 2)[0]
            elif rec.type == RT_SLWT:
                target = slide_list if rec.inst == 0 else master_list if rec.inst == 1 else None
                if target is None:
                    continue
                groups = None
                for k in d.kids(rec):
                    if k.type == RT_SLIDE_PERSIST and k.b - k.a >= 16:
                        ref, _flags, _texts, sid = struct.unpack_from("<IIIi", data, k.a)
                        target.append((ref, sid))
                        groups = self.outline.setdefault(ref, []) if rec.inst == 0 else None
                    elif groups is not None:
                        if k.type == RT_TEXT_HEADER:
                            groups.append([k])
                        elif groups:
                            groups[-1].append(k)
            elif rec.type == RT_LIST:
                added = self.tagged(rec)
                numbered = [k for r in added if r.type == RT_OUTLINE_STYLE9 for k in d.kids(r)]
                self.bullets = {k.inst: read_blip(data, k.a + 2) for r in added if r.type == RT_BULLETS9
                                for k in d.kids(r) if k.type == RT_BULLET9}
            elif rec.type == RT_HF and rec.inst == 3:
                self.hf = self.read_hf(rec)
            elif rec.type == RT_DRAWING_GROUP:
                self.read_blips(rec)
            elif rec.type == RT_EX_OBJ_LIST:
                self.read_links(rec)
        refs = {sid: ref for ref, sid in slide_list}
        met: dict = {}
        for k, head in enumerate(numbered):
            if head.type == RT_OUTLINE_HEADER9 and head.b - head.a >= 8 and k + 1 < len(numbered):
                sid, ttype = struct.unpack_from("<iI", data, head.a)
                same = [g for g in self.outline.get(refs.get(sid), ()) if g[0].b - g[0].a >= 4
                        and struct.unpack_from("<I", data, g[0].a)[0] == ttype]
                n = met[sid, ttype] = met.get((sid, ttype), -1) + 1
                if n < len(same) and numbered[k + 1].type == RT_STYLE9:
                    same[n].append(numbered[k + 1])
        self.slide_parts = {}  # "slide id" -> its part, for links to it
        kept = [sid for ref, sid in slide_list[:MAX_SLIDES] if self.object(ref, (RT_SLIDE,)) is not None]
        for n, sid in enumerate(kept, 1):
            self.slide_parts[str(sid)] = f"ppt/slides/slide{n}.xml"
        self.masters: dict = {}
        by_id = {sid: ref for ref, sid in master_list}
        for ref, sid in master_list:
            self.master(ref, by_id, sid)
        for number, (ref, _sid) in enumerate(slide_list[:MAX_SLIDES]):
            rec = self.object(ref, (RT_SLIDE,))
            if rec is None:
                self.unsupported["slides missing from the file"] += 1
                continue
            part = f"ppt/slides/slide{len(self.slides) + 1}.xml"
            self.build_slide(rec, ref, part, self.first_number + number, by_id)
            self.slides.append(part)

    def read_links(self, rec: Rec) -> None:
        """The hyperlinks of the external object list ([MS-PPT] 2.10.16 ExHyperlinkContainer)."""
        d = self.d
        for ex in d.kids(rec):
            if ex.type != RT_EX_HYPERLINK:
                continue
            ident, texts = None, {}
            for k in d.kids(ex):
                if k.type == RT_EX_HYPERLINK_ATOM and k.b - k.a >= 4:
                    ident = struct.unpack_from("<I", d.data, k.a)[0]
                elif k.type == RT_CSTRING:
                    texts[k.inst] = d.body(k).decode("utf-16-le", "replace").split(NUL)[0]
            if ident is None:
                continue
            address, place = texts.get(1, ""), texts.get(3, "")
            m = re.match(r"(\d+),\d+,", place)  # a slide: "its id,its number,its title"
            if not address and m:
                self.links[ident] = "#" + m.group(1)
            elif address:
                self.links[ident] = address + (f"#{place}" if place else "")

    def interactive(self, rec: Rec, ctx: dict) -> str | None:
        """Where a mouse click goes ([MS-PPT] 2.6.8 InteractiveInfoAtom); None for the actions that run something."""
        atom = self.d.find(rec, RT_INTERACTIVE_ATOM)
        if rec.inst != 0 or atom is None or atom.b - atom.a < 12:  # instance 1: the pointer passing over
            return None
        _sound, ident, action, _verb, jump = struct.unpack_from("<IIBBB", self.d.data, atom.a)
        if action == 4:
            return self.links.get(ident)
        if action == 3:
            parts = list(self.slide_parts)
            here = next((k for k, p in enumerate(self.slide_parts.values()) if p == ctx.get("part")), None)
            to = {1: None if here is None else here + 1, 2: None if here is None else here - 1, 3: 0, 4: len(parts) - 1}.get(jump)
            return "#" + parts[to] if to is not None and 0 <= to < len(parts) else None
        return None

    def read_hf(self, rec: Rec) -> tuple:
        flags, texts = 0, {}
        for k in self.d.kids(rec):
            if k.type == RT_HF_ATOM and k.b - k.a >= 4:
                flags = struct.unpack_from("<H", self.d.data, k.a + 2)[0]
            elif k.type == RT_CSTRING:
                texts[k.inst] = self.d.body(k).decode("utf-16-le", "replace")
        return flags, texts

    def read_blips(self, rec: Rec) -> None:
        d = self.d
        dgg = d.find(rec, OA_DGG)
        store = d.find(dgg, OA_BSTORE) if dgg is not None else None
        for k in d.kids(store) if store is not None else []:
            found = None
            if k.type == OA_FBSE and k.b - k.a >= 36:
                size, _refs, delay = struct.unpack_from("<III", d.data, k.a + 20)
                name_len = d.data[k.a + 33]
                inner = k.a + 36 + name_len
                if size and inner + 8 <= k.b:
                    found = read_blip(d.data, inner)
                elif delay != 0xFFFFFFFF:
                    found = read_blip(self.pictures, delay)
            elif 0xF018 <= k.type <= 0xF117:
                found = read_blip(d.data, k.a - 8)
            self.blips.append(found)

    def picture_part(self, pib: int) -> str | None:
        if not 1 <= pib <= len(self.blips) or self.blips[pib - 1] is None:
            if pib:
                self.unsupported["pictures missing from the file"] += 1
            return None
        return self.blob(f"blip{pib}", *self.blips[pib - 1])

    def blob(self, name: str, ext: str, data: bytes) -> str | None:
        if ext == "pict":
            self.unsupported["Macintosh PICT pictures (not drawn)"] += 1
            return None
        name = f"ppt/media/{name}.{ext}"
        self.blobs[name] = data
        return name

    def image_rel(self, pib: int, rels: dict, bullet: bool = False) -> str | None:
        if bullet:
            name = self.blob(f"bullet{pib}", *self.bullets[pib]) if self.bullets.get(pib) else None
        else:
            name = self.picture_part(pib)
        if name is None:
            return None
        self.rid += 1
        rid = f"rImg{self.rid}"
        rels[rid] = (REL + "image", name)
        return rid

    # --- masters and slides ----------------------------------------------------------------------------------

    def read_sheet(self, rec: Rec, m: Master) -> None:
        """What masters and slides share: the colour scheme, text styles and the drawing."""
        d = self.d
        for k in d.kids(rec):
            if k.type == RT_SCHEME and k.inst == 1 and k.b - k.a >= 32:
                m.scheme = [d.data[k.a + 4 * i:k.a + 4 * i + 3].hex().upper() for i in range(8)]
            elif k.type == RT_MASTER_STYLE:
                m.styles[k.inst] = read_master_style(d.data, k)
            elif k.type == RT_SLIDE_ATOM and k.b - k.a >= 22:
                m.master_ref = struct.unpack_from("<i", d.data, k.a + 12)[0]
                m.flags = struct.unpack_from("<H", d.data, k.a + 20)[0]
            elif k.type == RT_SHOW_INFO and k.b - k.a >= 12:
                m.hidden = bool(struct.unpack_from("<H", d.data, k.a + 10)[0] & 0x4)
            elif k.type == RT_HF:
                m.hf = self.read_hf(k)
            elif k.type == RT_DRAWING:
                dg = d.find(k, OA_DG)
                for g in d.kids(dg) if dg is not None else []:
                    if g.type == OA_SPGR:
                        kids = d.kids(g)
                        m.shapes.extend(kids[1:])
                    elif g.type == OA_SP:
                        m.background = g

    def master(self, ref: int, by_id: dict, sid: int, depth: int = 0):
        if ref in self.masters:
            return self.masters[ref]
        rec = self.object(ref, (RT_MAIN_MASTER, RT_SLIDE))
        m = Master()
        self.masters[ref] = m
        if rec is None:
            return m
        m.master_ref = 0
        self.read_sheet(rec, m)
        if rec.type == RT_SLIDE and m.master_ref in by_id and depth < 4:
            m.parent = self.master(by_id[m.master_ref], by_id, m.master_ref, depth + 1)
        for sp in m.shapes:
            info = self.shape_info(sp, m)
            if info and info["ph"]:
                m.placeholders.setdefault(info["ph"], info)
        k = len([x for x in self.masters.values() if x.part]) + 1
        m.part = f"ppt/slideMasters/slideMaster{k}.xml"
        rels: dict = {}
        tree = E(P + "spTree")
        root = E(P + "sldMaster", None, E(P + "cSld", None, tree))
        bg = self.background(m, rels)
        if bg is not None:
            root[0].insert(0, bg)
        ctx = {"rels": rels, "master": m, "number": 0, "scheme": m.scheme}
        chain = []
        top = m
        while top is not None and len(chain) < 4:
            chain.insert(0, top)
            if not top.flags & 0x1:
                break
            top = top.parent
        for sheet in chain:
            for sp in sheet.shapes:
                self.add(sp, tree, dict(ctx, master=sheet), 0, skip_ph=True)
        layout = m.part.replace("slideMasters/slideMaster", "slideLayouts/slideLayout")
        self.cache[("x", m.part)] = root
        self.cache[("r", m.part)] = rels
        self.cache[("x", layout)] = E(P + "sldLayout", None, E(P + "cSld", None, E(P + "spTree")))
        self.cache[("r", layout)] = {"rMaster": (REL + "slideMaster", m.part)}
        return m

    def background(self, m: Master, rels: dict):
        while m is not None and m.background is None and m.parent is not None:
            m = m.parent
        if m is None or m.background is None:
            return None
        props = self.props_of(m.background)
        fill = self.fill(props, rels, m.scheme, background=True)
        if not fill:
            return None
        return E(P + "bg", None, E(P + "bgPr", None, *fill))

    def build_slide(self, rec: Rec, ref: int, part: str, number: int, by_id: dict) -> None:
        s = Master()
        s.master_ref = 0
        s.hidden = False
        self.read_sheet(rec, s)
        master = self.master(by_id[s.master_ref], by_id, s.master_ref) if s.master_ref in by_id else None
        if master is None and self.masters:
            master = next(iter(self.masters.values()))
        if master is None:
            master = Master()
            self.masters[-1] = master
            master.part = "ppt/slideMasters/slideMaster0.xml"
            self.cache[("x", master.part)] = E(P + "sldMaster", None, E(P + "cSld", None, E(P + "spTree")))
            self.cache[("x", "ppt/slideLayouts/slideLayout0.xml")] = E(P + "sldLayout", None, E(P + "cSld", None,
                                                                                                E(P + "spTree")))
            self.cache[("r", "ppt/slideLayouts/slideLayout0.xml")] = {"rMaster": (REL + "slideMaster", master.part)}
        s.parent = master
        if s.flags & 0x2 or s.scheme == DEFAULT_SCHEME:
            s.scheme = master.scheme
        layout = master.part.replace("slideMasters/slideMaster", "slideLayouts/slideLayout")
        rels = {"rLayout": (REL + "slideLayout", layout)}
        tree = E(P + "spTree")
        sld = E(P + "sld", None, E(P + "cSld", None, tree))
        if s.hidden:
            sld.set("show", "0")
        if not s.flags & 0x1:
            sld.set("showMasterSp", "0")
        if not s.flags & 0x4:
            own = Master()
            own.background, own.scheme = s.background, s.scheme
            bg = self.background(own, rels)
            if bg is not None:
                sld[0].insert(0, bg)
        ctx = {"rels": rels, "part": part, "master": master, "number": number, "scheme": s.scheme, "outline": self.outline.get(ref, []),
               "hf": getattr(s, "hf", None) or self.hf}
        # the master's date, footer and slide number, as this slide shows them
        flags, _texts = ctx["hf"]
        has_own = {self.shape_info(sp, s)["ph"] for sp in s.shapes if self.shape_info(sp, s)}
        done: set = set()
        m = master
        while m is not None:
            for ph, info in m.placeholders.items():
                if ph in FOOTERS and flags & FOOTERS[ph] and ph not in has_own and ph not in done:
                    done.add(ph)
                    self.add(info["rec"], tree, dict(ctx, master=m), 0)
            m = m.parent
        for sp in s.shapes:
            self.add(sp, tree, ctx, 0)
        self.cache[("x", part)] = sld
        self.cache[("r", part)] = rels

    # --- shapes ------------------------------------------------------------------------------------------------

    def props_of(self, sp: Rec) -> dict:
        props: dict = {}
        for k in self.d.kids(sp):
            if k.type in (OA_FOPT, OA_FOPT2, OA_FOPT3):
                read_props(self.d.data, k, props)
        return props

    def tagged(self, rec: Rec) -> list:
        """The records that PowerPoint 2000 added to a shape or to the document (a "___PPT9" tag)."""
        d, out = self.d, []
        for tags in d.kids(rec):
            if tags.type == RT_PROG_TAGS:
                for tag in d.kids(tags):
                    for blob in d.kids(tag) if tag.type == RT_PROG_BINARY_TAG else ():
                        if blob.type == RT_BINARY_TAG_DATA:
                            out += records(d.data, blob.a, blob.b)
        return out

    def shape_info(self, sp: Rec, m: Master) -> dict | None:
        d = self.d
        if sp.type == OA_SPGR:
            kids = d.kids(sp)
            first = kids[0] if kids and kids[0].type == OA_SP else None
            info = self.shape_info(first, m) if first is not None else None
            if info is None:
                return None
            info["group"] = kids[1:]
            return info
        if sp.type != OA_SP:
            return None
        info = {"rec": sp, "type": 0, "flags": 0, "spid": 0, "anchor": None, "child": None, "ph": 0, "text": None,
                "group": None, "fspgr": None, "props": {}}
        numbers: list = []
        for k in d.kids(sp):
            if k.type == OA_FSP and k.b - k.a >= 8:
                info["type"] = k.inst
                info["spid"], info["flags"] = struct.unpack_from("<II", d.data, k.a)
            elif k.type == OA_FSPGR and k.b - k.a >= 16:
                info["fspgr"] = struct.unpack_from("<iiii", d.data, k.a)
            elif k.type in (OA_FOPT, OA_FOPT2, OA_FOPT3):
                read_props(d.data, k, info["props"])
            elif k.type == OA_CHILD_ANCHOR and k.b - k.a >= 16:
                info["child"] = struct.unpack_from("<iiii", d.data, k.a)
            elif k.type == OA_CLIENT_ANCHOR:
                if k.b - k.a >= 16:
                    t, left, r, b = struct.unpack_from("<iiii", d.data, k.a)
                elif k.b - k.a >= 8:
                    t, left, r, b = struct.unpack_from("<hhhh", d.data, k.a)
                else:
                    continue
                info["anchor"] = (left * UNIT, t * UNIT, r * UNIT, b * UNIT)
            elif k.type == OA_CLIENT_DATA:
                ph = d.find(k, RT_PLACEHOLDER)
                if ph is not None and ph.b - ph.a >= 5:
                    info["ph"] = d.data[ph.a + 4]
                info["click"] = d.find(k, RT_INTERACTIVE, 0)
                numbers = [r for r in self.tagged(k) if r.type == RT_STYLE9]
            elif k.type == OA_TEXTBOX:
                info["text"] = d.kids(k)
        if info["text"] is not None:
            info["text"] += numbers
        if info["spid"]:
            self.spids.setdefault(info["spid"], info["props"])
        return info

    def inherited_props(self, info: dict, m: Master) -> dict:
        """A shape's properties over those of the master shape it takes after: its hspMaster, or for a placeholder the
        master's placeholder of the same kind."""
        base = None
        master_spid = info["props"].get(0x0301)
        if isinstance(master_spid, int) and master_spid in self.spids and info["flags"] & 0x20:
            base = self.spids[master_spid]
        ph = info["ph"]
        if base is None and ph >= 11 and m is not None:
            want = {13: (1,), 15: (3, 1), 17: (1,), 14: (2,), 16: (4, 2), 18: (2,), 19: (2,), 20: (2,), 21: (2,),
                    22: (2,), 23: (2,), 24: (2,)}.get(ph, ())
            mm = m
            while mm is not None and base is None:
                for w in want:
                    if w in mm.placeholders:
                        base = mm.placeholders[w]
                        info.setdefault("base_info", base)
                        base = base["props"]
                        break
                mm = mm.parent
        if base is None:
            return info["props"]
        out = dict(base)
        for pid, v in info["props"].items():
            if (pid & 0x3F) == 0x3F and isinstance(v, int) and isinstance(out.get(pid), int):
                out[pid] = merge_bools(out[pid], v)
            else:
                out[pid] = v
        return out

    def add(self, sp: Rec, tree, ctx: dict, depth: int, skip_ph: bool = False, in_group: bool = False) -> None:
        if depth > MAX_DEPTH:
            self.unsupported["groups nested too deep"] += 1
            return
        info = self.shape_info(sp, ctx["master"])
        if info is None or info["flags"] & 0x8:
            return
        if skip_ph and info["ph"]:
            return
        props = self.inherited_props(info, ctx["master"])
        if flag(props, 0x03BF, 0x2, False):
            return
        box = self.box(info, in_group)
        if info["group"] is not None:
            if box is None:
                self.unsupported["groups without a place"] += 1
                return
            gx = info["fspgr"] or (0, 0, 1, 1)
            x, y, w, h, rot = box
            xfrm = E(A + "xfrm", {"rot": int(rot * 60000) or None, "flipH": "1" if info["flags"] & 0x40 else None,
                                  "flipV": "1" if info["flags"] & 0x80 else None},
                     E(A + "off", {"x": int(x), "y": int(y)}), E(A + "ext", {"cx": int(w), "cy": int(h)}),
                     E(A + "chOff", {"x": gx[0], "y": gx[1]}),
                     E(A + "chExt", {"cx": max(gx[2] - gx[0], 1), "cy": max(gx[3] - gx[1], 1)}))
            grp = E(P + "grpSp", None, E(P + "nvGrpSpPr", None, self.named(info, ctx),
                                          E(P + "cNvGrpSpPr"), E(P + "nvPr")), E(P + "grpSpPr", None, xfrm))
            sx, sy = ctx.get("scale", (1.0, 1.0))
            inner = dict(ctx, scale=(sx * w / max(gx[2] - gx[0], 1), sy * h / max(gx[3] - gx[1], 1)))
            for child in info["group"]:
                self.add(child, grp, inner, depth + 1, skip_ph, in_group=True)
            tree.append(grp)
            return
        if box is None:
            return
        pib = props.get(0x0104)
        if isinstance(pib, int) and pib and (info["type"] == 75 or info["flags"] & 0x10 or not info["text"]):
            self.picture(info, props, box, tree, ctx)
            if not info["text"]:
                return
        self.sp(info, props, box, tree, ctx, filled=not (isinstance(pib, int) and pib))

    def box(self, info: dict, in_group: bool):
        if in_group and info["child"] is not None:
            left, t, r, b = info["child"]
        elif info["anchor"] is not None:
            left, t, r, b = info["anchor"]
        elif info["child"] is not None:
            left, t, r, b = info["child"]
        elif info.get("base_info") and info["base_info"]["anchor"] is not None:
            left, t, r, b = info["base_info"]["anchor"]
        else:
            return None
        w, h = r - left, b - t
        rot = _fixed(info["props"].get(0x0004, 0)) % 360.0 if isinstance(info["props"].get(0x0004, 0), int) else 0.0
        if 45 <= rot < 135 or 225 <= rot < 315:
            cx, cy = left + w / 2, t + h / 2
            w, h = h, w
            left, t = cx - w / 2, cy - h / 2
        return (left, t, max(w, 0), max(h, 0), rot)

    def xfrm(self, info: dict, box) -> ET.Element:
        x, y, w, h, rot = box
        return E(A + "xfrm", {"rot": round(rot * 60000) or None, "flipH": "1" if info["flags"] & 0x40 else None,
                              "flipV": "1" if info["flags"] & 0x80 else None},
                 E(A + "off", {"x": round(x), "y": round(y)}),
                 E(A + "ext", {"cx": round(w), "cy": round(h)}))

    def color(self, v, scheme: list, props: dict | None = None) -> str | None:
        """An OfficeArtCOLORREF."""
        if not isinstance(v, int):
            return None
        r, g, b, f = v & 0xFF, (v >> 8) & 0xFF, (v >> 16) & 0xFF, (v >> 24) & 0xFF
        if f & 0x08 and not f & 0x10:
            return scheme[r] if r < len(scheme) else None
        if f & 0x10:
            if r == 0xF0 and props is not None and 0x0181 in props and props.get(0x0181) != v:
                return self.color(props.get(0x0181), scheme)
            self.unsupported["system colours (drawn black)"] += 1
            return "000000"
        return f"{r:02X}{g:02X}{b:02X}"

    def fill(self, props: dict, rels: dict, scheme: list, background: bool = False, default_on: bool = True) -> list:
        if not flag(props, 0x01BF, 0x10, default_on):
            return [E(A + "noFill")]
        kind = props.get(0x0180, 0)
        given = props.get(0x0181)
        if kind == 0 and isinstance(given, int) and given in NO_COLOR:
            return [E(A + "noFill")]
        alpha = _fixed(props[0x0182]) if isinstance(props.get(0x0182), int) else 1.0
        c = self.color(props.get(0x0181, 0xFFFFFF), scheme, props) or "FFFFFF"
        if kind in (2, 3):
            rid = self.image_rel(props.get(0x0186, 0) if isinstance(props.get(0x0186), int) else 0, rels)
            if rid is not None:
                blip = E(A + "blip", {R + "embed": rid})
                return [E(A + "blipFill", None, blip, E(A + "tile") if kind == 2 else E(A + "stretch", None,
                                                                                       E(A + "fillRect")))]
        if 4 <= kind <= 8:
            back = self.color(props.get(0x0183, 0xFFFFFF), scheme, props) or "FFFFFF"
            focus = _signed(props.get(0x018C, 0)) if isinstance(props.get(0x018C, 0), int) else 0
            angle = _fixed(props.get(0x018B, 0)) if isinstance(props.get(0x018B, 0), int) else 0.0
            shades = [(min(max(_signed(at) / 65536.0, 0.0), 1.0), self.color(one, scheme, props) or "FFFFFF")
                      for one, at in (pair for pair in _array(props.get(0x0197))[:64] if len(pair) == 2)]
            stops = [(round(at * 100000), one) for at, one in along(shades if len(shades) > 1 else [(0.0, c), (1.0, back)], focus / 100)]
            gs = E(A + "gsLst", None, *[E(A + "gs", {"pos": p}, _srgb(col, alpha)) for p, col in stops])
            if kind in (4, 7):
                return [E(A + "gradFill", {"rotWithShape": "1"}, gs, E(A + "lin", {"ang": int(((90 - angle) % 360) * 60000),
                                                                                    "scaled": "0"}))]
            return [E(A + "gradFill", {"rotWithShape": "1"}, gs, E(A + "path", {"path": "circle"}))]
        if kind == 1:
            self.unsupported["pattern fills (drawn in their colour)"] += 1
        if kind == 9 and not background:
            return [E(A + "noFill")]
        return [E(A + "solidFill", None, _srgb(c, alpha))]

    def line(self, props: dict, scheme: list, default_on: bool = True) -> ET.Element:
        if not flag(props, 0x01FF, 0x8, default_on):
            return E(A + "ln", None, E(A + "noFill"))
        width = props.get(0x01CB, 9525)
        width = width if isinstance(width, int) and width < 50 * 914400 else 9525
        c = self.color(props.get(0x01C0, 0), scheme, props) or "000000"
        alpha = _fixed(props[0x01C1]) if isinstance(props.get(0x01C1), int) else 1.0
        cap = {0: "rnd", 1: "sq"}.get(props.get(0x01D7))
        ln = E(A + "ln", {"w": width, "cap": cap}, E(A + "solidFill", None, _srgb(c, alpha)))
        dash = props.get(0x01CE, 0)
        if isinstance(dash, int) and 0 < dash < len(DASHES):
            ln.append(E(A + "prstDash", {"val": DASHES[dash]}))
        for pid, size, tag in ((0x01D0, 0x01D2, "headEnd"), (0x01D1, 0x01D4, "tailEnd")):  # its width, then its length
            kind = ARROWS.get(props.get(pid, 0))
            if kind:
                width_kind, length_kind = (("sm", "med", "lg")[min(v, 2)] if isinstance(v, int) else "med"
                                           for v in (props.get(size, 1), props.get(size + 1, 1)))
                ln.append(E(A + tag, {"type": kind, "w": width_kind, "len": length_kind}))
        return ln

    def shadow(self, props: dict, scheme: list) -> list:
        """A shape's shadow ([MS-ODRAW] 2.3.13), drawn when it is a plain copy set to its side."""
        if not flag(props, 0x023F, 0x2, False) or props.get(0x0200, 0) not in (0, 1):
            return []
        across, down = (_signed(props[k]) if isinstance(props.get(k), int) else 25400 for k in (0x0205, 0x0206))
        alpha = _fixed(props[0x0204]) if isinstance(props.get(0x0204), int) else 1.0
        rgb = self.color(props.get(0x0201, 0x808080), scheme, props) or "808080"
        return [E(A + "effectLst", None, E(A + "outerShdw", {
            "dist": round(math.hypot(across, down)), "dir": round(math.degrees(math.atan2(down, across)) % 360 * 60000),
            "algn": "ctr", "rotWithShape": "0"}, _srgb(rgb, alpha)))]

    def geometry(self, info: dict, props: dict, size: tuple = (0.0, 0.0)):
        """A shape's outline: a preset with its adjustments, or its own path. `size`: its box, in points."""
        from . import guides

        kind = info["type"]
        adjust = adjusts(props)
        if kind == 0xFFF and self.todays is not None:
            segments, formulas = props.get(0x0146), props.get(0x0156)
            if isinstance(segments, bytes) and isinstance(formulas, bytes):
                g = guides.from_formulas(segments, formulas, adjust)
                if g is not None:
                    return g
        if kind in (0, 0xFFF) or (kind not in PRESETS and isinstance(props.get(0x0145), bytes)):
            g = self.custom(props, [v or 0 for v in adjust], size)
            if g is not None:
                return g
        said = guides.in_todays_measure(kind, adjust) if self.todays is not None or kind == 17 else False
        if (self.todays if said is None else said) and kind in PRESETS:
            return guides.preset(PRESETS[kind], guides.todays(PRESETS[kind], adjust))
        g = guides.legacy(kind, adjust)
        if g is not None:
            return g
        prst = PRESETS.get(kind)
        if prst is None:
            if kind == 0xFFF:
                if flag(props, 0x01BF, 0x10, True) or flag(props, 0x01FF, 0x8, True):  # one with neither shows nothing
                    self.unsupported["shapes whose kind is not saved (drawn as rectangles)"] += 1
            elif kind:
                self.unsupported[f"shape type {kind} (drawn as a rectangle)"] += 1
            prst = "rect"
        return guides.preset(prst, guides.adjustments(kind, adjust, *size) if size[0] and size[1] else None)

    @staticmethod
    def custom(props: dict, adjust: list, size: tuple = (0.0, 0.0)):
        """An outline of points and segments ([MS-ODRAW] 2.2.52 MSOPATHINFO); a point may be a formula's result."""
        from . import guides

        pts = _array(props.get(0x0145))
        if not pts or len(pts[0]) != 2:
            return None
        left, top, right, bottom = (_signed(v) if isinstance(v, int) else 0 for v in
                                    (props.get(0x0140, 0), props.get(0x0141, 0), props.get(0x0142, 21600), props.get(0x0143, 21600)))
        plain = [p for p in pts if p[0] >= FORMULA_REFS and p[1] >= FORMULA_REFS]
        refs = len(plain) < len(pts)
        if right <= left:  # a box saved empty: the shape's own size in twips with formulas, the points' extent without
            right = left + round(size[0] * 20) if refs else max(x for x, _y in pts)
        if bottom <= top:
            bottom = top + round(size[1] * 20) if refs else max(y for _x, y in pts)
        w, h = max(right - left, 1), max(bottom - top, 1)
        if refs:
            known = guides.binary(props.get(0x0156), adjust, (left, top, w, h))

            def solved(v: int) -> float:
                if v >= FORMULA_REFS:
                    return v
                return known[v + (1 << 31)] if v + (1 << 31) < len(known) else 0.0

            pts = [(solved(x), solved(y)) for x, y in pts]
        pen = guides.Pen(left, top, w, h)
        segs = [s[0] for s in _array(props.get(0x0146)) if len(s) == 1]
        if not segs:
            segs = [0x4000, *([0] * (len(pts) - 1))]
        k = 0
        fill = stroke = True

        def take(count: int) -> list:
            nonlocal k
            k += count
            return [pts[min(i, len(pts) - 1)] for i in range(k - count, k)]

        for s in segs[:65536]:
            kind, count = s >> 13, max(s & 0x1FFF, 1)
            if kind == 0:
                for p in take(min(count, len(pts))):
                    pen.line(p)
            elif kind == 1:
                for _ in range(min(count, len(pts))):
                    pen.curve(*take(3))
            elif kind == 2:
                pen.move(*take(1))
            elif kind == 3:
                pen.close()
            elif kind == 4:
                guides._mark(pen, fill, stroke)
                fill = stroke = True
            elif kind == 5:
                code, count = (s >> 8) & 0x1F, max(s & 0xFF, 1)  # how many points it takes
                if code in (1, 2):
                    for _ in range(max(count // 3, 1)):
                        (cx, cy), (rx, ry), (start, swing) = take(3)
                        pen.arc(cx, cy, rx, ry, start * guides.FD, swing * guides.FD, code == 1)
                elif code in (3, 4, 5, 6):
                    for _ in range(max(count // 4, 1)):
                        pen.boxed_arc(*take(4), code > 4, code in (3, 5))
                elif code in (7, 8):
                    for i in range(count):
                        pen.quarter(*take(1), (code == 7) != bool(i % 2))
                elif code == 9:
                    for _ in range(max(count // 2, 1)):
                        (x0, y0), ((cx, cy), (x1, y1)) = pen.at, take(2)
                        pen.curve((x0 + (cx - x0) * 2 / 3, y0 + (cy - y0) * 2 / 3), (x1 + (cx - x1) * 2 / 3, y1 + (cy - y1) * 2 / 3),
                                  (x1, y1))
                elif code == 10:
                    fill = False
                elif code == 11:
                    stroke = False
            if k > len(pts) + 4 or pen.drawn > 60000:
                break
        guides._mark(pen, fill, stroke)
        return pen.geometry()

    def named(self, info: dict, ctx: dict) -> ET.Element:
        """A shape's id, and the link a click on it follows."""
        target = self.interactive(info["click"], ctx) if info.get("click") is not None else None
        return E(P + "cNvPr", {"id": info["spid"], "name": ""},
                 pptx.click(ctx["rels"], target, self.slide_parts) if target else None)

    def picture(self, info: dict, props: dict, box, tree, ctx: dict) -> None:
        rid = self.image_rel(props[0x0104], ctx["rels"])
        if rid is None:
            return
        blip = E(A + "blip", {R + "embed": rid})
        blip.extend(_picture_effects(props))
        bf = E(P + "blipFill", None, blip)
        crop = {}
        for pid, key in ((0x0100, "t"), (0x0101, "b"), (0x0102, "l"), (0x0103, "r")):
            v = props.get(pid)
            if isinstance(v, int) and v:
                crop[key] = int(_fixed(v) * 100000)
        if crop:
            bf.append(E(A + "srcRect", crop))
        bf.append(E(A + "stretch", None, E(A + "fillRect")))
        sp_pr = E(P + "spPr", None, self.xfrm(info, box), E(A + "prstGeom", {"prst": "rect"}))
        sp_pr.append(self.line(props, ctx["scheme"], default_on=False))
        tree.append(E(P + "pic", None, E(P + "nvPicPr", None, self.named(info, ctx),
                                          E(P + "cNvPicPr"), E(P + "nvPr")), bf, sp_pr))

    def sp(self, info: dict, props: dict, box, tree, ctx: dict, filled: bool = True) -> None:
        kind = info["type"]
        scheme = ctx["scheme"]
        geom = self.geometry(info, props, (box[2] / 12700.0, box[3] / 12700.0))
        geo_ok = flag(props, 0x017F, 0x1, True), flag(props, 0x017F, 0x8, True)
        sp_pr = E(P + "spPr", None, self.xfrm(info, box), geom)
        is_line = kind in LINES
        text_box = kind == 202
        if filled and not is_line and geo_ok[0]:
            sp_pr.extend(self.fill(props, ctx["rels"], scheme, default_on=not text_box and not info["ph"]))
        else:
            sp_pr.append(E(A + "noFill"))
        sp_pr.append(self.line(props, scheme, default_on=(not text_box and not info["ph"])) if geo_ok[1]
                     else E(A + "ln", None, E(A + "noFill")))
        sp_pr.extend(self.shadow(props, scheme))
        el = E(P + "sp", None, E(P + "nvSpPr", None, self.named(info, ctx), E(P + "cNvSpPr"),
                                 E(P + "nvPr")), sp_pr)
        text = info["text"]
        if not text:
            base = info.get("base_info")
            if base is not None and base.get("text") and info["ph"] in FOOTERS:
                text = base["text"]
        tree.append(el)
        if not text:
            return
        turn = props.get(0x0089, 0) if isinstance(props.get(0x0089, 0), int) else 0
        x, y, w, h, rot = box
        if turn in (1, 2, 3) and round(rot + 90 * turn) % 360 == 0:
            # the text turned back against its shape's quarter or half turn (cdirFont): it stands upright, in the text area
            # the insets cut from the unturned shape, about the shape's centre
            sx, sy = ctx.get("scale", (1.0, 1.0))
            ins = [_signed(props[k]) if isinstance(props.get(k), int) else d
                   for k, d in ((0x0081, 91440), (0x0082, 45720), (0x0083, 91440), (0x0084, 45720))]
            tw, th = w - (ins[0] + ins[2]) / sx, h - (ins[1] + ins[3]) / sy
            if tw > 0 and th > 0:
                cx, cy = x + w / 2, y + h / 2
                upright = {**props, 0x0081: 0, 0x0082: 0, 0x0083: 0, 0x0084: 0}
                upright.pop(0x0089, None)
                body = self.text_body(text, info, upright, ctx)
                if body is not None:
                    holder = dict(info, flags=0xA00)
                    tree.append(E(P + "sp", None, E(P + "nvSpPr", None, E(P + "cNvPr", {"id": info["spid"], "name": ""}),
                                                    E(P + "cNvSpPr"), E(P + "nvPr")),
                                  E(P + "spPr", None, self.xfrm(holder, (cx - tw / 2, cy - th / 2, tw, th, 0.0)),
                                    E(A + "prstGeom", {"prst": "rect"}), E(A + "noFill"), E(A + "ln", None, E(A + "noFill"))),
                                  body))
                return
        body = self.text_body(text, info, props, ctx)
        if body is not None:
            el.append(body)

    # --- text ------------------------------------------------------------------------------------------------

    def text_body(self, recs: list, info: dict, props: dict, ctx: dict):
        ctx = dict(ctx, ph=info["ph"])
        d = self.d
        data = d.data
        ttype = 4
        chars = None
        style = None
        ruler: dict = {}
        fields = []
        numbers: list = []
        clicks, last_click = [], None  # (first character, one past the last, the link)
        for k in recs:
            if k.type == RT_OUTLINE_REF and k.b - k.a >= 4:
                idx = struct.unpack_from("<i", data, k.a)[0]
                groups = ctx.get("outline") or []
                if 0 <= idx < len(groups):
                    more = [r for r in recs if r.type in (RT_INTERACTIVE, RT_TX_INTERACTIVE, RT_STYLE9)]
                    return self.text_body([*groups[idx], *more], info, props, ctx)
            elif k.type == RT_TEXT_HEADER and k.b - k.a >= 4:
                ttype = struct.unpack_from("<I", data, k.a)[0]
            elif k.type == RT_CHARS:
                chars = d.body(k).decode("utf-16-le", "replace")
            elif k.type == RT_BYTES:
                chars = d.body(k).decode("latin-1")
            elif k.type == RT_STYLE:
                style = k
            elif k.type == RT_STYLE9:
                numbers = numbers or read_numbers(data, k)
            elif k.type == RT_RULER:
                ruler = read_ruler(data, k)
            elif k.type == RT_INTERACTIVE:
                last_click = self.interactive(k, ctx)
            elif k.type == RT_TX_INTERACTIVE and k.b - k.a >= 8:
                if last_click and len(clicks) < 1000:
                    clicks.append((*struct.unpack_from("<ii", data, k.a), last_click))
                last_click = None
            elif k.type in (RT_SLIDE_NUMBER, RT_DATETIME, RT_GENERIC_DATE, RT_HEADER_FIELD, RT_FOOTER_FIELD) and \
                    k.b - k.a >= 4:
                fields.append((struct.unpack_from("<i", data, k.a)[0], k.type))
        if chars is None:
            return None
        pfs, cfs = read_style_runs(data, style, len(chars)) if style is not None else ([], [])
        # fields: the character at the position stands for the slide number, a date, the header or the footer
        flags, texts = ctx.get("hf") or (0, {})
        out_chars = list(chars)
        for pos, typ in fields:
            if 0 <= pos < len(out_chars):
                if typ == RT_SLIDE_NUMBER:
                    out_chars[pos] = str(ctx.get("number") or "")
                elif typ == RT_FOOTER_FIELD:
                    out_chars[pos] = texts.get(2, "")
                elif typ == RT_HEADER_FIELD:
                    out_chars[pos] = texts.get(1, "")
                else:
                    out_chars[pos] = texts.get(0, "") if flags & 0x4 else ""
        if info["ph"] == 9 and not any(t == RT_FOOTER_FIELD for _p, t in fields) and 2 in texts:
            out_chars = list(texts[2])
            pfs, cfs = pfs[:1], cfs[:1]
        body = E(P + "txBody", None, self.body_pr(props, info), E(A + "lstStyle"))
        m = ctx["master"]
        # paragraphs, each with the paragraph run at its first character, split where the character runs change
        pf_i, pf_left = 0, pfs[0][0] if pfs else 1 << 30
        cf_i, cf_left = 0, cfs[0][0] if cfs else 1 << 30

        records9, turn, last = [], 0, 0  # which of `numbers` each character run has: "extra" counts to 15, then from 0
        for _count, cf in cfs if any(numbers) else ():
            turn += cf.get("extra", 0) < last
            last = cf.get("extra", 0)
            records9.append(numbers[16 * turn + last] if 16 * turn + last < len(numbers) else None)

        def pf_at():
            return pfs[pf_i] if pf_i < len(pfs) else (pfs[-1] if pfs else (1, 0, {}))

        linked: dict = {}  # a character run's properties with a link's

        def cf_at():
            cf = cfs[cf_i][1] if cf_i < len(cfs) else (cfs[-1][1] if cfs else plain)
            k = next((k for k, (a, b, _t) in enumerate(clicks) if a <= i < b), None) if clicks else None
            if k is None:
                return cf
            if (k, id(cf)) not in linked:
                linked[(k, id(cf))] = {**cf, "link": pptx.click(ctx["rels"], clicks[k][2], self.slide_parts)}
            return linked[(k, id(cf))]

        plain: dict = {}
        paras = []
        current = []
        text_now = []
        cf_now = None
        n = len(out_chars)
        para_pf = pf_at()
        para_cf = 0
        for i in range(n + 1):
            ch = out_chars[i] if i < n else "\r"
            cf = cf_at()
            if cf is not cf_now and text_now:
                current.append(("".join(text_now), cf_now))
                text_now = []
            cf_now = cf
            if ch == "\r":
                if text_now:
                    current.append(("".join(text_now), cf_now))
                    text_now = []
                paras.append((para_pf, current, cf_now, records9[para_cf] if para_cf < len(records9) else None))
                current = []
            elif ch == "\x0b":
                if text_now:
                    current.append(("".join(text_now), cf_now))
                    text_now = []
                current.append((None, cf_now))
            elif ch == "\t" or ch >= " " or len(ch) > 1:
                text_now.append(ch)
            # advance the runs by one source character (a field may have become several)
            pf_left -= 1
            if pf_left <= 0 and pf_i < len(pfs):
                pf_i += 1
                pf_left = pfs[pf_i][0] if pf_i < len(pfs) else 1 << 30
            if ch == "\r":
                para_pf = pf_at()
            cf_left -= 1
            if cf_left <= 0 and cf_i < len(cfs):
                cf_i += 1
                cf_left = cfs[cf_i][0] if cf_i < len(cfs) else 1 << 30
            if ch == "\r":
                para_cf = cf_i
        for pf_run, items, end_cf, number in paras:
            body.append(self.paragraph(pf_run, items, end_cf, ttype, ruler, m, ctx, number))
        return body

    def body_pr(self, props: dict, info: dict) -> ET.Element:
        def ins(pid, default):
            v = props.get(pid, default)
            return v if isinstance(v, int) and v < 914400 * 20 else default
        anchor, ctr = ANCHOR.get(props.get(0x0087, 0), ("t", None))
        wrap = "none" if props.get(0x0085) == 2 else "square"
        flow = props.get(0x0088, 0)
        vert = {1: "vert", 2: "vert270", 3: "vert", 5: "wordArtVert"}.get(flow)
        return E(A + "bodyPr", {"lIns": ins(0x0081, 91440), "tIns": ins(0x0082, 45720), "rIns": ins(0x0083, 91440),
                                "bIns": ins(0x0084, 45720), "anchor": anchor, "anchorCtr": ctr, "wrap": wrap,
                                "vert": vert, "rtlCol": "0"})

    def resolve(self, ttype: int, level: int, m: Master, placeholder: bool = True) -> tuple[dict, dict]:
        """The master's style for a text type at a level: paragraph and character properties."""
        pf, cf = dict(self.env_pf), dict(self.env_cf)
        pf.pop("marL", None)
        pf.pop("indent", None)
        base = 0 if ttype in TITLE_TYPES else 1 if ttype in BODY_TYPES else 2 if ttype == 2 else 4
        chain = [base] + ([ttype] if ttype != base and ttype in (5, 6, 7, 8) else [])
        for inst in chain:
            levels = None
            mm = m
            while mm is not None and levels is None:
                levels = mm.styles.get(inst)
                mm = mm.parent
            if levels is None:
                levels = self.env_styles.get(inst)
            # text outside placeholders: its paragraphs (spacing, bullets, margins) follow the document's default
            # style, its sizes too, its typeface and colour the master's (the tuning decks' PowerPoint PDFs: 91 %
            # lines from the document, Calibri from the master)
            doc = self.env_styles.get(4) if inst == 4 and not placeholder else None
            for k in ([0, level] if level else [0]):
                if levels and k < len(levels) and levels[k] is not None:
                    pf.update(levels[k][0])
                    cf.update(levels[k][1])
                if doc and k < len(doc) and doc[k] is not None:
                    pf.update(doc[k][0])
                    cf.update({key: v for key, v in doc[k][1].items() if key not in ("color", "font")})
        return pf, cf

    def text_color(self, v, scheme: list) -> str | None:
        if isinstance(v, tuple):
            return scheme[v[1]] if v[1] < len(scheme) else None
        return v

    def font(self, ref) -> str | None:
        if isinstance(ref, int) and 0 <= ref < len(self.fonts):
            return self.fonts[ref]
        return None

    def paragraph(self, pf_run, items: list, end_cf, ttype: int, ruler: dict, m: Master, ctx: dict,
                  number: tuple | None = None) -> ET.Element:
        _count, level, own_pf = pf_run
        pf, base_cf = self.resolve(ttype, level, m, bool(ctx.get("ph")))
        pf.update(ruler.get(level, {}))
        pf.update(own_pf)
        scheme = ctx["scheme"]
        ppr = E(A + "pPr", {"lvl": level or None})
        # [MS-PPT]'s leftMargin is where the text's lines start, its indent where the first line (and its bullet)
        # starts: DrawingML's marL is the first, its indent the first line's offset from it
        hang = -1
        if "marL" in pf or "indent" in pf:
            rest = pf.get("marL", 0)
            start = pf.get("indent", rest)
            hang = rest - start
            ppr.set("marL", str(int(rest * UNIT)))
            ppr.set("indent", str(int((start - rest) * UNIT)))
        if pf.get("align") is not None and pf["align"] < len(ALIGN):
            ppr.set("algn", ALIGN[pf["align"]])
        if "defTab" in pf and pf["defTab"] > 0:
            ppr.set("defTabSz", str(int(pf["defTab"] * UNIT)))
        for key, tag in (("lnSpc", "lnSpc"), ("spcBef", "spcBef"), ("spcAft", "spcAft")):
            v = pf.get(key)
            if v is None or (key != "lnSpc" and v == 0):
                continue
            if v >= 0:
                ppr.append(E(A + tag, None, E(A + "spcPct", {"val": min(v, 13200) * 1000})))
            else:
                ppr.append(E(A + tag, None, E(A + "spcPts", {"val": int(-v / 8 * 100)})))
        first_cf = dict(base_cf)
        first = next((c for t, c in items if c is not None), end_cf)
        if first:
            first_cf.update(first)
        has_text = any(t for t, _c in items)
        lead = None
        if pf.get("bullet") and has_text:
            ch = pf.get("buChar") or 0x2022
            ch = chr(ch) if 0 < ch < 0x110000 and not 0xD800 <= ch < 0xE000 else "\u2022"
            color = self.text_color(pf["buColor"], scheme) if pf.get("buHasColor") and pf.get("buColor") else None
            face = self.font(pf.get("buFont")) if pf.get("buHasFont") else None
            v = pf.get("buSize") if pf.get("buHasSize") else None
            if hang <= 0 and number is None:
                # no room between the bullet and the text's margin: PowerPoint sets the text right after the bullet
                cf = dict(first_cf)
                if color:
                    cf["color"] = color
                if face:
                    cf["font"] = pf.get("buFont")
                if v:
                    cf["size"] = max(round((cf.get("size") or 18) * v / 100), 1) if v > 0 else min(-v, 4000)
                cf["u"] = False
                lead = E(A + "r", None, self.rpr(cf, scheme), _t(ch))
                ppr.append(E(A + "buNone"))
            else:
                if color:
                    ppr.append(E(A + "buClr", None, _srgb(color)))
                if v:
                    if v > 0:
                        ppr.append(E(A + "buSzPct", {"val": min(max(v, 25), 400) * 1000}))
                    else:
                        ppr.append(E(A + "buSzPts", {"val": min(-v, 4000) * 100}))
                if face:
                    ppr.append(E(A + "buFont", {"typeface": face}))
                picture = self.image_rel(number[1], ctx["rels"], bullet=True) if number and number[0] == "picture" else None
                if picture:
                    ppr.append(E(A + "buBlip", None, E(A + "blip", {R + "embed": picture})))
                elif number and number[0] != "picture":
                    ppr.append(E(A + "buAutoNum", {"type": number[0], "startAt": str(number[1])}))
                else:
                    ppr.append(E(A + "buChar", {"char": ch}))
        else:
            ppr.append(E(A + "buNone"))
        p = E(A + "p", None, ppr)
        if lead is not None:
            p.append(lead)
        for t, c in items:
            cf = dict(base_cf)
            if c:
                cf.update(c)
            if t is None:
                p.append(E(A + "br", None, self.rpr(cf, scheme)))
            else:
                p.append(E(A + "r", None, self.rpr(cf, scheme), _t(t)))
        cf = dict(base_cf)
        if end_cf:
            cf.update(end_cf)
        p.append(self.rpr(cf, scheme, A + "endParaRPr"))
        return p

    def rpr(self, cf: dict, scheme: list, tag: str = A + "rPr") -> ET.Element:
        size = cf.get("size") or 18
        el = E(tag, {"lang": "en-US", "sz": min(max(int(size), 1), 4000) * 100, "b": "1" if cf.get("b") else "0",
                     "i": "1" if cf.get("i") else "0", "u": "sng" if cf.get("u") else None,
                     "baseline": int(cf["position"]) * 1000 if cf.get("position") else None, "dirty": "0"})
        c = self.text_color(cf.get("color"), scheme)
        link = cf.get("link") if tag == A + "rPr" else None
        if link is not None:  # PowerPoint shows a link underlined, in the colour scheme's seventh colour
            c = scheme[6] if len(scheme) > 6 else c
            el.set("u", "sng")
        if c is None:
            c = scheme[1] if len(scheme) > 1 else "000000"
        el.append(E(A + "solidFill", None, _srgb(c)))
        face = self.font(cf.get("font")) or (self.fonts[0] if self.fonts else "Arial")
        el.append(E(A + "latin", {"typeface": face}))
        el.append(E(A + "ea", {"typeface": face}))
        el.append(E(A + "cs", {"typeface": face}))
        if link is not None:
            el.append(copy.deepcopy(link))
        return el


class _Blobs:
    """The pictures, as the painter asks a package for them."""

    def __init__(self, blobs: dict):
        self.blobs = blobs

    def has(self, name: str) -> bool:
        return name in self.blobs

    def read(self, name: str) -> bytes:
        return self.blobs[name]


def E(tag: str, attrib: dict | None = None, *children) -> ET.Element:
    el = ET.Element(tag, {k: str(v) for k, v in (attrib or {}).items() if v is not None})
    for c in children:
        if c is not None:
            el.append(c)
    return el


def _t(text: str) -> ET.Element:
    el = ET.Element(A + "t")
    el.text = text
    return el


def _srgb(rgb: str, alpha: float = 1.0) -> ET.Element:
    el = E(A + "srgbClr", {"val": rgb})
    if alpha < 0.999:
        el.append(E(A + "alpha", {"val": int(max(alpha, 0.0) * 100000)}))
    return el


def layout(path: str | Path, fonts: FontBook | None = None) -> tuple[list, pptx.Painter]:
    deck = PptDeck(path)
    painter = pptx.Painter(deck, fonts)
    table = painter.engine.fonts.table
    for name, family in deck.families.items():
        if family == 1 and name not in table:
            table[name] = {"family": "roman"}  # a serif face that isn't installed stands in as a serif one
    return painter.pages(), painter


