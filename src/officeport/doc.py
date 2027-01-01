"""Reading a Word 97-2003 document (.doc, .dot) into the document model.

Written from Microsoft's [MS-DOC] specification (with [MS-ODRAW] for pictures and [MS-CFB] for the container,
officeport.cfb). The WordDocument stream starts with the FIB, which says where everything else lives in the table
stream (0Table or 1Table): the piece table (Clx) maps character positions to the bytes of the text (8-bit cp1252 or
UTF-16 pieces); character and paragraph properties are runs in 512-byte pages (CHPX and PAPX FKPs) of sprms, applied
over the style sheet's styles; sections (PlcfSed, SEPX), headers and footers (PlcfHdd), footnotes and endnotes, list
numbering (PlfLst, PlfLfo) and fonts (SttbfFfn) each have their own table. Tables are paragraphs marked as in a
table; a row ends with a row mark whose properties hold the cell edges, merges, borders and shading. Fields show
their result, except PAGE and NUMPAGES, which the layout fills in. Inline pictures are read from the Data stream.

Encrypted files are refused with a reason; a macro project is never read. Every offset is checked against its
stream, so a damaged file raises OfficeportError.
"""

from __future__ import annotations

import bisect
import itertools
import os
import struct
import zlib
from pathlib import Path

from . import borders, escher, ppt, textframes
from .cfb import CompoundFile
from .counting import CODES
from .errors import OfficeportError
from .model import Cell, Document, Floating, Inline, Paragraph, Picture, Row, Section, Table, field_link, in_line, shared_columns
from .numbering import Counted, Level, NoteNumbers, field_format, format_number

MAX_SIZE = 256 << 20
MAX_BLOCKS = 400_000
MAX_PICTURES = 5000
ICO = (None, "000000", "0000FF", "00FFFF", "00FF00", "FF00FF", "FF0000", "FFFF00", "FFFFFF", "000080", "008080",
       "008000", "800080", "800000", "808000", "808080", "C0C0C0")
_JC = {0: "left", 1: "center", 2: "right", 3: "both", 4: "both", 5: "both", 7: "both", 8: "both", 9: "both"}
_FAMILY = {1: "roman", 2: "swiss", 3: "modern", 4: "script", 5: "decorative"}
_CHP_BOOL = {0x0835: "b", 0x0836: "i", 0x0837: "strike", 0x083A: "smallCaps", 0x083B: "caps", 0x083C: "v",
             0x085C: "bCs", 0x085D: "iCs", 0x2A53: "dstrike", 0x0800: "_del", 0x085A: "_bidi", 0x0855: "_spec",
             0x0802: "_fldvanish", 0x0838: "_outline", 0x0839: "_shadow"}
_PAP_BOOL = {0x2405: "keepLines", 0x2406: "keepNext", 0x2407: "pageBreakBefore", 0x240C: "no_line_numbers", 0x2416: "intbl", 0x2417: "_ttp",
             0x244B: "_inner_cell", 0x244C: "_inner_ttp", 0x2431: "widowControl", 0x2441: "bidi",
             0x246D: "contextualSpacing", 0x2447: "snapToGrid", 0x245B: "auto_before", 0x245C: "auto_after", 0x2435: "overflowPunct", 0x2437: "autoSpaceDE", 0x2438: "autoSpaceDN"}
_BLIPS = {0xF01A: "emf", 0xF01B: "wmf", 0xF01C: "pict", 0xF01D: "jpg", 0xF01E: "png", 0xF01F: "dib", 0xF029: "tiff",
          0xF02A: "jpg"}


def _bad(what: str) -> OfficeportError:
    return OfficeportError(f"The document is damaged ({what})")


def _u16(b, o):
    if o < 0 or o + 2 > len(b):
        raise _bad("short data")
    return struct.unpack_from("<H", b, o)[0]


def _i16(b, o):
    if o < 0 or o + 2 > len(b):
        raise _bad("short data")
    return struct.unpack_from("<h", b, o)[0]


def _u32(b, o):
    if o < 0 or o + 4 > len(b):
        raise _bad("short data")
    return struct.unpack_from("<I", b, o)[0]


def _i32(b, o):
    if o < 0 or o + 4 > len(b):
        raise _bad("short data")
    return struct.unpack_from("<i", b, o)[0]


def sprms(grpprl: bytes):
    """Yields (sprm, operand) for each property modifier in a grpprl ([MS-DOC] 2.2.5.1: the spra bits give the
    operand's size; variable ones carry their own, sprmTDefTable a 2-byte one)."""
    i, n = 0, len(grpprl)
    while i + 2 <= n:
        op = grpprl[i] | grpprl[i + 1] << 8
        i += 2
        spra = op >> 13
        if spra in (0, 1):
            size = 1
        elif spra in (2, 4, 5):
            size = 2
        elif spra == 3:
            size = 4
        elif spra == 7:
            size = 3
        else:
            if op == 0xD608 or op == 0xD606:
                if i + 2 > n:
                    return
                size = max((grpprl[i] | grpprl[i + 1] << 8) - 1, 0)
                i += 2
            elif op == 0xC615 and i < n and grpprl[i] == 255:
                i += 1
                if i >= n:
                    return
                cdel = grpprl[i]
                at = i + 1 + 4 * cdel
                if at >= n:
                    return
                size = 1 + 4 * cdel + 1 + 3 * grpprl[at]
            else:
                if i >= n:
                    return
                size = grpprl[i]
                i += 1
        if i + size > n:
            return
        yield op, grpprl[i:i + size]
        i += size


def _colorref(v: bytes) -> str | None:
    if len(v) < 4 or v[3] == 0xFF:
        return None
    return f"{v[0]:02X}{v[1]:02X}{v[2]:02X}"


def _brc(v: bytes) -> tuple | None:
    """A border from a Brc (8 bytes) or a Brc80 (4 bytes); None for 'nil' (use the table's)."""
    if len(v) >= 8:
        if v[:8] == b"\xff" * 8:
            return None
        color, width, kind, space = _colorref(v[:4]), v[4], v[5], v[6] & 0x1F
    elif len(v) >= 4:
        if v[:4] == b"\xff" * 4:
            return None
        width, kind, ico, space = v[0], v[1], v[2], v[3] & 0x1F
        color = ICO[ico] if ico < len(ICO) else None
    else:
        return None
    style = borders.DOC.get(kind, "single")
    if style == "none" or width == 0 and kind == 0:
        return ("none", 0.0, 0.0, None)
    return (style, max(width, 2) / 8.0, float(space), color)


def _shd(v: bytes) -> str | None:
    if len(v) >= 10:
        fore, back, pat = _colorref(v[:4]), _colorref(v[4:8]), _u16(v, 8)
    elif len(v) >= 2:
        w = _u16(v, 0)
        fi, bi, pat = w & 0x1F, (w >> 5) & 0x1F, w >> 10
        fore, back = (ICO[fi] if fi < len(ICO) else None), (ICO[bi] if bi < len(ICO) else None)
        if pat == 0x3F:
            pat = 0xFFFF
    else:
        return None
    if pat == 0xFFFF:
        return None
    if pat == 0:
        return back
    if pat == 1:
        return fore or "000000"
    share = {2: 5, 3: 10, 4: 20, 5: 25, 6: 30, 7: 40, 8: 50, 9: 60, 10: 70, 11: 75, 12: 80, 13: 90}.get(pat)
    if share is None:
        return back
    f, b = fore or "000000", back or "FFFFFF"
    mix = [round(int(f[k:k + 2], 16) * share / 100 + int(b[k:k + 2], 16) * (100 - share) / 100) for k in (0, 2, 4)]
    return "".join(f"{c:02X}" for c in mix)


def _tabs(pp: dict, v: bytes, close: bool) -> None:
    """sprmPChgTabsPapx / sprmPChgTabs: tab stops taken away, then added."""
    tabs = {round(t[0] * 20): t for t in pp.get("tabs", ())}
    if not v:
        return
    i = 0
    cdel = v[i]
    i += 1
    dels = [struct.unpack_from("<h", v, i + 2 * k)[0] for k in range(cdel) if i + 2 * k + 2 <= len(v)]
    i += 2 * cdel
    closes = []
    if close:
        closes = [struct.unpack_from("<h", v, i + 2 * k)[0] for k in range(cdel) if i + 2 * k + 2 <= len(v)]
        i += 2 * cdel
    for k, pos in enumerate(dels):
        tol = abs(closes[k]) if k < len(closes) else 0
        for t in [t for t in tabs if abs(t - pos) <= tol]:
            del tabs[t]
    if i >= len(v):
        pp["tabs"] = tuple(sorted(tabs.values()))
        return
    cadd = v[i]
    i += 1
    for k in range(cadd):
        if i + 2 * k + 2 > len(v) or i + 2 * cadd + k >= len(v):
            break
        pos = struct.unpack_from("<h", v, i + 2 * k)[0]
        tbd = v[i + 2 * cadd + k]
        kind = {0: "left", 1: "center", 2: "right", 3: "decimal", 4: "bar"}.get(tbd & 7, "left")
        leader = {1: "dot", 2: "hyphen", 3: "underscore", 4: "heavy", 5: "middleDot"}.get((tbd >> 3) & 7, "none")
        tabs[pos] = (pos / 20.0, kind, leader)
    pp["tabs"] = tuple(sorted(tabs.values()))[:64]


def apply_chp(cp: dict, op: int, v: bytes, base: dict, styles=None) -> None:
    if op in _CHP_BOOL:
        key, x = _CHP_BOOL[op], v[0]
        if x in (0, 1):
            cp[key] = bool(x)
        elif x == 0x80:
            cp[key] = bool(base.get(key))
        elif x == 0x81:
            cp[key] = not base.get(key)
        return
    if op == 0x4A30 and styles is not None:  # sprmCIstd: the character style's properties first
        styles.char_style(_u16(v, 0), cp)
    elif op == 0x2A33 and styles is not None:  # sprmCPlain
        keep = {k: cp[k] for k in ("_spec", "_pic") if k in cp}
        cp.clear()
        cp.update(base)
        cp.update(keep)
    elif op == 0x2A3E:
        cp["u"] = v[0] != 0
    elif op == 0x4A43:
        cp["sz"] = min(max(_u16(v, 0) / 2.0, 1.0), 1638.0)
    elif op == 0x4A61:
        cp["szCs"] = min(max(_u16(v, 0) / 2.0, 1.0), 1638.0)
    elif op == 0x2A42:
        cp["color"] = ICO[v[0]] if v[0] < len(ICO) else None
    elif op == 0x6870:
        cp["color"] = _colorref(v)
    elif op == 0x4A4F:
        cp["f"] = _u16(v, 0)
    elif op == 0x4A50:
        cp["af_eastAsia"] = _u16(v, 0)
    elif op == 0x4A51:
        cp["af_hAnsi"] = _u16(v, 0)
    elif op == 0x4A5E:
        cp["af_cs"] = _u16(v, 0)
    elif op == 0x8840:
        cp["spacing"] = _i16(v, 0) / 20.0
    elif op == 0x2A48:
        cp["vert"] = {1: "superscript", 2: "subscript"}.get(v[0])
    elif op == 0x4845:
        cp["position"] = _i16(v, 0) / 2.0
    elif op == 0x4852:
        cp["scale"] = min(max(_u16(v, 0), 1), 600)
    elif op == 0x484B:
        cp["kern"] = _u16(v, 0) / 2.0
    elif op == 0x6A03:
        cp["_pic"] = _u32(v, 0)
    elif op == 0x6A09 and len(v) >= 4:
        cp["_sym"] = (_u16(v, 0), _u16(v, 2))


def apply_pap(pp: dict, op: int, v: bytes) -> None:
    if op in _PAP_BOOL:
        pp[_PAP_BOOL[op]] = bool(v[0])
    elif op in (0x2403, 0x2461):  # the page's sides (all Word 97 writes), or start and end
        pp["jc"] = _JC.get(v[0], "left")
        pp["_sides"] = op == 0x2403
    elif op == 0x260A:
        pp["ilvl"] = min(v[0], 8)
    elif op == 0x460B:
        pp["ilfo"] = _u16(v, 0)
    elif op in (0x840F, 0x845E):
        pp["ind_left"] = _i16(v, 0) / 20.0
    elif op in (0x840E, 0x845D):
        pp["ind_right"] = _i16(v, 0) / 20.0
    elif op in (0x8411, 0x8460):
        pp["ind_first"] = _i16(v, 0) / 20.0
    elif op == 0x6412:
        line, mult = _i16(v, 0), _i16(v, 2)
        if mult:
            pp["line"], pp["line_rule"] = max(abs(line), 1), "auto"
        elif line >= 0:
            pp["line"], pp["line_rule"] = line, "atLeast"
        else:
            pp["line"], pp["line_rule"] = -line, "exact"
    elif op == 0xA413:
        pp["sp_before"] = _u16(v, 0) / 20.0
    elif op == 0xA414:
        pp["sp_after"] = _u16(v, 0) / 20.0
    elif op == 0x6649:
        pp["itap"] = min(max(_i32(v, 0), 0), 12)
    elif op == 0x664A:
        pp["itap"] = min(max(pp.get("itap", 0) + _i32(v, 0), 0), 12)
    elif op == 0xC60D:
        _tabs(pp, v, False)
    elif op == 0xC615:
        _tabs(pp, v, True)
    elif op in (0x6424, 0x6425, 0x6426, 0x6427, 0xC64E, 0xC64F, 0xC650, 0xC651):
        edge = ("top", "left", "bottom", "right")[(op - 0x6424) if op < 0xC64E else (op - 0xC64E)]
        b = _brc(v)
        if b is not None:
            pp["borders"] = {**pp.get("borders", {}), edge: b}
    elif op in (0x442D, 0xC64D):
        pp["shd"] = _shd(v)
    elif op == 0x2640:
        pp["outline"] = v[0]
    elif op == 0x261B:  # sprmPPc: what a text frame is placed against
        pp["_pc"] = v[0]
    elif op == 0x442C:  # sprmPDcs: a drop capital, and how many lines high
        pp["_dcs"] = _u16(v, 0)
    elif op == 0x2423:  # sprmPWr: how text goes round it
        pp["_wr"] = v[0]
    elif op in (0x8418, 0x8419, 0x841A):  # sprmPDxaAbs, sprmPDyaAbs, sprmPDxaWidth: the frame's place and width
        pp[{0x8418: "_xabs", 0x8419: "_yabs", 0x841A: "_wabs"}[op]] = _i16(v, 0)
    elif op in (0x442B, 0x842E, 0x842F):  # sprmPWHeightAbs, sprmPDyaFromText, sprmPDxaFromText: its height and the room round it
        pp[{0x442B: "_habs", 0x842E: "_dyfrom", 0x842F: "_dxfrom"}[op]] = _u16(v, 0)
    elif (op >> 10) & 7 == 5:  # table properties, read when the row ends
        pp.setdefault("_t", []).append((op, v))


class Styles:
    """The style sheet (STSH): each style's paragraph and character properties, with its base style's below."""

    def __init__(self, tb: bytes, fc: int, lcb: int):
        self.raw: dict[int, tuple] = {}
        self.pp_cache: dict[int, dict] = {}
        self.cp_cache: dict[int, dict] = {}
        self.default_fonts = (0, 0, 0)
        self.line_number: int | None = None  # the character style of line numbers
        if lcb < 2 or fc + lcb > len(tb):
            return
        data = tb[fc:fc + lcb]
        cbshi = _u16(data, 0)
        stshi = data[2:2 + cbshi]
        if len(stshi) < 18:
            return
        cstd, cbbase = _u16(stshi, 0), _u16(stshi, 2)
        self.default_fonts = (_u16(stshi, 12), _u16(stshi, 14), _u16(stshi, 16))
        pos = 2 + cbshi
        for istd in range(min(cstd, 4096)):
            if pos + 2 > len(data):
                break
            cb = _u16(data, pos)
            std = data[pos + 2:pos + 2 + cb]
            pos += 2 + cb
            if cb < 10:
                continue
            stk, base, cupx = _u16(std, 2) & 0xF, _u16(std, 2) >> 4, _u16(std, 4) & 0xF
            at = cbbase
            if at + 2 > len(std):
                continue
            cch = _u16(std, at)
            name = std[at + 2:at + 2 + 2 * cch].decode("utf-16-le", "replace")
            at += 2 + 2 * cch + 2
            upx = []
            for _ in range(cupx):
                at += at & 1
                if at + 2 > len(std):
                    break
                n = _u16(std, at)
                upx.append(std[at + 2:at + 2 + n])
                at += 2 + n
            papx, chpx = b"", b""
            if stk == 1:
                papx = upx[0][2:] if upx else b""
                chpx = upx[1] if len(upx) > 1 else b""
            elif stk == 2:
                chpx = upx[0] if upx else b""
            if stk == 2 and _u16(std, 0) & 0xFFF == 40:
                self.line_number = istd
            self.raw[istd] = (stk, base if base != 0xFFF else None, papx, chpx, name)

    def pp(self, istd: int) -> dict:
        found = self.pp_cache.get(istd)
        if found is None:
            chain = self._chain(istd)
            found = {}
            for s in chain:
                for op, v in sprms(self.raw[s][2]):
                    apply_pap(found, op, v)
            found.pop("_t", None)
            self.pp_cache[istd] = found
        return found

    def cp(self, istd: int) -> dict:
        found = self.cp_cache.get(istd)
        if found is None:
            found = {"sz": 10.0, "szCs": 10.0, "f": self.default_fonts[0], "af_eastAsia": self.default_fonts[1],
                     "af_hAnsi": self.default_fonts[2]}
            for s in self._chain(istd):
                base = dict(found)
                for op, v in sprms(self.raw[s][3]):
                    apply_chp(found, op, v, base)
            self.cp_cache[istd] = found
        return found

    def char_style(self, istd: int, cp: dict) -> dict:
        """Puts a character style's properties over those of the paragraph's style."""
        for s in self._chain(istd):
            if self.raw[s][0] == 2:
                under = dict(cp)
                for op, v in sprms(self.raw[s][3]):
                    apply_chp(cp, op, v, under)
        return cp

    def _chain(self, istd: int) -> list:
        chain: list = []
        cur = istd
        while cur is not None and cur in self.raw and cur not in chain and len(chain) < 64:
            chain.append(cur)
            cur = self.raw[cur][1]
        return chain[::-1]


def _fonts(tb: bytes, fc: int, lcb: int) -> list:
    """SttbfFfn: (name, alternative name, family, symbol charset) per font index."""
    out: list = []
    if lcb < 4 or fc + lcb > len(tb):
        return out
    data = tb[fc:fc + lcb]
    count = _u16(data, 0)
    pos = 4
    for _ in range(min(count, 4096)):
        if pos >= len(data):
            break
        cb = data[pos]
        ffn = data[pos + 1:pos + 1 + cb]
        pos += 1 + cb
        if len(ffn) < 40:
            out.append(("", "", None, False))
            continue
        family = _FAMILY.get((ffn[0] >> 4) & 7)
        chs, alt_at = ffn[3], ffn[4]
        chars = ffn[39:].decode("utf-16-le", "replace")
        name = chars.split("\x00")[0]
        alt = chars[alt_at:].split("\x00")[0] if alt_at else ""
        out.append((name, alt, family, chs == 2))
    return out


_RESTARTS = {0: "continuous", 1: "eachSect", 2: "eachPage"}


class _Touched(dict):
    """A dict that remembers which keys were set (a paragraph's own properties, over its style's)."""

    def __init__(self, *a):
        super().__init__(*a)
        self.touched: set = set()

    def __setitem__(self, k, v):
        self.touched.add(k)
        super().__setitem__(k, v)


class _Builder:
    def __init__(self):
        self.blocks: list = []
        self.cells: list = []
        self.rows: list = []
        self.rtl = False
        self.borders: dict = {}


class Reader:
    def __init__(self, path: str | Path):
        data = Path(path).read_bytes()
        if len(data) > MAX_SIZE:
            raise OfficeportError("The document is too large")
        self.cf = CompoundFile(data)
        if not self.cf.exists("WordDocument"):
            raise OfficeportError("Not a Word document (no WordDocument stream)")
        wd = self.wd = self.cf.read("WordDocument")
        if _u16(wd, 0) != 0xA5EC:
            raise OfficeportError("Not a Word 97-2003 document")
        nfib, flags = _u16(wd, 2), _u16(wd, 0x0A)
        if flags & 0x0100:
            raise OfficeportError("The document is encrypted (password protected); officeport cannot open it")
        if nfib < 0x00C1:
            raise OfficeportError("Documents older than Word 97 are not read")
        table = "1Table" if flags & 0x0200 else "0Table"
        if not self.cf.exists(table):
            raise _bad("no table stream")
        self.tb = self.cf.read(table)
        self.data = self.cf.read("Data") if self.cf.exists("Data") else b""
        csw = _u16(wd, 32)
        lw = 34 + 2 * csw
        cslw = _u16(wd, lw)
        self.rglw = lw + 2
        blob = self.rglw + 4 * cslw
        self.cbfc = _u16(wd, blob)
        self.fcblob = blob + 2
        self.ccp = [_i32(wd, self.rglw + 4 * k) for k in range(3, 11)]  # text, ftn, hdd, (mcr), atn, edn, txbx, hdrtxbx
        self.doc = Document()
        self.marks: list | None = None  # the bookmarks, read when the first text is
        self.link_now: str | None = None  # where the hyperlink around the text being read goes
        self.doc.compat = 11  # Word 97-2003 files lay out as Word's compatibility mode
        self.styles = Styles(self.tb, *self.fclcb(1))
        self.fonts = _fonts(self.tb, *self.fclcb(15))
        for name, alt, family, _sym in self.fonts:
            if name and name not in self.doc.font_table:
                self.doc.font_table[name] = {"alt": alt, "family": family or ""}
        self.read_pieces()
        self.chpx = self.read_fkps(12, False)
        self.papx = self.read_fkps(13, True)
        self.chpx_starts = [r[0] for r in self.chpx]
        self.papx_starts = [r[0] for r in self.papx]
        self.rp_cache: dict = {}
        self.pictures = 0
        self.blocks_read = 0
        self.lists = self.read_lists()
        self.counters: dict = {}
        self.counted: Counted | None = None  # how the last label was counted
        self.note_label = ""  # what the note being read is called
        self.known_levels: dict = {}  # list -> its levels, for that
        dop = self.fclcb(31)
        self.note_rules = [["decimal", 1, "continuous"], ["lowerRoman", 1, "continuous"]]  # footnotes, endnotes
        for rule, count_at, format_at in zip(self.note_rules, (2, 52), (492, 494), strict=True):
            if dop[1] >= count_at + 2 and dop[0] + count_at + 2 <= len(self.tb):
                count = _u16(self.tb, dop[0] + count_at)
                rule[1], rule[2] = count >> 2 or 1, _RESTARTS.get(count & 3, "continuous")
            if dop[1] >= 500 and dop[0] + 500 <= len(self.tb):  # Dop97
                rule[0] = CODES.get(_u16(self.tb, dop[0] + format_at), rule[0])
        if dop[1] >= 516 and dop[0] + 516 <= len(self.tb):  # Dop2000's Copts: fDontUseHTMLParagraphAutoSpacing
            self.doc.add_spacing = bool(self.tb[dop[0] + 512] & 4)
            self.doc.grid_in_tables = not self.tb[dop[0] + 512] & 8  # fDontAdjustLineHeightInTable
        if dop[1] >= 12:
            self.doc.default_tab = max(_u16(self.tb, dop[0] + 10) / 20.0, 1.0) if dop[0] + 12 <= len(self.tb) else 36.0

    # --- tables in the table stream ---------------------------------------------------------------

    def fclcb(self, k: int) -> tuple[int, int]:
        if k >= self.cbfc:
            return 0, 0
        return _u32(self.wd, self.fcblob + 8 * k), _u32(self.wd, self.fcblob + 8 * k + 4)

    def plc(self, k: int, size: int) -> tuple[list, list]:
        """A PLC from the table stream: n+1 character positions and n records of `size` bytes."""
        fc, lcb = self.fclcb(k)
        if lcb < 4 or fc + lcb > len(self.tb):
            return [], []
        n = (lcb - 4) // (4 + size)
        cps = [_i32(self.tb, fc + 4 * i) for i in range(n + 1)]
        at = fc + 4 * (n + 1)
        return cps, [self.tb[at + size * i:at + size * (i + 1)] for i in range(n)]

    def read_pieces(self) -> None:
        fc, lcb = self.fclcb(33)
        if lcb < 5 or fc + lcb > len(self.tb):
            raise _bad("no piece table")
        clx = self.tb[fc:fc + lcb]
        i = 0
        self.prcs = []
        while i < len(clx) and clx[i] == 1:
            n = _u16(clx, i + 1)
            self.prcs.append(clx[i + 3:i + 3 + n])
            i += 3 + n
        if i >= len(clx) or clx[i] != 2:
            raise _bad("piece table")
        size = _u32(clx, i + 1)
        plc = clx[i + 5:i + 5 + size]
        n = (len(plc) - 4) // 12
        if n <= 0:
            raise _bad("empty piece table")
        cps = [_i32(plc, 4 * k) for k in range(n + 1)]
        self.pieces = []  # (cp start, cp end, byte offset, bytes per character, prm grpprl)
        parts = []
        for k in range(n):
            pcd = plc[4 * (n + 1) + 8 * k:4 * (n + 1) + 8 * k + 8]
            fc_ = _u32(pcd, 2)
            prm = _u16(pcd, 6)
            count = cps[k + 1] - cps[k]
            if count < 0 or count > len(self.wd):
                raise _bad("piece")
            if fc_ & 0x40000000:
                start, width = (fc_ & 0x3FFFFFFF) // 2, 1
                text = self.wd[start:start + count].decode("cp1252", "replace")
            else:
                start, width = fc_, 2
                text = self.wd[start:start + 2 * count].decode("utf-16-le", "replace")
            if len(text) < count:
                text += "\r" * (count - len(text))
            grp = b""
            if prm & 1 and (prm >> 1) < len(self.prcs):
                grp = self.prcs[prm >> 1]
            self.pieces.append((cps[k], cps[k + 1], start, width, grp))
            parts.append(text)
        self.text = "".join(parts)
        self.piece_starts = [p[0] for p in self.pieces]

    def fc_of(self, cp: int) -> tuple[int, bytes]:
        k = max(bisect.bisect_right(self.piece_starts, cp) - 1, 0)
        p = self.pieces[k]
        return p[2] + (cp - p[0]) * p[3], p[4]

    def bookmarks(self) -> list:
        """(character position, name) of every bookmark, in order ([MS-DOC] SttbfBkmk and PlcfBkf)."""
        cps, _ = self.plc(22, 4)
        fc, lcb = self.fclcb(21)
        data = self.tb[fc:fc + lcb] if fc + lcb <= len(self.tb) else b""
        if len(data) < 6 or data[:2] != b"\xff\xff":
            return []
        count, extra, at, out = _u16(data, 2), _u16(data, 4), 6, []
        for k in range(min(count, len(cps) - 1)):
            if at + 2 > len(data):
                break
            size = 2 * _u16(data, at)
            name = data[at + 2:at + 2 + size].decode("utf-16-le", "replace")
            at += 2 + size + extra
            if name and name != "_GoBack":
                out.append((cps[k], name))
        return sorted(out)

    def read_fkps(self, k: int, para: bool) -> list:
        """Every run of a PlcBteChpx / PlcBtePapx: (fc start, fc end, istd, grpprl), sorted."""
        fc, lcb = self.fclcb(k)
        out = []
        if lcb < 8 or fc + lcb > len(self.tb):
            return out
        n = (lcb - 4) // 8
        seen = set()
        for i in range(n):
            pn = _u32(self.tb, fc + 4 * (n + 1) + 4 * i) & 0x3FFFFF
            if pn in seen:
                continue
            seen.add(pn)
            page = self.wd[pn * 512:pn * 512 + 512]
            if len(page) < 512:
                raise _bad("property page past the end")
            crun = page[511]
            if 4 * (crun + 1) + (13 if para else 1) * crun > 511:
                raise _bad("property page")
            fcs = struct.unpack_from(f"<{crun + 1}I", page, 0)
            for r in range(crun):
                if para:
                    off = page[4 * (crun + 1) + 13 * r] * 2
                    istd, grp = 0, b""
                    if off:
                        cb = page[off]
                        if cb:
                            body = page[off + 1:off + 1 + 2 * cb - 1]
                        else:
                            cb2 = page[off + 1] if off + 1 < 512 else 0
                            body = page[off + 2:off + 2 + 2 * cb2]
                        if len(body) >= 2:
                            istd, grp = _u16(body, 0), body[2:]
                    out.append((fcs[r], fcs[r + 1], istd, grp))
                else:
                    off = page[4 * (crun + 1) + r] * 2
                    grp = b""
                    if off:
                        cb = page[off]
                        grp = page[off + 1:off + 1 + cb]
                    out.append((fcs[r], fcs[r + 1], 0, grp))
        out.sort(key=lambda r: r[0])
        return out

    def run_at(self, runs: list, starts: list, fc: int):
        k = bisect.bisect_right(starts, fc) - 1
        if k >= 0 and runs[k][0] <= fc < runs[k][1]:
            return runs[k]
        return None

    # --- properties at a character position -------------------------------------------------------

    def para_props(self, cp: int) -> dict:
        fc, prm = self.fc_of(cp)
        run = self.run_at(self.papx, self.papx_starts, fc)
        istd, grp = (run[2], run[3]) if run else (0, b"")
        pp = _Touched(self.styles.pp(istd))
        for op, v in sprms(grp):
            if op == 0x6646 and len(v) >= 4:  # sprmPHugePapx: the properties are in the Data stream
                at = _u32(v, 0)
                if at + 2 <= len(self.data):
                    for op2, v2 in sprms(self.data[at + 2:at + 2 + _u16(self.data, at)]):
                        apply_pap(pp, op2, v2)
                continue
            apply_pap(pp, op, v)
        for op, v in sprms(prm):
            apply_pap(pp, op, v)
        out = dict(pp)
        out["_direct"] = pp.touched
        out["_istd"] = istd
        if out.get("intbl") and not out.get("itap"):
            out["itap"] = 1
        return out

    def char_props(self, cp: int, istd: int) -> tuple:
        """(model rp, internal cp) for the character at cp in a paragraph of style istd."""
        fc, prm = self.fc_of(cp)
        run = self.run_at(self.chpx, self.chpx_starts, fc)
        grp = run[3] if run else b""
        key = (istd, grp, prm)
        found = self.rp_cache.get(key)
        if found is not None:
            return found
        base = self.styles.cp(istd)
        cp_ = dict(base)
        for op, v in sprms(grp):
            apply_chp(cp_, op, v, base, self.styles)
            if op == 0x4A30:  # "as the style has it" and "the opposite of the style" count the character style too
                base = dict(cp_)
        for op, v in sprms(prm):
            if (op >> 10) & 7 == 2:
                apply_chp(cp_, op, v, base, self.styles)
        found = (self.model_rp(cp_), cp_)
        if len(self.rp_cache) < 200_000:
            self.rp_cache[key] = found
        return found

    def font(self, n) -> tuple:
        if n is None or not 0 <= n < len(self.fonts):
            return ("", "", None, False)
        return self.fonts[n]

    def model_rp(self, cp: dict) -> dict:
        rp: dict = {}
        for k, v in cp.items():
            if k.startswith("_") or k in ("f", "af_eastAsia", "af_hAnsi", "af_cs"):
                continue
            if v is None or v is False:
                continue
            rp[k] = v
        face = self.font(cp.get("f"))
        if face[0]:
            rp["font_ascii"] = face[0]
            if face[3]:
                rp["symbol"] = True
        hansi = self.font(cp.get("af_hAnsi", cp.get("f")))
        if hansi[0]:
            rp["font_hAnsi"] = hansi[0]
        for slot in ("eastAsia", "cs"):
            f = self.font(cp.get("af_" + slot))
            if f[0]:
                rp["font_" + slot] = f[0]
        if cp.get("_bidi"):
            rp["rtl"] = True
        rp.setdefault("sz", 10.0)
        rp.setdefault("szCs", rp["sz"])
        return rp

    # --- lists -------------------------------------------------------------------------------------

    def read_lists(self) -> dict:
        lists: dict = {"lst": {}, "lfo": []}
        fc, lcb = self.fclcb(73)
        tb = self.tb
        try:
            if lcb >= 2 and fc + lcb <= len(tb):
                n = _i16(tb, fc)
                at = fc + 2
                lstfs = []
                for _ in range(max(0, min(n, 4096))):
                    lsid = _i32(tb, at)
                    simple = tb[at + 26] & 1
                    lstfs.append((lsid, simple))
                    at += 28
                for lsid, simple in lstfs:
                    levels = []
                    for _ in range(1 if simple else 9):
                        lvl, at = self.read_lvl(at)
                        levels.append(lvl)
                    lists["lst"][lsid] = levels
            fc, lcb = self.fclcb(74)
            if lcb >= 4 and fc + lcb <= len(tb):
                n = _i32(tb, fc)
                lfos = []
                for k in range(max(0, min(n, 8192))):
                    o = fc + 4 + 16 * k
                    lfos.append({"lsid": _i32(tb, o), "count": tb[o + 12], "starts": {}})
                at = fc + 4 + 16 * len(lfos)
                for lfo in lfos:  # every LFO has its LFOData: a cp, then its level overrides
                    at += 4
                    if lfo["count"]:
                        for _ in range(lfo["count"]):
                            start, fl = _i32(tb, at), _u32(tb, at + 4)
                            at += 8
                            if fl & 0x10:
                                lfo["starts"][fl & 0xF] = start
                            if fl & 0x20:
                                _lvl, at = self.read_lvl(at)
                lists["lfo"] = lfos
        except OfficeportError:
            pass
        return lists

    def read_lvl(self, at: int) -> tuple[dict, int]:
        tb = self.tb
        if at + 28 > len(tb):
            raise _bad("list level")
        start, nfc, fl = _i32(tb, at), tb[at + 4], tb[at + 5]
        nums = tb[at + 6:at + 15]
        follow = tb[at + 15]
        cb_chpx, cb_papx, restart = tb[at + 24], tb[at + 25], tb[at + 26]
        at += 28
        papx = tb[at:at + cb_papx]
        at += cb_papx
        chpx = tb[at:at + cb_chpx]
        at += cb_chpx
        cch = _u16(tb, at)
        xst = tb[at + 2:at + 2 + 2 * cch].decode("utf-16-le", "replace")
        at += 2 + 2 * cch
        return {"start": start, "nfc": nfc, "jc": {0: "left", 1: "center", 2: "right"}.get(fl & 3, "left"),
                "legal": bool(fl & 4), "norestart": bool(fl & 8), "nums": [x for x in nums if x],
                "follow": {0: "tab", 1: "space"}.get(follow, "nothing"), "papx": papx, "chpx": chpx,
                "xst": xst, "restart": restart}, at

    def list_level(self, pp: dict):
        ilfo = pp.get("ilfo", 0)
        if not ilfo or ilfo == 2047 or ilfo > len(self.lists["lfo"]):
            return None
        lfo = self.lists["lfo"][ilfo - 1]
        levels = self.lists["lst"].get(lfo["lsid"])
        if not levels:
            return None
        ilvl = min(pp.get("ilvl", 0), len(levels) - 1)
        return lfo, levels, ilvl

    def label(self, pp: dict, mark_cp: dict, istd: int):
        found = self.list_level(pp)
        if found is None:
            return None
        lfo, levels, ilvl = found
        lvl = levels[ilvl]
        key = lfo["lsid"]
        counts = self.counters.setdefault(key, [None] * 9)
        if counts[ilvl] is None:
            counts[ilvl] = lfo["starts"].get(ilvl, lvl["start"])
        else:
            counts[ilvl] += 1
        for k in range(ilvl):  # a level above that no paragraph has used has begun with this one (Word and LibreOffice)
            if counts[k] is None:
                counts[k] = lfo["starts"].get(k, levels[k]["start"])
        for deeper in range(ilvl + 1, 9):
            if deeper < len(levels) and not levels[deeper]["norestart"]:
                counts[deeper] = None
        text = []
        for ch in lvl["xst"]:
            n = ord(ch)
            if n < 9 and lvl["nfc"] != 23:
                level = levels[n] if n < len(levels) else lvl
                value = counts[n] if counts[n] is not None else level["start"]
                text.append(format_number(value, "decimal" if lvl["legal"] else CODES.get(level["nfc"], "decimal")))
            else:
                text.append(ch)
        self.counted = None
        if lvl["nfc"] != 23:
            known = self.known_levels.get(pp["ilfo"])
            if known is None:
                known = self.known_levels[pp["ilfo"]] = {k: Level(
                    CODES.get(v["nfc"], "decimal"), "".join(f"%{ord(ch) + 1}" if ord(ch) < 9 else ch for ch in v["xst"]),
                    lfo["starts"].get(k, v["start"]), bool(v["legal"])) for k, v in enumerate(levels)}
            self.counted = Counted(key, ilvl, known, tuple(counts))
        cp_ = dict(mark_cp)
        base = self.styles.cp(istd)
        for k in ("u", "_del", "v"):
            cp_.pop(k, None)
        for op, v in sprms(lvl["chpx"]):
            apply_chp(cp_, op, v, base)
        rp = self.model_rp(cp_)
        return Inline("t", "".join(text), rp, (lvl["follow"], lvl["jc"]))

    def symbol(self, cpx: dict, rp: dict) -> tuple:
        """A character put in from a font by its number: (its text, its properties)."""
        ftc, code = cpx["_sym"]
        face = self.font(ftc)
        r2 = {**rp, "font_ascii": face[0], "font_hAnsi": face[0]} if face[0] else dict(rp)
        if face[3]:
            r2["symbol"] = True
        return chr(code), r2

    def list_pp(self, pp: dict) -> None:
        """A list level's own indents and tabs come under the paragraph's direct properties."""
        found = self.list_level(pp)
        if found is None:
            return
        lvl = found[1][found[2]]
        own: dict = {}
        for op, v in sprms(lvl["papx"]):
            apply_pap(own, op, v)
        for k, v in own.items():
            if k in ("ind_left", "ind_first", "tabs") and k not in pp.get("_direct", ()):
                pp[k] = v

    # --- pictures ----------------------------------------------------------------------------------

    def picture(self, at: int, rp: dict) -> Inline | None:
        d = self.data
        if self.pictures >= MAX_PICTURES or at + 68 > len(d):
            return None
        lcb, cbh = _i32(d, at), _u16(d, at + 4)
        if lcb < cbh or at + lcb > len(d) or cbh < 68:
            return None
        mm = _i16(d, at + 6)
        gx, gy, mx, my = _i16(d, at + 28), _i16(d, at + 30), _u16(d, at + 32), _u16(d, at + 34)
        pos, end = at + cbh, at + lcb
        if mm == 0x66:
            pos += 1 + d[pos]
        blob, kind, held, stands_in = None, None, False, False
        while pos + 8 <= end and blob is None:
            _vi, typ, ln = struct.unpack_from("<HHI", d, pos)
            body = pos + 8
            if body + ln > end:
                break
            held = held or typ == 0xF007 or typ in _BLIPS
            if typ == 0xF004:  # fPseudoInline: the frame keeps the place of the drawn object anchored before it
                sp = self.shape(d, body, body + ln)
                stands_in = sp is not None and ppt.flag(sp["props"], 0x053F, 0x1, False)
            if typ == 0xF007 and ln > 36:
                name = d[body + 33]
                inner = body + 36 + name
                if inner + 8 <= body + ln:
                    blob, kind = self.blip(d, inner, body + ln)
            elif typ in _BLIPS:
                blob, kind = self.blip(d, pos, end)
            pos = body + ln
        width, height = gx * (mx or 1000) / 1000.0 / 20.0, gy * (my or 1000) / 1000.0 / 20.0
        fits = 0 < width < 14400 and 0 < height < 14400
        if fits and not held and mm in (0x64, 0x66):
            if not stands_in:  # its writer left the picture out; it still takes its place
                self.doc.unsupported["pictures the file has only an empty frame for"] += 1
            return Inline("img", "￼", rp, Picture(width, height, None, "stand-in" if stands_in else "box"))
        if blob is None or not fits:
            self.doc.unsupported["pictures that could not be read"] += 1
            return None
        self.pictures += 1
        name = f"doc-picture-{self.pictures}.{kind}"
        self.doc.pictures[name] = blob
        return Inline("img", "￼", rp, Picture(width, height, name))

    def blip(self, d: bytes, pos: int, end: int):
        vi, typ, ln = struct.unpack_from("<HHI", d, pos)
        kind = _BLIPS.get(typ)
        body, stop = pos + 8, min(pos + 8 + ln, end)
        if kind is None:
            return None, None
        inst = vi >> 4
        uids = 2 if inst & 1 and inst not in (0x6E2, 0x46A, 0x7A8, 0x6E0, 0x6E4, 0x542, 0x216, 0x3D4) or inst in (
            0x6E3, 0x46B, 0x7A9, 0x6E1, 0x6E5, 0x543, 0x217, 0x3D5) else 1
        at = body + 16 * uids
        if kind in ("emf", "wmf", "pict"):
            if at + 34 > stop:
                return None, None
            compression = d[at + 32]
            raw = d[at + 34:stop]
            if compression == 0:
                try:
                    raw = zlib.decompressobj().decompress(raw, 64 << 20)
                except zlib.error:
                    return None, None
            return raw, kind
        raw = d[at + 1:stop]
        if kind == "dib":
            if len(raw) < 40:
                return None, None
            header = _u32(raw, 0)
            bits, colors = _u16(raw, 14), _u32(raw, 32)
            palette = 4 * (colors or (1 << bits if bits <= 8 else 0))
            raw = b"BM" + struct.pack("<IHHI", 14 + len(raw), 0, 0, 14 + header + palette) + raw
            kind = "bmp"
        return raw, kind

    # --- the text ----------------------------------------------------------------------------------

    def read_drawing(self) -> None:
        """OfficeArt shapes ([MS-ODRAW]) by shape id: kind, picture, text box story, position properties; the anchors
        (PlcSpaMom, PlcSpaHdr: character position -> FSPA) and the text box stories (PlcftxbxTxt)."""
        self.shapes: dict = {}
        self.blip_parts: dict = {}  # a picture's number in the store -> its part
        self.drawer = None  # escher.Drawer, once there is a shape
        self.anchors: dict = {}
        self.blips: list = []
        self.txbx: list = []
        self.hdr_txbx: list = []
        fc, lcb = self.fclcb(50)
        tb = self.tb
        if lcb >= 8 and fc + lcb <= len(tb):
            try:
                self.walk_art(tb, fc, fc + lcb, 0)
            except (OfficeportError, struct.error):
                self.doc.unsupported["drawing that could not be read"] += 1
        for k, header in ((40, False), (41, True)):
            cps, fspas = self.plc(k, 26)
            for cp, f in zip(cps, fspas):
                if len(f) == 26:
                    self.anchors[(header, cp)] = struct.unpack_from("<iiiiiH", f, 0)
        cps, _ = self.plc(56, 22)  # text box stories after the endnotes; the header's after the main ones (58)
        base = sum(self.ccp[:6])
        self.txbx = [(base + a, base + b) for a, b in itertools.pairwise(cps)]
        cps, _ = self.plc(58, 22)
        base = sum(self.ccp[:7])
        self.hdr_txbx = [(base + a, base + b) for a, b in itertools.pairwise(cps)]

    def walk_art(self, b: bytes, pos: int, end: int, depth: int) -> None:
        while pos + 8 <= end:
            vi, typ, ln = struct.unpack_from("<HHI", b, pos)
            body, stop = pos + 8, pos + 8 + ln
            if stop > end:
                raise _bad("drawing record")
            if typ == 0xF007 and len(self.blips) < MAX_PICTURES:  # a picture in the store: its blip is in WordDocument
                self.blips.append((_u32(b, body + 28), _u32(b, body + 20)) if ln >= 36 else (None, 0))
            elif typ == 0xF003:
                self.group(b, body, stop, 0)
            elif typ == 0xF004:
                self.shape(b, body, stop)
            elif ((vi & 0xF) == 0xF and depth < 16) or typ in (0xF000, 0xF002) or (typ == 0xF001 and depth < 16):
                self.walk_art(b, body, stop, depth + 1)
            pos = stop
            # between drawings Word writes one byte (dgglbl) before each OfficeArtDgContainer
            if pos < end and depth == 0 and pos + 9 <= end and b[pos] in (0, 1) and _u16(b, pos + 3) == 0xF002:
                pos += 1

    def group(self, b: bytes, pos: int, end: int, depth: int) -> dict | None:
        """A group of shapes (OfficeArtSpgrContainer): the group's own record, then its members. The outermost one of a
        drawing (its patriarch) only holds the shapes."""
        own = None
        while pos + 8 <= end:
            _vi, typ, ln = struct.unpack_from("<HHI", b, pos)
            body, stop = pos + 8, pos + 8 + ln
            if stop > end:
                break
            sp = self.shape(b, body, stop) if typ == 0xF004 else \
                self.group(b, body, stop, depth + 1) if typ == 0xF003 and depth < 16 else None
            if own is None and typ == 0xF004:
                own = sp if sp is not None else {}
                own["members"] = []
            elif own is not None and sp is not None and len(own["members"]) < 5000:
                own["members"].append(sp)
            pos = stop
        return own

    def shape(self, b: bytes, pos: int, end: int) -> dict | None:
        sp = {"type": 0, "flags": 0, "props": {}, "members": None, "box": None, "place": None}
        while pos + 8 <= end:
            vi, typ, ln = struct.unpack_from("<HHI", b, pos)
            body = pos + 8
            if body + ln > end:
                break
            if typ == 0xF00A and ln >= 8:
                sp["type"] = vi >> 4
                sp["spid"], sp["flags"] = struct.unpack_from("<II", b, body)
            elif typ == 0xF009 and ln >= 16:  # the units of a group
                sp["box"] = struct.unpack_from("<4i", b, body)
            elif typ == 0xF00F and ln >= 16:  # where a member is, in them
                sp["place"] = struct.unpack_from("<4i", b, body)
            elif typ in (0xF00B, 0xF121, 0xF122):
                ppt.read_props(b, ppt.Rec(vi & 0xF, vi >> 4, typ, body, body + ln), sp["props"])
            pos = body + ln
        if "spid" not in sp:
            return None
        self.shapes.setdefault(sp["spid"], sp)
        return sp

    def part_of(self, k: int) -> str | None:
        """The part of the k-th picture of the store."""
        if k in self.blip_parts:
            return self.blip_parts[k]
        name = None
        if 0 < k <= len(self.blips) and self.pictures < MAX_PICTURES:
            at, _size = self.blips[k - 1]
            if at is not None and at + 8 <= len(self.wd):
                blob, kind = self.blip(self.wd, at, min(len(self.wd), at + 8 + _u32(self.wd, at + 4)))
                if blob is not None:
                    self.pictures += 1
                    name = f"doc-picture-{self.pictures}.{kind}"
                    self.doc.pictures[name] = blob
        self.blip_parts[k] = name
        return name

    def drawn(self, sp: dict, header: bool, width: float, height: float, depth: int) -> Floating:
        """What a shape or group draws in a box of that size, and its text."""
        if sp["members"] is not None:
            f = Floating(width, height, "group", chart=[])
            x0, y0, x1, y1 = sp["box"] or (0, 0, 0, 0)
            sx, sy = (width / (x1 - x0) if x1 != x0 else 0.05), (height / (y1 - y0) if y1 != y0 else 0.05)
            for member in sp["members"]:
                left, top, right, bottom = member["place"] or (0, 0, 0, 0)
                w, h = abs(right - left) * sx, abs(bottom - top) * sy
                if depth > 8 or not (0 <= w < 14400 and 0 <= h < 14400):
                    continue
                m = self.drawn(member, header, w, h, depth + 1)
                m.h_off += (min(left, right) - x0) * sx
                m.v_off += (min(top, bottom) - y0) * sy
                if m.kind == "group":
                    for inner in m.chart:
                        inner.h_off += m.h_off
                        inner.v_off += m.v_off
                    f.chart.extend(m.chart)
                else:
                    f.chart.append(m)
            return f
        if self.drawer is None:
            self.drawer = escher.Drawer(self.doc.unsupported, self.part_of)
        f = self.drawer.object(sp["type"], sp["flags"], sp["props"], width, height)
        txid = sp["props"].get(0x0080)
        stories = self.hdr_txbx if header else self.txbx
        if isinstance(txid, int) and stories and 0 <= (txid >> 16) - 1 < len(stories):
            blocks = self.story(*stories[(txid >> 16) - 1])
            if any(not isinstance(b, Paragraph) or b.items for b in blocks):
                f.kind, f.blocks = "textbox", blocks
        return f

    def floating(self, header: bool, cp: int, rp: dict) -> Inline | None:
        fspa = self.anchors.get((header, cp))
        if fspa is None:
            return None
        spid, left, top, right, bottom, flags = fspa
        width, height = max(right - left, 0) / 20.0, max(bottom - top, 0) / 20.0
        if not (0 <= width < 14400 and 0 <= height < 14400):
            return None
        sp = self.shapes.get(spid)
        if sp is None:
            self.doc.unsupported["shape (not drawn)"] += 1
            return Inline("anchor", "", rp, Floating(width, height))
        props = sp["props"]
        f = self.drawn(sp, header, width, height, 0)
        relh = props.get(0x0390, {0: 0, 1: 1, 2: 2}.get((flags >> 1) & 3, 2))
        relv = props.get(0x0392, {0: 0, 1: 1, 2: 2}.get((flags >> 3) & 3, 2))
        f.h_rel = {0: "margin", 1: "page", 2: "column", 3: "character"}.get(relh, "column")
        f.v_rel = {0: "margin", 1: "page", 2: "paragraph", 3: "line"}.get(relv, "paragraph")
        f.h_align = {1: "left", 2: "center", 3: "right", 4: "left", 5: "right"}.get(props.get(0x038F, 0))
        f.v_align = {1: "top", 2: "center", 3: "bottom", 4: "top", 5: "bottom"}.get(props.get(0x0391, 0))
        f.h_off, f.v_off = f.h_off + left / 20.0, f.v_off + top / 20.0
        wr = (flags >> 5) & 0xF
        f.wrap = {1: "topAndBottom", 2: "square", 3: "none", 4: "tight", 5: "through"}.get(wr, "square")
        f.sides = {1: "left", 2: "right", 3: "largest"}.get((flags >> 9) & 0xF, "both")
        # dxWrapDistLeft, dyWrapDistTop, dxWrapDistRight, dyWrapDistBottom
        left, top, right, bottom = (min(props.get(0x0384 + k, 114300 * (k % 2 == 0)), 20116800) / 12700 for k in range(4))
        f.apart, f.dist = (left, right), (top, bottom)
        group = props.get(0x03BF, 0)  # (0x20: fBehindDocument); one that text goes round isn't behind it
        f.behind = f.wrap == "none" and bool(flags & 0x4000 or group & 0x20 and group & 0x20 << 16)
        return Inline("anchor", "", rp, f)

    def story(self, cp0: int, cp1: int, sections: list | None = None, notes: dict | None = None,
              header: bool | None = None) -> list:
        """The blocks of the text from cp0 to cp1 (a section list ends the body's sections at their marks)."""
        text = self.text
        cp1 = min(cp1, len(text))
        blocks: list = []
        tables: list[_Builder] = []
        items: list = []
        fields: list = []  # per open field: [code chars, in result, replaced, where it links to]
        saved_link, self.link_now = self.link_now, None
        if self.marks is None:
            self.marks = self.bookmarks()
        sect_ends = {}
        if sections:
            for k, (end, sect) in enumerate(sections):
                sect_ends[end - 1] = sect
        cp = cp0
        para_start = cp0
        pp = self.para_props(cp0) if cp0 < cp1 else {}

        def target(level):
            if level <= 0:
                return blocks
            while len(tables) < level:
                tables.append(_Builder())
            return tables[level - 1].blocks

        def close_tables(level):
            while len(tables) > level:
                b = tables.pop()
                if b.blocks:
                    b.cells.append(b.blocks)
                    b.blocks = []
                    self.make_row(b, {})
                table = self.make_table(b)
                parent = tables[-1].blocks if tables else blocks
                if table is not None:
                    parent.append(table)

        while cp < cp1:
            # one paragraph: from cp to its mark
            end = cp
            while end < cp1 and text[end] not in "\r\x07" and not (text[end] == "\x0c" and end in sect_ends):
                end += 1
            mark = min(end, cp1 - 1)
            pp = self.para_props(mark)
            istd = pp.get("_istd", 0)
            k = cp
            while k < end:
                ch = text[k]
                rp, cpx = self.char_props(k, istd)
                k += 1
                o = ord(ch)
                if o == 0x13:
                    fields.append([[], False, False, self.link_now])
                    continue
                if o == 0x14:
                    if fields:
                        f = fields[-1]
                        f[1] = True
                        self.link_now = f[3] = field_link("".join(c for c in f[0] if c >= " ")) or f[3]
                        code = "".join(f[0]).strip().upper()
                        word = code.split(" ")[0] if code else ""
                        if word in ("PAGE", "NUMPAGES") and not any(x[2] or not x[1] for x in fields[:-1]):
                            items.append(Inline("page" if word == "PAGE" else "pages", "1", rp, field_format("".join(f[0]))))
                            f[2] = True
                    continue
                if o == 0x15:
                    if fields:
                        fields.pop()
                    self.link_now = fields[-1][3] if fields else None
                    continue
                if fields and (not fields[-1][1]):
                    fields[-1][0].append(ch)
                if any(f[2] for f in fields) or any(not f[1] for f in fields):  # a code, or a result replaced
                    continue
                if cpx.get("v") or cpx.get("_del"):
                    continue
                if notes is not None and o != 0x02 and k - 1 in notes:  # a note with a mark of its own
                    r2 = rp
                    if o == 0x28 and "_sym" in cpx:
                        ch, r2 = self.symbol(cpx, rp)
                    _label, nid, endnote = notes[k - 1]
                    if not endnote:
                        self.doc.own_marks.add(nid)
                    items.append(Inline("t", ch, r2, ("endnote", nid)) if endnote else Inline("fn", ch, r2, nid))
                    continue
                if o == 0x28 and "_sym" in cpx:  # some writers leave out the "special" flag
                    items.append(Inline("t", *self.symbol(cpx, rp)))
                    continue
                if cpx.get("_spec"):
                    if o == 0x01 and "_pic" in cpx:
                        pic = self.picture(cpx["_pic"], rp)
                        if pic is not None:
                            if pic.data.kind == "stand-in":
                                f = items[-1].data if items and items[-1].kind == "anchor" else None
                                if f is not None and f.kind != "box" and f.h_rel == "character" and f.v_rel == "line":
                                    items.pop()
                                    pic = in_line(f, rp)
                                else:
                                    pic.data.kind = "box"
                            pic.link = self.link_now
                            items.append(pic)
                        continue
                    if o == 0x02 and notes is not None:
                        ref = notes.get(k - 1)
                        if ref is not None:
                            label, nid, endnote = ref
                            items.append(Inline("t", label, rp, ("endnote", nid)) if endnote else Inline("fn", label, rp, nid))
                        continue
                    if o == 0x02 and self.note_label:  # the number at the start of the note itself
                        self.add_text(items, self.note_label, rp)
                        continue
                    if o == 0x08 and header is not None:
                        where = k - 1 - (sum(self.ccp[:2]) if header else 0)
                        found = self.floating(header, where, rp)
                        if found is not None:
                            items.append(found)
                        continue
                    if o in (0x01, 0x08, 0x05, 0x02, 0x03, 0x04):
                        continue
                if o == 0x09:
                    items.append(Inline("tab", "\t", rp))
                elif o == 0x0B:
                    items.append(Inline("br", "\n", rp, "line"))
                elif o == 0x0C:
                    items.append(Inline("br", "\n", rp, "page"))
                elif o == 0x0E:
                    items.append(Inline("br", "\n", rp, "column"))
                elif o == 0x1E:
                    self.add_text(items, "‑", rp)
                elif o == 0x1F:
                    self.add_text(items, "­", rp)
                elif o < 0x20:
                    continue
                else:
                    self.add_text(items, ch, rp)
            if end >= cp1:
                if items:
                    self.end_para(target(0 if not pp.get("intbl") else pp.get("itap", 1)), pp, items,
                                  self.char_props(mark, istd))
                    items = []
                break
            mark_ch = text[end]
            level = pp.get("itap", 1) if pp.get("intbl") else 0
            mark_rp = self.char_props(end, istd)
            row_end = (level == 1 and pp.get("_ttp")) or (level > 1 and pp.get("_inner_ttp"))
            if row_end:
                close_tables(level)
                if len(tables) >= level:
                    self.make_row(tables[level - 1], pp)
                items = []
            else:
                cell_end = level >= 1 and ((level == 1 and mark_ch == "\x07") or (level > 1 and pp.get("_inner_cell")))
                close_tables(level)
                first = bisect.bisect_left(self.marks, (cp, ""))
                last = bisect.bisect_left(self.marks, (end + 1, ""))
                self.end_para(target(level), pp, items, mark_rp, [name for _cp, name in self.marks[first:min(last, first + 1000)]])
                items = []
                if cell_end:
                    b = tables[level - 1]
                    b.cells.append(b.blocks)
                    b.blocks = []
            if end in sect_ends:
                close_tables(0)
                if not blocks or not isinstance(blocks[-1], Paragraph):
                    blocks.append(Paragraph({}, [], mark_rp[0]))
                blocks[-1].section = sect_ends[end]
            cp = end + 1
            para_start = cp
        close_tables(0)
        self.link_now = saved_link
        del para_start
        return blocks

    def add_text(self, items: list, ch: str, rp: dict) -> None:
        if items and items[-1].kind == "t" and items[-1].data is None and items[-1].rp is rp and items[-1].link == self.link_now:
            items[-1].text += ch
        else:
            items.append(Inline("t", ch, rp, None, self.link_now))

    @staticmethod
    def frame(pp: dict) -> dict | None:
        """A paragraph's text frame, as a .docx names its parts (sprmPPc, sprmPDxaAbs, sprmPDyaAbs, sprmPDxaWidth, sprmPWHeightAbs,
        sprmPWr, sprmPDyaFromText, sprmPDxaFromText); None in the flow."""
        x, y, width, high = (pp.get(k, 0) for k in ("_xabs", "_yabs", "_wabs", "_habs"))
        cap = pp.get("_dcs", 0)
        if cap & 7 in (1, 2):
            return {"dropCap": ("drop", "margin")[(cap & 7) - 1], "lines": cap >> 3 & 31, "hSpace": pp.get("_dxfrom", 0), "w": width}
        if not (x or y or width or high):
            return None
        pc, out = pp.get("_pc", 0), {"w": width, "h": high & 0x7FFF, "hRule": "atLeast" if high & 0x8000 else "exact"}
        out["hAnchor"] = ("text", "margin", "page", "text")[(pc >> 6) & 3]
        out["vAnchor"] = ("margin", "page", "text", "text")[(pc >> 4) & 3]
        out["wrap"] = {1: "notBeside", 3: "none"}.get(pp.get("_wr", 0), "around")
        out["vSpace"], out["hSpace"] = pp.get("_dyfrom", 0), pp.get("_dxfrom", 0)
        across, down = {0: "left", -4: "center", -8: "right", -12: "inside", -16: "outside"}.get(x), {
            -4: "top", -8: "center", -12: "bottom", -16: "inside", -20: "outside"}.get(y)
        return {**out, **({"xAlign": across} if across else {"x": x}), **({"yAlign": down} if down else {"y": y})}

    def end_para(self, target: list, pp: dict, items: list, mark: tuple, anchors: list | None = None) -> None:
        self.blocks_read += 1
        if self.blocks_read > MAX_BLOCKS:
            raise OfficeportError("The document has too many paragraphs")
        label = self.label(pp, mark[1], pp.get("_istd", 0)) if pp.get("ilfo") else None
        if label is not None:
            self.list_pp(pp)
        out = {k: v for k, v in pp.items() if not k.startswith("_") and k not in ("intbl", "itap", "ilfo", "ilvl")}
        if pp.get("_sides") and out.get("bidi") and out.get("jc") in ("left", "right"):
            out["jc"] = "right" if out["jc"] == "left" else "left"
        istd = pp.get("_istd", 0)
        out["pStyle"] = str(istd)
        frame = self.frame(pp)
        if frame is not None:
            out["frame"] = frame
        if 1 <= istd <= 9:  # always the built-in heading 1 to 9 ([MS-DOC] 2.9.271 STSH)
            out.setdefault("outline", istd - 1)
        out.setdefault("autoSpaceDE", True)
        out.setdefault("autoSpaceDN", True)
        para = Paragraph(out, items, mark[0], anchors=anchors or [])
        if label is not None and label.text:
            para.label = label
            para.counted, para.in_list = self.counted, pp["ilfo"]
        target.append(para)

    # --- tables ------------------------------------------------------------------------------------

    def make_row(self, b: _Builder, pp: dict) -> None:
        contents = b.cells
        b.cells = []
        centers, tcs, gap, height, exact, header, keep, align = [], [], None, 0.0, False, False, False, "left"
        shd: dict = {}
        tborders: dict = {}
        setbrc = []
        flows = []  # (first cell, the one after the last, which way their text runs)
        hidden = []  # (first cell, the one after the last, whether their end marks take no height)
        pad: dict = {}
        for op, v in pp.get("_t", ()):
            if op in (0xD608, 0xD606) and v:
                n = v[0]
                if 1 + 2 * (n + 1) > len(v):
                    continue
                centers = [struct.unpack_from("<h", v, 1 + 2 * k)[0] for k in range(n + 1)]
                at = 1 + 2 * (n + 1)
                tcs = []
                for c in range(n):
                    tc = v[at + 20 * c:at + 20 * c + 20]
                    if len(tc) < 4:
                        tcs.append((0, None))
                        continue
                    grf = _u16(tc, 0)
                    brcs = [_brc(tc[4 + 4 * e:8 + 4 * e]) for e in range(4)] if len(tc) >= 20 else [None] * 4
                    tcs.append((grf, brcs))
            elif op == 0x9602:
                gap = _i16(v, 0) / 20.0
            elif op == 0x9407:
                h = _i16(v, 0)
                height, exact = abs(h) / 20.0, h < 0
            elif op == 0x3404:
                header = bool(v[0])
            elif op in (0x3403, 0x3466):
                keep = bool(v[0])
            elif op in (0x560B, 0x5664):  # sprmTFBiDi, sprmTFBiDi90
                b.rtl = bool(_u16(v, 0))
            elif op == 0x7629:  # sprmTTextFlow
                flows.append((v[0], v[1], _u16(v, 2)))
            elif op == 0xD642 and len(v) >= 3:  # sprmTCellFHideMark
                hidden.append((v[0], v[1], v[2] != 0))
            elif op in (0x5400, 0x548A):
                align = {1: "center", 2: "right"}.get(_u16(v, 0), "left")
            elif op in (0xD612, 0xD616, 0xD60C):
                first = {0xD612: 0, 0xD616: 22, 0xD60C: 44}[op]
                for c in range(len(v) // 10):
                    shd[first + c] = _shd(v[10 * c:10 * c + 10])
            elif op == 0xD609:
                for c in range(len(v) // 2):
                    shd.setdefault(c, _shd(v[2 * c:2 * c + 2]))
            elif op in (0xD613, 0xD605):
                size = 8 if op == 0xD613 else 4
                for e, name in enumerate(("top", "left", "bottom", "right", "insideH", "insideV")):
                    bb = _brc(v[size * e:size * (e + 1)])
                    if bb is not None and (op == 0xD613 or name not in tborders):
                        tborders[name] = bb
            elif op in (0xD62F, 0xD620) and len(v) >= 4:
                setbrc.append((v[0], v[1], v[2], _brc(v[3:])))
            elif op == 0xD634 and len(v) >= 6:
                if v[3] == 3:
                    for bit, name in ((1, "top"), (2, "left"), (4, "bottom"), (8, "right")):
                        if v[2] & bit:
                            pad[name] = _u16(v, 4) / 20.0
        if not b.borders and tborders:
            b.borders = tborders
        if not centers:
            centers = [0] + [1440 * (k + 1) for k in range(max(len(contents), 1))]
            tcs = [(0, None)] * (len(centers) - 1)
        none = ("none", 0.0, 0.0, None)
        row = Row([], height, exact, keep, header)
        margins = {"left": 5.4 if gap is None else gap, "right": 5.4 if gap is None else gap, "top": 0.0, "bottom": 0.0}
        margins.update(pad)
        n = len(centers) - 1
        for c in range(n):
            width = max((centers[c + 1] - centers[c]) / 20.0, 0.0)
            grf, brcs = tcs[c] if c < len(tcs) else (0, None)
            blocks = contents[c] if c < len(contents) else []
            if grf & 3 in (2, 3) and row.cells:
                row.cells[-1].width += width
                row.cells[-1].span += 1
                row.cells[-1].blocks.extend(blocks)
                continue
            vm = (grf >> 5) & 3
            cell = Cell(blocks, width or 1.0, 1, {3: "restart", 1: "continue", 2: "continue"}.get(vm))
            borders = {"top": tborders.get("insideH", none), "bottom": tborders.get("insideH", none),
                       "left": tborders.get("left" if c == 0 else "insideV", none),
                       "right": tborders.get("right" if c == n - 1 else "insideV", none)}
            if brcs:
                for e, name in enumerate(("top", "left", "bottom", "right")):
                    if brcs[e] is not None:
                        borders[name] = brcs[e]
            for first, lim, which, bb in setbrc:
                if first <= c < lim and bb is not None:
                    for bit, name in ((1, "top"), (2, "left"), (4, "bottom"), (8, "right")):
                        if which & bit:
                            borders[name] = bb
            cell.borders = borders
            cell.fill = shd.get(c)
            flow = next((way for first, lim, way in reversed(flows) if first <= c < lim), (grf >> 2) & 7)
            cell.turn = {1: 90, 5: 90, 3: 270}.get(flow, 0)
            cell.hide_mark = next((on for first, lim, on in reversed(hidden) if first <= c < lim), False)
            cell.valign = {1: "center", 2: "bottom"}.get((grf >> 7) & 3, "top")
            cell.margins = dict(margins)
            row.cells.append(cell)
        row.before = centers[0] / 20.0
        if row.cells:
            b.rows.append((row, align))

    def make_table(self, b: _Builder) -> Table | None:
        if not b.rows:
            return None
        left, grid = shared_columns([row for row, _ in b.rows])
        if b.borders:
            first, last = b.rows[0][0], b.rows[-1][0]
            for cell in first.cells:
                if "top" in b.borders and cell.borders.get("top") == b.borders.get("insideH", ("none", 0.0, 0.0, None)):
                    cell.borders["top"] = b.borders["top"]
            for cell in last.cells:
                if "bottom" in b.borders and cell.borders.get("bottom") == b.borders.get("insideH", ("none", 0.0, 0.0, None)):
                    cell.borders["bottom"] = b.borders["bottom"]
        return Table([row for row, _ in b.rows], grid[:256], left, b.rows[0][1], {},
                     {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0}, rtl=b.rtl)

    # --- sections, headers, notes ------------------------------------------------------------------

    def sections(self) -> list:
        cps, seds = self.plc(6, 12)
        out = []
        for k, sed in enumerate(seds):
            fc = _u32(sed, 2)
            grp = b""
            if fc != 0xFFFFFFFF and fc + 2 <= len(self.wd):
                grp = self.wd[fc + 2:fc + 2 + _u16(self.wd, fc)]
            out.append((cps[k + 1], self.section(grp)))
        return out

    def section(self, grp: bytes) -> Section:
        s = Section(612.0, 792.0, 72.0, 72.0, 90.0, 90.0, 36.0, 36.0)
        columns, space, counted, grid = 1, 36.0, {}, [False, 0.0]
        rules = [list(rule) for rule in self.note_rules]
        for op, v in sprms(grp):
            if op == 0xB01F:
                s.page_width = _u16(v, 0) / 20.0
            elif op == 0xB020:
                s.page_height = _u16(v, 0) / 20.0
            elif op == 0xB021:
                s.left = _u16(v, 0) / 20.0
            elif op == 0xB022:
                s.right = _u16(v, 0) / 20.0
            elif op == 0x9023:
                s.top = abs(_i16(v, 0)) / 20.0
            elif op == 0x9024:
                s.bottom = abs(_i16(v, 0)) / 20.0
            elif op == 0xB017:
                s.header = _u16(v, 0) / 20.0
            elif op == 0xB018:
                s.footer = _u16(v, 0) / 20.0
            elif op == 0xB025:
                s.gutter = _u16(v, 0) / 20.0
            elif op == 0x500B:
                columns = min(_u16(v, 0) + 1, 12)
            elif op == 0x900C:
                space = _i16(v, 0) / 20.0
            elif op == 0x3009:
                s.kind = {0: "continuous", 1: "nextColumn", 2: "nextPage", 3: "evenPage", 4: "oddPage"}.get(v[0], "nextPage")
            elif op == 0x300A:
                s.title_page = bool(v[0])
            elif op == 0x501C:
                s.page_start = _u16(v, 0)
            elif op == 0x300E:
                s.page_format = CODES.get(v[0], "decimal")
            elif op in (0x303C, 0x303E):
                rules[op == 0x303E][2] = _RESTARTS.get(v[0], "continuous")
            elif op in (0x503F, 0x5041):
                rules[op == 0x5041][1] = _u16(v, 0)
            elif op in (0x5040, 0x5042):
                rules[op == 0x5042][0] = CODES.get(_u16(v, 0), "decimal")
            elif op == 0x3011 and not v[0]:
                pass
            elif op == 0x5015 and _u16(v, 0):
                counted["step"] = _u16(v, 0)
            elif op == 0x5032:  # sprmSClm: a grid of lines, of characters and lines
                grid[0] = _u16(v, 0) in (1, 2, 3)
            elif op == 0x9031:  # sprmSDyaLinePitch
                grid[1] = _u16(v, 0) / 20.0
            elif op == 0x3013:  # sprmSLnc
                counted["restart"] = {1: "newSection", 2: "continuous"}.get(v[0], "newPage")
            elif op == 0x9016 and _u16(v, 0):  # sprmSDxaLnn
                counted["far"] = _u16(v, 0) / 20.0
        s.grid_pitch = grid[1] if grid[0] and grid[1] >= 1 else 0.0
        if "step" in counted:
            s.line_numbers = (counted["step"], counted.get("far", 18.0), counted.get("restart", "newPage"))
        s.columns, s.column_space = columns, space
        s.page_width = min(max(s.page_width, 72.0), 14400.0)
        s.page_height = min(max(s.page_height, 72.0), 14400.0)
        if s.left + s.right + s.gutter > s.page_width - 36 or s.top + s.bottom > s.page_height - 36:
            s.left = s.right = s.top = s.bottom = 72.0
            s.gutter = 0.0
        s.left += s.gutter
        s.note_format, s.note_start, s.note_restart = rules[0]
        self.section_rules.append(rules)
        return s

    def headers(self, sections: list) -> None:
        cps, _ = self.plc(11, 0)
        base = self.ccp[0] + self.ccp[1]
        if len(cps) < 8:
            return
        names = (("headers", "even"), ("headers", "default"), ("footers", "even"), ("footers", "default"),
                 ("headers", "first"), ("footers", "first"))
        for k, (_end, sect) in enumerate(sections):
            for j, (group, which) in enumerate(names):
                i = 6 + 6 * k + j
                if i + 1 >= len(cps):
                    return
                a, b = cps[i], cps[i + 1]
                if b <= a:
                    continue
                blocks = self.story(base + a, base + b, header=True)
                if blocks and isinstance(blocks[-1], Paragraph) and not blocks[-1].items and len(blocks) > 1:
                    blocks.pop()
                getattr(sect, group)[which] = blocks

    def notes(self, ends: list) -> dict:
        """Footnote and endnote references: main text position -> (label, id, endnote). ends: where each section does."""
        refs: dict = {}
        for ref_k, txt_k, base, endnote in ((2, 3, self.ccp[0], False),
                                           (46, 47, sum(self.ccp[:3]) + self.ccp[4], True)):
            rcps, frds = self.plc(ref_k, 2)
            tcps, _ = self.plc(txt_k, 0)
            numbers = NoteNumbers()
            for i, cp in enumerate(rcps[:-1]):
                if i + 1 >= len(tcps):
                    break
                auto = _i16(frds[i], 0) if len(frds[i]) == 2 else 1  # those with a mark of their own are not counted
                at = min(bisect.bisect_right(ends, cp), len(ends) - 1)
                label = numbers.next("notes", at, tuple(self.section_rules[at][endnote])) if auto else ""
                nid = f"doc{'e' if endnote else 'f'}{i + 1}"
                refs[cp] = (label, nid, endnote)
                self._note_text[nid] = (base + tcps[i], base + tcps[i + 1], label, endnote)
        return refs

    def read(self) -> Document:
        doc = self.doc
        self._note_text: dict = {}
        self.section_rules: list = []  # for each section, how its footnotes and endnotes are numbered
        sections = self.sections()
        if not sections:
            sections = [(self.ccp[0], self.section(b""))]
        refs = self.notes([end for end, _section in sections])
        self.read_drawing()
        if self.styles.line_number is not None:
            doc.line_number_rp = self.model_rp(self.styles.char_style(self.styles.line_number, dict(self.styles.cp(0))))
        body = self.story(0, self.ccp[0], sections[:-1], refs, header=False)
        doc.blocks = body
        doc.final_section = sections[-1][1]
        self.headers(sections)
        for nid, (a, b, label, endnote) in self._note_text.items():
            self.note_label = label
            blocks = self.story(a, b)
            if endnote:
                if len(doc.endnotes) < 10000:
                    doc.endnotes.append(blocks)
                    doc.endnote_ids.append(nid)
            else:
                doc.footnotes[nid] = blocks
        previous = None
        for _end, section in sections:
            if previous is not None:
                for which in ("default", "first", "even"):
                    for group, before in ((section.headers, previous.headers), (section.footers, previous.footers)):
                        if which not in group and which in before:
                            group[which] = before[which]
            previous = section
        textframes.gather_all(doc)
        return doc


def read(path: str | Path) -> Document:
    try:
        return Reader(path).read()
    except OfficeportError:
        raise
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, zlib.error, UnicodeError) as e:
        # a damaged file whose values the reader can't work with (a story that runs past the text): an error for
        # the person, not a crash. OFFICEPORT_DEBUG=1 shows where it happened.
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The Word document can't be read ({type(e).__name__})") from None
