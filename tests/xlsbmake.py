"""A minimal .xlsb writer made from [MS-XLSB], for tests and the test set: takes an openpyxl Workbook (an
independent model) and writes its sheets, cells, shared strings, formulas (a small grammar: numbers, strings,
booleans, references, ranges, other sheets, defined names, + - * / ^ & comparisons, unary minus, percent,
parentheses and the functions in ftab), styles (fonts, fills, borders, alignment, number formats), column widths,
row heights, hidden rows and columns, merged cells, frozen panes, hidden sheets, defined names and the page setup
(margins, paper, orientation, scale or fit to pages, printed gridlines, centring, header and footer).

Nothing of officeport's reader is used here except the function table copied from the specification."""

from __future__ import annotations

import datetime as dt
import re
import struct
import zipfile
from pathlib import Path
from typing import ClassVar

from officeport.sheet.ftab import BY_NAME

# record types ([MS-XLSB] 2.3.2)
R = dict(  # noqa: C408 - names as the specification spells them
    ROW_HDR=0, CELL_BLANK=1, CELL_RK=2, CELL_ERROR=3, CELL_BOOL=4, CELL_REAL=5, CELL_ST=6, CELL_ISST=7,
         FMLA_STRING=8, FMLA_NUM=9, FMLA_BOOL=10, FMLA_ERROR=11, SST_ITEM=19, NAME=39, FONT=43, FMT=44, FILL=45,
         BORDER=46, XF=47, STYLE=48, COL_INFO=60, FILE_VERSION=128, BEGIN_SHEET=129, END_SHEET=130, BEGIN_BOOK=131,
         END_BOOK=132, BEGIN_WS_VIEWS=133, END_WS_VIEWS=134, BEGIN_BOOK_VIEWS=135, END_BOOK_VIEWS=136,
         BEGIN_WS_VIEW=137, END_WS_VIEW=138, BEGIN_BUNDLE_SHS=143, END_BUNDLE_SHS=144, BEGIN_SHEET_DATA=145,
         END_SHEET_DATA=146, WS_PROP=147, WS_DIM=148, PANE=151, WB_PROP=153, BUNDLE_SH=156, CALC_PROP=157,
         BOOK_VIEW=158, BEGIN_SST=159, END_SST=160, MERGE_CELL=176, BEGIN_MERGE_CELLS=177, END_MERGE_CELLS=178,
         BEGIN_STYLE_SHEET=278, END_STYLE_SHEET=279, BEGIN_EXTERNALS=353, END_EXTERNALS=354, SUP_SELF=357,
         EXTERN_SHEET=362, BEGIN_COL_INFOS=390, END_COL_INFOS=391, WS_FMT_INFO=485, BEGIN_DXFS=505, END_DXFS=506,
         BEGIN_TABLE_STYLES=508, END_TABLE_STYLES=509, BEGIN_FILLS=603, END_FILLS=604, BEGIN_FONTS=611, END_FONTS=612,
         BEGIN_BORDERS=613, END_BORDERS=614, BEGIN_FMTS=615, END_FMTS=616, BEGIN_CELL_XFS=617, END_CELL_XFS=618,
         BEGIN_STYLES=619, END_STYLES=620, BEGIN_CELL_STYLE_XFS=626, END_CELL_STYLE_XFS=627, MARGINS=476,
         PRINT_OPTIONS=477, PAGE_SETUP=478, BEGIN_HEADER_FOOTER=479, END_HEADER_FOOTER=480)
ERR = {"#NULL!": 0x00, "#DIV/0!": 0x07, "#VALUE!": 0x0F, "#REF!": 0x17, "#NAME?": 0x1D, "#NUM!": 0x24, "#N/A": 0x2A}
BORDER_DG = {"thin": 1, "medium": 2, "dashed": 3, "dotted": 4, "thick": 5, "double": 6, "hair": 7, "mediumDashed": 8,
             "dashDot": 9, "mediumDashDot": 10, "dashDotDot": 11, "mediumDashDotDot": 12, "slantDashDot": 13}
FILL_FLS = {"solid": 1, "mediumGray": 2, "darkGray": 3, "lightGray": 4, "darkHorizontal": 5, "darkVertical": 6,
            "darkDown": 7, "darkUp": 8, "darkGrid": 9, "darkTrellis": 10, "lightHorizontal": 11, "lightVertical": 12,
            "lightDown": 13, "lightUp": 14, "lightGrid": 15, "lightTrellis": 16, "gray125": 17, "gray0625": 18}
HALIGN = {"left": 1, "center": 2, "right": 3, "fill": 4, "justify": 5, "centerContinuous": 6, "distributed": 7}
VALIGN = {"top": 0, "center": 1, "bottom": 2, "justify": 3, "distributed": 4}
BUILTIN = {"General": 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10, "0.00E+00": 11,
           "mm-dd-yy": 14, "d-mmm-yy": 15, "d-mmm": 16, "mmm-yy": 17, "h:mm AM/PM": 18, "h:mm:ss AM/PM": 19,
           "h:mm": 20, "h:mm:ss": 21, "m/d/yy h:mm": 22, "@": 49}


def record(rtype: int, data: bytes = b"") -> bytes:
    out = bytearray()
    if rtype < 128:
        out.append(rtype)
    else:
        out += bytes([(rtype & 0x7F) | 0x80, rtype >> 7])
    n = len(data)
    for _ in range(4):
        b = n & 0x7F
        n >>= 7
        out.append(b | (0x80 if n else 0))
        if not n:
            break
    return bytes(out) + data


def wstr(s: str) -> bytes:
    raw = s.encode("utf-16-le")
    return struct.pack("<I", len(raw) // 2) + raw


def color(rgb: str | None) -> bytes:
    if not rgb:
        return bytes([0, 0]) + struct.pack("<h", 0) + bytes([0, 0, 0, 255])
    rgb = rgb[-6:]
    r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
    return bytes([1 | (2 << 1), 0]) + struct.pack("<h", 0) + bytes([r, g, b, 255])


def _rgb(c) -> str | None:
    if c is None:
        return None
    if getattr(c, "type", None) == "rgb" and isinstance(c.rgb, str):
        return c.rgb[-6:].upper()
    if getattr(c, "type", None) == "theme" and c.theme == 1:
        return "000000"
    return None


# ---- formulas: text -> Rgce

_TOK = re.compile(
    r'\s*(?:(?P<str>"(?:[^"]|"")*")'
    r"|(?P<err>#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A))"
    r"|(?P<ref>(?:(?:'(?:[^']|'')+'|[A-Za-z_¡-￿][\w.¡-￿]*)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)(?![\w(])"
    r"|(?P<func>[A-Za-z_][\w.]*)\("
    r"|(?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?)"
    r"|(?P<bool>TRUE|FALSE)(?![\w(])"
    r"|(?P<name>[A-Za-z_][\w.]*)"
    r"|(?P<op><=|>=|<>|[-+*/^&=<>%,()]))")


class Formula:
    def __init__(self, text: str, sheets: list[str], names: list[str]):
        self.toks = []
        pos = 0
        text = text.lstrip("=")
        while pos < len(text):
            m = _TOK.match(text, pos)
            if not m or m.end() == pos:
                if text[pos:].strip() == "":
                    break
                raise ValueError(f"can't parse formula at {text[pos:]!r}")
            self.toks.append((m.lastgroup, m.group(m.lastgroup)))
            pos = m.end()
        self.i = 0
        self.sheets, self.names = sheets, names

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else (None, None)

    def take(self):
        t = self.peek()
        self.i += 1
        return t

    def compile(self) -> bytes:
        out = self.expr(0)
        if self.i != len(self.toks):
            raise ValueError("trailing tokens")
        return out

    PREC: ClassVar[dict] = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}
    OPS: ClassVar[dict] = {"+": 0x03, "-": 0x04, "*": 0x05, "/": 0x06, "^": 0x07, "&": 0x08, "<": 0x09, "<=": 0x0A, "=": 0x0B,
           ">=": 0x0C, ">": 0x0D, "<>": 0x0E}

    def expr(self, min_prec: int) -> bytes:
        left = self.unary()
        while True:
            kind, tok = self.peek()
            if kind != "op" or tok not in self.PREC or self.PREC[tok] < min_prec:
                break
            prec = self.PREC[tok]
            if prec < min_prec:
                break
            self.take()
            right = self.expr(prec + 1)
            left = left + right + bytes([self.OPS[tok]])
        return left

    def unary(self) -> bytes:
        kind, tok = self.peek()
        if kind == "op" and tok == "-":
            self.take()
            return self.unary() + b"\x13"
        if kind == "op" and tok == "+":
            self.take()
            return self.unary() + b"\x12"
        out = self.primary()
        while self.peek() == ("op", "%"):
            self.take()
            out += b"\x14"
        return out

    def primary(self) -> bytes:
        kind, tok = self.take()
        if kind == "num":
            x = float(tok)
            if x.is_integer() and 0 <= x <= 65535 and "." not in tok and "e" not in tok.lower():
                return b"\x1e" + struct.pack("<H", int(x))
            return b"\x1f" + struct.pack("<d", x)
        if kind == "str":
            s = tok[1:-1].replace('""', '"')
            return b"\x17" + struct.pack("<H", len(s)) + s.encode("utf-16-le")
        if kind == "bool":
            return b"\x1d" + bytes([tok == "TRUE"])
        if kind == "err":
            return b"\x1c" + bytes([ERR[tok]])
        if kind == "ref":
            return self.ref(tok)
        if kind == "name":
            idx = self.names.index(tok) + 1
            return b"\x23" + struct.pack("<I", idx)
        if kind == "op" and tok == "(":
            inner = self.expr(0)
            if self.take() != ("op", ")"):
                raise ValueError("missing )")
            return inner + b"\x15"
        if kind == "func":
            return self.call(tok.upper())
        raise ValueError(f"unexpected {tok!r}")

    def args(self) -> list[bytes]:
        out = []
        if self.peek() == ("op", ")"):
            self.take()
            return out
        while True:
            out.append(self.expr(0))
            kind, tok = self.take()
            if (kind, tok) == ("op", ")"):
                return out
            if (kind, tok) != ("op", ","):
                raise ValueError("bad arguments")

    def call(self, name: str) -> bytes:
        idx, n = BY_NAME[name]
        args = self.args()
        if name == "IF":
            cond, rest = args[0], args[1:]
            func = bytes([0x42, len(args)]) + struct.pack("<H", idx)
            parts = []
            for k, a in enumerate(rest):
                parts.append(a)
                parts.append(None)  # goto
            # sizes: each goto is 4 bytes; offsets per [MS-XLSB] Rgce if-expression
            sizes = [len(p) if p is not None else 4 for p in parts]
            out = cond
            first_goto_end = sizes[0] + 4
            out += b"\x19\x02" + struct.pack("<H", first_goto_end)
            for k, p in enumerate(parts):
                if p is not None:
                    out += p
                else:
                    remaining = sum(sizes[k + 1:]) + len(func)
                    out += b"\x19\x08" + struct.pack("<H", remaining - 1)
            return out + func
        if n >= 0 and len(args) == n:
            return b"".join(args) + b"\x41" + struct.pack("<H", idx)
        return b"".join(args) + bytes([0x42, len(args)]) + struct.pack("<H", idx)

    def ref(self, tok: str) -> bytes:
        sheet = None
        if "!" in tok:
            sheet, _, tok = tok.rpartition("!")
            if sheet.startswith("'"):
                sheet = sheet[1:-1].replace("''", "'")
        parts = tok.split(":")
        locs = [self.cell(p) for p in parts]
        if sheet is not None:
            ixti = self.sheets.index(sheet)
            if len(locs) == 1:
                r, c = locs[0]
                return b"\x5a" + struct.pack("<HIH", ixti, r, c)
            (r1, c1), (r2, c2) = locs
            return b"\x3b" + struct.pack("<HIIHH", ixti, r1, r2, c1, c2)
        if len(locs) == 1:
            r, c = locs[0]
            return b"\x44" + struct.pack("<IH", r, c)
        (r1, c1), (r2, c2) = locs
        return b"\x25" + struct.pack("<IIHH", r1, r2, c1, c2)

    @staticmethod
    def cell(p: str) -> tuple[int, int]:
        m = re.fullmatch(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)", p)
        cabs, letters, rabs, digits = m.groups()
        col = 0
        for ch in letters.upper():
            col = col * 26 + ord(ch) - 64
        col -= 1
        flags = (0 if cabs else 0x4000) | (0 if rabs else 0x8000)
        return int(digits) - 1, col | flags


# ---- the workbook

def write(wb, path: str | Path, cached: dict | None = None, rich: dict | None = None) -> None:
    """cached: {(sheet title, "A1"): value} for formula cells (openpyxl keeps no computed values); rich: a string's
    formatting runs, [(first character, (name, size, bold, italic, underline, strike, "RRGGBB", vertAlign))]."""
    cached = cached or {}
    rich = rich or {}
    sheets = wb.worksheets
    titles = [ws.title for ws in sheets]
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names]
    fonts, fills, borders, fmts, xfs = [], [b"none", b"gray125"], [None], {}, []
    font_idx, fill_idx, border_idx, xf_idx = {}, {}, {None: 0}, {}

    def xf_of(cell) -> int:
        f = cell.font
        fkey = (f.name or "Calibri", float(f.sz or 11), bool(f.b), bool(f.i), f.u, bool(f.strike), _rgb(f.color),
                f.vertAlign)
        if fkey not in font_idx:
            font_idx[fkey] = len(fonts)
            fonts.append(fkey)
        fl = cell.fill
        flkey = None
        if fl is not None and getattr(fl, "fill_type", None) and fl.fill_type != "none":
            flkey = (fl.fill_type, _rgb(fl.fgColor), _rgb(fl.bgColor))
        if flkey is None:
            fi = 0
        else:
            if flkey not in fill_idx:
                fill_idx[flkey] = len(fills)
                fills.append(flkey)
            fi = fill_idx[flkey]
        b = cell.border
        bkey = tuple((getattr(b, s).style, _rgb(getattr(b, s).color)) if getattr(b, s) is not None and
                     getattr(b, s).style else None for s in ("top", "bottom", "left", "right", "diagonal"))
        bkey = bkey + (bool(b.diagonalDown), bool(b.diagonalUp))
        if not any(bkey[:5]):
            bkey = None
        if bkey not in border_idx:
            border_idx[bkey] = len(borders)
            borders.append(bkey)
        code = cell.number_format or "General"
        if code in BUILTIN:
            nf = BUILTIN[code]
        else:
            if code not in fmts:
                fmts[code] = 164 + len(fmts)
            nf = fmts[code]
        a = cell.alignment
        akey = (a.horizontal, a.vertical, bool(a.wrap_text), int(a.indent or 0), int(a.text_rotation or 0),
                bool(a.shrink_to_fit))
        p = cell.protection
        key = (font_idx[fkey], fi, border_idx[bkey], nf, akey, bool(p.locked), bool(p.hidden))
        if key not in xf_idx:
            xf_idx[key] = len(xfs)
            xfs.append(key)
        return xf_idx[key]

    # the default format first
    from openpyxl.cell.cell import Cell as _Cell
    xf_of(_Cell(sheets[0]))
    sst: dict[str, int] = {}
    sst_total = [0]

    def isst(s: str) -> int:
        sst_total[0] += 1
        if s not in sst:
            sst[s] = len(sst)
        return sst[s]

    parts = {}
    for si, ws in enumerate(sheets):
        parts[f"xl/worksheets/sheet{si + 1}.bin"] = _sheet(ws, si, wb, titles, names, xf_of, isst, cached)

    def item(s: str) -> bytes:
        if s not in rich:
            return b"\x00" + wstr(s)
        out = b""
        for at, font in rich[s]:
            if font not in fonts:
                fonts.append(font)
            out += struct.pack("<HH", at, fonts.index(font))
        return b"\x01" + wstr(s) + struct.pack("<I", len(rich[s])) + out
    items = [item(s) for s in sst]  # before the styles are written: their fonts join the list
    out = Path(path)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        ct = [('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/'
               'package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.'
               'macroEnabled.main"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
               'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>')]
        for si in range(len(sheets)):
            ct.append(f'<Override PartName="/xl/worksheets/sheet{si + 1}.bin" ContentType="application/vnd.ms-excel.'
                      'worksheet"/>')
        ct.append('<Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/>'
                  '<Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>'
                  "</Types>")
        z.writestr("[Content_Types].xml", "".join(ct))
        z.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="'
                   'http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://'
                   'schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"'
                   '/></Relationships>')
        rels = [('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.'
                 'openxmlformats.org/package/2006/relationships">')]
        base = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
        for si in range(len(sheets)):
            rels.append(f'<Relationship Id="rId{si + 1}" Type="{base}worksheet" Target="worksheets/sheet{si + 1}.bin"/>')
        n = len(sheets)
        rels.append(f'<Relationship Id="rId{n + 1}" Type="{base}styles" Target="styles.bin"/>'
                    f'<Relationship Id="rId{n + 2}" Type="{base}sharedStrings" Target="sharedStrings.bin"/>'
                    "</Relationships>")
        z.writestr("xl/_rels/workbook.bin.rels", "".join(rels))
        for name, data in parts.items():
            z.writestr(name, data)
        z.writestr("xl/workbook.bin", _workbook(wb, titles, names))
        z.writestr("xl/styles.bin", _styles(fonts, fills, borders, fmts, xfs))
        sst_bin = record(R["BEGIN_SST"], struct.pack("<II", sst_total[0], len(sst)))
        sst_bin += b"".join(record(R["SST_ITEM"], i) for i in items)
        sst_bin += record(R["END_SST"])
        z.writestr("xl/sharedStrings.bin", sst_bin)


def _workbook(wb, titles: list[str], names: list[str]) -> bytes:
    out = [record(R["BEGIN_BOOK"]),
           record(R["FILE_VERSION"], bytes(16) + wstr("xl") + wstr("7") + wstr("7") + wstr("27328")),
           record(R["WB_PROP"], struct.pack("<II", 0, 0) + wstr("")),
           record(534, struct.pack("<HHH", 0, 0, 1)) if wb.security and wb.security.lockStructure else b"",
           record(R["BEGIN_BOOK_VIEWS"]),
           record(R["BOOK_VIEW"], struct.pack("<iiIIIII", 0, 0, 20000, 10000, 600, 0, wb.index(wb.active))
                  + bytes([0x38])),
           record(R["END_BOOK_VIEWS"]), record(R["BEGIN_BUNDLE_SHS"])]
    for i, ws in enumerate(wb.worksheets):
        state = {"visible": 0, "hidden": 1, "veryHidden": 2}[ws.sheet_state]
        out.append(record(R["BUNDLE_SH"], struct.pack("<II", state, i + 1) + wstr(f"rId{i + 1}") + wstr(ws.title)))
    out.append(record(R["END_BUNDLE_SHS"]))
    out.append(record(R["BEGIN_EXTERNALS"]) + record(R["SUP_SELF"])
               + record(R["EXTERN_SHEET"], struct.pack("<I", len(titles))
                        + b"".join(struct.pack("<Iii", 0, i, i) for i in range(len(titles))))
               + record(R["END_EXTERNALS"]))
    dn = wb.defined_names
    items = list(dn.values()) if hasattr(dn, "values") else list(dn)
    for d in items:
        f = Formula(d.attr_text, titles, names)
        rgce = _name_rgce(f.compile())
        itab = 0xFFFFFFFF if d.localSheetId is None else int(d.localSheetId)
        out.append(record(R["NAME"], struct.pack("<I", 1 if d.hidden else 0) + b"\x00" + struct.pack("<I", itab)
                          + wstr(d.name) + struct.pack("<I", len(rgce)) + rgce + struct.pack("<I", 0)
                          + struct.pack("<I", 0xFFFFFFFF)))
    # flags: fRefA1 (A1 references) and fFullPrec (full precision, not "precision as displayed")
    out.append(record(R["CALC_PROP"], struct.pack("<IIIdi", 191029, 1, 100, 0.001, 1) + struct.pack("<H", 0x2 | 0x8)))
    out.append(record(R["END_BOOK"]))
    return b"".join(out)


def _name_rgce(rgce: bytes) -> bytes:
    """Names hold 3D references only (PtgRef3d/PtgArea3d): the compiler already gives those for Sheet!A1."""
    return rgce


def _styles(fonts, fills, borders, fmts, xfs) -> bytes:
    out = [record(R["BEGIN_STYLE_SHEET"])]
    if fmts:
        out.append(record(R["BEGIN_FMTS"], struct.pack("<I", len(fmts))))
        for code, i in fmts.items():
            out.append(record(R["FMT"], struct.pack("<H", i) + wstr(code)))
        out.append(record(R["END_FMTS"]))
    out.append(record(R["BEGIN_FONTS"], struct.pack("<I", len(fonts))))
    for name, size, bold, italic, under, strike, rgb, vert in fonts:
        grbit = (2 if italic else 0) | (8 if strike else 0)
        uls = {None: 0, "single": 1, "double": 2, "singleAccounting": 0x21, "doubleAccounting": 0x22}.get(under, 1)
        sss = {"superscript": 1, "subscript": 2}.get(vert, 0)
        out.append(record(R["FONT"], struct.pack("<HHHHB", int(size * 20), grbit, 0x2BC if bold else 0x190, sss, uls)
                          + bytes([2, 0, 0]) + color(rgb or "000000") + bytes([0]) + wstr(name)))
    out.append(record(R["END_FONTS"]))
    out.append(record(R["BEGIN_FILLS"], struct.pack("<I", len(fills))))
    for f in fills:
        if f == b"none":
            fls, fg, bg = 0, None, None
        elif f == b"gray125":
            fls, fg, bg = 17, None, None
        else:
            fls, fg, bg = FILL_FLS.get(f[0], 1), f[1], f[2]
        out.append(record(R["FILL"], struct.pack("<I", fls) + color(fg) + color(bg) + struct.pack("<I", 0)
                          + struct.pack("<ddddd", 0, 0, 0, 0, 0) + struct.pack("<I", 0)))
    out.append(record(R["END_FILLS"]))
    out.append(record(R["BEGIN_BORDERS"], struct.pack("<I", len(borders))))
    for b in borders:
        if b is None:
            out.append(record(R["BORDER"], b"\x00" + (b"\x00\x00" + color(None)) * 5))
            continue
        flags = (1 if b[5] else 0) | (2 if b[6] else 0)
        data = bytes([flags])
        for side in b[:5]:
            if side is None:
                data += b"\x00\x00" + color(None)
            else:
                data += bytes([BORDER_DG.get(side[0], 1), 0]) + color(side[1] or "000000")
        out.append(record(R["BORDER"], data))
    out.append(record(R["END_BORDERS"]))
    out.append(record(R["BEGIN_CELL_STYLE_XFS"], struct.pack("<I", 1)))
    out.append(record(R["XF"], struct.pack("<HHHHHBB", 0xFFFF, 0, 0, 0, 0, 0, 0) + struct.pack("<I", 1 << 12)))
    out.append(record(R["END_CELL_STYLE_XFS"]))
    out.append(record(R["BEGIN_CELL_XFS"], struct.pack("<I", len(xfs))))
    for font, fill, border, nf, akey, locked, hidden in xfs:
        h, v, wrap, indent, rot, shrink = akey
        bits = HALIGN.get(h, 0) | (VALIGN.get(v or "bottom", 2) << 3) | (0x40 if wrap else 0) | (0x100 if shrink else 0)
        bits |= (0x1000 if locked else 0) | (0x2000 if hidden else 0) | (0x3F << 16)  # own values, not the parent's
        out.append(record(R["XF"], struct.pack("<HHHHHBB", 0, nf, font, fill, border, min(rot, 255), min(indent, 250))
                          + struct.pack("<I", bits)))
    out.append(record(R["END_CELL_XFS"]))
    out.append(record(R["BEGIN_STYLES"], struct.pack("<I", 1)))
    out.append(record(R["STYLE"], struct.pack("<IHBB", 0, 1, 0, 0xFF) + wstr("Normal")))
    out.append(record(R["END_STYLES"]))
    out.append(record(R["BEGIN_DXFS"], struct.pack("<I", 0)) + record(R["END_DXFS"]))
    out.append(record(R["BEGIN_TABLE_STYLES"], struct.pack("<III", 0, 0xFFFFFFFF, 0xFFFFFFFF))
               + record(R["END_TABLE_STYLES"]))
    out.append(record(R["END_STYLE_SHEET"]))
    return b"".join(out)


def _serial(v) -> float:
    if isinstance(v, dt.datetime):
        d = v - dt.datetime(1899, 12, 30)  # noqa: DTZ001 - sheet dates have no zone
        return d.days + d.seconds / 86400 + d.microseconds / 86400e6
    if isinstance(v, dt.date):
        return float((v - dt.date(1899, 12, 30)).days)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 86400
    raise TypeError


def _sheet(ws, si, wb, titles, names, xf_of, isst, cached) -> bytes:
    out = [record(R["BEGIN_SHEET"])]
    fit = bool(ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage)
    said = ws.sheet_properties
    sums = 0x40 * bool(said.outlinePr.summaryBelow) | 0x80 * bool(said.outlinePr.summaryRight) if said.outlinePr else 0xC0
    out.append(record(R["WS_PROP"], bytes([sums, 0x04 | (1 if fit else 0), 0x00]) + color(_rgb(said.tabColor)) + struct.pack("<II", 0xFFFFFFFF, 0xFFFFFFFF)
                      + wstr("")))
    max_r, max_c = ws.max_row, ws.max_column
    out.append(record(R["WS_DIM"], struct.pack("<IIII", 0, max_r - 1, 0, max_c - 1)))
    view_flags = 0x04 | 0x08 | 0x10 | 0x100 | 0x200  # grid, headers, zeros, outline symbols, default header colour
    if ws.sheet_view.showGridLines is False:
        view_flags &= ~0x04
    if ws.sheet_view.rightToLeft:
        view_flags |= 0x20
    if wb.active is ws:
        view_flags |= 0x40
    view = struct.pack("<HIIIBBHHHHHI", view_flags, 0, 0, 0, 64, 0, 0, 100, 0, 0, 0, 0)
    out.append(record(R["BEGIN_WS_VIEWS"]) + record(R["BEGIN_WS_VIEW"], view))
    if ws.freeze_panes:
        m = re.fullmatch(r"([A-Z]+)(\d+)", ws.freeze_panes)
        col = Formula.cell(m.group(1) + "1")[1] & 0x3FFF
        row = int(m.group(2)) - 1
        pane = 0 if row and col else (2 if row else 1)
        out.append(record(R["PANE"], struct.pack("<ddIII", float(col), float(row), row, col, pane) + b"\x01"))
    out.append(record(R["END_WS_VIEW"]) + record(R["END_WS_VIEWS"]))
    fmt = ws.sheet_format
    default_h = float(fmt.defaultRowHeight or 15)
    out.append(record(R["WS_FMT_INFO"], struct.pack("<IHHHBB", 0xFFFFFFFF, 8, int(default_h * 20),
                                                    1 if fmt.customHeight else 0, 0, 0)))
    cols = []
    for letter, dim in sorted(ws.column_dimensions.items(), key=lambda kv: Formula.cell(kv[0] + "1")[1] & 0x3FFF):
        if dim.width is None and not dim.hidden and not dim.outlineLevel and not dim.collapsed:
            continue
        c0 = Formula.cell(letter + "1")[1] & 0x3FFF
        lo, hi = (dim.min - 1, dim.max - 1) if dim.min and dim.max else (c0, c0)
        width = dim.width if dim.width is not None else 8.43
        flags = (1 if dim.hidden else 0) | (2 if dim.width is not None else 0) | dim.outlineLevel << 8 | dim.collapsed << 12
        cols.append(record(R["COL_INFO"], struct.pack("<IIIIH", lo, hi, int(width * 256), 0, flags)))
    if cols:
        out.append(record(R["BEGIN_COL_INFOS"]) + b"".join(cols) + record(R["END_COL_INFOS"]))
    out.append(record(R["BEGIN_SHEET_DATA"]))
    rows: dict[int, list] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue
            rows.setdefault(cell.row - 1, []).append(cell)
    for r, dim in ws.row_dimensions.items():
        if dim.height is not None or dim.hidden or dim.outlineLevel or dim.collapsed:
            rows.setdefault(r - 1, [])
    for r in sorted(rows):
        dim = ws.row_dimensions.get(r + 1) if (r + 1) in ws.row_dimensions else None
        height = dim.height if dim is not None and dim.height is not None else default_h
        flags = (0x2000 if dim is not None and dim.height is not None else 0) | \
            (0x1000 if dim is not None and dim.hidden else 0) | \
            (dim.outlineLevel << 8 | dim.collapsed << 11 if dim is not None else 0)
        cells = rows[r]
        spans = b""
        if cells:
            lo, hi = cells[0].column - 1, cells[-1].column - 1
            spans = struct.pack("<I", 1) + struct.pack("<II", lo, hi)
        else:
            spans = struct.pack("<I", 0)
        out.append(record(R["ROW_HDR"], struct.pack("<IIHH", r, 0, round(height * 20), flags) + b"\x00" + spans))
        for cell in cells:
            out.append(_cell(cell, xf_of(cell), titles, names, isst, cached.get((ws.title, cell.coordinate))))
    out.append(record(R["END_SHEET_DATA"]))
    merges = list(ws.merged_cells.ranges)
    if merges:
        out.append(record(R["BEGIN_MERGE_CELLS"], struct.pack("<I", len(merges))))
        for m in merges:
            out.append(record(R["MERGE_CELL"], struct.pack("<IIII", m.min_row - 1, m.max_row - 1, m.min_col - 1,
                                                           m.max_col - 1)))
        out.append(record(R["END_MERGE_CELLS"]))
    out.append(_page(ws))
    out.append(record(R["END_SHEET"]))
    return b"".join(out)


def _page(ws) -> bytes:
    """BrtPrintOptions, BrtMargins, BrtPageSetup and the header and footer, in the order the Worksheet part has them;
    a margin openpyxl leaves unset takes Excel's default."""
    po, pm, ps = ws.print_options, ws.page_margins, ws.page_setup
    flags = (1 if po.horizontalCentered else 0) | (2 if po.verticalCentered else 0) | (8 if po.gridLines else 0)
    out = [record(R["PRINT_OPTIONS"], struct.pack("<H", flags))]
    margins = [pm.left, pm.right, pm.top, pm.bottom, pm.header, pm.footer]
    margins = [d if m is None else m for m, d in zip(margins, (0.7, 0.7, 0.75, 0.75, 0.3, 0.3))]
    out.append(record(R["MARGINS"], struct.pack("<6d", *margins)))
    paper = int(ps.paperSize or 1)
    scale = int(ps.scale or 100)
    fit_w = 1 if ps.fitToWidth is None else int(ps.fitToWidth)
    fit_h = 1 if ps.fitToHeight is None else int(ps.fitToHeight)
    setup_flags = (2 if ps.orientation == "landscape" else 0) | (0x40 if ps.orientation is None else 0)
    out.append(record(R["PAGE_SETUP"], struct.pack("<IIIIIiIIH", paper, scale, 600, 600, 1, 1, fit_w, fit_h,
                                                   setup_flags) + struct.pack("<I", 0xFFFFFFFF)))
    header, footer = ws.oddHeader, ws.oddFooter
    htext = _hf(header)
    ftext = _hf(footer)
    if htext or ftext:
        def ns(t):
            return wstr(t) if t else struct.pack("<I", 0xFFFFFFFF)
        out.append(record(R["BEGIN_HEADER_FOOTER"], struct.pack("<H", 0) + ns(htext) + ns(ftext) + ns("") + ns("")
                          + ns("") + ns("")) + record(R["END_HEADER_FOOTER"]))
    return b"".join(out)


def _hf(part) -> str:
    """Excel's header or footer code (&L &C &R sections) of an openpyxl header or footer."""
    out = []
    for code, sec in (("&L", part.left), ("&C", part.center), ("&R", part.right)):
        if sec.text:
            out.append(code + sec.text)
    return "".join(out)


def _cell(cell, xf: int, titles, names, isst, cached_value) -> bytes:
    head = struct.pack("<II", cell.column - 1, xf)
    v = cell.value
    if isinstance(v, str) and v.startswith("=") and cell.data_type == "f":
        rgce = Formula(v, titles, names).compile()
        tail = struct.pack("<H", 0) + struct.pack("<I", len(rgce)) + rgce + struct.pack("<I", 0)
        cv = cached_value
        if isinstance(cv, bool):
            return record(R["FMLA_BOOL"], head + bytes([cv]) + tail)
        if isinstance(cv, str) and cv in ERR:
            return record(R["FMLA_ERROR"], head + bytes([ERR[cv]]) + tail)
        if isinstance(cv, str):
            return record(R["FMLA_STRING"], head + wstr(cv) + tail)
        x = float(cv) if cv is not None else 0.0
        return record(R["FMLA_NUM"], head + struct.pack("<d", x) + tail)
    if v is None:
        return record(R["CELL_BLANK"], head)
    if isinstance(v, bool):
        return record(R["CELL_BOOL"], head + bytes([v]))
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        x = float(v)
        if x.is_integer() and -(1 << 29) <= x < (1 << 29):
            return record(R["CELL_RK"], head + struct.pack("<I", ((int(x) << 2) | 2) & 0xFFFFFFFF))
        return record(R["CELL_REAL"], head + struct.pack("<d", x))
    if isinstance(v, (dt.datetime, dt.date, dt.time, dt.timedelta)):
        return record(R["CELL_REAL"], head + struct.pack("<d", _serial(v)))
    if isinstance(v, str) and cell.data_type == "e":
        return record(R["CELL_ERROR"], head + bytes([ERR.get(v, 0x0F)]))
    return record(R["CELL_ISST"], head + struct.pack("<I", isst(str(v))))
