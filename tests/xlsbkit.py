"""Puts what xlsbmake does not write into its workbooks: more records in a sheet part, more parts and their
relationships, the drawing parts of a SpreadsheetML workbook (the same XML in both formats). The record layouts are
[MS-XLSB]'s; nothing of officeport's reader is used."""

from __future__ import annotations

import io
import posixpath
import re
import struct
import zipfile

import xlsbmake
from xlsbmake import record, wstr

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
NO_STR = struct.pack("<I", 0xFFFFFFFF)


def nstr(s: str | None) -> bytes:
    return NO_STR if s is None else wstr(s)


def walk(data: bytes):
    """(start, end, type) of each record."""
    pos = 0
    while pos < len(data):
        start = pos
        rtype = data[pos] & 0x7F
        pos += 1
        if data[start] & 0x80:
            rtype |= (data[pos] & 0x7F) << 7
            pos += 1
        size = 0
        for k in range(4):
            b = data[pos]
            pos += 1
            size |= (b & 0x7F) << (7 * k)
            if not b & 0x80:
                break
        pos += size
        yield start, pos, rtype


def insert(data: bytes, before: tuple, more: bytes) -> bytes:
    """more in front of the first record of one of the types."""
    for start, _end, rtype in walk(data):
        if rtype in before:
            return data[:start] + more + data[start:]
    raise ValueError(before)


# where a record goes in the Worksheet part (2.1.7.62): after the cells, before the merged cells ...
AFTER_DATA = (177, 461, 573, 477, 476, 130)
BEFORE_DVALS = (573, 494, 477, 476, 130)
BEFORE_PRINT = (477, 476, 130)
END = (130,)


def rels_xml(items: list) -> str:
    out = "".join(f'<Relationship Id="{i}" Type="{t if t.startswith("http") else R + t}" Target="{g}"'
                  + (' TargetMode="External"' if t == "hyperlink" else "") + "/>" for i, t, g in items)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.'
            f'org/package/2006/relationships">{out}</Relationships>')


def parts(path) -> dict:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def save(made: dict, path, types: dict | None = None):
    """types: part name -> content type to declare."""
    ct = made["[Content_Types].xml"]
    ct = ct.decode() if isinstance(ct, bytes) else ct
    add = "".join(f'<Override PartName="/{n}" ContentType="{t}"/>' for n, t in (types or {}).items()
                  if f'"/{n}"' not in ct)
    if 'Extension="png"' not in ct:
        add += '<Default Extension="png" ContentType="image/png"/>'
    if 'Extension="vml"' not in ct:
        add += '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
    made["[Content_Types].xml"] = ct.replace("</Types>", add + "</Types>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in made.items():
            z.writestr(name, data)
    return path


def sheet_part(n: int) -> str:
    return f"xl/worksheets/sheet{n}.bin"


def add_rel(made: dict, part: str, kind: str, target: str) -> str:
    """One more relationship of a part; its id."""
    name = f"{posixpath.dirname(part)}/_rels/{posixpath.basename(part)}.rels"
    had = made.get(name)
    had = had.decode() if isinstance(had, bytes) else had
    had = had or rels_xml([])
    rid = f"rId{len(re.findall('<Relationship ', had)) + 1}"
    made[name] = had.replace("</Relationships>", rels_xml([(rid, kind, target)]).split("relationships\">")[1])
    return rid


def add_records(made: dict, n: int, before: tuple, more: bytes) -> None:
    made[sheet_part(n)] = insert(made[sheet_part(n)], before, more)


DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"
CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"


def take_drawing(made: dict, source, n: int = 1, drawing: int = 1) -> None:
    """The drawing (with its charts and media) of a SpreadsheetML workbook's sheet `drawing` onto sheet n."""
    got = parts(io.BytesIO(source) if isinstance(source, bytes) else source)
    for name, data in got.items():
        if name.startswith(("xl/drawings/", "xl/charts/", "xl/media/")) and "vml" not in name.lower():
            made[name] = data
    target = f"../drawings/drawing{drawing}.xml"
    rid = add_rel(made, sheet_part(n), "drawing", target)
    add_records(made, n, END, record(550, wstr(rid)))  # BrtDrawing


def drawing_types(made: dict) -> dict:
    types = {}
    for name in made:
        if re.fullmatch(r"xl/drawings/drawing\d+\.xml", name):
            types[name] = DRAWING_TYPE
        elif re.fullmatch(r"xl/charts/chart\d+\.xml", name):
            types[name] = CHART_TYPE
    return types


# ---- comments (2.1.7.11)

def comments_part(authors: list, comments: list) -> bytes:
    """comments: (row, col, author index, text, [(first character, font index)])."""
    out = [record(628), record(630)]
    out += [record(632, wstr(a)) for a in authors]
    out += [record(631), record(633)]
    for row, col, who, text, runs in comments:
        out.append(record(635, struct.pack("<IIIII", who, row, row, col, col) + bytes(16)))
        body = bytes([1 if runs else 0]) + wstr(text)
        if runs:
            body += struct.pack("<I", len(runs)) + b"".join(struct.pack("<HH", a, f) for a, f in runs)
        out += [record(637, body), record(636)]
    out += [record(634), record(629)]
    return b"".join(out)


def vml(notes: list) -> str:
    """notes: (row, col, shown)."""
    shapes = "".join(
        f'<v:shape id="_x0000_s{1025 + k}" type="#_x0000_t202" style="position:absolute;margin-left:0;margin-top:0;'
        f'width:108pt;height:60pt;z-index:{k + 1};visibility:{"visible" if shown else "hidden"}" fillcolor="#ffffe1">'
        '<v:textbox/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>'
        f'<x:Anchor>{c + 1}, 15, {r}, 2, {c + 3}, 15, {r + 4}, 2</x:Anchor><x:AutoFill>False</x:AutoFill>'
        f'<x:Row>{r}</x:Row><x:Column>{c}</x:Column>' + ("<x:Visible/>" if shown else "") + "</x:ClientData></v:shape>"
        for k, (r, c, shown) in enumerate(notes))
    return ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
            'xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/>'
            '</o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
            f'<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>{shapes}</xml>')


def add_comments(made: dict, n: int, authors: list, comments: list, shown: tuple = ()) -> dict:
    made[f"xl/comments{n}.bin"] = comments_part(authors, comments)
    made[f"xl/drawings/vmlDrawing{n}.vml"] = vml([(r, c, (r, c) in shown) for r, c, *_ in comments])
    add_rel(made, sheet_part(n), "comments", f"../comments{n}.bin")
    rid = add_rel(made, sheet_part(n), "vmlDrawing", f"../drawings/vmlDrawing{n}.vml")
    add_records(made, n, END, record(551, wstr(rid)))  # BrtLegacyDrawing
    return {f"xl/comments{n}.bin": "application/vnd.ms-excel.comments"}


# ---- data validation (2.4.355)

def rfx(r1: int, r2: int, c1: int, c2: int) -> bytes:
    return struct.pack("<IIII", r1, r2, c1, c2)


def formula(rgce: bytes) -> bytes:
    return struct.pack("<I", len(rgce)) + rgce + struct.pack("<I", 0)


def ptg_str(s: str) -> bytes:
    return b"\x17" + struct.pack("<H", len(s)) + s.encode("utf-16-le")


def ptg_int(x: int) -> bytes:
    return b"\x1e" + struct.pack("<H", x)


def ptg_area(r1: int, r2: int, c1: int, c2: int) -> bytes:
    return b"\x25" + struct.pack("<IIHH", r1, r2, c1, c2)


TYPES = ("none", "whole", "decimal", "list", "date", "time", "textLength", "custom")
OPERATORS = ("between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual",
             "lessThanOrEqual")
STYLES = ("stop", "warning", "information")


def dval(ranges: list, kind: str, operator: str = "between", one: bytes = b"", two: bytes = b"", *, blank=False,
         hide_arrow=False, show_input=False, show_error=False, style="stop", titles=("", "", "", ""),
         typed_list=False) -> bytes:
    """titles: error title, error, prompt title, prompt."""
    flags = TYPES.index(kind) | STYLES.index(style) << 4 | (0x80 if typed_list else 0) | (0x100 if blank else 0)
    flags |= (0x200 if hide_arrow else 0) | (0x40000 if show_input else 0) | (0x80000 if show_error else 0)
    flags |= OPERATORS.index(operator) << 20
    body = struct.pack("<I", flags) + struct.pack("<I", len(ranges)) + b"".join(rfx(*r) for r in ranges)
    body += b"".join(nstr(t or None) for t in titles)
    return record(64, body + formula(one) + formula(two))


def dvals(rules: list) -> bytes:
    return record(573, struct.pack("<HIIII", 0, 0, 0, 0, len(rules))) + b"".join(rules) + record(574)


# ---- filters and sorting (2.4.3, 2.4.232)

def autofilter(ref: tuple, columns: list, sort: bytes = b"") -> bytes:
    """columns: (column, flags, body); flags: 1 the arrow hidden, 2 no button."""
    out = record(161, rfx(*ref))
    for col, flags, body in columns:
        out += record(163, struct.pack("<IH", col, flags)) + body + record(164)
    return out + sort + record(162)


def values(items: list, blank: bool = False) -> bytes:
    return (record(165, struct.pack("<II", blank, 1)) + b"".join(record(167, wstr(v)) for v in items) + record(166))


SIGNS = {"lessThan": 1, "equal": 2, "lessThanOrEqual": 3, "greaterThan": 4, "notEqual": 5, "greaterThanOrEqual": 6}


def custom(items: list, both: bool = False) -> bytes:
    """items: (operator, a number, a text, True, or None for blanks)."""
    out = record(172, struct.pack("<I", both))
    for op, v in items:
        if v is None:
            data = bytes([0x0C if op == "equal" else 0x0E, SIGNS[op]]) + bytes(8) + nstr(None)
        elif isinstance(v, bool):
            data = bytes([8, SIGNS[op], v, 0]) + bytes(6) + nstr(None)
        elif isinstance(v, str):
            data = bytes([6, SIGNS[op]]) + bytes(8) + wstr(v)
        else:
            data = bytes([4, SIGNS[op]]) + struct.pack("<d", v) + nstr(None)
        out += record(174, data)
    return out + record(173)


def top10(n: float, top: bool = True, percent: bool = False) -> bytes:
    return record(170, bytes([(1 if top else 0) | (2 if percent else 0)]) + struct.pack("<dd", n, 0.0))


def sort_state(ref: tuple, keys: list, *, case=False, across=False) -> bytes:
    """keys: (range, descending, sort by: 0 values, 1 cell colour[, a list of its own that gives the order])."""
    flags = (1 if across else 0) | (2 if case else 0)
    out = record(530, struct.pack("<H", flags) + rfx(*ref))
    for rng, down, by, *listed in keys:
        out += record(532, struct.pack("<H", (1 if down else 0) | by << 1) + rfx(*rng) + bytes(8)
                      + nstr(listed[0] if listed else None)) + record(533)
    return out + record(531)


# ---- protection (2.4.813)

PROTECT = ("objects", "scenarios", "formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows",
           "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells", "sort", "autoFilter", "pivotTables",
           "selectUnlockedCells")


def protection(allowed: set, password: int = 0, on: bool = True) -> bytes:
    """fLocked, then the fifteen flags, each set where the thing is allowed."""
    return record(535, struct.pack("<H16I", password, on, *(name in allowed for name in PROTECT)))


def protection_iso(allowed: set, hashed: bytes, salt: bytes, name: str = "SHA-512", spins: int = 100000) -> bytes:
    """BrtSheetProtectionIso (2.4.814): the rounds, the flags, the hash, the salt, the algorithm."""
    return record(678, struct.pack("<17I", spins, 1, *(x in allowed for x in PROTECT))
                  + struct.pack("<I", len(hashed)) + hashed + struct.pack("<I", len(salt)) + salt + nstr(name))


# ---- manual page breaks (2.4.39, 2.4.262)

def breaks(rows: tuple = (), cols: tuple = ()) -> bytes:
    out = b""
    for first, last, ids, end in ((392, 393, rows, 16383), (394, 395, cols, 1048575)):
        if ids:
            out += record(first, struct.pack("<II", len(ids), len(ids)))
            out += b"".join(record(396, struct.pack("<IIIII", i, 0, end, 1, 0)) for i in ids)
            out += record(last)
    return out


# ---- icon sets (2.4.35)

ICONS = ("3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
         "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating",
         "5Quarters")


def cfvo(kind: int, x: float, gte: bool = True, rgce: bytes = b"") -> bytes:
    body = formula(rgce) if rgce else b""
    return record(471, struct.pack("<IdIII", kind, x, 1, gte, len(body)) + body)


def icon_block(ref: tuple, name: str, points: list, *, reverse=False, show=True, priority=1) -> bytes:
    """points: cfvo records."""
    block = record(461, struct.pack("<III", 1, 0, 1) + rfx(*ref))
    rule = record(463, struct.pack("<IIIIiIIHIII", 6, 4, 0xFFFFFFFF, priority, 0, 0, 0, 0, 0, 0, 0) + NO_STR)
    flags = (0 if show else 2) | (4 if reverse else 0)
    body = record(465, struct.pack("<IH", ICONS.index(name), flags)) + b"".join(points) + record(466)
    return block + rule + body + record(464) + record(462)


# ---- chart sheets (2.1.7.7)

def chartsheet_part(rid: str, landscape: bool | None = True, footer: str = "") -> bytes:
    """rid: the drawing's relationship; landscape None: no page setup."""
    out = record(129) + record(651, struct.pack("<H", 1) + bytes(8) + wstr(""))
    out += record(139) + record(141, struct.pack("<HII", 0, 100, 0)) + record(142) + record(140)
    out += record(476, struct.pack("<6d", 0.7, 0.7, 0.75, 0.75, 0.3, 0.3))
    if landscape is not None:
        out += record(652, struct.pack("<IIIIHH", 1, 600, 600, 1, 1, 2 if landscape else 0) + NO_STR)
    if footer:
        out += record(479, struct.pack("<H", 0) + NO_STR + wstr(footer) + NO_STR * 4) + record(480)
    return out + record(550, wstr(rid)) + record(130)


def make_chartsheet(made: dict, n: int, source, landscape: bool | None = True, footer: str = "", drawing: int = 1) -> dict:
    """Sheet n of the workbook becomes a chart sheet showing the drawing of a SpreadsheetML workbook."""
    got = parts(io.BytesIO(source) if isinstance(source, bytes) else source)
    for name, data in got.items():
        if name.startswith(("xl/drawings/", "xl/charts/", "xl/media/")):
            made[name] = data
    part = f"xl/chartsheets/sheet{n}.bin"
    del made[sheet_part(n)]
    rid = add_rel(made, part, "drawing", f"../drawings/drawing{drawing}.xml")
    made[part] = chartsheet_part(rid, landscape, footer)
    rels = made["xl/_rels/workbook.bin.rels"]
    rels = rels.decode() if isinstance(rels, bytes) else rels
    made["xl/_rels/workbook.bin.rels"] = rels.replace(
        f'{R}worksheet" Target="worksheets/sheet{n}.bin"', f'{R}chartsheet" Target="chartsheets/sheet{n}.bin"')
    return {part: "application/vnd.ms-excel.chartsheet"}


# ---- the records of Excel 2010 (future records: an FRTHeader, then the record's own fields)

def frt(ranges: list | None = None, formulas: tuple = ()) -> bytes:
    """An FRTHeader (2.5.61): flags, the ranges (FRTSqrefs), the formulas (FRTFormulas)."""
    out = struct.pack("<I", (2 if ranges is not None else 0) | (4 if formulas else 0))
    if ranges is not None:
        out += struct.pack("<IIi", 1, 2, len(ranges)) + b"".join(rfx(*r) for r in ranges)
    if formulas:
        out += struct.pack("<I", len(formulas))
        out += b"".join(struct.pack("<III", 2, len(rgce), 0) + rgce for rgce in formulas)
    return out


def dval_list(text: str) -> bytes:
    return record(681, wstr(text))


def dval14(ranges: list, kind: str, operator: str = "between", one: bytes = b"", two: bytes = b"", *, blank=False,
           hide_arrow=False, show_input=False, show_error=False, style="stop", titles=("", "", "", "")) -> bytes:
    """BrtDVal14 (2.4.357); one and two are rgce."""
    flags = TYPES.index(kind) | STYLES.index(style) << 4 | (0x100 if blank else 0)
    flags |= (0x200 if hide_arrow else 0) | (0x40000 if show_input else 0) | (0x80000 if show_error else 0)
    flags |= OPERATORS.index(operator) << 20 | (1 << 24 if one else 0) | (1 << 25 if two else 0)
    return record(1053, frt(ranges, tuple(f for f in (one, two) if f)) + struct.pack("<I", flags)
                  + b"".join(nstr(t or None) for t in titles))


def cf14(ref: tuple, *rules: bytes) -> bytes:
    """BrtBeginConditionalFormatting14 and the rules' records."""
    return record(1046, frt([ref]) + struct.pack("<II", len(rules), 0)) + b"".join(rules)


def rule14(kind: int, priority: int = 1, guid: bytes | None = None, *records: bytes) -> bytes:
    """BrtBeginCFRule14 (kind: 1 cell value, 3 colour scale, 4 data bar, 6 icon set), then its records."""
    head = frt() + struct.pack("<IIIiiIIHIIII", kind, {1: 0, 3: 2, 4: 3, 6: 4}[kind], 0, priority, 0, 0, 0, 0, 0, 0, 0, 0)
    return record(1048, head + (guid or bytes(16)) + struct.pack("<I", guid is not None) + NO_STR) + b"".join(records)


def cfvo14(kind: int, x: float = 0.0, gte: bool = True, rgce: bytes = b"") -> bytes:
    """kind: 1 number, 2 min, 3 max, 4 percent, 5 percentile, 7 formula, 8 automatic min, 9 automatic max."""
    return record(1050, frt(None, (rgce,) if rgce else ()) + struct.pack("<IdIII", kind, x, 1, gte, len(rgce)))


def databar14(*, short=0, long=100, show=True, axis=0, border=False, gradient=True, negative=False,
              negative_border=False) -> bytes:
    flags = (1 if border else 0) | (2 if gradient else 0) | (4 if negative else 0) | (8 if negative_border else 0)
    return record(1051, bytes(4) + struct.pack("<BBBBBH", short, long, show, 0, axis, flags))


def color14(rgb: str) -> bytes:
    return record(1055, bytes(4) + xlsbmake.color(rgb))


def iconset14(which: int, *, custom=False, only=False, reverse=False) -> bytes:
    return record(1052, bytes(4) + struct.pack("<IH", which, custom | only << 1 | reverse << 2))


def icon(which: int, at: int) -> bytes:
    return record(1112, bytes(4) + struct.pack("<iI", which, at & 0xFFFFFFFF))


def data_bar(ref: tuple, color: str, points: list, guid: bytes, priority: int = 1) -> bytes:
    """A data bar in the records of 2007, tied to its extension by a guid (BrtCFRuleExt)."""
    block = record(461, struct.pack("<III", 1, 0, 1) + rfx(*ref))
    rule = record(463, struct.pack("<IIIIiIIHIII", 4, 3, 0xFFFFFFFF, priority, 0, 0, 0, 0, 0, 0, 0) + NO_STR)
    body = record(467, struct.pack("<BBB", 10, 90, 1)) + b"".join(points) + record(564, xlsbmake.color(color))
    return block + rule + body + record(468) + record(1146, bytes(4) + guid) + record(464) + record(462)
