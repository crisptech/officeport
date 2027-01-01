"""SpreadsheetML (ECMA-376 Part 1, section 18): .xlsx, .xlsm (macros left out) and .xltx read; .xlsx written."""

from __future__ import annotations

import colorsys
import datetime as dt
import math
import re
import zipfile
from pathlib import Path

from ..errors import OfficeportError
from ..package import Package
from . import calc, condwrite, filters, links, notes, numfmt, outline, protection, validation, xmlio
from . import formula as fx
from .model import (
    MAX_CELLS,
    MAX_COLS,
    MAX_ROWS,
    MAX_RUNS,
    PAPER,
    RICH,
    Align,
    Border,
    Cell,
    Dxf,
    Fill,
    Font,
    Name,
    Rule,
    Sheet,
    Side,
    Style,
    StyleTable,
    Workbook,
    col_letter,
    col_number,
    datetime_to_serial,
    serial_to_datetime,
    timedelta_to_days,
)

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

MDW = 7  # maximum digit width in pixels of the default font (Calibri 11 at 96 dpi)
# A column width is counted in widths of the default font's digits (ECMA-376 Part 1, 18.3.1.13). On a page that is
# the digit's real width, unrounded: Calibri 11's (and its metric twin Carlito's) is 5.55 points, which is also how
# LibreOffice lays the width out (measured in M16 16d-1: 1 to 100 characters, 5.55 points each).
CHAR_PT = 5.55


def chars_to_points(width: float) -> float:
    """A column width in Excel's units as points."""
    return width * CHAR_PT


def points_to_chars(points: float) -> float:
    return round(points / CHAR_PT * 256) / 256


# ECMA-376 Part 1, 18.8.27 indexedColors: the default palette
INDEXED = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF"] * 2 + [
    "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080", "9999FF", "993366", "FFFFCC",
    "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000",
    "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF",
    "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300",
    "993300", "993366", "333399", "333333"]
GRADIENTS = "Gradient fills kept as their first colour"
THEME_ORDER = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink",
               "folHlink"]
DEFAULT_THEME = {"dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6", "accent1": "4472C4",
                 "accent2": "ED7D31", "accent3": "A5A5A5", "accent4": "FFC000", "accent5": "5B9BD5",
                 "accent6": "70AD47", "hlink": "0563C1", "folHlink": "954F72"}


def tint(rgb: str, t: float) -> str:
    """A colour lightened (t > 0) or darkened (t < 0) in HLS, as ECMA-376 18.8.19 says."""
    if not t:
        return rgb
    r, g, b = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, lum, s = colorsys.rgb_to_hls(r, g, b)
    lum = lum * (1 + t) if t < 0 else lum * (1 - t) + t
    r, g, b = colorsys.hls_to_rgb(h, min(max(lum, 0), 1), s)
    return "".join(f"{round(v * 255):02X}" for v in (r, g, b))


class _Colors:
    def __init__(self, theme: dict, indexed: list):
        self.theme, self.indexed = theme, indexed

    def __call__(self, el) -> str | None:
        if el is None:
            return None
        a = el.attrib
        rgb = None
        if "rgb" in a:
            v = a["rgb"].upper()
            rgb = v[-6:] if re.fullmatch(r"[0-9A-F]{6}|[0-9A-F]{8}", v) else None
        elif "theme" in a:
            try:
                rgb = self.theme.get(THEME_ORDER[int(a["theme"])])
            except (ValueError, IndexError):
                rgb = None
        elif "indexed" in a:
            try:
                i = int(a["indexed"])
            except ValueError:
                i = -1
            rgb = self.indexed[i] if 0 <= i < len(self.indexed) else None
        elif a.get("auto") in ("1", "true"):
            return None
        if rgb and "tint" in a:
            try:
                rgb = tint(rgb, float(a["tint"]))
            except ValueError:
                pass
        return rgb


def _q(tag: str) -> str:
    return f"{{{NS}}}{tag}"


def _bool(v, default=False) -> bool:
    if v is None:
        return default
    return v not in ("0", "false", "False")


def _float(v, default=None):
    try:
        x = float(v)
    except (TypeError, ValueError):
        return default
    return x if math.isfinite(x) else default


def _int(v, default=0):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


_CELLREF = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d{1,7})$")


_COLS: dict[str, int] = {}


def _col(letters: str) -> int:
    n = _COLS.get(letters)
    if n is None:
        n = _COLS[letters] = col_number(letters)
    return n


def parse_ref(r: str) -> tuple[int, int] | None:
    m = _CELLREF.match(r or "")
    if not m:
        return None
    row, col = int(m.group(2)) - 1, _col(m.group(1))
    if not (0 <= row < MAX_ROWS and 0 <= col < MAX_COLS):
        return None
    return row, col


def parse_range(r: str) -> tuple[int, int, int, int] | None:
    a, _, b = (r or "").partition(":")
    p, q = parse_ref(a), parse_ref(b or a)
    if p is None or q is None:
        return None
    return min(p[0], q[0]), min(p[1], q[1]), max(p[0], q[0]), max(p[1], q[1])


# ---- reading

def theme_colors(root) -> dict:
    """The colours a theme part states, by name."""
    out = {}
    scheme = root.find(f".//{{{A_NS}}}clrScheme")
    for child in scheme if scheme is not None else ():
        for c in child:
            val = c.get("lastClr") if xmlio.local(c.tag) == "sysClr" else c.get("val")
            if val and re.fullmatch(r"[0-9A-Fa-f]{6}", val):
                out[xmlio.local(child.tag)] = val.upper()
    return out


def _theme(pkg: Package, wb_part: str) -> dict:
    """The workbook's colours by name, and "minor": the font of its text."""
    theme = dict(DEFAULT_THEME)
    for typ, target in pkg.rels(wb_part).values():
        if typ.endswith("/theme") and pkg.has(target):
            root = pkg.xml(target)
            face = root.find(f".//{{{A_NS}}}minorFont/{{{A_NS}}}latin")
            if face is not None and face.get("typeface"):
                theme["minor"] = face.get("typeface")
            theme.update(theme_colors(root))
            break
    return theme


def _font(el, colors: _Colors, name: str = "Calibri", size: float = 11.0) -> Font:
    """A <font> of the style sheet or an <rPr> of a run (ECMA-376 18.8.22 and 18.4.7); name and size: what it doesn't say."""
    g = {xmlio.local(c.tag): c for c in el}
    u = g.get("u")
    underline = None if u is None else (u.get("val") or "single")
    if underline == "none":
        underline = None
    va = g.get("vertAlign")
    vert = va.get("val") if va is not None and va.get("val") in ("superscript", "subscript") else None
    face = g.get("name", g.get("rFont"))
    points = _float(g["sz"].get("val"), size) if "sz" in g else size
    return Font(name=(face.get("val") if face is not None else name) or name,
                size=points if 0 < points <= 409 else size,
                bold="b" in g and _bool(g["b"].get("val"), True),
                italic="i" in g and _bool(g["i"].get("val"), True), underline=underline,
                strike="strike" in g and _bool(g["strike"].get("val"), True), color=colors(g.get("color")), vert=vert)


def _runs(el, text: str, colors: _Colors, base: Font, wb: Workbook) -> tuple | None:
    """The runs of an <si> or <is> with fonts of their own, or None. A run without rPr has the cell's font; one with
    rPr takes nothing from the cell (18.4.7 states no inheritance, and LibreOffice draws it so): what it leaves out is
    off and the colour automatic, its name and size those of the workbook's default font (Excel always writes both;
    LibreOffice draws its own Cambria 11 for them)."""
    out: list = []
    for child in el:
        tag = xmlio.local(child.tag)
        if tag not in ("t", "r"):
            continue
        t = child if tag == "t" else child.find(_q("t"))
        if t is None or not t.text:
            continue
        rpr = child.find(_q("rPr")) if tag == "r" else None
        font = None if rpr is None else _font(rpr, colors, base.name, base.size)
        said = xmlio.unescape_x(t.text)
        if out and out[-1][1] == font:
            out[-1] = (out[-1][0] + said, font)
        else:
            out.append((said, font))
        if len(out) > MAX_RUNS:
            break
    if not any(font is not None for _t, font in out):
        return None
    if len(out) > MAX_RUNS or "".join(t for t, _f in out) != text:
        wb.note(RICH)
        return None
    return tuple(out)


def _dxf(el, colors: _Colors) -> Dxf:
    """A <dxf> (18.8.14). Unlike a cell style's, a solid fill's color is its background color."""
    font: list = []
    fill = None
    sides: list = []
    numfmt_code = None
    for child in el:
        tag = xmlio.local(child.tag)
        if tag == "font":
            for x in child:
                name = xmlio.local(x.tag)
                if name in ("b", "i", "strike"):
                    font.append(({"b": "bold", "i": "italic"}.get(name, name), _bool(x.get("val"), True)))
                elif name == "u":
                    font.append(("underline", x.get("val") or "single"))
                elif name == "color" and colors(x):
                    font.append(("color", colors(x)))
        elif tag == "fill":
            p = child.find(_q("patternFill"))
            if p is not None:
                pattern = p.get("patternType") or "solid"
                fg, bg = colors(p.find(_q("fgColor"))), colors(p.find(_q("bgColor")))
                if pattern == "solid":
                    if bg or fg:
                        fill = Fill("solid", bg or fg)
                elif pattern != "none":
                    fill = Fill(pattern, fg, bg)
        elif tag == "border":
            for side in ("left", "right", "top", "bottom"):
                s = child.find(_q(side))
                if s is None:
                    s = child.find(_q({"left": "start", "right": "end"}.get(side, side)))
                if s is not None and s.get("style") and s.get("style") != "none":
                    sides.append((side, Side(s.get("style"), colors(s.find(_q("color"))))))
        elif tag == "numFmt":
            numfmt_code = child.get("formatCode")
    return Dxf(tuple(font), fill, tuple(sides), numfmt_code)


def _sqref(text: str) -> tuple:
    """The ranges of a sqref; whole columns and rows too."""
    out = []
    for part in text.split():
        rng = parse_range(part)
        if rng is None:
            a, _, b = part.replace("$", "").partition(":")
            b = b or a
            if re.fullmatch(r"[A-Za-z]{1,3}", a) and re.fullmatch(r"[A-Za-z]{1,3}", b):
                lo, hi = sorted((col_number(a), col_number(b)))
                rng = (0, lo, MAX_ROWS - 1, hi) if hi < MAX_COLS else None
            elif re.fullmatch(r"\d{1,7}", a) and re.fullmatch(r"\d{1,7}", b):
                lo, hi = sorted((int(a) - 1, int(b) - 1))
                rng = (lo, 0, hi, MAX_COLS - 1) if 0 <= lo and hi < MAX_ROWS else None
        if rng:
            out.append(rng)
    return tuple(out)


def _rule(el, colors: _Colors, wb: Workbook) -> Rule:
    a = el.attrib
    at = _int(a.get("dxfId"), -1)
    rule = Rule(a.get("type") or "", priority=_int(a.get("priority")), stop=_bool(a.get("stopIfTrue")),
                dxf=wb.dxfs[at] if 0 <= at < len(wb.dxfs) else None, operator=a.get("operator") or "",
                formulas=tuple(xmlio.unescape_x(f.text or "") for f in el.findall(_q("formula"))),
                text=xmlio.unescape_x(a.get("text") or ""), rank=_int(a.get("rank"), 10),
                percent=_bool(a.get("percent")), bottom=_bool(a.get("bottom")),
                above=_bool(a.get("aboveAverage"), True), equal=_bool(a.get("equalAverage")),
                std_dev=max(0, _int(a.get("stdDev"))))
    graded = el.find(_q(rule.type)) if rule.type in ("colorScale", "dataBar") else None
    if graded is not None:
        rule.cfvo = tuple((v.get("type") or "", v.get("val") or "") for v in graded.findall(_q("cfvo")))
        rule.colors = tuple(colors(c) for c in graded.findall(_q("color")))
        rule.min_length = _int(graded.get("minLength"), 10)
        rule.max_length = _int(graded.get("maxLength"), 90)
        rule.show_value = _bool(graded.get("showValue"), True)
    icons = el.find(_q("iconSet")) if rule.type == "iconSet" else None
    if icons is not None:
        _icons(rule, icons, _q("cfvo"), lambda v: v.get("val") or "")
    return rule


def _icons(rule: Rule, el, point: str, value) -> None:
    """An iconSet element (18.3.1.49, and the Excel 2010 one, which keeps each point's value in an xm:f)."""
    rule.icon_set = el.get("iconSet") or "3TrafficLights1"
    rule.show_value = _bool(el.get("showValue"), True)
    rule.reverse = _bool(el.get("reverse"))
    points = el.findall(point)
    rule.cfvo = tuple((v.get("type") or "", value(v)) for v in points)
    rule.gte = tuple(_bool(v.get("gte"), True) for v in points)
    rule.custom = tuple((c.get("iconSet") or "", _int(c.get("iconId"), -1)) for c in el.findall(f"{{{X14_NS}}}cfIcon")) \
        if _bool(el.get("custom")) else ()


def _x14_icons(rule: Rule, el) -> bool:
    """The icon set of an Excel 2010 rule into a rule; False when it has none."""
    icons = el.find(f"{{{X14_NS}}}iconSet")
    if icons is None:
        return False
    rule.type = "iconSet"
    _icons(rule, icons, f"{{{X14_NS}}}cfvo", lambda v: v.findtext(f"{{{XM_NS}}}f") or "")
    return True


def _bar_twin(rule: Rule, el, colors: _Colors) -> None:
    """An Excel 2010 data bar rule over the plain rule it extends ([MS-XLSX] 2.6.3): how the bar looks, where it starts."""
    bar = el.find(f"{{{X14_NS}}}dataBar")
    if bar is None or rule.type != "dataBar":
        return
    rule.gradient = _bool(bar.get("gradient"), True)
    rule.min_length = _int(bar.get("minLength"), rule.min_length)
    rule.max_length = _int(bar.get("maxLength"), rule.max_length)
    rule.show_value = _bool(bar.get("showValue"), rule.show_value)
    axis = bar.get("axisPosition") or "automatic"
    rule.axis = axis if axis in ("middle", "none") else "automatic"

    def color(tag: str, otherwise: str | None) -> str | None:
        return colors(bar.find(f"{{{X14_NS}}}{tag}")) or otherwise

    own = rule.colors[0] if rule.colors else None
    if _bool(bar.get("border")):
        rule.bar_border = color("borderColor", own)
        rule.negative_border = rule.bar_border if _bool(bar.get("negativeBarBorderColorSameAsPositive"), True) \
            else color("negativeBorderColor", rule.bar_border)
    if not _bool(bar.get("negativeBarColorSameAsPositive")):
        rule.negative = color("negativeFillColor", "FF0000")
    rule.axis_color = color("axisColor", "000000")
    points = [(v.get("type") or "", v.findtext(f"{{{XM_NS}}}f") or "") for v in bar.findall(f"{{{X14_NS}}}cfvo")]
    if len(points) == 2:
        rule.cfvo = tuple(points)


def _styles(pkg: Package, part: str | None, wb: Workbook, colors: _Colors) -> list[int]:
    """The cellXfs as indexes into wb.styles."""
    table = StyleTable(wb)
    if part is None or not pkg.has(part):
        return [0]
    root = pkg.xml(part)
    fmts = dict(numfmt.BUILTIN)
    for nf in root.iter(_q("numFmt")):
        fmts[_int(nf.get("numFmtId"), -1)] = nf.get("formatCode") or "General"
    pal = root.find(f"{_q('colors')}/{_q('indexedColors')}")
    if pal is not None:
        colors.indexed = [(c.get("rgb") or "FF000000").upper()[-6:] for c in pal] or colors.indexed
    el = root.find(_q("fonts"))
    fonts = [_font(f, colors) for f in (el if el is not None else [])]
    fills = []
    el = root.find(_q("fills"))
    for f in (el if el is not None else []):
        p = f.find(_q("patternFill"))
        if p is not None:
            pattern = p.get("patternType") or ("solid" if p.find(_q("fgColor")) is not None else "none")
            if pattern == "none":
                fills.append(None)
            else:
                fills.append(Fill(pattern, colors(p.find(_q("fgColor"))), colors(p.find(_q("bgColor")))))
        else:
            stop = f.find(f".//{_q('stop')}")
            if stop is not None:
                wb.note(GRADIENTS)
                fills.append(Fill("solid", colors(stop.find(_q("color")))))
            else:
                fills.append(None)
    borders = []
    el = root.find(_q("borders"))
    for b in (el if el is not None else []):
        sides = {}
        for side in ("left", "right", "top", "bottom", "diagonal"):
            s = b.find(_q(side))
            if s is None:
                s = b.find(_q({"left": "start", "right": "end"}.get(side, side)))
            if s is not None and s.get("style") and s.get("style") != "none":
                sides[side] = Side(s.get("style"), colors(s.find(_q("color"))))
        borders.append(Border(**sides, diagonal_up=_bool(b.get("diagonalUp")),
                              diagonal_down=_bool(b.get("diagonalDown"))) if sides else None)
    el = root.find(_q("dxfs"))
    wb.dxfs = [_dxf(d, colors) for d in (el if el is not None else [])]
    out = []
    el = root.find(_q("cellXfs"))
    for xf in (el if el is not None else []):
        fi = _int(xf.get("fontId"))
        font = fonts[fi] if 0 <= fi < len(fonts) else (fonts[0] if fonts else Font())
        fl = _int(xf.get("fillId"))
        fill = fills[fl] if 0 <= fl < len(fills) else None
        bo = _int(xf.get("borderId"))
        border = borders[bo] if 0 <= bo < len(borders) else None
        al = xf.find(_q("alignment"))
        align = None
        if al is not None:
            align = Align(horizontal=al.get("horizontal") if al.get("horizontal") not in (None, "general") else None,
                          vertical=al.get("vertical") if al.get("vertical") not in (None, "bottom") else None,
                          wrap=_bool(al.get("wrapText")), indent=max(0, min(_int(al.get("indent")), 250)),
                          rotation=max(0, min(_int(al.get("textRotation")), 255)), shrink=_bool(al.get("shrinkToFit")))
            if align == Align():
                align = None
        pr = xf.find(_q("protection"))
        out.append(table.index(Style(font=font, fill=fill, border=border, align=align,
                                     numfmt=fmts.get(_int(xf.get("numFmtId")), "General"),
                                     locked=_bool(pr.get("locked"), True) if pr is not None else True,
                                     hidden=_bool(pr.get("hidden")) if pr is not None else False)))
    if out:
        # the first cell format is what cells with no s="" get: make it the workbook's default
        first = wb.styles[out[0]]
        if out[0] != 0:
            wb.styles[0], wb.styles[out[0]] = first, wb.styles[0]
            table.index_of = {s: i for i, s in enumerate(wb.styles)}
            out = [0 if i == out[0] else (out[0] if i == 0 else i) for i in out]
    return out or [0]


def _shared_strings(pkg: Package, part: str | None, wb: Workbook, colors: _Colors) -> tuple[list[str], dict]:
    """The strings, and the runs of the ones with mixed formatting by their index."""
    if part is None or not pkg.has(part):
        return [], {}
    info = pkg.members[part.lower()]
    out = []
    rich: dict = {}
    for ev, el in xmlio.stream(pkg.zip, info):
        if ev == "end" and el.tag == _q("si"):
            parts = []
            runs = 0
            for child in el:
                tag = xmlio.local(child.tag)
                if tag == "t":
                    parts.append(child.text or "")
                elif tag == "r":
                    runs += 1
                    t = child.find(_q("t"))
                    if t is not None:
                        parts.append(t.text or "")
            out.append(xmlio.unescape_x("".join(parts)))
            if runs:
                found = _runs(el, out[-1], colors, wb.styles[0].font, wb)
                if found:
                    rich[len(out) - 1] = found
            el.clear()
        elif ev == "end" and el.tag == _q("sst"):
            el.clear()
    return out, rich


def read(path: str | Path) -> Workbook:
    pkg = Package(path)
    try:
        return _read(pkg)
    finally:
        pkg.close()


def _read(pkg: Package) -> Workbook:
    wb = Workbook()
    wb_part = None
    for typ, target in pkg.rels("").values():
        if typ.endswith("/officeDocument"):
            wb_part = target
    if wb_part is None:
        wb_part = "xl/workbook.xml"
    if not pkg.has(wb_part):
        raise OfficeportError("Not a spreadsheet: the workbook part is missing")
    if wb_part.lower().endswith(".bin"):
        raise OfficeportError("This is a binary workbook (.xlsb)")
    rels = pkg.rels(wb_part)
    root = pkg.xml(wb_part)
    if root.tag != _q("workbook"):
        raise OfficeportError("Not a spreadsheet: the workbook part is not SpreadsheetML")
    pr = root.find(_q("workbookPr"))
    wb.date1904 = pr is not None and _bool(pr.get("date1904"))
    lock = root.find(_q("workbookProtection"))
    if lock is not None and _bool(lock.get("lockStructure")):
        wb.locked = True
        if any(lock.get(k) for k in ("workbookPassword", "workbookHashValue")):
            wb.note(protection.BOOK)
    how = root.find(_q("calcPr"))
    if how is not None:
        wb.as_shown = not _bool(how.get("fullPrecision"), True)
        if _bool(how.get("iterate")):
            wb.circles = calc.circles(_int(how.get("iterateCount"), calc.STEPS), _float(how.get("iterateDelta")))
    view = root.find(f"{_q('bookViews')}/{_q('workbookView')}")
    active = _int(view.get("activeTab")) if view is not None else 0
    wb.theme = _theme(pkg, wb_part)
    colors = _Colors(wb.theme, list(INDEXED))
    styles_part = sst_part = None
    for typ, target in rels.values():
        if typ == REL_BASE + "styles":
            styles_part = target
        elif typ == REL_BASE + "sharedStrings":
            sst_part = target
    if any(n.endswith("vbaproject.bin") for n in pkg.members):
        wb.note("Macros (VBA) left out")
    xf = _styles(pkg, styles_part, wb, colors)
    sst, rich = _shared_strings(pkg, sst_part, wb, colors)
    sheets_el = root.find(_q("sheets"))
    cells = [0]
    local: list = []  # the sheets as a defined name counts them: an index into wb.sheets, None for one that is no worksheet
    for s in (sheets_el if sheets_el is not None else []):
        rid = s.get(f"{{{R_NS}}}id")
        typ, target = rels.get(rid, ("", ""))
        name = s.get("name") or f"Sheet{len(wb.sheets) + 1}"
        state = s.get("state") or "visible"
        if not typ.endswith("/worksheet"):
            wb.note("Chart sheets and dialog sheets left out")
            local.append(None)
            if typ.endswith("/chartsheet") and pkg.has(target):
                chart = Sheet(name=name, state=state if state in ("visible", "hidden", "veryHidden") else "visible")
                _chart_sheet(pkg, target, chart, wb, xf, sst, rich, colors, cells)
                wb.chart_sheets.append((len(wb.sheets), chart))
            continue
        if not pkg.has(target):
            raise OfficeportError(f"The worksheet {name} is missing")
        sheet = Sheet(name=name, state=state if state in ("visible", "hidden", "veryHidden") else "visible")
        _sheet(pkg, target, sheet, wb, xf, sst, rich, colors, cells)
        local.append(len(wb.sheets))
        wb.sheets.append(sheet)
    if not wb.sheets:
        raise OfficeportError("The workbook has no worksheets")
    wb.active = active if 0 <= active < len(wb.sheets) else 0
    _drawings(pkg, wb)
    dn = root.find(_q("definedNames"))
    for d in (dn if dn is not None else []):
        local_id = d.get("localSheetId")
        sheet = _int(local_id, None) if local_id is not None else None
        if sheet is not None:
            if 0 <= sheet < len(local) and local[sheet] is None:
                continue  # a name of a chart sheet or dialog sheet
            sheet = local[sheet] if 0 <= sheet < len(local) else None
        wb.names.append(Name(d.get("name") or "", (d.text or "").lstrip("="), sheet, _bool(d.get("hidden"))))
    return wb


def _drawings(pkg: Package, wb: Workbook) -> None:
    """Each sheet's drawing part, noted by _point_at, read once every sheet is in (a chart may refer to any sheet's cells)."""
    for sheet in wb.sheets:
        if sheet.drawings:
            from . import drawing
            sheet.drawings = drawing.read(pkg, sheet.drawings[0], wb)
    for _at, sheet in wb.chart_sheets:
        if sheet.drawings:
            from . import drawing
            sheet.drawings = drawing.sheet_chart(pkg, sheet.drawings[0], wb)


def _point_at(pkg: Package, part: str, rid: str, sheet: Sheet) -> None:
    """Keeps the drawing part a sheet points at, for _drawings."""
    typ, target = pkg.rels(part).get(rid, ("", ""))
    if typ.endswith("/drawing") and pkg.has(target):
        sheet.drawings = [target]


def _without_drawing_note(wb: Workbook, before: int) -> None:
    """A chart sheet's own drawing is not named: the whole sheet is."""
    wb.lost[_DROPPED["drawing"]] = before
    if not before:
        del wb.lost[_DROPPED["drawing"]]


_DROPPED = {"conditionalFormatting": "Conditional formatting left out", "drawing": "Charts, pictures and shapes left out",
            "tableParts": "Tables kept as cells"}


def _chart_sheet(pkg: Package, part: str, sheet: Sheet, wb: Workbook, xf: list, sst: list, rich: dict, colors: _Colors,
                 cells: list) -> None:
    """A chartsheet (18.3.1.12): its page setup, header and footer are a worksheet's; it prints lying unless it says
    standing. The note a worksheet's drawing leaves for the writers is not repeated: the whole sheet is noted."""
    before = wb.lost[_DROPPED["drawing"]]
    _sheet(pkg, part, sheet, wb, xf, sst, rich, colors, cells)
    _without_drawing_note(wb, before)
    setup = pkg.xml(part).find(_q("pageSetup"))
    sheet.page.landscape = setup is None or setup.get("orientation") != "portrait"


_C, _ROW, _V, _F, _IS, _T, _SHEET_DATA = (_q(t) for t in ("c", "row", "v", "f", "is", "t", "sheetData"))


def _fmt_kind(code: str) -> str | None:
    """"d" for a date format, "t" for a time or duration, None for the rest."""
    if code == "General":
        return None
    if numfmt.is_date(code):
        return "d"
    return "t" if numfmt.is_time(code) else None


def _sheet(pkg: Package, part: str, sheet: Sheet, wb: Workbook, xf: list, sst: list, rich: dict, colors: _Colors,
           cells: list) -> None:
    info = pkg.members[part.lower()]
    row_i = -1
    shared: dict[str, tuple[int, int, str]] = {}
    depth = 0
    data = None
    styles = wb.styles
    kinds = [_fmt_kind(st.numfmt) for st in styles]
    nxf = len(xf)
    nsst = len(sst)
    date1904 = wb.date1904
    page_fit = [(1, 1), False]
    drawing_rid = None
    addresses = None
    hf_flags = (False, False)
    listed: set | None = None  # the rows the file names, where it hides all others
    twins: dict = {}  # id of an Excel 2010 rule -> the plain rule it extends
    for ev, el in xmlio.stream(pkg.zip, info):
        tag = el.tag
        if ev == "start":
            depth += 1
            if tag == _SHEET_DATA:
                data = el
            continue
        depth -= 1
        if tag == _C or tag == _V or tag == _F:
            continue  # handled with its row
        if tag == _ROW:
            a = el.attrib
            rr = a.get("r")
            r = _int(rr, 0) - 1 if rr else row_i + 1
            if not 0 <= r < MAX_ROWS:
                raise OfficeportError("A row lies outside the sheet")
            row_i = r
            if a.get("ht") is not None and _bool(a.get("customHeight")):
                h = _float(a.get("ht"))
                if h is not None and 0 <= h <= 409.5:
                    sheet.row_heights[r] = h
            if _bool(a.get("hidden")):
                sheet.row_hidden.add(r)
            if listed is not None:
                listed.add(r)
            if "outlineLevel" in a:
                outline.add(sheet.row_outline, r, r, _int(a["outlineLevel"]))
            if _bool(a.get("collapsed")):
                sheet.row_outline.closed.add(r)
            col_i = -1
            row_cells = {}
            for c in el:
                if c.tag != _C:
                    continue
                ca = c.attrib
                ref = ca.get("r")
                if ref:
                    m = _CELLREF.match(ref)
                    if m is None or not 0 < int(m.group(2)) <= MAX_ROWS or (col_i := _col(m.group(1))) >= MAX_COLS:
                        raise OfficeportError(f"A cell has a reference that can't be read ({ref[:20]})")
                else:
                    col_i += 1
                    if col_i >= MAX_COLS:
                        raise OfficeportError("A cell lies outside the sheet")
                si = ca.get("s")
                xi = _int(si) if si else 0
                style = xf[xi] if 0 <= xi < nxf else 0
                t = ca.get("t")
                v = f_el = is_el = None
                for child in c:
                    ct = child.tag
                    if ct == _V:
                        v = child.text
                    elif ct == _F:
                        f_el = child
                    elif ct == _IS:
                        is_el = child
                if f_el is None and is_el is None and (t is None or t == "n" or t == "s"):
                    if v is None:
                        if not style:
                            continue
                        cell = Cell(style=style)
                    elif t == "s":
                        i = _int(v, -1)
                        if 0 <= i < nsst:
                            cell = Cell(sst[i], "s", style=style)
                            if rich and i in rich:
                                sheet.rich[(r, col_i)] = rich[i]
                        elif not style:
                            continue
                        else:
                            cell = Cell(style=style)
                    else:
                        x = _float(v)
                        if x is None:
                            raise OfficeportError("A number cell holds something that is not a number")
                        cell = Cell(style=style)
                        _number(cell, x, kinds[style], date1904)
                else:
                    cell = _cell(c, t, v, f_el, is_el, kinds[style], sst, wb, shared, r, col_i)
                    cell.style = style
                    if cell.kind is None and not style and cell.formula is None:
                        continue
                    if t == "s" and cell.kind == "s" and rich:  # a shared string with a formula
                        found = rich.get(_int(v, -1))
                        if found:
                            sheet.rich[(r, col_i)] = found
                    elif t == "inlineStr" and is_el is not None and len(is_el) and is_el[0].tag != _T:  # runs, not one <t>
                        found = _runs(is_el, cell.value, colors, wb.styles[0].font, wb)
                        if found:
                            sheet.rich[(r, col_i)] = found
                row_cells[col_i] = cell
            if row_cells:
                cells[0] += len(row_cells)
                if cells[0] > MAX_CELLS:
                    raise OfficeportError("The workbook has too many cells")
                sheet.rows[r] = row_cells
            el.clear()
            if data is not None:
                data.clear()
        elif tag == _q("col"):
            lo, hi = _int(el.get("min"), 1) - 1, _int(el.get("max"), 1) - 1
            if not (0 <= lo <= hi < MAX_COLS):
                continue
            width = _float(el.get("width"))
            if width is not None and not 0 <= width <= 255:
                width = None
            si = _int(el.get("style"))
            if hi - lo >= 1024:  # the rest of the sheet: its width is the default
                if width is not None and not _bool(el.get("hidden")):
                    sheet.default_width = chars_to_points(width)
                continue
            outline.add(sheet.col_outline, lo, hi, _int(el.get("outlineLevel"), 0))
            if _bool(el.get("collapsed")):
                sheet.col_outline.closed.add(lo)
            for c in range(lo, hi + 1):
                if width is not None:
                    sheet.col_widths[c] = chars_to_points(width)
                if _bool(el.get("hidden")):
                    sheet.col_hidden.add(c)
                if si and 0 <= si < len(xf):
                    sheet.col_styles[c] = xf[si]
        elif tag == _q("tabColor"):
            sheet.tab_color = colors(el)
        elif tag == _q("outlinePr"):
            sheet.row_outline.before = not _bool(el.get("summaryBelow"), True)
            sheet.col_outline.before = not _bool(el.get("summaryRight"), True)
        elif tag == _q("sheetFormatPr"):
            w = _float(el.get("defaultColWidth"))
            if w is None and el.get("baseColWidth") is not None:
                base = _float(el.get("baseColWidth"), 8.0)
                w = math.trunc((base * MDW + 5) / MDW * 256) / 256 if base is not None else None  # with padding
            if w is not None and 0 < w <= 255:
                sheet.default_width = chars_to_points(w)
            if _bool(el.get("zeroHeight")):
                listed = set()
            h = _float(el.get("defaultRowHeight"))
            if h is not None and 0 < h <= 409.5:
                if _bool(el.get("customHeight")):
                    sheet.default_height = h
                else:
                    sheet.usual_height = h
        elif tag == _q("pane"):
            if el.get("state") in ("frozen", "frozenSplit"):
                rows_, cols_ = _int(_float(el.get("ySplit"), 0)), _int(_float(el.get("xSplit"), 0))
                if 0 <= rows_ < MAX_ROWS and 0 <= cols_ < MAX_COLS and (rows_ or cols_):
                    sheet.freeze = (rows_, cols_)
            elif el.get("xSplit") or el.get("ySplit"):
                wb.note("Split windows left out")
        elif tag == _q("sheetView"):
            sheet.show_grid = _bool(el.get("showGridLines"), True)
            normal = el.get("view", "normal") == "normal"  # the page break preview has a zoom of its own
            zoom = _int(el.get("zoomScale" if normal else "zoomScaleNormal"), 100)
            sheet.zoom = zoom if 10 <= zoom <= 400 else 100
            sheet.right_to_left = _bool(el.get("rightToLeft"))
        elif tag == _q("pageMargins"):
            m = [_float(el.get(k)) for k in ("left", "right", "top", "bottom", "header", "footer")]
            if all(x is not None and 0 <= x < 50 for x in m):
                sheet.page.margins = tuple(m)
        elif tag == _q("pageSetup"):
            sheet.page.landscape = el.get("orientation") == "landscape"
            sheet.page.over_then_down = el.get("pageOrder") == "overThenDown"
            if _bool(el.get("useFirstPageNumber")):
                fp = _int(el.get("firstPageNumber"), 1)
                sheet.page.first_page = fp if -32768 <= fp <= 32767 else 1
            sheet.page.black_and_white = _bool(el.get("blackAndWhite"))
            sheet.page.draft = _bool(el.get("draft"))
            paper = _int(el.get("paperSize"), 0)
            if paper in PAPER:
                sheet.page.paper = PAPER[paper]
            sc = _int(el.get("scale"), 100)
            sheet.page.scale = sc if 10 <= sc <= 400 else 100
            fit_w, fit_h = _int(el.get("fitToWidth"), 1), _int(el.get("fitToHeight"), 1)
            page_fit[0] = (max(0, min(fit_w, 32767)), max(0, min(fit_h, 32767)))
        elif tag == _q("pageSetUpPr"):
            page_fit[1] = _bool(el.get("fitToPage"))
        elif tag == _q("printOptions"):
            sheet.page.grid = _bool(el.get("gridLines"))
            sheet.page.headings = _bool(el.get("headings"))
            sheet.page.center = (_bool(el.get("horizontalCentered")), _bool(el.get("verticalCentered")))
        elif tag == _q("oddHeader"):
            sheet.page.header = xmlio.unescape_x(el.text or "")
        elif tag == _q("oddFooter"):
            sheet.page.footer = xmlio.unescape_x(el.text or "")
        elif tag in _HF_MORE:
            setattr(sheet.page, _HF_MORE[tag], xmlio.unescape_x(el.text or ""))
        elif tag == _q("headerFooter"):
            sheet.page.hf_scale = _bool(el.get("scaleWithDoc"), True)
            sheet.page.hf_margins = _bool(el.get("alignWithMargins"), True)
            hf_flags = (_bool(el.get("differentFirst")), _bool(el.get("differentOddEven")))
        elif tag == _q("rowBreaks") or tag == _q("colBreaks"):
            limit = MAX_ROWS if tag == _q("rowBreaks") else MAX_COLS
            ids = sorted({_int(b.get("id"), 0) for b in el if b.tag == _q("brk") and _bool(b.get("man"), True)}
                         - {0})
            ids = tuple(i for i in ids if 0 < i < limit)[:1026]
            if tag == _q("rowBreaks"):
                sheet.page.row_breaks = ids
            else:
                sheet.page.col_breaks = ids
            el.clear()
        elif tag == _q("drawing"):
            drawing_rid = el.get(f"{{{R_NS}}}id")
            wb.note(_DROPPED["drawing"])
        elif tag == _q("mergeCell"):
            rng = parse_range(el.get("ref") or "")
            if rng and (rng[0] != rng[2] or rng[1] != rng[3]):
                sheet.merges.append(rng)
        elif tag == _q("hyperlink"):
            rng, rid = parse_range(el.get("ref") or ""), el.get(f"{{{R_NS}}}id")
            if rid and addresses is None:
                addresses = pkg.hyperlinks(part)
            if rng:
                links.add(sheet, *rng, links.joined(addresses.get(rid) if rid else None, el.get("location")))
        elif depth == 1 and tag == _q("conditionalFormatting"):
            rules = el.findall(_q("cfRule"))
            made = [_rule(x, colors, wb) for x in rules]
            twins.update((x.text, one) for rule, one in zip(rules, made, strict=True) for x in rule.iter(f"{{{X14_NS}}}id"))
            sheet.conditions.append((_sqref(el.get("sqref") or ""), made))
            wb.note(_DROPPED["conditionalFormatting"])  # for the writers; the pages draw what they can
            el.clear()
        elif depth == 1 and tag == _q("sheetProtection"):
            protection.read_xlsx(el, sheet)
        elif depth == 1 and tag == _q("autoFilter"):
            filters.read_filter(el, sheet, wb, parse_range, _q)
            el.clear()
        elif depth == 1 and tag == _q("sortState"):
            sheet.sort = filters.read_sort(el, wb, parse_range, _q)
            el.clear()
        elif depth == 1 and tag == _q("dataValidations"):
            for x in el.iterfind(_q("dataValidation")):
                validation.read_element(x, sheet, wb, x.get("sqref") or "", _sqref,
                                        (x.findtext(_q("formula1")), x.findtext(_q("formula2"))))
            el.clear()
        elif depth == 1 and tag == _q("extLst"):
            for x in el.iter(f"{{{X14_NS}}}dataValidation"):
                validation.read_element(x, sheet, wb, x.findtext(f"{{{XM_NS}}}sqref") or "", _sqref,
                                        tuple(x.findtext(f"{{{X14_NS}}}formula{k}/{{{XM_NS}}}f") for k in (1, 2)))
            for block in el.iter(f"{{{X14_NS}}}conditionalFormatting"):
                own: list = []  # icon sets that only the extension has
                for x in block.findall(f"{{{X14_NS}}}cfRule"):
                    twin = twins.get(x.get("id")) if x.get("id") is not None else None
                    made = Rule("iconSet", priority=_int(x.get("priority")))
                    if twin is not None:
                        if twin.type == "iconSet":
                            _x14_icons(twin, x)
                        else:
                            _bar_twin(twin, x, colors)
                    elif x.get("type") == "iconSet" and _x14_icons(made, x):
                        own.append(made)
                    else:
                        sheet.extended_rules.append(x.get("type") or "unknown")
                if own:
                    sheet.conditions.append((_sqref(block.findtext(f"{{{XM_NS}}}sqref") or ""), own))
                    wb.note(_DROPPED["conditionalFormatting"])
        elif depth == 1 and xmlio.local(tag) in _DROPPED:
            wb.note(_DROPPED[xmlio.local(tag)])
            el.clear()
    if listed is not None:
        sheet.hide_unlisted(listed)
    if page_fit[1]:
        sheet.page.fit = page_fit[0]
    if not hf_flags[0]:
        sheet.page.first_header = sheet.page.first_footer = None
    if not hf_flags[1]:
        sheet.page.even_header = sheet.page.even_footer = None
    if drawing_rid:
        _point_at(pkg, part, drawing_rid, sheet)
    notes.read_xlsx(pkg, part, sheet, wb, lambda el, text: _runs(el, text, colors, wb.styles[0].font, wb), parse_ref)


_HF_MORE = {_q("firstHeader"): "first_header", _q("firstFooter"): "first_footer", _q("evenHeader"): "even_header",
            _q("evenFooter"): "even_footer"}


def _cell(c, t: str | None, v: str | None, f_el, is_el, kind: str | None, sst: list, wb: Workbook, shared: dict,
          r: int, col: int) -> Cell:
    t = t or "n"
    cell = Cell()
    if f_el is not None:
        ftype = f_el.get("t")
        text = f_el.text or ""
        if ftype == "shared" and f_el.get("si") is not None:
            si = f_el.get("si")
            if text:
                shared[si] = (r, col, text)
            elif si in shared:
                r0, c0, base = shared[si]
                text = fx.shift(base, r - r0, col - c0)
        elif ftype == "array":
            cell.array = f_el.get("ref") or None
        elif ftype == "dataTable":
            wb.note("What-if data tables kept as their values")
            text = ""
        if text:
            cell.formula = xmlio.unescape_x(text).lstrip("=")
    if t == "s":
        i = _int(v, -1)
        if 0 <= i < len(sst):
            cell.value, cell.kind = sst[i], "s"
    elif t == "inlineStr":
        if is_el is not None:
            cell.value, cell.kind = xmlio.unescape_x("".join(x.text or "" for x in is_el.iter(_T))), "s"
    elif t == "str":
        if v is not None:
            cell.value, cell.kind = xmlio.unescape_x(v), "s"
    elif t == "b":
        if v is not None:
            cell.value, cell.kind = v.strip() in ("1", "true"), "b"
    elif t == "e":
        if v is not None:
            cell.value, cell.kind = v, "e"
    elif t == "d":
        if v:
            try:
                d = dt.datetime.fromisoformat(v.strip().rstrip("Z"))
                cell.value, cell.kind = d, "d"
            except ValueError:
                cell.value, cell.kind = v, "s"
    elif v is not None:
        x = _float(v)
        if x is None:
            raise OfficeportError("A number cell holds something that is not a number")
        _number(cell, x, kind, wb.date1904)
    return cell


def _number(cell: Cell, x: float, kind: str | None, date1904: bool) -> None:
    """A number with its format's kind ("d" date, "t" time, None): a date or time when the format shows one."""
    if kind == "d" and -1 < x < 2_958_466:
        try:
            cell.value, cell.kind = serial_to_datetime(x, date1904), "d"
            return
        except (OverflowError, ValueError):
            pass
    if kind == "t" and abs(x) < 1e7:
        cell.value, cell.kind = dt.timedelta(milliseconds=round(x * 86_400_000)), "t"
        return
    cell.value, cell.kind = (int(x) if x.is_integer() and abs(x) < 2**53 else x), "n"


# ---- writing

def _hex(rgb: str | None) -> str:
    return f'<color rgb="FF{rgb}"/>' if rgb else ""


def _font_xml(f: Font) -> str:
    parts = []
    if f.bold:
        parts.append("<b/>")
    if f.italic:
        parts.append("<i/>")
    if f.strike:
        parts.append("<strike/>")
    if f.underline:
        parts.append("<u/>" if f.underline == "single" else f'<u val="{xmlio.attr(f.underline)}"/>')
    if f.vert:
        parts.append(f'<vertAlign val="{f.vert}"/>')
    parts.append(f'<sz val="{_num(f.size)}"/>')
    parts.append(_hex(f.color) or '<color theme="1"/>')
    parts.append(f'<name val="{xmlio.attr(f.name)}"/>')
    return "<font>" + "".join(parts) + "</font>"


def _rpr_xml(f: Font) -> str:
    """A run's properties: no colour is the automatic one (a cell's font instead names the theme's)."""
    xml = _font_xml(f).replace('<color theme="1"/>', "").replace("<name ", "<rFont ")
    return "<rPr>" + xml[len("<font>"):-len("</font>")] + "</rPr>"


def _fill_xml(f: Fill | None) -> str:
    if f is None:
        return '<fill><patternFill patternType="none"/></fill>'
    fg = f'<fgColor rgb="FF{f.fg}"/>' if f.fg else ""
    bg = f'<bgColor rgb="FF{f.bg}"/>' if f.bg else ('<bgColor indexed="64"/>' if f.pattern == "solid" else "")
    return f'<fill><patternFill patternType="{xmlio.attr(f.pattern)}">{fg}{bg}</patternFill></fill>'


def _border_xml(b: Border | None) -> str:
    if b is None:
        return "<border><left/><right/><top/><bottom/><diagonal/></border>"
    attrs = (' diagonalUp="1"' if b.diagonal_up else "") + (' diagonalDown="1"' if b.diagonal_down else "")
    out = []
    for side in ("left", "right", "top", "bottom", "diagonal"):
        s = getattr(b, side)
        if s is None:
            out.append(f"<{side}/>")
        else:
            out.append(f'<{side} style="{xmlio.attr(s.style)}">{_hex(s.color)}</{side}>')
    return f"<border{attrs}>{''.join(out)}</border>"


def _num(x: float) -> str:
    if isinstance(x, bool):
        return "1" if x else "0"
    if isinstance(x, int) or (isinstance(x, float) and x.is_integer() and abs(x) < 1e15):
        return str(int(x))
    return repr(float(x))


def _styles_xml(wb: Workbook, dxfs: dict | None = None) -> tuple[str, list[int]]:
    fonts, fills, borders, fmts = {}, {None: 0, "gray125": 1}, {None: 0}, {}
    fill_xml = [_fill_xml(None), '<fill><patternFill patternType="gray125"/></fill>']
    font_xml, border_xml = [], [_border_xml(None)]
    xfs = []
    for st in wb.styles:
        fi = fonts.get(st.font)
        if fi is None:
            fi = fonts[st.font] = len(font_xml)
            font_xml.append(_font_xml(st.font))
        fl = fills.get(st.fill)
        if fl is None:
            fl = fills[st.fill] = len(fill_xml)
            fill_xml.append(_fill_xml(st.fill))
        bo = borders.get(st.border)
        if bo is None:
            bo = borders[st.border] = len(border_xml)
            border_xml.append(_border_xml(st.border))
        code = st.numfmt or "General"
        nf = numfmt.BUILTIN_ID.get(code)
        if nf is None or nf == 14 and code != "mm-dd-yy":
            nf = fmts.get(code)
            if nf is None:
                nf = fmts[code] = 164 + len(fmts)
        attrs = f'numFmtId="{nf}" fontId="{fi}" fillId="{fl}" borderId="{bo}" xfId="0"'
        if nf:
            attrs += ' applyNumberFormat="1"'
        if fi:
            attrs += ' applyFont="1"'
        if fl:
            attrs += ' applyFill="1"'
        if bo:
            attrs += ' applyBorder="1"'
        inner = ""
        a = st.align
        if a is not None:
            al = []
            if a.horizontal:
                al.append(f'horizontal="{a.horizontal}"')
            if a.vertical:
                al.append(f'vertical="{a.vertical}"')
            if a.wrap:
                al.append('wrapText="1"')
            if a.indent:
                al.append(f'indent="{a.indent}"')
            if a.rotation:
                al.append(f'textRotation="{a.rotation}"')
            if a.shrink:
                al.append('shrinkToFit="1"')
            inner += f"<alignment {' '.join(al)}/>"
            attrs += ' applyAlignment="1"'
        if not st.locked or st.hidden:
            inner += f'<protection locked="{int(st.locked)}" hidden="{int(st.hidden)}"/>'
            attrs += ' applyProtection="1"'
        xfs.append(f"<xf {attrs}>{inner}</xf>" if inner else f"<xf {attrs}/>")

    def numfmt_id(code: str) -> int:
        nf = numfmt.BUILTIN_ID.get(code)
        return fmts.setdefault(code, 164 + len(fmts)) if nf is None else nf

    dxf_list = [condwrite.dxf_xml(d, numfmt_id) for d in dxfs or ()]
    numfmts = "".join(f'<numFmt numFmtId="{i}" formatCode="{xmlio.attr(c)}"/>' for c, i in fmts.items())
    xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{NS}">'
           + (f'<numFmts count="{len(fmts)}">{numfmts}</numFmts>' if fmts else "")
           + f'<fonts count="{len(font_xml)}">{"".join(font_xml)}</fonts>'
           + f'<fills count="{len(fill_xml)}">{"".join(fill_xml)}</fills>'
           + f'<borders count="{len(border_xml)}">{"".join(border_xml)}</borders>'
           + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
           + f'<cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
           + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
           + (f'<dxfs count="{len(dxf_list)}">{"".join(dxf_list)}</dxfs>' if dxf_list else '<dxfs count="0"/>')
           + '<tableStyles count="0"/></styleSheet>')
    return xml, []


class _Strings:
    def __init__(self):
        self.index: dict[str, int] = {}
        self.count = 0

    def get(self, s) -> int:
        """The index of a string, or of a string's runs."""
        self.count += 1
        i = self.index.get(s)
        if i is None:
            i = self.index[s] = len(self.index)
        return i

    @staticmethod
    def _t(s: str) -> str:
        sp = ' xml:space="preserve"' if s[:1].isspace() or s[-1:].isspace() or "\n" in s else ""
        return f"<t{sp}>{xmlio.text(s)}</t>"

    def xml(self) -> str:
        items = []
        for s in self.index:
            body = self._t(s) if isinstance(s, str) else "".join(
                f"<r>{'' if f is None else _rpr_xml(f)}{self._t(t)}</r>" for t, f in s)
            items.append(f"<si>{body}</si>")
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{NS}" count="{self.count}" '
                f'uniqueCount="{len(self.index)}">' + "".join(items) + "</sst>")


def _cell_xml(ref: str, cell: Cell, strings: _Strings, date1904: bool, runs: tuple | None = None) -> str:
    s = f' s="{cell.style}"' if cell.style else ""
    k, v = cell.kind, cell.value
    f = ""
    if cell.formula is not None:
        if cell.array:
            f = f'<f t="array" ref="{cell.array}">{xmlio.text(cell.formula)}</f>'
        else:
            f = f"<f>{xmlio.text(cell.formula)}</f>"
    if k is None:
        return f'<c r="{ref}"{s}>{f}</c>' if f else f'<c r="{ref}"{s}/>'
    if k == "s":
        if f:
            return f'<c r="{ref}"{s} t="str">{f}<v>{xmlio.text(v)}</v></c>'
        if runs and "".join(t for t, _f in runs) == v:  # not of a value changed since it was read
            return f'<c r="{ref}"{s} t="s"><v>{strings.get(runs)}</v></c>'
        return f'<c r="{ref}"{s} t="s"><v>{strings.get(v)}</v></c>'
    if k == "n":
        return f'<c r="{ref}"{s}>{f}<v>{_num(v)}</v></c>'
    if k == "b":
        return f'<c r="{ref}"{s} t="b">{f}<v>{1 if v else 0}</v></c>'
    if k == "e":
        return f'<c r="{ref}"{s} t="e">{f}<v>{xmlio.text(str(v))}</v></c>'
    if k == "d":
        return f'<c r="{ref}"{s}>{f}<v>{_num(round(datetime_to_serial(v, date1904), 10))}</v></c>'
    if k == "t":
        return f'<c r="{ref}"{s}>{f}<v>{_num(round(timedelta_to_days(v), 10))}</v></c>'
    raise OfficeportError(f"Unknown cell kind {k!r}")


def _sheet_xml(sheet: Sheet, strings: _Strings, wb: Workbook, active: bool, room: list,
               conditions: tuple = ("", ""), drawing: str = "", vml: str = "") -> list[str]:
    out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{NS}" xmlns:r="{R_NS}">']
    levels, across = sheet.row_outline, sheet.col_outline
    pr = f'<tabColor rgb="FF{sheet.tab_color}"/>' if sheet.tab_color else ""
    if levels.before or across.before:
        pr += "<outlinePr" + (' summaryBelow="0"' if levels.before else "") + (' summaryRight="0"' if across.before else "") + "/>"
    if sheet.page.fit:
        pr += '<pageSetUpPr fitToPage="1"/>'
    if pr:
        out.append(f"<sheetPr>{pr}</sheetPr>")
    rows, cols = sheet.extent()
    if rows and cols:
        out.append(f'<dimension ref="A1:{col_letter(cols - 1)}{rows}"/>')
    view = ' tabSelected="1"' if active else ""
    if not sheet.show_grid:
        view += ' showGridLines="0"'
    if sheet.right_to_left:
        view += ' rightToLeft="1"'
    if sheet.zoom != 100:
        view += f' zoomScale="{sheet.zoom}" zoomScaleNormal="{sheet.zoom}"'
    pane = ""
    if sheet.freeze:
        fr, fc = sheet.freeze
        which = "bottomRight" if fr and fc else ("bottomLeft" if fr else "topRight")
        pane = ((f'<pane xSplit="{fc}"' if fc else "<pane") + (f' ySplit="{fr}"' if fr else "")
                + f' topLeftCell="{col_letter(fc)}{fr + 1}" activePane="{which}" state="frozen"/>'
                + f'<selection pane="{which}"/>')
    out.append(f'<sheetViews><sheetView workbookViewId="0"{view}>{pane}</sheetView></sheetViews>')
    fmt = f'<sheetFormatPr defaultRowHeight="{_num(sheet.default_height or 15)}"'
    if sheet.default_height:
        fmt += ' customHeight="1"'
    if sheet.default_width:
        fmt += f' defaultColWidth="{_num(points_to_chars(sheet.default_width))}"'
    rest = sheet.rest_hidden
    if rest is not None:
        fmt += ' zeroHeight="1"'  # every row that isn't listed is hidden: those before them are listed
    for which, o in (("Row", levels), ("Col", across)):
        if o.runs:
            fmt += f' outlineLevel{which}="{max(level for _f, _l, level in o.runs)}"'
    out.append(fmt + "/>")
    colset = sorted(set(sheet.col_widths) | sheet.col_hidden | set(sheet.col_styles) | across.closed
                    | {c for first, last, _level in across.runs for c in range(first, last + 1)})
    if colset:
        out.append("<cols>")
        run = None
        level = outline.Levels(across)
        for c in colset + [None]:
            key = None if c is None else (sheet.col_widths.get(c), c in sheet.col_hidden, sheet.col_styles.get(c, 0),
                                          level.at(c), c in across.closed)
            if run and c is not None and c == run[1] + 1 and key == run[2]:
                run[1] = c
                continue
            if run:
                w, hidden, st, grouped, closed = run[2]
                width = points_to_chars(w) if w is not None else points_to_chars(sheet.default_width or chars_to_points(8.43))
                attrs = f'min="{run[0] + 1}" max="{run[1] + 1}" width="{_num(width)}"'
                if w is not None:
                    attrs += ' customWidth="1"'
                if hidden:
                    attrs += ' hidden="1"'
                if st:
                    attrs += f' style="{st}"'
                if grouped:
                    attrs += f' outlineLevel="{grouped}"'
                if closed:
                    attrs += ' collapsed="1"'
                out.append(f"<col {attrs}/>")
            run = [c, c, key] if c is not None else None
        out.append("</cols>")
    out.append("<sheetData>")
    rowset = sorted(set(range(rest or 0)) | set(sheet.rows) | set(sheet.row_heights) | sheet.row_hidden | levels.closed
                    | (outline.rows(sheet, wb, room) if levels.runs else set()))
    level = outline.Levels(levels)
    date1904 = wb.date1904
    for r in rowset:
        attrs = f'r="{r + 1}"'
        h = sheet.row_heights.get(r)
        if h is not None:
            attrs += f' ht="{_num(h)}" customHeight="1"'
        if sheet.hides(r):
            attrs += ' hidden="1"'
        if levels.runs and (deep := level.at(r)):
            attrs += f' outlineLevel="{deep}"'
        if r in levels.closed:
            attrs += ' collapsed="1"'
        cells = sheet.rows.get(r)
        if not cells:
            out.append(f"<row {attrs}/>")
            continue
        rn = str(r + 1)
        out.append(f"<row {attrs}>" + "".join(_cell_xml(col_letter(c) + rn, cell, strings, date1904, sheet.rich.get((r, c)) if sheet.rich else None)
                                               for c, cell in sorted(cells.items())) + "</row>")
    out.append("</sheetData>")
    if sheet.protection is not None:
        out.append(protection.xlsx_xml(sheet, wb))
    if sheet.autofilter is not None or sheet.sort is not None:
        out.append(filters.xlsx_xml(sheet))
    if sheet.merges:
        out.append(f'<mergeCells count="{len(sheet.merges)}">' + "".join(
            f'<mergeCell ref="{col_letter(c1)}{r1 + 1}:{col_letter(c2)}{r2 + 1}"/>' for r1, c1, r2, c2 in sheet.merges)
                   + "</mergeCells>")
    if conditions[0]:
        out.append(conditions[0])
    if sheet.validations:
        out.append(validation.xlsx_xml(sheet, wb))
    linked = links.kept(sheet)
    if linked:
        out.append("<hyperlinks>")
        for k, (r1, c1, r2, c2, target) in enumerate(linked, 1):
            ref = f"{col_letter(c1)}{r1 + 1}" + (f":{col_letter(c2)}{r2 + 1}" if (r1, c1) != (r2, c2) else "")
            out.append(f'<hyperlink ref="{ref}" ' + (f'location="{xmlio.attr(target[1:])}"/>' if target[0] == "#"
                                                      else f'r:id="rId{k}"/>'))
        out.append("</hyperlinks>")
    pg = sheet.page
    if pg.grid or pg.headings or any(pg.center):
        out.append("<printOptions" + (' horizontalCentered="1"' if pg.center[0] else "")
                   + (' verticalCentered="1"' if pg.center[1] else "") + (' headings="1"' if pg.headings else "")
                   + (' gridLines="1"' if pg.grid else "") + "/>")
    m = pg.margins
    out.append(f'<pageMargins left="{_num(m[0])}" right="{_num(m[1])}" top="{_num(m[2])}" bottom="{_num(m[3])}" '
               f'header="{_num(m[4])}" footer="{_num(m[5])}"/>')
    setup = []
    paper = next((k for k, v in PAPER.items() if pg.paper and abs(v[0] - pg.paper[0]) < 2 and abs(v[1] - pg.paper[1]) < 2),
                 None)
    if paper:
        setup.append(f'paperSize="{paper}"')
    if pg.scale != 100:
        setup.append(f'scale="{pg.scale}"')
    if pg.fit:
        setup.append(f'fitToWidth="{pg.fit[0]}" fitToHeight="{pg.fit[1]}"')
    if pg.landscape:
        setup.append('orientation="landscape"')
    if pg.over_then_down:
        setup.append('pageOrder="overThenDown"')
    if pg.first_page is not None:
        setup.append(f'firstPageNumber="{pg.first_page}" useFirstPageNumber="1"')
    if setup:
        out.append(f"<pageSetup {' '.join(setup)}/>")
    first = pg.first_header is not None or pg.first_footer is not None
    even = pg.even_header is not None or pg.even_footer is not None
    if pg.header or pg.footer or first or even:
        # CT_HeaderFooter: the children in this order, the two flags saying which of them count
        flags = (' differentOddEven="1"' if even else "") + (' differentFirst="1"' if first else "")
        parts = (("oddHeader", pg.header), ("oddFooter", pg.footer), ("evenHeader", pg.even_header),
                 ("evenFooter", pg.even_footer), ("firstHeader", pg.first_header), ("firstFooter", pg.first_footer))
        out.append(f"<headerFooter{flags}>" + "".join(f"<{tag}>{xmlio.text(text)}</{tag}>" for tag, text in parts
                           if (text if tag.startswith("odd") else text is not None))
                   + "</headerFooter>")
    # CT_Worksheet order: ... pageSetup, headerFooter, rowBreaks, colBreaks, ...
    for tag, breaks, limit in (("rowBreaks", pg.row_breaks, 16383), ("colBreaks", pg.col_breaks, 1048575)):
        if breaks:
            out.append(f'<{tag} count="{len(breaks)}" manualBreakCount="{len(breaks)}">'
                       + "".join(f'<brk id="{b}" max="{limit}" man="1"/>' for b in breaks) + f"</{tag}>")
    if drawing:
        out.append(drawing)
    if vml:
        out.append(vml)
    if conditions[1]:
        out.append(conditions[1])
    out.append("</worksheet>")
    return out


CT_MAIN = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"


def write(wb: Workbook, path: str | Path) -> None:
    if not wb.sheets:
        raise OfficeportError("A workbook needs at least one sheet")
    strings = _Strings()
    dxfs = condwrite.dxfs(wb)
    styles_xml, _ = _styles_xml(wb, dxfs)
    drawn_parts = None
    if wb.unprinted or any(sheet.drawings for sheet in wb.sheets):  # what writes drawings is loaded for them only
        from . import drawwrite
        drawn_parts = drawwrite.Package(wb, chars_to_points(8.43))
    path = Path(path)
    tmp = path.with_name(path.name + ".part")
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            sheet_ct = []
            sheet_rels = []
            sheet_list = []
            room = [outline.MOST]
            visible = [i for i, s in enumerate(wb.sheets) if s.state == "visible"] or [0]
            active = wb.active if wb.active in visible else visible[0]
            for i, sheet in enumerate(wb.sheets, 1):
                rules = condwrite.sheet_xml(sheet, i, dxfs) if sheet.conditions else ("", "")
                drawn = drawn_parts.sheet(sheet, i) if sheet.drawings else None
                z.writestr(f"xl/worksheets/sheet{i}.xml", "".join(_sheet_xml(
                    sheet, strings, wb, i - 1 == active, room, rules, '<drawing r:id="rIdDrawing"/>' if drawn else "",
                    '<legacyDrawing r:id="rIdVml"/>' if sheet.notes else "")))
                if sheet.notes:
                    comments, vml = notes.xlsx_parts(sheet, i, _Strings._t, _rpr_xml)
                    z.writestr(f"xl/comments{i}.xml", comments)
                    z.writestr(f"xl/drawings/vmlDrawing{i}.vml", vml)
                    sheet_ct.append(f'<Override PartName="/xl/comments{i}.xml" ContentType="{notes.CT_COMMENTS}"/>')
                away = [(k, link[4]) for k, link in enumerate(links.kept(sheet), 1) if link[4][0] != "#"]
                if away or drawn or sheet.notes:
                    z.writestr(f"xl/worksheets/_rels/sheet{i}.xml.rels",
                               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                               + "".join(f'<Relationship Id="rId{k}" Type="{REL_BASE}hyperlink" '
                                         f'Target="{xmlio.attr(target)}" TargetMode="External"/>' for k, target in away)
                               + (f'<Relationship Id="rIdDrawing" Type="{REL_BASE}drawing" Target="{drawn}"/>' if drawn else "")
                               + (notes.rels_xml(i) if sheet.notes else "")
                               + "</Relationships>")
                sheet_ct.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType='
                                '"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
                sheet_rels.append(f'<Relationship Id="rId{i}" Type="{REL_BASE}worksheet" Target="worksheets/sheet{i}.xml"/>')
                state = f' state="{sheet.state}"' if sheet.state != "visible" else ""
                sheet_list.append(f'<sheet name="{xmlio.attr(sheet.name)}" sheetId="{i}"{state} r:id="rId{i}"/>')
            n = len(wb.sheets)
            files = drawn_parts.media.files if drawn_parts else []
            for name, data in (drawn_parts.parts.items() if drawn_parts else ()):
                z.writestr(name, data)
            for name, data, _ext, _mime in files:
                z.writestr(name, data)
            sheet_ct += [f'<Override PartName="/{name}" ContentType="{kind}"/>' for name, kind in (drawn_parts.types if drawn_parts else ())]
            z.writestr("xl/sharedStrings.xml", strings.xml())
            z.writestr("xl/styles.xml", styles_xml)
            names = "".join(
                f'<definedName name="{xmlio.attr(d.name)}"'
                + (f' localSheetId="{d.sheet}"' if d.sheet is not None else "")
                + (' hidden="1"' if d.hidden else "") + f">{xmlio.text(d.formula)}</definedName>"
                for d in wb.names)
            names += "".join(f'<definedName name="{filters.NAME}" localSheetId="{i}" hidden="1">{xmlio.text(f)}</definedName>'
                             for i, f in filters.defined_names(wb, fx.quote_sheet))
            z.writestr("xl/workbook.xml",
                       f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="{NS}" xmlns:r="{R_NS}">'
                       + ('<workbookPr date1904="1"/>' if wb.date1904 else "<workbookPr/>")
                       + ('<workbookProtection lockStructure="1"/>' if wb.locked else "")
                       + f'<bookViews><workbookView activeTab="{active}"/></bookViews>'
                       + f'<sheets>{"".join(sheet_list)}</sheets>'
                       + (f"<definedNames>{names}</definedNames>" if names else "")
                       + '<calcPr calcId="191029"'
                       + (f' iterate="1" iterateCount="{wb.circles[0]}" iterateDelta="{_num(wb.circles[1])}"' if wb.circles else "")
                       + (' fullPrecision="0"' if wb.as_shown else "") + "/></workbook>")
            z.writestr("xl/_rels/workbook.xml.rels",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       + "".join(sheet_rels)
                       + f'<Relationship Id="rId{n + 1}" Type="{REL_BASE}styles" Target="styles.xml"/>'
                       + f'<Relationship Id="rId{n + 2}" Type="{REL_BASE}sharedStrings" Target="sharedStrings.xml"/>'
                       + "</Relationships>")
            z.writestr("_rels/.rels",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       f'<Relationship Id="rId1" Type="{REL_BASE}officeDocument" Target="xl/workbook.xml"/>'
                       "</Relationships>")
            z.writestr("[Content_Types].xml",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                       '<Default Extension="xml" ContentType="application/xml"/>'
                       + "".join(f'<Default Extension="{ext}" ContentType="{mime}"/>'
                                 for ext, mime in sorted({(e, m) for _n, _d, e, m in files}
                                                         | ({("vml", notes.CT_VML)} if any(s.notes for s in wb.sheets) else set())))
                       + f'<Override PartName="/xl/workbook.xml" ContentType="{CT_MAIN}"/>'
                       + "".join(sheet_ct)
                       + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                       'spreadsheetml.styles+xml"/>'
                       '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-'
                       'officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
        tmp.replace(path)
        condwrite.report(wb)
        if drawn_parts:
            drawwrite.report(wb, drawn_parts.notes)
    finally:
        if tmp.exists():
            tmp.unlink()

