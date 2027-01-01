"""Visio drawings (.vsdx, .vsdm, .vstx, .vstm, .vssx, .vssm) drawn as pages: one drawing page a page, at its own size.

From [MS-VSDX] (Visio Graphics Service VSDX File Format): the document part with its colour table, face names and
style sheets (each with its line, fill and text style parents), the pages part (page sizes, drawing scale, background
pages and the page each foreground page shows behind it, layers that are hidden or not printed), page contents with
their shapes, groups and their sub-shapes, masters (a shape takes every cell, section row and text it does not set
itself from its master shape, then from its styles), the theme (cells whose value is "Themed" are worked out from the
shape's quick style cells and the theme's colour, fill and line lists, variation colours included), geometry sections
(MoveTo, LineTo, ArcTo, EllipticalArcTo, NURBSTo, PolylineTo, Ellipse, SplineStart and SplineKnot as a line through
their points, RelMoveTo, RelLineTo, RelCubBezTo, RelQuadBezTo, RelEllipticalArcTo; NoFill, NoLine, NoShow), line
format (weight, colour, transparency, pattern, cap, arrowheads and their sizes), fill format (solid, the old pattern
and gradient fills, the newer gradient stops, transparency), text blocks (the text transform, margins, vertical
alignment, text background) with their character rows (font, size, colour, bold, italic, underline, strike-through,
capitals, superscript and subscript) and paragraph rows (alignment, indents, line and paragraph spacing, bullets),
fields as Visio saved their text, and pictures (foreign data: bitmaps and metafiles) in their image box.

The reader writes each page as the PresentationML elements officeport.pptx draws (spTree, spPr with a custom
geometry, txBody, p:pic), as officeport.odp does for OpenDocument, so all share the painter, the text layout and the
PDF writer. Each shape's geometry is moved to page points here (its pin, angle and flips, through every group above
it), so no group transforms are left for the painter. What a drawing needs that isn't drawn yet is counted by name.
"""

from __future__ import annotations

import copy
import math
import re
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

from . import geometry, pptx
from .errors import OfficeportError
from .fonts import FontBook
from .package import Package
from .pptx import A, P, R

V = "{http://schemas.microsoft.com/office/visio/2012/main}"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
VREL = "http://schemas.microsoft.com/visio/2010/relationships/"
EMU = 12700
PT = 72.0  # points an inch
MAX_PAGES = 2000
MAX_DEPTH = 32
MAX_SHAPES = 20000
MAX_ROWS = 20000
MAX_CHAIN = 16
KINDS = ("vsdx", "vsdm", "vstx", "vstm", "vssx", "vssm")
# the colour table's first 24 entries, which a document does not store (its Colors element adds from 24 on)
PALETTE = ("000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000",
           "000080", "808000", "800080", "008080", "C0C0C0", "E6E6E6", "CDCDCD", "B3B3B3", "9A9A9A", "808080",
           "666666", "4D4D4D", "333333", "1A1A1A")
# QuickStyle*Color values 0..8 (dk1, lt1, accent1..6, the background colour)
QUICK_COLORS = ("dk1", "lt1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
# the cells each style kind gives a shape (anything else comes through the text style)
LINE_CELLS = {"LineWeight", "LineColor", "LinePattern", "Rounding", "EndArrowSize", "BeginArrow", "EndArrow", "LineCap",
              "BeginArrowSize", "LineColorTrans", "CompoundType", "LineGradientDir", "LineGradientAngle",
              "LineGradientEnabled"}
FILL_CELLS = {"FillForegnd", "FillBkgnd", "FillPattern", "ShdwForegnd", "ShdwPattern", "FillForegndTrans",
              "FillBkgndTrans", "ShdwForegndTrans", "ShapeShdwType", "ShapeShdwOffsetX", "ShapeShdwOffsetY",
              "ShapeShdwObliqueAngle", "ShapeShdwScaleFactor", "ShapeShdwBlur", "ShapeShdwShow", "FillGradientDir",
              "FillGradientAngle", "FillGradientEnabled", "RotateGradientWithShape", "UseGroupGradient"}
# LinePattern -> DrawingML preset dash (1 solid; 2.. the Line dialog's dashes, nearest preset)
DASHES = {2: "dash", 3: "sysDot", 4: "dashDot", 5: "lgDashDotDot", 6: "dashDot", 7: "lgDash", 8: "lgDashDot",
          9: "sysDash", 10: "sysDot", 11: "sysDashDot", 12: "sysDashDotDot", 13: "lgDashDotDot", 14: "lgDash",
          15: "lgDashDot", 16: "lgDash", 17: "sysDash", 18: "sysDashDot", 19: "sysDashDotDot", 20: "sysDot",
          21: "lgDash", 22: "lgDashDot", 23: "sysDash"}
# LinePattern -> dash and gap lengths in line weights, as Visio's own PDFs draw them (the tuning pairs: 2 at 1 pt
# [7 5], at 1.08 pt [8.64 4.32]; 3 at 0.72 pt [0.72 2.88]; 23 at 1 to 2 pt [1 2] on 34 of 60 lines); [MS-VSDX]
# shows the patterns as pictures only, so the others keep the nearest preset
MEASURED_DASHES = {2: (7.0, 5.0), 3: (1.0, 4.0), 23: (1.0, 2.0)}
# with no theme, a Themed cell takes the "No Theme" value of [MS-VSDX]'s vDynamicThemeString table: these colours,
# the other line, fill and shadow cells from the root style sheet
NO_THEME = {"FillForegnd": "#96AFCF", "FillBkgnd": "#BFCEE1", "LineColor": "#1F477D", "ShdwForegnd": "#464646",
            "Color": "#000000"}
SHADOW_PAGE = ("ShdwType", "ShdwOffsetX", "ShdwOffsetY", "ShdwObliqueAngle", "ShdwScaleFactor")
# line ends (BeginArrow, EndArrow: the Line dialog's list) -> the kinds the painter draws
OPEN_ENDS = {1, 7, 8, 9, 15, 16, 17, 18, 19, 26, 27, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45}
DOT_ENDS = {10, 20, 41}
DIAMOND_ENDS = {11, 12, 21, 22, 24, 25, 28, 29}
# BeginArrowSize / EndArrowSize 0..6 (very small .. colossal): the arrowhead's length in points for a thin line
ARROW_SIZES = (3.0, 4.5, 6.0, 8.5, 12.0, 17.0, 25.0)
ALIGN = {0: "l", 1: "ctr", 2: "r", 3: "just", 4: "dist"}


def _num(value, default: float = 0.0) -> float:
    if value is None:
        return default
    try:
        f = float(value)
    except (TypeError, ValueError):
        return default
    return f if math.isfinite(f) else default


def _emu(v: float) -> str:
    return str(round(max(min(v, 1e7), -1e7) * EMU))


def _local(el) -> str:
    tag = el.tag if isinstance(el.tag, str) else ""
    return tag.rsplit("}", 1)[-1]


def E(tag: str, attrib: dict | None = None, *children) -> ET.Element:
    el = ET.Element(tag, {k: str(v) for k, v in (attrib or {}).items() if v is not None})
    for c in children:
        if c is not None:
            el.append(c)
    return el


def _srgb(rgb: str, alpha: float = 1.0) -> ET.Element:
    el = E(A + "srgbClr", {"val": rgb})
    if alpha < 0.999:
        el.append(E(A + "alpha", {"val": round(min(max(alpha, 0.0), 1.0) * 100000)}))
    return el


# --- matrices: (a, b, c, d, e, f) as x' = a x + c y + e, y' = b x + d y + f ------------------------------------------

def _mul(m: tuple, n: tuple) -> tuple:
    """First n, then m."""
    a, b, c, d, e, f = m
    p, q, r, s, t, u = n
    return (a * p + c * q, b * p + d * q, a * r + c * s, b * r + d * s, a * t + c * u + e, b * t + d * u + f)


def _apply(m: tuple, x: float, y: float) -> tuple:
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


def _placement(pin_x, pin_y, loc_x, loc_y, angle, flip_x, flip_y) -> tuple:
    """A shape's local coordinates into its parent's: about the local pin, flipped, then turned (counterclockwise,
    y up) and put at the pin ([MS-VSDX] PinX, LocPinX, Angle, FlipX)."""
    cos, sin = math.cos(angle), math.sin(angle)
    fx, fy = (-1.0 if flip_x else 1.0), (-1.0 if flip_y else 1.0)
    a, b, c, d = cos * fx, sin * fx, -sin * fy, cos * fy
    return (a, b, c, d, pin_x - a * loc_x - c * loc_y, pin_y - b * loc_x - d * loc_y)


# --- shape sheets ------------------------------------------------------------------------------------------------

class Sheet:
    """One shape, style or page sheet: its own cells, section rows and text, and where the rest comes from."""

    __slots__ = ("cells", "children", "data", "el", "id", "kind", "master", "master_id", "sections", "styles", "text")

    def __init__(self, el):
        self.el = el
        self.cells: dict = {}
        self.sections: dict = {}
        self.text = None
        self.master = None  # the master shape (a Sheet) or None
        self.styles = (el.get("LineStyle"), el.get("FillStyle"), el.get("TextStyle"))
        self.kind = el.get("Type") or "Shape"
        self.children: list = []
        self.master_id = el.get("Master")
        self.id = el.get("ID")
        self.data = None
        rows = 0
        for child in el:
            kind = _local(child)
            if kind == "Cell":
                self.cells[child.get("N") or ""] = child
            elif kind == "Section":
                name = child.get("N") or ""
                key = (name, child.get("IX") or "0") if name == "Geometry" else name
                if key in self.sections:
                    continue
                sec = {"del": child.get("Del") == "1", "cells": {}, "rows": {}, "order": []}
                for row in child:
                    rk = _local(row)
                    if rk == "Cell":
                        sec["cells"][row.get("N") or ""] = row
                        continue
                    if rk != "Row":
                        continue
                    rows += 1
                    if rows > MAX_ROWS:
                        break
                    ix = row.get("IX") or row.get("N") or str(len(sec["order"]))
                    cells = {c.get("N") or "": c for c in row if _local(c) == "Cell"}
                    sec["rows"][ix] = {"T": row.get("T"), "del": row.get("Del") == "1", "cells": cells}
                    sec["order"].append(ix)
                self.sections[key] = sec
            elif kind == "Text":
                self.text = child
            elif kind == "ForeignData":
                self.data = child


def _ix_key(ix: str):
    try:
        return (0, int(ix))
    except ValueError:
        return (1, ix)


class VsdxDeck(pptx.Deck):
    """A Visio drawing read into PresentationML parts that officeport.pptx.Painter draws."""

    def __init__(self, path: str | Path):
        self.pkg = Package(path)
        self.cache: dict = {}
        self.themes: dict = {}
        self.unsupported: Counter = Counter()
        self.table_styles: dict = {}
        self.default_style_el = None
        self.slides: list = []
        self.sizes: list = []
        self.rid = 0
        self.emitted = 0
        root_rels = self.pkg.rels("")
        main = next((t for _k, (ty, t) in root_rels.items() if ty.endswith("/document")), None) or "visio/document.xml"
        if not self.pkg.has(main):
            raise OfficeportError("Not a Visio drawing (no document part)")
        self.main = main
        doc = self.pkg.xml(main)
        if doc.tag != V + "VisioDocument":
            raise OfficeportError("Not a Visio drawing")
        drels = self.pkg.rels(main)
        # colours, faces and styles
        self.palette = list(PALETTE)
        colors = doc.find(V + "Colors")
        for entry in (colors if colors is not None else [])[:4096]:
            ix = int(_num(entry.get("IX"), -1))
            rgb = (entry.get("RGB") or "").lstrip("#")
            if 0 <= ix < 4096 and re.fullmatch(r"[0-9A-Fa-f]{6}", rgb):
                while len(self.palette) <= ix:
                    self.palette.append("000000")
                self.palette[ix] = rgb.upper()
        faces = doc.find(V + "FaceNames")
        self.faces = [f.get("NameU") or f.get("Name") or "" for f in (faces if faces is not None else [])]
        self.styles: dict = {}
        sheets = doc.find(V + "StyleSheets")
        for st in (sheets if sheets is not None else []):
            if _local(st) == "StyleSheet" and st.get("ID") is not None:
                self.styles[st.get("ID")] = Sheet(st)
        settings = doc.find(V + "DocumentSettings")
        self.root_style = self.styles.get("0") or next(
            (st for st in self.styles.values() if all(x is None for x in st.styles)), None)
        self.page_shadow: dict = {}
        self.default_styles = tuple((settings.get(k) if settings is not None else None) or "0"
                                    for k in ("DefaultLineStyle", "DefaultFillStyle", "DefaultTextStyle"))
        # the theme: the document's first theme part, read as a DrawingML theme with Visio's extensions
        theme_part = next((t for _k, (ty, t) in sorted(drels.items()) if ty.endswith("/theme")), None)
        self.theme_part = theme_part if theme_part and self.pkg.has(theme_part) else None
        self.theme_el = None
        if self.theme_part:
            try:
                self.theme_el = self.pkg.xml(self.theme_part)
            except OfficeportError:
                self.theme_el = None
        self.vtheme = pptx.Theme(self.theme_el)
        self.colors = pptx.Colors(self.vtheme.scheme, {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"})
        self.variations = self._variations()
        self.var_styles = self._variation_styles()
        self.page_variation = (0, 0)  # the page's VariationColorIndex and VariationStyleIndex
        self.bkgnd = self._theme_background()
        # masters
        self.masters: dict = {}  # master ID -> (part, {shape ID: Sheet}, top Sheet or None)
        mpart = next((t for _k, (ty, t) in drels.items() if ty.endswith("/masters")), None)
        self.master_els: dict = {}
        if mpart and self.pkg.has(mpart):
            mrels = self.pkg.rels(mpart)
            for m in self.pkg.xml(mpart):
                if _local(m) != "Master":
                    continue
                rel = m.find(V + "Rel")
                rid = rel.get(R + "id") if rel is not None else None
                found = mrels.get(rid or "")
                if found and self.pkg.has(found[1]):
                    self.master_els[m.get("ID")] = found[1]
        # pages
        ppart = next((t for _k, (ty, t) in drels.items() if ty.endswith("/pages")), None)
        if not ppart or not self.pkg.has(ppart):
            raise OfficeportError("Not a Visio drawing (no pages part)")
        prels = self.pkg.rels(ppart)
        pages = [p for p in self.pkg.xml(ppart) if _local(p) == "Page"][:MAX_PAGES]
        self.pages: dict = {}
        order = []
        for page in pages:
            rel = page.find(V + "Rel")
            rid = rel.get(R + "id") if rel is not None else None
            found = prels.get(rid or "")
            part = found[1] if found and self.pkg.has(found[1]) else None
            self.pages[page.get("ID")] = (page, part)
            order.append(page)
        if not any(p.get("Background") not in ("1", "true") for p in order):
            raise OfficeportError("The drawing has no foreground pages")
        number = 0
        self.width, self.height = 612.0, 792.0
        for page in order:
            if page.get("Background") in ("1", "true"):
                continue  # background pages print only behind the pages that show them
            number += 1
            part = f"vsdx/slide{number}.xml"
            self.build_page(page, part, number)
            self.slides.append(part)
        if self.sizes:
            self.width, self.height = self.sizes[0]

    # --- package parts the painter asks for ----------------------------------------------------------------

    def xml(self, part: str):
        found = self.cache.get(("x", part))
        if found is None:
            raise OfficeportError(f"The drawing lacks the part {part}")
        return found

    def rels(self, part: str) -> dict:
        return self.cache.get(("r", part), {})

    def theme(self, part):
        return self.vtheme

    # --- the theme -----------------------------------------------------------------------------------------

    def _variations(self) -> list:
        """The theme's variation colour schemes (vt:variationClrScheme): each a list of seven colours."""
        out = []
        if self.theme_el is None:
            return out
        for scheme in self.theme_el.iter():
            if _local(scheme) != "variationClrScheme":
                continue
            colors = []
            for var in scheme:
                if _local(var).startswith("varColor"):
                    c = self.colors.first(var)
                    colors.append(c[0] if c else "000000")
            out.append(colors)
            if len(out) >= 16:
                break
        return out

    def _variation_styles(self) -> list:
        """The theme's variation style schemes (vt:variationStyleScheme): each a list of four varStyles, each a dict of
        its fillIdx, lineIdx, effectIdx and fontIdx."""
        out = []
        if self.theme_el is None:
            return out
        for scheme in self.theme_el.iter():
            if _local(scheme) != "variationStyleScheme":
                continue
            out.append([{k: int(_num(v.get(k), 1)) for k in ("fillIdx", "lineIdx", "effectIdx", "fontIdx")}
                        for v in scheme if _local(v) == "varStyle"])
            if len(out) >= 16:
                break
        return out

    def _variation(self, s: Sheet, name: str, which: int) -> int:
        """The variation a shape follows: its own (or its style's) index, or the page's when the cell says to follow
        it (65534 and up, as the theme style writes it, or missing)."""
        k = self.cell(s, name)
        n = int(_num(k, -1)) if k is not None else -1
        if n < 0 or n >= 65534:
            n = self.page_variation[which]
        return n

    def _theme_background(self) -> str:
        if self.theme_el is not None:
            for el in self.theme_el.iter():
                if _local(el) == "bkgnd":
                    c = self.colors.first(el)
                    if c:
                        return c[0]
        return "FFFFFF"

    # --- masters and inheritance -----------------------------------------------------------------------------

    def master(self, mid: str | None):
        """(shapes by ID, the top shape when the master has one) of a master, read once."""
        if mid is None:
            return None
        if mid in self.masters:
            return self.masters[mid]
        self.masters[mid] = None  # a master that names itself, through its shapes, gets nothing
        part = self.master_els.get(mid)
        if part is None:
            return None
        try:
            root = self.pkg.xml(part)
        except OfficeportError:
            self.unsupported["masters that could not be read"] += 1
            return None
        by_id: dict = {}
        shapes = root.find(V + "Shapes")
        tops = []
        for el in (shapes if shapes is not None else []):
            if _local(el) == "Shape":
                tops.append(self.sheet(el, by_id, None, 0))
        found = (by_id, tops[0] if len(tops) == 1 else None, part, tops)
        self.masters[mid] = found
        return found

    def sheet(self, el, by_id: dict, master_shapes: dict | None, depth: int) -> Sheet:
        """A shape and its sub-shapes as Sheets, each linked to its master shape."""
        s = Sheet(el)
        if s.id is not None:
            by_id.setdefault(s.id, s)
        inner = master_shapes
        if s.master_id is not None:
            m = self.master(s.master_id)
            if m is not None:
                inner = m[0]
                if el.get("MasterShape") is not None:
                    s.master = m[0].get(el.get("MasterShape"))
                else:
                    s.master = m[1]
        elif el.get("MasterShape") is not None and master_shapes is not None:
            s.master = master_shapes.get(el.get("MasterShape"))
        if depth < MAX_DEPTH:
            shapes = el.find(V + "Shapes")
            for child in (shapes if shapes is not None else []):
                if _local(child) == "Shape":
                    s.children.append(self.sheet(child, by_id, inner, depth + 1))
        return s

    def chain(self, s: Sheet) -> list:
        """The shape, its master shape, that one's master shape... (each sheet once)."""
        out = []
        while s is not None and len(out) < MAX_CHAIN and all(s is not o for o in out):
            out.append(s)
            s = s.master
        return out

    def style_chain(self, sid: str | None, which: int) -> list:
        out = []
        seen = set()
        while sid is not None and sid not in seen and len(out) < MAX_CHAIN:
            seen.add(sid)
            st = self.styles.get(sid)
            if st is None:
                break
            out.append(st)
            sid = st.styles[which]
        return out

    def lookup_chain(self, s: Sheet, name: str) -> list:
        """Where a cell is looked for: the shape and its masters, then the style its kind of cell comes from."""
        which = 0 if name in LINE_CELLS else 1 if name in FILL_CELLS else 2
        sheets = self.chain(s)
        sid = next((sh.styles[which] for sh in sheets if sh.styles[which] is not None), None)
        if sid is None:
            sid = self.default_styles[which]
        return sheets + self.style_chain(sid, which)

    def cell(self, s: Sheet, name: str):
        """A cell's saved value (its V) as the shape has it, or None."""
        for sh in self.lookup_chain(s, name):
            c = sh.cells.get(name)
            if c is not None and c.get("V") is not None:
                return c.get("V")
        return None

    def value(self, s: Sheet, name: str, default: float = 0.0) -> float:
        v = self.cell(s, name)
        if v == "Themed":
            v = self.themed(s, name)
        return _num(v, default)

    def section_rows(self, s: Sheet, key) -> list:
        """A section's rows as the shape has them, merged over its masters' by row index: [(ix, T, [cells dicts])]."""
        sheets = self.chain(s)
        found: dict = {}
        types: dict = {}
        deleted = set()
        for sh in sheets:  # nearest first
            sec = sh.sections.get(key)
            if sec is None:
                continue
            if sec["del"]:
                break
            for ix in sec["order"]:
                row = sec["rows"][ix]
                if row["del"]:
                    deleted.add(ix)
                if ix in deleted:
                    continue
                found.setdefault(ix, []).append(row["cells"])
                if ix not in types and row["T"]:
                    types[ix] = row["T"]
        return [(ix, types.get(ix), found[ix]) for ix in sorted(found, key=_ix_key)]

    def section_cell(self, s: Sheet, key, name: str):
        for sh in self.chain(s):
            sec = sh.sections.get(key)
            if sec is not None:
                c = sec["cells"].get(name)
                if c is not None and c.get("V") is not None:
                    return c.get("V")
        return None

    def text_rows(self, s: Sheet, section: str) -> dict:
        """Character or Paragraph rows by index, each a list of cell dicts nearest first, the text style's row 0
        last."""
        rows = {ix: cells for ix, _t, cells in self.section_rows(s, section)}
        sid = next((sh.styles[2] for sh in self.chain(s) if sh.styles[2] is not None), None) or self.default_styles[2]
        base = []
        for st in self.style_chain(sid, 2):
            sec = st.sections.get(section)
            if sec is not None and sec["order"]:
                base.append(sec["rows"][sec["order"][0]]["cells"])
        return {"rows": rows, "base": base}

    # --- values --------------------------------------------------------------------------------------------

    def color(self, s: Sheet, name: str, value=None) -> str | None:
        """A colour cell as RRGGBB: "#rrggbb", an index into the colour table, or "Themed"."""
        v = self.cell(s, name) if value is None else value
        if v == "Themed":
            v = self.themed(s, name)
        if v is None:
            return None
        v = str(v).strip()
        if v.startswith("#") and len(v) == 7:
            return v[1:].upper()
        n = int(_num(v, -1))
        if 0 <= n < len(self.palette):
            return self.palette[n]
        return None

    def quick_color(self, s: Sheet, name: str) -> str:
        n = int(self.value(s, name, 0))
        if 100 <= n <= 106:
            k = self._variation(s, "VariationColorIndex", 0)
            if self.variations:
                var = self.variations[min(max(k, 0), len(self.variations) - 1)]
                if n - 100 < len(var):
                    return var[n - 100]
            n = 2 + (n - 100) % 6
        if n == 8:
            return self.bkgnd
        return self.colors.scheme_color(QUICK_COLORS[n] if 0 <= n < 8 else "accent1")

    def quick_matrix(self, s: Sheet, name: str) -> int:
        n = int(self.value(s, name, 0))
        if n >= 100:
            # a variation's style (100 to 103): the theme's style list index that variation gives it
            k = self._variation(s, "VariationStyleIndex", 1)
            key = "lineIdx" if "Line" in name else "effectIdx" if "Effects" in name else "fillIdx"
            if self.var_styles:
                styles = self.var_styles[min(max(k, 0), len(self.var_styles) - 1)]
                if 0 <= n - 100 < len(styles):
                    return styles[n - 100][key]
            n = 1 + (n - 100) % 3
        return n

    def themed(self, s: Sheet, name: str):
        """The value a "Themed" cell takes from the theme, through the shape's quick style cells."""
        theme = self.vtheme
        if self.theme_el is None:
            if name in NO_THEME:
                return NO_THEME[name]
            if name in LINE_CELLS or name in FILL_CELLS:
                c = self.root_style.cells.get(name) if self.root_style is not None else None
                v = c.get("V") if c is not None else None
                if v not in (None, "Themed"):
                    return v
        elif name.startswith(("Shdw", "ShapeShdw")):
            return self.theme_shadow(s, name)
        if name in ("LineColor", "LineWeight", "LinePattern", "LineCap", "LineColorTrans", "Rounding", "CompoundType"):
            k = self.quick_matrix(s, "QuickStyleLineMatrix")
            ln = theme.lines[k - 1] if 1 <= k <= len(theme.lines) else None
            if name == "LineColor":
                if ln is None:
                    return "#" + self.quick_color(s, "QuickStyleLineColor")
                ph = (self.quick_color(s, "QuickStyleLineColor"), 1.0)
                c = self.colors.with_ph(ph).first(ln.find(A + "solidFill")) if ln.find(A + "solidFill") is not None else ph
                return "#" + c[0]
            if name == "LineWeight":
                return str((_num(ln.get("w"), 9525) if ln is not None else 9525) / 914400)
            if name == "LinePattern":
                if ln is not None and ln.find(A + "noFill") is not None:
                    return "0"
                return "1" if k else "0"
            if name == "LineCap":
                cap = ln.get("cap") if ln is not None else None
                return "0" if cap == "rnd" else "2" if cap == "sq" else "1"
            return "0"
        if name in ("FillForegnd", "FillBkgnd", "FillPattern", "FillForegndTrans", "FillBkgndTrans"):
            k = self.quick_matrix(s, "QuickStyleFillMatrix")
            fill = theme.fills[k - 1] if 1 <= k <= len(theme.fills) else None
            ph = (self.quick_color(s, "QuickStyleFillColor"), 1.0)
            if name == "FillPattern":
                return "0" if fill is None or _local(fill) == "noFill" else "1"
            if name in ("FillForegndTrans", "FillBkgndTrans"):
                return "0"
            if fill is None:
                return "#" + ph[0]
            el = fill.find(A + "gsLst/" + A + "gs") if _local(fill) == "gradFill" else fill
            c = self.colors.with_ph(ph).first(el) if el is not None else ph
            return "#" + (c or ph)[0]
        if name == "Color":
            return "#" + self.quick_color(s, "QuickStyleFontColor")
        if name in ("Font", "AsianFont", "ComplexScriptFont"):
            return theme.fonts["minor"]["latin"] or "Calibri"
        if name in ("ShdwPattern", "ShapeShdwType"):
            return "0"
        return None

    def theme_shadow(self, s: Sheet, name: str):
        """A Themed shadow cell from the outer shadow of the theme's effect style the shape's QuickStyleEffectsMatrix
        picks (none: no shadow)."""
        k = self.quick_matrix(s, "QuickStyleEffectsMatrix")
        lst = self.theme_el.find(f"{A}themeElements/{A}fmtScheme/{A}effectStyleLst")
        styles = list(lst) if lst is not None else []
        sh = styles[k - 1].find(f"{A}effectLst/{A}outerShdw") if 1 <= k <= len(styles) else None
        if name == "ShdwPattern":
            return "0" if sh is None else "1"
        if sh is None:
            return "1" if name == "ShapeShdwScaleFactor" else "0"
        dist = _num(sh.get("dist"), 0.0) / 914400.0
        ang = math.radians(_num(sh.get("dir"), 0.0) / 60000.0)
        if name in ("ShdwForegnd", "ShdwForegndTrans"):
            ph = (self.quick_color(s, "QuickStyleShadowColor"), 1.0)
            c = self.colors.with_ph(ph).first(sh) or ph
            return "#" + c[0] if name == "ShdwForegnd" else str(1.0 - c[1])
        return {"ShapeShdwType": "1", "ShapeShdwOffsetX": str(dist * math.cos(ang)),
                "ShapeShdwOffsetY": str(-dist * math.sin(ang)), "ShapeShdwBlur": str(_num(sh.get("blurRad"), 0) / 12700.0),
                "ShapeShdwScaleFactor": str(_num(sh.get("sx"), 100000.0) / 100000.0)}.get(name, "0")

    # --- pages ---------------------------------------------------------------------------------------------

    def page_size(self, page) -> tuple[float, float, float]:
        """(width, height) in points and the factor from drawing units to paper inches."""
        ps = page.find(V + "PageSheet")
        sheet = Sheet(ps) if ps is not None else None
        cells = sheet.cells if sheet is not None else {}

        def val(key, default):
            c = cells.get(key)
            return _num(c.get("V") if c is not None else None, default)

        scale = val("PageScale", 1.0)
        drawing = val("DrawingScale", 1.0)
        k = scale / drawing if scale > 0 and drawing > 0 else 1.0
        w = min(max(val("PageWidth", 8.5) * k * PT, 72.0), 14400.0)
        h = min(max(val("PageHeight", 11.0) * k * PT, 72.0), 14400.0)
        return w, h, k

    def page_variations(self, page) -> tuple[int, int]:
        """The page's VariationColorIndex and VariationStyleIndex (0 when not set)."""
        ps = page.find(V + "PageSheet")
        cells = Sheet(ps).cells if ps is not None else {}
        out = []
        for key in ("VariationColorIndex", "VariationStyleIndex"):
            c = cells.get(key)
            n = int(_num(c.get("V") if c is not None else None, 0))
            out.append(n if 0 <= n < 65534 else 0)
        return out[0], out[1]

    def layers(self, page) -> dict:
        """Layer index -> drawn (visible and printed)."""
        out = {}
        ps = page.find(V + "PageSheet")
        if ps is None:
            return out
        for sec in ps.findall(V + "Section"):
            if sec.get("N") != "Layer":
                continue
            for row in sec.findall(V + "Row"):
                cells = {c.get("N"): c.get("V") for c in row.findall(V + "Cell")}
                out[row.get("IX") or ""] = cells.get("Visible", "1") != "0" and cells.get("Print", "1") != "0"
        return out

    def build_page(self, page, part: str, number: int) -> None:
        w, h, _k = self.page_size(page)
        self.sizes.append((w, h))
        rels: dict = {}
        tree = E(P + "spTree")
        sld = E(P + "sld", None, E(P + "cSld", None, tree))
        master_part, layout_part = f"vsdx/master{number}.xml", f"vsdx/layout{number}.xml"
        self.cache[("x", master_part)] = E(P + "sldMaster", None, E(P + "cSld", None, E(P + "spTree")))
        self.cache[("r", master_part)] = {}
        self.cache[("x", layout_part)] = E(P + "sldLayout", None, E(P + "cSld", None, E(P + "spTree")))
        self.cache[("r", layout_part)] = {"rMaster": (REL + "slideMaster", master_part)}
        rels["rLayout"] = (REL + "slideLayout", layout_part)
        # the background pages behind it, farthest first
        behind = []
        seen = {page.get("ID")}
        back = page.get("BackPage")
        while back and back not in seen and back in self.pages and len(behind) < 16:
            seen.add(back)
            behind.append(self.pages[back][0])
            back = self.pages[back][0].get("BackPage")
        for bp in [*reversed(behind), page]:
            content_part = self.pages[bp.get("ID")][1]
            if content_part is None:
                continue
            try:
                root = self.pkg.xml(content_part)
            except OfficeportError:
                self.unsupported["pages that could not be read"] += 1
                continue
            _bw, _bh, bk = self.page_size(bp)
            self.page_variation = self.page_variations(bp)
            ps = bp.find(V + "PageSheet")
            pcells = Sheet(ps).cells if ps is not None else {}
            self.page_shadow = {n: pcells[n].get("V") for n in SHADOW_PAGE if n in pcells}
            ctx = {"part": content_part, "prels": self.pkg.rels(content_part), "rels": rels, "layers": self.layers(bp),
                   "height": h / PT, "k": bk, "number": number}
            # a background page of another size is placed at the foot of the page (Visio keeps page origins); the
            # drawing scale is applied to each length as it is read
            to_page = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
            shapes = root.find(V + "Shapes")
            by_id: dict = {}
            for el in (shapes if shapes is not None else []):
                if _local(el) == "Shape":
                    self.draw(self.sheet(el, by_id, None, 0), to_page, tree, ctx, 0)
        self.cache[("x", part)] = sld
        self.cache[("r", part)] = rels

    # --- shapes --------------------------------------------------------------------------------------------

    def hidden(self, s: Sheet, ctx: dict) -> bool:
        if self.value(s, "NonPrinting", 0):
            return True
        member = self.cell(s, "LayerMember")
        if member and ctx["layers"]:
            ids = [x for x in re.split(r"[;,\s]+", str(member)) if x]
            if ids and all(not ctx["layers"].get(x, True) for x in ids):
                return True
        return False

    def draw(self, s: Sheet, parent: tuple, tree, ctx: dict, depth: int) -> None:
        """A shape (and its sub-shapes) into the slide tree; parent maps its parent's coordinates to page inches (y up,
        paper units)."""
        if depth > MAX_DEPTH:
            self.unsupported["groups nested too deep"] += 1
            return
        self.emitted += 1
        if self.emitted > MAX_SHAPES:
            raise OfficeportError("The drawing has too many shapes")
        try:
            if self.hidden(s, ctx):
                return
            k = ctx["k"]
            width = self.value(s, "Width") * k
            height = self.value(s, "Height") * k
            local = _placement(self.value(s, "PinX") * k, self.value(s, "PinY") * k, self.value(s, "LocPinX") * k,
                               self.value(s, "LocPinY") * k, self.value(s, "Angle"), self.value(s, "FlipX") != 0,
                               self.value(s, "FlipY") != 0)
            m = _mul(parent, local)
            to_points = (PT, 0.0, 0.0, -PT, 0.0, ctx["height"] * PT)
            page_m = _mul(to_points, m)
            if s.kind == "Foreign" or (s.data is not None and s.kind != "Group"):
                self.foreign(s, page_m, width, height, tree, ctx)
            self.geometry(s, page_m, width, height, k, tree)
            children = s.children
            if not children and s.master is not None and s.master.children and s.kind == "Group":
                children = s.master.children  # an instance that saved no sub-shapes shows its master's
            for child in children:
                self.draw(child, m, tree, ctx, depth + 1)
            self.text(s, page_m, width, height, k, tree)
        except (ValueError, TypeError, ArithmeticError, IndexError, KeyError, AttributeError):
            self.unsupported["shapes that could not be read"] += 1

    # geometry

    def paths(self, s: Sheet, width: float, height: float, k: float) -> list:
        """The shape's geometry sections as [(segments in local inches, y up, filled, stroked)]."""
        keys = set()
        for sh in self.chain(s):
            keys.update(key for key in sh.sections if isinstance(key, tuple))
        out = []
        rounding = max(self.value(s, "Rounding", 0.0), 0.0) * k
        for key in sorted(keys, key=lambda t: _ix_key(t[1])):
            # a section deleted in the shape (Del) is gone, whatever its master has
            own = next((sh.sections[key] for sh in self.chain(s) if key in sh.sections), None)
            if own is None or own["del"]:
                continue
            if _num(self.section_cell(s, key, "NoShow"), 0):
                continue
            no_fill = _num(self.section_cell(s, key, "NoFill"), 0) != 0
            no_line = _num(self.section_cell(s, key, "NoLine"), 0) != 0
            segs, closed = self.section(s, key, width, height, k)
            if segs and rounding > 0:
                segs = _round_corners(segs, rounding)
            if segs:
                out.append((segs, closed and not no_fill, not no_line))
        return out

    def section(self, s: Sheet, key, width: float, height: float, k: float) -> tuple[list, bool]:
        segs: list = []
        cur = (0.0, 0.0)
        start = None
        all_closed = True
        rows = self.section_rows(s, key)

        def get(cells, name, default=0.0):
            for c in cells:
                el = c.get(name)
                if el is not None and el.get("V") is not None:
                    return _num(el.get("V"), default)
            return default

        def formula(cells, name):
            for c in cells:
                el = c.get(name)
                if el is not None and (el.get("V") or el.get("F")):
                    return el.get("V") or el.get("F")
            return ""

        def close_sub():
            nonlocal all_closed
            if start is not None and segs and \
                    math.hypot(cur[0] - start[0], cur[1] - start[1]) > 1e-6 * max(width, height, 1.0):
                all_closed = False

        for _ix, kind, cells in rows:
            x, y = get(cells, "X") * k, get(cells, "Y") * k
            if kind in ("MoveTo", "RelMoveTo"):
                if kind == "RelMoveTo":
                    x, y = get(cells, "X") * width, get(cells, "Y") * height
                close_sub()
                segs.append(("m", x, y))
                cur = start = (x, y)
            elif kind in ("LineTo", "RelLineTo"):
                if kind == "RelLineTo":
                    x, y = get(cells, "X") * width, get(cells, "Y") * height
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                segs.append(("l", x, y))
                cur = (x, y)
            elif kind == "ArcTo":
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                segs += _bow_arc(cur, (x, y), get(cells, "A") * k)
                cur = (x, y)
            elif kind in ("EllipticalArcTo", "RelEllipticalArcTo"):
                ax, ay = get(cells, "A") * k, get(cells, "B") * k
                if kind == "RelEllipticalArcTo":
                    x, y = get(cells, "X") * width, get(cells, "Y") * height
                    ax, ay = get(cells, "A") * width, get(cells, "B") * height
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                segs += _elliptical_arc(cur, (ax, ay), (x, y), get(cells, "C"), get(cells, "D", 1.0))
                cur = (x, y)
            elif kind == "RelCubBezTo":
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                x, y = get(cells, "X") * width, get(cells, "Y") * height
                segs.append(("c", get(cells, "A") * width, get(cells, "B") * height,
                             get(cells, "C") * width, get(cells, "D") * height, x, y))
                cur = (x, y)
            elif kind == "RelQuadBezTo":
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                x, y = get(cells, "X") * width, get(cells, "Y") * height
                qx, qy = get(cells, "A") * width, get(cells, "B") * height
                segs.append(("c", cur[0] + 2 / 3 * (qx - cur[0]), cur[1] + 2 / 3 * (qy - cur[1]),
                             x + 2 / 3 * (qx - x), y + 2 / 3 * (qy - y), x, y))
                cur = (x, y)
            elif kind == "NURBSTo":
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                pts = _nurbs(cur, (x, y), cells, get, formula(cells, "E"), width, height, k)
                if pts is None:
                    self.unsupported["curves that could not be read (drawn straight)"] += 1
                    pts = [(x, y)]
                segs += [("l", px, py) for px, py in pts]
                cur = (x, y)
            elif kind == "PolylineTo":
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                for px, py in _polyline(formula(cells, "A"), width, height, k):
                    segs.append(("l", px, py))
                segs.append(("l", x, y))
                cur = (x, y)
            elif kind == "Ellipse":
                close_sub()
                cx, cy = x, y
                ax, ay = get(cells, "A") * k - cx, get(cells, "B") * k - cy
                bx, by = get(cells, "C") * k - cx, get(cells, "D") * k - cy
                q = 0.5522847498
                pts = [(cx + ax, cy + ay), (cx + bx, cy + by), (cx - ax, cy - ay), (cx - bx, cy - by)]
                tans = [(bx, by), (-ax, -ay), (-bx, -by), (ax, ay)]
                segs.append(("m", *pts[0]))
                for i in range(4):
                    p0, p1 = pts[i], pts[(i + 1) % 4]
                    t0, t1 = tans[i], tans[(i + 1) % 4]
                    segs.append(("c", p0[0] + q * t0[0], p0[1] + q * t0[1], p1[0] - q * t1[0], p1[1] - q * t1[1], *p1))
                segs.append(("z",))
                cur = start = pts[0]
            elif kind in ("SplineStart", "SplineKnot"):
                if start is None:
                    segs.append(("m", *cur))
                    start = cur
                self.unsupported["splines (drawn through their points)"] += 1
                segs.append(("l", x, y))
                cur = (x, y)
            elif kind == "InfiniteLine":
                self.unsupported["infinite lines (not drawn)"] += 1
            elif kind:
                self.unsupported[f"geometry rows of other kinds ({kind})"] += 1
        close_sub()
        if start is None:
            return [], False
        return segs, all_closed

    def geometry(self, s: Sheet, m: tuple, width: float, height: float, k: float, tree) -> None:
        paths = self.paths(s, width, height, k)
        if not paths:
            return
        moved = []
        xs, ys = [], []
        for segs, filled, stroked in paths:
            out = []
            for seg in segs:
                if seg[0] == "z":
                    out.append(seg)
                    continue
                vals = []
                for i in range(1, len(seg), 2):
                    px, py = _apply(m, seg[i], seg[i + 1])
                    vals += [px, py]
                    xs.append(px)
                    ys.append(py)
                out.append((seg[0], *vals))
            moved.append((out, filled, stroked))
        x0, y0 = min(xs), min(ys)
        w, h = max(max(xs) - x0, 0.01), max(max(ys) - y0, 0.01)
        fill = self.fill(s, any(f for _s, f, _st in moved))
        line = self.line(s, any(st for _s, _f, st in moved))
        # the filled sections are one outline filled by the even-odd rule, as Visio fills a shape's geometry (an icon
        # of rings drawn as pairs of circles); the painter fills by the nonzero rule, so each loop is turned to run
        # the way its depth inside the others asks
        filled_all = [seg for segs, filled, _st in moved if filled for seg in segs]
        drawn = []
        if filled_all:
            drawn.append((_even_odd(filled_all), True, False))
        drawn += [(segs, False, True) for segs, _f, stroked in moved if stroked]
        lst = E(A + "pathLst")
        for segs, filled, stroked in drawn:
            a = {"w": f"{w:.3f}", "h": f"{h:.3f}"}
            if not filled:
                a["fill"] = "none"
            if not stroked:
                a["stroke"] = "0"
            path = E(A + "path", a)
            for seg in segs:
                if seg[0] == "m":
                    path.append(E(A + "moveTo", None, _pt(seg[1] - x0, seg[2] - y0)))
                elif seg[0] == "l":
                    path.append(E(A + "lnTo", None, _pt(seg[1] - x0, seg[2] - y0)))
                elif seg[0] == "c":
                    path.append(E(A + "cubicBezTo", None, _pt(seg[1] - x0, seg[2] - y0), _pt(seg[3] - x0, seg[4] - y0),
                                  _pt(seg[5] - x0, seg[6] - y0)))
                else:
                    path.append(E(A + "close"))
            lst.append(path)
        xfrm = E(A + "xfrm", None, E(A + "off", {"x": _emu(x0), "y": _emu(y0)}), E(A + "ext", {"cx": _emu(w), "cy": _emu(h)}))
        shadow = self.shadow(s, m, k)
        if shadow is not None:
            # the shadow (Shadow cells, or the page's default shadow) as a copy of the shape in the shadow's colour,
            # offset and scaled about the shape's middle, under it
            dx, dy, rgb, alpha, scale = shadow
            sw, sh = w * scale, h * scale
            sfill = [E(A + "noFill")] if fill[0].tag == A + "noFill" else [E(A + "solidFill", None, _srgb(rgb, alpha))]
            sline = copy.deepcopy(line)
            solid = sline.find(A + "solidFill")
            if solid is not None:
                sline.remove(solid)
                sline.insert(0, E(A + "solidFill", None, _srgb(rgb, alpha)))
            sxfrm = E(A + "xfrm", None, E(A + "off", {"x": _emu(x0 + (w - sw) / 2 + dx), "y": _emu(y0 + (h - sh) / 2 + dy)}),
                      E(A + "ext", {"cx": _emu(sw), "cy": _emu(sh)}))
            tree.append(E(P + "sp", None, E(P + "spPr", None, sxfrm, E(A + "custGeom", None, copy.deepcopy(lst)),
                                              *sfill, sline)))
        sp_pr = E(P + "spPr", None, xfrm, E(A + "custGeom", None, lst), *fill, line)
        tree.append(E(P + "sp", None, sp_pr))

    def shadow(self, s: Sheet, m: tuple, k: float):
        """(dx, dy in page points, colour, alpha, scale) of the shape's shadow, or None ([MS-VSDX] shadow effect set:
        ShdwPattern 1 shows it; ShapeShdwType 0 takes the page default shadow; offsets in the shape's coordinates)."""
        if int(self.value(s, "ShdwPattern", 0)) != 1:
            return None
        kind = int(self.value(s, "ShapeShdwType", 0))
        if kind == 0:
            page = self.page_shadow
            kind = int(_num(page.get("ShdwType"), 1)) or 1
            ox, oy = _num(page.get("ShdwOffsetX"), 0.0), _num(page.get("ShdwOffsetY"), 0.0)
            scale = _num(page.get("ShdwScaleFactor"), 1.0)
        else:
            ox, oy = self.value(s, "ShapeShdwOffsetX"), self.value(s, "ShapeShdwOffsetY")
            scale = self.value(s, "ShapeShdwScaleFactor", 1.0)
        if kind == 3:
            self.unsupported["inner shadows (not drawn)"] += 1
            return None
        if kind == 2:
            self.unsupported["oblique shadows (drawn straight)"] += 1
        if self.value(s, "ShapeShdwBlur") > 0:
            self.unsupported["shadow blur (drawn sharp)"] += 1
        lim = 200.0 / PT
        ox, oy = min(max(ox, -lim), lim) * k, min(max(oy, -lim), lim) * k
        scale = min(max(scale, 0.01), 10.0)
        p0, p1 = _apply(m, 0.0, 0.0), _apply(m, ox, oy)
        dx, dy = p1[0] - p0[0], p1[1] - p0[1]
        if abs(dx) < 1e-6 and abs(dy) < 1e-6 and abs(scale - 1.0) < 1e-6:
            return None
        rgb = self.color(s, "ShdwForegnd") or "000000"
        alpha = 1.0 - min(max(self.value(s, "ShdwForegndTrans"), 0.0), 1.0)
        return dx, dy, rgb, alpha, scale

    # fills and lines

    def fill(self, s: Sheet, any_filled: bool) -> list:
        if not any_filled:
            return [E(A + "noFill")]
        pattern = int(self.value(s, "FillPattern", 1))
        if pattern == 0:
            return [E(A + "noFill")]
        fg = self.color(s, "FillForegnd") or "FFFFFF"
        bg = self.color(s, "FillBkgnd") or "FFFFFF"
        fa = 1.0 - min(max(self.value(s, "FillForegndTrans"), 0.0), 1.0)
        ba = 1.0 - min(max(self.value(s, "FillBkgndTrans"), 0.0), 1.0)
        if self.value(s, "FillGradientEnabled", 0):
            grad = self.gradient(s, fg, fa)
            if grad is not None:
                return [grad]
        if pattern == 1:
            return [E(A + "solidFill", None, _srgb(fg, fa))]
        if 25 <= pattern <= 40:
            # the old gradient fills: from the foreground to the background colour; 25-30 straight, the rest
            # from the centre or a corner
            gs = E(A + "gsLst", None, E(A + "gs", {"pos": 0}, _srgb(fg, fa)), E(A + "gs", {"pos": 100000}, _srgb(bg, ba)))
            if pattern <= 30:
                ang = {25: 0, 26: 180, 27: 90, 28: 270, 29: 90, 30: 0}[pattern]
                if pattern in (29, 30):
                    gs = E(A + "gsLst", None, E(A + "gs", {"pos": 0}, _srgb(bg, ba)), E(A + "gs", {"pos": 50000}, _srgb(fg, fa)),
                           E(A + "gs", {"pos": 100000}, _srgb(bg, ba)))
                return [E(A + "gradFill", None, gs, E(A + "lin", {"ang": ang * 60000}))]
            self.unsupported["radial gradient fills (drawn from the centre)"] += 1
            gs = E(A + "gsLst", None, E(A + "gs", {"pos": 0}, _srgb(bg, ba)), E(A + "gs", {"pos": 100000}, _srgb(fg, fa)))
            return [E(A + "gradFill", None, gs, E(A + "path", {"path": "circle"}))]
        self.unsupported["pattern fills (drawn as their mixed colour)"] += 1
        return [E(A + "pattFill", None, E(A + "fgClr", None, _srgb(fg, fa)), E(A + "bgClr", None, _srgb(bg, ba)))]

    def gradient(self, s: Sheet, fg: str, fa: float):
        stops = []
        for _ix, _t, cells in self.section_rows(s, "FillGradient"):
            def get(name, cells=cells):
                for c in cells:
                    el = c.get(name)
                    if el is not None and el.get("V") is not None:
                        return el.get("V")
                return None
            v = get("GradientStopColor")
            rgb = self.color(s, "GradientStopColor", v) if v not in (None, "Themed") else None
            if rgb is None:
                rgb = fg
            trans = _num(get("GradientStopColorTrans"), 0.0) if get("GradientStopColorTrans") != "Themed" else 0.0
            pos = _num(get("GradientStopPosition"), 0.0) if get("GradientStopPosition") != "Themed" else 0.0
            stops.append((min(max(pos, 0.0), 1.0), rgb, 1.0 - min(max(trans, 0.0), 1.0)))
        if len(stops) < 2:
            return None
        gs = E(A + "gsLst")
        for pos, rgb, alpha in sorted(stops):
            gs.append(E(A + "gs", {"pos": round(pos * 100000)}, _srgb(rgb, alpha * fa)))
        direction = int(self.value(s, "FillGradientDir", 0))
        if direction == 0:
            ang = math.degrees(self.value(s, "FillGradientAngle", math.pi / 2))
            return E(A + "gradFill", None, gs, E(A + "lin", {"ang": round(((-ang) % 360) * 60000)}))
        return E(A + "gradFill", None, gs, E(A + "path", {"path": "rect" if direction >= 5 else "circle"}))

    def line(self, s: Sheet, any_stroked: bool):
        pattern = int(self.value(s, "LinePattern", 1))
        if not any_stroked or pattern == 0:
            return E(A + "ln", None, E(A + "noFill"))
        width = max(self.value(s, "LineWeight", 0.01) * PT, 0.0)
        rgb = self.color(s, "LineColor") or "000000"
        alpha = 1.0 - min(max(self.value(s, "LineColorTrans"), 0.0), 1.0)
        cap = int(self.value(s, "LineCap", 0))
        ln = E(A + "ln", {"w": _emu(min(width, 200.0)), "cap": {0: "rnd", 2: "sq"}.get(cap, "flat")},
               E(A + "solidFill", None, _srgb(rgb, alpha)))
        dashes = MEASURED_DASHES.get(pattern) or pptx.DASHES.get(DASHES.get(pattern))
        if dashes:  # these leave out the ends of a dash, which a DrawingML dash counts
            ends = 1 if cap in (0, 2) else 0
            ln.append(E(A + "custDash", None, *(E(A + "ds", {"d": str(round((d + ends) * 100000)), "sp": str(round((sp - ends) * 100000))})
                                                for d, sp in zip(dashes[::2], dashes[1::2], strict=True))))
        elif pattern > 1:
            ln.append(E(A + "prstDash", {"val": "dash"}))
        for name, size_name, tag in (("BeginArrow", "BeginArrowSize", "headEnd"), ("EndArrow", "EndArrowSize", "tailEnd")):
            kind = int(self.value(s, name, 0))
            if kind <= 0:
                continue
            size = min(max(int(self.value(s, size_name, 2)), 0), 6)
            shape = "arrow" if kind in OPEN_ENDS else "oval" if kind in DOT_ENDS else "diamond" if kind in DIAMOND_ENDS \
                else "triangle"
            ln.append(E(A + tag, {"type": shape, "w": f"v{size}", "len": f"v{size}"}))
        return ln

    # text

    def text(self, s: Sheet, m: tuple, width: float, height: float, k: float, tree) -> None:
        text_el = next((sh.text for sh in self.chain(s) if sh.text is not None), None)
        if text_el is None or self.value(s, "HideText", 0):
            return
        runs = self.runs(text_el)
        if not any(t.strip() for t, _c, _p in runs):
            return
        has = self.cell(s, "TxtWidth") is not None
        tw = self.value(s, "TxtWidth", width / k if k else width) * k if has else width
        th = self.value(s, "TxtHeight", height / k if k else height) * k if self.cell(s, "TxtHeight") is not None else height
        tpx = self.value(s, "TxtPinX") * k if self.cell(s, "TxtPinX") is not None else width / 2
        tpy = self.value(s, "TxtPinY") * k if self.cell(s, "TxtPinY") is not None else height / 2
        tlx = self.value(s, "TxtLocPinX") * k if self.cell(s, "TxtLocPinX") is not None else tw / 2
        tly = self.value(s, "TxtLocPinY") * k if self.cell(s, "TxtLocPinY") is not None else th / 2
        frame = _mul(m, _placement(tpx, tpy, tlx, tly, self.value(s, "TxtAngle"), False, False))
        cx, cy = _apply(frame, tw / 2, th / 2)
        ux, uy = frame[0], frame[1]  # the frame's x axis on the page (y down)
        vx, vy = frame[2], frame[3]  # its y axis (up in the frame)
        sx, sy = math.hypot(ux, uy), math.hypot(vx, vy)
        if sx < 1e-9 or sy < 1e-9:
            return
        if ux * vy - uy * vx < 0:
            rot = math.degrees(math.atan2(uy, ux))
        else:
            # a mirrored frame (a flip): Visio keeps the text readable (a tuning drawing's flipped shapes in a
            # container: FlipY with the text upright), so of the two ways the frame's axes allow, the one nearer
            # upright
            along, up = math.atan2(uy, ux), math.atan2(vx, -vy)
            rot = math.degrees(along if math.cos(along) >= math.cos(up) else up)
        bw, bh = tw * sx, th * sy
        xfrm = E(A + "xfrm", {"rot": round((rot % 360) * 60000) % 21600000 or None},
                 E(A + "off", {"x": _emu(cx - bw / 2), "y": _emu(cy - bh / 2)}),
                 E(A + "ext", {"cx": _emu(max(bw, 0.01)), "cy": _emu(max(bh, 0.01))}))
        bkgnd = self.cell(s, "TextBkgnd")
        fill = [E(A + "noFill")]
        if bkgnd not in (None, "0", "Themed"):
            n = _num(bkgnd, -1)
            rgb = self.color(s, "TextBkgnd", bkgnd) if str(bkgnd).startswith("#") else (
                self.palette[int(n) - 1] if 1 <= n <= len(self.palette) else None)
            if rgb:
                alpha = 1.0 - min(max(self.value(s, "TextBkgndTrans"), 0.0), 1.0)
                fill = [E(A + "solidFill", None, _srgb(rgb, alpha))]
        body = self.body(s, runs, sx)
        if body is None:
            return
        sp_pr = E(P + "spPr", None, xfrm, E(A + "prstGeom", {"prst": "rect"}), *fill, E(A + "ln", None, E(A + "noFill")))
        tree.append(E(P + "sp", None, sp_pr, body))

    def runs(self, text_el) -> list:
        """The text as (text, character row, paragraph row) pieces, in order ([MS-VSDX] Text: cp, pp, tp, fld)."""
        out = []
        cp, pp = "0", "0"

        def add(t):
            if t:
                out.append((t, cp, pp))

        add(text_el.text)
        for child in list(text_el)[:20000]:
            kind = _local(child)
            if kind == "cp":
                cp = child.get("IX") or "0"
            elif kind == "pp":
                pp = child.get("IX") or "0"
            elif kind == "fld":
                add("".join(child.itertext()))
            add(child.tail)
        return out

    def body(self, s: Sheet, runs: list, scale: float):
        chars = self.text_rows(s, "Character")
        paras = self.text_rows(s, "Paragraph")

        def get(table, ix, name):
            for cells in table["rows"].get(ix, []) + table["base"]:
                el = cells.get(name)
                if el is not None and el.get("V") is not None:
                    v = el.get("V")
                    return self.themed(s, name) if v == "Themed" else v
            return None

        margins = {}
        for side, key in (("LeftMargin", "lIns"), ("TopMargin", "tIns"), ("RightMargin", "rIns"), ("BottomMargin", "bIns")):
            margins[key] = _emu(max(self.value(s, side, 0.0) * PT, 0.0))
        anchor = {0: "t", 1: "ctr", 2: "b"}.get(int(self.value(s, "VerticalAlign", 1)), "ctr")
        bp = E(A + "bodyPr", {**margins, "anchor": anchor, "wrap": "square"})
        if int(self.value(s, "TextDirection", 0)) == 1:
            bp.set("vert", "eaVert")
        # paragraphs: split at line feeds; each keeps the paragraph row in force where it starts
        out_paras = []
        cur: list = []
        cur_pp = runs[0][2] if runs else "0"
        for text, cp, pp in runs:
            parts = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
            for i, piece in enumerate(parts):
                if i:
                    out_paras.append((cur_pp, cur))
                    cur = []
                    cur_pp = pp
                if not cur and not piece:
                    cur_pp = pp
                if piece:
                    if not cur:
                        cur_pp = pp
                    cur.append((piece, cp))
        if cur:
            out_paras.append((cur_pp, cur))
        while out_paras and not out_paras[-1][1]:
            out_paras.pop()
        if not out_paras:
            return None
        elements = []
        for pp, pieces in out_paras[:20000]:
            ppr = E(A + "pPr")
            algn = ALIGN.get(int(_num(get(paras, pp, "HorzAlign"), 1)), "ctr")
            ppr.set("algn", algn)
            left = _num(get(paras, pp, "IndLeft")) * PT
            first = _num(get(paras, pp, "IndFirst")) * PT
            if left:
                ppr.set("marL", _emu(left))
            if first:
                ppr.set("indent", _emu(first))
            line = _num(get(paras, pp, "SpLine"), -1.2)
            if line < 0:
                ppr.append(E(A + "lnSpc", None, E(A + "spcPct", {"val": round(-line / 1.2 * 100000)})))
            elif line > 0:
                ppr.append(E(A + "lnSpc", None, E(A + "spcPts", {"val": round(line * PT * 100)})))
            for name, tag in (("SpBefore", "spcBef"), ("SpAfter", "spcAft")):
                v = _num(get(paras, pp, name)) * PT
                if v > 0:
                    ppr.append(E(A + tag, None, E(A + "spcPts", {"val": round(v * 100)})))
            bullet = int(_num(get(paras, pp, "Bullet"), 0))
            if bullet > 0:
                char = get(paras, pp, "BulletStr") or "•"
                ppr.append(E(A + "buChar", {"char": str(char)[:1] or "•"}))
            else:
                ppr.append(E(A + "buNone"))
            p = E(A + "p", None, ppr)
            first_rpr = None
            for piece, cp in pieces:
                rpr = self.rpr(s, chars, cp, get)
                first_rpr = first_rpr if first_rpr is not None else rpr
                lines = piece.split(" ")
                for i, ln in enumerate(lines):
                    if i:
                        p.append(E(A + "br", None, self.rpr(s, chars, cp, get)))
                    if ln:
                        r = E(A + "r", None, rpr, E(A + "t"))
                        r[1].text = ln
                        p.append(r)
                        rpr = self.rpr(s, chars, cp, get)
            if not pieces:
                p.append(E(A + "endParaRPr", {"sz": round(_num(get(chars, "0", "Size"), 1 / 6) * PT * 100)}))
            elements.append(p)
        return E(P + "txBody", None, bp, E(A + "lstStyle"), *elements)

    def rpr(self, s: Sheet, chars: dict, cp: str, get) -> ET.Element:
        size = min(max(_num(get(chars, cp, "Size"), 1 / 6) * PT, 0.5), 4000.0)
        style = int(_num(get(chars, cp, "Style"), 0))
        r = E(A + "rPr", {"sz": round(size * 100), "lang": "en-US", "b": "1" if style & 1 else "0",
                          "i": "1" if style & 2 else "0"})
        if style & 4 or _num(get(chars, cp, "DblUnderline"), 0):
            r.set("u", "sng")
        if _num(get(chars, cp, "Strikethru"), 0):
            r.set("strike", "sngStrike")
        case = int(_num(get(chars, cp, "Case"), 0))
        if case == 1:
            r.set("cap", "all")
        elif style & 8:
            r.set("cap", "small")
        pos = int(_num(get(chars, cp, "Pos"), 0))
        if pos == 1:
            r.set("baseline", "30000")
        elif pos == 2:
            r.set("baseline", "-25000")
        spacing = _num(get(chars, cp, "Letterspace"), 0.0) * PT
        if spacing:
            r.set("spc", str(round(spacing * 100)))
        v = get(chars, cp, "Color")
        rgb = self.color(s, "Color", v) if v is not None else None
        alpha = 1.0 - min(max(_num(get(chars, cp, "ColorTrans"), 0.0), 0.0), 1.0)
        r.append(E(A + "solidFill", None, _srgb(rgb or "000000", alpha)))
        face = get(chars, cp, "Font")
        if face is not None and re.fullmatch(r"\d+", str(face)):
            n = int(face)
            face = self.faces[n] if 0 <= n < len(self.faces) else None
        face = str(face) if face else (self.vtheme.fonts["minor"]["latin"] or "Calibri")
        r.append(E(A + "latin", {"typeface": face}))
        asian = get(chars, cp, "AsianFont")
        if asian and not re.fullmatch(r"\d+", str(asian)):
            r.append(E(A + "ea", {"typeface": str(asian)}))
        return r

    # pictures

    def foreign(self, s: Sheet, m: tuple, width: float, height: float, tree, ctx: dict) -> None:
        data = next((sh.data for sh in self.chain(s) if sh.data is not None), None)
        if data is None:
            return
        kind = data.get("ForeignType") or ""
        rel = data.find(V + "Rel")
        rid = rel.get(R + "id") if rel is not None else None
        found = ctx["prels"].get(rid or "") if rid else None
        if kind not in ("Bitmap", "EnhMetaFile", "MetaFile") or not found or not self.pkg.has(found[1]):
            self.unsupported[f"embedded objects (not drawn: {kind or 'unknown'})"] += 1
            return
        k = ctx["k"]
        ix = self.value(s, "ImgOffsetX") * k
        iy = self.value(s, "ImgOffsetY") * k
        iw = self.value(s, "ImgWidth", width / k if k else width) * k if self.cell(s, "ImgWidth") is not None else width
        ih = self.value(s, "ImgHeight", height / k if k else height) * k if self.cell(s, "ImgHeight") is not None else height
        frame = _mul(m, (1.0, 0.0, 0.0, 1.0, ix, iy))
        cx, cy = _apply(frame, iw / 2, ih / 2)
        ux, uy, vx, vy = frame[0], frame[1], frame[2], frame[3]
        sx, sy = math.hypot(ux, uy), math.hypot(vx, vy)
        if sx < 1e-9 or sy < 1e-9:
            return
        rot = math.degrees(math.atan2(uy, ux))
        flip_v = ux * vy - uy * vx > 0  # y up inside the shape: a picture not mirrored has a negative determinant here
        bw, bh = iw * sx, ih * sy
        self.rid += 1
        key = f"rImg{self.rid}"
        ctx["rels"][key] = (REL + "image", found[1])
        xfrm = E(A + "xfrm", {"rot": round((rot % 360) * 60000) % 21600000 or None, "flipV": "1" if flip_v else None},
                 E(A + "off", {"x": _emu(cx - bw / 2), "y": _emu(cy - bh / 2)}),
                 E(A + "ext", {"cx": _emu(max(bw, 0.01)), "cy": _emu(max(bh, 0.01))}))
        pic = E(P + "pic", None, E(P + "blipFill", None, E(A + "blip", {R + "embed": key}), E(A + "stretch", None, E(A + "fillRect"))),
                E(P + "spPr", None, xfrm, E(A + "prstGeom", {"prst": "rect"})))
        tree.append(pic)


def _loops(segs: list) -> list:
    loops: list = []
    for sg in segs:
        if sg[0] == "m" or not loops:
            loops.append([])
        loops[-1].append(sg)
    return loops


def _flat(loop: list) -> list:
    """A loop's points, its curves cut in 8 straight pieces (for the even-odd turning only)."""
    pts: list = []
    for sg in loop:
        if sg[0] in "ml":
            pts.append((sg[1], sg[2]))
        elif sg[0] == "c" and pts:
            x0, y0 = pts[-1]
            for i in range(1, 9):
                t = i / 8
                u = 1 - t
                pts.append((u * u * u * x0 + 3 * u * u * t * sg[1] + 3 * u * t * t * sg[3] + t * t * t * sg[5],
                            u * u * u * y0 + 3 * u * u * t * sg[2] + 3 * u * t * t * sg[4] + t * t * t * sg[6]))
    return pts


def _inside(pt: tuple, poly: list) -> bool:
    x, y = pt
    hit = False
    j = len(poly) - 1
    for i in range(len(poly)):
        xi, yi = poly[i]
        xj, yj = poly[j]
        if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / ((yj - yi) or 1e-300) + xi:
            hit = not hit
        j = i
    return hit


def _reverse(loop: list) -> list:
    ends = []
    for sg in loop:
        if sg[0] != "z":
            ends.append((sg[-2], sg[-1]))
    out = [("m", *ends[-1])]
    body = [sg for sg in loop if sg[0] != "z"]
    for i in range(len(body) - 1, 0, -1):
        sg = body[i]
        to = ends[i - 1]
        if sg[0] == "c":
            out.append(("c", sg[3], sg[4], sg[1], sg[2], *to))
        else:
            out.append(("l", *to))
    if any(sg[0] == "z" for sg in loop):
        out.append(("z",))
    return out


def _even_odd(segs: list) -> list:
    """Loops turned so the nonzero rule fills them as the even-odd rule would: a loop inside an even number of
    others runs one way, inside an odd number the other (for loops that do not cross each other)."""
    loops = _loops(segs)
    if len(loops) < 2 or len(loops) > 400:
        return segs
    flats = [_flat(lp) for lp in loops]
    out: list = []
    for i, lp in enumerate(loops):
        pts = flats[i]
        if len(pts) < 3:
            out += lp
            continue
        area = sum(pts[k][0] * pts[k - 1][1] - pts[k - 1][0] * pts[k][1] for k in range(len(pts)))
        probe = ((pts[0][0] + pts[1][0]) / 2, (pts[0][1] + pts[1][1]) / 2)
        depth = sum(1 for j, other in enumerate(flats) if j != i and len(other) > 2 and _inside(probe, other))
        want = depth % 2 == 0
        out += lp if (area > 0) == want else _reverse(lp)
    return out


def _round_corners(segs: list, radius: float) -> list:
    """Rounding: each corner between two straight lines cut by an arc of the radius (at most half of either line), as
    Visio draws a shape whose Rounding cell is set."""
    subs: list = []
    for sg in segs:
        if sg[0] == "m" or not subs:
            subs.append([])
        subs[-1].append(sg)
    out: list = []
    q = 0.5522847498
    for sub in subs:
        if len(sub) < 3 or sub[0][0] != "m" or not all(sg[0] in "mlz" for sg in sub):
            out += sub
            continue
        pts = [(sg[1], sg[2]) for sg in sub if sg[0] != "z"]
        clean = [pts[0]]
        for pt in pts[1:]:
            if math.hypot(pt[0] - clean[-1][0], pt[1] - clean[-1][1]) > 1e-9:
                clean.append(pt)
        pts = clean
        closed = any(sg[0] == "z" for sg in sub) or (len(pts) > 2 and math.hypot(pts[0][0] - pts[-1][0], pts[0][1] - pts[-1][1]) < 1e-9)
        if closed and len(pts) > 2 and math.hypot(pts[0][0] - pts[-1][0], pts[0][1] - pts[-1][1]) < 1e-9:
            pts = pts[:-1]
        n = len(pts)
        if n < 3:
            out += sub
            continue

        def corner(a, v, b):
            d1 = math.hypot(v[0] - a[0], v[1] - a[1])
            d2 = math.hypot(b[0] - v[0], b[1] - v[1])
            r = min(radius, d1 / 2, d2 / 2)
            cross = (v[0] - a[0]) * (b[1] - v[1]) - (v[1] - a[1]) * (b[0] - v[0])
            if r < 1e-9 or abs(cross) < 1e-12 * max(d1 * d2, 1e-12):
                return None
            p = (v[0] + (a[0] - v[0]) * r / d1, v[1] + (a[1] - v[1]) * r / d1)
            t = (v[0] + (b[0] - v[0]) * r / d2, v[1] + (b[1] - v[1]) * r / d2)
            return p, t, ("c", p[0] + q * (v[0] - p[0]), p[1] + q * (v[1] - p[1]), t[0] + q * (v[0] - t[0]),
                          t[1] + q * (v[1] - t[1]), *t)

        if closed:
            corners = [corner(pts[i - 1], pts[i], pts[(i + 1) % n]) for i in range(n)]
            first = corners[0]
            out.append(("m", *(first[1] if first else pts[0])))
            for i in range(1, n + 1):
                c = corners[i % n]
                if c is None:
                    out.append(("l", *pts[i % n]))
                else:
                    out.append(("l", *c[0]))
                    if i < n or first is not None:
                        out.append(c[2])
            out.append(("z",))
        else:
            out.append(("m", *pts[0]))
            for i in range(1, n - 1):
                c = corner(pts[i - 1], pts[i], pts[i + 1])
                if c is None:
                    out.append(("l", *pts[i]))
                else:
                    out += [("l", *c[0]), c[2]]
            out.append(("l", *pts[-1]))
    return out


def _pt(x: float, y: float) -> ET.Element:
    return E(A + "pt", {"x": f"{x:.3f}", "y": f"{y:.3f}"})


# --- curves ------------------------------------------------------------------------------------------------------

def _arc_beziers(cx, cy, r, a0, sweep) -> list:
    """A circular arc as cubic Bézier segments (no move), from angle a0 through sweep (radians, y up)."""
    n = max(1, math.ceil(abs(sweep) / (math.pi / 2) - 1e-9))
    step = sweep / n
    k = 4 / 3 * math.tan(step / 4)
    out = []
    a = a0
    for _ in range(n):
        b = a + step
        p0 = (cx + r * math.cos(a), cy + r * math.sin(a))
        p3 = (cx + r * math.cos(b), cy + r * math.sin(b))
        out.append(("c", p0[0] - k * r * math.sin(a), p0[1] + k * r * math.cos(a),
                    p3[0] + k * r * math.sin(b), p3[1] - k * r * math.cos(b), *p3))
        a = b
    return out


def _bow_arc(p0: tuple, p1: tuple, bow: float) -> list:
    """ArcTo: a circular arc to p1 whose middle is `bow` from the chord's middle, to the right of the way it goes for a
    positive bow (y up: Microsoft's example bows a rectangle's sides in with negative bows)."""
    dx, dy = p1[0] - p0[0], p1[1] - p0[1]
    chord = math.hypot(dx, dy)
    if chord < 1e-12 or abs(bow) < 1e-9 * max(chord, 1.0):
        return [("l", *p1)]
    nx, ny = dy / chord, -dx / chord  # right of the direction of travel
    mx, my = (p0[0] + p1[0]) / 2 + nx * bow, (p0[1] + p1[1]) / 2 + ny * bow
    return _three_point_arc(p0, (mx, my), p1)


def _three_point_arc(p0, pm, p1) -> list:
    ax, ay = p0
    bx, by = pm
    cx, cy = p1
    d = 2 * (ax * (by - cy) + bx * (cy - ay) + cx * (ay - by))
    if abs(d) < 1e-12:
        return [("l", *p1)]
    ux = ((ax * ax + ay * ay) * (by - cy) + (bx * bx + by * by) * (cy - ay) + (cx * cx + cy * cy) * (ay - by)) / d
    uy = ((ax * ax + ay * ay) * (cx - bx) + (bx * bx + by * by) * (ax - cx) + (cx * cx + cy * cy) * (bx - ax)) / d
    r = math.hypot(ax - ux, ay - uy)
    if r > 1e6:
        return [("l", *p1)]
    a0 = math.atan2(ay - uy, ax - ux)
    am = math.atan2(by - uy, bx - ux)
    a1 = math.atan2(cy - uy, cx - ux)
    ccw = (a1 - a0) % (2 * math.pi)
    mid = (am - a0) % (2 * math.pi)
    sweep = ccw if mid <= ccw else ccw - 2 * math.pi
    return _arc_beziers(ux, uy, r, a0, sweep)


def _elliptical_arc(p0: tuple, control: tuple, p1: tuple, angle: float, ratio: float) -> list:
    """EllipticalArcTo: an arc of an ellipse from p0 through the control point to p1, its major axis at `angle`, the
    ratio of major to minor axis `ratio`: worked as a circle once the axis is turned flat and squeezed by the ratio."""
    if not math.isfinite(ratio) or abs(ratio) < 1e-9:
        return [("l", *p1)]
    cos, sin = math.cos(angle), math.sin(angle)

    def into(p):
        x, y = p[0] * cos + p[1] * sin, -p[0] * sin + p[1] * cos
        return (x / ratio, y)

    def back(x, y):
        x *= ratio
        return (x * cos - y * sin, x * sin + y * cos)

    segs = _three_point_arc(into(p0), into(control), into(p1))
    out = []
    for seg in segs:
        if seg[0] == "c":
            out.append(("c", *back(seg[1], seg[2]), *back(seg[3], seg[4]), *back(seg[5], seg[6])))
        else:
            out.append(("l", *p1))
    return out


_ARGS = re.compile(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def _args(text: str, name: str) -> list | None:
    m = re.search(name + r"\s*\(([^)]*)\)", text or "", re.IGNORECASE)
    if not m:
        return None
    return [float(v) for v in _ARGS.findall(m.group(1))][:40000]


def _polyline(text: str, width: float, height: float, k: float) -> list:
    """POLYLINE(xType, yType, x1, y1, ...): the points between the row's start and its end (type 0: fractions of the
    width or height; 1: local coordinates)."""
    vals = _args(text, "POLYLINE")
    if not vals or len(vals) < 2:
        return []
    xt, yt = vals[0], vals[1]
    nums = vals[2:]
    out = []
    for i in range(0, len(nums) - 1, 2):
        x = nums[i] * width if xt == 0 else nums[i] * k
        y = nums[i + 1] * height if yt == 0 else nums[i + 1] * k
        out.append((x, y))
    return out


def _nurbs(p0: tuple, p1: tuple, cells, get, text: str, width: float, height: float, k: float) -> list | None:
    """NURBSTo: the curve from p0 to p1 sampled as points. NURBS(knotLast, degree, xType, yType, x1, y1, knot1,
    weight1, ...) gives the inner control points; the knot vector is the first knot (C), each point's knot, the
    second to last knot (A) and then knotLast degree + 1 times; the weights are D, each point's, B."""
    vals = _args(text, "NURBS")
    if not vals or len(vals) < 4:
        return None
    knot_last, degree, xt, yt = vals[0], int(vals[1]), vals[2], vals[3]
    if not 1 <= degree <= 10:
        return None
    pts = [p0]
    knots = [get(cells, "C")]
    weights = [get(cells, "D", 1.0)]
    rest = vals[4:]
    for i in range(0, len(rest) - 3, 4):
        x = rest[i] * width if xt == 0 else rest[i] * k
        y = rest[i + 1] * height if yt == 0 else rest[i + 1] * k
        pts.append((x, y))
        knots.append(rest[i + 2])
        weights.append(rest[i + 3])
    pts.append(p1)
    knots.append(get(cells, "A"))
    weights.append(get(cells, "B", 1.0))
    knots += [knot_last] * degree
    n = len(pts)
    if len(knots) != n + degree or n <= degree:
        return None
    knots.append(knot_last)  # knotLast degree + 1 times: n + degree + 1 knots in all
    if any(knots[i + 1] < knots[i] for i in range(len(knots) - 1)):
        return None
    t0, t1 = knots[degree], knots[n]
    if not t1 > t0:
        return None
    steps = min(16 * (n - degree), 2000)
    out = []
    for j in range(1, steps + 1):
        t = t0 + (t1 - t0) * j / steps
        out.append(_de_boor(t, degree, knots, pts, weights, n))
    out[-1] = p1
    return out


def _de_boor(t: float, p: int, knots: list, pts: list, weights: list, n: int) -> tuple:
    s = p
    while s < n - 1 and t >= knots[s + 1]:
        s += 1
    d = []
    for j in range(p + 1):
        i = s - p + j
        w = weights[i] if weights[i] else 1e-9
        d.append([pts[i][0] * w, pts[i][1] * w, w])
    for r in range(1, p + 1):
        for j in range(p, r - 1, -1):
            i = s - p + j
            den = knots[i + p - r + 1] - knots[i]
            alpha = (t - knots[i]) / den if den else 0.0
            d[j] = [(1 - alpha) * d[j - 1][c] + alpha * d[j][c] for c in range(3)]
    w = d[p][2] if d[p][2] else 1e-9
    return (d[p][0] / w, d[p][1] / w)


# --- drawing -----------------------------------------------------------------------------------------------------

class VsdxPainter(pptx.Painter):
    """officeport.pptx's painter, each page at its own size, with Visio's arrowheads (sized in points, not by the
    line's width)."""

    def slide(self, s) -> dict:
        sizes = self.deck.sizes
        if 0 < s.number <= len(sizes):
            self.deck.width, self.deck.height = sizes[s.number - 1]
        return super().slide(s)

    def background(self, s, ops) -> None:
        ops.append(("R", 0, 0, self.deck.width, self.deck.height, "FFFFFF"))

    def block(self, body, chain: list, bp: dict, width: float, height: float):
        """A text block; one narrower than 18 points (a digit in a small circle) is laid out 18 points wide and moved
        back by its alignment, since officeport's paragraph layout gives no line less room than that (Word's cells)."""
        if width >= 18.0:
            return super().block(body, chain, bp, width, height)
        out = super().block(body, chain, bp, 18.0, height)
        if not out:
            return out
        ppr = body.find(A + "p/" + A + "pPr")
        algn = ppr.get("algn") if ppr is not None else "l"
        dx = (width - 18.0) / 2 if algn == "ctr" else (width - 18.0) if algn == "r" else 0.0
        return [pptx.move_op(op, dx, 0.0) for op in out] if dx else out

    def arrows(self, segments, line, ops) -> None:
        ends = []
        for end in (line.head, line.tail):
            if end and str(end[1]).startswith("v"):
                size = ARROW_SIZES[min(max(int(_num(end[1][1:], 2)), 0), 6)]
                ends.append((end[0], size))
            else:
                ends.append(None)
        if not any(ends):
            super().arrows(segments, line, ops)
            return
        pts = [(sg[-2], sg[-1]) for sg in segments if sg[0] != "z"]
        if len(pts) < 2:
            return
        for found, at, toward in ((ends[0], pts[0], pts[1:]), (ends[1], pts[-1], pts[-2::-1])):
            if not found:
                continue
            kind, length = found
            length = length + max(line.width - 1.0, 0.0) * 2  # heavier lines get larger ends, as Visio's do
            before = next((q for q in toward if math.hypot(q[0] - at[0], q[1] - at[1]) > 1e-6), None)
            if before is None:
                continue
            dx, dy = at[0] - before[0], at[1] - before[1]
            n = math.hypot(dx, dy)
            ux, uy = dx / n, dy / n
            hw = length * 0.5  # a medium end on a 1.5 pt line: 7 points long and as wide in Visio's PDF
            bx, by = at[0] - ux * length, at[1] - uy * length
            px, py = -uy * hw, ux * hw
            color, alpha = line.color, line.alpha
            if kind == "oval":
                r = length * 0.3
                ops.append(("PATH", geometry.ellipse(at[0] - r, at[1] - r, 2 * r, 2 * r), color, None, 0, None, alpha, 1.0, 0, 0))
            elif kind == "diamond":
                ops.append(("PATH", geometry.poly([at, (at[0] - ux * length / 2 + px, at[1] - uy * length / 2 + py),
                                                        (bx, by), (at[0] - ux * length / 2 - px, at[1] - uy * length / 2 - py)]),
                            color, None, 0, None, alpha, 1.0, 0, 0))
            elif kind == "arrow":
                ops.append(("PATH", [("m", bx + px, by + py), ("l", *at), ("l", bx - px, by - py)], None, color,
                            max(line.width, 0.25), None, 1.0, alpha, 0, 0))
            else:
                ops.append(("PATH", geometry.poly([at, (bx + px, by + py), (bx - px, by - py)]), color, None, 0, None,
                            alpha, 1.0, 0, 0))


def layout(path: str | Path, fonts: FontBook | None = None) -> tuple[list, pptx.Painter]:
    deck = VsdxDeck(path)
    painter = VsdxPainter(deck, fonts)
    return painter.pages(), painter

