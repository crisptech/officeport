"""PowerPoint presentations (.pptx, .pptm, .potx, .ppsx) drawn as pages: one slide a page, at the slide size.

From ECMA-376 Part 1 (PresentationML 19, DrawingML 20.1) and [MS-ODRAWXML]: the slide master, layout and slide with
their placeholders' inheritance (position and size, body properties, list styles by level), the master's title,
body and other text styles and the presentation's default text style, the theme (colours through the colour map,
fonts, the fill, line and background style lists), backgrounds, shapes (preset and custom geometry, solid, gradient
and picture fills, lines with dashes and arrowheads), pictures with their cropping, groups with their child
coordinate spaces, text bodies (insets, anchoring, wrap, autofit as saved, vertical text, bullets and automatic
numbers, levels, line and paragraph spacing), tables with their table styles, charts (officeport.chart) and SmartArt
through its saved drawing. Hidden slides are left out, as PowerPoint's own PDF leaves them out.

Text is set by officeport's paragraph layout (layout.Layout.paragraph) and drawn as real text. The result is a list of
pages in officeport.pdf's operations. What a deck needs that isn't drawn yet is counted by name.
"""

from __future__ import annotations

import colorsys
import copy
import io
import math
import posixpath
import re
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

from PIL import Image

from . import chart as charts
from . import geometry, maths, svg, tablestyles
from .errors import OfficeportError
from .fonts import FontBook
from .layout import Layout, LineFrag, move_op, move_path
from .model import Document, Inline, Paragraph, Picture
from .numbering import slide_label
from .package import Package

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
DGM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
DSP = "{http://schemas.microsoft.com/office/drawing/2008/diagram}"
EMU = 12700.0
MAX_SLIDES = 2000
MAX_SHAPES = 20000
REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
SLIDE_PLACE = "slide "  # with its number: where links to a slide land
MAX_DEPTH = 32
CDR = "{http://schemas.openxmlformats.org/drawingml/2006/chartDrawing}"
SYMBOL_FONTS = {"wingdings", "wingdings 2", "wingdings 3", "symbol", "webdings", "marlett"}
TITLES = {"title", "ctrTitle"}
OTHERS = {"dt", "ftr", "sldNum", "hdr"}
# 20.1.10.48 ST_PresetColorVal, the ones decks use
PRESET_COLORS = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF",
                 "yellow": "FFFF00", "gray": "808080", "grey": "808080", "darkGray": "A9A9A9", "lightGray": "D3D3D3",
                 "orange": "FFA500", "purple": "800080", "navy": "000080", "silver": "C0C0C0", "maroon": "800000",
                 "lime": "00FF00", "cyan": "00FFFF", "magenta": "FF00FF", "darkBlue": "00008B", "darkRed": "8B0000",
                 "darkGreen": "006400", "ltGray": "D3D3D3", "dkGray": "A9A9A9"}
DASHES = {"dot": (1, 1), "dash": (4, 3), "lgDash": (8, 3), "dashDot": (4, 3, 1, 3), "lgDashDot": (8, 3, 1, 3),
          "lgDashDotDot": (8, 3, 1, 3, 1, 3), "sysDash": (3, 1), "sysDot": (1, 1), "sysDashDot": (3, 1, 1, 1),
          "sysDashDotDot": (3, 1, 1, 1, 1, 1)}
ALIGN = {"l": "left", "ctr": "center", "r": "right", "just": "both", "dist": "both", "justLow": "both", "thaiDist": "both"}
_SERIF = ("serif", "roman", "times", "garamond", "georgia", "book", "baskerville", "caslon", "cambria", "minion",
          "palatino", "century", "bodoni", "didot", "mincho", "song")
# Families slides often use that Windows doesn't install, with an installed face of about their widths to stand in
# when the family is missing (a narrower stand-in fits more words on a line than the slide's author saw)
# (measured on the tuning decks: Poppins as Verdana 256 -> 386 of 465 lines; Open Sans as Segoe UI, Avenir as Segoe UI
# and Raleway as Verdana were tried and lost lines, so they keep the plain sans stand-in); with the missing family's
# own descent share (descent over ascent plus descent, from its hhea metrics: Poppins 350 / 1400)
WIDE_STAND_INS = (("poppins", "Verdana", 0.25),)
SINGLE = 1.2  # a line at 100 % spacing is this many times the size of its largest text (PowerPoint's PDFs)


def _int(value, default=0) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _local(el) -> str:
    tag = el.tag if isinstance(el.tag, str) else ""
    return tag.rsplit("}", 1)[-1]


A14 = "{http://schemas.microsoft.com/office/drawing/2010/main}"


def _children(el, maths: bool = False):
    """An element's children with markup-compatibility choices resolved: a Fallback is taken where there is one
    (pictures stand in for ink and newer objects, and for equations unless `maths`), else the first Choice."""
    for child in el:
        if child.tag == MC + "AlternateContent":
            pick = child.find(MC + "Fallback")
            if maths:
                pick = next((c for c in child.findall(MC + "Choice") if next(c.iter(A14 + "m"), None) is not None), pick)
            if pick is None:
                pick = child.find(MC + "Choice")
            if pick is not None:
                yield from _children(pick, maths)
        else:
            yield child


# --- colours (20.1.2.3) ------------------------------------------------------------------------------------------

def _lin(c: float) -> float:
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _srgb(c: float) -> float:
    c = min(max(c, 0.0), 1.0)
    return c * 12.92 if c <= 0.0031308 else 1.055 * c ** (1 / 2.4) - 0.055


class Colors:
    """The colour context of a slide: the theme's scheme through the colour map, and the placeholder colour
    (phClr) of a style reference."""

    def __init__(self, scheme: dict, cmap: dict, ph: tuple | None = None):
        self.scheme = scheme
        self.cmap = cmap
        self.ph = ph

    def with_ph(self, ph):
        return Colors(self.scheme, self.cmap, ph)

    def scheme_color(self, name: str) -> str:
        mapped = self.cmap.get(name, name)
        return self.scheme.get(mapped) or self.scheme.get(name) or "000000"

    def of(self, el) -> tuple | None:
        """(RRGGBB, opacity) of a colour element, or None."""
        if el is None:
            return None
        kind = _local(el)
        alpha = 1.0
        if kind == "srgbClr":
            base = (el.get("val") or "000000").upper()
        elif kind == "schemeClr":
            val = el.get("val") or ""
            if val == "phClr":
                if self.ph is None:
                    base = "000000"
                else:
                    base, alpha = self.ph
            else:
                base = self.scheme_color(val)
        elif kind == "sysClr":
            base = el.get("lastClr") or ("FFFFFF" if el.get("val") in ("window", "btnHighlight") else "000000")
        elif kind == "prstClr":
            base = PRESET_COLORS.get(el.get("val") or "", "000000")
        elif kind == "scrgbClr":
            rgb = [_srgb(_int(el.get(k)) / 100000.0) for k in ("r", "g", "b")]
            base = "".join(f"{round(v * 255):02X}" for v in rgb)
        elif kind == "hslClr":
            r, g, b = colorsys.hls_to_rgb(_int(el.get("hue")) / 21600000.0, _int(el.get("lum")) / 100000.0,
                                          _int(el.get("sat")) / 100000.0)
            base = f"{round(r * 255):02X}{round(g * 255):02X}{round(b * 255):02X}"
        else:
            return None
        if len(base) != 6:
            base = "000000"
        try:
            r, g, b = (int(base[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        except ValueError:
            r = g = b = 0.0
        for t in el:
            name = _local(t)
            v = _int(t.get("val"), 100000) / 100000.0
            if name == "alpha":
                alpha = v
            elif name == "alphaMod":
                alpha *= v
            elif name == "alphaOff":
                alpha += v
            elif name in ("lumMod", "lumOff", "satMod", "satOff", "hueMod", "hueOff"):
                h, light, s = colorsys.rgb_to_hls(r, g, b)
                if name == "lumMod":
                    light *= v
                elif name == "lumOff":
                    light += v
                elif name == "satMod":
                    s *= v
                elif name == "satOff":
                    s += v
                elif name == "hueMod":
                    h = (h * v) % 1.0
                else:
                    h = (h + _int(t.get("val")) / 21600000.0) % 1.0
                r, g, b = colorsys.hls_to_rgb(h, min(max(light, 0.0), 1.0), min(max(s, 0.0), 1.0))
            elif name == "tint":
                r, g, b = (_srgb(_lin(c) * v + (1 - v)) for c in (r, g, b))
            elif name == "shade":
                r, g, b = (_srgb(_lin(c) * v) for c in (r, g, b))
            elif name == "comp":
                h, light, s = colorsys.rgb_to_hls(r, g, b)
                r, g, b = colorsys.hls_to_rgb((h + 0.5) % 1.0, light, s)
            elif name == "inv":
                r, g, b = 1 - r, 1 - g, 1 - b
            elif name == "gray":
                r = g = b = 0.299 * r + 0.587 * g + 0.114 * b
        clamp = [min(max(c, 0.0), 1.0) for c in (r, g, b)]
        return "".join(f"{round(c * 255):02X}" for c in clamp), min(max(alpha, 0.0), 1.0)

    def first(self, parent) -> tuple | None:
        """The colour of the first colour element under parent (a solidFill, fontRef, buClr...)."""
        if parent is None:
            return None
        for child in parent:
            found = self.of(child)
            if found is not None:
                return found
        return None


# --- the theme ---------------------------------------------------------------------------------------------------

class Theme:
    def __init__(self, root=None):
        self.scheme = dict(charts.SCHEME)
        self.fonts = {"major": {"latin": "Calibri Light", "ea": "", "cs": ""}, "minor": {"latin": "Calibri", "ea": "", "cs": ""}}
        self.fills: list = []
        self.lines: list = []
        self.bg_fills: list = []
        if root is None:
            return
        elements = root.find(A + "themeElements")
        if elements is None:
            return
        cs = elements.find(A + "clrScheme")
        for child in (cs if cs is not None else []):
            for c in child:
                kind = _local(c)
                if kind == "srgbClr" and c.get("val"):
                    self.scheme[_local(child)] = c.get("val").upper()
                elif kind == "sysClr":
                    self.scheme[_local(child)] = (c.get("lastClr") or ("FFFFFF" if c.get("val") == "window" else "000000")).upper()
        fs = elements.find(A + "fontScheme")
        for which in ("major", "minor"):
            el = fs.find(A + which + "Font") if fs is not None else None
            if el is None:
                continue
            for slot in ("latin", "ea", "cs"):
                f = el.find(A + slot)
                if f is not None:
                    self.fonts[which][slot] = f.get("typeface") or ""
            if not self.fonts[which]["ea"]:
                for f in el.findall(A + "font"):
                    if f.get("script") in ("Hans", "Jpan", "Hang", "Hant") and f.get("typeface"):
                        self.fonts[which].setdefault("ea_" + f.get("script"), f.get("typeface"))
        fmt = elements.find(A + "fmtScheme")
        if fmt is not None:
            for tag, target in (("fillStyleLst", self.fills), ("lnStyleLst", self.lines), ("bgFillStyleLst", self.bg_fills)):
                el = fmt.find(A + tag)
                if el is not None:
                    target.extend(list(el))

    def font(self, name: str) -> str:
        """A typeface as a run names it: +mj-lt, +mn-ea... are the theme's major and minor fonts."""
        if not name or not name.startswith("+"):
            return name
        which = "major" if name[1:3] == "mj" else "minor"
        slot = {"lt": "latin", "ea": "ea", "cs": "cs"}.get(name[4:6], "latin")
        return self.fonts[which].get(slot) or (self.fonts[which]["latin"] if slot == "latin" else "")


# --- fills and lines ---------------------------------------------------------------------------------------------

UNSET = object()


_SHADE = {"darken": -0.4, "darkenLess": -0.2, "lighten": 0.4, "lightenLess": 0.2}


def _shaded(fill, mode):
    """A solid fill made darker or lighter for a preset's shaded part (mode from geometry.SHADES); others as they are."""
    k = _SHADE.get(mode) if isinstance(mode, str) else None
    if k is None or fill[0] != "solid":
        return fill
    rgb = [int(fill[1][i:i + 2], 16) for i in (0, 2, 4)]
    rgb = [round(c * (1 + k)) if k < 0 else round(c + (255 - c) * k) for c in rgb]
    return ("solid", "".join(f"{c:02X}" for c in rgb), *fill[2:])


def fill_of(parent, colors: Colors, rels: dict | None = None):
    """The fill an element sets: None for none, UNSET when it says nothing, else ("solid", rgb, alpha),
    ("grad", [(pos, rgb, alpha)], angle or None for a path, path kind) or
    ("pic", part, crop, alpha, tile, stretch, colour effects (recolor))."""
    if parent is None:
        return UNSET
    for child in parent:
        kind = _local(child)
        if kind == "noFill":
            return None
        if kind == "solidFill":
            c = colors.first(child)
            return ("solid", c[0], c[1]) if c else None
        if kind == "gradFill":
            stops = []
            lst = child.find(A + "gsLst")
            for gs in (lst if lst is not None else []):
                c = colors.first(gs)
                if c:
                    stops.append((_int(gs.get("pos")) / 100000.0, c[0], c[1]))
            if not stops:
                return None
            lin = child.find(A + "lin")
            path = child.find(A + "path")
            if path is not None:
                return ("grad", sorted(stops), None, path.get("path") or "circle")
            return ("grad", sorted(stops), _int(lin.get("ang")) / 60000.0 if lin is not None else 90.0, "lin")
        if kind == "blipFill":
            blip = child.find(A + "blip")
            rid = blip.get(R + "embed") if blip is not None else None
            part = (rels or {}).get(rid, ("", None))[1] if rid else None
            alpha = 1.0
            if blip is not None:
                amf = blip.find(A + "alphaModFix")
                if amf is not None:
                    alpha = _int(amf.get("amt"), 100000) / 100000.0
            return ("pic", part, _crop(child), alpha, child.find(A + "tile") is not None, _stretch(child),
                    recolor(blip, colors))
        if kind == "pattFill":
            fg = colors.first(child.find(A + "fgClr")) or ("000000", 1.0)
            bg = colors.first(child.find(A + "bgClr")) or ("FFFFFF", 1.0)
            mix = "".join(f"{(int(fg[0][i:i + 2], 16) + 2 * int(bg[0][i:i + 2], 16)) // 3:02X}" for i in (0, 2, 4))
            return ("solid", mix, bg[1])
        if kind == "grpFill":
            return ("group",)
    return UNSET


def recolor(blip, colors: Colors) -> tuple:
    """A picture's colour effects in document order (20.1.8: grayscl, biLevel, duotone, lum), as the hashable tuple
    pdf.PdfOut.image applies to the picture, or () for none: ("gray",), ("bilevel", threshold 0-1),
    ("duotone", dark RRGGBB, light RRGGBB), ("lum", brightness -1-1, contrast -1-1)."""
    if blip is None:
        return ()
    out: list = []
    for e in blip:
        name = _local(e)
        if name == "grayscl":
            out.append(("gray",))
        elif name == "biLevel":
            out.append(("bilevel", _int(e.get("thresh"), 50000) / 100000.0))
        elif name == "duotone":
            pair = [c for c in (colors.of(child) for child in e) if c is not None]
            if len(pair) >= 2:
                out.append(("duotone", pair[0][0], pair[1][0]))
        elif name == "lum":
            bright, contrast = _int(e.get("bright")) / 100000.0, _int(e.get("contrast")) / 100000.0
            if bright or contrast:
                out.append(("lum", min(max(bright, -1.0), 1.0), min(max(contrast, -1.0), 1.0)))
    return tuple(out)


def _stretch(blip_fill) -> tuple:
    """The rectangle a stretched picture fills, as insets of the box (20.1.8.30 fillRect; negative grows it)."""
    rect = blip_fill.find(A + "stretch/" + A + "fillRect") if blip_fill is not None else None
    if rect is None:
        return (0.0, 0.0, 0.0, 0.0)
    return tuple(_int(rect.get(k)) / 100000.0 for k in ("l", "t", "r", "b"))


def _crop(blip_fill) -> tuple:
    rect = blip_fill.find(A + "srcRect") if blip_fill is not None else None
    if rect is None:
        return (0.0, 0.0, 0.0, 0.0)
    return tuple(_int(rect.get(k)) / 100000.0 for k in ("l", "t", "r", "b"))


class Line:
    __slots__ = ("alpha", "cap", "color", "dash", "head", "tail", "width")

    def __init__(self):
        self.color = None
        self.alpha = 1.0
        self.width = 0.75
        self.dash = None
        self.head = None
        self.tail = None
        self.cap = 0


def line_merge(line: Line, ln, colors: Colors) -> None:
    """A line's properties (20.1.2.2.24) laid over what it has."""
    if ln is None:
        return
    if ln.get("w") is not None:
        line.width = min(max(_int(ln.get("w")) / EMU, 0.0), 200.0)
    if ln.get("cap") is not None:
        line.cap = {"rnd": 1, "sq": 2}.get(ln.get("cap"), 0)
    for child in ln:
        kind = _local(child)
        if kind == "noFill":
            line.color = None
        elif kind == "solidFill":
            c = colors.first(child)
            line.color, line.alpha = (c if c else (None, 1.0))
        elif kind == "gradFill":
            gs = next(child.iter(A + "gs"), None)
            c = colors.first(gs) if gs is not None else None
            line.color, line.alpha = (c if c else (None, 1.0))
        elif kind == "prstDash":
            line.dash = DASHES.get(child.get("val") or "")
        elif kind == "custDash":
            # dash and space lengths in thousandths of a percent of the line width (20.1.8.21)
            vals = tuple(min(max(_int(ds.get(a)) / 100000.0, 0.0), 100.0)
                         for ds in child.findall(A + "ds")[:8] for a in ("d", "sp"))
            line.dash = vals if vals and sum(vals) > 0 else None
        elif kind == "headEnd":
            line.head = (child.get("type") or "none", child.get("w") or "med", child.get("len") or "med")
        elif kind == "tailEnd":
            line.tail = (child.get("type") or "none", child.get("w") or "med", child.get("len") or "med")


# --- text properties ---------------------------------------------------------------------------------------------

def _spacing(el) -> tuple | None:
    if el is None:
        return None
    pct, pts = el.find(A + "spcPct"), el.find(A + "spcPts")
    if pct is not None:
        return ("pct", _int(pct.get("val"), 100000) / 100000.0)
    if pts is not None:
        return ("pts", _int(pts.get("val")) / 100.0)
    return None


def para_props(ppr, colors: Colors, out: dict) -> None:
    """A:pPr / a:lvlNpPr laid over `out`: paragraph properties and, under "run", the level's default run."""
    if ppr is None:
        return
    for key in ("marL", "indent"):
        if ppr.get(key) is not None:
            out[key] = _int(ppr.get(key)) / EMU
    if ppr.get("algn"):
        out["algn"] = ppr.get("algn")
    if ppr.get("defTabSz"):
        out["defTab"] = _int(ppr.get("defTabSz"), 914400) / EMU
    if ppr.get("rtl") is not None:
        out["rtl"] = ppr.get("rtl") in ("1", "true")
    if ppr.get("fontAlgn"):
        out["fontAlgn"] = ppr.get("fontAlgn")
    for child in ppr:
        kind = _local(child)
        if kind == "lnSpc":
            v = _spacing(child)
            if v:
                out["lnSpc"] = v
        elif kind in ("spcBef", "spcAft"):
            v = _spacing(child)
            if v:
                out[kind] = v
        elif kind == "buNone":
            out["bullet"] = None
        elif kind == "buChar":
            out["bullet"] = ("char", child.get("char") or "\u2022")
        elif kind == "buAutoNum":
            out["bullet"] = ("num", child.get("type") or "arabicPeriod", _int(child.get("startAt"), 1))
        elif kind == "buBlip":
            out["bullet"] = ("pic", child)
        elif kind == "buFont":
            out["buFont"] = child.get("typeface") or ""
        elif kind == "buFontTx":
            out.pop("buFont", None)
        elif kind == "buClr":
            c = colors.first(child)
            if c:
                out["buClr"] = c[0]
        elif kind == "buClrTx":
            out.pop("buClr", None)
        elif kind == "buSzPct":
            out["buSz"] = ("pct", _int(child.get("val"), 100000) / 100000.0)
        elif kind == "buSzPts":
            out["buSz"] = ("pts", _int(child.get("val")) / 100.0)
        elif kind == "buSzTx":
            out.pop("buSz", None)
        elif kind == "tabLst":
            tabs = []
            for tab in child.findall(A + "tab"):
                tabs.append((_int(tab.get("pos")) / EMU, {"ctr": "center", "r": "right", "dec": "decimal"}.get(tab.get("algn"), "left"),
                             "none"))
            out["tabs"] = tabs
        elif kind == "defRPr":
            run = dict(out.get("run", {}))
            run_props(child, colors, run)
            out["run"] = run


def run_props(rpr, colors: Colors, out: dict) -> None:
    """A:rPr, a:defRPr or a:endParaRPr laid over `out`."""
    if rpr is None:
        return
    if rpr.get("sz") is not None:
        out["sz"] = min(max(_int(rpr.get("sz"), 1800) / 100.0, 0.5), 4000.0)
    for key in ("b", "i"):
        if rpr.get(key) is not None:
            out[key] = rpr.get(key) in ("1", "true")
    if rpr.get("u") is not None:
        out["u"] = rpr.get("u") != "none"
    if rpr.get("strike") is not None:
        out["strike"] = rpr.get("strike") != "noStrike"
    if rpr.get("cap") is not None:
        out["cap"] = rpr.get("cap")
    if rpr.get("spc") is not None:
        out["spc"] = _int(rpr.get("spc")) / 100.0
    if rpr.get("baseline") is not None:
        out["baseline"] = _int(rpr.get("baseline")) / 1000.0
    if rpr.get("kern") is not None:
        out["kern"] = _int(rpr.get("kern")) / 100.0
    for child in rpr:
        kind = _local(child)
        if kind in ("latin", "ea", "cs", "sym"):
            if child.get("typeface") is not None:
                out[kind] = child.get("typeface")
        elif kind == "solidFill":
            c = colors.first(child)
            out["color"] = c[0] if c else None
        elif kind == "gradFill":
            gs = next(child.iter(A + "gs"), None)
            c = colors.first(gs) if gs is not None else None
            if c:
                out["color"] = c[0]
        elif kind == "noFill":
            out["color"] = "none"
        elif kind == "hlinkClick" and child.get(R + "id"):
            # a link is drawn in the theme's hyperlink colour over the run's own, unless it says to keep the text's
            # ([MS-ODRAWXML] 2.3.2 hlinkClr val="tx")
            out["link"] = "tx" if any(e.tag.endswith("}hlinkClr") and e.get("val") == "tx" for e in child.iter()) else True
            out["click"] = child
        elif kind == "hlinkClick":
            out["click"] = child


def click(rels: dict, target: str, slides: dict | None = None) -> ET.Element | None:
    """A link for a slide part another format's reader makes (a:hlinkClick, its look the text's own): to an address, or
    with "#name" to the slide `slides` gives for it (name -> part). Its relationship goes into the part's `rels`."""
    action = None
    if target.startswith("#"):
        target = (slides or {}).get(target[1:])
        action, kind = "ppaction://hlinksldjump", "slide"
    else:
        kind = "hyperlink"
    if not target:
        return None
    found = (REL_BASE + kind, target)
    rid = next((k for k, v in rels.items() if v == found), None)
    if rid is None:
        rid = f"rLink{len(rels)}"
        rels[rid] = found
    el = ET.Element(A + "hlinkClick", {R + "id": rid})
    if action:
        el.set("action", action)
    ext = ET.SubElement(ET.SubElement(el, A + "extLst"), A + "ext", {"uri": "{A12FA001-AC4F-418D-AE19-62706E023703}"})
    ET.SubElement(ext, "{http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor}hlinkClr", {"val": "tx"})
    return el


def levels(style, colors: Colors) -> list | None:
    """A list style (a:lstStyle, a txStyles entry, defaultTextStyle): nine levels of properties, None when empty."""
    if style is None or len(style) == 0:
        return None
    out: list = [{} for _ in range(9)]
    base = style.find(A + "defPPr")
    for k in range(9):
        if base is not None:
            para_props(base, colors, out[k])
        para_props(style.find(A + f"lvl{k + 1}pPr"), colors, out[k])
    return out


def body_props(body_pr, out: dict) -> None:
    if body_pr is None:
        return
    for key in ("lIns", "tIns", "rIns", "bIns"):
        if body_pr.get(key) is not None:
            out[key] = _int(body_pr.get(key)) / EMU
    for key in ("anchor", "wrap", "vert", "anchorCtr", "numCol", "rot", "upright"):
        if body_pr.get(key) is not None:
            out[key] = body_pr.get(key)
    if body_pr.get("spcCol") is not None:
        out["spcCol"] = _int(body_pr.get("spcCol")) / EMU
    for child in body_pr:
        kind = _local(child)
        if kind == "normAutofit":
            out["autofit"] = ("norm", _int(child.get("fontScale"), 100000) / 100000.0,
                              _int(child.get("lnSpcReduction"), 0) / 100000.0)
        elif kind in ("spAutoFit", "noAutofit"):
            out["autofit"] = (kind,)


# --- shapes ------------------------------------------------------------------------------------------------------

class Box:
    """Where a shape goes on the slide (points), after its groups: x, y, w, h, rotation (degrees clockwise), flips."""

    __slots__ = ("flip_h", "flip_v", "h", "rot", "w", "x", "y")

    def __init__(self, x, y, w, h, rot=0.0, flip_h=False, flip_v=False):
        self.x, self.y, self.w, self.h = x, y, w, h
        self.rot, self.flip_h, self.flip_v = rot, flip_h, flip_v


def adjustments(geom) -> dict:
    """The adjust values of an a:prstGeom."""
    out = {}
    values = geom.find(A + "avLst") if geom is not None else None
    for gd in (values if values is not None else []):
        fm = (gd.get("fmla") or "").split()
        if len(fm) == 2 and fm[0] == "val":
            out[gd.get("name") or ""] = _int(fm[1])
    return out


def _xfrm(sp_pr):
    if sp_pr is None:
        return None
    x = sp_pr.find(A + "xfrm")
    return x


def _matrix(box: Box, flips: bool = True) -> tuple | None:
    """The transform that turns and flips a shape's drawing about its centre, top-down: (a, b, c, d, e, f)."""
    rot = box.rot % 360
    fh = box.flip_h and flips
    fv = box.flip_v and flips
    if not rot and not fh and not fv:
        return None
    t = math.radians(rot)
    cos, sin = math.cos(t), math.sin(t)
    sx, sy = (-1 if fh else 1), (-1 if fv else 1)
    a, b, c, d = cos * sx, sin * sx, -sin * sy, cos * sy
    cx, cy = box.x + box.w / 2, box.y + box.h / 2
    return (a, b, c, d, cx - a * cx - c * cy, cy - b * cx - d * cy)


class Slide:
    """One slide with its layout and master: parts, relationships, colours and inherited placeholders."""

    def __init__(self, deck, part: str, number: int):
        self.deck = deck
        self.part = part
        self.number = number
        self.root = deck.xml(part)
        self.rels = deck.rels(part)
        layout = next((t for k, (ty, t) in self.rels.items() if ty.endswith("/slideLayout")), None)
        self.layout = layout
        self.layout_root = deck.xml(layout) if layout else None
        self.layout_rels = deck.rels(layout) if layout else {}
        master = next((t for k, (ty, t) in self.layout_rels.items() if ty.endswith("/slideMaster")), None)
        self.master = master
        self.master_root = deck.xml(master) if master else None
        self.master_rels = deck.rels(master) if master else {}
        theme_part = next((t for k, (ty, t) in self.master_rels.items() if ty.endswith("/theme")), None)
        self.theme = deck.theme(theme_part)
        cmap = dict(self.master_root.find(P + "clrMap").attrib) if self.master_root is not None and \
            self.master_root.find(P + "clrMap") is not None else {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
        for root in (self.layout_root, self.root):
            ovr = root.find(P + "clrMapOvr") if root is not None else None
            if ovr is not None and ovr.find(A + "overrideClrMapping") is not None:
                cmap = dict(ovr.find(A + "overrideClrMapping").attrib)
        self.colors = Colors(self.theme.scheme, cmap)
        tx = self.master_root.find(P + "txStyles") if self.master_root is not None else None
        self.styles = {}
        for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
            self.styles[key] = levels(tx.find(P + tag), self.colors) if tx is not None else None
        self.bullets: dict = {}  # which part each a:buBlip's picture is, by the element: its relationships are its own part's
        for name in (part, layout, master):
            if name:
                self.bullets.update(deck.bullet_pictures(name))
        self.layout_ph = self._placeholders(self.layout_root)
        self.master_ph = self._placeholders(self.master_root)

    def _placeholders(self, root) -> list:
        out = []
        tree = root.find(P + "cSld/" + P + "spTree") if root is not None else None
        if tree is None:
            return out
        for sp in tree.iter():
            if _local(sp) not in ("sp", "pic", "graphicFrame"):
                continue
            ph = sp.find("./*/" + P + "nvPr/" + P + "ph")
            if ph is not None:
                out.append((ph.get("type") or "obj", ph.get("idx"), sp))
        return out

    def inherited(self, ph) -> list:
        """The layout's and the master's placeholder a slide's placeholder takes after (lowest first)."""
        kind, idx = ph.get("type") or "obj", ph.get("idx")
        found = []
        lay = None
        for k, i, sp in self.layout_ph:
            if idx is not None and i == idx:
                lay = sp
                break
        if lay is None:
            for k, i, sp in self.layout_ph:
                if k == kind or (kind in ("obj", "body") and k in ("obj", "body") and idx is None):
                    lay = sp
                    break
        master_kind = {"ctrTitle": "title", "subTitle": "body", "obj": "body", "chart": "body", "tbl": "body",
                       "clipArt": "body", "dgm": "body", "media": "body", "pic": "body"}.get(kind, kind)
        if lay is not None:
            lph = lay.find("./*/" + P + "nvPr/" + P + "ph")
            lk = (lph.get("type") or "obj") if lph is not None else kind
            master_kind = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}.get(lk, lk)
        mas = None
        for k, i, sp in self.master_ph:
            if k == master_kind:
                mas = sp
                break
        if mas is not None:
            found.append(mas)
        if lay is not None:
            found.append(lay)
        return found


class Deck:
    def __init__(self, path: str | Path):
        self.pkg = Package(path)
        self.cache: dict = {}
        self.themes: dict = {}
        self.unsupported: Counter = Counter()
        main = next((t for _k, (ty, t) in self.pkg.rels("").items() if ty.endswith("/officeDocument")), None)
        main = main or "ppt/presentation.xml"
        if not self.pkg.has(main):
            raise OfficeportError("Not a PowerPoint presentation (no presentation part)")
        self.main = main
        self.pres = self.xml(main)
        if self.pres.tag != P + "presentation":
            raise OfficeportError("Not a PowerPoint presentation")
        size = self.pres.find(P + "sldSz")
        self.width = min(max(_int(size.get("cx"), 9144000) / EMU, 72.0), 14400.0) if size is not None else 720.0
        self.height = min(max(_int(size.get("cy"), 6858000) / EMU, 72.0), 14400.0) if size is not None else 540.0
        rels = self.rels(main)
        self.slides = []
        lst = self.pres.find(P + "sldIdLst")
        for sid in (lst if lst is not None else [])[:MAX_SLIDES]:
            found = rels.get(sid.get(R + "id") or "")
            if found and self.pkg.has(found[1]):
                self.slides.append(found[1])
        self.default_style_el = self.pres.find(P + "defaultTextStyle")
        self.table_styles = {}
        ts = next((t for _k, (ty, t) in rels.items() if ty.endswith("/tableStyles")), None)
        if ts and self.pkg.has(ts):
            for st in self.xml(ts).findall(A + "tblStyle"):
                self.table_styles[(st.get("styleId") or "").strip().upper()] = st

    def xml(self, part: str):
        found = self.cache.get(("x", part))
        if found is None:
            found = self.cache[("x", part)] = self.pkg.xml(part)
        return found

    def rels(self, part: str) -> dict:
        found = self.cache.get(("r", part))
        if found is None:
            found = self.cache[("r", part)] = self.pkg.rels(part) if part else {}
        return found

    def addresses(self, part: str) -> dict:
        """Where a part's hyperlinks point: relationship id -> address."""
        found = self.cache.get(("h", part))
        if found is None:
            found = {rid: t for rid, (ty, t) in self.rels(part).items() if ty == REL_BASE + "hyperlink"}
            if part and not found and hasattr(self.pkg, "hyperlinks"):
                found = self.pkg.hyperlinks(part)
            self.cache[("h", part)] = found
        return found

    def bullet_pictures(self, part: str) -> dict:
        """The picture part each a:buBlip of a part shows, by the element."""
        found = self.cache.get(("b", part))
        if found is None:
            rels, found = self.rels(part), {}
            for el in self.xml(part).iter(A + "buBlip"):
                blip = el.find(A + "blip")
                to = rels.get(blip.get(R + "embed") or "") if blip is not None else None
                if to:
                    found[el] = to[1]
            self.cache[("b", part)] = found
        return found

    def picture_size(self, part: str) -> tuple | None:
        """A picture's width and height in its own units, None when it can't be read."""
        if ("s", part) not in self.cache:
            try:
                with Image.open(io.BytesIO(self.pkg.read(part))) as im:
                    size = im.size if im.width > 0 and im.height > 0 else None
            except Exception:  # noqa: BLE001 - not a picture Pillow reads: a bullet is drawn as a dot
                size = None
            self.cache[("s", part)] = size
        return self.cache[("s", part)]

    def theme(self, part: str | None) -> Theme:
        if part not in self.themes:
            try:
                self.themes[part] = Theme(self.xml(part) if part and self.pkg.has(part) else None)
            except OfficeportError:
                self.themes[part] = Theme(None)
        return self.themes[part]


# --- drawing -------------------------------------------------------------------------------------------------------

class Painter:
    """Draws the slides of a deck into page operations."""

    def __init__(self, deck: Deck, fonts: FontBook | None = None):
        self.deck = deck
        self.doc = Document()
        self.doc.compat = 14  # no squeezed spaces in justified lines: that is Word's
        self.engine = Layout(self.doc, fonts or FontBook())
        self.keep: list = []  # run property dicts stay alive: the layout caches formats by their id
        self.heavy: dict = {}
        self.standin: dict = {}  # typeface -> its own descent share when it isn't installed and that is known
        self.unsupported = deck.unsupported
        self.doc.unsupported = self.unsupported
        self.engine.unsupported = self.unsupported
        self.shapes = 0
        self.part = ""  # the part being drawn: its hyperlinks' ids are looked up there

    # --- slides ------------------------------------------------------------------------------------------------

    def pages(self) -> list:
        out = []
        number = 0
        for part in self.deck.slides:
            number += 1
            slide = Slide(self.deck, part, number)
            if slide.root.get("show") in ("0", "false"):
                continue  # hidden slides are not printed
            out.append(self.slide(slide))
        return out

    def slide(self, s: Slide) -> dict:
        ops: list = []
        self.s = s
        self.part = s.part
        self.background(s, ops)
        show_master = s.root.get("showMasterSp") not in ("0", "false")
        if show_master and s.layout_root is not None and s.layout_root.get("showMasterSp") not in ("0", "false") \
                and s.master_root is not None:
            self.part = s.master
            self.tree(s.master_root, s.master_rels, ops, "master")
        if show_master and s.layout_root is not None:
            self.part = s.layout
            self.tree(s.layout_root, s.layout_rels, ops, "layout")
        self.part = s.part
        self.tree(s.root, s.rels, ops, "slide")
        ops.append(("N", 0.0, 0.0, f"{SLIDE_PLACE}{s.number}"))  # where links to this slide land
        return {"width": self.deck.width, "height": self.deck.height, "ops": ops}

    def link(self, click) -> str | None:
        """Where a link (a:hlinkClick, 21.1.2.3.5) goes: an address, or a slide of this presentation as "#name". None for
        the actions that run something or need the slide show (a sound, a film, a macro, the last slide seen)."""
        rid, action = click.get(R + "id") or "", (click.get("action") or "").strip()
        verb, _, rest = action.lower().partition("?")
        if verb == "ppaction://hlinksldjump":
            found = self.deck.rels(self.part).get(rid)
            slides = self.deck.slides
            return f"#{SLIDE_PLACE}{slides.index(found[1]) + 1}" if found and found[1] in slides else None
        if verb == "ppaction://hlinkshowjump":
            count = len(self.deck.slides)
            to = {"nextslide": self.s.number + 1, "previousslide": self.s.number - 1, "firstslide": 1,
                  "lastslide": count}.get(rest.removeprefix("jump="), 0)
            return f"#{SLIDE_PLACE}{to}" if 0 < to <= count else None
        if verb.startswith("ppaction://") and verb not in ("ppaction://hlinkfile", "ppaction://hlinkpres"):
            return None
        return self.deck.addresses(self.part).get(rid) or None

    def shape_link(self, el, nv, ops, mapping, ph) -> None:
        """The place a linked shape or picture takes, under the links of its own text."""
        click = nv.find(A + "hlinkClick") if nv is not None else None
        target = self.link(click) if click is not None else None
        box = self.box_of(el, mapping, self.s.inherited(ph) if ph is not None else []) if target else None
        if box is None:
            return
        m = _matrix(box)
        if m:
            ops.append(("X+", *m))
        ops.append(("U", box.x, box.y, box.w, box.h, target))
        if m:
            ops.append(("X-",))

    def background(self, s: Slide, ops: list) -> None:
        for root, rels in ((s.root, s.rels), (s.layout_root, s.layout_rels), (s.master_root, s.master_rels)):
            bg = root.find(P + "cSld/" + P + "bg") if root is not None else None
            if bg is None:
                continue
            fill = UNSET
            pr = bg.find(P + "bgPr")
            if pr is not None:
                fill = fill_of(pr, s.colors, rels)
            ref = bg.find(P + "bgRef")
            if ref is not None:
                fill = self.style_fill(ref, s, bg=True)
            if fill is UNSET:
                continue
            ops.append(("R", 0, 0, self.deck.width, self.deck.height, "FFFFFF"))  # under a picture or no fill: paper
            if fill is None:
                return
            self.paint_fill(fill, [("m", 0, 0), ("l", self.deck.width, 0), ("l", self.deck.width, self.deck.height),
                                   ("l", 0, self.deck.height), ("z",)], Box(0, 0, self.deck.width, self.deck.height), ops)
            return
        ops.append(("R", 0, 0, self.deck.width, self.deck.height, "FFFFFF"))

    def style_fill(self, ref, s: Slide, bg: bool = False):
        idx = _int(ref.get("idx"))
        c = s.colors.first(ref)
        colors = s.colors.with_ph(c)
        if idx >= 1001:
            lst, k = s.theme.bg_fills, idx - 1001
        elif idx >= 1:
            lst, k = s.theme.fills, idx - 1
        else:
            return None
        if k >= len(lst):
            return ("solid", c[0], c[1]) if c else None
        holder = [lst[k]]
        return fill_of(holder, colors, s.master_rels)

    # --- shape trees -------------------------------------------------------------------------------------------

    def tree(self, root, rels: dict, ops: list, where: str) -> None:
        tree = root.find(P + "cSld/" + P + "spTree")
        if tree is None:
            return
        self.children(tree, rels, ops, where, None, 0)

    def children(self, group, rels, ops, where, mapping, depth) -> None:
        if depth > MAX_DEPTH:
            self.unsupported["groups nested too deep"] += 1
            return
        for el in _children(group, maths=True):
            kind = _local(el)
            if kind not in ("sp", "pic", "grpSp", "graphicFrame", "cxnSp", "contentPart"):
                continue
            self.shapes += 1
            if self.shapes > MAX_SHAPES:
                raise OfficeportError("The presentation has too many shapes")
            nv = el.find("./*/" + P + "cNvPr")
            if nv is None:
                nv = el.find("./*/" + DSP + "cNvPr")
            if nv is not None and nv.get("hidden") in ("1", "true"):
                continue
            ph = el.find("./*/" + P + "nvPr/" + P + "ph")
            if ph is not None and where != "slide":
                continue  # the master's and the layout's placeholders are prompts, not drawn
            try:
                self.shape_link(el, nv, ops, mapping, ph)
                if kind == "grpSp":
                    self.group(el, rels, ops, where, mapping, depth)
                elif kind in ("sp", "cxnSp"):
                    self.shape(el, rels, ops, mapping, ph)
                elif kind == "pic":
                    self.picture(el, rels, ops, mapping, ph)
                elif kind == "graphicFrame":
                    self.frame(el, rels, ops, mapping, ph)
                else:
                    self.unsupported["ink (content parts)"] += 1
            except (ArithmeticError, ValueError, TypeError, IndexError, KeyError, AttributeError):
                self.unsupported["shapes that could not be drawn"] += 1

    def box_of(self, el, mapping, inherited=()) -> Box | None:
        sp_pr = el.find(P + "spPr")
        if sp_pr is None:
            sp_pr = el.find(P + "grpSpPr")
        if sp_pr is None:
            sp_pr = el.find(DSP + "spPr")
        x = _xfrm(sp_pr)
        if x is None and el.find(P + "xfrm") is not None:
            x = el.find(P + "xfrm")
        if x is None or x.find(A + "off") is None:
            for other in reversed(inherited):
                ox = _xfrm(other.find(P + "spPr"))
                if ox is not None and ox.find(A + "off") is not None:
                    x = ox
                    break
        if x is None or x.find(A + "off") is None or x.find(A + "ext") is None:
            return None
        off, ext = x.find(A + "off"), x.find(A + "ext")
        bx, by = _int(off.get("x")) / EMU, _int(off.get("y")) / EMU
        bw, bh = max(_int(ext.get("cx")) / EMU, 0.0), max(_int(ext.get("cy")) / EMU, 0.0)
        rot = _int(x.get("rot")) / 60000.0
        fh, fv = x.get("flipH") in ("1", "true"), x.get("flipV") in ("1", "true")
        if mapping is not None:
            sx, sy, dx, dy, _grot, gfh, gfv = mapping
            bx, by, bw, bh = bx * sx + dx, by * sy + dy, bw * sx, bh * sy
            fh, fv = fh != gfh, fv != gfv
        return Box(bx, by, bw, bh, rot, fh, fv)

    def group(self, el, rels, ops, where, mapping, depth) -> None:
        gp = el.find(P + "grpSpPr")
        x = _xfrm(gp)
        box = self.box_of(el, mapping)
        if x is None or box is None:
            self.children(el, rels, ops, where, mapping, depth + 1)
            return
        ch_off, ch_ext = x.find(A + "chOff"), x.find(A + "chExt")
        cx, cy = (_int(ch_off.get("x")) / EMU, _int(ch_off.get("y")) / EMU) if ch_off is not None else (box.x, box.y)
        cw, chh = (_int(ch_ext.get("cx")) / EMU, _int(ch_ext.get("cy")) / EMU) if ch_ext is not None else (box.w, box.h)
        sx = box.w / cw if cw else 1.0
        sy = box.h / chh if chh else 1.0
        inner = (sx, sy, box.x - cx * sx, box.y - cy * sy, 0.0, False, False)
        m = _matrix(box)
        if m:
            ops.append(("X+", *m))
        sub: list = []
        saved = getattr(self, "group_fill", None)
        self.group_fill = fill_of(gp, self.s.colors, rels)
        self.children(el, rels, sub, where, inner, depth + 1)
        self.group_fill = saved
        ops.extend(sub)
        if m:
            ops.append(("X-",))

    def shape(self, el, rels, ops, mapping, ph, dsp: bool = False) -> None:
        s = self.s
        ns = DSP if dsp else P
        inherited = s.inherited(ph) if ph is not None else []
        box = self.box_of(el, mapping, inherited)
        if box is None:
            return
        sp_pr = el.find(ns + "spPr")
        fill, line, ref_style = self.look(el, rels, inherited, dsp)
        geom_paths, text_rect = self.geometry(sp_pr, box, inherited)
        m = _matrix(box)
        if m:
            ops.append(("X+", *m))
        self.effects(sp_pr, ref_style, geom_paths, box, fill, ops)
        for segments, filled, stroked in geom_paths:
            moved = move_path(segments, box.x, box.y)
            if filled and fill is not None and fill is not UNSET:
                self.paint_fill(_shaded(fill, filled), moved, box, ops)
            if stroked and line.color is not None and line.width > 0:
                ops.append(("PATH", moved, None, line.color, max(line.width, 0.25), _dash(line), 1.0, line.alpha, line.cap, 0))
                self.arrows(moved, line, ops)
        if m:
            ops.append(("X-",))
        body = el.find(ns + "txBody")
        if body is not None:
            tx = el.find(DSP + "txXfrm") if dsp else None
            tbox = box
            if tx is not None:
                tb = self.box_of_xfrm(tx, mapping)
                if tb is not None:
                    tbox = tb
                    text_rect = (0.0, 0.0, tb.w, tb.h)
            self.text(body, tbox, text_rect, ph, inherited, ref_style, ops)

    def look(self, el, rels, inherited, dsp: bool = False) -> tuple:
        """A shape's fill, line (a Line, color None when it has none) and the style element its theme references
        come from: its own properties over its placeholders', over its style's theme references."""
        s = self.s
        ns = DSP if dsp else P
        sp_pr = el.find(ns + "spPr")
        style = el.find(ns + "style")
        fill = fill_of(sp_pr, s.colors, rels)
        for other in reversed(inherited):
            if fill is not UNSET:
                break
            fill = fill_of(other.find(P + "spPr"), s.colors, s.layout_rels)
        if fill is UNSET:
            ref_style = style
            if ref_style is None:
                ref_style = next((o.find(P + "style") for o in reversed(inherited) if o.find(P + "style") is not None), None)
            ref = ref_style.find(A + "fillRef") if ref_style is not None else None
            fill = self.style_fill(ref, s) if ref is not None else None
        if fill is not None and fill is not UNSET and fill[0] == "group":
            fill = getattr(self, "group_fill", None)
            fill = None if fill is UNSET else fill
        line = Line()
        line_on = False
        ref_style = style if style is not None else next(
            (o.find(P + "style") for o in reversed(inherited) if o.find(P + "style") is not None), None)
        ln_ref = ref_style.find(A + "lnRef") if ref_style is not None else None
        if ln_ref is not None and _int(ln_ref.get("idx")) >= 1:
            k = _int(ln_ref.get("idx")) - 1
            c = s.colors.first(ln_ref)
            if k < len(s.theme.lines):
                line.color, line.alpha = c if c else (None, 1.0)
                line_merge(line, s.theme.lines[k], s.colors.with_ph(c))
                line_on = True
        for other in inherited:
            ln = other.find(P + "spPr/" + A + "ln")
            if ln is not None:
                line_merge(line, ln, s.colors)
                line_on = True
        ln = sp_pr.find(A + "ln") if sp_pr is not None else None
        if ln is not None:
            line_merge(line, ln, s.colors)
            line_on = True
        if not line_on:
            line.color = None
        return fill, line, ref_style

    def box_of_xfrm(self, x, mapping) -> Box | None:
        off, ext = x.find(A + "off"), x.find(A + "ext")
        if off is None or ext is None:
            return None
        bx, by = _int(off.get("x")) / EMU, _int(off.get("y")) / EMU
        bw, bh = _int(ext.get("cx")) / EMU, _int(ext.get("cy")) / EMU
        if mapping is not None:
            sx, sy, dx, dy = mapping[:4]
            bx, by, bw, bh = bx * sx + dx, by * sy + dy, bw * sx, bh * sy
        return Box(bx, by, bw, bh, _int(x.get("rot")) / 60000.0)

    def geometry(self, sp_pr, box: Box, inherited=()) -> tuple:
        geom = sp_pr.find(A + "prstGeom") if sp_pr is not None else None
        cust = sp_pr.find(A + "custGeom") if sp_pr is not None else None
        if geom is None and cust is None:
            for other in reversed(inherited):
                o = other.find(P + "spPr")
                if o is not None and (o.find(A + "prstGeom") is not None or o.find(A + "custGeom") is not None):
                    geom, cust = o.find(A + "prstGeom"), o.find(A + "custGeom")
                    break
        full = (0.0, 0.0, box.w, box.h)
        if cust is not None:
            paths = geometry.custom(cust, box.w, box.h, A)
            return paths, full
        name = geom.get("prst") if geom is not None else "rect"
        found = geometry.preset(name or "rect", box.w, box.h, adjustments(geom))
        if found is None:
            self.unsupported[f"preset shapes drawn as a box ({name})"] += 1
            found = geometry.preset("rect", box.w, box.h, {})
        return found

    def effects(self, sp_pr, style, paths, box: Box, fill, ops) -> None:
        """An outer shadow (20.1.8.49) as the shape's outline in the shadow's colour, offset; blur not drawn."""
        if sp_pr is not None and (sp_pr.find(A + "scene3d") is not None or sp_pr.find(A + "sp3d") is not None):
            self.unsupported["3-D effects (drawn flat)"] += 1
        lst = sp_pr.find(A + "effectLst") if sp_pr is not None else None
        if lst is None:
            return
        for child in lst:
            name = {"glow": "glow", "softEdge": "soft edges", "reflection": "reflections", "innerShdw": "inner shadows",
                    "prstShdw": "preset shadows", "blur": "blur"}.get(_local(child))
            if name:
                self.unsupported[f"{name} (not drawn)"] += 1
        shadow = lst.find(A + "outerShdw")
        if shadow is None:
            return
        c = self.s.colors.first(shadow)
        if c is None:
            return
        dist = _int(shadow.get("dist")) / EMU
        ang = math.radians(_int(shadow.get("dir")) / 60000.0)
        dx, dy = dist * math.cos(ang), dist * math.sin(ang)
        if fill is None or fill is UNSET:
            return
        alpha = c[1] * 0.6 if _int(shadow.get("blurRad")) > 0 else c[1]
        for segments, filled, _stroked in paths:
            if filled:
                ops.append(("PATH", move_path(segments, box.x + dx, box.y + dy), c[0], None, 0, None, alpha, 1.0, 0, 0))

    def paint_fill(self, fill, segments, box: Box, ops) -> None:
        kind = fill[0]
        if kind == "solid":
            ops.append(("PATH", segments, fill[1], None, 0, None, fill[2], 1.0, 0, 0))
        elif kind == "grad":
            stops = [(p, c) for p, c, _a in fill[1]]
            alpha = min(a for _p, _c, a in fill[1])
            if fill[2] is not None:
                ang = math.radians(fill[2])
                cx, cy = box.x + box.w / 2, box.y + box.h / 2
                dx, dy = math.cos(ang), math.sin(ang)
                half = abs(box.w / 2 * dx) + abs(box.h / 2 * dy)
                coords = [cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half]
                ops.append(("SH", segments, "axial", coords, stops, alpha))
            else:
                cx, cy = box.x + box.w / 2, box.y + box.h / 2
                r = math.hypot(box.w, box.h) / 2
                ops.append(("SH", segments, "radial", [cx, cy, 0.0, cx, cy, r], stops, alpha))
        elif kind == "pic":
            _k, part, crop, alpha, tile, stretch = fill[:6]
            effects = fill[6] if len(fill) > 6 else ()
            if effects and part:
                part = (part, effects)  # pdf.PdfOut.image draws a recoloured copy
            if tile:
                self.unsupported["tiled picture fills (stretched)"] += 1
            x, y, w, h = box.x, box.y, box.w, box.h
            x, y = x + stretch[0] * box.w, y + stretch[1] * box.h
            w, h = box.w * (1 - stretch[0] - stretch[2]), box.h * (1 - stretch[1] - stretch[3])
            left, top, right, bottom = crop
            fw = w / max(1 - left - right, 0.01)
            fh = h / max(1 - top - bottom, 0.01)
            rect = len(segments) <= 6 and all(seg[0] in "mlz" for seg in segments)
            if alpha < 1:
                ops.append(("A+", alpha))
            ops.append(("Q+", box.x, box.y, box.w, box.h) if rect or not segments else ("C+", segments))
            ops.append(("I", x - left * fw, y - top * fh, fw, fh, part))
            ops.append(("Q-",))
            if alpha < 1:
                ops.append(("Q-",))

    def arrows(self, segments, line: Line, ops) -> None:
        """Arrowheads at the start (headEnd) and end (tailEnd) of an open line (20.1.10.33)."""
        pts = [(s[-2], s[-1]) for s in segments if s[0] != "z"]
        if len(pts) < 2:
            return
        for end, at, before in ((line.head, pts[0], pts[1]), (line.tail, pts[-1], pts[-2])):
            if not end or end[0] in ("none", None):
                continue
            kind, wsz, lsz = end
            scale = {"sm": 2.0, "med": 3.0, "lg": 5.0}
            hw = max(line.width, 0.75) * scale.get(wsz, 3.0) / 2
            hl = max(line.width, 0.75) * scale.get(lsz, 3.0)
            dx, dy = at[0] - before[0], at[1] - before[1]
            n = math.hypot(dx, dy)
            if n < 1e-6:
                continue
            ux, uy = dx / n, dy / n
            bx, by = at[0] - ux * hl, at[1] - uy * hl
            px, py = -uy * hw, ux * hw
            if kind == "oval":
                ops.append(("PATH", geometry.ellipse(at[0] - hw, at[1] - hw, 2 * hw, 2 * hw), line.color, None, 0, None, line.alpha, 1.0, 0, 0))
            elif kind == "diamond":
                ops.append(("PATH", geometry.poly([(at[0] + ux * hl / 2, at[1] + uy * hl / 2), (at[0] + px, at[1] + py),
                                                   (at[0] - ux * hl / 2, at[1] - uy * hl / 2), (at[0] - px, at[1] - py)]),
                            line.color, None, 0, None, line.alpha, 1.0, 0, 0))
            elif kind == "arrow":
                ops.append(("PATH", [("m", bx + px, by + py), ("l", *at), ("l", bx - px, by - py)], None, line.color,
                            max(line.width, 0.25), None, 1.0, line.alpha, 0, 0))
            else:
                if kind == "stealth":
                    pts3 = [at, (bx + px, by + py), (at[0] - ux * hl * 0.6, at[1] - uy * hl * 0.6), (bx - px, by - py)]
                else:
                    pts3 = [at, (bx + px, by + py), (bx - px, by - py)]
                ops.append(("PATH", geometry.poly(pts3), line.color, None, 0, None, line.alpha, 1.0, 0, 0))

    # --- pictures, frames ------------------------------------------------------------------------------------

    def picture(self, el, rels, ops, mapping, ph) -> None:
        s = self.s
        inherited = s.inherited(ph) if ph is not None else []
        box = self.box_of(el, mapping, inherited)
        if box is None:
            return
        bf = el.find(P + "blipFill")
        blip = bf.find(A + "blip") if bf is not None else None
        rid = blip.get(R + "embed") if blip is not None else None
        part = rels.get(rid, ("", None))[1] if rid else None
        if blip is not None and blip.get(R + "link") and not rid:
            self.unsupported["linked pictures (not drawn)"] += 1
            return
        svg_part = None
        svg_blip = next((e for e in blip.iter() if e.tag.endswith("}svgBlip")), None) if blip is not None else None
        if svg_blip is not None:
            svg_part = rels.get(svg_blip.get(R + "embed") or "", ("", None))[1]
        sp_pr = el.find(P + "spPr")
        paths, _text = self.geometry(sp_pr, box, inherited)
        m = _matrix(box)
        if m:
            ops.append(("X+", *m))
        fill = fill_of(sp_pr, s.colors, rels)
        if fill not in (None, UNSET) and fill[0] in ("solid", "grad"):
            for segments, filled, _st in paths:
                if filled:
                    self.paint_fill(fill, move_path(segments, box.x, box.y), box, ops)
        drawn = svg_part is not None and self.svg(svg_part, bf, box, ops)
        if part and not drawn:
            amf = blip.find(A + "alphaModFix")
            alpha = _int(amf.get("amt"), 100000) / 100000.0 if amf is not None else 1.0
            self.paint_fill(("pic", part, _crop(bf), alpha, False, _stretch(bf), recolor(blip, s.colors)),
                            move_path(paths[0][0], box.x, box.y) if paths else [], box, ops)
        line = Line()
        ln = sp_pr.find(A + "ln") if sp_pr is not None else None
        style = el.find(P + "style")
        ref = style.find(A + "lnRef") if style is not None else None
        on = False
        if ref is not None and _int(ref.get("idx")) >= 1 and _int(ref.get("idx")) - 1 < len(s.theme.lines):
            c = s.colors.first(ref)
            line.color, line.alpha = c if c else (None, 1.0)
            line_merge(line, s.theme.lines[_int(ref.get("idx")) - 1], s.colors.with_ph(c))
            on = True
        if ln is not None:
            line_merge(line, ln, s.colors)
            on = True
        if on and line.color is not None:
            for segments, _f, stroked in paths:
                if stroked:
                    ops.append(("PATH", move_path(segments, box.x, box.y), None, line.color, max(line.width, 0.25), _dash(line),
                                1.0, line.alpha, line.cap, 0))
        if m:
            ops.append(("X-",))

    def svg(self, part: str, bf, box: Box, ops) -> bool:
        """An SVG picture drawn in vector (officeport.svg) in the picture's box, cropped as the picture is; False when
        it can't be read (the bitmap PowerPoint saved beside it is drawn instead)."""
        if not self.deck.pkg.has(part):
            return False
        notes: dict = {}
        left, top, right, bottom = _crop(bf)
        fw = box.w / max(1 - left - right, 0.01)
        fh = box.h / max(1 - top - bottom, 0.01)
        try:
            drawn = svg.Drawer(self.svg_measure, notes).draw(self.deck.pkg.read(part), box.x - left * fw, box.y - top * fh,
                                                             fw, fh)
        except (OfficeportError, ValueError, TypeError, ArithmeticError, IndexError, KeyError, AttributeError,
                RecursionError):
            self.unsupported["SVG pictures that could not be read (their bitmap drawn)"] += 1
            return False
        for name, count in notes.items():
            self.unsupported[name] += count
        ops.append(("Q+", box.x, box.y, box.w, box.h))
        ops.extend(drawn)
        ops.append(("Q-",))
        return True

    def svg_measure(self, text: str, family: str, bold: bool, italic: bool, size: float):
        face = self.engine.fonts.face(family, bold, italic)
        return [(own, glyphs, chars, units * size / own.upm)
                for own, glyphs, chars, units, _advances in self.engine.fonts.line(text, face, bold, italic)]

    def frame(self, el, rels, ops, mapping, ph) -> None:
        s = self.s
        box = self.box_of(el, mapping, s.inherited(ph) if ph is not None else [])
        data = el.find(A + "graphic/" + A + "graphicData")
        if box is None or data is None:
            return
        uri = data.get("uri") or ""
        m = _matrix(box)
        if m:
            ops.append(("X+", *m))
        if uri.endswith("/table"):
            tbl = data.find(A + "tbl")
            if tbl is not None:
                self.table(tbl, box, ops)
        elif uri.endswith("/chart"):
            self.chart(data.find(C + "chart"), rels, box, ops)
        elif uri.endswith("/diagram"):
            self.diagram(data, rels, box, ops)
        elif uri.endswith("/ole") or data.find(".//" + P + "oleObj") is not None:
            pic = data.find(".//" + P + "pic")
            if pic is not None:
                inner = self.box_of(pic, None)
                if inner is not None and inner.w > 0 and inner.h > 0:
                    sx, sy = box.w / inner.w, box.h / inner.h
                    self.picture(pic, rels, ops, (sx, sy, box.x - inner.x * sx, box.y - inner.y * sy, 0, False, False), None)
            else:
                self.unsupported["embedded objects without a picture"] += 1
        else:
            self.unsupported["graphic frames of other kinds"] += 1
        if m:
            ops.append(("X-",))

    def table_model(self, tbl) -> dict | None:
        """A DrawingML table's grid, rows, cells with their spans, flags, table style and saved row heights."""
        s = self.s
        grid_el = tbl.find(A + "tblGrid")
        grid = [max(_int(g.get("w")) / EMU, 0.0) for g in (grid_el if grid_el is not None else [])][:500]
        rows = tbl.findall(A + "tr")[:2000]
        if not grid or not rows:
            return None
        tpr = tbl.find(A + "tblPr")
        flags = {k: tpr is not None and tpr.get(k) in ("1", "true")
                 for k in ("firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol")}
        sid = tpr.findtext(A + "tableStyleId") if tpr is not None else None
        sid = (sid or "").strip().upper()
        style = self.deck.table_styles.get(sid)
        if style is None:
            style = tablestyles.builtin(sid)
        grid_lines = sid == "{5940675A-B579-460E-94D1-54222C63F5DA}"  # built in: "No Style, Table Grid"
        if sid and style is None and not grid_lines and sid != "{2D5ABB26-0587-4C30-8999-92F81FD0307C}":
            self.unsupported["built-in table styles not in the file"] += 1
        base_chain = []
        default = levels(self.deck.default_style_el, s.colors)
        if default:
            base_chain.append(default)
        nrows, ncols = len(rows), len(grid)
        cells = {}
        for r, tr in enumerate(rows):
            c = 0
            for tc in tr.findall(A + "tc"):
                if c >= ncols:
                    break
                if tc.get("hMerge") in ("1", "true") or tc.get("vMerge") in ("1", "true"):
                    c += 1
                    continue
                span = min(max(_int(tc.get("gridSpan"), 1), 1), ncols - c)
                rspan = min(max(_int(tc.get("rowSpan"), 1), 1), nrows - r)
                cells[(r, c)] = (tc, span, rspan)
                c += 1
        heights = [max(_int(tr.get("h")) / EMU, 0.0) for tr in rows]
        return {"grid": grid, "rows": rows, "tpr": tpr, "flags": flags, "style": style, "grid_lines": grid_lines,
                "base_chain": base_chain, "nrows": nrows, "ncols": ncols, "cells": cells, "heights": heights}

    def table_parts(self, tm: dict, r: int, c: int) -> list:
        """The table style's parts a cell takes, lowest first (20.1.4.2.27)."""
        flags, style, nrows, ncols = tm["flags"], tm["style"], tm["nrows"], tm["ncols"]
        names = ["wholeTbl"]
        body_r = r - (1 if flags["firstRow"] else 0)
        body_c = c - (1 if flags["firstCol"] else 0)
        if flags["bandRow"] and body_r >= 0 and not (flags["lastRow"] and r == nrows - 1):
            names.append("band1H" if body_r % 2 == 0 else "band2H")
        if flags["bandCol"] and body_c >= 0 and not (flags["lastCol"] and c == ncols - 1):
            names.append("band1V" if body_c % 2 == 0 else "band2V")
        if flags["lastCol"] and c == ncols - 1:
            names.append("lastCol")
        if flags["firstCol"] and c == 0:
            names.append("firstCol")
        if flags["lastRow"] and r == nrows - 1:
            names.append("lastRow")
        if flags["firstRow"] and r == 0:
            names.append("firstRow")
        return [style.find(A + n) for n in names if style is not None and style.find(A + n) is not None]

    def table_background(self, style):
        """What a table style paints behind the whole table (a:tblBg), through which its see-through cells show."""
        bg = style.find(A + "tblBg") if style is not None else None
        if bg is None:
            return UNSET
        ref = bg.find(A + "fillRef")
        if ref is not None:
            return self.style_fill(ref, self.s)
        return fill_of(bg.find(A + "fill"), self.s.colors, {})

    def table_part_fill(self, part):
        s = self.s
        tcs = part.find(A + "tcStyle")
        if tcs is None:
            return UNSET
        f = tcs.find(A + "fill")
        if f is not None:
            return fill_of(f, s.colors, {})
        ref = tcs.find(A + "fillRef")
        if ref is not None:
            return self.style_fill(ref, s)
        return UNSET

    def table_part_border(self, part, edge):
        s = self.s
        bdr = part.find(A + "tcStyle/" + A + "tcBdr/" + A + edge)
        if bdr is None:
            return UNSET
        line = Line()
        ref = bdr.find(A + "lnRef")
        if ref is not None and _int(ref.get("idx")) >= 1 and _int(ref.get("idx")) - 1 < len(s.theme.lines):
            c = s.colors.first(ref)
            line.color, line.alpha = c if c else (None, 1.0)
            line_merge(line, s.theme.lines[_int(ref.get("idx")) - 1], s.colors.with_ph(c))
        ln = bdr.find(A + "ln")
        if ln is not None:
            line.color = None
            line_merge(line, ln, s.colors)
        return line

    def table_chain(self, tm: dict, parts: list) -> list:
        """The list styles a cell's text takes after: the default text style and the table style's text properties."""
        s = self.s
        chain = list(tm["base_chain"])
        run: dict = {}
        for part in parts:
            tx = part.find(A + "tcTxStyle")
            if tx is None:
                continue
            if tx.get("b") is not None:
                run["b"] = tx.get("b") == "on"
            if tx.get("i") is not None:
                run["i"] = tx.get("i") == "on"
            fref = tx.find(A + "fontRef")
            if fref is not None and fref.get("idx") in ("major", "minor"):
                run["latin"] = "+mj-lt" if fref.get("idx") == "major" else "+mn-lt"
            cc = s.colors.first(tx) or (s.colors.first(fref) if fref is not None else None)
            if cc:
                run["color"] = cc[0]
        if run:
            chain.append([{"run": dict(run)} for _ in range(9)])
        return chain

    @staticmethod
    def table_margins(tcpr) -> list:
        return [(_int(tcpr.get(k), d) if tcpr is not None else d) / EMU
                for k, d in (("marL", 91440), ("marR", 91440), ("marT", 45720), ("marB", 45720))]

    def table_fill(self, tm: dict, tcpr, parts: list):
        fill = fill_of(tcpr, self.s.colors, self.s.rels) if tcpr is not None else UNSET
        if fill is UNSET:
            for part in reversed(parts):
                fill = self.table_part_fill(part)
                if fill is not UNSET:
                    break
        if fill is UNSET:
            fill = fill_of(tm["tpr"], self.s.colors, {}) if tm["tpr"] is not None else UNSET
        return fill

    def table_border(self, tm: dict, tcpr, parts: list, edge: str, own_tag: str, outer: bool, inner: str):
        """A cell edge's line (UNSET when nothing sets one)."""
        line = UNSET
        upright = edge in ("left", "right")
        for part in parts:
            # a header row's bottom, a first column's right: the part's own edge, though inside the table
            own_edge = _local(part) in (("firstCol", "lastCol", "band1V", "band2V") if upright else
                                        ("firstRow", "lastRow", "band1H", "band2H"))
            found = self.table_part_border(part, edge if outer or own_edge else inner)
            if found is not UNSET:
                line = found
        own = tcpr.find(A + own_tag) if tcpr is not None else None
        if own is not None:
            line = Line()
            line.color = None
            line_merge(line, own, self.s.colors)
        if line is UNSET and tm["grid_lines"]:
            line = Line()
            line.color = self.s.colors.scheme_color("tx1")
            line.width = 1.0
        return line

    def table_cell(self, tm: dict, r: int, c: int) -> dict:
        """A cell as the writer needs it: its text's style chain, margins, anchor, fill and its four edges' lines."""
        tc, span, rspan = tm["cells"][(r, c)]
        parts = self.table_parts(tm, r, c)
        tcpr = tc.find(A + "tcPr")
        fill = self.table_fill(tm, tcpr, parts)
        borders = {}
        for edge, own_tag, outer, inner in (("left", "lnL", c == 0, "insideV"),
                                             ("right", "lnR", c + span == tm["ncols"], "insideV"),
                                             ("top", "lnT", r == 0, "insideH"),
                                             ("bottom", "lnB", r + rspan == tm["nrows"], "insideH")):
            line = self.table_border(tm, tcpr, parts, edge, own_tag, outer, inner)
            borders[edge] = None if line is UNSET else line
        return {"chain": self.table_chain(tm, parts), "margins": self.table_margins(tcpr),
                "anchor": (tcpr.get("anchor") if tcpr is not None else None) or "t",
                "fill": None if fill is UNSET or (fill is not None and fill[0] == "group") else fill, "borders": borders}

    def table(self, tbl, box: Box, ops) -> None:
        """A DrawingML table (21.1.3) with its table style (20.1.4.2.27): rows as tall as their text needs."""
        tm = self.table_model(tbl)
        if tm is None:
            return
        grid, cells, nrows, ncols = tm["grid"], tm["cells"], tm["nrows"], tm["ncols"]
        heights = list(tm["heights"])
        laid = {}
        for (r, c), (tc, span, rspan) in cells.items():
            parts = self.table_parts(tm, r, c)
            chain = self.table_chain(tm, parts)
            tcpr = tc.find(A + "tcPr")
            mar = self.table_margins(tcpr)
            width = sum(grid[c:c + span]) - mar[0] - mar[1]
            body = tc.find(A + "txBody")
            out = None
            h = 0.0
            bp = {"anchor": (tcpr.get("anchor") if tcpr is not None else None) or "t"}
            if body is not None:
                out = self.block(body, chain, {"wrap": "square"}, max(width, 1.0), 0.0)
                h = self.block_height if out is not None else 0.0
                if out is None:
                    # an empty cell is still as tall as one line of its end mark
                    p = body.find(A + "p")
                    if p is not None:
                        _para, _props, fsize = self.paragraph(p, chain, 1.0, {})
                        h = SINGLE * fsize
            laid[(r, c)] = (out, h, mar, bp, parts, tcpr)
            if rspan == 1:
                heights[r] = max(heights[r], h + mar[2] + mar[3])
        for (r, c), (tc, span, rspan) in cells.items():
            if rspan > 1:
                _out, h, mar, _bp, _parts, _tcpr = laid[(r, c)]
                need = h + mar[2] + mar[3] - sum(heights[r:r + rspan])
                if need > 0:
                    heights[r + rspan - 1] += need
        xs = [box.x]
        for w in grid:
            xs.append(xs[-1] + w)
        ys = [box.y]
        for h in heights:
            ys.append(ys[-1] + h)
        under = self.table_background(tm["style"])
        if under not in (None, UNSET) and under[0] != "group":
            whole = geometry.poly([(xs[0], ys[0]), (xs[-1], ys[0]), (xs[-1], ys[-1]), (xs[0], ys[-1])])
            self.paint_fill(under, whole, Box(xs[0], ys[0], xs[-1] - xs[0], ys[-1] - ys[0]), ops)
        borders = []
        for (r, c), (tc, span, rspan) in cells.items():
            out, h, mar, bp, parts, tcpr = laid[(r, c)]
            x0, x1, y0, y1 = xs[c], xs[c + span], ys[r], ys[r + rspan]
            fill = self.table_fill(tm, tcpr, parts)
            if fill not in (None, UNSET) and fill[0] != "group":
                self.paint_fill(fill, geometry.poly([(x0, y0), (x1, y0), (x1, y1), (x0, y1)]), Box(x0, y0, x1 - x0, y1 - y0), ops)
            for edge, own_tag, outer, inner, seg in (
                    ("left", "lnL", c == 0, "insideV", (x0, y0, x0, y1)),
                    ("right", "lnR", c + span == ncols, "insideV", (x1, y0, x1, y1)),
                    ("top", "lnT", r == 0, "insideH", (x0, y0, x1, y0)),
                    ("bottom", "lnB", r + rspan == nrows, "insideH", (x0, y1, x1, y1))):
                line = self.table_border(tm, tcpr, parts, edge, own_tag, outer, inner)
                if line is not UNSET and line.color is not None and line.width > 0:
                    borders.append(("PATH", [("m", seg[0], seg[1]), ("l", seg[2], seg[3])], None, line.color, line.width,
                                    _dash(line), 1.0, line.alpha, 0, 0))
            if out:
                anchor = bp["anchor"]
                room = (y1 - y0) - mar[2] - mar[3]
                dy = (room - h) / 2 if anchor == "ctr" else room - h if anchor == "b" else 0.0
                ops.extend(move_op(op, x0 + mar[0], y0 + mar[2] + dy) for op in out)
        ops.extend(borders)

    def chart(self, ref, rels, box: Box, ops) -> None:
        rid = ref.get(R + "id") if ref is not None else None
        part = rels.get(rid, ("", None))[1] if rid else None
        if not part or not self.deck.pkg.has(part):
            self.unsupported["charts whose part is missing"] += 1
            return
        root = self.deck.xml(part)
        # the chart's scheme colours are the slide's theme through its colour map (chart.py reads them from SCHEME
        # and ACCENTS, which hold the Office theme for Word documents)
        saved_scheme, saved_accents = dict(charts.SCHEME), charts.ACCENTS
        names = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink",
                 "folHlink", "tx1", "bg1", "tx2", "bg2")
        charts.SCHEME.update({k: self.s.colors.scheme_color(k) for k in names})
        charts.ACCENTS = tuple(self.s.colors.scheme_color(f"accent{k}") for k in range(1, 7))
        try:
            try:
                ch = charts.read(root, self.s.theme.font("+mn-lt"))
            except (ValueError, TypeError, AttributeError, IndexError):
                ch = None
            if ch is None:
                self.unsupported["chart kinds not drawn"] += 1
                return
            for name in ch.unsupported:
                self.unsupported[f"chart: {name}"] += 1
            ch.fill = None  # drawn here, as a slide's shapes are filled
            sp_pr = root.find(C + "spPr")
            fill = fill_of(sp_pr, self.s.colors, rels)
            if fill not in (None, UNSET):
                self.paint_fill(fill, geometry.poly([(box.x, box.y), (box.x + box.w, box.y), (box.x + box.w, box.y + box.h),
                                                     (box.x, box.y + box.h)]), box, ops)
            try:
                drawn = charts.draw(ch, box.w, box.h, self.engine.chart_text)
            except (ArithmeticError, ValueError, IndexError, OverflowError):
                self.unsupported["chart with values that cannot be drawn"] += 1
                return
        finally:
            charts.SCHEME.clear()
            charts.SCHEME.update(saved_scheme)
            charts.ACCENTS = saved_accents
        ops.extend(move_op(op, box.x, box.y) for op in drawn)
        over = root.find(C + "userShapes")
        if over is not None:
            self.over_chart(self.deck.rels(part).get(over.get(R + "id") or "", ("", None))[1], box, ops)

    def over_chart(self, part, box: Box, ops) -> None:
        """What is drawn over a chart and saved with it (ECMA-376 Part 1, 21.3: c:userShapes): shapes, text boxes and
        pictures, each held by shares of the chart's own box."""
        if not part or not self.deck.pkg.has(part):
            self.unsupported["shapes over a chart whose part is missing"] += 1
            return
        tree = ET.Element(P + "spTree")
        for anchor in self.deck.xml(part):
            held = next((el for el in anchor if _local(el) in ("sp", "pic", "grpSp", "cxnSp", "graphicFrame")), None)
            at = [charts._num(anchor.findtext(f"{CDR}{end}/{CDR}{axis}")) for end in ("from", "to") for axis in ("x", "y")]
            if held is None or None in at[:2]:
                continue
            x, y = box.x + box.w * at[0], box.y + box.h * at[1]
            ext = anchor.find(CDR + "ext")
            if ext is not None:
                w, h = _int(ext.get("cx")) / EMU, _int(ext.get("cy")) / EMU
            elif None not in at:
                w, h = box.w * (at[2] - at[0]), box.h * (at[3] - at[1])
            else:
                continue
            held = copy.deepcopy(held)
            for el in held.iter():
                if isinstance(el.tag, str) and el.tag.startswith(CDR):
                    el.tag = P + el.tag[len(CDR):]
            look = held.find(P + ("grpSpPr" if held.tag == P + "grpSp" else "spPr"))
            frame = held.find(P + "xfrm") if look is None else look.find(A + "xfrm")
            if frame is None:
                if look is None:
                    continue
                frame = ET.Element(A + "xfrm")
                look.insert(0, frame)
            for tag, values in (("off", {"x": x, "y": y}), ("ext", {"cx": max(w, 0.0), "cy": max(h, 0.0)})):
                el = frame.find(A + tag)
                if el is None:
                    el = ET.Element(A + tag)
                    frame.insert(0 if tag == "off" else 1, el)
                for key, value in values.items():
                    el.set(key, str(round(value * EMU)))
            tree.append(held)
        self.children(tree, self.deck.rels(part), ops, "slide", None, 1)

    def diagram(self, data, rels, box: Box, ops) -> None:
        """SmartArt through the drawing PowerPoint saves beside its data ([MS-ODRAWXML] 2.4: dsp:drawing)."""
        ids = data.find(DGM + "relIds")
        dm = rels.get(ids.get(R + "dm") or "", ("", None))[1] if ids is not None else None
        drawing = None
        if dm and self.deck.pkg.has(dm):
            root = self.deck.xml(dm)
            ext = root.find(".//" + DSP + "dataModelExt")
            if ext is not None and ext.get("relId") in rels:
                drawing = rels[ext.get("relId")][1]
        if drawing is None:
            drawing = next((t for _k, (ty, t) in rels.items() if ty.endswith("/diagramDrawing")), None) if \
                sum(1 for _k, (ty, _t) in rels.items() if ty.endswith("/diagramDrawing")) == 1 else None
        if not drawing or not self.deck.pkg.has(drawing):
            self.unsupported["SmartArt without its saved drawing"] += 1
            return
        root = self.deck.xml(drawing)
        tree = root.find(DSP + "spTree")
        if tree is None:
            return
        mapping = (1.0, 1.0, box.x, box.y, 0.0, False, False)
        drels = self.deck.rels(drawing)
        around, self.part = self.part, drawing
        for sp in tree.iter(DSP + "sp"):
            try:
                self.shape_link(sp, sp.find("./*/" + DSP + "cNvPr"), ops, mapping, None)
                self.shape(sp, drels, ops, mapping, None, dsp=True)
            except (ArithmeticError, ValueError, TypeError, IndexError, KeyError, AttributeError):
                self.unsupported["shapes that could not be drawn"] += 1
        self.part = around

    # --- text ----------------------------------------------------------------------------------------------------

    def style_chain(self, ph, inherited, ref_style) -> list:
        """The list styles a text body takes after, lowest first."""
        s = self.s
        chain = []
        base = levels(self.deck.default_style_el, s.colors)
        if base:
            chain.append(base)
        if ph is not None:
            kind = ph.get("type") or "obj"
            key = "title" if kind in TITLES else "other" if kind in OTHERS else "body"
            if s.styles.get(key):
                chain.append(s.styles[key])
            for other in inherited:
                lst = levels(other.find(P + "txBody/" + A + "lstStyle"), s.colors)
                if lst:
                    chain.append(lst)
        if ref_style is not None:
            fref = ref_style.find(A + "fontRef")
            if fref is not None:
                run = {}
                if fref.get("idx") in ("major", "minor"):
                    run["latin"] = "+mj-lt" if fref.get("idx") == "major" else "+mn-lt"
                    run["ea"] = "+mj-ea" if fref.get("idx") == "major" else "+mn-ea"
                c = s.colors.first(fref)
                if c:
                    run["color"] = c[0]
                if run:
                    chain.append([{"run": dict(run)} for _ in range(9)])
        return chain

    def text(self, body, box: Box, rect: tuple, ph, inherited, ref_style, ops) -> None:
        bp: dict = {}
        for other in inherited:
            body_props(other.find(P + "txBody/" + A + "bodyPr"), bp)
        own = body.find(A + "bodyPr")
        if own is None:
            own = body.find(DSP + "bodyPr")
        bp.pop("autofit", None)  # fontScale and lnSpcReduction are the slide's own, as saved
        body_props(own, bp)
        warp = own.find(A + "prstTxWarp") if own is not None else None
        if warp is not None and warp.get("prst") not in (None, "textNoShape"):
            self.unsupported["text along a path (drawn straight)"] += 1
        chain = self.style_chain(ph, inherited, ref_style)
        vert = bp.get("vert", "horz")
        turned = vert in ("vert", "vert270", "eaVert", "wordArtVert", "mongolianVert", "wordArtVertRtl")
        left = rect[0] + bp.get("lIns", 7.2)
        top = rect[1] + bp.get("tIns", 3.6)
        right = rect[2] - bp.get("rIns", 7.2)
        bottom = rect[3] - bp.get("bIns", 3.6)
        width, height = right - left, bottom - top
        if turned:
            width, height = height, width
        out = self.block(body, chain, bp, width, height)
        if out is None:
            return
        if turned:
            # vertical text: laid out across the box's height, then turned about the text area's centre
            ccx, ccy = box.x + (left + right) / 2, box.y + (top + bottom) / 2
            t = math.radians(270 if vert == "vert270" else 90)
            a, b, c, d = math.cos(t), math.sin(t), -math.sin(t), math.cos(t)
            bm = _matrix(box, flips=False)
            if bm:
                ops.append(("X+", *bm))
            ops.append(("X+", a, b, c, d, ccx - a * ccx - c * ccy, ccy - b * ccx - d * ccy))
            ops.extend(move_op(op, ccx - width / 2, ccy - height / 2) for op in out)
            ops.append(("X-",))
            if bm:
                ops.append(("X-",))
            return
        # text turns with its shape; a vertical flip turns it upside down, a horizontal one leaves it readable
        tm = _matrix(Box(box.x, box.y, box.w, box.h, box.rot + (180 if box.flip_v else 0)), flips=False)
        if tm:
            ops.append(("X+", *tm))
        ops.extend(move_op(op, box.x + left, box.y + top) for op in out)
        if tm:
            ops.append(("X-",))

    def block(self, body, chain: list, bp: dict, width: float, height: float) -> list | None:
        """A text body laid out in a text area of width by height: its operations from the area's top left
        (anchored as the body asks), or None when it has no text."""
        s = self.s
        paras = body.findall(A + "p")
        if not paras or not any("".join(t.text or "" for tag in (A + "t", maths.M + "t") for t in p.iter(tag)).strip() for p in paras):
            return None
        own_lst = levels(body.find(A + "lstStyle"), s.colors)
        if own_lst:
            chain = [*chain, own_lst]
        scale, reduce = 1.0, 0.0
        if bp.get("autofit", ("",))[0] == "norm":
            scale, reduce = bp["autofit"][1], bp["autofit"][2]
        wrap = bp.get("wrap", "square") != "none"
        cols = min(max(_int(bp.get("numCol", "1"), 1), 1), 16)
        gap = bp.get("spcCol", 0.0)
        col_width = (width - gap * (cols - 1)) / cols if cols > 1 else width
        lay_width = max(col_width, 1.0) if wrap else 100000.0
        placed = []  # (frag, top of the frag, paragraph alignment)
        counters: dict = {}
        y = 0.0
        prev_after = 0.0
        for n, p in enumerate(paras):
            para, props, fsize = self.paragraph(p, chain, scale, counters)
            self.doc.default_tab = props.get("defTab", 72.0)
            frags = self.engine.paragraph(para, lay_width)
            side = maths.alone(para.items) if any(it.kind == "math" for it in para.items) else ""
            algn = {"left": "l", "center": "ctr", "right": "r"}.get(side) or props.get("algn", "l")
            ln = props.get("lnSpc", ("pct", 1.0))
            before = self.space(props.get("spcBef"), fsize)
            after = self.space(props.get("spcAft"), fsize)
            if n:
                y += prev_after + before
            for k, frag in enumerate(frags):
                # a bullet larger than its text doesn't make the line taller (020: 20 pt text with 110 % bullets,
                # lines 24.0 pt apart in PowerPoint's PDF)
                skip = 1 if k == 0 and para.label is not None and para.label.text else 0
                if ln[0] == "pct":
                    h = SINGLE * self.line_size(frag, fsize, skip) * max(ln[1] - reduce, 0.1)
                else:
                    h = ln[1]
                # the baseline sits a single line's descent above the foot of the line's pitch, the extra room of
                # a wider spacing all above it (PowerPoint's PDFs: Arial 22 pt at 100 % and 25 pt at 140 % both
                # within 0.7 pt; on the 25 tuning decks the distance median went 0.86 -> 0.81 pt and the slide
                # pictures 0.781 -> 0.809 against three quarters of the pitch)
                # a stand-in face's metrics aren't the missing font's: where the missing font's share is known it
                # is used (Poppins in Verdana: 013, 018, 023 distance median 2.04, 2.62, 1.83 -> 0.86, 1.19, 0.78 pt;
                # a quarter for every missing font lost on stand-ins of Arial's metrics, 020 and 006)
                if props.get("_descent") is not None:
                    descent = SINGLE * self.line_size(frag, fsize, skip) * props["_descent"]
                else:
                    descent = self.line_descent(frag, fsize, skip)
                if frag.reach:  # an equation that goes past the line's own room makes the line taller
                    over, under = frag.reach
                    h, descent = max(h - descent, over) + max(descent, under), max(descent, under)
                placed.append((frag, y + h - descent - frag.baseline, algn, y, h))
                y += h
            prev_after = after
        if cols > 1 and wrap:
            # text columns (21.1.2.1.1 numCol, spcCol): lines fill the first column to the foot of the text area,
            # then go on at the top of the next
            moved, col, shift, top = [], 0, 0.0, 0.0
            for frag, fy, algn, ly, lh in placed:
                if ly + lh - shift > height + 0.01 and col < cols - 1 and ly > shift:
                    col += 1
                    shift = ly
                moved.append((frag, fy - shift, algn, col * (col_width + gap)))
                top = max(top, ly + lh - shift)
            placed = [(f, fy, a, x) for f, fy, a, x in moved]
            y = top
        else:
            placed = [(f, fy, a, 0.0) for f, fy, a, _ly, _lh in placed]
        anchor = bp.get("anchor", "t")
        y0 = (height - y) / 2 if anchor == "ctr" else height - y if anchor == "b" else 0.0
        out: list = []
        for frag, fy, algn, dx in placed:
            if not wrap:
                start, end = frag.extent
                if algn == "ctr":
                    dx = (width - (end - start)) / 2 - start
                elif algn == "r":
                    dx = width - (end - start) - start
            frag.emit(out, dx, y0 + fy)
        self.block_height = y
        return out

    def line_descent(self, frag: LineFrag, default: float, skip: int = 0) -> float:
        """The part of a single line (1.2 times the size) below the baseline, shared as the largest text's font shares
        its ascent and descent (the first `skip` text operations, a bullet, left out)."""
        ops = [op for op in frag.ops if op[0] == "T"][skip:]
        if not ops:
            return SINGLE * default * 0.2
        op = max(ops, key=lambda o: o[4])
        face = op[3]
        if self.engine.maths is not None and face is self.engine.maths.face:
            face = self.engine.maths.words  # a maths font's own lines have room for its tallest signs
        total = face.ascent + face.descent
        return SINGLE * op[4] * (face.descent / total if total > 0 else 0.2)

    @staticmethod
    def line_size(frag: LineFrag, default: float, skip: int = 0) -> float:
        sizes = [op[4] for op in frag.ops if op[0] == "T"][skip:]
        return max(sizes) if sizes else default

    @staticmethod
    def space(value, size: float) -> float:
        if not value:
            return 0.0
        if value[0] == "pts":
            return value[1]
        return value[1] * size * SINGLE

    def paragraph(self, p, chain: list, scale: float, counters: dict) -> tuple:
        """A DrawingML paragraph as officeport's model: (Paragraph, its properties, its first text size)."""
        s = self.s
        ppr = p.find(A + "pPr")
        lvl = min(max(_int(ppr.get("lvl")) if ppr is not None else 0, 0), 8)
        props: dict = {}
        for layer in chain:
            entry = layer[lvl]
            run = dict(props.get("run", {}))
            run.update(entry.get("run", {}))
            props.update(entry)
            props["run"] = run
        own: dict = {"run": dict(props.get("run", {}))}
        para_props(ppr, s.colors, own)
        run_base = own.pop("run")
        props.update(own)
        props["run"] = run_base
        items = []
        first_rp = None
        for child in p:
            kind = _local(child)
            if kind in ("r", "fld"):
                rp = dict(run_base)
                run_props(child.find(A + "rPr"), s.colors, rp)
                t = child.find(A + "t")
                text = t.text if t is not None and t.text else ""
                if kind == "fld" and (child.get("type") or "") == "slidenum":
                    text = str(s.number)
                if not text:
                    continue
                lrp = self.layout_rp(rp, scale, s)
                link = self.link(rp["click"]) if "click" in rp else None
                srp = None
                for k, piece in enumerate(text.replace("\v", "\t").split("\t")):
                    if k:
                        items.append(Inline("tab", "", lrp, link=link))
                    if not piece:
                        continue
                    if rp.get("sym") and any("\uf000" <= ch <= "\uf0ff" for ch in piece):
                        # characters a symbol font addresses (U+F020 to U+F0FF) are set in the run's symbol font
                        if srp is None:
                            srp = self.layout_rp({**rp, "latin": rp["sym"], "ea": rp["sym"], "cs": rp["sym"]}, scale, s)
                        for m in re.finditer("[\uf000-\uf0ff]+|[^\uf000-\uf0ff]+", piece):
                            items.append(Inline("t", m.group(), srp if m.group()[0] >= "\uf000" and m.group()[0] <= "\uf0ff" else lrp,
                                                link=link))
                    else:
                        items.append(Inline("t", piece, lrp, link=link))
                if first_rp is None:
                    first_rp = rp
            elif child.tag == A14 + "m":
                rp = dict(run_base)
                run_props(next(child.iter(A + "rPr"), None), s.colors, rp)
                found = maths.of(child, self.layout_rp(rp, scale, s))
                items += found
                if found and first_rp is None:
                    first_rp = rp
            elif kind == "br":
                rp = dict(run_base)
                run_props(child.find(A + "rPr"), s.colors, rp)
                items.append(Inline("br", "", self.layout_rp(rp, scale, s), "line"))
        if any(it.kind == "math" for it in items):
            maths.settle(items)
        end = dict(run_base)
        run_props(p.find(A + "endParaRPr"), s.colors, end)
        mark = self.layout_rp(first_rp if first_rp is not None and items else end, scale, s)
        name = mark.get("font_ascii") or ""
        if name not in self.standin:
            low = name.lower()
            share = next((d for k, _alt, d in WIDE_STAND_INS if low.startswith(k)), None)
            self.standin[name] = share if share is not None and self.engine.fonts._open(name, False, False) is None \
                else None
        props["_descent"] = self.standin[name]
        fsize = mark["sz"]
        label = None
        bullet = props.get("bullet")
        has_text = any(it.kind in ("t", "math") for it in items)
        if bullet and has_text:
            brp = dict(first_rp or end)
            if props.get("buFont"):
                brp["latin"] = props["buFont"]
                brp["ea"] = props["buFont"]
                brp["sym"] = props["buFont"]
            if props.get("buClr"):
                brp["color"] = props["buClr"]
            brp["u"] = False
            brp.pop("baseline", None)
            sz = (first_rp or end).get("sz", 18.0)
            if props.get("buSz"):
                kind, v = props["buSz"]
                brp["sz"] = sz * v if kind == "pct" else v
            lb = self.layout_rp(brp, scale if (props.get("buSz") or ("",))[0] != "pts" else 1.0, s)
            picture = self.bullet_picture(bullet[1], brp["sz"] * scale) if bullet[0] == "pic" else None
            if bullet[0] != "num":
                ch = bullet[1] if bullet[0] == "char" else "\u2022" if picture is None else ""
                font = (brp.get("latin") or "").strip().lower()
                if font in SYMBOL_FONTS and len(ch) == 1 and ord(ch) < 0x100:
                    ch = chr(0xF000 + ord(ch))
                text = ch
            else:
                n = counters.get(lvl, bullet[2] - 1) + 1
                counters[lvl] = n
                text = slide_label(bullet[1], n)
            label = Inline("t", text, lb, ("tab", "left") if picture is None else ("tab", "left", picture))
        if bullet and bullet[0] == "num" and has_text:
            for k in list(counters):
                if k > lvl:
                    del counters[k]
        elif has_text:
            for k in list(counters):
                if k >= lvl:
                    del counters[k]
        marL = props.get("marL", 0.0)
        indent = props.get("indent", 0.0)
        pp = {"ind_left": marL, "ind_first": max(indent, -marL),
              "jc": ALIGN.get(props.get("algn", "l"), "left"), "line_rule": "auto", "line": 240,
              "autoSpaceDE": False, "autoSpaceDN": False, "overflowPunct": False, "widowControl": False}
        if props.get("tabs"):
            pp["tabs"] = props["tabs"]
        if props.get("rtl"):
            pp["bidi"] = True
        para = Paragraph(pp, items, mark, label)
        self.keep.append(para)
        return para, props, fsize

    def bullet_picture(self, el, size: float) -> Picture | None:
        """A paragraph's bullet that is a picture (a:buBlip): it stands on the baseline, 0.7 of the text's size high (017 in
        PowerPoint's PDF: 11.16 pt by 11.04 at 15.96 pt), as wide as its own shape makes it."""
        part = self.s.bullets.get(el)
        shape = self.deck.picture_size(part) if part else None
        if not shape:
            return None
        high = 0.7 * size
        return Picture(high * shape[0] / shape[1], high, part)

    def layout_rp(self, rp: dict, scale: float, s: Slide) -> dict:
        theme = s.theme
        # autofit's font scale gives whole points, halves rounded up (PowerPoint's PDFs: 22 pt at 92.5 % is 20,
        # 20 pt is 19, 22 pt at 77.5 % is 17)
        size = rp.get("sz", 18.0)
        out = {"sz": max(math.floor(size * scale + 0.5) if scale < 1 else size, 1.0)}
        latin = theme.font(rp.get("latin", "+mn-lt")) or theme.fonts["minor"]["latin"] or "Calibri"
        ea = theme.font(rp.get("ea", "+mn-ea")) or latin
        cs = theme.font(rp.get("cs", "+mn-cs")) or latin
        out["font_ascii"] = out["font_hAnsi"] = latin
        out["font_eastAsia"] = ea
        out["font_cs"] = cs
        table = self.engine.fonts.table
        for name in (latin, ea, cs):
            if name not in table:
                # a typeface that isn't installed: slides are mostly set in sans faces, so a sans stands in
                # unless the name says serif (the font's own table, panose, is in the font, which isn't here)
                low = name.lower()
                serif = "sans" not in low and "gothic" not in low and any(k in low for k in _SERIF)
                table[name] = {"family": "roman" if serif else "swiss"}
                alt = next((v for k, v, _d in WIDE_STAND_INS if low.startswith(k)), None)
                if low in SYMBOL_FONTS:
                    # a missing symbol font stands in as a face no text uses: its glyphs for the symbol range are
                    # the letters', and a shared face would give every such letter the symbol in the text layer
                    # (019: every "u" in the charts read as U+F075 when Wingdings 3 bullets stood in as Arial)
                    alt = "Segoe UI Symbol"
                if alt:
                    table[name]["alt"] = alt
        heavy = self.heavy.get(latin)
        if heavy is None:
            # a heavy face named as a family of its own (Poppins SemiBold, Open Sans ExtraBold) that isn't installed
            # stands in as the bold of its stand-in
            low = latin.lower()
            heavy = self.heavy[latin] = any(k in low for k in ("bold", "black", "heavy", "demi")) and \
                self.engine.fonts._open(latin, False, False) is None
        if heavy:
            out["b"] = out["bCs"] = True
        if rp.get("b"):
            out["b"] = out["bCs"] = True
        if rp.get("i"):
            out["i"] = out["iCs"] = True
        color = rp.get("color", s.colors.scheme_color("tx1"))
        if rp.get("link") is True:
            color = s.colors.scheme_color("hlink")
        if color == "none":
            color = None
            self.unsupported["text with no fill (drawn black)"] += 1
        out["color"] = color
        if rp.get("u") or (rp.get("link") and "u" not in rp):
            out["u"] = True
        if rp.get("strike"):
            out["strike"] = True
        if rp.get("cap") == "all":
            out["caps"] = True
        elif rp.get("cap") == "small":
            out["smallCaps"] = True
        if rp.get("spc"):
            out["spacing"] = rp["spc"]
        if rp.get("kern"):
            out["kern"] = rp["kern"]
        base = rp.get("baseline", 0.0)
        if base > 0:
            out["vert"] = "superscript"
        elif base < 0:
            out["vert"] = "subscript"
        self.keep.append(out)
        return out


def _dash(line: Line):
    if not line.dash:
        return None
    w = max(line.width, 0.5)
    if line.cap:  # round and square ends are part of a dash's length, not added to it
        return [max(v - 1, 0.01) * w if k % 2 == 0 else (v + 1) * w for k, v in enumerate(line.dash)]
    return [v * w for v in line.dash]


def layout(path: str | Path, fonts: FontBook | None = None) -> tuple[list, Painter]:
    deck = Deck(path)
    painter = Painter(deck, fonts)
    return painter.pages(), painter


def posix(part: str) -> str:
    return posixpath.normpath(part)
