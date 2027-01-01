"""OpenDocument presentations (.odp, .otp) drawn as pages: one slide a page, at the slide size.

From ODF 1.3 Part 3: the page layout's size, master pages with their shapes and backgrounds, draw:page with its
drawing-page style (fill, hidden slides, master shapes shown or not, footer, date and slide number shown or not),
shapes (draw:frame, draw:custom-shape with its enhanced geometry, draw:rect, ellipse, line, polyline, polygon, path,
connector, draw:g) placed by svg:x/y/width/height or draw:transform, graphic and presentation styles with their
parents and the default style (fills: solid, gradient, bitmap; strokes: dashes, markers as arrowheads; shadows),
text (text:p, text:h, text:list with list styles and levels, spans, fields), presentation classes and empty
placeholders, pictures (draw:image; SVG with its bitmap beside it), tables (table:table in a frame) and the
replacement pictures of embedded objects.

The reader writes each slide as the PresentationML elements officeport.pptx draws (spTree, spPr, txBody, a:tbl),
so both kinds share the painter, the text layout and the PDF writer. What a deck needs that isn't drawn yet is counted
by name.
"""

from __future__ import annotations

import copy
import math
import re
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

from . import chart as charts
from . import geometry, pptx
from .errors import OfficeportError
from .fonts import FontBook
from .layout import move_op
from .odt import color, length, percent, text_way
from .package import Package
from .pptx import A, P, R
from .sheet import numfmt

SCRIPT = "{urn:oasis:names:tc:opendocument:xmlns:script:1.0}"
OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
STYLE = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
FO = "{urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0}"
SVG = "{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}"
XLINK = "{http://www.w3.org/1999/xlink}"
PRES = "{urn:oasis:names:tc:opendocument:xmlns:presentation:1.0}"
LOEXT = "{urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0}"
DRAWOOO = "{http://openoffice.org/2010/draw}"
NUMBER = "{urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0}"
CHART = "{urn:oasis:names:tc:opendocument:xmlns:chart:1.0}"
CHARTOOO = "{http://openoffice.org/2010/chart}"
CHART_KINDS = {"chart:stock": "line", "chart:bar": "col", "chart:line": "line", "chart:area": "area", "chart:circle": "pie", "chart:ring": "doughnut",
               "chart:scatter": "scatter", "chart:bubble": "bubble", "chart:radar": "radar", "chart:filled-radar": "radar"}
LEGEND = {"end": "r", "start": "l", "top": "t", "bottom": "b", "top-end": "tr"}
PREFIX = {OFFICE: "office", STYLE: "style", TEXT: "text", TABLE: "table", DRAW: "draw", FO: "fo", SVG: "svg",
          XLINK: "xlink", PRES: "presentation", LOEXT: "loext", DRAWOOO: "drawooo", CHART: "chart"}
MIMES = ("application/vnd.oasis.opendocument.presentation", "application/vnd.oasis.opendocument.presentation-template",
         "application/vnd.oasis.opendocument.graphics", "application/vnd.oasis.opendocument.graphics-template")
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
EMU = 12700
MAX_SLIDES = 2000
MAX_DEPTH = 32
MAX_CHAIN = 24
MAX_EQUATIONS = 2000
CLICKS = {"next-page": 1, "previous-page": -1, "first-page": 0, "last-page": 0}  # presentation:action
SHAPES = ("a", "frame", "custom-shape", "rect", "ellipse", "circle", "line", "polyline", "polygon", "path", "connector",
          "g", "measure", "regular-polygon", "caption")
NUM_FORMATS = {"1": "arabic", "a": "alphaLc", "A": "alphaUc", "i": "romanLc", "I": "romanUc", "①, ②, ③, ...": "circleNumDb",
               "一, 二, 三, ...": "ea1Chs", "壹, 贰, 叁, ...": "ea1Chs", "壹, 貳, 參, ...": "ea1Cht",
               "א, ב, ג, ...": "hebrew2", "ก, ข, ค, ...": "thaiAlpha"}
# the ways these schemes write a number, the usual one first (20.1.10.61); the others write it in all of them
NUM_TAILS = {"circleNumDb": ("Plain",), "ea1Chs": ("Period", "Plain"), "ea1Cht": ("Period", "Plain"), "hebrew2": ("Minus",),
             "thaiAlpha": ("Period", "ParenR", "ParenBoth"),
             **dict.fromkeys(("alphaLc", "alphaUc", "romanLc", "romanUc"), ("Period", "ParenR", "ParenBoth"))}
FOOTER_CLASSES = {"footer": "display-footer", "date-time": "display-date-time", "page-number": "display-page-number",
                  "header": "display-header"}


def _q(key: str) -> str:
    """A clark attribute name as prefix:local."""
    if key[0] == "{":
        ns, local = key[1:].split("}", 1)
        return PREFIX.get("{" + ns + "}", ns) + ":" + local
    return key


def _local(el) -> str:
    tag = el.tag if isinstance(el.tag, str) else ""
    return tag.rsplit("}", 1)[-1]


def _emu(v: float) -> str:
    return str(round(max(min(v, 1e7), -1e7) * EMU))


def E(tag: str, attrib: dict | None = None, *children) -> ET.Element:
    el = ET.Element(tag, {k: str(v) for k, v in (attrib or {}).items() if v is not None})
    for c in children:
        if c is not None:
            el.append(c)
    return el


def _family(value: str | None) -> str | None:
    if not value:
        return None
    first = value.split(",")[0].strip().strip("'\"").strip()
    return first or None


def _srgb(rgb: str, alpha: float = 1.0) -> ET.Element:
    el = E(A + "srgbClr", {"val": rgb})
    if alpha < 0.999:
        el.append(E(A + "alpha", {"val": round(max(alpha, 0.0) * 100000)}))
    return el


def _opacity(value: str | None, default: float = 1.0) -> float:
    p = percent(value)
    return min(max(p / 100.0, 0.0), 1.0) if p is not None else default


def _color_effects(g: dict) -> list:
    """A picture's colour mode, luminance and contrast as DrawingML blip effects (grayscl, biLevel, lum), which
    pptx.recolor reads. Watermark is PowerPoint's washout (brightness 70 %, contrast -70 %): LibreOffice reads that
    lum as watermark and writes it back the same way."""
    out = []
    mode = g.get("draw:color-mode")
    if mode == "greyscale":
        out.append(E(A + "grayscl"))
    elif mode == "mono":
        out.append(E(A + "biLevel", {"thresh": 50000}))
    elif mode == "watermark":
        out.append(E(A + "lum", {"bright": 70000, "contrast": -70000}))
    bright = min(max(percent(g.get("draw:luminance")) or 0.0, -100.0), 100.0)
    contrast = min(max(percent(g.get("draw:contrast")) or 0.0, -100.0), 100.0)
    if bright or contrast:
        out.append(E(A + "lum", {"bright": int(bright * 1000), "contrast": int(contrast * 1000)}))
    return out


# --- styles ---------------------------------------------------------------------------------------------------------

class Styles:
    """The deck's styles: automatic styles of content.xml and styles.xml, the common styles, the default styles, list
    styles, font faces and the drawing elements styles name (gradients, markers, dashes, fill images)."""

    def __init__(self, styles_root, content_root):
        self.common: dict = {}
        self.auto: dict = {"content": {}, "styles": {}}
        self.lists: dict = {"content": {}, "styles": {}, "common": {}}
        self.defaults: dict = {}
        self.faces: dict = {}
        self.extra: dict = {}
        self.cache: dict = {}
        self.masters: dict = {}
        self.layouts: dict = {}
        for root, where in ((styles_root, "styles"), (content_root, "content")):
            if root is None:
                continue
            for decls in root.iter(OFFICE + "font-face-decls"):
                for face in decls:
                    name = face.get(STYLE + "name")
                    fam = _family(face.get(SVG + "font-family"))
                    if name and fam:
                        self.faces[name] = fam
            for group in root:
                kind = _local(group)
                if kind == "automatic-styles":
                    self._take(group, self.auto[where], self.lists[where])
                elif kind == "styles":
                    self._take(group, self.common, self.lists["common"])
                elif kind == "master-styles":
                    for m in group.findall(STYLE + "master-page"):
                        self.masters[m.get(STYLE + "name") or ""] = m

    def _take(self, group, table: dict, lists: dict) -> None:
        for el in group:
            kind = _local(el)
            name = el.get(STYLE + "name") or el.get(DRAW + "name")
            if kind == "style":
                table[(el.get(STYLE + "family") or "", name or "")] = el
            elif kind == "default-style":
                self.defaults[el.get(STYLE + "family") or ""] = el
            elif kind == "list-style":
                lists[name or ""] = el
            elif kind == "page-layout":
                self.layouts[name or ""] = el
            elif kind in ("gradient", "marker", "stroke-dash", "fill-image", "opacity", "hatch"):
                self.extra[(kind, name or "")] = el

    def element(self, family: str, name: str | None, where: str):
        if not name:
            return None
        for table in (self.auto[where], self.common, self.auto["styles"]):
            el = table.get((family, name))
            if el is not None:  # an element with no children is false
                return el
        return None

    def chain(self, family: str, name: str | None, where: str) -> list:
        """The style and its parents, the style itself last; the family's default style first."""
        out = []
        el = self.element(family, name, where)
        seen = set()
        while el is not None and len(out) < MAX_CHAIN and id(el) not in seen:
            seen.add(id(el))
            out.append(el)
            parent = el.get(STYLE + "parent-style-name")
            el = self.common.get((family, parent)) if parent else None
        default = self.defaults.get("graphic" if family == "presentation" else family)
        if default is not None:
            out.append(default)
        return out[::-1]

    def resolved(self, family: str, name: str | None, where: str, base: dict | None = None) -> dict:
        """{"g": graphic properties, "p": paragraph properties, "t": text properties} of a style with its parents,
        laid over `base`."""
        key = (family, name, where, id(base) if base is not None else None)
        found = self.cache.get(key)
        if found is not None:
            return found
        out = {"g": dict(base["g"]) if base else {}, "p": dict(base["p"]) if base else {},
               "t": dict(base["t"]) if base else {}}
        for el in self.chain(family, name, where) if base is None else self.chain_own(family, name, where):
            self.lay(el, out)
        self.cache[key] = out
        if base is not None:
            self.cache[key + ("keep",)] = base  # keeps id(base) unique while the entry lives
        return out

    def chain_own(self, family: str, name: str | None, where: str) -> list:
        """For styles laid over a base: the style and the parents that aren't the base's (all of them, parents
        first, without the family's default)."""
        ch = self.chain(family, name, where)
        default = self.defaults.get("graphic" if family == "presentation" else family)
        return [el for el in ch if el is not default]

    def lay(self, el, out: dict) -> None:
        for child in el:
            kind = _local(child)
            if kind == "graphic-properties":
                for k, v in child.attrib.items():
                    out["g"][_q(k)] = v
                lst = child.get(TEXT + "list-style-name")
                if lst:
                    out["g"]["list"] = lst
            elif kind == "paragraph-properties":
                para_into(child, out["p"])
                for k, v in child.attrib.items():
                    q = _q(k)
                    if q.startswith("fo:border"):  # a table cell's borders
                        out["g"][q] = v
            elif kind == "text-properties":
                text_into(child, out["t"], self.faces)
            elif kind == "drawing-page-properties":
                for k, v in child.attrib.items():
                    out["g"][_q(k)] = v
        lst = el.get(STYLE + "list-style-name")
        if lst:
            out["g"]["list"] = lst

    def list_style(self, name: str | None, where: str):
        if not name:
            return None
        for table in (self.lists[where], self.lists["common"], self.lists["styles"]):
            el = table.get(name)
            if el is not None:
                return el
        return None


def text_into(el, out: dict, faces: dict) -> None:
    """Text properties (ODF 20.3) laid over `out`, in the reader's own names."""
    for k, v in el.attrib.items():
        q = _q(k)
        if q == "fo:font-size":
            p = percent(v)
            if p is not None:
                out["size"] = out.get("size", 18.0) * p / 100.0
            else:
                size = length(v)
                if size is not None and size > 0:
                    out["size"] = min(size, 4000.0)
        elif q == "style:font-name":
            if v in faces:
                out["family"] = faces[v]
        elif q == "fo:font-family":
            fam = _family(v)
            if fam:
                out["family"] = fam
        elif q in ("style:font-name-asian", "style:font-name-complex"):
            if v in faces:
                out["ea" if q.endswith("asian") else "cs"] = faces[v]
        elif q == "fo:font-weight":
            out["bold"] = v == "bold" or (v.isdigit() and int(v) >= 600)
        elif q == "fo:font-style":
            out["italic"] = v in ("italic", "oblique")
        elif q == "style:text-underline-style":
            out["underline"] = v != "none"
        elif q == "style:text-line-through-style":
            out["strike"] = v != "none"
        elif q == "fo:color":
            c = color(v)
            if c:
                out["color"] = c
        elif q == "style:text-position":
            first = v.split()[0] if v.split() else "0%"
            if first == "super":
                out["baseline"] = 33.0
            elif first == "sub":
                out["baseline"] = -33.0
            else:
                p = percent(first)
                out["baseline"] = min(max(p, -100.0), 100.0) if p is not None else 0.0
        elif q == "fo:letter-spacing":
            sp = length(v)
            out["spacing"] = sp if sp is not None else 0.0
        elif q == "fo:text-transform":
            if v == "uppercase":
                out["caps"] = "all"
            elif v == "none":
                out.pop("caps", None)
        elif q == "fo:font-variant":
            if v == "small-caps":
                out["caps"] = "small"
            elif out.get("caps") == "small":
                out.pop("caps", None)


def para_into(el, out: dict) -> None:
    """Paragraph properties (ODF 20.2) laid over `out`, in the reader's own names."""
    for k, v in el.attrib.items():
        q = _q(k)
        if q == "fo:text-align":
            out["align"] = {"start": "l", "left": "l", "end": "r", "right": "r", "center": "ctr",
                            "justify": "just"}.get(v, "l")
        elif q in ("fo:margin-left", "fo:text-indent", "fo:margin-top", "fo:margin-bottom"):
            n = length(v)
            if n is not None:
                out[q[3:]] = n
        elif q == "fo:line-height":
            p = percent(v)
            if p is not None:
                out["line"] = ("pct", min(max(p / 100.0, 0.1), 10.0))
            elif v == "normal":
                out["line"] = ("pct", 1.0)
            elif length(v) is not None:
                out["line"] = ("pts", length(v))
        elif q == "style:line-height-at-least":
            n = length(v)
            if n:
                out["line"] = ("pts", n)
        elif q == "style:writing-mode":
            out["writing"] = v
        elif q == "style:tab-stop-distance":
            n = length(v)
            if n and n > 0:
                out["tab-distance"] = n
    stops = el.find(STYLE + "tab-stops")
    if stops is not None:
        tabs = []
        for t in stops.findall(STYLE + "tab-stop")[:64]:
            pos = length(t.get(STYLE + "position"))
            if pos is not None:
                tabs.append((pos, {"center": "ctr", "right": "r", "char": "dec"}.get(t.get(STYLE + "type") or "", "l")))
        out["tabs"] = tabs


# --- the enhanced geometry of custom shapes (ODF 19.145-19.171) ------------------------------------------------------

_TOKEN = re.compile(r"\s*(\?[A-Za-z0-9_]+|\$[0-9]+|[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?|[A-Za-z][A-Za-z0-9]*|[-+*/(),])")
_FUNCS = {"abs": abs, "sqrt": lambda x: math.sqrt(max(x, 0.0)), "sin": math.sin, "cos": math.cos, "tan": math.tan,
          "atan": math.atan, "atan2": math.atan2, "min": min, "max": max,
          "if": lambda c, a, b: a if c > 0 else b}


class Formula:
    """Evaluates draw:formula expressions: numbers, ?name equations, $n modifiers, functions and identifiers."""

    def __init__(self, names: dict, equations: dict, modifiers: list):
        self.names = names
        self.equations = equations
        self.modifiers = modifiers
        self.values: dict = {}
        self.busy: set = set()

    def ref(self, token: str) -> float:
        if token[0] == "$":
            k = int(token[1:])
            return self.modifiers[k] if k < len(self.modifiers) else 0.0
        name = token[1:]
        if name in self.values:
            return self.values[name]
        if name in self.busy or name not in self.equations or len(self.busy) > 200:
            return 0.0
        self.busy.add(name)
        try:
            v = self.eval(self.equations[name])
        finally:
            self.busy.discard(name)
        self.values[name] = v
        return v

    def eval(self, text: str) -> float:
        tokens = []
        pos = 0
        while pos < len(text):
            m = _TOKEN.match(text, pos)
            if m is None:
                if text[pos:].strip() == "":
                    break
                raise ValueError("bad formula")
            tokens.append(m.group(1))
            pos = m.end()
        self.tokens, self.k = tokens[:400], 0
        try:
            v = self.sum()
        except (ZeroDivisionError, OverflowError, IndexError):
            return 0.0
        return v if math.isfinite(v) else 0.0

    def peek(self):
        return self.tokens[self.k] if self.k < len(self.tokens) else None

    def sum(self) -> float:
        v = self.product()
        while self.peek() in ("+", "-"):
            op = self.tokens[self.k]
            self.k += 1
            w = self.product()
            v = v + w if op == "+" else v - w
        return v

    def product(self) -> float:
        v = self.unary()
        while self.peek() in ("*", "/"):
            op = self.tokens[self.k]
            self.k += 1
            w = self.unary()
            v = v * w if op == "*" else (v / w if w else 0.0)
        return v

    def unary(self) -> float:
        if self.peek() == "-":
            self.k += 1
            return -self.unary()
        if self.peek() == "+":
            self.k += 1
            return self.unary()
        return self.atom()

    def atom(self) -> float:
        t = self.peek()
        if t is None:
            return 0.0
        self.k += 1
        if t == "(":
            v = self.sum()
            if self.peek() == ")":
                self.k += 1
            return v
        if t[0] in "?$":
            return self.ref(t)
        if t[0].isdigit() or t[0] == ".":
            return float(t)
        if t in _FUNCS and self.peek() == "(":
            self.k += 1
            args = [self.sum()]
            while self.peek() == ",":
                self.k += 1
                args.append(self.sum())
            if self.peek() == ")":
                self.k += 1
            try:
                return float(_FUNCS[t](*args))
            except (TypeError, ValueError):
                return 0.0
        if t == "pi":
            return math.pi
        return float(self.names.get(t, 0.0))


SHADED = {"H": "darken", "I": "darkenLess", "J": "lighten", "K": "lightenLess"}


def enhanced_paths(geom, sub_sizes: list) -> list | None:
    """An enhanced geometry's path as a:path elements (in their own path space), or None when it has none."""
    path = geom.get(DRAWOOO + "enhanced-path") or geom.get(DRAW + "enhanced-path")  # LibreOffice's has shades and arcs too
    if not path:
        return None
    box = [float(x) for x in re.findall(r"-?[0-9.]+(?:[eE][-+]?[0-9]+)?", geom.get(SVG + "viewBox") or "")][:4]
    vw, vh = (box[2], box[3]) if len(box) == 4 else (21600.0, 21600.0)
    left, top = (box[0], box[1]) if len(box) == 4 else (0.0, 0.0)
    equations = {}
    for eq in geom.findall(DRAW + "equation")[:MAX_EQUATIONS]:
        equations[eq.get(DRAW + "name") or ""] = eq.get(DRAW + "formula") or "0"
    mods = []
    for x in (geom.get(DRAW + "modifiers") or "").split()[:64]:
        try:
            mods.append(float(x))
        except ValueError:
            mods.append(0.0)
    tokens = re.findall(r"[A-Za-z]|\?[A-Za-z0-9_]+|\$[0-9]+|-?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?", path)[:20000]
    out = []
    k = 0
    sub = 0

    def size_of(i):
        if i < len(sub_sizes):
            return sub_sizes[i]
        if sub_sizes:
            return sub_sizes[-1]
        return (vw, vh)

    w, h = size_of(0)
    names = {"left": left, "top": top, "right": left + w, "bottom": top + h, "width": w, "height": h,
             "logwidth": w, "logheight": h, "xstretch": 0, "ystretch": 0, "hasstroke": 1, "hasfill": 1}
    f = Formula(names, equations, mods)
    current = None
    cmd = "M"
    fill, stroke = True, True

    def start():
        nonlocal current
        current = []

    def num(t):
        if t[0] in "?$":
            return f.ref(t)
        return float(t)

    start()
    while k < len(tokens):
        t = tokens[k]
        if t.isalpha():
            cmd = t
            k += 1
            if cmd in ("Z",):
                current.append(E(A + "close"))
                continue
            if cmd == "N":
                if current:
                    out.append((current, fill, stroke, w, h))
                sub += 1
                w, h = size_of(sub)
                names.update(width=w, height=h, logwidth=w, logheight=h, right=left + w, bottom=top + h)
                f.values.clear()
                start()
                fill, stroke = True, True
                continue
            if cmd == "F":
                fill = False
                continue
            if cmd in SHADED:
                fill = SHADED[cmd]
                continue
            if cmd == "S":
                stroke = False
                continue
            continue
        need = {"M": 2, "L": 2, "C": 6, "Q": 4, "G": 4, "T": 6, "U": 6, "A": 8, "B": 8, "W": 8, "V": 8, "X": 2,
                "Y": 2}.get(cmd, 2)
        args = tokens[k:k + need]
        k += need
        if len(args) < need:
            break
        try:
            v = [num(a) for a in args]
        except ValueError:
            v = [0.0] * need
        pt = lambda x, y: E(A + "pt", {"x": f"{x - left:.3f}", "y": f"{y - top:.3f}"})
        if cmd == "M":
            current.append(E(A + "moveTo", None, pt(v[0], v[1])))
            cmd = "L"
        elif cmd in ("L", "X", "Y"):
            current.append(E(A + "lnTo", None, pt(v[0], v[1])))
        elif cmd == "C":
            current.append(E(A + "cubicBezTo", None, pt(v[0], v[1]), pt(v[2], v[3]), pt(v[4], v[5])))
        elif cmd == "Q":
            current.append(E(A + "quadBezTo", None, pt(v[0], v[1]), pt(v[2], v[3])))
        elif cmd == "G":
            current.append(E(A + "arcTo", {"wR": f"{v[0]:.3f}", "hR": f"{v[1]:.3f}", "stAng": int(v[2] * 60000),
                                           "swAng": int(v[3] * 60000)}))
        else:
            # the ellipse and arc commands: a straight line to where they end, counted
            current.append(E(A + "lnTo", None, pt(v[-2], v[-1])))
    if current:
        out.append((current, fill, stroke, w, h))
    paths = []
    for segs, fl, st, pw, ph in out[:500]:
        if pw <= 0 or ph <= 0:
            # no path space given: the path's own extent
            xs = [float(e.get("x")) for s in segs for e in s.iter(A + "pt")] or [1.0]
            ys = [float(e.get("y")) for s in segs for e in s.iter(A + "pt")] or [1.0]
            pw, ph = (pw if pw > 0 else max(max(xs), 1e-6)), (ph if ph > 0 else max(max(ys), 1e-6))
        a = {"w": f"{max(pw, 1e-6):.3f}", "h": f"{max(ph, 1e-6):.3f}"}
        if not fl or isinstance(fl, str):
            a["fill"] = fl or "none"
        if not st:
            a["stroke"] = "0"
        paths.append(E(A + "path", a, *segs))
    return paths


# --- the deck ------------------------------------------------------------------------------------------------------

class OdpDeck(pptx.Deck):
    """An OpenDocument presentation read into PresentationML parts that officeport.pptx.Painter draws."""

    def __init__(self, path: str | Path):
        self.pkg = Package(path)
        self.cache: dict = {}
        self.themes: dict = {}
        self.unsupported: Counter = Counter()
        self.table_styles: dict = {}
        self.default_style_el = None
        mime = self.pkg.read("mimetype").decode("ascii", "replace").strip() if self.pkg.has("mimetype") else ""
        if not self.pkg.has("content.xml") or (mime and mime not in MIMES):
            raise OfficeportError("Not an OpenDocument presentation or drawing")
        content = self.pkg.xml("content.xml")
        styles_root = self.pkg.xml("styles.xml") if self.pkg.has("styles.xml") else None
        # a presentation's pages sit under office:presentation, a drawing's (.odg, .otg) under office:drawing
        pres = content.find(OFFICE + "body/" + OFFICE + "presentation")
        if pres is None:
            pres = content.find(OFFICE + "body/" + OFFICE + "drawing")
        if pres is None:
            raise OfficeportError("Not an OpenDocument presentation or drawing (no presentation or drawing body)")
        self.styles = Styles(styles_root, content)
        self.footers = {}
        for decl in pres:
            kind = _local(decl)
            if kind in ("footer-decl", "header-decl", "date-time-decl"):
                self.footers[(kind, decl.get(PRES + "name") or "")] = (decl, "".join(decl.itertext()))
        self.tab_distance = self.settings_tab()
        self.width, self.height = 720.0, 540.0
        self.sizes: list = []  # each page's size (a drawing's pages may differ), from its master page's layout
        self.rid = 0
        self.masters_done: dict = {}
        self.charts: dict = {}  # an object's folder -> (officeport.chart Chart, its points' colours)
        self.notes: dict = {}  # slide part -> its speaker notes' paragraphs (text only)
        self.slides = []
        self.main = "content.xml"
        pages = pres.findall(DRAW + "page")[:MAX_SLIDES]
        fallback = next(iter(self.styles.masters.values()), None)
        for page in pages:
            master = self.styles.masters.get(page.get(DRAW + "master-page-name") or "")
            if master is None:  # an element with no children is false
                master = fallback
            self.sizes.append(self.page_size(master))
        self.page_parts = {}  # a page's name -> its part, for links to it
        for number, page in enumerate(pages, 1):
            for name in (page.get(DRAW + "name"), f"page{number}", f"Slide {number}"):
                if name:
                    self.page_parts.setdefault(name, f"odp/slide{number}.xml")
        if self.sizes:
            self.width, self.height = self.sizes[0]
        for number, page in enumerate(pages, 1):
            part = f"odp/slide{number}.xml"
            self.build_slide(page, part, number)
            self.slides.append(part)

    def settings_tab(self) -> float:
        """The tab distance LibreOffice keeps in the settings (1/100 mm), in points; its own is half an inch."""
        try:
            settings = self.pkg.xml("settings.xml") if self.pkg.has("settings.xml") else None
        except OfficeportError:
            settings = None
        for item in settings.iter() if settings is not None else ():
            if any(k.endswith("}name") and v == "DefaultTabStop" for k, v in item.attrib.items()):
                text = (item.text or "").strip()
                if text.isdigit() and 0 < int(text) < 100000:
                    return int(text) * 72 / 2540
        return 36.0

    def page_size(self, master) -> tuple[float, float]:
        """A master page's page layout size in points (720 by 540 when it names none)."""
        pl = self.styles.layouts.get(master.get(STYLE + "page-layout-name") or "") if master is not None else None
        props = pl.find(STYLE + "page-layout-properties") if pl is not None else None
        if props is None:
            return 720.0, 540.0
        return (min(max(length(props.get(FO + "page-width"), 720.0), 72.0), 14400.0),
                min(max(length(props.get(FO + "page-height"), 540.0), 72.0), 14400.0))

    def xml(self, part: str):
        found = self.cache.get(("x", part))
        if found is None:
            raise OfficeportError(f"The presentation lacks the part {part}")
        return found

    def rels(self, part: str) -> dict:
        return self.cache.get(("r", part), {})

    def theme(self, part):
        if None not in self.themes:
            self.themes[None] = pptx.Theme(None)
        return self.themes[None]

    # --- slides and masters --------------------------------------------------------------------------------

    def build_slide(self, page, part: str, number: int) -> None:
        rels: dict = {}
        dp = self.styles.resolved("drawing-page", page.get(DRAW + "style-name"), "content")["g"]
        master_name = page.get(DRAW + "master-page-name") or ""
        master_part = self.build_master(master_name)
        layout_part = master_part.replace("master", "layout")
        rels["rLayout"] = (REL + "slideLayout", layout_part)
        tree = E(P + "spTree")
        sld = E(P + "sld", None, E(P + "cSld", None, tree))
        if dp.get("presentation:visibility") == "hidden":
            sld.set("show", "0")
        if dp.get("presentation:background-objects-visible") == "false":
            sld.set("showMasterSp", "0")
        bg = self.background(dp, rels) if dp.get("presentation:background-visible") != "false" else None
        if dp.get("presentation:background-visible") == "false":
            bg = E(P + "bg", None, E(P + "bgPr", None, E(A + "solidFill", None, _srgb("FFFFFF"))))
        if bg is not None:
            sld[0].insert(0, bg)
        ctx = {"where": "content", "rels": rels, "number": number, "page": page}
        # the master's footer, date and slide number, as this slide shows them
        master = self.styles.masters.get(master_name)
        if master is not None and dp.get("presentation:background-objects-visible") != "false":
            mctx = {"where": "styles", "rels": rels, "number": number, "page": page}
            for el in master:
                cls = el.get(PRES + "class")
                if cls in FOOTER_CLASSES and dp.get("presentation:" + FOOTER_CLASSES[cls]) == "true":
                    self.add(el, tree, mctx, 0, footer=True)
                elif not cls and _numbered(el):
                    self.add(el, tree, mctx, 0)  # a master shape showing the slide number: drawn per slide
        for el in page:
            self.add(el, tree, ctx, 0)
        # speaker notes (presentation:notes), not drawn: their paragraphs' text, for the .pptx writer
        for notes in page.findall(PRES + "notes"):
            for frame in notes.iter(DRAW + "frame"):
                if frame.get(PRES + "class") == "notes":
                    paras = ["".join(p.itertext()) for p in frame.iter() if p.tag in (TEXT + "p", TEXT + "h")]
                    if any(t.strip() for t in paras):
                        self.notes[part] = paras[:5000]
        self.cache[("x", part)] = sld
        self.cache[("r", part)] = rels

    def build_master(self, name: str) -> str:
        found = self.masters_done.get(name)
        if found:
            return found
        k = len(self.masters_done) + 1
        part, layout = f"odp/master{k}.xml", f"odp/layout{k}.xml"
        self.masters_done[name] = part
        rels: dict = {}
        tree = E(P + "spTree")
        root = E(P + "sldMaster", None, E(P + "cSld", None, tree))
        master = self.styles.masters.get(name)
        if master is not None:
            dp = self.styles.resolved("drawing-page", master.get(DRAW + "style-name"), "styles")["g"]
            bg = self.background(dp, rels)
            if bg is not None:
                root[0].insert(0, bg)
            ctx = {"where": "styles", "rels": rels, "number": 0, "page": master}
            for el in master:
                if el.get(PRES + "class") or _numbered(el):
                    continue  # the master's placeholders are prompts, not drawn (the footer ones are, per slide)
                self.add(el, tree, ctx, 0)
        self.cache[("x", part)] = root
        self.cache[("r", part)] = rels
        self.cache[("x", layout)] = E(P + "sldLayout", None, E(P + "cSld", None, E(P + "spTree")))
        self.cache[("r", layout)] = {"rMaster": (REL + "slideMaster", part)}
        return part

    def background(self, g: dict, rels: dict):
        fill = g.get("draw:fill")
        if not fill or fill == "none":
            return None
        children = self.fill(g, rels)
        if not children:
            return None
        return E(P + "bg", None, E(P + "bgPr", None, *children))

    def image_rel(self, href: str | None, rels: dict) -> str | None:
        if not href or href.startswith(("http:", "https:", "file:", "/", "\\")) or ":" in href.split("/")[0]:
            if href:
                self.unsupported["linked pictures (not drawn)"] += 1
            return None
        name = href.removeprefix("./")
        if not self.pkg.has(name):
            self.unsupported["pictures missing from the file"] += 1
            return None
        self.rid += 1
        rid = f"rImg{self.rid}"
        rels[rid] = (REL + "image", name)
        return rid

    # --- fills and lines -----------------------------------------------------------------------------------

    def fill(self, g: dict, rels: dict) -> list:
        """The DrawingML fill element of graphic properties: [noFill], [solidFill], [gradFill], [blipFill] or []."""
        kind = g.get("draw:fill")
        alpha = _opacity(g.get("draw:opacity"))
        if g.get("draw:opacity-name"):
            alpha = self.opacity(g.get("draw:opacity-name"), alpha)
        if kind in (None, "none"):
            return [E(A + "noFill")] if kind == "none" else []
        if kind == "solid":
            return [E(A + "solidFill", None, _srgb(color(g.get("draw:fill-color")) or "729FCF", alpha))]
        if kind == "gradient":
            grad = self.styles.extra.get(("gradient", g.get("draw:fill-gradient-name") or ""))
            if grad is None:
                return [E(A + "solidFill", None, _srgb(color(g.get("draw:fill-color")) or "729FCF", alpha))]
            return [self.gradient(grad, alpha)]
        if kind == "bitmap":
            img = self.styles.extra.get(("fill-image", g.get("draw:fill-image-name") or ""))
            rid = self.image_rel(img.get(XLINK + "href") if img is not None else None, rels)
            if rid is None:
                return []
            blip = E(A + "blip", {R + "embed": rid})
            if alpha < 0.999:
                blip.append(E(A + "alphaModFix", {"amt": int(alpha * 100000)}))
            tile = g.get("style:repeat") == "repeat"
            return [E(A + "blipFill", None, blip, E(A + "tile") if tile else E(A + "stretch", None, E(A + "fillRect")))]
        if kind == "hatch":
            self.unsupported["hatch fills (drawn in their background colour)"] += 1
            c = color(g.get("draw:fill-color"))
            if g.get("draw:fill-hatch-solid") == "true" and c:
                return [E(A + "solidFill", None, _srgb(c, alpha))]
            return [E(A + "noFill")]
        return []

    def opacity(self, name: str, alpha: float) -> float:
        """A transparency gradient (draw:opacity, ODF 1.3 16.43) as the one opacity the painter draws a fill with: its
        least opaque point, as a PowerPoint gradient with alpha stops is drawn (pptx.Painter.paint_fill)."""
        el = self.styles.extra.get(("opacity", name))
        if el is None:
            return alpha
        self.unsupported["transparency gradients (drawn at their clearest)"] += 1
        values = []
        for st in el.findall(LOEXT + "opacity-stop")[:64]:
            values.append(min(max(_float(st.get(SVG + "stop-opacity") or "1"), 0.0), 1.0))
        if not values:
            values = [_opacity(el.get(DRAW + "start"), 1.0), _opacity(el.get(DRAW + "end"), 1.0)]
        return alpha * min(values)

    def gradient(self, grad, alpha: float) -> ET.Element:
        style = grad.get(DRAW + "style") or "linear"
        start = color(grad.get(DRAW + "start-color")) or "000000"
        end = color(grad.get(DRAW + "end-color")) or "FFFFFF"
        stops = []
        for st in grad.findall(LOEXT + "gradient-stop")[:64]:
            try:
                off = min(max(float(st.get(SVG + "offset") or "0"), 0.0), 1.0)
            except ValueError:
                off = 0.0
            stops.append((off, color(st.get(LOEXT + "color-value")) or start))
        if not stops:
            stops = [(0.0, start), (1.0, end)]
        border = (percent(grad.get(DRAW + "border")) or 0.0) / 100.0
        raw = grad.get(DRAW + "angle") or "0"
        m = re.match(r"\s*(-?[0-9.]+)\s*(deg|rad|grad)?", raw)
        ang = float(m.group(1)) if m else 0.0
        unit = m.group(2) if m else None
        ang = ang if unit == "deg" else math.degrees(ang) if unit == "rad" else ang * 0.9 if unit == "grad" else ang / 10
        if style == "axial":  # from the middle out to both sides
            near = 1 - border
            stops = [(0.5 - o * near / 2, c) for o, c in reversed(stops)] + [(0.5 + o * near / 2, c) for o, c in stops]
        if border > 0 and style == "linear":
            stops = [(border + o * (1 - border), c) for o, c in stops]
            stops.insert(0, (0.0, stops[0][1]))
        gs = E(A + "gsLst")
        for off, c in sorted(stops if style in ("linear", "axial") else [(1 - o, c) for o, c in stops]):
            gs.append(E(A + "gs", {"pos": int(off * 100000)}, _srgb(c, alpha)))
        if style in ("linear", "axial"):
            return E(A + "gradFill", None, gs, E(A + "lin", {"ang": int(((90 - ang) % 360) * 60000)}))
        path = "rect" if style in ("square", "rectangular") else "circle"
        return E(A + "gradFill", None, gs, E(A + "path", {"path": path}))

    def line(self, g: dict) -> ET.Element:
        stroke = g.get("draw:stroke", "none")
        if stroke == "none":
            return E(A + "ln", None, E(A + "noFill"))
        width = length(g.get("svg:stroke-width"), 0.0) or 0.0
        ln = E(A + "ln", {"w": _emu(min(width, 200.0))})
        cap = g.get("svg:stroke-linecap")
        if cap in ("round", "square"):
            ln.set("cap", "rnd" if cap == "round" else "sq")
        ln.append(E(A + "solidFill", None, _srgb(color(g.get("svg:stroke-color")) or "000000",
                                                  _opacity(g.get("svg:stroke-opacity")))))
        if stroke == "dash":
            ln.append(self.dash(g.get("draw:stroke-dash"), max(width, 0.75), cap in ("round", "square")))
        for end, tag in (("start", "headEnd"), ("end", "tailEnd")):
            name = g.get(f"draw:marker-{end}")
            if not name:
                continue
            marker = self.styles.extra.get(("marker", name))
            label = (name + " " + ((marker.get(DRAW + "display-name") or "") if marker is not None else "")).lower()
            kind = "oval" if ("oval" in label or "circle" in label) else "diamond" if ("diamond" in label or "square" in label) \
                else "stealth" if "stealth" in label else "arrow" if ("open" in label or "line" in label) else "triangle"
            mw = length(g.get(f"draw:marker-{end}-width"), max(width, 0.75) * 3) or 0.0
            ratio = mw / max(width, 0.75)
            view = (marker.get(SVG + "viewBox") or "").split() if marker is not None else []
            tall = _float(view[3]) / _float(view[2]) if len(view) == 4 and _float(view[2]) > 0 else 1.0
            across, along = ("sm" if r <= 2.5 else "med" if r <= 4.5 else "lg" for r in (ratio, ratio * (tall or 1.0)))
            ln.append(E(A + tag, {"type": kind, "w": across, "len": along}))
        return ln

    def dash(self, name: str | None, width: float, capped: bool = False) -> ET.Element:
        """A stroke's dashes: DrawingML's own where they are the same, else their lengths. `capped`: its ends are round or
        square, which ODF adds to each dash and DrawingML counts in it."""
        el = self.styles.extra.get(("stroke-dash", name or ""))
        if el is None:
            return E(A + "prstDash", {"val": "dash"})

        def size(key):
            v = el.get(DRAW + key)
            p = percent(v)
            return (p / 100.0 * width) if p is not None else (length(v, width) or width)

        dots1, dots2 = int(el.get(DRAW + "dots1") or 0), int(el.get(DRAW + "dots2") or 0)
        l1, l2, gap = (size(k) / width for k in ("dots1-length", "dots2-length", "distance"))
        steps = [(n, gap) for count, n in ((dots1, l1), (dots2, l2)) for _ in range(min(count, 8))][:8] or [(1.0, 1.0)]
        steps = [(max(a, 0.0) + 1, max(b - 1, 0.0)) if capped else (a, b) for a, b in steps]
        flat = [v for step in steps for v in step]
        for known, dashes in pptx.DASHES.items():
            if len(dashes) == len(flat) and all(abs(a - b) < 0.06 for a, b in zip(dashes, flat, strict=True)):
                return E(A + "prstDash", {"val": known})
        return E(A + "custDash", None, *(E(A + "ds", {"d": round(a * 100000), "sp": round(b * 100000)}) for a, b in steps))

    def shadow(self, g: dict):
        if g.get("draw:shadow") != "visible":
            return None
        if g.get("draw:fill") in (None, "none") or _opacity(g.get("draw:opacity")) < 0.999 or g.get("draw:opacity-name"):
            # the painter draws a shadow as the shape's outline filled: under a see-through shape that would darken
            # the shape itself, which a shadow seen only around it doesn't
            return None
        dx = length(g.get("draw:shadow-offset-x"), 0.0) or 0.0
        dy = length(g.get("draw:shadow-offset-y"), 0.0) or 0.0
        blur = length(g.get("loext:shadow-blur"), 0.0) or 0.0
        shd = E(A + "outerShdw", {"dist": _emu(math.hypot(dx, dy)), "dir": int((math.degrees(math.atan2(dy, dx)) % 360) * 60000),
                                  "blurRad": _emu(blur)},
                _srgb(color(g.get("draw:shadow-color")) or "808080", _opacity(g.get("draw:shadow-opacity"))))
        return E(A + "effectLst", None, shd)

    # --- shapes --------------------------------------------------------------------------------------------

    def box(self, el) -> tuple | None:
        return box_of(el)

    def xfrm(self, box: tuple, tag: str = A + "xfrm", flip_h: bool = False, flip_v: bool = False) -> ET.Element:
        x, y, w, h, rot, flip = box
        el = E(tag, None, E(A + "off", {"x": _emu(x), "y": _emu(y)}), E(A + "ext", {"cx": _emu(max(w, 0.0)), "cy": _emu(max(h, 0.0))}))
        if rot:
            el.set("rot", str(round(rot * 60000) % 21600000))
        if flip_h:
            el.set("flipH", "1")
        if flip_v != flip:
            el.set("flipV", "1")
        return el

    def add(self, el, tree, ctx: dict, depth: int, footer: bool = False) -> None:
        kind = _local(el)
        if kind not in SHAPES:
            return
        if depth > MAX_DEPTH:
            self.unsupported["groups nested too deep"] += 1
            return
        if el.get(PRES + "placeholder") == "true" and not footer:
            return  # an empty placeholder: a prompt, not drawn
        if el.get(PRES + "class") in ("notes", "handout"):
            return
        ctx = dict(ctx, pres_style=el.get(PRES + "style-name"))
        made = len(tree)
        try:
            if kind == "a":  # a link around a shape or picture
                for child in el:
                    self.add(child, tree, ctx, depth + 1)
            elif kind == "g":
                grp = E(P + "grpSp", None, E(P + "grpSpPr"))
                for child in el:
                    self.add(child, grp, ctx, depth + 1)
                tree.append(grp)
            elif kind == "frame":
                self.frame(el, tree, ctx, footer)
            elif kind in ("line", "connector"):
                self.line_shape(el, tree, ctx)
            else:
                self.shape(el, tree, ctx, kind)
        except (ValueError, TypeError, ArithmeticError, IndexError, KeyError, AttributeError):
            self.unsupported["shapes that could not be read"] += 1
        target = el.get(XLINK + "href") if kind == "a" else self.clicked(el, ctx)
        click = self.click(target, ctx) if target and len(tree) > made else None
        if click is not None:
            for shape in tree[made:]:
                nv = {"grpSp": "nvGrpSpPr", "pic": "nvPicPr", "graphicFrame": "nvGraphicFramePr", "cxnSp": "nvCxnSpPr"}.get(
                    _local(shape), "nvSpPr")
                if shape.find(P + nv) is None:
                    shape.insert(0, E(P + nv, None, E(P + "cNvPr", {"id": "0", "name": ""}), E(P + "nvPr")))
                props = shape.find(P + nv + "/" + P + "cNvPr")
                if props is not None and props.find(A + "hlinkClick") is None:
                    props.append(copy.deepcopy(click))

    def click(self, target: str, ctx: dict):
        """A link's element: to a page by its name, or to an address (one level up from the package is the
        presentation's own folder)."""
        if target.startswith("#"):
            target = "#" + target[1:].removesuffix("|outline")
        return pptx.click(ctx["rels"], target.removeprefix("../"), self.page_parts)

    def clicked(self, el, ctx: dict) -> str | None:
        """Where a click on a shape goes (ODF 1.3 10.6); None for what needs the slide show, runs or plays something."""
        for listener in el.iterfind(OFFICE + "event-listeners/" + PRES + "event-listener"):
            if (listener.get(SCRIPT + "event-name") or "").rpartition(":")[2] not in ("click", "on-click"):
                continue
            action = listener.get(PRES + "action")
            if action == "show":
                return listener.get(XLINK + "href")
            if action in CLICKS:
                parts = sorted(set(self.page_parts.values()), key=lambda p: int(p[9:-4]))
                here = f"odp/slide{ctx.get('number')}.xml"
                if action in ("first-page", "last-page"):
                    part = parts[0 if action == "first-page" else -1]
                elif here in parts and 0 <= parts.index(here) + CLICKS[action] < len(parts):
                    part = parts[parts.index(here) + CLICKS[action]]
                else:
                    return None
                return "#" + next(name for name, p in self.page_parts.items() if p == part)
        return None

    def style_of(self, el, ctx: dict) -> dict:
        pres = el.get(PRES + "style-name")
        if pres:
            return self.styles.resolved("presentation", pres, ctx["where"])
        return self.styles.resolved("graphic", el.get(DRAW + "style-name"), ctx["where"])

    def sp(self, box, geom, style: dict, ctx: dict, text_el=None, flip_h=False, flip_v=False) -> ET.Element:
        g = style["g"]
        sp_pr = E(P + "spPr", None, self.xfrm(box, flip_h=flip_h, flip_v=flip_v), geom, *self.fill(g, ctx["rels"]),
                  self.line(g), self.shadow(g))
        sp = E(P + "sp", None, sp_pr)
        if text_el is not None:
            body = self.text_body(text_el, style, ctx, P + "txBody")
            if body is not None:
                sp.append(body)
        return sp

    def shape(self, el, tree, ctx: dict, kind: str) -> None:
        box = self.box(el)
        style = self.style_of(el, ctx)
        flip_h = flip_v = False
        geom = E(A + "prstGeom", {"prst": "rect"})
        if kind in ("ellipse", "circle"):
            geom = E(A + "prstGeom", {"prst": "ellipse"})
            if el.get(DRAW + "kind") not in (None, "full"):
                self.unsupported["ellipse arcs and sections (drawn whole)"] += 1
        elif kind == "rect":
            r = length(el.get(DRAW + "corner-radius"), 0.0) or 0.0
            if r > 0 and min(box[2], box[3]) > 0:
                geom = E(A + "prstGeom", {"prst": "roundRect"}, E(A + "avLst", None, E(A + "gd", {
                    "name": "adj", "fmla": f"val {int(min(r / min(box[2], box[3]), 0.5) * 100000)}"})))
        elif kind in ("polyline", "polygon", "path"):
            geom = self.svg_geometry(el, box, closed=kind == "polygon")
            if geom is None:
                return
        elif kind == "custom-shape":
            eg = el.find(DRAW + "enhanced-geometry")
            if eg is not None:
                flip_h = eg.get(DRAW + "mirror-horizontal") == "true"
                flip_v = eg.get(DRAW + "mirror-vertical") == "true"
                geom = self.custom_geometry(eg)
                if geom.tag == A + "custGeom":
                    style = self.text_area(eg, box, style)
        else:
            self.unsupported[f"drawing shapes of other kinds ({kind})"] += 1
        tree.append(self.sp(box, geom, style, ctx, el, flip_h, flip_v))

    def text_area(self, eg, box, style: dict) -> dict:
        """A custom shape's text area (draw:text-areas, its first rectangle) given in plain numbers of the view box,
        as the padding it adds round the text (ODF 1.3 Part 3, 19.220); areas written with equations are left out."""
        nums = (eg.get(DRAW + "text-areas") or "").split()[:4]
        vb = (eg.get(SVG + "viewBox") or "").split()
        if len(nums) != 4 or len(vb) != 4 or not all(re.fullmatch(r"-?[0-9]+(\.[0-9]+)?", v) for v in nums + vb):
            return style
        x0, y0, vw, vh = (float(v) for v in vb)
        if vw <= 0 or vh <= 0:
            return style
        left, top, right, bottom = (float(v) for v in nums)
        sx, sy = box[2] / vw, box[3] / vh
        g = dict(style["g"])
        for side, add in (("left", (left - x0) * sx), ("top", (top - y0) * sy), ("right", (x0 + vw - right) * sx),
                          ("bottom", (y0 + vh - bottom) * sy)):
            pad = length(g.get("fo:padding-" + side) or g.get("fo:padding"), 0.0) or 0.0
            g["fo:padding-" + side] = f"{max(pad + add, 0.0):.3f}pt"
        return {**style, "g": g}

    def custom_geometry(self, eg) -> ET.Element:
        kind = eg.get(DRAW + "type") or ""
        mods = (eg.get(DRAW + "modifiers") or "").split()
        if kind.startswith("ooxml-") and kind != "ooxml-non-primitive":
            av = E(A + "avLst")
            for name, v in zip(geometry.adjust_names(kind[6:]), mods, strict=False):
                try:
                    av.append(E(A + "gd", {"name": name, "fmla": f"val {int(float(v))}"}))
                except (ValueError, OverflowError):
                    continue
            return E(A + "prstGeom", {"prst": kind[6:]}, av)
        if kind in ("rectangle", "rect"):
            return E(A + "prstGeom", {"prst": "rect"})
        if kind in ("ellipse", "circle"):
            return E(A + "prstGeom", {"prst": "ellipse"})
        sizes = []
        raw = (eg.get(DRAWOOO + "sub-view-size") or "").split()
        for i in range(0, len(raw) - 1, 2):
            try:
                sizes.append((float(raw[i]), float(raw[i + 1])))
            except ValueError:
                pass
        paths = enhanced_paths(eg, sizes)
        if not paths:
            return E(A + "prstGeom", {"prst": "rect"})
        if not kind.startswith("ooxml-"):
            self.unsupported["custom shapes drawn from their path"] += 1
        return E(A + "custGeom", None, E(A + "pathLst", None, *paths))

    def svg_geometry(self, el, box, closed: bool):
        vb = [_float(v) for v in re.split(r"[\s,]+", (el.get(SVG + "viewBox") or "").strip()) if v][:4]
        if len(vb) < 4:
            vb = [0.0, 0.0, max(box[2], 1.0), max(box[3], 1.0)]
        segs = []
        points = el.get(DRAW + "points") or el.get(SVG + "points")  # ODF's is draw:points
        if points:
            nums = [_float(v) for v in re.split(r"[\s,]+", points.strip()) if v][:20000]
            pts = list(zip(nums[0::2], nums[1::2], strict=False))
            for i, (x, y) in enumerate(pts):
                segs.append(("m" if i == 0 else "l", x, y))
            if closed:
                segs.append(("z",))
        elif el.get(SVG + "d"):
            from . import svg
            segs = svg.path(el.get(SVG + "d"))[:20000]
        if not segs:
            return None
        return E(A + "custGeom", None, E(A + "pathLst", None, _path_el(segs, vb)))

    def line_shape(self, el, tree, ctx: dict) -> None:
        style = self.style_of(el, ctx)
        if el.get(SVG + "d") and _local(el) == "connector":
            # a bent or curved connector: its path in 1/100 mm of the page (ODF 1.3 19.229 svg:d on draw:connector)
            from . import svg
            vb = [_float(v) for v in re.split(r"[\s,]+", (el.get(SVG + "viewBox") or "").strip()) if v][:4]
            segs = svg.path(el.get(SVG + "d"))[:20000]
            k = 72 / 2540.0
            pts = [(s[-2] * k, s[-1] * k) for s in segs if s[0] != "z"]
            if pts and len(vb) == 4:
                x0, y0 = min(p[0] for p in pts), min(p[1] for p in pts)
                x1, y1 = max(p[0] for p in pts), max(p[1] for p in pts)
                w, h = max(x1 - x0, 0.01), max(y1 - y0, 0.01)
                geom = E(A + "custGeom", None, E(A + "pathLst", None, _path_el(
                    segs, [x0 / k, y0 / k, w / k, h / k], fill=False)))
                tree.append(self.sp((x0, y0, w, h, 0.0, False), geom, style, ctx, el))
                return
        x1 = length(el.get(SVG + "x1"), 0.0) or 0.0
        y1 = length(el.get(SVG + "y1"), 0.0) or 0.0
        x2 = length(el.get(SVG + "x2"), 0.0) or 0.0
        y2 = length(el.get(SVG + "y2"), 0.0) or 0.0
        box = (min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1), 0.0, False)
        tr = el.get(DRAW + "transform")
        if tr:
            self.unsupported["turned lines (drawn unturned)"] += 1
        sp = self.sp(box, E(A + "prstGeom", {"prst": "line"}), style, ctx, el, flip_h=x2 < x1, flip_v=y2 < y1)
        tree.append(sp)

    def frame(self, el, tree, ctx: dict, footer: bool) -> None:
        box = self.box(el)
        style = self.style_of(el, ctx)
        content = next((c for c in el if _local(c) in ("text-box", "image", "table", "object", "object-ole", "plugin",
                                                        "applet", "floating-frame")), None)
        if content is None:
            return
        kind = _local(content)
        if kind == "text-box":
            if footer:
                ctx = dict(ctx, footer=True)
            tree.append(self.sp(box, E(A + "prstGeom", {"prst": "rect"}), style, ctx, content))
            return
        if kind == "table":
            self.table(content, box, tree, ctx)
            return
        images = [c for c in el if _local(c) == "image"]
        if kind in ("object-ole", "plugin", "applet", "floating-frame") and not images:
            self.unsupported["embedded objects without a picture"] += 1
            return
        if kind == "object":
            href = (content.get(XLINK + "href") or "").removeprefix("./").rstrip("/")
            found = None
            if href and self.pkg.has(href + "/content.xml"):
                try:
                    found = read_chart(self.pkg.xml(href + "/content.xml"), self, chart_looks(self.pkg, href))
                except (OfficeportError, ValueError, TypeError, AttributeError, IndexError, KeyError):
                    found = None
            if found is not None and found[0] is not None:
                self.charts[href] = found
                self.rid += 1
                rid = f"rChart{self.rid}"
                ctx["rels"][rid] = (REL + "chart", href)
                tree.append(E(P + "graphicFrame", None, self.xfrm(box, tag=P + "xfrm"), E(A + "graphic", None, E(
                    A + "graphicData", {"uri": "http://schemas.openxmlformats.org/drawingml/2006/chart"},
                    E(pptx.C + "chart", {R + "id": rid})))))
                return
            if not images:  # an object with no replacement picture (optional in ODF 1.3's draw:frame)
                self.unsupported["embedded objects without a picture"] += 1
                return
            self.unsupported["charts drawn from their picture"] += 1
        if kind in ("object", "object-ole"):
            self.unsupported["embedded objects drawn from their picture"] += 1
        self.picture(images, box, style, tree, ctx)

    def picture(self, images: list, box, style: dict, tree, ctx: dict) -> None:
        rels = ctx["rels"]
        main = images[0]
        href = main.get(XLINK + "href") or ""
        svg_rid = None
        bitmap = None
        if href.lower().endswith(".svg"):
            svg_rid = self.image_rel(href, rels)
            bitmap = next((i.get(XLINK + "href") for i in images[1:] if not (i.get(XLINK + "href") or "").lower().endswith(
                (".svg", ".svm"))), None)
        elif href.lower().endswith(".svm") or "objectreplacements" in href.lower():
            bitmap = next((i.get(XLINK + "href") for i in images[1:] if not (i.get(XLINK + "href") or "").lower().endswith(
                ".svm")), None)
            if bitmap is None:
                self.unsupported["StarView metafiles (not drawn)"] += 1
                return
        else:
            bitmap = href
        rid = self.image_rel(bitmap, rels) if bitmap else None
        if rid is None and svg_rid is None:
            return
        g = style["g"]
        blip = E(A + "blip", {R + "embed": rid or svg_rid})
        alpha = _opacity(g.get("draw:image-opacity"))
        if alpha < 0.999:
            blip.append(E(A + "alphaModFix", {"amt": int(alpha * 100000)}))
        blip.extend(_color_effects(g))
        if svg_rid is not None and rid is not None:
            blip.append(E(A + "extLst", None, E(A + "ext", None, E(
                "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip", {R + "embed": svg_rid}))))
        elif svg_rid is not None:
            blip.set(R + "embed", "")
            blip.append(E(A + "extLst", None, E(A + "ext", None, E(
                "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip", {R + "embed": svg_rid}))))
        bf = E(P + "blipFill", None, blip)
        clip = g.get("fo:clip")
        if clip and re.search(r"[1-9]", clip) and rid is not None:
            crop = self.crop(clip, rels[rid][1])
            if crop is None:
                self.unsupported["cropped pictures (drawn whole)"] += 1
            else:
                bf.append(E(A + "srcRect", {k: int(v * 100000) for k, v in zip("trbl", crop, strict=False)}))
        bf.append(E(A + "stretch", None, E(A + "fillRect")))
        sp_pr = E(P + "spPr", None, self.xfrm(box, flip_h=g.get("style:mirror", "none").startswith("horizontal"),
                                             flip_v=g.get("style:mirror", "none") == "vertical"),
                  E(A + "prstGeom", {"prst": "rect"}))
        if g.get("draw:stroke", "none") != "none":
            sp_pr.append(self.line(g))
        tree.append(E(P + "pic", None, bf, sp_pr))

    def crop(self, clip: str, part: str) -> tuple | None:
        try:
            data = self.pkg.read(part)
        except OfficeportError:
            return None
        return clip_shares(clip, data)

    # --- text ----------------------------------------------------------------------------------------------

    def body_pr(self, g: dict) -> ET.Element:
        bp = E(A + "bodyPr")
        for side, key in (("left", "lIns"), ("top", "tIns"), ("right", "rIns"), ("bottom", "bIns")):
            v = length(g.get("fo:padding-" + side) or g.get("fo:padding"))
            if v is not None:
                bp.set(key, _emu(max(v, 0.0)))
        anchor = {"top": "t", "middle": "ctr", "bottom": "b", "justify": "ctr"}.get(g.get("draw:textarea-vertical-align", "top"))
        bp.set("anchor", anchor or "t")
        if g.get("fo:wrap-option") == "no-wrap":
            bp.set("wrap", "none")
            if g.get("draw:textarea-horizontal-align") == "center":
                bp.set("anchorCtr", "1")
        if text_way(g):
            bp.set("vert", "vert" if text_way(g) == 90 else "vert270")
        if g.get("style:shrink-to-fit") == "true" or g.get("draw:fit-to-size") == "shrink-to-fit":
            bp.append(E(A + "normAutofit", {"odpShrink": "1"}))
        return bp

    def text_body(self, el, style: dict, ctx: dict, tag: str):
        paras = []
        self.blocks(el, style, ctx, paras, None, 0)
        if not paras:
            return None
        return E(tag, None, self.body_pr(style["g"]), E(A + "lstStyle"), *paras[:20000])

    def blocks(self, parent, style: dict, ctx: dict, out: list, listing, depth: int) -> None:
        if depth > MAX_DEPTH:
            return
        for el in parent:
            kind = _local(el)
            if kind in ("p", "h"):
                out.append(self.paragraph(el, style, ctx, listing))
                if listing is not None:
                    listing = (listing[0], listing[1], False)  # later paragraphs of an item carry no label
            elif kind == "list":
                name = el.get(TEXT + "style-name") or (listing[0] if listing else None) or style["g"].get("list")
                level = (listing[1] if listing else 0) + 1
                for item in el:
                    ik = _local(item)
                    if ik in ("list-item", "list-header"):
                        self.blocks(item, style, ctx, out, (name, level, ik == "list-item"), depth + 1)

    def level_style(self, name, level: int, where: str):
        lst = self.styles.list_style(name, where)
        if lst is None:
            return None
        for lv in lst:
            if _local(lv).startswith("list-level-style") and lv.get(TEXT + "level") == str(level):
                return lv
        return None

    def paragraph(self, el, style: dict, ctx: dict, listing) -> ET.Element:
        where = ctx["where"]
        level = listing[1] if listing else 1
        base = style
        outline = self.outline_style(ctx, style, level)
        if outline is not None:
            base = outline
        ps = self.styles.resolved("paragraph", el.get(TEXT + "style-name"), where, base) if el.get(TEXT + "style-name") else base
        pp, tp = ps["p"], ps["t"]
        ppr = E(A + "pPr")
        lv = self.level_style(listing[0], level, where) if listing else None
        lp = lv.find(STYLE + "list-level-properties") if lv is not None else None
        mar, ind = pp.get("margin-left"), pp.get("text-indent")
        if lp is not None:
            # a list level's label room adds to the paragraph's own indents (ODF 1.3 19.828 text:space-before,
            # 19.820 text:min-label-width): the label hangs in it, the text starts after it
            before = length(lp.get(TEXT + "space-before"), 0.0) or 0.0
            label = length(lp.get(TEXT + "min-label-width"), 0.0) or 0.0
            mar, ind = (mar or 0.0) + before + label, (ind or 0.0) - label
        if mar is not None:
            ppr.set("marL", _emu(max(mar, 0.0)))
        if ind is not None:
            ppr.set("indent", _emu(ind))
        ppr.set("algn", pp.get("align", "l"))
        ppr.set("defTabSz", _emu(pp.get("tab-distance") or self.tab_distance))
        if level > 1:
            ppr.set("lvl", str(min(level - 1, 8)))
        if "line" in pp:
            kind, v = pp["line"]
            ppr.append(E(A + "lnSpc", None, E(A + "spcPct", {"val": int(v * 100000)}) if kind == "pct"
                         else E(A + "spcPts", {"val": int(v * 100)})))
        if pp.get("margin-top"):
            ppr.append(E(A + "spcBef", None, E(A + "spcPts", {"val": int(pp["margin-top"] * 100)})))
        if pp.get("margin-bottom"):
            ppr.append(E(A + "spcAft", None, E(A + "spcPts", {"val": int(pp["margin-bottom"] * 100)})))
        self.bullet(ppr, lv, listing, tp, ctx)
        if not pp.get("tabs") and (mar or 0.0) > 0 and next(el.iter(TEXT + "tab"), None) is not None:
            every = max(pp.get("tab-distance") or self.tab_distance, 1.0)  # counted from the indent as well
            pp = {**pp, "tabs": [((n + 1) * every, "l") for n in range(min(int(1440.0 / every), 40))]}
        if pp.get("tabs"):
            left = max(mar or 0.0, 0.0)  # ODF counts them from the text's indent, PowerPoint from the box's edge
            ppr.append(E(A + "tabLst", None, *[E(A + "tab", {"pos": _emu(p + left), "algn": a}) for p, a in pp["tabs"]]))
        par = E(A + "p", None, ppr)
        runs: list = []
        self.inlines(el, tp, ctx, runs, [True], 0)
        for r in runs:
            par.append(r)
        par.append(self.rpr(tp, A + "endParaRPr"))
        return par

    def outline_style(self, ctx: dict, style: dict, level: int):
        """For an outline placeholder's deeper levels: the master's outline style of that level under the frame's
        own automatic style (ODF 1.3 Part 3, 16.4: presentation styles <master>-outline1..9)."""
        if level <= 1:
            return None
        name = ctx.get("pres_style")
        if not name:
            return None
        el = self.styles.element("presentation", name, ctx["where"])
        parent = el.get(STYLE + "parent-style-name") if el is not None else None
        if not parent or not parent.endswith("-outline1"):
            return None
        deeper = parent[:-1] + str(min(level, 9))
        if self.styles.element("presentation", deeper, ctx["where"]) is None:
            return None
        base = self.styles.resolved("presentation", deeper, ctx["where"])
        out = {"g": dict(style["g"]), "p": dict(base["p"]), "t": dict(base["t"])}
        self.styles.lay(el, out)
        return out

    def bullet(self, ppr, lv, listing, tp: dict, ctx: dict) -> None:
        if lv is None or listing is None or not listing[2]:
            ppr.append(E(A + "buNone"))
            return
        kind = _local(lv)
        tprops = lv.find(STYLE + "text-properties")
        if kind == "list-level-style-bullet":
            char = lv.get(TEXT + "bullet-char") or ""
            if not char.strip():
                ppr.append(E(A + "buNone"))
                return
        elif kind == "list-level-style-number":
            fmt = lv.get(STYLE + "num-format")
            if not fmt:
                ppr.append(E(A + "buNone"))
                return
            char = None
        else:
            char = "•"
            rid = self.image_rel(lv.get(XLINK + "href"), ctx["rels"])
            if rid is not None:
                props = lv.find(STYLE + "list-level-properties")
                high = length(props.get(FO + "height")) if props is not None else None
                if high:  # in points here, a share of the text's size there: a whole one is 0.7 of it high
                    ppr.append(E(A + "buSzPct", {"val": int(min(max(high / (0.7 * (tp.get("size") or 18.0)), 0.25), 4.0) * 100000)}))
                ppr.append(E(A + "buBlip", None, E(A + "blip", {R + "embed": rid})))
                return
        if tprops is not None:
            c = color(tprops.get(FO + "color"))
            if c:
                ppr.append(E(A + "buClr", None, _srgb(c)))
            rel = percent(lv.get(TEXT + "bullet-relative-size")) or percent(tprops.get(FO + "font-size"))
            if rel:
                ppr.append(E(A + "buSzPct", {"val": int(min(max(rel, 25), 400) * 1000)}))
            fam = _family(tprops.get(FO + "font-family")) or self.styles.faces.get(tprops.get(STYLE + "font-name") or "")
            if fam and char is not None:
                ppr.append(E(A + "buFont", {"typeface": fam}))
        if char is not None:
            ppr.append(E(A + "buChar", {"char": char[0]}))
            return
        fmt = NUM_FORMATS.get(lv.get(STYLE + "num-format") or "1", "arabic")
        suffix, prefix = lv.get(STYLE + "num-suffix") or "", lv.get(STYLE + "num-prefix") or ""
        tail = "ParenBoth" if prefix == "(" else "ParenR" if suffix == ")" else "Period" if suffix == "." else "Plain"
        if tail not in NUM_TAILS.get(fmt, (tail,)):
            tail = NUM_TAILS[fmt][0]
        try:
            start = max(int(lv.get(TEXT + "start-value") or 1), 1)
        except ValueError:
            start = 1
        ppr.append(E(A + "buAutoNum", {"type": fmt + tail, "startAt": start}))

    def rpr(self, t: dict, tag: str = A + "rPr") -> ET.Element:
        r = E(tag, {"sz": round(min(max(t.get("size", 18.0), 0.5), 4000.0) * 100), "lang": "en-US"})
        r.set("b", "1" if t.get("bold") else "0")
        r.set("i", "1" if t.get("italic") else "0")
        if t.get("underline"):
            r.set("u", "sng")
        if t.get("strike"):
            r.set("strike", "sngStrike")
        if t.get("baseline"):
            r.set("baseline", str(int(t["baseline"] * 1000)))
        if t.get("spacing"):
            r.set("spc", str(int(t["spacing"] * 100)))
        if t.get("caps"):
            r.set("cap", t["caps"])
        r.append(E(A + "solidFill", None, _srgb(t.get("color") or "000000")))
        if t.get("family"):
            r.append(E(A + "latin", {"typeface": t["family"]}))
        if t.get("ea"):
            r.append(E(A + "ea", {"typeface": t["ea"]}))
        if t.get("cs"):
            r.append(E(A + "cs", {"typeface": t["cs"]}))
        if t.get("link") is not None and tag == A + "rPr":
            if not t.get("underline"):
                r.set("u", "none")  # its look is its text's
            r.append(copy.deepcopy(t["link"]))
        return r

    def inlines(self, el, t: dict, ctx: dict, out: list, first: list, depth: int) -> None:
        if depth > MAX_DEPTH:
            return
        self.add_text(el.text, t, out, first)
        for child in el:
            kind = _local(child)
            ns = child.tag.split("}")[0] + "}" if isinstance(child.tag, str) and child.tag.startswith("{") else ""
            if kind == "span" and ns == TEXT:
                ts = self.styles.resolved("text", child.get(TEXT + "style-name"), ctx["where"], {"g": {}, "p": {}, "t": t})
                self.inlines(child, ts["t"], ctx, out, first, depth + 1)
            elif kind == "a" and ns == TEXT:
                link = self.click(child.get(XLINK + "href") or "", ctx)
                self.inlines(child, {**t, "link": link} if link is not None else t, ctx, out, first, depth + 1)
            elif kind == "s" and ns == TEXT:
                try:
                    n = min(max(int(child.get(TEXT + "c") or 1), 1), 1000)
                except ValueError:
                    n = 1
                self.run(" " * n, t, out)
                first[0] = False
            elif kind == "tab":
                self.run("\t", t, out)
                first[0] = False
            elif kind == "line-break":
                out.append(E(A + "br", None, self.rpr(t)))
                first[0] = True
            elif kind == "page-number":
                self.run(str(ctx.get("number") or "".join(child.itertext())), t, out)
                first[0] = False
            elif kind in ("footer", "header", "date-time") and ns == PRES:
                self.run(self.field(kind, ctx), t, out)
                first[0] = False
            elif ns == TEXT and kind not in ("bookmark", "bookmark-start", "bookmark-end", "soft-page-break",
                                            "note", "annotation", "change", "change-start", "change-end"):
                self.add_text("".join(child.itertext()), t, out, first)
            self.add_text(child.tail, t, out, first)

    def field(self, kind: str, ctx: dict) -> str:
        page = ctx.get("page")
        attr = {"footer": "use-footer-name", "header": "use-header-name", "date-time": "use-date-time-name"}[kind]
        name = page.get(PRES + attr) if page is not None else None
        found = self.footers.get((kind + "-decl", name or ""))
        if found is None:
            return ""
        decl, text = found
        if kind == "date-time" and decl.get(PRES + "source") == "current":
            self.unsupported["current dates in footers (left out)"] += 1
            return ""
        return text

    def add_text(self, text: str | None, t: dict, out: list, first: list) -> None:
        if not text:
            return
        text = re.sub(r"[ \t\r\n]+", " ", text)
        if first[0]:
            text = text.lstrip(" ")
        if text:
            self.run(text, t, out)
            first[0] = False

    def run(self, text: str, t: dict, out: list) -> None:
        out.append(E(A + "r", None, self.rpr(t), E(A + "t")))
        out[-1][1].text = text

    # --- tables --------------------------------------------------------------------------------------------

    def table(self, tbl, box, tree, ctx: dict) -> None:
        where = ctx["where"]
        cols = []
        col_cells: list = []
        for c in tbl.iter(TABLE + "table-column"):
            st = self.styles.element("table-column", c.get(TABLE + "style-name"), where)
            pr = st.find(STYLE + "table-column-properties") if st is not None else None
            w = length(pr.get(STYLE + "column-width"), 0.0) if pr is not None else 0.0
            try:
                n = min(max(int(c.get(TABLE + "number-columns-repeated") or 1), 1), 500)
            except ValueError:
                n = 1
            cols.extend([w or 0.0] * n)
            col_cells.extend([c.get(TABLE + "default-cell-style-name")] * n)
            if len(cols) > 500:
                break
        rows = [r for r in tbl.iter(TABLE + "table-row")][:2000]
        ncols = max([len(cols)] + [len([c for c in r if _local(c) in ("table-cell", "covered-table-cell")]) for r in rows])
        if not ncols or not rows:
            return
        if len(cols) < ncols or not all(cols):
            cols = [box[2] / ncols] * ncols
        cols = cols[:ncols]
        grid = E(A + "tblGrid", None, *[E(A + "gridCol", {"w": _emu(w)}) for w in cols])
        a_tbl = E(A + "tbl", None, E(A + "tblPr"), grid)
        spans: dict = {}  # (row, col) -> covered by a span from above
        for ri, row in enumerate(rows):
            st = self.styles.element("table-row", row.get(TABLE + "style-name"), where)
            pr = st.find(STYLE + "table-row-properties") if st is not None else None
            h = (length(pr.get(STYLE + "row-height")) or length(pr.get(STYLE + "min-row-height"))) if pr is not None else None
            tr = E(A + "tr", {"h": _emu(h or 0.0)})
            ci = 0
            for cell in row:
                ck = _local(cell)
                if ck not in ("table-cell", "covered-table-cell") or ci >= ncols:
                    continue
                tc = E(A + "tc")
                if ck == "covered-table-cell":
                    if (ri, ci) in spans:
                        tc.set("vMerge", "1")
                    else:
                        tc.set("hMerge", "1")
                    tc.append(E(A + "txBody", None, E(A + "bodyPr"), E(A + "p")))
                    tc.append(E(A + "tcPr"))
                    tr.append(tc)
                    ci += 1
                    continue
                try:
                    cs = min(max(int(cell.get(TABLE + "number-columns-spanned") or 1), 1), ncols - ci)
                    rs = min(max(int(cell.get(TABLE + "number-rows-spanned") or 1), 1), len(rows) - ri)
                except ValueError:
                    cs = rs = 1
                if cs > 1:
                    tc.set("gridSpan", str(cs))
                if rs > 1:
                    tc.set("rowSpan", str(rs))
                    for k in range(1, rs):
                        for j in range(cs):
                            spans[(ri + k, ci + j)] = True
                name = cell.get(TABLE + "style-name") or row.get(TABLE + "default-cell-style-name") or \
                    (col_cells[ci] if ci < len(col_cells) else None)
                style = self.styles.resolved("table-cell", name, where)
                body = self.text_body(cell, style, ctx, A + "txBody")
                if body is None:
                    body = E(A + "txBody", None, E(A + "bodyPr"), E(A + "p", None, self.rpr(style["t"], A + "endParaRPr")))
                tc.append(body)
                g = style["g"]
                tcpr = E(A + "tcPr")
                for side, key in (("left", "marL"), ("right", "marR"), ("top", "marT"), ("bottom", "marB")):
                    v = length(g.get("fo:padding-" + side) or g.get("fo:padding"))
                    if v is not None:
                        tcpr.set(key, _emu(v))
                tcpr.set("anchor", {"top": "t", "middle": "ctr", "bottom": "b"}.get(
                    g.get("draw:textarea-vertical-align") or g.get("style:vertical-align") or "top", "t"))
                for side, tag in (("left", "lnL"), ("right", "lnR"), ("top", "lnT"), ("bottom", "lnB")):
                    b = g.get("fo:border-" + side) or g.get("fo:border")
                    tcpr.append(_border_ln(b, tag))
                fill = self.fill(g, ctx["rels"])
                if not fill and color(g.get("fo:background-color")):
                    fill = [E(A + "solidFill", None, _srgb(color(g.get("fo:background-color"))))]
                for f in fill:
                    tcpr.append(f)
                tc.append(tcpr)
                tr.append(tc)
                ci += 1
            while ci < ncols:
                tr.append(E(A + "tc", None, E(A + "txBody", None, E(A + "bodyPr"), E(A + "p")), E(A + "tcPr")))
                ci += 1
            a_tbl.append(tr)
        frame = E(P + "graphicFrame", None, self.xfrm(box, tag=P + "xfrm"),
                  E(A + "graphic", None, E(A + "graphicData", {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"},
                                            a_tbl)))
        tree.append(frame)


def _column(address: str | None) -> int | None:
    """The column of a cell range address in a chart's own table ("local-table.$B$2:.$B$6" -> 1)."""
    m = re.search(r"\.\$?([A-Z]+)\$?[0-9]+", address or "")
    if m is None:
        return None
    k = 0
    for ch in m.group(1):
        k = k * 26 + ord(ch) - 64
    return k - 1


def number_formats(root) -> dict:
    """The plain number styles of a chart (ODF 1.3 Part 3, 16.29) as Excel formats: decimals, thousands separators, percent."""
    out = {}
    every = {el.get(STYLE + "name") or "": el for el in root.iter()
             if el.tag in (NUMBER + "number-style", NUMBER + "percentage-style", NUMBER + "currency-style")}
    for name, el in every.items():  # with text, a currency's sign or conditions of their own: as the sheets read them
        if el.tag == NUMBER + "currency-style" or el.find(STYLE + "map") is not None or any(
                (t.text or "") not in ("", "%") for t in el.iter(NUMBER + "text")):
            out[name] = numfmt.from_ods(every, name)
    for kind in ("number-style", "percentage-style"):
        for el in root.iter(NUMBER + kind):
            digits = el.find(NUMBER + "number")
            if digits is None or (el.get(STYLE + "name") or "") in out:
                continue
            places = digits.get(NUMBER + "decimal-places") or "0"
            decimals = min(int(places), 15) if places.isdigit() else 0
            least = digits.get(NUMBER + "min-decimal-places")
            fixed = min(int(least), decimals) if least and least.isdigit() else decimals
            if decimals == 0 and digits.get(NUMBER + "decimal-places") is None:
                code = "General"
            else:
                code = "0" + ("." + "0" * fixed + "#" * (decimals - fixed) if decimals else "")
            if digits.get(NUMBER + "grouping") == "true":
                code = "#,##" + ("0" if code == "General" else code)
            out[el.get(STYLE + "name") or ""] = code + "%" * (kind == "percentage-style" and code != "General")
    return out


def chart_looks(pkg, folder: str):
    """The styles.xml beside a chart object; None: it has none that can be read."""
    try:
        return pkg.xml(folder + "/styles.xml") if pkg.has(folder + "/styles.xml") else None
    except (OfficeportError, ValueError):
        return None


def _dashes(looks) -> dict:
    """The patterns of broken lines a chart's styles name (ODF 1.3 Part 3, 16.40.7): name -> (what is drawn, left out, drawn ...),
    each as (a share of the line's width, or None, and a length)."""
    def size(v: str | None) -> tuple:
        return (_float(v[:-1]) / 100, None) if v and v.endswith("%") else (None, length(v)) if v else (1.0, None)
    out = {}
    for el in looks.iter(DRAW + "stroke-dash") if looks is not None else ():
        gap, parts = size(el.get(DRAW + "distance")), []
        for k in "12":
            many = int(min(max(_float(el.get(DRAW + f"dots{k}")), 0), 10))
            parts += [size(el.get(DRAW + f"dots{k}-length")), gap] * many
        if parts:
            out[el.get(DRAW + "name") or ""] = parts
    return out


def read_chart(root, deck, looks=None, linked=None) -> tuple:
    """An ODF chart object (ODF 1.3 Part 3, 11) as officeport.chart's Chart, with the colours of its data points
    (a pie's slices) when it gives them: (chart or None, point colours). `looks`: the styles.xml beside it; `linked` is told of
    each series and the element it was read from."""
    patterns = _dashes(looks)

    def broken(g: dict, width: float) -> tuple:
        if g.get("draw:stroke") != "dash":
            return ()
        found = patterns.get(g.get("draw:stroke-dash") or "")
        return tuple(round(max(share if share is not None else (long or 0.0) / (width or 1.0), 0.1), 4) for share, long in found) if found else (4.0, 3.0)

    ch_el = root.find(".//" + CHART + "chart")
    if ch_el is None:
        return None, []
    kind = CHART_KINDS.get(ch_el.get(CHART + "class") or "")
    if kind is None:
        deck.unsupported[f"chart kinds not drawn ({(ch_el.get(CHART + 'class') or '?').split(':')[-1]})"] += 1
        return None, []
    st = Styles(None, root)

    def props(el) -> tuple:
        out = st.resolved("chart", el.get(CHART + "style-name"), "content") if el is not None else {"g": {}, "t": {}}
        cp = st.element("chart", el.get(CHART + "style-name"), "content") if el is not None else None
        chart_props = {}
        if cp is not None:
            for child in cp:
                if _local(child) == "chart-properties":
                    chart_props = {_q(k): v for k, v in child.attrib.items()}
        return out, chart_props

    formats = number_formats(root)

    def number_format(el) -> str:
        style = st.element("chart", el.get(CHART + "style-name"), "content") if el is not None else None
        return formats.get(style.get(STYLE + "data-style-name") or "", "General") if style is not None else "General"

    plot = ch_el.find(CHART + "plot-area")
    _pp, plot_props = props(plot)
    # the chart's kind settings sit in the plot area's or an axis' style, as the program wrote them
    for el in root.iter(STYLE + "chart-properties"):
        for k, v in el.attrib.items():
            q = _q(k)
            if q in ("chart:stacked", "chart:percentage", "chart:vertical", "chart:gap-width", "chart:overlap", "chart:angle-offset"):
                plot_props.setdefault(q, v)
    chart = charts.Chart(kind=kind, filled=ch_el.get(CHART + "class") == "chart:filled-radar", stock=ch_el.get(CHART + "class") == "chart:stock")
    paired = kind in ("scatter", "bubble")  # each point has a place of its own along both axes
    if plot_props.get("chart:vertical") == "true" and kind == "col":
        chart.kind = "bar"
    if plot_props.get("chart:percentage") == "true":
        chart.grouping = "percentStacked"
    elif plot_props.get("chart:stacked") == "true":
        chart.grouping = "stacked"
    elif kind in ("line", "area"):
        chart.grouping = "standard"
    try:
        chart.gap = float(plot_props.get("chart:gap-width", "150"))
        chart.overlap = float(plot_props.get("chart:overlap", "100" if chart.grouping != "clustered" else "0"))
    except ValueError:
        pass
    if "chart:angle-offset" in plot_props:  # counterclockwise from three o'clock
        chart.turned = (90.0 - _float(plot_props["chart:angle-offset"])) % 360.0
    title = ch_el.find(CHART + "title")
    if title is not None:
        chart.title = " ".join("".join(p.itertext()) for p in title.iter(TEXT + "p")).strip() or None
        tp, _ = props(title)
        chart.title_style = _chart_text(tp["t"], chart.title_style)
        span = next(title.iter(TEXT + "span"), None)
        if span is not None:
            chart.title_style = _chart_text(st.resolved("text", span.get(TEXT + "style-name"), "content")["t"], chart.title_style)
    space, _ = props(ch_el)
    if space["g"].get("draw:fill") == "solid":
        chart.fill = color(space["g"].get("draw:fill-color"))
    if space["g"].get("draw:stroke") == "solid":
        chart.frame = (color(space["g"].get("svg:stroke-color")) or "000000", length(space["g"].get("svg:stroke-width")) or 0.75)
    legend = ch_el.find(CHART + "legend")
    if legend is not None:
        chart.legend = LEGEND.get(legend.get(CHART + "legend-position") or "end", "r")
        lp, _ = props(legend)
        chart.legend_style = _chart_text(lp["t"], chart.legend_style)
    # the chart's own table: a header row of series names, then a row a category
    rows = []
    for tr in ch_el.iter(TABLE + "table-row"):
        cells = []
        for cell in tr:
            if _local(cell) not in ("table-cell", "covered-table-cell"):
                continue
            value = cell.get(OFFICE + "value")
            text = "".join("".join(p.itertext()) for p in cell.iter(TEXT + "p"))
            cells.append((_float(value) if value is not None else None, text))
        rows.append(cells)
        if len(rows) > charts.MAX_POINTS:
            break
    if len(rows) < 2:
        return None, []
    head, body = rows[0], rows[1:]
    axes: dict = {}
    far = None  # the second value axis
    for a in plot.findall(CHART + "axis") if plot is not None else ():
        if a.get(CHART + "dimension") == "y" and "y" in axes:
            far = a if far is None else far
        else:
            axes.setdefault(a.get(CHART + "dimension"), a)
    cat_col = 0
    cats_el = axes.get("x").find(CHART + "categories") if axes.get("x") is not None else None
    if cats_el is not None and _column(cats_el.get(TABLE + "cell-range-address")) is not None:
        cat_col = _column(cats_el.get(TABLE + "cell-range-address"))
    for axis_key, attr in (("x", "cat_style"), ("y", "axis_style")):
        if axes.get(axis_key) is not None:
            ap, axp = props(axes[axis_key])
            setattr(chart, attr, _chart_text(ap["t"], getattr(chart, attr)))
            if axp.get("chart:display-label") == "false":
                setattr(chart, "cat_axis" if axis_key == "x" else "val_axis", False)
            said = axes[axis_key].find(CHART + "title")
            if axis_key == "x":
                chart.cat_turn = _angle(axp)
                chart.label_step = int(axp.get("chart:text-overlap") == "true")
                chart.cat_reverse = (axp.get("chart:reverse-direction") == "true") != (kind == "radar")  # a radar chart's runs counterclockwise
            if said is not None:
                setattr(chart, "cat_title" if axis_key == "x" else "val_title", _axis_title(said, props))
            if axis_key == "y":
                for name, key in (("low", "chart:minimum"), ("high", "chart:maximum"), ("unit", "chart:interval-major")):
                    if axp.get(key):
                        setattr(chart, name, _float(axp[key]))
                chart.log = 10.0 if axp.get("chart:logarithmic") == "true" else 0.0
    y_axis = axes.get("y")
    if not paired and kind != "radar":
        for axis, side in ((axes.get("x"), "cat"), (y_axis, "val")):
            if axis is None:
                continue
            ap, axp = props(axis)
            at = axp.get("chart:axis-position")
            number_ = _float(at)
            # a category axis at value 0, or a value axis at the first category, is where they stand anyway
            cross = "max" if at == "end" else "min" if at == "start" and side == "cat" else \
                number_ if number_ and at != "start" else "autoZero"
            setattr(chart, side + "_cross", cross)
            said = axp.get("chart:axis-label-position")
            if said in ("outside-start", "outside-end"):
                setattr(chart, side + "_labels_at", "low" if said == "outside-start" else "high")
            if axp.get("chart:display-label") == "false" and _stroke(ap["g"]):  # its line without its labels
                setattr(chart, side + "_axis", True)
                setattr(chart, side + "_labels_at", "none")
        chart.val_reverse = y_axis is not None and props(y_axis)[1].get("chart:reverse-direction") == "true"
    if kind in ("pie", "doughnut"):  # against the clock, unless its axis of values is reversed
        chart.backwards = y_axis is None or props(y_axis)[1].get("chart:reverse-direction") != "true"
    chart.val_fmt = number_format(y_axis)
    grids = {g.get(CHART + "class") or "major": props(g)[0]["g"] for g in y_axis.findall(CHART + "grid")} if y_axis is not None else {}
    chart.gridlines = "major" in grids
    chart.grid = color(grids.get("major", {}).get("svg:stroke-color")) or chart.grid
    if "minor" in grids:
        chart.fine = color(grids["minor"].get("svg:stroke-color")) or "E6E6E6"
    for axis, line, ticks in ((axes.get("x"), "cat_line", "cat_ticks"), (y_axis, "val_line", "val_ticks")):
        if axis is not None:
            setattr(chart, line, _stroke(props(axis)[0]["g"]))
            setattr(chart, ticks, bool(getattr(chart, line)) and props(axis)[1].get("chart:tick-marks-major-outer") != "false")

    def value_axis(el) -> charts.SecondAxis:
        if el is None:
            return charts.SecondAxis(shown=False)
        ap, axp = props(el)
        ax = charts.SecondAxis(fmt=number_format(el), style=_chart_text(ap["t"], charts.TextStyle()),
                               shown=axp.get("chart:display-label") != "false", line=_stroke(ap["g"]))
        ax.ticks = bool(ax.line) and axp.get("chart:tick-marks-major-outer") != "false"
        for name, key in (("low", "chart:minimum"), ("high", "chart:maximum"), ("unit", "chart:interval-major")):
            if axp.get(key):
                setattr(ax, name, _float(axp[key]))
        ax.log = 10.0 if axp.get("chart:logarithmic") == "true" else 0.0
        if el.find(CHART + "title") is not None:
            ax.title = _axis_title(el.find(CHART + "title"), props)
        if not ax.shown and ax.line and paired:  # its line without its numbers
            ax.shown, ax.labels = True, "none"
        elif axp.get("chart:axis-label-position") in ("outside-start", "outside-end"):
            ax.labels = "low" if axp["chart:axis-label-position"] == "outside-start" else "high"
        ax.reverse = axp.get("chart:reverse-direction") == "true"
        at = axp.get("chart:axis-position") or "0"
        ax.cross = {"start": "min", "end": "max"}.get(at) or (_float(at) or "autoZero")
        for grid in el.findall(CHART + "grid"):
            if (grid.get(CHART + "class") or "major") == "major":
                ax.grid = _stroke(props(grid)[0]["g"])
        return ax

    if paired:
        chart.across, chart.upward = value_axis(axes.get("x")), value_axis(y_axis)
    if far is not None:
        chart.second = value_axis(far)
        if not paired and not props(far)[1].get("chart:axis-position"):
            chart.second.cross = "max"
    region = plot.find(CHARTOOO + "coordinate-region") if plot is not None else None
    whole = [length(ch_el.get(SVG + k)) for k in ("width", "height")]
    if region is not None and all(whole):
        at = [length(region.get(SVG + k)) for k in ("x", "y", "width", "height")]
        if None not in at and at[2] > 0 and at[3] > 0:
            chart.plot = (at[0] / whole[0], at[1] / whole[1], at[2] / whole[0], at[3] / whole[1], True)
    cats = [r[cat_col][1] if cat_col < len(r) else "" for r in body]
    point_colors = []
    shared: list = []
    for k, ser in enumerate((plot.findall(CHART + "series") if plot is not None else [])[:charts.MAX_SERIES]):
        col = _column(ser.get(CHART + "values-cell-range-address"))
        if col is None:
            col = k + 1
        sp, own = props(ser)
        sort = {"chart:bar": chart.kind if chart.kind in ("col", "bar") else "col", "chart:line": "line", "chart:stock": "line",
                "chart:area": "area"}.get(ser.get(CHART + "class") or "", chart.kind)
        name = head[col][1] if col < len(head) else ""

        def cells(at: int | None) -> list:
            return [r[at][0] if at is not None and at < len(r) else None for r in body]
        vals = cells(col)
        g = sp["g"]
        lined = sort in ("line", "scatter") or (sort == "radar" and not chart.filled)
        c = color(g.get("svg:stroke-color")) if lined else color(g.get("draw:fill-color"))
        series = charts.Series(name=name, cats=list(cats), vals=vals, color=c, fmt=number_format(ser))
        if linked is not None:
            linked(series, ser)
        if paired:
            own_domains = [_column(d.get(TABLE + "cell-range-address")) for d in ser.findall(CHART + "domain")]
            shared = own_domains or shared  # a series without its own stands where the one before it does
            series.cats = []
            if kind == "bubble":  # its values are the sizes; where it stands comes first upright, then level
                series.sizes = vals
                series.vals = vals = cells(shared[0]) if shared else []
            if shared:
                series.xs = cells(shared[-1])
        series.smooth = (own.get("chart:interpolation") or plot_props.get("chart:interpolation") or "none") in ("cubic-spline", "b-spline")
        _chart_extras(ser, series, props, cells, broken)
        if sort != chart.kind and chart.kind in ("col", "line", "area"):
            series.kind = sort
        series.second = far is not None and ser.get(CHART + "attached-axis") == far.get(CHART + "name")
        if (own.get("chart:symbol-type") or plot_props.get("chart:symbol-type") or "none") == "none":
            series.marker = "none"
        else:
            series.marker = SYMBOLS.get(own.get("chart:symbol-name") or "", "circle")
            series.marker_size = length(own.get("chart:symbol-width")) or series.marker_size
        if lined:
            series.line = c
            series.width = 0.0 if g.get("draw:stroke") == "none" else length(g.get("svg:stroke-width")) or series.width
            series.dash = broken(g, series.width)
        series.label_style = _chart_text(sp["t"], charts.TextStyle(10.0, False, "000000"))
        _ser_style = st.element("chart", ser.get(CHART + "style-name"), "content")
        cprops = next((child for child in (_ser_style if _ser_style is not None else []) if _local(child) == "chart-properties"), None)
        counted = cprops.get(CHART + "data-label-number") if cprops is not None else None
        round_ = kind in ("pie", "doughnut")
        says = [("x", not paired and own.get("chart:data-label-text") == "true"), ("name", own.get("chart:data-label-series") == "true"),  # LibreOffice's order
                ("size" if kind == "bubble" else "y", counted in ("value", "value-and-percentage") or counted == "percentage" and not round_),
                ("share", round_ and counted in ("percentage", "value-and-percentage"))]
        series.says = tuple(what for what, said in says if said)
        series.labels = bool(series.says)
        between = next(iter(cprops.iter(CHART + "label-separator")), None) if cprops is not None else None
        if between is not None:
            series.between_said = True
            series.between = "".join(("\n" if _local(el) == "line-break" else el.text or "") + (el.tail or "") * (_local(el) != "p")
                                     for el in between.iter() if el is not between) or " "
        else:
            series.between = ", " if paired else " "
        series.out = min(max(_float(own.get("chart:pie-offset")), 0.0), 400.0) / 100.0 if round_ else 0.0
        if not lined and sort != "area":
            series.edge = _outline(g)
        place = {v: k for k, v in LABEL_POS.items()}
        series.label_pos = place.get(own.get("chart:label-position") or "", "t" if sort == "line" else "")
        chart.series.append(series)
        n, alone = 0, set()
        for dp in ser.findall(CHART + "data-point"):
            try:
                rep = min(max(int(dp.get(CHART + "repeated") or 1), 1), charts.MAX_POINTS)
            except ValueError:
                rep = 1
            said = props(dp)[1] if dp.get(CHART + "style-name") else {}
            if n < charts.MAX_POINTS:
                here = {str(i) for i in range(n, n + rep)}
                if said.get("chart:data-label-number") == "none":
                    series.no_label |= here
                elif said.get("chart:data-label-number") in ("value", "percentage"):
                    alone |= here
                if said.get("chart:label-position") in place:
                    series.label_at.update(dict.fromkeys(here, (place[said["chart:label-position"]], 0.0, 0.0)))
                look = props(dp)[0]["g"] if dp.get(CHART + "style-name") else {}
                own_fill = "" if look.get("draw:fill") == "none" else color(look.get("draw:fill-color")) if look.get("draw:fill-color") else None
                away = min(max(_float(said["chart:pie-offset"]), 0.0), 400.0) / 100.0 if "chart:pie-offset" in said and round_ else None
                if not lined and sort != "area" and (own_fill is not None or _outline(look) is not None or away is not None):
                    series.points.update({i: charts.Point(own_fill, _outline(look), None, away) for i in range(n, min(n + rep, charts.MAX_POINTS))})
            n += rep
        if alone and not series.labels:  # only these points say their values
            series.labels = True
            series.no_label = {str(i) for i in range(len(vals))} - alone
        if kind in ("pie", "doughnut"):
            n = 0
            for dp in ser.findall(CHART + "data-point"):
                try:
                    rep = min(max(int(dp.get(CHART + "repeated") or 1), 1), charts.MAX_POINTS)
                except ValueError:
                    rep = 1
                dpp, _ = props(dp)
                point_colors.extend([color(dpp["g"].get("draw:fill-color"))] * rep)
                n += rep
            chart.vary = True
    if not chart.series:
        return None, []
    if kind == "doughnut":
        chart.hole = 100.0 / (len(chart.series) + 1)  # OpenDocument names none: as wide as each ring
        x_axis = axes.get("x")
        if x_axis is None or props(x_axis)[1].get("chart:reverse-direction") != "false":
            chart.series.reverse()  # the first one is the outermost, as LibreOffice has it when nothing is said
    if chart.stock and not _stock(chart, plot, props, plot_props, far):
        deck.unsupported["chart kinds not drawn (stock)"] += 1
        return None, []
    return chart, point_colors


def _outline(g: dict) -> tuple | None:
    """The line round a bar or a slice: (colour, width), () for none, None when nothing is said."""
    if g.get("draw:stroke") == "none":
        return ()
    if g.get("draw:stroke") == "solid":
        return color(g.get("svg:stroke-color")) or "000000", max(length(g.get("svg:stroke-width")) or 0.0, 0.25)
    return None


def _stock(chart, plot, props, plot_props: dict, far) -> bool:
    """An OpenDocument stock chart as officeport.chart has one: its series come as volume, open (with candles), low, high,
    close; high stands before low here, and its range lines and candles are the high-low lines and up/down bars. False: it
    has not the series such a chart is made of."""
    lines = [s for s in chart.series if (s.kind or chart.kind) == "line"]
    volumes = [s for s in chart.series if s not in lines]
    candles = plot_props.get("chart:japanese-candle-stick") == "true"
    if len(lines) != (4 if candles else 3):
        return False
    *opening, low, high, close = lines
    lines = [*opening, high, low, close]
    for s in lines:  # no line and no point of their own: the range lines and candles show them
        s.width, s.marker, s.kind = 0.0, "none", "line" if volumes else ""
    for s in volumes:
        s.kind = ""
    closing = None if candles else close  # without candles a stock chart marks the closing value
    if volumes:
        chart.kind, chart.grouping = "col", "clustered"
    chart.series = volumes + lines
    second = lines[0].second

    def drawn_as(tag: str) -> tuple:
        el = plot.find(CHART + tag)
        g = props(el)[0]["g"] if el is not None else {}
        fill = color(g.get("draw:fill-color")) if g.get("draw:fill", "solid") == "solid" else None  # solid: what a style is
        line = color(g.get("svg:stroke-color")) or "000000" if g.get("draw:stroke") != "none" else None
        return fill, line, (length(g.get("svg:stroke-width")) or 0.75) if line else 0.0

    _fill, line, width = drawn_as("stock-range-line")
    chart.span, chart.span_second = (line, width) if line else None, second
    if closing is not None:
        closing.marker, closing.marker_size, closing.marker_color = "dot", 10.0, line or closing.color
    if candles:
        holder = far if volumes and far is not None else None
        gap = props(holder)[1].get("chart:gap-width") if holder is not None else plot_props.get("chart:gap-width")
        chart.updown = charts.UpDown(min(max(_float(gap if gap is not None else 150), 0.0), 500.0), drawn_as("stock-gain-marker"),
                                     drawn_as("stock-loss-marker"), second)
    return True


LABEL_POS = {"ctr": "center", "inEnd": "inside", "inBase": "near-origin", "outEnd": "outside", "t": "top", "b": "bottom",
             "l": "left", "r": "right"}
SYMBOLS = {"square": "square", "diamond": "diamond", "arrow-up": "triangle", "horizontal-bar": "dash", "x": "x", "plus": "plus",
           "asterisk": "star", "star": "star"}
REGRESSION = {"linear": "linear", "exponential": "exp", "logarithmic": "log", "power": "power", "polynomial": "poly", "moving-average": "movingAvg"}
ERRORS = {"constant": "fixedVal", "percentage": "percentage", "standard-deviation": "stdDev", "standard-error": "stdErr", "cell-range": "cust"}


def _chart_extras(ser, series, props, cells, broken) -> None:
    """The trendlines and error bars of a series; `cells(column)`: the values of a column of the chart's table."""
    from .xychart import ErrorBars, Trend

    def said(p: dict, key: str, default=None):
        """A value by its ODF 1.3 name or the one LibreOffice used before."""
        return p.get("chart:" + key, p.get("loext:" + key, default))

    for el in ser.findall(CHART + "regression-curve")[:20]:
        look, p = props(el)
        kind = REGRESSION.get(said(p, "regression-type") or "")
        if kind is None or look["g"].get("draw:stroke") == "none":
            continue
        eq = el.find(CHART + "equation")
        fixed = said(p, "regression-force-intercept") == "true"
        width = length(look["g"].get("svg:stroke-width")) or 0.75
        series.trends.append(Trend(
            kind, int(min(max(_float(said(p, "regression-max-degree", 2)), 2), 6)), int(min(max(_float(said(p, "regression-period", 2)), 2), 255)),
            _float(said(p, "regression-extrapolate-forward")), _float(said(p, "regression-extrapolate-backward")),
            _float(said(p, "regression-intercept-value")) if fixed else None, eq is not None and eq.get(CHART + "display-equation") == "true",
            eq is not None and eq.get(CHART + "display-r-square") == "true", said(p, "regression-name") or "",
            color(look["g"].get("svg:stroke-color")) or "000000", width, broken(look["g"], width)))
    for el in ser.findall(CHART + "error-indicator")[:2]:
        look, p = props(el)
        kind = ERRORS.get(said(p, "error-category") or "")
        up, down = said(p, "error-upper-indicator") == "true", said(p, "error-lower-indicator") == "true"
        if kind is None or not (up or down) or look["g"].get("draw:stroke") == "none":
            continue
        value = {"percentage": said(p, "error-percentage"), "stdDev": said(p, "std-weight", 1)}.get(
            kind, said(p, "error-upper-limit") if up else said(p, "error-lower-limit"))
        more, less = (tuple(cells(_column(said(p, f"error-{side}-range")))) if kind == "cust" else () for side in ("upper", "lower"))
        series.errors.append(ErrorBars(el.get(CHART + "dimension") == "x", up, down, kind, _float(value), more, less, True,
                                       color(look["g"].get("svg:stroke-color")) or "000000", length(look["g"].get("svg:stroke-width")) or 0.75))


def _stroke(g: dict) -> str | None:
    """The colour of an axis' line; None: it has none."""
    return None if g.get("draw:stroke") == "none" else color(g.get("svg:stroke-color")) or "B3B3B3"


def _axis_title(said, props):
    tp, tprops = props(said)
    words = "\n".join("".join(p.itertext()) for p in said.iter(TEXT + "p")).strip("\n")
    return charts.AxisTitle(words, _chart_text(tp["t"], charts.TextStyle(9.0, False, "000000")), _angle(tprops)) if words else None


def _angle(chart_props: dict) -> float:
    """style:rotation-angle: degrees counterclockwise, here -180 to 180."""
    try:
        return (float(chart_props.get("style:rotation-angle", "0").removesuffix("deg")) + 180) % 360 - 180
    except ValueError:
        return 0.0


def _chart_text(t: dict, base) -> object:
    return charts.TextStyle(size=t.get("size", base.size), bold=t.get("bold", base.bold),
                            color=t.get("color", base.color), font=t.get("family", base.font))


def _numbered(el) -> bool:
    return any(_local(e) == "page-number" for e in el.iter())


def _border_ln(value: str | None, tag: str) -> ET.Element:
    if not value:
        return E(A + tag, None, E(A + "noFill"))
    parts = value.split()
    if not parts or parts[0] in ("none", "hidden"):
        return E(A + tag, None, E(A + "noFill"))
    width, col = 0.75, "000000"
    for part in parts:
        if length(part) is not None:
            width = length(part)
        elif color(part):
            col = color(part)
        elif part in ("none", "hidden"):
            return E(A + tag, None, E(A + "noFill"))
    return E(A + tag, {"w": _emu(min(max(width, 0.0), 12.0))}, E(A + "solidFill", None, _srgb(col)))


def box_of(el) -> tuple:
    """(x, y, w, h, rotation, flip vertical) of a shape from svg:x/y/width/height and draw:transform."""
    w = length(el.get(SVG + "width"), 0.0) or 0.0
    h = length(el.get(SVG + "height"), 0.0) or 0.0
    x = length(el.get(SVG + "x"), 0.0) or 0.0
    y = length(el.get(SVG + "y"), 0.0) or 0.0
    tr = el.get(DRAW + "transform")
    if not tr:
        return (x, y, max(w, 0.0), max(h, 0.0), 0.0, False)
    m = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]  # x' = a x + c y + e, y' = b x + d y + f
    for name, args in re.findall(r"([a-zA-Z]+)\s*\(([^)]*)\)", tr)[:16]:
        vals = [length(v, None) if re.search(r"[a-z]", v) else _float(v) for v in re.split(r"[\s,]+", args.strip()) if v]
        vals = [v if v is not None else 0.0 for v in vals]
        if name == "rotate" and vals:
            a = vals[0]
            t = [math.cos(a), -math.sin(a), math.sin(a), math.cos(a), 0.0, 0.0]
        elif name == "translate" and vals:
            t = [1.0, 0.0, 0.0, 1.0, vals[0], vals[1] if len(vals) > 1 else 0.0]
        elif name == "scale" and vals:
            t = [vals[0], 0.0, 0.0, vals[1] if len(vals) > 1 else vals[0], 0.0, 0.0]
        elif name == "skewX" and vals:
            t = [1.0, 0.0, -math.tan(vals[0]), 1.0, 0.0, 0.0]
        elif name == "skewY" and vals:
            t = [1.0, -math.tan(vals[0]), 0.0, 1.0, 0.0, 0.0]
        elif name == "matrix" and len(vals) == 6:
            t = vals
        else:
            continue
        # written order: each step applies after the ones before it
        a, b, c, d, e, f = m
        ta, tb, tc, td, te, tf = t
        m = [ta * a + tc * b, tb * a + td * b, ta * c + tc * d, tb * c + td * d, ta * e + tc * f + te, tb * e + td * f + tf]
    a, b, c, d, e, f = m
    cx, cy = a * w / 2 + c * h / 2 + e, b * w / 2 + d * h / 2 + f
    sx, sy = math.hypot(a, b), math.hypot(c, d)
    rot = math.degrees(math.atan2(b, a)) % 360
    flip = a * d - b * c < 0
    bw, bh = w * sx, h * sy
    return (cx - bw / 2, cy - bh / 2, bw, bh, rot, flip)


def clip_shares(clip: str, data: bytes) -> tuple | None:
    """fo:clip's rect(top, right, bottom, left) (ODF 1.3 20.179) as fractions of the picture: the lengths are
    of the picture's own size, its pixels at its resolution (96 dpi when it gives none)."""
    vals = [length(v.strip()) for v in re.sub(r"^\s*rect\(|\)\s*$", "", clip).split(",")]
    if len(vals) != 4 or any(v is None for v in vals):
        return None
    try:
        import io

        from PIL import Image
        with Image.open(io.BytesIO(data)) as im:
            wpx, hpx = im.size
            dpi = im.info.get("dpi") or (96, 96)
    except Exception:  # noqa: BLE001 - any picture Pillow can't size is drawn uncropped
        return None
    dx = float(dpi[0]) if dpi and float(dpi[0] or 0) > 1 else 96.0
    dy = float(dpi[1]) if len(dpi) > 1 and float(dpi[1] or 0) > 1 else dx
    w, h = wpx / dx * 72.0, hpx / dy * 72.0
    if w <= 0 or h <= 0:
        return None
    t, r, b, left = vals
    return (t / h, r / w, b / h, left / w)


def _float(v) -> float:
    try:
        f = float(v)
    except (TypeError, ValueError):
        return 0.0
    return f if math.isfinite(f) else 0.0


def _path_el(segs: list, vb: list, fill: bool = True) -> ET.Element:
    """Path segments (officeport.svg.path's) in a view box as an a:path in that box's space."""
    x0, y0, w, h = vb
    a = {"w": f"{max(w, 1e-6):.3f}", "h": f"{max(h, 1e-6):.3f}"}
    if not fill:
        a["fill"] = "none"
    path = E(A + "path", a)

    def pt(x, y):
        return E(A + "pt", {"x": f"{x - x0:.3f}", "y": f"{y - y0:.3f}"})

    for s in segs:
        if s[0] == "m":
            path.append(E(A + "moveTo", None, pt(s[1], s[2])))
        elif s[0] == "l":
            path.append(E(A + "lnTo", None, pt(s[1], s[2])))
        elif s[0] == "c":
            path.append(E(A + "cubicBezTo", None, pt(s[1], s[2]), pt(s[3], s[4]), pt(s[5], s[6])))
        elif s[0] == "z":
            path.append(E(A + "close"))
    return path


# the font scale and line spacing reduction PowerPoint saves for text it shrinks, in the order it tries them (the
# tuning decks' normAutofit values: 10 % less line spacing first, then the font in 7.5 % steps with 20 % less spacing)
SHRINK_STEPS = ((1.0, 0.1), (0.925, 0.0), (0.925, 0.1), (0.9, 0.1), (0.925, 0.2), (0.85, 0.2), (0.775, 0.2),
                (0.7, 0.2), (0.625, 0.2), (0.55, 0.2), (0.475, 0.2), (0.4, 0.2), (0.325, 0.2), (0.25, 0.2))


class OdpPainter(pptx.Painter):
    """officeport.pptx's painter, with the shrink-on-overflow an .odp asks for (style:shrink-to-fit: the file keeps no
    scale, so the text is made smaller, a step at a time, until it fits its box)."""

    def chart(self, ref, rels, box, ops) -> None:
        """An ODF chart object, read from its own content (read_chart) and drawn by officeport.chart as PowerPoint
        charts are; when it can't be read, its replacement picture (a bitmap one) stands in."""
        rid = ref.get(R + "id") if ref is not None else None
        part = rels.get(rid, ("", None))[1] if rid else None
        ch, points = self.deck.charts.get(part, (None, []))
        if ch is None:
            return
        saved = charts.ACCENTS
        if points and all(points):
            charts.ACCENTS = tuple(points)
        try:
            drawn = charts.draw(ch, box.w, box.h, self.engine.chart_text)
        except (ArithmeticError, ValueError, IndexError, OverflowError):
            self.unsupported["chart with values that cannot be drawn"] += 1
            return
        finally:
            charts.ACCENTS = saved
        ops.extend(move_op(op, box.x, box.y) for op in drawn)

    def slide(self, s) -> dict:
        sizes = self.deck.sizes
        if 0 < s.number <= len(sizes):
            self.deck.width, self.deck.height = sizes[s.number - 1]  # each page at its own size
        return super().slide(s)

    def block(self, body, chain: list, bp: dict, width: float, height: float):
        out = super().block(body, chain, bp, width, height)
        auto = body.find(A + "bodyPr/" + A + "normAutofit")
        if out is None or auto is None or auto.get("odpShrink") != "1" or self.block_height <= height + 0.5:
            return out
        bp = dict(bp)
        for scale, reduce in SHRINK_STEPS:
            bp["autofit"] = ("norm", scale, reduce)
            out = super().block(body, chain, bp, width, height)
            if out is None or self.block_height <= height + 0.5:
                break
        if getattr(self, "shrunk", None) is not None:  # officeport.pptxwrite keeps the step chosen
            self.shrunk[id(body)] = (scale, reduce)
        return out


def layout(path: str | Path, fonts: FontBook | None = None) -> tuple[list, pptx.Painter]:
    deck = OdpDeck(path)
    painter = OdpPainter(deck, fonts)
    return painter.pages(), painter
