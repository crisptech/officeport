"""Presentations written as OpenDocument presentations (.odp), from the slide model officeport draws.

Every presentation kind officeport reads (PowerPoint .pptx, .pptm, .potx, .ppsx, PowerPoint 97-2003 .ppt, Visio
.vsdx, OpenDocument .odp and .odg) is a pptx.Deck of PresentationML parts; the writer resolves each slide as the
painter (pptx.Painter) does, with the same inheritance (master, layout and slide placeholders, list styles by level,
theme colours, fonts and style references), and writes it from ODF 1.3 (OASIS), Part 2 (the package) and Part 3:

- the package: mimetype first and stored, META-INF/manifest.xml listing every part, content.xml, styles.xml and
  meta.xml, pictures under Pictures/ and charts as chart objects of their own (Object N/);
- each layout in use, with its master, as a master page (style:master-page) at the slide size (a style:page-layout),
  carrying the master's and the layout's own shapes and the background; slides that hide master shapes say so in
  their drawing-page style (presentation:background-objects-visible), hidden slides too (presentation:visibility);
- shapes as draw:custom-shape with an enhanced geometry: the path the painter draws (preset or custom), in the
  shape's own space, with the text area (draw:text-areas); a preset shape also names its preset and its adjust
  values (draw:type, draw:modifiers); straight lines as draw:line, flips worked into the path, rotation and groups
  as draw:transform and draw:g;
- text as text:p and text:list with automatic paragraph, text and list styles, sizes as PowerPoint draws them (a
  saved autofit's font scale and line spacing reduction applied, nothing left for the reader to shrink), line
  spacing from the font size (style:font-independent-line-spacing), bullets and automatic numbers by level;
  placeholders' text as draw:frame / draw:text-box with their presentation:class;
- fills (solid, gradient with its two end colours, picture), lines (width, colour, dashes, arrowheads as
  draw:marker), outer shadows, pictures (draw:image, cropping as fo:clip, SVG with its bitmap beside it), tables
  (table:table in a frame, cell fills, borders and padding), charts (officeport.chart's model as an ODF chart object
  with its own table) and speaker notes (presentation:notes).

What can't be written is counted by name in the report ("not_written").
"""

from __future__ import annotations

import io
import math
import os
import posixpath
import re
import zipfile
from collections import Counter
from dataclasses import replace
from itertools import groupby
from pathlib import Path
from xml.etree import ElementTree as ET

from . import chart as charts
from . import counting, maths, pptx
from .errors import OfficeportError
from .fonts import FontBook
from .model import kept_link
from .numbering import slide_number
from .pptx import DSP, UNSET, A, Box, C, P, R
from .sheet import numfmt
from .xychart import DASHES, xs_of

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "config": "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "presentation": "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
    "script": "urn:oasis:names:tc:opendocument:xmlns:script:1.0",
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "dc": "http://purl.org/dc/elements/1.1/",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
    "number": "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
    "chartooo": "http://openoffice.org/2010/chart",
    "drawooo": "http://openoffice.org/2010/draw",
}
for _p, _u in NS.items():
    ET.register_namespace(_p, _u)
MIME = "application/vnd.oasis.opendocument.presentation"
CHART_MIME = "application/vnd.oasis.opendocument.chart"
VERSION = "1.3"
MAX_DEPTH = 32
DPC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"


def q(name: str) -> str:
    prefix, local = name.split(":", 1)
    return "{" + NS[prefix] + "}" + local


def E(name: str, attrs: dict | None = None, *children, text: str | None = None) -> ET.Element:
    el = ET.Element(q(name), {q(k): str(v) for k, v in (attrs or {}).items() if v is not None})
    for c in children:
        if c is not None:
            el.append(c)
    if text is not None:
        el.text = text
    return el


def _num(v: float, digits: int = 3) -> str:
    s = f"{v:.{digits}f}".rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


def pt(v: float) -> str:
    return _num(v) + "pt"


def pct(v: float) -> str:
    return _num(v * 100, 1) + "%"


def hexc(rgb: str | None) -> str:
    return "#" + (rgb or "000000").lower()


def _xml(root: ET.Element) -> bytes:
    return b'<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="utf-8", xml_declaration=False)


def _local(el) -> str:
    tag = el.tag if isinstance(el.tag, str) else ""
    return tag.rsplit("}", 1)[-1]


def _mul(m, n):
    """m after n, (a, b, c, d, e, f) with x' = a x + c y + e, y' = b x + d y + f."""
    a, b, c, d, e, f = m
    a2, b2, c2, d2, e2, f2 = n
    return (a * a2 + c * b2, b * a2 + d * b2, a * c2 + c * d2, b * c2 + d * d2, a * e2 + c * f2 + e, b * e2 + d * f2 + f)


def clip_of(data: bytes, crop: tuple) -> str | None:
    """fo:clip (ODF 1.3 20.179): rect(top, right, bottom, left) as lengths of the picture's own size, its pixels at
    its resolution (96 dpi when it names none)."""
    try:
        from PIL import Image
        with Image.open(io.BytesIO(data)) as im:
            wpx, hpx = im.size
            dpi = im.info.get("dpi") or (96, 96)
    except Exception:  # noqa: BLE001 - a picture Pillow can't size is written uncropped
        return None
    dx = float(dpi[0]) if dpi and float(dpi[0] or 0) > 1 else 96.0
    dy = float(dpi[1]) if len(dpi) > 1 and float(dpi[1] or 0) > 1 else dx
    w, h = wpx / dx * 72.0, hpx / dy * 72.0
    left, top, right, bottom = crop
    return f"rect({pt(top * h)}, {pt(right * w)}, {pt(bottom * h)}, {pt(left * w)})"


def _apply(m, x, y):
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _sniff(data: bytes, name: str) -> tuple[str, str]:
    """(extension, media type) of a picture."""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png", "image/png"
    if data[:3] == b"\xff\xd8\xff":
        return "jpg", "image/jpeg"
    if data[:4] in (b"GIF8",):
        return "gif", "image/gif"
    if data[:2] == b"BM":
        return "bmp", "image/bmp"
    if data[:4] in (b"II*\x00", b"MM\x00*"):
        return "tif", "image/tiff"
    if data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
        return "emf", "image/x-emf"
    if data[:4] == b"\xd7\xcd\xc6\x9a" or data[:6] in (b"\x01\x00\x09\x00\x00\x03", b"\x02\x00\x09\x00\x00\x03"):
        return "wmf", "image/x-wmf"
    head = data[:512].lstrip().lower()
    if head.startswith((b"<?xml", b"<svg")) or b"<svg" in head:
        return "svg", "image/svg+xml"
    ext = posixpath.splitext(name)[1].lower().lstrip(".") or "bin"
    return ext, "application/octet-stream"


# number format -> style:num-format; for the others a list counts in plain digits
AUTONUM = {"decimal": "1", "lowerLetter": "a", "upperLetter": "A", "lowerRoman": "i", "upperRoman": "I", **counting.ODF,
           "black circle": "①, ②, ③, ...", "taiwaneseCountingThousand": "一, 二, 三, ...", "japaneseCounting": "一, 二, 三, ...",
           "hebrew2": "א, ב, ג, ...", "thaiLetters": "ก, ข, ค, ..."}


# arrowheads (draw:marker) by kind, in a 0..1000 square view box, tip at the top middle (ODF 1.3 Part 3, 16.40)
MARKERS = {
    "triangle": "M500 0 L1000 1000 L0 1000 Z",
    "stealth": "M500 0 L1000 1000 L500 600 L0 1000 Z",
    "diamond": "M500 0 L1000 500 L500 1000 L0 500 Z",
    "oval": "M500 0 C776 0 1000 224 1000 500 C1000 776 776 1000 500 1000 C224 1000 0 776 0 500 C0 224 224 0 500 0 Z",
    "arrow": "M500 0 L1000 900 L880 1000 L500 300 L120 1000 L0 900 Z",
}
MARKER_NAMES = {"triangle": "Triangle", "stealth": "Stealth", "diamond": "Diamond", "oval": "Oval", "arrow": "Line Arrow"}
SIZES = {"sm": 2.0, "med": 3.0, "lg": 5.0}
CLASSES = {"title": "title", "ctrTitle": "title", "subTitle": "subtitle", "body": "outline", "obj": "outline"}


SHADES = {"darken": "H", "darkenLess": "I", "lighten": "J", "lightenLess": "K"}


class Styles:
    """Automatic styles, one per distinct set of properties, under a prefix (content.xml's and styles.xml's)."""

    def __init__(self, prefix: str):
        self.prefix = prefix
        self.found: dict = {}
        self.elements: list = []
        self.counts: Counter = Counter()

    def get(self, family: str, short: str, props: dict, extra: dict | None = None) -> str:
        """props: {"graphic-properties": {...}, "paragraph-properties": {...}, ...}; extra: attributes of the style."""
        key = (family, tuple(sorted((k, tuple(sorted(v.items()))) for k, v in props.items() if v)),
               tuple(sorted((extra or {}).items())))
        name = self.found.get(key)
        if name:
            return name
        self.counts[short] += 1
        name = f"{self.prefix}{short}{self.counts[short]}"
        self.found[key] = name
        el = E("style:style", {"style:name": name, "style:family": family, **(extra or {})})
        for kind in ("graphic-properties", "drawing-page-properties", "table-cell-properties", "table-column-properties",
                     "table-row-properties", "chart-properties", "paragraph-properties", "text-properties"):
            values = props.get(kind)
            if values:
                child = E("style:" + kind, {k: v for k, v in values.items() if k not in ("_tabs", "_between")})
                if "_between" in values:  # what stands between the parts of a chart's label
                    pieces = values["_between"].split("\n")
                    said = E("text:p", text=pieces[0])
                    for piece in pieces[1:]:
                        gap = E("text:line-break")
                        gap.tail = piece
                        said.append(gap)
                    child.append(E("chart:label-separator", None, said))
                if kind == "paragraph-properties" and "_tabs" in values:
                    tabs = values["_tabs"]
                    stops = E("style:tab-stops")
                    for pos, kind_ in tabs:
                        stops.append(E("style:tab-stop", {"style:position": pt(pos),
                                                          "style:type": kind_ if kind_ != "left" else None}))
                    child.append(stops)
                el.append(child)
        self.elements.append(el)
        return name

    def add_element(self, el) -> None:
        self.elements.append(el)


class Writer:
    def __init__(self, deck: pptx.Deck, painter: pptx.Painter):
        self.deck = deck
        self.p = painter
        self.content = Styles("")
        self.master_styles = Styles("M")
        self.lists = {"content": {}, "styles": {}}
        self.extra: dict = {}  # (kind, key) -> name of a gradient, marker, stroke dash or fill image (office:styles)
        self.extra_els: list = []
        self.files: dict = {}  # package path -> (bytes, media type)
        self.pictures: dict = {}  # source part -> package path
        self.fonts: set = set()
        self.lost: Counter = Counter()
        self.masters: dict = {}  # (layout part, width, height) -> master page name
        self.master_els: list = []
        self.page_layouts: dict = {}
        self.objects = 0
        self.picture_count = 0
        self.where = "content"
        self.shapes = 0

    # --- helpers --------------------------------------------------------------------------------------------

    def styles(self) -> Styles:
        return self.content if self.where == "content" else self.master_styles

    def font(self, name: str | None) -> str | None:
        if not name:
            return None
        self.fonts.add(name)
        return name

    def picture(self, part: str | None) -> str | None:
        """The package path of a picture part (copied once)."""
        if not part:
            return None
        found = self.pictures.get(part)
        if found:
            return found
        pkg = self.deck.pkg
        try:
            if not pkg.has(part):
                self.lost["pictures missing from the file"] += 1
                return None
            data = pkg.read(part)
        except OfficeportError:
            self.lost["pictures that could not be read"] += 1
            return None
        ext, mime = _sniff(data, part)
        name = f"Pictures/{len(self.pictures) + 1}.{ext}"
        self.files[name] = (data, mime)
        self.pictures[part] = name
        return name

    def extra_style(self, kind: str, key, make) -> str:
        found = self.extra.get((kind, key))
        if found:
            return found
        name = f"{kind}{len(self.extra) + 1}"
        self.extra[(kind, key)] = name
        self.extra_els.append(make(name))
        return name

    # --- fills and lines --------------------------------------------------------------------------------------

    def fill_props(self, fill, out: dict) -> None:
        if fill is None or fill is UNSET or fill[0] == "group":
            out["draw:fill"] = "none"
            return
        kind = fill[0]
        if kind == "solid":
            out["draw:fill"] = "solid"
            out["draw:fill-color"] = hexc(fill[1])
            if fill[2] < 0.999:
                out["draw:opacity"] = pct(fill[2])
            return
        if kind == "grad":
            stops = fill[1]
            alpha = min(a for _p, _c, a in stops)
            first, last = stops[0][1], stops[-1][1]
            if fill[2] is not None:
                style, start, end, along = "linear", first, last, [(p, c) for p, c, _a in stops]
                if len(stops) == 3 and first == last and abs(stops[1][0] - 0.5) < 0.01:
                    style, start, end = "axial", stops[1][1], first  # A-B-A: from the middle to the edges
                    along = [(0.0, start), (1.0, end)]
                angle = (90 - fill[2]) % 360
                cx = cy = None
            else:
                style = "rectangular" if fill[3] in ("rect", "shape") else "radial"
                start, end = last, first  # an ODF radial gradient runs from the edge (start) to the middle (end)
                along = [(1 - p, c) for p, c, _a in reversed(stops)]
                angle, cx, cy = 0.0, "50%", "50%"
            key = (style, start, end, round(angle, 2), tuple(along))

            def make(name, style=style, start=start, end=end, angle=angle, cx=cx, cy=cy, along=along):
                return E("draw:gradient", {"draw:name": name, "draw:style": style, "draw:start-color": hexc(start),
                                           "draw:end-color": hexc(end), "draw:start-intensity": "100%",
                                           "draw:end-intensity": "100%", "draw:angle": _num(angle, 2) + "deg",
                                           "draw:border": "0%", "draw:cx": cx, "draw:cy": cy},
                         # colours between the ends, which ODF 1.3 has no place for: as LibreOffice (from 7.6) keeps them
                         *(E("loext:gradient-stop", {"svg:offset": _num(p, 4), "loext:color-type": "rgb", "loext:color-value": hexc(c)})
                           for p, c in (along if len(along) > 2 else ())))
            out["draw:fill"] = "gradient"
            out["draw:fill-gradient-name"] = self.extra_style("Gradient", key, make)
            out["draw:fill-color"] = hexc(first)
            if alpha < 0.999:
                out["draw:opacity"] = pct(alpha)
            return
        if kind == "pic":
            _k, part, _crop, alpha, tile, _stretch = fill[:6]
            path = self.picture(part)
            if path is None:
                out["draw:fill"] = "none"
                return

            def make(name, path=path):
                return E("draw:fill-image", {"draw:name": name, "xlink:href": path, "xlink:type": "simple",
                                             "xlink:show": "embed", "xlink:actuate": "onLoad"})
            out["draw:fill"] = "bitmap"
            out["draw:fill-image-name"] = self.extra_style("Image", path, make)
            out["style:repeat"] = "repeat" if tile else "stretch"
            if alpha < 0.999:
                out["draw:opacity"] = pct(alpha)
            if any(_crop):
                self.lost["cropped picture fills (drawn whole)"] += 1
            return
        out["draw:fill"] = "none"

    def line_props(self, line, out: dict) -> None:
        if line is None or line.color is None or line.width <= 0:
            out["draw:stroke"] = "none"
            return
        out["draw:stroke"] = "solid"
        out["svg:stroke-color"] = hexc(line.color)
        out["svg:stroke-width"] = pt(line.width)
        if line.alpha < 0.999:
            out["svg:stroke-opacity"] = pct(line.alpha)
        if line.cap:
            out["svg:stroke-linecap"] = {1: "round", 2: "square"}.get(line.cap, "butt")
        if line.dash:
            dash = tuple(line.dash)

            def make(name, dash=dash):
                own = 1.0 if line.cap else 0.0  # round and square ends: counted in a DrawingML dash, added to an ODF one
                a = {"draw:name": name, "draw:style": "round" if line.cap == 1 else "rect", "draw:dots1": "1",
                     "draw:dots1-length": pct(max(dash[0] - own, 0.01)), "draw:distance": pct((dash[1] if len(dash) > 1 else dash[0]) + own)}
                if len(dash) > 2:
                    a["draw:dots2"] = str(max((len(dash) - 2) // 2, 1))
                    a["draw:dots2-length"] = pct(max(dash[2] - own, 0.01))
                return E("draw:stroke-dash", a)
            out["draw:stroke"] = "dash"
            out["draw:stroke-dash"] = self.extra_style("Dash", dash, make)
        for end, key in ((line.head, "start"), (line.tail, "end")):
            if not end or end[0] in ("none", None):
                continue
            kind = end[0] if end[0] in MARKERS else "triangle"
            w, length = SIZES.get(end[1], 3.0), SIZES.get(end[2], 3.0)
            ratio = round(length / w, 2)

            def make(name, kind=kind, ratio=ratio):
                return E("draw:marker", {"draw:name": name, "draw:display-name": name.replace("_20_", " "),
                                         "svg:viewBox": f"0 0 1000 {round(1000 * ratio)}",
                                         "svg:d": _scale_path(MARKERS[kind], 1.0, ratio)})
            label = MARKER_NAMES[kind].replace(" ", "_20_") + (f"_20_{ratio:g}" if ratio != 1 else "")
            found = self.extra.get(("Marker", (kind, ratio)))
            if not found:
                self.extra[("Marker", (kind, ratio))] = label
                self.extra_els.append(make(label))
            out[f"draw:marker-{key}"] = label
            out[f"draw:marker-{key}-width"] = pt(max(line.width, 0.75) * w)
            out[f"draw:marker-{key}-center"] = "true" if kind in ("oval", "diamond") else "false"

    def shadow_props(self, sp_pr, fill, out: dict) -> None:
        lst = sp_pr.find(A + "effectLst") if sp_pr is not None else None
        shadow = lst.find(A + "outerShdw") if lst is not None else None
        if shadow is None or fill is None or fill is UNSET:
            return
        c = self.p.s.colors.first(shadow)
        if c is None:
            return
        dist = pptx._int(shadow.get("dist")) / pptx.EMU
        ang = math.radians(pptx._int(shadow.get("dir")) / 60000.0)
        alpha = c[1] * 0.6 if pptx._int(shadow.get("blurRad")) > 0 else c[1]
        out["draw:shadow"] = "visible"
        out["draw:shadow-offset-x"] = pt(dist * math.cos(ang))
        out["draw:shadow-offset-y"] = pt(dist * math.sin(ang))
        out["draw:shadow-color"] = hexc(c[0])
        out["draw:shadow-opacity"] = pct(alpha)

    # --- slides, masters ----------------------------------------------------------------------------------------

    def size_of(self, number: int) -> tuple[float, float]:
        sizes = getattr(self.deck, "sizes", None)
        if sizes and 0 < number <= len(sizes):
            return sizes[number - 1]
        return self.deck.width, self.deck.height

    def page_layout(self, w: float, h: float) -> str:
        key = (round(w, 2), round(h, 2))
        found = self.page_layouts.get(key)
        if found:
            return found
        name = f"PM{len(self.page_layouts) + 1}"
        self.page_layouts[key] = name
        return name

    def background_props(self, roots, s) -> dict | None:
        """The drawing-page fill of the first of roots that has a background, or None."""
        for root, rels in roots:
            bg = root.find(P + "cSld/" + P + "bg") if root is not None else None
            if bg is None:
                continue
            fill = UNSET
            pr = bg.find(P + "bgPr")
            if pr is not None:
                fill = pptx.fill_of(pr, s.colors, rels)
            ref = bg.find(P + "bgRef")
            if ref is not None:
                fill = self.p.style_fill(ref, s, bg=True)
            if fill is UNSET:
                continue
            out: dict = {}
            if fill is None:
                out["draw:fill"] = "solid"
                out["draw:fill-color"] = "#ffffff"
            else:
                self.fill_props(fill, out)
            out["presentation:background-visible"] = "true"
            out["presentation:background-objects-visible"] = "true"
            return out
        return None

    def master_page(self, s, number: int) -> str:
        w, h = self.size_of(number)
        key = (s.layout, round(w, 2), round(h, 2))
        found = self.masters.get(key)
        if found:
            return found
        base = (s.layout_root.find(P + "cSld").get("name") if s.layout_root is not None and
                s.layout_root.find(P + "cSld") is not None else None) or "Master"
        base = re.sub(r"[^A-Za-z0-9 _-]+", "", base).strip() or "Master"
        name = base
        n = 1
        while name in self.masters.values():
            n += 1
            name = f"{base} {n}"
        self.masters[key] = name
        saved = self.where
        self.where = "styles"
        dp = self.background_props(((s.layout_root, s.layout_rels), (s.master_root, s.master_rels)), s)
        if dp is None:
            dp = {"draw:fill": "solid", "draw:fill-color": "#ffffff", "presentation:background-visible": "true",
                  "presentation:background-objects-visible": "true"}
        style = self.master_styles.get("drawing-page", "dp", {"drawing-page-properties": dp})
        el = E("style:master-page", {"style:name": name, "style:page-layout-name": self.page_layout(w, h),
                                     "draw:style-name": style})
        if s.layout_root is not None and s.layout_root.get("showMasterSp") not in ("0", "false") and s.master_root is not None:
            self.p.part = s.master
            self.tree(s.master_root, s.master_rels, el, "master")
        if s.layout_root is not None:
            self.p.part = s.layout
            self.tree(s.layout_root, s.layout_rels, el, "layout")
        self.where = saved
        self.master_els.append(el)
        return name

    def slide(self, part: str, number: int, pres) -> None:
        s = pptx.Slide(self.deck, part, number)
        self.p.s = s
        w, h = self.size_of(number)
        self.deck.width, self.deck.height = w, h
        master = self.master_page(s, number)
        dp: dict = self.background_props(((s.root, s.rels),), s) or {}
        if s.root.get("show") in ("0", "false"):
            dp["presentation:visibility"] = "hidden"
        if s.root.get("showMasterSp") in ("0", "false"):
            dp["presentation:background-objects-visible"] = "false"
        page = E("draw:page", {"draw:name": f"Slide {number}", "draw:master-page-name": master,
                               "draw:style-name": self.content.get("drawing-page", "dp", {"drawing-page-properties": dp})
                               if dp else None})
        self.p.part = s.part
        self.tree(s.root, s.rels, page, "slide")
        notes = self.notes(s)
        if notes is not None:
            page.append(notes)
        pres.append(page)

    def notes(self, s):
        part = next((t for _k, (ty, t) in s.rels.items() if ty.endswith("/notesSlide")), None)
        if not part:
            return None
        try:
            root = self.deck.xml(part)
        except OfficeportError:
            return None
        body = None
        for sp in root.iter(P + "sp"):
            ph = sp.find("./*/" + P + "nvPr/" + P + "ph")
            if ph is not None and ph.get("type") == "body":
                body = sp.find(P + "txBody")
                break
        if body is None:
            return None
        paras = []
        for p in body.findall(A + "p"):
            text = "".join((t.text or "") for t in p.iter(A + "t"))
            paras.append(text)
        if not any(t.strip() for t in paras):
            return None
        box = E("draw:text-box")
        for text in paras:
            par = E("text:p")
            _add_text(par, text)
            box.append(par)
        return E("presentation:notes", None,
                 E("draw:page-thumbnail", {"presentation:class": "page", "svg:x": "2cm", "svg:y": "2cm",
                                           "svg:width": "17cm", "svg:height": "9.5cm"}),
                 E("draw:frame", {"presentation:class": "notes", "svg:x": "2cm", "svg:y": "13cm", "svg:width": "17cm",
                                  "svg:height": "14cm"}, box))

    # --- shape trees --------------------------------------------------------------------------------------------

    def tree(self, root, rels, parent, where: str) -> None:
        tree = root.find(P + "cSld/" + P + "spTree") if root is not None else None
        if tree is None:
            return
        self.children(tree, rels, parent, where, None, IDENTITY, 0)

    def children(self, group, rels, parent, where, mapping, gm, depth) -> None:
        if depth > MAX_DEPTH:
            self.lost["groups nested too deep"] += 1
            return
        for el in pptx._children(group, maths=True):
            kind = _local(el)
            if kind not in ("sp", "pic", "grpSp", "graphicFrame", "cxnSp", "contentPart"):
                continue
            self.shapes += 1
            if self.shapes > pptx.MAX_SHAPES:
                raise OfficeportError("The presentation has too many shapes")
            nv = el.find("./*/" + P + "cNvPr")
            if nv is None:
                nv = el.find("./*/" + DSP + "cNvPr")
            if nv is not None and nv.get("hidden") in ("1", "true"):
                continue
            ph = el.find("./*/" + P + "nvPr/" + P + "ph")
            if ph is not None and where != "slide":
                continue  # the master's and the layout's placeholders are prompts
            made = len(parent)
            try:
                if kind == "grpSp":
                    self.group(el, rels, parent, where, mapping, gm, depth)
                elif kind in ("sp", "cxnSp"):
                    self.shape(el, rels, parent, mapping, gm, ph)
                elif kind == "pic":
                    self.pic(el, rels, parent, mapping, gm, ph)
                elif kind == "graphicFrame":
                    self.frame(el, rels, parent, mapping, gm, ph)
                else:
                    self.lost["ink (content parts)"] += 1
            except (ArithmeticError, ValueError, TypeError, IndexError, KeyError, AttributeError):
                if os.environ.get("OFFICEPORT_DEBUG"):
                    raise
                self.lost["shapes that could not be written"] += 1
            click = nv.find(A + "hlinkClick") if nv is not None else None
            if click is not None:
                self.shape_link(click, parent[made:])

    def address(self, click) -> str | None:
        """Where a link goes, as OpenDocument has it: "#Slide 3" for a slide, an address beside the presentation from
        inside the package."""
        target = kept_link(self.p.link(click))
        if not target:
            return None
        if target.startswith("#" + pptx.SLIDE_PLACE):
            return "#Slide " + target.removeprefix("#" + pptx.SLIDE_PLACE)
        if not re.match(r"[#/]|[A-Za-z][A-Za-z0-9+.-]*:", target):
            target = "../" + target.replace("\\", "/")
        return re.sub("[\x00-\x1f]", "", target).replace(" ", "%20")

    def shape_link(self, click, shapes: list) -> None:
        """A click on a shape or picture (ODF 1.3 10.6 event listeners, as LibreOffice writes them)."""
        target = self.address(click)
        for shape in shapes if target else ():
            if shape.find(q("office:event-listeners")) is not None:
                continue
            listener = E("office:event-listeners", None, E("presentation:event-listener", {
                "script:event-name": "dom:click", "presentation:action": "show", "xlink:href": target,
                "xlink:type": "simple", "xlink:show": "embed", "xlink:actuate": "onRequest"}))
            # a frame's content comes before it, a shape's text after it
            shape.insert(len(shape) if shape.tag == q("draw:frame") else 0, listener)

    def group(self, el, rels, parent, where, mapping, gm, depth) -> None:
        p = self.p
        gp = el.find(P + "grpSpPr")
        x = pptx._xfrm(gp)
        box = p.box_of(el, mapping)
        g = E("draw:g")
        if x is None or box is None:
            self.children(el, rels, g, where, mapping, gm, depth + 1)
        else:
            ch_off, ch_ext = x.find(A + "chOff"), x.find(A + "chExt")
            cx, cy = (pptx._int(ch_off.get("x")) / pptx.EMU, pptx._int(ch_off.get("y")) / pptx.EMU) if ch_off is not None \
                else (box.x, box.y)
            cw, chh = (pptx._int(ch_ext.get("cx")) / pptx.EMU, pptx._int(ch_ext.get("cy")) / pptx.EMU) if ch_ext is not None \
                else (box.w, box.h)
            sx = box.w / cw if cw else 1.0
            sy = box.h / chh if chh else 1.0
            inner = (sx, sy, box.x - cx * sx, box.y - cy * sy, 0.0, False, False)
            m = pptx._matrix(box)
            saved = getattr(p, "group_fill", None)
            p.group_fill = pptx.fill_of(gp, p.s.colors, rels)
            self.children(el, rels, g, where, inner, _mul(gm, m) if m else gm, depth + 1)
            p.group_fill = saved
        if len(g):
            parent.append(g)

    def placement(self, box: Box, gm, flip_v_turns: bool = True) -> tuple:
        """Where a shape goes: (x, y, w, h, rotation clockwise in degrees, flip h, flip v) of its unturned box, after
        its own turn and flips and its groups'."""
        m = pptx._matrix(box) or IDENTITY
        full = _mul(gm, m)
        cx, cy = _apply(full, box.x + box.w / 2, box.y + box.h / 2)
        a, b, c, d = full[:4]
        # the linear part as a turn and a horizontal flip of the shape's own box (before the turn)
        det = a * d - b * c
        flip = det < 0
        sxa = math.hypot(a, b) or 1.0
        rot = math.degrees(math.atan2(b, a)) if not flip else math.degrees(math.atan2(-b, -a))
        # a flip in the box: F = diag(-1, 1); full = R(rot) F when flipped
        fh = flip
        fv = False
        _ = sxa
        return (cx - box.w / 2, cy - box.h / 2, box.w, box.h, rot % 360, fh, fv)

    def transform_attrs(self, x, y, w, h, rot) -> dict:
        if abs(rot) < 1e-6 or abs(rot - 360) < 1e-6:
            return {"svg:x": pt(x), "svg:y": pt(y), "svg:width": pt(max(w, 0.0)), "svg:height": pt(max(h, 0.0))}
        t = math.radians(rot)
        cos, sin = math.cos(t), math.sin(t)
        # rotate about the box's top left (ODF rotate() turns counter-clockwise), then move so the centre lands
        cx, cy = x + w / 2, y + h / 2
        rx, ry = cos * w / 2 - sin * h / 2, sin * w / 2 + cos * h / 2
        return {"svg:width": pt(max(w, 0.0)), "svg:height": pt(max(h, 0.0)),
                "draw:transform": f"rotate({_num(-t, 6)}) translate({pt(cx - rx)} {pt(cy - ry)})"}

    def look(self, el, rels, ph, inherited, dsp: bool):
        return self.p.look(el, rels, inherited, dsp)

    def shape(self, el, rels, parent, mapping, gm, ph, dsp: bool = False) -> None:
        p, s = self.p, self.p.s
        ns = DSP if dsp else P
        inherited = s.inherited(ph) if ph is not None else []
        box = p.box_of(el, mapping, inherited)
        if box is None:
            return
        sp_pr = el.find(ns + "spPr")
        fill, line, ref_style = p.look(el, rels, inherited, dsp)
        geom_paths, text_rect = p.geometry(sp_pr, box, inherited)
        prst, cust = _geom_el(sp_pr, inherited)
        name = (prst.get("prst") if prst is not None else None) or ("rect" if cust is None else None)
        body = el.find(ns + "txBody")
        has_text = body is not None and any("".join(t.text or "" for t in q_.iter(A + "t")).strip()
                                            for q_ in body.findall(A + "p"))
        x, y, w, h, rot, fh, fv = self.placement(box, gm)
        g: dict = {}
        self.fill_props(fill, g)
        self.line_props(line, g)
        self.shadow_props(sp_pr, fill, g)
        stroked_only = all(not f for _s, f, _st in geom_paths)
        # a straight line: draw:line between its ends, wherever its groups and turns put them
        if name in ("line", "straightConnector1") and not has_text and len(geom_paths) == 1:
            segs = geom_paths[0][0]
            pts_ = [(sg[-2], sg[-1]) for sg in segs if sg[0] != "z"]
            if len(pts_) == 2:
                full = _mul(gm, pptx._matrix(box) or IDENTITY)
                (x1, y1), (x2, y2) = (_apply(full, px + box.x, py + box.y) for px, py in pts_)
                g.pop("draw:fill", None)
                g["draw:fill"] = "none"
                style = self.styles().get("graphic", "gr", {"graphic-properties": g})
                parent.append(E("draw:line", {"draw:style-name": style, "svg:x1": pt(x1), "svg:y1": pt(y1),
                                              "svg:x2": pt(x2), "svg:y2": pt(y2)}))
                return
        if stroked_only and g.get("draw:fill") != "none":
            g["draw:fill"] = "none"
        # a vertical flip is placed as a half turn with a horizontal mirror of the path (placement), so the text turns
        # upside down with it and a horizontal flip leaves it readable, as pptx.Painter.text draws them
        text_el = None
        cls = None
        if body is not None:
            tg, paras = self.text(body, ph, inherited, ref_style)
            g.update(tg)
            text_el = paras
        if ph is not None and self.where == "content":
            cls = CLASSES.get(ph.get("type") or "obj")
        attrs = self.transform_attrs(x, y, w, h, rot)
        if name == "rect" and cust is None and not fh and (has_text or ph is not None):
            # a text box or placeholder: a frame with a text box (its class when it is a title, subtitle or outline)
            g.setdefault("draw:auto-grow-height", "false")
            g.setdefault("draw:auto-grow-width", "false")
            if cls:
                style = self.styles().get("presentation", "pr", {"graphic-properties": g})
                frame = E("draw:frame", {"presentation:style-name": style, "presentation:class": cls, **attrs})
                if not has_text and fill in (None, UNSET) and line.color is None:
                    frame.set(q("presentation:placeholder"), "true")
            else:
                style = self.styles().get("graphic", "gr", {"graphic-properties": g})
                frame = E("draw:frame", {"draw:style-name": style, **attrs})
            tb = E("draw:text-box")
            for par in text_el or []:
                tb.append(par)
            frame.append(tb)
            parent.append(frame)
            return
        g.setdefault("draw:auto-grow-height", "false")
        g.setdefault("draw:auto-grow-width", "false")
        style = self.styles().get("graphic", "gr", {"graphic-properties": g})
        shape = E("draw:custom-shape", {"draw:style-name": style, **attrs})
        for par in text_el or []:
            shape.append(par)
        shape.append(self.enhanced(geom_paths, text_rect, box, fh, fv))
        parent.append(shape)

    def enhanced(self, paths, text_rect, box: Box, fh: bool, fv: bool):
        """The shape's enhanced geometry: its path in hundredths of a point of its own box (flips worked in) and its
        text area."""
        k = 100.0
        vw, vh = max(round(box.w * k), 1), max(round(box.h * k), 1)

        def X(v):
            v = v * k
            return round(vw - v if fh else v)

        def Y(v):
            v = v * k
            return round(vh - v if fv else v)
        parts, shaded = [], []
        for segs, filled, stroked in paths:
            cmd = []
            for sg in segs:
                if sg[0] == "m":
                    cmd.append(f"M {X(sg[1])} {Y(sg[2])}")
                elif sg[0] == "l":
                    cmd.append(f"L {X(sg[1])} {Y(sg[2])}")
                elif sg[0] == "c":
                    cmd.append(f"C {X(sg[1])} {Y(sg[2])} {X(sg[3])} {Y(sg[4])} {X(sg[5])} {Y(sg[6])}")
                elif sg[0] == "z":
                    cmd.append("Z")
            if not filled:
                cmd.append("F")
            if not stroked:
                cmd.append("S")
            cmd.append("N")
            parts.append(" ".join(cmd))
            shaded.append(" ".join([*cmd[:-1], *([SHADES[filled]] if filled in SHADES else []), "N"]))
        if not parts:
            parts = [f"M 0 0 L {vw} 0 L {vw} {vh} L 0 {vh} Z N"]
        left, top, right, bottom = text_rect
        xs = sorted((X(left), X(right)))
        ys = sorted((Y(top), Y(bottom)))
        # draw:type stays "non-primitive": the path is the geometry (a named preset would let a reader put its own
        # path and text area in place of these)
        a = {"svg:viewBox": f"0 0 {vw} {vh}", "draw:enhanced-path": " ".join(parts),
             "draw:text-areas": f"{xs[0]} {ys[0]} {xs[1]} {ys[1]}", "draw:type": "non-primitive"}
        if shaded != parts and shaded:  # a preset's darker and lighter parts, as LibreOffice marks them
            a["drawooo:enhanced-path"] = " ".join(shaded)
        return E("draw:enhanced-geometry", a)

    # --- pictures and frames -------------------------------------------------------------------------------------

    def pic(self, el, rels, parent, mapping, gm, ph) -> None:
        p, s = self.p, self.p.s
        inherited = s.inherited(ph) if ph is not None else []
        box = p.box_of(el, mapping, inherited)
        if box is None:
            return
        bf = el.find(P + "blipFill")
        blip = bf.find(A + "blip") if bf is not None else None
        rid = blip.get(R + "embed") if blip is not None else None
        part = rels.get(rid, ("", None))[1] if rid else None
        if blip is not None and blip.get(R + "link") and not rid:
            self.lost["linked pictures (left out)"] += 1
            return
        svg_part = None
        svg_blip = next((e for e in blip.iter() if e.tag.endswith("}svgBlip")), None) if blip is not None else None
        if svg_blip is not None:
            svg_part = rels.get(svg_blip.get(R + "embed") or "", ("", None))[1]
        images = []
        for src in (svg_part, part):
            path = self.picture(src) if src else None
            if path:
                images.append(path)
        if not images:
            return
        self.picture_count += 1
        sp_pr = el.find(P + "spPr")
        prst, cust = _geom_el(sp_pr, inherited)
        if cust is not None or (prst is not None and prst.get("prst") not in (None, "rect")):
            self.lost["pictures cut to a shape (written as rectangles)"] += 1
        x, y, w, h, rot, fh, fv = self.placement(box, gm)
        g: dict = {"draw:fill": "none"}
        line = pptx.Line()
        ln = sp_pr.find(A + "ln") if sp_pr is not None else None
        style = el.find(P + "style")
        ref = style.find(A + "lnRef") if style is not None else None
        on = False
        if ref is not None and pptx._int(ref.get("idx")) >= 1 and pptx._int(ref.get("idx")) - 1 < len(s.theme.lines):
            c = s.colors.first(ref)
            line.color, line.alpha = c if c else (None, 1.0)
            pptx.line_merge(line, s.theme.lines[pptx._int(ref.get("idx")) - 1], s.colors.with_ph(c))
            on = True
        if ln is not None:
            pptx.line_merge(line, ln, s.colors)
            on = True
        self.line_props(line if on else None, g)
        if fh or fv:
            g["style:mirror"] = "horizontal" if fh and not fv else "vertical" if fv and not fh else "horizontal vertical"
        amf = blip.find(A + "alphaModFix") if blip is not None else None
        if amf is not None:
            g["draw:image-opacity"] = pct(pptx._int(amf.get("amt"), 100000) / 100000.0)
        self.color_mode(pptx.recolor(blip, s.colors), g)
        crop = pptx._crop(bf)
        if any(abs(v) > 1e-6 for v in crop):
            clip = self.clip(part, crop)
            if clip:
                g["fo:clip"] = clip
            else:
                self.lost["cropped pictures (written whole)"] += 1
        attrs = self.transform_attrs(x, y, w, h, rot)
        cls = "graphic" if ph is not None and self.where == "content" else None
        if cls:
            frame = E("draw:frame", {"presentation:style-name": self.styles().get("presentation", "pr", {"graphic-properties": g}),
                                     "presentation:class": cls, **attrs})
        else:
            frame = E("draw:frame", {"draw:style-name": self.styles().get("graphic", "gr", {"graphic-properties": g}), **attrs})
        for path in images:
            frame.append(E("draw:image", {"xlink:href": path, "xlink:type": "simple", "xlink:show": "embed",
                                          "xlink:actuate": "onLoad", "draw:mime-type": self.files[path][1]}))
        parent.append(frame)

    def color_mode(self, effects: tuple, g: dict) -> None:
        """A picture's colour effects (pptx.recolor) as ODF graphic properties: grayscale and black and white as
        draw:color-mode, PowerPoint's washout (brightness 70 %, contrast -70 %) as the watermark mode, as LibreOffice
        reads it, other brightness and contrast as draw:luminance and draw:contrast. ODF has no duotone."""
        for fx in effects:
            if fx[0] == "gray":
                g["draw:color-mode"] = "greyscale"
            elif fx[0] == "bilevel":
                g["draw:color-mode"] = "mono"
            elif fx[0] == "lum" and abs(fx[1] - 0.7) < 1e-6 and abs(fx[2] + 0.7) < 1e-6:
                g["draw:color-mode"] = "watermark"
            elif fx[0] == "lum":
                g["draw:luminance"], g["draw:contrast"] = pct(fx[1]), pct(fx[2])
            elif fx[0] == "duotone":
                self.lost["duotone pictures (written in their own colours)"] += 1

    def clip(self, part, crop) -> str | None:
        """The picture's fo:clip, None for one that can't be sized."""
        try:
            data = self.deck.pkg.read(part)
        except Exception:  # noqa: BLE001 - a picture that can't be read is written uncropped
            return None
        return clip_of(data, crop)

    def frame(self, el, rels, parent, mapping, gm, ph) -> None:
        p, s = self.p, self.p.s
        box = p.box_of(el, mapping, s.inherited(ph) if ph is not None else [])
        data = el.find(A + "graphic/" + A + "graphicData")
        if box is None or data is None:
            return
        uri = data.get("uri") or ""
        if uri.endswith("/table"):
            tbl = data.find(A + "tbl")
            if tbl is not None:
                self.table(tbl, box, gm, parent)
        elif uri.endswith("/chart"):
            self.chart(data.find(C + "chart"), rels, box, gm, parent)
        elif uri.endswith("/diagram"):
            self.diagram(data, rels, box, gm, parent)
        elif uri.endswith("/ole") or data.find(".//" + P + "oleObj") is not None:
            pic = data.find(".//" + P + "pic")
            if pic is not None:
                inner = p.box_of(pic, None)
                if inner is not None and inner.w > 0 and inner.h > 0:
                    sx, sy = box.w / inner.w, box.h / inner.h
                    self.pic(pic, rels, parent, (sx, sy, box.x - inner.x * sx, box.y - inner.y * sy, 0, False, False), gm,
                             None)
                    self.lost["embedded objects (their picture written)"] += 1
            else:
                self.lost["embedded objects without a picture"] += 1
        else:
            self.lost["graphic frames of other kinds"] += 1

    def diagram(self, data, rels, box: Box, gm, parent) -> None:
        """SmartArt through the drawing PowerPoint saves beside its data, as a group of shapes."""
        deck = self.deck
        ids = data.find(pptx.DGM + "relIds")
        dm = rels.get(ids.get(R + "dm") or "", ("", None))[1] if ids is not None else None
        drawing = None
        if dm and deck.pkg.has(dm):
            root = deck.xml(dm)
            ext = root.find(".//" + DSP + "dataModelExt")
            if ext is not None and ext.get("relId") in rels:
                drawing = rels[ext.get("relId")][1]
        if drawing is None:
            found = [t for _k, (ty, t) in rels.items() if ty.endswith("/diagramDrawing")]
            drawing = found[0] if len(found) == 1 else None
        if not drawing or not deck.pkg.has(drawing):
            self.lost["SmartArt without its saved drawing"] += 1
            return
        tree = deck.xml(drawing).find(DSP + "spTree")
        if tree is None:
            return
        mapping = (1.0, 1.0, box.x, box.y, 0.0, False, False)
        drels = deck.rels(drawing)
        g = E("draw:g")
        for sp in tree.iter(DSP + "sp"):
            try:
                self.shape(sp, drels, g, mapping, gm, None, dsp=True)
            except (ArithmeticError, ValueError, TypeError, IndexError, KeyError, AttributeError):
                self.lost["shapes that could not be written"] += 1
        if len(g):
            parent.append(g)

    # --- tables ------------------------------------------------------------------------------------------------

    def table(self, tbl, box: Box, gm, parent) -> None:
        p = self.p
        tm = p.table_model(tbl)
        if tm is None:
            return
        grid, rows, cells, heights = tm["grid"], tm["rows"], tm["cells"], tm["heights"]
        nrows, ncols = len(rows), len(grid)
        x, y, w, h, rot, _fh, _fv = self.placement(Box(box.x, box.y, sum(grid), sum(heights), box.rot, box.flip_h, box.flip_v), gm)
        table = E("table:table")
        for cw in grid:
            table.append(E("table:table-column", {"table:style-name": self.styles().get(
                "table-column", "co", {"table-column-properties": {"style:column-width": pt(cw)}})}))
        covered = set()
        for (r, c), (_tc, span, rspan) in cells.items():
            for rr in range(r, r + rspan):
                for cc in range(c, c + span):
                    if (rr, cc) != (r, c):
                        covered.add((rr, cc))
        for r in range(nrows):
            tr = E("table:table-row", {"table:style-name": self.styles().get(
                "table-row", "ro", {"table-row-properties": {"style:row-height": pt(heights[r])}})})
            for c in range(ncols):
                if (r, c) in covered or (r, c) not in cells:
                    tr.append(E("table:covered-table-cell"))
                    continue
                tc, span, rspan = cells[(r, c)]
                info = p.table_cell(tm, r, c)
                g: dict = {}
                self.fill_props(info["fill"], g)
                if g.get("draw:fill") == "none":
                    g.pop("draw:fill-color", None)
                mar = info["margins"]
                g.update({"fo:padding-left": pt(mar[0]), "fo:padding-right": pt(mar[1]), "fo:padding-top": pt(mar[2]),
                          "fo:padding-bottom": pt(mar[3]),
                          "draw:textarea-vertical-align": {"ctr": "middle", "b": "bottom"}.get(info["anchor"], "top")})
                para: dict = {}
                for edge, line in info["borders"].items():
                    if line is None or line.color is None or line.width <= 0:
                        para[f"fo:border-{edge}"] = "none"
                    else:
                        para[f"fo:border-{edge}"] = f"{pt(line.width)} solid {hexc(line.color)}"
                cell = E("table:table-cell", {"table:style-name": self.styles().get(
                    "table-cell", "ce", {"graphic-properties": g, "paragraph-properties": para}),
                    "table:number-columns-spanned": str(span) if span > 1 else None,
                    "table:number-rows-spanned": str(rspan) if rspan > 1 else None})
                body = tc.find(A + "txBody")
                if body is not None:
                    for par in self.paragraphs(body, info["chain"], 1.0, 0.0):
                        cell.append(par)
                if not len(cell):
                    cell.append(E("text:p"))
                tr.append(cell)
            table.append(tr)
        attrs = self.transform_attrs(x, y, w, h, rot)
        style = self.styles().get("graphic", "gr", {"graphic-properties": {"draw:fill": "none", "draw:stroke": "none"}})
        parent.append(E("draw:frame", {"draw:style-name": style, **attrs}, table))

    # --- charts ---------------------------------------------------------------------------------------------------

    def chart(self, ref, rels, box: Box, gm, parent) -> None:
        rid = ref.get(R + "id") if ref is not None else None
        part = rels.get(rid, ("", None))[1] if rid else None
        ch = None
        points: list = []
        if isinstance(self.deck, _odp_deck()) and part in getattr(self.deck, "charts", {}):
            ch, points = self.deck.charts[part]
        elif part and self.deck.pkg.has(part):
            names = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
                     "hlink", "folHlink", "tx1", "bg1", "tx2", "bg2")
            saved_scheme, saved_accents = dict(charts.SCHEME), charts.ACCENTS
            charts.SCHEME.update({k: self.p.s.colors.scheme_color(k) for k in names})
            charts.ACCENTS = tuple(self.p.s.colors.scheme_color(f"accent{k}") for k in range(1, 7))
            try:
                ch = charts.read(self.deck.xml(part))
                points = list(charts.ACCENTS)
            except (ValueError, TypeError, AttributeError, IndexError, OfficeportError):
                ch = None
            finally:
                charts.SCHEME.clear()
                charts.SCHEME.update(saved_scheme)
                charts.ACCENTS = saved_accents
        if ch is None or not ch.series:
            self.lost["charts of kinds not written"] += 1
            return
        if left_out := chart_left_out(ch):
            self.lost[left_out] += 1
        self.objects += 1
        folder = f"Object {self.objects}"
        x, y, w, h, rot, _fh, _fv = self.placement(box, gm)
        self.files[folder + "/content.xml"] = (_xml(chart_document(ch, w, h, points)), "text/xml")
        looks = chart_styles(ch)
        if looks is not None:
            self.files[folder + "/styles.xml"] = (_xml(looks), "text/xml")
        self.files[folder + "/"] = (b"", CHART_MIME)
        attrs = self.transform_attrs(x, y, w, h, rot)
        style = self.styles().get("graphic", "gr", {"graphic-properties": {"draw:fill": "none", "draw:stroke": "none"}})
        parent.append(E("draw:frame", {"draw:style-name": style, **attrs},
                        E("draw:object", {"xlink:href": "./" + folder, "xlink:type": "simple", "xlink:show": "embed",
                                          "xlink:actuate": "onLoad"})))

    # --- text --------------------------------------------------------------------------------------------------

    def text(self, body, ph, inherited, ref_style) -> tuple[dict, list]:
        """The graphic properties a text body asks of its shape, and its paragraphs."""
        p = self.p
        bp: dict = {}
        for other in inherited:
            pptx.body_props(other.find(P + "txBody/" + A + "bodyPr"), bp)
        own = body.find(A + "bodyPr")
        if own is None:
            own = body.find(DSP + "bodyPr")
        bp.pop("autofit", None)
        pptx.body_props(own, bp)
        warp = own.find(A + "prstTxWarp") if own is not None else None
        if warp is not None and warp.get("prst") not in (None, "textNoShape"):
            self.lost["text along a path (written straight)"] += 1
        chain = p.style_chain(ph, inherited, ref_style)
        g: dict = {}
        # the text area of a preset is in its geometry (draw:text-areas); the padding is the body's insets
        g["fo:padding-left"], g["fo:padding-top"] = pt(bp.get("lIns", 7.2)), pt(bp.get("tIns", 3.6))
        g["fo:padding-right"], g["fo:padding-bottom"] = pt(bp.get("rIns", 7.2)), pt(bp.get("bIns", 3.6))
        g["draw:textarea-vertical-align"] = {"ctr": "middle", "b": "bottom"}.get(bp.get("anchor", "t"), "top")
        g["draw:textarea-horizontal-align"] = "center" if bp.get("anchorCtr") in ("1", "true") else "justify"
        wrap = bp.get("wrap", "square") != "none"
        g["fo:wrap-option"] = "wrap" if wrap else "no-wrap"
        vert = bp.get("vert", "horz")
        if vert in ("vert", "eaVert", "wordArtVert", "mongolianVert", "wordArtVertRtl"):
            g["style:writing-mode"] = "tb-rl"
        elif vert == "vert270":
            g["style:writing-mode"] = "tb-lr"
        g["style:shrink-to-fit"] = "false"
        g["draw:fit-to-size"] = "false"
        cols = min(max(pptx._int(bp.get("numCol", "1"), 1), 1), 16)
        if cols > 1:
            g["fo:column-count"] = str(cols)
            g["fo:column-gap"] = pt(bp.get("spcCol", 0.0))
        scale, reduce = 1.0, 0.0
        if bp.get("autofit", ("",))[0] == "norm":
            scale, reduce = bp["autofit"][1], bp["autofit"][2]
        return g, self.paragraphs(body, chain, scale, reduce)

    def paragraphs(self, body, chain: list, scale: float, reduce: float) -> list:
        s = self.p.s
        own_lst = pptx.levels(body.find(A + "lstStyle"), s.colors)
        if own_lst:
            chain = [*chain, own_lst]
        out: list = []
        top = None  # the open text:list, its levels' styles and their signatures
        levels: dict = {}
        sigs: dict = {}
        for n, p in enumerate(body.findall(A + "p")):
            par, lvl, bullet = self.paragraph(p, chain, scale, reduce, first=n == 0)
            if bullet is None:
                top = None
                out.append(par)
                continue
            sig, level_style = bullet
            if top is None or sigs.get(lvl, sig) != sig:
                levels, sigs = {}, {}
                top = E("text:list", {"text:style-name": self.list_style(levels)})
                out.append(top)
            if lvl not in sigs:
                sigs[lvl] = sig
                levels[lvl + 1] = level_style
            # the item: nested lists down to the paragraph's level (ODF 1.3 Part 3, 5.3)
            item = E("text:list-item")
            top.append(item)
            inner = item
            for _ in range(lvl):
                sub = E("text:list")
                inner.append(sub)
                inner = E("text:list-item")
                sub.append(inner)
            inner.append(par)
        return out

    def list_style(self, levels: dict) -> str:
        """A list style whose levels are filled in as the paragraphs meet them."""
        name = f"{'M' if self.where == 'styles' else ''}L{sum(len(v) for v in self.lists.values()) + 1}"
        self.lists[self.where][name] = levels
        return name

    def paragraph(self, p, chain: list, scale: float, reduce: float, first: bool = False):
        """A DrawingML paragraph as text:p, resolved as pptx.Painter.paragraph resolves it: (text:p, level, bullet or
        None), bullet = (signature, list level style element)."""
        s = self.p.s
        ppr = p.find(A + "pPr")
        lvl = min(max(pptx._int(ppr.get("lvl")) if ppr is not None else 0, 0), 8)
        props: dict = {}
        for layer in chain:
            entry = layer[lvl]
            run = dict(props.get("run", {}))
            run.update(entry.get("run", {}))
            props.update(entry)
            props["run"] = run
        own: dict = {"run": dict(props.get("run", {}))}
        pptx.para_props(ppr, s.colors, own)
        run_base = own.pop("run")
        props.update(own)
        props["run"] = run_base
        items = []
        first_rp = None
        for child in p:
            kind = _local(child)
            if kind in ("r", "fld"):
                rp = dict(run_base)
                pptx.run_props(child.find(A + "rPr"), s.colors, rp)
                t = child.find(A + "t")
                text = t.text if t is not None and t.text else ""
                if kind == "fld" and (child.get("type") or "") == "slidenum":
                    items.append(("num", str(s.number), rp))
                    if first_rp is None:
                        first_rp = rp
                    continue
                if not text:
                    continue
                items.append(("t", text, rp))
                if first_rp is None:
                    first_rp = rp
            elif child.tag == pptx.A14 + "m":  # OpenDocument has no place for one in a slide's text
                rp = dict(run_base)
                pptx.run_props(next(child.iter(A + "rPr"), None), s.colors, rp)
                for one in maths.of(child, rp):
                    items.append(("t", one.text, {**rp, "latin": maths.FONT}) if one.kind == "math" else ("br", "", rp))
                    self.lost["equations (written as text)"] += one.kind == "math"
                first_rp = first_rp or rp
            elif kind == "br":
                rp = dict(run_base)
                pptx.run_props(child.find(A + "rPr"), s.colors, rp)
                items.append(("br", "", rp))
        end = dict(run_base)
        pptx.run_props(p.find(A + "endParaRPr"), s.colors, end)
        mark = first_rp if first_rp is not None and items else end
        fsize = self.size(mark, scale)
        pp: dict = {}
        algn = props.get("algn", "l")
        pp["fo:text-align"] = {"ctr": "center", "r": "end", "just": "justify", "dist": "justify",
                               "justLow": "justify", "thaiDist": "justify"}.get(algn, "start")
        if props.get("rtl"):
            pp["style:writing-mode"] = "rl-tb"
        ln = props.get("lnSpc", ("pct", 1.0))
        if ln[0] == "pct":
            pp["fo:line-height"] = pct(max(ln[1] - reduce, 0.1))
        else:
            pp["fo:line-height"] = pt(max(ln[1], 0.5))
        pp["style:font-independent-line-spacing"] = "true"
        before = 0.0 if first else self.p.space(props.get("spcBef"), fsize)
        after = self.p.space(props.get("spcAft"), fsize)
        pp["fo:margin-top"] = pt(before)
        pp["fo:margin-bottom"] = pt(after)
        # The deck's settings say PowerPoint's inch; LibreOffice reads the distance from there only, and counts it from
        # the text's indent: in a paragraph with tabs, another distance or an indent, the stops are written
        every = max(props.get("defTab") or 72.0, 1.0)
        pp["style:tab-stop-distance"] = pt(every)
        tabs = [(pos, kind) for pos, kind, _l in props.get("tabs") or ()]
        count = sum(text.count("\t") + text.count("\v") for kind, text, _rp in items if kind == "t")
        if count and (every != 72.0 or props.get("marL", 0.0) > 0):
            at = max((pos for pos, _kind in tabs), default=0.0)
            at = (int(at / every + 1e-6) + 1) * every
            tabs += [(at + n * every, "left") for n in range(min(int(1440.0 / every), 40)) if at + n * every <= 1440.0]
        if tabs:  # counted from the text's indent here (ODF 1.3 Part 3, 20.404), from the box's edge in PowerPoint
            left = max(props.get("marL", 0.0), 0.0)
            pp["_tabs"] = tuple((round(pos - left, 3), kind) for pos, kind in tabs if pos - left > 0.05)
        marL, indent = props.get("marL", 0.0), props.get("indent", 0.0)
        bullet = props.get("bullet")
        has_text = any(k in ("t", "num") and t.strip() for k, t, _r in items)
        level_style = None
        if bullet and has_text:
            label = max(-indent, 0.0)
            before_l = max(marL - label, 0.0)
            pp["fo:margin-left"] = pt(0)
            pp["fo:text-indent"] = pt(indent + label if indent > 0 else 0.0)
            level_style = self.level_style(bullet, props, first_rp or end, scale, before_l, label, lvl)
        else:
            pp["fo:margin-left"] = pt(max(marL, 0.0))
            pp["fo:text-indent"] = pt(max(indent, -marL))
        tprops = self.text_props(mark, scale)
        pstyle = self.styles().get("paragraph", "P", {"paragraph-properties": pp, "text-properties": tprops})
        par = E("text:p", {"text:style-name": pstyle})
        for kind, text, rp in items:
            if kind == "br":
                par.append(E("text:line-break"))
                continue
            span = E("text:span", {"text:style-name": self.styles().get("text", "T", {"text-properties": self.text_props(rp, scale)})})
            link = self.address(rp["click"]) if "click" in rp else None
            if link:
                around = E("text:a", {"xlink:type": "simple", "xlink:href": link})
                span.append(around)
                _add_text(around, text.replace("\v", "\t"))
            elif kind == "num":
                span.append(E("text:page-number", {"style:num-format": "1", "text:select-page": "current"}, text=text))
            else:
                _add_text(span, text.replace("\v", "\t"))
            par.append(span)
        if level_style is None:
            return par, lvl, None
        sig = ET.tostring(level_style)
        return par, lvl, (sig, level_style)

    def level_style(self, bullet, props, rp, scale, before, label, lvl):
        """A list level style for a paragraph's bullet or number, at its level (ODF 1.3 Part 3, 16.30-16.33)."""
        s = self.p.s
        level = str(lvl + 1)
        lp = E("style:list-level-properties", {"text:space-before": pt(before), "text:min-label-width": pt(label)})
        tp: dict = {}
        color = props.get("buClr") or rp.get("color") or s.colors.scheme_color("tx1")
        if color == "none":
            color = s.colors.scheme_color("tx1")
        tp["fo:color"] = hexc(color)
        size = props.get("buSz")
        if size and size[0] == "pct":
            tp["fo:font-size"] = pct(size[1])
        elif size:
            tp["fo:font-size"] = pt(size[1])
        else:
            tp["fo:font-size"] = "100%"
        if bullet[0] == "pic":
            part = s.bullets.get(bullet[1])
            shape, path = (self.deck.picture_size(part), self.picture(part)) if part else (None, None)
            if shape and path:
                high = 0.7 * (size[1] if size and size[0] == "pts" else rp.get("sz", 18.0) * scale * (size[1] if size else 1.0))
                for key, v in (("fo:width", high * shape[0] / shape[1]), ("fo:height", high)):
                    lp.set(q(key), pt(v))
                lp.set(q("style:vertical-pos"), "bottom")
                lp.set(q("style:vertical-rel"), "baseline")
                return E("text:list-level-style-image", {"text:level": level, "xlink:href": path, "xlink:type": "simple",
                                                         "xlink:show": "embed", "xlink:actuate": "onLoad"}, lp)
            bullet = ("char", "•")
        if bullet[0] == "char":
            font = props.get("buFont") or s.theme.font(rp.get("latin", "+mn-lt")) or s.theme.fonts["minor"]["latin"]
            font = s.theme.font(font) if font.startswith("+") else font
            if font:
                tp["style:font-name"] = self.font(font)
            el = E("text:list-level-style-bullet", {"text:level": level, "text:bullet-char": (bullet[1] or "•")[0]},
                   lp, E("style:text-properties", tp))
            return el
        fmt, prefix, suffix = slide_number(bullet[1])
        return E("text:list-level-style-number", {"text:level": level, "style:num-format": AUTONUM.get(fmt, "1"),
                                                  "style:num-prefix": prefix or None, "style:num-suffix": suffix or None,
                                                  "text:start-value": str(max(bullet[2], 1))},
                 lp, E("style:text-properties", tp))

    def size(self, rp: dict, scale: float) -> float:
        size = rp.get("sz", 18.0)
        return max(math.floor(size * scale + 0.5) if scale < 1 else size, 1.0)

    def text_props(self, rp: dict, scale: float) -> dict:
        s = self.p.s
        theme = s.theme
        out: dict = {"fo:font-size": pt(self.size(rp, scale))}
        latin = theme.font(rp.get("latin", "+mn-lt")) or theme.fonts["minor"]["latin"] or "Calibri"
        ea = theme.font(rp.get("ea", "+mn-ea")) or latin
        cs = theme.font(rp.get("cs", "+mn-cs")) or latin
        out["style:font-name"] = self.font(latin)
        out["style:font-name-asian"] = self.font(ea)
        out["style:font-name-complex"] = self.font(cs)
        out["fo:font-size"] = out["style:font-size-asian"] = out["style:font-size-complex"] = pt(self.size(rp, scale))
        bold = "bold" if rp.get("b") else "normal"
        italic = "italic" if rp.get("i") else "normal"
        out["fo:font-weight"] = out["style:font-weight-asian"] = out["style:font-weight-complex"] = bold
        out["fo:font-style"] = out["style:font-style-asian"] = out["style:font-style-complex"] = italic
        color = rp.get("color", s.colors.scheme_color("tx1"))
        if rp.get("link") is True:
            color = s.colors.scheme_color("hlink")
        if color == "none":
            self.lost["text with no fill (written in the text colour)"] += 1
            color = s.colors.scheme_color("tx1")
        out["fo:color"] = hexc(color)
        if rp.get("u") or (rp.get("link") and "u" not in rp):
            out["style:text-underline-style"] = "solid"
            out["style:text-underline-width"] = "auto"
            out["style:text-underline-color"] = "font-color"
        else:
            out["style:text-underline-style"] = "none"
        out["style:text-line-through-style"] = "solid" if rp.get("strike") else "none"
        if rp.get("cap") == "all":
            out["fo:text-transform"] = "uppercase"
        elif rp.get("cap") == "small":
            out["fo:font-variant"] = "small-caps"
        if rp.get("spc"):
            out["fo:letter-spacing"] = pt(rp["spc"])
        base = rp.get("baseline", 0.0)
        if base:
            out["style:text-position"] = f"{_num(base, 1)}% 67%"
        return out

    # --- the package ----------------------------------------------------------------------------------------------

    def write(self) -> bytes:
        deck = self.deck
        pres = E("office:presentation")
        for number, part in enumerate(deck.slides, 1):
            self.slide(part, number, pres)
        content = E("office:document-content", {"office:version": VERSION})
        decls = E("office:font-face-decls")
        for name in sorted(self.fonts):
            decls.append(E("style:font-face", {"style:name": name, "svg:font-family": _family(name)}))
        content.append(decls)
        auto = E("office:automatic-styles")
        for el in self.content.elements:
            auto.append(el)
        for name, levels in self.lists["content"].items():
            auto.append(_list_el(name, levels))
        content.append(auto)
        content.append(E("office:body", None, pres))
        styles = E("office:document-styles", {"office:version": VERSION})
        styles.append(E("office:font-face-decls", None, *[
            E("style:font-face", {"style:name": n, "svg:font-family": _family(n)}) for n in sorted(self.fonts)]))
        common = E("office:styles")
        for el in self.extra_els:
            common.append(el)
        common.append(E("style:default-style", {"style:family": "graphic"},
                        E("style:graphic-properties", {"draw:shadow": "hidden", "fo:wrap-option": "wrap"}),
                        E("style:paragraph-properties", {"style:font-independent-line-spacing": "true"}),
                        E("style:text-properties", {"fo:font-size": "18pt"})))
        styles.append(common)
        sauto = E("office:automatic-styles")
        for (w, h), name in self.page_layouts.items():
            sauto.append(E("style:page-layout", {"style:name": name}, E("style:page-layout-properties", {
                "fo:margin-top": "0pt", "fo:margin-bottom": "0pt", "fo:margin-left": "0pt", "fo:margin-right": "0pt",
                "fo:page-width": pt(w), "fo:page-height": pt(h),
                "style:print-orientation": "landscape" if w >= h else "portrait"})))
        for el in self.master_styles.elements:
            sauto.append(el)
        for name, levels in self.lists["styles"].items():
            sauto.append(_list_el(name, levels))
        styles.append(sauto)
        styles.append(E("office:master-styles", None, *self.master_els))
        meta = E("office:document-meta", {"office:version": VERSION},
                 E("office:meta", None, E("meta:generator", text="officeport")))
        title = _title(deck)
        if title:
            meta[0].append(E("dc:title", text=title))
        manifest = ET.Element(q("manifest:manifest"), {q("manifest:version"): VERSION})

        def entry(path, mime, version=False):
            a = {q("manifest:full-path"): path, q("manifest:media-type"): mime}
            if version:
                a[q("manifest:version")] = VERSION
            ET.SubElement(manifest, q("manifest:file-entry"), a)
        entry("/", MIME, True)
        item = E("config:config-item", {"config:name": "DefaultTabStop", "config:type": "int"}, text="2540")
        settings = E("office:document-settings", {"office:version": VERSION}, E("office:settings", None, E(
            "config:config-item-set", {"config:name": "ooo:configuration-settings"}, item)))
        settings.set("xmlns:ooo", "http://openoffice.org/2004/office")  # undeclared, LibreOffice passes over the setting
        parts = {"content.xml": _xml(content), "styles.xml": _xml(styles), "meta.xml": _xml(meta),
                 "settings.xml": _xml(settings)}
        for name in parts:
            entry(name, "text/xml")
        for name, (_data, mime) in self.files.items():
            if name.endswith("/"):
                entry(name, mime, True)
            else:
                entry(name, mime)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr(zipfile.ZipInfo("mimetype"), MIME.encode("ascii"), compress_type=zipfile.ZIP_STORED)
            for name, data in parts.items():
                z.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)
            for name, (data, mime) in self.files.items():
                if name.endswith("/"):
                    continue
                stored = mime in ("image/png", "image/jpeg", "image/gif")
                z.writestr(name, data, compress_type=zipfile.ZIP_STORED if stored else zipfile.ZIP_DEFLATED)
            z.writestr("META-INF/manifest.xml", _xml(manifest), compress_type=zipfile.ZIP_DEFLATED)
        return buf.getvalue()


def _family(name: str) -> str:
    return f"'{name}'" if re.search(r"[\s,]", name) else name


def _title(deck) -> str | None:
    pkg = deck.pkg
    try:
        if hasattr(pkg, "has") and pkg.has("docProps/core.xml"):
            root = pkg.xml("docProps/core.xml")
            el = root.find("{http://purl.org/dc/elements/1.1/}title")
            if el is not None and el.text and el.text.strip():
                return el.text.strip()[:500]
    except (OfficeportError, AttributeError):
        return None
    return None


def _list_el(name: str, levels: dict) -> ET.Element:
    el = E("text:list-style", {"style:name": name})
    for level in sorted(levels):
        el.append(levels[level])
    return el


def _add_text(parent: ET.Element, text: str) -> None:
    """Text into an element with ODF's white space rules (ODF 1.3 Part 3, 6.1.2): runs of spaces as text:s, tabs as
    text:tab."""
    last = None

    def put(s):
        nonlocal last
        if not s:
            return
        if last is None:
            parent.text = (parent.text or "") + s
        else:
            last.tail = (last.tail or "") + s

    for piece in re.split(r"(\t| {2,}|^ |(?<=[\t\n]) | $|\n)", text):
        if not piece:
            continue
        if piece == "\t":
            last = E("text:tab")
            parent.append(last)
        elif piece == "\n":
            last = E("text:line-break")
            parent.append(last)
        elif not piece.strip(" "):
            # a plain space at the start, or right after a tab or a line break, would be dropped by an ODF reader
            plain = 1 if (parent.text if last is None else last.tail) else 0
            put(" " * plain)
            count = len(piece) - plain
            if count:
                last = E("text:s", {"text:c": str(count)} if count > 1 else None)
                parent.append(last)
        else:
            put(piece)


def _scale_path(d: str, sx: float, sy: float) -> str:
    def repl(m):
        x, y = float(m.group(1)), float(m.group(2))
        return f"{round(x * sx)} {round(y * sy)}"
    return re.sub(r"(-?[0-9.]+) (-?[0-9.]+)", repl, d)


def _geom_el(sp_pr, inherited):
    geom = sp_pr.find(A + "prstGeom") if sp_pr is not None else None
    cust = sp_pr.find(A + "custGeom") if sp_pr is not None else None
    if geom is None and cust is None:
        for other in reversed(inherited):
            o = other.find(P + "spPr")
            if o is not None and (o.find(A + "prstGeom") is not None or o.find(A + "custGeom") is not None):
                return o.find(A + "prstGeom"), o.find(A + "custGeom")
    return geom, cust


def _odp_deck():
    from .odp import OdpDeck
    return OdpDeck


# --- chart objects (ODF 1.3 Part 3, 11) -----------------------------------------------------------------------------

CHART_CLASS = {"col": "chart:bar", "bar": "chart:bar", "line": "chart:line", "area": "chart:area", "pie": "chart:circle",
               "doughnut": "chart:ring", "scatter": "chart:scatter", "bubble": "chart:bubble", "radar": "chart:radar"}
SYMBOLS = {"square": "square", "diamond": "diamond", "triangle": "arrow-up", "dash": "horizontal-bar", "x": "x", "plus": "plus",
           "star": "asterisk"}
REGRESSION = {"linear": "linear", "exp": "exponential", "log": "logarithmic", "power": "power", "poly": "polynomial", "movingAvg": "moving-average"}
ERRORS = {"fixedVal": "constant", "percentage": "percentage", "stdDev": "standard-deviation", "stdErr": "standard-error", "cust": "cell-range"}
CROSS = {"autoZero": "0", "min": "start", "max": "end"}
BESIDE = {"low": "outside-start", "high": "outside-end"}
LABEL_POS = {"ctr": "center", "inEnd": "inside", "inBase": "near-origin", "outEnd": "outside", "t": "top", "b": "bottom",
             "l": "left", "r": "right"}


def _edge(edge) -> dict:
    """The line round a bar or a slice; None: not said, () none."""
    return {"draw:stroke": "solid", "svg:stroke-color": hexc(edge[0]), "svg:stroke-width": pt(edge[1])} if edge else {"draw:stroke": "none"}


LEGEND_POS = {"r": "end", "l": "start", "t": "top", "b": "bottom", "tr": "top-end"}


def _col(k: int) -> str:
    out = ""
    k += 1
    while k:
        k, r = divmod(k - 1, 26)
        out = chr(65 + r) + out
    return out


def chart_styles(ch) -> ET.Element | None:
    """The styles a chart document needs beside it: the patterns of its broken lines. None: it has none."""
    used = {d for d in (*(s.dash for s in ch.series), *(t.dash for s in ch.series for t in s.trends)) if d}
    if not used:
        return None
    looks = E("office:styles")
    for name, dash in DASHES.items():
        if dash in used:
            drawn = dash[::2]
            first = next((k for k, v in enumerate(drawn) if v != drawn[0]), len(drawn))
            more = {"draw:dots2": str(len(drawn) - first), "draw:dots2-length": f"{drawn[first] * 100:g}%"} if first < len(drawn) else {}
            looks.append(E("draw:stroke-dash", {"draw:name": name, "draw:style": "rect", "draw:dots1": str(first),
                                                "draw:dots1-length": f"{drawn[0] * 100:g}%", **more, "draw:distance": f"{dash[1] * 100:g}%"}))
    return E("office:document-styles", {"office:version": VERSION}, looks)


def _broken(dash: tuple) -> dict:
    name = next((k for k, v in DASHES.items() if v == dash), None) if dash else None
    return {"draw:stroke": "dash", "draw:stroke-dash": name} if name else {}


def stock_order(ch) -> list | None:
    """The series of a stock chart in the order an OpenDocument one has them: volume, open, low, high, close. None: it is not
    one that can be written as such (chart:stock has candles only with an opening value, and one series of volumes)."""
    if not ch.stock:
        return None
    lines = [s for s in ch.series if (s.kind or ch.kind) == "line"]
    volumes = [s for s in ch.series if s not in lines]
    if len(lines) != (4 if ch.updown else 3) or len(volumes) > 1 or any((s.kind or ch.kind) != "col" for s in volumes):
        return None
    if len({s.second for s in lines}) != 1 or any(s.second == lines[0].second for s in volumes):
        return None
    *opening, high, low, close = lines
    return [*volumes, *opening, low, high, close]


def chart_left_out(ch) -> str | None:
    """What a chart document does not say of a chart, to be counted: None when nothing of this kind."""
    return "high-low lines and up/down bars of line charts" if (ch.span or ch.updown) and stock_order(ch) is None else None


def chart_document(ch, width: float, height: float, points: list, link=None) -> ET.Element:
    """officeport.chart's Chart as an ODF chart document: its kind and grouping, title, legend, axes, series with their
    colours and the chart's own table (a header row of series names, a row a category). `link`
    (sheet.chartrefs.Linker), for a chart in a spreadsheet, ties it to the cells when all of it can be."""
    styles = Styles("ch")
    root = E("office:document-content", {"office:version": VERSION})
    auto = E("office:automatic-styles")

    def number_format(code: str) -> str | None:
        """The name of a number style for a format; None: as each value is."""
        if not code or code == "General":
            return None
        m = re.fullmatch(r"(#,##)?0(?:\.(0*)(#*))?(%?)", code)
        if m is None and code not in formats:  # with text, colours, a sign's own form: as the sheets write it
            formats[code] = f"N{len(formats) + 1}"
            names = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items() if k in ("number", "style", "fo", "text"))
            auto.extend(ET.fromstring(f"<styles {names}>{numfmt.to_ods(formats[code], code)}</styles>"))
        if code not in formats:
            formats[code] = f"N{len(formats) + 1}"
            fixed, more = len(m.group(2) or ""), len(m.group(3) or "")
            style = E("number:percentage-style" if m.group(4) else "number:number-style", {"style:name": formats[code]},
                      E("number:number", {"number:decimal-places": str(fixed + more), "number:min-decimal-places": str(fixed),
                                          "number:min-integer-digits": "1", "number:grouping": "true" if m.group(1) else None}))
            if m.group(4):
                style.append(E("number:text", text="%"))
            auto.append(style)
        return formats[code]

    def named(code: str) -> dict | None:
        name = number_format(code)
        return {"style:data-style-name": name} if name else None

    def bare(fill=None, line=None, width=0.75) -> dict:
        """What an area or line of the chart is drawn with; said even when it is nothing, or a program puts its own."""
        g = {"draw:fill": "solid", "draw:fill-color": hexc(fill)} if fill else {"draw:fill": "none"}
        g.update({"draw:stroke": "solid", "svg:stroke-color": hexc(line), "svg:stroke-width": pt(width)} if line else {"draw:stroke": "none"})
        return {"graphic-properties": g}

    formats: dict = {}

    def tstyle(ts, extra=None, how=None):
        t = {"fo:font-size": pt(ts.size), "fo:font-weight": "bold" if ts.bold else "normal"}
        if ts.color:
            t["fo:color"] = hexc(ts.color)
        if ts.font:
            t["style:font-name"] = ts.font
            t["fo:font-family"] = _family(ts.font)
        return styles.get("chart", "s", {"text-properties": t, **(extra or {})}, how)

    cp = {}
    if ch.kind == "bar":
        cp["chart:vertical"] = "true"
    if ch.grouping == "percentStacked":
        cp["chart:percentage"] = "true"
    elif ch.grouping == "stacked":
        cp["chart:stacked"] = "true"
    if ch.kind in ("col", "bar"):
        cp["chart:gap-width"] = str(int(ch.gap))
        cp["chart:overlap"] = str(int(ch.overlap))
    stock = stock_order(ch)
    if stock is not None:
        ch = replace(ch, series=stock)
        cp.pop("chart:gap-width", None)
        cp.pop("chart:overlap", None)
        cp["chart:japanese-candle-stick"] = "true" if ch.updown else "false"
        volume = any((s.kind or ch.kind) == "col" for s in ch.series)
        if volume or ch.updown:  # the width of the columns, or else of the candles
            cp["chart:gap-width"] = str(int(ch.gap if volume else ch.updown.gap))
    lines = [charts._lined(ch, s) for s in ch.series]
    wheel = ch.kind == "radar"  # OpenDocument's runs counterclockwise
    paired = ch.kind in ("scatter", "bubble")  # each point has a place of its own along both axes
    if any(lines) and stock is None:
        cp["chart:symbol-type"] = "none"
        cp["chart:lines"] = "true"
    if any(s.smooth for s in ch.series):
        cp["chart:interpolation"] = "cubic-spline"
    if ch.kind in ("pie", "doughnut"):
        cp["chart:angle-offset"] = f"{(90 - ch.turned) % 360:g}"  # counterclockwise from three o'clock
    plot_style = styles.get("chart", "s", {"chart-properties": cp})
    cats = list(ch.series[0].cats) if ch.series else []
    n = max([len(cats)] + [len(s.vals) for s in ch.series])
    columns: list = []  # the chart's own table beside its first column: (heading, values)

    def column(name: str, values: list) -> str:
        """The cells of one more column of the table."""
        columns.append((name, values))
        col = _col(len(columns))
        return f"local-table.${col}$2:.${col}${n + 1}"

    held = [column(s.name or "", s.sizes if ch.kind == "bubble" else s.vals) for s in ch.series]  # what each series counts
    domains = []
    for s in ch.series if paired else ():
        xs = xs_of(s)
        domains.append(([column("", s.vals)] if ch.kind == "bubble" else []) + [column("", xs)])  # upright before level
    sides = {(k, j): [column("", list(side)) for side in (bars.more, bars.less)]
             for k, s in enumerate(ch.series) for j, bars in enumerate(s.errors) if bars.kind == "cust"}
    kind_class = "chart:filled-radar" if ch.kind == "radar" and ch.filled else CHART_CLASS.get(ch.kind, "chart:bar")
    if stock is not None:
        kind_class = "chart:stock"
    cells = link.odf(ch) if link else None  # of the document the chart stands in
    held_here = {"xlink:href": "..", "xlink:type": "simple"} if cells else {}
    chart_el = E("chart:chart", {"chart:style-name": styles.get("chart", "s", bare(ch.fill, *(ch.frame or ()))), "svg:width": pt(width), "svg:height": pt(height),
                                 "chart:class": kind_class, **held_here})
    categories = []  # the element naming them, when there is one
    if not cells:
        categories = [E("chart:categories", {"table:cell-range-address": f"local-table.$A$2:.$A${n + 1}"})]
    elif cells["categories"]:
        categories = [E("chart:categories", {"table:cell-range-address": cells["categories"]})]
    said_as_text = {"chartooo:axis-type": "text"} if cells else {}  # cells of dates would otherwise make a date axis
    if ch.title:
        chart_el.append(E("chart:title", {"chart:style-name": tstyle(ch.title_style)}, E("text:p", text=ch.title)))
    if ch.legend:
        spot = {"svg:x": pt(ch.legend_at[0] * width), "svg:y": pt(ch.legend_at[1] * height)} if ch.legend_at else {}
        chart_el.append(E("chart:legend", {"chart:legend-position": LEGEND_POS.get(ch.legend, "end"),
                                           "chart:style-name": tstyle(ch.legend_style, bare()), **spot}))
    last = f"{_col(len(columns))}{n + 1}"
    plot = E("chart:plot-area", {"chart:style-name": plot_style, **({} if cells else {
        "table:cell-range-address": f"local-table.$A$1:.${last}", "chart:data-source-has-labels": "both"})})
    if ch.plot:
        where = {k: pt(v * n_) for k, v, n_ in zip(("svg:x", "svg:y", "svg:width", "svg:height"), ch.plot, (width, height) * 2, strict=False)}
        if ch.plot[4]:
            plot.append(E("chartooo:coordinate-region", where))
        else:
            for k, v in where.items():
                plot.set(q(k), v)

    def axis_title(axis, title) -> None:
        if title is not None:
            look = tstyle(title.style, {"chart-properties": {"style:rotation-angle": f"{title.turn % 360:g}"}})
            axis.append(E("chart:title", {"chart:style-name": look}, *(E("text:p", text=line) for line in title.text.split("\n"))))

    def limits(axis) -> dict:
        out = {k: _num(v, 6) for k, v in (("chart:minimum", axis.low), ("chart:maximum", axis.high),
                                          ("chart:interval-major", axis.unit)) if v is not None}
        return {**out, "chart:logarithmic": "true"} if axis.log else out

    def value_axis(ax, dimension: str, name: str, cross: str, grid: str | None = None, more: dict | None = None) -> None:
        """An axis of values: the second one, and both of a chart whose points have a place along both."""
        el = E("chart:axis", {"chart:dimension": dimension, "chart:name": name, "chart:style-name": tstyle(
            ax.style, {"chart-properties": {
                "chart:display-label": "true" if ax.shown and ax.labels != "none" else "false", "chart:tick-marks-major-outer": "true" if ax.ticks else "false",
                "chart:reverse-direction": "true" if ax.reverse else None, "chart:axis-label-position": BESIDE.get(ax.labels),
                "chart:axis-position": cross, "chart:link-data-style-to-source": "false",
                **limits(ax), **(more or {})}, **bare(None, ax.line)}, named(ax.fmt))})
        axis_title(el, ax.title)
        if grid:
            el.append(E("chart:grid", {"chart:class": "major", "chart:style-name": styles.get("chart", "s", bare(None, grid))}))
        plot.append(el)

    if paired:
        for ax, dimension in ((ch.across or charts.SecondAxis(), "x"), (ch.upward or charts.SecondAxis(), "y")):
            value_axis(ax, dimension, f"primary-{dimension}", _num(ax.cross, 6) if isinstance(ax.cross, float) else CROSS.get(ax.cross, "0"), ax.grid)
    elif ch.kind not in ("pie", "doughnut"):
        def stands(spec, first: str) -> str:
            """chart:axis-position: where the axis stands on the other one."""
            return _num(spec, 6) if isinstance(spec, float) else {"max": "end", "min": "start"}.get(spec, first)

        xa = E("chart:axis", {"chart:dimension": "x", "chart:name": "primary-x", **said_as_text, "chart:style-name": tstyle(
            ch.cat_style, {"chart-properties": {"chart:display-label": "true" if ch.cat_axis and ch.cat_labels_at != "none" else "false",
                                                "chart:axis-position": stands(ch.cat_cross, "0"),
                                                "chart:axis-label-position": BESIDE.get(ch.cat_labels_at),
                                                "chart:reverse-direction": "true" if ch.cat_reverse != wheel else "false",
                                                "style:rotation-angle": f"{ch.cat_turn % 360:g}",
                                                "chart:text-overlap": "true" if ch.label_step == 1 else None,
                                                "loext:major-origin": "0.5" if any(lines) and not wheel else None,
                                                "chart:tick-marks-major-outer": "true" if ch.cat_ticks else "false"},
                           **bare(None, ch.cat_line if ch.cat_axis else None)})}, *categories)
        ya = E("chart:axis", {"chart:dimension": "y", "chart:name": "primary-y", "chart:style-name": tstyle(
            ch.axis_style, {"chart-properties": {
                "chart:display-label": "true" if ch.val_axis and ch.val_labels_at != "none" else "false",
                "chart:tick-marks-major-outer": "true" if ch.val_ticks else "false",
                "chart:reverse-direction": "true" if ch.val_reverse else None, "chart:axis-position": stands(ch.val_cross, "start"),
                "chart:axis-label-position": BESIDE.get(ch.val_labels_at),
                "chart:link-data-style-to-source": "false", "chart:gap-width": cp.get("chart:gap-width") if stock is not None else None,
                **limits(ch)}, **bare(None, ch.val_line if ch.val_axis else None)}, named(ch.val_fmt))})
        axis_title(ya, ch.val_title)
        if ch.gridlines:
            ya.append(E("chart:grid", {"chart:class": "major", "chart:style-name": styles.get("chart", "s", bare(None, ch.grid))}))
        if ch.fine:
            ya.append(E("chart:grid", {"chart:class": "minor", "chart:style-name": styles.get("chart", "s", bare(None, ch.fine))}))
        if ch.cat_title is not None:
            axis_title(xa, ch.cat_title)
            xa.insert(0, xa[-1])  # the title comes before the categories
            del xa[-1]
        plot.extend([xa, ya])
    if ch.kind in ("pie", "doughnut"):  # no axis is seen, but one names the slices and says that the first ring is
        # the inner one (left unsaid, LibreOffice draws it outermost), and the other says which way round they go
        plot.extend([
            E("chart:axis", {"chart:dimension": "x", "chart:name": "primary-x", "chart:style-name": styles.get("chart", "s", {"chart-properties": {
                "chart:display-label": "false", "chart:reverse-direction": "false"}, **bare()})}, *categories),
            E("chart:axis", {"chart:dimension": "y", "chart:name": "primary-y", "chart:style-name": styles.get("chart", "s", {"chart-properties": {
                "chart:display-label": "false", "chart:reverse-direction": "false" if ch.backwards else "true"}, **bare()})})])
    if ch.kind not in ("pie", "doughnut") and any(s.second for s in ch.series):
        far = ch.second or charts.SecondAxis(cross="max")
        cross = far.cross
        if not paired and far.far_reverse not in (None, ch.cat_reverse):  # ODF's second axis stands on the one category axis
            cross = {"max": "min", "min": "max", "autoZero": "max"}.get(cross, cross)
        candles = stock is not None and ch.updown is not None and ch.updown.second and any((s.kind or ch.kind) == "col" for s in ch.series)
        value_axis(far, "y", "secondary-y", "end" if paired or cross == "max" else "start" if cross in ("min", "autoZero") else _num(cross, 6),
                   more={"chart:gap-width": str(int(ch.updown.gap))} if candles else None)
    for k, s in enumerate(ch.series):
        col = _col(k + 1)
        g: dict = {}
        c = s.color or (charts.ACCENTS[k % len(charts.ACCENTS)] if charts.ACCENTS else None)
        if c:
            g["draw:fill"] = "solid"
            g["draw:fill-color"] = hexc(c)
            g["svg:stroke-color"] = hexc(s.line or c)
            if lines[k]:
                g.update({"draw:stroke": "solid", "svg:stroke-width": pt(s.width), **_broken(s.dash)} if s.width else {"draw:stroke": "none"})
            else:
                g.update(_edge(s.edge))
        if lines[k] and not s.width and s.marker_color:
            g["svg:stroke-color"] = g["draw:fill-color"] = hexc(s.marker_color)
        labelled = s.labels or bool(paired and s.says)
        said = {*(s.says or ("y",) * bool(s.labels))}
        number = "value" if said & {"y", "size"} else "none"
        if "share" in said:
            number = "value-and-percentage" if "y" in said else "percentage"
        cp = {"chart:data-label-number": number, "chart:link-data-style-to-source": "false"}
        if "name" in said:
            cp["chart:data-label-series"] = "true"
        if "x" in said and not paired:
            cp["chart:data-label-text"] = "true"
        if len(said) > 1:
            cp["_between"] = "\n" if not s.between_said and tuple(s.says) == ("x", "share") else s.between
        if s.out and ch.kind in ("pie", "doughnut"):
            cp["chart:pie-offset"] = str(round(s.out * 100))
        if len({x.smooth for x in ch.series}) > 1:
            cp["chart:interpolation"] = "cubic-spline" if s.smooth else "none"
        where = LABEL_POS.get(s.label_pos)
        if labelled and where:
            cp["chart:label-position"] = where
        if lines[k] and s.marker not in ("none", "", None):
            cp.update({"chart:symbol-type": "named-symbol", "chart:symbol-name": SYMBOLS.get(s.marker, "circle"), "chart:symbol-width": pt(s.marker_size),
                       "chart:symbol-height": pt(s.marker_size)})
        sp = {"chart-properties": cp, "graphic-properties": g}
        own = {"chart:class": CHART_CLASS.get(s.kind or ch.kind, "chart:bar")} if any(x.kind for x in ch.series) else {"chart:class": kind_class} if paired else {}
        if stock is not None:
            own = {"chart:class": "chart:bar" if (s.kind or ch.kind) == "col" else "chart:stock"}
        if any(x.second for x in ch.series):
            own["chart:attached-axis"] = "secondary-y" if s.second else "primary-y"
        values, label, across = cells["series"][k] if cells else (held[k], f"local-table.${col}$1", domains[k] if paired else [])
        ser = E("chart:series", {**own, "chart:style-name": tstyle(s.label_style, sp, named(s.label_fmt or s.fmt)),
                                 "chart:values-cell-range-address": values,
                                 "chart:label-cell-address": label})
        ser.extend([E("chart:domain", {"table:cell-range-address": where}) for where in across])
        for t in s.trends if ch.kind not in ("pie", "doughnut", "radar") else ():
            rp = {"chart:regression-type": REGRESSION.get(t.kind, "linear"), "chart:regression-name": t.name or None,
                  "chart:regression-max-degree": str(t.order) if t.kind == "poly" else None,
                  "chart:regression-period": str(t.period) if t.kind == "movingAvg" else None,
                  "chart:regression-extrapolate-forward": _num(t.forward, 6) if t.forward else None,
                  "chart:regression-extrapolate-backward": _num(t.backward, 6) if t.backward else None,
                  "chart:regression-force-intercept": "true" if t.intercept is not None else None,
                  "chart:regression-intercept-value": _num(t.intercept, 6) if t.intercept is not None else None}
            said = [E("chart:equation", {"chart:style-name": tstyle(s.label_style), "chart:display-equation": "true" if t.equation else "false", "chart:display-r-square": "true" if t.fit else "false"})]
            ser.append(E("chart:regression-curve", {"chart:style-name": styles.get("chart", "s", {
                "chart-properties": rp, "graphic-properties": {**bare(None, t.color, t.width)["graphic-properties"], **_broken(t.dash)}})},
                         *(said if t.equation or t.fit else ())))
        for j, bars in enumerate(s.errors if ch.kind not in ("pie", "doughnut", "radar") else ()):
            ep = {"chart:error-category": ERRORS.get(bars.kind, "constant"), "chart:error-upper-indicator": "true" if bars.plus else "false",
                  "chart:error-lower-indicator": "true" if bars.minus else "false"}
            if bars.kind == "cust":
                ep["chart:error-upper-range"], ep["chart:error-lower-range"] = sides[k, j]
            elif bars.kind == "percentage":
                ep["chart:error-percentage"] = _num(bars.value, 6)
            elif bars.kind == "stdDev":
                ep["loext:std-weight"] = _num(bars.value, 6)
            elif bars.kind == "fixedVal":
                ep["chart:error-upper-limit"] = ep["chart:error-lower-limit"] = _num(bars.value, 6)
            ser.append(E("chart:error-indicator", {"chart:dimension": "x" if bars.across else "y", "chart:style-name": styles.get(
                "chart", "s", {"chart-properties": ep, **bare(None, bars.color, bars.width)})}))
        dots: list = []  # what each point has of its own: its colour, no label, a label elsewhere
        each = ch.kind in ("pie", "doughnut") or (ch.vary and len(ch.series) == 1 and points)
        for i in range(n if each or s.points or (labelled and (s.no_label or s.label_at)) else 0):
            look: dict = {}
            pc = points[i % len(points)] if each and points else None
            own = s.points.get(i)
            if own is not None and own.fill is not None and not lines[k]:
                pc = own.fill
            if pc:
                look["graphic-properties"] = {"draw:fill": "solid", "draw:fill-color": hexc(pc)}
            elif pc == "":
                look["graphic-properties"] = {"draw:fill": "none"}
            if own is not None and own.edge is not None and not lines[k]:
                look.setdefault("graphic-properties", {}).update(_edge(own.edge))
            if labelled and str(i) in s.no_label:
                look["chart-properties"] = {"chart:data-label-number": "none"}
            elif labelled and LABEL_POS.get(s.label_at.get(str(i), ("",))[0]) not in (None, where):
                look["chart-properties"] = {"chart:data-label-number": number, "chart:label-position": LABEL_POS[s.label_at[str(i)][0]]}
            if own is not None and own.out is not None and ch.kind in ("pie", "doughnut"):
                look.setdefault("chart-properties", {})["chart:pie-offset"] = str(round(own.out * 100))
            dots.append(styles.get("chart", "s", look) if look else None)
        for name, same in groupby(dots):
            times = len(list(same))
            ser.append(E("chart:data-point", {"chart:style-name": name, "chart:repeated": str(times) if times > 1 else None}))
        plot.append(ser)
    if stock is not None:
        for tag, look in (("stock-gain-marker", ch.updown and ch.updown.up), ("stock-loss-marker", ch.updown and ch.updown.down)):
            if look:
                plot.append(E(f"chart:{tag}", {"chart:style-name": styles.get("chart", "s", bare(*look))}))
        plot.append(E("chart:stock-range-line", {"chart:style-name": styles.get("chart", "s", bare(None, *(ch.span or ())))}))
    plot.append(E("chart:wall", {"chart:style-name": styles.get("chart", "s", bare())}))
    chart_el.append(plot)
    table = E("table:table", {"table:name": "local-table"})
    table.append(E("table:table-header-columns", None, E("table:table-column")))
    table.append(E("table:table-columns", None, E("table:table-column", {"table:number-columns-repeated": str(max(len(columns), 1))})))
    head = E("table:table-row", None, E("table:table-cell", None, E("text:p")))
    for name, _values in columns:
        head.append(E("table:table-cell", {"office:value-type": "string"}, E("text:p", text=name)))
    table.append(E("table:table-header-rows", None, head))
    rows = E("table:table-rows")
    for i in range(n):
        tr = E("table:table-row", None, E("table:table-cell", {"office:value-type": "string"},
                                          E("text:p", text=str(cats[i]) if i < len(cats) and cats[i] is not None else "")))
        for _name, values in columns:
            v = values[i] if i < len(values) else None
            if v is None:
                tr.append(E("table:table-cell", None, E("text:p")))
            else:
                tr.append(E("table:table-cell", {"office:value-type": "float", "office:value": repr(float(v))},
                            E("text:p", text=_num(float(v), 6))))
        rows.append(tr)
    table.append(rows)
    chart_el.append(table)
    for el in styles.elements:
        auto.append(el)
    root.append(auto)
    root.append(E("office:body", None, E("office:chart", None, chart_el)))
    return root


# --- the entry point ------------------------------------------------------------------------------------------------

def _reader(kind: str):
    if kind in ("ppt", "pps", "pot"):
        from . import ppt
        return ppt.PptDeck, pptx.Painter
    if kind in ("vsdx", "vsdm", "vstx", "vstm", "vssx", "vssm"):
        from . import vsdx
        return vsdx.VsdxDeck, vsdx.VsdxPainter
    if kind in ("odp", "otp", "odg", "otg"):
        from . import odp
        return odp.OdpDeck, odp.OdpPainter
    return pptx.Deck, pptx.Painter


def write(source: str | Path, target: str | Path, kind: str | None = None) -> dict:
    kind = (kind or Path(source).suffix).lower().lstrip(".")
    deck_cls, painter_cls = _reader(kind)
    deck = deck_cls(source)
    painter = painter_cls(deck, FontBook())
    if kind in ("ppt", "pps", "pot"):
        table = painter.engine.fonts.table
        for name, family in getattr(deck, "families", {}).items():
            if family == 1 and name not in table:
                table[name] = {"family": "roman"}
    w = Writer(deck, painter)
    data = w.write()
    Path(target).write_bytes(data)
    lost = Counter(w.lost)
    for name, count in deck.unsupported.items():
        if count and not name.startswith("preset shapes drawn"):
            lost[name] += count
    return {"slides": len(deck.slides), "pictures": w.picture_count, "charts": w.objects,
            "not_written": {k: v for k, v in sorted(lost.items()) if v}}
