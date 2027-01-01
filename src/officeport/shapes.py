"""Shapes in documents. A shape from a Word, OpenDocument or RTF file carries its DrawingML element (`sp`: p:sp or p:pic,
as a slide holds it) and the colours, theme and pictures it refers to (`look`), and is drawn by the slides' painter
(pptx.Painter): every preset and custom outline, gradients, pictures, dashes, arrowheads, shadows, turned and flipped.
Hangul's own shapes are plain ones with a colour for their fill and line.
"""

from __future__ import annotations

import copy
import math
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass

from . import chart as charts

A = charts.A
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"


@dataclass
class Words:
    text: str
    font: str = ""
    bold: bool = False
    italic: bool = False


@dataclass
class Shape:
    geometry: str = "rect"
    fill: str | None = None
    line: str | None = None
    width: float = 0.75
    points: tuple | None = None  # an outline of its own, (x, y) from 0 to 1 across the box (a drawn line: its two ends)
    radius: float | None = None  # a rounded rectangle's corner radius as a share of its shorter side
    sp: object = None  # its DrawingML element, p:sp or p:pic; the look above is then not used
    look: object = None  # Look: what the element refers to
    words: Words | None = None  # WordArt: text stretched over the shape's box, in its fill
    pad: tuple = (0.0, 0.0, 0.0, 0.0)  # left, top, right, bottom: room its box has beyond the shape (wp:effectExtent)

    def flipped(self, which: str) -> bool:
        props = self.sp.find(P + "spPr") if self.sp is not None else None
        xfrm = props.find(A + "xfrm") if props is not None else None
        return xfrm is not None and xfrm.get(which) in ("1", "true")

    def flip(self, across: bool, down: bool) -> None:
        """Mirrors the shape in its box, as a flipped group mirrors what is in it."""
        if self.sp is None:
            return
        place(self.sp, 0, 0, 0, 0)
        xfrm = self.sp.find(P + "spPr").find(A + "xfrm")
        for name, on in (("flipH", across), ("flipV", down)):
            if on:
                xfrm.set(name, "0" if xfrm.get(name) in ("1", "true") else "1")
        if across != down and xfrm.get("rot"):
            xfrm.set("rot", str(-int(xfrm.get("rot")) % 21600000))


class Look:
    """What a shape's element refers to: the document's theme and colours, and its pictures (id -> (type, part))."""

    def __init__(self, theme=None, rels: dict | None = None, cmap: dict | None = None):
        from . import pptx

        self.theme = theme or pptx.Theme()
        self.colors = pptx.Colors(self.theme.scheme, cmap or {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"})
        self.rels = rels if rels is not None else {}
        self.layout_rels = self.master_rels = self.rels

    @staticmethod
    def inherited(_ph) -> list:
        return []


def around(w: float, h: float, turn: float) -> tuple:
    """The width and height of the upright box round one that is turned."""
    a = math.radians(turn)
    cos, sin = abs(math.cos(a)), abs(math.sin(a))
    return w * cos + h * sin, w * sin + h * cos


def element(tag: str, *children):
    """A p: element, `tag` such as "sp", holding the children that are there."""
    el = ET.Element(P + tag)
    el.extend(c for c in children if c is not None)
    return el


def renamed(el, tag: str):
    """A copy of an element under a p: name (a wps:spPr is a p:spPr)."""
    if el is None:
        return None
    out = copy.copy(el)
    out.tag = P + tag
    return out


def place(sp, x: float, y: float, w: float, h: float) -> None:
    """Sets where an element sits, keeping how it is turned and flipped."""
    pr = sp.find(P + "spPr")
    if pr is None:
        pr = ET.Element(P + "spPr")
        sp.insert(0, pr)
    old = pr.find(A + "xfrm")
    new = ET.Element(A + "xfrm", {k: v for k, v in old.attrib.items() if k in ("rot", "flipH", "flipV")} if old is not None else {})
    ET.SubElement(new, A + "off", {"x": str(round(x * 12700)), "y": str(round(y * 12700))})
    ET.SubElement(new, A + "ext", {"cx": str(max(round(w * 12700), 0)), "cy": str(max(round(h * 12700), 0))})
    if old is not None:
        pr.remove(old)
    pr.insert(0, new)


def text_rect(shape: Shape | None, w: float, h: float) -> tuple:
    """Where a shape's text goes in its box (left, top, right, bottom), its geometry's text rectangle; the whole box when
    it has none."""
    if shape is None or shape.sp is None:
        return 0.0, 0.0, w, h
    from . import geometry, pptx

    props = shape.sp.find(P + "spPr")
    preset = props.find(A + "prstGeom") if props is not None else None
    if preset is None or preset.get("prst") in (None, "rect"):
        return 0.0, 0.0, w, h
    try:
        found = geometry.preset(preset.get("prst"), w, h, pptx.adjustments(preset))
    except (ArithmeticError, ValueError, IndexError):
        found = None
    if found is None or found[1][2] - found[1][0] < 1 or found[1][3] - found[1][1] < 1:
        return 0.0, 0.0, w, h
    return found[1]


def paint(shape: Shape, x: float, y: float, w: float, h: float, unsupported) -> list:
    """The drawing operations of a shape that carries its element, in a box at (x, y)."""
    from . import pptx

    left, top, right, bottom = shape.pad
    place(shape.sp, x + left, y + top, max(w - left - right, 0.0), max(h - top - bottom, 0.0))
    painter = pptx.Painter.__new__(pptx.Painter)
    painter.unsupported, painter.s, painter.deck = unsupported, shape.look, None
    out: list = []
    draw = painter.picture if shape.sp.tag == P + "pic" else painter.shape
    try:
        draw(shape.sp, shape.look.rels, out, None, None)
    except (ArithmeticError, ValueError, IndexError):
        unsupported["shape with values that cannot be drawn"] += 1
        return []
    return out


def read(sp_pr, style, look: Look) -> Shape:
    """A shape from its wps:spPr and wps:style (a DrawingML shape anywhere holds the same)."""
    return Shape(sp=element("sp", renamed(sp_pr, "spPr") if sp_pr is not None else ET.Element(P + "spPr"),
                            renamed(style, "style")), look=look)


def picture_is_plain(blip_fill, sp_pr) -> bool:
    """Whether a picture is just its pixels in its box: not cropped, recoloured, see-through, outlined, shaped or flipped."""
    from . import pptx

    blip = blip_fill.find(A + "blip")
    if any(abs(v) > 1e-6 for v in pptx._crop(blip_fill)) or any(c.tag != A + "extLst" for c in blip):
        return False
    if sp_pr is None:
        return True
    geometry, line, xfrm = sp_pr.find(A + "prstGeom"), sp_pr.find(A + "ln"), sp_pr.find(A + "xfrm")
    return not (sp_pr.find(A + "custGeom") is not None or (geometry is not None and geometry.get("prst") != "rect")
                or (line is not None and line.find(A + "noFill") is None and len(line))
                or sp_pr.find(A + "solidFill") is not None or sp_pr.find(A + "gradFill") is not None
                or (xfrm is not None and (xfrm.get("flipH") in ("1", "true") or xfrm.get("flipV") in ("1", "true"))))


def picture(blip_fill, sp_pr, look: Look) -> Shape:
    """A picture that is more than its pixels in its box."""
    fill = copy.deepcopy(blip_fill)
    fill.tag = P + "blipFill"
    blip = fill.find(A + "blip")
    for ext in blip.findall(A + "extLst"):  # an SVG original: the bitmap beside it is drawn
        blip.remove(ext)
    return Shape(sp=element("pic", fill, renamed(sp_pr, "spPr")), look=look)


def outline(shape: Shape, w: float, h: float) -> list:
    """The shape's outline as points, its box from (0, 0) to (w, h)."""
    if shape.points:
        return [(x * w, y * h) for x, y in shape.points]
    if shape.geometry == "ellipse":
        n = 72
        return [(w / 2 + w / 2 * math.cos(2 * math.pi * k / n), h / 2 + h / 2 * math.sin(2 * math.pi * k / n)) for k in range(n)]
    if shape.geometry == "roundRect":
        r = min(w, h) * (0.1667 if shape.radius is None else shape.radius)
        points = []
        for cx, cy, start in ((w - r, r, -90), (w - r, h - r, 0), (r, h - r, 90), (r, r, 180)):
            for k in range(7):
                a = math.radians(start + 15 * k)
                points.append((cx + r * math.cos(a), cy + r * math.sin(a)))
        return points
    return [(0, 0), (w, 0), (w, h), (0, h)]


def ops(shape: Shape, x: float, y: float, w: float, h: float, unsupported=None) -> list:
    """The drawing operations of a shape placed at (x, y) with that size."""
    if shape.sp is not None:
        return paint(shape, x, y, w, h, unsupported if unsupported is not None else Counter())
    if shape.fill is None and shape.line is None:
        return []
    return [("P", x, y, outline(shape, w, h), shape.fill, shape.line, shape.width)]
