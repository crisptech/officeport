"""What a drawn object of a document looks like, worked out once for the writers: its box, turn and flips, its outline, and its
fill, line and shadow in plain colours, whatever kind of file it came from (a shape's element refers to its own file's theme,
style and pictures)."""

from __future__ import annotations

import copy
import io
import math
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, field

from . import pptx, shapes
from .shapes import A, P

FULL = 14400.0


@dataclass
class Drawn:
    x: float  # its box before it is turned, from the corner of the object's
    y: float
    w: float
    h: float
    rot: float = 0.0  # degrees clockwise
    flip_h: bool = False
    flip_v: bool = False
    geometry: object = None  # a:prstGeom or a:custGeom
    paths: list = field(default_factory=list)  # (segments, how it is filled, whether it is stroked), before flips
    text_rect: tuple = (0.0, 0.0, 0.0, 0.0)
    fill: tuple | None = None  # as pptx.fill_of gives it
    line: object = None  # pptx.Line, or None
    shadow: tuple | None = None  # (colour, opacity, across, down)
    part: str | None = None  # a picture's
    crop: tuple = (0.0, 0.0, 0.0, 0.0)
    effects: tuple = ()  # pptx.recolor's
    alpha: float = 1.0
    words: object = None

    @property
    def name(self) -> str | None:
        """The preset its outline is, None for one of its own."""
        return self.geometry.get("prst") if self.geometry.tag == A + "prstGeom" else None

    @property
    def is_box(self) -> bool:
        return self.name == "rect"

    @property
    def is_line(self) -> bool:
        return self.name in ("line", "straightConnector1")

    @property
    def plain(self) -> bool:
        """Whether nothing of it shows."""
        return self.part is None and self.fill is None and self.line is None and self.words is None


def preset(name: str, **values):
    el = ET.Element(A + "prstGeom", {"prst": name})
    lst = ET.SubElement(el, A + "avLst")
    for key, value in values.items():
        ET.SubElement(lst, A + "gd", {"name": key, "fmla": f"val {value}"})
    return el


def _own_outline(points, closed: bool):
    """An outline through points given from 0 to 1 across the box."""
    el = ET.Element(A + "custGeom")
    for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
        ET.SubElement(el, A + tag)
    ET.SubElement(el, A + "rect", {"l": "0", "t": "0", "r": "r", "b": "b"})
    path = ET.SubElement(ET.SubElement(el, A + "pathLst"), A + "path", {"w": "100000", "h": "100000"})
    if not closed:
        path.set("fill", "none")
    for k, (x, y) in enumerate(points):
        step = ET.SubElement(path, A + ("lnTo" if k else "moveTo"))
        ET.SubElement(step, A + "pt", {"x": str(round(x * 100000)), "y": str(round(y * 100000))})
    if closed:
        ET.SubElement(path, A + "close")
    return el


def _simple(shape, w: float, h: float) -> Drawn:
    """One of Hangul's plain shapes, or a line that says nothing of its look."""
    line = None
    if shape.line is not None:
        line = pptx.Line()
        line.color, line.width = shape.line, shape.width
    if shape.points:
        geometry = _own_outline(shape.points, shape.fill is not None)
    elif shape.geometry == "roundRect":
        geometry = preset("roundRect", adj=round(min(0.1667 if shape.radius is None else shape.radius, 0.5) * 100000))
    else:
        geometry = preset(shape.geometry)
    return Drawn(0.0, 0.0, w, h, geometry=geometry, line=line, fill=("solid", shape.fill, 1.0) if shape.fill is not None else None)


def of(f, width: float, height: float) -> Drawn | None:
    """How an object (a Floating or a Picture: a shape, line, text box or picture) is drawn in a box of that size; None for a
    group, a chart, and what is not drawn."""
    shape = f.chart if isinstance(f.chart, shapes.Shape) else None
    turn = getattr(f, "turn", 0.0)
    if f.kind not in ("shape", "line", "textbox", "table", "picture", "box") or (f.chart is not None and shape is None):
        return None
    if shape is None and f.kind == "line":
        shape = shapes.Shape("line", line="000000")
    if shape is None:
        if f.kind in ("shape", "box") or (f.kind == "picture" and not f.part):
            return None
        d = Drawn(0.0, 0.0, width, height, turn, geometry=preset("rect"), part=f.part if f.kind == "picture" else None)
    elif shape.sp is None:
        d = _simple(shape, width, height)
        d.rot = turn
    else:
        d = _element(shape, width, height)
        if f.kind == "picture":
            d.part = f.part or d.part
    painter = pptx.Painter.__new__(pptx.Painter)
    painter.unsupported = Counter()
    holder = ET.Element(P + "spPr")
    holder.append(d.geometry)
    d.paths, d.text_rect = painter.geometry(holder, pptx.Box(0.0, 0.0, d.w, d.h))
    return d


def _element(shape, width: float, height: float) -> Drawn:
    left, top, right, bottom = shape.pad
    look, props = shape.look, shape.sp.find(P + "spPr")
    painter = pptx.Painter.__new__(pptx.Painter)
    painter.unsupported, painter.s, painter.deck = Counter(), look, None
    fill, line, _style = painter.look(shape.sp, look.rels, [])
    xfrm = props.find(A + "xfrm") if props is not None else None
    d = Drawn(left, top, max(width - left - right, 0.0), max(height - top - bottom, 0.0))
    if xfrm is not None:
        d.rot = pptx._int(xfrm.get("rot")) / 60000.0 % 360
        d.flip_h, d.flip_v = (xfrm.get(k) in ("1", "true") for k in ("flipH", "flipV"))
    geometry = None
    if props is not None:
        geometry = props.find(A + "prstGeom")
        if geometry is None:
            geometry = props.find(A + "custGeom")
    d.geometry = copy.deepcopy(geometry) if geometry is not None else preset("rect")
    if d.name is not None and pptx.geometry.preset(d.name or "rect", 10.0, 10.0, {}) is None:
        d.geometry = preset("rect")
    d.fill = None if fill is pptx.UNSET or (fill is not None and fill[0] == "group") else fill
    d.line = line if line.color is not None and line.width > 0 else None
    d.words = shape.words
    effects = props.find(A + "effectLst") if props is not None else None
    shadow = effects.find(A + "outerShdw") if effects is not None else None
    color = look.colors.first(shadow) if shadow is not None and d.fill is not None else None
    if color is not None:
        far, way = pptx._int(shadow.get("dist")) / pptx.EMU, math.radians(pptx._int(shadow.get("dir")) / 60000.0)
        alpha = color[1] * 0.6 if pptx._int(shadow.get("blurRad")) > 0 else color[1]
        d.shadow = (color[0], alpha, far * math.cos(way), far * math.sin(way))
    if shape.sp.tag == P + "pic":
        source = shape.sp.find(P + "blipFill")
        blip = source.find(A + "blip")
        d.part = look.rels.get(blip.get(pptx.R + "embed") or "", ("", None))[1]
        d.crop, d.effects = pptx._crop(source), pptx.recolor(blip, look.colors)
        dim = blip.find(A + "alphaModFix")
        d.alpha = pptx._int(dim.get("amt"), 100000) / 100000.0 if dim is not None else 1.0
    return d


def members(what: list, dx: float = 0.0, dy: float = 0.0, depth: int = 0) -> list:
    """The objects of a group and of the unturned groups in it, as (object, x, y) from the group's corner."""
    out = []
    for m in what:
        x, y = m.h_off + dx, m.v_off + dy
        if m.kind == "group" and not m.turn and depth < 16:
            out += members(m.chart or [], x, y, depth + 1)
        else:
            out.append((m, x, y))
    return out


def alone(f):
    """What a group that holds one object, itself no group, is: (object, x, y); else None."""
    if f.kind != "group" or not isinstance(f.chart, list) or getattr(f, "turn", 0.0):
        return None
    found = members(f.chart)
    return found[0] if len(found) == 1 and found[0][0].kind != "group" else None


def painted(data: bytes, effects: tuple, alpha: float = 1.0) -> tuple | None:
    """A picture with colour effects and an opacity drawn into it, for files that can't say them: (PNG bytes, its size); None
    for one that can't be read here (a metafile)."""
    from PIL import Image

    from .pdf import _recolored
    try:
        with Image.open(io.BytesIO(_recolored(data, effects) if effects else data)) as im:
            img = im.convert("RGBA")
    except (OSError, ValueError):
        return None
    if alpha < 0.999:
        img.putalpha(img.getchannel("A").point(lambda v: round(v * alpha)))
    out = io.BytesIO()
    img.save(out, "PNG")
    return out.getvalue(), img.size


def accents(chart) -> list:
    """The colours a chart's series or slices take in turn."""
    from . import chart as charts

    with charts.themed(chart.colors):
        return list(charts.ACCENTS)


def paragraphs(blocks: list) -> tuple[list, bool]:
    """The paragraphs of some blocks, those of a table's cells in order, and whether there was a table."""
    from .model import Paragraph

    out, tables = [], False
    for b in blocks:
        if isinstance(b, Paragraph):
            out.append(b)
        else:
            tables = True
            for row in b.rows:
                for cell in row.cells:
                    out += paragraphs(cell.blocks)[0]
    return out, tables


def stand_in(words, height: float) -> list:
    """WordArt as a line of ordinary text about as tall as its box, for where text can't be stretched."""
    from .model import Inline, Paragraph

    size = max(min(round(height * 0.8), 400), 1)
    rp = {"font_ascii": words.font or "Arial", "font_hAnsi": words.font or "Arial", "sz": float(size), "b": words.bold, "i": words.italic}
    return [Paragraph({"jc": "center"}, [Inline("t", words.text, rp)], rp)]


def spread(what: list, w: float, h: float, turn: float = 0.0) -> list:
    """The objects of a group of that size as (object, x, y, how far the groups round it turn it), for files whose groups can't
    be turned: an object in a turned group stands turned where the group puts it."""
    out = []
    for m, x, y in members(what):
        if m.kind == "group":
            inner = [(o, ox + x, oy + y, t) for o, ox, oy, t in spread(m.chart or [], m.width, m.height, m.turn)]
        else:
            inner = [(m, x, y, 0.0)]
        for o, ox, oy, t in inner:
            if turn:
                a = math.radians(turn)
                dx, dy = ox + o.width / 2 - w / 2, oy + o.height / 2 - h / 2
                ox = w / 2 + dx * math.cos(a) - dy * math.sin(a) - o.width / 2
                oy = h / 2 + dx * math.sin(a) + dy * math.cos(a) - o.height / 2
            out.append((o, ox, oy, (t + turn) % 360))
    return out
