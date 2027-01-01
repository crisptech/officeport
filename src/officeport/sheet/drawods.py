"""The pictures, charts, text boxes and simple shapes over a sheet's cells as OpenDocument frames (ODF 1.3 Part 3,
10), each anchored to the cell its box begins in. Where they stand is worked out as drawwrite does; a chart is a
chart object of its own, written as the presentations' are (odpwrite.chart_document). Shapes of other outlines, and those
with dashes, arrowheads, gradients, pictures or shadows, are custom shapes with their outline as an enhanced path."""

from __future__ import annotations

import math
import re
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import replace

from .. import drawn, odpwrite, pptx, shapes
from .._presets import DEFS
from ..model import Floating
from . import drawwrite, xmlio
from .chartrefs import Linker
from .model import Sheet, Workbook, col_letter

DRAW_NS = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
CHART_MIME = "application/vnd.oasis.opendocument.chart"
_A = drawwrite.A
_P = drawwrite.P
_GEOMETRY = {"rect": "draw:rect", "ellipse": "draw:ellipse", "roundRect": "draw:rect"}
_STRAIGHT = ("line", "straightConnector1")
NOT_A_SHAPE = "Shapes of other outlines over cells left out"
LEVEL = "Turned text in shapes over cells written level"
UNGROUPED = "Grouped drawings written one by one"
CROP = "Cropped pictures over cells written whole"


def _pt(v: float) -> str:
    return f"{v:.3f}pt"


class Ods:
    def __init__(self, wb: Workbook, width: float):
        self.wb, self.width = wb, width
        self.media = drawwrite.Media(wb, "Pictures/")
        self.link = Linker(wb)
        self.files: dict = {}  # name -> (bytes, media type)
        self.styles: list = []  # automatic styles of content.xml
        self.notes: Counter = Counter()
        self.graphic: dict = {}  # properties -> style name
        self.text: dict = {}
        self.objects = 0
        self.count = 0
        self.pen = _Pen(self)  # fills and lines as a presentation's, with the gradients and markers they name

    def definitions(self) -> str:
        """The gradients, dashes, arrowheads and picture fills the styles name, for office:styles."""
        return "".join(ET.tostring(el, encoding="unicode") for el in self.pen.extra_els)

    def sheet(self, sheet: Sheet) -> dict:
        """(row, column) -> the frames anchored there, as XML."""
        items = drawwrite.drawings(sheet, self.width, self.notes)
        if not items:
            return {}
        grid = drawwrite.Grid(sheet, self.width)
        name = sheet.name
        quoted = name if name.replace("_", "").isalnum() else "'" + name.replace("'", "''") + "'"
        out: dict = {}
        for it in items:
            if it.d.inside is not None and drawwrite._lying(it.d, it.turn) is None:
                self.notes[UNGROUPED] += 1
            x, y, w, h = it.box
            cover = drawwrite._swapped(it.box) if drawwrite.turned_over(it.turn) else it.box
            row, _down, col, _along = grid.corner(cover[0], cover[1])
            end_row, end_down, end_col, end_along = grid.corner(cover[0] + cover[2], cover[1] + cover[3])
            self.count += 1
            # a frame in a cell is placed from that cell's corner
            at = replace(it, box=(x - grid.cols.start(col), y - grid.rows.start(row), w, h))
            attrs = f' draw:z-index="{self.count}" draw:name="Object {self.count}"'
            if not it.turn % 360:  # a turned frame given an end cell is stretched to it by what reads it
                attrs = (f' table:end-cell-address="{xmlio.attr(quoted)}.{col_letter(end_col)}{end_row + 1}" '
                         f'table:end-x="{_pt(end_along)}" table:end-y="{_pt(end_down)}"' + attrs)
            made = self.object(at, attrs)
            if made is None:
                self.count -= 1
                continue
            if it.d.link:
                made = (f'<draw:a xlink:type="simple" xlink:href="{xmlio.attr(it.d.link)}">{made}</draw:a>')
            out[(row, col)] = out.get((row, col), "") + made
        return out

    # ---- styles

    def style(self, props: str, family: str = "graphic") -> str:
        table = self.graphic if family == "graphic" else self.text
        key = (family, props)
        name = table.get(key)
        if name is None:
            prefix = {"graphic": "gr", "paragraph": "P", "text": "T"}[family]
            name = table[key] = f"{prefix}{len(self.styles) + 1}"
            tag = {"graphic": "graphic-properties", "paragraph": "paragraph-properties", "text": "text-properties"}[family]
            self.styles.append(f'<style:style style:name="{name}" style:family="{family}"><style:{tag} {props}/></style:style>')
        return name

    # ---- objects

    def position(self, it) -> str:
        x, y, w, h = it.box
        size = f' svg:width="{_pt(w)}" svg:height="{_pt(h)}"'
        turn = it.turn % 360
        if abs(turn) < 1e-6:
            return f' svg:x="{_pt(x)}" svg:y="{_pt(y)}"{size}'
        t = math.radians(turn)
        cos, sin = math.cos(t), math.sin(t)
        cx, cy = x + w / 2, y + h / 2
        rx, ry = cos * w / 2 - sin * h / 2, sin * w / 2 + cos * h / 2
        return f'{size} draw:transform="rotate({-t:.6f}) translate({_pt(cx - rx)} {_pt(cy - ry)})"'

    def object(self, it, attrs: str) -> str | None:
        d = it.d
        if d.kind == "chart":
            return self.chart(it, attrs)
        if drawwrite.is_picture(d):
            return self.picture(it, attrs)
        return self.shape(it, attrs)

    def chart(self, it, attrs: str) -> str:
        ch = drawwrite.as_shown(it.d)
        _x, _y, w, h = it.box
        self.objects += 1
        folder = f"Object {self.objects}"
        root = odpwrite.chart_document(ch, w, h, drawn.accents(ch), self.link)
        self.files[folder + "/content.xml"] = (odpwrite._xml(root), "text/xml")
        looks = odpwrite.chart_styles(ch)
        if looks is not None:
            self.files[folder + "/styles.xml"] = (odpwrite._xml(looks), "text/xml")
        self.files[folder + "/"] = (b"", CHART_MIME)
        if left_out := odpwrite.chart_left_out(ch):
            self.notes[left_out] += 1
        # the ranges a change to which has the chart drawn again
        ranges = [el.get(a) for el in root.iter() for a in (odpwrite.q("chart:values-cell-range-address"), odpwrite.q("chart:label-cell-address"),
                  odpwrite.q("table:cell-range-address")) if el.get(a)]
        watched = ""
        if root.find(".//" + odpwrite.q("chart:chart")).get(odpwrite.q("xlink:href")) == "..":
            watched = f' draw:notify-on-update-of-ranges="{xmlio.attr(" ".join(ranges))}"'
        else:
            self.notes[drawwrite.CHART_VALUES] += 1
        edge = (f'draw:stroke="solid" svg:stroke-color="#{ch.frame[0]}" svg:stroke-width="{_pt(ch.frame[1])}"'
                if ch.frame else 'draw:stroke="none"')
        style = self.style(edge + ' draw:fill="solid" draw:fill-color="#FFFFFF"')
        return (f'<draw:frame{attrs} draw:style-name="{style}"{self.position(it)}><draw:object{watched} xlink:href="./{folder}" '
                'xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>')

    def picture(self, it, attrs: str) -> str | None:
        d = it.d
        part, crop, flips = d.part, None, ()
        if d.shape is not None:
            props = d.shape.sp.find(_P + "spPr")
            fill = d.shape.sp.find(_P + "blipFill")
            blip = fill.find(_A + "blip") if fill is not None else None
            rid = blip.get(drawwrite.R + "embed") if blip is not None else None
            part = d.shape.look.rels.get(rid, ("", ""))[1]
            rect = fill.find(_A + "srcRect") if fill is not None else None
            if rect is not None:
                crop = tuple(drawwrite.whole(rect.get(k)) / 100000 for k in "ltrb")
            xfrm = props.find(_A + "xfrm") if props is not None else None
            if xfrm is not None:
                flips = tuple(k for k in ("flipH", "flipV") if xfrm.get(k) in ("1", "true"))
        name = self.media.add(part)
        if name is None:
            self.notes["Pictures that can't be written left out"] += 1
            return None
        self.files[name] = next((data, mime) for n, data, _e, mime in self.media.files if n == name)
        g = ['draw:stroke="none" draw:fill="none"']
        if flips:
            g.append('style:mirror="' + " ".join(["vertical"] * ("flipV" in flips) + ["horizontal"] * ("flipH" in flips)) + '"')
        if crop and any(abs(v) > 1e-6 for v in crop):
            clip = odpwrite.clip_of(self.files[name][0], crop)
            if clip:
                g.append(f'fo:clip="{clip}"')
            else:
                self.notes[CROP] += 1
        style = self.style(" ".join(g))
        return (f'<draw:frame{attrs} draw:style-name="{style}"{self.position(it)}><draw:image xlink:href="{name}" '
                'xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>')

    def paint(self, d, tag: str) -> tuple[str | None, float]:
        """(the colour, the width in points) of a shape's fill (tag "solidFill") or line ("ln"); colour None: none."""
        sp = d.shape.sp if d.shape is not None else None
        if sp is None:
            return None, 0.0
        props, look = sp.find(_P + "spPr"), d.shape.look
        width = 0.75
        holder = props
        if tag == "ln" and props is not None:
            ln = props.find(_A + "ln")
            holder = ln
            if ln is not None and ln.get("w"):
                width = drawwrite.whole(ln.get("w"), 9525) / 12700
        if holder is not None:
            if holder.find(_A + "noFill") is not None:
                return None, 0.0
            solid = holder.find(_A + "solidFill")
            if solid is not None:
                found = look.colors.first(solid)
                return (found[0] if found else None), width
        style = sp.find(_P + "style")
        ref = style.find(_A + ("fillRef" if tag == "solidFill" else "lnRef")) if style is not None else None
        if ref is not None and ref.get("idx") != "0":
            found = look.colors.first(ref)
            return (found[0] if found else None), width
        return None, 0.0

    def shape(self, it, attrs: str) -> str | None:
        d = it.d
        sp = d.shape.sp if d.shape is not None else None
        props = sp.find(_P + "spPr") if sp is not None else None
        preset = props.find(_A + "prstGeom") if props is not None else None
        kind = preset.get("prst") if preset is not None else "rect"
        custom = props is not None and props.find(_A + "custGeom") is not None
        straight = kind in _STRAIGHT and d.words is None
        wrapped = d.words is not None and d.words.wrap  # LibreOffice ends lines at the edge of a custom shape only
        if custom or wrapped or kind not in _GEOMETRY and not straight or _more_than_flat(props):
            return self.outlined(it, attrs, straight and not custom)
        fill, _w = self.paint(d, "solidFill")
        line, width = self.paint(d, "ln")
        g = [f'draw:fill="solid" draw:fill-color="#{fill}"' if fill and kind not in _STRAIGHT else 'draw:fill="none"']
        g.append(f'draw:stroke="solid" svg:stroke-color="#{line}" svg:stroke-width="{_pt(width)}"' if line else 'draw:stroke="none"')
        if kind in _STRAIGHT:
            return self.line_element(it, attrs, self.style(" ".join(g)))
        body = ""
        if d.words is not None:
            body = self.text_of(d.words, g, (0.0, 0.0, 0.0, 0.0))
        tag = _GEOMETRY[kind]
        round_ = f' draw:corner-radius="{_pt(min(it.box[2], it.box[3]) * 0.1667)}"' if kind == "roundRect" else ""
        style = self.style(" ".join(g))
        return f'<{tag}{attrs} draw:style-name="{style}"{round_}{self.position(it)}>{body}</{tag}>'

    def text_of(self, words, g: list, area: tuple) -> str:
        """A shape's text, with where it sits added to its properties `g`; `area`: what the shape's own text rectangle
        keeps free, which the words' room already counts."""
        left, top, right, foot = (max(v - room, 0.0) for v, room in zip(words.insets, area, strict=True))
        g.append(f'fo:padding-left="{_pt(left)}" fo:padding-top="{_pt(top)}" fo:padding-right="{_pt(right)}" '
                 f'fo:padding-bottom="{_pt(foot)}"')
        g.append(f'draw:textarea-vertical-align="{ {"center": "middle", "bottom": "bottom"}.get(words.down, "top")}" '
                 f'draw:auto-grow-height="false" fo:wrap-option="{"wrap" if words.wrap else "no-wrap"}"')
        if words.turn:
            self.notes[LEVEL] += 1
        return self.words(words)

    def line_element(self, it, attrs: str, style: str, flips: tuple | None = None) -> str:
        """A straight line between its ends, wherever its flips and turn put them."""
        x, y, w, h = it.box
        if flips is None:
            xfrm = drawwrite._xfrm(it.d)
            flips = tuple(xfrm is not None and xfrm.get(k) in ("1", "true") for k in ("flipH", "flipV"))
        a = math.radians(it.turn)
        ends = []
        for ex, ey in ((0.0, 0.0), (w, h)):
            dx, dy = (w - ex if flips[0] else ex) - w / 2, (h - ey if flips[1] else ey) - h / 2
            ends += [x + w / 2 + dx * math.cos(a) - dy * math.sin(a), y + h / 2 + dx * math.sin(a) + dy * math.cos(a)]
        at = " ".join(f'svg:{k}="{_pt(v)}"' for k, v in zip(("x1", "y1", "x2", "y2"), ends, strict=True))
        return f'<draw:line{attrs} draw:style-name="{style}" {at}/>'

    def outlined(self, it, attrs: str, straight: bool) -> str | None:
        """A shape with its own outline, fill and line, as officeport's painter draws them."""
        d = it.d
        source = d.shape.sp.find(_P + "spPr")
        preset = source.find(_A + "prstGeom")
        name = preset.get("prst") if preset is not None else None
        w, h = it.box[2], it.box[3]
        if name is not None and pptx.geometry.preset(name, 10.0, 10.0, {}) is None:
            self.notes[NOT_A_SHAPE] += 1
            return None
        made = drawn.of(Floating(w, h, "shape", chart=d.shape), w, h)
        props: dict = {}
        self.pen.fill_props(made.fill if any(filled for _s, filled, _st in made.paths) and not straight else None, props)
        self.pen.line_props(made.line, props)
        if made.shadow is not None:
            rgb, alpha, dx, dy = made.shadow
            props.update({"draw:shadow": "visible", "draw:shadow-offset-x": _pt(dx), "draw:shadow-offset-y": _pt(dy),
                          "draw:shadow-color": odpwrite.hexc(rgb), "draw:shadow-opacity": odpwrite.pct(alpha)})
        g = [f'{k}="{xmlio.attr(v.upper() if v[:1] == "#" else v)}"' for k, v in props.items()]
        if straight:
            return self.line_element(it, attrs, self.style(" ".join(g)), (made.flip_h, made.flip_v))
        body = ""
        if d.words is not None:
            body = self.text_of(d.words, g, _area(d, w, h))
        # flips are said beside the path, so that a named preset stays one
        geometry = odpwrite.Writer.enhanced(None, made.paths, made.text_rect, pptx.Box(0.0, 0.0, w, h), False, False)
        # a named preset stays one unless it has text: LibreOffice puts the text of an "ooxml-" shape elsewhere than the
        # numbers of its text area say
        if name == "rect":  # its text area is the whole box, which is also what none says
            del geometry.attrib[odpwrite.q("draw:text-areas")]
        if name is not None and (d.words is None or name == "rect"):
            geometry.set(odpwrite.q("draw:type"), "ooxml-" + name)
            modifiers = _modifiers(name, pptx.adjustments(preset))
            if modifiers:
                geometry.set(odpwrite.q("draw:modifiers"), modifiers)
        for flip, on in (("draw:mirror-horizontal", made.flip_h), ("draw:mirror-vertical", made.flip_v)):
            if on:
                geometry.set(odpwrite.q(flip), "true")
        style = self.style(" ".join(g))
        return (f'<draw:custom-shape{attrs} draw:style-name="{style}"{self.position(it)}>{body}'
                f'{ET.tostring(geometry, encoding="unicode")}</draw:custom-shape>')

    def words(self, words) -> str:
        out = []
        for runs, side in words.paragraphs:
            align = self.style(f'fo:text-align="{ {"center": "center", "right": "end"}.get(side, "start")}"', "paragraph")
            spans = []
            for text, font in runs:
                t = self.style(_font(font), "text")
                spans.append(f'<text:span text:style-name="{t}">{_text(text)}</text:span>')
            out.append(f'<text:p text:style-name="{align}">{"".join(spans)}</text:p>')
        return "".join(out)

    def report(self) -> None:
        drawwrite.report(self.wb, self.notes)


class _Pen(odpwrite.Writer):
    """The presentations' writer, for its fills and lines only."""

    def __init__(self, out: Ods):
        self.out = out
        self.extra, self.extra_els, self.lost = {}, [], out.notes

    def picture(self, part: str | None) -> str | None:
        name = self.out.media.add(part)
        if name is not None:
            self.out.files[name] = next((data, mime) for n, data, _e, mime in self.out.media.files if n == name)
        return name


def _more_than_flat(props) -> bool:
    """Whether a shape has more than one colour for its fill and one for its line."""
    if props is None:
        return False
    line = props.find(_A + "ln")
    if line is not None and any(line.find(_A + tag) is not None for tag in ("prstDash", "custDash", "headEnd", "tailEnd")):
        return True
    return any(props.find(_A + tag) is not None for tag in ("gradFill", "blipFill", "pattFill")) \
        or props.find(f"{_A}effectLst/{_A}outerShdw") is not None


def _area(d, w: float, h: float) -> tuple:
    """What the shape's text rectangle keeps free at its left, top, right and foot."""
    left, top, right, foot = shapes.text_rect(d.shape, w, h)
    return left, top, w - right, h - foot


def _modifiers(name: str, adj: dict) -> str:
    """A preset's adjust values in their order, the standard's own for those not said; "" when none is said."""
    if not adj:
        return ""
    values = []
    block = re.search(r"<(?:\w+:)?avLst\b.*?</(?:\w+:)?avLst>", DEFS.get("downArrow" if name == "upArrow" else name, ""), re.DOTALL)
    for key, usual in re.findall(r'<(?:\w+:)?gd\s[^>]*?name="([^"]+)"\s+fmla="val (-?\d+)"', block.group(0) if block else ""):
        values.append(str(adj.get(key, usual)))
    return " ".join(values)


def _font(f) -> str:
    name = xmlio.attr(f.name)
    out = [f'style:font-name="{name}" fo:font-family="{name}" fo:font-size="{f.size:g}pt"']
    if f.bold:
        out.append('fo:font-weight="bold"')
    if f.italic:
        out.append('fo:font-style="italic"')
    if f.underline:
        out.append('style:text-underline-style="solid" style:text-underline-width="auto"')
    if f.strike:
        out.append('style:text-line-through-style="solid"')
    if f.color:
        out.append(f'fo:color="#{f.color}"')
    if f.vert:
        out.append(f'style:text-position="{"super" if f.vert == "superscript" else "sub"} 58%"')
    return " ".join(out)


def _text(s: str) -> str:
    from .ods import _para

    return _para(s)
