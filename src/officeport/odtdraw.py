"""The drawn objects of a written .odt (ODF 1.3 Part 3, 10): shapes as draw:custom-shape with their outline as an enhanced path,
lines, groups (draw:g), text boxes and pictures as frames with their fill, border, cropping and turn, charts as embedded chart
documents and WordArt as a shape whose text follows its path. Fills, lines and outlines are written as a presentation's are
(odpwrite)."""

from __future__ import annotations

import math
from collections import Counter

from . import drawn, odpwrite, pptx
from .model import Floating, Paragraph
from .odpwrite import E, hexc, pct, pt, q

FLOWING = ("img", "anchor", "fn")  # what a paragraph may hold that a shape's own text can't


def flowing(blocks: list) -> bool:
    """Whether some blocks hold what only a frame's text can: tables, objects, notes."""
    return any(not isinstance(b, Paragraph) or any(i.kind in FLOWING for i in b.items) for b in blocks)


class Drawings(odpwrite.Writer):
    """Writes the objects of `writer` (an odtwrite.Writer), whose pictures, text and styles they use."""

    def __init__(self, writer):
        self.w = writer
        self.extra, self.extra_els, self.lost = {}, [], Counter()
        self.deck = self
        self.pkg = self
        self.objects: dict = {}  # folder -> a chart document
        self.pictures: dict = {}  # what an equation looks like, for programs that show it before they set it themselves
        self.formulas: dict = {}  # folder -> the settings of the equation in it
        self.looks: dict = {}  # folder -> the styles beside it, for some

    def picture(self, part):
        return self.w.picture(part)

    def read(self, part: str) -> bytes:  # as the package odpwrite.Writer.clip asks for a picture's size
        self.w.picture(part)
        return self.w.pictures[part][2]

    # --- what an object looks like --------------------------------------------------------------------------

    def style(self, styles, placed: dict, g: dict) -> str:
        base = {"fo:padding": "0pt", **placed, **g}
        if any(k.startswith("fo:padding-") for k in base):
            base.pop("fo:padding")
        # LibreOffice takes a frame's border only from a style that has a parent
        return styles.get("graphic", {"style:graphic-properties": base}, {"style:parent-style-name": "Frame"} if "fo:border" in base else None)

    def shadow(self, d, g: dict) -> None:
        if d.shadow is not None:
            rgb, alpha, dx, dy = d.shadow
            g.update({"draw:shadow": "visible", "draw:shadow-offset-x": pt(dx), "draw:shadow-offset-y": pt(dy),
                      "draw:shadow-color": hexc(rgb), "draw:shadow-opacity": pct(alpha)})

    @staticmethod
    def border(ln) -> str:
        if ln is None:
            return "none"
        kind = "solid" if not ln.dash else "dotted" if ln.dash[0] <= 1 else "dashed"
        return f"{pt(ln.width)} {kind} {hexc(ln.color)}"

    def text_props(self, f, d, g: dict, area: tuple = (0.0, 0.0, 0.0, 0.0)) -> None:
        """Where text sits in its shape; `area`: what the shape's own text rectangle keeps free."""
        for side, inset, room in zip(("left", "top", "right", "bottom"), f.insets, area, strict=True):
            g["fo:padding-" + side] = pt(max(inset + room, 0.0))
        g["draw:textarea-vertical-align"] = {"center": "middle"}.get(f.valign, f.valign)
        g["fo:wrap-option"] = "no-wrap" if f.nowrap else "wrap"
        if f.text_turn:
            g["style:writing-mode"] = {90: "tb-rl", 270: "tb-lr"}[f.text_turn]
            g["loext:writing-mode"] = {90: "tb-rl90", 270: "bt-lr"}[f.text_turn]

    # --- objects --------------------------------------------------------------------------------------------

    def write(self, parent, f, w: float, h: float, x: float, y: float, placed: dict, attrs: dict, styles, turn: float = 0.0,
              in_group: bool = False) -> bool:
        """Adds an object in a box at (x, y); False when there is nothing to draw it from. `placed`: the graphic properties
        that say how it stands in the text; `attrs`: its anchor, name and level."""
        if f.kind == "group":
            g = E("draw:g", {**attrs, "draw:style-name": self.style(styles, placed, {})})
            for m, mx, my, mt in drawn.spread(f.chart or [], w, h, getattr(f, "turn", 0.0)):
                if not self.write(g, m, m.width, m.height, x + mx, y + my, {}, {}, styles, mt, True):
                    self.w.note_count(f"{m.kind} in a group left out")
            if len(g):
                parent.append(g)
            return bool(len(g))
        if f.kind == "chart":
            return self.chart_frame(parent, f.chart, w, h, x, y, placed, attrs, styles)
        d = drawn.of(f, w, h)
        if d is None:
            return False
        d.rot = (d.rot + turn) % 360
        x, y = x + d.x, y + d.y
        if d.part is not None and d.is_box and not (d.line is not None and d.rot):  # LibreOffice turns no frame with a border
            return self.image(parent, d, x, y, placed, attrs, styles, in_group)
        if d.part is not None:  # a picture cut to an outline: a shape filled with it
            d.fill = ("pic", d.part, d.crop, d.alpha, False, (0.0,) * 4, d.effects)
        blocks = getattr(f, "blocks", [])
        if d.words is not None:
            self.word_art(parent, d, x, y, placed, attrs, styles)
        elif blocks and d.is_box and not d.rot and not in_group and (not f.height or not f.width or flowing(blocks)):
            self.text_frame(parent, f, d, blocks, x, y, placed, attrs, styles)
        elif d.is_line and not blocks:
            self.line(parent, d, x, y, placed, attrs, styles)
        else:
            self.shape(parent, f, d, blocks, x, y, placed, attrs, styles, in_group)
        return True

    def chart_frame(self, parent, chart, w, h, x, y, placed, attrs, styles) -> bool:
        if chart is None or not chart.series:
            return False
        if left_out := odpwrite.chart_left_out(chart):
            self.lost[left_out] += 1
        folder = f"Object {len(self.objects) + 1}"
        self.objects[folder] = odpwrite._xml(odpwrite.chart_document(chart, w, h, drawn.accents(chart)))
        looks = odpwrite.chart_styles(chart)
        if looks is not None:
            self.looks[folder] = odpwrite._xml(looks)
        parent.append(E("draw:frame", {**attrs, "draw:style-name": self.style(styles, placed, {"fo:border": "none"}),
                                       **self.transform_attrs(x, y, w, h, 0.0)},
                        E("draw:object", {"xlink:href": "./" + folder, "xlink:type": "simple", "xlink:show": "embed",
                                          "xlink:actuate": "onLoad"})))
        return True

    def image(self, parent, d, x, y, placed, attrs, styles, in_group: bool) -> bool:
        href = self.picture(d.part)
        if href is None:
            return False
        if any(e[0] == "duotone" for e in d.effects):  # ODF has no word for it: drawn into the picture
            made = drawn.painted(self.w.pictures[d.part][2], d.effects)
            if made:
                name = f"{d.part} {d.effects}"
                href = f"Pictures/{len(self.w.pictures) + 1:04d}.png"
                href = self.w.pictures.setdefault(name, (href, "image/png", made[0]))[0]
                d.part, d.effects = name, ()
        g: dict = {}
        if in_group:
            self.line_props(d.line, g)
        elif d.line is not None:  # a frame's border stands inside its box, Word's line on its edge
            g["fo:border"] = self.border(d.line)
            x, y = x - d.line.width / 2, y - d.line.width / 2
            d.w, d.h = d.w + d.line.width, d.h + d.line.width
        if d.fill is not None:
            self.fill_props(d.fill, g)
        if d.flip_h or d.flip_v:
            g["style:mirror"] = " ".join(["vertical"] * d.flip_v + ["horizontal"] * d.flip_h)
        if d.alpha < 0.999:
            g["draw:image-opacity"] = pct(d.alpha)
        self.color_mode(d.effects, g)
        if any(abs(v) > 1e-6 for v in d.crop):
            clip = self.clip(d.part, d.crop)
            if clip:
                g["fo:clip"] = clip
            else:
                self.lost["cropped pictures (written whole)"] += 1
        frame = E("draw:frame", {**attrs, "draw:style-name": self.style(styles, placed, g),
                                 **self.transform_attrs(x, y, max(d.w, 0.1), max(d.h, 0.1), d.rot)})
        frame.append(E("draw:image", {"xlink:href": href, "xlink:type": "simple", "xlink:show": "embed", "xlink:actuate": "onLoad"}))
        parent.append(frame)
        return True

    def text_frame(self, parent, f, d, blocks, x, y, placed, attrs, styles) -> None:
        g: dict = {"fo:border": self.border(d.line)}
        self.fill_props(d.fill, g)
        if d.fill is not None and d.fill[0] == "solid":
            g["fo:background-color"] = hexc(d.fill[1])
        self.shadow(d, g)
        edge = d.line.width / 2 if d.line is not None else 0.0
        self.text_props(f, d, g, (-edge,) * 4)
        frame = E("draw:frame", {**attrs, "draw:style-name": self.style(styles, placed, g)})
        at = self.transform_attrs(x - edge, y - edge, d.w + 2 * edge, d.h + 2 * edge, 0.0)
        frame.attrib.update({q(k): v for k, v in at.items() if not (k == "svg:width" and not f.width or k == "svg:height" and not f.height)})
        box = E("draw:text-box", {**({} if f.height else {"fo:min-height": pt(max(f.least, 0.1))}),
                                  **({"fo:min-width": "0.1pt"} if f.frame and not f.width else {})})
        self.w.blocks(box, blocks, styles)
        frame.append(box)
        parent.append(frame)

    def line(self, parent, d, x, y, placed, attrs, styles) -> None:
        g: dict = {}
        self.line_props(d.line, g)
        a = math.radians(d.rot)
        ends = []
        for ex, ey in ((0.0, 0.0), (d.w, d.h)):
            dx, dy = (d.w - ex if d.flip_h else ex) - d.w / 2, (d.h - ey if d.flip_v else ey) - d.h / 2
            ends += [x + d.w / 2 + dx * math.cos(a) - dy * math.sin(a), y + d.h / 2 + dx * math.sin(a) + dy * math.cos(a)]
        parent.append(E("draw:line", {**attrs, "draw:style-name": self.style(styles, placed, g),
                                      **{"svg:" + k: pt(v) for k, v in zip(("x1", "y1", "x2", "y2"), ends, strict=True)}}))

    def shape(self, parent, f, d, blocks, x, y, placed, attrs, styles, in_group: bool) -> None:
        g: dict = {}
        self.fill_props(d.fill if any(filled for _s, filled, _st in d.paths) else None, g)
        self.line_props(d.line, g)
        self.shadow(d, g)
        apart = None
        if blocks and not d.rot and not in_group and flowing(blocks):
            apart, blocks = blocks, []  # what a shape's text can't hold stands in a frame of its own over the shape
        if blocks:
            self.text_props(f, d, g)
        g["draw:auto-grow-height"] = g["draw:auto-grow-width"] = "false"
        el = E("draw:custom-shape", {**attrs, "draw:style-name": self.style(styles, placed, g),
                                     **self.transform_attrs(x, y, d.w, d.h, d.rot)})
        if blocks:
            self.words(el, blocks, styles)
        el.append(self.enhanced(d.paths, d.text_rect, pptx.Box(0.0, 0.0, d.w, d.h), d.flip_h, d.flip_v))
        parent.append(el)
        if apart is not None:
            left, top, right, bottom = d.text_rect
            inner = Floating(right - left, bottom - top, "textbox", blocks=apart, insets=f.insets, valign=f.valign,
                             text_turn=f.text_turn, nowrap=f.nowrap)
            more = {**attrs, "draw:name": attrs.get("draw:name", "Shape") + " text"} if attrs else {}
            self.write(parent, inner, inner.width, inner.height, x + left, y + top, placed, more, styles)

    def words(self, el, blocks: list, styles) -> None:
        """A shape's own text: paragraphs only."""
        paragraphs, tables = drawn.paragraphs(blocks)
        if tables:
            self.lost["table in a shape (written as paragraphs)"] += 1
        self.w.blocks(el, paragraphs, styles)
        for heading in el.findall(q("text:h")):
            heading.tag = q("text:p")
            heading.attrib.pop(q("text:outline-level"), None)

    def word_art(self, parent, d, x, y, placed, attrs, styles) -> None:
        g: dict = {}
        self.fill_props(d.fill, g)
        self.line_props(None, g)
        el = E("draw:custom-shape", {**attrs, "draw:style-name": self.style(styles, placed, g),
                                     **self.transform_attrs(x, y, d.w, d.h, d.rot)})
        self.w.blocks(el, drawn.stand_in(d.words, d.h), styles)
        el.append(E("draw:enhanced-geometry", {
            "svg:viewBox": "0 0 21600 21600", "draw:text-areas": "0 0 21600 21600", "draw:text-path": "true",
            "draw:text-path-mode": "shape", "draw:text-path-scale": "path", "draw:text-path-same-letter-heights": "false",
            "draw:type": "fontwork-plain-text", "draw:modifiers": "10800",
            "draw:enhanced-path": "M 0 0 L 21600 0 N M 0 21600 L 21600 21600 N"}))
        parent.append(el)
