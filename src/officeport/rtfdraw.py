"""The drawn objects of a written .rtf as Word 97's shapes: {\\shp with the drawing properties of [MS-ODRAW] by name (the Rich
Text Format specification's \\sn table), groups as \\shpgrp, charts as metafiles. An outline that isn't one of the plain
shapes is written as its own points."""

from __future__ import annotations

from . import drawn, emfwrite, pptx
from .model import Floating, Picture
from .ppt import ARROWS
from .ppt import DASHES as DASH_NAMES

FIXED = 65536
ARROW_KINDS = {v: k for k, v in ARROWS.items()}
SIZES = {"sm": 0, "med": 1, "lg": 2}
SHAPE, BOX, PICTURE, WORDS = 0, 202, 75, 136


def tw(value: float) -> int:
    return round((value or 0.0) * 20)


def emu(value: float) -> int:
    return round(value * 12700)


def color(rgb: str) -> int:
    v = int(rgb, 16)
    return (v & 0xFF) << 16 | v & 0xFF00 | v >> 16


def dash(pattern) -> int:
    """The number of the preset dash nearest to a pattern."""
    if not pattern:
        return 0
    want = list(pattern)

    def far(k: int) -> float:
        one = list(pptx.DASHES.get(DASH_NAMES[k]) or ())
        if len(one) != len(want):
            return 1000.0 + abs(len(one) - len(want))
        return sum(abs(a - b) for a, b in zip(one, want, strict=True))

    return min(range(1, len(DASH_NAMES)), key=far)


def outline(d, paths: list) -> list:
    """Its own points and segments ([MS-ODRAW] 2.3.6.6, 2.3.6.8) in hundredths of a point."""
    points, segments = [], []
    for steps, filled, stroked in paths:
        for s in steps:
            if s[0] == "z":
                segments.append(0x6001)
                continue
            segments.append({"m": 0x4000, "l": 0x0001, "c": 0x2001}[s[0]])
            points += zip(s[1::2], s[2::2], strict=True)
        segments += [0xAA00] * (not filled) + [0xAB00] * (not stroked) + [0x8000]
    return [("geoLeft", 0), ("geoTop", 0), ("geoRight", max(round(d.w * 100), 1)), ("geoBottom", max(round(d.h * 100), 1)),
            ("shapePath", 4),
            ("pVerticies", f"8;{len(points)};" + ";".join(f"({round(x * 100)},{round(y * 100)})" for x, y in points)),
            ("pSegmentInfo", f"2;{len(segments)};" + ";".join(map(str, segments)))]


class Drawings:
    """Writes the objects of `writer` (a rtfwrite.Writer), whose text and pictures they use."""

    def __init__(self, writer):
        self.w = writer
        self.book = None
        self.made: dict = {}  # pictures drawn differently here -> as rtfwrite.Writer.picture_data gives them

    # --- the groups of a shape ----------------------------------------------------------------------------

    def group(self, head: str, props: list, body: str, word: str = "shp") -> str:
        self.w.shapes += 1
        sp = "".join(f"{{\\sp{{\\sn {k}}}{{\\sv {v}}}}}" for k, v in props)
        return f"{{\\{word}{{\\*\\shpinst{head}\\shplid{1024 + self.w.shapes}{sp}{body}}}}}"

    @staticmethod
    def covered(x: float, y: float, w: float, h: float, turn: float) -> tuple:
        """The box a turned shape is placed by: of one on its side, the one it covers."""
        turn %= 360
        if 45 <= turn < 135 or 225 <= turn < 315:
            return x + (w - h) / 2, y + (h - w) / 2, h, w
        return x, y, w, h

    def write(self, f, w: float, h: float, place) -> str | None:
        """An object as one shape or group; `place(x, y, w, h)` gives the words and properties that put a box at (x, y) from
        the object's corner. None when there is nothing to draw it from."""
        if f.kind == "group":
            return self.members(drawn.spread(f.chart or [], w, h, getattr(f, "turn", 0.0)), w, h, place)
        if f.kind == "chart":
            data = self.chart(f.chart, w, h)
            if data is None:
                return None
            head, props = place(0.0, 0.0, w, h)
            return self.group(head, [("shapeType", PICTURE), *props, ("fLine", 0)], self.blip("pib", data, w, h))
        return self.shape(f, w, h, 0.0, place)

    def members(self, found: list, w: float, h: float, place) -> str | None:
        """Objects as a group of that size: (object, x, y, how far it is turned)."""
        inner = []
        for m, mx, my, turn in found:
            def inside(x, y, bw, bh, mx=mx, my=my):
                return "", [("relLeft", tw(mx + x)), ("relTop", tw(my + y)), ("relRight", tw(mx + x + bw)),
                            ("relBottom", tw(my + y + bh)), ("fRelFlipH", 0), ("fRelFlipV", 0)]

            one = self.shape(m, m.width, m.height, turn, inside) if m.kind not in ("chart", "group") else \
                self.write(m, m.width, m.height, inside)
            if one:
                inner.append(one)
            elif m.kind != "group":
                self.w.note_count(f"{m.kind} in a group left out")
        return self.together(inner, w, h, place) if inner else None

    def together(self, inner: list, w: float, h: float, place, corner: tuple = (0.0, 0.0)) -> str:
        x, y = corner
        head, props = place(x, y, w, h)
        props = [("groupLeft", tw(x)), ("groupTop", tw(y)), ("groupRight", tw(x + w)), ("groupBottom", tw(y + h)), *props]
        return self.group(head, props, "".join(inner), "shpgrp")

    # --- one shape ----------------------------------------------------------------------------------------

    def shape(self, f, w: float, h: float, turn: float, place) -> str | None:
        d = drawn.of(f, w, h)
        if d is None:
            return None
        d.rot = (d.rot + turn) % 360
        blocks = getattr(f, "blocks", [])
        if d.part is not None:
            found = self.picture(d)
            if found is None:
                return None
            self.w.written_pictures += 1
            return self.one(PICTURE, d, place, [*self.fill(d.fill)[0], *self.line(d.line), *self.look(d)],
                            self.blip("pib", found, d.w, d.h))
        if d.words is not None and not blocks:
            return self.word_art(d, place)
        shaded = {filled for _steps, filled, _stroked in d.paths if isinstance(filled, str)}
        if shaded and d.fill is not None:
            return self.in_parts(f, d, blocks, place)
        kind, props = self.outline(d, bool(blocks))
        fill, body = self.fill(d.fill if kind != 20 else None, d.w, d.h)
        return self.one(kind, d, place, [*props, *fill, *self.line(d.line), *self.shadow(d), *self.text_props(f, d, kind, blocks)],
                        body + self.text(blocks))

    def one(self, kind: int, d, place, props: list, body: str) -> str:
        head, where = place(*self.covered(d.x, d.y, d.w, d.h, d.rot))
        turned = [("rotation", round(d.rot * FIXED))] if d.rot else []
        return self.group(head, [("shapeType", kind), ("fFlipH", int(d.flip_h)), ("fFlipV", int(d.flip_v)), *turned, *where, *props], body)

    def in_parts(self, f, d, blocks: list, place) -> str:
        """An outline whose parts are filled in shades of its colour (a can's lid): a shape for each, its text in one of its own."""
        inner = []
        box = self.covered(d.x, d.y, d.w, d.h, d.rot)

        def inside(x, y, w, h):
            return "", [("relLeft", tw(x)), ("relTop", tw(y)), ("relRight", tw(x + w)), ("relBottom", tw(y + h))]

        shadow = self.shadow(d)
        for steps, filled, stroked in d.paths:
            fill, body = self.fill(pptx._shaded(d.fill, filled) if isinstance(filled, str) else d.fill if filled else None, d.w, d.h)
            inner.append(self.one(SHAPE, d, inside, [*outline(d, [(steps, bool(filled), stroked)]), *fill, *self.line(d.line),
                                                     *(shadow if filled else [])], body))
            if filled:
                shadow = []
        if blocks:
            inner.append(self.one(BOX, d, inside, [("fFilled", 0), ("fLine", 0), *self.text_props(f, d, SHAPE, blocks)], self.text(blocks)))
        return self.together(inner, box[2], box[3], place, box[:2])

    def word_art(self, d, place) -> str:
        words = d.words
        fill, body = self.fill(d.fill)
        props = [("gtextUNICODE", self.w.escaped(words.text)), ("gtextFont", self.w.escaped(words.font or "Arial")),
                 ("gtextFBold", int(words.bold)), ("gtextFItalic", int(words.italic)), ("fGtext", 1), ("gtextFStretch", 1)]
        return self.one(WORDS, d, place, [*props, *fill, *self.line(d.line)], body)

    @staticmethod
    def outline(d, text: bool) -> tuple[int, list]:
        """The kind of shape, and what gives its outline."""
        if d.name == "rect":
            return (BOX if text else 1), []
        if d.name == "ellipse":
            return 3, []
        if d.is_line:
            return 20, []
        if d.name == "roundRect":
            guide = d.geometry.find(f"{pptx.A}avLst/{pptx.A}gd")
            adjust = pptx._int((guide.get("fmla") or "").removeprefix("val "), 16667) if guide is not None else 16667
            return 2, [("adjustValue", round(min(max(adjust, 0), 50000) * 0.216))]
        return SHAPE, outline(d, d.paths)

    # --- its look -----------------------------------------------------------------------------------------

    def fill(self, fill, w: float = 1.0, h: float = 1.0) -> tuple[list, str]:
        """The properties of a fill, and the picture it is made of."""
        if fill is None:
            return [("fFilled", 0)], ""
        if fill[0] == "solid":
            return [("fillType", 0), ("fillColor", color(fill[1])), *self.opacity("fillOpacity", fill[2]), ("fFilled", 1)], ""
        if fill[0] == "pic":
            _kind, part, _crop, alpha, tile, _stretch, effects = fill
            found = self.changed(part, effects, alpha)
            if found is None:
                return [("fFilled", 0)], ""
            return [("fillType", 2 if tile else 3), ("fFilled", 1)], self.blip("fillBlip", found, w, h)
        _kind, stops, angle, _path = fill
        (_p0, first, alpha), (_p1, last, _a1) = stops[0], stops[-1]
        props = [("fillType", 7 if angle is not None else 6), *self.opacity("fillOpacity", alpha), *self.opacity("fillBackOpacity", alpha),
                 ("fFilled", 1)]
        if angle is not None:
            props.append(("fillAngle", round((90 - angle) % 360 * FIXED)))
        else:
            props += [("fillToLeft", FIXED // 2), ("fillToTop", FIXED // 2), ("fillToRight", FIXED // 2), ("fillToBottom", FIXED // 2)]
        if len(stops) == 3 and first == last and abs(stops[1][0] - 0.5) < 0.005:
            return [*props, ("fillColor", color(first)), ("fillBackColor", color(stops[1][1])), ("fillFocus", 50)], ""
        props += [("fillColor", color(first)), ("fillBackColor", color(last)), ("fillFocus", 100)]
        if len(stops) > 2:
            props.append(("fillShadeColors", f"8;{len(stops)};" + ";".join(f"({color(c)},{round(p * FIXED)})" for p, c, _a in stops)))
        return props, ""

    @staticmethod
    def opacity(name: str, alpha: float) -> list:
        return [(name, round(alpha * FIXED))] if alpha < 0.999 else []

    def line(self, ln) -> list:
        if ln is None:
            return [("fLine", 0)]
        out = [("lineColor", color(ln.color)), *self.opacity("lineOpacity", ln.alpha), ("lineWidth", max(emu(ln.width), 1)), ("fLine", 1),
               ("lineEndCapStyle", {1: 0, 2: 1}.get(ln.cap, 2))]
        if ln.dash:
            out.append(("lineDashing", dash(ln.dash)))
        for end, which in ((ln.head, "Start"), (ln.tail, "End")):
            kind = ARROW_KINDS.get(end[0]) if end else None
            if kind:
                out += [(f"line{which}Arrowhead", kind), (f"line{which}ArrowWidth", SIZES.get(end[1], 1)),
                        (f"line{which}ArrowLength", SIZES.get(end[2], 1))]
        return out

    def shadow(self, d) -> list:
        if d.shadow is None:
            return []
        rgb, alpha, across, down = d.shadow
        return [("shadowType", 0), ("shadowColor", color(rgb)), *self.opacity("shadowOpacity", alpha), ("shadowOffsetX", emu(across)),
                ("shadowOffsetY", emu(down)), ("fShadow", 1)]

    def look(self, d) -> list:
        """A picture's cropping and its colour effects."""
        left, top, right, bottom = d.crop
        out = [(name, round(v * FIXED)) for name, v in (("cropFromLeft", left), ("cropFromTop", top), ("cropFromRight", right),
                                                        ("cropFromBottom", bottom)) if abs(v) > 1e-6]
        for one in d.effects if self.named(d.effects) else ():
            if one[0] == "gray":
                out.append(("pictureGray", 1))
            elif one[0] == "bilevel":
                out.append(("pictureBiLevel", 1))
            else:
                bright, contrast = one[1:]
                scale = contrast + 1 if contrast <= 0 else 1 / max(1 - contrast, 1 / 32000)
                out += [("pictureBrightness", round(bright * 32768)), ("pictureContrast", round(scale * FIXED))]
        return out

    @staticmethod
    def named(effects: tuple) -> bool:
        """Whether a picture's effects are all there as properties, which the picture itself then keeps out of."""
        return len({e[0] for e in effects}) == len(effects) and all(
            e[0] in ("gray", "lum") or (e[0] == "bilevel" and abs(e[1] - 0.5) < 0.005) for e in effects)

    # --- pictures and charts ------------------------------------------------------------------------------

    def picture(self, d):
        return self.changed(d.part, () if self.named(d.effects) else d.effects, d.alpha)

    def changed(self, part, effects: tuple, alpha: float):
        """A picture's bytes, with the effects and the opacity that no property keeps drawn into it."""
        found = self.w.picture_data(part)
        if found is None or (not effects and alpha > 0.999) or found[0] in ("emfblip", "wmetafile8"):
            return found
        key = (part, effects, alpha)
        if key not in self.made:
            made = drawn.painted(found[1], effects, alpha)
            self.made[key] = ("pngblip", *made) if made else found
        return self.made[key]

    def blip(self, name: str, found, w: float, h: float) -> str:
        return f"{{\\sp{{\\sn {name}}}{{\\sv {self.w.pict(found, max(w, 0.1), max(h, 0.1))}}}}}"

    def chart(self, what, w: float, h: float):
        if self.book is None:
            from .fonts import FontBook
            self.book = FontBook()
        try:
            return "emfblip", emfwrite.chart(what, w, h, self.book), (0, 0)
        except (ArithmeticError, ValueError, IndexError, OverflowError):
            self.w.note_count("chart with values that cannot be drawn")
            return None

    # --- text ---------------------------------------------------------------------------------------------

    def text(self, blocks: list) -> str:
        return "{\\shptxt " + self.w.blocks(blocks, 0, "\\par", "") + "}" if blocks else ""

    def text_props(self, f, d, kind: int, blocks: list) -> list:
        if not blocks or not hasattr(f, "insets"):
            return []
        sides = list(f.insets)
        if kind == SHAPE:  # the text of an outline of points stands in its whole box
            left, top, right, bottom = d.text_rect
            sides = [a + b for a, b in zip(sides, (left, top, d.w - right, d.h - bottom), strict=True)]
        out = [(name, emu(v)) for name, v in zip(("dxTextLeft", "dyTextTop", "dxTextRight", "dyTextBottom"), sides, strict=True)]
        out.append(("anchorText", {"center": 1, "bottom": 2}.get(f.valign, 0)))
        if f.text_turn:
            out.append(("txflTextFlow", {90: 1, 270: 2}.get(f.text_turn, 0)))
        if f.nowrap:
            out.append(("WrapText", 2))
        return out

    # --- where an object stands ---------------------------------------------------------------------------

    def floating(self, f: Floating) -> str | None:
        w, h = f.width or (72.0 if f.kind not in ("line", "shape", "group") else 0.0), f.height or (
            14.0 if f.kind not in ("line", "shape", "group") else 0.0)
        relh = {"margin": 0, "page": 1, "column": 2, "character": 3, "leftMargin": 0, "rightMargin": 0}.get(f.h_rel, 2)
        relv = {"margin": 0, "page": 1, "paragraph": 2, "line": 3, "topMargin": 0, "bottomMargin": 0}.get(f.v_rel, 2)
        x, y = (0.0 if f.h_align else f.h_off), (0.0 if f.v_align else f.v_off)
        wrap = 3 if f.behind or f.wrap == "none" else 1 if f.wrap == "topAndBottom" else 2
        props = [("posrelh", relh), ("posrelv", relv)]
        for name, value in (("posh", {"left": 1, "center": 2, "right": 3, "inside": 4, "outside": 5}.get(f.h_align or "")),
                            ("posv", {"top": 1, "center": 2, "bottom": 3, "inside": 4, "outside": 5}.get(f.v_align or "")),
                            ("fBehindDocument", int(f.behind))):
            if value:
                props.append((name, value))
        if wrap != 3:
            props += [(f"d{axis}WrapDist{edge}", emu(v)) for axis, edge, v in (
                ("x", "Left", f.apart[0]), ("y", "Top", f.dist[0]), ("x", "Right", f.apart[1]), ("y", "Bottom", f.dist[1]))]
        side = {"left": 1, "right": 2, "largest": 3}.get(f.sides, 0)
        return self.write(f, w, h, self.anchor(x, y, relh, relv, wrap, f.behind, props, side))

    def anchor(self, x: float, y: float, relh: int, relv: int, wrap: int, behind: bool, props: list, side: int = 0):
        bx = {0: "\\shpbxmargin", 1: "\\shpbxpage"}.get(relh, "\\shpbxcolumn")
        by = {0: "\\shpbymargin", 1: "\\shpbypage"}.get(relv, "\\shpbypara")
        order = self.w.shapes + 1

        def place(ox, oy, w, h):
            left, top = x + ox, y + oy
            return (f"\\shpleft{tw(left)}\\shptop{tw(top)}\\shpright{tw(left + w)}\\shpbottom{tw(top + h)}\\shpfhdr0{bx}\\shpbxignore{by}"
                    f"\\shpbyignore\\shpwr{wrap}\\shpwrk{side}\\shpfblwtxt{int(behind)}\\shpz{order}"), props

        return place

    def in_line(self, pic: Picture) -> str | None:
        """An object set in a line, as Word writes one: a shape there, and an empty picture that keeps its room."""
        what, x, y = drawn.alone(pic) or (pic, 0.0, 0.0)
        w, h = (what.width, what.height)
        props = [("posrelh", 3), ("posrelv", 3), ("fPseudoInline", 1)]
        one = self.write(what, w, h, self.anchor(x, y, 3, 3, 3, False, props))
        return one and one + self.w.room(max(pic.width, 0.1), max(pic.height, 0.1))
