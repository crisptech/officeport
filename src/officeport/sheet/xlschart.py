"""Charts of Excel 97-2003 workbooks ([MS-XLS] 2.1.7.20.1 and the records of 2.4): a chart is a stream of records inside its
sheet's. They become the elements a chart part of today's files has (ECMA-376 Part 1, 21.2), so that one reader and one
painter do both. The values come from the file's own copies of them (SIIndex), or from the cells a series names when a writer
left the copies out."""

from __future__ import annotations

import math
import struct
from xml.etree import ElementTree as ET

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
BEGIN, END, EOF, BOF = 0x1033, 0x1034, 0x000A, 0x0809
SERIES, DATAFORMAT, LINEFORMAT, MARKER, AREAFORMAT = 0x1003, 0x1006, 0x1007, 0x1009, 0x100A
PIEFORMAT, ATTACHED, SERIESTEXT, CHARTFORMAT, LEGEND = 0x100B, 0x100C, 0x100D, 0x1014, 0x1015
AXIS, TICK, VALUERANGE, CATRANGE, AXISLINE, TEXT = 0x101D, 0x101E, 0x101F, 0x1020, 0x1021, 0x1025
FONTX, LINK, FRAME, AXISPARENT, SHTPROPS, TOCRT = 0x1026, 0x1027, 0x1032, 0x1041, 0x1044, 0x1045
PARENT, TREND, IFMT, BRAI, ERRBAR, SERFMT, INDEX, GEL = 0x104A, 0x104B, 0x104E, 0x1051, 0x105B, 0x105D, 0x1065, 0x1066
CRTLINE, DROPBAR = 0x101C, 0x103D
KINDS = {0x1017: "bar", 0x1018: "line", 0x1019: "pie", 0x101A: "area", 0x101B: "scatter", 0x103E: "radar", 0x1040: "radar", 0x103F: "surface",
         0x1061: "pie"}
MAX_NODES, MAX_POINTS, MAX_DEPTH = 200_000, 200_000, 40
_DASH = {1: "dash", 2: "sysDot", 3: "dashDot", 4: "lgDashDotDot"}
_MARKS = {0: "none", 1: "square", 2: "diamond", 3: "triangle", 4: "x", 5: "star", 6: "dot", 7: "dash", 8: "circle", 9: "plus"}
_WIDTHS = {-1: 0.25, 0: 0.75, 1: 1.5, 2: 2.25}
_TICKS = {0: "none", 1: "in", 2: "out", 3: "cross"}
_FITS = {0: "poly", 1: "exp", 2: "log", 3: "power", 4: "movingAvg"}


class Node:
    """A record, and the ones between the Begin and End after it."""

    __slots__ = ("data", "kids", "kind")

    def __init__(self, kind: int, data: bytes):
        self.kind, self.data, self.kids = kind, data, []

    def all(self, kind: int) -> list:
        return [k for k in self.kids if k.kind == kind]

    def one(self, kind: int) -> Node | None:
        return next((k for k in self.kids if k.kind == kind), None)

    def u16(self, at: int, default: int = 0) -> int:
        return struct.unpack_from("<H", self.data, at)[0] if at + 2 <= len(self.data) else default

    def i16(self, at: int) -> int:
        return struct.unpack_from("<h", self.data, at)[0] if at + 2 <= len(self.data) else 0

    def f64(self, at: int) -> float:
        x = struct.unpack_from("<d", self.data, at)[0] if at + 8 <= len(self.data) else 0.0
        return x if math.isfinite(x) else 0.0

    def rgb(self, at: int) -> str:
        return self.data[at:at + 3].hex().upper() if at + 3 <= len(self.data) else "000000"


def tree(recs: list) -> tuple[Node, dict]:
    """The records (type, data) between a chart's BOF and EOF as a tree, and the values the file keeps: which kind (1 values,
    2 categories, 3 bubble sizes) -> {series: {point: value}}."""
    top = Node(0, b"")
    stack = [top]
    kept: dict = {1: {}, 2: {}, 3: {}}
    into = None
    points = 0
    for kind, data in recs[:MAX_NODES]:
        if kind == BEGIN:
            last = stack[-1]
            if len(stack) < MAX_DEPTH:
                stack.append(last.kids[-1] if last.kids else last)
        elif kind == END:
            if len(stack) > 1:
                stack.pop()
        elif kind == INDEX and len(data) >= 2:
            into = kept.get(struct.unpack_from("<H", data)[0])
        elif kind in (0x0203, 0x0204, 0x0205, 0x0201, 0x00FD) and len(data) >= 6:
            if into is None or points >= MAX_POINTS:
                continue
            point, series = struct.unpack_from("<HH", data)
            value: object = None
            if kind == 0x0203 and len(data) >= 14:
                x = struct.unpack_from("<d", data, 6)[0]
                value = x if math.isfinite(x) else None
            elif kind == 0x0204:
                value = _text(data, 8, struct.unpack_from("<H", data, 6)[0] if len(data) >= 8 else 0)
            elif kind == 0x0205 and len(data) >= 8 and not data[7]:
                value = float(data[6])
            if value is not None:
                into.setdefault(series, {})[point] = value
                points += 1
        else:
            stack[-1].kids.append(Node(kind, data))
    return top, kept


def _text(data: bytes, at: int, count: int) -> str:
    """Characters behind a byte that says whether they are two bytes each."""
    if at >= len(data):
        return ""
    wide = data[at] & 1
    return data[at + 1:at + 1 + count * (2 if wide else 1)].decode("utf-16-le" if wide else "latin-1", "replace").replace("\0", "")


def el(tag: str, *kids, **attrs) -> ET.Element:
    out = ET.Element((A if tag[0] == "." else C) + tag.lstrip("."), {k: str(v) for k, v in attrs.items()})
    out.extend(k for k in kids if k is not None)
    return out


def _paint(rgb: str) -> ET.Element:
    return el(".solidFill", el(".srgbClr", val=rgb))


class Reader:
    """`book` gives a workbook's fonts (index -> (name, size, bold, italic, color or None)), its colours (index -> rgb), its
    number formats (index -> code), what an art property table (GelFrame) fills with, and the values of the cells a formula
    names (its tokens -> [number, text or None]) and where they are (its tokens -> "Sheet1!$A$1:$A$3", "" for none)."""

    def __init__(self, fonts, color, formats, gel=None, cells=None, ref=None):
        self.fonts, self.color, self.formats, self.gel, self.cells, self.ref = fonts, color, formats, gel, cells, ref

    def linked(self, link: Node | None) -> str:
        """The cells a BRAI names as a formula, when it takes its values from cells."""
        if self.ref is None or link is None or len(link.data) < 9 or link.data[1] != 2:
            return ""
        return self.ref(link.data[8:8 + link.u16(6)])

    def named(self, sers: list, kept: dict) -> dict:
        """Puts in the values the file keeps no copy of; returns the names of the series whose own is a cell's."""
        names: dict = {}
        for k, node in enumerate(sers):
            for link in node.all(BRAI):
                if len(link.data) < 9 or link.data[1] != 2 or self.cells is None:
                    continue
                what, count = link.data[0], link.u16(6)
                if what == 0 and node.one(SERIESTEXT) is None or what in kept and not kept[what].get(k):
                    values = {at: v for at, v in enumerate(self.cells(link.data[8:8 + count])) if v is not None}
                    if what:
                        kept[what][k] = values
                    elif values:
                        names[k] = " ".join(v if isinstance(v, str) else f"{v:g}" for v in values.values())
        return names

    # --- looks

    def line(self, node: Node | None, auto: str | None = None) -> ET.Element | None:
        """A LineFormat as a:ln; None: the chart's own choice."""
        if node is None:
            return None
        flags, style = node.u16(8), node.u16(4)
        if flags & 1:
            return el(".ln", _paint(auto), w=9525) if auto else None
        if style == 5:
            return el(".ln", el(".noFill"))
        width = _WIDTHS.get(node.i16(6), 0.75)
        return el(".ln", _paint(self.rgb(node, 0, 10)), el(".prstDash", val=_DASH[style]) if style in _DASH else None, w=round(width * 12700))

    def area(self, holder: Node, auto: str | None = None) -> ET.Element | None:
        node, gel = holder.one(AREAFORMAT), holder.one(GEL)
        if gel is not None and self.gel is not None:
            made = self.gel(b"".join(n.data for n in holder.all(GEL)))
            if made is not None:
                return made
        if node is None:
            return None
        if node.u16(10) & 1:
            return _paint(auto) if auto else None
        return el(".noFill") if not node.u16(8) else _paint(self.rgb(node, 0, 12))

    def rgb(self, node: Node, at: int, index: int) -> str:
        """A colour, kept twice: as itself and as a place in the palette. A writer that fills in only the second leaves the
        first white (or black): they are then far apart, and the palette's counts."""
        own, other = node.rgb(at), self.color(node.u16(index)) if len(node.data) >= index + 2 else None
        if other is None or own not in ("FFFFFF", "000000"):
            return own
        return other if sum(abs(int(own[i:i + 2], 16) - int(other[i:i + 2], 16)) for i in (0, 2, 4)) > 240 else own

    def frame(self, holder: Node | None) -> ET.Element | None:
        """How a frame, an axis' text or a plot area is painted."""
        if holder is None:
            return None
        parts = [p for p in (self.area(holder), self.line(holder.one(LINEFORMAT))) if p is not None]
        return el("spPr", *parts) if parts else None

    def letters(self, holder: Node | None, tag: str, auto: str = "000000") -> ET.Element | None:
        """The look of a Text or Tick record's letters as a:defRPr or a:rPr."""
        if holder is None:
            return None
        ref = holder.one(FONTX)
        font = self.fonts(ref.u16(0)) if ref is not None else None
        own = holder.u16(24)  # both keep their flags behind the colour and sixteen bytes
        rgb = holder.rgb(4) if not own & 1 else font[4] if font is not None and font[4] else auto
        looks = {"sz": round(font[1] * 100), "b": int(font[2]), "i": int(font[3])} if font is not None else {}
        return el(tag, _paint(rgb), el(".latin", typeface=font[0]) if font is not None else None, **looks)

    def text_props(self, holder: Node | None, turned: int = 0) -> ET.Element | None:
        look = self.letters(holder, ".defRPr")
        if look is None:
            return None
        return el("txPr", el(".bodyPr", **({"rot": turned * 60000} if turned else {})), el(".p", el(".pPr", look)))

    @staticmethod
    def turn(value: int) -> int:
        """A text's rotation: up to 90 degrees against the clock, 91 to 180 with it."""
        return -value if value <= 90 else value - 90 if value <= 180 else 0

    def title(self, text: Node) -> ET.Element | None:
        said = text.one(SERIESTEXT)
        words = _text(said.data, 3, said.data[2]) if said is not None and len(said.data) > 3 else ""
        if not words.strip():
            return None
        turned = self.turn(text.u16(30))
        paragraphs = [el(".p", el(".r", self.letters(text, ".rPr"), _worded(".t", one))) for one in words.split("\n")]
        return el("title", el("tx", el("rich", el(".bodyPr", **({"rot": turned * 60000} if turned else {})), *paragraphs)), el("overlay", val=0),
                  self.frame(text.one(FRAME)))

    # --- series

    def code(self, index: int) -> str:
        return self.formats(index) or "General"

    def values(self, tag: str, kept: dict, code: str, ref: str = "") -> ET.Element | None:
        """A series' values, or categories, as the file keeps them."""
        if not kept:
            return None
        count = max(kept) + 1
        numbers = all(isinstance(v, float) for v in kept.values())
        if not numbers and tag in ("val", "yVal", "bubbleSize"):
            kept, numbers = {k: v for k, v in kept.items() if isinstance(v, float)}, True
        kind = ("num" if numbers else "str") + ("Cache" if ref else "Lit")
        lit = el(kind, _worded("formatCode", code) if numbers else None, el("ptCount", val=count))
        for k in sorted(kept):
            v = kept[k]
            lit.append(el("pt", _worded("v", repr(v) if numbers else v if isinstance(v, str) else f"{v:g}"), idx=k))
        return el(tag, el(("num" if numbers else "str") + "Ref", _worded("f", ref), lit) if ref else lit)

    def series(self, node: Node, k: int, kind: str, kept: dict, group: dict, extra: list) -> ET.Element:
        looks = {f.u16(0): f for f in node.all(DATAFORMAT)}
        own = looks.get(0xFFFF) or Node(DATAFORMAT, b"")
        base = group["looks"] or Node(DATAFORMAT, b"")
        auto_fill, auto_line = self.color(24 + k % 8), self.color(32 + k % 8)
        lined = kind == "line" or kind == "scatter" and not group["bubbles"] or kind == "radar" and not group["filled"]
        links = {n.data[0]: n for n in node.all(BRAI) if n.data}
        name = node.one(SERIESTEXT)
        codes = {n: links[n].u16(4) for n in links if links[n].u16(2) & 1}

        def shown(holder: Node, spare: Node, color: str) -> list:
            pen = holder.one(LINEFORMAT) or spare.one(LINEFORMAT)
            if lined:
                return [p for p in (self.line(pen, color) if pen is not None else el(".ln", _paint(color), w=9525),) if p is not None]
            fill = self.area(holder, color)
            fill = fill if fill is not None else self.area(spare, color) if spare.one(AREAFORMAT) is not None else _paint(color)
            edge = self.line(pen, "000000") if pen is not None else el(".ln", _paint("000000"), w=9525)
            return [p for p in (fill, edge) if p is not None]

        out = el("ser", el("idx", val=k), el("order", val=k))
        words = _text(name.data, 3, name.data[2]) if name is not None and len(name.data) > 3 else group["names"].get(k)
        if words is not None:
            out.append(self.series_name(words, self.linked(links.get(0))))
        varied = kind == "pie" or group["varied"] and group["count"] == 1
        if not (varied and kind == "pie" and 0xFFFF not in looks):
            out.append(el("spPr", *shown(own, base, auto_line if lined else auto_fill)))
        if lined:
            out.append(self.marker(own.one(MARKER) or base.one(MARKER), auto_line))
        exploded = own.one(PIEFORMAT)
        if exploded is not None and exploded.u16(0):
            out.append(el("explosion", val=exploded.u16(0)))
        points = {p: f for p, f in looks.items() if p != 0xFFFF}
        if varied:
            points = {p: points.get(p, own) for p in {*points, *range(min(len(kept[1].get(k, ())), 512))}}
        for p in sorted(points):
            holder = points[p]
            moved = holder.one(PIEFORMAT)
            painted = holder if holder.one(AREAFORMAT) is not None or holder.one(LINEFORMAT) is not None else own
            out.append(el("dPt", el("idx", val=p), self.marker(holder.one(MARKER), auto_line) if lined and holder.one(MARKER) is not None else None,
                          el("explosion", val=moved.u16(0)) if moved is not None and moved.u16(0) else None,
                          el("spPr", *shown(painted, base, self.color((32 if lined else 24) + (p if varied else k) % 8)))))
        labels = own.one(ATTACHED) or base.one(ATTACHED)
        if labels is not None and labels.u16(0) & 0x77:
            bits = labels.u16(0)
            both = bits & 4
            out.append(el("dLbls", el("showLegendKey", val=0), el("showVal", val=int(bool(bits & 1))), el("showCatName", val=int(bool(bits & 0x10 or both))),
                          el("showSerName", val=int(bool(bits & 0x40))), el("showPercent", val=int(bool(bits & 2 or both))),
                          el("showBubbleSize", val=int(bool(bits & 0x20)))))
        out.extend(extra)
        across = kind == "scatter"
        out.extend(p for p in (self.values("xVal" if across else "cat", kept[2].get(k, {}), self.code(codes.get(2, 0)), self.linked(links.get(2))),
                               self.values("yVal" if across else "val", kept[1].get(k, {}), self.code(codes.get(1, 0)), self.linked(links.get(1))),
                               self.values("bubbleSize", kept[3].get(k, {}), "General", self.linked(links.get(3))) if group["bubbles"] else None)
                   if p is not None)
        bend = own.one(SERFMT) or base.one(SERFMT)
        if lined and kind != "radar":
            out.append(el("smooth", val=bend.u16(0) & 1 if bend is not None else 0))
        return out

    @staticmethod
    def series_name(words: str, ref: str) -> ET.Element:
        if not ref:
            return el("tx", _worded("v", words))
        return el("tx", el("strRef", _worded("f", ref), el("strCache", el("ptCount", val=1), el("pt", _worded("v", words), idx=0))))

    def marker(self, node: Node | None, auto: str) -> ET.Element:
        if node is None:
            return el("marker", el("symbol", val="none"))
        flags = node.u16(10)
        ink, inside = (auto, auto) if flags & 1 else (self.rgb(node, 0, 12), self.rgb(node, 4, 14))
        size = struct.unpack_from("<I", node.data, 16)[0] / 20.0 if len(node.data) >= 20 else 5.0
        return el("marker", el("symbol", val=_MARKS.get(node.u16(8), "circle")), el("size", val=min(max(round(size), 2), 72)),
                  el("spPr", el(".noFill") if flags & 0x10 else _paint(inside), el(".ln", el(".noFill") if flags & 0x20 else _paint(ink), w=9525)))

    def trend(self, node: Node) -> ET.Element | None:
        fit = node.one(TREND)
        if fit is None or len(fit.data) < 28:
            return None
        kind, order = _FITS.get(fit.data[0]), fit.data[1]
        if kind is None:
            return None
        if kind == "poly" and order < 2:
            kind = "linear"
        look = next((f for f in node.all(DATAFORMAT) if f.u16(0) == 0xFFFF), None)
        pen = self.line(look.one(LINEFORMAT), "000000") if look is not None else None
        name = node.one(SERIESTEXT)
        raw = fit.data[2:10]
        crosses = struct.unpack("<d", raw)[0]
        return el("trendline", _worded("name", _text(name.data, 3, name.data[2])) if name is not None and len(name.data) > 3 else None,
                  el("spPr", pen if pen is not None else el(".ln", _paint("000000"), w=12700)), el("trendlineType", val=kind),
                  el("order", val=order) if kind == "poly" else None, el("period", val=max(order, 2)) if kind == "movingAvg" else None,
                  el("forward", val=fit.f64(12)) if fit.f64(12) else None, el("backward", val=fit.f64(20)) if fit.f64(20) else None,
                  el("intercept", val=crosses) if math.isfinite(crosses) and kind != "movingAvg" else None,
                  el("dispRSqr", val=fit.data[11] & 1), el("dispEq", val=fit.data[10] & 1))

    def error_bars(self, nodes: list, kept: dict) -> list:
        """The two ends of one series' error bars are series of their own here; together they are one c:errBars."""
        found: dict = {}
        for index, node in nodes:
            bar = node.one(ERRBAR)
            if bar is not None and len(bar.data) >= 12 and bar.data[0] in (1, 2, 3, 4):
                found.setdefault("x" if bar.data[0] < 3 else "y", {})["plus" if bar.data[0] % 2 else "minus"] = (index, node, bar)
        out = []
        for way, ends in found.items():
            _index, node, bar = next(iter(ends.values()))
            kind = {1: "percentage", 2: "fixedVal", 3: "stdDev", 4: "cust", 5: "stdErr"}.get(bar.data[1], "fixedVal")
            look = next((f for f in node.all(DATAFORMAT) if f.u16(0) == 0xFFFF), None)
            pen = self.line(look.one(LINEFORMAT), "000000") if look is not None else None
            made = el("errBars", el("errDir", val=way), el("errBarType", val="both" if len(ends) == 2 else next(iter(ends))), el("errValType", val=kind),
                      el("noEndCap", val=int(not bar.data[2])))
            if kind == "cust":
                for side, (own, _node, _bar) in ends.items():
                    lit = self.values("val", kept[1].get(own, {}), "General")
                    if lit is not None:
                        made.append(el(side, *lit))
            else:
                made.append(el("val", val=bar.f64(4)))
            made.append(el("spPr", pen if pen is not None else el(".ln", _paint("000000"), w=9525)))
            out.append(made)
        return out

    # --- axes

    def axis(self, node: Node, own: int, other: int, kind: str, title: ET.Element | None, across: bool, second: bool) -> ET.Element:
        ranged, steps, tick = node.one(VALUERANGE), node.one(CATRANGE), node.one(TICK)
        lines: dict = {}
        which = None
        for k in node.kids:  # each AxisLine says whose the LineFormat after it is
            if k.kind == AXISLINE:
                which = k.u16(0)
                lines[which] = lines.get(which)
            elif k.kind == LINEFORMAT and which is not None:
                lines[which] = k
        scale, numbers = el("scaling"), kind == "valAx"
        flags = ranged.u16(40) if ranged is not None else 0
        if numbers and flags & 0x20:
            scale.append(el("logBase", val=10))
        turned = flags & 0x40 if ranged is not None else steps.u16(6) & 4 if steps is not None else 0
        scale.append(el("orientation", val="maxMin" if turned else "minMax"))
        if numbers and ranged is not None:
            power = (lambda v: 10.0 ** v) if flags & 0x20 else float
            scale.extend(e for e in (None if flags & 2 else el("max", val=power(ranged.f64(8))), None if flags & 1 else el("min", val=power(ranged.f64(0))))
                         if e is not None)
        line = lines.get(0)
        hidden = tick is not None and not tick.data[2:3].strip(b"\0") and line is not None and line.u16(4) == 5 and not line.u16(8) & 1
        out = el(kind, el("axId", val=own), scale, el("delete", val=int(bool(hidden))),
                 el("axPos", val=("l" if numbers != across else "b") if not second else ("r" if numbers != across else "t")))
        for k, tag in ((1, "majorGridlines"), (2, "minorGridlines")):
            if k in lines:
                pen = self.line(lines[k], "000000")
                out.append(el(tag, el("spPr", pen) if pen is not None else None))
        if title is not None:
            out.append(title)
        form = node.one(IFMT)
        out.append(el("numFmt", formatCode=self.code(form.u16(0)) if form is not None else "General", sourceLinked=int(form is None)))
        if tick is not None and len(tick.data) >= 4:
            out.append(el("majorTickMark", val=_TICKS.get(tick.data[0], "out")))
            out.append(el("minorTickMark", val=_TICKS.get(tick.data[1], "none")))
            out.append(el("tickLblPos", val={0: "none", 1: "low", 2: "high"}.get(tick.data[2], "nextTo")))
        pen = self.line(line, "000000")
        if pen is not None:
            out.append(el("spPr", pen))
        words = self.text_props(tick, self.turn(tick.u16(28)) if tick is not None and not tick.u16(24) & 0x20 else 0)
        if words is not None:
            out.append(words)
        out.append(el("crossAx", val=other))
        return out

    @staticmethod
    def crossing(axis: ET.Element, partner: Node) -> None:
        """Where an axis crosses its partner is said by the partner's record here, by the axis itself there."""
        ranged, steps = partner.one(VALUERANGE), partner.one(CATRANGE)
        if ranged is not None:
            flags = ranged.u16(40)
            at = ranged.f64(32)
            axis.append(el("crosses", val="max") if flags & 0x80 else el("crosses", val="autoZero") if flags & 0x10 else
                        el("crossesAt", val=10.0 ** at if flags & 0x20 else at))
        elif steps is not None:
            axis.append(el("crosses", val="max") if steps.u16(6) & 2 else el("crosses", val="autoZero") if steps.u16(0) <= 1 else
                        el("crossesAt", val=steps.u16(0)))

    # --- the whole

    def read(self, recs: list) -> ET.Element | None:
        """The chart as a c:chartSpace, or None when there is none to draw."""
        top, kept = tree(recs)
        chart = next((n for n in top.kids if n.kind == 0x1002), None)
        if chart is None:
            return None
        sers = chart.all(SERIES)
        names = self.named(sers, kept)
        helpers: dict = {}  # series -> its trendlines and error bars, which are series of their own here
        for index, node in enumerate(sers):
            of = node.one(PARENT)
            if of is not None:
                helpers.setdefault(of.u16(0) - 1, []).append((index, node))
        titles: dict = {}
        for holder in (chart, *chart.all(AXISPARENT)):
            for text in holder.all(TEXT):
                link = text.one(LINK)
                if link is not None and link.u16(0) in (1, 2, 3):
                    titles[(chart if link.u16(0) == 1 else holder, link.u16(0))] = self.title(text)
        plot = el("plotArea", el("layout"))
        axes: list = []
        flat: Node | None = None
        for second, group in enumerate(chart.all(AXISPARENT)):
            held = group.all(CHARTFORMAT)
            nodes = {n.u16(0): n for n in reversed(group.all(AXIS))}
            ids = (1 + 2 * second, 2 + 2 * second)
            across = numeric = drawn = False
            for form in held:
                body = next((n for n in form.kids if n.kind in KINDS), None)
                if body is None:
                    continue
                made, sideways, kind = self.group(form, body, sers, kept, helpers, names)
                if made is None:
                    continue
                if kind != "pie":
                    made.extend((el("axId", val=ids[0]), el("axId", val=ids[1])))
                plot.append(made)
                drawn, across, numeric = drawn or kind != "pie", across or sideways, numeric or kind == "scatter"
            if drawn and 1 in nodes:
                first = nodes.get(0) or Node(AXIS, b"")
                pair = [self.axis(first, ids[0], ids[1], "valAx" if numeric else "catAx", titles.get((group, 3)), across, bool(second)),
                        self.axis(nodes[1], ids[1], ids[0], "valAx", titles.get((group, 2)), across, bool(second))]
                self.crossing(pair[0], nodes[1])
                self.crossing(pair[1], first)
                between = first.one(CATRANGE)
                pair[1].append(el("crossBetween", val="midCat" if numeric or between is not None and not between.u16(6) & 1 else "between"))
                step = nodes[1].one(VALUERANGE)
                if step is not None and not step.u16(40) & 4:
                    pair[1].append(el("majorUnit", val=step.f64(16)))
                if between is not None and between.u16(2) > 1 and not numeric:
                    pair[0].append(el("tickLblSkip", val=between.u16(2)))
                if numeric and first.one(VALUERANGE) is not None and not first.one(VALUERANGE).u16(40) & 4:
                    pair[0].append(el("majorUnit", val=first.one(VALUERANGE).f64(16)))
                axes += pair
            flat = flat or next((n for n in group.kids if n.kind == FRAME), None)
        if plot.find("*") is None or len(plot) < 2:
            return None
        plot.extend(axes)
        painted = self.frame(flat)
        if painted is not None:
            plot.append(painted)
        title = titles.get((chart, 1))
        body = el("chart", title, el("autoTitleDeleted", val=int(title is None)), plot, self.legend(chart),
                  el("dispBlanksAs", val={1: "zero", 2: "span"}.get(next((n.data[2] for n in chart.all(SHTPROPS) if len(n.data) > 2), 0), "gap")))
        return el("chartSpace", body, self.frame(chart.one(FRAME)))

    def group(self, form: Node, body: Node, sers: list, kept: dict, helpers: dict, names: dict) -> tuple:
        """One chart type's series: (its element, whether its bars lie, what it is)."""
        kind, number = KINDS[body.kind], form.u16(18)
        mine = [(k, n) for k, n in enumerate(sers) if n.one(PARENT) is None and (n.one(TOCRT).u16(0) if n.one(TOCRT) is not None else 0) == number]
        bits = body.u16({"bar": 4, "scatter": 4}.get(kind, 0))
        about = {"looks": form.one(DATAFORMAT), "varied": bool(form.u16(16) & 1), "count": len(mine), "filled": body.kind == 0x1040,
                 "bubbles": kind == "scatter" and bool(bits & 1), "names": names}
        if not mine or kind == "surface":
            return None, False, kind
        made = []
        for k, node in mine:
            extra = [t for t in (self.trend(h) for _i, h in helpers.get(k, ())) if t is not None] + self.error_bars(helpers.get(k, []), kept)
            made.append(self.series(node, k, kind, kept, about, extra))
        lies = kind == "bar" and bool(bits & 1)
        out = el({"scatter": "bubbleChart" if about["bubbles"] else "scatterChart",
                  "pie": "doughnutChart" if kind == "pie" and body.kind == 0x1019 and body.u16(2) else "pieChart"}.get(kind, kind + "Chart"))
        if kind == "bar":
            heaped = "percentStacked" if bits & 4 else "stacked" if bits & 2 else "clustered"
            out.extend((el("barDir", val="bar" if lies else "col"), el("grouping", val=heaped)))
        elif kind in ("line", "area"):
            out.append(el("grouping", val="percentStacked" if bits & 2 else "stacked" if bits & 1 else "standard"))
        elif kind == "scatter" and not about["bubbles"]:
            out.append(el("scatterStyle", val="lineMarker"))
        elif kind == "radar":
            out.append(el("radarStyle", val="filled" if about["filled"] else "marker"))
        out.append(el("varyColors", val=int(about["varied"])))
        out.extend(made)
        if kind == "bar":
            out.extend((el("gapWidth", val=body.u16(2)), el("overlap", val=-body.i16(0))))
        elif kind == "pie":
            out.append(el("firstSliceAng", val=body.u16(0) % 360))
            if body.kind == 0x1019 and body.u16(2):
                out.append(el("holeSize", val=body.u16(2)))
        elif about["bubbles"]:
            out.extend((el("bubbleScale", val=body.u16(0, 100)), el("sizeRepresents", val="w" if body.u16(2) == 2 else "area")))
        elif kind == "line":
            pen = None
            for n in form.kids:  # a CrtLine says whose the LineFormat after it is
                if n.kind == CRTLINE:
                    pen = n.u16(0)
                elif n.kind == LINEFORMAT and pen == 1:
                    line = self.line(n, "000000")
                    out.append(el("hiLowLines", el("spPr", line) if line is not None else None))
                    pen = None
            bars = form.all(DROPBAR)
            if len(bars) == 2:
                out.append(el("upDownBars", el("gapWidth", val=bars[0].u16(0)), *(el(tag, self.frame(b)) for tag, b in zip(("upBars", "downBars"), bars, strict=True))))
        return out, lies, kind

    def legend(self, chart: Node) -> ET.Element | None:
        node = next((n for g in chart.all(AXISPARENT) for f in g.all(CHARTFORMAT) for n in f.all(LEGEND)), None)
        if node is None:
            return None
        text = node.one(TEXT)
        return el("legend", el("legendPos", val={0: "b", 1: "tr", 2: "t", 4: "l"}.get(node.data[16] if len(node.data) > 16 else 3, "r")),
                  el("overlay", val=0), self.frame(node.one(FRAME)), self.text_props(text))


def _worded(tag: str, text: str) -> ET.Element:
    out = el(tag)
    out.text = "".join(ch for ch in text if ch >= " " or ch in "\t\n")
    return out
