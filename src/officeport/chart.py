"""DrawingML charts (ECMA-376 Part 1, 21.2) drawn from the values the chart part caches.

A chart in a Word document is a part of its own (`word/charts/chartN.xml`) that holds, beside the link to its
workbook, a copy of every value and label it shows (`c:numCache`, `c:strCache`). Those copies are drawn here:
column and bar charts (clustered, stacked, 100 % stacked), line charts, area charts, pie and doughnut charts,
with the chart's title, the legend, the value axis with its gridlines and labels, the category labels and data
labels, and the axes' titles; columns with lines, a second value axis, logarithmic axes, high-low lines and up/down bars too. Scatter,
bubble and radar charts, smoothed lines, trendlines and error bars are drawn by xychart.py. Where the
file places the plot area it stands there; otherwise placement follows the usual look of Office charts, measured
on charts Office drew itself. What is not drawn (other chart kinds, 3-D) is counted by the reader.
"""

from __future__ import annotations

import colorsys
import itertools
import math
from contextlib import contextmanager
from dataclasses import dataclass, field, replace
from xml.etree import ElementTree as ET

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

# The Office theme's accent colours, for series that name a theme colour or none (varyColors and series order).
ACCENTS = ("4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47")
SCHEME = {"tx1": "000000", "dk1": "000000", "bg1": "FFFFFF", "lt1": "FFFFFF", "tx2": "44546A", "dk2": "44546A",
          "bg2": "E7E6E6", "lt2": "E7E6E6", "hlink": "0563C1", "folHlink": "954F72",
          **{f"accent{k + 1}": c for k, c in enumerate(ACCENTS)}}
MAX_POINTS = 2000
MAX_SERIES = 64
TITLE_INSET = 3.0  # between the corner a title is placed by and its text
# Word's plot area, measured on the 17 charts of one report (all of them within half a point): it starts this far from the
# chart's top and right edges, and this far from the labels of the value axis; room for data labels is never kept.
PLOT_TOP, PLOT_RIGHT, LABEL_GAP = 10.0, 11.0, 7.7
BAR_RIGHT, NAME_GAP = 14.5, 9.3  # the same of charts with horizontal bars, on the right and beside the categories' names
LEGEND_SHARE = 0.8  # of the chart's width, the most its title or a legend above or below it takes
OLD_GREY = "868686"  # what Office draws axes and gridlines with when the file does not say
GREY = "D9D9D9"


@dataclass
class TextStyle:
    size: float = 9.0
    bold: bool = False
    color: str | None = "595959"
    font: str = ""


@dataclass
class AxisTitle:
    text: str = ""
    style: TextStyle = field(default_factory=lambda: TextStyle(10.0, True, "000000"))
    turn: float = 0.0  # degrees, counterclockwise
    place: tuple | None = None  # its top left corner, as shares of the chart's width and height


@dataclass
class SecondAxis:
    """The value axis at the far side, for the series that count on it."""
    low: float | None = None
    high: float | None = None
    unit: float | None = None
    fmt: str = "General"
    style: TextStyle = field(default_factory=TextStyle)
    title: AxisTitle | None = None
    shown: bool = True
    log: float = 0.0
    line: str | None = None
    ticks: bool = False
    # of a chart whose points have a place of their own (xychart.py), on both its axes:
    grid: str | None = None
    reverse: bool = False  # it runs from its highest value to its lowest
    cross: str | float = "autoZero"  # where on the other axis it stands: autoZero, min, max or a value
    labels: str = "nextTo"  # nextTo, low, high, none
    far_reverse: bool | None = None  # of a second value axis beside categories: the direction of its own category axis, when that is shown


@dataclass
class UpDown:
    """The bars from the first line's value to the last one's at each category (21.2.2.227)."""
    gap: float = 150.0  # between two of them, in percent of one's width
    up: tuple = ("FFFFFF", "000000", 0.75)  # where the last line is the higher one: (fill, outline, its width)
    down: tuple = ("404040", "000000", 0.75)
    second: bool = False  # their lines count on the second value axis


@dataclass
class Point:
    """What one point of a series has of its own; None: what its series has."""
    fill: str | None = None  # "": none
    edge: tuple | None = None  # (colour, width) of the line round it; (): none
    line: tuple | None = None  # (colour, width, dashes) of the stretch of line that leads to it
    out: float | None = None  # how far a slice is pulled out, in shares of the radius
    marker: str | None = None
    marker_size: float | None = None
    marker_color: str | None = None
    marker_line: str | None = None


@dataclass
class Series:
    name: str = ""
    cats: list = field(default_factory=list)
    vals: list = field(default_factory=list)
    color: str | None = None
    line: str | None = None
    fmt: str = "General"
    labels: bool = False
    label_pos: str = ""
    label_style: TextStyle = field(default_factory=TextStyle)
    label_fmt: str = ""
    no_label: set = field(default_factory=set)  # points whose label is deleted
    label_at: dict = field(default_factory=dict)  # point -> (its label's own position, moved by shares of the chart)
    marker: str = "none"
    marker_size: float = 5.0
    marker_color: str | None = None  # None: the line's
    marker_line: str | None = None  # None: the marker's own, "": none
    width: float = 2.25  # of the line, 0: none
    kind: str = ""  # its own, where a chart mixes columns, areas and lines
    second: bool = False  # it counts on the second value axis
    smooth: bool = False
    dash: tuple = ()  # of its line, as shares of its width: drawn, left out, drawn ...
    trends: list = field(default_factory=list)  # xychart.Trend
    errors: list = field(default_factory=list)  # xychart.ErrorBars
    xs: list = field(default_factory=list)  # each point's place along the horizontal axis (scatter, bubble)
    x_fmt: str = "General"
    sizes: list = field(default_factory=list)  # of its bubbles
    says: tuple = ()  # what a point's label holds there: name, x, y, size
    between: str = ", "
    between_said: bool = False
    points: dict = field(default_factory=dict)  # point -> Point
    edge: tuple | None = None  # (colour, width) of the line round its bars, slices or bubbles, (): none; None: not said
    out: float = 0.0  # how far its slices are pulled out
    # the cells it was read from, as the file's formulas name them ("Sheet1!$B$2:$B$5"), for the writers to keep
    name_ref: str = ""
    cat_ref: str = ""  # its categories, or the horizontal values of a scatter or bubble series
    val_ref: str = ""
    size_ref: str = ""
    cat_fmt: str = "General"  # the number format its categories were written out with


@dataclass
class Chart:
    kind: str = "col"  # col, bar, line, area, pie, doughnut, scatter, bubble, radar
    grouping: str = "clustered"  # clustered, stacked, percentStacked, standard
    series: list = field(default_factory=list)
    title: str | None = None
    title_style: TextStyle = field(default_factory=lambda: TextStyle(14.0, False, "595959"))
    legend: str | None = None  # r, l, t, b, tr
    legend_style: TextStyle = field(default_factory=TextStyle)
    axis_style: TextStyle = field(default_factory=TextStyle)
    cat_style: TextStyle = field(default_factory=TextStyle)
    val_fmt: str = "General"
    val_axis: bool = True
    cat_axis: bool = True
    gridlines: bool = True
    gap: float = 150.0
    overlap: float = 0.0
    vary: bool = False
    hole: float = 0.0
    turned: float = 0.0  # where a pie's first slice begins, in degrees with the clock from twelve
    backwards: bool = False  # its slices follow each other against the clock
    leaders: bool = False  # lines to the labels moved away from a pie
    low: float | None = None
    cat_title: AxisTitle | None = None
    val_title: AxisTitle | None = None
    cat_turn: float = 0.0  # how far the category labels are turned, in degrees counterclockwise
    cat_reverse: bool = False  # the category axis runs maxMin (21.2.2.130)
    val_reverse: bool = False  # and the value axis
    # Where each axis stands on the other one (21.2.2.33, 21.2.2.34): autoZero, min, max, or a value of the other axis. The
    # category axis stands on a value; the value axis on a category, autoZero being the first one.
    cat_cross: str | float = "autoZero"
    val_cross: str | float = "autoZero"
    cat_labels_at: str = "nextTo"  # nextTo, low, high, none (21.2.2.207)
    val_labels_at: str = "nextTo"
    high: float | None = None
    unit: float | None = None  # between the value axis' marks
    log: float = 0.0  # the base of a logarithmic value axis
    fine: str | None = None  # the colour of the minor gridlines
    grid: str = GREY
    val_line: str | None = None
    cat_line: str | None = GREY
    val_ticks: bool = False
    cat_ticks: bool = False
    second: SecondAxis | None = None
    span: tuple | None = None  # (colour, width) of the lines from the highest to the lowest value of a category
    span_second: bool = False  # the lines they span count on the second value axis
    updown: UpDown | None = None
    stock: bool = False  # a stock chart (21.2.2.198): lines of high, low and close, or open before them, and columns of volume
    plot: tuple | None = None  # where the file puts the plot area: x, y, width, height as shares, whether without its labels
    legend_at: tuple | None = None  # and the legend
    label_step: int = 0  # every which category is named; 0: every one, or as many as there is room for
    fill: str | None = None  # behind the whole chart
    frame: tuple | None = None  # (colour, width) of the line round it
    unsupported: list = field(default_factory=list)
    colors: object = None  # what it is drawn with, as `themed` takes it
    across: SecondAxis | None = None  # the two axes of a scatter or bubble chart
    upward: SecondAxis | None = None
    bubble_scale: float = 100.0
    bubble_width: bool = False  # a bubble's width stands for its size, not its area
    bubble_negative: bool = False
    filled: bool = False  # a radar chart of areas


@contextmanager
def themed(colors):
    """While it lasts, charts are read and drawn in a theme's colours (pptx.Colors), or with these colours for their series
    or slices (a tuple); None: the Office theme's."""
    global ACCENTS
    saved_scheme, saved_accents = dict(SCHEME), ACCENTS
    if isinstance(colors, tuple):
        ACCENTS = colors
    elif colors is not None:
        SCHEME.update({k: colors.scheme_color(k) for k in ("dk1", "lt1", "dk2", "lt2", "tx1", "bg1", "tx2", "bg2", "hlink",
                                                           "folHlink", *(f"accent{k}" for k in range(1, 7)))})
        ACCENTS = tuple(colors.scheme_color(f"accent{k}") for k in range(1, 7))
    try:
        yield
    finally:
        SCHEME.clear()
        SCHEME.update(saved_scheme)
        ACCENTS = saved_accents


def _color(parent, default: str | None = None) -> str | None:
    """The colour of a solidFill (or the element itself): srgbClr, schemeClr or sysClr, with lumMod/lumOff."""
    if parent is None:
        return default
    if parent.find(A + "noFill") is not None:
        return None
    if parent.find(A + "gradFill") is not None:  # a chart is painted in plain colours: the middle of a run of them
        stops = [c for g in parent.iterfind(f"{A}gradFill/{A}gsLst/{A}gs") if (c := _color(g))]
        return "".join(f"{round(sum(int(c[i:i + 2], 16) for c in stops) / len(stops)):02X}" for i in (0, 2, 4)) if stops else default
    fill = parent.find(A + "solidFill")
    node = fill if fill is not None else parent
    for kind in ("srgbClr", "schemeClr", "sysClr", "prstClr"):
        el = node.find(A + kind)
        if el is None:
            continue
        if kind == "srgbClr":
            base = el.get("val") or "000000"
        elif kind == "schemeClr":
            base = SCHEME.get(el.get("val") or "", "000000")
        elif kind == "sysClr":
            base = el.get("lastClr") or ("FFFFFF" if el.get("val") == "window" else "000000")
        else:
            base = {"black": "000000", "white": "FFFFFF", "red": "FF0000"}.get(el.get("val") or "", "000000")
        if len(base) != 6:
            return default
        mod = el.find(A + "lumMod")
        off = el.find(A + "lumOff")
        if mod is not None or off is not None:
            try:
                r, g, b = (int(base[i:i + 2], 16) / 255 for i in (0, 2, 4))
                h, light, s = colorsys.rgb_to_hls(r, g, b)
                light = light * (int(mod.get("val")) / 100000 if mod is not None else 1.0) \
                    + (int(off.get("val")) / 100000 if off is not None else 0.0)
                r, g, b = colorsys.hls_to_rgb(h, min(max(light, 0.0), 1.0), s)
                base = f"{round(r * 255):02X}{round(g * 255):02X}{round(b * 255):02X}"
            except (TypeError, ValueError):
                pass
        return base.upper()
    return default


def _style(tx, default: TextStyle) -> TextStyle:
    """Text properties from a c:txPr or c:rich (its first defRPr, then its first run)."""
    if tx is None:
        return default
    out = TextStyle(default.size, default.bold, default.color, default.font)
    for tag in ("defRPr", "rPr"):
        rpr = next(tx.iter(A + tag), None)
        if rpr is None:
            continue
        try:
            if rpr.get("sz"):
                out.size = min(max(int(rpr.get("sz")) / 100.0, 1.0), 400.0)
        except ValueError:
            pass
        if rpr.get("b") is not None:
            out.bold = rpr.get("b") in ("1", "true")
        out.color = _color(rpr, out.color) or out.color
        latin = rpr.find(A + "latin")
        if latin is not None and latin.get("typeface") and not latin.get("typeface").startswith("+"):
            out.font = latin.get("typeface")
    return out


def _cache(el) -> tuple[list, str]:
    """The cached points of a c:cat or c:val (str or num, through a reference or literal): (values, format)."""
    if el is None:
        return [], "General"
    cache = None
    for tag in ("numCache", "strCache", "numLit", "strLit"):
        cache = next(el.iter(C + tag), None)
        if cache is not None:
            break
    if cache is None:
        return [], "General"
    fmt = cache.find(C + "formatCode")
    count = cache.find(C + "ptCount")
    try:
        n = min(int(count.get("val")), MAX_POINTS) if count is not None else 0
    except (TypeError, ValueError):
        n = 0
    values: list = [None] * n
    for pt in cache.findall(C + "pt"):
        try:
            k = int(pt.get("idx"))
        except (TypeError, ValueError):
            continue
        v = pt.find(C + "v")
        if v is None or not 0 <= k < MAX_POINTS:
            continue
        while len(values) <= k:
            values.append(None)
        values[k] = v.text or ""
    return values, (fmt.text if fmt is not None and fmt.text else "General")


def _formula(el) -> str:
    """The reference a c:tx, c:cat, c:val and so on says its values are from."""
    f = next(el.iter(C + "f"), None) if el is not None else None
    return (f.text or "").strip() if f is not None else ""


def _num(v) -> float | None:
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) else None


def _rich_text(title) -> str:
    return "".join(t.text or "" for t in title.iter(A + "t"))


def _turn(holder, default: float = 0.0) -> float:
    """How far a title or an axis' labels are turned (a:bodyPr rot, in 60,000ths of a degree clockwise; outside a
    quarter turn either way the program decides)."""
    body = next(holder.iter(A + "bodyPr"), None) if holder is not None else None
    if body is None:
        return default
    if body.get("vert") in ("vert270", "vert"):
        return 90.0 if body.get("vert") == "vert270" else -90.0
    rot = _num(body.get("rot"))
    return -rot / 60000.0 if rot is not None and abs(rot) <= 5400000 else default


def _axis_title(ax, upright: bool, font: str) -> AxisTitle | None:
    title = ax.find(C + "title")
    if title is None:
        return None
    rich = next(title.iter(C + "rich"), None)
    if rich is not None:
        said = "\n".join(_rich_text(p) for p in rich.iter(A + "p")).strip("\n")
    else:  # taken from a cell, or left as the program fills it in
        names, _f = _cache(title.find(C + "tx")) if title.find(C + "tx") is not None else ([], "")
        said = (names[0] if names else None) or "Axis Title"
    if not said.strip():
        return None
    look = rich if rich is not None else title.find(C + "txPr")
    out = AxisTitle(said, _style(look, TextStyle(10.0, True, "000000", font)), _turn(look, 0.0 if upright else 90.0))
    at = [title.find(f"{C}layout/{C}manualLayout/{C}{k}") for k in ("x", "y")]
    if all(a is not None and _num(a.get("val")) is not None for a in at):
        out.place = tuple(min(max(_num(a.get("val")), 0.0), 1.0) for a in at)
    return out


def _rule(sp, default: str) -> tuple | None:
    """The line a c:spPr gives, as (colour, width); None when it says there is none."""
    ln = sp.find(A + "ln") if sp is not None else None
    if ln is None:
        return default, 0.75
    if ln.find(A + "noFill") is not None:
        return None
    return _color(ln, default) or default, min(max((_num(ln.get("w")) or 9525.0) / 12700.0, 0.25), 100.0)


def _up_down(el, second: bool) -> UpDown:
    gap = _num(_said(el, "gapWidth"))
    out = UpDown(min(max(gap, 0.0), 500.0) if gap is not None else 150.0, second=second)
    for tag, attr in (("upBars", "up"), ("downBars", "down")):
        sp = el.find(f"{C}{tag}/{C}spPr")
        setattr(out, attr, (_color(sp, getattr(out, attr)[0]), *(_rule(sp, "000000") or (None, 0.0))))
    return out


def _axis_line(ax) -> tuple:
    """The colour of an axis' own line (None: none) and whether it has marks outside the plot area."""
    rule = _rule(ax.find(C + "spPr"), OLD_GREY)
    marks = ax.find(C + "majorTickMark")
    return (rule[0] if rule else None), rule is not None and marks is not None and marks.get("val") in ("out", "cross")


def _log(scaling) -> float:
    base = scaling.find(C + "logBase")
    value = _num(base.get("val")) if base is not None else None
    return value if value and 1.5 <= value <= 1000 else 0.0


def _second_axis(ax, fmt: str, usual: TextStyle) -> SecondAxis:
    out = SecondAxis(fmt=fmt)
    out.style = _style(ax.find(C + "txPr"), usual)
    gone = ax.find(C + "delete")
    out.shown = gone is None or gone.get("val") not in ("1", "true")
    out.title = _axis_title(ax, False, usual.font) if out.shown else None
    code = ax.find(C + "numFmt")
    if code is not None and (code.get("sourceLinked") not in ("1", "true") or code.get("formatCode") not in (None, "", "General")):
        out.fmt = code.get("formatCode") or "General"
    scaling = ax.find(C + "scaling")
    if scaling is not None:
        for key, tag in (("low", "min"), ("high", "max")):
            el = scaling.find(C + tag)
            setattr(out, key, _num(el.get("val")) if el is not None else None)
        out.log = _log(scaling)
    unit = ax.find(C + "majorUnit")
    out.unit = _num(unit.get("val")) if unit is not None else None
    out.line, out.ticks = _axis_line(ax)
    out.reverse = _said(scaling, "orientation") == "maxMin"
    out.cross = _crosses(ax, "max")  # a second axis that says nothing stands at the far side
    out.labels = _said(ax, "tickLblPos") or "nextTo"
    return out


def _crosses(ax, default: str = "autoZero") -> str | float:
    at = _num(_said(ax, "crossesAt"))
    return at if at is not None else _said(ax, "crosses") or default


def _axis_of(plot, body):
    """The value axis a chart kind counts on: of two (scatter, bubble) the upright one, which the kind names last."""
    mine = {el.get("val") for el in body.findall(C + "axId")[-1 if _paired(body) else 0:]}
    return next((ax for ax in plot.findall(C + "valAx") if ax.find(C + "axId") is not None
                 and ax.find(C + "axId").get("val") in mine), None)


def _paired(body) -> bool:
    return body.tag in (C + "scatterChart", C + "bubbleChart")


def _said(el, tag: str) -> str | None:
    found = el.find(C + tag) if el is not None else None
    return found.get("val") if found is not None else None


def _on(el, tag: str) -> bool:
    return _said(el, tag) in ("1", "true")


def _xy_axis(ax, fmt: str, usual: TextStyle, level: bool) -> SecondAxis:
    """One axis of a scatter or bubble chart, `level` or upright."""
    out = _second_axis(ax, fmt, usual)
    out.title = _axis_title(ax, level, usual.font) if out.shown else None
    if ax.find(C + "majorGridlines") is not None:
        rule = _rule(ax.find(C + "majorGridlines/" + C + "spPr"), OLD_GREY)
        out.grid = rule[0] if rule else None
    out.cross = _crosses(ax)
    return out


def _edge(sp) -> tuple | None:
    """The line a shape's c:spPr puts round it: (colour, width), () for none, None when it doesn't say."""
    ln = sp.find(A + "ln") if sp is not None else None
    if ln is None or not any(ln.find(A + kind) is not None for kind in ("noFill", "solidFill", "gradFill")):
        return None
    return _rule(sp, "000000") or ()


def _points(ser, s: Series, lined: bool) -> None:
    """What single points have of their own (c:dPt)."""
    for el in ser.findall(C + "dPt")[:MAX_POINTS]:
        k = _num(_said(el, "idx"))
        if k is None or not 0 <= k < MAX_POINTS:
            continue
        p, sp = Point(), el.find(C + "spPr")
        away = _num(_said(el, "explosion"))
        p.out = min(max(away, 0.0), 400.0) / 100.0 if away is not None else None
        if lined:
            ln = sp.find(A + "ln") if sp is not None else None
            if ln is not None:
                width = _num(ln.get("w"))
                p.line = (_color(ln, s.line) or s.line, 0.0 if ln.find(A + "noFill") is not None else
                          min(max(width / 12700.0, 0.25), 100.0) if width is not None else s.width, _dash(ln))
            marker = el.find(C + "marker")
            if marker is not None:
                size, look = _num(_said(marker, "size")), marker.find(C + "spPr")
                p.marker, p.marker_size = _said(marker, "symbol"), min(max(size, 2.0), 72.0) if size else None
                p.marker_color = _color(look, None)
                edge = look.find(A + "ln") if look is not None else None
                p.marker_line = None if edge is None else "" if edge.find(A + "noFill") is not None else _color(edge, None)
        elif sp is not None:
            if any(sp.find(A + kind) is not None for kind in ("noFill", "solidFill", "gradFill")):
                p.fill = _color(sp, s.color) or ""
            p.edge = _edge(sp)
        s.points[int(k)] = p


def bar_ops(x: float, y: float, w: float, h: float, fill: str | None, edge: tuple | None) -> list:
    """A bar: its fill, and the line round it."""
    if edge:
        return [("P", 0.0, 0.0, [(x, y), (x + w, y), (x + w, y + h), (x, y + h)], fill or None, *edge)]
    return [("R", x, y, w, h, fill)] if fill else []


def _bar_look(s: Series, k: int, usual: str | None) -> tuple:
    own = s.points.get(k)
    if own is None:
        return usual, s.edge
    return (usual if own.fill is None else own.fill or None), own.edge if own.edge is not None else s.edge


def _marks(s: Series, spots: list, color: str) -> list:
    """The markers at a series' points; some have one of their own."""
    ops = []
    for k, p in enumerate(spots):
        own = s.points.get(k)
        if p is None:
            continue
        if own is None or own.marker is own.marker_size is own.marker_color is own.marker_line is None:
            if s.marker != "none":
                ops.append(_marker(s, p[0], p[1], color, s.marker_size))
            continue
        here = Series(marker=own.marker or s.marker, marker_color=own.marker_color or s.marker_color,
                      marker_line=own.marker_line if own.marker_line is not None else s.marker_line)
        if here.marker != "none":
            ops.append(_marker(here, p[0], p[1], color, own.marker_size or s.marker_size))
    return ops


def _dash(ln) -> tuple:
    from .xychart import DASHES
    said = ln.find(A + "prstDash") if ln is not None else None
    return DASHES.get(said.get("val") if said is not None else "", ())


def _extras(ser, s: Series) -> None:
    """A series' trendlines and error bars."""
    from .xychart import ErrorBars, Trend

    def pen(el) -> tuple:
        ln = el.find(f"{C}spPr/{A}ln")
        if ln is not None and ln.find(A + "noFill") is not None:
            return None, 0.0, ()
        width = _num(ln.get("w")) if ln is not None else None
        return (_color(ln, "000000") if ln is not None else "000000") or "000000", min(max((width or 9525.0) / 12700.0, 0.25), 100.0), _dash(ln)

    for el in ser.findall(C + "trendline")[:20]:
        color, width, dash = pen(el)
        if color is None:
            continue
        name = el.find(C + "name")
        s.trends.append(Trend(_said(el, "trendlineType") or "linear", int(min(max(_num(_said(el, "order")) or 2, 2), 6)),
                              int(min(max(_num(_said(el, "period")) or 2, 2), 255)), _num(_said(el, "forward")) or 0.0, _num(_said(el, "backward")) or 0.0,
                              _num(_said(el, "intercept")), _on(el, "dispEq"), _on(el, "dispRSqr"), (name.text or "") if name is not None else "", color, width, dash))
    for el in ser.findall(C + "errBars")[:2]:
        color, width, _pattern = pen(el)
        if color is None:
            continue
        ways = _said(el, "errBarType") or "both"
        sides = [tuple(_num(v) for v in _cache(el.find(C + side))[0]) for side in ("plus", "minus")]
        s.errors.append(ErrorBars(_said(el, "errDir") == "x", ways != "minus", ways != "plus", _said(el, "errValType") or "fixedVal", _num(_said(el, "val")) or 0.0,
                                  *sides, not _on(el, "noEndCap"), color, width))


AUTO_MARKERS = ("diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash")


def _order(pair) -> float:
    el = pair[0].find(C + "order")
    return (_num(el.get("val")) if el is not None else None) or 0.0


def _place_of(el) -> tuple | None:
    """Where the file puts a plot area or a legend (c:manualLayout), as shares of the chart."""
    hand = el.find(f"{C}layout/{C}manualLayout")
    if hand is None:
        return None
    found = {tag: hand.find(C + tag) for tag in ("x", "y", "w", "h", "xMode", "yMode", "wMode", "hMode")}
    x, y, w, h = ((_num(found[k].get("val")) if found[k] is not None else None) for k in ("x", "y", "w", "h"))
    edge = all(found[k] is not None and found[k].get("val") == "edge" for k in ("xMode", "yMode"))
    if not edge or None in (x, y, w, h):
        return None
    if found["wMode"] is not None and found["wMode"].get("val") == "edge":
        w -= x
    if found["hMode"] is not None and found["hMode"].get("val") == "edge":
        h -= y
    return (x, y, w, h) if 0 <= x < 1 and 0 <= y < 1 and w > 0.02 and h > 0.02 else None


def read(root, font: str = "") -> Chart | None:
    """The chart a chart part holds, or None when it holds no chart kind drawn here. `font`: the theme's, for the text
    that names none."""
    chart_el = root.find(C + "chart")
    if chart_el is None:
        return None
    plot = chart_el.find(C + "plotArea")
    if plot is None:
        return None
    # what the file leaves open: 10 pt in the text colour, a title of 18 pt in bold, or 1.2 times the size it gives the chart
    ink = SCHEME.get("tx1") or "000000"
    space_style = _style(root.find(C + "txPr"), TextStyle(10.0, False, ink, font))
    sized = next((el for el in root.iterfind(f"{C}txPr//{A}defRPr") if el.get("sz")), None) is not None
    title_style = TextStyle(space_style.size * 1.2 if sized else 18.0, True, space_style.color, space_style.font)
    chart = Chart()
    kinds = {"barChart": None, "bar3DChart": None, "lineChart": "line", "line3DChart": "line", "areaChart": "area",
             "pieChart": "pie", "pie3DChart": "pie", "doughnutChart": "doughnut", "stockChart": "line",
             "scatterChart": "scatter", "bubbleChart": "bubble", "radarChart": "radar"}
    mixed = ("barChart", "lineChart", "areaChart", "stockChart")
    body = None
    bodies = []
    empty = False
    for child in plot:
        name = child.tag[len(C):] if child.tag.startswith(C) else ""
        if name.endswith("Chart"):
            if child.find(C + "ser") is None:
                empty = empty or name in kinds
                continue  # every series of it filtered out (c15:filteredBarSeries): nothing to draw
            upright = name != "barChart" or child.find(C + "barDir") is None or child.find(C + "barDir").get("val") != "bar"
            if body is not None and name in mixed and body.tag[len(C):] in mixed and upright and chart.kind != "bar" or body is not None and _paired(body) and child.tag == body.tag:
                bodies.append(child)
            elif name in kinds and body is None:
                body = child
                bodies.append(child)
                chart.kind = kinds[name] or ("bar" if (child.find(C + "barDir") is not None
                                                       and child.find(C + "barDir").get("val") == "bar") else "col")
            else:
                chart.unsupported.append(name if name not in kinds else "a second chart kind in one chart")
    if body is None:
        return Chart() if empty else None
    bars = next((b for b in bodies if b.tag == C + "barChart"), None)
    if bars is not None and bars is not body:  # columns say how wide they are, whichever comes first
        body, chart.kind = bars, "col"
    if "3D" in body.tag:
        chart.unsupported.append("3-D chart (drawn flat)")
    grouping = body.find(C + "grouping")
    chart.grouping = grouping.get("val") if grouping is not None else "clustered"
    vary = body.find(C + "varyColors")
    chart.vary = vary is not None and vary.get("val") in ("1", "true")
    for tag, attr in (("gapWidth", "gap"), ("overlap", "overlap"), ("holeSize", "hole"), ("firstSliceAng", "turned")):
        el = body.find(C + tag)
        if el is not None and _num(el.get("val")) is not None:
            setattr(chart, attr, _num(el.get("val")))
    chart.filled = _said(body, "radarStyle") == "filled"
    chart.stock = any(b.tag == C + "stockChart" for b in bodies)
    if chart.kind == "bubble":
        scale_ = _num(_said(body, "bubbleScale"))
        chart.bubble_scale = min(max(scale_ if scale_ is not None else 100.0, 0.0), 300.0)
        chart.bubble_width, chart.bubble_negative = _said(body, "sizeRepresents") == "w", _on(body, "showNegBubbles")
    if chart.kind == "doughnut" and not chart.hole:
        chart.hole = 50.0
    if chart.grouping in ("stacked", "percentStacked") and body.find(C + "overlap") is None:
        chart.overlap = 100.0
    spans = next((b.find(C + "hiLowLines") for b in bodies if b.find(C + "hiLowLines") is not None), None)
    first_axis = _axis_of(plot, body)
    if spans is not None:
        chart.span = _rule(spans.find(C + "spPr"), OLD_GREY)
        chart.span_second = _axis_of(plot, next(b for b in bodies if b.find(C + "hiLowLines") is spans)) is not first_axis
    joined = next((b for b in bodies if b.find(C + "upDownBars") is not None), None)
    if joined is not None:
        chart.updown = _up_down(joined.find(C + "upDownBars"), _axis_of(plot, joined) is not first_axis)
    every = sorted(((ser, b) for b in bodies for ser in b.findall(C + "ser")), key=_order)
    shared_labels = body.find(C + "dLbls")
    base_label = _style(shared_labels.find(C + "txPr") if shared_labels is not None else None, TextStyle(
        space_style.size, space_style.bold, space_style.color, space_style.font))
    for k, (ser, holds) in enumerate(every[:MAX_SERIES]):
        s = Series()
        if holds is not body:
            s.kind = (kinds[holds.tag[len(C):]] or "col") if not _paired(body) else ""
            s.second = _axis_of(plot, holds) is not first_axis
        tx = ser.find(C + "tx")
        if tx is not None:
            names, _f = _cache(tx)
            v = tx.find(C + "v")
            s.name = (names[0] if names else None) or (v.text if v is not None else "") or ""
            s.name_ref = _formula(tx)
        s.cat_ref = _formula(ser.find(C + ("xVal" if _paired(body) else "cat")))
        s.val_ref = _formula(ser.find(C + ("yVal" if _paired(body) else "val")))
        s.size_ref = _formula(ser.find(C + "bubbleSize")) if _paired(body) else ""
        s.cats, cat_fmt = _cache(ser.find(C + "cat"))
        s.cat_fmt = cat_fmt
        if cat_fmt != "General":
            s.cats = [number(_num(c), cat_fmt) if _num(c) is not None else c for c in s.cats]
        if _paired(body):
            raw, s.x_fmt = _cache(ser.find(C + "xVal"))
            s.xs, s.sizes = [_num(v) for v in raw], [_num(v) for v in _cache(ser.find(C + "bubbleSize"))[0]]
        raw, s.fmt = _cache(ser.find(C + ("yVal" if _paired(body) else "val")))
        s.vals = [_num(v) for v in raw]
        sp = ser.find(C + "spPr")
        default = ACCENTS[k % len(ACCENTS)]
        s.color = (_color(sp, default) or "") if sp is not None else default  # "": not filled, as the foot of a waterfall
        ln = sp.find(A + "ln") if sp is not None else None
        s.line = _color(ln, s.color or default) if ln is not None else s.color or default
        if ln is not None:
            if ln.find(A + "noFill") is not None:
                s.width = 0.0
            elif _num(ln.get("w")) is not None:
                s.width = min(max(_num(ln.get("w")) / 12700.0, 0.25), 100.0)
            s.dash = _dash(ln)
        s.smooth = _on(ser, "smooth")
        s.edge = _edge(sp)
        away = _num(_said(ser, "explosion"))
        s.out = min(max(away, 0.0), 400.0) / 100.0 if away is not None else 0.0
        _points(ser, s, (s.kind or chart.kind) in ("line", "scatter") or chart.kind == "radar" and _said(body, "radarStyle") != "filled")
        _extras(ser, s)
        labels = ser.find(C + "dLbls")
        holder = labels if labels is not None else shared_labels
        if holder is not None:
            show = holder.find(C + "showVal")
            s.labels = show is not None and show.get("val") in ("1", "true")
            pos = holder.find(C + "dLblPos")
            s.label_pos = pos.get("val") if pos is not None else ""
            s.label_style = _style(holder.find(C + "txPr"), base_label)
            if _paired(body):
                s.says = tuple(what for tag, what in (("showSerName", "name"), ("showCatName", "x"), ("showVal", "y"), ("showBubbleSize", "size")) if _on(holder, tag))
            else:
                s.says = tuple(what for tag, what in (("showSerName", "name"), ("showCatName", "x"), ("showVal", "y"), ("showPercent", "share"))
                               if _on(holder, tag) and (what != "share" or chart.kind in ("pie", "doughnut")))
                s.labels = bool(s.says)
                chart.leaders = chart.leaders or _on(holder, "showLeaderLines")
            between = holder.find(C + "separator")
            if between is not None and between.text:
                s.between, s.between_said = between.text, True
            fmt = holder.find(C + "numFmt")
            if fmt is None:
                fmt = next(holder.iter(C + "numFmt"), None)
            if fmt is not None and fmt.get("sourceLinked") not in ("1", "true"):
                s.label_fmt = fmt.get("formatCode") or ""
            for one in holder.findall(C + "dLbl"):
                idx, gone = one.find(C + "idx"), one.find(C + "delete")
                if idx is None:
                    continue
                if gone is not None and gone.get("val") in ("1", "true"):
                    s.no_label.add(idx.get("val"))
                    continue
                pos = one.find(C + "dLblPos")
                by = [one.find(f"{C}layout/{C}manualLayout/{C}{k}") for k in ("x", "y")]
                by = [min(max((_num(b.get("val")) if b is not None else None) or 0.0, -1.0), 1.0) for b in by]
                if pos is not None or any(by):
                    s.label_at[idx.get("val")] = (pos.get("val") if pos is not None else s.label_pos, *by)
        marker = ser.find(C + "marker")
        if (s.kind or chart.kind) in ("line", "scatter", "radar"):
            s.marker_color = _color(marker.find(C + "spPr"), None) if marker is not None else None
            edge = marker.find(f"{C}spPr/{A}ln") if marker is not None else None
            if edge is not None:
                s.marker_line = "" if edge.find(A + "noFill") is not None else _color(edge, None)
            symbol = marker.find(C + "symbol") if marker is not None else None
            s.marker = symbol.get("val") if symbol is not None else ("none" if holds.find(C + "marker") is not None
                                                                     and holds.find(C + "marker").get("val") in ("0", "false")
                                                                     else "circle")
            if marker is None and holds.tag == C + "stockChart":
                s.marker = "none"  # a stock chart has no c:marker of its own (21.2.2.198): only a series' c:marker (21.2.2.106) gives one
            if chart.kind == "scatter" and s.marker in ("circle", "auto") and (symbol is None or s.marker == "auto"):
                s.marker, s.marker_size = AUTO_MARKERS[k % len(AUTO_MARKERS)], 7.0
            elif chart.kind == "radar" and symbol is None:
                s.marker = "circle" if _said(body, "radarStyle") == "marker" else "none"
            size = marker.find(C + "size") if marker is not None else None
            if size is not None and _num(size.get("val")):
                s.marker_size = min(max(_num(size.get("val")), 2.0), 72.0)
        chart.series.append(s)
    mine = {el.get("val") for el in body.findall(C + "axId")}
    if _paired(body):
        by_id = {_said(ax, "axId"): ax for ax in plot.findall(C + "valAx")}
        level, upright = ([by_id.get(el.get("val")) for el in body.findall(C + "axId")] + [None, None])[:2]
        none = ET.Element(C + "valAx")
        chart.across = _xy_axis(level if level is not None else none, chart.series[0].x_fmt, space_style, True)
        chart.upward = _xy_axis(upright if upright is not None else none, chart.series[0].fmt, space_style, False)
        chart.second = next((_xy_axis(ax, next(s.fmt for s in chart.series if s.second), space_style, False) for b in bodies
                             if (ax := _axis_of(plot, b)) is not None and ax is not first_axis), None) if any(s.second for s in chart.series) else None
    for ax in plot if not _paired(body) else ():
        name = ax.tag[len(C):] if ax.tag.startswith(C) else ""
        if name not in ("valAx", "catAx", "dateAx"):
            continue
        if mine and ax.find(C + "axId") is not None and ax.find(C + "axId").get("val") not in mine:
            if name == "valAx" and any(s.second for s in chart.series) and chart.second is None:
                chart.second = _second_axis(ax, next(s.fmt for s in chart.series if s.second), space_style)
            continue  # another chart kind's
        deleted = ax.find(C + "delete")
        gone = deleted is not None and deleted.get("val") in ("1", "true")
        style = _style(ax.find(C + "txPr"), space_style)
        if name == "valAx":
            chart.val_axis = not gone
            chart.axis_style = style
            chart.gridlines = ax.find(C + "majorGridlines") is not None
            if chart.gridlines:
                rule = _rule(ax.find(C + "majorGridlines/" + C + "spPr"), OLD_GREY)
                chart.gridlines, chart.grid = rule is not None, rule[0] if rule else GREY
            if ax.find(C + "minorGridlines") is not None:
                rule = _rule(ax.find(C + "minorGridlines/" + C + "spPr"), "D9D9D9")
                chart.fine = rule[0] if rule else None
            chart.val_line, chart.val_ticks = _axis_line(ax)
            fmt = ax.find(C + "numFmt")
            if fmt is not None and (fmt.get("sourceLinked") not in ("1", "true") or fmt.get("formatCode") not in (None, "", "General")):
                chart.val_fmt = fmt.get("formatCode") or "General"
            elif chart.series:
                chart.val_fmt = chart.series[0].fmt
            scaling = ax.find(C + "scaling")
            if scaling is not None:
                lo, hi = scaling.find(C + "min"), scaling.find(C + "max")
                chart.low = _num(lo.get("val")) if lo is not None else None
                chart.high = _num(hi.get("val")) if hi is not None else None
                chart.log = _log(scaling)
            unit = ax.find(C + "majorUnit")
            chart.unit = _num(unit.get("val")) if unit is not None else None
            chart.val_reverse = _said(scaling, "orientation") == "maxMin"
            chart.val_cross = _crosses(ax)
            if isinstance(chart.val_cross, float) and plot.find(C + "dateAx") is not None:
                chart.val_cross = "autoZero"  # a date, not the number of a category
            chart.val_labels_at = _said(ax, "tickLblPos") or "nextTo"
            chart.val_title = None if gone else _axis_title(ax, chart.kind == "bar", space_style.font)
        else:
            chart.cat_axis = not gone
            orient = ax.find(C + "scaling/" + C + "orientation")
            chart.cat_reverse = orient is not None and orient.get("val") == "maxMin"
            chart.cat_style = style
            chart.cat_line, chart.cat_ticks = _axis_line(ax)
            chart.cat_cross = _crosses(ax)
            chart.cat_labels_at = _said(ax, "tickLblPos") or "nextTo"
            step = ax.find(C + ("majorUnit" if name == "dateAx" else "tickLblSkip"))
            if step is not None and 1 <= (_num(step.get("val")) or 0) <= MAX_POINTS:
                chart.label_step = int(_num(step.get("val")))
            chart.cat_turn = _turn(ax.find(C + "txPr"))
            chart.cat_title = None if gone else _axis_title(ax, chart.kind != "bar", space_style.font)
    if chart.second is not None and not _paired(body):  # a second category axis that is deleted goes the first one's way
        own = next((ax for ax in plot if ax.tag in (C + "catAx", C + "dateAx") and _said(ax, "axId") not in mine
                    and not _on(ax, "delete")), None)
        chart.second.far_reverse = None if own is None else _said(own.find(C + "scaling"), "orientation") == "maxMin"
    deleted = chart_el.find(C + "autoTitleDeleted")
    title = chart_el.find(C + "title")
    if title is not None:
        rich = next(title.iter(C + "rich"), None)
        text = _rich_text(rich) if rich is not None else ""
        if not text and len(chart.series) == 1:
            text = chart.series[0].name
        chart.title = text or None
        chart.title_style = _style(rich if rich is not None else title.find(C + "txPr"),
                                   title_style)
    elif not (deleted is not None and deleted.get("val") in ("1", "true")) and len(chart.series) == 1 \
            and chart.kind in ("pie", "doughnut"):
        chart.title = chart.series[0].name or None
        chart.title_style = title_style
    space = root.find(C + "spPr")
    if space is not None:
        chart.fill = _color(space, None)
        line = space.find(A + "ln")
        rgb = _color(line, None) if line is not None else None
        if rgb:
            chart.frame = (rgb, (_num(line.get("w")) or 9525.0) / 12700.0)
    if plot is not None:
        inner = plot.find(f"{C}layout/{C}manualLayout/{C}layoutTarget")
        at = _place_of(plot)
        chart.plot = (*at, inner is not None and inner.get("val") == "inner") if at else None
    legend = chart_el.find(C + "legend")
    if legend is not None:
        chart.legend_at = _place_of(legend)
        pos = legend.find(C + "legendPos")
        chart.legend = pos.get("val") if pos is not None else "r"
        chart.legend_style = _style(legend.find(C + "txPr"), space_style)
    for style in (chart.axis_style, chart.cat_style, chart.legend_style, chart.title_style):
        style.font = style.font or space_style.font
    return chart


def number(value: float, code: str) -> str:
    """A value as a chart shows it under its Excel number format."""
    code = code or "General"
    if code.lower() == "general":
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return f"{value:.10g}"
    from .sheet.model import Cell
    from .sheet.shown import shown

    return shown(Cell(value, "n"), code)[0].strip()


def _nice(span: float, length: float, least: float, room) -> float:
    """The major unit of a value axis `length` points long: the smallest of 1, 2 or 5 times a power of ten whose
    marks stand at least `least` points apart and that takes ten steps or fewer, as in every chart of 27 Office drew.
    `room(unit)` is what the axis then covers."""
    if span <= 0:
        return 1.0
    power = 10.0 ** (math.floor(math.log10(span)) - 2)
    for k in range(16):
        unit = (1, 2, 5)[k % 3] * power * 10 ** (k // 3)
        whole = max(room(unit), unit)
        if length * unit / whole >= least - 1e-6 and whole / unit < 10.5:
            return unit
    return span


def scale(chart: Chart, length: float = 150.0, series: list | None = None, axis=None, sideways: bool | None = None) -> tuple[float, float, float]:
    """(minimum, maximum, major unit) of a value axis that is `length` points long, for some of the series; `sideways`: a
    level one, as a chart of bars has."""
    axis = axis or chart
    if series is None:
        series = [s for s in chart.series if not s.second]
    style = chart.axis_style if axis is chart else axis.style
    least = (2.0 if (chart.kind == "bar" if sideways is None else sideways) else 1.3) * style.size
    values = [v for s in series for v in s.vals if v is not None]
    if axis.log:
        above = [v for v in values if v > 0] or [1.0]
        low = axis.low if axis.low and axis.low > 0 else axis.log ** math.floor(math.log(min(above), axis.log) + 1e-9)
        high = axis.high if axis.high and axis.high > low else axis.log ** math.ceil(math.log(max(above), axis.log) - 1e-9)
        return low, (high if high > low else low * axis.log), axis.log
    heaped = [s for s in series if (s.kind or chart.kind) in ("col", "bar", "area")]
    if chart.grouping in ("stacked", "percentStacked") and heaped:
        n = max((len(s.vals) for s in heaped), default=0)
        columns = [[s.vals[k] for s in heaped if k < len(s.vals) and s.vals[k] is not None] for k in range(n)]
        values = [v for s in series if s not in heaped for v in s.vals if v is not None]
        values += [sum(v for v in c if v > 0) for c in columns] + [sum(v for v in c if v < 0) for c in columns]
        if chart.grouping == "percentStacked":
            lo, hi = (-1.0 if min(values, default=0.0) < 0 else 0.0), 1.0
            lo, hi = axis.low if axis.low is not None else lo, axis.high if axis.high is not None else hi
            hi = hi if hi > lo else lo + 1.0
            return lo, hi, axis.unit or _nice(hi - lo, length, least, lambda unit: hi - lo)
    most, fewest = max(values, default=0.0), min(values, default=0.0)
    reach = most - fewest
    # Office's automatic ends: a twentieth of the values' range is kept free beyond them, and an axis starts at
    # zero unless the values lie close together, far from it.
    lo = fewest - reach / 2 if fewest > 0 and 0 < reach <= most / 6 else min(fewest - 0.05 * reach, 0.0) if fewest < 0 else 0.0
    hi = most + reach / 2 if most < 0 and 0 < reach <= -fewest / 6 else most + 0.05 * (most - max(min(fewest, 0.0), lo)) if most > 0 else 0.0

    def ends(unit: float) -> tuple:
        bottom = axis.low if axis.low is not None else math.floor(lo / unit + 1e-9) * unit
        top = axis.high if axis.high is not None else math.ceil(hi / unit - 1e-9) * unit
        return bottom, top if top > bottom else bottom + unit

    span = (axis.high if axis.high is not None else hi) - (axis.low if axis.low is not None else lo)
    unit = axis.unit if axis.unit and axis.unit > span / 200 else _nice(
        span, length, least, lambda u: ends(u)[1] - ends(u)[0])
    return (*ends(unit), unit)


def _ticks(lo: float, hi: float, unit: float, log: float, fmt: str) -> list:
    """(value, what it is called) of every major mark."""
    if log:
        first = math.ceil(math.log(lo, log) - 1e-9)
        count = min(math.floor(math.log(hi, log) + 1e-9) - first + 1, 50)
        marks = [log ** (first + k) for k in range(max(count, 0))]
    else:
        marks = [round(lo + unit * k, 12) for k in range(max(1, min(math.floor((hi - lo) / unit + 1e-6), 200)) + 1)]
    return [(v, number(v, fmt)) for v in marks]


def _lines_of(said: str, style: TextStyle, room: float, text) -> list:
    """What `text` measures of each line of a title, broken between words where it is longer than `room`."""
    out = []
    for part in said.split("\n"):
        line = ""
        for word in part.split(" "):
            longer = f"{line} {word}" if line else word
            if line and text(longer, style)[0] > room:
                out.append(text(line, style))
                line = word
            else:
                line = longer
        out.append(text(line, style))
    return out


def _turned(ops: list, turn: float, x: float, y: float) -> list:
    """Operations drawn about the origin, turned counterclockwise and put at (x, y)."""
    c, s = math.cos(math.radians(turn)), math.sin(math.radians(turn))
    return [("X+", c, -s, s, c, x, y), *ops, ("X-",)]


def _title_block(lines: list, turn: float, x: float, y: float) -> list:
    """The lines of an axis' title, centred on (x, y)."""
    down = -sum(m[1] + m[2] for m in lines) / 2
    ops: list = []
    for w, asc, desc, emit in lines:
        ops += emit(-w / 2, down + asc)
        down += asc + desc
    return _turned(ops, turn, x, y)


def _legend_entries(chart: Chart) -> list:
    if chart.kind in ("pie", "doughnut"):
        from .piechart import color_of

        return [Series(name=str(c or ""), color=color_of(chart, chart.series[0], k)) for k, c in enumerate(chart.series[0].cats)] \
            if chart.series else []
    if chart.vary and len(chart.series) == 1 and chart.kind in ("col", "bar") and chart.series[0].cats:  # each point is named
        return [Series(name=str(c or ""), color=_bar_look(chart.series[0], k, ACCENTS[k % len(ACCENTS)])[0]) for k, c in enumerate(chart.series[0].cats)]
    named = [s for s in chart.series if s.name]
    if any(s.trends for s in named):
        from .xychart import trend_name
        named += [Series(name=trend_name(t, s.name), line=t.color, width=t.width, dash=t.dash, kind="line")
                  for s in named if not _heaped(chart, s) for t in s.trends]
    return named


def _heaped(chart: Chart, s: Series) -> bool:
    """Whether a series stands on the ones before it."""
    return chart.grouping in ("stacked", "percentStacked") and ((s.kind or chart.kind) in ("col", "bar", "area") or chart.kind == "line")


def _lined(chart: Chart, s: Series) -> bool:
    """Whether a series is drawn as a line, and shown as one in the legend."""
    return (s.kind or chart.kind) in ("line", "scatter") or chart.kind == "radar" and not chart.filled


def _key(chart: Chart, s: Series, x: float, y: float, line_h: float, size: float) -> list:
    """A legend entry's sample: a square of the series' colour, or its line with the marker."""
    if not _lined(chart, s):
        side = size * 0.6
        return bar_ops(x, y + (line_h - side) / 2, side, side, s.color, s.edge)
    ops: list = []
    long, mid = _key_width(chart, s, size), y + line_h / 2
    color = s.line or s.color or "000000"
    if s.width:
        ops += _stroke([(x, mid), (x + long, mid)], s, color)
    if s.marker != "none":
        ops.append(_marker(s, x + long / 2, mid, color, min(s.marker_size, size * (0.8 if s.width else 0.56))))
    return ops


def _key_width(chart: Chart, s: Series, size: float) -> float:
    if not _lined(chart, s):
        return size * 0.6
    return size * 2.6 if s.width else size * 0.6


def _legend(chart: Chart, entries: list, box: tuple, width: float, height: float, text) -> tuple:
    """Draws the legend into what is left of the chart, `box`; returns its operations and the box without it."""
    left, top, right, bottom = box
    style = chart.legend_style
    size = style.size
    place = chart.legend_at
    level = chart.legend in ("b", "t")
    room = width * place[2] if place else width * LEGEND_SHARE if level else width * 0.45
    items = []
    for s in entries:
        key = _key_width(chart, s, size) + 3.0
        lines = _lines_of(s.name, style, max(room - key - 2.0, size * 3), text)
        items.append((s, key, lines, key + max(m[0] for m in lines)))
    line_h = max(m[1] + m[2] for *_r, lines, _w in items for m in lines)
    gap = size * 1.15
    ops: list = []
    whole = sum(w for *_r, w in items) + gap * (len(items) - 1)
    widest = max(w for *_r, w in items)
    across = 1
    if level or (place and place[2] * width > place[3] * height):
        across = len(items) if whole <= room + 0.5 else max(1, min(len(items), int((room + gap) // (widest + gap))))
    if across == 1:  # one under another, columns and areas that stand on each other are named from the top one down
        spots = [k for k, (s, *_r) in enumerate(items) if _heaped(chart, s) and (s.kind or chart.kind) in ("col", "area")]
        for k, item in zip(spots, [items[k] for k in reversed(spots)], strict=True):
            items[k] = item
    rows = [items[k:k + across] for k in range(0, len(items), across)]
    tall = [line_h * max(len(lines) for _s, _k, lines, _w in row) + (size * 0.35 if len(rows) > 1 else 0.0) for row in rows]
    even = len(rows) > 1
    wide = (widest + gap) * across - gap if even else whole if across > 1 else widest
    if place:
        x0 = width * place[0] + max((width * place[2] - wide) / 2, 0.0)
        y = height * place[1] + max((height * place[3] - sum(tall)) / 2, 0.0)
    elif level:
        x0 = (width - wide) / 2
        y = bottom - sum(tall) if chart.legend == "b" else top
    else:
        x0 = right - wide if chart.legend in ("r", "tr") else left
        y = top if chart.legend == "tr" else (top + bottom - sum(tall)) / 2
    for row, high in zip(rows, tall, strict=True):
        x = x0
        for s, key, lines, w in row:
            ops += _key(chart, s, x, y, line_h, size)
            for k, (_w, asc, _d, emit) in enumerate(lines):
                ops += emit(x + key, y + line_h * k + asc)
            x += (widest if even else w) + gap
        y += high
    if chart.legend == "b":
        bottom -= sum(tall) + 4.0
    elif chart.legend == "t":
        top += sum(tall) + 4.0
    elif chart.legend in ("r", "tr"):
        right -= wide + 8.0
    else:
        left += wide + 8.0
    return ops, (left, top, right, bottom)


def title_room(asked, left: float, right: float, bottom: float, width: float, height: float, text) -> tuple:
    """The titles of the axes, [(title or None, which side: l, r, b)], measured: ([(title, its lines, the room it takes, side)],
    and what is left of the plot area's left, right and bottom)."""
    titles = []
    for title, side in asked:
        if title is None:
            continue
        upright = abs(title.turn) < 45
        lines = _lines_of(title.text, title.style, (width * 0.8 if upright else height * 0.7), text)
        across, down = max(m[0] for m in lines), sum(m[1] + m[2] for m in lines)
        c, s = abs(math.cos(math.radians(title.turn))), abs(math.sin(math.radians(title.turn)))
        box = (across * c + down * s, across * s + down * c)
        titles.append((title, lines, box, side))
        if side == "l":
            left += box[0] + 9.9
        elif side == "r":
            right -= box[0] + 9.9
        elif side == "b":
            bottom -= box[1] + 6.0  # one above the plot area takes its room from the caller's top
    return titles, left, right, bottom


def titles_drawn(titles: list, outer: tuple, area: tuple, below: float, under: float, chart: Chart, width: float, height: float,
                 over: float = 0.0) -> list:
    """The titles beside the plot `area`; `under` and `over`: the height of the labels below and above it, `below`: where the
    chart's own room ends."""
    ops: list = []
    left, top, right, bottom = area
    for title, lines, box, side in titles:
        if title.place:
            x, y = width * title.place[0] + box[0] / 2 + TITLE_INSET, height * title.place[1] + box[1] / 2 + TITLE_INSET
        elif side == "l":
            x, y = outer[0] + box[0] / 2, (top + bottom) / 2
        elif side == "r":
            x, y = outer[1] - box[0] / 2, (top + bottom) / 2
        elif side == "t":
            x, y = (left + right) / 2, top - 7.0 - over - box[1] / 2
        elif chart.plot:
            x, y = (left + right) / 2, bottom + 7.0 + under + box[1] / 2
        else:
            x, y = (left + right) / 2, below - box[1] / 2
        ops += _title_block(lines, title.turn, x, y)
    return ops


def _along(spec, n: int) -> float:
    """Where on the category axis the value axis stands, as a share from its first category (crossBetween between)."""
    if spec == "max":
        return 1.0
    return min(max((spec - 1.0) / n, 0.0), 1.0) if isinstance(spec, float) else 0.0


def _beside(share: float, said: str, turned: bool) -> tuple:
    """Where an axis' labels stand along the axis it crosses, as (share from the left or the bottom, which way from there:
    -1 left or down, 1 right or up). `share`: where the axis itself stands; `turned`: the crossed axis is reversed. low and
    high are that axis' ends (21.2.3.47); next to their own axis, labels stand outside the plot area at its ends, else on the
    side of its lowest value."""
    if said in ("low", "high"):
        share = 1.0 if (said == "high") != turned else 0.0
    way = -1 if share <= 1e-9 else 1 if share >= 1 - 1e-9 else 1 if turned else -1
    return share, way


def _room(at: tuple, thick: float, length: float) -> tuple:
    """What labels `thick` points wide take from a plot area `length` long, as (from its left or bottom, from its right or
    top): as much as stands outside it, the axis moving in with what is taken."""
    share, way = at
    inside = share if way < 0 else 1.0 - share
    taken = max(thick - inside * length, 0.0) / (1.0 - inside) if inside < 1 - 1e-9 else 0.0
    return (taken, 0.0) if way < 0 else (0.0, taken)


def draw(chart: Chart, width: float, height: float, text) -> list:
    """Drawing operations for a chart in a box of width by height points (origin at its top left).
    `text(string, style)` measures a string: it returns (width, ascent, descent, emit), where
    emit(x, baseline) gives the text's operations."""
    ops: list = []
    if chart.fill:
        ops.append(("R", 0.0, 0.0, width, height, chart.fill))
    if chart.frame:
        rgb, w = chart.frame
        for x1, y1, x2, y2 in ((0, 0, width, 0), (0, height, width, height), (0, 0, 0, height), (width, 0, width, height)):
            ops.append(("L", x1, y1, x2, y2, w, rgb))
    pad = 6.0
    top, left, right, bottom = pad, pad, width - pad, height - pad - 1.0
    if chart.title:
        lines = _lines_of(chart.title, chart.title_style, width * LEGEND_SHARE, text)
        top += 2.0
        for w, asc, desc, emit in lines:
            ops += emit((width - w) / 2, top + asc)
            top += asc + desc
        top += 11.0
    entries = _legend_entries(chart)
    if chart.legend and entries:
        drawn, (left, top, right, bottom) = _legend(chart, entries, (left, top, right, bottom), width, height, text)
        ops += drawn
    if chart.kind in ("pie", "doughnut"):
        if chart.plot:
            x, y, w, h, _inner = chart.plot
            left, top, right, bottom = width * x, height * y, width * (x + w), height * (y + h)
        from . import piechart

        ops += piechart.draw(chart, (left, top, right, bottom), (width, height), text)
        return ops
    if not chart.series:
        return ops
    if chart.kind in ("scatter", "bubble", "radar"):
        from . import xychart
        if chart.kind != "radar":
            return ops + xychart.draw(chart, (left, top, right, bottom), width, height, text)
        if chart.plot:
            x, y, w, h, _inner = chart.plot
            left, top, right, bottom = width * x, height * y, width * (x + w), height * (y + h)
        return ops + xychart.wheel(chart, (left, top, right, bottom), text)
    below = bottom
    cats = max(chart.series, key=lambda s: len(s.cats)).cats or [str(k + 1) for k in range(max(len(s.vals) for s in chart.series))]
    n = max(len(cats), max(len(s.vals) for s in chart.series), 1)
    horizontal = chart.kind == "bar"
    vstyle, cstyle = chart.axis_style, chart.cat_style
    names = [str(c) if c is not None else "" for c in cats[:n]] if chart.cat_axis and chart.cat_labels_at != "none" else []
    label_room = max((s.label_style.size * 1.3 for s in chart.series if s.labels), default=0.0)
    second = chart.second if not horizontal else None
    inner = chart.plot is not None and chart.plot[4]
    outer = (left, right)
    primary = [s for s in chart.series if not s.second]

    def share_of(length: float) -> float:  # where the category axis stands along the value axis, from the left or the bottom
        from .xychart import _crossing
        lo, hi, _unit = scale(chart, length, primary)
        v = _crossing(chart.cat_cross, lo, hi, chart.log)
        f = math.log(v / lo) / math.log(hi / lo) if chart.log else (v - lo) / (hi - lo)
        return 1.0 - f if chart.val_reverse else f

    # the value axis stands at a category: its share of the category axis from the left, or in a chart of bars from the bottom
    val_share = _along(chart.val_cross, n)
    if chart.cat_reverse:  # the first category stands at the left, or in a chart of bars at the bottom, unless turned
        val_share = 1.0 - val_share
    val_at = _beside(val_share, chart.val_labels_at, chart.cat_reverse)
    val_tick = _beside(val_share, "nextTo", chart.cat_reverse)[1]
    far_share = far_at = far_tick = None
    if second:
        far_turned = chart.cat_reverse if second.far_reverse is None else second.far_reverse
        far_share = _along(second.cross, n)
        far_share = 1.0 - far_share if far_turned else far_share
        far_at = _beside(far_share, second.labels, far_turned)
        far_tick = _beside(far_share, "nextTo", far_turned)[1]
    cat_at = _beside(share_of(right - left if horizontal else bottom - top),
                     "nextTo" if chart.cat_labels_at == "none" else chart.cat_labels_at, chart.val_reverse)
    val_outside = val_at[1] > 0 and val_at[0] >= 1 - 1e-9  # beyond the right of the plot area, or above it
    cat_outside = cat_at[1] > 0 and cat_at[0] >= 1 - 1e-9
    titles, left, right, bottom = title_room((
        (chart.cat_title, ("r" if cat_outside else "l") if horizontal else ("t" if cat_outside else "b")),
        (chart.val_title, ("t" if val_outside else "b") if horizontal else ("r" if val_outside else "l")),
        (second.title if second else None, "l" if far_at and far_at[1] < 0 and far_at[0] <= 1e-9 else "r")),
        left, right, bottom, width, height, text)
    top += sum(box[1] + 6.0 for _title, _lines, box, side in titles if side == "t")
    if chart.plot:
        x, y, w, h, _inner = chart.plot
        left, top, right, bottom = width * x, height * y, width * (x + w), height * (y + h)
    turned = chart.cat_turn if not horizontal else 0.0
    slope = (abs(math.sin(math.radians(turned))), abs(math.cos(math.radians(turned))))
    tick_h = sum(text("0", vstyle)[1:3])
    fmt = chart.val_fmt if chart.grouping != "percentStacked" else "0%"
    cat_labels: list = []  # what is measured of each line of each category's name
    if horizontal:
        if not inner:
            if not chart.plot:
                right = min(right, width - BAR_RIGHT) - label_room * 2
                top = max(top, PLOT_TOP)
            if chart.val_axis and chart.val_labels_at != "none":
                under_it, over_it = _room(val_at, tick_h + 4.0, bottom - top)
                bottom -= under_it
                top += over_it
        cat_at = _beside(share_of(right - left), "nextTo" if chart.cat_labels_at == "none" else chart.cat_labels_at, chart.val_reverse)
        limit = width * 0.45
        if inner:  # the names stand beside the axis, wherever it is
            stands = left + (right - left) * cat_at[0]
            limit = (stands if cat_at[1] < 0 else width - stands) - NAME_GAP
        tall = (bottom - top) / n
        for name in names:
            lines = _lines_of(name, cstyle, max(limit, 20.0), text)
            fits = sum(m[1] + m[2] for m in lines) <= max(tall * 1.4, 1.0)
            cat_labels.append(lines if fits else [text(name, cstyle)])
        if not inner:
            before, after = _room(cat_at, max((m[0] for lines in cat_labels for m in lines), default=0.0) + NAME_GAP, right - left)
            left += before
            right -= after
        lo, hi, unit = scale(chart, right - left, primary)
        ticks = _ticks(lo, hi, unit, chart.log, fmt)
        labels = [text(t, vstyle) for _v, t in ticks] if chart.val_axis and chart.val_labels_at != "none" else []
        ticks2, labels2 = [], []
    else:
        if not inner:
            line_h = sum(text("0", cstyle)[1:3])
            guess = max((right - left - 4 * vstyle.size) / n, 1.0)
            cat_labels = [[text(name, cstyle)] for name in names]
            broken = [_lines_of(name, cstyle, guess, text) for name in names] if not turned and not chart.label_step else []
            if max((m[0] for lines in cat_labels for m in lines), default=0.0) > guess and broken and all(
                    len(lines) <= 4 and max(m[0] for m in lines) <= guess for lines in broken):
                cat_labels = broken
            deep = max((len(lines) for lines in cat_labels), default=0) * line_h
            if turned:
                deep = max((lines[0][0] * slope[0] + (lines[0][1] + lines[0][2]) * slope[1] for lines in cat_labels), default=0.0)
            if not chart.plot:
                top = max(top, PLOT_TOP)
            cat_at = _beside(share_of(max(bottom - top - deep - 6.0, 1.0)),
                             "nextTo" if chart.cat_labels_at == "none" else chart.cat_labels_at, chart.val_reverse)
            under_it, over_it = _room(cat_at, deep + 6.0, bottom - top)
            bottom -= under_it
            top += over_it
        else:
            each = (right - left) / n
            for name in names:
                lines = _lines_of(name, cstyle, max(each, 1.0), text)
                fits = max(m[0] for m in lines) <= each and len(lines) <= 4 and not turned
                cat_labels.append(lines if fits else [text(name, cstyle)])
        cat_at = _beside(share_of(bottom - top), "nextTo" if chart.cat_labels_at == "none" else chart.cat_labels_at, chart.val_reverse)
        lo, hi, unit = scale(chart, bottom - top, primary)
        ticks = _ticks(lo, hi, unit, chart.log, fmt)
        labels = [text(t, vstyle) for _v, t in ticks] if chart.val_axis and chart.val_labels_at != "none" else []
        ticks2, labels2 = [], []
        if second:
            lo2, hi2, unit2 = scale(chart, bottom - top, [s for s in chart.series if s.second], second)
            ticks2 = _ticks(lo2, hi2, unit2, second.log, second.fmt)
            labels2 = [text(t, second.style) for _v, t in ticks2] if second.shown and second.labels != "none" else []
        if not inner:
            before, after = _room(val_at, max((m[0] for m in labels), default=0.0) + LABEL_GAP, right - left)
            if labels2:
                more = _room(far_at, max(m[0] for m in labels2) + LABEL_GAP, right - left)
                before, after = max(before, more[0]), max(after, more[1])
            left += before
            if after:
                right -= after
            elif not chart.plot:
                right = min(right, width - PLOT_RIGHT)
    if right - left < 10 or bottom - top < 10:
        return ops

    under = max((sum(m[1] + m[2] for m in lines) for lines in cat_labels), default=0.0) if not horizontal else tick_h
    beyond = val_at if horizontal else cat_at  # the labels below or above the plot area
    deep = under
    under = max(deep - beyond[0] * (bottom - top), 0.0) if beyond[1] < 0 else 0.0
    over = max(deep - (1.0 - beyond[0]) * (bottom - top), 0.0) if beyond[1] > 0 else 0.0
    ops += titles_drawn(titles, outer, (left, top, right, bottom), below, under, chart, width, height, over)

    def on(low: float, high: float, log: float, turned_over: bool, kept: bool = True):
        def at(v: float) -> float:  # kept: a value beyond the axis stands at its end
            v = min(max(v, low), high) if kept else max(v, low * 1e-9) if log else v
            f = math.log(v / low) / math.log(high / low) if log else (v - low) / (high - low)
            f = 1.0 - f if turned_over else f
            return left + f * (right - left) if horizontal else bottom - f * (bottom - top)
        return at

    at = on(lo, hi, chart.log, chart.val_reverse)
    at2 = on(lo2, hi2, second.log, second.reverse) if second else at
    # where a value would stand, for lines, areas, error bars and trendlines: they are cut off at the edge, not bent along it
    past = on(lo, hi, chart.log, chart.val_reverse, False)
    past2 = on(lo2, hi2, second.log, second.reverse, False) if second else past
    if chart.fine:
        marks = [v * k for v, _t in ticks for k in range(2, math.ceil(chart.log))] if chart.log else \
            [v + unit * k / 5 for v, _t in ticks for k in range(1, 5)]
        for v in marks[:1000]:
            if v < hi:
                p = at(v)
                ops.append(("L", p, top, p, bottom, 0.5, chart.fine) if horizontal else ("L", left, p, right, p, 0.5, chart.fine))
    # the value axis' own place, and its labels'
    wall = bottom - val_share * (bottom - top) if horizontal else left + val_share * (right - left)
    beside = bottom - val_at[0] * (bottom - top) if horizontal else left + val_at[0] * (right - left)
    said: list = []  # the axes' words: drawn last, over columns and areas that reach under them
    for (v, _t), m in zip(ticks, labels or [None] * len(ticks), strict=False):
        p = at(v)
        if chart.gridlines:
            ops.append(("L", p, top, p, bottom, 0.75, chart.grid) if horizontal else ("L", left, p, right, p, 0.75, chart.grid))
        if chart.val_ticks and chart.val_axis:
            ops.append(("L", p, wall, p, wall - 3.5 * val_tick, 0.75, chart.val_line) if horizontal
                       else ("L", min(wall, wall + 3.5 * val_tick), p, max(wall, wall + 3.5 * val_tick), p, 0.75, chart.val_line))
        if m is not None:
            w, asc, desc, emit = m
            if horizontal:
                said += emit(p - w / 2, beside + 4.0 + asc if val_at[1] < 0 else beside - 4.0 - desc)
            else:
                said += emit(beside - LABEL_GAP - w if val_at[1] < 0 else beside + LABEL_GAP, p + (asc - desc) / 2)
    if second:
        far_wall, far_side = left + far_share * (right - left), left + far_at[0] * (right - left)
        for (v, _t), (w, asc, desc, emit) in zip(ticks2, labels2, strict=False):
            said += emit(far_side + LABEL_GAP if far_at[1] > 0 else far_side - LABEL_GAP - w, at2(v) + (asc - desc) / 2)
            if second.ticks:
                ops.append(("L", far_wall, at2(v), far_wall + 3.5 * far_tick, at2(v), 0.75, second.line))
    if chart.val_line and chart.val_axis:
        ops.append(("L", left, wall, right, wall, 0.75, chart.val_line) if horizontal
                   else ("L", wall, top, wall, bottom, 0.75, chart.val_line))
    if labels2 and second.line:
        ops.append(("L", far_wall, top, far_wall, bottom, 0.75, second.line))
    from .xychart import _crossing
    foot = _crossing(chart.cat_cross, lo, hi, chart.log)  # where the category axis stands, and columns and areas start
    zero = at(foot)
    cat_tick = _beside((bottom - zero) / (bottom - top), "nextTo", chart.val_reverse)[1]
    if chart.cat_line and chart.cat_axis:
        ops.append(("L", zero, top, zero, bottom, 0.75, chart.cat_line) if horizontal
                   else ("L", left, zero, right, zero, 0.75, chart.cat_line))
    slot = ((bottom - top) if horizontal else (right - left)) / n
    step = chart.label_step
    if not step and not horizontal:  # Office names every second, third ... category when all of them don't fit
        across = [max(m[0] for m in lines) if not turned else lines[0][1] + lines[0][2] for lines in cat_labels]
        step = math.ceil((max(across, default=0.0) + 1.0) / slot)
        if any(len(lines) > 1 for lines in cat_labels):
            step = 1
    for k, lines in enumerate(cat_labels):
        mid = (top if horizontal else left) + slot * (_place(chart, k, n, horizontal) + 0.5)
        if chart.cat_ticks and not horizontal:
            ops.append(("L", mid - slot / 2, zero, mid - slot / 2, zero - 3.5 * cat_tick, 0.75, chart.cat_line))
        if step > 1 and k % step:
            continue
        way = cat_at[1]  # which side of where they stand the names are
        stands = left + cat_at[0] * (right - left) if horizontal else bottom - cat_at[0] * (bottom - top)
        if turned:  # a label that climbs ends at its mark, one that falls starts there; above the plot area it is the other way
            w, asc, desc, emit = lines[0]
            said += _turned(emit(-w if (turned > 0) == (way < 0) else 0.0, (asc - desc) / 2), turned, mid,
                           stands - way * (6.0 + (asc + desc) / 2 * slope[1]))
            continue
        high = sum(m[1] + m[2] for m in lines)
        down = mid - high / 2 if horizontal else stands + 6.0 if way < 0 else stands - 6.0 - high
        widest = max(m[0] for m in lines)
        for w, asc, desc, emit in lines:
            if horizontal:
                said += emit(stands - NAME_GAP - (widest + w) / 2 if way < 0 else stands + NAME_GAP + (widest - w) / 2, down + asc)
            else:
                said += emit(mid - w / 2, down + asc)
            down += asc + desc
    labels = []
    for kind, second_one in itertools.product(("area", "col", "bar", "line"), (False, True)):  # the order Office stacks them in
        series = [s for s in chart.series if (s.kind or chart.kind) == kind and s.second == second_one]
        if not series:
            continue
        where, beyond_it = (at2, past2) if second_one else (at, past)
        stands_on = 0.0 if second_one else foot
        reverse = second.reverse if second_one and second else chart.val_reverse
        pieces: list = []  # of columns and bars: where each series' pieces stand
        if kind in ("col", "bar"):
            ops += _bars(chart, series, n, slot, horizontal, where, left, top, text, labels, pieces, stands_on, reverse)
        else:
            if chart.span and kind == "line" and second_one == chart.span_second:  # in front of the columns, behind its lines
                ops += _spans(chart, series, n, slot, where, left)
            ops += _lines(chart, series, n, slot, beyond_it, left, text, (width, height), kind, labels, (left, top, right, bottom), stands_on)
        if any(s.trends or s.errors for s in series):
            ops += _additions(chart, series, pieces, slot, horizontal, beyond_it, (left, top, right, bottom), text, labels)
    return ops + said + labels


def _stroke(points: list, s: Series, color: str, box: tuple = (-1e9, -1e9, 1e9, 1e9)) -> list:
    """A series' line through points, only where it lies in the box."""
    from .xychart import stroke
    return stroke(points, box, s.width, color, s.dash)


def _spans(chart: Chart, series: list, n: int, slot: float, at, left: float) -> list:
    """The high-low lines of the lines that count on one value axis (21.2.2.80)."""
    ops: list = []
    for k in range(n):
        here = [at(s.vals[k]) for s in series if k < len(s.vals) and s.vals[k] is not None]
        if len(here) > 1:
            x = left + slot * (_place(chart, k, n, False) + 0.5)
            ops.append(("L", x, min(here), x, max(here), chart.span[1], chart.span[0]))
    return ops


def _additions(chart: Chart, series: list, pieces: list, slot: float, horizontal: bool, at, box: tuple, text, labels: list) -> list:
    """The trendlines and error bars of columns, bars, lines and areas. `pieces`: what _bars found of each series of columns or
    bars, per category (the middle of its piece across the category axis, the value it stands on, what its own value was
    multiplied by); empty for lines and areas. `at` does not stop at the plot area's edges: what goes past them is cut off."""
    from . import xychart
    left, top, right, bottom = box
    ops: list = []

    def category(a: float) -> float:  # the middle of category number a (1, 2 ...)
        first, last = (top, bottom) if horizontal else (left, right)
        return first + slot * (a - 0.5) if horizontal == chart.cat_reverse else last - slot * (a - 0.5)

    def spot(a: float, b: float) -> tuple:
        return (at(b), category(a)) if horizontal else (category(a), at(b))

    for j, s in enumerate(series):
        heaped = _heaped(chart, s)
        points = [(k + 1.0, v) if v is not None else (None, None) for k, v in enumerate(s.vals)]
        if heaped and not pieces:
            if s.errors:
                chart.unsupported.append("error bars of heaped lines and areas")
            continue  # Office has no trendlines of heaped series
        for bars in s.errors:
            def place(a: float, b: float, j=j, spread=bars.kind == "stdDev") -> tuple:
                number_, v = (b, a) if horizontal else (a, b)
                if not pieces:
                    return spot(number_, v)
                middle, base, share = pieces[j][round(number_) - 1]
                end = at((0.0 if spread else base) + v * share)  # a spread stands round the mean, not on the piece
                return (end, middle) if horizontal else (middle, end)
            # they run along the value axis, which lies level in a chart of bars
            ops += xychart.error_ops(replace(bars, across=horizontal), place, [(b, a) for a, b in points] if horizontal else points, box)
        if not heaped:
            ops += xychart.trends(s, points, spot, box, text, labels)
    return ops


def _label(s: Series, k: int, text):
    found = {"name": s.name, "x": str(s.cats[k]) if k < len(s.cats) and s.cats[k] is not None else str(k + 1), "y": number(s.vals[k], s.label_fmt or s.fmt)}
    return text(s.between.join(found[key] for key in s.says or ("y",) if found.get(key)), s.label_style)


def _place(chart, k: int, n: int, horizontal: bool) -> int:
    """The slot of category k from the top (bars) or the left (columns): a horizontal bar chart puts its first
    category at the bottom, unless its category axis is reversed."""
    return k if horizontal == chart.cat_reverse else n - 1 - k


def _bars(chart, series, n, slot, horizontal, at, left, top, text, labels: list, pieces: list, foot: float, reverse: bool) -> list:
    ops: list = []
    stacked = chart.grouping in ("stacked", "percentStacked")
    count = 1 if stacked else len(series)
    overlap = max(min(chart.overlap, 100.0), -100.0) / 100.0
    gap = max(min(chart.gap, 500.0), 0.0) / 100.0
    bar = slot / (count - (count - 1) * overlap + gap)
    pieces += [[None] * n for _s in series]
    for k in range(n):
        start = (top if horizontal else left) + slot * _place(chart, k, n, horizontal) + bar * gap / 2
        pos_base = neg_base = 0.0
        total = sum(abs(s.vals[k]) for s in series if k < len(s.vals) and s.vals[k] is not None) or 1.0
        for j, s in enumerate(series):
            v = s.vals[k] if k < len(s.vals) else None
            if v is None:
                continue
            shown = v / total if chart.grouping == "percentStacked" else v
            if stacked:
                base = pos_base if shown >= 0 else neg_base
                a, b = at(base), at(base + shown)
                if shown >= 0:
                    pos_base += shown
                else:
                    neg_base += shown
                offset = start
            else:
                a, b = at(foot), at(shown)
                nth = j if horizontal == chart.cat_reverse else count - 1 - j  # in the axis' own direction, as the categories
                offset = start + nth * bar * (1 - overlap)
            pieces[j][k] = (offset + bar / 2, base if stacked else 0.0, 1.0 / total if chart.grouping == "percentStacked" else 1.0)
            if stacked and a == b:
                continue
            color, edge = _bar_look(s, k, ACCENTS[k % len(ACCENTS)] if chart.vary and len(series) == 1 else s.color)
            if horizontal:
                ops += bar_ops(min(a, b), offset, abs(b - a), bar, color, edge)
            else:
                ops += bar_ops(offset, min(a, b), bar, abs(b - a), color, edge)
            if s.labels and str(k) not in s.no_label:
                w, asc, desc, emit = _label(s, k, text)
                inside = s.label_pos in ("ctr", "inEnd", "inBase") or stacked
                grows = (v >= foot) != reverse  # to the right or upwards
                if horizontal:
                    x = (a + b) / 2 - w / 2 if inside else (b + 3.0 if grows else b - 3.0 - w)
                    labels += emit(x, offset + bar / 2 + (asc - desc) / 2)
                else:
                    y = (a + b) / 2 + (asc - desc) / 2 if inside else (b - 4.2 - desc if grows else b + 4.2 + asc)
                    labels += emit(offset + bar / 2 - w / 2, y)
    return ops


def _arms(angles: tuple, r: float) -> tuple:
    """The outline of a marker made of strokes from its middle, evenly spread."""
    half = max(r * 0.14, 0.35)
    out = []
    between = math.pi / len(angles)
    for a in map(math.radians, angles):
        c, s = math.cos(a), math.sin(a)
        out += [(r * c + half * s, r * s - half * c), (r * c - half * s, r * s + half * c)]
        notch = half / math.sin(between)
        out.append((notch * math.cos(a + between), notch * math.sin(a + between)))
    return tuple(out)


def _marker(s: Series, x: float, y: float, color: str, size: float) -> tuple:
    r = size / 2
    shape = {"square": ((-r, -r), (r, -r), (r, r), (-r, r)), "diamond": ((0, -r), (r, 0), (0, r), (-r, 0)),
             "triangle": ((0, -r), (r, r), (-r, r)), "dash": ((-r, -r / 4), (r, -r / 4), (r, r / 4), (-r, r / 4)),
             "dot": ((-r / 2, -r / 4), (r / 2, -r / 4), (r / 2, r / 4), (-r / 2, r / 4))}.get(s.marker)
    if s.marker in ("x", "plus", "star"):
        shape = _arms({"x": (45, 135, 225, 315), "plus": (0, 90, 180, 270), "star": (30, 90, 150, 210, 270, 330)}[s.marker], r)
    ring = list(shape) if shape else [(r * math.cos(math.pi * t / 12), r * math.sin(math.pi * t / 12)) for t in range(24)]
    fill = s.marker_color or color
    return ("P", x, y, ring, fill, (s.marker_line or None) if s.marker_line is not None else fill, 0.75 if s.marker_line else 0.5)


def _cut(ring: list, top: float, bottom: float) -> list:
    """What of a closed outline lies between `top` and `bottom`, its crossings of them worked out."""
    for edge, way in ((top, 1.0), (bottom, -1.0)):
        out: list = []
        for p, q in zip(ring, ring[1:] + ring[:1], strict=True):
            here, there = (p[1] - edge) * way, (q[1] - edge) * way
            if here >= -1e-9:
                out.append(p)
            if here * there < 0 and abs(here) > 1e-9 and abs(there) > 1e-9:
                out.append((p[0] + (q[0] - p[0]) * here / (here - there), edge))
        ring = out
    return ring


def _lines(chart, series, n, slot, at, left, text, size, kind, labels: list, box: tuple, foot: float) -> list:
    """The series of lines or areas of one value axis; `at` does not stop at the plot area's edges (`box`), so lines and
    areas are cut where they cross them, and a point outside has no marker and no label."""
    from .xychart import smoothed
    ops: list = []
    top, bottom = box[1], box[3]
    wider = (box[0] - 1e-6, top - 1e-6, box[2] + 1e-6, bottom + 1e-6)

    def seen(p) -> bool:
        return p is not None and top - 0.5 <= p[1] <= bottom + 0.5
    stacked = chart.grouping in ("stacked", "percentStacked") and (kind == "area" or chart.kind == "line")
    base = [0.0] * n
    plotted: list = []  # each series' points
    for j, s in enumerate(series):
        points = []
        floors = list(base)
        for k in range(n):
            v = s.vals[k] if k < len(s.vals) else None
            if v is None:
                points.append(None)
                continue
            if stacked and chart.grouping == "percentStacked":
                total = sum(abs(t.vals[k]) for t in series if k < len(t.vals) and t.vals[k] is not None) or 1.0
                v = v / total
            shown = base[k] + v if stacked else v
            if stacked:
                base[k] = shown
            points.append((left + slot * (_place(chart, k, n, False) + 0.5), at(shown), s.vals[k]))
        plotted.append(points)
        color = s.line or s.color or ACCENTS[j % len(ACCENTS)]
        if kind == "area":
            run = [(k, p) for k, p in enumerate(points) if p is not None]
            if len(run) > 1:  # down to the area below it, or to the axis
                under = [(p[0], at(floors[k] if stacked else foot)) for k, p in reversed(run)]
                ring = _cut([(p[0], p[1]) for _k, p in run] + under, top, bottom)
                if len(ring) > 2:
                    ops.append(("P", 0.0, 0.0, ring, s.color or None, None, 0.0))
        else:
            if s.smooth and s.width:
                from .xychart import smoothed
                for there, run in itertools.groupby(points, key=lambda p: p is not None):
                    if there:
                        ops += _stroke(smoothed([p[:2] for p in run]), s, color, wider)
            else:
                for run, look in stretches(points, s, color):
                    ops += _stroke([p[:2] for p in run], look, look.line, wider)
            ops += _marks(s, [p if p is not None and seen(p) else None for p in points], color)
        if s.labels:
            for k, p in enumerate(points):
                if p is None or (kind == "line" and not seen(p)) or str(k) in s.no_label:
                    continue
                w, asc, desc, emit = _label(s, k, text)
                pos, dx, dy = s.label_at.get(str(k), (s.label_pos, 0.0, 0.0))
                x, y = p[0] - w / 2 + dx * size[0], p[1] + dy * size[1]
                if pos in ("r", ""):
                    labels += emit(x + w / 2 + 4.0, y + (asc - desc) / 2)
                elif pos == "b":
                    labels += emit(x, y + 4.0 + asc)
                elif pos == "l":
                    labels += emit(x - w / 2 - 4.0, y + (asc - desc) / 2)
                elif pos == "ctr":
                    labels += emit(x, y + (asc - desc) / 2)
                else:
                    labels += emit(x, y - 6.5 - desc)
    if chart.updown and kind == "line" and len(series) > 1 and series[0].second == chart.updown.second:
        ops[:0] = _joined(chart.updown, plotted[0], plotted[-1], slot, top, bottom)  # behind the lines, in front of what is drawn already
    return ops


def stretches(points: list, s: Series, color: str) -> list:
    """[(points, their line's look)] of a line: whole between its gaps, unless a point says how the line to it is drawn."""
    out: list = []
    usual = (color, s.width, s.dash)
    for k in range(1, len(points)):
        if points[k - 1] is None or points[k] is None:
            continue
        own = s.points.get(k)
        look = own.line if own is not None and own.line is not None else usual
        if not look[1]:
            continue
        if out and out[-1][2] == k - 1 and out[-1][1] == look:
            out[-1][0].append(points[k])
            out[-1][2] = k
        else:
            out.append([[points[k - 1], points[k]], look, k])
    return [(run, Series(line=look[0], width=look[1], dash=look[2])) for run, look, _k in out]


def _joined(updown: UpDown, first: list, last: list, slot: float, top: float, bottom: float) -> list:
    """The up and down bars between the points of two lines, ending at the plot area's edges."""
    ops: list = []
    half = slot / (1 + updown.gap / 100) / 2
    for a, b in zip(first, last, strict=True):
        if a is None or b is None or max(a[1], b[1]) < top - 1e-6 or min(a[1], b[1]) > bottom + 1e-6:
            continue
        fill, line, width = updown.down if b[2] < a[2] else updown.up
        if b[2] == a[2]:
            fill = None  # no height: its outline alone
        one, two = (min(max(p[1], top), bottom) for p in (a, b))
        ring = [(a[0] - half, one), (a[0] + half, one), (a[0] + half, two), (a[0] - half, two)]
        ops.append(("P", 0.0, 0.0, ring, fill, line, width))
    return ops
