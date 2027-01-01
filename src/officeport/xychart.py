"""Charts whose points have a place of their own (scatter, bubble) or stand round a wheel (radar), and what may be drawn on a
line, scatter, column or bar chart besides its values: smoothed lines, trendlines and error bars (ECMA-376 Part 1, 21.2)."""

from __future__ import annotations

import itertools
import math
from dataclasses import dataclass

from . import chart as charts

STEPS = 12  # straight pieces of one smoothed stretch between two points
DASHES = {"sysDot": (1.0, 1.0), "dot": (1.0, 3.0), "sysDash": (3.0, 1.0), "dash": (4.0, 3.0), "lgDash": (8.0, 3.0),
          "dashDot": (4.0, 3.0, 1.0, 3.0), "sysDashDot": (3.0, 1.0, 1.0, 1.0), "lgDashDot": (8.0, 3.0, 1.0, 3.0),
          "lgDashDotDot": (8.0, 3.0, 1.0, 3.0, 1.0, 3.0), "sysDashDotDot": (3.0, 1.0, 1.0, 1.0, 1.0, 1.0)}
BUBBLE = 0.25  # the widest bubble's diameter, as a share of the plot area's shorter side


@dataclass
class Trend:
    kind: str = "linear"  # linear, exp, log, power, poly, movingAvg
    order: int = 2
    period: int = 2
    forward: float = 0.0
    backward: float = 0.0
    intercept: float | None = None
    equation: bool = False
    fit: bool = False  # whether R squared is said
    name: str = ""
    color: str = "000000"
    width: float = 0.75
    dash: tuple = ()


@dataclass
class ErrorBars:
    across: bool = False  # along the horizontal axis
    plus: bool = True
    minus: bool = True
    kind: str = "fixedVal"  # fixedVal, percentage, stdDev, stdErr, cust
    value: float = 0.0
    more: tuple = ()  # each point's own, for "cust"
    less: tuple = ()
    ends: bool = True
    color: str = "000000"
    width: float = 0.75


# --- lines

def smoothed(points: list) -> list:
    """The points of a smoothed line through `points`: Bezier curves whose handles point along the chord between a point's
    neighbours, a sixth of it long, and never longer than half the stretch they belong to."""
    if len(points) < 3:
        return points
    out = [points[0]]
    for i, (p, q) in enumerate(itertools.pairwise(points)):
        before, after = points[max(i - 1, 0)], points[min(i + 2, len(points) - 1)]
        half = math.dist(p, q) / 2

        def handle(a, b, half=half):
            long = math.dist(a, b) / 6
            k = min(1.0, half / long) / 6 if long else 0.0
            return (b[0] - a[0]) * k, (b[1] - a[1]) * k
        (ax, ay), (bx, by) = handle(before, q), handle(p, after)
        c, d = (p[0] + ax, p[1] + ay), (q[0] - bx, q[1] - by)
        for t in (k / STEPS for k in range(1, STEPS + 1)):
            u = 1 - t
            out.append(tuple(u * u * u * p[k] + 3 * u * u * t * c[k] + 3 * u * t * t * d[k] + t * t * t * q[k] for k in (0, 1)))
    return out


def clipped(p: tuple, q: tuple, box: tuple) -> tuple | None:
    """The part of a stretch that lies in (left, top, right, bottom)."""
    first, last = 0.0, 1.0
    dx, dy = q[0] - p[0], q[1] - p[1]
    for way, room in ((-dx, p[0] - box[0]), (dx, box[2] - p[0]), (-dy, p[1] - box[1]), (dy, box[3] - p[1])):
        if way == 0:
            if room < -1e-9:
                return None
            continue
        t = room / way
        if way < 0:
            first = max(first, t)
        else:
            last = min(last, t)
    if first > last:
        return None
    return p[0] + dx * first, p[1] + dy * first, p[0] + dx * last, p[1] + dy * last


def stroke(points: list, box: tuple, width: float, color: str, dash: tuple = ()) -> list:
    """A line through points, only where it lies in the box."""
    ops = []
    left_over, k = (dash[0] * width if dash else 0.0), 0
    for p, q in itertools.pairwise(points):
        inside = clipped(p, q, box)
        if inside is None:
            continue
        x1, y1, x2, y2 = inside
        long = math.hypot(x2 - x1, y2 - y1)
        if not dash or long == 0 or long / width > 4000:
            ops.append(("L", x1, y1, x2, y2, width, color))
            continue
        at = 0.0
        while at < long - 1e-9:
            to = min(at + left_over, long)
            if k % 2 == 0:
                ops.append(("L", x1 + (x2 - x1) * at / long, y1 + (y2 - y1) * at / long, x1 + (x2 - x1) * to / long, y1 + (y2 - y1) * to / long, width, color))
            left_over -= to - at
            if left_over <= 1e-9:
                k += 1
                left_over = dash[k % len(dash)] * width
            at = to
    return ops


# --- trendlines

def _solve(rows: list) -> list | None:
    """The unknowns of linear equations [(coefficients, right side)], by elimination; None when they have no one answer."""
    m = [[*map(float, row), float(right)] for row, right in rows]
    n = len(m)
    for i in range(n):
        best = max(range(i, n), key=lambda r: abs(m[r][i]))
        if abs(m[best][i]) < 1e-12 * max(1.0, max(map(abs, m[best]))):
            return None
        m[i], m[best] = m[best], m[i]
        for r in range(n):
            if r != i:
                f = m[r][i] / m[i][i]
                m[r] = [a - f * b for a, b in zip(m[r], m[i], strict=True)]
    return [m[i][n] / m[i][i] for i in range(n)]


def _said(v: float) -> str:
    """A number as a trendline's label says it: five digits, four decimals at most."""
    digits = max(0, min(4, 4 - math.floor(math.log10(abs(v))))) if v else 0
    if v and (abs(v) >= 1e5 or abs(v) < 1e-4):
        return f"{v:.4g}".replace("e-0", "E-0").replace("e+0", "E+0").replace("e", "E")
    out = f"{v:.{digits}f}"
    return out.rstrip("0").rstrip(".") if "." in out else out


def fitted(trend: Trend, points: list) -> tuple | None:
    """(the function drawn, what its label says) of a trendline through (x, y) points; None when there is none."""
    logx, logy = trend.kind in ("log", "power"), trend.kind in ("exp", "power")
    points = [(math.log(x) if logx else x, math.log(y) if logy else y) for x, y in points if not (logx and x <= 0 or logy and y <= 0)]
    if len(points) < 2:
        return None
    degree = min(max(trend.order, 2), 6) if trend.kind == "poly" else 1
    if len({x for x, _y in points}) <= degree:
        return None
    fixed = trend.intercept if trend.kind in ("linear", "poly", "exp") else None
    if fixed is not None and logy:
        fixed = math.log(fixed) if fixed > 0 else None
    mid = 0.0 if fixed is not None else sum(x for x, _y in points) / len(points)
    wide = max(abs(x - mid) for x, _y in points) or 1.0
    powers = range(0 if fixed is None else 1, degree + 1)
    data = [((x - mid) / wide, y - (fixed or 0.0)) for x, y in points]
    found = _solve([([sum(u ** (a + b) for u, _y in data) for b in powers], sum(y * u ** a for u, y in data)) for a in powers])
    if found is None:
        return None
    scaled = [fixed, *found] if fixed is not None else found
    # as powers of x itself, for the label
    own = [0.0] * (degree + 1)
    for p, c in enumerate(scaled):
        for q in range(p + 1):
            own[q] += c / wide ** p * math.comb(p, q) * (-mid) ** (p - q)
    far = max(abs(x) for x, _y in points)
    weights = [abs(c) * far ** p for p, c in enumerate(own)]
    own = [c if weight > 1e-10 * max(weights) else 0.0 for c, weight in zip(own, weights, strict=True)]  # not what rounding left

    def value(x: float) -> float:
        if logx:
            if x <= 0:
                return math.nan
            x = math.log(x)
        u = (x - mid) / wide
        y = sum(c * u ** p for p, c in enumerate(scaled))
        return math.exp(min(y, 700.0)) if logy else y

    mean = sum(y for _x, y in points) / len(points)
    whole = sum((y - mean) ** 2 for _x, y in points)
    off = sum((y - sum(c * ((x - mid) / wide) ** p for p, c in enumerate(scaled))) ** 2 for x, y in points)
    said = []
    if trend.equation:
        said.append(_equation(trend.kind, own))
    if trend.fit:
        said.append("R\u00b2 = " + _said(1 - off / whole if whole else 1.0))
    return value, said


def _equation(kind: str, own: list) -> str:
    if kind == "exp":
        return f"y = {_said(math.exp(min(own[0], 700.0)))}e^({_said(own[1])}x)".replace("^(", "^").replace("x)", "x")
    if kind == "power":
        return f"y = {_said(math.exp(min(own[0], 700.0)))}x^{_said(own[1])}"
    out = ""
    for p in range(len(own) - 1, -1, -1):
        c = own[p]
        what = "" if p == 0 else ("ln(x)" if kind == "log" else "x") + (chr(0x2070 + p) if p > 3 else "\u00b2\u00b3"[p - 2] if p > 1 else "")
        size = _said(abs(c))
        if size == "0" and (p or out):
            continue
        size = "" if size == "1" and p else size
        out += (" - " if c < 0 else " + ") + size + what if out else ("-" if c < 0 else "") + size + what
    return "y = " + (out or "0")


def trend_points(trend: Trend, points: list) -> tuple[list, list]:
    """The (x, y) points a trendline is drawn through, in the chart's values, and what its label says."""
    points = sorted(p for p in points if None not in p)
    if trend.kind == "movingAvg":
        k = max(trend.period, 2)
        return [(points[i][0], sum(y for _x, y in points[i - k + 1:i + 1]) / k) for i in range(k - 1, len(points))], []
    found = fitted(trend, points) if points else None
    if found is None:
        return [], []
    value, said = found
    lo, hi = points[0][0] - trend.backward, points[-1][0] + trend.forward
    n = 1 if trend.kind == "linear" else 60
    drawn = [(x, value(x)) for x in (lo + (hi - lo) * i / n for i in range(n + 1))]
    return [p for p in drawn if math.isfinite(p[1])], said


KIND_NAMES = {"linear": "Linear", "exp": "Expon.", "log": "Log.", "power": "Power", "poly": "Poly."}


def trend_name(trend: Trend, series_name: str) -> str:
    return trend.name or (f"{trend.period} per. Mov. Avg. ({series_name})" if trend.kind == "movingAvg"
                          else f"{KIND_NAMES.get(trend.kind, 'Trend')} ({series_name})")


# --- error bars

def reaches(bars: ErrorBars, values: list) -> list:
    """How far each value's error bar goes up and down from what it stands on: [(middle, up, down)], None without a value."""
    known = [v for v in values if v is not None]
    mean = sum(known) / len(known) if known else 0.0
    spread = math.sqrt(sum((v - mean) ** 2 for v in known) / (len(known) - 1)) if len(known) > 1 else 0.0
    out: list = []
    for k, v in enumerate(values):
        if v is None:
            out.append(None)
            continue
        middle = v
        if bars.kind == "percentage":
            up = down = abs(v) * bars.value / 100
        elif bars.kind == "stdDev":
            middle, up = mean, spread * bars.value
            down = up
        elif bars.kind == "stdErr":
            up = down = spread / math.sqrt(len(known))
        elif bars.kind == "cust":
            up, down = ((side[k] if k < len(side) else side[0] if len(side) == 1 else None) or 0.0 for side in (bars.more, bars.less))
        else:
            up = down = bars.value
        out.append((middle, up if bars.plus else 0.0, down if bars.minus else 0.0))
    return out


def error_ops(bars: ErrorBars, place, points: list, box: tuple) -> list:
    """Drawing operations of a series' error bars. `points` are its (x, y) values, `place(x, y)` where they are drawn."""
    ops: list = []
    for p, reach in zip(points, reaches(bars, [None if None in p else p[0 if bars.across else 1] for p in points]), strict=True):
        if reach is None:
            continue
        middle, up, down = reach
        for by in ((up,) if up else ()) + ((-down,) if down else ()):
            a, b = (place(v, p[1]) if bars.across else place(p[0], v) for v in (middle, middle + by))
            ops += stroke([a, b], box, bars.width, bars.color)
            if bars.ends:
                cap = ((0.0, 2.7) if bars.across else (2.7, 0.0))
                if box[0] - 0.01 <= b[0] <= box[2] + 0.01 and box[1] - 0.01 <= b[1] <= box[3] + 0.01:
                    ops.append(("L", b[0] - cap[0], b[1] - cap[1], b[0] + cap[0], b[1] + cap[1], bars.width, bars.color))
    return ops


# --- scatter and bubble charts

def _crossing(spec, low: float, high: float, log: float) -> float:
    if spec == "min":
        return low
    if spec == "max":
        return high
    return min(max(spec if isinstance(spec, float) else low if log else 0.0, low), high)


def xs_of(s) -> list:
    """The horizontal value of each of a series' points: its own, or 1, 2, 3 where they aren't numbers."""
    n = len(s.vals)
    if any(x is not None for x in s.xs):
        return [s.xs[k] if k < len(s.xs) else None for k in range(n)]
    return [float(k + 1) for k in range(n)]


def _spread(chart, axis, length: float, values: list, sideways: bool, reach: float) -> tuple:
    """(low, high, unit) of one axis; for bubbles with room for `reach` points beyond the outermost."""
    holder = charts.Series(vals=values)
    low, high, unit = charts.scale(chart, length, [holder], axis, sideways)
    if reach and not axis.log:
        known = [v for v in values if v is not None]
        for _ in range(3):
            room = reach / length * (high - low)
            more, less = axis.high is None and max(known, default=0.0) + room > high, axis.low is None and min(known, default=0.0) - room < low
            high, low = high + unit * more, low - unit * less
            if not more and not less:
                break
        while (high - low) / unit > 10.5:
            unit *= 2
        low, high = (low if axis.low is not None else math.floor(low / unit + 1e-9) * unit), (high if axis.high is not None else math.ceil(high / unit - 1e-9) * unit)
    return low, high, unit


def draw(chart, box: tuple, width: float, height: float, text) -> list:
    """A scatter or bubble chart in (left, top, right, bottom); its title and legend are drawn already."""
    left, top, right, bottom = box
    outer, below = (left, right), bottom
    x, y, far = chart.across, chart.upward, chart.second
    every = [(s, xs_of(s)) for s in chart.series]
    second = [s for s in chart.series if s.second] if far else []
    titles, left, right, bottom = charts.title_room(((x.title, "b"), (y.title, "l"), (far.title if second else None, "r")), left, right, bottom, width, height, text)
    inner = chart.plot is not None and chart.plot[4]
    if chart.plot:
        px, py, pw, ph, _inner = chart.plot
        left, top, right, bottom = width * px, height * py, width * (px + pw), height * (py + ph)
    line_h = sum(text("0", x.style)[1:3])
    x_said, y_said = (a.shown and a.labels != "none" for a in (x, y))
    biggest = max((abs(v) for s in chart.series for v in s.sizes if v is not None), default=0.0) if chart.kind == "bubble" else 0.0
    reach = BUBBLE / 2 * min(right - left, bottom - top) * chart.bubble_scale / 100 if biggest else 0.0
    primary = [v for s in chart.series if s not in second for v in s.vals]
    flat = [v for _s, xs in every for v in xs]

    def upward(axis, values: list) -> tuple:
        lo, hi, unit = _spread(chart, axis, bottom - top, values, False, reach)
        return lo, hi, charts._ticks(lo, hi, unit, axis.log, axis.fmt)

    if not inner:
        if not chart.plot:
            top = max(top, charts.PLOT_TOP)
            right = min(right, width - charts.PLOT_RIGHT)
        if x_said:  # as much as stands outside the plot area, where the axis crosses inside it
            lo, hi, _unit = _spread(chart, y, max(bottom - top - line_h - 6.0, 1.0), primary, False, reach)
            share = (_crossing(x.cross, lo, hi, y.log) - lo) / (hi - lo) if x.labels == "nextTo" else 0.0
            share = 1 - share if y.reverse and x.labels == "nextTo" else share
            if (x.labels == "high") != y.reverse:
                top += max(line_h + 6.0 - share * (bottom - top), 0.0) if y.reverse and x.labels == "nextTo" else line_h + 6.0
            else:
                bottom -= max(line_h + 6.0 - share * (bottom - top), 0.0)
    y_low, y_high, y_ticks = upward(y, primary)
    y_marks = [text(t, y.style) for _v, t in y_ticks] if y_said else []
    far_ticks, far_marks, far_low, far_high = [], [], 0.0, 1.0
    if second:
        far_low, far_high, far_ticks = upward(far, [v for s in second for v in s.vals])
        far_marks = [text(t, far.style) for _v, t in far_ticks] if far.shown else []
        if far_marks and not inner:
            right -= max(m[0] for m in far_marks) + charts.LABEL_GAP
    room = max((m[0] for m in y_marks), default=0.0) + charts.LABEL_GAP if y_marks else 0.0
    if not inner:  # as much as stands outside the plot area, where the axis crosses inside it
        lo, hi, _unit = _spread(chart, x, max(right - left - room, 1.0), flat, True, reach)
        share = 0.0 if y.labels == "low" else 1.0 if y.labels == "high" else (_crossing(y.cross, lo, hi, x.log) - lo) / (hi - lo)
        if x.reverse:
            share = 1 - share
        if y.labels == "high":
            right -= room if share > 0.5 else 0.0
            left += room if share <= 0.5 else 0.0
        else:
            left += max(room - share * (right - left), 0.0)
    if right - left < 10 or bottom - top < 10:
        return []
    x_low, x_high, unit = _spread(chart, x, right - left, flat, True, reach)
    x_ticks = charts._ticks(x_low, x_high, unit, x.log, x.fmt)
    x_marks = [text(t, x.style) for _v, t in x_ticks] if x_said else []
    if x_marks and not chart.plot:  # half of the last number stands beyond the plot area
        right -= max(right + x_marks[0 if x.reverse else -1][0] / 2 - (width - 2.0), 0.0)

    def along(v: float, low: float, high: float, log: float) -> float:
        if log:
            return math.log(max(v, low * 1e-9) / low) / math.log(high / low)
        return (v - low) / (high - low)

    def across(v: float) -> float:
        f = along(v, x_low, x_high, x.log)
        return right - f * (right - left) if x.reverse else left + f * (right - left)

    def up(v: float, second_one: bool = False) -> float:
        axis, low, high = (far, far_low, far_high) if second_one else (y, y_low, y_high)
        f = along(v, low, high, axis.log)
        return top + f * (bottom - top) if axis.reverse else bottom - f * (bottom - top)

    ops = charts.titles_drawn(titles, outer, (left, top, right, bottom), below, line_h if x_said else 0.0, chart, width, height)
    for v, _t in y_ticks:
        if y.grid:
            ops.append(("L", left, up(v), right, up(v), 0.75, y.grid))
    for v, _t in x_ticks:
        if x.grid:
            ops.append(("L", across(v), top, across(v), bottom, 0.75, x.grid))
    foot, wall = up(_crossing(x.cross, y_low, y_high, y.log)), across(_crossing(y.cross, x_low, x_high, x.log))
    if x.shown and x.line:
        ops.append(("L", left, foot, right, foot, 0.75, x.line))
    if y.shown and y.line:
        ops.append(("L", wall, top, wall, bottom, 0.75, y.line))
    down = -1 if y.reverse else 1  # which way is outside the plot area from the horizontal axis
    base = {"low": top if y.reverse else bottom, "high": bottom if y.reverse else top}.get(x.labels, foot)
    down = -down if x.labels == "high" else down
    for (v, _t), m in zip(x_ticks, x_marks or [None] * len(x_ticks), strict=False):
        if x.ticks and x.shown:
            ops.append(("L", across(v), foot, across(v), foot + 3.5 * down, 0.75, x.line))
        if m is not None:
            w, asc, desc, emit = m
            ops += emit(across(v) - w / 2, base + 6.0 + asc if down > 0 else base - 6.0 - desc)
    side = 1 if x.reverse else -1
    base = {"low": right if x.reverse else left, "high": left if x.reverse else right}.get(y.labels, wall)
    side = -side if y.labels == "high" else side
    for (v, _t), m in zip(y_ticks, y_marks or [None] * len(y_ticks), strict=False):
        if y.ticks and y.shown:
            ops.append(("L", wall, up(v), wall + 3.5 * side, up(v), 0.75, y.line))
        if m is not None:
            w, asc, desc, emit = m
            ops += emit(base - charts.LABEL_GAP - w if side < 0 else base + charts.LABEL_GAP, up(v) + (asc - desc) / 2)
    if far_marks:
        if far.line:
            ops.append(("L", right, top, right, bottom, 0.75, far.line))
        for (v, _t), (_w, asc, desc, emit) in zip(far_ticks, far_marks, strict=True):
            ops += emit(right + charts.LABEL_GAP, up(v, True) + (asc - desc) / 2)
    labels: list = []
    frame = (left, top, right, bottom)
    circles = []
    for s, xs in every:
        values = [(a if a is not None else None, b) for a, b in zip(xs, s.vals, strict=True)]
        logs = x.log, (far if s in second else y).log
        values = [p if None not in p and not (logs[0] and p[0] <= 0 or logs[1] and p[1] <= 0) else (None, None) for p in values]

        def place(a: float, b: float, second_one: bool = s in second) -> tuple:
            return across(a), up(b, second_one)
        for bars in s.errors:
            ops += error_ops(bars, place, values, frame)
        spots = [place(*p) if None not in p else None for p in values]
        color = s.line or s.color or "000000"
        if chart.kind == "bubble":
            for k, p in enumerate(spots):
                size = s.sizes[k] if k < len(s.sizes) else None
                if p is None or not size or (size < 0 and not chart.bubble_negative) or not biggest:
                    continue
                share = abs(size) / biggest
                circles.append((reach * (share if chart.bubble_width else math.sqrt(share)), p, s, k))
        elif s.smooth and s.width:
            for there, run in itertools.groupby(spots, key=lambda p: p is not None):
                if there:
                    ops += stroke(smoothed(list(run)), frame, s.width, color, s.dash)
        else:
            for run, look in charts.stretches(spots, s, color):
                ops += stroke(run, frame, look.width, look.line, look.dash)
        shown = [p is not None and left - 0.5 <= p[0] <= right + 0.5 and top - 0.5 <= p[1] <= bottom + 0.5 for p in spots]
        if chart.kind == "scatter":
            ops += charts._marks(s, [p if here else None for p, here in zip(spots, shown, strict=True)], s.color or color)
        ops += trends(s, values, place, frame, text, labels)
        labels += point_labels(chart, s, spots, shown, xs, (width, height), text)
    for r, p, s, k in sorted(circles, key=lambda c: -c[0]):  # the smaller ones on top
        ring = [(r * math.cos(math.pi * t / 24), r * math.sin(math.pi * t / 24)) for t in range(48)]
        fill, edge = charts._bar_look(s, k, charts.ACCENTS[k % len(charts.ACCENTS)] if chart.vary and len(chart.series) == 1 else s.color)
        line, wide = ("FFFFFF", 0.75) if edge is None else edge or (None, 0.0)
        if fill or line:
            ops.append(("P", p[0], p[1], ring, fill or None, line, wide))
    return ops + labels


def trends(s, values: list, place, frame: tuple, text, labels: list) -> list:
    """A series' trendlines, and what they say at their right end."""
    ops: list = []
    for trend in s.trends:
        points, said = trend_points(trend, values)
        spots = [place(*p) for p in points]
        ops += stroke(spots, frame, trend.width, trend.color, trend.dash)
        if said and spots:
            end = min(max(spots[-1][1], frame[1]), frame[3])  # the line may leave the plot area, its words do not
            down = min(max(end - 14.0 * len(said), frame[1] + 2.0), frame[3])
            for line in said:
                w, asc, desc, emit = text(line, s.label_style)
                labels += emit(max(min(spots[-1][0], frame[2]) - w, frame[0]), down + asc)
                down += asc + desc
    return ops


def point_labels(chart, s, spots: list, shown: list, xs: list, size: tuple, text) -> list:
    ops: list = []
    for k, (p, here) in enumerate(zip(spots, shown, strict=True)):
        says = s.says if s.labels or s.says else ()
        if not here or not says or str(k) in s.no_label:
            continue
        words = {"name": s.name, "x": charts.number(xs[k], s.x_fmt) if xs[k] is not None else "",
                 "y": charts.number(s.vals[k], s.label_fmt or s.fmt),
                 "size": charts.number(s.sizes[k], s.label_fmt or "General") if k < len(s.sizes) and s.sizes[k] is not None else ""}
        w, asc, desc, emit = text(s.between.join(words[key] for key in says if words[key]), s.label_style)
        pos, dx, dy = s.label_at.get(str(k), (s.label_pos, 0.0, 0.0))
        x, y = p[0] + dx * size[0], p[1] + dy * size[1]
        gap = 4.0 + (s.marker_size / 4 if s.marker != "none" and chart.kind != "bubble" else 0.0)
        if pos in ("ctr",) or (not pos and chart.kind == "bubble"):
            ops += emit(x - w / 2, y + (asc - desc) / 2)
        elif pos == "l":
            ops += emit(x - gap - w, y + (asc - desc) / 2)
        elif pos == "t":
            ops += emit(x - w / 2, y - gap - desc)
        elif pos == "b":
            ops += emit(x - w / 2, y + gap + asc)
        else:
            ops += emit(x + gap, y + (asc - desc) / 2)
    return ops


# --- radar charts

def wheel(chart, box: tuple, text) -> list:
    """A radar chart in (left, top, right, bottom): the categories round a wheel from twelve o'clock on, clockwise."""
    left, top, right, bottom = box
    cats = max(chart.series, key=lambda s: len(s.cats)).cats
    n = max(len(cats), max(len(s.vals) for s in chart.series))
    if n < 1:
        return []
    names = [text(str(cats[k]) if k < len(cats) and cats[k] is not None else "", chart.cat_style) for k in range(n)] if chart.cat_axis else []
    line_h = max((m[1] + m[2] for m in names), default=0.0)
    turn = [2 * math.pi * ((n - k) % n if chart.cat_reverse else k) / n for k in range(n)]
    cx, cy = (left + right) / 2, (top + bottom) / 2
    radius = (bottom - top) / 2 - (line_h + 4.0 if names else 4.0)
    for a, m in zip(turn, names, strict=False):  # the names beside the wheel stay in the chart
        if abs(math.sin(a)) > 0.05:
            radius = min(radius, ((right - left) / 2 - m[0] - 5.0) / abs(math.sin(a)))
    radius = max(radius, 0.2 * min(right - left, bottom - top))
    if radius < 5:
        return []
    low, high, unit = charts.scale(chart, radius, chart.series)
    ticks = charts._ticks(low, high, unit, chart.log, chart.val_fmt)

    def at(k: int, v: float) -> tuple:
        v = min(max(v, low), high)
        far = radius * (math.log(v / low) / math.log(high / low) if chart.log else (v - low) / (high - low))
        return cx + far * math.sin(turn[k]), cy - far * math.cos(turn[k])
    ops: list = []
    if chart.gridlines:
        for v, _t in ticks[1:]:
            ring = [at(k, v) for k in range(n)]
            ops += [("L", *p, *q, 0.75, chart.grid) for p, q in zip(ring, ring[1:] + ring[:1], strict=True)]
    if chart.val_line and chart.val_axis:
        ops += [("L", cx, cy, *at(k, high), 0.75, chart.val_line) for k in range(n)]
    labels: list = []
    for s in chart.series:
        spots = [at(k, s.vals[k]) if k < len(s.vals) and s.vals[k] is not None else None for k in range(n)]
        color = s.line or s.color or "000000"
        if chart.filled:
            ring = [p for p in spots if p is not None]
            if len(ring) > 2:
                ops.append(("P", 0.0, 0.0, ring, s.color or None, None, 0.0))
        elif s.width:
            for p, q in zip(spots, spots[1:] + spots[:1], strict=True):
                ops += stroke([p, q], box, s.width, color, s.dash) if p is not None and q is not None else []
        if s.marker != "none" and not chart.filled:
            ops += [charts._marker(s, *p, color, s.marker_size) for p in spots if p is not None]
        if s.labels:
            for k, p in enumerate(spots):
                if p is not None and str(k) not in s.no_label:
                    w, _asc, desc, emit = charts._label(s, s.vals[k], chart, text)
                    labels += emit(p[0] - w / 2, p[1] - 4.0 - desc)
    if chart.val_axis:
        for v, t in ticks:
            w, asc, desc, emit = text(t, chart.axis_style)
            labels += emit(cx - 4.0 - w, at(0, v)[1] + (asc - desc) / 2)
    for a, (w, asc, desc, emit) in zip(turn, names, strict=False):
        x, y = cx + (radius + 5.0) * math.sin(a), cy - (radius + 4.0 + line_h / 2) * math.cos(a)
        labels += emit(x - w / 2 if abs(math.sin(a)) < 0.05 else x if math.sin(a) > 0 else x - w, y + (asc - desc) / 2)
    return ops + labels
