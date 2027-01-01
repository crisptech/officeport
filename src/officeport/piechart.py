"""Pie and ring charts: slices from the angle the file gives, pulled out where it says so, several rings, and what stands at
the slices: names, values, shares, in them or round them, with a line to the ones moved away."""

from __future__ import annotations

import math
from dataclasses import replace

from . import chart as charts


def slices(chart, s) -> list:
    """[(point, value, its share, colour, (line colour, width) or None, how far out in shares of the radius)]."""
    values = [abs(v) if v is not None else 0.0 for v in s.vals]
    total = sum(values)
    if not 0 < total < math.inf:
        return []
    out = []
    for k, v in enumerate(values):
        look = s.points.get(k) or charts.Point()
        color = color_of(chart, s, k)
        out.append((k, v, v / total, color, look.edge if look.edge is not None else s.edge,
                    look.out if look.out is not None else s.out))
    return out


def color_of(chart, s, k: int) -> str | None:
    look = s.points.get(k)
    if look is not None and look.fill is not None:
        return look.fill or None
    return charts.ACCENTS[k % len(charts.ACCENTS)] if chart.vary or len(chart.series) == 1 else s.color or None


def words(chart, s, k: int, share: float) -> list:
    """The lines of a slice's label."""
    said = s.says if s.says else ("y",) * s.labels
    if not said or str(k) in s.no_label:
        return []
    share_code = s.label_fmt if "%" in s.label_fmt and "y" not in said else "0%"
    found = {"name": s.name, "x": str(s.cats[k]) if k < len(s.cats) and s.cats[k] is not None else str(k + 1),
             "y": charts.number(s.vals[k], s.label_fmt or s.fmt), "share": charts.number(share, share_code)}
    # a name and a share alone stand one over the other when the file names nothing to put between them
    between = "\n" if not s.between_said and said == ("x", "share") else s.between
    return [line for line in between.join(found[key] for key in said if found.get(key)).split("\n") if line]


def draw(chart, box: tuple, size: tuple, text) -> list:
    """The rings in `box` (left, top, right, bottom); `size`: the whole chart's."""
    left, top, right, bottom = box
    rings = [(s, found) for s in (chart.series if chart.kind == "doughnut" else chart.series[:1]) if (found := slices(chart, s))]
    if not rings:
        return []
    cx, cy = (left + right) / 2, (top + bottom) / 2
    way = -2 * math.pi if chart.backwards else 2 * math.pi
    said = []  # (ring, middle angle, how far out, widest, height, [(emit, width, ascent, its top in the label)], place)
    for j, (s, found) in enumerate(rings):
        angle = math.radians(chart.turned - 90.0)
        for k, v, share, _color, _edge, out in found:
            sweep = way * share
            lines = words(chart, s, k, share) if v else []
            if lines:
                made, down, wide = [], 0.0, 0.0
                for line in lines:
                    w, asc, desc, emit = text(line, s.label_style)
                    made.append((emit, w, asc, down))
                    down, wide = down + asc + desc, max(wide, w)
                said.append((j, angle + sweep / 2, abs(sweep), out, wide, down, made, s.label_at.get(str(k), (s.label_pos, 0.0, 0.0))))
            angle += sweep
    pulled = max((out for _s, found in rings[-1:] for *_rest, out in found), default=0.0)
    reach = max(min(right - left, bottom - top) / 2 - (0.0 if chart.plot else 4.0), 1.0)
    radius = reach / (1.0 + pulled)

    def spot(one: tuple, r: float) -> tuple:
        """(the middle of a label, whether it stands outside) with pies of radius r."""
        j, mid, sweep, out, wide, high, _made, (place, dx, dy) = one
        c, d = math.cos(mid), math.sin(mid)
        outside = False
        if chart.kind == "doughnut":
            inner = r * chart.hole / 100.0
            at = inner + (r - inner) * (j + 0.5) / len(rings)
        else:
            corner = abs(c) * wide / 2 + abs(d) * high / 2  # from its middle to its edge, going outwards
            at = r * 0.5 if place == "ctr" else r - corner - 3.0 if place == "inEnd" else r * 0.75
            narrow = 2 * at * math.tan(min(sweep / 2, math.pi / 2 - 0.01)) if sweep < math.pi else math.inf
            fits = at + corner <= r and abs(d) * wide + abs(c) * high <= narrow
            if place == "outEnd" or place in ("", "bestFit") and not fits:
                at, outside = r + corner + 3.0, True
        at += out * r * (j == len(rings) - 1)
        return cx + at * c + dx * size[0], cy + at * d + dy * size[1], outside

    if not chart.plot:  # room is made for what stands round the pie
        for _again in range(60):
            if radius <= reach * 0.35:
                break
            spots = [(spot(one, radius), one) for one in said if not one[7][1] and not one[7][2]]
            if all(not out or left - 1 <= x - one[4] / 2 and x + one[4] / 2 <= right + 1 and top - 1 <= y - one[5] / 2 and y + one[5] / 2 <= bottom + 1
                   for (x, y, out), one in spots):
                break
            radius *= 0.98
    ops: list = []
    for j, (_s, found) in enumerate(rings):
        hole = radius * chart.hole / 100.0 if chart.kind == "doughnut" else 0.0
        near, far = hole + (radius - hole) * j / len(rings), hole + (radius - hole) * (j + 1) / len(rings)
        angle = math.radians(chart.turned - 90.0)
        for _k, _v, share, color, edge, out in found:
            sweep = way * share
            if not sweep:
                continue
            away = out * radius if j == len(rings) - 1 else 0.0
            x, y = cx + away * math.cos(angle + sweep / 2), cy + away * math.sin(angle + sweep / 2)
            steps = max(2, int(abs(sweep) / (math.pi / 90)))
            turns = [angle + sweep * t / steps for t in range(steps + 1)]
            ring = [(x + far * math.cos(a), y + far * math.sin(a)) for a in turns]
            if near > 0:
                ring += [(x + near * math.cos(a), y + near * math.sin(a)) for a in reversed(turns)]
            elif share < 0.99999:
                ring.append((x, y))
            line, width = edge if edge else (None, 0.0)
            if color or line:
                ops.append(("P", 0.0, 0.0, ring, color, line, width))
            angle += sweep
    for one in said:
        x, y, _outside = spot(one, radius)
        _j, mid, _sweep, out, wide, high, made, (_place, dx, dy) = one
        if (dx or dy) and chart.kind == "pie" and chart.leaders:  # moved by hand: a line back to its slice, when it is well away
            a = (cx + radius * (1 + out) * math.cos(mid), cy + radius * (1 + out) * math.sin(mid))
            b = (min(max(a[0], x - wide / 2), x + wide / 2), min(max(a[1], y - high / 2), y + high / 2))
            if math.dist(a, b) > 12.0 and math.dist((x, y), (cx, cy)) > radius:
                ops.append(("L", *a, *b, 0.75, charts.GREY))
        for emit, w, asc, down in made:
            ops += emit(x - w / 2, y - high / 2 + down + asc)
    return ops


def with_the_clock(chart, colors) -> object:
    """A chart whose slices run against the clock, as one of the same look that runs with it: its points in reverse order, each
    in the colour it had (`colors`: the ones of points that name none)."""
    out = replace(chart, backwards=False, series=[])
    for s in chart.series:
        n = max(len(s.vals), len(s.cats))

        def turned(values: list, n=n) -> list:
            return [*values, *[None] * (n - len(values))][::-1]
        points = {}
        for k in range(n):
            own = s.points.get(k) or charts.Point()
            usual = colors[k % len(colors)] if colors else color_of(chart, s, k)
            points[n - 1 - k] = replace(own, fill=own.fill if own.fill is not None else usual)
        # turned round, the points are in no cells' order any more: no references
        out.series.append(replace(s, cat_ref="", val_ref="", cats=turned(s.cats), vals=turned(s.vals), points=points, no_label={str(n - 1 - int(k)) for k in s.no_label if str(k).isdigit()},
                                  label_at={str(n - 1 - int(k)): v for k, v in s.label_at.items() if str(k).isdigit()}))
    return out
