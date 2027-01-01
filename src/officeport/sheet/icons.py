"""The icons of conditional formatting icon sets (ECMA-376 Part 1, 18.18.42 ST_IconSetType, and the three sets of the
Excel 2010 extension), as small vector drawings of our own that read like the ones a spreadsheet shows.

    ops = icon_ops("3Arrows", 2, x, y, size)   # page ops; 0 is the icon of the lowest values

An icon is drawn in a square of 16 units, scaled to `size` points with its top left corner at (x, y)."""

from __future__ import annotations

import math

GREEN, YELLOW, RED, GRAY, BLACK, PINK, PALE = "3F9C4A", "F2B52C", "D2362F", "808080", "404040", "F2A0A0", "D9D9D9"
GOLD, BLUE, WHITE = "EDB321", "4A78C0", "FFFFFF"
_ROUND = 0.5522847498  # the handle of a quarter circle drawn as one curve


def _arrow(angle: float, color: str) -> list:
    """A block arrow, turned with the clock from pointing up."""
    points = [(8, 1), (14.5, 8), (10.75, 8), (10.75, 15), (5.25, 15), (5.25, 8), (1.5, 8)]
    a = math.radians(angle)
    cos, sin = math.cos(a), math.sin(a)
    return [("poly", [(8 + (x - 8) * cos - (y - 8) * sin, 8 + (x - 8) * sin + (y - 8) * cos) for x, y in points], color)]


def _circle(cx: float, cy: float, r: float, color: str) -> tuple:
    k = r * _ROUND
    return ("path", [("m", cx + r, cy), ("c", cx + r, cy + k, cx + k, cy + r, cx, cy + r),
                     ("c", cx - k, cy + r, cx - r, cy + k, cx - r, cy), ("c", cx - r, cy - k, cx - k, cy - r, cx, cy - r),
                     ("c", cx + k, cy - r, cx + r, cy - k, cx + r, cy), ("z",)], color)


def _rect(x: float, y: float, w: float, h: float, color: str) -> tuple:
    return ("poly", [(x, y), (x + w, y), (x + w, y + h), (x, y + h)], color)


def _rimmed(color: str) -> list:
    return [_rect(1, 1, 14, 14, BLACK), _circle(8, 8, 5.5, color)]


def _flag(color: str) -> list:
    return [_rect(2.5, 1, 1.5, 14, BLACK), ("poly", [(4, 2), (7, 1.5), (10, 3), (14, 2.5), (14, 9), (10, 9.5), (7, 8), (4, 8.5)], color)]


def _stroke(points: list, color: str, width: float = 2.4) -> tuple:
    return ("line", points, color, width)


_CHECK = [(3.5, 8.5), (6.5, 11.5), (12.5, 4.5)]
_CROSS = ([(4.5, 4.5), (11.5, 11.5)], [(11.5, 4.5), (4.5, 11.5)])


def _mark(kind: str, color: str) -> list:
    """A check, exclamation or cross on its own."""
    if kind == "check":
        return [_stroke(_CHECK, color, 3)]
    if kind == "excl":
        return [_rect(6.5, 2, 3, 8, color), _rect(6.5, 11.5, 3, 3, color)]
    return [_stroke(line, color, 3) for line in _CROSS]


def _circled(kind: str, color: str) -> list:
    out = [_circle(8, 8, 7.5, color)]
    if kind == "check":
        out.append(_stroke(_CHECK, WHITE))
    elif kind == "excl":
        out += [_rect(6.9, 3.5, 2.2, 6, WHITE), _rect(6.9, 10.8, 2.2, 2.2, WHITE)]
    else:
        out += [_stroke(line, WHITE) for line in _CROSS]
    return out


def _bars(filled: int, count: int = 4) -> list:
    """Signal bars: `filled` of them blue, the rest pale."""
    wide = 14 / count
    return [_rect(1 + k * wide + 0.4, 15 - (k + 1) * 14 / count, wide - 0.8, (k + 1) * 14 / count, BLUE if k < filled else PALE)
            for k in range(count)]


def _quarters(filled: int) -> list:
    """A circle with `filled` quarters dark, from the top, with the clock."""
    out = [_circle(8, 8, 7, BLACK), _circle(8, 8, 6, WHITE)]
    if filled >= 4:
        return [_circle(8, 8, 7, BLACK)]
    if filled:
        path = [("m", 8.0, 8.0), ("l", 8.0, 1.0)]
        r, k = 7.0, 7.0 * _ROUND
        for quarter in range(filled):
            a = math.pi / 2 * quarter
            sx, sy, ex, ey = math.sin(a), -math.cos(a), math.sin(a + math.pi / 2), -math.cos(a + math.pi / 2)
            path.append(("c", 8 + r * sx + k * ex, 8 + r * sy + k * ey, 8 + r * ex + k * sx, 8 + r * ey + k * sy,
                         8 + r * ex, 8 + r * ey))
        out.append(("path", [*path, ("z",)], BLACK))
    return out


def _star(filled: float) -> list:
    """A star: empty, half or full."""
    points = [(8 + r * math.sin(math.pi * k / 5), 8.5 - r * math.cos(math.pi * k / 5))
              for k, r in zip(range(10), [7.8, 3.3] * 5, strict=True)]
    out = [("poly", points, PALE if filled < 1 else GOLD)]
    if 0 < filled < 1:  # the left half
        out.append(("poly", [points[0], *points[5:]], GOLD))
    out.append(("line", [*points, points[0]], GOLD, 0.9))
    return out


def _boxes(filled: int) -> list:
    spots = ((1.5, 8.5), (8.5, 8.5), (1.5, 1.5), (8.5, 1.5))
    return [_rect(x, y, 6, 6, BLUE if k < filled else PALE) for k, (x, y) in enumerate(spots)]


def _lights(*colors) -> list:
    return [[_circle(8, 8, 7, c)] for c in colors]


_UP, _UPRIGHT, _SIDE, _DOWNRIGHT, _DOWN = 0, 45, 90, 135, 180
SETS: dict = {
    "3Arrows": [_arrow(_DOWN, RED), _arrow(_SIDE, YELLOW), _arrow(_UP, GREEN)],
    "3ArrowsGray": [_arrow(a, GRAY) for a in (_DOWN, _SIDE, _UP)],
    "3Flags": [_flag(c) for c in (RED, YELLOW, GREEN)],
    "3TrafficLights1": _lights(RED, YELLOW, GREEN),
    "3TrafficLights2": [_rimmed(c) for c in (RED, YELLOW, GREEN)],
    "3Signs": [[("poly", [(8, 0.5), (15.5, 8), (8, 15.5), (0.5, 8)], RED)], [("poly", [(8, 1), (15.5, 14.5), (0.5, 14.5)], YELLOW)],
               [_circle(8, 8, 7, GREEN)]],
    "3Symbols": [_circled("cross", RED), _circled("excl", YELLOW), _circled("check", GREEN)],
    "3Symbols2": [_mark("cross", RED), _mark("excl", YELLOW), _mark("check", GREEN)],
    "3Stars": [_star(0), _star(0.5), _star(1)],
    "3Triangles": [[("poly", [(2, 4), (14, 4), (8, 13)], RED)], [_rect(2, 6.5, 12, 3.5, YELLOW)],
                   [("poly", [(8, 3), (14, 12), (2, 12)], GREEN)]],
    "4Arrows": [_arrow(_DOWN, RED), _arrow(_DOWNRIGHT, YELLOW), _arrow(_UPRIGHT, YELLOW), _arrow(_UP, GREEN)],
    "4ArrowsGray": [_arrow(a, GRAY) for a in (_DOWN, _DOWNRIGHT, _UPRIGHT, _UP)],
    "4RedToBlack": _lights(BLACK, GRAY, PINK, RED),
    "4Rating": [_bars(k) for k in range(1, 5)],
    "4TrafficLights": _lights(BLACK, RED, YELLOW, GREEN),
    "5Arrows": [_arrow(_DOWN, RED), _arrow(_DOWNRIGHT, YELLOW), _arrow(_SIDE, YELLOW), _arrow(_UPRIGHT, YELLOW), _arrow(_UP, GREEN)],
    "5ArrowsGray": [_arrow(a, GRAY) for a in (_DOWN, _DOWNRIGHT, _SIDE, _UPRIGHT, _UP)],
    "5Rating": [_bars(k) for k in range(5)],
    "5Quarters": [_quarters(k) for k in range(5)],
    "5Boxes": [_boxes(k) for k in range(5)],
}


def icon_ops(name: str, index: int, x: float, y: float, size: float) -> list:
    """The page ops of one icon; none for a set or number that there is not."""
    icons = SETS.get(name)
    if icons is None or not 0 <= index < len(icons):
        return []
    u = size / 16
    out: list = []
    for shape in icons[index]:
        if shape[0] == "line":
            _kind, points, color, width = shape
            segments = [("m" if k == 0 else "l", x + px * u, y + py * u) for k, (px, py) in enumerate(points)]
            out.append(("PATH", segments, None, color, width * u, (), 1.0, 1.0, 0, 0))
            continue
        kind, data, color = shape
        if kind == "poly":
            segments = [("m" if k == 0 else "l", x + px * u, y + py * u) for k, (px, py) in enumerate(data)] + [("z",)]
        else:
            segments = [(s[0], *((y + v * u) if k % 2 else (x + v * u) for k, v in enumerate(s[1:]))) for s in data]
        out.append(("PATH", segments, color, None, 0.0, (), 1.0, 1.0, 0, 0))
    return out
