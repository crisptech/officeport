"""DrawingML shape geometry (ECMA-376 Part 1, 20.1.9): custom geometry with its guide formulas (20.1.9.11) and
paths (20.1.9.15), and every preset shape, drawn from its definition in the standard (_presets.py)
as outlines of the shape's box. A path is a list of segments in points from the box's top left:
("m", x, y), ("l", x, y), ("c", x1, y1, x2, y2, x, y), ("z",). Each shape gives a list of
(segments, filled, stroked) paths and the rectangle its text goes in."""

from __future__ import annotations

import copy
import math


def _arc(cx, cy, rx, ry, a0, a1) -> list:
    """Cubic segments of an elliptical arc from parametric angle a0 to a1 (radians, clockwise on the page)."""
    out = []
    n = max(1, math.ceil(abs(a1 - a0) / (math.pi / 2) - 1e-9))
    step = (a1 - a0) / n
    k = 4 / 3 * math.tan(step / 4)
    for i in range(n):
        t0, t1 = a0 + i * step, a0 + (i + 1) * step
        x0, y0 = math.cos(t0), math.sin(t0)
        x1, y1 = math.cos(t1), math.sin(t1)
        out.append(("c", cx + rx * (x0 - k * y0), cy + ry * (y0 + k * x0), cx + rx * (x1 + k * y1), cy + ry * (y1 - k * x1),
                    cx + rx * x1, cy + ry * y1))
    return out


def ellipse(x, y, w, h, reverse=False) -> list:
    cx, cy, rx, ry = x + w / 2, y + h / 2, w / 2, h / 2
    a0, a1 = (0.0, -2 * math.pi) if reverse else (0.0, 2 * math.pi)
    return [("m", cx + rx, cy), *_arc(cx, cy, rx, ry, a0, a1), ("z",)]


def poly(points) -> list:
    return [("m", *points[0]), *[("l", *p) for p in points[1:]], ("z",)]


def _visual(rx, ry, ang):
    """The parametric angle of the point of an ellipse seen at angle `ang` (radians) from its centre."""
    return math.atan2(rx * math.sin(ang), ry * math.cos(ang))


_PARSED: dict = {}
# Mistakes in the standard's file, kept apart from it (_presets.py is the file as published): pie names its text
# rectangle's top and right the wrong way round (t="ir" r="it"), which turns it inside out in any box not square.
_RECT_ERRATA = {"pie": {"t": "it", "r": "ir"}}


def adjust_names(name: str) -> list:
    """The names of a preset's adjust values, in order."""
    import re

    from ._presets import DEFS

    values = re.search(r"<(?:\w+:)?avLst\b.*?</(?:\w+:)?avLst>", DEFS.get("downArrow" if name == "upArrow" else name, ""), re.DOTALL)
    return re.findall(r"<(?:\w+:)?gd\s[^>]*?name=\"([^\"]+)\"", values.group(0)) if values else []


def preset(name: str, w: float, h: float, adj: dict) -> tuple[list, tuple] | None:
    """A preset shape drawn from its definition in the standard (_presets.py): ([(segments, filled, stroked), ...],
    text rectangle (l, t, r, b)), or None for a name the standard doesn't define (a newer Office's, say). The
    shape's adjust values replace the defaults."""
    from xml.etree import ElementTree as ET

    from ._presets import DEFS

    if name == "upArrow" and name not in DEFS:  # missing from the file (upDownArrow is in it twice): a downArrow
        down = preset("downArrow", w, h, adj)  # turned over, with the same adjust values
        if down is None:
            return None
        paths = [([(s[0], *[h - c if i % 2 else c for i, c in enumerate(s[1:])]) for s in seg], filled, stroked)
                 for seg, filled, stroked in down[0]]
        left, top, right, bottom = down[1]
        return paths, (left, h - bottom, right, h - top)
    if name not in DEFS:
        return None
    if name not in _PARSED:
        _PARSED[name] = ET.fromstring(DEFS[name])
    geom = _PARSED[name]
    if adj:
        geom = copy.deepcopy(geom)
        av = geom.find("avLst")
        for gd in (av if av is not None else []):
            if gd.get("name") in adj:
                gd.set("fmla", f"val {adj[gd.get('name')]}")
    v = _values(geom, w * 12700, h * 12700, "")
    rect = geom.find("rect")
    text = (0.0, 0.0, w, h)
    if rect is not None:
        sides = {k: rect.get(k) for k in "ltrb"} | _RECT_ERRATA.get(name, {})
        text = tuple(_token(sides[k], v, d) / 12700 for k, d in (("l", 0.0), ("t", 0.0), ("r", w * 12700), ("b", h * 12700)))
    return custom(geom, w, h, "", v), text


# --- custom geometry (20.1.9.8): guides and paths ---------------------------------------------------------------

def _builtins(w: float, h: float) -> dict:
    ss, ls = min(w, h), max(w, h)
    v = {"w": w, "h": h, "l": 0.0, "t": 0.0, "r": w, "b": h, "hc": w / 2, "vc": h / 2, "ss": ss, "ls": ls,
         "cd2": 10800000.0, "cd4": 5400000.0, "cd8": 2700000.0, "3cd4": 16200000.0, "3cd8": 8100000.0,
         "5cd8": 13500000.0, "7cd8": 18900000.0}
    for k in (2, 3, 4, 5, 6, 8, 10, 12, 32):
        v[f"wd{k}"] = w / k
        v[f"hd{k}"] = h / k
    for k in (2, 4, 6, 8, 16, 32):
        v[f"ssd{k}"] = ss / k
    return v


def _formula(fmla: str, v: dict) -> float:
    parts = fmla.split()
    if not parts:
        return 0.0

    def g(k):
        token = parts[k] if k < len(parts) else "0"
        if token in v:
            return v[token]
        try:
            return float(token)
        except ValueError:
            return 0.0

    op = parts[0]
    deg = math.pi / 180 / 60000
    if op == "val":
        return g(1)
    if op == "*/":
        z = g(3)
        return g(1) * g(2) / z if z else 0.0
    if op == "+-":
        return g(1) + g(2) - g(3)
    if op == "+/":
        z = g(3)
        return (g(1) + g(2)) / z if z else 0.0
    if op == "?:":
        return g(2) if g(1) > 0 else g(3)
    if op == "abs":
        return abs(g(1))
    if op == "at2":
        return math.degrees(math.atan2(g(2), g(1))) * 60000
    if op == "cat2":
        return g(1) * math.cos(math.atan2(g(3), g(2)))
    if op == "sat2":
        return g(1) * math.sin(math.atan2(g(3), g(2)))
    if op == "cos":
        return g(1) * math.cos(g(2) * deg)
    if op == "sin":
        return g(1) * math.sin(g(2) * deg)
    if op == "tan":
        return g(1) * math.tan(g(2) * deg)
    if op == "max":
        return max(g(1), g(2))
    if op == "min":
        return min(g(1), g(2))
    if op == "mod":
        return math.sqrt(g(1) ** 2 + g(2) ** 2 + g(3) ** 2)
    if op == "pin":
        return min(max(g(2), g(1)), g(3))
    if op == "sqrt":
        return math.sqrt(max(g(1), 0.0))
    return 0.0


def _values(geom, emu_w: float, emu_h: float, ns: str) -> dict:
    """The built-in, adjust and guide values of a geometry in a box of emu_w by emu_h EMU."""
    v = _builtins(emu_w, emu_h)
    for lst in ("avLst", "gdLst"):
        el = geom.find(ns + lst)
        if el is None:
            continue
        for gd in el.findall(ns + "gd")[:2000]:
            try:
                v[gd.get("name") or ""] = _formula(gd.get("fmla") or "", v)
            except (ValueError, OverflowError, ZeroDivisionError):
                v[gd.get("name") or ""] = 0.0
    return v


def _token(token, v: dict, default: float = 0.0) -> float:
    if token is None:
        return default
    if token in v:
        return v[token]
    try:
        return float(token)
    except ValueError:
        return default


SHADES = ("darken", "darkenLess", "lighten", "lightenLess")


def custom(geom, w: float, h: float, ns: str, values: dict | None = None) -> list:
    """The paths of an a:custGeom in a box of w by h points: [(segments, filled, stroked), ...]. Lengths in the
    file are in EMU; guides are worked out in EMU and the paths scaled to the box. A path filled darker or lighter
    than the shape has its mode (one of SHADES) as `filled`."""
    emu_w, emu_h = w * 12700, h * 12700
    v = values if values is not None else _values(geom, emu_w, emu_h, ns)
    out = []
    lst = geom.find(ns + "pathLst")
    if lst is None:
        return out

    def num(token, default=0.0):
        return _token(token, v, default)

    for path in lst.findall(ns + "path")[:500]:
        pw, ph = num(path.get("w"), emu_w), num(path.get("h"), emu_h)
        sx = w / pw if pw else 1 / 12700
        sy = h / ph if ph else 1 / 12700
        seg: list = []
        cur = (0.0, 0.0)
        start = (0.0, 0.0)
        for cmd in list(path)[:20000]:
            tag = cmd.tag.removeprefix(ns)
            pts = [(num(p.get("x")) * sx, num(p.get("y")) * sy) for p in cmd.findall(ns + "pt")]
            if tag == "moveTo" and pts:
                seg.append(("m", *pts[0]))
                cur = start = pts[0]
            elif tag == "lnTo" and pts:
                seg.append(("l", *pts[0]))
                cur = pts[0]
            elif tag == "cubicBezTo" and len(pts) == 3:
                seg.append(("c", *pts[0], *pts[1], *pts[2]))
                cur = pts[2]
            elif tag == "quadBezTo" and len(pts) == 2:
                (qx, qy), (ex, ey) = pts
                seg.append(("c", cur[0] + 2 / 3 * (qx - cur[0]), cur[1] + 2 / 3 * (qy - cur[1]),
                            ex + 2 / 3 * (qx - ex), ey + 2 / 3 * (qy - ey), ex, ey))
                cur = (ex, ey)
            elif tag == "arcTo":
                rx, ry = num(cmd.get("wR")) * sx, num(cmd.get("hR")) * sy
                st = math.radians(num(cmd.get("stAng")) / 60000.0)
                sw = math.radians(num(cmd.get("swAng")) / 60000.0)
                if rx <= 0 or ry <= 0:
                    continue
                t0 = _visual(rx, ry, st)
                t1 = _visual(rx, ry, st + sw)
                if sw > 0 and t1 < t0:
                    t1 += 2 * math.pi
                elif sw < 0 and t1 > t0:
                    t1 -= 2 * math.pi
                if abs(sw) >= 2 * math.pi - 1e-6:
                    t1 = t0 + (2 * math.pi if sw > 0 else -2 * math.pi)
                cx, cy = cur[0] - rx * math.cos(t0), cur[1] - ry * math.sin(t0)
                if not seg:
                    seg.append(("m", *cur))
                seg += _arc(cx, cy, rx, ry, t0, t1)
                cur = (cx + rx * math.cos(t1), cy + ry * math.sin(t1))
            elif tag == "close":
                seg.append(("z",))
                cur = start
        if seg and seg[0][0] != "m":
            seg.insert(0, ("m", 0.0, 0.0))
        mode = path.get("fill")
        filled = mode if mode in SHADES else mode != "none"
        stroked = path.get("stroke") not in ("0", "false")
        out.append((seg, filled, stroked))
    return out
