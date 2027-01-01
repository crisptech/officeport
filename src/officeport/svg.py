"""SVG pictures (the svgBlip Office saves beside a picture's bitmap, [MS-ODRAWXML] 2.3.6) drawn in vector.

A small SVG 1.1 subset, enough for the icons and diagrams Office inserts and exports: svg with its viewBox, g, use and
defs, path (all of its commands, arcs included), rect, circle, ellipse, line, polyline, polygon and text with tspan;
fill, stroke, their opacities, stroke width and dashes, as attributes, in style="" or from a <style> sheet of class,
id and element rules; transforms; clip paths made of plain shapes; linear and radial gradient fills; PNG and JPEG
pictures embedded as data: URIs (nothing is ever fetched or read from a file). Gradient strokes and text paint in the
first stop's colour. Filters, masks and what else is left out are counted. The result is officeport.pdf operations in
the picture's box.
"""

from __future__ import annotations

import base64
import io
import itertools
import math
import re

from bookport import limits
from PIL import Image

from .package import parse_xml

S = "{http://www.w3.org/2000/svg}"
XLINK = "{http://www.w3.org/1999/xlink}href"
MAX_ELEMENTS = 50000
MAX_CLIP_SEGMENTS = 500000  # of all the clip paths written, so one huge clip used again and again can't swell the file
SHAPES = ("path", "rect", "circle", "ellipse", "line", "polyline", "polygon")
_DATA = re.compile(r"\s*data:image/(?:png|jpe?g);base64,", re.IGNORECASE)
_URL = re.compile(r"\s*url\(\s*['\"]?#([^)\s'\"]+)")
_NUM = re.compile(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")
_CMD = re.compile(r"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")
NAMED = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF", "yellow": "FFFF00",
         "gray": "808080", "grey": "808080", "orange": "FFA500", "purple": "800080", "navy": "000080", "silver": "C0C0C0",
         "maroon": "800000", "lime": "00FF00", "aqua": "00FFFF", "cyan": "00FFFF", "fuchsia": "FF00FF", "magenta": "FF00FF",
         "teal": "008080", "olive": "808000", "darkgray": "A9A9A9", "lightgray": "D3D3D3", "darkblue": "00008B",
         "darkred": "8B0000", "darkgreen": "006400", "steelblue": "4682B4", "lightblue": "ADD8E6", "gold": "FFD700"}
INHERITED = ("fill", "stroke", "stroke-width", "fill-opacity", "stroke-opacity", "stroke-dasharray", "font-size",
             "font-family", "font-weight", "font-style", "text-anchor", "visibility", "stroke-linecap", "stroke-linejoin",
             "clip-rule")


def _f(v, default=0.0) -> float:
    if v is None:
        return default
    m = _NUM.match(str(v).strip())
    return float(m.group()) if m else default


def _mul(a, b):
    """The matrix b then a (both (a, b, c, d, e, f): x' = a x + c y + e, y' = b x + d y + f)."""
    return (a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
            a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5])


def transform(text: str | None):
    m = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
    if not text:
        return m
    for name, args in re.findall(r"(\w+)\s*\(([^)]*)\)", text):
        v = [float(x) for x in _NUM.findall(args)]
        if name == "matrix" and len(v) == 6:
            t = tuple(v)
        elif name == "translate" and v:
            t = (1, 0, 0, 1, v[0], v[1] if len(v) > 1 else 0.0)
        elif name == "scale" and v:
            t = (v[0], 0, 0, v[1] if len(v) > 1 else v[0], 0, 0)
        elif name == "rotate" and v:
            a = math.radians(v[0])
            t = (math.cos(a), math.sin(a), -math.sin(a), math.cos(a), 0, 0)
            if len(v) == 3:
                t = _mul(_mul((1, 0, 0, 1, v[1], v[2]), t), (1, 0, 0, 1, -v[1], -v[2]))
        elif name == "skewX" and v:
            t = (1, 0, math.tan(math.radians(v[0])), 1, 0, 0)
        elif name == "skewY" and v:
            t = (1, math.tan(math.radians(v[0])), 0, 1, 0, 0)
        else:
            continue
        m = _mul(m, t)
    return m


def _color(value: str | None, styles: dict) -> str | None:
    if value is None:
        return None
    v = value.strip()
    low = v.lower()
    if low in ("none", "transparent", ""):
        return None
    if low.startswith("url("):
        m = re.match(r"url\(\s*#([^)\s]+)\s*\)", v)
        grad = styles.get("#grad:" + m.group(1)) if m else None
        return grad or "000000"
    if v.startswith("#"):
        h = v[1:]
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
        return h[:6].upper() if len(h) >= 6 and all(c in "0123456789abcdefABCDEF" for c in h[:6]) else "000000"
    if low.startswith("rgb"):
        parts = re.findall(r"[\d.]+%?", v)[:3]
        out = ""
        for p in parts:
            n = float(p[:-1]) * 2.55 if p.endswith("%") else float(p)
            out += f"{min(max(round(n), 0), 255):02X}"
        return out if len(out) == 6 else "000000"
    return NAMED.get(low, "000000")


def _arc_to_beziers(x1, y1, rx, ry, phi, large, sweep, x2, y2) -> list:
    """An SVG elliptical arc (F.6, endpoint to centre parametrisation) as cubic segments."""
    if rx == 0 or ry == 0:
        return [("l", x2, y2)]
    rx, ry = abs(rx), abs(ry)
    cp, sp = math.cos(math.radians(phi)), math.sin(math.radians(phi))
    dx, dy = (x1 - x2) / 2, (y1 - y2) / 2
    x1p, y1p = cp * dx + sp * dy, -sp * dx + cp * dy
    lam = (x1p / rx) ** 2 + (y1p / ry) ** 2
    if lam > 1:
        rx, ry = rx * math.sqrt(lam), ry * math.sqrt(lam)
    num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p
    den = rx * rx * y1p * y1p + ry * ry * x1p * x1p
    co = math.sqrt(max(num / den, 0.0)) if den else 0.0
    if large == sweep:
        co = -co
    cxp, cyp = co * rx * y1p / ry, -co * ry * x1p / rx
    cx = cp * cxp - sp * cyp + (x1 + x2) / 2
    cy = sp * cxp + cp * cyp + (y1 + y2) / 2

    def ang(ux, uy, vx, vy):
        a = math.atan2(ux * vy - uy * vx, ux * vx + uy * vy)
        return a

    t1 = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry)
    dt = ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry)
    if not sweep and dt > 0:
        dt -= 2 * math.pi
    elif sweep and dt < 0:
        dt += 2 * math.pi
    n = max(1, math.ceil(abs(dt) / (math.pi / 2)))
    step = dt / n
    k = 4 / 3 * math.tan(step / 4)
    out = []
    for i in range(n):
        a0, a1 = t1 + i * step, t1 + (i + 1) * step
        p = []
        for (ex, ey) in ((math.cos(a0) - k * math.sin(a0), math.sin(a0) + k * math.cos(a0)),
                         (math.cos(a1) + k * math.sin(a1), math.sin(a1) - k * math.cos(a1)),
                         (math.cos(a1), math.sin(a1))):
            p.append((cx + rx * cp * ex - ry * sp * ey, cy + rx * sp * ex + ry * cp * ey))
        out.append(("c", *p[0], *p[1], *p[2]))
    return out


def path(d: str) -> list:
    tokens = _CMD.findall(d or "")
    out: list = []
    i, cmd = 0, None
    x = y = sx = sy = 0.0
    last_c = last_q = None

    def nums(k):
        nonlocal i
        vals = []
        for _ in range(k):
            if i < len(tokens) and not tokens[i].isalpha():
                vals.append(float(tokens[i]))
                i += 1
            else:
                return None
        return vals

    while i < len(tokens) and len(out) < 200000:
        if tokens[i].isalpha():
            cmd = tokens[i]
            i += 1
            if cmd in "Zz":
                out.append(("z",))
                x, y = sx, sy
                last_c = last_q = None
                continue
        if cmd is None:
            break
        rel = cmd.islower()
        c = cmd.upper()
        k = {"M": 2, "L": 2, "H": 1, "V": 1, "C": 6, "S": 4, "Q": 4, "T": 2, "A": 7}.get(c, 0)
        v = nums(k) if k else None
        if v is None:
            break
        if c == "M":
            x, y = (x + v[0], y + v[1]) if rel else (v[0], v[1])
            out.append(("m", x, y))
            sx, sy = x, y
            cmd = "l" if rel else "L"
            last_c = last_q = None
        elif c in "LHV":
            if c == "L":
                x, y = (x + v[0], y + v[1]) if rel else (v[0], v[1])
            elif c == "H":
                x = x + v[0] if rel else v[0]
            else:
                y = y + v[0] if rel else v[0]
            out.append(("l", x, y))
            last_c = last_q = None
        elif c in "CS":
            if c == "C":
                p1 = (x + v[0], y + v[1]) if rel else (v[0], v[1])
                rest = v[2:]
            else:
                p1 = (2 * x - last_c[0], 2 * y - last_c[1]) if last_c else (x, y)
                rest = v
            p2 = (x + rest[0], y + rest[1]) if rel else (rest[0], rest[1])
            p3 = (x + rest[2], y + rest[3]) if rel else (rest[2], rest[3])
            out.append(("c", *p1, *p2, *p3))
            last_c, last_q = p2, None
            x, y = p3
        elif c in "QT":
            if c == "Q":
                q = (x + v[0], y + v[1]) if rel else (v[0], v[1])
                end = (x + v[2], y + v[3]) if rel else (v[2], v[3])
            else:
                q = (2 * x - last_q[0], 2 * y - last_q[1]) if last_q else (x, y)
                end = (x + v[0], y + v[1]) if rel else (v[0], v[1])
            out.append(("c", x + 2 / 3 * (q[0] - x), y + 2 / 3 * (q[1] - y), end[0] + 2 / 3 * (q[0] - end[0]),
                        end[1] + 2 / 3 * (q[1] - end[1]), *end))
            last_q, last_c = q, None
            x, y = end
        elif c == "A":
            end = (x + v[5], y + v[6]) if rel else (v[5], v[6])
            if out and out[-1][0] == "z" or not out:
                out.append(("m", x, y))
            out += _arc_to_beziers(x, y, v[0], v[1], v[2], int(v[3]) != 0, int(v[4]) != 0, *end)
            x, y = end
            last_c = last_q = None
    return out


def _map(m: tuple, segments: list) -> list:
    """Path segments put through a matrix."""
    a, b, c, d, e, f = m
    return [(seg[0], *(v for x, y in zip(seg[1::2], seg[2::2], strict=True) for v in (a * x + c * y + e, b * x + d * y + f)))
            for seg in segments]


def _extrema(p0: float, p1: float, p2: float, p3: float) -> list:
    """Where one coordinate of a cubic turns, as its values there (its ends included)."""
    a, b, c = 3 * (p3 - 3 * p2 + 3 * p1 - p0), 6 * (p0 - 2 * p1 + p2), 3 * (p1 - p0)
    if abs(a) < 1e-12:
        roots = [-c / b] if abs(b) > 1e-12 else []
    else:
        d = b * b - 4 * a * c
        roots = [(-b + s * math.sqrt(d)) / (2 * a) for s in (1, -1)] if d >= 0 else []
    return [p0, p3] + [(1 - t) ** 3 * p0 + 3 * (1 - t) ** 2 * t * p1 + 3 * (1 - t) * t * t * p2 + t ** 3 * p3
                       for t in roots if 0 < t < 1]


def _bounds(segments: list) -> tuple | None:
    xs: list = []
    ys: list = []
    at = (0.0, 0.0)
    for seg in segments:
        if seg[0] == "c":
            xs += _extrema(at[0], seg[1], seg[3], seg[5])
            ys += _extrema(at[1], seg[2], seg[4], seg[6])
        elif seg[0] != "z":
            xs.append(seg[1])
            ys.append(seg[2])
        if seg[0] != "z":
            at = (seg[-2], seg[-1])
    return (min(xs), min(ys), max(xs), max(ys)) if xs else None


def _join(boxes: list) -> tuple | None:
    if not boxes:
        return None
    return (min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes))


def _boxed(box: tuple, m: tuple) -> tuple:
    x0, y0, x1, y1 = box
    corners = _map(m, [("l", x, y) for x in (x0, x1) for y in (y0, y1)])
    return _bounds(corners)


def _turn(segments: list) -> int:
    """Which way an outline goes round (1 or -1; 0 when it has no area or more than one part)."""
    pts = [(seg[-2], seg[-1]) for seg in segments if seg[0] != "z"]
    if sum(seg[0] == "m" for seg in segments) != 1:
        return 0
    area = sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(pts, pts[1:] + pts[:1], strict=True))
    return (area > 0) - (area < 0)


def _united(parts: list) -> tuple | None:
    """Several clip shapes as one path with its winding rule (their union), or None when a single rule can't say it:
    shapes that overlap and go round different ways, or have holes."""
    if not parts:
        return [], False
    if len(parts) == 1:
        return parts[0]
    boxes = [_bounds(p[0]) for p in parts]
    if any(b is None for b in boxes):
        return None
    apart = any(all(a[far] <= b[near] for a, b in itertools.pairwise(sorted(boxes, key=lambda box: box[near])))
                for near, far in ((0, 2), (1, 3)))  # side by side, or one above another
    if apart and len({p[1] for p in parts}) == 1:
        odd = parts[0][1]
    elif not any(p[1] for p in parts) and len({_turn(p[0]) for p in parts}) == 1 and _turn(parts[0][0]):
        odd = False
    else:
        return None
    return [seg for p in parts for seg in p[0]], odd


def _css(text: str) -> dict:
    rules: dict = {}
    text = re.sub(r"/\*.*?\*/", "", text or "", flags=re.DOTALL)
    for sel, body in re.findall(r"([^{}]+)\{([^}]*)\}", text):
        props = {k.strip().lower(): v.strip() for k, v in (p.split(":", 1) for p in body.split(";") if ":" in p)}
        for one in sel.split(","):
            rules.setdefault(one.strip(), {}).update(props)
    return rules


class Drawer:
    def __init__(self, measure, notes: dict):
        self.measure = measure  # (text, family, bold, italic, size) -> (glyphs, chars, width, face)
        self.notes = notes
        self.css: dict = {}
        self.ids: dict = {}
        self.styles: dict = {}
        self.count = 0
        self.view = (1.0, 1.0)  # the root's viewBox size, what userSpaceOnUse percentages are of
        self.clips: dict = {}
        self.pictures: dict = {}
        self.clipped = 0

    def note(self, what: str) -> None:
        self.notes[what] = self.notes.get(what, 0) + 1

    def props(self, el, parent: dict) -> dict:
        out = {k: parent[k] for k in INHERITED if k in parent}
        out["opacity"] = 1.0
        tag = el.tag.rsplit("}", 1)[-1]
        for sel in (tag, *("." + c for c in (el.get("class") or "").split()), "#" + (el.get("id") or "")):
            if sel in self.css:
                out.update(self.css[sel])
        for k in (*INHERITED, "opacity", "clip-path", "mask", "filter"):
            if el.get(k) is not None:
                out[k] = el.get(k)
        if el.get("style"):
            for part in el.get("style").split(";"):
                if ":" in part:
                    k, v = part.split(":", 1)
                    out[k.strip().lower()] = v.strip()
        try:
            out["opacity"] = min(max(float(out.get("opacity", 1.0)), 0.0), 1.0) * parent.get("_alpha", 1.0)
        except ValueError:
            out["opacity"] = parent.get("_alpha", 1.0)
        out["_alpha"] = out["opacity"]
        return out

    def draw(self, data: bytes, x: float, y: float, w: float, h: float) -> list:
        root = parse_xml(data)
        if root.tag != S + "svg":
            raise ValueError("not an SVG picture")
        for el in root.iter():
            if isinstance(el.tag, str) and el.get("id"):
                self.ids[el.get("id")] = el
            if el.tag == S + "style":
                self.css.update(_css("".join(el.itertext())))
        for el in (e for e in root.iter() if e.tag in (S + "linearGradient", S + "radialGradient")):
            grad = self.gradient(el.get("id"))
            if grad is not None and grad["stops"]:
                self.styles["#grad:" + el.get("id")] = grad["stops"][0][1]
        vb = [float(v) for v in _NUM.findall(root.get("viewBox") or "")]
        if len(vb) == 4 and vb[2] > 0 and vb[3] > 0:
            vx, vy, vw, vh = vb
        else:
            vx, vy = 0.0, 0.0
            vw, vh = _f(root.get("width"), w) or w, _f(root.get("height"), h) or h
        par = (root.get("preserveAspectRatio") or "xMidYMid meet").split()
        sx, sy = w / vw, h / vh
        dx = dy = 0.0
        if par[0] != "none":
            s = min(sx, sy) if (len(par) < 2 or par[1] == "meet") else max(sx, sy)
            align = par[0]
            dx = (w - vw * s) * (0.5 if "xMid" in align else 1.0 if "xMax" in align else 0.0)
            dy = (h - vh * s) * (0.5 if "YMid" in align else 1.0 if "YMax" in align else 0.0)
            sx = sy = s
        self.view = (vw, vh)
        m = (sx, 0.0, 0.0, sy, x + dx - vx * sx, y + dy - vy * sy)
        ops = [("Q+", x, y, w, h), ("X+", *m)]
        self.group(root, {"fill": "#000"}, ops, 0)
        ops += [("X-",), ("Q-",)]
        return ops

    def group(self, el, inherited: dict, ops: list, depth: int) -> None:
        if depth > 40:
            return
        for child in el:
            if not isinstance(child.tag, str) or not child.tag.startswith(S):
                continue
            self.count += 1
            if self.count > MAX_ELEMENTS:
                return
            tag = child.tag[len(S):]
            if tag in ("defs", "style", "title", "desc", "metadata", "linearGradient", "radialGradient", "symbol",
                       "clipPath", "mask", "pattern", "marker", "filter"):
                continue
            props = self.props(child, inherited)
            if props.get("display") == "none" or props.get("visibility") == "hidden":
                continue
            t = child.get("transform")
            if any(props.get(k) not in (None, "", "none") for k in ("mask", "filter")):
                self.note("SVG masks and filters left out")
            if t:
                ops.append(("X+", *transform(t)))
            cut = self.clip(child, tag, props)
            if cut is not False:  # False: clipped away whole
                if cut is not None:
                    ops.append(cut)
                self.element(tag, child, props, ops, depth)
                if cut is not None:
                    ops.append(("Q-",))
            if t:
                ops.append(("X-",))

    def element(self, tag: str, child, props: dict, ops: list, depth: int) -> None:
        if tag in ("g", "svg", "a", "switch"):
            self.group(child, props, ops, depth + 1)
        elif tag == "use":
            target = self.target(child)
            if target is not None:
                ops.append(("X+", 1, 0, 0, 1, _f(child.get("x")), _f(child.get("y"))))
                self.group([target] if target.tag != S + "symbol" else list(target), props, ops, depth + 1)
                ops.append(("X-",))
        elif tag == "text":
            self.text(child, props, ops)
        elif tag == "image":
            self.image(child, props, ops)
        else:
            self.shape(tag, child, props, ops)

    def target(self, el):
        ref = el.get(XLINK) or el.get("href") or ""
        return self.ids.get(ref[1:]) if ref.startswith("#") else None

    def clip(self, el, tag: str, props: dict):
        """The "C+" operation of an element's clip-path, None when there is none (or it can't be applied, which is
        counted), False when the clip leaves nothing."""
        ref = props.get("clip-path")
        if ref in (None, "", "none"):
            return None
        m = _URL.match(ref)
        node = self.ids.get(m.group(1)) if m else None
        got = None
        if node is not None and node.tag == S + "clipPath":
            key = node.get("id")
            if key not in self.clips:
                self.clips[key] = self.clip_shape(node)
            got = self.clips[key]
        matrix = None
        if got is not None:
            matrix = transform(node.get("transform"))
            if node.get("clipPathUnits") == "objectBoundingBox":
                box = self.bbox(el, tag, 0)
                if box is None:
                    matrix = None
                elif box[2] <= box[0] or box[3] <= box[1]:
                    return False
                else:
                    matrix = _mul((box[2] - box[0], 0, 0, box[3] - box[1], box[0], box[1]), matrix)
        if matrix is None or self.clipped + len(got[0]) > MAX_CLIP_SEGMENTS:
            self.note("SVG clip paths left out")
            return None
        if not got[0]:
            return False
        self.clipped += len(got[0])
        return ("C+", _map(matrix, got[0]), got[1])

    def clip_shape(self, node) -> tuple | None:
        """A clipPath's shapes as (segments, even-odd) in its own units; None when it holds what isn't a plain shape."""
        own = self.props(node, {})
        if own.get("clip-path") not in (None, "", "none"):
            return None
        parts = []
        for child in node:
            if not isinstance(child.tag, str) or not child.tag.startswith(S):
                continue
            tag = child.tag[len(S):]
            if tag in ("title", "desc", "metadata"):
                continue
            self.count += 1
            if self.count > MAX_ELEMENTS:
                return None
            props = self.props(child, own)
            if props.get("display") == "none" or props.get("visibility") == "hidden":
                continue
            if props.get("clip-path") not in (None, "", "none"):
                return None
            m = transform(child.get("transform"))
            if tag == "use":
                target = self.target(child)
                if target is None:
                    return None
                m = _mul(_mul(m, (1, 0, 0, 1, _f(child.get("x")), _f(child.get("y")))), transform(target.get("transform")))
                props = self.props(target, props)
                child, tag = target, target.tag.rsplit("}", 1)[-1]
            if tag not in SHAPES:
                return None
            seg = self.segments(tag, child)
            if seg and tag != "line":
                parts.append((_map(m, seg), props.get("clip-rule") == "evenodd"))
        return _united(parts)

    def bbox(self, el, tag: str, depth: int) -> tuple | None:
        """An element's bounding box in its own user space; None for text or nothing."""
        if tag in SHAPES:
            return _bounds(self.segments(tag, el))
        if tag == "image":
            x, y, w, h = (_f(el.get(k)) for k in ("x", "y", "width", "height"))
            return (x, y, x + w, y + h) if w > 0 and h > 0 else None
        if tag == "use":
            target = self.target(el)
            kids, shift = ([target] if target is not None else []), (1, 0, 0, 1, _f(el.get("x")), _f(el.get("y")))
        elif tag in ("g", "svg", "a", "switch", "symbol"):
            kids, shift = list(el), (1, 0, 0, 1, 0, 0)
        else:
            return None
        boxes = []
        for child in kids:
            if not isinstance(child.tag, str) or not child.tag.startswith(S) or depth > 40:
                continue
            name = child.tag[len(S):]
            if name in ("defs", "style", "title", "desc", "metadata", "clipPath", "mask"):
                continue
            self.count += 1
            if self.count > MAX_ELEMENTS:
                return None
            box = self.bbox(child, name, depth + 1)
            if box is None:
                return None
            boxes.append(_boxed(box, _mul(shift, transform(child.get("transform")))))
        return _join(boxes)

    def picture(self, href: str) -> tuple | None:
        """(bytes, width, height) of a PNG or JPEG data: URI; None for anything else."""
        if href not in self.pictures:
            found = None
            head = _DATA.match(href)
            if head:
                try:
                    data = base64.b64decode(href[head.end():])
                    with Image.open(io.BytesIO(data), formats=["PNG", "JPEG"]) as im:
                        limits.check_pixels(*im.size)
                        found = (data, *im.size)
                except Exception:  # noqa: BLE001 - damaged or huge: left out and counted
                    found = None
            self.pictures[href] = found
        return self.pictures[href]

    def image(self, el, props: dict, ops: list) -> None:
        got = self.picture(el.get(XLINK) or el.get("href") or "")
        said = {k: el.get(k) for k in ("x", "y", "width", "height")}
        if got is None or any(v and "%" in v for v in said.values()):
            self.note("SVG embedded pictures left out")
            return
        data, pw, ph = got
        x, y = _f(said["x"]), _f(said["y"])
        w, h = _f(said["width"], -1.0), _f(said["height"], -1.0)
        if said["width"] is None:
            w = h * pw / ph if said["height"] is not None else float(pw)
        if said["height"] is None:
            h = w * ph / pw
        if w <= 0 or h <= 0:
            return
        par = (el.get("preserveAspectRatio") or "").split()
        par = par[1:] if par[:1] == ["defer"] else par
        align = par[0] if par else "xMidYMid"
        ix, iy, iw, ih = x, y, w, h
        cut = False
        if align != "none":
            meet = len(par) < 2 or par[1] != "slice"
            k = min(w / pw, h / ph) if meet else max(w / pw, h / ph)
            iw, ih = pw * k, ph * k
            ix = x + (w - iw) * (0.5 if "xMid" in align else 1.0 if "xMax" in align else 0.0)
            iy = y + (h - ih) * (0.5 if "YMid" in align else 1.0 if "YMax" in align else 0.0)
            cut = not meet
        alpha = props.get("_alpha", 1.0)
        if alpha < 1:
            ops.append(("A+", alpha))
        if cut:
            ops.append(("Q+", x, y, w, h))
        ops.append(("I", ix, iy, iw, ih, data))
        if cut:
            ops.append(("Q-",))
        if alpha < 1:
            ops.append(("Q-",))

    def gradient(self, name: str | None) -> dict | None:
        """A gradient with what it takes from those it refers to: {"kind", "at": attributes, "stops": [(offset,
        "RRGGBB", opacity)]}."""
        chain: list = []
        seen: set = set()
        el = self.ids.get(name)
        while el is not None and el.tag in (S + "linearGradient", S + "radialGradient") and el not in seen and len(chain) < 16:
            seen.add(el)
            chain.append(el)
            ref = el.get(XLINK) or el.get("href") or ""
            el = self.ids.get(ref[1:]) if ref.startswith("#") else None
        if not chain:
            return None
        at: dict = {}
        for el in reversed(chain):
            at.update(el.attrib)
        stops: list = []
        for el in chain:
            for stop in el.findall(S + "stop")[:256]:
                props = self.props(stop, {})  # the style sheet and style="" go over the attributes
                said = {k: props.get(k) or stop.get(k) for k in ("stop-color", "stop-opacity")}
                text = str(stop.get("offset") or "0").strip()
                offset = _f(text) / (100 if text.endswith("%") else 1)
                stops.append((min(max(offset, stops[-1][0] if stops else 0.0), 1.0),
                              _color(said.get("stop-color") or "#000", {}) or "000000",
                              min(max(_f(said.get("stop-opacity"), 1.0), 0.0), 1.0)))
            if stops:
                break
        return {"kind": chain[0].tag[len(S):], "at": at, "stops": stops}

    def shading(self, value: str | None, segments: list, alpha: float) -> list | None:
        """The operations painting a shape's gradient fill; None when the fill is no gradient that can be painted so."""
        m = _URL.match(value or "")
        grad = self.gradient(m.group(1)) if m else None
        if grad is None or len(grad["stops"]) < 2:
            return None
        box = _bounds(segments)
        if box is None:
            return None
        at = grad["at"]
        own = transform(at.get("gradientTransform"))
        unit = at.get("gradientUnits") != "userSpaceOnUse"
        if unit:
            if box[2] <= box[0] or box[3] <= box[1]:
                return []  # no box to spread over: nothing is painted
            own = _mul((box[2] - box[0], 0, 0, box[3] - box[1], box[0], box[1]), own)
        a, b, c, d, e, f = own
        det = a * d - b * c
        if abs(det) < 1e-12:
            return None
        vw, vh = (1.0, 1.0) if unit else self.view
        across = 1.0 if unit else math.hypot(vw, vh) / math.sqrt(2)

        def length(key: str, of: float, default: float) -> float:
            text = (at.get(key) or "").strip()
            if not text:
                return default * of
            return _f(text) * (of / 100 if text.endswith("%") else 1.0)

        stops = grad["stops"]
        offsets = [s[0] for s in stops]
        for i in range(1, len(offsets)):  # a hard edge: two stops apart by a hair, so they keep their order
            offsets[i] = max(offsets[i], offsets[i - 1] + 0.0002)
        for i in range(len(offsets) - 1, -1, -1):
            offsets[i] = min(offsets[i], 1.0 - 0.0002 * (len(offsets) - 1 - i))
        colours = [(o, s[1]) for o, s in zip(offsets, stops, strict=True)]
        if grad["kind"] == "linearGradient":
            how = "axial"
            coords = [length("x1", vw, 0), length("y1", vh, 0), length("x2", vw, 1), length("y2", vh, 0)]
            flat = math.hypot(coords[2] - coords[0], coords[3] - coords[1]) < 1e-9
        else:
            how = "radial"
            cx, cy = length("cx", vw, 0.5), length("cy", vh, 0.5)
            r = length("r", across, 0.5)
            fx = length("fx", vw, cx / vw) if at.get("fx") else cx
            fy = length("fy", vh, cy / vh) if at.get("fy") else cy
            far = math.hypot(fx - cx, fy - cy)
            if far > 0.999 * r > 0:  # a focus outside the circle is brought to it
                fx, fy = cx + (fx - cx) * 0.999 * r / far, cy + (fy - cy) * 0.999 * r / far
            coords = [fx, fy, 0.0, cx, cy, r]
            flat = r <= 0
        if flat:
            return None
        if at.get("spreadMethod") in ("reflect", "repeat"):
            self.note("SVG repeating gradients painted once")
        fades = [s[2] for s in stops]
        if max(fades) - min(fades) > 0.01:
            self.note("SVG gradients that fade painted at one opacity")
        wide, high = box[2] - box[0], box[3] - box[1]  # a cover well past the shape, which clips it
        cover = [("m", box[0] - wide, box[1] - high), ("l", box[2] + wide, box[1] - high), ("l", box[2] + wide, box[3] + high),
                 ("l", box[0] - wide, box[3] + high), ("z",)]
        back = (d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det)
        shade = ("SH", _map(back, cover), how, coords, colours, alpha * sum(fades) / len(fades))
        return [("C+", segments), ("X+", *own), shade, ("X-",), ("Q-",)]

    def segments(self, tag: str, el) -> list:
        """A shape element's outline as path segments ([] for none)."""
        g = el.get
        if tag == "path":
            seg = path(g("d"))
        elif tag == "rect":
            x, y, w, h = _f(g("x")), _f(g("y")), _f(g("width")), _f(g("height"))
            if w <= 0 or h <= 0:
                return []
            rx = _f(g("rx"), _f(g("ry"), 0.0))
            ry = _f(g("ry"), rx)
            if rx > 0 or ry > 0:
                rx, ry = min(rx, w / 2), min(ry, h / 2)
                seg = [("m", x + rx, y), ("l", x + w - rx, y), *_arc_to_beziers(x + w - rx, y, rx, ry, 0, False, True, x + w, y + ry),
                       ("l", x + w, y + h - ry), *_arc_to_beziers(x + w, y + h - ry, rx, ry, 0, False, True, x + w - rx, y + h),
                       ("l", x + rx, y + h), *_arc_to_beziers(x + rx, y + h, rx, ry, 0, False, True, x, y + h - ry),
                       ("l", x, y + ry), *_arc_to_beziers(x, y + ry, rx, ry, 0, False, True, x + rx, y), ("z",)]
            else:
                seg = [("m", x, y), ("l", x + w, y), ("l", x + w, y + h), ("l", x, y + h), ("z",)]
        elif tag in ("circle", "ellipse"):
            cx, cy = _f(g("cx")), _f(g("cy"))
            rx = _f(g("r")) if tag == "circle" else _f(g("rx"))
            ry = _f(g("r")) if tag == "circle" else _f(g("ry"))
            if rx <= 0 or ry <= 0:
                return []
            seg = [("m", cx + rx, cy), *_arc_to_beziers(cx + rx, cy, rx, ry, 0, False, True, cx - rx, cy),
                   *_arc_to_beziers(cx - rx, cy, rx, ry, 0, False, True, cx + rx, cy), ("z",)]
        elif tag == "line":
            seg = [("m", _f(g("x1")), _f(g("y1"))), ("l", _f(g("x2")), _f(g("y2")))]
        elif tag in ("polyline", "polygon"):
            v = [float(n) for n in _NUM.findall(g("points") or "")]
            pts = list(zip(v[0::2], v[1::2], strict=False))
            if len(pts) < 2:
                return []
            seg = [("m", *pts[0]), *[("l", *p) for p in pts[1:]]]
            if tag == "polygon":
                seg.append(("z",))
        else:
            return []
        return seg

    def shape(self, tag: str, el, props: dict, ops: list) -> None:
        seg = self.segments(tag, el)
        if not seg:
            return
        alpha = props.get("_alpha", 1.0)
        fill = _color(props.get("fill", "#000"), self.styles) if tag not in ("line", "polyline") or props.get("fill") else None
        if tag == "polyline" and props.get("fill") is None:
            fill = None
        stroke = _color(props.get("stroke"), self.styles)
        fa = min(max(_f(props.get("fill-opacity"), 1.0), 0.0), 1.0) * alpha
        sa = min(max(_f(props.get("stroke-opacity"), 1.0), 0.0), 1.0) * alpha
        width = _f(props.get("stroke-width"), 1.0)
        dash = [float(v) for v in _NUM.findall(props.get("stroke-dasharray") or "")] or None
        cap = {"round": 1, "square": 2}.get(props.get("stroke-linecap", ""), 0)
        join = {"round": 1, "bevel": 2}.get(props.get("stroke-linejoin", ""), 0)
        if fill is not None:
            painted = self.shading(props.get("fill"), seg, fa)
            if painted is not None:
                ops += painted
                fill = None
        if stroke is not None and self.shaded(props.get("stroke")):
            self.note("SVG gradient strokes and text painted in one colour")
        if fill is not None or stroke is not None:
            ops.append(("PATH", seg, fill, stroke, max(width, 0.0), dash, fa, sa, cap, join))

    def shaded(self, value: str | None) -> bool:
        """Whether a paint names a gradient of more than one colour."""
        m = _URL.match(value or "")
        grad = self.gradient(m.group(1)) if m else None
        return grad is not None and len({stop[1:] for stop in grad["stops"]}) > 1

    def text(self, el, props: dict, ops: list) -> None:
        x, y = _f(el.get("x")), _f(el.get("y"))
        pieces = [(el.text or "", props, el)]
        for t in el:
            if isinstance(t.tag, str) and t.tag == S + "tspan":
                pieces.append((t.text or "", self.props(t, props), t))
            if t.tail:
                pieces.append((t.tail, props, None))
        for text, p, node in pieces:
            if node is not None and node is not el:
                if node.get("x") is not None:
                    x = _f(node.get("x"))
                if node.get("y") is not None:
                    y = _f(node.get("y"))
                x += _f(node.get("dx"))
                y += _f(node.get("dy"))
            text = re.sub(r"\s+", " ", text)
            if not text.strip():
                continue
            size = _f(p.get("font-size"), 16.0) or 16.0
            family = (p.get("font-family") or "Arial").split(",")[0].strip().strip("'\"")
            bold = str(p.get("font-weight", "")).lower() in ("bold", "bolder", "600", "700", "800", "900")
            italic = str(p.get("font-style", "")).lower() in ("italic", "oblique")
            fill = _color(p.get("fill", "#000"), self.styles)
            if self.shaded(p.get("fill")):
                self.note("SVG gradient strokes and text painted in one colour")
            got = self.measure(text, family, bold, italic, size)
            if got is None:
                continue
            width = sum(piece[3] for piece in got)
            anchor = p.get("text-anchor", "start")
            start = x - (width / 2 if anchor == "middle" else width if anchor == "end" else 0.0)
            if fill is not None:
                alpha = min(max(_f(p.get("fill-opacity"), 1.0), 0.0), 1.0) * p.get("_alpha", 1.0)
                if alpha < 1:
                    ops.append(("A+", alpha))
                at = start
                for face, glyphs, chars, wide in got:
                    ops.append(("T", at, y, face, size, glyphs, chars, fill, 0.0, 1.0))
                    at += wide
                if alpha < 1:
                    ops.append(("Q-",))
            x = start + width
