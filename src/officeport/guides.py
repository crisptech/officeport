"""The outlines of Office's older shapes: points that may be results of formulas ([MS-ODRAW] 2.2.55, 2.3.6; VML's v:formulas
and path, ECMA-376 Part 4, 14.1.2.6, 14.2.1.6), and their adjustments turned into the ones DrawingML's shapes take."""

from __future__ import annotations

import hashlib
import math
import re
import struct

from . import ppt
from .pptx import A

E = ppt.E
FORMULAS = ("sum", "prod", "mid", "abs", "min", "max", "if", "mod", "atan2", "sin", "cos", "cosatan2", "sinatan2", "sqrt",
            "sumangle", "ellipse", "tan")
MAX_FORMULAS = 1024
LIMIT = 1e9
FD = math.pi / (180.0 * 65536.0)  # angles are in 65,536ths of a degree


def formula(name: str, a: float, b: float, c: float) -> float:
    try:
        v = {"val": lambda: a, "sum": lambda: a + b - c, "prod": lambda: a * b / c, "mid": lambda: (a + b) / 2,
             "abs": lambda: abs(a), "min": lambda: min(a, b), "max": lambda: max(a, b), "if": lambda: b if a > 0 else c,
             "mod": lambda: math.sqrt(a * a + b * b + c * c), "atan2": lambda: math.atan2(b, a) / FD,
             "sin": lambda: a * math.sin(b * FD), "cos": lambda: a * math.cos(b * FD),
             "cosatan2": lambda: a * math.cos(math.atan2(c, b)), "sinatan2": lambda: a * math.sin(math.atan2(c, b)),
             "sqrt": lambda: math.sqrt(a), "sumangle": lambda: a + b * 65536 - c * 65536,
             "ellipse": lambda: c * math.sqrt(1 - (a / b) ** 2), "tan": lambda: a * math.tan(b * FD)}[name]()
    except (ValueError, ZeroDivisionError, OverflowError, KeyError):
        return 0.0
    return v if -LIMIT < v < LIMIT else 0.0


def binary(blob, adjust: list, space: tuple) -> list:
    """The results of a .doc's formulas (pGuides). `space`: the outline's left, top, width and height."""
    if not isinstance(blob, bytes | bytearray) or len(blob) < 6:
        return []
    n, _alloc, cb = struct.unpack_from("<HHH", blob, 0)
    if cb != 8:
        return []
    left, top, w, h = space
    fixed = {0x0140: left + w / 2, 0x0141: top + h / 2, 0x0142: w, 0x0143: h, 0x01BF: 1.0, 0x01FF: 1.0,
             **{0x0147 + k: v for k, v in enumerate(adjust)}}
    out: list = []
    for k in range(min(n, (len(blob) - 6) // cb, MAX_FORMULAS)):
        op, *params = struct.unpack_from("<Hhhh", blob, 6 + k * 8)
        values = []
        for bit, p in zip((0x2000, 0x4000, 0x8000), params, strict=True):
            if op & bit:
                p &= 0xFFFF
                values.append(out[p - 0x400] if 0x400 <= p < 0x400 + len(out) else fixed.get(p, 0.0))
            else:
                values.append(float(p))
        kind = op & 0x1FFF
        out.append(formula(FORMULAS[kind], *values) if kind < len(FORMULAS) else 0.0)
    return out


def written(formulas: list, adjust: list, w: float, h: float) -> list:
    """The results of VML's formulas ("sum width 0 #0")."""
    names = {"width": w, "height": h, "xcenter": w / 2, "ycenter": h / 2, "hasstroke": 1.0, "hasfill": 1.0,
             "pixellinewidth": 1.0, "pixelwidth": w, "pixelheight": h, "emuwidth": w, "emuheight": h, "emuwidth2": w / 2,
             "emuheight2": h / 2}
    out: list = []
    for text in formulas[:MAX_FORMULAS]:
        parts = (text or "").lower().split()
        values = []
        for p in parts[1:4]:
            if p[:1] in "#@" and p[1:].isdigit():
                known, k = adjust if p[0] == "#" else out, int(p[1:])
                values.append(known[k] if k < len(known) else 0.0)
            elif p in names:
                values.append(names[p])
            else:
                values.append(float(p) if re.fullmatch(r"-?\d{1,12}(\.\d*)?", p) else 0.0)
        values += [0.0] * (3 - len(values))
        out.append(formula(parts[0], *values) if parts else 0.0)
    return out


class Pen:
    """Builds a DrawingML outline in a space of w by h, from (left, top)."""

    def __init__(self, left: float, top: float, w: float, h: float):
        self.left, self.top, self.w, self.h = left, top, max(w, 1), max(h, 1)
        self.at = (left, top)
        self.paths: list = []
        self.drawn = 0
        self.start()

    def start(self) -> None:
        self.path = E(A + "path", {"w": round(self.w), "h": round(self.h)})

    def end(self) -> None:
        """Ends a sub-outline that is filled and drawn by itself."""
        if len(self.path):
            self.paths.append(self.path)
        self.start()

    def add(self, tag: str, *points) -> None:
        self.path.append(E(A + tag, None, *(E(A + "pt", {"x": round(x - self.left), "y": round(y - self.top)}) for x, y in points)))
        if points:
            self.at = points[-1]
        self.drawn += 1

    def move(self, p) -> None:
        self.add("moveTo", p)

    def line(self, p) -> None:
        self.add("lnTo", p) if len(self.path) else self.move(p)

    def curve(self, a, b, c) -> None:
        if not len(self.path):
            self.move(self.at)
        self.add("cubicBezTo", a, b, c)

    def close(self) -> None:
        if len(self.path):
            self.add("close")

    def quarter(self, p, across: bool) -> None:
        """A quarter of an ellipse to p, setting out sideways or up/down."""
        (x0, y0), (x1, y1), k = self.at, p, 0.5522847498
        if across:
            self.curve((x0 + (x1 - x0) * k, y0), (x1, y1 - (y1 - y0) * k), p)
        else:
            self.curve((x0, y0 + (y1 - y0) * k), (x1 - (x1 - x0) * k, y1), p)

    def arc(self, cx: float, cy: float, rx: float, ry: float, start: float, swing: float, join: bool) -> None:
        """Part of an ellipse, its angles in radians, clockwise on the page; joined to what is drawn, or by itself."""
        swing = max(-2 * math.pi, min(2 * math.pi, swing))
        first = (cx + rx * math.cos(start), cy + ry * math.sin(start))
        self.line(first) if join else self.move(first)
        parts = max(1, math.ceil(abs(swing) / (math.pi / 2) - 1e-9))
        step = swing / parts
        k = 4 / 3 * math.tan(step / 4)
        for _ in range(parts):
            end = start + step
            c0, s0, c1, s1 = math.cos(start), math.sin(start), math.cos(end), math.sin(end)
            self.curve((cx + rx * (c0 - k * s0), cy + ry * (s0 + k * c0)), (cx + rx * (c1 + k * s1), cy + ry * (s1 - k * c1)),
                       (cx + rx * c1, cy + ry * s1))
            start = end

    def boxed_arc(self, a, b, start, end, clockwise: bool, join: bool) -> None:
        """The part of the ellipse in the box a-b between the directions of two points."""
        cx, cy, rx, ry = (a[0] + b[0]) / 2, (a[1] + b[1]) / 2, abs(b[0] - a[0]) / 2, abs(b[1] - a[1]) / 2
        if not rx or not ry:
            self.line(end)
            return
        t0, t1 = (math.atan2((p[1] - cy) / ry, (p[0] - cx) / rx) for p in (start, end))
        swing = (t1 - t0) % (2 * math.pi)
        if not clockwise:
            swing -= 2 * math.pi
        elif not swing:
            swing = 2 * math.pi
        self.arc(cx, cy, rx, ry, t0, swing, join)

    def geometry(self):
        self.end()
        if not self.paths:
            return None
        return E(A + "custGeom", None, E(A + "avLst"), E(A + "gdLst"), E(A + "rect", {"l": "0", "t": "0", "r": "r", "b": "b"}),
                 E(A + "pathLst", None, *self.paths))


# older shapes no newer one looks like: Word writes these outlines into its VML
LEGACY = {
    8: ("m,l@0,21600@1,21600,21600,xe", ("val #0", "sum width 0 #0"), (5400,)),
    23: ("m,10800qy10800,,21600,10800,10800,21600,,10800xm@0,10800qy10800@2@1,10800,10800@0@0,10800xe",
         ("val #0", "sum width 0 #0", "sum height 0 #0"), (5400,)),
    57: ("m,10800qy10800,,21600,10800,10800,21600,,10800xar@0@0@16@16@12@14@15@13xar@0@0@16@16@13@15@14@12xe",
         ("val #0", "prod @0 2 1", "sum 21600 0 @1", "prod @2 @2 1", "prod @0 @0 1", "sum @3 0 @4", "prod @5 1 8", "sqrt @6",
          "prod @4 1 8", "sqrt @8", "sum @7 @9 0", "sum @7 0 @9", "sum @10 10800 0", "sum 10800 0 @10", "sum @11 10800 0",
          "sum 10800 0 @11", "sum 21600 0 @0"), (2700,)),
    74: (("m10860,2187c10451,1746,9529,1018,9015,730,7865,152,6685,,5415,,4175,152,2995,575,1967,1305,1150,2187,575,3222,242,4220,"
          ",5410,242,6560,575,7597l10860,21600,20995,7597v485,-1037,605,-2187,485,-3377c21115,3222,20420,2187,19632,1305,18575,575,"
          "17425,152,16275,,15005,,13735,152,12705,730v-529,288,-1451,1016,-1845,1457xe"), (), ()),
    76: ("m10800,l@0@2@1@2@1@1@2@1@2@0,,10800@2@3@2@4@1@4@1@5@0@5,10800,21600@3@5@4@5@4@4@5@4@5@3,21600,10800@5@0@5@1@4@1@4@2@3@2xe",
         ("val #0", "val #1", "val #2", "sum 21600 0 #0", "sum 21600 0 #1", "sum 21600 0 #2"), (6480, 8640, 4320)),
}


def legacy(kind: int, adjust: list):
    """The outline of a numbered shape that DrawingML has no equal of; None for the others."""
    if kind not in LEGACY:
        return None
    path, formulas, own = LEGACY[kind]
    adjust = [adjust[k] if k < len(adjust) and adjust[k] is not None else v for k, v in enumerate(own)]
    return vml_path(path, written(formulas, adjust, 21600, 21600), (0, 0), 21600, 21600)


COMMANDS = re.compile(r"(nf|ns|ae|al|at|ar|wa|wr|qx|qy|qb|h[a-i]|[mlcxetrv])([^a-z]*)")


def vml_path(text: str, results: list, origin: tuple, w: float, h: float, stretch=None):
    """A VML path as a DrawingML outline. `stretch`: (extra width, extra height, x, y): room added past a point (limo)."""
    pen = Pen(*origin, w + (stretch[0] if stretch else 0), h + (stretch[1] if stretch else 0))

    def value(part: str) -> float:
        part = part.strip()
        if part[:1] == "@" and part[1:].isdigit():
            return results[int(part[1:])] if int(part[1:]) < len(results) else 0.0
        return float(part) if re.fullmatch(r"-?\d{1,10}(\.\d*)?", part) else 0.0

    def point(x: float, y: float) -> tuple:
        if stretch:
            x += stretch[0] * ((x > stretch[2]) + (x == stretch[2]) / 2)
            y += stretch[1] * ((y > stretch[3]) + (y == stretch[3]) / 2)
        return x, y

    raw = origin
    fill = stroke = True
    for name, args in COMMANDS.findall(text.lower())[:20000]:
        args = re.sub(r"(?<=\d)(?=[-@])", ",", re.sub(r"\s+", ",", re.sub(r"\s*,\s*", ",", args.strip())))
        nums = [value(v) for v in args.split(",")] if args else []
        if len(nums) % 2 and name not in ("x", "e", "nf", "ns"):
            nums.append(0.0)
        pairs = list(zip(nums[0::2], nums[1::2], strict=False))
        if name in "tm" and pairs:
            raw = pairs[0] if name == "m" else (raw[0] + pairs[0][0], raw[1] + pairs[0][1])
            pen.move(point(*raw))
        elif name in ("l", "r"):
            for p in pairs:
                raw = p if name == "l" else (raw[0] + p[0], raw[1] + p[1])
                pen.line(point(*raw))
        elif name in ("c", "v"):
            for k in range(0, len(pairs) - 2, 3):
                three = pairs[k:k + 3] if name == "c" else [(raw[0] + x, raw[1] + y) for x, y in pairs[k:k + 3]]
                raw = three[-1]
                pen.curve(*(point(*p) for p in three))
        elif name in ("qx", "qy"):
            for k, p in enumerate(pairs):
                raw = p
                pen.quarter(point(*p), (name == "qx") != bool(k % 2))
        elif name == "qb":
            for k in range(0, len(pairs) - 1, 2):
                (x0, y0), (cx, cy), (x1, y1) = pen.at, point(*pairs[k]), point(*pairs[k + 1])
                pen.curve((x0 + (cx - x0) * 2 / 3, y0 + (cy - y0) * 2 / 3), (x1 + (cx - x1) * 2 / 3, y1 + (cy - y1) * 2 / 3), (x1, y1))
                raw = pairs[k + 1]
        elif name in ("at", "ar", "wa", "wr"):
            for k in range(0, len(pairs) - 3, 4):
                pen.boxed_arc(*(point(*p) for p in pairs[k:k + 4]), name[0] == "w", name in ("at", "wa"))
                raw = pairs[k + 3]
        elif name in ("ae", "al"):
            for k in range(0, len(pairs) - 2, 3):
                (cx, cy), (rx, ry), (start, swing) = pairs[k:k + 3]
                pen.arc(*point(cx, cy), rx, ry, -start * FD, -swing * FD, name == "ae")
                raw = pen.at
        elif name == "x":
            pen.close()
        elif name == "nf":
            fill = False
        elif name == "ns":
            stroke = False
        elif name == "e":
            _mark(pen, fill, stroke)
            fill = stroke = True
        if pen.drawn > 60000:
            break
    _mark(pen, fill, stroke)
    return pen.geometry()


def _mark(pen: Pen, fill: bool, stroke: bool) -> None:
    if not fill:
        pen.path.set("fill", "none")
    if not stroke:
        pen.path.set("stroke", "0")
    pen.end()


def limo(value: str | None, w: float, h: float, width: float, height: float) -> tuple | None:
    """How a path stretches at its limo point to keep its corners round in a box of width by height."""
    nums = re.findall(r"-?\d+", value or "")
    if len(nums) != 2 or not width or not height or width == height:
        return None
    return (w * max(width / height, 1) - w, h * max(height / width, 1) - h, float(nums[0]), float(nums[1]))


def adjustments(kind: int, a: list, width: float, height: float) -> list | None:
    """DrawingML's adjustments (name, value) of a numbered shape, from its older ones (in 21,600ths of its box; None where
    the shape's own are used). None: the shape is drawn as it is by default."""
    short = min(width, height) or 1.0
    along, down = width / short, height / short

    def u(k: int, default: float) -> float:
        return (a[k] if k < len(a) and a[k] is not None else default) / 21600.0

    if all(v is None for v in a):
        return None
    single = {2: 3600, 10: 6326, 11: 5400, 16: 5400, 21: 3600, 84: 2700, 97: 2700, 98: 2700, 183: 5400,
              184: 10800, 185: 3600, 186: 1800, 176: 2700, 5: 10800, 34: 10800, 38: 10800}
    out: list
    if kind in single:
        out = [u(0, single[kind])]
    elif kind in (7, 9):
        out = [u(0, 5400) * along]
    elif kind in (13, 93, 94):
        out = [1 - 2 * u(1, 5400), (1 - u(0, 16200)) * along]
    elif kind == 66:
        out = [1 - 2 * u(1, 5400), u(0, 5400) * along]
    elif kind == 67:
        out = [1 - 2 * u(1, 5400), (1 - u(0, 16200)) * down]
    elif kind == 68:
        out = [1 - 2 * u(1, 5400), u(0, 5400) * down]
    elif kind == 69:
        out = [1 - 2 * u(1, 5400), u(0, 4320) * along]
    elif kind == 70:
        out = [1 - 2 * u(0, 5400), u(1, 4320) * down]
    elif kind in (15, 55):
        out = [(1 - u(0, 16200)) * along]
    elif kind == 22:
        out = [u(0, 5400) * down]
    elif kind == 65:
        out = [1 - u(0, 18900)]
    elif kind in (85, 86):
        out = [u(0, 1800) * down]
    elif kind in (87, 88):
        out = [u(0, 1800) * down, u(1, 10800)]
    elif kind == 96:
        out = [u(0, 17520) - 16515 / 21600]
    elif kind in (61, 62, 63, 106):
        out = [u(0, 1350) - 0.5, u(1, 25920) - 0.5] + ([0.16667] if kind == 62 else [])
    elif kind in (35, 36, 39, 40):
        out = [u(k, 10800) for k in range(3 if kind in (36, 40) else 2)]
    elif kind in (64, 188):
        out = [u(0, 2809 if kind == 64 else 1404), u(1, 10800) - 0.5]
    elif kind in (58, 59, 60, 92, 187):
        out = [0.5 - u(0, {58: 2538, 187: 8100}.get(kind, 2700))]
    elif kind in range(41, 53) or kind in range(178, 182):
        if any(v is None for v in a[:4]) or len(a) < 4:
            return None
        count = {42: 6, 45: 6, 48: 6, 51: 6, 43: 8, 46: 8, 49: 8, 52: 8}.get(kind, 4)
        if len([v for v in a if v is not None]) < count:
            return None
        out = [v / 21600.0 for v in reversed(a[:count])]
    else:
        return None
    names = ["adj"] if len(out) == 1 and kind not in (34, 38) else [f"adj{k + 1}" for k in range(len(out))]
    return [(name, round(v * 100000)) for name, v in zip(names, out, strict=True)]


OLD_DEFAULTS = {13: (16200, 5400), 66: (5400, 5400), 67: (16200, 5400), 68: (5400, 5400), 69: (4320, 5400), 70: (5400, 4320),
                93: (16200, 5400), 94: (16200, 5400), 15: (16200,), 55: (16200,), 61: (1350, 25920), 62: (1350, 25920),
                63: (1350, 25920), 85: (1800,), 86: (1800,), 87: (1800,), 88: (1800,), 64: (2809,), 65: (18900,), 96: (17520,)}


TURNED = {19: "arc", 95: "blockArc", 99: "circularArrow"}  # their first two are 16.16 numbers: angles, the ring's its width


def _low_half(v: int) -> int | None:
    """The lower 16 bits of the DrawingML value that such a number was made of, which is all it keeps; None: of none."""
    n = v / (65536 * 0.216)
    return round(n) % 65536 if abs(n - round(n)) < 0.001 else None


def _angle(low: int, own: int) -> int:
    """The angle with these lower 16 bits: one of whole degrees (there are never two), or the nearest to the shape's own."""
    whole = next((k * 60000 for k in range(360) if k * 60000 % 65536 == low), None)
    return whole if whole is not None else own + (low - own + 32768) % 65536 - 32768


def in_todays_measure(kind: int, a: list) -> bool | None:
    """Whether a numbered shape's adjustments can only be DrawingML's own, in 21,600ths: so LibreOffice saves the shapes of
    a .pptx, though it saves its own in the old measure. None: they could be either."""
    first, second = (a[k] if k < len(a) and a[k] is not None else None for k in (0, 1))
    if first is None and second is None:
        return None
    if kind == 17:  # which no other writer uses
        return True
    if kind in TURNED:
        return all(_low_half(v) is not None for v in (first, second) if v is not None)
    old = OLD_DEFAULTS.get(kind)
    if old is not None and all(v in (None, want) for v, want in zip((first, second), old, strict=False)):
        return False
    if kind in (13, 66, 67, 68, 69, 93, 94):
        return True if (second or 0) >= 10800 else None  # an arrow without a shaft in the old one
    if kind == 70:
        return True if (first or 0) >= 10800 else None
    if kind in (85, 86, 87, 88):
        return True if first == 1799 else None  # 8.333 %, its end cut off
    if kind in (61, 62, 63):
        return True if first in (-4499, -4500) and second == 13500 else None
    return None


def todays(name: str, a: list) -> list | None:
    """The adjustments of a preset held in 21,600ths of what DrawingML writes."""
    from . import _presets

    listed = _presets.DEFS.get("downArrow" if name == "upArrow" else name, "")  # the standard's file has no upArrow
    own = re.findall(r'<gd name="(\w+)" fmla="val (-?\d+)"', listed.partition("</avLst>")[0]) if "</avLst>" in listed else []
    out = []
    for k, ((n, usual), v) in enumerate(zip(own, a, strict=False)):
        if v is None:
            continue
        low = _low_half(v) if name in TURNED.values() and k < 2 else None
        if low is None:
            value = round(v / 0.216)
        else:
            value = low if name == "circularArrow" and k == 0 else _angle(low, int(usual))
        out.append((n, value))
    return out or None


def preset(name: str, values: list | None):
    return E(A + "prstGeom", {"prst": name}, E(A + "avLst", None, *(E(A + "gd", {"name": n, "fmla": f"val {v}"}) for n, v in values or ())))

# LibreOffice saves a preset that has no old shape type as type 0xFFF with its outline as formulas, its arcs lost on
# the way (a pie comes out as a thin triangle). Which preset it was is still told by those formulas: the segments, each
# formula's operation and which formulas it refers to (the constants among them hold the shape's size). The table was
# made by saving every preset of the standard from .pptx to .ppt with LibreOffice; chartPlus and chartX give the same
# formulas and are not in it (nor are the few saved without formulas). The adjustments are saved as DrawingML writes them.
_BY_FORMULAS = {
    "7a35c266be09a4dd": "chord", "25a3c2def743c813": "cloud",
    "d14d06457a5fcf0e": "corner", "40f9279c4287c579": "cornerTabs", "1e2acc911b58bef3": "decagon",
    "8510be2ddb4c128d": "diagStripe", "cbce9fa4420f2092": "dodecagon", "98912afee199e6be": "frame",
    "bf9970d38d22e4d1": "funnel", "c52c5a5bd7d803fd": "gear6",
    "cd7347d0dd062db9": "halfFrame", "bd2f840c8fdd115a": "heptagon",
    "422b97953500debd": "leftRightRibbon",
    "b1bccc7e82d4a2aa": "lineInv", "830bc622e005ad54": "mathDivide", "870c9f5e40938322": "mathEqual",
    "5389ad7abcb18b38": "mathMinus", "9c8106fe9833ab9c": "mathMultiply", "89ecbc91925f5ec2": "mathNotEqual",
    "3827b460badde501": "mathPlus", "186481830216bd91": "nonIsoscelesTrapezoid", "945906fe4433e7bf": "pie",
    "e3a980292de46f94": "pieWedge", "d1c27d5572d315a7": "plaqueTabs", "ee8d94c7bb3869e5": "round1Rect",
    "98f3057865d89500": "round2DiagRect", "bf226b44c2664b5d": "round2SameRect", "fe96d38f5ab452fd": "snip1Rect",
    "7798346b0dfa1fbb": "snip2DiagRect", "3cdcd2ba31c7715f": "snip2SameRect", "2794ae10d4e937bf": "snipRoundRect",
    "882664e5fe17ebf8": "squareTabs", "ddb7dda4fca8f03a": "star10", "e695cec8b341d45c": "star12",
    "409f50100d3bbaea": "star6", "19b8e0a40a2b6137": "star7", "fe65e263407eaf03": "swooshArrow",
    "60f9ab5ba4fc0831": "teardrop",
}


def from_formulas(segments: bytes, formulas: bytes, adjust: list):
    """The preset (its a:prstGeom) a shape of LibreOffice's formulas was, or None."""
    h = hashlib.sha1(segments[6:])
    for at in range(6, len(formulas) - 7, 8):
        op, *args = struct.unpack_from("<4H", formulas, at)
        h.update(struct.pack("<H", op))
        for k, v in enumerate(args):
            if op & (0x2000 << k):
                h.update(struct.pack("<H", v))
    name = _BY_FORMULAS.get(h.hexdigest()[:16])
    if name is None:
        return None
    from . import _presets

    listed = _presets.DEFS[name]
    own = re.findall(r'<gd name="(\w+)"', listed.partition("</avLst>")[0]) if "</avLst>" in listed else []
    return preset(name, [(n, v) for n, v in zip(own, adjust, strict=False) if v is not None])
