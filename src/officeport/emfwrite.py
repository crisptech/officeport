"""Writes a chart as a Windows enhanced metafile (.emf), for files that can only hold a picture of one: its lines, areas and
text stay vector and stay text. [MS-EMF]; coordinates in hundredths of a point, the device in hundredths of a millimetre."""

from __future__ import annotations

import math
import struct

from .fonts import Shaped

UNIT = 100  # logical units a point
DEVICE = 2540 / 72  # device units (hundredths of a millimetre) a point


def _ref(rgb: str | None) -> int:
    v = int(rgb or "000000", 16)
    return (v & 0xFF) << 16 | v & 0xFF00 | v >> 16


class Emf:
    def __init__(self, width: float, height: float):
        self.width, self.height = width, height
        self.records: list[bytes] = []
        self.handles: dict = {}  # what an object is -> its handle
        self.selected: dict = {}
        self.color = None
        self.add(17, struct.pack("<I", 8))  # SETMAPMODE: anisotropic
        self.add(9, struct.pack("<ii", self.at(width), self.at(height)))  # SETWINDOWEXTEX
        self.add(11, struct.pack("<ii", *self.device()))  # SETVIEWPORTEXTEX
        self.add(18, struct.pack("<I", 1))  # SETBKMODE: transparent
        self.add(22, struct.pack("<I", 24))  # SETTEXTALIGN: on the baseline

    @staticmethod
    def at(v: float) -> int:
        return round(min(max(v, -1e6), 1e6) * UNIT)

    def device(self) -> tuple[int, int]:
        return max(round(self.width * DEVICE), 1), max(round(self.height * DEVICE), 1)

    def add(self, kind: int, body: bytes = b"") -> None:
        body += b"\0" * (-len(body) % 4)
        self.records.append(struct.pack("<II", kind, len(body) + 8) + body)

    def select(self, what: str, key, kind: int, make) -> None:
        """Selects an object, made the first time it is asked for."""
        if self.selected.get(what) == key:
            return
        if (what, key) not in self.handles:
            self.handles[what, key] = len(self.handles) + 1
            self.add(kind, struct.pack("<I", self.handles[what, key]) + make())
        self.add(37, struct.pack("<I", self.handles[what, key]))
        self.selected[what] = key

    def pen(self, rgb: str | None, width: float = 0.0) -> None:
        if rgb is None:
            style = (5, 0, 0)  # PS_NULL
        else:
            style = (0x10000 | 0x200 | 0x2000, max(self.at(width), 1), _ref(rgb))  # geometric, flat ends, mitred
        self.select("pen", style, 95, lambda: struct.pack("<IIIIIIIIII", 0, 0, 0, 0, style[0], style[1], 0, style[2], 0, 0))

    def brush(self, rgb: str | None) -> None:
        style = (1, 0) if rgb is None else (0, _ref(rgb))
        self.select("brush", style, 39, lambda: struct.pack("<III", *style, 0))

    def points(self, kind: int, points: list) -> None:
        pts = [(self.at(x), self.at(y)) for x, y in points]
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        self.add(kind, struct.pack("<iiiiI", min(xs), min(ys), max(xs), max(ys), len(pts)) + b"".join(struct.pack("<ii", *p) for p in pts))

    def line(self, x1: float, y1: float, x2: float, y2: float, width: float, rgb: str | None) -> None:
        self.pen(rgb or "000000", width)
        self.points(4, [(x1, y1), (x2, y2)])

    def polygon(self, points: list, fill: str | None, line: str | None, width: float) -> None:
        self.pen(line, width)
        self.brush(fill)
        self.points(3, points)

    def text(self, x: float, baseline: float, chars: str, steps: list, face: str, size: float, bold: bool, rgb: str | None,
             turn: float = 0.0) -> None:
        """A string with how far each character moves on, in points; `turn` in degrees counterclockwise."""
        chars = chars[:4000]
        tenths = round(turn * 10) % 3600
        key = (face[:31], self.at(size), bold, tenths)
        name = key[0].encode("utf-16-le")
        self.select("font", key, 82, lambda: (struct.pack("<iiiiiBBBBBBBB", -key[1], 0, tenths, tenths, 700 if bold else 400, 0, 0, 0, 1, 0, 0, 0, 0)
                                              + name.ljust(64, b"\0")).ljust(320, b"\0"))
        if self.color != rgb:
            self.add(24, struct.pack("<I", _ref(rgb)))
            self.color = rgb
        units = chars.encode("utf-16-le")
        moves: list[int] = []
        for ch, step in zip(chars, steps, strict=True):
            moves += [self.at(step)] + [0] * (len(ch.encode("utf-16-le")) // 2 - 1)
        text = units + b"\0" * (-len(units) % 4)
        self.add(84, struct.pack("<iiiiIff", 0, 0, -1, -1, 2, 1.0, 1.0)
                 + struct.pack("<iiIIIiiiiI", self.at(x), self.at(baseline), len(units) // 2, 76, 0, 0, 0, -1, -1, 76 + len(text))
                 + text + b"".join(struct.pack("<i", m) for m in moves))

    def data(self) -> bytes:
        self.add(14, struct.pack("<III", 0, 16, 20))  # EOF
        right, bottom = self.device()
        size = 108 + sum(map(len, self.records))
        head = struct.pack("<II", 1, 108) + struct.pack("<iiiiiiii", 0, 0, right - 1, bottom - 1, 0, 0, right, bottom)
        head += struct.pack("<4sIIIHHIII", b" EMF", 0x10000, size, len(self.records) + 1, len(self.handles) + 1, 0, 0, 0, 0)
        head += struct.pack("<iiii", 25400, 25400, 254, 254) + struct.pack("<III", 0, 0, 0) + struct.pack("<ii", 254000, 254000)
        return head + b"".join(self.records)


def chart(what, width: float, height: float, fonts) -> bytes:
    """A chart (officeport.chart.Chart) of that size as an .emf; `fonts` (a fonts.FontBook) measures its text."""
    from . import chart as charts

    emf = Emf(width, height)

    def text(chars: str, style) -> tuple:
        face = fonts.face(style.font or "Calibri", style.bold, False)
        pieces = fonts.line(chars, face, style.bold)
        width = sum(p[3] * style.size / p[0].upm for p in pieces)
        out, steps = "", []  # how far each character moves on: the first of a syllable or a ligature all of it
        for own, glyphs, said, _units, advances in pieces:
            k, step = style.size / own.upm, 0.0
            words = glyphs.words if isinstance(glyphs, Shaped) else said
            for i, (word, a) in enumerate(zip(words, advances, strict=True)):
                step += a * k
                if i + 1 == len(words) or words[i + 1]:
                    word = next(w for w in reversed(words[:i + 1]) if w)
                    steps += [step] + [0.0] * (len(word) - 1)
                    out += word
                    step = 0.0
        if out != chars:  # right-to-left text, in display order: whoever draws it puts it in order again
            out, steps = chars, [width / max(len(chars), 1)] * len(chars)
        return width, face.ascent * style.size, face.descent * style.size, \
            lambda x, baseline: [("text", x, baseline, out, steps, style)]

    emf.polygon([(0, 0), (width, 0), (width, height), (0, height)], "FFFFFF", None, 0.0)
    with charts.themed(what.colors):
        ops = charts.draw(what, width, height, text)
    turned = None  # what the text that follows is turned and moved by
    for op in ops:
        if op[0] == "X+":
            turned = op[1:]
        elif op[0] == "X-":
            turned = None
        elif op[0] == "R":
            _k, x, y, w, h, rgb = op
            emf.polygon([(x, y), (x + w, y), (x + w, y + h), (x, y + h)], rgb, None, 0.0)
        elif op[0] == "L":
            emf.line(*op[1:])
        elif op[0] == "P":
            _k, x, y, points, fill, line, line_width = op
            if len(points) > 1:
                emf.polygon([(x + px, y + py) for px, py in points], fill, line, line_width)
        elif op[0] == "text":
            _k, x, y, chars, steps, style = op
            turn = 0.0
            if turned:
                a, b, c, d, e, f = turned
                x, y, turn = a * x + c * y + e, b * x + d * y + f, math.degrees(math.atan2(-b, a))
            if chars.strip():
                emf.text(x, y, chars, steps, style.font or "Calibri", style.size, style.bold, style.color, turn)
    return emf.data()
