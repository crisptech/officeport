"""The pictures, charts, shapes and text boxes over a sheet's cells written out: what the two writers share (where each
stands, its picture bytes, the notes) and SpreadsheetML's drawing parts (ECMA-376 Part 1, 20.5). OpenDocument's frames
are in drawods.py.

An object's box is worked out in points from the sheet's top left, not turned; a turned one is written with the anchor
that covers it lying down, as Excel does."""

from __future__ import annotations

import copy
import hashlib
import xml.etree.ElementTree as ET
from bisect import bisect_right
from collections import Counter
from dataclasses import dataclass, replace

from .. import drawn, pptxwrite, shapes
from ..common import sniff
from .chartrefs import Linker
from .model import MAX_COLS, MAX_ROWS, Sheet, Workbook

A = shapes.A
P = shapes.P
XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
ET.register_namespace("xdr", XDR[1:-1])

LEFT_OUT = "Charts, pictures and shapes left out"  # the readers' note, taken back for what is written
CHART_VALUES = "Charts written with their values, not linked to the cells"
UNPRINTED = "Hidden and unprintable drawings over cells left out"
EMU = 12700
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
_DRAWING_CT = "application/vnd.openxmlformats-officedocument.drawing+xml"
_CHART_CT = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"


def turned_over(turn: float) -> bool:
    """Whether an object lies on its side: its anchor covers it lying down."""
    return 45 <= turn % 180 < 135


def _swapped(box: tuple) -> tuple:
    x, y, w, h = box
    return x + (w - h) / 2, y + (h - w) / 2, h, w


class Line:
    """Where the columns (or rows) of a sheet begin, in points; hidden ones take no room."""

    def __init__(self, sizes: dict, hidden: set, usual: float, limit: int, rest: int | None = None):
        self.usual, self.limit = usual, limit
        self.rest = limit if rest is None else rest  # the first of those hidden to the end
        odd = {i: 0.0 if i in hidden else sizes.get(i, usual) for i in set(sizes) | hidden}
        self.odd = odd
        self.at = sorted(odd)
        self.more = [0.0]
        for i in self.at:
            self.more.append(self.more[-1] + odd[i] - usual)

    def size(self, i: int) -> float:
        return self.odd.get(i, self.usual) if i < self.rest else 0.0

    def start(self, i: int) -> float:
        i = min(i, self.rest)
        return i * self.usual + self.more[bisect_right(self.at, i - 1)]

    def find(self, x: float) -> tuple[int, float]:
        """(the column or row x lies in, how far into it)."""
        lo, hi = 0, max(min(self.limit, self.rest) - 1, 0)
        while lo < hi:
            mid = (lo + hi + 1) // 2
            if self.start(mid) <= x:
                lo = mid
            else:
                hi = mid - 1
        return lo, max(x - self.start(lo), 0.0)


@dataclass
class Item:
    """One object to write: its drawing, its box before it is turned, the turn, the corners of its anchor as markers
    ((row, offset, column, offset) in points) or a size from the first corner."""
    d: object
    box: tuple
    turn: float
    start: tuple
    end: tuple | None
    size: tuple | None
    anchor: tuple  # (start, end, size) of the whole anchor, a group's for a member
    frame: tuple  # and its box


class Grid:
    def __init__(self, sheet: Sheet, width: float):
        self.cols = Line(sheet.col_widths, sheet.col_hidden, sheet.default_width or width, MAX_COLS)
        self.rows = Line(sheet.row_heights, sheet.row_hidden, sheet.default_height or sheet.usual_height or 15.0, MAX_ROWS, sheet.rest_hidden)

    def marker(self, place: tuple, shares: bool) -> tuple:
        """A corner with its offsets in points."""
        row, down, col, along = place
        if shares:
            return row, down * self.rows.size(row), col, along * self.cols.size(col)
        return row, down, col, along

    def point(self, marker: tuple) -> tuple[float, float]:
        row, down, col, along = marker
        return (self.cols.start(col) + min(along, self.cols.size(col)),
                self.rows.start(row) + min(down, self.rows.size(row)))

    def corner(self, x: float, y: float) -> tuple:
        (col, along), (row, down) = self.cols.find(x), self.rows.find(y)
        return row, down, col, along

    def item(self, d) -> Item | None:
        absolute = d.start[0] == "abs"
        start = d.start if absolute else self.marker(d.start, d.shares)
        x, y = (start[3], start[1]) if absolute else self.point(start)
        end = self.marker(d.end, d.shares) if d.end is not None else None
        if end is not None:
            x2, y2 = self.point(end)
            w, h = x2 - x, y2 - y
        else:
            w, h = d.size
        anchor, frame = (start, end, None if end is not None else d.size), (x, y, w, h)
        turn = turn_of(d)
        own = None if d.shares else _lying(d, turn)
        if own is not None:  # it keeps its anchor, and its own size about the anchor's middle
            box = (x + w / 2 - own[0] / 2, y + h / 2 - own[1] / 2, *own)
            return Item(d, box, turn, start, end, anchor[2], anchor, frame)
        if d.inside is not None:
            x, y, w, h = x + d.inside[0] * w, y + d.inside[1] * h, d.inside[2] * w, d.inside[3] * h
        if w < 0 or h < 0:
            return None
        box = (x, y, w, h)
        if d.shares and turned_over(turn):  # the binary formats' anchor covers the object lying down
            box = _swapped(box)
        size = None if end is not None else d.size
        if d.inside is not None:
            cover = _swapped(box) if turned_over(turn) else box
            start = self.corner(cover[0], cover[1])
            end, size = self.corner(cover[0] + cover[2], cover[1] + cover[3]), None
        return Item(d, box, turn, start, end, size, anchor, frame)


def _lying(d, turn: float) -> tuple | None:
    """The size in points of an object of a SpreadsheetML file whose anchor covers it lying down (its "inside" only
    stands it upright, about the anchor's middle); None for any other."""
    inside, xfrm = d.inside, _xfrm(d)
    if inside is None or xfrm is None or not turned_over(turn):
        return None
    ext = xfrm.find(A + "ext")
    if ext is None or abs(inside[0] + inside[2] / 2 - 0.5) > 1e-6 or abs(inside[1] + inside[3] / 2 - 0.5) > 1e-6:
        return None
    w, h = (whole(ext.get(k)) / EMU for k in ("cx", "cy"))
    return (w, h) if w > 0 and h > 0 else None


def whole(value: str | None, usual: int = 0) -> int:
    """A number of a drawing's XML, the usual one for what is not a number."""
    try:
        return int(value or usual)
    except ValueError:
        return usual


def as_shown(d):
    """A sheet's chart with what it is drawn with when it says nothing: a white ground and the usual frame."""
    ch = d.chart
    if d.frame and ch.frame is None:
        ch = replace(ch, frame=("D9D9D9", 0.75))
    if ch.fill is None:
        ch = replace(ch, fill="FFFFFF")
    return ch


def turn_of(d) -> float:
    xfrm = _xfrm(d)
    if xfrm is not None:
        try:
            return int(xfrm.get("rot") or 0) / 60000 % 360
        except ValueError:
            return 0.0
    return d.turn % 360


def _xfrm(d):
    if d.shape is None or d.shape.sp is None:
        return None
    props = d.shape.sp.find(P + "spPr")
    return props.find(A + "xfrm") if props is not None else None


def is_picture(d) -> bool:
    return d.kind == "picture" or (d.shape is not None and d.shape.sp is not None and d.shape.sp.tag == P + "pic")


class Media:
    """The picture files of a written package, each once."""

    def __init__(self, wb: Workbook, folder: str):
        self.wb, self.folder = wb, folder
        self.names: dict = {}  # digest -> name
        self.files: list = []  # (name, bytes, extension, media type)

    def add(self, part: str | None) -> str | None:
        data = self.wb.pictures.get(part) if part in self.wb.pictures else self.wb.media.get(part)
        if not data:
            return None
        key = hashlib.sha256(data).digest()
        name = self.names.get(key)
        if name is None:
            ext, mime = sniff(data, part)
            name = self.names[key] = f"{self.folder}image{len(self.names) + 1}.{ext}"
            self.files.append((name, data, ext, mime))
        return name


def drawings(sheet: Sheet, width: float, notes: Counter) -> list[Item]:
    """The sheet's objects with their places, those that have nothing to write named."""
    if not sheet.drawings:
        return []
    grid = Grid(sheet, width)
    out = []
    for d in sheet.drawings:
        item = grid.item(d) if d.kind != "chart" or (d.chart is not None and d.chart.series) else None
        if item is None:
            notes["Charts, pictures and shapes that can't be written left out"] += 1
            continue
        out.append(item)
    return out


def report(wb: Workbook, notes: Counter) -> None:
    """The workbook's notes after a writer of drawings."""
    if any(sheet.drawings for sheet in wb.sheets):
        wb.lost.pop(LEFT_OUT, None)
    if wb.unprinted:
        notes[UNPRINTED] += wb.unprinted
    for line, count in notes.items():
        wb.lost[line] = max(wb.lost[line], count)


# ---- SpreadsheetML

def E(tag: str, attrs: dict | None = None, *children) -> ET.Element:
    el = ET.Element(tag, {k: str(v) for k, v in (attrs or {}).items() if v is not None})
    el.extend(c for c in children if c is not None)
    return el


def emu(v: float) -> int:
    return round(v * EMU)


def _marker(tag: str, place: tuple) -> ET.Element:
    row, down, col, along = place
    el = E(XDR + tag)
    for name, value in (("col", col), ("colOff", emu(along)), ("row", row), ("rowOff", emu(down))):
        ET.SubElement(el, XDR + name).text = str(value)
    return el


class Package:
    """The parts the drawings of a workbook add to its .xlsx: drawings, charts, pictures."""

    def __init__(self, wb: Workbook, width: float):
        self.wb, self.width = wb, width
        self.media = Media(wb, "xl/media/")
        self.link = Linker(wb)
        self.parts: dict = {}  # name -> bytes
        self.types: list = []  # (part name, content type)
        self.notes: Counter = Counter()
        self.charts = 0
        self.number = 0

    def sheet(self, sheet: Sheet, i: int) -> str | None:
        """Writes the sheet's drawing part; its path from the worksheet, or None without one."""
        items = drawings(sheet, self.width, self.notes)
        if not items:
            return None
        self.rels: list = []  # (id, type, target, external)
        self.ids: dict = {}
        self.number = 0
        root = E(XDR + "wsDr")
        k = 0
        while k < len(items):
            # members of one group have one anchor: written as a group again, unless one of them lies on its side
            same = [items[k]]
            d = items[k].d
            while (d.inside is not None and k + len(same) < len(items) and _anchor(items[k + len(same)].d) == _anchor(d)
                   and items[k + len(same)].d.inside is not None):
                same.append(items[k + len(same)])
            k += len(same)
            if len(same) > 1 and not any(turned_over(it.turn) for it in same):
                self.group(root, same)
                continue
            for it in same:
                made = self.object(it)
                if made is not None:
                    root.append(self.anchored(it, made))
        if not len(root):
            return None
        name = f"xl/drawings/drawing{i}.xml"
        self.parts[name] = _xml(root)
        self.types.append((name, _DRAWING_CT))
        if self.rels:
            self.parts[f"xl/drawings/_rels/drawing{i}.xml.rels"] = pptxwrite.rels_xml(
                [(rid, kind, target, *((True,) if external else ())) for rid, kind, target, external in self.rels])
        return f"../drawings/drawing{i}.xml"

    def rel(self, kind: str, target: str, external: bool = False) -> str:
        key = (kind, target)
        if key not in self.ids:
            self.ids[key] = f"rId{len(self.ids) + 1}"
            self.rels.append((self.ids[key], _REL + kind, target, external))
        return self.ids[key]

    @staticmethod
    def anchored(it: Item, made: ET.Element) -> ET.Element:
        client = E(XDR + "clientData")
        if it.start[0] == "abs":
            return E(XDR + "absoluteAnchor", None, E(XDR + "pos", {"x": emu(it.start[3]), "y": emu(it.start[1])}),
                     E(XDR + "ext", {"cx": emu(it.size[0]), "cy": emu(it.size[1])}), made, client)
        if it.end is None:
            return E(XDR + "oneCellAnchor", None, _marker("from", it.start),
                     E(XDR + "ext", {"cx": emu(it.size[0]), "cy": emu(it.size[1])}), made, client)
        return E(XDR + "twoCellAnchor", None, _marker("from", it.start), _marker("to", it.end), made, client)

    def group(self, root: ET.Element, items: list) -> None:
        inner = [made for it in items if (made := self.object(it)) is not None]
        if not inner:
            return
        x, y, w, h = items[0].frame
        start, end, size = items[0].anchor
        self.number += 1
        xfrm = E(A + "xfrm", None, E(A + "off", {"x": emu(x), "y": emu(y)}), E(A + "ext", {"cx": emu(w), "cy": emu(h)}),
                 E(A + "chOff", {"x": emu(x), "y": emu(y)}), E(A + "chExt", {"cx": emu(w), "cy": emu(h)}))
        made = E(XDR + "grpSp", None,
                 E(XDR + "nvGrpSpPr", None, E(XDR + "cNvPr", {"id": self.number, "name": f"Group {self.number}"}),
                   E(XDR + "cNvGrpSpPr")),
                 E(XDR + "grpSpPr", None, xfrm), *inner)
        root.append(self.anchored(replace(items[0], start=start, end=end, size=size), made))

    def object(self, it: Item) -> ET.Element | None:
        d = it.d
        self.number += 1
        n = self.number
        about = E(XDR + "cNvPr", {"id": n, "name": f"{'Chart' if d.kind == 'chart' else 'Object'} {n}"})
        if d.link:
            rid = self.rel("hyperlink", d.link, not d.link.startswith("#"))
            about.append(E(A + "hlinkClick", {R + "id": rid}))
        if d.kind == "chart":
            return self.chart(it, about)
        if is_picture(d):
            return self.picture(it, about)
        return self.shape(it, about)

    def place(self, it: Item, old=None) -> ET.Element:
        x, y, w, h = it.box
        attrs = {k: old.get(k) for k in ("flipH", "flipV")} if old is not None else {}
        return E(A + "xfrm", {"rot": round(it.turn * 60000) or None, **attrs},
                 E(A + "off", {"x": emu(x), "y": emu(y)}), E(A + "ext", {"cx": max(emu(w), 0), "cy": max(emu(h), 0)}))

    def properties(self, it: Item) -> ET.Element:
        """The object's spPr: its own, moved to where the object stands, or a plain rectangle's."""
        d = it.d
        source = d.shape.sp.find(P + "spPr") if d.shape is not None and d.shape.sp is not None else None
        if source is None:
            return E(XDR + "spPr", None, self.place(it), E(A + "prstGeom", {"prst": "rect"}, E(A + "avLst")))
        props = copy.deepcopy(source)
        props.tag = XDR + "spPr"
        old = props.find(A + "xfrm")
        if old is not None:
            props.remove(old)
        props.insert(0, self.place(it, old))
        self.embed(props, d.shape.look)
        return props

    def embed(self, root: ET.Element, look) -> None:
        """Gives the pictures an element refers to their ids here, and writes its theme colours as they look."""
        for el in root.iter():
            if el.tag == A + "blip":
                rid = el.attrib.pop(R + "embed", None)
                el.attrib.pop(R + "link", None)
                target = look.rels.get(rid, ("", ""))[1] if look is not None and rid else ""
                name = self.media.add(target)
                if name is None:
                    self.notes["Pictures that can't be written left out"] += 1
                else:
                    el.set(R + "embed", self.rel("image", "../" + name[3:]))
            elif el.tag == A + "schemeClr" and look is not None and el.get("val") != "phClr":
                rgb = look.colors.scheme_color(el.get("val"))
                if rgb:
                    el.tag = A + "srgbClr"
                    el.set("val", rgb)

    def picture(self, it: Item, about: ET.Element) -> ET.Element | None:
        d = it.d
        if d.shape is not None:
            fill = copy.deepcopy(d.shape.sp.find(P + "blipFill"))
            fill.tag = XDR + "blipFill"
            self.embed(fill, d.shape.look)
            blip = fill.find(A + "blip")
            if blip is None or blip.get(R + "embed") is None:
                return None
        else:
            name = self.media.add(d.part)
            if name is None:
                self.notes["Pictures that can't be written left out"] += 1
                return None
            fill = E(XDR + "blipFill", None, E(A + "blip", {R + "embed": self.rel("image", "../" + name[3:])}),
                     E(A + "stretch", None, E(A + "fillRect")))
        return E(XDR + "pic", None, E(XDR + "nvPicPr", None, about, E(XDR + "cNvPicPr")), fill, self.properties(it))

    def chart(self, it: Item, about: ET.Element) -> ET.Element:
        ch = as_shown(it.d)
        self.charts += 1
        name = f"xl/charts/chart{self.charts}.xml"
        self.link.left = False
        self.parts[name] = _xml(pptxwrite.chart_space(ch, drawn.accents(ch), self.link))
        self.types.append((name, _CHART_CT))
        if self.link.left:
            self.notes[CHART_VALUES] += 1
        x, y, w, h = it.box
        rid = self.rel("chart", f"../charts/chart{self.charts}.xml")
        data = E(A + "graphicData", {"uri": C[1:-1]}, E(C + "chart", {R + "id": rid}))
        xfrm = E(XDR + "xfrm", None, E(A + "off", {"x": emu(x), "y": emu(y)}), E(A + "ext", {"cx": emu(w), "cy": emu(h)}))
        return E(XDR + "graphicFrame", {"macro": ""},
                 E(XDR + "nvGraphicFramePr", None, about, E(XDR + "cNvGraphicFramePr")), xfrm, E(A + "graphic", None, data))

    def shape(self, it: Item, about: ET.Element) -> ET.Element:
        d = it.d
        source = d.shape.sp if d.shape is not None else None
        props = self.properties(it)
        style = source.find(P + "style") if source is not None else None
        if style is not None:
            style = copy.deepcopy(style)
            style.tag = XDR + "style"
            self.embed(style, d.shape.look)
        return E(XDR + "sp", {"macro": "", "textlink": ""},
                 E(XDR + "nvSpPr", None, about, E(XDR + "cNvSpPr", {"txBox": 1} if d.words is not None else None)),
                 props, style, self.words(it) if d.words is not None else None)

    def words(self, it: Item) -> ET.Element:
        d = it.d
        words = d.words
        left, top, right, foot = words.insets
        if words.turn == 90:  # back to the shape's own edges from the text's
            left, top, right, foot = foot, left, top, right
        elif words.turn == 270:
            left, top, right, foot = top, right, foot, left
        if d.shape is not None:
            box = shapes.text_rect(d.shape, it.box[2], it.box[3])
            left, top, right, foot = (left - box[0], top - box[1], right - (it.box[2] - box[2]), foot - (it.box[3] - box[3]))
        body = E(A + "bodyPr", {"wrap": "square" if words.wrap else "none", "lIns": emu(left), "tIns": emu(top),
                                "rIns": emu(right), "bIns": emu(foot), "anchor": {"center": "ctr", "bottom": "b"}.get(words.down, "t"),
                                "vert": {90.0: "vert", 270.0: "vert270"}.get(words.turn)})
        out = E(XDR + "txBody", None, body, E(A + "lstStyle"))
        for runs, side in words.paragraphs:
            p = E(A + "p", None, E(A + "pPr", {"algn": {"center": "ctr", "right": "r"}.get(side, "l")}))
            for text, font in runs:
                t = E(A + "t")
                t.text = pptxwrite._xml_text(text)
                p.append(E(A + "r", None, _run(font), t))
            out.append(p)
        if len(out) == 2:
            out.append(E(A + "p"))
        return out


def _run(font) -> ET.Element:
    el = E(A + "rPr", {"lang": "en-US", "sz": round(min(max(font.size, 1), 4000) * 100), "b": int(font.bold),
                       "i": int(font.italic),
                       "u": "dbl" if font.underline and "double" in font.underline else "sng" if font.underline else "none",
                       "strike": "sngStrike" if font.strike else "noStrike",
                       "baseline": {"superscript": 30000, "subscript": -25000}.get(font.vert)})
    if font.color:
        el.append(E(A + "solidFill", None, E(A + "srgbClr", {"val": font.color})))
    el.append(E(A + "latin", {"typeface": font.name}))
    return el


def _anchor(d) -> tuple:
    return d.start, d.end, d.size


def _xml(root: ET.Element) -> bytes:
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="utf-8")
