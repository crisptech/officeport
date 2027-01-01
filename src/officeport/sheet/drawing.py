"""Pictures, charts, shapes and text boxes over a worksheet's cells (SpreadsheetML DrawingML, ECMA-376 Part 1, 20.5), read
for printing.

Anchors: two-cell (from and to), one-cell (from and a size) and absolute (a position and a size). Pictures keep
their part's name (drawn from the package); charts are read by officeport's chart reader, with the cached values
the file holds or, when a writer left the cache out, the values of the cells the series refer to; shapes keep their
element, which the slides' painter draws, and their text."""

from __future__ import annotations

import posixpath
import re
from dataclasses import replace

from .. import chart as charts
from .. import shapes
from ..errors import OfficeportError
from ..pptx import Colors, Theme
from .model import MAX_COLS, MAX_ROWS, Drawing, Font, Words, Workbook

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
EMU = 12700.0  # per point
MAX_DRAWINGS = 2000
WHOLE = (0.0, 0.0, 1.0, 1.0)


def _int(v, default=0) -> int:
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _marker(el) -> tuple | None:
    if el is None:
        return None
    vals = {}
    for tag in ("col", "colOff", "row", "rowOff"):
        child = el.find(XDR + tag)
        vals[tag] = _int(child.text if child is not None else 0)
    if not (0 <= vals["row"] < MAX_ROWS and 0 <= vals["col"] < MAX_COLS):
        return None
    return (vals["row"], max(0, vals["rowOff"]) / EMU, vals["col"], max(0, vals["colOff"]) / EMU)


def _ext(el) -> tuple | None:
    if el is None:
        return None
    cx, cy = _int(el.get("cx")), _int(el.get("cy"))
    if cx <= 0 or cy <= 0 or cx > 2e10 or cy > 2e10:
        return None
    return (cx / EMU, cy / EMU)


def read(pkg, part: str, wb: Workbook) -> list:
    root = pkg.xml(part)
    reader = Reader(pkg, part, wb)
    for anchor in list(root)[:MAX_DRAWINGS]:
        name = anchor.tag[len(XDR):] if anchor.tag.startswith(XDR) else ""
        if name not in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor"):
            continue
        start = _marker(anchor.find(XDR + "from"))
        end = _marker(anchor.find(XDR + "to")) if name == "twoCellAnchor" else None
        size = _ext(anchor.find(XDR + "ext"))
        if name == "absoluteAnchor":
            pos = anchor.find(XDR + "pos")
            if pos is None or size is None:
                continue
            start = ("abs", _int(pos.get("y")) / EMU, "abs", _int(pos.get("x")) / EMU)
        if start is None or (end is None and size is None):
            continue
        client = anchor.find(XDR + "clientData")
        if client is not None and client.get("fPrintsWithSheet") in ("0", "false"):
            wb.unprinted += 1
            continue
        for el in anchor:
            reader.object(el, (start, end, size), WHOLE, 0)
    return reader.out


def sheet_chart(pkg, part: str, wb: Workbook) -> list:
    """The chart of a chart sheet's drawing, which fills the sheet whatever its anchor says."""
    reader = Reader(pkg, part, wb)
    frame = next(pkg.xml(part).iter(XDR + "graphicFrame"), None)
    made = reader.chart(frame) if frame is not None else None
    return [] if made is None else [made]


class Reader:
    """The objects of one drawing part."""

    def __init__(self, pkg, part: str, wb: Workbook):
        self.pkg, self.part, self.wb, self.rels, self.out = pkg, part, wb, pkg.rels(part), []
        self.look_made: shapes.Look | None = None

    @property
    def look(self) -> shapes.Look:
        if self.look_made is None:
            book = next((target for typ, target in self.pkg.rels("").values() if typ.endswith("/officeDocument")), "")
            theme = next((target for typ, target in self.pkg.rels(book).values() if typ.endswith("/theme") and self.pkg.has(target)), None)
            self.look_made = shapes.Look(Theme(self.pkg.xml(theme) if theme else None), self.rels)
        return self.look_made

    def object(self, el, anchor: tuple, inside: tuple, depth: int) -> None:
        kind = el.tag.removeprefix(XDR)
        make = {"pic": self.picture, "graphicFrame": self.chart, "sp": self.shape, "cxnSp": self.shape, "grpSp": self.group}.get(kind)
        if make is None:
            if kind == "contentPart" or el.tag.endswith("}AlternateContent"):
                self.wb.note("Drawings of a newer kind over cells left out")
            return
        about = next(el.iter(XDR + "cNvPr"), None)
        if (about is not None and about.get("hidden") in ("1", "true")) or len(self.out) >= MAX_DRAWINGS:
            self.wb.unprinted += 1
            return
        if make == self.group:
            self.group(el, anchor, inside, depth)
            return
        made = make(el)
        if made is None:
            return
        made.start, made.end, made.size = anchor
        made.link = self.link(about)
        if made.kind != "chart":
            inside = self.upright(el.find(XDR + "spPr"), anchor, inside)
        made.inside = None if inside == WHOLE else inside
        self.keep_pictures(el)
        self.out.append(made)

    def keep_pictures(self, el) -> None:
        """The bytes of the pictures an object shows, for the writers."""
        for blip in el.iter(A + "blip"):
            typ, target = self.rels.get(blip.get(R + "embed"), ("", ""))
            if typ.endswith("/image") and target not in self.wb.media and self.pkg.has(target):
                try:
                    self.wb.media[target] = self.pkg.read(target)
                except OfficeportError:
                    continue

    def link(self, about) -> str | None:
        click = about.find(A + "hlinkClick") if about is not None else None
        rid = click.get(R + "id") if click is not None else None
        if rid in self.rels and "#" in self.rels[rid][1]:  # a place in the workbook
            return "#" + self.rels[rid][1].split("#", 1)[1]
        return self.pkg.hyperlinks(self.part).get(rid) if rid else None

    @staticmethod
    def upright(props, anchor: tuple, inside: tuple) -> tuple:
        """The box of an object before it is turned: the cells of one that lies on its side are those it covers lying down."""
        xfrm = props.find(A + "xfrm") if props is not None else None
        size = _ext(xfrm.find(A + "ext")) if xfrm is not None else None
        if anchor[1] is None or size is None or not 45 <= _int(xfrm.get("rot")) / 60000 % 180 < 135:
            return inside
        x, y, w, h = inside
        across, down = size[0] / size[1], size[1] / size[0]
        return x + w * (1 - across) / 2, y + h * (1 - down) / 2, w * across, h * down

    def group(self, el, anchor: tuple, inside: tuple, depth: int) -> None:
        xfrm = el.find(f"{XDR}grpSpPr/{A}xfrm")
        if depth > 8 or xfrm is None or xfrm.find(A + "chOff") is None:
            self.wb.note("Groups of drawings that can't be read left out")
            return
        if _int(xfrm.get("rot")) or xfrm.get("flipH") in ("1", "true") or xfrm.get("flipV") in ("1", "true"):
            self.wb.note("Turned groups of drawings over cells drawn upright")
        off, ext = xfrm.find(A + "chOff"), xfrm.find(A + "chExt")
        x0, y0 = _int(off.get("x")), _int(off.get("y"))
        wide, high = (_int(ext.get("cx")), _int(ext.get("cy"))) if ext is not None else (0, 0)
        for child in el:
            own = next((f for f in (child.find(f"{XDR}spPr/{A}xfrm"), child.find(f"{XDR}grpSpPr/{A}xfrm"), child.find(XDR + "xfrm")) if f is not None), None)
            at, size = (own.find(A + "off"), own.find(A + "ext")) if own is not None else (None, None)
            if at is None or size is None:
                continue
            x, w = ((_int(at.get("x")) - x0) / wide, _int(size.get("cx")) / wide) if wide > 0 else (0.0, 1.0)
            y, h = ((_int(at.get("y")) - y0) / high, _int(size.get("cy")) / high) if high > 0 else (0.0, 1.0)
            if max(abs(x), abs(y), w, h) < 1000:
                self.object(child, anchor,
                            (inside[0] + x * inside[2], inside[1] + y * inside[3], w * inside[2], h * inside[3]), depth + 1)

    def picture(self, pic) -> Drawing | None:
        blip = next(pic.iter(A + "blip"), None)
        rid = blip.get(R + "embed") if blip is not None else None
        typ, target = self.rels.get(rid, ("", "")) if rid else ("", "")
        if not typ.endswith("/image") or not self.pkg.has(target):
            self.wb.note("Pictures that can't be found left out")
            return None
        fill, props = pic.find(XDR + "blipFill"), pic.find(XDR + "spPr")
        xfrm = props.find(A + "xfrm") if props is not None else None
        if fill is not None and (not shapes.picture_is_plain(fill, props) or xfrm is not None and _int(xfrm.get("rot"))):
            return Drawing("shape", (), shape=shapes.picture(fill, props, self.look))
        return Drawing("picture", (), part=target)

    def chart(self, frame) -> Drawing | None:
        wb = self.wb
        ref = next(frame.iter(C + "chart"), None)
        rid = ref.get(R + "id") if ref is not None else None
        typ, target = self.rels.get(rid, ("", "")) if rid else ("", "")
        if not typ.endswith("/chart") or not self.pkg.has(target):
            wb.note("Charts that can't be read left out")
            return None
        croot = self.pkg.xml(target)
        fill_caches(croot, wb)
        colors = Colors(wb.theme, {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}) if wb.theme else None
        with charts.themed(colors):
            ch = charts.read(croot, (wb.theme or {}).get("minor", ""))
        if ch is None:
            wb.note("Chart kinds not drawn yet left out")
            return None
        ch.colors = colors
        return Drawing("chart", (), chart=ch)

    def shape(self, sp) -> Drawing:
        props, style = sp.find(XDR + "spPr"), sp.find(XDR + "style")
        shape = shapes.read(props, style, self.look)
        xfrm = props.find(A + "xfrm") if props is not None else None
        turn = _int(xfrm.get("rot")) / 60000 % 360 if xfrm is not None else 0.0
        return Drawing("shape", (), turn=turn, shape=shape, words=self.words(sp, shape, xfrm, style))

    def words(self, sp, shape: shapes.Shape, xfrm, style) -> Words | None:
        body = sp.find(XDR + "txBody")
        if body is None or not any(t.text for t in body.iter(A + "t")):
            return None
        about = body.find(A + "bodyPr")
        about = about if about is not None else body
        turn = {"horz": 0.0, "vert": 90.0, "eaVert": 90.0, "vert270": 270.0}.get(about.get("vert", "horz"))
        if turn is None:
            self.wb.note("Text of a shape set letter under letter drawn along the line")
            turn = 0.0
        ref = style.find(A + "fontRef") if style is not None else None
        own = self.look.colors.first(ref) if ref is not None else None
        usual = Font(self.face("+mj-lt" if ref is not None and ref.get("idx") == "major" else "+mn-lt"), 11.0, color=own[0] if own else None)
        paragraphs = []
        for p in body.iter(A + "p"):
            about_p = p.find(A + "pPr")
            level = _int(about_p.get("lvl")) if about_p is not None else 0
            listed = body.find(f"{A}lstStyle/{A}lvl{level + 1}pPr")
            layers = [el for el in (listed, about_p) if el is not None]
            side = next((el.get("algn") for el in reversed(layers) if el.get("algn")), "l")
            font = usual
            for el in layers:
                font = self.font(el.find(A + "defRPr"), font)
            lines: list = [[]]
            for run in p:
                if run.tag == A + "br":
                    lines.append([])
                elif run.tag in (A + "r", A + "fld"):
                    text = run.findtext(A + "t") or ""
                    if text:
                        lines[-1].append((text, self.font(run.find(A + "rPr"), font)))
            paragraphs += [(runs, {"ctr": "center", "r": "right"}.get(side, "left")) for runs in lines]
        room = [_int(about.get(name), usual) / EMU for name, usual in (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720))]
        size = _ext(xfrm.find(A + "ext")) if xfrm is not None else None
        if size is not None:  # the text of a shape that is no box keeps to the box its outline holds
            left, top, right, foot = shapes.text_rect(shape, *size)
            room = [a + b for a, b in zip(room, (left, top, size[0] - right, size[1] - foot), strict=True)]
        if turn:  # which edge of the shape is the text's left, top, right and foot
            left, top, right, foot = room
            room = [top, right, foot, left] if turn == 90 else [foot, left, top, right]
        return Words(paragraphs, {"ctr": "center", "b": "bottom"}.get(about.get("anchor"), "top"), tuple(room), about.get("wrap") != "none", turn)

    def face(self, name: str) -> str:
        if name[:1] != "+":
            return name
        return self.look.theme.fonts["major" if name[1:3] == "mj" else "minor"].get({"ea": "ea", "cs": "cs"}.get(name[4:], "latin")) or "Calibri"

    def font(self, el, font: Font) -> Font:
        """The font of a run: what its properties say, over the one it stands in."""
        if el is None:
            return font
        new: dict = {}
        latin, fill = el.find(A + "latin"), el.find(A + "solidFill")
        if latin is not None and latin.get("typeface"):
            new["name"] = self.face(latin.get("typeface"))
        if 0 < _int(el.get("sz")) <= 400000:
            new["size"] = _int(el.get("sz")) / 100
        for name, key in (("b", "bold"), ("i", "italic")):
            if el.get(name) is not None:
                new[key] = el.get(name) in ("1", "true")
        if el.get("u") is not None:
            new["underline"] = {"none": None, "dbl": "double"}.get(el.get("u"), "single")
        if el.get("strike") is not None:
            new["strike"] = el.get("strike") != "noStrike"
        if _int(el.get("baseline")):
            new["vert"] = "superscript" if _int(el.get("baseline")) > 0 else "subscript"
        color = self.look.colors.first(fill) if fill is not None else None
        if color:
            new["color"] = color[0]
        return replace(font, **new) if new else font


_REF = re.compile(r"^(?:'((?:[^']|'')+)'|([^!']+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$")


def _cells(wb: Workbook, formula: str) -> list | None:
    """The cells a series reference ("Sheet1!$B$2:$B$6") points at, in order, or None."""
    from .model import col_number
    m = _REF.match((formula or "").strip())
    if not m:
        return None
    name = (m.group(1) or "").replace("''", "'") or m.group(2)
    sheet = next((s for s in wb.sheets if s.name == name), None)
    if sheet is None:
        return None
    c1, r1 = col_number(m.group(3)), int(m.group(4)) - 1
    c2, r2 = (col_number(m.group(5)), int(m.group(6)) - 1) if m.group(5) else (c1, r1)
    if (r2 - r1 + 1) * (c2 - c1 + 1) > charts.MAX_POINTS:
        return None
    return [sheet.cell(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def fill_caches(root, wb: Workbook) -> None:
    """Puts a cache into every series reference that has none (openpyxl and some other writers write none; Excel
    reads the cells): the values of the cells, as text for c:strRef and as numbers for c:numRef."""
    import xml.etree.ElementTree as ET

    from .shown import shown
    names = {ref for tag in ("cat", "xVal") for el in root.iter(C + tag) for ref in el.iter(C + "numRef")}  # openpyxl writes text as this too
    for kind in ("numRef", "strRef"):
        for ref in list(root.iter(C + kind)):
            cache_tag = C + ("numCache" if kind == "numRef" else "strCache")
            if ref.find(cache_tag) is not None:
                continue
            f = ref.find(C + "f")
            cells = _cells(wb, f.text if f is not None else "")
            if cells is None:
                continue
            cache = ET.SubElement(ref, cache_tag)
            words = kind == "strRef" or ref in names and any(cell is not None and cell.kind not in (None, "n") for cell in cells)
            if not words:
                first = next((cell for cell in cells if cell is not None and cell.kind == "n"), None)
                ET.SubElement(cache, C + "formatCode").text = wb.styles[first.style].numfmt if first is not None and 0 <= first.style < len(wb.styles) else "General"
            ET.SubElement(cache, C + "ptCount").set("val", str(len(cells)))
            for k, cell in enumerate(cells):
                if cell is None or cell.kind is None:
                    continue
                if not words:
                    if cell.kind != "n":
                        continue
                    text = repr(float(cell.value))
                else:
                    style = wb.styles[cell.style] if 0 <= cell.style < len(wb.styles) else wb.styles[0]
                    text = shown(cell, style.numfmt, wb.date1904)[0]
                pt = ET.SubElement(cache, C + "pt")
                pt.set("idx", str(k))
                ET.SubElement(pt, C + "v").text = text


def media_name(part: str) -> str:
    return posixpath.basename(part)
