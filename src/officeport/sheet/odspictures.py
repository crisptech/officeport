"""The pictures, charts, shapes, lines and text boxes over the cells of an OpenDocument spreadsheet (ODF 1.3 Part 3, 10):
the drawn objects of the sheet's table:shapes and of its cells, as the drawings the SpreadsheetML reader fills.

The objects are gathered while the rows are read and placed at the end, when every column and row has its size. One
in a cell is measured from that cell's corner, one of table:shapes from the sheet's. Charts are read by odscharts, shapes
and text boxes by odsshapes."""

from __future__ import annotations

import base64
import binascii
import math
import posixpath
import re

from .. import shapes
from ..common import sniff
from ..errors import OfficeportError
from . import links
from .model import MAX_COLS, MAX_ROWS, Drawing, Workbook, col_number

DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
STYLE = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"
FO = "{urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0}"
OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
XLINK = "{http://www.w3.org/1999/xlink}"
FRAME = DRAW + "frame"
GROUP = DRAW + "g"
SHAPES = TABLE + "shapes"
MISSING = "Pictures that can't be found left out"
OBJECTS = "Embedded objects over cells of .ods files left out"
REPLACED = "Embedded objects over cells of .ods files drawn from their picture"
OTHERS = "Drawing objects of other kinds over cells of .ods files left out"
CONTROLS = "Form controls over cells of .ods files left out"
UNREADABLE = "Shapes and text boxes over cells of .ods files that can't be read left out"
MAX_DRAWINGS, MAX_DEPTH = 2000, 16
_CELL = re.compile(r"\.\$?([A-Za-z]{1,3})\$?(\d{1,7})$")


class Pictures:
    def __init__(self, pkg, wb: Workbook):
        self.pkg, self.wb = pkg, wb
        self.styles: dict = {}  # a graphic style's name -> (its parent's, its own properties)
        self.found: dict = {}  # id(sheet) -> (sheet, [(element, row or None, column, link)])
        self.count = 0
        self.inline = 0
        self.roots: list = []  # the elements the styles come from
        self.reader = None  # odsshapes.Shapes, once a shape is read

    def add_styles(self, root) -> None:
        self.roots.append(root)
        for el in root.iter(STYLE + "style"):
            if el.get(STYLE + "family") == "graphic":
                props = el.find(STYLE + "graphic-properties")
                self.styles[el.get(STYLE + "name")] = (el.get(STYLE + "parent-style-name"), dict(props.attrib) if props is not None else {})

    def properties(self, name: str | None) -> dict:
        chain = []
        while name in self.styles and len(chain) < MAX_DEPTH:
            name, props = self.styles[name]
            chain.append(props)
        return {key: value for props in reversed(chain) for key, value in props.items()}

    # ---- gathering

    def row(self, sheet, row_el, r: int) -> None:
        """The objects anchored in the cells of a row."""
        c = 0
        for cell in row_el:
            if cell.tag not in (TABLE + "table-cell", TABLE + "covered-table-cell"):
                continue
            if len(cell) and r < MAX_ROWS and c < MAX_COLS:
                self.gather(sheet, cell, r, c)
            try:
                c += max(1, min(int(cell.get(TABLE + "number-columns-repeated") or 1), MAX_COLS))
            except ValueError:
                c += 1

    def gather(self, sheet, holder, r: int | None, c: int, link: str | None = None, depth: int = 0) -> None:
        from .odsshapes import KINDS

        for el in holder:
            if el.tag == FRAME or el.tag == GROUP or el.tag.startswith(DRAW) and el.tag[len(DRAW):] in KINDS:
                if self.count < MAX_DRAWINGS:
                    self.count += 1
                    self.found.setdefault(id(sheet), (sheet, []))[1].append((el, r, c, link))
                else:
                    self.wb.unprinted += 1
            elif el.tag == DRAW + "a" and depth < MAX_DEPTH:
                inner = links.from_odf(el.get(XLINK + "href") or "") or None
                self.gather(sheet, el, r, c, inner, depth + 1)
            elif el.tag == DRAW + "control":
                self.wb.note(CONTROLS)
            elif el.tag.startswith(DRAW):
                self.wb.note(OTHERS)

    # ---- placing

    def place(self, width: float) -> None:
        """Every object gathered as drawings of its sheet; `width` is that of a column that names none."""
        if not self.found:
            return
        from .drawwrite import Grid, turned_over

        self.count = 0
        for sheet, items in self.found.values():
            grid = Grid(sheet, width)
            made = []
            for k, (el, r, c, link) in enumerate(items):
                try:
                    pieces = self.pieces(el, link, 0)
                    drawings = self.anchored(el, pieces, grid, r, c, turned_over)
                    z = int(el.get(DRAW + "z-index") or k)
                except (ArithmeticError, ValueError, TypeError, LookupError, AttributeError, RecursionError, OfficeportError):
                    self.wb.note(UNREADABLE)
                    continue
                made.extend((z, k, n, one) for n, one in enumerate(drawings))
            sheet.drawings += [one for *_order, one in sorted(made, key=lambda m: m[:3])]
        if self.reader is not None:
            self.reader.report()

    def shapes_reader(self):
        if self.reader is None:
            from xml.etree import ElementTree as ET

            from .odsshapes import Shapes

            content = ET.Element(OFFICE + "document-content")
            content.extend(root for root in self.roots if root.tag != OFFICE + "document-styles")
            styles = self.pkg.xml("styles.xml") if self.pkg.has("styles.xml") else None
            self.reader = Shapes(self.pkg, self.wb, styles, content)
        return self.reader

    def pieces(self, el, link: str | None, depth: int) -> list:
        """(drawing without its anchor, (x, y, width, height) as the file places it, turn in degrees) of the object, or of
        each member of a group."""
        if el.tag == GROUP:
            if depth >= MAX_DEPTH:
                self.wb.note(UNREADABLE)
                return []
            out = []
            for member in el:
                if member.tag.startswith(DRAW):
                    out += self.pieces(member, link, depth + 1)
                elif member.tag != OFFICE + "event-listeners":
                    continue
            return out
        kind = el.tag[len(DRAW):] if el.tag.startswith(DRAW) else ""
        if el.tag != FRAME:
            from .odsshapes import KINDS

            if kind not in KINDS:
                self.wb.note(OTHERS)
                return []
        if el.get(DRAW + "display") in ("screen", "none") or self.count >= MAX_DRAWINGS:
            self.wb.unprinted += 1
            return []
        self.count += 1
        try:
            found = self.frame(el) if el.tag == FRAME else self.shape_piece(el)
        except (ArithmeticError, ValueError, TypeError, LookupError, AttributeError, RecursionError, OfficeportError):
            self.wb.note(UNREADABLE)
            return []
        if found is None:
            return []
        one, box, turn = found
        _x, _y, w, h = box
        line = one.shape is not None and el.tag[len(DRAW):] in ("line", "connector")
        if not all(math.isfinite(v) for v in (*box, turn)) or w < 0 or h < 0 or max(w, h) <= 0 \
                or not line and min(w, h) <= 0:
            self.wb.note(MISSING if one.kind == "picture" or el.find(DRAW + "image") is not None else UNREADABLE)
            return []
        one.link = link or self.click(el)
        return [(one, box, turn)]

    def click(self, el) -> str | None:
        if el.find(OFFICE + "event-listeners") is None:
            return None
        return self.shapes_reader().target(el)

    def shape_piece(self, el) -> tuple | None:
        found = self.shapes_reader().read(el)
        if found is None:
            self.wb.note(UNREADABLE)
            return None
        shape, words, box, turn = found
        return Drawing("shape", (), shape=shape, words=words, turn=turn), box, turn

    def frame(self, frame) -> tuple | None:
        obj = frame.find(DRAW + "object")
        embedded = obj is not None or frame.find(DRAW + "object-ole") is not None
        if obj is not None:
            from . import odscharts

            href = (obj.get(XLINK + "href") or "").removeprefix("./").rstrip("/")
            chart = odscharts.read(self.pkg, self.wb, href)
            if chart is not odscharts.NOT_A_CHART:
                if chart is None:
                    return None
                return Drawing("chart", (), chart=chart, frame=False), self.box_of(frame)[:4], 0.0
        if frame.find(DRAW + "text-box") is not None:
            return self.shape_piece(frame)
        images = frame.findall(DRAW + "image")
        if not images:
            self.wb.note(OBJECTS if embedded else OTHERS)
            return None
        part = self.picture(images)
        if part is None:
            self.wb.note(OBJECTS if embedded else MISSING)
            return None
        if embedded:
            self.wb.note(REPLACED)
        x, y, w, h, turn, mirrored = self.box_of(frame)
        props = self.properties(frame.get(DRAW + "style-name"))
        mirror = (props.get(STYLE + "mirror") or "").split()
        across, down = "horizontal" in mirror, ("vertical" in mirror) != mirrored
        crop = self.crop(props.get(FO + "clip"), part)
        if turn or across or down or crop:
            one = Drawing("shape", (), shape=self.shape(part, w, h, turn, across, down, crop))
        else:
            one = Drawing("picture", (), part=part)
        return one, (x, y, w, h), turn

    @staticmethod
    def box_of(frame) -> tuple:
        from ..odp import box_of

        return box_of(frame)

    def anchored(self, el, pieces: list, grid, r: int | None, c: int, turned_over) -> list:
        """The pieces of one object, anchored: a group's members share the box round them all."""
        if not pieces:
            return []
        if r is not None:
            left, top = grid.cols.start(c), grid.rows.start(r)
            pieces = [(one, (x + left, y + top, w, h), turn) for one, (x, y, w, h), turn in pieces]
        covers = []  # the box each covers: one on its side covers it lying down, as SpreadsheetML has it
        for _one, (x, y, w, h), turn in pieces:
            covers.append((x + (w - h) / 2, y + (h - w) / 2, h, w) if turned_over(turn) else (x, y, w, h))
        if el.tag != GROUP:
            one, (_x, _y, w, h), turn = pieces[0]
            if turned_over(turn) and one.kind != "chart":  # the anchor covers it lying down, "inside" stands it upright
                one.inside = ((h - w) / (2 * h), (w - h) / (2 * w), w / h, h / w) if w and h else None
            x, y, w, h = covers[0]
            self.anchor(one, el, grid, x, y, w, h, one.inside is not None)
            return [one]
        x = min(b[0] for b in covers)
        y = min(b[1] for b in covers)
        w = max(max(b[0] + b[2] for b in covers) - x, 0.01)
        h = max(max(b[1] + b[3] for b in covers) - y, 0.01)
        left, top = max(x, 0.0), max(y, 0.0)
        whole = Drawing("shape", ())
        self.anchor(whole, el, grid, left, top, w, h, False)
        out = []
        for one, (bx, by, bw, bh), _turn in pieces:
            one.start, one.end, one.size = whole.start, whole.end, whole.size
            one.inside = ((bx - x) / w, (by - y) / h, bw / w, bh / h)
            out.append(one)
        return out

    def anchor(self, out: Drawing, el, grid, x: float, y: float, w: float, h: float, lying: bool) -> None:
        x, y = max(x, 0.0), max(y, 0.0)
        out.start = grid.corner(x, y)
        # it moves and sizes with its cells when the cells it says it ends in agree with its size
        end = _CELL.search(el.get(TABLE + "end-cell-address") or "")
        # one on its side always has its two corners: only so is it read as lying down (20.5.2.33)
        if lying or end and self.ends(el, grid, end, x + w, y + h):
            out.end = grid.corner(x + w, y + h)
        else:
            out.size = (w, h)

    @staticmethod
    def ends(frame, grid, end, x: float, y: float) -> bool:
        from ..odp import length

        col, row = col_number(end.group(1)), int(end.group(2)) - 1
        if not (0 <= row < MAX_ROWS and 0 <= col < MAX_COLS):
            return False
        at_x = grid.cols.start(col) + (length(frame.get(TABLE + "end-x")) or 0.0)
        at_y = grid.rows.start(row) + (length(frame.get(TABLE + "end-y")) or 0.0)
        return abs(at_x - x) < 1.5 and abs(at_y - y) < 1.5

    def picture(self, images: list) -> str | None:
        """The name under which the frame's picture is kept: of the ways it is given, a bitmap before an SVG."""
        for image in sorted(images, key=lambda i: (i.get(XLINK + "href") or "").lower().endswith((".svg", ".svm"))):
            href = (image.get(XLINK + "href") or "").removeprefix("./")
            data = image.findtext(OFFICE + "binary-data")
            try:
                if data:
                    raw = base64.b64decode(data)
                    self.inline += 1
                    href = f"ods-inline-{self.inline}.{sniff(raw, None)[0]}"
                elif href and ":" not in href and ".." not in posixpath.normpath(href).split("/"):
                    if href in self.wb.pictures:
                        return href
                    raw = self.pkg.read(href)
                else:
                    continue
            except (OfficeportError, binascii.Error, ValueError):
                continue
            if raw and sniff(raw, href)[1] != "application/octet-stream":
                self.wb.pictures[href] = raw
                return href
        return None

    def crop(self, clip: str | None, part: str) -> tuple | None:
        """The shares (top, right, bottom, left) cut off the picture, None for a whole one."""
        if not clip or not re.search(r"[1-9]", clip):
            return None
        from ..odp import clip_shares

        shares = clip_shares(clip, self.wb.pictures[part])
        if shares is None or not all(math.isfinite(v) and -10 < v < 1 for v in shares) or shares[0] + shares[2] >= 1 or shares[1] + shares[3] >= 1:
            self.wb.note("Cropped pictures drawn whole")
            return None
        return shares

    def shape(self, part: str, w: float, h: float, turn: float, across: bool, down: bool, crop: tuple | None):
        """A picture that is more than its pixels in its box, as a DrawingML element."""
        from xml.etree import ElementTree as ET

        a, r = shapes.A, "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
        fill = ET.Element(a + "blipFill")
        ET.SubElement(fill, a + "blip", {r + "embed": "rId1"})
        if crop:
            ET.SubElement(fill, a + "srcRect", {k: str(int(v * 100000)) for k, v in zip("trbl", crop, strict=True)})
        ET.SubElement(ET.SubElement(fill, a + "stretch"), a + "fillRect")
        props = ET.Element(a + "spPr")
        xfrm = ET.SubElement(props, a + "xfrm", {k: v for k, v in (("rot", str(round(turn * 60000) % 21600000) if turn else ""),
                                                                   ("flipH", "1" if across else ""), ("flipV", "1" if down else "")) if v})
        ET.SubElement(xfrm, a + "off", {"x": "0", "y": "0"})
        ET.SubElement(xfrm, a + "ext", {"cx": str(round(w * 12700)), "cy": str(round(h * 12700))})
        ET.SubElement(ET.SubElement(props, a + "prstGeom", {"prst": "rect"}), a + "avLst")
        return shapes.picture(fill, props, shapes.Look(rels={"rId1": ("image", part)}))
