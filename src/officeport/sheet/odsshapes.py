"""The shapes, lines and text boxes over the cells of an OpenDocument spreadsheet (ODF 1.3 Part 3, 10.3): read as an .odp's
are (odp.OdpDeck) into DrawingML elements, which the slides' painter draws and the writers keep, and their text as the words
the SpreadsheetML reader gives."""

from __future__ import annotations

import xml.etree.ElementTree as ET

from .. import odp, shapes
from ..odp import DRAW, SVG, A, E, P, length
from ..shapes import Shape
from . import drawing, links
from .model import Workbook

# the elements of a drawn object besides frames and groups (dimension lines, regular polygons and callouts aren't read)
KINDS = {"custom-shape", "rect", "ellipse", "circle", "line", "connector", "polyline", "polygon", "path"}
XDR = drawing.XDR
# what the slides' reader counts that is no loss here
QUIET = {"custom shapes drawn from their path"}
WHOLE_UNITS = 1000  # the parts a path's unit is cut into: SpreadsheetML's paths are written in whole numbers


class Shapes(odp.OdpDeck):
    """Reads the drawn objects of one spreadsheet with its own styles."""

    def __init__(self, pkg, wb: Workbook, styles_root, content_root):
        self.pkg, self.wb = pkg, wb
        self.unsupported = odp.Counter()
        self.styles = odp.Styles(styles_root, content_root)
        self.rid, self.tab_distance = 0, 36.0
        self.rels: dict = {}
        self.page_parts: dict = {}
        self.footers: dict = {}
        self.look = shapes.Look(None, self.rels)
        self.words_reader = drawing.Reader(pkg, "content.xml", wb)

    def context(self) -> dict:
        return {"where": "content", "rels": self.rels, "number": 0, "page": None}

    def read(self, el) -> tuple | None:
        """(shape, words, (x, y, w, h), turn) of a drawn object or a frame's text box, placed as the file says (from the
        sheet's or the cell's corner); None for what can't be read."""
        ctx = self.context()
        kind = odp._local(el)
        tree: list = []
        if kind == "frame":
            box = el.find(DRAW + "text-box")
            x, y, w, h, turn, flip = self.box(el)
            if h <= 0:
                h = length(box.get(odp.FO + "min-height"), 0.0) or 0.0
            tree.append(self.sp((x, y, w, h, turn, flip), E(A + "prstGeom", {"prst": "rect"}), self.style_of(el, ctx), ctx, box))
        elif kind in ("line", "connector"):
            self.line_shape(self.straightened(el), tree, ctx)
        else:
            self.shape(el, tree, ctx, kind)
        if not tree:
            return None
        sp = tree[0]
        props = sp.find(P + "spPr")
        xfrm = props.find(A + "xfrm")
        off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
        x, y, w, h = (int(v.get(k)) / 12700.0 for v, k in ((off, "x"), (off, "y"), (ext, "cx"), (ext, "cy")))
        turn = int(xfrm.get("rot") or 0) / 60000.0 % 360
        geom = props.find(A + "custGeom")
        if geom is not None:
            whole_numbers(geom)
        for blip in props.iter(A + "blip"):
            _type, target = self.rels.get(blip.get(odp.R + "embed") or "", ("", ""))
            if target and target not in self.wb.pictures:
                self.wb.pictures[target] = self.pkg.read(target)
        body = sp.find(P + "txBody")
        if body is not None:
            sp.remove(body)
        shape = Shape(sp=sp, look=self.look)
        return shape, self.words(body, shape, xfrm), (x, y, w, h), turn

    @staticmethod
    def straightened(el):
        """A connector whose path is one straight stretch, without the path: it is then a line between its two ends."""
        d = el.get(SVG + "d")
        if odp._local(el) != "connector" or not d:
            return el
        from .. import svg

        if [s[0] for s in svg.path(d)[:3]] != ["m", "l"]:
            return el
        out = ET.Element(el.tag, {k: v for k, v in el.attrib.items() if k != SVG + "d"})
        out.extend(el)
        return out

    def words(self, body, shape: Shape, xfrm):
        if body is None:
            return None
        if next(body.iter(A + "buChar"), None) is not None or next(body.iter(A + "buAutoNum"), None) is not None:
            self.wb.note("Bullets and numbers in the text of shapes over cells left out")
        if next(body.iter(A + "hlinkClick"), None) is not None:
            self.wb.note("Links in the text of shapes over cells left out")
        holder = ET.Element(XDR + "sp")
        made = ET.SubElement(holder, XDR + "txBody")
        made.extend(body)
        return self.words_reader.words(holder, shape, xfrm, None)

    def target(self, el) -> str | None:
        """Where a click on the object goes."""
        found = self.clicked(el, self.context())
        return links.from_odf(found) or None if found else None

    def report(self) -> None:
        for what in self.unsupported:
            if what not in QUIET:
                self.wb.note(f"{what[0].upper()}{what[1:]} over cells of .ods files")
        self.unsupported.clear()


def whole_numbers(geom) -> None:
    """A path's sizes and points as whole numbers in finer units."""
    for path in geom.iter(A + "path"):
        w, h = float(path.get("w")), float(path.get("h"))
        k = max(min(WHOLE_UNITS, int(2_000_000_000 / max(w, h, 1.0))), 1)
        path.set("w", str(max(round(w * k), 1)))
        path.set("h", str(max(round(h * k), 1)))
        for pt in path.iter(A + "pt"):
            for key in ("x", "y"):
                pt.set(key, str(round(float(pt.get(key)) * k)))
        for arc in path.iter(A + "arcTo"):
            for key in ("wR", "hR"):
                arc.set(key, str(round(float(arc.get(key)) * k)))
