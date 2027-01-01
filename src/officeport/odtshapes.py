"""The drawn objects of an OpenDocument text: draw:custom-shape, draw:rect, draw:ellipse, draw:line, draw:path and so on
(ODF 1.3 Part 3, 10.3), frames with a border or a fill, pictures that are cropped, recoloured or turned, and charts. They
are read as an .odp's are (odp.OdpDeck) and drawn by the slides' painter, their text laid out as a text frame's."""

from __future__ import annotations

from . import odp, shapes
from .model import Floating
from .odt import DRAW, TEXT, XLINK, length
from .odt import color as odf_color
from .shapes import A, P

E = odp.E
KINDS = {"custom-shape", "rect", "ellipse", "circle", "line", "polyline", "polygon", "path", "connector", "measure",
         "regular-polygon", "caption"}
PARTS = {"enhanced-geometry", "glue-point", "contour-polygon", "contour-path", "image-map"}  # what says more of the object around it


class Drawer(odp.OdpDeck):
    """Reads shapes with the document's own styles."""

    def __init__(self, reader, styles_root, content_root):
        self.pkg, self.unsupported = reader.pkg, reader.doc.unsupported
        self.styles = odp.Styles(styles_root, content_root)
        self.rid = 0
        self.rels: dict = {}
        self.look = shapes.Look(None, self.rels)

    def text_body(self, el, style: dict, ctx: dict, tag: str):
        return None  # the text is the document's own, laid out by officeport.layout

    def shape_of(self, el, where: str) -> tuple | None:
        """(object, x, y, graphic properties) of a shape; its text is not read here."""
        kind = odp._local(el)
        ctx = {"where": where, "rels": self.rels}
        tree: list = []
        if kind in ("line", "connector"):
            self.line_shape(el, tree, ctx)
        else:
            self.shape(el, tree, ctx, kind)
        if not tree:
            return None
        style = self.style_of(el, ctx)
        eg = el.find(DRAW + "enhanced-geometry")
        if eg is not None and tree[0].find(f"{P}spPr/{A}custGeom") is not None:
            style = self.text_area(eg, self.box(el), style)
        return *self.placed(tree[0], "line" if kind == "line" else "shape"), style["g"]

    def placed(self, sp, kind: str) -> tuple:
        """The object of an element, and where its box is: (object, x, y)."""
        xfrm = sp.find(P + "spPr").find(A + "xfrm")
        off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
        x, y, w, h = (int(el.get(k)) / 12700.0 for el, k in ((off, "x"), (off, "y"), (ext, "cx"), (ext, "cy")))
        f = Floating(w, h, kind, chart=shapes.Shape(sp=sp, look=self.look))
        f.turn = int(xfrm.get("rot") or 0) / 60000.0
        return f, x, y

    def frame_look(self, el, where: str) -> tuple:
        """(object, x, y) of a frame's box: how it is turned, its fill and its border (fo:border, or the lines a drawn
        text box has)."""
        ctx = {"where": where, "rels": self.rels}
        g = self.style_of(el, ctx)["g"]
        fill = self.fill(g, self.rels)
        if not fill or fill[0].tag == A + "noFill":
            background = odf_color(g.get("fo:background-color"))
            fill = [E(A + "solidFill", None, odp._srgb(background, odp._opacity(g.get("draw:opacity"))))] if background else []
        f, x, y = self.placed(E(P + "sp", None, E(P + "spPr", None, self.xfrm(self.box(el)), E(A + "prstGeom", {"prst": "rect"}),
                                                  *fill, self.border(g))), "textbox")
        if not fill and f.chart.sp.find(f"{P}spPr/{A}ln/{A}noFill") is not None:
            f.chart = None
        elif there(g):  # a frame's border stands inside its box, and its padding inside the border
            f.chart.pad = (border_width(g) / 2,) * 4
        return f, x, y

    def border(self, g: dict):
        """A frame's border as a line; edges that differ take the first one there is."""
        found = there(g)
        if not found:
            return self.line(g)
        if len(set(edges(g))) > 1:
            self.unsupported["frame borders that differ by side (drawn as one)"] += 1
        parts, width = found[0].split(), border_width(g)
        rgb = next((odf_color(p) for p in parts if p.startswith("#")), None) or "000000"
        ln = E(A + "ln", {"w": odp._emu(width)}, E(A + "solidFill", None, odp._srgb(rgb)))
        dash = {"dashed": "dash", "dotted": "sysDot", "dash-dot": "dashDot"}.get(next((p for p in parts if p.isalpha()), ""))
        if dash:
            ln.append(E(A + "prstDash", {"val": dash}))
        return ln

    def picture_look(self, el, where: str, width: float, height: float) -> tuple | None:
        """(object, x, y) of a frame's picture, with its cropping, colours, flips and border when it has any."""
        ctx = {"where": where, "rels": self.rels}
        images = [c for c in el if c.tag == DRAW + "image" and c.get(XLINK + "href")]
        tree: list = []
        style = self.style_of(el, ctx)
        box = self.box(el)
        self.picture(images, (*box[:2], width, height, *box[4:]), style, tree, ctx)
        if not tree:
            return None
        pic = tree[0]
        props = pic.find(P + "spPr")
        bordered = props.find(A + "ln") is None and there(style["g"])
        if bordered:
            props.append(self.border(style["g"]))
        f, x, y = self.placed(pic, "picture")
        blip = pic.find(P + "blipFill").find(A + "blip")
        target = self.rels.get(blip.get(odp.R + "embed") or "")
        if target is None:  # an SVG alone: Latheport draws those
            return None
        f.part = target[1]
        if shapes.picture_is_plain(pic.find(P + "blipFill"), props):
            f.chart = None
        else:
            if bordered:
                f.chart.pad = (border_width(style["g"]) / 2,) * 4
            for ext in blip.findall(A + "extLst"):
                blip.remove(ext)
        return f, x, y

    def chart_of(self, el):
        """The chart an object holds, in its own colours; None when it is none, or of a kind not drawn."""
        href = (el.get(XLINK + "href") or "").removeprefix("./").rstrip("/")
        if not href or not self.pkg.has(href + "/content.xml"):
            return None
        try:
            found, points = odp.read_chart(self.pkg.xml(href + "/content.xml"), self, odp.chart_looks(self.pkg, href))
        except (ValueError, TypeError, AttributeError, IndexError, KeyError):
            return None
        if found is not None and points and all(points):
            found.colors = tuple(points)
        return found


def edges(g: dict) -> list:
    return [g.get("fo:border-" + e) or g.get("fo:border") for e in ("top", "left", "bottom", "right")]


def there(g: dict) -> list:
    """The borders a frame has."""
    return [e for e in edges(g) if e and "none" not in e]


def border_width(g: dict) -> float:
    return next((length(p) for e in there(g)[:1] for p in e.split() if length(p) is not None), 0.0) or (0.5 if there(g) else 0.0)


def text_of(el) -> list:
    """The parts of a shape that are its text."""
    return [c for c in el if c.tag.startswith(TEXT)]

