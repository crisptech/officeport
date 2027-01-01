"""The drawn objects of a written .docx: shapes and text boxes (wps:wsp), groups (wpg:wgp), pictures with their cropping and
effects (pic:pic), charts (a chart part) and WordArt, which Word itself keeps as VML (v:textpath). ECMA-376 Part 1, 20 and 21;
[MS-ODRAWXML] 2.18 and 2.19 for wps and wpg."""

from __future__ import annotations

import math
import re

from . import drawn, pptx
from .common import quoteattr
from .model import Floating

URI = "http://schemas.openxmlformats.org/drawingml/2006/"
WPS_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPG_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
DASH_NAMES = {tuple(v): k for k, v in reversed(list(pptx.DASHES.items()))}


def emu(value: float) -> int:
    return round(value * 12700)


def size(value: float) -> int:
    return max(round(value * 12700), 0)


def share(value: float) -> int:
    return round(value * 100000)


def color(rgb: str, alpha: float = 1.0) -> str:
    inner = f'<a:alpha val="{share(alpha)}"/>' if alpha < 0.999 else ""
    return f'<a:srgbClr val="{rgb}">{inner}</a:srgbClr>'


def effects(fx: tuple, alpha: float = 1.0) -> str:
    """A picture's colour effects and opacity, inside its a:blip."""
    out = [f'<a:alphaModFix amt="{share(alpha)}"/>'] if alpha < 0.999 else []
    for one in fx:
        if one[0] == "gray":
            out.append("<a:grayscl/>")
        elif one[0] == "bilevel":
            out.append(f'<a:biLevel thresh="{share(one[1])}"/>')
        elif one[0] == "duotone":
            out.append(f"<a:duotone>{color(one[1])}{color(one[2])}</a:duotone>")
        elif one[0] == "lum":
            out.append(f'<a:lum bright="{share(one[1])}" contrast="{share(one[2])}"/>')
    return "".join(out)


def crop(sides: tuple) -> str:
    return "<a:srcRect" + "".join(f' {k}="{share(v)}"' for k, v in zip("ltrb", sides, strict=True) if abs(v) > 1e-6) + "/>"


def line(ln) -> str:
    if ln is None:
        return "<a:ln><a:noFill/></a:ln>"
    cap = {1: ' cap="rnd"', 2: ' cap="sq"'}.get(ln.cap, "")
    out = [f'<a:ln w="{size(ln.width)}"{cap}><a:solidFill>{color(ln.color, ln.alpha)}</a:solidFill>']
    if ln.dash:
        name = DASH_NAMES.get(tuple(ln.dash))
        if name:
            out.append(f'<a:prstDash val="{name}"/>')
        else:
            pairs = zip(ln.dash[::2], ln.dash[1::2], strict=False)
            out.append("<a:custDash>" + "".join(f'<a:ds d="{share(a)}" sp="{share(b)}"/>' for a, b in pairs) + "</a:custDash>")
    for tag, end in (("headEnd", ln.head), ("tailEnd", ln.tail)):
        if end and end[0] not in (None, "none"):
            out.append(f'<a:{tag} type="{end[0]}" w="{end[1]}" len="{end[2]}"/>')
    return "".join(out) + "</a:ln>"


def geometry(d) -> str:
    if d.name is not None:
        guides = "".join(f'<a:gd name={quoteattr(g.get("name") or "")} fmla={quoteattr(g.get("fmla") or "")}/>'
                         for g in d.geometry.iter(drawn.A + "gd"))
        return f'<a:prstGeom prst="{d.name}"><a:avLst>{guides}</a:avLst></a:prstGeom>'
    out = []
    for segments, filled, stroked in d.paths:
        how = ' fill="none"' if not filled else f' fill="{filled}"' if isinstance(filled, str) else ""
        out.append(f'<a:path w="{max(size(d.w), 1)}" h="{max(size(d.h), 1)}"{how}{"" if stroked else " stroke=" + chr(34) + "0" + chr(34)}>')
        for s in segments:
            if s[0] == "z":
                out.append("<a:close/>")
                continue
            tag = {"m": "moveTo", "l": "lnTo", "c": "cubicBezTo"}[s[0]]
            points = "".join(f'<a:pt x="{emu(x)}" y="{emu(y)}"/>' for x, y in zip(s[1::2], s[2::2], strict=True))
            out.append(f"<a:{tag}>{points}</a:{tag}>")
        out.append("</a:path>")
    return ("<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst>"
            + "".join(out) + "</a:pathLst></a:custGeom>")


class Drawings:
    """Writes the objects of `writer` (a docxwrite.Writer), whose parts, rels and text they use."""

    def __init__(self, writer):
        self.w = writer
        self.charts = 0

    def number(self) -> int:
        self.w.shapes += 1
        return self.w.shapes

    # --- an object by itself -----------------------------------------------------------------------------

    def graphic(self, f, w: float, h: float, pad: tuple = (0.0, 0.0)) -> str | None:
        """The a:graphic of an object, None when there is nothing to draw it from. `pad`: what its box has to its left and
        above it, given outside the drawing."""
        uri, content = {"chart": URI + "chart", "group": WPG_URI, "picture": URI + "picture"}.get(f.kind, WPS_URI), None
        if f.kind == "chart":
            content = self.chart(f.chart)
        elif f.kind == "group":
            content = self.group(f, w, h, 0.0, 0.0, "wgp")
        else:
            content = self.member(f, -pad[0], -pad[1], w, h)
        return f'<a:graphic><a:graphicData uri="{uri}">{content}</a:graphicData></a:graphic>' if content else None

    def chart(self, chart) -> str | None:
        from . import pptxwrite

        if chart is None or not chart.series:
            return None
        self.charts += 1
        name = f"charts/chart{self.charts}.xml"
        self.w.parts["word/" + name] = pptxwrite._xml(pptxwrite.chart_space(chart, drawn.accents(chart)))
        rid = self.w.rel("chart", name)
        return f'<c:chart xmlns:c="{URI}chart" r:id="{rid}"/>'

    def group(self, f, w: float, h: float, x: float, y: float, tag: str) -> str | None:
        inner = []
        for m, mx, my in drawn.members(f.chart or []):
            if m.kind == "group":
                one = self.group(m, m.width, m.height, mx, my, "grpSp")
            elif m.kind == "chart":
                ref = self.chart(m.chart)
                n = self.number()
                one = ref and (f'<wpg:graphicFrame><wpg:cNvPr id="{n}" name="Chart {n}"/><wpg:cNvFrPr/><wpg:xfrm><a:off '
                               f'x="{emu(mx)}" y="{emu(my)}"/><a:ext cx="{size(m.width)}" cy="{size(m.height)}"/></wpg:xfrm>'
                               f'<a:graphic><a:graphicData uri="{URI}chart">{ref}</a:graphicData></a:graphic></wpg:graphicFrame>')
            else:
                one = self.member(m, mx, my, m.width, m.height)
            if one:
                inner.append(one)
            else:
                self.w.note_count(f"{m.kind} in a group left out")
        if not inner:
            return None
        n = self.number()
        rot = f' rot="{round(getattr(f, "turn", 0.0) * 60000)}"' if getattr(f, "turn", 0.0) else ""
        own = f'<wpg:cNvPr id="{n}" name="Group {n}"/>' if tag == "grpSp" else ""
        return (f'<wpg:{tag}>{own}<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm{rot}><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext '
                f'cx="{size(w)}" cy="{size(h)}"/><a:chOff x="0" y="0"/><a:chExt cx="{size(w)}" cy="{size(h)}"/></a:xfrm>'
                f'</wpg:grpSpPr>{"".join(inner)}</wpg:{tag}>')

    # --- shapes and pictures ------------------------------------------------------------------------------

    def fill(self, fill) -> str:
        if fill is None:
            return "<a:noFill/>"
        if fill[0] == "solid":
            return f"<a:solidFill>{color(fill[1], fill[2])}</a:solidFill>"
        if fill[0] == "grad":
            stops = "".join(f'<a:gs pos="{share(p)}">{color(c, a)}</a:gs>' for p, c, a in fill[1])
            way = (f'<a:lin ang="{round(fill[2] % 360 * 60000)}" scaled="0"/>' if fill[2] is not None else
                   f'<a:path path="{fill[3]}"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>')
            return f'<a:gradFill rotWithShape="1"><a:gsLst>{stops}</a:gsLst>{way}</a:gradFill>'
        _kind, part, sides, alpha, tile, stretch, fx = fill
        rid = self.w.picture_rel(part)
        if rid is None:
            return "<a:noFill/>"
        rect = "".join(f' {k}="{share(v)}"' for k, v in zip("ltrb", stretch, strict=True) if abs(v) > 1e-6)
        way = '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>' if tile else \
            f"<a:stretch><a:fillRect{rect}/></a:stretch>"
        return f'<a:blipFill><a:blip r:embed="{rid}">{effects(fx, alpha)}</a:blip>{crop(sides)}{way}</a:blipFill>'

    def properties(self, d, x: float, y: float, tag: str) -> str:
        turn = (f' rot="{round(d.rot * 60000)}"' if d.rot else "") + (' flipH="1"' if d.flip_h else "") + (' flipV="1"' if d.flip_v else "")
        shadow = ""
        if d.shadow is not None:
            rgb, alpha, dx, dy = d.shadow
            far, way = math.hypot(dx, dy), math.degrees(math.atan2(dy, dx)) % 360
            shadow = (f'<a:effectLst><a:outerShdw blurRad="0" dist="{size(far)}" dir="{round(way * 60000)}" algn="ctr" '
                      f'rotWithShape="0">{color(rgb, alpha)}</a:outerShdw></a:effectLst>')
        fill = self.fill(d.fill) if tag != "pic" or d.fill is not None else ""
        ln = line(d.line) if tag != "pic" or d.line is not None else ""
        return (f'<{tag}:spPr><a:xfrm{turn}><a:off x="{emu(x + d.x)}" y="{emu(y + d.y)}"/><a:ext cx="{size(d.w)}" '
                f'cy="{size(d.h)}"/></a:xfrm>{geometry(d)}{fill}{ln}{shadow}</{tag}:spPr>')

    def member(self, f, x: float, y: float, w: float, h: float) -> str | None:
        """A picture, shape, line or text box, by itself or in a group."""
        d = drawn.of(f, w, h)
        if d is None:
            return None
        n = self.number()
        if d.part is not None:
            rid = self.w.picture_rel(d.part)
            if rid is None:
                return None
            return (f'<pic:pic xmlns:pic="{URI}picture"><pic:nvPicPr><pic:cNvPr id="{n}" name="Picture {n}"/><pic:cNvPicPr/>'
                    f'</pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}">{effects(d.effects, d.alpha)}</a:blip>{crop(d.crop)}'
                    f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill>{self.properties(d, x, y, "pic")}</pic:pic>')
        blocks, body = getattr(f, "blocks", []), ""
        if d.words is not None and not blocks:  # in a group, where VML can't go
            blocks, d.fill, d.line = drawn.stand_in(d.words, h), None, None
        attrs = ' rot="0" vert="horz"'
        if blocks:
            body = f"<wps:txbx><w:txbxContent>{self.w.blocks(blocks)}</w:txbxContent></wps:txbx>"
        if blocks and hasattr(f, "insets"):
            left, top, right, bottom = f.insets if d.words is None else (0, 0, 0, 0)
            way = {90: "vert", 270: "vert270"}.get(f.text_turn, "horz")
            attrs = (f' rot="0" vert="{way}" wrap="{"none" if f.nowrap else "square"}" lIns="{size(left)}" tIns="{size(top)}" '
                     f'rIns="{size(right)}" bIns="{size(bottom)}" anchor="{ {"center": "ctr", "bottom": "b"}.get(f.valign, "t") }"')
        kind = ' txBox="1"' if blocks and d.is_box else ""
        return (f'<wps:wsp><wps:cNvPr id="{n}" name="Shape {n}"/><wps:cNvSpPr{kind}/>{self.properties(d, x, y, "wps")}{body}'
                f"<wps:bodyPr{attrs}><a:noAutofit/></wps:bodyPr></wps:wsp>")

    # --- WordArt ------------------------------------------------------------------------------------------

    def word_art(self, f, w: float, h: float) -> str | None:
        """Stretched text as Word writes a watermark: a VML shape with its text along a path."""
        if f.kind == "group" or getattr(f, "blocks", None):
            return None
        d = drawn.of(f, w, h)
        if d is None or d.words is None:
            return None
        n = self.number()
        style = [f"width:{w:g}pt", f"height:{h:g}pt"]
        if d.rot:
            style.append(f"rotation:{d.rot:g}")
        if isinstance(f, Floating):
            style = ["position:absolute", f"margin-left:{f.h_off:g}pt", f"margin-top:{f.v_off:g}pt", *style,
                     f"z-index:{-n if f.behind else n}"]
            if f.h_align:
                style.append("mso-position-horizontal:" + f.h_align)
            if f.v_align:
                style.append("mso-position-vertical:" + f.v_align)
            style.append("mso-position-horizontal-relative:" + {"margin": "margin", "page": "page", "character": "char"}.get(f.h_rel, "text"))
            style.append("mso-position-vertical-relative:" + {"margin": "margin", "page": "page", "line": "line"}.get(f.v_rel, "text"))
        rgb, alpha = (d.fill[1], d.fill[2]) if d.fill and d.fill[0] == "solid" else ("808080", 1.0)
        words = d.words
        font = re.sub(r"[^\w .-]", "", words.font) or "Arial"
        look = f"font-family:&quot;{font}&quot;;font-size:1pt"
        look += ";font-weight:bold" * words.bold + ";font-style:italic" * words.italic
        return (f'<w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
                f'<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">'
                f'<v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/>'
                f'<v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/>'
                f'<v:f eqn="if @0 @4 21600"/></v:formulas><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
                f'<v:shape id="WordArt{n}" type="#_x0000_t136" style="{";".join(style)}" fillcolor="#{rgb}" stroked="f">'
                f'<v:fill opacity="{alpha:g}"/><v:textpath style="{look}" string={quoteattr(words.text)}/></v:shape></w:pict>')
