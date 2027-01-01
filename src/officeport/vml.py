"""The older drawings in Word files: VML (ECMA-376 Part 4, 19.1), in w:pict and w:object. Word up to 2007 wrote every text
box, line and watermark this way, and newer ones still do for watermarks. A shape becomes a DrawingML element and is drawn
as the newer drawings are."""

from __future__ import annotations

import re

from . import guides, ppt, shapes
from .model import Floating
from .pptx import PRESET_COLORS, A, P

V = "{urn:schemas-microsoft-com:vml}"
O = "{urn:schemas-microsoft-com:office:office}"
W10 = "{urn:schemas-microsoft-com:office:word}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
KINDS = {"shape", "rect", "line", "group", "oval", "roundrect", "polyline"}
E = ppt.E
UNITS = {"pt": 1.0, "in": 72.0, "cm": 72 / 2.54, "mm": 72 / 25.4, "px": 0.75, "pc": 12.0, "emu": 1 / 12700.0}
SYSTEM = {"window": "FFFFFF", "windowtext": "000000", "buttonface": "F0F0F0", "fuchsia": "FF00FF", "aqua": "00FFFF",
          "olive": "808000", "teal": "008080"}
MAX_GROUPED = 5000


def length(value: str | None, default: float = 0.0) -> float:
    m = re.match(r"\s*(-?\d*\.?\d+)\s*([a-z]*)", value or "")
    if m is None:
        return default
    return float(m.group(1)) * UNITS.get(m.group(2), 1.0 if not m.group(2) else 0.0)


def fraction(value: str | None, default: float) -> float:
    """A share written as "50%", ".5" or "32768f" (65,536ths)."""
    m = re.match(r"\s*(-?\d*\.?\d+)\s*(%|f)?", value or "")
    if m is None:
        return default
    return float(m.group(1)) / {"%": 100.0, "f": 65536.0}.get(m.group(2), 1.0)


def style_of(el) -> dict:
    out = {}
    for item in (el.get("style") or "").split(";"):
        key, colon, value = item.partition(":")
        if colon:
            out[key.strip().lower()] = value.strip()
    return out


def color(value: str | None, base: str = "000000") -> str:
    """A colour: "#4472c4 [3204]", "#369", "red", or "fill darken(118)" of `base`."""
    text = re.sub(r"\[.*?\]", "", value or "").strip().lower()
    m = re.fullmatch(r"#?([0-9a-f]{6}|[0-9a-f]{3})", text)
    if m:
        h = m.group(1)
        return (h if len(h) == 6 else "".join(c * 2 for c in h)).upper()
    m = re.fullmatch(r"fill (darken|lighten)\((\d+)\)", text)
    if m:
        k = min(int(m.group(2)), 255) / 255.0
        parts = [int(base[i:i + 2], 16) for i in (0, 2, 4)]
        return "".join(f"{round(c * k if m.group(1) == 'darken' else 255 - (255 - c) * k):02X}" for c in parts)
    return PRESET_COLORS.get(text) or SYSTEM.get(text) or base


def on(value: str | None, default: bool) -> bool:
    return default if value is None else value.strip().lower() in ("t", "true", "1", "")


class Drawings:
    """Reads the drawings of one Word document (`reader`: docx.Reader)."""

    def __init__(self, reader):
        self.reader = reader
        self.types: dict = {}
        self.count = 0

    def read(self, el) -> tuple | None:
        """(object, its style) of the first shape in a w:pict or w:object."""
        for kind in el.iter(V + "shapetype"):
            self.types.setdefault(kind.get("id") or "", kind)
        for child in el:
            if child.tag.startswith(V) and child.tag[len(V):] in KINDS:
                style = style_of(child)
                w, h = length(style.get("width")), length(style.get("height"))
                f = self.object(child, w, h, 0)
                return (f, style) if f is not None else None
        return None

    def object(self, el, w: float, h: float, depth: int) -> Floating | None:
        self.count += 1
        if self.count > MAX_GROUPED or depth > 8 or not (0 <= w < 14400 and 0 <= h < 14400):
            return None
        kind = el.tag[len(V):]
        if kind == "group":
            return self.group(el, w, h, depth)
        reader, style = self.reader, style_of(el)
        base = self.types.get((el.get("type") or "").lstrip("#"))
        number = re.search(r"_t(\d+)$", el.get("type") or "") or re.fullmatch(r"(\d+)", el.get(O + "spt") or "")
        spt = int(number.group(1)) if number else {"rect": 1, "roundrect": 2, "oval": 3, "line": 20}.get(kind, 0)

        def attribute(name: str):
            """The shape's own, else its type's; \"*\": the type itself."""
            if name == "*":
                return base
            value = el.get(name)
            return value if value is not None or base is None else base.get(name)

        f = Floating(w, h, "line" if spt == 20 else "shape")
        flips = style.get("flip", "")
        rot = style.get("rotation", "")
        f.turn = (float(re.match(r"-?[\d.]+", rot).group(0)) / (65536.0 if rot.endswith("fd") else 1.0)) % 360 \
            if re.match(r"-?\d", rot) else 0.0
        xfrm = E(A + "xfrm", {"rot": round(f.turn * 60000) or None, "flipH": "1" if "x" in flips else None,
                              "flipV": "1" if "y" in flips else None},
                 E(A + "off", {"x": 0, "y": 0}), E(A + "ext", {"cx": round(w * 12700), "cy": round(h * 12700)}))
        image = el.find(V + "imagedata")
        target = reader.rels.get(image.get(R + "id") or "") if image is not None else None
        fill_rgb = color(attribute("fillcolor"), "FFFFFF")
        line = self.line(el, attribute, fill_rgb, on(attribute("stroked"), image is None))
        if target is not None:
            f.kind, f.part = "picture", target[1]
            crop = {k: round(fraction(image.get("crop" + side), 0.0) * 100000) for k, side in
                    (("l", "left"), ("t", "top"), ("r", "right"), ("b", "bottom")) if image.get("crop" + side)}
            blip = E(A + "blip", {R + "embed": image.get(R + "id")})
            if on(image.get("grayscale"), False):
                blip.append(E(A + "grayscl"))
            if image.get("gain") or image.get("blacklevel"):
                gain, black = fraction(image.get("gain"), 1.0), fraction(image.get("blacklevel"), 0.0)
                contrast = gain - 1 if gain <= 1 else 1 - 1 / gain
                blip.append(E(A + "lum", {"bright": round(black * 200000), "contrast": round(contrast * 100000)}))
            blip_fill = E(P + "blipFill", None, blip, E(A + "srcRect", crop) if crop else None,
                          E(A + "stretch", None, E(A + "fillRect")))
            pic = E(P + "pic", None, blip_fill, E(P + "spPr", None, xfrm, E(A + "prstGeom", {"prst": "rect"}), line))
            if not shapes.picture_is_plain(blip_fill, pic.find(P + "spPr")):
                f.chart = shapes.Shape(sp=pic, look=reader.look())
            return f
        words = el.find(V + "textpath")
        if words is not None and words.get("string"):
            geometry = E(A + "prstGeom", {"prst": "rect"})
        else:
            geometry = self.geometry(el, spt, attribute, w, h)
        filled = on(attribute("filled"), True) and spt not in ppt.LINES
        fill = self.fill(el, fill_rgb) if filled else E(A + "noFill")
        f.chart = shapes.Shape(sp=E(P + "sp", None, E(P + "spPr", None, xfrm, geometry, fill, line)), look=reader.look())
        if words is not None and words.get("string"):
            font = style_of(words)
            f.chart.words = shapes.Words(words.get("string")[:2000], font.get("font-family", "").strip("\"' "),
                                         "bold" in font.get("font-weight", ""), "italic" in font.get("font-style", ""))
        box = el.find(V + "textbox")
        text = box.find(W + "txbxContent") if box is not None else None
        if text is not None:
            f.kind = "textbox"
            inset = (box.get("inset") or "").split(",")
            f.insets = tuple(length(inset[k], d) if k < len(inset) and inset[k].strip() else d
                             for k, d in enumerate((7.2, 3.6, 7.2, 3.6)))
            f.valign = {"middle": "center", "bottom": "bottom"}.get(style.get("v-text-anchor", "").split("-")[0], "top")
            flow = style_of(box)
            if flow.get("layout-flow", "").startswith("vertical"):
                f.text_turn = 270 if flow.get("mso-layout-flow-alt") == "bottom-to-top" else 90
            f.nowrap = style.get("mso-wrap-style") == "none"
            reader.box_text(text, f)
        return f

    @staticmethod
    def fill(el, rgb: str):
        found = el.find(V + "fill")
        alpha = fraction(found.get("opacity"), 1.0) if found is not None else 1.0
        if found is not None and not on(found.get("on"), True):
            return E(A + "noFill")
        if found is not None and (found.get("type") or "").startswith("gradient"):
            other = color(found.get("color2"), rgb)
            angle = length(found.get("angle"))
            focus = fraction(found.get("focus"), 0.0)
            shades = [(fraction(at, 0.0), color(one, rgb)) for at, _s, one in
                      (part.strip().partition(" ") for part in (found.get("colors") or "").split(";")[:64]) if one]
            stops = [(round(min(max(at, 0.0), 1.0) * 100000), one)
                     for at, one in ppt.along(shades if len(shades) > 1 else [(0.0, rgb), (1.0, other)], focus)]
            how = E(A + "path", {"path": "circle"}) if found.get("type") == "gradientRadial" else \
                E(A + "lin", {"ang": int(((90 - angle) % 360) * 60000)})
            return E(A + "gradFill", None, E(A + "gsLst", None, *(E(A + "gs", {"pos": k}, ppt._srgb(c, alpha)) for k, c in stops)), how)
        return E(A + "solidFill", None, ppt._srgb(rgb, alpha))

    @staticmethod
    def line(el, attribute, fill_rgb: str, drawn: bool):
        found = el.find(V + "stroke")
        if not drawn or (found is not None and not on(found.get("on"), True)):
            return E(A + "ln", None, E(A + "noFill"))
        weight = (found.get("weight") if found is not None else None) or attribute("strokeweight")
        width = length(weight, 0.75)
        if width > 1584 and weight.strip().isdigit():  # LibreOffice writes it in EMU, without saying so
            width /= 12700
        rgb = (found.get("color") if found is not None else None) or attribute("strokecolor")
        ln = E(A + "ln", {"w": round(min(width, 600.0) * 12700)},
               E(A + "solidFill", None, ppt._srgb(color(rgb, fill_rgb if "fill" in (rgb or "") else "000000"), fraction(found.get("opacity"), 1.0) if found is not None else 1.0)))
        if found is not None:
            dash = {"dash": "dash", "dashdot": "dashDot", "longdash": "lgDash", "longdashdot": "lgDashDot",
                    "longdashdotdot": "lgDashDotDot", "shortdash": "sysDash", "shortdot": "sysDot", "1 1": "sysDot",
                    "shortdashdot": "sysDashDot", "shortdashdotdot": "sysDashDotDot", "dot": "dot",
                    "3 1": "sysDash"}.get((found.get("dashstyle") or "").lower())
            if dash:
                ln.append(E(A + "prstDash", {"val": dash}))
            for name, tag in (("startarrow", "headEnd"), ("endarrow", "tailEnd")):
                arrow = {"block": "triangle", "classic": "stealth", "diamond": "diamond", "oval": "oval",
                         "open": "arrow"}.get(found.get(name) or "")
                if arrow:
                    ln.append(E(A + tag, {"type": arrow, "w": "med", "len": "med"}))
        return ln

    def geometry(self, el, spt: int, attribute, width: float, height: float):
        base = self.types.get((el.get("type") or "").lstrip("#"))
        adjust = [int(v) if re.fullmatch(r"-?\d{1,9}", v.strip()) else None for v in (attribute("adj") or "").split(",")]
        if base is not None and base.get("adj") and el.get("adj"):  # an empty place keeps the type's own
            own = [int(v) if re.fullmatch(r"-?\d{1,9}", v.strip()) else None for v in base.get("adj").split(",")]
            adjust = [v if v is not None else own[k] if k < len(own) else None for k, v in enumerate(adjust)] + own[len(adjust):]
        if spt == 2 and el.tag == V + "roundrect":
            return guides.preset("roundRect", [("adj", round(min(max(fraction(el.get("arcsize"), 0.2), 0.0), 0.5) * 100000))])
        path = self.path(el, attribute, adjust, width, height) if spt not in (1, 3, 20, 75, 202) else None
        if path is None:
            path = guides.legacy(spt, adjust)
        if path is not None:
            return path
        name = ppt.PRESETS.get(spt)
        if name is None:
            if spt:
                self.reader.doc.unsupported[f"shape type {spt} (drawn as a rectangle)"] += 1
            name = "rect"
        return guides.preset(name, guides.adjustments(spt, adjust, width, height) if width and height else None)

    @staticmethod
    def path(el, attribute, adjust: list, width: float, height: float):
        """A drawn outline: v:shape's path, with its formulas."""
        w, h = ([int(v) for v in re.findall(r"-?\d+", attribute("coordsize") or "")[:2]] + [1000, 1000])[:2]
        x0, y0 = ([int(v) for v in re.findall(r"-?\d+", attribute("coordorigin") or "")[:2]] + [0, 0])[:2]
        text = attribute("path") or ""
        if not text or w <= 0 or h <= 0 or "-21474836" in text:  # (LibreOffice writes formulas' numbers here, not the formulas)
            return None
        results, stretch = [], None
        base = attribute("*")
        for holder in (base, el):
            found = holder.find(V + "formulas") if holder is not None else None
            if found is not None:
                results = guides.written([f.get("eqn") for f in found.findall(V + "f")], [v or 0 for v in adjust], w, h)
            found = holder.find(V + "path") if holder is not None else None
            if found is not None and found.get("limo"):
                stretch = guides.limo(found.get("limo"), w, h, width, height)
        if "@" in text and not results:
            return None
        return guides.vml_path(text, results, (x0, y0), w, h, stretch)

    def group(self, el, w: float, h: float, depth: int) -> Floating:
        cw, ch = ([int(v) for v in re.findall(r"-?\d+", el.get("coordsize") or "")[:2]] + [1000, 1000])[:2]
        ox, oy = ([int(v) for v in re.findall(r"-?\d+", el.get("coordorigin") or "")[:2]] + [0, 0])[:2]
        sx, sy = w / (cw or 1000), h / (ch or 1000)
        group = Floating(w, h, "group", chart=[])
        for child in el:
            if not child.tag.startswith(V) or child.tag[len(V):] not in KINDS:
                continue
            style = style_of(child)
            if child.tag == V + "line":
                (x1, y1), (x2, y2) = ends(child)
                x, y, mw, mh = min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)
            else:
                x, y, mw, mh = (length(style.get(k)) for k in ("left", "top", "width", "height"))
            m = self.object(child, abs(mw * sx), abs(mh * sy), depth + 1)
            if m is None:
                continue
            m.h_off, m.v_off = (x - ox) * sx, (y - oy) * sy
            if child.tag == V + "line" and (x2 < x1) != (y2 < y1):
                m.chart.flip(False, True)
            if m.kind == "group":
                for inner in m.chart:
                    inner.h_off += m.h_off
                    inner.v_off += m.v_off
                group.chart.extend(m.chart)
            else:
                group.chart.append(m)
        return group


def ends(el) -> tuple:
    """A v:line's two ends."""
    out = []
    for name in ("from", "to"):
        parts = (el.get(name) or "").split(",")
        out.append((length(parts[0]) if parts else 0.0, length(parts[1]) if len(parts) > 1 else 0.0))
    return out[0], out[1]


def place(f: Floating, style: dict, el) -> None:
    """Where an anchored shape sits (its style's mso-position-*), and how text goes round it (w10:wrap)."""
    f.h_rel = {"margin": "margin", "page": "page", "left-margin-area": "leftMargin", "right-margin-area": "rightMargin",
               "char": "character"}.get(style.get("mso-position-horizontal-relative", ""), "column")
    f.v_rel = {"margin": "margin", "page": "page", "line": "line", "top-margin-area": "topMargin",
               "bottom-margin-area": "bottomMargin"}.get(style.get("mso-position-vertical-relative", ""), "paragraph")
    f.h_align = {"left": "left", "center": "center", "right": "right", "inside": "left", "outside": "right"}.get(
        style.get("mso-position-horizontal", ""))
    f.v_align = {"top": "top", "center": "center", "bottom": "bottom", "inside": "top", "outside": "bottom"}.get(
        style.get("mso-position-vertical", ""))
    f.h_off += length(style.get("margin-left")) + length(style.get("left"))
    f.v_off += length(style.get("margin-top")) + length(style.get("top"))
    wrap = next(el.iter(W10 + "wrap"), None)
    kind = wrap.get("type") if wrap is not None else None
    f.wrap = {"square": "square", "tight": "tight", "through": "through", "topAndBottom": "topAndBottom"}.get(kind or "", "none")
    f.behind = f.wrap == "none" and style.get("z-index", "0").startswith("-")
    f.sides = (wrap.get("side") if wrap is not None else None) or "both"
    if f.sides not in ("left", "right", "largest"):
        f.sides = "both"
    f.dist = (length(style.get("mso-wrap-distance-top")), length(style.get("mso-wrap-distance-bottom")))
    f.apart = (length(style.get("mso-wrap-distance-left", "9pt")), length(style.get("mso-wrap-distance-right", "9pt")))
