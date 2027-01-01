"""Shapes kept as Office 97's drawing properties ([MS-ODRAW] 2.3, 2.4.24): in a .doc as OfficeArtFOPT records, in an .rtf as
{\\sp{\\sn name}{\\sv value}}. They become DrawingML elements as a .ppt's do (ppt.PptDeck) and are drawn by the slides'
painter."""

from __future__ import annotations

import re
import struct
from collections.abc import Callable

from . import ppt, shapes
from .model import Floating
from .ppt import REL
from .pptx import A, P

E = ppt.E
WORDS = range(136, 176)  # WordArt: text drawn as a shape
# the names of the properties in an .rtf (the Rich Text Format Specification's \sn table) and their numbers in a .doc
NAMES = {"rotation": 0x0004, "lTxid": 0x0080, "dxTextLeft": 0x0081, "dyTextTop": 0x0082, "dxTextRight": 0x0083,
         "dyTextBottom": 0x0084, "WrapText": 0x0085, "anchorText": 0x0087, "txflTextFlow": 0x0088, "gtextSize": 0x00C3,
         "cropFromTop": 0x0100, "cropFromBottom": 0x0101, "cropFromLeft": 0x0102, "cropFromRight": 0x0103, "pib": 0x0104,
         "pictureContrast": 0x0108, "pictureBrightness": 0x0109, "geoLeft": 0x0140, "geoTop": 0x0141, "geoRight": 0x0142,
         "geoBottom": 0x0143, "adjustValue": 0x0147,
         **{f"adjust{k}Value": 0x0146 + k for k in range(2, 9)}, "fillType": 0x0180, "fillColor": 0x0181, "fillOpacity": 0x0182,
         "fillBackColor": 0x0183, "fillBackOpacity": 0x0184, "fillBlip": 0x0186, "fillAngle": 0x018B, "fillFocus": 0x018C,
         "lineColor": 0x01C0, "lineOpacity": 0x01C1, "lineWidth": 0x01CB, "lineDashing": 0x01CE, "lineStartArrowhead": 0x01D0,
         "lineEndArrowhead": 0x01D1, "lineStartArrowWidth": 0x01D2, "lineStartArrowLength": 0x01D3, "lineEndArrowWidth": 0x01D4,
         "lineEndArrowLength": 0x01D5, "lineEndCapStyle": 0x01D7, "shadowType": 0x0200, "shadowColor": 0x0201, "shadowOpacity": 0x0204,
         "shadowOffsetX": 0x0205, "shadowOffsetY": 0x0206}
FLAGS = {"pictureGray": (0x013F, 0x4), "pictureBiLevel": (0x013F, 0x2), "fFilled": (0x01BF, 0x10), "fLine": (0x01FF, 0x8),
         "fFillOK": (0x017F, 0x1), "fLineOK": (0x017F, 0x8), "fShadow": (0x023F, 0x2), "gtextFBold": (0x00FF, 0x20),
         "gtextFItalic": (0x00FF, 0x10)}
TEXTS = {"gtextUNICODE": 0x00C0, "gtextFont": 0x00C5}
ARRAYS = {"pVerticies": 0x0145, "pSegmentInfo": 0x0146, "pGuides": 0x0156, "fillShadeColors": 0x0197}


def named(props: dict) -> tuple[dict, int]:
    """An .rtf shape's named properties by their numbers, and its flips as [MS-ODRAW]'s flags."""
    out: dict = {}
    for name, value in props.items():
        if name in FLAGS:
            pid, bit = FLAGS[name]
            old = out.get(pid, 0)
            out[pid] = old | bit << 16 | (bit if value not in ("0", "") else 0)
        elif name in TEXTS:
            out[TEXTS[name]] = value.encode("utf-16-le", "replace")
        elif name in ARRAYS:
            array = _array(value)
            if array is not None:
                out[ARRAYS[name]] = array
        elif name in NAMES:
            m = re.match(r"\s*(-?\d{1,12})", value)
            if m:
                out[NAMES[name]] = int(m.group(1)) & 0xFFFFFFFF
    flips = 0x40 * (props.get("fFlipH") == "1") | 0x80 * (props.get("fFlipV") == "1")
    return out, flips


def _array(value: str) -> bytes | None:
    """An array of an .rtf ("8;4;(0,0);(10,0)...": each element's size, how many, the elements) as a .doc holds it."""
    head = re.match(r"\s*(\d+)\s*;\s*(\d+)\s*;", value)
    if head is None:
        return None
    rest = value[head.end():][:4_000_000]
    first = re.match(r"\s*\(([^()]*)\)", rest)
    each = first.group(1).count(",") + 1 if first else 1
    nums = [int(v) for v in re.findall(r"-?\d{1,12}", rest)]
    count = min(len(nums) // each, 65535)
    if each == 2:
        return struct.pack("<HHH", count, 0, 8) + b"".join(struct.pack("<I", v & 0xFFFFFFFF) for v in nums[:2 * count])
    return struct.pack("<HHH", count, 0, 2 * each) + b"".join(struct.pack("<H", v & 0xFFFF) for v in nums[:each * count])


def number(props: dict, pid: int, default: int) -> int:
    v = props.get(pid)
    return ppt._signed(v) if isinstance(v, int) else default


class Drawer(ppt.PptDeck):
    """Makes the elements; `picture_of(k)` gives the part of the document's k-th picture."""

    def __init__(self, unsupported, picture_of: Callable):
        self.unsupported, self.picture_of = unsupported, picture_of
        self.rid = 0
        self.rels: dict = {}
        self.look = shapes.Look(None, self.rels)

    def image_rel(self, pib: int, rels: dict) -> str | None:
        name = self.picture_of(pib)
        if name is None:
            return None
        self.rid += 1
        rels[f"rImg{self.rid}"] = (REL + "image", name)
        return f"rImg{self.rid}"

    def interactive(self, rec, ctx: dict) -> None:
        return None

    def object(self, kind: int, flags: int, props: dict, w: float, h: float) -> Floating:
        """A shape as an object of that size (its anchor's box), with where its text goes."""
        rot = ppt._fixed(props[0x0004]) % 360.0 if isinstance(props.get(0x0004), int) else 0.0
        f = Floating(w, h, "line" if kind == 20 else "shape")
        if 45 <= rot < 135 or 225 <= rot < 315:  # the anchor of a shape on its side is the box it covers
            f.width, f.height, f.h_off, f.v_off = h, w, (w - h) / 2, (h - w) / 2
        f.turn = rot
        info = {"type": kind, "flags": flags, "spid": 0, "ph": 0, "text": None}
        box = (0.0, 0.0, f.width * 12700, f.height * 12700, rot)
        ctx = {"rels": self.rels, "scheme": ppt.DEFAULT_SCHEME}
        tree: list = []
        pib = props.get(0x0104)
        if isinstance(pib, int) and pib:
            part = self.picture_of(pib)
            if part is None:
                self.unsupported["pictures that could not be read"] += 1
                f.kind = "box"
                return f
            f.kind, f.part = "picture", part
            self.picture(info, props, box, tree, ctx)
            if tree and not shapes.picture_is_plain(tree[0].find(P + "blipFill"), tree[0].find(P + "spPr")):
                f.chart = shapes.Shape(sp=tree[0], look=self.look)
            return f
        text_flags = ppt.flag(props, 0x017F, 0x1, True), ppt.flag(props, 0x017F, 0x8, True)
        fill = self.fill(props, self.rels, ctx["scheme"]) if text_flags[0] and kind not in ppt.LINES else [E(A + "noFill")]
        line = self.line(props, ctx["scheme"]) if text_flags[1] else E(A + "ln", None, E(A + "noFill"))
        geometry = E(A + "prstGeom", {"prst": "rect"}) if kind in WORDS else \
            self.geometry(info, props, (f.width, f.height))
        f.chart = shapes.Shape(sp=E(P + "sp", None, E(P + "spPr", None, self.xfrm(info, box), geometry, *fill, line,
                                                                *self.shadow(props, ctx["scheme"]))), look=self.look)
        if kind in WORDS:
            text, font = (props[pid].decode("utf-16-le", "ignore").split("\0")[0] if isinstance(props.get(pid), bytes) else ""
                          for pid in (0x00C0, 0x00C5))
            bold = number(props, 0x00FF, 0)
            f.chart.words = shapes.Words(text[:2000], font, bool(bold & 0x20), bool(bold & 0x10))
        part = self.picture_of(props[0x0186]) if isinstance(props.get(0x0186), int) and props.get(0x0180) in (2, 3) else None
        if part:
            f.parts.append(part)
        f.insets = tuple(number(props, pid, d) / 12700.0 for pid, d in
                         ((0x0081, 91440), (0x0082, 45720), (0x0083, 91440), (0x0084, 45720)))
        f.valign = {1: "center", 2: "bottom", 4: "center", 5: "bottom"}.get(number(props, 0x0087, 0), "top")
        f.text_turn = {1: 90, 2: 270, 3: 90, 5: 90}.get(number(props, 0x0088, 0), 0)
        f.nowrap = number(props, 0x0085, 0) == 2
        return f
