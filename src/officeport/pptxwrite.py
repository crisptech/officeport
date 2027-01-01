"""Presentations written as PowerPoint presentations (.pptx), from the slide model officeport draws.

Every presentation kind officeport reads (PowerPoint .pptx and its kin, PowerPoint 97-2003 .ppt, Visio .vsdx,
OpenDocument .odp and .odg) is a pptx.Deck of PresentationML parts. The writer puts those parts into a fresh
PresentationML package after ECMA-376 (5th edition), Part 1 (PresentationML and DrawingML) and Part 2 (Open
Packaging Conventions):

- the package: [Content_Types].xml naming every part (Default by extension for pictures, Override for each XML
  part), _rels/.rels, docProps/core.xml and app.xml, ppt/presentation.xml (sldMasterIdLst, notesMasterIdLst,
  sldIdLst, sldSz, notesSz, defaultTextStyle), presProps, viewProps and tableStyles, every part reached from a
  relationship and every relationship reaching a part;
- per slide its layout, the layout's master and the master's theme (a theme made from the deck's colours and fonts
  when the source has none), slide ids from 256 and master and layout ids from 2147483648, all unique;
- shapes, pictures, groups, tables (a:tbl in a graphicFrame), text, fills, lines, backgrounds and notes as the
  model holds them, each element's children put in the schema's order and the ones a reader needs made when the
  model leaves them out (non-visual properties with ids unique per slide, a group's transform, a cell's text body,
  a text body's paragraph); markup-compatibility choices resolved as the painter draws them (the Fallback, but a
  shape with an equation as PowerPoint writes one: the equation, and its text for programs that set none), extension lists and elements of other namespaces left out;
- what the painter does on top of the model written as PowerPoint keeps it: the shrink an .odp asks for
  (style:shrink-to-fit) as normAutofit's fontScale and lnSpcReduction, an .odp chart object as a chart part with its
  values (c:strLit / c:numLit), a picture as a media part (deduplicated);
- what can't be written is counted by name in the report ("not_written").

check() is the package's structural checker (the tests run it on every file written).
"""

from __future__ import annotations

import copy
import io
import math
import posixpath
import re
import uuid
import zipfile
from collections import Counter
from dataclasses import replace
from pathlib import Path
from xml.etree import ElementTree as ET

from . import chart as charts
from . import maths, pptx
from .errors import OfficeportError
from .fonts import FontBook
from .model import kept_link
from .pptx import A14, MC, A, C, P, R
from .xychart import DASHES

NSMAP = {
    "a": A[1:-1], "p": P[1:-1], "r": R[1:-1], "c": C[1:-1],
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/", "dcterms": "http://purl.org/dc/terms/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
    "a14": A14[1:-1], "m": maths.M[1:-1], "mc": MC[1:-1],
}
SVG_BLIP = "{" + NSMAP["asvg"] + "}svgBlip"
SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"  # the extension PowerPoint 2016 and later keep an SVG picture in
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFDOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
PML = "application/vnd.openxmlformats-officedocument.presentationml."
TYPES = {
    "presentation": PML + "presentation.main+xml",
    "slide": PML + "slide+xml",
    "slideLayout": PML + "slideLayout+xml",
    "slideMaster": PML + "slideMaster+xml",
    "notesSlide": PML + "notesSlide+xml",
    "notesMaster": PML + "notesMaster+xml",
    "presProps": PML + "presProps+xml",
    "viewProps": PML + "viewProps+xml",
    "tableStyles": PML + "tableStyles+xml",
    "theme": "application/vnd.openxmlformats-officedocument.theme+xml",
    "chart": "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    "core": "application/vnd.openxmlformats-package.core-properties+xml",
    "app": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
}
REL_CORE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
URI_TABLE = "http://schemas.openxmlformats.org/drawingml/2006/table"
URI_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
EMU = 12700
MAX_DEPTH = 32
IMAGE_TYPES = {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp", "tiff": "image/tiff",
               "emf": "image/x-emf", "wmf": "image/x-wmf", "svg": "image/svg+xml"}

for _k, _v in NSMAP.items():
    ET.register_namespace(_k, _v)


def _q(name: str) -> str:
    pre, local = name.split(":")
    return "{" + NSMAP[pre] + "}" + local


def _local(el) -> str:
    tag = el.tag if isinstance(el.tag, str) else ""
    return tag.rsplit("}", 1)[-1]


# --- the schema's child order (ECMA-376 Part 1, pml.xsd and dml-main.xsd) ----------------------------------------
# Each element's children as a sequence of slots: a name, a tuple of names of which one may come (a choice), or a
# list (any number of the names inside, in any order). A child that fits no slot is left out and counted.

FILL = ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill")
LN_FILL = ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill")
EFFECT = ("a:effectLst", "a:effectDag")
COLOR = ("a:scrgbClr", "a:srgbClr", "a:hslClr", "a:sysClr", "a:schemeClr", "a:prstClr")
SHAPES = ["p:sp", "p:grpSp", "p:graphicFrame", "p:cxnSp", "p:pic", "p:contentPart", "mc:AlternateContent"]
LN = [LN_FILL, ("a:prstDash", "a:custDash"), ("a:round", "a:bevel", "a:miter"), "a:headEnd", "a:tailEnd"]
TPR = ["a:ln", FILL, EFFECT, "a:highlight", ("a:uLnTx", "a:uLn"), ("a:uFillTx", "a:uFill"), "a:latin", "a:ea",
       "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl"]
PPR = ["a:lnSpc", "a:spcBef", "a:spcAft", ("a:buClrTx", "a:buClr"), ("a:buSzTx", "a:buSzPct", "a:buSzPts"),
       ("a:buFontTx", "a:buFont"), ("a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip"), "a:tabLst", "a:defRPr"]
LST = ["a:defPPr", *[f"a:lvl{k}pPr" for k in range(1, 10)]]
BODY = ["a:bodyPr", "a:lstStyle", ["a:p"]]
BLIP_FILL = ["a:blip", "a:srcRect", ("a:tile", "a:stretch")]
GROUP = ["p:nvGrpSpPr", "p:grpSpPr", SHAPES]
NV = ["p:cNvPr", None, "p:nvPr"]  # the middle slot is the kind's own (cNvSpPr...)
SPACING = [("a:spcPct", "a:spcPts")]

ORDER_NAMES = {
    "p:sld": ["p:cSld", "p:clrMapOvr", "p:transition", "p:timing"],
    "p:sldLayout": ["p:cSld", "p:clrMapOvr", "p:transition", "p:timing", "p:hf"],
    "p:sldMaster": ["p:cSld", "p:clrMap", "p:sldLayoutIdLst", "p:transition", "p:timing", "p:hf", "p:txStyles"],
    "p:notesSlide": ["p:cSld", "p:clrMapOvr"],
    "p:notesMaster": ["p:cSld", "p:clrMap", "p:hf", "p:notesStyle"],
    "p:cSld": ["p:bg", "p:spTree"],
    "p:bg": [("p:bgPr", "p:bgRef")],
    "p:bgPr": [FILL, EFFECT],
    "p:bgRef": [COLOR],
    "p:spTree": GROUP,
    "p:grpSp": GROUP,
    "p:nvGrpSpPr": ["p:cNvPr", "p:cNvGrpSpPr", "p:nvPr"],
    "p:nvSpPr": ["p:cNvPr", "p:cNvSpPr", "p:nvPr"],
    "p:nvPicPr": ["p:cNvPr", "p:cNvPicPr", "p:nvPr"],
    "p:nvCxnSpPr": ["p:cNvPr", "p:cNvCxnSpPr", "p:nvPr"],
    "p:nvGraphicFramePr": ["p:cNvPr", "p:cNvGraphicFramePr", "p:nvPr"],
    "p:cNvPr": ["a:hlinkClick", "a:hlinkHover"],
    "p:cNvSpPr": ["a:spLocks"],
    "p:cNvPicPr": ["a:picLocks"],
    "p:cNvGrpSpPr": ["a:grpSpLocks"],
    "p:cNvCxnSpPr": ["a:cxnSpLocks", "a:stCxn", "a:endCxn"],
    "p:cNvGraphicFramePr": ["a:graphicFrameLocks"],
    "p:nvPr": ["p:ph"],
    "p:sp": ["p:nvSpPr", "p:spPr", "p:style", "p:txBody"],
    "p:pic": ["p:nvPicPr", "p:blipFill", "p:spPr", "p:style"],
    "p:cxnSp": ["p:nvCxnSpPr", "p:spPr", "p:style"],
    "p:graphicFrame": ["p:nvGraphicFramePr", "p:xfrm", "a:graphic"],
    "p:blipFill": BLIP_FILL,
    "a:blipFill": BLIP_FILL,
    "a:blip": [["a:alphaBiLevel", "a:alphaCeiling", "a:alphaFloor", "a:alphaInv", "a:alphaMod", "a:alphaModFix",
                "a:alphaRepl", "a:biLevel", "a:blur", "a:clrChange", "a:clrRepl", "a:duotone", "a:fillOverlay",
                "a:grayscl", "a:hsl", "a:lum", "a:tint"], "a:extLst"],
    "p:grpSpPr": ["a:xfrm", FILL, EFFECT, "a:scene3d"],
    "p:spPr": ["a:xfrm", ("a:custGeom", "a:prstGeom"), FILL, "a:ln", EFFECT, "a:scene3d", "a:sp3d"],
    "a:xfrm": ["a:off", "a:ext", "a:chOff", "a:chExt"],
    "p:xfrm": ["a:off", "a:ext"],
    "a:prstGeom": ["a:avLst"],
    "a:custGeom": ["a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst", "a:rect", "a:pathLst"],
    "a:avLst": [["a:gd"]],
    "a:gdLst": [["a:gd"]],
    "a:pathLst": [["a:path"]],
    "a:path": [["a:close", "a:moveTo", "a:lnTo", "a:arcTo", "a:quadBezTo", "a:cubicBezTo", "a:fillToRect"]],  # a
    # geometry's path and a gradient's (whose one child is fillToRect) share the name
    "a:moveTo": ["a:pt"],
    "a:lnTo": ["a:pt"],
    "a:quadBezTo": [["a:pt"]],
    "a:cubicBezTo": [["a:pt"]],
    "a:gradFill": ["a:gsLst", ("a:lin", "a:path"), "a:tileRect"],
    "a:gsLst": [["a:gs"]],
    "a:pattFill": ["a:fgClr", "a:bgClr"],
    "a:stretch": ["a:fillRect"],
    "a:ln": LN,
    "a:custDash": [["a:ds"]],
    "a:effectLst": ["a:blur", "a:fillOverlay", "a:glow", "a:innerShdw", "a:outerShdw", "a:prstShdw", "a:reflection",
                    "a:softEdge"],
    "p:style": ["a:lnRef", "a:fillRef", "a:effectRef", "a:fontRef"],
    "p:txBody": BODY,
    "a:txBody": BODY,
    "a:bodyPr": ["a:prstTxWarp", ("a:noAutofit", "a:normAutofit", "a:spAutoFit"), "a:scene3d", "a:sp3d", "a:flatTx"],
    "a:lstStyle": LST,
    "p:titleStyle": LST,
    "p:bodyStyle": LST,
    "p:otherStyle": LST,
    "p:notesStyle": LST,
    "p:defaultTextStyle": LST,
    "p:txStyles": ["p:titleStyle", "p:bodyStyle", "p:otherStyle"],
    "a:p": ["a:pPr", ["a:r", "a:br", "a:fld", "a14:m"], "a:endParaRPr"],
    "a:pPr": PPR,
    **{name: PPR for name in LST},
    "a:lnSpc": SPACING,
    "a:spcBef": SPACING,
    "a:spcAft": SPACING,
    "a:tabLst": [["a:tab"]],
    "a:r": ["a:rPr", "a:t"],
    "a:br": ["a:rPr"],
    "a:fld": ["a:rPr", "a:pPr", "a:t"],
    "a:rPr": TPR,
    "a:defRPr": TPR,
    "a:endParaRPr": TPR,
    "a:graphic": ["a:graphicData"],
    "a:tbl": ["a:tblPr", "a:tblGrid", ["a:tr"]],
    "a:tblPr": [FILL, EFFECT, ("a:tableStyle", "a:tableStyleId")],
    "a:tblGrid": [["a:gridCol"]],
    "a:gridCol": [],
    "a:tr": [["a:tc"]],
    "a:tc": ["a:txBody", "a:tcPr"],
    "a:tcPr": ["a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:lnTlToBr", "a:lnBlToTr", "a:cell3D", FILL, "a:headers"],
    **{f"a:ln{k}": LN for k in ("L", "R", "T", "B", "TlToBr", "BlToTr")},
    "p:sldLayoutIdLst": [["p:sldLayoutId"]],
    "p:sldLayoutId": [],
    "a:off": [],
    "a:ext": [["asvg:svgBlip"]],  # an extension's (only the SVG one is kept) or a transform's size (no children)
    "a:extLst": [["a:ext"]],
    "a:chOff": [],
    "a:chExt": [],
}


def _slots(seq) -> list:
    out = []
    for slot in seq:
        if slot is None:
            continue
        if isinstance(slot, list):
            out.append(("many", frozenset(_q(n) for n in slot)))
        elif isinstance(slot, tuple):
            out.append(("one", frozenset(_q(n) for n in slot)))
        else:
            out.append(("one", frozenset((_q(slot),))))
    return out


ORDER = {_q(k): _slots(v) for k, v in ORDER_NAMES.items()}
REQUIRED = {  # children a reader can't do without (the schema's minOccurs 1, and a cell's text body for PowerPoint)
    P + "sp": (P + "nvSpPr", P + "spPr"), P + "pic": (P + "nvPicPr", P + "blipFill", P + "spPr"),
    P + "cxnSp": (P + "nvCxnSpPr", P + "spPr"), P + "graphicFrame": (P + "nvGraphicFramePr", P + "xfrm", A + "graphic"),
    P + "grpSp": (P + "nvGrpSpPr", P + "grpSpPr"), P + "spTree": (P + "nvGrpSpPr", P + "grpSpPr"),
    P + "cSld": (P + "spTree",), A + "custGeom": (A + "pathLst",), A + "tbl": (A + "tblGrid",),
    A + "tc": (A + "txBody",), A + "gradFill": (A + "gsLst",), A + "graphic": (A + "graphicData",),
    P + "txBody": (A + "bodyPr", A + "p"), A + "txBody": (A + "bodyPr", A + "p"),
    P + "sldMaster": (P + "cSld", P + "clrMap"), P + "sldLayout": (P + "cSld",), P + "sld": (P + "cSld",),
    P + "notesMaster": (P + "cSld", P + "clrMap"), P + "notesSlide": (P + "cSld",),
}
NV_KIND = {P + "sp": (P + "nvSpPr", P + "cNvSpPr"), P + "pic": (P + "nvPicPr", P + "cNvPicPr"),
           P + "cxnSp": (P + "nvCxnSpPr", P + "cNvCxnSpPr"),
           P + "graphicFrame": (P + "nvGraphicFramePr", P + "cNvGraphicFramePr"),
           P + "grpSp": (P + "nvGrpSpPr", P + "cNvGrpSpPr"), P + "spTree": (P + "nvGrpSpPr", P + "cNvGrpSpPr")}
# attributes that are whole numbers in the schema (the model may hold them as decimals): name -> (lowest, highest)
BIG = 27273042316900
INTS = {
    "x": (-BIG, BIG), "y": (-BIG, BIG), "cx": (0, BIG), "cy": (0, BIG), "sz": (100, 400000), "w": (0, 20116800),
    "h": (0, BIG), "marL": (0, 51206400), "marR": (0, 51206400), "indent": (-51206400, 51206400),
    "lIns": (-BIG, BIG), "tIns": (-BIG, BIG), "rIns": (-BIG, BIG), "bIns": (-BIG, BIG), "rot": (-2147483647, 2147483647),
    "spc": (-400000, 400000), "kern": (0, 400000), "baseline": (-2147483647, 2147483647), "pos": (0, 100000),
    "ang": (0, 21599999), "fontScale": (1000, 100000), "lnSpcReduction": (0, 20000), "defTabSz": (0, BIG),
    "numCol": (1, 16), "spcCol": (0, BIG), "dist": (0, BIG), "blurRad": (0, BIG), "dir": (0, 21599999),
    "lvl": (0, 8), "startAt": (1, 32767), "gridSpan": (1, 1000), "rowSpan": (1, 1000),
}
_LINES = {"ln", "lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr"}
_SHADOWS = {"outerShdw", "innerShdw", "prstShdw", "reflection", "glow"}
SCOPE = {"x": {"off", "chOff"}, "y": {"off", "chOff"}, "cx": {"ext", "chExt"}, "cy": {"ext", "chExt"},
         "w": _LINES | {"gridCol"}, "h": {"tr"}, "lvl": {"pPr"}, "pos": {"gs"}, "dir": _SHADOWS, "dist": _SHADOWS,
         "blurRad": _SHADOWS, "ang": {"lin"}, "rot": {"xfrm", "bodyPr"}}
INT_ATTRS_OF = {  # here a name may also be a guide's: only a decimal number is rounded
    A + "gd": (), A + "tab": ("pos",), A + "pt": ("x", "y"), A + "path": ("w", "h"), A + "arcTo": ("wR", "hR", "stAng", "swAng"),
}
PCT_VAL = {"spcPct": (0, 13200000), "spcPts": (0, 158400), "buSzPct": (25000, 400000), "buSzPts": (100, 400000),
           "alpha": (0, 100000), "alphaModFix": (0, 100000), "lumMod": (-BIG, BIG), "lumOff": (-BIG, BIG),
           "tint": (0, 100000), "shade": (0, 100000)}


def _clamp_int(value: str, lo: int, hi: int) -> str | None:
    try:
        v = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(v):
        return None
    return str(int(min(max(round(v), lo), hi)))


# --- the writer ----------------------------------------------------------------------------------------------------

class Writer:
    def __init__(self, deck: pptx.Deck, painter: pptx.Painter):
        self.deck = deck
        self.p = painter
        self.parts: dict = {}  # package path -> (bytes, content type key or media type)
        self.rels: dict = {}  # package path -> [(id, type, target path)]
        self.media: dict = {}  # source part -> package path
        self.lost: Counter = Counter()
        self.masters: dict = {}  # source master -> (package path, [layout package paths], theme path)
        self.layouts: dict = {}  # source layout -> package path
        self.picture_count = 0
        self.chart_count = 0
        self.notes_master: str | None = None
        self.slide_paths: dict = {}  # source slide -> package path
        self.ids = 0

    # --- cleaning one part ----------------------------------------------------------------------------------

    def clean(self, el, depth: int = 0) -> None:
        """Children in the schema's order, left-out ones counted; private attributes and other namespaces out."""
        if depth > 200:
            del el[:]
            return
        svg = None
        if el.tag == A + "blip":  # an SVG picture's extension stays (the only extension kept)
            found = next((b for b in el.iter(SVG_BLIP) if b.get(R + "embed")), None)
            if found is not None:
                svg = ET.Element(A + "extLst")
                ext = ET.SubElement(svg, A + "ext", {"uri": SVG_EXT})
                ET.SubElement(ext, SVG_BLIP, {R + "embed": found.get(R + "embed")})
                if not el.get(R + "embed"):  # no bitmap beside it: the SVG is the picture
                    el.set(R + "embed", found.get(R + "embed"))
        kids = list(pptx._children(el, maths=True))
        del el[:]
        for key in list(el.attrib):
            if key.startswith("{") and not key.startswith(R) or (not key.startswith("{") and key.startswith("odp")):
                del el.attrib[key]
        self.numbers(el)
        order = ORDER.get(el.tag)
        keep = []
        for c in kids:
            if not isinstance(c.tag, str):
                continue
            if c.tag in (A + "extLst", P + "extLst") or _local(c) == "extLst":
                continue
            if c.tag == A14 + "m" and el.tag == A + "p":
                keep += self.equation(c, depth)
                continue
            ns = c.tag[1:].split("}", 1)[0] if c.tag.startswith("{") else ""
            if ns not in (A[1:-1], P[1:-1], C[1:-1]):
                self.lost[f"elements of other namespaces ({_local(c)})"] += 1
                continue
            keep.append(c)
        if order is not None:
            placed = []
            used = Counter()
            for c in keep:
                slot = next((k for k, (kind, names) in enumerate(order) if c.tag in names), None)
                if slot is None:
                    self.lost[f"elements out of place ({_local(c)} in {_local(el)})"] += 1
                    continue
                if order[slot][0] == "one" and used[slot]:
                    self.lost[f"repeated elements ({_local(c)} in {_local(el)})"] += 1
                    continue
                used[slot] += 1
                placed.append(c)
            keep = placed  # put in the schema's order by required(), after the pieces it makes
        for c in keep:
            el.append(c)
            if c.tag != A14 + "m":
                self.clean(c, depth + 1)
        if svg is not None:
            el.append(svg)

    def numbers(self, el) -> None:
        """Whole numbers where the schema wants them, inside its range (the model may hold decimals)."""
        local = _local(el)
        only = INT_ATTRS_OF.get(el.tag)
        for name, value in list(el.attrib.items()):
            if name.startswith("{"):
                continue
            if only is not None:
                if name in only and re.fullmatch(r"-?\d*\.\d*(e-?\d+)?|-?\d+e-?\d+", value or ""):
                    fixed = _clamp_int(value, -BIG, BIG)
                    if fixed is None:
                        del el.attrib[name]
                    else:
                        el.set(name, fixed)
                continue
            rng = PCT_VAL.get(local) if name == "val" else INTS.get(name)
            if rng is None or (name in SCOPE and local not in SCOPE[name]):
                continue
            fixed = _clamp_int(value, *rng)
            if fixed is None:
                del el.attrib[name]
            elif fixed != value:
                el.set(name, fixed)

    def required(self, root, ids: dict) -> None:
        """What a reader can't do without: non-visual properties with unique ids, a group's transform, a text
        body's properties and a paragraph, a cell's text body, two gradient stops, required attributes."""
        for el in list(root.iter()):
            tag = el.tag
            if tag in NV_KIND:
                nv_tag, c_tag = NV_KIND[tag]
                nv = el.find(nv_tag)
                if nv is None:
                    nv = ET.Element(nv_tag)
                    el.insert(0, nv)
                c_nv = nv.find(P + "cNvPr")
                if c_nv is None:
                    c_nv = ET.Element(P + "cNvPr")
                    nv.insert(0, c_nv)
                if nv.find(c_tag) is None:
                    nv.insert(1, ET.Element(c_tag))
                if nv.find(P + "nvPr") is None:
                    nv.append(ET.Element(P + "nvPr"))
                old = c_nv.get("id")
                new = 1
                if tag != P + "spTree":
                    new = ids["_n"] = ids.get("_n", 1) + 1  # 2, 3, ... in document order
                    if old is not None:
                        ids.setdefault(("old", old), new)
                c_nv.set("id", str(new))
                if not c_nv.get("name"):
                    c_nv.set("name", "" if tag == P + "spTree" else f"Shape {new}")
            if tag in (P + "sp", P + "cxnSp") and el.find(P + "spPr") is None:
                el.insert(1, ET.Element(P + "spPr"))
            if tag == P + "pic":
                if el.find(P + "blipFill") is None:
                    el.insert(1, ET.Element(P + "blipFill"))
                if el.find(P + "spPr") is None:
                    el.insert(2, ET.Element(P + "spPr"))
            if tag == P + "graphicFrame" and el.find(P + "xfrm") is None:
                xf = ET.Element(P + "xfrm")
                ET.SubElement(xf, A + "off", {"x": "0", "y": "0"})
                ET.SubElement(xf, A + "ext", {"cx": "0", "cy": "0"})
                el.insert(1, xf)
            if tag == P + "graphicFrame" and el.find(A + "graphic") is None:
                ET.SubElement(ET.SubElement(el, A + "graphic"), A + "graphicData", {"uri": URI_TABLE})
            if tag in (P + "grpSp", P + "spTree") and el.find(P + "grpSpPr") is None:
                el.insert(1, ET.Element(P + "grpSpPr"))
            if tag in (P + "txBody", A + "txBody"):
                if el.find(A + "bodyPr") is None:
                    el.insert(0, ET.Element(A + "bodyPr"))
                if el.find(A + "p") is None:
                    el.append(ET.Element(A + "p"))
            if tag == A + "tc" and el.find(A + "txBody") is None:
                el.insert(0, ET.Element(A + "txBody"))
                body = el[0]
                body.append(ET.Element(A + "bodyPr"))
                body.append(ET.Element(A + "lstStyle"))
                body.append(ET.Element(A + "p"))
            if tag == A + "gsLst":
                stops = el.findall(A + "gs")
                if len(stops) == 1:
                    el.append(copy.deepcopy(stops[0]))
                    el[-1].set("pos", "100000")
                    stops[0].set("pos", "0")
                for gs in el.findall(A + "gs"):
                    if gs.get("pos") is None:
                        gs.set("pos", "0")
            if tag == A + "custGeom" and el.find(A + "pathLst") is None:
                el.append(ET.Element(A + "pathLst"))
            if tag == A + "prstGeom" and not el.get("prst"):
                el.set("prst", "rect")
            if tag == A + "tr" and el.get("h") is None:
                el.set("h", "0")
            if tag == A + "gridCol" and el.get("w") is None:
                el.set("w", "0")
            if tag == A + "fld" and not el.get("id"):
                el.set("id", "{" + str(uuid.uuid5(uuid.NAMESPACE_OID, f"{id(el)}")).upper() + "}")
            if tag == A + "r" and el.find(A + "t") is None:
                el.append(ET.Element(A + "t"))
            if tag in (A + "off", A + "chOff"):
                for k in ("x", "y"):
                    el.set(k, el.get(k) or "0")
            if tag in (A + "ext", A + "chExt") and _local(el) in ("ext", "chExt"):
                for k in ("cx", "cy"):
                    el.set(k, el.get(k) or "0")
            if tag in (A + "srgbClr",) and not el.get("val"):
                el.set("val", "000000")
            if tag == A + "buChar" and not el.get("char"):
                el.set("char", "•")
            if tag == A + "buAutoNum" and not el.get("type"):
                el.set("type", "arabicPeriod")
            if tag in (A + "spcPct", A + "spcPts") and el.get("val") is None:
                el.set("val", "0")
        for el in list(root.iter()):
            for font in (A + "latin", A + "ea", A + "cs", A + "sym", A + "buFont"):
                for f in el.findall(font):
                    if not f.get("typeface"):
                        el.remove(f)
        # each element's own required pieces were added in place: order them again
        for el in root.iter():
            order = ORDER.get(el.tag)
            if order is None or len(el) < 2:
                continue
            ranked = sorted(enumerate(el), key=lambda t: (next((k for k, (_kd, n) in enumerate(order) if t[1].tag in n),
                                                                len(order)), t[0]))
            kids = [c for _i, c in ranked]
            del el[:]
            el.extend(kids)

    def group_frames(self, root) -> None:
        """A group with no transform: one whose children's space is the slide's (off = chOff, ext = chExt), from the
        box round its children, so readers place them where the model does."""
        groups = [g for g in root.iter(P + "grpSp")]
        for g in reversed(groups):  # innermost first
            gp = g.find(P + "grpSpPr")
            if gp is None:
                gp = ET.Element(P + "grpSpPr")
                g.insert(1 if g.find(P + "nvGrpSpPr") is not None else 0, gp)
            xf = gp.find(A + "xfrm")
            if xf is not None and xf.find(A + "off") is not None and xf.find(A + "ext") is not None:
                if xf.find(A + "chOff") is None:
                    xf.append(copy.deepcopy(xf.find(A + "off")))
                    xf[-1].tag = A + "chOff"
                if xf.find(A + "chExt") is None:
                    xf.append(copy.deepcopy(xf.find(A + "ext")))
                    xf[-1].tag = A + "chExt"
                continue
            boxes = []
            for c in g:
                cx = c.find(P + "spPr/" + A + "xfrm")
                if cx is None:
                    cx = c.find(P + "grpSpPr/" + A + "xfrm")
                if cx is None:
                    cx = c.find(P + "xfrm")
                if cx is None or cx.find(A + "off") is None or cx.find(A + "ext") is None:
                    continue
                try:
                    x, y = int(cx.find(A + "off").get("x", 0)), int(cx.find(A + "off").get("y", 0))
                    w, h = int(cx.find(A + "ext").get("cx", 0)), int(cx.find(A + "ext").get("cy", 0))
                except ValueError:
                    continue
                boxes.append((x, y, x + w, y + h))
            x0, y0 = (min(b[0] for b in boxes), min(b[1] for b in boxes)) if boxes else (0, 0)
            x1, y1 = (max(b[2] for b in boxes), max(b[3] for b in boxes)) if boxes else (0, 0)
            if xf is None:
                xf = ET.Element(A + "xfrm")
                gp.insert(0, xf)
            del xf[:]
            for tag, a, b in (("off", "x", "y"), ("ext", "cx", "cy"), ("chOff", "x", "y"), ("chExt", "cx", "cy")):
                vals = (x0, y0) if tag.endswith("Off") or tag == "off" else (x1 - x0, y1 - y0)
                ET.SubElement(xf, A + tag, {a: str(vals[0]), b: str(vals[1])})

    def frames(self, root, src_rels: dict, out_rels: dict, where: str) -> None:
        """graphicFrames: a table stays; a chart becomes a chart part; an OLE object its picture; others go."""
        for parent in list(root.iter()):
            for gf in list(parent.findall(P + "graphicFrame")):
                gd = gf.find(A + "graphic/" + A + "graphicData")
                uri = (gd.get("uri") or "") if gd is not None else ""
                xf = gf.find(P + "xfrm")
                if xf is None:
                    axf = gf.find(A + "xfrm")
                    if axf is not None:
                        axf.tag = P + "xfrm"
                if uri == URI_TABLE and gd.find(A + "tbl") is not None:
                    for extra in [c for c in gd if c.tag != A + "tbl"]:
                        gd.remove(extra)
                    continue
                if uri == URI_CHART and gd.find(C + "chart") is not None:
                    rid = gd.find(C + "chart").get(R + "id")
                    path = self.chart(src_rels.get(rid, ("", None))[1])
                    if path:
                        out_rels[rid] = ("chart", path)
                        for extra in [c for c in gd if c.tag != C + "chart"]:
                            gd.remove(extra)
                        continue
                pic = next((c for c in gd.iter(P + "pic")), None) if gd is not None else None
                if pic is not None:
                    parent.insert(list(parent).index(gf), pic)
                    parent.remove(gf)
                    self.lost["embedded objects written as their picture"] += 1
                    continue
                parent.remove(gf)
                kind = {"http://schemas.openxmlformats.org/drawingml/2006/diagram": "SmartArt diagrams"}.get(uri, "frames")
                self.lost[kind] += 1

    def external(self, part: str) -> dict:
        """A part's external hyperlink relationships (id -> address), which officeport's package reader leaves out."""
        pkg = self.deck.pkg
        made = {rid: target[:2000] for rid, (kind, target) in self.deck.rels(part).items()
                if kind.endswith("/hyperlink") and kept_link(target)} if part else {}
        if made:  # a part made by the reader of another format
            return made
        folder, base = posixpath.split(part or "")
        name = posixpath.join(folder, "_rels", base + ".rels")
        out = {}
        try:
            if not part or not pkg.has(name):
                return out
            for rel in pkg.xml(name).iter(f"{{{REL_NS}}}Relationship"):
                if rel.get("TargetMode") == "External" and (rel.get("Type") or "").endswith("/hyperlink"):
                    target = rel.get("Target") or ""
                    if target and not target.lower().startswith(("javascript:", "vbscript:", "data:", "file:")):
                        out[rel.get("Id") or ""] = target[:2000]
        except (OfficeportError, AttributeError, TypeError):
            return {}
        return out

    def references(self, root, src_rels: dict, out_rels: dict, src_part: str = "") -> None:
        """Every r:embed / r:link / r:id to a part this package holds; a picture whose part can't be written goes
        (an empty one stays out of the slide), any other reference to nothing loses the attribute (or the link).
        A link to a web address stays (an external relationship)."""
        external = self.external(src_part)
        for parent in list(root.iter()):
            for el in list(parent):
                for key in [k for k in el.attrib if k.startswith(R)]:
                    rid = el.get(key)
                    if rid in out_rels or (rid == "" and key == R + "id"):
                        continue
                    found = src_rels.get(rid)
                    url = external.get(rid)
                    if url and key == R + "id" and el.tag in (A + "hlinkClick", A + "hlinkHover", A + "hlinkMouseOver"):
                        out_rels[rid] = ("hyperlink", url, "External")
                        continue
                    path = None
                    if found and key in (R + "embed", R + "link") and found[0].endswith("/image"):
                        path = self.picture(found[1])
                        if path:
                            out_rels[rid] = ("image", path)
                            if el.tag == A + "blip" and path.endswith(".svg"):
                                self.lost["SVG pictures with no bitmap beside them (shown by PowerPoint 2016 and later)"] += 1
                            continue
                    if found and found[0].endswith("/slide") and found[1] in self.slide_paths:
                        out_rels[rid] = ("slide", self.slide_paths[found[1]])
                        continue
                    del el.attrib[key]
                    if el.tag == A + "blip":
                        self.lost["pictures missing from the file"] += 1
                    elif el.tag in (A + "hlinkClick", A + "hlinkHover", A + "hlinkMouseOver"):
                        self.lost["links"] += 1
                        parent.remove(el)
                        break
        for pic in list(root.iter()):
            for child in list(pic):
                if child.tag == P + "pic":
                    blip = child.find(P + "blipFill/" + A + "blip")
                    if blip is None or not blip.get(R + "embed"):
                        pic.remove(child)
            for fill in list(pic):
                if fill.tag == A + "blipFill":
                    blip = fill.find(A + "blip")
                    if blip is None or not blip.get(R + "embed"):
                        pic.remove(fill)
                        if pic.tag == P + "bgPr":
                            pic.insert(0, ET.Element(A + "noFill"))

    def picture(self, part: str | None) -> str | None:
        if not part:
            return None
        found = self.media.get(part)
        if found:
            return found
        pkg = self.deck.pkg
        try:
            if not pkg.has(part):
                return None
            data = pkg.read(part)
        except OfficeportError:
            return None
        ext, mime = _sniff(data)
        if not ext:
            self.lost["pictures of unknown kinds"] += 1
            return None
        path = f"ppt/media/image{len(self.media) + 1}.{ext}"
        self.parts[path] = (data, mime)
        self.media[part] = path
        self.picture_count += 1
        return path

    def chart(self, part: str | None) -> str | None:
        """A chart part: the source's ChartML (its workbook and drawings left out), or an .odp chart object's values
        written as ChartML."""
        if not part:
            return None
        root = None
        found = getattr(self.deck, "charts", {}).get(part)
        if found is not None and found[0] is not None:
            root = chart_space(found[0], found[1])
        else:
            try:
                if self.deck.pkg.has(part):
                    src = self.deck.pkg.xml(part)
                    if src.tag == C + "chartSpace":
                        root = copy.deepcopy(src)
                        self.clean_chart(root)
            except OfficeportError:
                root = None
        if root is None:
            self.lost["charts"] += 1
            return None
        self.chart_count += 1
        path = f"ppt/charts/chart{self.chart_count}.xml"
        self.parts[path] = (_xml(root), "chart")
        return path

    def clean_chart(self, root) -> None:
        for el in list(root.iter()):
            for c in list(el):
                if c.tag == MC + "AlternateContent":
                    pick = c.find(MC + "Fallback")
                    if pick is None:
                        pick = c.find(MC + "Choice")
                    i = list(el).index(c)
                    el.remove(c)
                    for k, g in enumerate(list(pick) if pick is not None else []):
                        el.insert(i + k, g)
        for el in list(root.iter()):
            for c in list(el):
                if c.tag in (C + "externalData", C + "userShapes", C + "extLst", A + "extLst") or (
                        isinstance(c.tag, str) and c.tag.startswith("{") and
                        c.tag[1:].split("}")[0] not in (A[1:-1], C[1:-1])):
                    el.remove(c)
            for key in [k for k in el.attrib if k.startswith((R, MC))]:
                del el.attrib[key]

    # --- parts ----------------------------------------------------------------------------------------------

    def prepare(self, src_root, src_part: str):
        """A part's copy, cleaned. An .odp's shrink-to-fit (normAutofit odpShrink) becomes the scale officeport's
        painter chose for that text body, kept as PowerPoint keeps a fitted body's (fontScale, lnSpcReduction)."""
        root = copy.deepcopy(src_root)
        shrunk = getattr(self.p, "shrunk", None)
        if shrunk:
            for src, dst in zip(src_root.iter(), root.iter()):
                found = shrunk.get(id(src))
                fit = dst.find(A + "bodyPr/" + A + "normAutofit") if found else None
                if fit is not None:
                    scale, reduce = found
                    if scale < 1:
                        fit.set("fontScale", str(round(scale * 100000)))
                    if reduce > 0:
                        fit.set("lnSpcReduction", str(round(reduce * 100000)))
        self.clean(root)
        return root

    def equation(self, el, depth: int) -> list:
        """An equation written anew from what was read of it, in the look its first letter has."""
        found = [i for i in maths.of(el, {}) if i.kind == "math"]
        look = copy.deepcopy(next(el.iter(A + "rPr"), None))
        if look is not None:
            self.clean(look, depth + 1)
        said = "".join(f"<m:oMath>{maths.omml_xml(i.data.row, '' if look is None else ET.tostring(look, encoding='unicode'))}</m:oMath>" for i in found)
        if not said:
            return []
        if found[0].data.display:
            side = f'<m:oMathParaPr><m:jc m:val="{found[0].data.align}"/></m:oMathParaPr>' if found[0].data.align else ""
            said = f"<m:oMathPara>{side}{said}</m:oMathPara>"
        return [ET.fromstring(f'<a14:m xmlns:a14="{NSMAP["a14"]}" xmlns:m="{NSMAP["m"]}">{said}</a14:m>')]

    def two_versions(self, group) -> None:
        """Each shape with an equation as PowerPoint writes it: with the equation, and with its text for others."""
        for k, el in enumerate(list(group)):
            if el.tag == P + "grpSp":
                self.two_versions(el)
            elif next(el.iter(A14 + "m"), None) is not None:
                both = ET.Element(MC + "AlternateContent")
                ET.SubElement(both, MC + "Choice", {"Requires": "a14"}).append(el)
                other = copy.deepcopy(el)
                ET.SubElement(both, MC + "Fallback").append(other)
                for p in other.iter(A + "p"):
                    for at, one in enumerate(list(p)):
                        if one.tag == A14 + "m":
                            p[at] = ET.Element(A + "r")
                            look = next(one.iter(A + "rPr"), None)
                            if look is not None:
                                p[at].append(look)
                            ET.SubElement(p[at], A + "t").text = _xml_text(" ".join(i.text for i in maths.of(one, {}) if i.kind == "math"))
                group[k] = both

    def finish(self, root, src_part: str, out_rels: dict) -> dict:
        src_rels = self.deck.rels(src_part) if src_part else {}
        self.frames(root, src_rels, out_rels, src_part)
        self.references(root, src_rels, out_rels, src_part)
        self.group_frames(root)
        ids: dict = {}
        self.required(root, ids)
        # connections name shapes by id: follow the new ids (none found: the connection goes)
        for tag in (A + "stCxn", A + "endCxn"):
            for parent in list(root.iter()):
                for c in list(parent.findall(tag)):
                    new = ids.get(("old", c.get("id")))
                    if new is None:
                        parent.remove(c)
                    else:
                        c.set("id", str(new))
        tree = root.find(P + "cSld/" + P + "spTree")
        if tree is not None:
            self.two_versions(tree)
        return out_rels

    def theme(self, src_part: str | None, theme: pptx.Theme) -> str:
        n = sum(1 for k in self.parts if k.startswith("ppt/theme/")) + 1
        path = f"ppt/theme/theme{n}.xml"
        root = None
        if src_part:
            try:
                if self.deck.pkg.has(src_part):
                    src = self.deck.pkg.xml(src_part)
                    if src.tag == A + "theme" and src.find(A + "themeElements") is not None:
                        root = copy.deepcopy(src)
                        self.clean_theme(root)
            except OfficeportError:
                root = None
        if root is None:
            root = theme_xml(theme)
        self.parts[path] = (_xml(root), "theme")
        self.rels[path] = []
        return path

    def clean_theme(self, root) -> None:
        for el in list(root.iter()):
            for c in list(el):
                if _local(c) == "extLst" or (isinstance(c.tag, str) and c.tag.startswith("{")
                                             and c.tag[1:].split("}")[0] != A[1:-1]):
                    el.remove(c)
                elif c.tag == A + "blipFill":  # a picture fill in the theme needs a part: a plain fill instead
                    i = list(el).index(c)
                    el.remove(c)
                    el.insert(i, _solid_ph())
            for key in [k for k in el.attrib if k.startswith("{")]:
                del el.attrib[key]
        fmt = root.find(A + "themeElements/" + A + "fmtScheme")
        if fmt is None or any(fmt.find(A + t) is None or len(fmt.find(A + t)) < 3
                              for t in ("fillStyleLst", "lnStyleLst", "effectStyleLst", "bgFillStyleLst")):
            elements = root.find(A + "themeElements")
            if fmt is not None:
                elements.remove(fmt)
            elements.append(_fmt_scheme())

    def master(self, s: pptx.Slide) -> tuple[str, str]:
        """The package paths of a slide's master and layout (written once each)."""
        src_master, src_layout = s.master or "", s.layout or ""
        if src_master not in self.masters:
            k = len(self.masters) + 1
            path = f"ppt/slideMasters/slideMaster{k}.xml"
            theme_part = next((t for _k, (ty, t) in s.master_rels.items() if ty.endswith("/theme")), None) \
                if s.master_rels else None
            theme_path = self.theme(theme_part, s.theme)
            self.masters[src_master] = (path, [], theme_path)
        mpath, layouts, _theme = self.masters[src_master]
        key = (src_master, src_layout)
        if key not in self.layouts:
            k = len(self.layouts) + 1
            lpath = f"ppt/slideLayouts/slideLayout{k}.xml"
            self.layouts[key] = lpath
            layouts.append(lpath)
            if s.layout_root is not None:
                root = self.prepare(s.layout_root, src_layout)
                if root.tag != P + "sldLayout":
                    root = ET.Element(P + "sldLayout")
            else:
                root = ET.Element(P + "sldLayout")
            if root.find(P + "cSld") is None:
                root.insert(0, ET.Element(P + "cSld"))
            if root.find(P + "cSld/" + P + "spTree") is None:
                root.find(P + "cSld").append(ET.Element(P + "spTree"))
            rels = self.finish(root, src_layout, {})
            rid = _free_id(rels)
            rels[rid] = ("slideMaster", mpath)
            self.parts[lpath] = (root, "slideLayout")
            self.rels[lpath] = [(k2, *v) for k2, v in rels.items()]
        return mpath, self.layouts[key]

    def write_master(self, src_master: str, s_any: pptx.Slide | None) -> None:
        mpath, layouts, theme_path = self.masters[src_master]
        root = None
        if src_master:
            try:
                root = self.prepare(self.deck.xml(src_master), src_master)
            except OfficeportError:
                root = None
        if root is None or root.tag != P + "sldMaster":
            root = ET.Element(P + "sldMaster")
        if root.find(P + "cSld") is None:
            root.insert(0, ET.Element(P + "cSld"))
        if root.find(P + "cSld/" + P + "spTree") is None:
            root.find(P + "cSld").append(ET.Element(P + "spTree"))
        if root.find(P + "clrMap") is None:
            root.append(ET.Element(P + "clrMap", CLR_MAP))
        else:
            cm = root.find(P + "clrMap")
            for k, v in CLR_MAP.items():
                cm.set(k, cm.get(k) or v)
        old = root.find(P + "sldLayoutIdLst")
        if old is not None:
            root.remove(old)
        rels = self.finish(root, src_master, {})
        lst = ET.Element(P + "sldLayoutIdLst")
        for lpath in layouts:
            rid = _free_id(rels)
            rels[rid] = ("slideLayout", lpath)
            self.ids += 1
            ET.SubElement(lst, P + "sldLayoutId", {"id": str(2147483648 + self.ids), R + "id": rid})
        root.insert(list(root).index(root.find(P + "clrMap")) + 1, lst)
        if root.find(P + "txStyles") is None:
            root.append(ET.Element(P + "txStyles"))
        tx = root.find(P + "txStyles")
        for name in ("titleStyle", "bodyStyle", "otherStyle"):
            if tx.find(P + name) is None:
                tx.append(ET.Element(P + name))
        self.required(root.find(P + "txStyles"), {})
        rid = _free_id(rels)
        rels[rid] = ("theme", theme_path)
        self.parts[mpath] = (root, "slideMaster")
        self.rels[mpath] = [(k, *v) for k, v in rels.items()]

    def slide(self, src_part: str, number: int) -> str:
        s = pptx.Slide(self.deck, src_part, number)
        _mpath, lpath = self.master(s)
        path = self.slide_paths[src_part]
        root = self.prepare(s.root, src_part)
        if root.tag != P + "sld":
            root = ET.Element(P + "sld")
        if root.find(P + "cSld") is None:
            root.insert(0, ET.Element(P + "cSld"))
        if root.find(P + "cSld/" + P + "spTree") is None:
            root.find(P + "cSld").append(ET.Element(P + "spTree"))
        timing = root.find(P + "timing")
        if timing is not None:  # animations name shapes by their old ids
            root.remove(timing)
            self.lost["animations"] += 1
        rels = self.finish(root, src_part, {})
        rid = _free_id(rels)
        rels[rid] = ("slideLayout", lpath)
        notes = self.notes_text(s)
        if notes:
            npath = self.notes(notes, path)
            rid = _free_id(rels)
            rels[rid] = ("notesSlide", npath)
        self.parts[path] = (root, "slide")
        self.rels[path] = [(k, *v) for k, v in rels.items()]
        return path

    def notes_text(self, s: pptx.Slide) -> list:
        own = getattr(self.deck, "notes", {}).get(s.part)
        if own:
            return own
        part = next((t for _k, (ty, t) in s.rels.items() if ty.endswith("/notesSlide")), None)
        if not part:
            return []
        try:
            root = self.deck.xml(part)
        except OfficeportError:
            return []
        for sp in root.iter(P + "sp"):
            ph = sp.find("./*/" + P + "nvPr/" + P + "ph")
            if ph is not None and ph.get("type") == "body":
                body = sp.find(P + "txBody")
                if body is None:
                    return []
                paras = ["".join((t.text or "") for t in p.iter(A + "t")) for p in body.findall(A + "p")]
                return paras if any(t.strip() for t in paras) else []
        return []

    def notes(self, paras: list, slide_path: str) -> str:
        if self.notes_master is None:
            self.notes_master = "ppt/notesMasters/notesMaster1.xml"
            first_theme = next(iter(self.masters.values()))[2]
            theme_path = f"ppt/theme/theme{sum(1 for k in self.parts if k.startswith('ppt/theme/')) + 1}.xml"
            self.parts[theme_path] = self.parts[first_theme]
            self.rels[theme_path] = []
            root = ET.Element(P + "notesMaster")
            csld = ET.SubElement(root, P + "cSld")
            csld.append(_tree([]))
            root.append(ET.Element(P + "clrMap", CLR_MAP))
            self.parts[self.notes_master] = (root, "notesMaster")
            self.rels[self.notes_master] = [("rId1", "theme", theme_path)]
        n = sum(1 for k in self.parts if k.startswith("ppt/notesSlides/")) + 1
        path = f"ppt/notesSlides/notesSlide{n}.xml"
        img = _ph_shape(2, "Slide Image", "sldImg", None, (381000, 685800, 6096000, 3429000), None)
        body = ET.Element(P + "txBody")
        body.append(ET.Element(A + "bodyPr"))
        body.append(ET.Element(A + "lstStyle"))
        for text in paras:
            p = ET.SubElement(body, A + "p")
            if text:
                r = ET.SubElement(p, A + "r")
                ET.SubElement(r, A + "rPr", {"lang": "en-US"})
                ET.SubElement(r, A + "t").text = _xml_text(text)
        txt = _ph_shape(3, "Notes", "body", "1", (685800, 4343400, 5486400, 4114800), body)
        root = ET.Element(P + "notesSlide")
        csld = ET.SubElement(root, P + "cSld")
        csld.append(_tree([img, txt]))
        self.parts[path] = (root, "notesSlide")
        self.rels[path] = [("rId1", "notesMaster", self.notes_master), ("rId2", "slide", slide_path)]
        return path

    def write(self) -> bytes:
        deck = self.deck
        if not deck.slides:
            raise OfficeportError("The presentation has no slides to write")
        for k, part in enumerate(deck.slides, 1):
            self.slide_paths[part] = f"ppt/slides/slide{k}.xml"
        for number, part in enumerate(deck.slides, 1):
            self.slide(part, number)
        for src_master in self.masters:
            self.write_master(src_master, None)
        sizes = getattr(deck, "sizes", None)
        if sizes and any(sz != sizes[0] for sz in sizes):
            self.lost["pages of another size than the first"] += sum(1 for sz in sizes if sz != sizes[0])
        w, h = (sizes[0] if sizes else (deck.width, deck.height))
        cx = int(min(max(round(w * EMU), 914400), 51206400))
        cy = int(min(max(round(h * EMU), 914400), 51206400))
        pres = ET.Element(P + "presentation", {"saveSubsetFonts": "1"})
        prels: list = []
        lst = ET.SubElement(pres, P + "sldMasterIdLst")
        for mpath, _layouts, _t in self.masters.values():
            rid = f"rId{len(prels) + 1}"
            prels.append((rid, "slideMaster", mpath))
            self.ids += 1
            ET.SubElement(lst, P + "sldMasterId", {"id": str(2147483648 + self.ids), R + "id": rid})
        if self.notes_master:
            rid = f"rId{len(prels) + 1}"
            prels.append((rid, "notesMaster", self.notes_master))
            ET.SubElement(ET.SubElement(pres, P + "notesMasterIdLst"), P + "notesMasterId", {R + "id": rid})
        lst = ET.SubElement(pres, P + "sldIdLst")
        for k, part in enumerate(deck.slides):
            rid = f"rId{len(prels) + 1}"
            prels.append((rid, "slide", self.slide_paths[part]))
            ET.SubElement(lst, P + "sldId", {"id": str(256 + k), R + "id": rid})
        ET.SubElement(pres, P + "sldSz", {"cx": str(cx), "cy": str(cy)})
        ET.SubElement(pres, P + "notesSz", {"cx": "6858000", "cy": "9144000"})
        if deck.default_style_el is not None:
            dts = copy.deepcopy(deck.default_style_el)
            dts.tag = P + "defaultTextStyle"
            self.clean(dts)
            self.required(dts, {})
            pres.append(dts)
        for name, kind in (("presProps", PRES_PROPS), ("viewProps", VIEW_PROPS), ("tableStyles", None)):
            path = f"ppt/{name}.xml"
            rid = f"rId{len(prels) + 1}"
            prels.append((rid, name, path))
            if name == "tableStyles":
                self.parts[path] = (self.table_styles(), name)
            else:
                self.parts[path] = (kind, name)
        self.parts["ppt/presentation.xml"] = (pres, "presentation")
        self.rels["ppt/presentation.xml"] = prels
        title = _title(deck)
        self.parts["docProps/core.xml"] = (core_xml(title), "core")
        self.parts["docProps/app.xml"] = (app_xml(len(deck.slides)), "app")
        return self.package()

    def table_styles(self) -> bytes:
        root = ET.Element(A + "tblStyleLst", {"def": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"})
        styles = getattr(self.deck, "table_styles", {}) or {}
        for st in styles.values():
            if st.get("styleId") and st.get("styleName"):
                el = copy.deepcopy(st)
                for c in list(el.iter()):
                    for g in list(c):
                        if _local(g) == "extLst":
                            c.remove(g)
                root.append(el)
        return _xml(root)

    def package(self) -> bytes:
        files: dict = {}
        overrides = []
        defaults = {"rels": "application/vnd.openxmlformats-package.relationships+xml", "xml": "application/xml"}
        for path, (data, kind) in self.parts.items():
            if kind in TYPES:
                overrides.append((path, TYPES[kind]))
                files[path] = data if isinstance(data, bytes) else _xml(data)
            else:
                ext = path.rsplit(".", 1)[-1]
                defaults[ext] = kind
                files[path] = data
        for path, rels in self.rels.items():
            if not rels:
                continue
            folder, base = posixpath.split(path)
            files[posixpath.join(folder, "_rels", base + ".rels")] = rels_xml(
                [(rid, t, target if mode else posixpath.relpath(target, folder), *mode)
                 for rid, t, target, *mode in rels])
        files["_rels/.rels"] = rels_xml([("rId1", "officeDocument", "ppt/presentation.xml"),
                                         ("rId2", REL_CORE, "docProps/core.xml"),
                                         ("rId3", "extended-properties", "docProps/app.xml")])
        ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', f'<Types xmlns="{CT_NS}">']
        for ext, mime in sorted(defaults.items()):
            ct.append(f'<Default Extension="{ext}" ContentType="{mime}"/>')
        for path, mime in overrides:
            ct.append(f'<Override PartName="/{path}" ContentType="{mime}"/>')
        ct.append("</Types>")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", "".join(ct).encode("utf-8"))
            z.writestr("_rels/.rels", files.pop("_rels/.rels"))
            for name in sorted(files, key=_part_order):
                data = files[name]
                stored = name.rsplit(".", 1)[-1] in ("png", "jpeg", "gif")
                z.writestr(name, data, compress_type=zipfile.ZIP_STORED if stored else zipfile.ZIP_DEFLATED)
        return buf.getvalue()


# --- small parts ---------------------------------------------------------------------------------------------------

CLR_MAP = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2", "accent1": "accent1", "accent2": "accent2",
           "accent3": "accent3", "accent4": "accent4", "accent5": "accent5", "accent6": "accent6", "hlink": "hlink",
           "folHlink": "folHlink"}
PRES_PROPS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              f'<p:presentationPr xmlns:a="{NSMAP["a"]}" xmlns:r="{NSMAP["r"]}" xmlns:p="{NSMAP["p"]}"/>').encode()
VIEW_PROPS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              f'<p:viewPr xmlns:a="{NSMAP["a"]}" xmlns:r="{NSMAP["r"]}" xmlns:p="{NSMAP["p"]}">'
              '<p:gridSpacing cx="76200" cy="76200"/></p:viewPr>').encode()


def _part_order(name: str) -> tuple:
    head = ("docProps/", "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels")
    return (next((k for k, h in enumerate(head) if name.startswith(h)), len(head)), name)


def _xml(root) -> bytes:
    if isinstance(root, bytes):
        return root
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="utf-8")


_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")


def _xml_text(text: str) -> str:
    return _BAD_XML.sub("", text)


def _free_id(rels: dict) -> str:
    k = len(rels) + 1
    while f"rId{k}" in rels:
        k += 1
    return f"rId{k}"


def rels_xml(rels: list) -> bytes:
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', f'<Relationships xmlns="{REL_NS}">']
    for rid, kind, target, *mode in rels:
        full = kind if kind.startswith("http") else OFFDOC + kind
        target = _xml_text(target).replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;").replace(">", "&gt;")
        extra = ' TargetMode="External"' if mode else ""
        out.append(f'<Relationship Id="{rid}" Type="{full}" Target="{target}"{extra}/>')
    out.append("</Relationships>")
    return "".join(out).encode("utf-8")


def core_xml(title: str | None) -> bytes:
    root = ET.Element(_q("cp:coreProperties"))
    if title:
        ET.SubElement(root, _q("dc:title")).text = _xml_text(title)
    return _xml(root)


def app_xml(slides: int) -> bytes:
    ns = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<Properties xmlns="{ns}"><Application>officeport</Application><Slides>{slides}</Slides>'
            '</Properties>').encode()


def _solid_ph():
    f = ET.Element(A + "solidFill")
    ET.SubElement(f, A + "schemeClr", {"val": "phClr"})
    return f


def _fmt_scheme():
    fmt = ET.Element(A + "fmtScheme", {"name": "Office"})
    fills = ET.SubElement(fmt, A + "fillStyleLst")
    lines = ET.SubElement(fmt, A + "lnStyleLst")
    effects = ET.SubElement(fmt, A + "effectStyleLst")
    bgs = ET.SubElement(fmt, A + "bgFillStyleLst")
    for w in (6350, 12700, 19050):
        fills.append(_solid_ph())
        ln = ET.SubElement(lines, A + "ln", {"w": str(w), "cap": "flat", "cmpd": "sng", "algn": "ctr"})
        ln.append(_solid_ph())
        ET.SubElement(ln, A + "prstDash", {"val": "solid"})
        ET.SubElement(ln, A + "miter", {"lim": "800000"})
        ET.SubElement(ET.SubElement(effects, A + "effectStyle"), A + "effectLst")
        bgs.append(_solid_ph())
    return fmt


def theme_xml(theme: pptx.Theme):
    """A theme from the deck's colours and fonts (a source with no theme part: the defaults officeport draws with)."""
    root = ET.Element(A + "theme", {"name": "Office Theme"})
    el = ET.SubElement(root, A + "themeElements")
    cs = ET.SubElement(el, A + "clrScheme", {"name": "Office"})
    for name in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
                 "hlink", "folHlink"):
        value = (theme.scheme.get(name) or "000000").upper()
        if not re.fullmatch(r"[0-9A-F]{6}", value):
            value = "000000"
        ET.SubElement(ET.SubElement(cs, A + name), A + "srgbClr", {"val": value})
    fs = ET.SubElement(el, A + "fontScheme", {"name": "Office"})
    for which in ("major", "minor"):
        f = ET.SubElement(fs, A + which + "Font")
        for slot in ("latin", "ea", "cs"):
            ET.SubElement(f, A + slot, {"typeface": theme.fonts[which].get(slot) or ""})
    el.append(_fmt_scheme())
    fmt = el.find(A + "fmtScheme")
    for tag, items in (("fillStyleLst", theme.fills), ("lnStyleLst", theme.lines), ("bgFillStyleLst", theme.bg_fills)):
        if len(items) >= 3 and all(_local(x) in ("noFill", "solidFill", "gradFill", "pattFill", "ln") for x in items):
            lst = fmt.find(A + tag)
            del lst[:]
            for x in items:
                c = copy.deepcopy(x)
                for g in list(c.iter()):
                    for k in list(g):
                        if _local(k) == "extLst":
                            g.remove(k)
                lst.append(c)
    ET.SubElement(root, A + "objectDefaults")
    ET.SubElement(root, A + "extraClrSchemeLst")
    return root


def _tree(shapes: list):
    tree = ET.Element(P + "spTree")
    nv = ET.SubElement(tree, P + "nvGrpSpPr")
    ET.SubElement(nv, P + "cNvPr", {"id": "1", "name": ""})
    ET.SubElement(nv, P + "cNvGrpSpPr")
    ET.SubElement(nv, P + "nvPr")
    gp = ET.SubElement(tree, P + "grpSpPr")
    xf = ET.SubElement(gp, A + "xfrm")
    for tag, a, b in (("off", "x", "y"), ("ext", "cx", "cy"), ("chOff", "x", "y"), ("chExt", "cx", "cy")):
        ET.SubElement(xf, A + tag, {a: "0", b: "0"})
    tree.extend(shapes)
    return tree


def _ph_shape(sid: int, name: str, kind: str, idx: str | None, box: tuple, body):
    sp = ET.Element(P + "sp")
    nv = ET.SubElement(sp, P + "nvSpPr")
    ET.SubElement(nv, P + "cNvPr", {"id": str(sid), "name": name})
    ET.SubElement(nv, P + "cNvSpPr")
    ph = {"type": kind}
    if idx:
        ph["idx"] = idx
    ET.SubElement(ET.SubElement(nv, P + "nvPr"), P + "ph", ph)
    sp_pr = ET.SubElement(sp, P + "spPr")
    xf = ET.SubElement(sp_pr, A + "xfrm")
    ET.SubElement(xf, A + "off", {"x": str(box[0]), "y": str(box[1])})
    ET.SubElement(xf, A + "ext", {"cx": str(box[2]), "cy": str(box[3])})
    ET.SubElement(ET.SubElement(sp_pr, A + "prstGeom", {"prst": "rect"}), A + "avLst")
    if body is not None:
        sp.append(body)
    return sp


def _sniff(data: bytes) -> tuple[str, str]:
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        ext = "png"
    elif data[:3] == b"\xff\xd8\xff":
        ext = "jpeg"
    elif data[:4] == b"GIF8":
        ext = "gif"
    elif data[:2] == b"BM":
        ext = "bmp"
    elif data[:4] in (b"II*\x00", b"MM\x00*"):
        ext = "tiff"
    elif data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
        ext = "emf"
    elif data[:4] == b"\xd7\xcd\xc6\x9a" or data[:6] in (b"\x01\x00\x09\x00\x00\x03", b"\x02\x00\x09\x00\x00\x03"):
        ext = "wmf"
    elif b"<svg" in data[:2048].lower():
        ext = "svg"
    else:
        return "", ""
    return ext, IMAGE_TYPES[ext]


def _title(deck) -> str | None:
    from .odpwrite import _title as odp_title
    return odp_title(deck)


# --- charts (ECMA-376 Part 1, 21.2): an .odp chart object's values as ChartML ---------------------------------------

MARKERS = ("circle", "square", "diamond", "triangle", "dash", "dot", "x", "plus", "star")
CHART_TAGS = {"col": "barChart", "bar": "barChart", "line": "lineChart", "area": "areaChart", "pie": "pieChart",
              "doughnut": "doughnutChart", "scatter": "scatterChart", "bubble": "bubbleChart", "radar": "radarChart"}


def chart_space(ch, points: list, link=None):
    """A c:chartSpace of a chart. `link` (sheet.chartrefs.Linker) keeps the series tied to their cells; without one
    every value is written as it is."""
    def el(parent, name, val=None, **attrs):
        e = ET.SubElement(parent, C + name, attrs)
        if val is not None:
            e.set("val", str(val))
        return e

    def color_fill(parent, rgb, tag="spPr"):
        if rgb and re.fullmatch(r"[0-9A-Fa-f]{6}", rgb):
            sp = ET.SubElement(parent, C + tag)
            ET.SubElement(ET.SubElement(sp, A + "solidFill"), A + "srgbClr", {"val": rgb.upper()})

    def rpr(parent, ts, tag):
        """A text style (size, bold, colour, font) as DrawingML run properties."""
        r = ET.SubElement(parent, A + tag, {"sz": str(int(min(max(round(ts.size * 100), 100), 400000))),
                                            "b": "1" if ts.bold else "0"})
        if ts.color and re.fullmatch(r"[0-9A-Fa-f]{6}", ts.color):
            ET.SubElement(ET.SubElement(r, A + "solidFill"), A + "srgbClr", {"val": ts.color.upper()})
        if ts.font:
            ET.SubElement(r, A + "latin", {"typeface": ts.font})
        return r

    def tx_pr(parent, ts, turn=0.0):
        t = el(parent, "txPr")
        ET.SubElement(t, A + "bodyPr", {"rot": str(round(-turn * 60000)), "vert": "horz"} if turn else {})
        ET.SubElement(t, A + "lstStyle")
        rpr(ET.SubElement(ET.SubElement(t, A + "p"), A + "pPr"), ts, "defRPr")
        ET.SubElement(t[-1], A + "endParaRPr", {"lang": "en-US"})

    def text(parent, value, ts, turn=None):
        tx = el(parent, "tx")
        rich = el(tx, "rich")
        ET.SubElement(rich, A + "bodyPr", {"rot": str(round(-turn * 60000)), "vert": "horz"} if turn is not None else {})
        for line in str(value).split("\n") if turn is not None else [str(value)]:
            p = ET.SubElement(rich, A + "p")
            r = ET.SubElement(p, A + "r")
            rpr(r, ts, "rPr")
            ET.SubElement(r, A + "t").text = _xml_text(line)

    def axis_title(parent, title):
        if title is None:
            return
        t = el(parent, "title")
        text(t, title.text, title.style, title.turn)
        if title.place:
            hand = el(el(t, "layout"), "manualLayout")
            el(hand, "xMode", "edge")
            el(hand, "yMode", "edge")
            el(hand, "x", round(title.place[0], 6))
            el(hand, "y", round(title.place[1], 6))
        el(t, "overlay", 0)

    def rule(parent, rgb, width=0.75):
        """The line of an axis or its gridlines."""
        ln = ET.SubElement(el(parent, "spPr"), A + "ln", {"w": str(round(width * 12700))} if rgb else {})
        if rgb:
            ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", {"val": rgb})
        else:
            ET.SubElement(ln, A + "noFill")

    def placed(layout, where, target=None):
        """A plot area or a legend that stands where the file puts it."""
        if not where:
            return
        hand = el(layout, "manualLayout")
        if target:
            el(hand, "layoutTarget", target)
        el(hand, "xMode", "edge")
        el(hand, "yMode", "edge")
        for name, value in zip(("x", "y", "w", "h"), where, strict=False):
            el(hand, name, round(value, 6))

    def scaling(axis, low, high, log, orientation="minMax"):
        sc = el(axis, "scaling")
        if log:
            el(sc, "logBase", f"{log:g}")
        el(sc, "orientation", orientation)
        if high is not None:
            el(sc, "max", high)
        if low is not None:
            el(sc, "min", low)

    space = ET.Element(C + "chartSpace")
    el(space, "roundedCorners", 0)
    chart = el(space, "chart")
    if ch.title:
        t = el(chart, "title")
        text(t, ch.title, ch.title_style)
        el(t, "overlay", 0)
    el(chart, "autoTitleDeleted", 0 if ch.title else 1)
    area = el(chart, "plotArea")
    placed(el(area, "layout"), ch.plot, "inner" if ch.plot and ch.plot[4] else "outer")
    main = ch.kind if ch.kind in CHART_TAGS else "col"
    paired = main in ("scatter", "bubble")  # each point has a place of its own along both axes

    def referred(parent, name, formula, kind):
        """A c:strRef or c:numRef to the cells, returning its cache to fill."""
        ref = el(el(parent, name), kind + "Ref")
        el(ref, "f").text = formula
        return el(ref, kind + "Cache")

    def numbers(parent, name, values, fmt="General", ref=""):
        formula = link.numbers(ref, values, name in ("val", "yVal")) if link else None
        lit = referred(parent, name, formula, "num") if formula else el(el(parent, name), "numLit")
        el(lit, "formatCode").text = _xml_text(fmt or "General")
        el(lit, "ptCount", len(values))
        for i, v in enumerate(values):
            try:
                f = float(v)
            except (TypeError, ValueError):
                continue
            if math.isfinite(f):
                el(el(lit, "pt", idx=str(i)), "v").text = repr(f)

    def look(parent, fill, edge) -> None:
        """What a bar, a slice or a bubble is filled with ("": nothing, None: not said) and the line round it."""
        if fill is None and edge is None:
            return
        sp = ET.SubElement(parent, C + "spPr")
        if fill:
            ET.SubElement(ET.SubElement(sp, A + "solidFill"), A + "srgbClr", {"val": fill.upper()})
        elif fill == "":
            ET.SubElement(sp, A + "noFill")
        if edge is not None:
            ln = ET.SubElement(sp, A + "ln", {"w": str(round(edge[1] * 12700))} if edge else {})
            if edge:
                ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", {"val": edge[0].upper()})
            else:
                ET.SubElement(ln, A + "noFill")

    def pen(ln, rgb, dash=()):
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", {"val": rgb.upper()})
        name = next((k for k, v in DASHES.items() if v == tuple(dash)), None) if dash else None
        if name:
            ET.SubElement(ln, A + "prstDash", {"val": name})

    def extras(ser, s) -> None:
        """The trendlines and error bars of a series."""
        for t in s.trends:
            one = el(ser, "trendline")
            if t.name:
                el(one, "name").text = _xml_text(t.name)
            pen(ET.SubElement(el(one, "spPr"), A + "ln", {"w": str(round(t.width * 12700))}), t.color, t.dash)
            el(one, "trendlineType", t.kind)
            if t.kind == "poly":
                el(one, "order", t.order)
            if t.kind == "movingAvg":
                el(one, "period", t.period)
            for tag, v in (("forward", t.forward), ("backward", t.backward)):
                if v:
                    el(one, tag, v)
            if t.intercept is not None:
                el(one, "intercept", t.intercept)
            el(one, "dispRSqr", int(t.fit))
            el(one, "dispEq", int(t.equation))
        for bars in s.errors:
            one = el(ser, "errBars")
            if paired or bars.across:
                el(one, "errDir", "x" if bars.across else "y")
            el(one, "errBarType", "both" if bars.plus == bars.minus else "plus" if bars.plus else "minus")
            el(one, "errValType", bars.kind)
            el(one, "noEndCap", int(not bars.ends))
            if bars.kind == "cust":
                numbers(one, "plus", bars.more)
                numbers(one, "minus", bars.less)
            elif bars.kind != "stdErr":
                el(one, "val", bars.value)
            pen(ET.SubElement(el(one, "spPr"), A + "ln", {"w": str(round(bars.width * 12700))}), bars.color)

    def crosses(axis, spec) -> None:
        """Where the axis stands on the one it crosses."""
        if isinstance(spec, float):
            el(axis, "crossesAt", spec)
        else:
            el(axis, "crosses", spec)

    def value_axis(ax, own, other, pos):
        """One axis of a chart whose points have a place along both."""
        va = el(area, "valAx")
        el(va, "axId", own)
        scaling(va, ax.low, ax.high, ax.log, "maxMin" if ax.reverse else "minMax")
        el(va, "delete", 0 if ax.shown else 1)
        el(va, "axPos", pos)
        if ax.grid:
            rule(el(va, "majorGridlines"), ax.grid)
        axis_title(va, ax.title)
        el(va, "numFmt", formatCode=ax.fmt or "General", sourceLinked="0")
        el(va, "majorTickMark", "out" if ax.ticks else "none")
        el(va, "minorTickMark", "none")
        el(va, "tickLblPos", ax.labels if ax.labels in ("low", "high", "none") else "nextTo")
        rule(va, ax.line)
        tx_pr(va, ax.style)
        el(va, "crossAx", other)
        crosses(va, ax.cross)
        el(va, "crossBetween", "midCat")
        if ax.unit:
            el(va, "majorUnit", ax.unit)

    if ch.backwards and main in ("pie", "doughnut"):  # DrawingML's pies only run with the clock: the same slices from the other end
        from .piechart import with_the_clock

        ch = with_the_clock(ch, points)
    parts: dict = {(main, False): []}  # (kind, whether on the second axis) -> its series, with their places in the chart
    for k, s in enumerate(ch.series[:64]):
        parts.setdefault((s.kind if s.kind in ("col", "line", "area") and main in ("col", "line", "area") else main, s.second), []).append((k, s))
    if not parts[main, False] and len(parts) > 1:
        del parts[main, False]
    for (kind, second), members in parts.items():
        tag = CHART_TAGS[kind]
        group = el(area, tag)
        lined = tag in ("lineChart", "scatterChart") or (tag == "radarChart" and not ch.filled)
        if tag == "scatterChart":
            el(group, "scatterStyle", "smoothMarker" if any(s.smooth for _k, s in members) else "lineMarker")
        if tag == "radarChart":
            el(group, "radarStyle", "filled" if ch.filled else "marker" if any(s.marker != "none" for _k, s in members) else "standard")
        if tag == "barChart":
            el(group, "barDir", "bar" if kind == "bar" else "col")
        grouping = ch.grouping if ch.grouping in ("clustered", "stacked", "percentStacked", "standard") else "standard"
        if kind != main and kind != "area":
            grouping = "standard"
        if tag == "barChart":
            el(group, "grouping", grouping if grouping != "standard" else "clustered")
        elif tag in ("lineChart", "areaChart"):
            el(group, "grouping", grouping if grouping != "clustered" else "standard")
        el(group, "varyColors", 1 if (ch.vary or tag in ("pieChart", "doughnutChart")) else 0)
        for k, s in members:
            ser = el(group, "ser")
            el(ser, "idx", k)
            el(ser, "order", k)
            if s.name:
                formula = link.name(s.name_ref, str(s.name)) if link else None
                if formula:
                    cache = referred(ser, "tx", formula, "str")
                    el(cache, "ptCount", 1)
                    el(el(cache, "pt", idx="0"), "v").text = _xml_text(str(s.name))
                else:
                    el(el(ser, "tx"), "v").text = _xml_text(str(s.name))
            rgb = s.color or (points[k] if k < len(points) else None)
            if not lined:
                look(ser, "" if s.color == "" else rgb, s.edge)
            elif rgb and re.fullmatch(r"[0-9A-Fa-f]{6}", rgb):
                sp = el(ser, "spPr")
                ln = ET.SubElement(sp, A + "ln", {"w": str(round((s.width or 2.25) * 12700))})
                if s.width:
                    pen(ln, s.line or rgb, s.dash)
                else:
                    ET.SubElement(ln, A + "noFill")
            if tag in ("barChart", "bubbleChart"):
                el(ser, "invertIfNegative", 0)
            if lined:
                mk = el(ser, "marker")
                el(mk, "symbol", "none" if s.marker in ("none", "", None) else s.marker if s.marker in MARKERS else "circle")
                if s.marker not in ("none", "", None):
                    el(mk, "size", int(min(max(s.marker_size, 2), 72)))
                    color_fill(mk, s.marker_color or s.line or rgb)
                    if s.marker_line is not None and mk[-1].tag == C + "spPr":
                        edge = ET.SubElement(mk[-1], A + "ln")
                        if s.marker_line:
                            ET.SubElement(ET.SubElement(edge, A + "solidFill"), A + "srgbClr", {"val": s.marker_line})
                        else:
                            ET.SubElement(edge, A + "noFill")
            pie = tag in ("pieChart", "doughnutChart")
            if pie and s.out:
                el(ser, "explosion", round(s.out * 100))
            each = pie or (ch.vary and tag == "barChart" and len(ch.series) == 1)  # each point's own colour, whatever theme the file is opened with
            for i in sorted({*(range(min(len(s.vals), 2000)) if each and points else ()), *(k for k in s.points if k < 2000)}):
                own = s.points.get(i)
                usual = points[i % len(points)] if each and points else None
                dot = el(ser, "dPt")
                el(dot, "idx", i)
                if own is not None and lined:
                    if not (own.marker is own.marker_size is own.marker_color is own.marker_line is None):
                        mk = el(dot, "marker")
                        kind_ = own.marker or s.marker
                        el(mk, "symbol", kind_ if kind_ in (*MARKERS, "none") else "circle")
                        el(mk, "size", int(min(max(own.marker_size or s.marker_size, 2), 72)))
                        look(mk, own.marker_color, None if own.marker_line is None else (own.marker_line, 0.75) if own.marker_line else ())
                    if own.line is not None:
                        ln = ET.SubElement(el(dot, "spPr"), A + "ln", {"w": str(round(own.line[1] * 12700))})
                        if own.line[1] and own.line[0]:
                            pen(ln, own.line[0], own.line[2])
                        else:
                            ET.SubElement(ln, A + "noFill")
                    continue
                if own is not None and own.out is not None and pie:
                    el(dot, "explosion", round(own.out * 100))
                if own is not None and not lined:
                    look(dot, own.fill if own.fill is not None else usual, own.edge if own.edge is not None else s.edge)
                else:
                    look(dot, usual, s.edge)
            says = {"showVal": "y", "showCatName": "x", "showSerName": "name", "showBubbleSize": "size"} if paired else \
                {"showVal": "y", "showCatName": "x", "showSerName": "name", "showPercent": "share"}
            said_here = s.says or ("y",) * bool(s.labels)
            if said_here:
                lb = el(ser, "dLbls")
                allowed = {"barChart": ("outEnd", "ctr", "inEnd", "inBase"), "lineChart": ("t", "b", "l", "r", "ctr"),
                           "pieChart": ("outEnd", "ctr", "inEnd", "bestFit"), "scatterChart": ("t", "b", "l", "r", "ctr"),
                           "bubbleChart": ("t", "b", "l", "r", "ctr")}.get(tag, ())
                code = s.label_fmt or s.fmt
                if "share" in said_here and "y" not in said_here:
                    code = s.label_fmt if "%" in s.label_fmt else ""

                def said(holder, place, allowed=allowed, code=code, s=s, stacked=grouping in ("stacked", "percentStacked"),
                         says=says, said_here=said_here, tag=tag) -> None:
                    if code and code != "General":
                        el(holder, "numFmt", formatCode=code, sourceLinked="0")
                    tx_pr(holder, s.label_style)
                    if place in allowed and not (place == "outEnd" and stacked):
                        el(holder, "dLblPos", place)
                    for what in ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"):
                        el(holder, what, 1 if says.get(what) in said_here else 0)
                    if len(said_here) > 1 and (paired or s.between_said or said_here != ("x", "share")):
                        el(holder, "separator").text = _xml_text(s.between)
                    if tag == "pieChart" and ch.leaders and holder.tag == C + "dLbls":
                        el(holder, "showLeaderLines", 1)

                for i in sorted(int(v) for v in {*s.no_label, *s.label_at} if str(v).isdigit()):
                    one = el(lb, "dLbl")
                    el(one, "idx", i)
                    if str(i) in s.no_label:
                        el(one, "delete", 1)
                        continue
                    place, dx, dy = s.label_at[str(i)]
                    if dx or dy:
                        hand = el(el(one, "layout"), "manualLayout")
                        el(hand, "x", round(dx, 6))
                        el(hand, "y", round(dy, 6))
                    said(one, place)
                said(lb, s.label_pos)
            if tag not in ("pieChart", "doughnutChart", "radarChart"):
                extras(ser, s)
            if paired:
                if any(x is not None for x in s.xs):
                    numbers(ser, "xVal", s.xs[:2000], s.x_fmt, s.cat_ref)
                numbers(ser, "yVal", s.vals[:2000], s.fmt, s.val_ref)
                if tag == "bubbleChart":
                    numbers(ser, "bubbleSize", s.sizes[:2000], ref=s.size_ref)
                    el(ser, "bubble3D", 0)
                else:
                    el(ser, "smooth", int(s.smooth))
                continue
            cats = [("" if c is None else str(c)) for c in s.cats[:2000]]
            if cats:
                formula = link.words(s.cat_ref, cats, s.cat_fmt) if link else None
                lit = referred(ser, "cat", formula, "str") if formula else el(el(ser, "cat"), "strLit")
                el(lit, "ptCount", len(cats))
                for i, c in enumerate(cats):
                    pt = el(lit, "pt", idx=str(i))
                    el(pt, "v").text = _xml_text(c)
            numbers(ser, "val", s.vals[:2000], s.fmt, s.val_ref)
            if tag == "lineChart":
                el(ser, "smooth", int(s.smooth))
        if tag == "bubbleChart":
            el(group, "bubbleScale", int(ch.bubble_scale))
            el(group, "showNegBubbles", int(ch.bubble_negative))
            el(group, "sizeRepresents", "w" if ch.bubble_width else "area")
        if tag == "barChart":
            el(group, "gapWidth", int(min(max(ch.gap, 0), 500)))
            if grouping in ("stacked", "percentStacked") or ch.overlap:
                el(group, "overlap", int(min(max(ch.overlap or 100, -100), 100)))
        if tag == "doughnutChart":
            el(group, "firstSliceAng", round(ch.turned) % 360)
            el(group, "holeSize", int(min(max(ch.hole or 50, 10), 90)))
        if tag in ("pieChart",):
            el(group, "firstSliceAng", round(ch.turned) % 360)
        if tag == "lineChart":
            if ch.span and second == ch.span_second:
                rule(el(group, "hiLowLines"), *ch.span)
            if ch.updown and second == ch.updown.second:
                joined = el(group, "upDownBars")
                el(joined, "gapWidth", int(min(max(ch.updown.gap, 0), 500)))
                for name, (fill, line, width) in (("upBars", ch.updown.up), ("downBars", ch.updown.down)):
                    sp = el(el(joined, name), "spPr")
                    if fill:
                        ET.SubElement(ET.SubElement(sp, A + "solidFill"), A + "srgbClr", {"val": fill.upper()})
                    else:
                        ET.SubElement(sp, A + "noFill")
                    ln = ET.SubElement(sp, A + "ln", {"w": str(round(width * 12700))} if line else {})
                    if line:
                        pen(ln, line)
                    else:
                        ET.SubElement(ln, A + "noFill")
            el(group, "marker", 1)
        if tag not in ("pieChart", "doughnutChart"):
            el(group, "axId", 333333333 if second else 111111111)
            el(group, "axId", 444444444 if second else 222222222)
    kind = main
    if paired:
        x, y = ch.across or charts.SecondAxis(), ch.upward or charts.SecondAxis()
        value_axis(x, 111111111, 222222222, "b")
        value_axis(y, 222222222, 111111111, "l")
        if any(second for _kind, second in parts):
            value_axis(replace(ch.second or charts.SecondAxis(), cross="max"), 444444444, 333333333, "r")
            value_axis(replace(x, shown=False, title=None, grid=None), 333333333, 444444444, "b")
    if kind not in ("pie", "doughnut", "scatter", "bubble"):
        cat = el(area, "catAx")
        el(cat, "axId", 111111111)
        sc = el(cat, "scaling")
        el(sc, "orientation", "maxMin" if ch.cat_reverse else "minMax")
        el(cat, "delete", 0 if ch.cat_axis else 1)
        el(cat, "axPos", "l" if kind == "bar" else "b")
        axis_title(cat, ch.cat_title)
        el(cat, "majorTickMark", "out" if ch.cat_ticks else "none")
        el(cat, "minorTickMark", "none")
        el(cat, "tickLblPos", ch.cat_labels_at)
        rule(cat, ch.cat_line)
        tx_pr(cat, ch.cat_style, ch.cat_turn)
        el(cat, "crossAx", 222222222)
        crosses(cat, ch.cat_cross)
        if link:
            el(cat, "auto", 0)  # cells of dates would otherwise make a date axis, with room for the days that are missing
        if ch.label_step:
            el(cat, "tickLblSkip", ch.label_step)
        va = el(area, "valAx")
        el(va, "axId", 222222222)
        scaling(va, ch.low, ch.high, ch.log, "maxMin" if ch.val_reverse else "minMax")
        el(va, "delete", 0 if ch.val_axis else 1)
        el(va, "axPos", "b" if kind == "bar" else "l")
        if ch.gridlines:
            rule(el(va, "majorGridlines"), ch.grid)
        if ch.fine:
            rule(el(va, "minorGridlines"), ch.fine)
        axis_title(va, ch.val_title)
        if ch.val_fmt and ch.val_fmt != "General":
            el(va, "numFmt", formatCode=ch.val_fmt, sourceLinked="0")
        el(va, "majorTickMark", "out" if ch.val_ticks else "none")
        el(va, "minorTickMark", "none")
        el(va, "tickLblPos", ch.val_labels_at)
        rule(va, ch.val_line)
        tx_pr(va, ch.axis_style)
        el(va, "crossAx", 111111111)
        crosses(va, ch.val_cross)
        el(va, "crossBetween", "between")
        if ch.unit:
            el(va, "majorUnit", ch.unit)
        if any(second for _kind, second in parts):  # the second pair: an unseen category axis, and the values at the right
            ax = ch.second or charts.SecondAxis(cross="max")
            va = el(area, "valAx")
            el(va, "axId", 444444444)
            scaling(va, ax.low, ax.high, ax.log, "maxMin" if ax.reverse else "minMax")
            el(va, "delete", 0 if ax.shown else 1)
            el(va, "axPos", "r")
            axis_title(va, ax.title)
            if ax.fmt and ax.fmt != "General":
                el(va, "numFmt", formatCode=ax.fmt, sourceLinked="0")
            el(va, "majorTickMark", "out" if ax.ticks else "none")
            el(va, "minorTickMark", "none")
            el(va, "tickLblPos", ax.labels)
            rule(va, ax.line)
            tx_pr(va, ax.style)
            el(va, "crossAx", 333333333)
            crosses(va, ax.cross)
            el(va, "crossBetween", "between")
            if ax.unit:
                el(va, "majorUnit", ax.unit)
            cat = el(area, "catAx")
            el(cat, "axId", 333333333)
            turned = ch.cat_reverse if ax.far_reverse is None else ax.far_reverse
            scaling(cat, None, None, 0, "maxMin" if turned else "minMax")
            el(cat, "delete", 1)
            el(cat, "axPos", "b")
            el(cat, "majorTickMark", "none")
            el(cat, "minorTickMark", "none")
            el(cat, "tickLblPos", "nextTo")
            el(cat, "crossAx", 444444444)
            el(cat, "crosses", "autoZero")
            if link:
                el(cat, "auto", 0)
    if ch.legend in ("r", "l", "t", "b", "tr"):
        lg = el(chart, "legend")
        el(lg, "legendPos", ch.legend)
        if ch.legend_at:
            placed(el(lg, "layout"), ch.legend_at)
        el(lg, "overlay", 0)
        tx_pr(lg, ch.legend_style)
    el(chart, "plotVisOnly", 1)
    look = el(space, "spPr")
    if ch.fill:
        ET.SubElement(ET.SubElement(look, A + "solidFill"), A + "srgbClr", {"val": ch.fill})
    else:
        ET.SubElement(look, A + "noFill")
    ln = ET.SubElement(look, A + "ln", {"w": str(round(ch.frame[1] * 12700))} if ch.frame else {})
    if ch.frame:
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", {"val": ch.frame[0]})
    else:
        ET.SubElement(ln, A + "noFill")
    return space


# --- the structural checker ----------------------------------------------------------------------------------------

def check(source) -> list[str]:
    """What is wrong with a .pptx package, by name (none: it passed): the ZIP and its XML; [Content_Types].xml naming
    every part and no part missing; every relationship's target there and every part reached from _rels/.rels; every
    r: reference a relationship of its part; slide ids from 256, master and layout ids from 2147483648, all unique;
    shape ids unique per slide; required elements there and every element's children in the schema's order."""
    bad: list = []
    try:
        z = zipfile.ZipFile(source if not isinstance(source, bytes) else io.BytesIO(source))
    except (zipfile.BadZipFile, OSError):
        return ["not a zip"]
    names = set(z.namelist())
    if "[Content_Types].xml" not in names:
        return ["no [Content_Types].xml"]
    trees = {}
    for n in sorted(names):
        if n.endswith((".xml", ".rels")):
            try:
                trees[n] = ET.fromstring(z.read(n))
            except ET.ParseError as e:
                bad.append(f"{n}: does not parse ({e})")
    ct = trees.get("[Content_Types].xml")
    if ct is None:
        return bad
    defaults = {d.get("Extension", "").lower(): d.get("ContentType") for d in ct.iter(f"{{{CT_NS}}}Default")}
    overrides = {o.get("PartName", "").lstrip("/"): o.get("ContentType") for o in ct.iter(f"{{{CT_NS}}}Override")}
    for part in sorted(overrides):
        if part not in names:
            bad.append(f"content type for a missing part: {part}")
    parts = {n for n in names if n != "[Content_Types].xml" and not n.endswith(".rels")}
    for n in sorted(parts):
        if n not in overrides and n.rsplit(".", 1)[-1].lower() not in defaults:
            bad.append(f"no content type: {n}")
    if "rels" not in defaults and not all(n in overrides for n in names if n.endswith(".rels")):
        bad.append("no content type for relationships")
    rels: dict = {}
    for n in sorted(names):
        if not n.endswith(".rels"):
            continue
        folder = posixpath.dirname(posixpath.dirname(n))
        owner = posixpath.join(folder, posixpath.basename(n)[:-5]) if posixpath.basename(n) != ".rels" else ""
        if owner and owner not in names:
            bad.append(f"relationships of a missing part: {n}")
        out = {}
        for r in (trees.get(n) if trees.get(n) is not None else []):
            rid, target, mode = r.get("Id"), r.get("Target") or "", r.get("TargetMode")
            if rid in out:
                bad.append(f"{n}: relationship id {rid} twice")
            if mode == "External":
                out[rid] = None
                continue
            full = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
            out[rid] = full
            if full not in names:
                bad.append(f"{n}: {rid} reaches a missing part {full}")
        rels[owner] = out
    reached, todo = set(), [""]
    while todo:
        owner = todo.pop()
        for target in rels.get(owner, {}).values():
            if target and target not in reached:
                reached.add(target)
                todo.append(target)
    for n in sorted(parts - reached):
        bad.append(f"not reached from any relationship: {n}")
    main = next((t for t in rels.get("", {}).values() if t and overrides.get(t) == TYPES["presentation"]), None)
    if main is None:
        bad.append("no presentation part (officeDocument with the presentation content type)")
    for n, root in trees.items():
        if n.endswith(".rels") or n == "[Content_Types].xml":
            continue
        own = rels.get(n, {})
        for el in root.iter():
            for key, value in el.attrib.items():
                if key.startswith(R) and value not in own and not (value == "" and key == R + "id"):
                    bad.append(f"{n}: {_local(el)} r:{key[len(R):]}={value} is no relationship of the part")
        if root.tag in (P + "sld", P + "sldLayout", P + "sldMaster", P + "notesSlide", P + "notesMaster"):
            shown = {id(c) for f in root.iter(MC + "Fallback") for c in f.iter(P + "cNvPr")}  # one shape in two versions has one id
            seen = Counter(c.get("id") for c in root.iter(P + "cNvPr") if id(c) not in shown)
            bad += [f"{n}: shape id {k} used {v} times" for k, v in seen.items() if v > 1]
            bad += [f"{n}: shape without an id" for c in root.iter(P + "cNvPr") if not c.get("id")]
        bad += _order_problems(n, root)
    if main is not None and main in trees:
        pres = trees[main]
        ids = []
        for sid in pres.iter(P + "sldId"):
            v = int(sid.get("id") or 0)
            if not 256 <= v < 2147483648:
                bad.append(f"slide id {v} out of range")
            ids.append(("s", v))
        big = [int(x.get("id") or 0) for x in pres.iter(P + "sldMasterId")]
        for n, root in trees.items():
            if root.tag == P + "sldMaster":
                big += [int(x.get("id") or 0) for x in root.iter(P + "sldLayoutId")]
        bad += [f"master or layout id {v} out of range" for v in big if v < 2147483648]
        bad += [f"master or layout id {v} used {c} times" for v, c in Counter(big).items() if c > 1]
        bad += [f"slide id {v} used {c} times" for (_k, v), c in Counter(ids).items() if c > 1]
        if pres.find(P + "sldSz") is None or pres.find(P + "notesSz") is None:
            bad.append("presentation without sldSz or notesSz")
        for kind, tag in (("slideMaster", "sldMasterId"), ("slide", "sldId")):
            for x in pres.iter(P + tag):
                target = rels.get(main, {}).get(x.get(R + "id"))
                if target is None or overrides.get(target) != TYPES[kind]:
                    bad.append(f"{tag} {x.get('id')} does not reach a {kind}")
        if not list(pres.iter(P + "sldMasterId")):
            bad.append("no slide master")
    for n, root in trees.items():
        want = {P + "sld": "slide", P + "sldLayout": "slideLayout", P + "sldMaster": "slideMaster",
                A + "theme": "theme", P + "notesSlide": "notesSlide", P + "notesMaster": "notesMaster"}.get(root.tag)
        if want and overrides.get(n) != TYPES[want]:
            bad.append(f"{n}: content type is not the {want} one")
        needs = {P + "sld": "slideLayout", P + "sldLayout": "slideMaster", P + "sldMaster": "theme",
                 P + "notesMaster": "theme"}.get(root.tag)
        if needs:
            rel_file = posixpath.join(posixpath.dirname(n), "_rels", posixpath.basename(n) + ".rels")
            types = [r.get("Type") for r in (trees.get(rel_file) if trees.get(rel_file) is not None else [])]
            if OFFDOC + needs not in types:
                bad.append(f"{n}: no {needs} relationship")
    return bad


def _order_problems(name: str, root) -> list:
    out = []
    for el in root.iter():
        order = ORDER.get(el.tag)
        if order is None:
            continue
        last = -1
        used = Counter()
        for c in el:
            slot = next((k for k, (_kind, names) in enumerate(order) if c.tag in names), None)
            if slot is None:
                out.append(f"{name}: {_local(c)} has no place in {_local(el)}")
                continue
            if slot < last:
                out.append(f"{name}: {_local(c)} out of order in {_local(el)}")
            if order[slot][0] == "one" and used[slot]:
                out.append(f"{name}: {_local(c)} repeated in {_local(el)}")
            used[slot] += 1
            last = max(last, slot)
        for need in REQUIRED.get(el.tag, ()):
            if el.find(need) is None:
                out.append(f"{name}: {_local(el)} without {_local(ET.Element(need))}")
    return out[:50]


# --- the entry -----------------------------------------------------------------------------------------------------

def write(source: str | Path, target: str | Path, kind: str | None = None) -> dict:
    from .odpwrite import _reader
    kind = (kind or Path(source).suffix).lower().lstrip(".")
    deck_cls, painter_cls = _reader(kind)
    deck = deck_cls(source)
    painter = painter_cls(deck, FontBook())
    if any(fit.get("odpShrink") == "1" for part in deck.slides for fit in deck.xml(part).iter(A + "normAutofit")):
        painter.shrunk = {}
        drawn = Counter(deck.unsupported)
        painter.pages()  # the painter records the shrink it chose for each text body
        deck.unsupported.clear()
        deck.unsupported.update(drawn)  # what drawing alone misses is not the writer's to report
    w = Writer(deck, painter)
    data = w.write()
    Path(target).write_bytes(data)
    lost = Counter(w.lost)
    for name, count in deck.unsupported.items():
        if count and not name.startswith("preset shapes drawn"):
            lost[name] += count
    return {"slides": len(deck.slides), "pictures": w.picture_count, "charts": w.chart_count,
            "not_written": {k: v for k, v in sorted(lost.items()) if v}}
