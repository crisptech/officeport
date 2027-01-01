"""Reading a Word document (.docx) into the document model.

Written from ECMA-376 Part 1 (WordprocessingML: chapter 17; DrawingML's wordprocessingDrawing:
20.4) and from Microsoft's implementation notes [MS-OI29500]. Formatting is resolved here:
document defaults, then the table style, the paragraph style and what it is based on, numbering,
and direct formatting (17.7.2), so the layout sees one dictionary of properties per paragraph and
per run.

`w:lastRenderedPageBreak` (where the producing application broke its pages) is deliberately not
read: the layout decides its own page breaks.
"""

from __future__ import annotations

import os
from pathlib import Path
from xml.etree import ElementTree

from . import chart as charts
from . import counting, shapes, textframes
from .errors import OfficeportError
from .model import Cell, Document, Floating, Inline, Paragraph, Picture, Row, Section, Table, field_link, held, in_line
from .numbering import FORMATS, IN_WORDS, Counted, Level, NoteNumbers, field_format, format_number
from .package import Package

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
V = "{urn:schemas-microsoft-com:vml}"
WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"
WPG = "{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}"
WPC = "{http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
STRICT_W = "{http://purl.oclc.org/ooxml/wordprocessingml/main}"
CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
MAX_CHARTS = 500
NW = len(W)

_FALSE = ("0", "false", "off")
_TOGGLES = ("b", "i", "caps", "smallCaps", "strike", "dstrike", "vanish", "rtl", "cs", "bCs", "iCs", "webHidden")
_PARA_FLAGS = ("keepNext", "keepLines", "pageBreakBefore", "widowControl", "contextualSpacing", "bidi", "snapToGrid",
               "autoSpaceDE", "autoSpaceDN", "overflowPunct")
_EDGES = ("top", "left", "bottom", "right", "insideH", "insideV", "start", "end", "between")
MAX_BLOCKS = 400_000
MAX_TABLE_DEPTH = 12


def _twips(value: str | None, default: float = 0.0) -> float:
    try:
        return float(value) / 20.0
    except (TypeError, ValueError):
        return default


def _int(value: str | None, default: int = 0) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _note_rule(el, rule: tuple) -> tuple:
    """How notes are numbered (w:footnotePr, w:endnotePr; 17.11.17 to 17.11.20) where it says so, else as `rule`."""
    said = {}
    for name in ("numFmt", "numStart", "numRestart"):
        child = el.find(W + name) if el is not None else None
        said[name] = child.get(W + "val") if child is not None else None
    restart = said["numRestart"] if said["numRestart"] in ("continuous", "eachSect", "eachPage") else rule[2]
    return said["numFmt"] or rule[0], min(max(_int(said["numStart"], rule[1]), 0), 100000), restart


def _on(el) -> bool:
    return el.get(W + "val") not in _FALSE


def _border(el) -> tuple | None:
    """(style, width in points, space in points, colour)."""
    style = el.get(W + "val") or "none"
    if style in ("nil", "none"):
        return ("none", 0.0, 0.0, None)
    color = el.get(W + "color")
    try:
        width = float(el.get(W + "sz") or 4) / 8.0
        space = float(el.get(W + "space") or 0)
    except ValueError:
        width, space = 0.5, 0.0
    return (style, min(max(width, 0.25), 12.0), space, None if color in (None, "auto") else color)


def _borders(el) -> dict:
    out = {}
    for child in el:
        name = child.tag[NW:]
        if name in _EDGES:
            out[{"start": "left", "end": "right"}.get(name, name)] = _border(child)
    return out


def _fill(el) -> str | None:
    """A shading's colour (17.4.33 shd): its fill, with a pattern's colour mixed in for the part it covers."""
    fill, over = (None if v in (None, "auto") or len(v) != 6 else v for v in (el.get(W + "fill"), el.get(W + "color")))
    kind = el.get(W + "val") or ""
    part = 100 if kind == "solid" else _int(kind[3:], 0) if kind.startswith("pct") else 0
    if 0 < part <= 100:
        try:
            pair = [int((over or "000000")[k:k + 2], 16) * part + int((fill or "FFFFFF")[k:k + 2], 16) * (100 - part) for k in (0, 2, 4)]
        except ValueError:
            return fill
        return "".join(f"{(v + 50) // 100:02X}" for v in pair)
    return fill


def _members(parent, tag: str, depth: int = 0):
    """The rows of a table or the cells of a row, those in content controls and the like too."""
    for el in parent:
        if el.tag == tag:
            yield el
        elif depth < 32 and el.tag in (W + "sdt", W + "sdtContent", W + "customXml", W + "ins", W + "moveTo"):
            yield from _members(el, tag, depth + 1)


# The parts of a table a table style can format apart (17.18.89), each over the ones before it
_PARTS = ("wholeTable", "band1Vert", "band2Vert", "band1Horz", "band2Horz", "firstCol", "lastCol", "firstRow", "lastRow",
          "nwCell", "neCell", "swCell", "seCell")
_LOOK = {"firstRow": 0x20, "lastRow": 0x40, "firstColumn": 0x80, "lastColumn": 0x100, "noHBand": 0x200, "noVBand": 0x400}


def _over(base: dict, more: dict) -> dict:
    """Cell properties with others put over them, a border at a time."""
    out = {**base, **more}
    for key in ("borders", "margins"):
        if key in base and key in more:
            out[key] = {**base[key], **more[key]}
    return out


class _Look:
    """Which parts of its style a table shows (17.4.56 tblLook), and what they make of each of its cells."""

    def __init__(self, reader, style_id: str, style: dict, own: dict, rows: int, columns: int):
        self.reader, self.style_id, self.when = reader, style_id, style["when"]
        self.on = own.get("look", frozenset(("firstRow", "firstColumn", "hband")))
        self.lines = own.get("borders", {})  # the table's own, which its style's parts don't change
        self.rows, self.columns = rows, columns
        self.high, self.wide = (max(int(style.get(k, 1)), 1) for k in ("row_band", "column_band"))

    def band(self, at: int, count: int, size: int, first: bool, last: bool) -> tuple[int, int, int] | None:
        """(1 or 2, where the band begins, where it ends) for a row or column; None for one with a look of its own."""
        begin, end = int(first), count - int(last)
        if not begin <= at < end:
            return None
        k = (at - begin) // size
        return k % 2 + 1, begin + k * size, min(begin + (k + 1) * size, end)

    def parts(self, r: int, c: int, c1: int) -> list:
        """The parts the cell of row r in columns c to c1 is in: (name, first row, row after, first column, column after)."""
        on, rows, columns = self.on, self.rows, self.columns
        top, foot = "firstRow" in on and r == 0, "lastRow" in on and r == rows - 1 and r > 0
        left, right = "firstColumn" in on and c == 0, "lastColumn" in on and c1 >= columns and c > 0
        out = [("wholeTable", 0, rows, 0, columns)]
        if "vband" in on and (b := self.band(c, columns, self.wide, "firstColumn" in on, "lastColumn" in on)) is not None:
            out.append((f"band{b[0]}Vert", 0, rows, b[1], max(b[2], c1)))
        if "hband" in on and (b := self.band(r, rows, self.high, "firstRow" in on, "lastRow" in on)) is not None:
            out.append((f"band{b[0]}Horz", b[1], b[2], 0, columns))
        out += [(name, 0, rows, c, c1) for name, yes in (("firstCol", left), ("lastCol", right)) if yes]
        out += [(name, r, r + 1, 0, columns) for name, yes in (("firstRow", top), ("lastRow", foot)) if yes]
        out += [(name, r, r + 1, c, c1) for name, yes in (("nwCell", top and left), ("neCell", top and right),
                                                          ("swCell", foot and left), ("seCell", foot and right)) if yes]
        return [part for part in out if part[0] in self.when]

    def cell(self, r: int, c: int, c1: int) -> tuple[dict, dict | None]:
        """The cell's own look from the style, and the paragraph and run properties its text starts from."""
        look: dict = {}
        parts = self.parts(r, c, c1)
        for name, r0, r1, c0, c2 in parts:
            props = dict(self.when[name]["cell"])
            lines = props.pop("borders", {})  # they are the part's: its outer edges, and what is inside it
            mine = {edge: lines[name_] for edge, name_ in (
                ("top", "top" if r == r0 else "insideH"), ("bottom", "bottom" if r + 1 >= r1 else "insideH"),
                ("left", "left" if c <= c0 else "insideV"), ("right", "right" if c1 >= c2 else "insideV")) if name_ in lines}
            look = _over(look, {**props, "borders": mine})
        if self.lines and look:
            for edge, outer, inside in (("top", r == 0, "insideH"), ("bottom", r == self.rows - 1, "insideH"),
                                        ("left", c == 0, "insideV"), ("right", c1 >= self.columns, "insideV")):
                if (edge if outer else inside) in self.lines:
                    look["borders"].pop(edge, None)
        return look, self.reader.table_text(self.style_id, tuple(p[0] for p in parts), self.when)


def _margins(el) -> dict:
    out = {}
    for child in el:
        name = {"start": "left", "end": "right"}.get(child.tag[NW:], child.tag[NW:])
        if name in ("top", "left", "bottom", "right") and child.get(W + "type") in (None, "dxa"):
            out[name] = _twips(child.get(W + "w"))
    return out


class Reader:
    def __init__(self, path: str | Path):
        self.pkg = Package(path)
        self.doc = Document()
        self.theme: dict[str, str] = {}
        self.theme_lang = ""
        self.equations_stand = ""  # where equations on lines of their own stand, unless they say
        self.styles: dict[str, dict] = {}
        self.default_para = None
        self.defaults_pp: dict = {}
        self.defaults_rp: dict = {}
        self.nums: dict[str, dict] = {}
        self.abstracts: dict[str, dict] = {}
        self.counters: dict[str, list] = {}
        self.counted: Counted | None = None  # how the last label was counted
        self.known_levels: dict = {}  # list -> its levels, for that
        self.started: set = set()
        self.fields: list[dict] = []
        self.rels: dict[str, tuple[str, str]] = {}
        self.ext: dict[str, str] = {}  # hyperlink relationship id -> address, for the part being read
        self.elem_link: str | None = None  # the address of the w:hyperlink the reading is inside
        self.anchors: list | None = None  # where the bookmarks of the paragraph being read go
        self.early_anchors: list = []  # bookmarks that start between paragraphs: the next one's
        self._chains: dict = {}
        self.default_language = self.label_language = "en"  # until the styles name another
        self._para_cache: dict = {}
        self._run_cache: dict = {}
        self.note_numbers = NoteNumbers()
        self.footnote_label = ""
        self.footnote_labels: dict[str, str] = {}
        # how the notes are numbered (format, first number, where the count begins again), and in each section of the body
        # when it says otherwise; Word's default for endnotes is lower-case Roman (17.11.11)
        self.note_rules = {"footnotePr": ("decimal", 1, "continuous"), "endnotePr": ("lowerRoman", 1, "continuous")}
        self.section_rules: list = []
        self.section_at = 0
        self.endnote_labels: dict[str, str] = {}
        self.endnote_order: list[str] = []
        self.default_table = None
        self.blocks_read = 0
        self.float_tables = False
        self.box_depth = 0
        self.charts_read = 0
        self.theme_root = None
        self.color_map: dict[str, str] = {}  # w:clrSchemeMapping: a colour's name in a drawing -> the theme's
        self.looks: dict = {}
        self.group_objects = 0
        self.drawings = None  # vml.Drawings, once there is one
        self.boxes_read: set = set()

    # --- the parts ---------------------------------------------------------------------------------

    def read(self) -> Document:
        pkg = self.pkg
        try:
            main = "word/document.xml"
            for kind, target in pkg.rels("").values():
                if kind.endswith("/officeDocument"):
                    main = target
            if not pkg.has(main):
                raise OfficeportError("Not a Word document (no main document part)")
            root = pkg.xml(main)
            if root.tag == STRICT_W + "document":
                raise OfficeportError("Strict Open XML documents are not supported yet")
            body = root.find(W + "body")
            if body is None:
                raise OfficeportError("Not a Word document (no body)")
            folder = main.rsplit("/", 1)[0] if "/" in main else ""
            self.rels = pkg.rels(main)
            self.ext = pkg.hyperlinks(main)
            by_kind = {kind.rsplit("/", 1)[-1]: target for kind, target in self.rels.values()}
            self.folder = folder
            if "settings" in by_kind and pkg.has(by_kind["settings"]):
                self.read_settings(pkg.xml(by_kind["settings"]))
            if "theme" in by_kind and pkg.has(by_kind["theme"]):
                self.read_theme(pkg.xml(by_kind["theme"]))
            if "styles" in by_kind and pkg.has(by_kind["styles"]):
                self.read_styles(pkg.xml(by_kind["styles"]))
            if "fontTable" in by_kind and pkg.has(by_kind["fontTable"]):
                self.read_font_table(pkg.xml(by_kind["fontTable"]))
            if "numbering" in by_kind and pkg.has(by_kind["numbering"]):
                self.read_numbering(pkg.xml(by_kind["numbering"]))
            self.footnote_part = by_kind.get("footnotes")
            self.endnote_part = by_kind.get("endnotes")
            for sid, style in self.styles.items():
                if style["type"] == "character" and sid.lower().replace(" ", "") == "linenumber":
                    self.doc.line_number_rp = {**self.defaults_rp, **self.chain(self.default_para)[1], **self.chain(sid)[1]}
            previous = None
            self.section_rules = [{kind: _note_rule(sect.find(W + kind), rule) for kind, rule in self.note_rules.items()}
                                  for sect in body.iter(W + "sectPr")]
            self.float_tables = True  # in the body only, not in headers, footers or notes
            self.doc.blocks = self.blocks(body, None, 0)
            self.float_tables = False
            # Sections: headers and footers are read once the body is, each with its own relationships.
            sections = [b.section for b in self.doc.blocks if isinstance(b, Paragraph) and b.section is not None]
            final = body.find(W + "sectPr")
            self.doc.final_section = self.section(final) if final is not None else Section()
            sections.append(self.doc.final_section)
            for section in sections:
                self.inherit(section, previous)
                previous = section
            if self.footnote_part and pkg.has(self.footnote_part):
                self.read_footnotes(self.footnote_part)
            if self.endnote_order and self.endnote_part and pkg.has(self.endnote_part):
                self.read_endnotes(self.endnote_part)
            textframes.gather_all(self.doc)
            return self.doc
        except (KeyError, IndexError, AttributeError, TypeError, ValueError, RecursionError, MemoryError, OverflowError) as e:
            if os.environ.get("OFFICEPORT_DEBUG"):
                raise
            raise OfficeportError(f"The document is damaged ({type(e).__name__})") from None
        finally:
            pkg.close()

    def read_settings(self, root) -> None:
        tab = root.find(W + "defaultTabStop")
        if tab is not None:
            self.doc.default_tab = max(_twips(tab.get(W + "val"), 36.0), 1.0)
        self.doc.even_and_odd = root.find(W + "evenAndOddHeaders") is not None and _on(root.find(W + "evenAndOddHeaders"))
        side = root.find(f"{M}mathPr/{M}defJc")
        self.equations_stand = side.get(M + "val", "") if side is not None else ""
        lang = root.find(W + "themeFontLang")
        if lang is not None:
            self.theme_lang = lang.get(W + "eastAsia") or ""
        self.doc.compat = 12
        self.doc.tight_header = any(_on(el) for el in root.iter(W + "suppressTopSpacing"))
        for setting in root.iter(W + "compatSetting"):
            if setting.get(W + "name") == "compatibilityMode":
                self.doc.compat = _int(setting.get(W + "val"), 15)
        adjusted = root.find(f"{W}compat/{W}adjustLineHeightInTable")
        self.doc.grid_in_tables = adjusted is not None and _on(adjusted)
        self.doc.add_spacing = root.find(f"{W}compat/{W}doNotUseHTMLParagraphAutoSpacing") is not None
        mapping = root.find(W + "clrSchemeMapping")
        for name, value in (mapping.attrib.items() if mapping is not None else ()):
            name = name.removeprefix(W)
            to = {"dark1": "dk1", "light1": "lt1", "dark2": "dk2", "light2": "lt2", "hyperlink": "hlink",
                  "followedHyperlink": "folHlink"}.get(value, value)
            self.color_map[{"t1": "tx1", "t2": "tx2", "hyperlink": "hlink", "followedHyperlink": "folHlink"}.get(name, name)] = to
        self.note_rules = {kind: _note_rule(root.find(W + kind), self.note_rules[kind]) for kind in self.note_rules}
        if root.find(W + "autoHyphenation") is not None and _on(root.find(W + "autoHyphenation")):
            self.doc.unsupported["automatic hyphenation"] += 1

    def read_font_table(self, root) -> None:
        for font in root.iter(W + "font"):
            alt, family = font.find(W + "altName"), font.find(W + "family")
            self.doc.font_table[font.get(W + "name") or ""] = {
                "alt": alt.get(W + "val") if alt is not None else "",
                "family": family.get(W + "val") if family is not None else ""}

    def read_theme(self, root) -> None:
        self.theme_root = root
        script = {"zh-CN": "Hans", "zh-TW": "Hant", "ja-JP": "Jpan", "ko-KR": "Hang"}.get(self.theme_lang, "")
        for which in ("major", "minor"):
            font = root.find(f".//{A}{which}Font")
            if font is None:
                continue
            latin, ea, cs = font.find(A + "latin"), font.find(A + "ea"), font.find(A + "cs")
            east = ea.get("typeface") if ea is not None else ""
            if not east and script:
                for alt in font.findall(A + "font"):
                    if alt.get("script") == script:
                        east = alt.get("typeface") or ""
            name = latin.get("typeface") if latin is not None else ""
            self.theme[which + "HAnsi"] = self.theme[which + "Ascii"] = name or ""
            self.theme[which + "EastAsia"] = east or ""
            bidi = cs.get("typeface") if cs is not None else ""
            if not bidi:  # no complex script font named: the one listed for Arabic stands in
                for alt in font.findall(A + "font"):
                    if alt.get("script") == "Arab":
                        bidi = alt.get("typeface") or ""
            self.theme[which + "Bidi"] = bidi or ""

    # --- properties --------------------------------------------------------------------------------

    def rpr(self, el) -> dict:
        d: dict = {}
        if el is None:
            return d
        for child in el:
            name = child.tag[NW:] if child.tag.startswith(W) else ""
            if name == "rFonts":
                for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
                    themed = child.get(W + slot + "Theme") or (child.get(W + "cstheme") if slot == "cs" else None)
                    face = self.theme.get(themed) if themed else None
                    face = face or child.get(W + slot)
                    if face:
                        d["font_" + slot] = face
                    elif themed:
                        d["font_" + slot] = ""
                if child.get(W + "hint"):
                    d["hint"] = child.get(W + "hint")
            elif name in _TOGGLES:
                d[name] = _on(child)
            elif name in ("sz", "szCs", "kern"):
                try:
                    d[name] = float(child.get(W + "val")) / 2.0
                except (TypeError, ValueError):
                    pass
            elif name == "color":
                value = child.get(W + "val")
                d["color"] = None if value in (None, "auto") or len(value) != 6 else value
            elif name == "u":
                d["u"] = child.get(W + "val") not in (None, "none")
            elif name == "vertAlign":
                d["vert"] = child.get(W + "val")
            elif name == "spacing":
                d["spacing"] = _twips(child.get(W + "val"))
            elif name == "position":
                d["position"] = _twips(child.get(W + "val")) * 10.0  # half-points
            elif name == "w":
                d["scale"] = _int(child.get(W + "val"), 100)
            elif name == "rStyle":
                d["rStyle"] = child.get(W + "val")
            elif name == "highlight":
                d["highlight"] = child.get(W + "val")
            elif name == "shd":
                d["shd"] = _fill(child)
            elif child.tag == W14 + "ligatures":
                d["liga"] = child.get(W14 + "val") not in (None, "none")
        return d

    def ppr(self, el) -> dict:
        d: dict = {}
        if el is None:
            return d
        for child in el:
            name = child.tag[NW:] if child.tag.startswith(W) else ""
            if name == "pStyle":
                d["pStyle"] = child.get(W + "val")
            elif name == "jc":
                # the kashida kinds justify Arabic text by drawing out its letters too; here the spaces do it alone
                d["jc"] = {"start": "left", "end": "right", "distribute": "both", "lowKashida": "both", "mediumKashida": "both",
                           "highKashida": "both"}.get(child.get(W + "val"), child.get(W + "val"))
            elif name == "ind":
                for attr, key in (("left", "ind_left"), ("start", "ind_left"), ("right", "ind_right"), ("end", "ind_right")):
                    if child.get(W + attr) is not None:
                        d[key] = _twips(child.get(W + attr))
                if child.get(W + "hanging") is not None:
                    d["ind_first"] = -_twips(child.get(W + "hanging"))
                elif child.get(W + "firstLine") is not None:
                    d["ind_first"] = _twips(child.get(W + "firstLine"))
            elif name == "spacing":
                if child.get(W + "before") is not None:
                    d["sp_before"] = _twips(child.get(W + "before"))
                if child.get(W + "after") is not None:
                    d["sp_after"] = _twips(child.get(W + "after"))
                if child.get(W + "beforeAutospacing") is not None:
                    d["auto_before"] = child.get(W + "beforeAutospacing") not in _FALSE
                if child.get(W + "afterAutospacing") is not None:
                    d["auto_after"] = child.get(W + "afterAutospacing") not in _FALSE
                if child.get(W + "line") is not None:
                    d["line"] = _int(child.get(W + "line"), 240)
                    d["line_rule"] = child.get(W + "lineRule") or "auto"
            elif name in _PARA_FLAGS:
                d[name] = _on(child)
            elif name == "numPr":
                num, lvl = child.find(W + "numId"), child.find(W + "ilvl")
                if num is not None:
                    d["num_id"] = num.get(W + "val")
                if lvl is not None:
                    d["ilvl"] = _int(lvl.get(W + "val"))
            elif name == "tabs":
                stops = []
                for tab in child:
                    stops.append((_twips(tab.get(W + "pos")), tab.get(W + "val") or "left", tab.get(W + "leader") or "none"))
                d["tabs"] = tuple(stops)
            elif name == "pBdr":
                d["borders"] = _borders(child)
            elif name == "shd":
                d["shd"] = _fill(child)
            elif name == "framePr":
                d["frame"] = {k[NW:]: v for k, v in child.attrib.items() if k.startswith(W)} or {"wrap": "auto"}
            elif name == "suppressLineNumbers":
                d["no_line_numbers"] = _on(child)
            elif name == "outlineLvl":
                d["outline"] = _int(child.get(W + "val"))
        return d

    @staticmethod
    def merge_pp(base: dict, over: dict) -> dict:
        out = {**base, **over}
        if "tabs" in base and "tabs" in over:
            out["tabs"] = base["tabs"] + over["tabs"]
        return out

    def read_styles(self, root) -> None:
        defaults = root.find(W + "docDefaults")
        if defaults is not None:
            rp = defaults.find(f"{W}rPrDefault/{W}rPr")
            pp = defaults.find(f"{W}pPrDefault/{W}pPr")
            self.defaults_rp = self.rpr(rp)
            if rp is not None and rp.find(W + "lang") is not None:
                self.default_language = rp.find(W + "lang").get(W + "val") or "en"
            self.defaults_pp = self.ppr(pp)
        for style in root.iter(W + "style"):
            sid = style.get(W + "styleId")
            if sid is None:
                continue
            based = style.find(W + "basedOn")
            name = style.find(W + "name")
            if name is not None and name.get(W + "val"):
                self.doc.style_names[sid] = name.get(W + "val")
            entry = {
                "type": style.get(W + "type") or "paragraph",
                "based": based.get(W + "val") if based is not None else None,
                "pp": self.ppr(style.find(W + "pPr")),
                "rp": self.rpr(style.find(W + "rPr")),
                "lang": lang.get(W + "val") if (lang := style.find(f"{W}rPr/{W}lang")) is not None else None,
            }
            if entry["type"] == "table":
                tbl = style.find(W + "tblPr")
                entry["tbl"] = self.tblpr(tbl) if tbl is not None else {}
                entry["when"] = {"wholeTable": self.part_look(style, False)} if style.find(W + "tcPr") is not None else {}
                for part in style.findall(W + "tblStylePr")[:32]:
                    name = part.get(W + "type")
                    if name in _PARTS:
                        entry["when"][name] = self.merge_look(entry["when"].get(name), self.part_look(part, True))
            self.styles[sid] = entry
            if style.get(W + "default") in ("1", "true", "on"):
                if entry["type"] == "paragraph":
                    self.default_para = sid
                elif entry["type"] == "table":
                    self.default_table = sid

    def part_look(self, el, text: bool) -> dict:
        """What a table style says of its cells, or of one part of them."""
        cell: dict = {}
        for child in el.find(W + "tcPr") if el.find(W + "tcPr") is not None else ():
            name = child.tag[NW:] if child.tag.startswith(W) else ""
            if name == "tcBorders":
                cell["borders"] = _borders(child)
            elif name == "shd":
                cell["fill"] = _fill(child)
            elif name == "vAlign":
                cell["valign"] = child.get(W + "val") or "top"
            elif name == "tcMar":
                cell["margins"] = _margins(child)
        lines = el.find(f"{W}tblPr/{W}tblBorders") if text else None
        if lines is not None:
            cell["borders"] = {**_borders(lines), **cell.get("borders", {})}
        return {"cell": cell, "pp": self.ppr(el.find(W + "pPr")) if text else {}, "rp": self.rpr(el.find(W + "rPr")) if text else {}}

    def merge_look(self, base: dict | None, over: dict) -> dict:
        if base is None:
            return over
        return {"cell": _over(base["cell"], over["cell"]), "pp": self.merge_pp(base["pp"], over["pp"]), "rp": {**base["rp"], **over["rp"]}}

    def table_text(self, style_id: str, parts: tuple, when: dict) -> dict | None:
        """The paragraph and run properties a cell's text starts from: the table style's, those of the parts it is in over them.
        The same dictionary each time, as other caches go by it."""
        key = ("tbl", style_id, *parts)
        if key not in self._chains:
            pp, rp = self.chain(style_id)
            for name in parts:
                pp, rp = self.merge_pp(pp, when[name]["pp"]), {**rp, **when[name]["rp"]}
            self._chains[key] = {"pp": pp, "rp": rp} if pp or rp else None
        return self._chains[key]

    def language(self, sid: str | None) -> str:
        """The language a paragraph style is written in."""
        for _ in range(64):
            style = self.styles.get(sid)
            if style is None:
                break
            if style["lang"]:
                return style["lang"]
            sid = style["based"]
        return self.default_language

    def chain(self, sid: str | None) -> tuple[dict, dict]:
        """The paragraph and run properties of a style with everything it is based on, without the
        document defaults."""
        found = self._chains.get(sid)
        if found is not None:
            return found
        pp: dict = {}
        rp: dict = {}
        seen = []
        while sid in self.styles and sid not in seen and len(seen) < 64:
            seen.append(sid)
            sid = self.styles[sid]["based"]
        for name in reversed(seen):
            pp = self.merge_pp(pp, self.styles[name]["pp"])
            rp = {**rp, **self.styles[name]["rp"]}
        self._chains[seen[0] if seen else sid] = (pp, rp)
        return pp, rp

    def numbered_own(self, sid: str | None) -> dict:
        """The paragraph properties of the style that brings the numbering and of the styles
        between it and `sid`, without what that style is based on."""
        seen = []
        while sid in self.styles and sid not in seen and len(seen) < 64:
            seen.append(sid)
            own = self.styles[sid]["pp"]
            if "num_id" in own or "ilvl" in own:
                break
            sid = self.styles[sid]["based"]
        pp: dict = {}
        for name in reversed(seen):
            pp = self.merge_pp(pp, self.styles[name]["pp"])
        return pp

    def table_chain(self, sid: str | None) -> dict:
        out: dict = {}
        seen = []
        while sid in self.styles and sid not in seen and len(seen) < 64:
            seen.append(sid)
            sid = self.styles[sid]["based"]
        for name in reversed(seen):
            for key, value in self.styles[name].get("tbl", {}).items():
                out[key] = {**out.get(key, {}), **value} if isinstance(value, dict) else value
            for part, look in self.styles[name].get("when", {}).items():
                out.setdefault("when", {})[part] = self.merge_look(out.get("when", {}).get(part), look)
        return out

    def run_props(self, base: dict, direct: dict) -> dict:
        """Run properties: the paragraph's, then the character style's, then the run's own."""
        if not direct:
            return base
        key = (id(base), tuple(sorted(direct.items(), key=lambda kv: kv[0])))
        found = self._run_cache.get(key)
        if found is None:
            style = direct.get("rStyle")
            found = {**base, **self.chain(style)[1], **direct} if style else {**base, **direct}
            self._run_cache[key] = found
        return found

    # --- numbering ---------------------------------------------------------------------------------

    def level(self, el) -> dict:
        fmt, text, start = el.find(W + "numFmt"), el.find(W + "lvlText"), el.find(W + "start")
        suff, jc = el.find(W + "suff"), el.find(W + "lvlJc")
        return {
            "fmt": fmt.get(W + "val") if fmt is not None else "decimal",
            "text": (text.get(W + "val") or "") if text is not None else "",
            "start": _int(start.get(W + "val"), 1) if start is not None else 1,
            "suff": suff.get(W + "val") if suff is not None else "tab",
            "jc": jc.get(W + "val") if jc is not None else "left",
            "pp": self.ppr(el.find(W + "pPr")),
            "rp": self.rpr(el.find(W + "rPr")),
            "legal": el.find(W + "isLgl") is not None,
        }

    def read_numbering(self, root) -> None:
        for abstract in root.iter(W + "abstractNum"):
            levels = {}
            for lvl in abstract.findall(W + "lvl"):
                levels[_int(lvl.get(W + "ilvl"))] = self.level(lvl)
            link = abstract.find(W + "numStyleLink")
            self.abstracts[abstract.get(W + "abstractNumId")] = {
                "levels": levels, "link": link.get(W + "val") if link is not None else None}
        for num in root.iter(W + "num"):
            ref = num.find(W + "abstractNumId")
            if ref is None:
                continue
            overrides, starts = {}, {}
            for over in num.findall(W + "lvlOverride"):
                ilvl = _int(over.get(W + "ilvl"))
                if over.find(W + "lvl") is not None:
                    overrides[ilvl] = self.level(over.find(W + "lvl"))
                if over.find(W + "startOverride") is not None:
                    starts[ilvl] = _int(over.find(W + "startOverride").get(W + "val"), 1)
                elif over.find(W + "lvl") is None:
                    starts[ilvl] = 0  # an override that says nothing: Word starts that level at 0
            self.nums[num.get(W + "numId")] = {"abstract": ref.get(W + "val"), "levels": overrides, "starts": starts}

    def numbering(self, num_id: str | None, ilvl: int) -> tuple[dict, str] | None:
        """The level definition for a numbered paragraph and its label text, counting it."""
        num = self.nums.get(num_id) if num_id not in (None, "0") else None
        if num is None:
            return None
        abstract_id = num["abstract"]
        abstract = self.abstracts.get(abstract_id)
        if abstract is not None and not abstract["levels"] and abstract["link"]:
            # The list is defined by a numbering style: follow it to the list it names.
            linked = self.styles.get(abstract["link"], {}).get("pp", {}).get("num_id")
            if linked in self.nums:
                abstract_id = self.nums[linked]["abstract"]
                abstract = self.abstracts.get(abstract_id)
        if abstract is None:
            return None
        ilvl = min(max(ilvl, 0), 8)
        levels = {**abstract["levels"], **num["levels"]}
        lvl = levels.get(ilvl)
        if lvl is None:
            return None
        # Lists (w:num) that share a definition count together; a start override applies once.
        counters = self.counters.setdefault(abstract_id, [None] * 9)
        for deeper in range(ilvl + 1, 9):
            counters[deeper] = None
        if ilvl in num["starts"] and (num_id, ilvl) not in self.started:
            self.started.add((num_id, ilvl))
            counters[ilvl] = num["starts"][ilvl]
        elif counters[ilvl] is None:
            counters[ilvl] = lvl["start"]
        else:
            counters[ilvl] += 1
        for k in range(ilvl):  # a level above that no paragraph has used has begun with this one (Word and LibreOffice)
            if counters[k] is None and k in levels:
                counters[k] = num["starts"].get(k, levels[k]["start"])
        text = lvl["text"]
        if lvl["fmt"] == "bullet":
            self.counted = None
            return lvl, text
        known = self.known_levels.get(num_id)
        if known is None:
            known = self.known_levels[num_id] = {
                k: Level(v["fmt"], v["text"], num["starts"].get(k, v["start"]), v["legal"]) for k, v in levels.items()}
        self.counted = Counted(abstract_id, ilvl, known, tuple(counters))
        for k in range(9):
            mark = f"%{k + 1}"
            if mark in text:
                other = levels.get(k, lvl)
                value = counters[k] if counters[k] is not None else other["start"]
                fmt = "decimal" if lvl["legal"] and k != ilvl else other["fmt"]
                if fmt in IN_WORDS:
                    known = self.label_language.lower().startswith("en")
                else:
                    known = fmt in FORMATS or fmt in counting.FORMATS
                if not known:
                    self.doc.unsupported[f"numbering format {fmt}"] += 1
                    fmt = "decimal"
                text = text.replace(mark, format_number(value, fmt))
        return lvl, text

    # --- sections ----------------------------------------------------------------------------------

    def section(self, el) -> Section:
        s = Section()
        s.note_format, s.note_start, s.note_restart = self.note_rules["footnotePr"]
        refs = {}
        for child in el:
            name = child.tag[NW:] if child.tag.startswith(W) else ""
            if name == "pgSz":
                s.page_width = min(max(_twips(child.get(W + "w"), 612.0), 72.0), 14400.0)
                s.page_height = min(max(_twips(child.get(W + "h"), 792.0), 72.0), 14400.0)
            elif name == "pgMar":
                s.top = _twips(child.get(W + "top"), 72.0)
                s.bottom = _twips(child.get(W + "bottom"), 72.0)
                s.left = _twips(child.get(W + "left"), 72.0)
                s.right = _twips(child.get(W + "right"), 72.0)
                s.header = _twips(child.get(W + "header"), 36.0)
                s.footer = _twips(child.get(W + "footer"), 36.0)
                s.gutter = _twips(child.get(W + "gutter"), 0.0)
            elif name == "cols":
                s.columns = max(1, min(_int(child.get(W + "num"), 1), 12))
                s.column_space = _twips(child.get(W + "space"), 36.0)
                own = child.findall(W + "col")
                if s.columns == 1 and len(own) > 1:
                    s.columns = len(own)
                if child.get(W + "equalWidth") in ("0", "false", "off") and len(own) == s.columns > 1:
                    # 17.6.3: columns of their own widths, each with the space after it
                    s.column_widths = tuple((_twips(c.get(W + "w")), _twips(c.get(W + "space"), 0.0)) for c in own)
            elif name == "type":
                s.kind = child.get(W + "val") or "nextPage"
            elif name == "titlePg":
                s.title_page = _on(child)
            elif name == "pgNumType":
                if child.get(W + "start") is not None:
                    s.page_start = _int(child.get(W + "start"), 1)
                s.page_format = child.get(W + "fmt") or "decimal"
            elif name == "footnotePr":
                s.note_format, s.note_start, s.note_restart = _note_rule(child, self.note_rules[name])
            elif name == "docGrid":
                if child.get(W + "type") in ("lines", "linesAndChars", "snapToChars"):
                    s.grid_pitch = _twips(child.get(W + "linePitch"))
            elif name in ("headerReference", "footerReference"):
                refs[(name[:6], child.get(W + "type") or "default")] = child.get(R + "id")
            elif name == "lnNumType":
                s.line_numbers = (max(_int(child.get(W + "countBy"), 1), 1), _twips(child.get(W + "distance"), 18.0) or 18.0,
                                  child.get(W + "restart") or "newPage")
            elif name in ("pgBorders", "textDirection", "vAlign"):
                self.doc.unsupported["section: " + name] += 1
        if s.left + s.right + s.gutter > s.page_width - 36 or abs(s.top) + abs(s.bottom) > s.page_height - 36:
            s.left = s.right = s.top = s.bottom = 72.0
            s.gutter = 0.0
        s.left += s.gutter
        for (kind, which), rid in refs.items():
            target = self.rels.get(rid)
            if target is None or not self.pkg.has(target[1]):
                continue
            blocks = self.part_blocks(target[1])
            (s.headers if kind == "header" else s.footers)[which] = blocks
        return s

    @staticmethod
    def inherit(section: Section, previous: Section | None) -> None:
        if previous is None:
            return
        for which in ("default", "first", "even"):
            section.headers.setdefault(which, previous.headers.get(which))
            section.footers.setdefault(which, previous.footers.get(which))

    def part_blocks(self, part: str) -> list:
        """The blocks of a header or footer part, read with that part's relationships."""
        saved, saved_fields, saved_ext = self.rels, self.fields, self.ext
        self.rels, self.fields, self.ext = self.pkg.rels(part), [], self.pkg.hyperlinks(part)
        try:
            return self.blocks(self.pkg.xml(part), None, 0)
        finally:
            self.rels, self.fields, self.ext = saved, saved_fields, saved_ext

    def read_endnotes(self, part: str) -> None:
        """The endnotes, in the order the text refers to them; each note's own mark (w:endnoteRef) shows its
        number."""
        saved, saved_fields, saved_ext = self.rels, self.fields, self.ext
        self.rels, self.fields, self.ext = self.pkg.rels(part), [], self.pkg.hyperlinks(part)
        try:
            notes = {}
            for note in self.pkg.xml(part).iter(W + "endnote"):
                if note.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                notes[note.get(W + "id")] = note
            for nid in self.endnote_order:
                if nid in notes:
                    self.footnote_label = self.endnote_labels.get(nid, "")
                    self.doc.endnotes.append(self.blocks(notes[nid], None, 0))
                    self.doc.endnote_ids.append(nid)
        finally:
            self.rels, self.fields, self.ext = saved, saved_fields, saved_ext

    def read_footnotes(self, part: str) -> None:
        saved, saved_fields, saved_ext = self.rels, self.fields, self.ext
        self.rels, self.fields, self.ext = self.pkg.rels(part), [], self.pkg.hyperlinks(part)
        try:
            for note in self.pkg.xml(part).iter(W + "footnote"):
                if note.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
                    if note.get(W + "type") == "separator":
                        ruled = [k for k, el in enumerate(note) if el.find(".//" + W + "separator") is not None]
                        self.doc.footnote_separator = (self.blocks(note, None, 0), ruled[0] if ruled else None)
                    continue
                self.footnote_label = self.footnote_labels.get(note.get(W + "id"), "")
                self.doc.footnotes[note.get(W + "id")] = self.blocks(note, None, 0)
        finally:
            self.rels, self.fields, self.ext = saved, saved_fields, saved_ext

    # --- blocks ------------------------------------------------------------------------------------

    def blocks(self, parent, table_style: dict | None, depth: int) -> list:
        out: list = []
        tables: list = []  # floating tables waiting for the paragraph they are anchored to
        for el in parent:
            tag = el.tag
            if tag == W + "p":
                para = self.paragraph(el, table_style)
                if tables and "frame" not in para.pp:
                    for fl in tables:
                        para.items.insert(0, Inline("anchor", "", para.mark_rp, fl))
                    tables = []
                out.append(para)
            elif tag == W + "tbl":
                if depth >= MAX_TABLE_DEPTH:
                    self.doc.unsupported["tables nested too deeply"] += 1
                    continue
                table = self.table(el, depth)
                if table.rows:
                    placed = self.floating_table(table) if table.floating and depth == 0 and self.float_tables else None
                    if placed is not None:
                        tables.append(placed)
                    else:
                        if table.floating:
                            self.doc.unsupported["floating table (laid out in the flow)"] += 1
                        out.append(table)
            elif tag == W + "bookmarkStart":
                self.bookmark(el, self.early_anchors)
            elif tag in (W + "sdt", W + "customXml", W + "smartTag", W + "ins", W + "moveTo"):
                inner = el.find(W + "sdtContent") if tag == W + "sdt" else el
                if inner is not None:
                    out.extend(self.blocks(inner, table_style, depth))
            elif tag == MC + "AlternateContent":
                choice = el.find(MC + "Choice")
                if choice is None:
                    choice = el.find(MC + "Fallback")
                if choice is not None:
                    out.extend(self.blocks(choice, table_style, depth))
            elif tag == W + "altChunk":
                self.doc.unsupported["embedded document (altChunk)"] += 1
            elif tag.startswith(M):  # an equation between paragraphs is one
                around = ElementTree.Element(W + "p")
                around.append(el)
                out.append(self.paragraph(around, table_style))
            self.blocks_read += 1
            if self.blocks_read > MAX_BLOCKS:
                raise OfficeportError("The document has too many paragraphs")
        if tables:
            out.append(Paragraph({}, [Inline("anchor", "", {}, fl) for fl in tables], {}))
        return out

    @staticmethod
    def floating_table(table: Table) -> Floating | None:
        """A table placed against the page or the margin (17.4.57 tblpPr) as an object out of the flow that text
        keeps clear of above and below; None for one placed against the text, which stays in the flow (Word moves
        it with its paragraph, and a long one breaks across pages there)."""
        pos = table.floating
        v_rel = pos.get("vertAnchor", "margin")
        if v_rel not in ("page", "margin"):
            return None
        h_rel = {"page": "page", "margin": "margin"}.get(pos.get("horzAnchor", "text"), "column")
        h_align = pos.get("tblpXSpec") if pos.get("tblpXSpec") in ("left", "center", "right", "inside", "outside") else None
        v_align = pos.get("tblpYSpec") if pos.get("tblpYSpec") in ("top", "center", "bottom", "inside", "outside") else None
        width = sum(table.grid)
        if width <= 0:
            return None
        table.indent, table.align = 0.0, "left"
        return Floating(width, 0.0, "table", h_rel, _twips(pos.get("tblpX")), h_align, v_rel, _twips(pos.get("tblpY")),
                        v_align, wrap="square", apart=(_twips(pos.get("leftFromText")), _twips(pos.get("rightFromText"))),
                        dist=(_twips(pos.get("topFromText")), _twips(pos.get("bottomFromText"))), blocks=[table],
                        insets=(0.0, 0.0, 0.0, 0.0))

    def paragraph_props(self, direct: dict, table_style: dict | None) -> tuple[dict, dict, dict | None, str]:
        """(paragraph properties, base run properties, list level, label text) for a paragraph."""
        style_id = direct.get("pStyle") or self.default_para
        tbl_key = id(table_style) if table_style else 0
        cached = self._para_cache.get((style_id, tbl_key))
        if cached is None:
            spp, srp = self.chain(style_id)
            base_pp = self.merge_pp(self.defaults_pp, table_style.get("pp", {})) if table_style else self.defaults_pp
            base_rp = {**self.defaults_rp, **table_style.get("rp", {})} if table_style else self.defaults_rp
            cached = (self.merge_pp(base_pp, spp), {**base_rp, **srp}, spp)
            self._para_cache[(style_id, tbl_key)] = cached
        style_pp, rp, _own = cached
        pp = self.merge_pp(style_pp, direct)
        if style_id == self.default_para:  # named or not, it is the same style
            pp.pop("pStyle", None)
        lvl, label = None, ""
        if pp.get("num_id") not in (None, "0"):
            self.label_language = self.language(style_id)
            found = self.numbering(pp.get("num_id"), pp.get("ilvl", 0))
            if found is not None:
                lvl, label = found
                # The level's indents and tabs sit under the paragraph's own; under the style's
                # too when the style itself brings the numbering.
                if "num_id" in direct:
                    pp = self.merge_pp(self.merge_pp(style_pp, lvl["pp"]), direct)
                else:
                    # The numbering comes with a style: the level's indents replace what that style
                    # inherits, and give way to what that style and the styles based on it say.
                    own = self.numbered_own(style_id)
                    under = {k: v for k, v in lvl["pp"].items() if k not in own or k == "tabs"}
                    pp = self.merge_pp(self.merge_pp(style_pp, under), direct)
                # A style's stop for list labels ("num", from old versions) counts only for a list whose level has such a
                # stop too. In one of Word's PDFs 30 paragraphs with it stand at 22.7 pt and 37 without it go on to 28.3.
                if any(t[1] == "num" for t in pp.get("tabs", ())) and not any(t[1] == "num" for t in lvl["pp"].get("tabs", ())):
                    own_tabs = direct.get("tabs", ())
                    pp = {**pp, "tabs": tuple(t for t in pp["tabs"] if t[1] != "num" or t in own_tabs)}
        return pp, rp, lvl, label

    def paragraph(self, el, table_style: dict | None) -> Paragraph:
        ppr_el = el.find(W + "pPr")
        direct = self.ppr(ppr_el)
        pp, base_rp, lvl, label = self.paragraph_props(direct, table_style)
        mark_rp = self.run_props(base_rp, self.rpr(ppr_el.find(W + "rPr")) if ppr_el is not None else {})
        if lvl is not None:
            pp = {**pp, "list_fmt": lvl["fmt"]}  # what the label counts in ("bullet", "decimal", ...), for writers of markup
        para = Paragraph(pp, [], mark_rp, style_rp=base_rp)
        if lvl is not None:
            para.in_list = pp.get("num_id")
            label_rp = self.run_props(mark_rp, {k: v for k, v in lvl["rp"].items()}) if lvl["rp"] else mark_rp
            if label_rp.get("u") and not lvl["rp"].get("u"):
                label_rp = {**label_rp, "u": False}
            para.label = Inline("t", label, label_rp, (lvl["suff"], lvl["jc"]))
            para.counted = self.counted
        if ppr_el is not None:
            sect = ppr_el.find(W + "sectPr")
            if sect is not None:
                para.section = self.section(sect)
        para.anchors += self.early_anchors
        self.early_anchors = []
        saved, self.anchors = self.anchors, para.anchors
        try:
            self.inlines(el, para.items, base_rp)
        finally:
            self.anchors = saved
        if any(i.kind == "math" for i in para.items):
            from .maths import settle

            settle(para.items)
        if para.section is not None:
            self.section_at += 1
        return para

    @staticmethod
    def bookmark(el, into: list) -> None:
        name = el.get(W + "name")
        if name and len(into) < 1000 and not name.startswith("_GoBack"):
            into.append(name)

    def hidden(self) -> bool:
        """Inside a field's instructions, or inside the stored result of a field we compute."""
        return any(f["state"] == "instr" or f.get("skip") for f in self.fields)

    def add_text(self, out: list, text: str, rp: dict) -> None:
        if not text or self.hidden() or rp.get("vanish"):
            return
        if out and out[-1].kind == "t" and out[-1].data is None and out[-1].rp is rp and out[-1].link == self.link():
            out[-1].text += text
        else:
            out.append(Inline("t", text, rp))

    def counted_note(self, kind: str) -> str:
        """The number a note's reference shows."""
        at = min(self.section_at, len(self.section_rules) - 1)
        return self.note_numbers.next(kind, at, self.section_rules[at][kind] if self.section_rules else self.note_rules[kind])

    def field_kind(self, instr: str) -> str:
        words = instr.split()
        return words[0].upper() if words else ""

    def hyperlink_target(self, el) -> str | None:
        """Where a w:hyperlink goes: its address (with the bookmark after it), or the bookmark in this document."""
        target = self.ext.get(el.get(R + "id") or "")
        anchor = el.get(W + "anchor")
        if target is not None:
            return target + ("#" + anchor if anchor else "")
        return "#" + anchor if anchor else None

    def link(self) -> str | None:
        """The hyperlink around the text being read: a HYPERLINK or cross-reference field's result, or a w:hyperlink."""
        for f in reversed(self.fields):
            if f.get("link") and f["state"] == "result":
                return f["link"]
        return self.elem_link

    def inlines(self, parent, out: list, base_rp: dict) -> None:
        for el in parent:
            tag = el.tag
            if tag == W + "r":
                self.run(el, out, base_rp)
            elif tag == W + "hyperlink":
                saved, self.elem_link = self.elem_link, self.hyperlink_target(el) or self.elem_link
                try:
                    self.inlines(el, out, base_rp)
                finally:
                    self.elem_link = saved
            elif tag == W + "bookmarkStart":
                if self.anchors is not None:
                    self.bookmark(el, self.anchors)
            elif tag in (W + "smartTag", W + "ins", W + "moveTo", W + "customXml", W + "dir", W + "bdo"):
                self.inlines(el, out, base_rp)
            elif tag == W + "sdt":
                inner = el.find(W + "sdtContent")
                if inner is not None:
                    self.inlines(inner, out, base_rp)
            elif tag == W + "fldSimple":
                kind = self.field_kind(el.get(W + "instr") or "")
                if kind in ("PAGE", "NUMPAGES", "SECTIONPAGES"):
                    first = el.find(W + "r")
                    rp = self.run_props(base_rp, self.rpr(first.find(W + "rPr"))) if first is not None else base_rp
                    if not self.hidden():
                        out.append(Inline("page" if kind == "PAGE" else "pages", "1", rp, field_format(el.get(W + "instr") or "")))
                elif kind in ("HYPERLINK", "REF", "PAGEREF", "NOTEREF"):
                    saved, self.elem_link = self.elem_link, field_link(el.get(W + "instr") or "") or self.elem_link
                    try:
                        self.inlines(el, out, base_rp)
                    finally:
                        self.elem_link = saved
                else:
                    self.inlines(el, out, base_rp)
            elif tag == MC + "AlternateContent":
                choice = el.find(MC + "Choice")
                if choice is None:
                    choice = el.find(MC + "Fallback")
                if choice is not None:
                    self.inlines(choice, out, base_rp)
            elif tag.startswith(M):
                self.maths(el, out, base_rp)

    def maths(self, el, out: list, base_rp: dict) -> None:
        """An equation (22.1): in the line of text (m:oMath), or one or more on lines of their own (m:oMathPara)."""
        from . import maths

        rp = self.run_props(base_rp, self.rpr(next(el.iter(W + "rPr"), None)))
        if self.hidden() or rp.get("vanish"):
            return
        if el.tag in (M + "oMathPara", M + "oMath"):
            out += maths.of(el, rp, self.equations_stand)
        else:  # a part of one that stands alone
            row = maths.read_omml([el])
            out += [maths.inline(row, rp)] * bool(row)

    def run(self, el, out: list, base_rp: dict) -> None:
        start = len(out)
        self.run_parts(el, out, base_rp)
        link = self.link()
        if link:
            for item in out[start:]:
                item.link = link

    def run_parts(self, el, out: list, base_rp: dict) -> None:
        rp = self.run_props(base_rp, self.rpr(el.find(W + "rPr")))
        marked = False
        for child in el:
            tag = child.tag
            if tag == W + "t":
                if not marked:
                    self.add_text(out, child.text or "", rp)
            elif tag == W + "fldChar":
                kind = child.get(W + "fldCharType")
                if kind == "begin":
                    if len(self.fields) < 64:
                        self.fields.append({"instr": "", "state": "instr"})
                elif kind == "separate" and self.fields:
                    field = self.fields[-1]
                    field["state"] = "result"
                    name = self.field_kind(field["instr"])
                    field["link"] = field_link(field["instr"])
                    if name in ("PAGE", "NUMPAGES", "SECTIONPAGES"):
                        if not self.hidden():
                            out.append(Inline("page" if name == "PAGE" else "pages", "1", rp, field_format(field["instr"])))
                        field["skip"] = True
                    elif not name:
                        field["skip"] = True  # a field without instructions shows nothing in Word
                elif kind == "end" and self.fields:
                    field = self.fields.pop()
                    name = self.field_kind(field["instr"])
                    if field["state"] == "instr" and name in ("PAGE", "NUMPAGES", "SECTIONPAGES") and not self.hidden():
                        out.append(Inline("page" if name == "PAGE" else "pages", "1", rp, field_format(field["instr"])))
            elif tag == W + "instrText":
                if self.fields and self.fields[-1]["state"] == "instr" and len(self.fields[-1]["instr"]) < 4096:
                    self.fields[-1]["instr"] += child.text or ""
            elif self.hidden() or rp.get("vanish"):
                continue
            elif tag == W + "tab":
                out.append(Inline("tab", "\t", rp))
            elif tag in (W + "br", W + "cr"):
                kind = child.get(W + "type") if tag == W + "br" else None
                out.append(Inline("br", "\n", rp, kind if kind in ("page", "column") else "line"))
            elif tag == W + "noBreakHyphen":
                self.add_text(out, "‑", rp)
            elif tag == W + "sym":
                try:
                    code = int(child.get(W + "char") or "0", 16)
                except ValueError:
                    code = 0
                face = child.get(W + "font")
                sym_rp = self.run_props(rp, {"font_ascii": face, "font_hAnsi": face, "font_cs": face, "font_eastAsia": face,
                                             "symbol": True}) if face else rp
                if 0x20 <= code < 0x110000 and not 0xD800 <= code < 0xE000:
                    if marked and out and out[-1].kind == "fn":  # the note's own mark is this symbol
                        out[-1].text, out[-1].rp = chr(code), sym_rp
                        self.footnote_labels[out[-1].data] = chr(code)
                    else:
                        self.add_text(out, chr(code), sym_rp)
            elif tag == W + "drawing":
                self.drawing(child, out, rp)
            elif tag in (W + "pict", W + "object"):
                self.vml(child, out, rp)
            elif tag == W + "footnoteReference":
                if child.get(W + "customMarkFollows") not in (None, *_FALSE):  # the text after it is its mark, and it is not counted
                    label = "".join(t.text or "" for t in el.findall(W + "t")) or "*"
                    marked = True
                    self.doc.own_marks.add(child.get(W + "id"))
                else:
                    label = self.counted_note("footnotePr")
                self.footnote_labels[child.get(W + "id")] = label
                out.append(Inline("fn", label, rp, child.get(W + "id")))
            elif tag == W + "footnoteRef":
                self.add_text(out, self.footnote_label, rp)
            elif tag == W + "endnoteReference":
                label = self.counted_note("endnotePr")
                nid = child.get(W + "id") or ""
                if nid not in self.endnote_labels and len(self.endnote_order) < 10000:
                    self.endnote_order.append(nid)
                self.endnote_labels[nid] = label
                if label and not self.hidden() and not rp.get("vanish"):
                    out.append(Inline("t", label, rp, ("endnote", nid)))  # a piece of its own: it links to its note
            elif tag == W + "endnoteRef":
                self.add_text(out, self.footnote_label, rp)
            elif tag == W + "ptab":
                self.doc.unsupported["alignment tab (ptab)"] += 1
                out.append(Inline("tab", "\t", rp))
            elif tag == MC + "AlternateContent":
                choice = child.find(MC + "Choice")
                if choice is None:
                    choice = child.find(MC + "Fallback")
                if choice is not None:
                    for inner in choice:
                        if inner.tag == W + "drawing":
                            self.drawing(inner, out, rp)
                        elif inner.tag == W + "pict":
                            self.vml(inner, out, rp)

    def drawing(self, el, out: list, rp: dict) -> None:
        inline = el.find(WP + "inline")
        if inline is None:
            anchor = el.find(WP + "anchor")
            if anchor is not None:
                self.anchor(anchor, out, rp)
            return
        extent = inline.find(WP + "extent")
        try:
            width = float(extent.get("cx")) / 12700.0
            height = float(extent.get("cy")) / 12700.0
            effect = inline.find(WP + "effectExtent")
            if effect is not None:  # what the object's line and shadow add to its box
                width += (float(effect.get("l") or 0) + float(effect.get("r") or 0)) / 12700.0
                height += (float(effect.get("t") or 0) + float(effect.get("b") or 0)) / 12700.0
        except (AttributeError, TypeError, ValueError):
            return
        if not (0 <= width < 14400 and 0 <= height < 14400):
            return
        pad = [0.0] * 4
        if effect is not None:
            pad = [float(effect.get(k) or 0) / 12700.0 for k in ("l", "t", "r", "b")]
        f = self.graphic(inline, max(width - pad[0] - pad[2], 0.0), max(height - pad[1] - pad[3], 0.0))
        if f.kind == "picture" and f.chart is None:  # Word gives a plain picture no more room than its size
            width, height = f.width, f.height
        pic = Picture(width, height, f.part, f.kind, f.chart, self.alt_text(inline), f.parts)
        if f.kind == "box":
            self.doc.unsupported["inline chart, diagram or shape (drawn as a box)"] += 1
        elif f.kind == "textbox" or f.turn:
            f.h_off, f.v_off = pad[:2]
            pic.kind, pic.chart, pic.part = "group", [f], None
        elif f.kind == "group":
            for member in f.chart:
                member.h_off += pad[0]
                member.v_off += pad[1]
        elif isinstance(f.chart, shapes.Shape):
            if f.chart.flipped("flipH"):  # the room is given for the shape before it is flipped
                pad[0], pad[2] = pad[2], pad[0]
            if f.chart.flipped("flipV"):
                pad[1], pad[3] = pad[3], pad[1]
            f.chart.pad = tuple(pad)
        out.append(Inline("img", "￼", rp, pic))

    @staticmethod
    def alt_text(el) -> str:
        """The alternative text of a drawing (wp:docPr's description, else its title), cut to a sensible length."""
        props = el.find(WP + "docPr")
        return ((props.get("descr") or props.get("title") or "")[:1000]) if props is not None else ""

    def anchor(self, el, out: list, rp: dict) -> None:
        """A floating object (20.4.2.3): where it sits, how text avoids it, and what it is: a
        picture, a text box with its paragraphs, a straight line, or a shape that is not drawn."""

        def emu(value, default: float = 0.0) -> float:
            try:
                return float(value) / 12700.0
            except (TypeError, ValueError):
                return default

        extent = el.find(WP + "extent")
        if extent is None:
            return
        f = Floating(emu(extent.get("cx")), emu(extent.get("cy")))
        if not (0 <= f.width < 14400 and 0 <= f.height < 14400):
            return
        for axis, name in (("h", "positionH"), ("v", "positionV")):
            pos = el.find(WP + name)
            if pos is None:
                continue
            setattr(f, axis + "_rel", pos.get("relativeFrom") or ("column" if axis == "h" else "paragraph"))
            align, offset = pos.find(WP + "align"), pos.find(WP + "posOffset")
            if align is not None and align.text:
                setattr(f, axis + "_align", align.text.strip())
            elif offset is not None:
                value = emu(offset.text)
                setattr(f, axis + "_off", value if -14400 < value < 14400 else 0.0)
        for child in el:
            if child.tag.startswith(WP + "wrap"):
                name = child.tag[len(WP) + 4:]
                f.wrap = name[:1].lower() + name[1:]
                f.sides = {"left": "left", "right": "right", "largest": "largest"}.get(child.get("wrapText"), "both")
        f.behind = el.get("behindDoc") in ("1", "true") and f.wrap == "none"
        f.dist, f.apart = (emu(el.get("distT")), emu(el.get("distB"))), (emu(el.get("distL")), emu(el.get("distR")))
        found = self.graphic(el, f.width, f.height)
        if found.kind == "box":
            self.doc.unsupported["floating shape or chart (not drawn)"] += 1
        for name in ("kind", "part", "parts", "chart", "blocks", "more", "insets", "valign", "turn", "text_turn", "nowrap"):
            setattr(f, name, getattr(found, name))
        out.append(Inline("anchor", "", rp, f))

    # what a drawing holds

    def graphic(self, el, width: float, height: float) -> Floating:
        """The object an inline or anchored drawing holds, in a box of that size; kind "box" for one that isn't drawn."""
        data = el.find(f"{A}graphic/{A}graphicData")
        self.boxes_read = set()
        objects = [self.object(node, width, height, 0) for node in (data if data is not None else ())]
        objects = [f for f in objects if f is not None]
        f = objects[0] if len(objects) == 1 else Floating(width, height, "group", chart=objects) if objects else Floating(width, height)
        # text and pictures of objects that are not drawn: kept for the outputs that only hold what a document says
        for box in el.iter(W + "txbxContent"):
            if id(box) not in self.boxes_read:
                extra = Floating(width, height)
                self.box_text(box, extra)
                f.more += extra.blocks
        shown = set(held(f)[1])
        for blip in el.iter(A + "blip"):
            target = self.rels.get(blip.get(R + "embed") or "")
            if target is not None and target[1] not in shown:
                shown.add(target[1])
                f.parts.append(target[1])
        return f

    def look(self) -> shapes.Look:
        """The theme, colours and pictures the drawings of this part refer to."""
        found = self.looks.get(id(self.rels))
        if found is None or found.rels is not self.rels:
            from . import pptx

            theme = next(iter(self.looks.values())).theme if self.looks else pptx.Theme(self.theme_root)
            found = self.looks[id(self.rels)] = shapes.Look(theme, self.rels, self.color_map or None)
        return found

    def object(self, node, width: float, height: float, depth: int) -> Floating | None:
        """One object of a drawing: a picture, a shape with or without text, a chart, or a group or canvas of them."""
        f = Floating(width, height)
        self.group_objects += 1
        if self.group_objects > 20000:
            return None
        if node.tag == PIC + "pic":
            fill, props = node.find(PIC + "blipFill"), node.find(PIC + "spPr")
            blip = fill.find(A + "blip") if fill is not None else None
            target = self.rels.get(blip.get(R + "embed") or "") if blip is not None else None
            f.kind, f.part = "picture", target[1] if target else None
            f.turn = self.turned(props)
            if f.part and shapes.picture_is_plain(fill, props) is False:
                f.chart = shapes.picture(fill, props, self.look())
            return f
        if node.tag == WPS + "wsp":
            self.shape(node, f)
            return f
        if node.tag in (WPG + "wgp", WPG + "grpSp", WPC + "wpc"):
            f.kind, f.chart = "group", []
            f.turn = self.turned(node.find(WPG + "grpSpPr"))
            if depth < 8:
                self.group(node, f, depth)
            return f
        if node.tag == WPG + "graphicFrame" or node.tag == CHART + "chart":
            f.chart = self.chart(node)
            f.kind = "chart" if f.chart is not None else "box"
            return f
        return None

    @staticmethod
    def turned(props) -> float:
        xfrm = props.find(A + "xfrm") if props is not None else None
        return (_int(xfrm.get("rot")) / 60000.0) % 360 if xfrm is not None else 0.0

    def shape(self, sp, f: Floating) -> None:
        """A shape (wps:wsp): what it looks like, and its text laid out as a text box's."""
        props = sp.find(WPS + "spPr")
        f.chart = shapes.read(props, sp.find(WPS + "style"), self.look())
        f.turn = self.turned(props)
        geometry = props.find(A + "prstGeom") if props is not None else None
        f.kind = "line" if geometry is not None and geometry.get("prst") in ("line", "straightConnector1") else "shape"
        fill = props.find(A + "blipFill") if props is not None else None
        blip = fill.find(A + "blip") if fill is not None else None
        target = self.rels.get(blip.get(R + "embed") or "") if blip is not None else None
        if target:
            f.parts.append(target[1])
        box = sp.find(f"{WPS}txbx/{W}txbxContent")
        if box is None:
            return
        f.kind = "textbox"
        body = sp.find(WPS + "bodyPr")
        if body is not None:
            f.insets = tuple(_int(body.get(k), d) / 12700.0 for k, d in
                             (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720)))
            f.valign = {"ctr": "center", "b": "bottom"}.get(body.get("anchor"), "top")
            f.nowrap = body.get("wrap") == "none"
            way = body.get("vert") or "horz"
            f.text_turn = {"horz": 0, "vert": 90, "eaVert": 90, "vert270": 270}.get(way, -1)
            if f.text_turn < 0:
                f.text_turn = 0
                self.doc.unsupported["text box with stacked text (laid out in lines)"] += 1
        self.box_text(box, f)

    def box_text(self, box, f: Floating) -> None:
        self.boxes_read.add(id(box))
        if self.box_depth >= 3:
            return
        saved, self.fields = self.fields, []
        self.box_depth += 1
        try:
            f.blocks = self.blocks(box, None, MAX_TABLE_DEPTH - 3)
        finally:
            self.fields = saved
            self.box_depth -= 1

    def group(self, node, f: Floating, depth: int) -> None:
        """The objects of a group (wpg:wgp, wpg:grpSp) or a canvas (wpc:wpc), each placed in the group's box. A group in a
        group that is neither turned nor flipped gives its objects to the one it is in."""
        props = node.find(WPG + "grpSpPr")
        xfrm = props.find(A + "xfrm") if props is not None else None

        def pair(tag, one, two, default):
            el = xfrm.find(A + tag) if xfrm is not None else None
            return (_int(el.get(one)) / 12700.0, _int(el.get(two)) / 12700.0) if el is not None else default

        ox, oy = pair("chOff", "x", "y", (0.0, 0.0))
        cw, ch = pair("chExt", "cx", "cy", pair("ext", "cx", "cy", (f.width, f.height)))
        sx, sy = f.width / cw if cw else 1.0, f.height / ch if ch else 1.0
        flip_h, flip_v = (xfrm is not None and xfrm.get(k) in ("1", "true") for k in ("flipH", "flipV"))
        for child in node:
            if child.tag == MC + "AlternateContent":
                child = next((c for c in child.findall(MC + "Choice") for c in c), None)
                if child is None:
                    continue
            own = next((child.find(k) for k in (WPS + "spPr", PIC + "spPr", WPG + "grpSpPr") if child.find(k) is not None), None)
            at = own.find(A + "xfrm") if own is not None else child.find(WPG + "xfrm")
            off, ext = (at.find(A + "off"), at.find(A + "ext")) if at is not None else (None, None)
            if off is None or ext is None:
                continue
            w, h = _int(ext.get("cx")) / 12700.0 * sx, _int(ext.get("cy")) / 12700.0 * sy
            x, y = (_int(off.get("x")) / 12700.0 - ox) * sx, (_int(off.get("y")) / 12700.0 - oy) * sy
            if not (0 <= w < 14400 and 0 <= h < 14400 and -14400 < x < 14400 and -14400 < y < 14400):
                continue
            m = self.object(child, w, h, depth + 1)
            if m is None or m.kind == "box":
                self.doc.unsupported["object in a group of a kind not drawn"] += 1
                continue
            if m.kind == "group":
                m.turn = self.turned(own)
            if flip_h:
                x = f.width - x - w
            if flip_v:
                y = f.height - y - h
            if flip_h != flip_v:
                m.turn = -m.turn % 360
            if (flip_h or flip_v) and isinstance(m.chart, shapes.Shape):
                m.chart.flip(flip_h, flip_v)
            m.h_off, m.v_off = x, y
            if m.kind == "group" and not m.turn:
                for inner in m.chart:
                    inner.h_off += x
                    inner.v_off += y
                f.chart.extend(m.chart)
            else:
                f.chart.append(m)

    def chart(self, el):
        """The chart a drawing holds (its cached values), or None."""
        ref = next(el.iter(CHART + "chart"), None)
        if ref is None:
            return None
        target = self.rels.get(ref.get(R + "id") or "")
        if target is None or not self.pkg.has(target[1]) or self.charts_read >= MAX_CHARTS:
            self.doc.unsupported["chart without its part (not drawn)"] += 1
            return None
        self.charts_read += 1
        colors = self.look().colors
        with charts.themed(colors):
            found = charts.read(self.pkg.xml(target[1]), self.theme.get("minorHAnsi") or "")
        if found is None:
            self.doc.unsupported["chart of a kind not drawn"] += 1
            return None
        found.colors = colors
        if self.pkg.xml(target[1]).find(CHART + "userShapes") is not None:
            self.doc.unsupported["shapes drawn over a chart"] += 1
        for name in found.unsupported:
            self.doc.unsupported["chart: " + name] += 1
        return found

    def vml(self, el, out: list, rp: dict) -> None:
        """An older drawing (w:pict, w:object): in the line, or anchored at it."""
        from . import vml

        if self.drawings is None:
            self.drawings = vml.Drawings(self)
        self.boxes_read = set()
        found = self.drawings.read(el)
        f, style = found if found is not None else (Floating(0.0, 0.0), {})
        for box in el.iter(W + "txbxContent"):  # the text of what isn't drawn, for the outputs that only hold the text
            if id(box) not in self.boxes_read:
                extra = Floating(f.width, f.height)
                self.box_text(box, extra)
                f.more += extra.blocks
        if style.get("position") == "absolute" or (f.more and not f.width):
            vml.place(f, style, el)
            out.append(Inline("anchor", "", rp, f))
        elif 0 < f.width and 0 < f.height or f.kind == "line":
            out.append(in_line(f, rp))

    # --- tables ------------------------------------------------------------------------------------

    def tblpr(self, el) -> dict:
        d: dict = {}
        for child in el:
            name = child.tag[NW:] if child.tag.startswith(W) else ""
            if name == "tblStyle":
                d["style"] = child.get(W + "val")
            elif name == "tblInd" and child.get(W + "type") in (None, "dxa"):
                d["indent"] = _twips(child.get(W + "w"))
            elif name == "bidiVisual":
                d["rtl"] = _on(child)
            elif name == "jc":
                d["align"] = {"start": "left", "end": "right"}.get(child.get(W + "val"), child.get(W + "val"))
            elif name == "tblBorders":
                d["borders"] = _borders(child)
            elif name == "tblCellMar":
                d["margins"] = _margins(child)
            elif name == "tblpPr":
                d["floating"] = {k[NW:] if k.startswith(W) else k: v for k, v in child.attrib.items()}
            elif name in ("tblStyleRowBandSize", "tblStyleColBandSize"):
                d["row_band" if name == "tblStyleRowBandSize" else "column_band"] = min(max(_int(child.get(W + "val"), 1), 1), 1000)
            elif name == "tblLook":
                try:
                    bits = int(child.get(W + "val") or "0", 16)
                except ValueError:
                    bits = 0
                on = {k for k, bit in _LOOK.items() if (child.get(W + k) not in _FALSE if child.get(W + k) is not None else bits & bit)}
                d["look"] = frozenset(on | {band for band, no in (("hband", "noHBand"), ("vband", "noVBand")) if no not in on})
        return d

    def table(self, el, depth: int) -> Table:
        own = self.tblpr(el.find(W + "tblPr")) if el.find(W + "tblPr") is not None else {}
        style_id = own.get("style") or self.default_table
        style = self.table_chain(style_id)
        inherited = self.table_text(style_id, (), {}) if style_id in self.styles else None
        grid = [_twips(col.get(W + "w")) for col in el.findall(f"{W}tblGrid/{W}gridCol")][:256]
        table = Table([], grid, own.get("indent", style.get("indent", 0.0)), own.get("align", style.get("align", "left")),
                      {**style.get("borders", {}), **own.get("borders", {})},
                      {"left": 5.4, "right": 5.4, "top": 0.0, "bottom": 0.0, **style.get("margins", {}), **own.get("margins", {})})
        table.floating = own.get("floating")
        table.rtl = own.get("rtl", style.get("rtl", False))
        if table.rtl and table.align == "right":
            table.indent = table.margins["left"] if self.doc.compat < 15 else 0.0
        rows = list(_members(el, W + "tr"))
        looks = _Look(self, style_id, style, own, len(rows), max(len(grid), 1)) if style.get("when") else None
        for tr in rows:
            row = Row([])
            skip = 0
            trpr = tr.find(W + "trPr")
            if trpr is not None:
                for child in trpr:
                    name = child.tag[NW:] if child.tag.startswith(W) else ""
                    if name == "trHeight":
                        row.height = _twips(child.get(W + "val"))
                        row.exact = child.get(W + "hRule") == "exact"
                    elif name == "cantSplit":
                        row.cant_split = _on(child)
                    elif name == "tblHeader":
                        row.header = _on(child)
                    elif name == "gridBefore":
                        skip = _int(child.get(W + "val"))
            row.before = sum(grid[:skip])
            column = skip
            for tc in _members(tr, W + "tc"):
                cell = Cell([], 0.0)
                given: dict = {}  # what the cell says itself
                tcpr = tc.find(W + "tcPr")
                width = None
                if tcpr is not None:
                    for child in tcpr:
                        name = child.tag[NW:] if child.tag.startswith(W) else ""
                        if name == "tcW" and child.get(W + "type") in (None, "dxa"):
                            width = _twips(child.get(W + "w"))
                        elif name == "gridSpan":
                            cell.span = max(1, min(_int(child.get(W + "val"), 1), 256))
                        elif name == "vMerge":
                            cell.vmerge = "restart" if child.get(W + "val") == "restart" else "continue"
                        elif name == "tcBorders":
                            given["borders"] = _borders(child)
                        elif name == "shd":
                            given["fill"] = _fill(child)
                        elif name == "vAlign":
                            given["valign"] = child.get(W + "val") or "top"
                        elif name == "hideMark":
                            cell.hide_mark = _on(child)
                        elif name == "tcMar":
                            given["margins"] = _margins(child)
                        elif name == "textDirection":
                            cell.turn = {"btLr": 270, "tbRl": 90, "tbRlV": 90}.get(child.get(W + "val") or "", 0)
                from_grid = sum(grid[column:column + cell.span])
                cell.width = from_grid if from_grid > 0 else (width or 72.0)
                text = inherited
                if looks is not None:
                    look, text = looks.cell(len(table.rows), column, column + cell.span)
                    given = _over(look, given)
                cell.borders, cell.fill = given.get("borders", {}), given.get("fill")
                cell.valign, cell.margins = given.get("valign", "top"), given.get("margins", {})
                column += cell.span
                cell.blocks = self.blocks(tc, text, depth + 1)
                row.cells.append(cell)
            if row.cells:
                table.rows.append(row)
        return table


def read(path: str | Path) -> Document:
    """Reads a .docx file. Raises OfficeportError for files that are not Word documents or are damaged."""
    return Reader(path).read()
