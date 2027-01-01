"""Reading an OpenDocument text (.odt, .ott) into the document model.

Written from OASIS OpenDocument 1.3 (Part 3: the schema; chapters 5 text content, 6 paragraph elements, 9 tables,
10 graphic content, 16 styles, 17 and 20 formatting properties). Styles are resolved here: the default style of a
family, the common style and what it is based on (style:parent-style-name), then the automatic style a paragraph or
span names, so the layout sees one dictionary of properties per paragraph and per run, with the same keys the
Word reader gives (docx.py). Pages come from the master page a paragraph names and its page layout.
"""

from __future__ import annotations

import os
import re
from pathlib import Path

from . import counting, textframes
from .errors import OfficeportError
from .model import Cell, Document, Floating, Inline, Paragraph, Picture, Row, Section, Table, wide_marks
from .numbering import Counted, Level, format_number
from .package import Package
from .shapes import Shape, Words, around

OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
STYLE = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
FO = "{urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0}"
SVG = "{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}"
XLINK = "{http://www.w3.org/1999/xlink}"
CONFIG = "{urn:oasis:names:tc:opendocument:xmlns:config:1.0}"
MIMES = ("application/vnd.oasis.opendocument.text", "application/vnd.oasis.opendocument.text-template")
MAX_BLOCKS = 400_000
MAX_DEPTH = 12
_UNITS = {"pt": 1.0, "in": 72.0, "cm": 72 / 2.54, "mm": 72 / 25.4, "pc": 12.0, "px": 0.75}
_LENGTH = re.compile(r"^\s*(-?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?)\s*(pt|in|cm|mm|pc|px)?\s*$")
_SPACES = re.compile(r"[ \t\r\n]+")
_FORMATS = {"1": "decimal", "a": "lowerLetter", "A": "upperLetter", "i": "lowerRoman", "I": "upperRoman", "": "none",
            **{said: fmt for fmt, said in counting.ODF.items()}}
_NOTE_RESTARTS = {"page": "eachPage", "chapter": "eachSect"}  # text:start-numbering-at


LOEXT = "{urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0}"


def text_way(g: dict) -> int:
    """How far a shape's text is turned (90 or 270 degrees clockwise, else 0), from its writing mode; LibreOffice names more of
    them than ODF does."""
    return {"tb-rl": 90, "tb": 90, "tb-rl90": 90, "tb-lr": 270, "bt-lr": 270}.get(g.get("loext:writing-mode") or g.get("style:writing-mode"), 0)


def length(value: str | None, default: float | None = None) -> float | None:
    """A length of OpenDocument (ODF 1.3 Part 3, 18.3.18) in points."""
    if not value:
        return default
    m = _LENGTH.match(value)
    if m is None:
        return default
    try:
        number = float(m.group(1))
    except ValueError:
        return default
    if not -1e6 < number < 1e6:
        return default
    # to whole twentieths of a point: inches written to four places (0.0028in for a 4-twip spacing) would otherwise
    # carry a rounding error into every glyph of text placed with character spacing
    return round(number * _UNITS.get(m.group(2) or "pt", 1.0) * 20) / 20


def percent(value: str | None) -> float | None:
    if value and value.strip().endswith("%"):
        try:
            return float(value.strip()[:-1])
        except ValueError:
            return None
    return None


def color(value: str | None) -> str | None:
    if value and len(value) == 7 and value[0] == "#":
        try:
            int(value[1:], 16)
        except ValueError:
            return None
        return value[1:].upper()
    return None


def border(value: str | None, padding: float = 0.0) -> tuple | None:
    """fo:border's "width style color" as (style, width in points, space in points, colour), or None."""
    if value is None:
        return None
    parts = value.split()
    if not parts or parts[0] in ("none", "hidden"):
        return ("none", 0.0, 0.0, None)
    width, style, col = 0.75, "single", None
    for part in parts:
        if length(part) is not None:
            width = length(part)
        elif color(part):
            col = color(part)
        elif part in ("none", "hidden"):
            return ("none", 0.0, 0.0, None)
        else:
            style = {"solid": "single", "dot-dash": "dotDash", "dot-dot-dash": "dotDotDash", "fine-dashed": "dashSmallGap",
                     "double-thin": "double", "groove": "threeDEngrave", "ridge": "threeDEmboss"}.get(part, part)
    if style == "double":  # the width of both lines and what is between them
        width /= 3
    return (style, min(max(width, 0.25), 12.0), padding, col)


class Reader:
    def __init__(self, path: str | Path):
        self.pkg = Package(path)
        self.doc = Document()
        self.doc.least_beside, self.doc.margin_objects = 14.0, True
        self.doc.add_spacing = True  # space after and space before add up unless the file says otherwise
        self.anchors: list = []  # where the bookmarks of the paragraph being read go
        self.link: str | None = None  # where the hyperlink around the text being read goes
        self.doc.compat = 15
        self.fonts: dict[str, str] = {}
        self.common: dict[tuple, dict] = {}  # (family, name) -> raw style
        self.auto: dict[tuple, dict] = {}  # the automatic styles of the part being read
        self.auto_content: dict[tuple, dict] = {}
        self.auto_styles: dict[tuple, dict] = {}
        self.defaults: dict[str, dict] = {}
        self.list_styles: dict[str, dict] = {}
        self.page_layouts: dict[str, dict] = {}
        self.masters: dict[str, dict] = {}
        self.resolved: dict = {}
        self.notes_config: dict[str, dict] = {}
        self.note_rule = ("decimal", 1, "continuous")  # the footnotes' numbers: format, first, where they begin again
        self.tabs_relative = False
        self.counters: dict = {}  # list chain -> counters by level
        self.counted: Counted | None = None  # how the last label was counted
        self.known_levels: dict = {}  # list style -> its levels, for that
        self.lists_by_id: dict[str, object] = {}
        self.last_chain: dict[str, object] = {}
        self.blocks_read = 0
        self.depth = 0
        self.sections: list = []  # (index of the first block, master page name, Section or None, page number start)
        self.note_number = {"footnote": 0, "endnote": 0}
        self.master_now: str | None = None  # the page style in use while the body is read
        self.roots: tuple = (None, None)  # styles.xml and content.xml, for the drawn objects' styles
        self.drawer_made = None

    # --- the parts ---------------------------------------------------------------------------------

    def read(self) -> Document:
        pkg = self.pkg
        try:
            if pkg.has("mimetype"):
                mime = pkg.read("mimetype").decode("ascii", "replace").strip()
                if mime not in MIMES:
                    raise OfficeportError("Not an OpenDocument text (its mimetype)")
            if not pkg.has("content.xml"):
                raise OfficeportError("Not an OpenDocument text (no content.xml)")
            if pkg.has("settings.xml"):
                self.read_settings(pkg.xml("settings.xml"))
            styles = pkg.xml("styles.xml") if pkg.has("styles.xml") else None
            content = pkg.xml("content.xml")
            self.roots = (styles, content)
            for root in (styles, content):
                if root is None:
                    continue
                for decls in root.iter(OFFICE + "font-face-decls"):
                    for face in decls:
                        family = (face.get(SVG + "font-family") or face.get(STYLE + "name") or "").strip("'\" ")
                        self.fonts[face.get(STYLE + "name") or ""] = family
                        self.font_kind(family, face.get(STYLE + "font-family-generic"))
            if styles is not None:
                self.read_styles(styles)
            for el in content.iter(OFFICE + "automatic-styles"):
                self.auto_content = self.style_table(el)
                for ls in el.iter(TEXT + "list-style"):
                    self.list_styles.setdefault(ls.get(STYLE + "name") or "", self.list_style(ls))
            body = content.find(f"{OFFICE}body/{OFFICE}text")
            if body is None:
                raise OfficeportError("Not an OpenDocument text (no text body)")
            self.auto = self.auto_content
            self.resolved = {}
            self.doc.blocks = self.blocks(body, 0)
            self.make_sections()
            return self.doc
        except (KeyError, IndexError, AttributeError, TypeError, ValueError, RecursionError, MemoryError, OverflowError) as e:
            if os.environ.get("OFFICEPORT_DEBUG"):
                raise
            raise OfficeportError(f"The document is damaged ({type(e).__name__})") from None
        finally:
            pkg.close()

    def read_settings(self, root) -> None:
        for item in root.iter(CONFIG + "config-item"):
            if item.get(CONFIG + "name") == "AddParaTableSpacing":  # "false" is Word's rule: the larger one counts
                self.doc.add_spacing = (item.text or "").strip() != "false"
            elif item.get(CONFIG + "name") == "TabsRelativeToIndent":
                self.tabs_relative = (item.text or "").strip() == "true"
            elif item.get(CONFIG + "name") == "JustifyLinesWithShrinking" and (item.text or "").strip() == "false":
                self.doc.compat = 14  # laid out as Word did before 2013

    def style_table(self, parent) -> dict:
        out = {}
        for el in parent:
            if el.tag == STYLE + "style":
                out[(el.get(STYLE + "family") or "", el.get(STYLE + "name") or "")] = self.raw_style(el)
        return out

    def read_styles(self, root) -> None:
        office = root.find(OFFICE + "styles")
        if office is not None:
            self.common = self.style_table(office)
            for el in office:
                if el.tag == STYLE + "default-style":
                    self.defaults[el.get(STYLE + "family") or ""] = self.raw_style(el)
                elif el.tag == TEXT + "list-style":
                    self.list_styles[el.get(STYLE + "name") or ""] = self.list_style(el)
                elif el.tag == TEXT + "outline-style":
                    self.list_styles["\x00outline"] = self.list_style(el)
                    self.list_styles.setdefault(el.get(STYLE + "name") or "Outline", self.list_styles["\x00outline"])
                elif el.tag == TEXT + "notes-configuration":
                    said = {k.split("}")[-1]: v for k, v in el.attrib.items()}
                    self.notes_config[said.get("note-class") or "footnote"] = said
                    if said.get("note-class") != "endnote":
                        first = said.get("start-value", "")  # counted from 0
                        self.note_rule = (_FORMATS.get(said.get("num-format"), "decimal"),
                                          int(first) + 1 if first.isdigit() and len(first) < 6 else 1,
                                          _NOTE_RESTARTS.get(said.get("start-numbering-at"), "continuous"))
                elif el.tag == TEXT + "linenumbering-configuration" and el.get(TEXT + "number-lines") != "false":
                    try:
                        step = max(int(el.get(TEXT + "increment") or 1), 1)
                    except ValueError:
                        step = 1
                    self.line_numbers = (step, length(el.get(TEXT + "offset"), 18.0) or 18.0,
                                         "newPage" if el.get(TEXT + "restart-on-page") == "true" else "continuous")
        auto = root.find(OFFICE + "automatic-styles")
        if auto is not None:
            self.auto_styles = self.style_table(auto)
            for el in auto:
                if el.tag == STYLE + "page-layout":
                    self.page_layouts[el.get(STYLE + "name") or ""] = el
                elif el.tag == TEXT + "list-style":
                    self.list_styles.setdefault(el.get(STYLE + "name") or "", self.list_style(el))
        default_pp = self.defaults.get("paragraph", {}).get("pp", {})
        if "tab_distance" in default_pp:
            self.doc.default_tab = max(default_pp["tab_distance"], 1.0)
        masters = root.find(OFFICE + "master-styles")
        if masters is not None:
            for el in masters:
                if el.tag == STYLE + "master-page":
                    self.masters[el.get(STYLE + "name") or ""] = {"el": el, "section": None}

    # --- properties --------------------------------------------------------------------------------

    def raw_style(self, el) -> dict:
        out = {"parent": el.get(STYLE + "parent-style-name"), "master": el.get(STYLE + "master-page-name"),
               "list": el.get(STYLE + "list-style-name"), "pp": {}, "rp": {}, "other": {}}
        for child in el:
            tag = child.tag
            if tag == STYLE + "text-properties":
                out["rp"] = self.text_props(child)
            elif tag == STYLE + "paragraph-properties":
                out["pp"] = self.para_props(child)
            elif tag in (STYLE + "table-properties", STYLE + "table-column-properties", STYLE + "table-row-properties",
                         STYLE + "table-cell-properties", STYLE + "graphic-properties", STYLE + "section-properties"):
                props = {k: v for k, v in child.attrib.items()}
                cols = child.find(STYLE + "columns")
                if cols is not None:
                    props["columns"] = cols
                out["other"].update(props)
        if el.get(STYLE + "family") == "paragraph" and el.get(STYLE + "default-outline-level"):
            out["pp"]["outline"] = el.get(STYLE + "default-outline-level")
        return out

    def text_props(self, el) -> dict:
        d: dict = {}
        a = el.attrib
        for attr, key in ((STYLE + "font-name", "ascii"), (STYLE + "font-name-asian", "eastAsia"),
                          (STYLE + "font-name-complex", "cs")):
            if a.get(attr):
                name = self.fonts.get(a[attr], a[attr])
                if key == "ascii":
                    d["font_ascii"] = d["font_hAnsi"] = name
                else:
                    d["font_" + key] = name
        if a.get(FO + "font-family") and "font_ascii" not in d:
            d["font_ascii"] = d["font_hAnsi"] = a[FO + "font-family"].strip("'\" ")
            self.font_kind(d["font_ascii"], a.get(STYLE + "font-family-generic"))
        for attr, key in ((FO + "font-size", "sz"), (STYLE + "font-size-complex", "szCs"), (STYLE + "font-size-asian", "szEa")):
            value = a.get(attr)
            if value:
                share = percent(value)
                if share is not None:
                    d[key + "_pct"] = share
                elif length(value) is not None:
                    d[key] = length(value)
        for attr, key in ((FO + "font-weight", "b"), (STYLE + "font-weight-complex", "bCs")):
            if a.get(attr):
                d[key] = a[attr] == "bold" or (a[attr].isdigit() and int(a[attr]) >= 600)
        for attr, key in ((FO + "font-style", "i"), (STYLE + "font-style-complex", "iCs")):
            if a.get(attr):
                d[key] = a[attr] in ("italic", "oblique")
        if a.get(STYLE + "use-window-font-color") == "true":
            d["color"] = None
        elif a.get(FO + "color"):
            d["color"] = color(a[FO + "color"])
        if a.get(STYLE + "text-underline-style"):
            d["u"] = a[STYLE + "text-underline-style"] != "none"
        if a.get(STYLE + "text-line-through-style"):
            d["strike"] = a[STYLE + "text-line-through-style"] != "none"
        position = a.get(STYLE + "text-position")
        if position:
            parts = position.split()
            if parts[0] in ("super", "sub"):
                d["vert"] = "superscript" if parts[0] == "super" else "subscript"
            elif percent(parts[0]) is not None:
                share = percent(parts[0])
                size = percent(parts[1]) if len(parts) > 1 else 100.0
                if share == 0 and (size or 100) >= 100:
                    d["vert"] = None
                elif size is not None and size < 100:
                    d["vert"] = "superscript" if share > 0 else "subscript"
                else:
                    d["position_pct"] = share
        if a.get(FO + "text-transform"):
            d["caps"] = a[FO + "text-transform"] == "uppercase"
        if a.get(FO + "font-variant"):
            d["smallCaps"] = a[FO + "font-variant"] == "small-caps"
        if a.get(FO + "letter-spacing"):
            d["spacing"] = length(a[FO + "letter-spacing"], 0.0) or 0.0
        if a.get(STYLE + "text-scale"):
            share = percent(a[STYLE + "text-scale"])
            if share is not None:
                d["scale"] = round(share)
        if a.get(TEXT + "display"):
            d["vanish"] = a[TEXT + "display"] == "none"
        if a.get(STYLE + "letter-kerning"):
            d["kern"] = 1.0 if a[STYLE + "letter-kerning"] == "true" else 0.0
        if a.get(FO + "hyphenate") == "true":
            d["hyphenate"] = True
        return d

    def font_kind(self, family: str, generic: str | None) -> None:
        """What kind of font a family is (ODF style:font-family-generic), for a stand-in when it is not installed."""
        if family and generic and family not in self.doc.font_table:
            self.doc.font_table[family] = {"alt": "", "family": {"roman": "roman", "swiss": "swiss", "modern": "modern",
                                                                 "decorative": "decorative", "script": "script"}.get(generic, "")}

    def para_props(self, el) -> dict:
        d: dict = {}
        a = el.attrib
        for attr, key in ((FO + "margin-left", "ind_left"), (FO + "margin-right", "ind_right"),
                          (FO + "text-indent", "ind_first"), (FO + "margin-top", "sp_before"),
                          (FO + "margin-bottom", "sp_after")):
            value = length(a.get(attr))
            if value is not None:
                d[key] = value
        height = a.get(FO + "line-height")
        if height:
            share = percent(height)
            if height == "normal":
                d["line"], d["line_rule"] = 240, "auto"
            elif share is not None:
                d["line"], d["line_rule"] = round(240 * share / 100), "auto"
            elif length(height) is not None:
                d["line"], d["line_rule"] = round(length(height) * 20), "exact"
        if length(a.get(STYLE + "line-height-at-least")) is not None:
            d["line"], d["line_rule"] = round(length(a[STYLE + "line-height-at-least"]) * 20), "atLeast"
        if a.get(FO + "text-align"):
            d["align_raw"] = a[FO + "text-align"]
        if a.get(FO + "keep-with-next"):
            d["keepNext"] = a[FO + "keep-with-next"] == "always"
        if a.get(FO + "keep-together"):
            d["keepLines"] = a[FO + "keep-together"] == "always"
        if a.get(FO + "widows") is not None or a.get(FO + "orphans") is not None:
            d["widowControl"] = (a.get(FO + "widows") or "0") not in ("0", "1") or (a.get(FO + "orphans") or "0") not in ("0", "1")
        if a.get(FO + "break-before"):
            d["break_before"] = a[FO + "break-before"]
        if a.get(FO + "break-after"):
            d["break_after"] = a[FO + "break-after"]
        if a.get(STYLE + "contextual-spacing"):
            d["contextualSpacing"] = a[STYLE + "contextual-spacing"] == "true"
        if a.get(STYLE + "punctuation-wrap"):  # whether a closing mark may stand past the line's end
            d["overflowPunct"] = a[STYLE + "punctuation-wrap"] == "hanging"
        if a.get(STYLE + "text-autospace"):  # room between East Asian text and Latin letters or digits
            d["autoSpaceDE"] = d["autoSpaceDN"] = a[STYLE + "text-autospace"] == "ideograph-alpha"
        if a.get(STYLE + "writing-mode") in ("rl-tb", "rl"):
            d["bidi"] = True
        elif a.get(STYLE + "writing-mode") in ("lr-tb", "lr"):
            d["bidi"] = False
        if a.get(STYLE + "snap-to-layout-grid"):
            d["snapToGrid"] = a[STYLE + "snap-to-layout-grid"] == "true"
        if a.get(TEXT + "number-lines") == "false":
            d["no_line_numbers"] = True
        if a.get(STYLE + "tab-stop-distance") and length(a[STYLE + "tab-stop-distance"]):
            d["tab_distance"] = length(a[STYLE + "tab-stop-distance"])
        if a.get(STYLE + "page-number") and a[STYLE + "page-number"].isdigit():
            d["page_number"] = int(a[STYLE + "page-number"])
        background = color(a.get(FO + "background-color"))
        if background:
            d["shd"] = background
        borders = self.borders(a)
        if borders:
            d["borders"] = borders
        cap = el.find(STYLE + "drop-cap")
        if cap is not None:
            lines, letters = (cap.get(STYLE + name) or "1" for name in ("lines", "length"))
            if lines.isdigit() and letters.isdigit() and 1 < int(lines) < 11 and int(letters) < 100:
                d["drop"] = (int(lines), int(letters), length(cap.get(STYLE + "distance"), 0.0) or 0.0)
            elif lines == "1":
                d["drop"] = None
        tabs = el.find(STYLE + "tab-stops")
        if tabs is not None:
            stops = []
            for tab in tabs:
                pos = length(tab.get(STYLE + "position"), 0.0)
                kind = {"left": "left", "center": "center", "right": "right", "char": "decimal"}.get(
                    tab.get(STYLE + "type") or "left", "left")
                leader = "none"
                if (tab.get(STYLE + "leader-style") or "none") != "none" or (tab.get(STYLE + "leader-text") or " ") != " ":
                    text = tab.get(STYLE + "leader-text") or ""
                    leader = {"-": "hyphen", "_": "underscore", "·": "middleDot"}.get(
                        text, "dot" if (tab.get(STYLE + "leader-style") in ("dotted", None) or text == ".") else "underscore")
                stops.append((pos, kind, leader))
            d["tabs"] = tuple(stops)
        return d

    @staticmethod
    def borders(a) -> dict:
        out = {}
        pad_all = length(a.get(FO + "padding"), 0.0)
        for edge in ("top", "left", "bottom", "right"):
            value = a.get(FO + "border-" + edge) or a.get(FO + "border")
            if value is None:
                continue
            pad = length(a.get(FO + "padding-" + edge), pad_all)
            found = border(value, pad or 0.0)
            if found is not None:
                out[edge] = found
        return out

    @staticmethod
    def merge_rp(base: dict, over: dict) -> dict:
        out = {**base, **over}
        for key in ("sz", "szCs", "szEa"):
            share = over.get(key + "_pct")
            if share is not None:
                out[key] = max(base.get(key, base.get("sz", 12.0)) * share / 100.0, 1.0)
                out.pop(key + "_pct", None)
        if "szCs" not in out and "sz" in out:
            out["szCs"] = out["sz"]
        share = out.pop("position_pct", None)
        if share is not None:
            out["position"] = share / 100.0 * out.get("sz", 12.0)
        return out

    @staticmethod
    def merge_pp(base: dict, over: dict) -> dict:
        # a style's tab stops replace the ones it inherits (ODF 17.6.2 style:tab-stops), unlike Word's, which add up
        return {**base, **over}

    def find_style(self, family: str, name: str | None) -> dict | None:
        if not name:
            return None
        return self.auto.get((family, name)) or self.common.get((family, name))

    def style(self, family: str, name: str | None) -> dict:
        """A style with everything it is based on and its family's default: {"pp", "rp", "list", "master",
        "common", "other"}."""
        key = (family, name, id(self.auto))
        found = self.resolved.get(key)
        if found is not None:
            return found
        chain = []
        seen = set()
        current = name
        while current and (family, current) not in seen and len(chain) < 64:
            raw = self.find_style(family, current)
            if raw is None:
                break
            seen.add((family, current))
            chain.append((current, raw))
            current = raw["parent"]
        default = self.defaults.get(family, {})
        pp = dict(default.get("pp", {}))
        rp = self.merge_rp({"sz": 12.0}, default.get("rp", {})) if family in ("paragraph", "text") else {}
        other = dict(default.get("other", {}))
        list_name = None
        common = None
        beside: dict = {}  # what the style that brings the list says itself, and the styles based on it
        for style_name, raw in reversed(chain):
            pp = self.merge_pp(pp, raw["pp"])
            beside = dict(raw["pp"]) if raw["list"] is not None else self.merge_pp(beside, raw["pp"])
            rp = self.merge_rp(rp, raw["rp"])
            other.update(raw["other"])
            if raw["list"] is not None:
                list_name = raw["list"]
            if (family, style_name) in self.common:
                common = style_name
        master = chain[0][1]["master"] if chain else None
        if list_name is None:
            beside = chain[0][1]["pp"] if chain and (family, chain[0][0]) not in self.common else {}
        found = {"pp": pp, "rp": rp, "list": list_name, "master": master, "common": common, "other": other, "own_pp": beside}
        self.resolved[key] = found
        return found

    def finish_pp(self, pp: dict, common: str | None) -> dict:
        pp = dict(pp)
        bidi = bool(pp.get("bidi"))
        raw = pp.pop("align_raw", None)
        if raw:
            pp["jc"] = {"start": "left", "end": "right", "center": "center", "justify": "both",
                        "left": "left", "right": "right"}.get(raw, "left")
            if bidi and pp["jc"] in ("left", "right"):
                pp["jc"] = "right" if pp["jc"] == "left" else "left"
        if self.tabs_relative and pp.get("tabs"):
            pp["tabs"] = tuple((pos + pp.get("ind_left", 0.0), k, ld) for pos, k, ld in pp["tabs"])
        if pp.get("break_before") == "page":
            pp["pageBreakBefore"] = True
        pp.setdefault("autoSpaceDE", False)  # none unless a style asks for it
        pp.setdefault("autoSpaceDN", False)
        if common:
            pp["pStyle"] = common
        return pp

    # --- lists -------------------------------------------------------------------------------------

    def list_style(self, el) -> dict:
        levels = {}
        for lvl in el:
            if lvl.tag not in (TEXT + "list-level-style-number", TEXT + "list-level-style-bullet", TEXT + "outline-level-style",
                               TEXT + "list-level-style-image"):
                continue
            try:
                level = min(max(int(lvl.get(TEXT + "level") or 1), 1), 10)
            except ValueError:
                continue
            entry = {"bullet": None, "fmt": "none", "prefix": lvl.get(STYLE + "num-prefix") or "",
                     "suffix": lvl.get(STYLE + "num-suffix") or "", "display": 1, "start": 1, "follow": "listtab",
                     "pp": {}, "rp": {}, "char_style": lvl.get(TEXT + "style-name")}
            if lvl.tag == TEXT + "list-level-style-bullet":
                entry["bullet"] = lvl.get(TEXT + "bullet-char") or "•"
            elif lvl.tag == TEXT + "list-level-style-image":
                entry["bullet"] = "•"
            else:
                entry["fmt"] = _FORMATS.get(lvl.get(STYLE + "num-format") or "", "decimal")
                try:
                    entry["display"] = max(int(lvl.get(TEXT + "display-levels") or 1), 1)
                    entry["start"] = int(lvl.get(TEXT + "start-value") or 1)
                except ValueError:
                    pass
            props = lvl.find(STYLE + "list-level-properties")
            if props is not None:
                align = props.find(STYLE + "list-level-label-alignment")
                if align is not None:
                    entry["follow"] = align.get(TEXT + "label-followed-by") or "listtab"
                    for attr, key in ((FO + "margin-left", "ind_left"), (FO + "text-indent", "ind_first")):
                        entry["pp"][key] = length(align.get(attr), 0.0) or 0.0  # LibreOffice leaves a zero out
                    stop = length(align.get(TEXT + "list-tab-stop-position"))
                    if stop is not None and entry["follow"] == "listtab":
                        entry["pp"]["tabs"] = ((stop, "num", "none"),)
                else:  # the older way: space before the label and the label's minimum width
                    before = length(props.get(TEXT + "space-before"), 0.0) or 0.0
                    width = length(props.get(TEXT + "min-label-width"), 0.0) or 0.0
                    entry["pp"] = {"ind_left": before + width, "ind_first": -width}
                jc = props.get(FO + "text-align")
                entry["jc"] = {"end": "right", "right": "right", "center": "center"}.get(jc or "", "left")
            text = lvl.find(STYLE + "text-properties")
            if text is not None:
                entry["rp"] = self.text_props(text)
            levels[level] = entry
        return {"levels": levels}

    @staticmethod
    def counting(levels: dict, level: int) -> Level:
        """A list level as Word says it."""
        entry = levels[level]
        shown = [k for k in range(max(level - entry["display"] + 1, 1), level + 1)
                 if k == level or levels.get(k, entry)["fmt"] != "none"]
        text = entry["prefix"] + ".".join(f"%{k}" for k in shown) + entry["suffix"]
        return Level("bullet" if entry["bullet"] is not None else entry["fmt"], text, entry["start"])

    def label(self, list_name: str | None, chain, level: int, start_value: int | None, header: bool):
        """(level entry, label text) for a paragraph in a list, counting it."""
        style = self.list_styles.get(list_name or "")
        if style is None:
            return None
        entry = style["levels"].get(level) or style["levels"].get(min(level, max(style["levels"], default=1)))
        if entry is None:
            return None
        counters = self.counters.setdefault(chain, [None] * 11)
        if header:
            return entry, None
        for deeper in range(level + 1, 11):
            counters[deeper] = None
        if start_value is not None:
            counters[level] = start_value
        elif counters[level] is None:
            counters[level] = entry["start"]
        else:
            counters[level] += 1
        if entry["bullet"] is not None:
            self.counted = None
            return entry, entry["bullet"]
        parts = []
        for k in range(max(level - entry["display"] + 1, 1), level + 1):
            other = style["levels"].get(k, entry)
            value = counters[k] if counters[k] is not None else other["start"]
            if k < level and counters[k] is None:
                counters[k] = value
            if k < level and other["fmt"] == "none":  # a level without a number isn't shown below either
                continue
            parts.append(format_number(value, other["fmt"]))
        known = self.known_levels.get(list_name)
        if known is None:
            known = self.known_levels[list_name] = {k - 1: self.counting(style["levels"], k) for k in style["levels"] if k < 10}
        self.counted = Counted(chain, level - 1, known, tuple(counters[1:10])) if level < 10 else None
        return entry, entry["prefix"] + ".".join(parts) + entry["suffix"]

    # --- blocks ------------------------------------------------------------------------------------

    def count(self) -> None:
        self.blocks_read += 1
        if self.blocks_read > MAX_BLOCKS:
            raise OfficeportError("The document has too many paragraphs")

    def blocks(self, parent, depth: int, listing: tuple | None = None) -> list:
        """The blocks of a body, cell, note, header, footer, text box or list item. `listing`: (list style, chain,
        level, start value) of the list item being read."""
        out: list = []
        anchors: list = []  # frames anchored to the page, waiting for the next paragraph
        first_in_item = True
        for el in parent:
            tag = el.tag
            self.count()
            if tag in (TEXT + "p", TEXT + "h"):
                para = self.paragraph(el, listing if first_in_item else (listing[:3] + ("cont",) if listing else None))
                first_in_item = False
                if anchors:
                    para.items[:0] = anchors
                    anchors = []
                out.extend(self.tables_in_flow(para))
                out.append(para)
            elif tag == TEXT + "list":
                out.extend(self.list_blocks(el, depth, listing))
            elif tag == TABLE + "table":
                if depth >= MAX_DEPTH:
                    self.doc.unsupported["tables nested too deeply"] += 1
                    continue
                table = self.table(el, depth)
                if table.rows:
                    raw = self.find_style("table", el.get(TABLE + "style-name"))
                    if raw is not None and raw["master"] and depth == 0:
                        # a table that starts a new page style: the paragraph before it ends the section
                        self.sections.append(("master", table, None, raw["master"], None))
                    out.append(table)
            elif tag in (TEXT + "section", TEXT + "index-body", TEXT + "table-of-content", TEXT + "illustration-index",
                         TEXT + "table-index", TEXT + "alphabetical-index", TEXT + "object-index", TEXT + "user-index",
                         TEXT + "bibliography", TEXT + "change", TEXT + "soft-page-break"):
                if tag == TEXT + "section":
                    out.extend(self.section_blocks(el, depth))
                elif tag in (TEXT + "change", TEXT + "soft-page-break"):
                    continue
                else:
                    inner = el.find(TEXT + "index-body") if tag != TEXT + "index-body" else el
                    if inner is not None:
                        out.extend(self.blocks(inner, depth))
            elif tag == DRAW + "frame" or tag.startswith(DRAW):
                items: list = []
                self.drawing(el, items, {})
                anchors.extend(items)
            elif tag == TABLE + "table-of-content":
                continue
        if anchors:
            out.append(Paragraph({}, anchors, {}))
        return out

    @staticmethod
    def tables_in_flow(para: Paragraph) -> list:
        """A frame around a table, placed against its paragraph: the table goes in the flow before the paragraph, as
        Word lays out a table that floats against the text (16c's rule for .docx); a frame placed against the page or
        the margin stays a floating object."""
        out: list = []
        kept = []
        for item in para.items:
            fl = item.data if item.kind == "anchor" else None
            if fl is not None and fl.kind == "textbox" and fl.v_rel in ("paragraph", "line") and \
                    any(isinstance(b, Table) for b in fl.blocks) and \
                    all(isinstance(b, Table) or not b.items for b in fl.blocks):
                out.extend(b for b in fl.blocks if isinstance(b, Table))
                continue
            kept.append(item)
        if out:
            para.items[:] = kept
        return out

    def list_blocks(self, el, depth: int, outer: tuple | None) -> list:
        name = el.get(TEXT + "style-name") or (outer[0] if outer else None)
        level = (outer[2] + 1) if outer else 1
        if outer:
            chain = outer[1]
        else:
            if el.get(TEXT + "continue-list") in self.lists_by_id:
                chain = self.lists_by_id[el.get(TEXT + "continue-list")]
            elif el.get(TEXT + "continue-numbering") == "true" and name in self.last_chain:
                chain = self.last_chain[name]
            else:
                chain = object()
            self.last_chain[name] = chain
        if el.get("{http://www.w3.org/XML/1998/namespace}id"):
            self.lists_by_id[el.get("{http://www.w3.org/XML/1998/namespace}id")] = chain
        out = []
        for item in el:
            if item.tag not in (TEXT + "list-item", TEXT + "list-header"):
                continue
            start = None
            if item.get(TEXT + "start-value"):
                try:
                    start = int(item.get(TEXT + "start-value"))
                except ValueError:
                    start = None
            listing = (name, chain, min(level, 10), start if item.tag == TEXT + "list-item" else "header")
            out.extend(self.blocks(item, depth, listing))
        return out

    def section_blocks(self, el, depth: int) -> list:
        """A text:section: its blocks. One with text columns becomes a section of its own between continuous breaks
        (make_sections), as Word has it."""
        style = self.style("section", el.get(TEXT + "style-name"))
        cols = style["other"].get("columns")
        count = 1
        if cols is not None:
            try:
                count = max(1, min(int(cols.get(FO + "column-count") or 1), 12))
            except ValueError:
                count = 1
        blocks = self.blocks(el, depth)
        if count > 1 and blocks and depth == 0:
            balance = style["other"].get(TEXT + "dont-balance-text-columns") != "true"
            self.sections.append(("columns", blocks[0], blocks[-1], cols, (count, balance)))
        elif count > 1:
            self.doc.unsupported["text columns inside a table or frame"] += 1
        return blocks

    def paragraph(self, el, listing: tuple | None) -> Paragraph:
        name = el.get(TEXT + "style-name")
        style = self.style("paragraph", name)
        pp, rp = style["pp"], style["rp"]
        lvl, label = None, None
        if el.tag == TEXT + "h" and listing is None and style["list"] is None:
            outline = self.list_styles.get("\x00outline")
            if outline is not None:
                try:
                    level = int(el.get(TEXT + "outline-level") or pp.get("outline") or 1)
                except ValueError:
                    level = 1
                entry = outline["levels"].get(min(max(level, 1), 10))
                if entry is not None and (entry["fmt"] != "none" or entry["prefix"] or entry["suffix"]):
                    listing = ("\x00outline", "outline", min(max(level, 1), 10), None)
        if listing is not None:
            list_name = style["list"] or listing[0]
            if listing[0] == "\x00outline":
                list_name = "\x00outline"
            if el.get(TEXT + "is-list-header") == "true":
                listing = listing[:3] + ("header",)
            found = self.label(list_name, listing[1], listing[2], listing[3] if isinstance(listing[3], int) else None,
                               listing[3] in ("header", "cont"))
            if found is not None:
                lvl, label = found
                # The level's indents sit under what the style that brings the list says, and those based on it; for a list
                # no style brings, under what the paragraph itself (its automatic style) says.
                level_pp = {k: v for k, v in lvl["pp"].items() if k != "tabs"}
                tabs = pp.get("tabs", ()) + lvl["pp"].get("tabs", ())
                pp = self.merge_pp(self.merge_pp(pp, level_pp), style["own_pp"])
                if tabs:  # the list's tab stop comes on top of the paragraph's
                    pp["tabs"] = style["own_pp"].get("tabs", tabs) + (lvl["pp"].get("tabs", ()) if "tabs" in style["own_pp"] else ())
        pp = self.finish_pp(pp, style["common"])
        said = pp.pop("outline", None)  # the level a style gives; only a text:h is a heading (ODF 1.3 part 3, 5.1.2)
        if el.tag == TEXT + "h":
            try:
                pp["outline"] = min(max(int(el.get(TEXT + "outline-level") or said or 1), 1), 10) - 1
            except ValueError:
                pp["outline"] = 0
        if name and self.find_style("paragraph", name) and self.find_style("paragraph", name)["master"]:
            self.master_now = self.find_style("paragraph", name)["master"]
            self.sections.append(("master", None, None, self.find_style("paragraph", name)["master"],
                                  style["pp"].get("page_number")))
            pp.pop("pageBreakBefore", None)
        para = Paragraph(pp, [], rp)
        if el.get(LOEXT + "marker-style-name"):
            # the paragraph mark's own text style (an extension LibreOffice writes for Word's paragraph mark
            # properties): an empty paragraph is as high as its mark
            para.mark_rp = self.span_rp(rp, el.get(LOEXT + "marker-style-name"))
        if self.sections and self.sections[-1][0] == "master" and self.sections[-1][1] is None:
            entry = self.sections[-1]
            self.sections[-1] = ("master", para, None, entry[3], entry[4])
        if lvl is not None and label is not None:
            label_rp = para.mark_rp  # the number takes the paragraph mark's look, as in Word
            if lvl["char_style"]:  # the label's character style: what it sets, over the paragraph's
                label_rp = self.span_rp(label_rp, lvl["char_style"])
            if lvl["rp"]:
                label_rp = self.merge_rp(label_rp, lvl["rp"])
            if label_rp.get("u"):
                label_rp = {**label_rp, "u": False}
            if lvl["bullet"] is not None and label_rp.get("font_ascii") in ("Symbol", "Wingdings"):
                label_rp = {**label_rp, "symbol": True}
            follow = {"listtab": "tab", "space": "space", "nothing": "nothing"}.get(lvl["follow"], "tab")
            para.label = Inline("t", label, label_rp, (follow, lvl.get("jc", "left")))
            para.counted = self.counted
        saved, self.anchors, self.link = (self.anchors, self.link), para.anchors, None
        self.inlines(el, para.items, rp, [False])
        self.anchors, self.link = saved
        para.items = wide_marks(para.items)
        if any(i.kind == "math" for i in para.items):
            from .maths import settle

            settle(para.items)
            for i in para.items:
                if i.kind == "math" and i.data.display:
                    i.data.align = pp.get("jc", "left")
        if pp.get("drop"):
            textframes.drop(para, *pp["drop"])
        if pp.get("break_after") == "page":
            para.items.append(Inline("br", "\n", rp, "page"))
        elif pp.get("break_before") == "column":
            para.items.insert(0, Inline("br", "\n", rp, "column"))
        return para

    def add_text(self, out: list, text: str, rp: dict, space: list) -> None:
        if not text or rp.get("vanish"):
            return
        text = _SPACES.sub(" ", text)
        if space[0] and text.startswith(" "):
            text = text[1:]
        if not text:
            return
        space[0] = text.endswith(" ")
        self.put_text(out, text, rp)

    def put_text(self, out: list, text: str, rp: dict) -> None:
        if out and out[-1].kind == "t" and out[-1].data is None and out[-1].rp is rp and out[-1].link == self.link:
            out[-1].text += text
        else:
            out.append(Inline("t", text, rp, None, self.link))

    def raw_text(self, out: list, text: str, rp: dict, space: list) -> None:
        if not text or rp.get("vanish"):
            return
        space[0] = text.endswith(" ")
        self.put_text(out, text, rp)

    def inlines(self, parent, out: list, rp: dict, space: list) -> None:
        self.add_text(out, parent.text or "", rp, space)
        for el in parent:
            tag = el.tag
            if tag == TEXT + "span":
                style = self.find_style("text", el.get(TEXT + "style-name"))
                inner = rp
                if style is not None:
                    inner = self.span_rp(rp, el.get(TEXT + "style-name"))
                self.inlines(el, out, inner, space)
            elif tag == TEXT + "s":
                try:
                    n = min(max(int(el.get(TEXT + "c") or 1), 1), 1000)
                except ValueError:
                    n = 1
                self.raw_text(out, " " * n, rp, space)
            elif tag == TEXT + "tab":
                if not rp.get("vanish"):
                    out.append(Inline("tab", "\t", rp))
                space[0] = False
            elif tag == TEXT + "line-break":
                if not rp.get("vanish"):
                    out.append(Inline("br", "\n", rp, "line"))
                space[0] = False
            elif tag == TEXT + "page-number":
                out.append(Inline("page", "1", rp, _FORMATS.get(el.get(STYLE + "num-format"))))
            elif tag == TEXT + "page-count":
                out.append(Inline("pages", "1", rp, _FORMATS.get(el.get(STYLE + "num-format"))))
            elif tag == TEXT + "note":
                self.note(el, out, rp)
            elif tag in (TEXT + "a", TEXT + "bookmark-ref", TEXT + "reference-ref"):
                self.linked(el, out, rp, space)
            elif tag in (TEXT + "bookmark", TEXT + "bookmark-start", TEXT + "reference-mark", TEXT + "reference-mark-start"):
                name = el.get(TEXT + "name")
                if name and len(self.anchors) < 1000:
                    self.anchors.append(name)
            elif tag in (DRAW + "frame", DRAW + "a") or (tag.startswith(DRAW) and tag != DRAW + "a"):
                self.drawing(el, out, rp)
            elif tag in (OFFICE + "annotation", OFFICE + "annotation-end", TEXT + "bookmark-end", TEXT + "reference-mark-end", TEXT + "change", TEXT + "change-start", TEXT + "change-end",
                         TEXT + "soft-page-break", TEXT + "toc-mark", TEXT + "alphabetical-index-mark",
                         TEXT + "alphabetical-index-mark-start", TEXT + "alphabetical-index-mark-end",
                         TEXT + "user-field-decls", TEXT + "sequence-decls", TEXT + "variable-decls", TEXT + "hidden-text",
                         TEXT + "hidden-paragraph", OFFICE + "event-listeners"):
                pass
            elif tag == TEXT + "ruby":
                base = el.find(TEXT + "ruby-base")
                if base is not None:
                    self.inlines(base, out, rp, space)
            else:  # fields with their shown result, meta: their text
                self.inlines(el, out, rp, space)
            self.add_text(out, el.tail or "", rp, space)

    def linked(self, el, out: list, rp: dict, space: list) -> None:
        """A text:a or a cross-reference: its text, going where it points."""
        if el.tag == TEXT + "a":
            # an address relative to the package's inside: one level up is the document's folder
            target = (el.get(XLINK + "href") or "").removeprefix("../")
            if target.endswith("|outline"):
                target = ""  # a heading by its number and text, not a bookmark
        else:
            name = el.get(TEXT + "ref-name")
            target = "#" + name if name else ""
        saved, self.link = self.link, target or self.link
        start = len(out)
        self.inlines(el, out, rp, space)
        for item in out[start:]:
            item.link = item.link or self.link
        self.link = saved

    def span_rp(self, base: dict, name: str | None) -> dict:
        key = ("span", id(base), name, id(self.auto))
        found = self.resolved.get(key)
        if found is None:
            own = self.style("text", name)["rp"]
            # A text style's own properties over the paragraph's: what the style chain set, not the defaults.
            chain_rp: dict = {}
            seen = set()
            current = name
            raws = []
            while current and current not in seen and len(raws) < 64:
                raw = self.find_style("text", current)
                if raw is None:
                    break
                seen.add(current)
                raws.append(raw)
                current = raw["parent"]
            for raw in reversed(raws):
                chain_rp = {**chain_rp, **raw["rp"]}
            found = self.merge_rp(base, chain_rp) if chain_rp else base
            del own
            self.resolved[key] = found
        return found

    def note(self, el, out: list, rp: dict) -> None:
        kind = el.get(TEXT + "note-class") or "footnote"
        citation = el.find(TEXT + "note-citation")
        own = (citation.get(TEXT + "label") or "").strip() if citation is not None else ""  # instead of a number
        if not own:
            self.note_number[kind] = self.note_number.get(kind, 0) + 1
        label = own or (citation.text or "" if citation is not None else "").strip() or str(self.note_number[kind])
        config = self.notes_config.get(kind, {})
        mark_rp = rp
        if config.get("citation-style-name"):
            mark_rp = self.span_rp(rp, config["citation-style-name"])
        if not mark_rp.get("vert") and "position" not in mark_rp:
            mark_rp = {**mark_rp, "vert": "superscript"}
        body = el.find(TEXT + "note-body")
        blocks = self.blocks(body, MAX_DEPTH - 3) if body is not None else []
        first = blocks[0] if blocks and isinstance(blocks[0], Paragraph) else None
        if first is not None:
            body_rp = first.mark_rp
            if config.get("citation-body-style-name"):
                body_rp = self.span_rp(body_rp, config["citation-body-style-name"])
            if not body_rp.get("vert") and "position" not in body_rp:
                body_rp = {**body_rp, "vert": "superscript"}
            first.items.insert(0, Inline("t", label, body_rp))
        if kind == "endnote":
            nid = f"odt{len(self.doc.endnotes) + 1}"
            out.append(Inline("t", label, mark_rp, ("endnote", nid)))
            if len(self.doc.endnotes) < 10000:
                self.doc.endnotes.append(blocks)
                self.doc.endnote_ids.append(nid)
        else:
            nid = f"odt{len(self.doc.footnotes) + 1}"
            self.doc.footnotes[nid] = blocks
            if own:
                self.doc.own_marks.add(nid)
            out.append(Inline("fn", label, mark_rp, nid))

    # --- frames, pictures and shapes ---------------------------------------------------------------

    def drawing(self, el, out: list, rp: dict) -> None:
        """An object in the text: in its line, or anchored at it."""
        if el.tag == DRAW + "a":
            for child in el:
                self.drawing(child, out, rp)
            return
        if el.tag == DRAW + "frame" and el.get(TEXT + "anchor-type") == "as-char" and self.equation(el, out, rp):
            return
        found = self.object(el, 0)
        if found is None:
            return
        f, x, y = found
        style = self.style("graphic", el.get(DRAW + "style-name"))["other"]
        inline = el.get(TEXT + "anchor-type") == "as-char"
        if inline and f.kind == "textbox" and not f.turn and (f.chart is None or not f.height):
            f.h_rel, f.v_rel, f.wrap = "column", "line", "none"
        elif inline:
            if f.width <= 0 and f.height <= 0:
                return
            alone = f.kind == "group" or not (f.kind == "textbox" or f.turn)
            pic = Picture(f.width, f.height, f.part, f.kind, f.chart)
            if not alone:  # a turned object takes the room of the box round it
                wide, tall = around(f.width, f.height, f.turn)
                f.h_off, f.v_off = (wide - f.width) / 2, (tall - f.height) / 2
                pic = Picture(wide, tall, None, "group", [f])
            title = el.find(SVG + "desc")
            if title is None:
                title = el.find(SVG + "title")
            pic.alt = (title.text or "").strip() if title is not None else ""
            self.with_room(pic, style)
            out.append(Inline("img", "￼", rp, pic))
            return
        else:
            self.place(f, el, style, x, y)
        out.append(Inline("anchor", "", rp, f))

    def equation(self, el, out: list, rp: dict) -> bool:
        """An equation in its line: a frame with a formula in it (MathML, in a document of its own or in place)."""
        from . import maths

        for held in el.findall(DRAW + "object"):
            root, size = next(iter(held), None), None
            href = (held.get(XLINK + "href") or "").removeprefix("./").rstrip("/")
            if root is None and href and self.pkg.has(href + "/content.xml"):
                try:
                    root = self.pkg.xml(href + "/content.xml")
                    if self.pkg.has(href + "/settings.xml"):
                        size = next((float(i.text) for i in self.pkg.xml(href + "/settings.xml").iter() if (i.text or "").isdigit()
                                     and any(v == "BaseFontHeight" for v in i.attrib.values())), None)
                except (ValueError, KeyError, OfficeportError):
                    return False
            if root is None or root.tag.rsplit("}", 1)[-1] != "math":
                continue
            row = maths.read_mathml(root)
            if row:
                out.append(maths.inline(row, {**rp, "sz": size or 12.0}, True))
                return True
        return False

    @staticmethod
    def with_room(pic: Picture, style: dict) -> None:
        """An object in the line with the room its margins keep free round it (ODF 1.3 Part 3, 20.217)."""
        whole = length(style.get(FO + "margin"), 0.0) or 0.0
        left, top, right, bottom = (min(max(length(style.get(FO + "margin-" + e), whole) or 0.0, 0.0), 720.0)
                                    for e in ("left", "top", "right", "bottom"))
        if left + top + right + bottom < 0.01:
            return
        if pic.kind == "group":
            for m in pic.chart:
                m.h_off += left
                m.v_off += top
        elif isinstance(pic.chart, Shape):
            pic.chart.pad = tuple(a + b for a, b in zip(pic.chart.pad, (left, top, right, bottom), strict=True))
        else:
            pic.chart = [Floating(pic.width, pic.height, pic.kind, h_off=left, v_off=top, part=pic.part, chart=pic.chart)]
            pic.kind, pic.part = "group", None
        pic.width, pic.height = pic.width + left + right, pic.height + top + bottom

    @property
    def drawer(self):
        if self.drawer_made is None:
            from . import odtshapes

            self.drawer_made = odtshapes.Drawer(self, *self.roots)
        return self.drawer_made

    def object(self, el, depth: int) -> tuple | None:
        """(object, x, y) of a drawn thing: a frame with a picture, a text box or a chart, a shape, or a group of them."""
        from .odtshapes import KINDS, PARTS, text_of

        kind = el.tag.removeprefix(DRAW)
        where = "styles" if self.auto is self.auto_styles else "content"
        if kind == "g":
            return self.group(el, depth)
        if kind == "a":
            return next((found for found in (self.object(child, depth) for child in el) if found is not None), None)
        if kind == "frame":
            return self.frame(el, where)
        if kind not in KINDS:
            if el.tag.startswith(DRAW) and kind not in PARTS:
                self.doc.unsupported["drawn object of a kind not drawn"] += 1
            return None
        self.count()
        try:
            found = self.drawer.shape_of(el, where)
        except (ValueError, ArithmeticError, IndexError, KeyError):
            found = None
        text = text_of(el)
        if found is None:
            if not text:
                self.doc.unsupported["shape that cannot be read"] += 1
                return None
            found = Floating(0.0, 0.0), 0.0, 0.0, {}
        f, x, y, g = found
        if not (0 <= f.width < 14400 and 0 <= f.height < 14400):
            return None
        if kind == "line" and "draw:stroke" not in g:  # without a style a line is a thin black one
            f.chart = None
        blocks = self.boxed(el) if any(text_of(p) or (p.text or "").strip() or len(p) for p in text) else []
        path = el.find(DRAW + "enhanced-geometry")
        if path is not None and path.get(DRAW + "text-path") == "true" and isinstance(f.chart, Shape):  # WordArt
            pieces = [i for b in blocks if isinstance(b, Paragraph) for i in b.items if i.kind == "t"]
            rp = (pieces[0].rp or {}) if pieces else {}
            f.chart.words = Words("".join(i.text for i in pieces), rp.get("font_ascii") or "", bool(rp.get("b")), bool(rp.get("i")))
            blocks = []
        if blocks:
            f.kind, f.blocks = "textbox", blocks
            self.text_box(f, g)
        return f, x, y

    def boxed(self, el) -> list:
        """The text of a frame or shape."""
        if self.depth >= 3:
            return []
        self.depth += 1
        try:
            return self.blocks(el, MAX_DEPTH - 3)
        finally:
            self.depth -= 1

    @staticmethod
    def text_box(f: Floating, g: dict) -> None:
        """How text sits in its frame or shape (`g`: graphic properties by their prefixed names)."""
        pad = length(g.get("fo:padding"), 0.0) or 0.0
        f.insets = tuple(length(g.get("fo:padding-" + e), pad) or 0.0 for e in ("left", "top", "right", "bottom"))
        f.valign = {"middle": "center", "bottom": "bottom"}.get(g.get("draw:textarea-vertical-align"), "top")
        f.nowrap = g.get("fo:wrap-option") == "no-wrap"
        f.text_turn = text_way(g)

    def frame(self, el, where: str) -> tuple | None:
        width = length(el.get(SVG + "width"), 0.0) or 0.0
        height = length(el.get(SVG + "height"), 0.0) or 0.0
        if not (0 <= width < 14400 and 0 <= height < 14400):
            return None
        from .odtshapes import border_width

        found = {child.tag.removeprefix(DRAW): child for child in reversed(el)}
        if "text-box" in found:
            box = found["text-box"]
            least = length(box.get(FO + "min-height"), 0.0) or 0.0
            f, x, y = self.drawer.frame_look(el, where)
            f.width, f.height = width, height or least
            if box.get(FO + "min-height") and f.height == least:
                f.height, f.least = 0.0, least  # grows with its text
            f.frame = not width  # as wide as its text
            g = self.style("graphic", el.get(DRAW + "style-name"))["other"]
            self.text_box(f, {k: g[q] for k, q in (("fo:padding", FO + "padding"), *(
                ("fo:padding-" + e, FO + "padding-" + e) for e in ("left", "top", "right", "bottom")), (
                "fo:wrap-option", FO + "wrap-option"), (
                "draw:textarea-vertical-align", DRAW + "textarea-vertical-align"), (
                "style:writing-mode", STYLE + "writing-mode"), ("loext:writing-mode", LOEXT + "writing-mode")) if q in g})
            line = border_width({"fo:" + k: v for k, v in ((k.removeprefix(FO), v) for k, v in g.items() if k.startswith(FO + "border"))})
            if line:
                f.insets = tuple(v + line for v in f.insets)
            f.blocks = self.boxed(box)
            return f, x, y
        if "object" in found:
            chart = self.drawer.chart_of(found["object"])
            if chart is not None:
                return Floating(width, height, "chart", chart=chart), *self.drawer.box(el)[:2]
            self.doc.unsupported["embedded object (its picture is shown)"] += 1
        if "image" in found:
            made = self.drawer.picture_look(el, where, width, height)
            if made is not None:
                return made
            href = (found["image"].get(XLINK + "href") or "").removeprefix("./")
            return Floating(width, height, "picture" if href else "box", part=href or None), *self.drawer.box(el)[:2]
        return Floating(width, height, "box"), *self.drawer.box(el)[:2]

    def group(self, el, depth: int) -> tuple | None:
        """A group (draw:g): its objects, each placed from the corner of the box they fill together."""
        if depth > 8:
            return None
        members: list = []
        for child in el:
            if child.tag.startswith(DRAW):
                found = self.object(child, depth + 1)
                if found is None:
                    continue
                f, x, y = found
                if f.kind == "group":
                    for m in f.chart:
                        m.h_off += x
                        m.v_off += y
                    members.extend(f.chart)
                else:
                    f.h_off, f.v_off = x, y
                    members.append(f)
        if not members:
            return None
        x, y = min(m.h_off for m in members), min(m.v_off for m in members)
        w, h = max(m.h_off + m.width for m in members) - x, max(m.v_off + m.height for m in members) - y
        if not (0 <= w < 14400 and 0 <= h < 14400):
            return None
        for m in members:
            m.h_off -= x
            m.v_off -= y
        return Floating(w, h, "group", chart=members), x, y

    @staticmethod
    def place(f: Floating, el, style: dict, x: float, y: float) -> None:
        """Where a frame sits (ODF 20.290-20.298, 20.387): against what, at what offset or alignment, and how
        text goes around it."""
        h_rel = style.get(STYLE + "horizontal-rel") or "paragraph"
        v_rel = style.get(STYLE + "vertical-rel") or "paragraph"
        if (el.get(TEXT + "anchor-type") or "") == "page":
            h_rel = h_rel if h_rel.startswith("page") else "page"
            v_rel = v_rel if v_rel.startswith("page") else "page"
        f.h_rel = {"page": "page", "page-content": "margin", "page-start-margin": "leftMargin",
                   "page-end-margin": "rightMargin"}.get(h_rel, "column")
        f.v_rel = {"page": "page", "page-content": "margin", "char": "line", "line": "line", "text": "line",
                   "baseline": "line"}.get(v_rel, "paragraph")
        h_pos = style.get(STYLE + "horizontal-pos") or "from-left"
        v_pos = style.get(STYLE + "vertical-pos") or "from-top"
        f.h_align = {"left": "left", "center": "center", "right": "right", "inside": "left", "outside": "right"}.get(h_pos)
        f.v_align = {"top": "top", "middle": "center", "bottom": "bottom", "below": "bottom"}.get(v_pos)
        f.h_off, f.v_off = (x if f.h_align is None else 0.0), (y if f.v_align is None else 0.0)
        wrap = style.get(STYLE + "wrap") or "none"
        f.behind = style.get(STYLE + "run-through") == "background"
        f.wrap = {"none": "topAndBottom", "run-through": "none"}.get(wrap, "square")
        if f.behind:
            f.wrap = "none"
        f.sides = {"left": "left", "right": "right", "biggest": "largest"}.get(wrap, "both")
        top, bottom, left, right = (length(style.get(FO + "margin-" + edge, style.get(FO + "margin")), 0.0) or 0.0
                                    for edge in ("top", "bottom", "left", "right"))
        f.dist, f.apart = (top, bottom), (left, right)

    # --- tables ------------------------------------------------------------------------------------

    def table(self, el, depth: int) -> Table:
        style = self.style("table", el.get(TABLE + "style-name"))["other"]
        grid: list[float] = []
        rows_el: list = []  # (row element, header)

        rel: list[float] = []

        def collect(parent, header: bool):
            for child in parent:
                if child.tag == TABLE + "table-column":
                    col = self.style("table-column", child.get(TABLE + "style-name"))["other"]
                    width = length(col.get(STYLE + "column-width"), 0.0) or 0.0
                    share = (col.get(STYLE + "rel-column-width") or "").rstrip("*")
                    try:
                        repeat = min(max(int(child.get(TABLE + "number-columns-repeated") or 1), 1), 256)
                        share_value = float(share) if share else 0.0
                    except ValueError:
                        repeat, share_value = 1, 0.0
                    grid.extend([width] * repeat)
                    rel.extend([share_value] * repeat)
                elif child.tag in (TABLE + "table-columns", TABLE + "table-column-group", TABLE + "table-header-columns"):
                    collect(child, header)
                elif child.tag == TABLE + "table-row":
                    rows_el.append((child, header))
                elif child.tag in (TABLE + "table-rows", TABLE + "table-row-group"):
                    collect(child, header)
                elif child.tag == TABLE + "table-header-rows":
                    collect(child, True)

        collect(el, False)
        grid = grid[:256]
        total = length(style.get(STYLE + "width"), 0.0) or 0.0
        raw = self.find_style("table", el.get(TABLE + "style-name"))
        if raw is not None and raw["master"]:
            self.master_now = raw["master"]
        if not total and (percent(style.get(STYLE + "rel-width")) or not sum(grid)):
            # a width relative to the text area (style:rel-width), or none: the text area of the page style in use
            s = self.page_section(self.master_now)
            total = (s.page_width - s.left - s.right) * (percent(style.get(STYLE + "rel-width")) or 100.0) / 100.0
        if total and grid and not sum(grid) and sum(rel[:256]) > 0:
            grid = [total * r / sum(rel[:256]) for r in rel[:256]]
        if total and grid and sum(grid) and abs(sum(grid) - total) > 1:
            grid = [w * total / sum(grid) for w in grid]
        align = style.get(TABLE + "align") or "left"
        table = Table([], grid, length(style.get(FO + "margin-left"), 0.0) or 0.0,
                      {"center": "center", "right": "right"}.get(align, "left"), {},
                      {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0})
        if style.get(STYLE + "writing-mode") in ("rl-tb", "rl"):
            # LibreOffice says where such a table stands by the page's sides, the model by the side its rows start at
            table.rtl = True
            table.align = {"left": "right", "right": "left"}.get(table.align, table.align)
            if align == "right":
                table.indent = length(style.get(FO + "margin-right"), 0.0) or 0.0
        open_spans: dict[int, list] = {}  # grid column -> [rows still to cover, columns it spans]
        for tr, header in rows_el[:20000]:
            self.count()
            row_style = self.style("table-row", tr.get(TABLE + "style-name"))["other"]
            row = Row([], header=header)
            exact = length(row_style.get(STYLE + "row-height"))
            least = length(row_style.get(STYLE + "min-row-height"))
            if exact:
                row.height, row.exact = exact, True
            elif least:
                row.height = least
            row.cant_split = row_style.get(FO + "keep-together") == "always"
            column = 0
            skip = 0
            for tc in tr:
                if tc.tag not in (TABLE + "table-cell", TABLE + "covered-table-cell"):
                    continue
                try:
                    repeat = min(max(int(tc.get(TABLE + "number-columns-repeated") or 1), 1), 256)
                except ValueError:
                    repeat = 1
                for _ in range(repeat):
                    if column >= 256:
                        break
                    if tc.tag == TABLE + "covered-table-cell":
                        if skip > 0:
                            skip -= 1
                            column += 1
                            continue
                        span = open_spans.get(column)
                        if span is not None and span[0] > 0:
                            span[0] -= 1
                            cell = Cell([], sum(grid[column:column + span[1]]) or 72.0, span[1], "continue")
                            cell.borders = self.cell_borders(span[2])
                            cell.fill, cell.margins = span[3], span[4]
                            row.cells.append(cell)
                            skip = span[1] - 1
                        column += 1
                        continue
                    cs = self.style("table-cell", tc.get(TABLE + "style-name"))["other"]
                    try:
                        cols = min(max(int(tc.get(TABLE + "number-columns-spanned") or 1), 1), 256)
                        rows = min(max(int(tc.get(TABLE + "number-rows-spanned") or 1), 1), 20000)
                    except ValueError:
                        cols, rows = 1, 1
                    cell = Cell([], sum(grid[column:column + cols]) or 72.0, cols)
                    cell.borders = self.cell_borders(cs)
                    cell.fill = color(cs.get(FO + "background-color"))
                    cell.valign = {"middle": "center", "bottom": "bottom"}.get(cs.get(STYLE + "vertical-align") or "", "top")
                    pad = length(cs.get(FO + "padding"), 0.0) or 0.0
                    cell.margins = {e: length(cs.get(FO + "padding-" + e), pad) or 0.0 for e in ("top", "left", "bottom", "right")}
                    if rows > 1:
                        cell.vmerge = "restart"
                        open_spans[column] = [rows - 1, cols, cs, cell.fill, cell.margins]
                    else:
                        open_spans.pop(column, None)
                    way = cs.get(LOEXT + "writing-mode") or cs.get(STYLE + "writing-mode")
                    angle = (cs.get(STYLE + "rotation-angle") or "0").removesuffix("deg")
                    cell.turn = {"tb-rl": 90, "tb-rl90": 90, "bt-lr": 270}.get(way) or {"90": 270, "270": 90, "-90": 90}.get(angle, 0)
                    if way == "tb-lr" or (not cell.turn and angle.strip("0") not in ("", ".")):
                        self.doc.unsupported["rotated text in a table cell"] += 1
                    cell.blocks = self.blocks(tc, depth + 1)
                    # LibreOffice can leave an empty cell past the last column (where Word's table had a sliver of one)
                    if not (row.cells and 0 < len(grid) <= column) or any(
                            not isinstance(b, Paragraph) or b.items or b.anchors for b in cell.blocks):
                        row.cells.append(cell)
                    skip = cols - 1
                    column += 1
            if row.cells:
                table.rows.append(row)
        return table

    @staticmethod
    def cell_borders(cs: dict) -> dict:
        out = Reader.borders(cs)
        for edge in ("top", "left", "bottom", "right"):
            if edge in out:
                out[edge] = out[edge][:2] + (0.0,) + out[edge][3:]
            else:
                out[edge] = ("none", 0.0, 0.0, None)
        return out

    # --- pages -------------------------------------------------------------------------------------

    def page_section(self, master_name: str | None) -> Section:
        master = self.masters.get(master_name or "") or self.masters.get("Standard") or next(iter(self.masters.values()), None)
        s = Section()
        s.note_format, s.note_start, s.note_restart = self.note_rule
        if master is None:
            return s
        if master["section"] is not None:
            return master["section"]
        el = master["el"]
        layout = self.page_layouts.get(el.get(STYLE + "page-layout-name") or "")
        header_on = footer_on = False
        for child in el:
            if child.tag in (STYLE + "header", STYLE + "header-first", STYLE + "header-left") and child.get(STYLE + "display") != "false":
                header_on = True
            if child.tag in (STYLE + "footer", STYLE + "footer-first", STYLE + "footer-left") and child.get(STYLE + "display") != "false":
                footer_on = True
        if layout is not None:
            props = layout.find(STYLE + "page-layout-properties")
            if props is not None:
                s.page_format = _FORMATS.get(props.get(STYLE + "num-format"), "decimal")
                s.page_width = min(max(length(props.get(FO + "page-width"), 612.0) or 612.0, 72.0), 14400.0)
                s.page_height = min(max(length(props.get(FO + "page-height"), 792.0) or 792.0, 72.0), 14400.0)
                margin = length(props.get(FO + "margin"), None)
                s.top = length(props.get(FO + "margin-top"), margin if margin is not None else 72.0)
                s.bottom = length(props.get(FO + "margin-bottom"), margin if margin is not None else 72.0)
                s.left = length(props.get(FO + "margin-left"), margin if margin is not None else 72.0)
                s.right = length(props.get(FO + "margin-right"), margin if margin is not None else 72.0)
                s.gutter = length(props.get(LOEXT + "margin-gutter"),
                                  0.0) or 0.0
                cols = props.find(STYLE + "columns")
                if cols is not None:
                    try:
                        s.columns = max(1, min(int(cols.get(FO + "column-count") or 1), 12))
                    except ValueError:
                        s.columns = 1
                    s.column_space = length(cols.get(FO + "column-gap"), 36.0) or 0.0
                    s.column_widths = column_widths(cols, s.columns, s.page_width - s.left - s.right - s.gutter)
                if props.get(STYLE + "layout-grid-mode") in ("line", "both"):
                    s.grid_pitch = (length(props.get(STYLE + "layout-grid-base-height"), 0.0) or 0.0) + \
                        (length(props.get(STYLE + "layout-grid-ruby-height"), 0.0) or 0.0)
            # The header's distance from the page's edge is the page margin; the text starts below the header's
            # minimum height (the spacing below it is where its content may grow: Word's header pushes the text down).
            s.header, s.footer = s.top, s.bottom
            for which, attr in (("header-style", "top"), ("footer-style", "bottom")):
                hf = layout.find(STYLE + which)
                props = hf.find(STYLE + "header-footer-properties") if hf is not None else None
                on = header_on if attr == "top" else footer_on
                if props is not None and on:
                    height = length(props.get(FO + "min-height"), None)
                    if height is None:
                        height = (length(props.get(SVG + "height"), 0.0) or 0.0) - (length(
                            props.get(FO + "margin-bottom" if attr == "top" else FO + "margin-top"), 0.0) or 0.0)
                    setattr(s, attr, getattr(s, attr) + max(height, 0.0))
        if s.left + s.right + s.gutter > s.page_width - 36 or s.top + s.bottom > s.page_height - 36:
            s.left = s.right = s.top = s.bottom = 72.0
            s.gutter = 0.0
        s.left += s.gutter
        saved_auto, saved_resolved = self.auto, self.resolved
        self.auto, self.resolved = self.auto_styles, {}
        try:
            for child in el:
                name = child.tag[len(STYLE):] if child.tag.startswith(STYLE) else ""
                if not name.startswith(("header", "footer")) or child.get(STYLE + "display") == "false":
                    continue
                kind = "header" if name.startswith("header") else "footer"
                which = {"": "default", "-first": "first", "-left": "even"}.get(name[len(kind):], "default")
                blocks = self.blocks(child, MAX_DEPTH - 4)
                (s.headers if kind == "header" else s.footers)[which] = blocks
        finally:
            self.auto, self.resolved = saved_auto, saved_resolved
        if "first" in s.headers or "first" in s.footers:
            s.title_page = True
            for group in (s.headers, s.footers):
                if "first" not in group and "default" in group:
                    group["first"] = group["default"]
        if "even" in s.headers or "even" in s.footers:
            self.doc.even_and_odd = True
            for group in (s.headers, s.footers):
                if "even" not in group and "default" in group:
                    group["even"] = group["default"]
        if getattr(self, "line_numbers", None):
            s.line_numbers = self.line_numbers
        master["section"] = s
        return s

    def make_sections(self) -> None:
        """Sections from the master pages paragraphs name (a page break with a new page style) and from text:section
        elements with columns (counted; laid out in one column for now)."""
        blocks = self.doc.blocks
        starts = []  # (index of the block that starts a new master page, master name, page number)
        index_of = {id(b): k for k, b in enumerate(blocks)}
        first_master = None
        for kind, para, _end, master, page in self.sections:
            if kind != "master" or para is None:
                continue
            k = index_of.get(id(para))
            if k is None:
                continue  # inside a table, a note or a frame
            if (k == 0 or not starts and all(not isinstance(b, Paragraph) or not b.items for b in blocks[:k]) and k < 3) \
                    and first_master is None:
                first_master = (master, page)
                continue
            starts.append((k, master, page))
        current = first_master[0] if first_master else None
        section = self.copy_section(self.page_section(current), first_master[1] if first_master else None)
        inserted = 0
        for k, master, page in starts:
            k += inserted
            prev = blocks[k - 1] if k > 0 else None
            if not isinstance(prev, Paragraph) or prev.section is not None:
                rp = blocks[k].mark_rp if isinstance(blocks[k], Paragraph) else {}
                prev = Paragraph({}, [], rp)
                blocks.insert(k, prev)
                inserted += 1
            prev.section = section
            section = self.copy_section(self.page_section(master), page)
        self.doc.final_section = section
        for kind, first, last, cols, (count, balance) in (e for e in self.sections if e[0] == "columns"):
            self.column_section(first, last, cols, count, balance)

    def column_section(self, first, last, cols, count: int, balance: bool) -> None:
        """Text columns of a text:section: its blocks become a section of their own, with continuous breaks before
        and after it in the page style around it."""
        blocks = self.doc.blocks
        index_of = {id(b): k for k, b in enumerate(blocks)}
        k, end = index_of.get(id(first)), index_of.get(id(last))
        if k is None or end is None or end < k or any(isinstance(b, Paragraph) and b.section is not None
                                                      for b in blocks[k:end]):
            self.doc.unsupported["text columns"] += 1
            return
        if not isinstance(blocks[end], Paragraph) or blocks[end].section is not None:
            blocks.insert(end + 1, Paragraph({}, [], {}))  # a section ends with a paragraph
            end += 1
        base = next((b.section for b in blocks[end + 1:] if isinstance(b, Paragraph) and b.section is not None),
                    self.doc.final_section)
        import dataclasses
        width = base.page_width - base.left - base.right
        columned = dataclasses.replace(base, columns=count, column_space=length(cols.get(FO + "column-gap"), 36.0) or 0.0,
                                       column_widths=column_widths(cols, count, width), balance=balance,
                                       kind="continuous")
        prev = blocks[k - 1] if k > 0 else None
        if isinstance(prev, Paragraph) and prev.section is None:
            prev.section = dataclasses.replace(base)  # the page style's part before the columns
            base.kind = "continuous"
            base.page_start = None
        elif prev is not None and not isinstance(prev, Paragraph):
            blocks.insert(k, Paragraph({}, [], {}, section=dataclasses.replace(base)))
            end += 1
            base.kind = "continuous"
            base.page_start = None
        else:
            columned.kind = base.kind  # the columns start the page style's part
            base.kind = "continuous"
            base.page_start = None
        blocks[end].section = columned

    @staticmethod
    def copy_section(s: Section, page: int | None) -> Section:
        return Section(s.page_width, s.page_height, s.top, s.bottom, s.left, s.right, s.header, s.footer, 0.0, s.columns,
                       s.column_space, "nextPage", s.title_page, s.headers, s.footers, page, s.grid_pitch, s.line_numbers,
                       page_format=s.page_format, note_format=s.note_format, note_start=s.note_start, note_restart=s.note_restart)


def column_widths(cols, count: int, width: float) -> tuple:
    """((width, space after), ...) of style:column elements (ODF 17.12): each column's share of the width less
    its start and end indents; () when they are not all there (equal columns)."""
    own = cols.findall(STYLE + "column")
    if len(own) != count or count < 2:
        return ()
    shares = []
    for c in own:
        try:
            shares.append(float((c.get(STYLE + "rel-width") or "0").rstrip("*")))
        except ValueError:
            return ()
    total = sum(shares)
    if total <= 0:
        return ()
    out = []
    for k, c in enumerate(own):
        box = width * shares[k] / total
        start = length(c.get(FO + "start-indent"), 0.0) or 0.0
        end = length(c.get(FO + "end-indent"), 0.0) or 0.0
        after = end + ((length(own[k + 1].get(FO + "start-indent"), 0.0) or 0.0) if k + 1 < count else 0.0)
        out.append((max(box - start - end, 1.0), after))
    return tuple(out)


def read(path: str | Path) -> Document:
    """Reads an .odt file. Raises OfficeportError for files that are not OpenDocument texts or are damaged."""
    return Reader(path).read()
