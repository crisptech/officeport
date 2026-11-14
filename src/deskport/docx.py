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

from .errors import DeskportError
from .model import Cell, Document, Floating, Inline, Paragraph, Picture, Row, Section, Table
from .package import Package

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
V = "{urn:schemas-microsoft-com:vml}"
WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
STRICT_W = "{http://purl.oclc.org/ooxml/wordprocessingml/main}"
NW = len(W)

_FALSE = ("0", "false", "off")
_TOGGLES = ("b", "i", "caps", "smallCaps", "strike", "dstrike", "vanish", "rtl", "cs", "bCs", "iCs", "webHidden")
_PARA_FLAGS = ("keepNext", "keepLines", "pageBreakBefore", "widowControl", "contextualSpacing", "bidi", "snapToGrid")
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
    fill = el.get(W + "fill")
    return None if fill in (None, "auto") or len(fill) != 6 else fill


def _margins(el) -> dict:
    out = {}
    for child in el:
        name = {"start": "left", "end": "right"}.get(child.tag[NW:], child.tag[NW:])
        if name in ("top", "left", "bottom", "right") and child.get(W + "type") in (None, "dxa"):
            out[name] = _twips(child.get(W + "w"))
    return out


def format_number(n: int, fmt: str) -> str:
    """A counter as text in a numbering format (17.18.59), for the formats Latin documents use."""
    if fmt in ("lowerLetter", "upperLetter"):
        if n < 1:
            return ""
        s = chr(ord("a") + (n - 1) % 26) * ((n - 1) // 26 + 1)
        return s if fmt == "lowerLetter" else s.upper()
    if fmt in ("lowerRoman", "upperRoman"):
        if not 0 < n < 4000:
            return str(n)
        out = ""
        for value, digits in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"),
                              (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            while n >= value:
                out += digits
                n -= value
        return out if fmt == "lowerRoman" else out.upper()
    if fmt == "decimalZero":
        return f"{n:02d}"
    if fmt == "none":
        return ""
    return str(n)


class Reader:
    def __init__(self, path: str | Path):
        self.pkg = Package(path)
        self.doc = Document()
        self.theme: dict[str, str] = {}
        self.theme_lang = ""
        self.styles: dict[str, dict] = {}
        self.default_para = None
        self.defaults_pp: dict = {}
        self.defaults_rp: dict = {}
        self.nums: dict[str, dict] = {}
        self.abstracts: dict[str, dict] = {}
        self.counters: dict[str, list] = {}
        self.started: set = set()
        self.fields: list[dict] = []
        self.rels: dict[str, tuple[str, str]] = {}
        self._chains: dict = {}
        self._para_cache: dict = {}
        self._run_cache: dict = {}
        self.footnote_number = 0
        self.footnote_label = ""
        self.footnote_labels: dict[str, str] = {}
        self.default_table = None
        self.blocks_read = 0
        self.box_depth = 0

    # --- the parts ---------------------------------------------------------------------------------

    def read(self) -> Document:
        pkg = self.pkg
        try:
            main = "word/document.xml"
            for kind, target in pkg.rels("").values():
                if kind.endswith("/officeDocument"):
                    main = target
            if not pkg.has(main):
                raise DeskportError("Not a Word document (no main document part)")
            root = pkg.xml(main)
            if root.tag == STRICT_W + "document":
                raise DeskportError("Strict Open XML documents are not supported yet")
            body = root.find(W + "body")
            if body is None:
                raise DeskportError("Not a Word document (no body)")
            folder = main.rsplit("/", 1)[0] if "/" in main else ""
            self.rels = pkg.rels(main)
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
            for sid, style in self.styles.items():
                if style["type"] == "character" and sid.lower().replace(" ", "") == "linenumber":
                    self.doc.line_number_rp = {**self.defaults_rp, **self.chain(self.default_para)[1], **self.chain(sid)[1]}
            previous = None
            self.doc.blocks = self.blocks(body, None, 0)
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
            return self.doc
        except (KeyError, IndexError, AttributeError, TypeError, ValueError, RecursionError, MemoryError, OverflowError) as e:
            if os.environ.get("DESKPORT_DEBUG"):
                raise
            raise DeskportError(f"The document is damaged ({type(e).__name__})") from None
        finally:
            pkg.close()

    def read_settings(self, root) -> None:
        tab = root.find(W + "defaultTabStop")
        if tab is not None:
            self.doc.default_tab = max(_twips(tab.get(W + "val"), 36.0), 1.0)
        self.doc.even_and_odd = root.find(W + "evenAndOddHeaders") is not None and _on(root.find(W + "evenAndOddHeaders"))
        lang = root.find(W + "themeFontLang")
        if lang is not None:
            self.theme_lang = lang.get(W + "eastAsia") or ""
        self.doc.compat = 12
        for setting in root.iter(W + "compatSetting"):
            if setting.get(W + "name") == "compatibilityMode":
                self.doc.compat = _int(setting.get(W + "val"), 15)
        self.doc.add_spacing = root.find(f"{W}compat/{W}doNotUseHTMLParagraphAutoSpacing") is not None
        if root.find(W + "autoHyphenation") is not None and _on(root.find(W + "autoHyphenation")):
            self.doc.unsupported["automatic hyphenation"] += 1

    def read_font_table(self, root) -> None:
        for font in root.iter(W + "font"):
            alt, family = font.find(W + "altName"), font.find(W + "family")
            self.doc.font_table[font.get(W + "name") or ""] = {
                "alt": alt.get(W + "val") if alt is not None else "",
                "family": family.get(W + "val") if family is not None else ""}

    def read_theme(self, root) -> None:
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
                d["jc"] = {"start": "left", "end": "right", "distribute": "both"}.get(child.get(W + "val"), child.get(W + "val"))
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
            self.defaults_pp = self.ppr(pp)
        for style in root.iter(W + "style"):
            sid = style.get(W + "styleId")
            if sid is None:
                continue
            based = style.find(W + "basedOn")
            entry = {
                "type": style.get(W + "type") or "paragraph",
                "based": based.get(W + "val") if based is not None else None,
                "pp": self.ppr(style.find(W + "pPr")),
                "rp": self.rpr(style.find(W + "rPr")),
            }
            if entry["type"] == "table":
                tbl = style.find(W + "tblPr")
                entry["tbl"] = self.tblpr(tbl) if tbl is not None else {}
                if style.find(W + "tblStylePr") is not None:
                    entry["conditional"] = True
            self.styles[sid] = entry
            if style.get(W + "default") in ("1", "true", "on"):
                if entry["type"] == "paragraph":
                    self.default_para = sid
                elif entry["type"] == "table":
                    self.default_table = sid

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
            if self.styles[name].get("conditional"):
                out["conditional"] = True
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
        text = lvl["text"]
        if lvl["fmt"] == "bullet":
            return lvl, text
        for k in range(9):
            mark = f"%{k + 1}"
            if mark in text:
                other = levels.get(k, lvl)
                value = counters[k] if counters[k] is not None else other["start"]
                fmt = "decimal" if lvl["legal"] and k != ilvl else other["fmt"]
                if fmt not in ("decimal", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman", "decimalZero", "none"):
                    self.doc.unsupported[f"numbering format {fmt}"] += 1
                text = text.replace(mark, format_number(value, fmt))
        return lvl, text

    # --- sections ----------------------------------------------------------------------------------

    def section(self, el) -> Section:
        s = Section()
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
                if s.columns == 1 and len(child.findall(W + "col")) > 1:
                    s.columns = len(child.findall(W + "col"))
            elif name == "type":
                s.kind = child.get(W + "val") or "nextPage"
            elif name == "titlePg":
                s.title_page = _on(child)
            elif name == "pgNumType":
                if child.get(W + "start") is not None:
                    s.page_start = _int(child.get(W + "start"), 1)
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
        if s.columns > 1:
            self.doc.unsupported["text columns"] += 1
        if s.grid_pitch:
            self.doc.unsupported["lines snapped to the document grid"] += 1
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
        saved, saved_fields = self.rels, self.fields
        self.rels, self.fields = self.pkg.rels(part), []
        try:
            return self.blocks(self.pkg.xml(part), None, 0)
        finally:
            self.rels, self.fields = saved, saved_fields

    def read_footnotes(self, part: str) -> None:
        saved, saved_fields = self.rels, self.fields
        self.rels, self.fields = self.pkg.rels(part), []
        try:
            for note in self.pkg.xml(part).iter(W + "footnote"):
                if note.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                self.footnote_label = self.footnote_labels.get(note.get(W + "id"), "")
                self.doc.footnotes[note.get(W + "id")] = self.blocks(note, None, 0)
        finally:
            self.rels, self.fields = saved, saved_fields

    # --- blocks ------------------------------------------------------------------------------------

    def blocks(self, parent, table_style: dict | None, depth: int) -> list:
        out: list = []
        framed = None  # (frame properties, Floating): a text frame waiting for the paragraph it is anchored to
        for el in parent:
            tag = el.tag
            if tag == W + "p":
                para = self.paragraph(el, table_style)
                frame = para.pp.get("frame")
                if frame and frame.get("yAlign") == "bottom" and "y" not in frame:
                    # A frame at the foot of the text area (17.3.1.11): out of the flow, anchored
                    # to the paragraph after it; neighbours with the same frame share it.
                    if framed is not None and framed[0] == frame:
                        framed[1].blocks.append(para)
                    else:
                        if framed is not None:
                            out.append(Paragraph({}, [Inline("anchor", "", para.mark_rp, framed[1])], para.mark_rp))
                        framed = (frame, Floating(
                            _twips(frame.get("w")), 0.0, "textbox", {"page": "page", "margin": "margin"}.get(frame.get("hAnchor"), "column"),
                            _twips(frame.get("x")), frame.get("xAlign"), "margin", 0.0, "bottom", blocks=[para], insets=(0.0, 0.0, 0.0, 0.0)))
                else:
                    if frame:
                        self.doc.unsupported["text frame (framePr)"] += 1
                    if framed is not None:
                        para.items.insert(0, Inline("anchor", "", para.mark_rp, framed[1]))
                        framed = None
                    out.append(para)
            elif tag == W + "tbl":
                if depth >= MAX_TABLE_DEPTH:
                    self.doc.unsupported["tables nested too deeply"] += 1
                    continue
                table = self.table(el, depth)
                if table.rows:
                    out.append(table)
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
            elif tag.startswith(M):
                self.doc.unsupported["mathematics"] += 1
            self.blocks_read += 1
            if self.blocks_read > MAX_BLOCKS:
                raise DeskportError("The document has too many paragraphs")
        if framed is not None:
            rp = framed[1].blocks[0].mark_rp
            out.append(Paragraph({}, [Inline("anchor", "", rp, framed[1])], rp))
        return out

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
        lvl, label = None, ""
        if pp.get("num_id") not in (None, "0"):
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
        return pp, rp, lvl, label

    def paragraph(self, el, table_style: dict | None) -> Paragraph:
        ppr_el = el.find(W + "pPr")
        direct = self.ppr(ppr_el)
        pp, base_rp, lvl, label = self.paragraph_props(direct, table_style)
        mark_rp = self.run_props(base_rp, self.rpr(ppr_el.find(W + "rPr")) if ppr_el is not None else {})
        para = Paragraph(pp, [], mark_rp)
        if pp.get("bidi"):
            self.doc.unsupported["right-to-left paragraph"] += 1
        if lvl is not None:
            label_rp = self.run_props(mark_rp, {k: v for k, v in lvl["rp"].items()}) if lvl["rp"] else mark_rp
            if label_rp.get("u") and not lvl["rp"].get("u"):
                label_rp = {**label_rp, "u": False}
            para.label = Inline("t", label, label_rp, (lvl["suff"], lvl["jc"]))
        if ppr_el is not None:
            sect = ppr_el.find(W + "sectPr")
            if sect is not None:
                para.section = self.section(sect)
        self.inlines(el, para.items, base_rp)
        return para

    def hidden(self) -> bool:
        """Inside a field's instructions, or inside the stored result of a field we compute."""
        return any(f["state"] == "instr" or f.get("skip") for f in self.fields)

    def add_text(self, out: list, text: str, rp: dict) -> None:
        if not text or self.hidden() or rp.get("vanish"):
            return
        if out and out[-1].kind == "t" and out[-1].rp is rp:
            out[-1].text += text
        else:
            out.append(Inline("t", text, rp))

    def field_kind(self, instr: str) -> str:
        words = instr.split()
        return words[0].upper() if words else ""

    def inlines(self, parent, out: list, base_rp: dict) -> None:
        for el in parent:
            tag = el.tag
            if tag == W + "r":
                self.run(el, out, base_rp)
            elif tag in (W + "hyperlink", W + "smartTag", W + "ins", W + "moveTo", W + "customXml", W + "dir", W + "bdo"):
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
                        out.append(Inline("page" if kind == "PAGE" else "pages", "1", rp))
                else:
                    self.inlines(el, out, base_rp)
            elif tag == MC + "AlternateContent":
                choice = el.find(MC + "Choice")
                if choice is None:
                    choice = el.find(MC + "Fallback")
                if choice is not None:
                    self.inlines(choice, out, base_rp)
            elif tag.startswith(M):
                self.doc.unsupported["mathematics"] += 1
                self.add_text(out, "".join(t.text or "" for t in el.iter(M + "t")), base_rp)

    def run(self, el, out: list, base_rp: dict) -> None:
        rp = self.run_props(base_rp, self.rpr(el.find(W + "rPr")))
        for child in el:
            tag = child.tag
            if tag == W + "t":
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
                    if name in ("PAGE", "NUMPAGES", "SECTIONPAGES"):
                        if not self.hidden():
                            out.append(Inline("page" if name == "PAGE" else "pages", "1", rp))
                        field["skip"] = True
                    elif not name:
                        field["skip"] = True  # a field without instructions shows nothing in Word
                elif kind == "end" and self.fields:
                    field = self.fields.pop()
                    name = self.field_kind(field["instr"])
                    if field["state"] == "instr" and name in ("PAGE", "NUMPAGES", "SECTIONPAGES") and not self.hidden():
                        out.append(Inline("page" if name == "PAGE" else "pages", "1", rp))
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
                    self.add_text(out, chr(code), sym_rp)
            elif tag == W + "drawing":
                self.drawing(child, out, rp)
            elif tag in (W + "pict", W + "object"):
                self.vml(child, out, rp)
            elif tag == W + "footnoteReference":
                self.footnote_number += 1
                label = str(self.footnote_number)
                self.footnote_labels[child.get(W + "id")] = label
                out.append(Inline("fn", label, rp, child.get(W + "id")))
            elif tag == W + "footnoteRef":
                self.add_text(out, self.footnote_label, rp)
            elif tag == W + "endnoteReference":
                self.doc.unsupported["endnotes"] += 1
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
        part = None
        kind = "picture"
        blip = next(inline.iter(A + "blip"), None)
        if blip is not None:
            target = self.rels.get(blip.get(R + "embed") or "")
            part = target[1] if target else None
        else:
            geometry = next(inline.iter(A + "prstGeom"), None)
            if geometry is not None and geometry.get("prst") in ("line", "straightConnector1"):
                kind = "line"
            else:
                kind = "box"
                self.doc.unsupported["inline chart, diagram or shape (drawn as a box)"] += 1
        if 0 <= width < 14400 and 0 <= height < 14400:
            out.append(Inline("img", "￼", rp, Picture(width, height, part, kind)))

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
        f.behind = el.get("behindDoc") in ("1", "true")
        f.dist = (emu(el.get("distT")), emu(el.get("distB")))
        box = next(el.iter(W + "txbxContent"), None)
        blip = next(el.iter(A + "blip"), None)
        if box is not None:
            f.kind = "textbox"
            body = next(el.iter(WPS + "bodyPr"), None)
            upright = True
            if body is not None:
                f.insets = (emu(body.get("lIns"), 7.2), emu(body.get("tIns"), 3.6), emu(body.get("rIns"), 7.2),
                            emu(body.get("bIns"), 3.6))
                f.valign = {"ctr": "center", "b": "bottom"}.get(body.get("anchor"), "top")
                upright = body.get("vert") in (None, "horz") and body.get("rot") in (None, "0")
            if not upright:
                self.doc.unsupported["text box with turned text (not drawn)"] += 1
            elif self.box_depth < 3:
                saved, self.fields = self.fields, []
                self.box_depth += 1
                try:
                    f.blocks = self.blocks(box, None, MAX_TABLE_DEPTH - 3)
                finally:
                    self.fields = saved
                    self.box_depth -= 1
        elif blip is not None:
            f.kind = "picture"
            target = self.rels.get(blip.get(R + "embed") or "")
            f.part = target[1] if target else None
        else:
            geometry = next(el.iter(A + "prstGeom"), None)
            if geometry is not None and geometry.get("prst") in ("line", "straightConnector1"):
                f.kind = "line"
            else:
                self.doc.unsupported["floating shape or chart (not drawn)"] += 1
        out.append(Inline("anchor", "", rp, f))

    def vml(self, el, out: list, rp: dict) -> None:
        if next(el.iter(W + "txbxContent"), None) is not None:
            self.doc.unsupported["text box"] += 1
            return
        for shape in el.iter():
            if shape.tag in (V + "shape", V + "rect", V + "line", V + "group", V + "oval", V + "roundrect"):
                style = dict(item.split(":", 1) for item in (shape.get("style") or "").replace(" ", "").split(";") if ":" in item)
                if style.get("position") == "absolute":
                    self.doc.unsupported["floating picture or shape (VML)"] += 1
                    return
                size = []
                for key in ("width", "height"):
                    value = style.get(key, "")
                    try:
                        unit = {"pt": 1.0, "in": 72.0, "cm": 28.3465, "mm": 2.83465, "px": 0.75}[value[-2:]]
                        size.append(float(value[:-2]) * unit)
                    except (KeyError, ValueError):
                        size.append(0.0)
                if 0 < size[0] < 14400 and 0 < size[1] < 14400:
                    image = next(shape.iter(V + "imagedata"), None)
                    target = self.rels.get(image.get(R + "id") or "") if image is not None else None
                    out.append(Inline("img", "￼", rp, Picture(size[0], size[1], target[1] if target else None)))
                return

    # --- tables ------------------------------------------------------------------------------------

    def tblpr(self, el) -> dict:
        d: dict = {}
        for child in el:
            name = child.tag[NW:] if child.tag.startswith(W) else ""
            if name == "tblStyle":
                d["style"] = child.get(W + "val")
            elif name == "tblInd" and child.get(W + "type") in (None, "dxa"):
                d["indent"] = _twips(child.get(W + "w"))
            elif name == "jc":
                d["align"] = {"start": "left", "end": "right"}.get(child.get(W + "val"), child.get(W + "val"))
            elif name == "tblBorders":
                d["borders"] = _borders(child)
            elif name == "tblCellMar":
                d["margins"] = _margins(child)
            elif name == "tblpPr":
                d["floating"] = True
        return d

    def table(self, el, depth: int) -> Table:
        own = self.tblpr(el.find(W + "tblPr")) if el.find(W + "tblPr") is not None else {}
        style_id = own.get("style") or self.default_table
        style = self.table_chain(style_id)
        if style.get("conditional"):
            self.doc.unsupported["table style: conditional formatting"] += 1
        if own.get("floating"):
            self.doc.unsupported["floating table"] += 1
        spp, srp = self.chain(style_id) if style_id in self.styles else ({}, {})
        inherited = {"pp": spp, "rp": srp} if (spp or srp) else None
        if inherited is not None:
            inherited = self._chains.setdefault(("tbl", style_id), inherited)
        grid = [_twips(col.get(W + "w")) for col in el.findall(f"{W}tblGrid/{W}gridCol")][:256]
        table = Table([], grid, own.get("indent", style.get("indent", 0.0)), own.get("align", style.get("align", "left")),
                      {**style.get("borders", {}), **own.get("borders", {})},
                      {"left": 5.4, "right": 5.4, "top": 0.0, "bottom": 0.0, **style.get("margins", {}), **own.get("margins", {})})
        for tr in el:
            if tr.tag == W + "sdt":
                tr = next(tr.iter(W + "tr"), None)
            if tr is None or tr.tag != W + "tr":
                continue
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
                        if row.header:
                            self.doc.unsupported["table header rows repeated on each page"] += 1
                    elif name == "gridBefore":
                        skip = _int(child.get(W + "val"))
            row.before = sum(grid[:skip])
            column = skip
            for tc in tr:
                if tc.tag == W + "sdt":
                    tc = next(tc.iter(W + "tc"), None)
                if tc is None or tc.tag != W + "tc":
                    continue
                cell = Cell([], 0.0)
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
                            cell.borders = _borders(child)
                        elif name == "shd":
                            cell.fill = _fill(child)
                        elif name == "vAlign":
                            cell.valign = child.get(W + "val") or "top"
                        elif name == "tcMar":
                            cell.margins = _margins(child)
                        elif name == "textDirection":
                            self.doc.unsupported["rotated text in a table cell"] += 1
                from_grid = sum(grid[column:column + cell.span])
                cell.width = from_grid if from_grid > 0 else (width or 72.0)
                column += cell.span
                if cell.vmerge:
                    self.doc.unsupported["vertically merged cells"] += 1
                cell.blocks = self.blocks(tc, inherited, depth + 1)
                row.cells.append(cell)
            if row.cells:
                table.rows.append(row)
        return table


def read(path: str | Path) -> Document:
    """Reads a .docx file. Raises DeskportError for files that are not Word documents or are damaged."""
    return Reader(path).read()
