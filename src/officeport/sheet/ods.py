"""OpenDocument spreadsheets (.ods, OpenDocument 1.3 Part 3, section 9 tables and 16 styles): read and written."""

from __future__ import annotations

import datetime as dt
import math
import re
import zipfile
from bisect import bisect_right
from dataclasses import replace
from pathlib import Path
from xml.etree import ElementTree as ET

from ..errors import OfficeportError
from ..package import Package
from . import (
    calc,
    condwrite,
    filters,
    hfcode,
    links,
    notes,
    numfmt,
    odscf,
    odsprint,
    outline,
    protection,
    rowheight,
    validation,
    xmlio,
)
from . import formula as fx
from .model import (
    MAX_CELLS,
    MAX_COLS,
    MAX_ROWS,
    MAX_RUNS,
    RICH,
    Align,
    Border,
    Cell,
    Fill,
    Font,
    Name,
    Note,
    Page,
    Sheet,
    Side,
    Style,
    StyleTable,
    Workbook,
    col_letter,
    col_number,
)

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "number": "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "of": "urn:oasis:names:tc:opendocument:xmlns:of:1.2",
    "ooo": "http://openoffice.org/2004/office",  # the settings' names start with it
    "config": "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
    "calcext": "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
}
MIME = "application/vnd.oasis.opendocument.spreadsheet"
MAX_REPEAT_FILLED = 1_000_000  # a repeated cell with a value or a style is made this many times at most


def _q(prefix: str, tag: str) -> str:
    return f"{{{NS[prefix]}}}{tag}"


T = {k: _q("table", k) for k in ("table", "table-row", "table-cell", "covered-table-cell", "table-column",
                                   "table-columns", "table-header-columns", "table-column-group", "table-rows",
                                   "table-header-rows", "table-row-group", "named-range", "named-expression",
                                   "content-validations", "database-range")}
_GROUPS = (T["table-row-group"], T["table-column-group"])
A = {k: _q("table", k) for k in ("name", "style-name", "number-columns-repeated", "number-rows-repeated",
                                  "number-columns-spanned", "number-rows-spanned", "formula", "visibility",
                                  "default-cell-style-name", "cell-range-address", "expression", "display",
                                  "base-cell-address", "number-matrix-columns-spanned", "number-matrix-rows-spanned",
                                  "content-validation-name")}
_PRINT, _PRINT_RANGES = _q("table", "print"), _q("table", "print-ranges")
O = {k: _q("office", k) for k in ("value-type", "value", "date-value", "time-value", "boolean-value", "string-value")}


# ---- lengths

_LEN = re.compile(r"\s*(-?[\d.]+)\s*(cm|mm|in|pt|pc|px|inch)?\s*$")
_PT = {"cm": 72 / 2.54, "mm": 72 / 25.4, "in": 72.0, "inch": 72.0, "pt": 1.0, "pc": 12.0, "px": 0.75, None: 1.0}


def length(v: str | None) -> float | None:
    """An OpenDocument length in points."""
    m = _LEN.match(v or "")
    if not m:
        return None
    try:
        x = float(m.group(1)) * _PT[m.group(2)]
    except ValueError:
        return None
    return x if math.isfinite(x) else None


def _color(v: str | None) -> str | None:
    if v and re.fullmatch(r"#[0-9A-Fa-f]{6}", v):
        return v[1:].upper()
    return None


# ---- reading

def _attrs(el) -> dict:
    return {xmlio.local(k): v for k, v in el.attrib.items()}


class _Styles:
    """Cell, column, row, table and data styles by name, with parents."""

    def __init__(self):
        self.cell: dict[str, ET.Element] = {}
        self.maps: dict[str, list] = {}  # cell style -> its style:map conditions
        self.column: dict[str, float] = {}
        self.column_break: set = set()  # column styles that start a page (fo:break-before="page")
        self.row: dict[str, tuple] = {}
        self.table: dict[str, bool] = {}
        self.tab: dict[str, str | None] = {}  # its tab's colour
        self.data: dict[str, ET.Element] = {}
        self.default_cell: ET.Element | None = None
        self.fonts: dict[str, str] = {}
        self.page_layouts: dict[str, ET.Element] = {}
        self.master_layout: dict[str, str] = {}
        self.master_el: dict[str, ET.Element] = {}
        self.table_master: dict[str, str] = {}
        self.text: dict[str, ET.Element] = {}  # the styles of spans
        self.cache: dict[str, int] = {}

    def add(self, root) -> None:
        for el in root.iter():
            tag = xmlio.local(el.tag)
            if tag == "font-face":
                a = _attrs(el)
                if a.get("name"):
                    self.fonts[a["name"]] = (a.get("font-family") or a["name"]).strip("'\"")
            elif tag == "default-style" and _attrs(el).get("family") == "table-cell":
                self.default_cell = el
            elif tag == "style":
                a = _attrs(el)
                name, family = a.get("name"), a.get("family")
                if not name:
                    continue
                if family == "table-cell":
                    self.cell[name] = el
                    maps = el.findall(_q("style", "map"))
                    if maps:
                        self.maps[name] = maps
                elif family == "text":
                    self.text[name] = el
                elif family == "table-column":
                    p = el.find(_q("style", "table-column-properties"))
                    w = length(p.get(_q("style", "column-width"))) if p is not None else None
                    if w is not None:
                        self.column[name] = w
                    if p is not None and p.get(_q("fo", "break-before")) == "page":
                        self.column_break.add(name)
                elif family == "table-row":
                    p = el.find(_q("style", "table-row-properties"))
                    if p is not None:
                        h = length(p.get(_q("style", "row-height")))
                        optimal = p.get(_q("style", "use-optimal-row-height")) == "true"
                        self.row[name] = (h, optimal, p.get(_q("fo", "break-before")) == "page")
                elif family == "table":
                    p = el.find(_q("style", "table-properties"))
                    self.table[name] = p is None or p.get(_q("table", "display")) != "false"
                    if p is not None:
                        self.tab[name] = _color(next((v for k, v in p.attrib.items() if k.endswith("}tab-color")), None))
                    if a.get("master-page-name"):
                        self.table_master[name] = a["master-page-name"]
            elif tag in ("number-style", "currency-style", "percentage-style", "date-style", "time-style",
                         "boolean-style", "text-style"):
                name = _attrs(el).get("name")
                if name:
                    self.data[name] = el
            elif tag == "page-layout":
                name = _attrs(el).get("name")
                if name:
                    self.page_layouts[name] = el
            elif tag == "master-page":
                a = _attrs(el)
                if a.get("name"):
                    self.master_layout[a["name"]] = a.get("page-layout-name", "")
                    self.master_el[a["name"]] = el

    def _chain(self, name: str | None) -> list:
        """The style and its parents, nearest last, the default style first."""
        chain, seen = [], set()
        while name and name in self.cell and name not in seen and len(chain) < 16:
            seen.add(name)
            el = self.cell[name]
            chain.append(el)
            name = el.get(_q("style", "parent-style-name"))
        if "Default" in self.cell and "Default" not in seen:
            chain.append(self.cell["Default"])
        if self.default_cell is not None:
            chain.append(self.default_cell)
        return chain[::-1]

    def span_font(self, name: str | None, around: Font) -> Font:
        """The font of a span: what its style and the style's parents say, over the font around it."""
        chain, seen = [], set()
        while name and name in self.text and name not in seen and len(chain) < 16:
            seen.add(name)
            chain.append(self.text[name])
            name = self.text[name].get(_q("style", "parent-style-name"))
        props: dict[str, str] = {}
        for el in reversed(chain):
            for child in el:
                if xmlio.local(child.tag) == "text-properties":
                    props.update(_attrs(child))
        return replace(around, **_font_said(props, self))

    def style(self, name: str | None, table: StyleTable) -> int:
        key = name or ""
        got = self.cache.get(key)
        if got is not None:
            return got
        props: dict[str, str] = {}
        data_style = None
        for el in self._chain(name):
            ds = el.get(_q("style", "data-style-name"))
            if ds:
                data_style = ds
            for child in el:
                if xmlio.local(child.tag) in ("text-properties", "table-cell-properties", "paragraph-properties"):
                    props.update(_attrs(child))
        st = _make_style(props, self, data_style)
        i = self.cache[key] = table.index(st)
        return i


_BORDER_STYLE = {("solid", 0): "hair", ("solid", 1): "thin", ("solid", 2): "medium", ("solid", 3): "thick",
                 ("dashed", 1): "dashed", ("dashed", 2): "mediumDashed", ("dotted", 1): "dotted",
                 ("dotted", 2): "dotted", ("dash-dot", 1): "dashDot", ("dash-dot", 2): "mediumDashDot",
                 ("dash-dot-dot", 1): "dashDotDot", ("dash-dot-dot", 2): "mediumDashDotDot",
                 ("double", 1): "double", ("double", 2): "double", ("double", 3): "double"}


def _side(v: str | None) -> Side | None:
    if not v or v.strip() == "none":
        return None
    parts = v.split()
    width, kind, color = 0.75, "solid", None
    for p in parts:
        if p.startswith("#"):
            color = _color(p)
        elif p in ("solid", "dashed", "dotted", "double", "dash-dot", "dash-dot-dot", "fine-dashed", "dot-dash",
                   "long-dash", "groove", "ridge", "inset", "outset", "hidden", "none"):
            kind = p
        else:
            w = length(p)
            if w is not None:
                width = w
    if kind in ("none", "hidden"):
        return None
    kind = {"fine-dashed": "dashed", "long-dash": "dashed", "dot-dash": "dash-dot"}.get(kind, kind)
    if kind not in ("dashed", "dotted", "double", "dash-dot", "dash-dot-dot"):
        kind = "solid"
    level = 0 if width < 0.5 else 1 if width < 1.25 else 2 if width < 2.25 else 3
    return Side(_BORDER_STYLE.get((kind, level), _BORDER_STYLE.get((kind, 1), "thin")), color)


def _font_said(p: dict, styles: _Styles) -> dict:
    """The Font fields that text properties state."""
    said: dict = {}
    name = p.get("font-name") or p.get("font-family")
    if name:
        said["name"] = styles.fonts.get(name, name).strip("'\"")
    size = length(p.get("font-size"))
    if size:
        said["size"] = size
    pos = (p.get("text-position") or "").split()
    if pos:
        vert = None
        if pos[0] in ("super", "sub") or (pos[0].rstrip("%").lstrip("-").replace(".", "").isdigit()
                                          and pos[0] not in ("0%", "0")):
            vert = "subscript" if pos[0] == "sub" or pos[0].startswith("-") else "superscript"
        said["vert"] = vert
    under = p.get("text-underline-style")
    if under:
        said["underline"] = None if under == "none" else ("double" if p.get("text-underline-type") == "double" else "single")
    if "font-weight" in p:
        said["bold"] = p["font-weight"] in ("bold", "600", "700", "800", "900")
    if "font-style" in p:
        said["italic"] = p["font-style"] in ("italic", "oblique")
    if "text-line-through-style" in p:
        said["strike"] = p["text-line-through-style"] != "none"
    if "color" in p:
        said["color"] = _color(p["color"])
    if p.get("use-window-font-color") == "true":
        said["color"] = None
    return said


def _make_style(p: dict, styles: _Styles, data_style: str | None) -> Style:
    font = Font(**{"name": "Liberation Sans", "size": 10.0, **_font_said(p, styles)})
    bg = _color(p.get("background-color"))
    fill = Fill("solid", bg) if bg else None
    sides = {}
    every = p.get("border")
    for side, key in (("left", "border-left"), ("right", "border-right"), ("top", "border-top"),
                      ("bottom", "border-bottom")):
        s = _side(p.get(key, every))
        if s:
            sides[side] = s
    up, down = _side(p.get("diagonal-bl-tr")), _side(p.get("diagonal-tl-br"))
    if up or down:
        sides["diagonal"] = up or down
    border = Border(**sides, diagonal_up=bool(up), diagonal_down=bool(down)) if sides else None
    h = {"start": "left", "left": "left", "center": "center", "end": "right", "right": "right",
         "justify": "justify"}.get(p.get("text-align") or "")
    if p.get("text-align-source") == "value-type" and p.get("text-align") is None:
        h = None
    v = {"top": "top", "middle": "center", "bottom": None, "automatic": None}.get(p.get("vertical-align") or "")
    indent_pt = length(p.get("margin-left")) or 0
    try:
        rot = int(float(p.get("rotation-angle") or 0)) % 360
    except ValueError:
        rot = 0
    rotation = rot if rot <= 90 else (360 - rot + 90 if rot >= 270 else 0)
    if (p.get("direction") == "ttb"):
        rotation = 255
    align = Align(horizontal=h, vertical=v, wrap=p.get("wrap-option") == "wrap", indent=min(round(indent_pt / 9), 250),
                  rotation=rotation, shrink=p.get("shrink-to-fit") == "true")
    if align == Align():
        align = None
    protect = p.get("cell-protect") or "protected"
    code = numfmt.from_ods(styles.data, data_style) if data_style else "General"
    return Style(font=font, fill=fill, border=border, align=align, numfmt=code,
                 locked="protected" in protect, hidden="hidden" in protect or "formula-hidden" in protect)


def read(path: str | Path) -> Workbook:
    pkg = Package(path)
    try:
        return _read(pkg)
    finally:
        pkg.close()


def _read(pkg: Package) -> Workbook:
    if pkg.has("mimetype"):
        mime = pkg.read("mimetype").decode("ascii", "replace").strip()
        if mime not in (MIME, "application/vnd.oasis.opendocument.spreadsheet-template"):
            raise OfficeportError("Not an OpenDocument spreadsheet")
    if not pkg.has("content.xml"):
        raise OfficeportError("Not an OpenDocument spreadsheet: content.xml is missing")
    wb = Workbook()
    table = StyleTable(wb)
    styles = _Styles()
    if pkg.has("styles.xml"):
        styles.add(pkg.xml("styles.xml"))
    if any(n.startswith(("basic/", "scripts/")) for n in pkg.members):
        wb.note("Macros left out")
    default = styles.style(None, table)
    if default:  # the document's default cell style is the workbook's style 0
        wb.styles[0], wb.styles[default] = wb.styles[default], wb.styles[0]
        table.index_of = {s: i for i, s in enumerate(wb.styles)}
        styles.cache.clear()
    views, shown = _settings(pkg)
    info = pkg.members["content.xml"]
    cells = [0]
    state = {"sheet": None, "row": 0, "in_table": 0}
    auto_done = False
    stack = []
    rules: dict = {}  # table:content-validation by name
    pictures = None  # odspictures.Pictures, once a sheet has a frame
    graphic: list = []  # the elements that hold graphic styles
    prints: list = []  # odsprint.Read of each sheet
    rules_told = (False, False)
    framed = False  # a drawn object has begun since the last row: rows are searched only then
    for ev, el in xmlio.stream(pkg.zip, info):
        tag = el.tag
        if ev == "start":
            stack.append(el)
            if tag in _DRAWN:
                framed = True
            elif tag == T["table"]:
                if not auto_done:
                    auto_done = True
                    auto = next((e for e in stack[0] if xmlio.local(e.tag) == "automatic-styles"), None)
                    if auto is not None:
                        styles.add(auto)
                        graphic.append(auto)
                        styles.cache.clear()
                    fonts = next((e for e in stack[0] if xmlio.local(e.tag) == "font-face-decls"), None)
                    if fonts is not None:
                        styles.add(fonts)
                        graphic.append(fonts)
                name = el.get(A["name"]) or f"Sheet{len(wb.sheets) + 1}"
                sheet = Sheet(name=name)
                ts = el.get(A["style-name"])
                if ts and not styles.table.get(ts, True):
                    sheet.state = "hidden"
                sheet.tab_color = styles.tab.get(ts or "")
                groups = (outline.Read(), outline.Read())  # of the columns, of the rows
                sheet.col_outline, sheet.row_outline = groups[0].o, groups[1].o
                state["groups"] = groups
                sheet.page = _page(styles, styles.table_master.get(ts or "", "Default"), wb.styles[0].font)
                state.update(sheet=sheet, row=0, col=0, ruled={}, in_table=state["in_table"] + 1, col_styles=[], optimal=0, mapped={}, edges={}, foot=None,
                             calcext=False, attrs=dict(el.attrib))  # the rows clear the element's own
                if state["in_table"] > 1:
                    raise OfficeportError("Tables inside table cells are not read")
                wb.sheets.append(sheet)
                prints.append(odsprint.Read(el.get(_PRINT_RANGES), el.get(_PRINT) != "false"))
            elif tag in _GROUPS and state["in_table"]:
                state["groups"][tag == _GROUPS[0]].begin(el.get(A["display"]) != "false")
            elif tag == _q("office", "spreadsheet"):
                if el.get(_q("table", "structure-protected")) == "true":
                    wb.locked = True
                    if el.get(_q("table", "protection-key")):
                        wb.note(protection.BOOK)
            elif tag == T["table-header-rows"] or tag == T["table-header-columns"]:
                state["titles"] = state.get("row" if tag == T["table-header-rows"] else "col", 0)
            continue
        stack.pop()
        sheet = state["sheet"]
        if tag == T["table-column"] and sheet is not None:
            n = _repeat(el.get(A["number-columns-repeated"]))
            w = styles.column.get(el.get(A["style-name"]) or "")
            hidden = el.get(A["visibility"]) in ("collapse", "filter") or state["groups"][0].hidden
            ds = el.get(A["default-cell-style-name"])
            if ds:
                state["col_styles"].append((state.get("col", 0), state.get("col", 0) + n, ds))
            st = styles.style(ds, table) if ds and ds != "Default" else 0
            c0 = state.get("col", 0)
            if (el.get(A["style-name"]) or "") in styles.column_break and 0 < c0 < MAX_COLS:
                sheet.page.col_breaks = (*sheet.page.col_breaks, c0)[:1026]
            if n > 1024 and c0 + n >= MAX_COLS - 1 and not hidden:  # the rest of the sheet
                if w is not None:
                    sheet.default_width = w
                state["col"] = MAX_COLS
            else:
                state["groups"][0].add(c0, min(c0 + n, MAX_COLS) - 1)
                for c in range(c0, min(c0 + n, MAX_COLS)):
                    if w is not None:
                        sheet.col_widths[c] = w
                    if hidden:
                        sheet.col_hidden.add(c)
                    if st:
                        sheet.col_styles[c] = st
                state["col"] = c0 + n
        elif (tag == T["table-header-rows"] or tag == T["table-header-columns"]) and sheet is not None and state["in_table"]:
            rows = tag == T["table-header-rows"]
            prints[-1].titles(rows, state["titles"], state["row" if rows else "col"])
        elif tag in _GROUPS and sheet is not None and state["in_table"]:
            rows = tag == _GROUPS[0]
            state["groups"][rows].end(state["row" if rows else "col"], MAX_ROWS if rows else MAX_COLS)
        elif tag == T["table-row"] and sheet is not None:
            n = _repeat(el.get(A["number-rows-repeated"]))
            r0 = state["row"]
            rs = styles.row.get(el.get(A["style-name"]) or "")
            if rs is not None and rs[2] and 0 < r0 < MAX_ROWS and len(sheet.page.row_breaks) < 1026:
                sheet.page.row_breaks = (*sheet.page.row_breaks, r0)
            if r0 < 65536:
                state["optimal"] += min(n, 65536) if (rs is None or rs[1]) else -min(n, 65536)
            hidden = el.get(A["visibility"]) in ("collapse", "filter") or state["groups"][1].hidden
            state["groups"][1].add(r0, min(r0 + n, MAX_ROWS) - 1)
            rich: dict = {}
            mapped: list = []
            said: dict = {}  # column -> Note
            ruled: list = []  # [first column, last column, name] of the cells with a validation
            edge: list = []  # the formatted empty cells that run to the sheet's right edge
            row_cells, spans, linked = _row_cells(el, styles, table, wb, state["col_styles"], r0, rich, mapped, said, ruled, edge)
            if (n > 65536 or n > 1024 and r0 + n >= MAX_ROWS) and all(x.kind is None and x.formula is None for x in row_cells.values()):
                # formatted empty rows to the sheet's end: formatting of the columns, not cells
                state["foot"] = (r0, n, [(c, c + 1, x.style) for c, x in row_cells.items()] + edge)
                row_cells = {}
            for part in edge:
                state["edges"][part] = state["edges"].get(part, 0) + n
            if framed:
                framed = False
                pictures = pictures or _pictures(pkg, wb, graphic)
                pictures.row(sheet, el, r0)
            for c1, c2, name in ruled:
                _cover(state["ruled"].setdefault(name, {}), (c1, c2), r0, min(r0 + n, MAX_ROWS) - 1)
            for r in range(r0, min(r0 + n, r0 + MAX_REPEAT_NOTES, MAX_ROWS)) if said else ():
                for c, note in said.items():
                    notes.add(wb, sheet, r, c, note)
            for c1, c2, name in mapped:
                _cover(state["mapped"].setdefault(name, {}), (c1, c2), r0, min(r0 + n, MAX_ROWS) - 1)
            if r0 + (n if row_cells or hidden or (rs and not rs[1]) else 1) > MAX_ROWS and r0 + 1 > MAX_ROWS:
                raise OfficeportError("A row lies outside the sheet")
            if row_cells:
                if n > 1 and n * len(row_cells) > MAX_REPEAT_FILLED:
                    n = max(1, MAX_REPEAT_FILLED // len(row_cells))
                    wb.note("Rows repeated past a million cells left out")
                for k in range(n):
                    r = r0 + k
                    if r >= MAX_ROWS:
                        break
                    sheet.rows[r] = row_cells if k == 0 else {c: Cell(x.value, x.kind, x.formula, x.style)
                                                              for c, x in row_cells.items()}
                    if rich:
                        sheet.rich.update({(r, c): runs for c, runs in rich.items()})
                cells[0] += n * len(row_cells)
                if cells[0] > MAX_CELLS:
                    raise OfficeportError("The spreadsheet has too many cells")
            to_end = n > 1024 and r0 + n >= MAX_ROWS - 1  # (LibreOffice writes the sheet's last row apart)
            if hidden and not row_cells and (to_end or sheet.rest_hidden is not None):
                sheet.rest_hidden = r0 if sheet.rest_hidden is None else sheet.rest_hidden
            elif row_cells and sheet.rest_hidden is not None:  # something in the very last row
                sheet.row_hidden.update(range(sheet.rest_hidden, r0))
                sheet.rest_hidden = None
                sheet.row_hidden.update((r0,) if hidden else ())
            elif row_cells or not to_end and (hidden or n <= 65536):
                for k in range(min(n, MAX_ROWS - r0)):
                    if hidden:
                        sheet.row_hidden.add(r0 + k)
                    if rs and not rs[1] and rs[0] is not None:
                        sheet.row_heights[r0 + k] = rs[0]
            sheet.merges.extend(spans)
            for c, last, target in linked:
                links.add(sheet, r0, c, min(r0 + n, MAX_ROWS) - 1, last, target)
            state["row"] = r0 + n
            el.clear()
            if stack:
                stack[-1].clear()
        elif tag == _SHAPES and sheet is not None:
            pictures = pictures or _pictures(pkg, wb, graphic)
            pictures.gather(sheet, el, None, 0)
        elif xmlio.local(tag) == "table-protection" and sheet is not None:
            state["locks"] = el
        elif tag == odscf.CALCEXT + "conditional-formats" and sheet is not None:
            odscf.read(el, sheet, wb, styles, odscf.Said(lambda p: _font_said(p, styles), _side))
            state["calcext"] = True
            el.clear()
        elif tag == _q("table", "calculation-settings"):
            rules_told = calc.read_odf(wb, el, _q)
        elif tag == T["content-validations"]:
            rules = {x.get(A["name"]): x for x in el}
        elif tag == T["table"]:
            for name, spans in state["ruled"].items() if sheet is not None else ():
                if name in rules:
                    ranges = tuple((r1, c1, r2, c2) for (c1, c2), runs in spans.items() for r1, r2 in runs)
                    rule = validation.odf_rule(rules[name], ranges, wb, lambda tag: _q("table", tag), _inline)
                    if rule is not None:
                        validation.add(wb, sheet, rule)
            if sheet is not None and state["mapped"] and not state["calcext"]:
                said = odscf.Said(lambda p: _font_said(p, styles), _side)
                count = 0
                for name, spans in state["mapped"].items():
                    ranges = [(r1, c1, r2, c2) for (c1, c2), runs in spans.items() for r1, r2 in runs]
                    if len(ranges) > MAX_MAPPED:
                        wb.note("Conditional formatting of more than 8,192 areas left out")
                        ranges = ranges[:MAX_MAPPED]
                    count = odscf.maps_read(styles.maps[name], ranges, sheet, wb, styles, said, count)
            if sheet is not None and (state["edges"] or state["foot"]):
                _edges(sheet, wb, state["edges"], state["foot"])
            if sheet is not None and state["optimal"] > 0 and sheet.default_height is None:
                # rows sized to their content: as the application draws a row of the default font
                sheet.default_height = optimal_height(wb.styles[0].font)
            if sheet is not None:
                protection.read_odf(state["attrs"], sheet, state.pop("locks", None), lambda tag: _q("table", tag))
            state["in_table"] -= 1
            state["sheet"] = None
            el.clear()
        elif tag == T["database-range"]:
            filters.odf_read(el, wb, lambda tag: _q("table", tag))
        elif tag in (T["named-range"], T["named-expression"]):
            a = _attrs(el)
            nm = a.get("name") or ""
            if tag == T["named-range"]:
                f = _range_address(a.get("cell-range-address") or "")
            else:
                f = fx.from_odf(a.get("expression") or "")
            if nm and f:
                wb.names.append(Name(nm, f, _scope(stack, wb)))
    if not wb.sheets:
        raise OfficeportError("The spreadsheet has no tables")
    calc.told(wb, *rules_told)
    odsprint.finish(wb, prints)
    if pictures is not None:
        pictures.place(DEFAULT_WIDTH)
    names = {s.name: i for i, s in enumerate(wb.sheets)}
    for sheet_name, (rows, cols, grid, zoom) in views.items():
        i = names.get(sheet_name)
        if i is not None:
            wb.sheets[i].freeze = (rows, cols) if rows or cols else None
            wb.sheets[i].show_grid, wb.sheets[i].zoom = grid, zoom
    wb.active = names.get(shown, 0)
    return wb


def _pictures(pkg: Package, wb: Workbook, graphic: list):
    """What reads the frames over the cells, with the graphic styles they are drawn with."""
    from .odspictures import Pictures

    out = Pictures(pkg, wb)
    if pkg.has("styles.xml"):
        out.add_styles(pkg.xml("styles.xml"))
    for root in graphic:
        out.add_styles(root)
    return out


# The height an OpenDocument application gives a row "sized to its content" holding one line of the font, as points
# per point of font size (measured on LibreOffice's drawing in M16 16d-1: Calibri and Carlito 11 pt 13.8 pt rows,
# Liberation Sans and Arial 10 pt 12.8 pt rows).
OPTIMAL_ROW = {"calibri": 13.8 / 11, "carlito": 13.8 / 11, "liberation sans": 1.28, "arial": 1.28}


def optimal_height(font: Font) -> float:
    return round(font.size * OPTIMAL_ROW.get(font.name.lower(), 1.25), 2)


def _edges(sheet: Sheet, wb: Workbook, edges: dict, foot: tuple | None) -> None:
    """Formatted empty cells that run to the sheet's right edge (edges: (first column, column after, style) -> how many
    rows) or its end (foot: first row, rows, the same parts): the columns' formatting, as Excel's own files say it."""
    def shows(st: int) -> bool:
        return wb.styles[st].fill is not None or wb.styles[st].border is not None

    top, rows, parts = foot or (0, 0, ())
    left = False
    for first, after, st in parts:
        new = [c for c in range(first, after) if c not in sheet.col_styles]
        # a fill or border must not come into the rows above: they have cells of their own there, or run to the edge alike
        if new and shows(st) and edges.get((first, after, st), 0) < top + rows:
            above = [sheet.rows.get(r) or {} for r in range(top)] if after - first < 1024 else [{}]
            free = [c for c in new if all(c in cells for cells in above)]
            left = left or len(free) < len(new)
            new = free
        sheet.col_styles.update(dict.fromkeys(new, st))
    said = {part for part in parts}
    if left or any(shows(part[2]) for part in edges if part not in said):
        wb.note("Fills and borders of empty cells to the edge of a sheet left out")


def _scope(stack, wb) -> int | None:
    return len(wb.sheets) - 1 if any(e.tag == T["table"] for e in stack) else None


def _repeat(v) -> int:
    try:
        n = int(v) if v else 1
    except ValueError:
        n = 1
    return max(1, min(n, MAX_ROWS))


def _cell_text(cell) -> str:
    paras = []
    for p in cell:
        if xmlio.local(p.tag) not in ("p", "h"):
            continue
        paras.append(_inline(p))
    return "\n".join(paras)


def _blank(el, tag: str) -> str:
    """What <text:s>, <text:tab> and <text:line-break> stand for."""
    if tag == "s":
        try:
            n = int(el.get(_q("text", "c")) or 1)
        except ValueError:
            n = 1
        return " " * max(1, min(n, 1000))
    return "\t" if tag == "tab" else "\n"


def _inline(el) -> str:
    out = [el.text or ""]
    for child in el:
        tag = xmlio.local(child.tag)
        if tag in ("s", "tab", "line-break"):
            out.append(_blank(child, tag))
        elif tag in ("annotation", "note"):
            pass
        else:
            out.append(_inline(child))
        out.append(child.tail or "")
    return "".join(out)


def _spans(el, font: Font | None, cell_font: Font, styles: _Styles, out: list) -> None:
    """_inline's text as (text, font) pieces; None outside spans: the cell's own."""
    out.append((el.text or "", font))
    for child in el:
        tag = xmlio.local(child.tag)
        if tag in ("s", "tab", "line-break"):
            out.append((_blank(child, tag), font))
        elif tag not in ("annotation", "note"):
            inner = styles.span_font(child.get(_q("text", "style-name")), font or cell_font) if tag == "span" else font
            _spans(child, inner, cell_font, styles, out)
        out.append((child.tail or "", font))


def _cell_runs(el, text: str, cell_font: Font, styles: _Styles, wb: Workbook) -> tuple | None:
    """The runs of a text cell whose spans have fonts of their own, or None."""
    pieces: list = []
    for p in el:
        if xmlio.local(p.tag) in ("p", "h"):
            if pieces:
                pieces.append(("\n", None))
            _spans(p, None, cell_font, styles, pieces)
    out: list = []
    for said, font in pieces:
        if font == cell_font:
            font = None
        if not said:
            continue
        if out and out[-1][1] == font:
            out[-1] = (out[-1][0] + said, font)
        else:
            out.append((said, font))
    if all(font is None for _t, font in out):
        return None
    if len(out) > MAX_RUNS or "".join(t for t, _f in out) != text:
        wb.note(RICH)
        return None
    return tuple(out)


def _col_style(col_styles: list, c: int) -> str | None:
    for lo, hi, name in col_styles:
        if lo <= c < hi:
            return name
    return None


MAX_MAPPED = 8192  # areas one style's conditions cover: each cell asked is looked for in all of them


def _cover(spans: dict, columns: tuple, r1: int, r2: int) -> None:
    """Adds rows r1..r2 of some columns, joined to the rows above when they follow them."""
    runs = spans.setdefault(columns, [])
    if runs and runs[-1][1] == r1 - 1:
        runs[-1][1] = r2
    else:
        runs.append([r1, r2])


_CELL_TAGS = (T["table-cell"], T["covered-table-cell"])
_ANNOTATION = _q("office", "annotation")
_LINK, _HREF = _q("text", "a"), _q("xlink", "href")
# the drawn objects a row may hold over its cells, which have it searched
_DRAWN = frozenset("{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}" + name for name in (
    "frame", "g", "a", "custom-shape", "rect", "ellipse", "circle", "line", "polyline", "polygon", "path", "connector",
    "measure", "regular-polygon", "caption", "control", "page-thumbnail"))
_SHAPES = _q("table", "shapes")
_ARRAY = re.compile(r"([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?")  # the cells of an array formula


def _note(el, styles: _Styles, wb: Workbook) -> Note:
    """An office:annotation as a comment."""
    paras = list(el.iter(_q("text", "p")))
    text = "\n".join(_inline(p) for p in paras)
    runs = None
    if styles.text and any(len(p) for p in paras) and len(paras) == sum(p.tag == _q("text", "p") for p in el):
        runs = _cell_runs(el, text, Font(), styles, wb)
    who = el.findtext(_q("dc", "creator")) or ""
    return Note(text, who, runs, el.get(_q("office", "display")) == "true")


MAX_REPEAT_NOTES = 64  # a repeated row or cell has its comment this many times at most


def _row_cells(row_el, styles: _Styles, table: StyleTable, wb: Workbook, col_styles: list, r: int,
               rich: dict, mapped: list, said: dict, ruled: list, edge: list) -> tuple[dict, list, list]:
    """A row's cells, the merged ranges that start in it and its links (first and last column, where); a cell with no style of its own takes the row's default
    cell style, else its column's."""
    row_default = row_el.get(A["default-cell-style-name"])
    once = row_el.get(A["number-rows-repeated"], "1") == "1"  # no two array formulas may fill the same cells
    cells = {}
    spans = []
    linked = []
    rich.clear()  # column -> runs
    mapped.clear()  # [first column, last column, style] of the cells whose style has conditions
    c = 0
    a_rep, a_style = A["number-columns-repeated"], A["style-name"]
    a_cs, a_rs = A["number-columns-spanned"], A["number-rows-spanned"]
    table_cell = T["table-cell"]
    for el in row_el:
        if el.tag not in _CELL_TAGS:
            continue
        if c >= MAX_COLS:
            break
        rv = el.get(a_rep)
        n = _repeat(rv) if rv else 1
        if el.tag == table_cell:
            cs, rs = el.get(a_cs), el.get(a_rs)
            if cs or rs:
                try:
                    w, h = int(cs or 1), int(rs or 1)
                except ValueError:
                    w = h = 1
                if w > 1 or h > 1:
                    spans.append((r, c, min(r + max(h, 1) - 1, MAX_ROWS - 1), min(c + max(w, 1) - 1, MAX_COLS - 1)))
        own = el.get(a_style) or row_default
        st = styles.style(own, table) if own else 0
        cell = _cell(el, st, wb)
        if styles.maps:  # a cell with no style of its own takes each column's, which a repeated cell may run across
            end = min(c + n, MAX_COLS)
            parts = [(c, end, own)] if own else [(max(c, a), min(end, b), ds) for a, b, ds in col_styles if a < end and b > c]
            for first, after, name in parts:
                if name not in styles.maps:
                    continue
                if mapped and mapped[-1][2] == name and mapped[-1][1] == first - 1:
                    mapped[-1][1] = after - 1
                else:
                    mapped.append([first, after - 1, name])
        if cell is not None and not own and (cell.kind is not None or cell.formula is not None):
            # a value in a cell with no style of its own: the column's default cell style (an empty one is kept
            # by the column's style)
            col_default = _col_style(col_styles, c)
            if col_default:
                cell.style = styles.style(col_default, table)
        if cell is not None and n > 1024 and cell.kind is None and cell.formula is None:
            edge.append((c, min(c + n, MAX_COLS), cell.style))
        elif cell is not None:
            if n > 1 and n > MAX_COLS - c:
                n = MAX_COLS - c
            cells[c] = cell
            if cell.formula is not None and once:
                cell.array = _filled(el, r, c)
            # a number or a date has its link inside the paragraph too: looked for only where something is inside it
            if cell.kind == "s" or cell.kind is not None and len(el) and len(el[0]):
                for p in el:
                    a = next(p.iter(_LINK), None) if len(p) and p.tag != _ANNOTATION else None
                    if a is not None:  # a cell has one link here: the first of its text
                        linked.append((c, c + n - 1, links.from_odf(a.get(_HREF) or "")))
                        break
            for k in range(1, n):
                cells[c + k] = Cell(cell.value, cell.kind, cell.formula, cell.style)
            if cell.kind == "s" and styles.text and any(len(p) for p in el):
                runs = _cell_runs(el, cell.value, wb.styles[cell.style].font, styles, wb)
                if runs:
                    rich.update(dict.fromkeys(range(c, c + n), runs))
        name = el.get(A["content-validation-name"])
        if name:
            last = min(c + n, MAX_COLS) - 1
            if ruled and ruled[-1][2] == name and ruled[-1][1] == c - 1:
                ruled[-1][1] = last
            else:
                ruled.append([c, last, name])
        annotation = el.find(_ANNOTATION) if len(el) else None
        if annotation is not None:
            said.update(dict.fromkeys(range(c, min(c + n, c + MAX_REPEAT_NOTES, MAX_COLS)), _note(annotation, styles, wb)))
        c += n
    return cells, spans, linked


def _filled(el, r: int, c: int) -> str | None:
    """The cells an array formula fills, for one."""
    wide, high = el.get(A["number-matrix-columns-spanned"]), el.get(A["number-matrix-rows-spanned"])
    if wide is None and high is None:
        return None
    c2, r2 = min(c + _repeat(wide), MAX_COLS), min(r + _repeat(high), MAX_ROWS)
    first, last = f"{col_letter(c)}{r + 1}", f"{col_letter(c2 - 1)}{r2}"
    return first if first == last else f"{first}:{last}"


def _cell(el, st: int, wb: Workbook) -> Cell | None:
    a = el.attrib
    vt = a.get(O["value-type"]) or a.get(_q("calcext", "value-type"))
    f = a.get(A["formula"])
    cell = Cell(style=st)
    if f:
        cell.formula = fx.from_odf(f)
        if cell.formula is None:
            wb.note("Formulas in another grammar kept as their values")
    if vt in ("float", "percentage", "currency"):
        try:
            x = float(a.get(O["value"]) or "")
        except ValueError:
            x = float("nan")
        if math.isfinite(x):
            cell.value, cell.kind = (int(x) if x.is_integer() and abs(x) < 2**53 else x), "n"
        else:
            text = _cell_text(el)
            cell.value, cell.kind = (text, "s") if text else (None, None)
    elif vt == "date":
        v = a.get(O["date-value"]) or ""
        try:
            d = dt.datetime.fromisoformat(v.rstrip("Z")[:26])
            cell.value, cell.kind = d, "d"
        except ValueError:
            cell.value, cell.kind = _cell_text(el) or v, "s"
    elif vt == "time":
        cell.value, cell.kind = _duration(a.get(O["time-value"]) or ""), "t"
        if cell.value is None:
            cell.value, cell.kind = _cell_text(el), "s"
    elif vt == "boolean":
        cell.value, cell.kind = (a.get(O["boolean-value"]) or "").lower() == "true", "b"
    elif vt == "string":
        sv = a.get(O["string-value"])
        cell.value, cell.kind = (sv if sv is not None else _cell_text(el)), "s"
    elif vt == "error" or (f and vt is None):
        text = _cell_text(el)
        if text.startswith("#") or text in ("Err:502", "Err:504", "Err:508", "Err:509", "Err:511", "Err:522"):
            cell.value, cell.kind = (text if text.startswith("#") else "#VALUE!"), "e"
    else:
        text = _cell_text(el)
        if text:
            cell.value, cell.kind = text, "s"
    if cell.kind is None and cell.formula is None and not st:
        return None
    return cell


_DUR = re.compile(r"(-)?P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?)?$")


def _duration(v: str) -> dt.timedelta | None:
    m = _DUR.match(v.strip())
    if not m:
        return None
    sign, d, h, mi, s = m.groups()
    try:
        t = dt.timedelta(days=int(d or 0), hours=int(h or 0), minutes=int(mi or 0), seconds=float(s or 0))
    except (ValueError, OverflowError):
        return None
    return -t if sign else t


def _range_address(v: str) -> str | None:
    found = odsprint.split(v)
    return fx.from_odf("of:=[" + found[0] + "]") if found else None


def _settings(pkg: Package) -> tuple[dict, str | None]:
    """How each sheet is shown, by its name: (frozen rows, frozen cols, gridlines, zoom); and the active sheet's name."""
    out: dict = {}
    if not pkg.has("settings.xml"):
        return out, None
    try:
        root = pkg.xml("settings.xml")
    except OfficeportError:
        return out, None
    active = None
    for item in root.iter(_q("config", "config-item")):
        if item.get(_q("config", "name")) == "ActiveTable":
            active = item.text
    for entry in root.iter(_q("config", "config-item-map-entry")):
        name = entry.get(_q("config", "name"))
        if not name:
            continue
        vals = {i.get(_q("config", "name")): (i.text or "") for i in entry if xmlio.local(i.tag) == "config-item"}
        if not vals.keys() & {"HorizontalSplitMode", "VerticalSplitMode", "ShowGrid", "ZoomValue"}:
            continue
        rows = cols = 0
        try:
            if vals.get("VerticalSplitMode") == "2":
                rows = int(vals.get("VerticalSplitPosition") or 0)
            if vals.get("HorizontalSplitMode") == "2":
                cols = int(vals.get("HorizontalSplitPosition") or 0)
        except ValueError:
            rows = cols = 0
        rows, cols = max(0, min(rows, MAX_ROWS - 1)), max(0, min(cols, MAX_COLS - 1))
        zoom = 100
        if vals.get("ZoomType", "0") == "0" and re.fullmatch(r"[0-9]{2,3}", vals.get("ZoomValue") or ""):
            zoom = int(vals["ZoomValue"])
        out[name] = (rows, cols, vals.get("ShowGrid") != "false", zoom if 10 <= zoom <= 400 else 100)
    return out, active


def _page(styles: _Styles, master: str, base: Font) -> Page:
    page = Page(hf_scale=False)
    layout = styles.page_layouts.get(styles.master_layout.get(master or "Default", ""))
    if layout is None:
        return page
    p = layout.find(_q("style", "page-layout-properties"))
    if p is None:
        return page
    a = _attrs(p)
    w, h = length(a.get("page-width")), length(a.get("page-height"))
    land = a.get("print-orientation") == "landscape"
    if w and h:
        page.paper = (min(w, h), max(w, h))
        page.landscape = land or w > h
    def inch(k, default):
        x = length(a.get(k))
        return x / 72 if x is not None else default
    # The page's margins are the header's and footer's distances from the edge when they are shown; the sheet's own
    # margins (Excel's top and bottom) add the header's or footer's height (ODF 20.322 fo:min-height). With none
    # shown, the page's margins are the sheet's.
    top, bottom = inch("margin-top", 1.0), inch("margin-bottom", 1.0)
    head_m, foot_m = min(0.5, top), min(0.5, bottom)
    master_el = styles.master_el.get(master or "Default")
    head, foot = hfcode.read(master_el, page, base, styles.span_font, _q)
    if head:
        head_m, top = top, top + _hf_height(layout, "header-style")
    if foot:
        foot_m, bottom = bottom, bottom + _hf_height(layout, "footer-style")
    page.margins = (inch("margin-left", 0.75), inch("margin-right", 0.75), top, bottom, head_m, foot_m)
    page.over_then_down = a.get("print-page-order") == "ltr"
    fp = a.get("first-page-number")
    if fp and fp.isdigit():
        page.first_page = min(int(fp), 32767)
    sc = a.get("scale-to")
    if sc and sc.endswith("%"):
        try:
            page.scale = max(10, min(400, int(float(sc[:-1]))))
        except ValueError:
            pass
    if a.get("scale-to-X") or a.get("scale-to-Y"):
        try:
            page.fit = (int(a.get("scale-to-X") or 0), int(a.get("scale-to-Y") or 0))
        except ValueError:
            pass
    elif a.get("scale-to-pages"):
        page.fit = (1, 1)
    page.grid = "grid" in (a.get("print") or "").split()
    ta = a.get("table-centering") or "none"
    page.center = (ta in ("horizontal", "both"), ta in ("vertical", "both"))
    return page


def _hf_height(layout, which: str) -> float:
    """The room a header or footer takes, in inches: its minimum height (with its spacing)."""
    st = layout.find(_q("style", which))
    props = st.find(_q("style", "header-footer-properties")) if st is not None else None
    h = length(props.get(_q("fo", "min-height"))) if props is not None else None
    return min(max(h or 0.0, 0.0), 720.0) / 72


# ---- writing

DEFAULT_WIDTH = 48.3  # Excel's default column (8 digits and padding: 8.71 widths of Calibri 11's digit, 5.55 pt)


def _pt(x: float) -> str:
    return f"{x / 72:.4f}in"


_SIDE_OUT = {"hair": ("0.26pt", "solid"), "thin": ("0.74pt", "solid"), "medium": ("1.76pt", "solid"),
             "thick": ("2.49pt", "solid"), "double": ("1.1pt", "double"), "dashed": ("0.74pt", "dashed"),
             "dotted": ("0.74pt", "dotted"), "mediumDashed": ("1.76pt", "dashed"), "dashDot": ("0.74pt", "dash-dot"),
             "mediumDashDot": ("1.76pt", "dash-dot"), "dashDotDot": ("0.74pt", "dash-dot-dot"),
             "mediumDashDotDot": ("1.76pt", "dash-dot-dot"), "slantDashDot": ("1.76pt", "dash-dot")}


def _side_out(s: Side) -> str:
    w, kind = _SIDE_OUT.get(s.style, ("0.74pt", "solid"))
    return f"{w} {kind} #{s.color or '000000'}"


def _text_props(f: Font) -> str:
    name = xmlio.attr(f.name)
    size = f"{f.size:g}pt"
    # the font serves Latin and complex scripts (Arabic); East Asian text keeps the application's East Asian font,
    # as a Latin font has no Chinese letters
    out = [(f'style:font-name="{name}" fo:font-size="{size}" style:font-size-asian="{size}" '
            f'style:font-name-complex="{name}" style:font-size-complex="{size}"')]
    if f.bold:
        out.append('fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"')
    else:
        out.append('fo:font-weight="normal" style:font-weight-asian="normal" style:font-weight-complex="normal"')
    if f.italic:
        out.append('fo:font-style="italic" style:font-style-asian="italic" style:font-style-complex="italic"')
    if f.underline:
        out.append('style:text-underline-style="solid" style:text-underline-width="auto" '
                   'style:text-underline-color="font-color"'
                   + (' style:text-underline-type="double"' if "double" in f.underline else ""))
    if f.strike:
        out.append('style:text-line-through-style="solid" style:text-line-through-type="single"')
    if f.color:
        out.append(f'fo:color="#{f.color}"')
    if f.vert:
        out.append(f'style:text-position="{"super" if f.vert == "superscript" else "sub"} 58%"')
    return "<style:text-properties " + " ".join(out) + "/>"


def _run_props(f: Font, cell: Font) -> str:
    """A run's text properties, with what the cell's font has and the run has not said too."""
    off = []
    if cell.italic and not f.italic:
        off.append('fo:font-style="normal" style:font-style-asian="normal" style:font-style-complex="normal"')
    if cell.underline and not f.underline:
        off.append('style:text-underline-style="none"')
    if cell.strike and not f.strike:
        off.append('style:text-line-through-style="none"')
    if cell.vert and not f.vert:
        off.append('style:text-position="0% 100%"')
    if cell.color and not f.color:
        off.append('style:use-window-font-color="true"')
    out = _text_props(f)
    return out if not off else out[:-2] + " " + " ".join(off) + "/>"


def _rich_paras(w: _Writer, runs: tuple, cell_font: Font, link: str | None) -> str:
    """A cell's paragraphs with a span for each run that has a font of its own."""
    paras: list = [[]]
    for text, font in runs:
        name = w.run_style(font, cell_font) if font is not None else None
        for k, piece in enumerate(text.split("\n")):
            if k:
                paras.append([])
            if piece:
                made = _para(piece)
                paras[-1].append(f'<text:span text:style-name="{name}">{made}</text:span>' if name else made)
    a = f'<text:a xlink:type="simple" xlink:href="{xmlio.attr(link)}">' if link is not None else ""
    end = "</text:a>" if a else ""
    return "".join(f"<text:p>{a}{''.join(p)}{end}</text:p>" if p else "<text:p/>" for p in paras)


def _cell_style_xml(name: str, st: Style, data_name: str | None, parent: str = "Default") -> str:
    cp = []
    if st.fill is not None and st.fill.pattern != "none":
        color = st.fill.fg or st.fill.bg
        if color:
            cp.append(f'fo:background-color="#{color}"')
    b = st.border
    if b is not None:
        for side in ("left", "right", "top", "bottom"):
            s = getattr(b, side)
            cp.append(f'fo:border-{side}="{_side_out(s)}"' if s else f'fo:border-{side}="none"')
        if b.diagonal is not None:
            if b.diagonal_up:
                cp.append(f'style:diagonal-bl-tr="{_side_out(b.diagonal)}"')
            if b.diagonal_down:
                cp.append(f'style:diagonal-tl-br="{_side_out(b.diagonal)}"')
    a = st.align
    pp = []
    if a is not None:
        if a.horizontal:
            cp.append('style:text-align-source="fix" style:repeat-content="false"')
            ta = {"left": "start", "center": "center", "right": "end", "justify": "justify", "distributed": "justify",
                  "fill": "start", "centerContinuous": "center"}.get(a.horizontal, "start")
            pp.append(f'fo:text-align="{ta}"')
        if a.vertical:
            cp.append(f'style:vertical-align="{ {"top": "top", "center": "middle", "justify": "middle", "distributed": "middle"}.get(a.vertical, "bottom")}"')
        if a.wrap:
            cp.append('fo:wrap-option="wrap"')
        if a.shrink:
            cp.append('style:shrink-to-fit="true"')
        if a.rotation == 255:
            cp.append('style:direction="ttb"')
        elif a.rotation:
            deg = a.rotation if a.rotation <= 90 else 360 - (a.rotation - 90)
            cp.append(f'style:rotation-angle="{deg}"')
        if a.indent:
            pp.append(f'fo:margin-left="{a.indent * 9}pt"')
    if not st.locked or st.hidden:
        cp.append('style:cell-protect="{}"'.format("hidden-and-protected" if st.hidden and st.locked else
                                                   "formula-hidden" if st.hidden else "none"))
    ds = f' style:data-style-name="{data_name}"' if data_name else ""
    par = f' style:parent-style-name="{parent}"' if parent else ""
    out = f'<style:style style:name="{name}" style:family="table-cell"{par}{ds}>'
    if cp:
        out += f"<style:table-cell-properties {' '.join(cp)}/>"
    if pp:
        out += f"<style:paragraph-properties {' '.join(pp)}/>"
    out += _text_props(st.font) + "</style:style>"
    return out


def _display(cell: Cell) -> str:
    v, k = cell.value, cell.kind
    if k == "n":
        return repr(v) if isinstance(v, float) else str(v)
    if k == "d":
        return v.isoformat(sep=" ") if isinstance(v, dt.datetime) else str(v)
    if k == "b":
        return "TRUE" if v else "FALSE"
    if k == "t":
        return str(v)
    return "" if v is None else str(v)


def _value_attrs(cell: Cell, numfmt_code: str) -> str:
    v, k = cell.value, cell.kind
    if k == "n":
        x = repr(float(v)) if isinstance(v, float) else str(int(v))
        x = x.removesuffix(".0")
        typ = "percentage" if "%" in numfmt_code and not numfmt.is_date(numfmt_code) else "float"
        return f' office:value-type="{typ}" office:value="{x}" calcext:value-type="{typ}"'
    if k == "s":
        return ' office:value-type="string" calcext:value-type="string"'
    if k == "b":
        return f' office:value-type="boolean" office:boolean-value="{"true" if v else "false"}" calcext:value-type="boolean"'
    if k == "d":
        if isinstance(v, dt.datetime):
            iso = v.isoformat(timespec="milliseconds" if v.microsecond else "seconds")
            if v.hour == v.minute == v.second == v.microsecond == 0:
                iso = v.date().isoformat()
        else:
            iso = v.isoformat()
        return f' office:value-type="date" office:date-value="{iso}" calcext:value-type="date"'
    if k == "t":
        total = v.total_seconds()
        sign = "-" if total < 0 else ""
        total = abs(total)
        h = int(total // 3600)
        m = int(total % 3600 // 60)
        s = total - h * 3600 - m * 60
        return f' office:value-type="time" office:time-value="{sign}PT{h:02d}H{m:02d}M{_secs(s)}S" calcext:value-type="time"'
    if k == "e":
        return ' calcext:value-type="error"'
    return ""


def _secs(s: float) -> str:
    whole = int(s)
    frac = round(s - whole, 6)
    if frac <= 0:
        return f"{whole:02d}"
    return f"{whole:02d}" + f"{frac:.6f}"[1:].rstrip("0")


class _Writer:
    def __init__(self, wb: Workbook):
        self.wb = wb
        self.data: dict[str, str] = {}  # code -> name
        self.data_xml: list[str] = []
        self.cell_names: dict[int, str] = {}
        self.cell_xml: list[str] = []
        self.fonts: set[str] = set()
        self.col_styles: dict[tuple, str] = {}
        self.row_styles: dict[tuple, str] = {}
        self.auto_xml: list[str] = []
        self.rich: dict = {}  # the current sheet's Sheet.rich
        self.run_names: dict[tuple, str] = {}  # (run's font, cell's font) -> name
        self.run_xml: list[str] = []
        self.plain = 0  # rich cells written without their runs

    def run_style(self, font: Font, cell: Font) -> str:
        name = self.run_names.get((font, cell))
        if name is None:
            name = self.run_names[(font, cell)] = f"rt{len(self.run_names) + 1}"
            self.fonts.add(font.name)
            self.run_xml.append(f'<style:style style:name="{name}" style:family="text">{_run_props(font, cell)}</style:style>')
        return name

    def data_style(self, code: str) -> str | None:
        if not code or code == "General":
            return None
        name = self.data.get(code)
        if name is None:
            name = self.data[code] = f"N{len(self.data) + 100}"
            self.data_xml.append(numfmt.to_ods(name, code))
        return name

    def cell_style(self, i: int) -> str | None:
        if i == 0:
            return None
        name = self.cell_names.get(i)
        if name is None:
            st = self.wb.styles[i]
            name = self.cell_names[i] = f"ce{len(self.cell_names) + 1}"
            self.fonts.add(st.font.name)
            self.cell_xml.append(_cell_style_xml(name, st, self.data_style(st.numfmt)))
        return name

    def col_style(self, width: float, brk: bool = False) -> str:
        key = (round(width, 3), brk)
        name = self.col_styles.get(key)
        if name is None:
            name = self.col_styles[key] = f"co{len(self.col_styles) + 1}"
            self.auto_xml.append(f'<style:style style:name="{name}" style:family="table-column"><style:table-column-'
                                 f'properties fo:break-before="{"page" if brk else "auto"}" '
                                 f'style:column-width="{_pt(width)}"/></style:style>')
        return name

    def row_style(self, height: float | None, custom: bool, brk: bool = False) -> str:
        key = (round(height, 3) if height else None, custom, brk)
        name = self.row_styles.get(key)
        if name is None:
            name = self.row_styles[key] = f"ro{len(self.row_styles) + 1}"
            h = f' style:row-height="{_pt(height)}"' if height else ""
            self.auto_xml.append(f'<style:style style:name="{name}" style:family="table-row"><style:table-row-'
                                 f'properties{h} fo:break-before="{"page" if brk else "auto"}" style:use-optimal-row-height='
                                 f'"{"false" if custom else "true"}"/></style:style>')
        return name


def _wrapped_height(sheet: Sheet, r: int, cells: dict, styles: list, wraps: set, merged: set) -> float:
    """The height for a row with wrapped text: its tallest wrapped cell's lines (a merged cell doesn't size its row),
    at least the sheet's default height."""
    base = sheet.default_height or 15.0
    m = rowheight.measure()
    if m is None:
        return base
    best = base
    default_w = sheet.default_width or DEFAULT_WIDTH
    for c, cell in cells.items():
        if cell.kind == "s" and cell.style in wraps and (r, c) not in merged:
            best = max(best, m.height(str(cell.value), sheet.col_widths.get(c, default_w), styles[cell.style].font))
    return min(round(best, 2), 409.5)


def _row_xml(w: _Writer, attrs: str, cells: dict, r: int, active: list, linked: dict, frames: dict | None = None,
             noted: dict | None = None, ruled: list | None = None) -> str:
    """ruled: (first column, last column, name) of the validations on this row, in order, none over another."""
    """One row: its cells, and runs of covered cells where merged ranges lie (a cell in one keeps its content)."""
    origins = {}
    runs = []
    for r1, c1, r2, c2 in active:
        if r == r1:
            origins[c1] = (r2 - r1 + 1, c2 - c1 + 1)
            if c2 > c1:
                runs.append((c1 + 1, c2))
        else:
            runs.append((c1, c2))
    runs.sort()
    points = sorted(set(cells) | set(origins))
    if frames:
        points = sorted(set(points) | {c for row, c in frames if row == r})
    if noted:
        points = sorted(set(points) | set(noted))
    parts = [f"<table:table-row {attrs}>"]
    cc = 0
    j = 0

    starts = [first for first, _last, _name in ruled] if ruled else []

    def named(c: int) -> str:
        i = bisect_right(starts, c) - 1
        return f' table:content-validation-name="{ruled[i][2]}"' if i >= 0 and c <= ruled[i][1] else ""

    def blank(to: int, tag: str = "table:table-cell") -> None:
        nonlocal cc
        while to > cc:
            stop, extra = to, ""
            if ruled:  # a run of blank cells is cut where a validation starts or ends
                extra = named(cc)
                i = bisect_right(starts, cc)
                if extra:
                    stop = min(to, ruled[i - 1][1] + 1)
                elif i < len(starts):
                    stop = min(to, starts[i])
            gap = stop - cc
            parts.append(f"<{tag}{extra}" + (f' table:number-columns-repeated="{gap}"' if gap > 1 else "") + "/>")
            cc = stop

    def point(c: int, tag: str) -> None:
        nonlocal cc
        made = _cell_xml(w, tag, cells.get(c), origins.get(c) if tag == "table:table-cell" else None,
                         linked.get((r, c)) if linked else None,
                         w.rich.get((r, c)) if w.rich and tag == "table:table-cell" else None)
        if ruled:
            made = made[:len(tag) + 1] + named(c) + made[len(tag) + 1:]
        if noted and c in noted:  # the cell's comment, before its text
            k = made.index(">")
            made = (made[:k - 1] + ">" + noted[c] + f"</{tag}>") if made[k - 1] == "/" else made[:k + 1] + noted[c] + made[k + 1:]
        if frames and (r, c) in frames:  # the objects anchored in this cell, after its text
            made = (made[:-2] + ">" if made.endswith("/>") else made[: -len(tag) - 3]) + frames[(r, c)] + f"</{tag}>"
        parts.append(made)
        cc = c + 1

    for s, e in runs:
        s = max(s, cc)  # overlapping ranges (a damaged file): the first one wins
        if s > e:
            continue
        while j < len(points) and points[j] < s:
            if points[j] >= cc:
                blank(points[j])
                point(points[j], "table:table-cell")
            j += 1
        blank(s)
        while j < len(points) and points[j] <= e:
            if points[j] >= cc:
                blank(points[j], "table:covered-table-cell")
                point(points[j], "table:covered-table-cell")
            j += 1
        blank(e + 1, "table:covered-table-cell")
    while j < len(points):
        if points[j] >= cc:
            blank(points[j])
            point(points[j], "table:table-cell")
        j += 1
    if ruled and (end := max(last for _f, last, _n in ruled) + 1) > cc:
        blank(end)
    if cc == 0:
        parts.append("<table:table-cell/>")
    parts.append("</table:table-row>")
    return "".join(parts)


def _note_paras(w: _Writer, note: Note) -> str:
    if note.runs and "".join(t for t, _f in note.runs) == note.text:
        return _rich_paras(w, note.runs, Font(), None)
    return "".join(f"<text:p>{_para(p)}</text:p>" for p in note.text.split("\n"))


def _table_xml(w: _Writer, sheet: Sheet, index: int, frames: dict | None = None) -> list[str]:
    locked = protection.odf_xml(sheet, w.wb) if sheet.protection is not None else ("", "")
    prints = w.prints[index]
    said = "" if prints.printed else ' table:print="false"'
    if prints.ranges:
        said += f' table:print-ranges="{xmlio.attr(prints.ranges)}"'
    out = [(f'<table:table table:name="{xmlio.attr(sheet.name)}" table:style-name="'
            f'{"ta2" if sheet.state != "visible" else "ta1"}_{index}"{locked[0]}{said}>{locked[1]}')]
    _rows, cols = sheet.extent()
    # columns: runs of equal width, visibility and default style
    default_w = sheet.default_width or DEFAULT_WIDTH
    colset = set(sheet.col_widths) | sheet.col_hidden | set(sheet.col_styles)
    ncols = max([cols] + [c + 1 for c in colset]) if (cols or colset) else 1
    col_breaks = {b for b in sheet.page.col_breaks if 0 < b < MAX_COLS}
    ncols = max([ncols] + [b + 1 for b in col_breaks])
    held = w.validated.get(index, ())  # (first row, first col, last row, last col, name)
    for _r1, _c1, _r2, c2, _name in held:
        ncols = max(ncols, c2 + 1)
    noted: dict = {}  # row -> column -> its comment's XML
    for (r, c), note in sorted(sheet.notes.items()):
        noted.setdefault(r, {})[c] = notes.odf_xml(note, _note_paras(w, note))
        ncols = max(ncols, c + 1)
    if frames:
        ncols = max([ncols] + [c + 1 for _r, c in frames])
    lead = prints.cols or (-1, -1)  # the columns and rows that stand on every page
    top = prints.rows or (-1, -1)
    ncols = max(ncols, lead[1] + 1, outline.limits(sheet))
    if sheet.row_outline.before and sheet.row_outline.runs or sheet.col_outline.before and sheet.col_outline.runs:
        w.wb.note(outline.SIDE)
    groups = outline.Write("column", sheet.col_outline, sheet.col_hidden, lead, out)
    level = outline.Levels(sheet.col_outline)
    run = None
    for c in range(ncols + 1):
        key = None if c == ncols else (sheet.col_widths.get(c, default_w), c in sheet.col_hidden,
                                       sheet.col_styles.get(c, 0), c in col_breaks, lead[0] <= c <= lead[1], level.at(c))
        if run and key == run[1]:
            run[0] += 1
            continue
        if run:
            width, hidden, st, brk, _titled, _level = run[1]
            attrs = f'table:style-name="{w.col_style(width, brk)}"'
            if run[0] > 1:
                attrs += f' table:number-columns-repeated="{run[0]}"'
            if hidden:
                attrs += ' table:visibility="collapse"'
            attrs += f' table:default-cell-style-name="{w.cell_style(st) or "Default"}"'
            groups.at(c - run[0])
            out.append(f"<table:table-column {attrs}/>")
        run = [1, key] if key is not None else None
    groups.at(None)
    # rows: the rows holding something one by one, the rows between them (blank, or inside merged ranges only) as
    # one repeated row each; merged ranges are swept from top to bottom
    # rows keep the sheet's default height (Excel's 15 pt), as a spreadsheet application lays out a SpreadsheetML
    # row with no height of its own; a row with wrapped text grows to fit it
    default_row = w.row_style(sheet.default_height or 15.0, True)
    styles = w.wb.styles
    wraps = {i for i, st in enumerate(styles) if st.align is not None and st.align.wrap}
    merges = sorted(sheet.merges)
    merged = {(m[0], m[1]) for m in merges}
    base = sheet.default_height or 15.0
    big = {i: min(h, 409.5) for i, st in enumerate(styles) if (h := optimal_height(st.font)) > base}
    rich = {}
    for (r, c), runs in sheet.rich.items():
        h = min(max((optimal_height(f) for _t, f in runs if f is not None), default=0), 409.5)
        if h > base and (r, c) not in merged:
            rich[r] = max(h, rich.get(r, 0))
    own = {r for r, cells in sheet.rows.items() if cells} | set(sheet.row_heights) | sheet.row_hidden
    rest = MAX_ROWS if sheet.rest_hidden is None else sheet.rest_hidden
    row_breaks = {b for b in sheet.page.row_breaks if 0 < b < MAX_ROWS}
    own |= row_breaks
    if top[0] >= 0:
        own |= set(top)
    own |= set(noted)
    ruled_at = sorted(held)
    if frames:
        own |= {r for r, _c in frames}
    linked = {(r, c): links.to_odf(target, w.wb.names) for r1, c1, r2, c2, target in links.kept(sheet)
              for r in (range(r1, r2 + 1) if r2 - r1 < 1024 else ()) for c in range(c1, min(c2, c1 + 1024) + 1)}
    bounds = set(own) | {r + 1 for r in own}
    for r1, _c1, r2, _c2 in merges:
        bounds.update((r1, r1 + 1, r2 + 1))
    for r1, _c1, r2, _c2, _name in ruled_at:
        bounds.update((r1, r2 + 1))
    if bounds and rest < max(bounds):
        bounds.add(rest)
    bounds = sorted(bounds | outline.bounds(sheet.row_outline))
    groups = outline.Write("row", sheet.row_outline, sheet.row_hidden, top, out)
    level = outline.Levels(sheet.row_outline)

    def between(first: int, end: int) -> None:  # rows that hold nothing
        for a, b, more in ((first, min(end, rest), ""), (max(first, rest), end, ' table:visibility="collapse"')):
            if b > a:
                out.append(f'<table:table-row table:style-name="{default_row}"'
                           + (f' table:number-rows-repeated="{b - a}"' if b - a > 1 else "") + more
                           + '><table:table-cell/></table:table-row>')
    active: list = []
    live: list = []
    k = j = 0
    nxt = 0
    for i, r in enumerate(bounds[:-1]):
        while k < len(merges) and merges[k][0] <= r:
            active.append(merges[k])
            k += 1
        active = [m for m in active if m[2] >= r]
        while j < len(ruled_at) and ruled_at[j][0] <= r:
            live.append(ruled_at[j])
            j += 1
        if live:
            live = [v for v in live if v[2] >= r]
        if r not in own and not active and not live and not level.at(r):
            continue
        n = bounds[i + 1] - r  # rows alike from r on (more than one only between rows of their own)
        if r > nxt:
            groups.at(nxt)
            between(nxt, r)
        groups.at(r)
        cells = sheet.rows.get(r) or {}
        h = sheet.row_heights.get(r)
        brk = r in row_breaks
        if h is not None:
            rs = w.row_style(h, True, brk)
        elif wraps and any(c.style in wraps and c.kind == "s" for c in cells.values()):
            rs = w.row_style(_wrapped_height(sheet, r, cells, styles, wraps, merged), False, brk)
        elif tall := max((big[c.style] for at, c in cells.items() if c.style in big and c.kind and (r, at) not in merged), default=rich.get(r)):
            rs = w.row_style(max(tall, rich.get(r, 0)), False, brk)  # (larger text than the default height has room for)
        else:
            rs = w.row_style(sheet.default_height or 15.0, True, True) if brk else default_row
        attrs = f'table:style-name="{rs}"'
        if n > 1:
            attrs += f' table:number-rows-repeated="{n}"'
        if sheet.hides(r):
            attrs += ' table:visibility="collapse"'
        columns: list = []
        for _r1, c1, _r2, c2, name in sorted(live, key=lambda v: v[1]):
            c1 = max(c1, columns[-1][1] + 1) if columns else c1  # one over another: the earlier column's counts
            if c1 <= c2:
                columns.append((c1, c2, name))
        out.append(_row_xml(w, attrs, cells, r, active, linked, frames, noted.get(r), columns))
        nxt = r + n
    groups.at(None)
    if rest < MAX_ROWS:
        between(nxt, MAX_ROWS)
    elif not own and not merges and not ruled_at and not sheet.row_outline.runs:
        out.append(f'<table:table-row table:style-name="{default_row}"><table:table-cell/></table:table-row>')
    out.append("</table:table>")
    return out


def _cell_xml(w: _Writer, tag: str, cell: Cell | None, span: tuple | None, link: str | None = None,
              runs: tuple | None = None) -> str:
    if span is None and link is None and runs is None and cell is not None and cell.formula is None:
        k, v = cell.kind, cell.value
        if k == "s" and "\n" not in v and "\t" not in v and "  " not in v and not v.startswith(" "):
            name = w.cell_style(cell.style)
            sa = f' table:style-name="{name}"' if name else ""
            return (f'<{tag}{sa} office:value-type="string" calcext:value-type="string"><text:p>{xmlio.plain(v)}'
                    f"</text:p></{tag}>")
        if k == "n" and type(v) is int and "%" not in w.wb.styles[cell.style].numfmt:
            name = w.cell_style(cell.style)
            sa = f' table:style-name="{name}"' if name else ""
            return (f'<{tag}{sa} office:value-type="float" office:value="{v}" calcext:value-type="float">'
                    f"<text:p>{v}</text:p></{tag}>")
    attrs = ""
    if span:
        attrs += f' table:number-columns-spanned="{span[1]}" table:number-rows-spanned="{span[0]}"'
    if cell is None:
        return f"<{tag}{attrs}/>"
    name = w.cell_style(cell.style)
    if name:
        attrs = f' table:style-name="{name}"' + attrs
    if cell.formula is not None:
        attrs += f' table:formula="{xmlio.attr(fx.to_odf(cell.formula))}"'
        if cell.array and (whole := _ARRAY.fullmatch(cell.array)):
            c1, r1, c2, r2 = whole.groups()
            wide = col_number(c2) - col_number(c1) + 1 if c2 else 1
            attrs += f' table:number-matrix-columns-spanned="{wide}" table:number-matrix-rows-spanned="{int(r2) - int(r1) + 1 if r2 else 1}"'
    attrs += _value_attrs(cell, w.wb.styles[cell.style].numfmt if cell.style < len(w.wb.styles) else "General")
    if cell.kind is None:
        return f"<{tag}{attrs}/>"
    text = _display(cell)
    if runs is not None:
        if cell.kind == "s" and "".join(t for t, _f in runs) == text:
            font = w.wb.styles[cell.style if cell.style < len(w.wb.styles) else 0].font
            return f"<{tag}{attrs}>{_rich_paras(w, runs, font, link)}</{tag}>"
        w.plain += 1
    if link is not None:  # OpenDocument links text: that of a number's or a result's paragraph, the value staying beside it
        a = f'<text:a xlink:type="simple" xlink:href="{xmlio.attr(link)}">'
        paras = "".join(f"<text:p>{a}{_para(p)}</text:a></text:p>" if p else "<text:p/>" for p in text.split("\n"))
    elif "\n" in text:
        paras = "".join(f"<text:p>{_para(p)}</text:p>" for p in text.split("\n"))
    else:
        paras = f"<text:p>{_para(text)}</text:p>"
    return f"<{tag}{attrs}>{paras}</{tag}>"


def _para(s: str) -> str:
    if s.isdigit():
        return s
    s = xmlio.plain(s)
    if "  " in s or s.startswith(" ") or "\t" in s:
        s = re.sub(r"(?<= ) +|^ +", lambda m: f'<text:s text:c="{len(m.group())}"/>', s)
        s = s.replace("\t", "<text:tab/>")
    return s


_DECL = '<?xml version="1.0" encoding="UTF-8"?>\n'


def _ns(*prefixes) -> str:
    return " ".join(f'xmlns:{p}="{NS[p]}"' for p in prefixes)


def _page_xml(i: int, page: Page, heads: hfcode.Write) -> str:
    m = page.margins
    # where a header is shown the page begins with it, and it takes the room to where Excel's sheet begins
    top, bottom = (hfcode.Write.shown(page, which) for which in ("header", "footer"))
    props = [(f'fo:margin-left="{m[0]:.4f}in" fo:margin-right="{m[1]:.4f}in" fo:margin-top="{m[4] if top else m[2]:.4f}in" '
              f'fo:margin-bottom="{m[5] if bottom else m[3]:.4f}in"')]
    if page.paper:
        pw, ph = page.paper
        if page.landscape:
            pw, ph = ph, pw
        props.append(f'fo:page-width="{_pt(pw)}" fo:page-height="{_pt(ph)}"')
    props.append(f'style:print-orientation="{"landscape" if page.landscape else "portrait"}"')
    props.append('style:print="objects charts drawings zero-values' + (' grid' if page.grid else "") + '"')
    props.append(f'style:print-page-order="{"ltr" if page.over_then_down else "ttb"}" style:first-page-number="'
                 f'{"continue" if page.first_page is None else page.first_page}"')
    if page.fit:
        props.append(f'style:scale-to-X="{page.fit[0]}" style:scale-to-Y="{page.fit[1]}"')
    else:
        props.append(f'style:scale-to="{page.scale}%"')
    cen = {(True, True): "both", (True, False): "horizontal", (False, True): "vertical"}.get(tuple(page.center))
    if cen:
        props.append(f'style:table-centering="{cen}"')
    return f'<style:page-layout style:name="pm{i}"><style:page-layout-properties {" ".join(props)}/>' + "".join(
        f'<style:{which}-style><style:header-footer-properties fo:min-height="{max(room, 0):.4f}in" fo:margin-left="0in" fo:margin-right="0in" fo:margin-{side}="{max(room - heads.height(page, which), 0):.4f}in"/></style:{which}-style>'
        for which, there, room, side in (("header", top, m[2] - m[4], "bottom"), ("footer", bottom, m[3] - m[5], "top")) if there
    ) + "</style:page-layout>"



def write(wb: Workbook, path: str | Path) -> None:
    if not wb.sheets:
        raise OfficeportError("A workbook needs at least one sheet")
    w = _Writer(wb)
    formats = condwrite.Ods(w.data_style)
    drawn_parts = None
    if wb.unprinted or any(sheet.drawings for sheet in wb.sheets):  # what writes drawings is loaded for them only
        from . import drawods
        drawn_parts = drawods.Ods(wb, DEFAULT_WIDTH)
    frames_files = drawn_parts.files if drawn_parts else {}
    frames_styles = drawn_parts.styles if drawn_parts else []
    w.prints = [odsprint.Write(wb, i) for i in range(len(wb.sheets))]
    names: dict = {}  # a sheet's index, or None for the whole workbook -> the names
    for d in wb.names:
        if d.name == filters.NAME and d.sheet is not None and wb.sheets[d.sheet].autofilter is not None:
            continue  # said by the database range
        if d.sheet is not None and 0 <= d.sheet < len(wb.sheets) and d.name in w.prints[d.sheet].told:
            continue  # said by the table
        f = d.formula
        toks = [t for t in fx.tokens(f) if t[0] != "space"]
        if len(toks) == 1 and toks[0][0] == "ref":
            odf = fx.to_odf(f)[4:]  # "[$Sheet1.$A$1:.$B$2]"
            addr = odf[1:-1]
            first = addr.split(":")[0]
            names.setdefault(d.sheet, []).append(f'<table:named-range table:name="{xmlio.attr(d.name)}" table:base-cell-address='
                         f'"{xmlio.attr(first if "." in first and not first.startswith(".") else "$" + _sheet_q(wb, d) + ".$A$1")}" '
                         f'table:cell-range-address="{xmlio.attr(addr)}"/>')
        else:
            names.setdefault(d.sheet, []).append(f'<table:named-expression table:name="{xmlio.attr(d.name)}" table:base-cell-address='
                         f'"${_sheet_q(wb, d)}.$A$1" table:expression="{xmlio.attr(fx.to_odf(f))}"/>')
    tables = []
    rules = []  # table:content-validation, named across the sheets
    w.validated = {}
    for i, sheet in enumerate(wb.sheets):
        for v in sheet.validations:
            name = f"val{len(rules) + 1}"
            rules.append(validation.odf_xml(v, name, sheet.name))
            w.validated.setdefault(i, []).extend((*at, name) for at in v.ranges)
    for i, sheet in enumerate(wb.sheets):
        w.rich = sheet.rich
        tables.extend(_table_xml(w, sheet, i, drawn_parts.sheet(sheet) if sheet.drawings else None))
        if i in names:
            tables.insert(len(tables) - 1, f"<table:named-expressions>{''.join(names[i])}</table:named-expressions>")
        if sheet.conditions:
            tables.insert(len(tables) - 1, formats.table(sheet))  # before </table:table>
    auto = []
    pages = []
    heads = hfcode.Write(wb, _text_props)
    for i, sheet in enumerate(wb.sheets):
        tab = f' table:tab-color="#{sheet.tab_color.lower()}"' if sheet.tab_color else ""
        disp = "false" if sheet.state != "visible" else "true"
        style = "ta2" if sheet.state != "visible" else "ta1"
        auto.append(f'<style:style style:name="{style}_{i}" style:family="table" style:master-page-name="mp{i}">'
                    f'<style:table-properties table:display="{disp}" style:writing-mode='
                    f'"{"rl-tb" if sheet.right_to_left else "lr-tb"}"{tab}/></style:style>')
        pages.append(_page_xml(i, sheet.page, heads))
    base = wb.styles[0]
    masters = "".join(heads.master(i, sheet.page) for i, sheet in enumerate(wb.sheets))
    w.fonts.update((base.font.name, *(font.name for font in heads.fonts)))
    fonts = "".join(f'<style:font-face style:name="{xmlio.attr(f)}" svg:font-family="{xmlio.attr(f)}"/>'
                    for f in sorted(w.fonts))
    # content.xml is written piece by piece (the tables of a big sheet are hundreds of megabytes joined)
    more = ("xlink",) if frames_files or any(links.kept(sheet) for sheet in wb.sheets) else ()
    if any(sheet.notes for sheet in wb.sheets):
        more = (*more, "dc")
    if any(sheet.protection is not None for sheet in wb.sheets):
        more = (*more, "loext")
    draw_ns = f' xmlns:draw="{drawods.DRAW_NS}"' if frames_files or frames_styles else ""
    content_head = (_DECL + '<office:document-content '
                    f'{_ns("office", "style", "text", "table", "number", "fo", "svg", "of", "calcext", *more)}{draw_ns} '
                    f'office:version="1.3"><office:font-face-decls>{fonts}</office:font-face-decls>'
                    f'<office:automatic-styles>{"".join(w.auto_xml)}{"".join(auto)}{"".join(w.data_xml)}'
                    f'{"".join(w.cell_xml)}{"".join(frames_styles)}{"".join(w.run_xml)}</office:automatic-styles><office:body><office:spreadsheet{" table:structure-protected=" + chr(34) + "true" + chr(34) if wb.locked else ""}>'
                    + calc.odf_xml(wb)
                    + (f"<table:content-validations>{''.join(rules)}</table:content-validations>" if rules else ""))
    content_tail = ((f"<table:named-expressions>{''.join(names[None])}</table:named-expressions>" if None in names else "")
                    + filters.odf_xml(wb)
                    + "</office:spreadsheet></office:body></office:document-content>")
    default_ds = w.data_style(base.numfmt) if base.numfmt != "General" else None
    default_cell = _cell_style_xml("Default", base, default_ds, parent="")
    styles = (_DECL + f'<office:document-styles {_ns("office", "style", "text", "table", "number", "fo", "svg")} '
              f'office:version="1.3"><office:font-face-decls>{fonts}</office:font-face-decls><office:styles>'
              f'<style:default-style style:family="table-cell">{_text_props(base.font)}</style:default-style>'
              + (w.data_xml[-1] if default_ds and default_ds in w.data_xml[-1] else "")
              + "".join(x for x in w.data_xml if any(f'style:name="{n}"' in x for n in set(formats.data) - {default_ds}))
              + (drawn_parts.definitions() if drawn_parts else "")
              + f"{default_cell}{''.join(formats.styles)}</office:styles><office:automatic-styles>{heads.styles()}{''.join(pages)}</office:automatic-styles>"
              f"<office:master-styles>{masters}</office:master-styles></office:document-styles>")
    settings = _settings_xml(wb)
    manifest = (_DECL + f'<manifest:manifest {_ns("manifest")} manifest:version="1.3">'
                f'<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="{MIME}"/>'
                + "".join(f'<manifest:file-entry manifest:full-path="{n}" manifest:media-type="text/xml"/>'
                          for n in ("content.xml", "styles.xml", "meta.xml", "settings.xml"))
                + "".join(f'<manifest:file-entry manifest:full-path="{n}" manifest:media-type="{mime}"/>'
                          for n, (_data, mime) in frames_files.items())
                + "</manifest:manifest>")
    meta = (_DECL + f'<office:document-meta {_ns("office", "meta")} office:version="1.3"><office:meta>'
            "<meta:generator>officeport</meta:generator></office:meta></office:document-meta>")
    path = Path(path)
    tmp = path.with_name(path.name + ".part")
    try:
        with zipfile.ZipFile(tmp, "w") as z:
            z.writestr(zipfile.ZipInfo("mimetype"), MIME, compress_type=zipfile.ZIP_STORED)
            info = zipfile.ZipInfo("content.xml")
            info.compress_type = zipfile.ZIP_DEFLATED
            big = sum(len(t) for t in tables) > 1 << 30  # Zip64 only when it may be needed
            with z.open(info, "w", force_zip64=big) as f:
                f.write(content_head.encode("utf-8"))
                chunk: list[str] = []
                size = 0
                for piece in tables:
                    chunk.append(piece)
                    size += len(piece)
                    if size > 1 << 20:
                        f.write("".join(chunk).encode("utf-8"))
                        chunk, size = [], 0
                f.write("".join(chunk).encode("utf-8"))
                f.write(content_tail.encode("utf-8"))
            del tables
            for name, data in (("styles.xml", styles), ("meta.xml", meta),
                               ("settings.xml", settings), ("META-INF/manifest.xml", manifest)):
                z.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=6)
            for name, (data, _mime) in frames_files.items():
                if not name.endswith("/"):
                    z.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=6)
        tmp.replace(path)
        condwrite.report(wb, formats.more)
        if w.plain:
            wb.lost[RICH] = max(wb.lost[RICH], w.plain)
        if drawn_parts:
            drawn_parts.report()
    finally:
        if tmp.exists():
            tmp.unlink()


def _sheet_q(wb: Workbook, d: Name) -> str:
    name = wb.sheets[d.sheet if d.sheet is not None else 0].name
    return name if re.fullmatch(r"[\w¡-￿]+", name) else "'" + name.replace("'", "''") + "'"


def _settings_xml(wb: Workbook) -> str:
    entries = []
    for sheet in wb.sheets:
        items = []
        if sheet.freeze:
            fr, fc = sheet.freeze
            items.append(_ci("HorizontalSplitMode", "short", "2" if fc else "0"))
            items.append(_ci("VerticalSplitMode", "short", "2" if fr else "0"))
            items.append(_ci("HorizontalSplitPosition", "int", str(fc)))
            items.append(_ci("VerticalSplitPosition", "int", str(fr)))
            items.append(_ci("ActiveSplitRange", "short", "2"))
            items.append(_ci("PositionLeft", "int", "0"))
            items.append(_ci("PositionRight", "int", str(fc)))
            items.append(_ci("PositionTop", "int", "0"))
            items.append(_ci("PositionBottom", "int", str(fr)))
        items.append(_ci("ZoomType", "short", "0"))
        items.append(_ci("ZoomValue", "int", str(sheet.zoom)))
        items.append(_ci("ShowGrid", "boolean", "true" if sheet.show_grid else "false"))
        entries.append(f'<config:config-item-map-entry config:name="{xmlio.attr(sheet.name)}">{"".join(items)}'
                       "</config:config-item-map-entry>")
    active = wb.sheets[wb.active if 0 <= wb.active < len(wb.sheets) else 0].name
    return (_DECL + f'<office:document-settings {_ns("office", "config", "ooo")} office:version="1.3"><office:settings>'
            '<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views">'
            '<config:config-item-map-entry>' + _ci("ViewId", "string", "view1")
            + f'<config:config-item-map-named config:name="Tables">{"".join(entries)}</config:config-item-map-named>'
            + _ci("ActiveTable", "string", active)
            + "</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>"
            "</office:settings></office:document-settings>")


def _ci(name: str, typ: str, value: str) -> str:
    return f'<config:config-item config:name="{name}" config:type="{typ}">{xmlio.plain(value)}</config:config-item>'

