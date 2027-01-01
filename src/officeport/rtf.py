"""Reading a Rich Text Format document (.rtf) into the document model.

Written from Microsoft's Rich Text Format specification, version 1.9.1 (2008). The file is read as a stream of
groups, control words and text with an explicit stack (no recursion, so deep nesting is no danger). Character and
paragraph properties live in the group's state as RTF says; the stylesheet's styles are applied where a paragraph or
run names them (\\s, \\cs) and the properties written after them override. List numbers are taken from the text the
writer put in \\listtext (the number as shown). Fields show their result, except PAGE and NUMPAGES, which the layout
fills in. Pictures (\\pict) are kept in the document model's own picture store for the PDF writer.
"""

from __future__ import annotations

import os
import re
from pathlib import Path
from xml.etree import ElementTree

from . import borders, escher, textframes
from .counting import CODES, RTF_NOTES, RTF_PAGES
from .errors import OfficeportError
from .model import (
    Cell,
    Document,
    Floating,
    Inline,
    Paragraph,
    Picture,
    Row,
    Section,
    Table,
    field_link,
    heading_name,
    shared_columns,
    wide_marks,
)
from .numbering import Counted, Level, NoteNumbers, count, counted_as, field_format, shown

MAX_SIZE = 256 << 20
MAX_DEPTH = 4000
MAX_LISTS = 16 << 20
MAX_BLOCKS = 400_000
MAX_PICTURES = 5000
_TOKEN = re.compile(r"\\([a-zA-Z]{1,32})(-?[0-9]{1,10})? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z])|([{}])|([^\\{}\r\n]+)|[\r\n]+")
_CHARSETS = {0: None, 2: "symbol", 77: "mac_roman", 128: "cp932", 129: "cp949", 130: "johab", 134: "gbk", 136: "cp950",
             161: "cp1253", 162: "cp1254", 163: "cp1258", 177: "cp1255", 178: "cp1256", 186: "cp1257", 204: "cp1251",
             222: "cp874", 238: "cp1250", 255: "cp437"}
_SPECIAL = {"emdash": "—", "endash": "–", "bullet": "•", "lquote": "‘", "rquote": "’", "ldblquote": "“", "rdblquote": "”",
            "emspace": "\u2003", "enspace": "\u2002", "qmspace": "\u2005", "zwj": "\u200d", "zwnj": "\u200c",
            "ltrmark": "\u200e", "rtlmark": "\u200f", "zwbo": "\u200b", "zwnbo": "\u2060"}
_SKIP = {"info", "xmlnstbl", "rsidtbl", "generator", "themedata", "colorschememapping", "latentstyles", "datastore",
         "pgdsctbl", "docvar", "userprops", "bkmkend", "listtable", "listoverridetable", "revtbl", "filetbl",
         "mmathPr", "pnseclvl", "ftnsep", "ftnsepc", "aftnsep", "aftnsepc", "xe", "tc", "atnid", "atnauthor", "annotation",
         "atndate", "atnref", "objdata", "nonshppict", "blipuid", "picprop", "fldtype", "falt", "panose", "fontemb",
         "fontfile", "template", "operator", "company", "title", "subject", "author", "keywords", "comment", "doccomm",
         "creatim", "revtim", "printim", "buptim", "hlinkbase", "formfield", "ffname", "ffdeftext", "ffformat",
         "ffhelptext", "ffstattext", "ffentrymcr", "ffexitmcr", "ffl", "datafield", "pn", "pntxta", "pntxtb", "wgrffmtfilter",
         "listpicture", "passwordhash", "protusertbl", "mhtmltag", "htmltag", "background", "shprslt", "objclass", "objname",
         "result", "txfieldtext", "category", "manager", "lsdlockedexcept", "ud", "upr", "factoidname", "oldcprops",
         "oldpprops", "oldsprops", "oldtprops", "pxe", "bxe", "ixe", "rxe", "txe", "tcn", "private", "cfchspace", "dxfrtext",
         "ebcstart", "ebcend", "gcw", "gridtbl", "nesttableprops_unused", "headerb", "footerb", "svb", "staticval",
         "propname", "linkval", "macpict", "pmmetafile", "keycode", "fchars", "lchars"}
def _tw(n: int | None, default: float = 0.0) -> float:
    return n / 20.0 if n is not None else default


class Flow:
    """A stream of blocks being built: the body, a header or footer, a note, a text box."""

    def __init__(self):
        self.blocks: list = []
        self.items: list = []
        self.label: Inline | None = None
        self.anchors: list = []  # names of the bookmarks met since the last paragraph's end
        self.tables: list = []  # one TableBuilder per nesting level (\itap)
        self.last_pp: dict = {}


class TableBuilder:
    def __init__(self):
        self.rows: list = []
        self.rtl = False
        self.cells: list = []  # the blocks of the finished cells of the row being read
        self.blocks: list = []  # the blocks of the cell being read
        self.defs: dict | None = None  # the row definition (\trowd ... \cellx)


def _new_row_defs() -> dict:
    return {"left": 0.0, "align": "left", "rtl": False, "height": 0.0, "exact": False, "header": False, "keep": False,
            "pad": {}, "cells": [], "cell": _new_cell(), "borders": {}}


def _new_cell() -> dict:
    return {"borders": {}, "fill": None, "valign": "top", "turn": 0, "hide_mark": False, "vmerge": None, "hmerge": None, "pad": {}}

EAST_ASIAN = {"ea_sz": "sz", "ea_b": "b", "ea_i": "i"}  # what follows \dbch -> what it is for the text it is about
TAB_WORDS = frozenset(("tx", "tb", "tqr", "tqc", "tqdec", "tldot", "tlhyph", "tlul", "tlth", "tleq", "tlmdot"))


class State:
    __slots__ = ("bidi_run", "border", "cp", "dest", "field", "flow", "maths", "own_pard", "pict", "pp", "shape", "slot", "started", "tab", "uc")

    def __init__(self):
        self.cp: dict = {}
        self.pp: dict = {}
        self.dest = "body"
        self.uc = 1
        self.slot = "ascii"
        self.bidi_run = False
        self.flow: Flow | None = None
        self.field = None
        self.pict = None
        self.shape = None
        self.border = None  # where border words go: ("para" | "cell" | "row", edge)
        self.maths = None  # the part of an equation this group is
        self.tab = None  # the kind and leader of the next tab stop
        self.started = None  # what this group started: closed with it
        self.own_pard = False  # a paragraph's settings began in this group

    def copy(self) -> State:
        s = State()
        s.cp, s.pp, s.dest, s.uc, s.slot, s.bidi_run = self.cp, self.pp, self.dest, self.uc, self.slot, self.bidi_run
        s.flow, s.field, s.pict, s.shape, s.border, s.tab = self.flow, self.field, self.pict, self.shape, self.border, self.tab
        s.maths = self.maths
        return s


_LIST_TOKEN = re.compile(r"\\'([0-9a-fA-F]{2})|\\([a-z]+)(-?\d+)? ?|\\(.)|([{}])|([^\\{}\r\n]+)")
# A text frame's words: which part of a .docx's framePr each is, and its value (None: the number's)
FRAME = {"absw": ("w", None), "absh": ("h", None), "posx": ("x", None), "posnegx": ("x", None), "posy": ("y", None),
         "posnegy": ("y", None), "dfrmtxty": ("vSpace", None), "dfrmtxtx": ("hSpace", None), "dropcapli": ("lines", None),
         "dropcapt": ("dropCap", None), "nowrap": ("wrap", "notBeside"), "wraparound": ("wrap", "around"),
         "wraptight": ("wrap", "tight"), "wrapthrough": ("wrap", "through"), "wrapdefault": ("wrap", "auto"), "overlay": ("wrap", "none"),
         "phmrg": ("hAnchor", "margin"), "phpg": ("hAnchor", "page"), "phcol": ("hAnchor", "text"),
         "pvmrg": ("vAnchor", "margin"), "pvpg": ("vAnchor", "page"), "pvpara": ("vAnchor", "text"),
         "posxl": ("xAlign", "left"), "posxc": ("xAlign", "center"), "posxr": ("xAlign", "right"), "posxi": ("xAlign", "inside"),
         "posxo": ("xAlign", "outside"), "posyt": ("yAlign", "top"), "posyc": ("yAlign", "center"), "posyb": ("yAlign", "bottom"),
         "posyin": ("yAlign", "inside"), "posyout": ("yAlign", "outside")}
_RESTARTS = {"rstcont": "continuous", "restart": "eachSect", "rstpg": "eachPage"}
_NOTE_WORD = re.compile(r"(s?)(a?)ftn(start|" + "|".join((*RTF_NOTES, *_RESTARTS)) + ")")


def _group(text: str, word: str) -> str:
    """The inside of the first group that begins with a control word ("" when there is none or it is too long)."""
    at = text.find("\\" + word)
    if at < 0:
        return ""
    depth = 0
    for m in re.compile(r"\\.|[{}]", re.DOTALL).finditer(text, at, at + MAX_LISTS):
        if m[0] == "{":
            depth += 1
        elif m[0] == "}":
            depth -= 1
            if depth < 0:
                return text[at:m.start()]
    return ""


def _lists(text: str) -> tuple[dict, dict]:
    """\\ls number -> (list id, level -> Level), from \\listtable and \\listoverridetable, and \\ls number -> the levels'
    "li" and "f" as written."""
    tables: dict = {}
    depth, levels, entry, into = 0, [], None, None
    uc, instead = 1, 0  # characters that stand in for one of \\u, and how many of them are still to come
    for m in _LIST_TOKEN.finditer(_group(text, "listtable")):
        code, word, param, _symbol, brace, chars = m.groups()
        value = int(param) if param is not None else 0
        if brace:
            depth += 1 if brace == "{" else -1
            if brace == "}" and into is not None and depth < into:
                into = None
        elif word == "list":
            levels = []
        elif word == "listlevel":
            entry = {"fmt": "decimal", "start": 1, "legal": False, "text": []}
            levels.append(entry)
        elif word == "listid":
            tables[value] = levels
        elif entry is None:
            continue
        elif word in ("levelnfc", "levelnfcn"):
            entry["fmt"] = CODES.get(value, str(value))
        elif word == "levelstartat":
            entry["start"] = value
        elif word == "levellegal":
            entry["legal"] = param is None or value != 0
        elif word == "leveltext":
            into, instead = depth, 0
        elif word == "uc":
            uc = max(value, 0)
        elif word in ("li", "f") and into is None:
            entry[word] = value
        elif into is not None and depth == into:
            if word == "u" and param is not None:
                entry["text"].append(chr(value % 65536))
                instead = uc  # what older programs show for it follows
            elif code is not None and instead:
                instead -= 1
            elif code is not None:
                entry["text"].append(int(code, 16))
            elif chars:
                entry["text"].append(chars[instead:])
                instead = max(instead - len(chars), 0)
    made: dict = {}
    for lid, found in tables.items():
        made[lid] = {}
        for k, e in enumerate(found[:9]):
            said = "".join(c if isinstance(c, str) else f"%{c + 1}" if c < 9 else bytes([c]).decode("cp1252", "replace")
                           for c in e["text"][1:])  # the first number is the text's length
            made[lid][k] = Level(e["fmt"], said.removesuffix(";"), e["start"], e["legal"])
    out: dict = {}
    looks: dict = {}
    lid, starts, at = None, {}, -1
    for m in _LIST_TOKEN.finditer(_group(text, "listoverridetable")):
        word, param = m[2], m[3]
        value = int(param) if param is not None else 0
        if word == "listoverride":
            lid, starts, at = None, {}, -1
        elif word == "listid":
            lid = value
        elif word == "lfolevel":
            at += 1
        elif word == "levelstartat" and at >= 0:
            starts[at] = value
        elif word == "ls" and lid in made:
            out[value] = (lid, {k: Level(v.fmt, v.text, starts.get(k, v.start), v.legal) for k, v in made[lid].items()})
            looks[value] = tables[lid]
    return out, looks


class Reader:
    def __init__(self, path: str | Path):
        self.path = Path(path)
        self.doc = Document()
        self.doc.add_spacing = True  # space after and space before add up unless the file says otherwise
        self.doc.compat = 15
        self.fonts: dict[int, tuple[str, int]] = {}  # number -> (name, charset)
        self.colors: list = []
        self.tab_run = False  # the last word was about tab stops
        self.styles: dict[tuple, dict] = {}  # ("p" | "c", number) -> {"pp", "cp", "based"}
        self.default_font = 0
        self.waiting: tuple | None = None  # a shape set in a line, and its flow, until the picture that keeps its room
        self.drawer = None  # escher.Drawer, once there is a shape
        self.shape_pictures: dict = {}
        self.by_libreoffice = False
        self.codepage = "cp1252"
        self.defchp: dict = {}
        self.defpap: dict = {}
        self.doc_section = {"page_width": 612.0, "page_height": 792.0, "top": 72.0, "bottom": 72.0, "left": 72.0,
                            "right": 72.0, "gutter": 0.0}
        self.sect: dict = {}
        self.sect_headers: dict = {}
        self.sect_footers: dict = {}
        self.sections: list = []
        self.rp_cache: dict = {}
        self.footnotes = 0
        self.note_numbers = NoteNumbers()
        self.endnotes = 0
        self.blocks_read = 0
        self.pictures = 0
        self.pard_open = False  # a \pard since the last paragraph ended: \sect then ends that paragraph, even empty
        self.body = Flow()
        self.font_entry: dict | None = None
        self.color_entry: list = []
        self.style_entry: dict | None = None
        self.pending_bytes = bytearray()
        self.pending_state = None
        self.source_text = ""
        self.label_says: dict = {}  # the words about characters a list's label has itself
        self.level_indent: int | None = None  # the list level's indent, until the paragraph's words give one
        self.list_looks: dict = {}
        self.lists: dict | None = None  # what \\ls numbers stand for, read when the first one is used
        self.counters: dict = {}  # list -> its counters
        self.skip = 0  # characters to skip after \u

    # --- reading -----------------------------------------------------------------------------------

    def read(self) -> Document:
        try:
            size = self.path.stat().st_size
        except OSError as e:
            raise OfficeportError(f"The file cannot be read ({type(e).__name__})") from None
        if size > MAX_SIZE:
            raise OfficeportError("The document is too large")
        data = self.path.read_bytes()
        if not data.lstrip()[:5] == b"{\\rtf":
            raise OfficeportError("Not an RTF document")
        # its files leave things out: the fill of a shape without one (left out it means white), where an object stands against the page
        self.by_libreoffice = re.search(rb"\{\\\*\\generator LibreOffice", data[:1_000_000]) is not None
        self.doc.grid_in_tables = not self.by_libreoffice  # unless \nolnhtadjtbl says otherwise
        try:
            self.parse(data.decode("latin-1"))
            self.finish()
            textframes.gather_all(self.doc)
            return self.doc
        except (KeyError, IndexError, AttributeError, TypeError, ValueError, RecursionError, MemoryError, OverflowError,
                LookupError, UnicodeError) as e:
            if os.environ.get("OFFICEPORT_DEBUG"):
                raise
            raise OfficeportError(f"The document is damaged ({type(e).__name__})") from None

    def parse(self, text: str) -> None:
        self.source_text = text
        stack: list[State] = []
        state = State()
        state.flow = self.body
        pos, n = 0, len(text)
        match = _TOKEN.match
        while pos < n:
            m = match(text, pos)
            if m is None:
                pos += 1
                continue
            pos = m.end()
            word, param, hexa, symbol, brace, chars = m.groups()
            if hexa is not None:
                if self.skip:
                    self.skip -= 1
                    continue
                self.pending_bytes.append(int(hexa, 16))
                self.pending_state = state
                continue
            if self.pending_bytes:
                self.flush_bytes()
            if brace == "{":
                if len(stack) >= MAX_DEPTH:
                    raise OfficeportError("The document's groups are nested too deeply")
                stack.append(state)
                state = state.copy()
                self.skip = 0
                continue
            if brace == "}":
                if not stack:
                    break  # the document's own group has ended
                self.close(state, stack[-1])
                inner, state = state, stack.pop()
                if inner.own_pard and self.by_libreoffice and inner.dest == state.dest == "body" and inner.flow is state.flow \
                        and (self.pard_open or state.flow.items):
                    # the paragraph going on was begun in this group (a table of contents is one field, and its last entry
                    # ends after it): it does not get the settings of the paragraph the group began in
                    state.pp, state.own_pard = inner.pp, True
                self.skip = 0
                continue
            if chars is not None:
                if self.skip:
                    cut = min(self.skip, len(chars))
                    self.skip -= cut
                    chars = chars[cut:]
                if chars:
                    self.text(state, chars)
                continue
            if symbol is not None:
                if self.skip:
                    self.skip -= 1
                    continue
                self.symbol(state, symbol)
                continue
            if word is None:
                continue  # line ends: not text in RTF
            value = int(param) if param is not None else None
            if word == "bin":
                count = max(value or 0, 0)
                if state.dest == "pict" and state.pict is not None:
                    state.pict["bin"] = text[pos:pos + count].encode("latin-1")
                pos += count
                continue
            if self.skip and word not in ("u",):
                self.skip -= 1
                continue
            self.control(state, word, value, stack)
        if self.pending_bytes:
            self.flush_bytes()

    def read_lists(self) -> None:
        if self.lists is None:
            self.lists, self.list_looks = _lists(self.source_text)

    def list_look(self, pp: dict, what: str) -> int | None:
        """The indent ("li") or font ("f") the list's level is given in the list table."""
        self.read_lists()
        levels = self.list_looks.get(pp.get("ls"), ())
        k = pp.get("ilvl", 0)
        return levels[k].get(what) if 0 <= k < len(levels) else None

    def count(self, para: Paragraph, pp: dict) -> None:
        """How a list counts this paragraph. What it shows is \\listtext's to say: the counters follow that."""
        self.read_lists()
        key, levels = self.lists.get(pp.get("ls"), (None, {}))
        level = pp.get("ilvl")
        if level is None:  # a heading's level comes from its style, which LibreOffice leaves for the reader to know
            outline = para.pp.get("outline")
            level = outline if isinstance(outline, int) and outline in levels else 0
        if level not in levels:
            return
        counters = self.counters.setdefault(key, [None] * 9)
        count(counters, level, levels[level].start)
        text = para.label.text.strip()  # LibreOffice puts a space before the number, which no list shows
        for k, value in counted_as(levels, level, text).items():
            counters[k] = value
        if shown(levels, level, counters).strip() == text:
            para.label.text = shown(levels, level, counters)
            para.counted = Counted(key, level, levels, tuple(counters))

    def flush_bytes(self) -> None:
        data = bytes(self.pending_bytes)
        self.pending_bytes.clear()
        state = self.pending_state
        if state is None:
            return
        font = self.fonts.get(state.cp.get("f", self.default_font))
        if state.dest == "fonttbl" and self.font_entry is not None:  # a font's own name, in its own character set
            font = ("", self.font_entry.get("charset", 0))
        codec = _CHARSETS.get(font[1]) if font else None
        if codec == "symbol":
            text = "".join(chr(0xF000 + b) for b in data)
        else:
            text = data.decode(codec or self.codepage, "replace")
        self.text(state, text)

    # --- text --------------------------------------------------------------------------------------

    def text(self, state: State, chars: str) -> None:
        dest = state.dest
        if dest == "body" or dest == "listtext":
            if state.cp.get("v"):
                return
            flow = state.flow
            rp = self.rp(state)
            if dest == "listtext":
                if flow.label is None:
                    flow.label = Inline("t", "", rp, ("nothing", "left"))
                    self.label_says = state.cp
                flow.label.text += chars
                return
            items, link = flow.items, state.field["link"] if state.field else None
            if items and items[-1].kind == "t" and items[-1].rp is rp and items[-1].link == link:
                items[-1].text += chars
            else:
                items.append(Inline("t", chars, rp, None, link))
        elif dest == "maths":
            from .maths import rtf_text

            if self.maths_rp is None:
                self.maths_rp = self.rp(state)
            rtf_text(state.maths, chars)
        elif dest == "bkmkstart":
            if state.flow.anchors and len(state.flow.anchors[-1]) < 200:
                state.flow.anchors[-1] += chars
        elif dest == "fonttbl":
            if self.font_entry is not None:
                self.font_entry["name"] += chars
                if ";" in chars:
                    self.end_font()
        elif dest == "colortbl":
            for _ in range(chars.count(";")):
                self.colors.append(self.color_hex(self.color_entry))
                self.color_entry = []
        elif dest == "style":
            if self.style_entry is not None:
                self.style_entry["name"] += chars
        elif dest == "fldinst":
            if state.field is not None and len(state.field["instr"]) < 4096:
                state.field["instr"] += chars
        elif dest == "pict":
            if state.pict is not None and len(state.pict["hex"]) < MAX_SIZE:
                state.pict["hex"].append(chars)
        elif dest in ("sn", "sv") and state.shape is not None:
            state.shape["_" + dest] += chars

    def symbol(self, state: State, ch: str) -> None:
        if ch == "~":
            self.text(state, "\xa0")
        elif ch == "_":
            self.text(state, "‑")
        elif ch in "\\{}":
            self.text(state, ch)
        elif ch == "*":
            state.dest = "maybe" if state.dest not in ("skip",) else "skip"
        elif ch == "|" or ch == ":" or ch == "-":
            pass
        elif ch == "\t":
            self.control(state, "tab", None, [])
        elif ch == "\n" or ch == "\r":
            self.control(state, "par", None, [])

    def rp(self, state: State) -> dict:
        """The model's run properties for the group's character properties (one dict per distinct set)."""
        cp = state.cp
        if any(name in cp for name in EAST_ASIAN):  # LibreOffice gives East Asian text a size and weight of its own
            own = {k: cp[name] for name, k in EAST_ASIAN.items() if name in cp} if state.slot == "eastAsia" else {}
            cp = {**{k: v for k, v in cp.items() if k not in EAST_ASIAN}, **own}
        if state.slot == "eastAsia":  # quotation marks and the like, which both kinds of fonts have, are East Asian here
            cp = {**cp, "hint": "eastAsia"}
        key = (tuple(sorted(cp.items())), state.bidi_run)
        found = self.rp_cache.get(key)
        if found is not None:
            return found
        rp: dict = {"sz": 12.0}
        for name, value in cp.items():
            if name == "f":
                face = self.fonts.get(value)
                if face:
                    rp["font_ascii"] = face[0]
                    rp.setdefault("font_hAnsi", face[0])
                    if face[1] == 2:
                        rp["symbol"] = True
            elif name.startswith("af_"):
                face = self.fonts.get(value)
                if face:
                    rp["font_" + name[3:]] = face[0]
            else:
                rp[name] = value
        if "font_ascii" not in rp:
            face = self.fonts.get(self.default_font)
            if face:
                rp["font_ascii"] = face[0]
                rp.setdefault("font_hAnsi", face[0])
        if "szCs" not in rp:
            rp["szCs"] = rp["sz"]
        if state.bidi_run:
            rp["rtl"] = True
        self.rp_cache[key] = rp
        return rp

    def color_hex(self, entry: list) -> str | None:
        if not entry:
            return None
        values = dict(entry)
        red, green, blue = (min(max(values.get(c, 0), 0), 255) for c in ("red", "green", "blue"))
        return f"{red:02X}{green:02X}{blue:02X}"

    def color(self, n: int | None) -> str | None:
        if n is None or not 0 <= n < len(self.colors):
            return None
        return self.colors[n]

    def end_font(self) -> None:
        entry = self.font_entry
        if entry is None:
            return
        name = entry["name"].split(";")[0].strip()
        if entry.get("num") is not None and name:
            self.fonts[entry["num"]] = (name, entry.get("charset", 0))
            if entry.get("family") and name not in self.doc.font_table:  # for a stand-in when it is not installed
                self.doc.font_table[name] = {"alt": "", "family": entry["family"]}
        self.font_entry = None

    # --- control words -----------------------------------------------------------------------------

    def control(self, state: State, word: str, value: int | None, stack: list) -> None:
        if word not in TAB_WORDS:
            self.tab_run = False
        dest = state.dest
        if dest == "skip":
            return
        if dest == "maybe":  # \* before a destination: one this reader knows, else the group is skipped
            if word in ("footnote", "fldinst", "shppict", "shpinst", "defchp", "defpap", "nesttableprops", "cs", "ts",
                        "shptxt", "listtext", "bkmkstart", "moMath", "moMathPara", "moMathParaPr"):
                state.dest = stack[-1].dest if stack and stack[-1].dest not in ("maybe",) else "body"
            else:
                state.dest = "skip"
                return
            dest = state.dest
        if word == "mmath" and dest == "body":
            state.dest, state.started, state.maths = "maths", "mmath", ElementTree.Element("{http://schemas.openxmlformats.org/officeDocument/2006/math}math")
            self.maths_rp = None
            return
        if dest == "maths" and word[0] == "m":
            from .maths import rtf_word

            part = rtf_word(state.maths, word, value)
            if part is not None:
                state.maths = part
            else:
                state.dest = "skip"
            return
        if word == "ftnalt":
            if isinstance(state.started, tuple) and state.started[0] == "note":
                state.started[1]["endnote"] = True
            return
        # destinations
        if word in _SKIP:
            state.dest = "skip"
            return
        if word == "fonttbl":
            state.dest, state.started = "fonttbl", "fonttbl"
            return
        if dest == "fonttbl":
            if word == "f":
                if self.font_entry is not None:
                    self.end_font()
                self.font_entry = {"num": value, "name": "", "charset": 0}
            elif word == "fcharset" and self.font_entry is not None:
                self.font_entry["charset"] = value or 0
            elif word in ("froman", "fswiss", "fmodern", "fscript", "fdecor") and self.font_entry is not None:
                self.font_entry["family"] = {"fdecor": "decorative"}.get(word, word[1:])
            return
        if word == "colortbl":
            state.dest, state.started = "colortbl", "colortbl"
            self.colors = []
            return
        if dest == "colortbl":
            if word in ("red", "green", "blue"):
                self.color_entry.append((word, value or 0))
            return
        if word == "stylesheet":
            state.dest, state.started = "stylesheet", "stylesheet"
            return
        if dest == "stylesheet" and word in ("s", "cs", "ds", "ts"):
            state.dest, state.started = "style", "style"
            state.cp, state.pp = {}, {}
            self.style_entry = {"kind": "p" if word in ("s", "ds") else "c" if word == "cs" else "t", "num": value or 0,
                                "name": "", "based": None}
            return
        if dest == "stylesheet":
            return
        if dest == "style" and word == "sbasedon":
            if self.style_entry is not None:
                self.style_entry["based"] = value
            return
        if dest == "style" and word in ("snext", "slink", "sautoupd", "shidden", "sqformat", "spriority", "sunhideused",
                                        "ssemihidden", "slocked", "styrsid", "additive"):
            return
        if word in ("defchp", "defpap"):
            state.dest, state.started = "style", word
            state.cp, state.pp = {}, {}
            return
        if word == "listtext" or word == "pntext":
            state.dest, state.started = "listtext", "listtext"
            state.flow.label = None
            state.cp = {} if self.by_libreoffice else dict(self.defchp)
            return
        if word == "bkmkstart":
            state.dest = "skip" if state.flow is None or len(state.flow.anchors) >= 1000 else "bkmkstart"
            if state.dest == "bkmkstart":
                state.flow.anchors.append("")
            return
        if word == "field":
            state.field = {"instr": "", "kind": None, "link": state.field["link"] if state.field else None, "drawn": []}
            state.started = "field"
            return
        if word == "fldinst":
            state.dest = "fldinst"
            return
        if word == "fldrslt":
            if state.field is not None:
                kind = state.field["instr"].split()[0].upper() if state.field["instr"].split() else ""
                if kind in ("PAGE", "NUMPAGES", "SECTIONPAGES"):
                    if dest == "body":
                        state.flow.items.append(Inline("page" if kind == "PAGE" else "pages", "1", self.rp(state),
                                                              field_format(state.field["instr"])))
                    state.dest = "skip"
                    return
                state.field["link"] = field_link(state.field["instr"]) or state.field["link"]
            state.dest = "body" if dest in ("body", "fldinst") else dest
            return
        if word in ("footnote",):
            self.start_note(state)
            return
        if word in ("header", "headerl", "headerr", "headerf", "footer", "footerl", "footerr", "footerf"):
            state.started = ("margin", word)
            state.flow = Flow()
            state.dest = "body"
            state.pp, state.cp = dict(self.defpap), dict(self.defchp)
            return
        if word == "pict":
            state.dest, state.started = "pict", "pict"
            state.pict = {"hex": [], "kind": None, "w": 0, "h": 0, "wgoal": 0, "hgoal": 0, "sx": 100, "sy": 100,
                          "l": 0, "r": 0, "t": 0, "b": 0}
            return
        if dest == "pict":
            pict = state.pict
            if word in ("pngblip", "jpegblip", "emfblip", "wmetafile", "dibitmap", "wbitmap", "macpict", "pmmetafile"):
                pict["kind"] = {"pngblip": "png", "jpegblip": "jpg", "emfblip": "emf", "wmetafile": "wmf"}.get(word, "bin")
            elif word in ("picw", "pich", "picwgoal", "pichgoal", "picscalex", "picscaley"):
                pict[{"picw": "w", "pich": "h", "picwgoal": "wgoal", "pichgoal": "hgoal", "picscalex": "sx",
                      "picscaley": "sy"}[word]] = value or 0
            elif word in ("piccropl", "piccropr", "piccropt", "piccropb"):
                pict[word[-1]] = value or 0
            return
        if word in ("shp", "shpgrp"):
            state.started = "shp"
            state.shape = {"_sn": "", "_sv": "", "props": {}, "picts": {}, "flow": None, "words": {},
                           "members": [] if word == "shpgrp" else None}
            return
        if word == "shpinst" or word == "shppict":
            return
        if word in ("sn", "sv") and state.shape is not None:
            state.dest, state.started = word, word
            state.shape["_" + word] = ""
            return
        if word == "shptxt" and state.shape is not None:
            state.started = "shptxt"
            state.flow = Flow()
            state.dest = "body"
            state.shape["flow"] = state.flow
            return
        if word.startswith("shp") and state.shape is not None:
            state.shape["words"][word] = value
            return
        if word == "nesttableprops":
            return
        if dest in ("fldinst", "sn", "sv"):
            return
        if dest not in ("body", "listtext", "style", "maths") or dest == "maths" and word in ("tab", "line", "par", "pard", "page", "column", "sect", "cell", "row"):
            return
        self.formatting(state, word, value)

    def formatting(self, state: State, word: str, value: int | None) -> None:
        cp, pp = state.cp, state.pp
        on = value != 0
        # --- characters
        if word == "plain":
            state.cp = {} if self.by_libreoffice and state.dest == "listtext" else dict(self.defchp)
            state.bidi_run = False
            return
        if word in ("b", "i", "caps", "scaps", "strike", "v"):
            key = {"scaps": "smallCaps"}.get(word, word)
            state.cp = {**cp, key: on}
            return
        if word in ("ab", "ai"):
            if state.slot == "eastAsia":
                state.cp = {**cp, "ea_" + word[1]: on}
            else:
                state.cp = {**cp, {"ab": "bCs", "ai": "iCs"}[word]: on}
            return
        if word == "striked":
            state.cp = {**cp, "dstrike": on}
            return
        if word in ("ul", "uld", "uldash", "uldashd", "uldashdd", "uldb", "ulhwave", "ulldash", "ulth", "ulthd",
                    "ulthdash", "ulthdashd", "ulthdashdd", "ulthldash", "ululdbwave", "ulw", "ulwave"):
            state.cp = {**cp, "u": on}
            return
        if word == "ulnone":
            state.cp = {**cp, "u": False}
            return
        if word == "fs":
            state.cp = {**cp, "sz": min(max((value or 24) / 2.0, 1.0), 1638.0)}
            return
        if word == "afs":
            state.cp = {**cp, "ea_sz" if state.slot == "eastAsia" else "szCs": min(max((value or 24) / 2.0, 1.0), 1638.0)}
            return
        if word == "f":
            if state.slot == "eastAsia":
                state.cp = {**cp, "af_eastAsia": value or 0}
            else:
                state.cp = {**cp, "f": value or 0}
            return
        if word == "af":
            slot = "cs" if state.bidi_run or state.slot == "cs" else state.slot
            if slot == "ascii":
                slot = "cs"
            state.cp = {**cp, "af_" + slot: value or 0}
            return
        if word in ("loch", "hich", "dbch"):
            state.slot = {"loch": "ascii", "hich": "hAnsi", "dbch": "eastAsia"}[word]
            return
        if word == "rtlch":
            state.bidi_run = True
            state.slot = "cs"
            return
        if word == "ltrch":
            state.bidi_run = False
            state.slot = "ascii"
            return
        if word == "cf":
            state.cp = {**cp, "color": self.color(value) if value else None}
            return
        if word == "super":
            state.cp = {**cp, "vert": "superscript"}
            return
        if word == "sub":
            state.cp = {**cp, "vert": "subscript"}
            return
        if word == "nosupersub":
            state.cp = {**cp, "vert": None}
            return
        if word in ("up", "dn"):
            shift = (value if value is not None else 6) / 2.0
            state.cp = {**cp, "position": shift if word == "up" else -shift}
            return
        if word == "expndtw":
            state.cp = {**cp, "spacing": (value or 0) / 20.0}
            return
        if word == "expnd":
            state.cp = {**cp, "spacing": (value or 0) / 4.0}
            return
        if word == "charscalex":
            state.cp = {**cp, "scale": min(max(value or 100, 1), 600)}
            return
        if word == "kerning":
            state.cp = {**cp, "kern": (value or 0) / 2.0}
            return
        if word == "cs":
            style = self.style_props("c", value)
            state.cp = {**cp, **style[1]}
            return
        # --- special characters
        if word == "u":
            code = value or 0
            if code < 0:
                code += 65536
            if 0xD800 <= code < 0xDC00:
                state.pict = state.pict  # a high surrogate: kept until the low one comes
                self.high = code
            elif 0xDC00 <= code < 0xE000 and getattr(self, "high", None):
                self.text(state, chr(0x10000 + ((self.high - 0xD800) << 10) + (code - 0xDC00)))
                self.high = None
            elif code >= 0x20 or code in (9,):
                font = self.fonts.get(state.cp.get("f", self.default_font))
                if font and font[1] == 2 and code < 0x100:
                    code += 0xF000
                self.text(state, chr(code))
            self.skip = state.uc
            return
        if word == "uc":
            state.uc = max(min(value or 0, 10), 0)
            return
        if word in _SPECIAL:
            self.text(state, _SPECIAL[word])
            return
        flow = state.flow
        if word == "tab":
            if state.dest == "listtext":
                if flow.label is not None:
                    flow.label.data = ("tab", "left")
                return
            if not cp.get("v"):
                flow.items.append(Inline("tab", "\t", self.rp(state), None, state.field["link"] if state.field else None))
            return
        if word in ("line", "page", "column"):
            if state.dest == "body" and not cp.get("v"):
                flow.items.append(Inline("br", "\n", self.rp(state), word if word != "line" else "line"))
            return
        if word == "chpgn":
            flow.items.append(Inline("page", "1", self.rp(state)))
            return
        if word == "chftn":
            if state.dest == "body":
                flow.items.append(Inline("chftn", "", self.rp(state)))
            return
        if word == "par":
            if state.dest == "body":
                self.end_paragraph(state)
            return
        if word == "cell" or word == "nestcell":
            self.end_cell(state, word == "nestcell")
            return
        if word == "row" or word == "nestrow":
            self.end_row(state, word == "nestrow")
            return
        if word == "sect":
            self.end_section(state)
            return
        if word == "sectd":
            self.sect = {}
            return
        note = _NOTE_WORD.fullmatch(word) if "ftn" in word else None
        if note is not None:  # of the document, or (s) of this section; (a) endnotes
            rules = self.sect if note[1] else self.doc_section
            what = note[3]
            which = "start" if what == "start" else "restart" if what in _RESTARTS else "format"
            rules[(bool(note[2]), which)] = max(value or 0, 0) if which == "start" else _RESTARTS.get(what) or RTF_NOTES[what]
            return
        # --- paragraphs
        if word == "pard":
            state.pp = dict(self.defpap)
            state.own_pard = True
            self.level_indent = None
            state.tab = None
            self.pard_open = True
            return
        if word == "s":
            if self.by_libreoffice and not self.pard_open:  # in text boxes it begins a paragraph with its style alone
                pp, state.cp = self.defpap, dict(self.defchp)
                self.pard_open = True
            style = self.style_props("p", value)
            state.pp = {**pp, **style[0], "pStyle": str(value or 0)}
            state.cp = {**state.cp, **style[1]}
            return
        if word in ("ql", "qr", "qc", "qj", "qd", "qk"):
            state.pp = {**pp, "jc": {"ql": "left", "qr": "right", "qc": "center"}.get(word, "both")}
            return
        if word in ("li", "lin"):
            if self.level_indent is not None:  # LibreOffice adds the style's indent, or the paragraph's, to the level's
                value = self.level_indent
                if word == "lin":
                    self.level_indent = None
            state.pp = {**pp, "ind_left": _tw(value)}
            return
        if word in ("ri", "rin"):
            state.pp = {**pp, "ind_right": _tw(value)}
            return
        if word == "fi":
            state.pp = {**pp, "ind_first": _tw(value)}
            return
        if word in ("sb", "sa"):
            state.pp = {**pp, "sp_before" if word == "sb" else "sp_after": _tw(value)}
            state.pp.pop("contextualSpacing", None)  # \contextualspace is said after the spaces, or not meant
            return
        if word in ("sbauto", "saauto"):
            state.pp = {**pp, {"sbauto": "auto_before", "saauto": "auto_after"}[word]: on}
            return
        if word == "sl":
            state.pp = {**pp, "sl": value or 0}
            self.line_rule(state)
            return
        if word == "slmult":
            state.pp = {**pp, "slmult": value or 0}
            self.line_rule(state)
            return
        if word in ("keepn", "keep", "pagebb", "contextualspace", "widctlpar", "nowidctlpar", "noline", "rtlpar", "ltrpar",
                    "intbl", "aspalpha", "aspnum", "nooverflow", "nosnaplinegrid"):
            key, val = {"keepn": ("keepNext", on), "keep": ("keepLines", on), "pagebb": ("pageBreakBefore", on),
                        "aspalpha": ("autoSpaceDE", on), "aspnum": ("autoSpaceDN", on), "nooverflow": ("overflowPunct", False),
                        "contextualspace": ("contextualSpacing", on), "widctlpar": ("widowControl", True),
                        "nowidctlpar": ("widowControl", False), "noline": ("no_line_numbers", True),
                        "nosnaplinegrid": ("snapToGrid", False),
                        "rtlpar": ("bidi", True), "ltrpar": ("bidi", False), "intbl": ("intbl", True)}[word]
            state.pp = {**pp, key: val}
            if word == "intbl" and "itap" not in pp:
                state.pp["itap"] = 1
            return
        if word in FRAME:
            self.frame_word(state, word, value)
            return
        if word == "itap":
            state.pp = {**pp, "itap": min(max(value or 0, 0), 12), "intbl": bool(value)}
            return
        if word == "outlinelevel":
            state.pp = {**pp, "outline": value or 0}
            return
        if word in TAB_WORDS and not self.tab_run:  # tab stops are given as one list, which replaces an earlier one
            self.tab_run = True
            pp = state.pp = {k: v for k, v in pp.items() if k != "tabs"}
        if word in ("tqr", "tqc", "tqdec", "tldot", "tlhyph", "tlul", "tlth", "tleq", "tlmdot"):
            kind, leader = state.tab or ("left", "none")
            if word.startswith("tq"):
                kind = {"tqr": "right", "tqc": "center", "tqdec": "decimal"}[word]
            else:
                leader = {"tldot": "dot", "tlhyph": "hyphen", "tlul": "underscore", "tlth": "underscore",
                          "tleq": "underscore", "tlmdot": "middleDot"}[word]
            state.tab = (kind, leader)
            return
        if word in ("tx", "tb"):
            kind, leader = state.tab or ("left", "none")
            if word == "tb":
                kind = "bar"
            tabs = pp.get("tabs", ())
            if len(tabs) < 64:
                state.pp = {**pp, "tabs": tabs + ((_tw(value), kind, leader),)}
            state.tab = None
            return
        if word == "cbpat":
            state.pp = {**pp, "shd": self.color(value)}
            return
        if word in ("brdrt", "brdrb", "brdrl", "brdrr", "brdrbtw", "box"):
            edge = {"brdrt": "top", "brdrb": "bottom", "brdrl": "left", "brdrr": "right", "brdrbtw": "between",
                    "box": "box"}[word]
            state.border = ("para", edge)
            self.set_border(state, {"style": "single", "width": 0.5, "space": 0.0, "color": None}, new=True)
            return
        if word in ("ls", "ilvl"):
            state.pp = {**pp, word: value or 0}
            if word == "ls" and self.by_libreoffice and state.dest == "body":
                self.level_indent = self.list_look(state.pp, "li")
            return
        if word.startswith(("clbrdr", "trbrdr")):
            edge = {"t": "top", "b": "bottom", "l": "left", "r": "right", "h": "insideH", "v": "insideV"}.get(word[-1])
            if edge:
                state.border = ("cell" if word.startswith("cl") else "row", edge)
                self.set_border(state, {"style": "single", "width": 0.5, "space": 0.0, "color": None}, new=True)
            return
        if word in borders.RTF or word in ("brdrnone", "brdrnil", "brdrtbl"):
            self.set_border(state, {"style": "none" if word in ("brdrnone", "brdrnil", "brdrtbl") else borders.RTF[word]})
            return
        if word == "brdrw":
            self.set_border(state, {"width": min(max((value or 0) / 20.0, 0.25), 12.0)})
            return
        if word == "brsp":
            self.set_border(state, {"space": (value or 0) / 20.0})
            return
        if word == "brdrcf":
            self.set_border(state, {"color": self.color(value)})
            return
        # --- tables
        if word in ("trowd", "trleft", "trql", "trqr", "trqc", "trrh", "trhdr", "trkeep", "trgaph", "rtlrow",
                    "ltrrow") or word.startswith(
                ("trpadd", "clpad", "clvert", "cltx", "clcbpat", "clvm", "clm", "cellx", "clfts", "clw", "clhide")):
            self.table_word(state, word, value)
            return
        # --- sections and the document
        self.section_word(word, value)

    def line_rule(self, state: State) -> None:
        pp = state.pp
        sl, mult = pp.get("sl", 0), pp.get("slmult", 0)
        out = {k: v for k, v in pp.items()}
        if sl == 0:
            out["line"], out["line_rule"] = 240, "auto"
        elif mult:
            out["line"], out["line_rule"] = max(abs(sl), 1), "auto"
        elif sl > 0:
            out["line"], out["line_rule"] = sl, "atLeast"
        else:
            out["line"], out["line_rule"] = -sl, "exact"
        state.pp = out

    def set_border(self, state: State, values: dict, new: bool = False) -> None:
        target = state.border
        if target is None:
            return
        where, edge = target
        if where == "para":
            borders = dict(state.pp.get("_borders", {}))
            edges = ("top", "bottom", "left", "right") if edge == "box" else (edge,)
            for e in edges:
                current = {} if new else dict(borders.get(e, {}))
                borders[e] = {**current, **values}
            state.pp = {**state.pp, "_borders": borders}
            return
        defs = self.row_defs(state)
        holder = defs["cell"]["borders"] if where == "cell" else defs["borders"]
        current = {} if new else dict(holder.get(edge, {}))
        holder[edge] = {**current, **values}

    def style_props(self, kind: str, num: int | None) -> tuple[dict, dict]:
        pp: dict = {}
        cp: dict = {}
        chain = []
        current = num
        while current is not None and (kind, current) in self.styles and len(chain) < 64:
            if any(c is self.styles[(kind, current)] for c in chain):
                break
            chain.append(self.styles[(kind, current)])
            current = chain[-1]["based"]
        for style in reversed(chain):
            if "sp_before" in style["pp"] or "sp_after" in style["pp"]:
                pp.pop("contextualSpacing", None)
            pp.update(style["pp"])
            cp.update(style["cp"])
        if chain and "keepNext" in pp and "keepNext" not in chain[0]["pp"] and "outline" not in pp:
            # a style that turns it off cannot be told from one that says nothing (LibreOffice writes neither): of 565
            # paragraphs that had it from a parent style alone all 388 headings were meant to, and 14 of the other 177
            del pp["keepNext"]
        return pp, cp

    # --- groups ending -----------------------------------------------------------------------------

    def close(self, state: State, parent: State) -> None:
        started = state.started
        if started is None:
            return
        if started == "fonttbl":
            self.end_font()
            if self.fonts and self.default_font not in self.fonts:
                self.default_font = min(self.fonts)
        elif started == "style":
            entry = self.style_entry
            if entry is not None:
                pp = dict(state.pp)
                if "_borders" in pp:
                    pp["borders"] = self.pp_borders(pp.pop("_borders"))
                level = heading_name(entry["name"].rstrip("; ")) if entry["kind"] == "p" else None
                if level is not None:  # LibreOffice writes no \outlinelevel: the name alone says it
                    pp.setdefault("outline", level)
                self.styles[(entry["kind"], entry["num"])] = {"pp": pp, "cp": dict(state.cp), "based": entry["based"]}
            self.style_entry = None
        elif started in ("defchp", "defpap"):
            if started == "defchp":
                self.defchp = dict(state.cp)
            else:
                self.defpap = dict(state.pp)
        elif started == "listtext":
            pass
        elif started == "pict":
            self.end_picture(state, parent)
        elif started == "mmath":
            self.end_maths(state, parent)
        elif isinstance(started, tuple) and started[0] == "margin":
            self.end_margin(state, started[1])
        elif isinstance(started, tuple) and started[0] == "note":
            self.end_note(state, parent, started[1])
        elif started in ("sn", "sv"):
            shape = state.shape
            if shape is not None and started == "sv":
                shape["props"][shape["_sn"].strip()] = shape["_sv"].strip()
        elif started == "shptxt":
            if state.flow.items:  # its last paragraph, when nothing ends it
                self.end_paragraph(state)
        elif started == "shp":
            self.end_shape(state, parent)
        elif started == "field" and state.field["drawn"]:
            self.in_the_line(state)

    # --- paragraphs --------------------------------------------------------------------------------

    def end_maths(self, state: State, parent: State) -> None:
        """An equation: in its line, or one or more on lines of their own."""
        from . import maths

        if parent.cp.get("v"):
            return
        parent.flow.items += maths.of(state.maths, self.maths_rp or self.rp(parent))

    def pp_borders(self, raw: dict) -> dict:
        out = {}
        for edge, b in raw.items():
            style = b.get("style", "single")
            if style == "none":
                out[edge] = ("none", 0.0, 0.0, None)
            else:
                out[edge] = (style, b.get("width", 0.5), b.get("space", 0.0), b.get("color"))
        return out

    def model_pp(self, pp: dict) -> dict:
        out = {k: v for k, v in pp.items() if k not in ("sl", "slmult", "intbl", "itap", "_borders", "ls", "ilvl")}
        if "_borders" in pp:
            out["borders"] = self.pp_borders(pp["_borders"])
        if out.get("auto_before"):
            out["auto_before"] = True
        if out.get("bidi") and out.get("jc") in ("left", "right"):  # \ql and \qr are the page's sides, not start and end
            out["jc"] = "right" if out["jc"] == "left" else "left"
        if not self.by_libreoffice:  # which spaces it by itself, and never writes the words
            out.setdefault("autoSpaceDE", False)  # RTF spaces East Asian text from Latin only where asked (aspalpha, aspnum)
            out.setdefault("autoSpaceDN", False)
        return out

    @staticmethod
    def frame_word(state: State, word: str, value: int | None) -> None:
        """A paragraph's text frame, its parts named as in a .docx (textframes)."""
        key, what = FRAME[word]
        number = value or 0
        if key == "h":
            new = {"h": abs(number), "hRule": "exact" if number < 0 else "atLeast"}
        elif key == "dropCap":
            new = {key: {1: "drop", 2: "margin"}.get(number)}
        elif key in ("x", "y") or what is None:
            new = {key: number}
        else:
            new = {key: what}
        state.pp = {**state.pp, "frame": {**state.pp.get("frame", {}), **new}}

    def end_paragraph(self, state: State) -> None:
        flow = state.flow
        if self.waiting is not None and self.waiting[0] is flow:  # no picture kept its room
            f = self.waiting[1]
            flow.items.append(Inline("img", "￼", self.rp(state), Picture(max(f.h_off + f.width, 0.1), max(f.v_off + f.height, 0.1),
                                                                         None, "group", [f])))
            self.waiting = None
        self.blocks_read += 1
        self.pard_open = False
        if self.blocks_read > MAX_BLOCKS:
            raise OfficeportError("The document has too many paragraphs")
        pp = state.pp
        level = pp.get("itap", 1 if pp.get("intbl") else 0) if pp.get("intbl") or pp.get("itap") else 0
        self.close_tables(flow, level)
        if any(i.kind == "math" for i in flow.items):
            from .maths import settle

            settle(flow.items)
        mark = self.rp(state)
        if self.by_libreoffice:  # it writes no look for the paragraph's mark: the text before it says how tall that is
            mark = next((i.rp for i in reversed(flow.items) if i.kind == "t" and i.text.strip()), mark)
            flow.items = wide_marks(flow.items)
        para = Paragraph(self.model_pp(pp), flow.items, mark, anchors=[a.strip() for a in flow.anchors if a.strip()])
        flow.anchors = []
        if flow.label is not None and flow.label.text:
            label = flow.label
            label.text = label.text.replace("\t", "")
            if self.by_libreoffice:  # it puts a space before a label, and says only what is not as in the paragraph
                label.text = label.text.removeprefix(" ")
                runs = [i.rp for i in flow.items if i.kind == "t" and i.text.strip()]
                plain = [i.rp for i in flow.items if i.kind == "t" and i.text.strip() and i.link is None] or runs
                said = {"sz": "sz", "szCs": "szCs", "b": "b", "i": "i", "bCs": "bCs", "iCs": "iCs", "color": "color", "caps": "caps",
                        "font_ascii": "f", "font_hAnsi": "f", "font_eastAsia": "af_eastAsia", "font_cs": "af_cs"}
                look = {k: v for k, v in label.rp.items() if k not in said or said[k] in self.label_says}
                usual = self.rp(state)
                for k in said:  # what all its text has, else what the paragraph's style has
                    of = plain[0] if plain and all(rp.get(k) == plain[0].get(k) for rp in plain) else usual
                    if k not in look and k in of:
                        look[k] = of[k]
                label.rp = look
            if any("\uf020" <= ch <= "\uf0ff" for ch in label.text) and not label.rp.get("symbol"):
                # a bullet of the Symbol font written with the text's font (the writer kept the code, not the font)
                # LibreOffice numbers a list's fonts after it wrote the font table; Symbol is always in that, so one that
                # is missing is the other font bullets come from
                number = self.list_look(pp, "f")
                name = "Symbol" if number is None or not self.by_libreoffice else "Wingdings"
                if number in self.fonts:
                    name = self.fonts[number][0] if self.fonts[number][1] == 2 else "Symbol"
                label.rp = {**label.rp, "font_ascii": name, "font_hAnsi": name, "symbol": True}
            para.label, para.in_list = label, pp.get("ls")
            self.count(para, pp)
        flow.items = []
        flow.label = None
        flow.last_pp = pp
        self.target(flow, level).append(para)

    def target(self, flow: Flow, level: int) -> list:
        if level <= 0:
            return flow.blocks
        while len(flow.tables) < level:
            flow.tables.append(TableBuilder())
        return flow.tables[level - 1].blocks

    def close_tables(self, flow: Flow, level: int) -> None:
        """Tables deeper than `level` end: each goes into its parent (a cell one level up, or the flow)."""
        while len(flow.tables) > level:
            builder = flow.tables.pop()
            if builder.blocks or builder.cells:
                if builder.blocks:
                    builder.cells.append(builder.blocks)
                    builder.blocks = []
                self.make_row(builder)
            table = self.make_table(builder)
            parent = flow.tables[-1].blocks if flow.tables else flow.blocks
            if table is not None:
                parent.append(table)

    def end_cell(self, state: State, nested: bool) -> None:
        flow = state.flow
        pp = state.pp
        level = max(pp.get("itap", 1), 1) if nested else 1
        # \cell ends the cell's last paragraph, empty or not, as Word shows it (an empty cell keeps a line's height)
        if not pp.get("intbl"):
            state.pp = {**pp, "intbl": True, "itap": level}
        self.end_paragraph(state)
        state.pp = pp
        self.close_tables(flow, level)
        while len(flow.tables) < level:
            flow.tables.append(TableBuilder())
        builder = flow.tables[level - 1]
        builder.cells.append(builder.blocks)
        builder.blocks = []

    def end_row(self, state: State, nested: bool) -> None:
        flow = state.flow
        level = max(state.pp.get("itap", 1), 1) if nested else 1
        self.close_tables(flow, level)
        if len(flow.tables) < level:
            return
        builder = flow.tables[level - 1]
        defs = self.levels_defs.get(level) if hasattr(self, "levels_defs") else None
        builder.defs = defs
        self.make_row(builder)

    def row_defs(self, state: State) -> dict:
        if not hasattr(self, "levels_defs"):
            self.levels_defs = {}
        level = state.pp.get("itap", 1) if state.pp.get("itap", 0) > 1 else 1
        defs = self.levels_defs.get(level)
        if defs is None:
            defs = self.levels_defs[level] = _new_row_defs()
        return defs

    def table_word(self, state: State, word: str, value: int | None) -> None:
        if word == "trowd":
            if not hasattr(self, "levels_defs"):
                self.levels_defs = {}
            level = max(state.pp.get("itap", 1), 1) if state.pp.get("itap", 0) > 1 else 1
            self.levels_defs[level] = _new_row_defs()
            return
        defs = self.row_defs(state)
        cell = defs["cell"]
        if word == "trleft":
            defs["left"] = _tw(value)
        elif word in ("trql", "trqr", "trqc"):
            defs["align"] = {"trql": "left", "trqr": "right", "trqc": "center"}[word]
        elif word in ("rtlrow", "ltrrow"):
            defs["rtl"] = word == "rtlrow"
        elif word == "trrh":
            defs["height"], defs["exact"] = abs(_tw(value)), (value or 0) < 0
        elif word == "trhdr":
            defs["header"] = True
        elif word == "trkeep":
            defs["keep"] = True
        elif word == "trgaph":
            defs["pad"].setdefault("left", _tw(value))
            defs["pad"].setdefault("right", _tw(value))
        elif word in ("trpaddl", "trpaddr", "trpaddt", "trpaddb"):
            defs["pad"][{"l": "left", "r": "right", "t": "top", "b": "bottom"}[word[-1]]] = _tw(value)
        elif word in ("clpadl", "clpadr", "clpadt", "clpadb"):
            # Word writes a cell's left padding as \clpadt and its top as \clpadl (they are swapped against their names;
            # writers follow Word, as the files show: left and right are the pair written for every cell)
            cell["pad"][{"l": "top", "r": "right", "t": "left", "b": "bottom"}[word[-1]]] = _tw(value)
        elif word in ("clvertalt", "clvertalc", "clvertalb"):
            cell["valign"] = {"t": "top", "c": "center", "b": "bottom"}[word[-1]]
        elif word in ("cltxlrtb", "cltxbtlr", "cltxtbrl", "cltxtbrlv"):
            cell["turn"] = {"cltxlrtb": 0, "cltxbtlr": 270}.get(word, 90)
        elif word == "clhidemark":
            cell["hide_mark"] = value != 0
        elif word == "clcbpat":
            cell["fill"] = self.color(value)
        elif word == "clvmgf":
            cell["vmerge"] = "restart"
        elif word == "clvmrg":
            cell["vmerge"] = "continue"
        elif word == "clmgf":
            cell["hmerge"] = "first"
        elif word == "clmrg":
            cell["hmerge"] = "merged"
        elif word == "cellx":
            cell["right"] = _tw(value)
            if len(defs["cells"]) < 256:
                defs["cells"].append(cell)
            defs["cell"] = _new_cell()

    def make_row(self, builder: TableBuilder) -> None:
        defs = builder.defs or (self.levels_defs.get(1) if hasattr(self, "levels_defs") else None) or _new_row_defs()
        contents = builder.cells
        builder.cells = []
        row = Row([], defs["height"], defs["exact"], defs["keep"], defs["header"])
        x = defs["left"]
        pad = {"left": 5.4, "right": 5.4, "top": 0.0, "bottom": 0.0, **defs["pad"]}
        cells = defs["cells"] or [{**_new_cell(), "right": x + 72.0 * max(len(contents), 1)}]
        k = 0
        for c, spec in enumerate(cells):
            width = max(spec.get("right", x) - x, 0.0)
            x = spec.get("right", x)
            blocks = contents[c] if c < len(contents) else []
            if spec["hmerge"] == "merged" and row.cells:
                row.cells[-1].width += width
                row.cells[-1].span += 1
                continue
            cell = Cell(blocks, width or 1.0, 1, spec["vmerge"])
            cell.borders = self.pp_borders({e: b for e, b in spec["borders"].items() if e in ("top", "bottom", "left", "right")})
            for e in ("top", "bottom", "left", "right"):
                cell.borders.setdefault(e, ("none", 0.0, 0.0, None))
            cell.fill = spec["fill"]
            cell.valign = spec["valign"]
            cell.turn = spec["turn"]
            cell.hide_mark = spec["hide_mark"]
            cell.margins = {**pad, **spec["pad"]}
            row.cells.append(cell)
            k += 1
        row.before = defs["left"]
        if row.cells:
            builder.rows.append((row, defs["align"]))
            builder.rtl = defs["rtl"]

    def make_table(self, builder: TableBuilder) -> Table | None:
        if not builder.rows:
            return None
        left, grid = shared_columns([row for row, _ in builder.rows])
        table = Table([row for row, _ in builder.rows], grid[:256], left, builder.rows[0][1], {},
                      {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0}, rtl=builder.rtl)
        return table

    # --- notes, margins, pictures, shapes ----------------------------------------------------------

    def start_note(self, state: State) -> None:
        state.flow = Flow()
        state.dest = "body"
        state.pp = dict(self.defpap)
        state.started = ("note", {"endnote": False})

    def end_note(self, state: State, parent: State, info: dict) -> None:
        flow = state.flow
        if flow.items:
            self.end_paragraph(state)
        self.close_tables(flow, 0)
        endnote = bool(info.get("endnote"))
        own = self.own_mark(parent, flow)
        if own is not None:
            label = own[0]
        elif endnote:
            self.endnotes += 1
            label = self.note_numbers.next("endnotes", len(self.sections), self.note_rule(True))
        else:
            self.footnotes += 1
            label = self.note_numbers.next("footnotes", len(self.sections), self.note_rule(False))
        for block in flow.blocks:  # the note's own mark shows its number
            if isinstance(block, Paragraph):
                for k, item in enumerate(block.items):
                    if item.kind == "chftn":
                        text = next((i.rp for i in block.items if i.kind == "t" and i.text.strip()), None)
                        look = item.rp if text is None or not self.by_libreoffice else {  # it writes the text's own size there
                            **item.rp, "sz": text["sz"], "szCs": text["szCs"]}
                        block.items[k] = Inline("t", label, look)
        items = parent.flow.items
        mark = None
        for k in range(len(items) - 1, -1, -1):
            if items[k].kind == "chftn":
                mark = k
                break
        rp = own[1] if own is not None else items[mark].rp if mark is not None else self.rp(parent)
        if own is None and not rp.get("vert") and "position" not in rp:
            rp = {**rp, "vert": "superscript"}
        if endnote:
            nid = f"rtf{self.endnotes}" if own is None else f"rtf-own{len(self.doc.endnotes)}"
            inline = Inline("t", label, rp, ("endnote", nid))
            if len(self.doc.endnotes) < 10000:
                self.doc.endnotes.append(flow.blocks)
                self.doc.endnote_ids.append(nid)
        else:
            nid = f"rtf{self.footnotes}" if own is None else f"rtf-own{len(self.doc.footnotes)}"
            self.doc.footnotes[nid] = flow.blocks
            if own is not None:
                self.doc.own_marks.add(nid)
            inline = Inline("fn", label, rp, nid)
        if mark is not None:
            items[mark] = inline
        else:
            items.append(inline)

    @staticmethod
    def own_mark(parent: State, flow: Flow) -> tuple | None:
        r"""The mark of a note that has its own instead of a number, taken off the text before it, and its look. Such a note
        begins with the same characters, and neither place asks for a number (\chftn); it isn't counted."""
        items = parent.flow.items
        first = next((b.items[0] for b in flow.blocks if isinstance(b, Paragraph) and b.items), None)
        if first is None or first.kind != "t" or not items or items[-1].kind != "t" or items[-1].data is not None:
            return None
        for size in range(min(len(first.text), len(items[-1].text), 10), 0, -1):
            mark = first.text[:size]
            if items[-1].text.endswith(mark) and not mark.isspace():
                last = items[-1]
                last.text = last.text[:-size]
                if not last.text:
                    items.pop()
                return mark, last.rp
        return None

    def end_margin(self, state: State, word: str) -> None:
        flow = state.flow
        if flow.items:
            self.end_paragraph(state)
        self.close_tables(flow, 0)
        kind = "header" if word.startswith("header") else "footer"
        which = {"l": "even", "f": "first"}.get(word[len(kind):], "default")
        blocks = flow.blocks
        if self.by_libreoffice and which == "first" and len(blocks) == 1 and isinstance(blocks[0], Paragraph) \
                and not blocks[0].items and blocks[0].label is None:
            blocks = []  # it writes one for a first page without any: nothing that would push the text down
        (self.sect_headers if kind == "header" else self.sect_footers)[which] = blocks

    def end_picture(self, state: State, parent: State) -> None:
        pict = state.pict
        if pict is None or self.pictures >= MAX_PICTURES:
            return
        data = pict.get("bin")
        if data is None:
            hexa = re.sub(r"[^0-9a-fA-F]", "", "".join(pict["hex"]))
            if len(hexa) % 2:
                hexa = hexa[:-1]
            try:
                data = bytes.fromhex(hexa)
            except ValueError:
                return
        if not data:
            return
        self.pictures += 1
        name = f"rtf-picture-{self.pictures}.{pict['kind'] or 'bin'}"
        self.doc.pictures[name] = data
        goal_w = pict["wgoal"] or pict["w"] * 15
        goal_h = pict["hgoal"] or pict["h"] * 15
        width = goal_w / 20.0 * max(pict["sx"], 1) / 100.0
        height = goal_h / 20.0 * max(pict["sy"], 1) / 100.0
        if state.shape is None and self.waiting is not None and self.waiting[0] is parent.flow:
            f = self.waiting[1]  # a shape set in the line: this picture only keeps its room
            self.waiting = None
            parent.flow.items.append(Inline("img", "￼", self.rp(parent), Picture(width, height, None, "group", [f]),
                                            parent.field["link"] if parent.field else None))
            return
        whole = width, height
        cut = [pict[k] / max(goal, 1) for k, goal in (("l", goal_w), ("t", goal_h), ("r", goal_w), ("b", goal_h))]
        if any(cut) and cut[0] + cut[2] < 0.999 and cut[1] + cut[3] < 0.999:  # the goal size is the uncropped picture's
            width, height = width * (1 - cut[0] - cut[2]), height * (1 - cut[1] - cut[3])
        else:
            cut = []
        if not (0 < width < 14400 and 0 < height < 14400) and state.shape is None:
            return
        if state.shape is not None:  # a shape's picture (its pib property): the shape is placed when it ends
            state.shape["picts"].setdefault(state.shape["_sn"].strip(), name)
            return
        if parent.dest == "body":
            shown = Picture(width, height, name)
            if cut and whole != (width, height):
                self.shape_pictures[len(self.shape_pictures) + 1] = name
                numbers = {0x0104: len(self.shape_pictures), **{pid: round(v * 65536) & 0xFFFFFFFF for pid, v in
                                                                zip((0x0102, 0x0100, 0x0103, 0x0101), cut, strict=True) if v}}
                shown.chart = self.drawing().object(75, 0, numbers, width, height).chart
            parent.flow.items.append(Inline("img", "￼", self.rp(parent), shown,
                                            parent.field["link"] if parent.field else None))

    def end_shape(self, state: State, parent: State) -> None:
        shape = state.shape
        if shape is None or parent.dest != "body":
            return
        words, props = shape["words"], shape["props"]
        group = parent.shape if parent.shape is not None and parent.shape["members"] is not None else None
        if group is not None:  # in a group its place is given in the group's own units
            left, top, right, bottom = (float(_int(props.get("rel" + k), 0)) for k in ("Left", "Top", "Right", "Bottom"))
            if len(group["members"]) < 5000:
                group["members"].append((shape, left, top, right, bottom))
            return
        left, right = _tw(words.get("shpleft")), _tw(words.get("shpright"))
        top, bottom = _tw(words.get("shptop")), _tw(words.get("shpbottom"))
        width, height = max(right - left, 0.0), max(bottom - top, 0.0)
        if not (0 <= width < 14400 and 0 <= height < 14400):
            return
        f = self.drawn(shape, width, height, 0)
        if props.get("fPseudoInline") == "1":
            f.h_off, f.v_off = f.h_off + left, f.v_off + top
            self.waiting = parent.flow, f
            return
        relh = props.get("posrelh")
        relv = props.get("posrelv")
        if relv is None and top > 400 and self.by_libreoffice:
            # LibreOffice doesn't say that an object is placed against the page; no paragraph has one so far below it
            relv = "1"
            relh = "1" if relh in (None, "3") and not words.keys() & {"shpbxpage", "shpbxmargin", "shpbxcolumn"} else relh
        elif relv == "2" and top > 400 and self.by_libreoffice and props.get("posv", "0") != "0":
            relv = "0"  # lined up with a paragraph, it says of what it lined up with the text area
        if relh is None:
            relh = "1" if "shpbxpage" in words else "0" if "shpbxmargin" in words else "2"
        if relv is None:
            relv = "1" if "shpbypage" in words else "0" if "shpbymargin" in words else "2"
        f.h_rel = {"0": "margin", "1": "page", "2": "column", "3": "column"}.get(relh, "column")
        f.v_rel = {"0": "margin", "1": "page", "2": "paragraph", "3": "line"}.get(relv, "paragraph")
        f.h_align = {"1": "left", "2": "center", "3": "right", "4": "left", "5": "right"}.get(props.get("posh", "0"))
        f.v_align = {"1": "top", "2": "center", "3": "bottom", "4": "top", "5": "bottom"}.get(props.get("posv", "0"))
        f.h_off, f.v_off = f.h_off + left, f.v_off + top
        wrap = words.get("shpwr")
        f.wrap = {1: "topAndBottom", 2: "square", 3: "none", 4: "tight", 5: "through"}.get(wrap, "square")
        f.behind = f.wrap == "none" and (props.get("fBehindDocument") == "1" or words.get("shpfblwtxt") == 1)
        f.sides = {1: "left", 2: "right", 3: "largest"}.get(words.get("shpwrk"), "both")

        def far(name: str, usual: float) -> float:
            try:
                return min(max(int(props[name]) / 12700, 0.0), 1584.0)
            except (KeyError, ValueError):
                return usual

        f.dist = (far("dyWrapDistTop", 0.0), far("dyWrapDistBottom", 0.0))
        f.apart = (far("dxWrapDistLeft", 9.0), far("dxWrapDistRight", 9.0))
        parent.flow.items.append(Inline("anchor", "", self.rp(parent), f))
        if self.by_libreoffice and relv == "2" and props.get("posrelv") is None and parent.field \
                and parent.field["instr"].split()[:1] == ["SHAPE"]:
            parent.field["drawn"].append(parent.flow.items[-1])

    def in_the_line(self, state: State) -> None:
        """The shapes of one SHAPE field as a picture in the line, if they were one: LibreOffice writes this field around
        every shape, and those in the line stand on it, from the text's edge."""
        drawn, items = state.field["drawn"], state.flow.items
        low = max(i.data.v_off + i.data.height for i in drawn)
        if not (-2.0 <= low <= 0.0 and abs(min(i.data.h_off for i in drawn)) < 0.1 and items[-len(drawn):] == drawn):
            return
        high = max(-min(i.data.v_off for i in drawn), 0.1)
        for i in drawn:
            i.data.v_off += high
        width = max(i.data.h_off + i.data.width for i in drawn)
        items[-len(drawn):] = [Inline("img", "￼", drawn[0].rp, Picture(max(width, 0.1), high, None, "group", [i.data for i in drawn]))]

    def drawing(self) -> escher.Drawer:
        if self.drawer is None:
            self.drawer = escher.Drawer(self.doc.unsupported, lambda k: self.shape_pictures.get(k))
        return self.drawer

    def drawn(self, shape: dict, width: float, height: float, depth: int) -> Floating:
        """What a shape or group draws in a box of that size, and its text."""
        props = shape["props"]
        if shape["members"] is not None:
            f = Floating(width, height, "group", chart=[])
            gl, gt, gr, gb = (_int(props.get("group" + k), 0) for k in ("Left", "Top", "Right", "Bottom"))
            sx, sy = (width / (gr - gl) if gr != gl else 0.05), (height / (gb - gt) if gb != gt else 0.05)
            for member, left, top, right, bottom in shape["members"]:
                w, h = abs(right - left) * sx, abs(bottom - top) * sy
                if depth > 8 or not (0 <= w < 14400 and 0 <= h < 14400):
                    continue
                m = self.drawn(member, w, h, depth + 1)
                m.h_off += (min(left, right) - gl) * sx
                m.v_off += (min(top, bottom) - gt) * sy
                if m.kind == "group":
                    for inner in m.chart:
                        inner.h_off += m.h_off
                        inner.v_off += m.v_off
                    f.chart.extend(m.chart)
                else:
                    f.chart.append(m)
            return f
        numbers, flips = escher.named(props)
        if self.by_libreoffice and not any(name.startswith("fill") or name == "fFilled" for name in props):
            numbers[0x01BF] = 0x10 << 16
        for name, pid in (("pib", 0x0104), ("fillBlip", 0x0186)):
            numbers.pop(pid, None)
            if name in shape["picts"]:
                self.shape_pictures[len(self.shape_pictures) + 1] = shape["picts"][name]
                numbers[pid] = len(self.shape_pictures)
        f = self.drawing().object(_int(props.get("shapeType"), 1), flips, numbers, width, height)
        flow = shape["flow"]
        if flow is not None:
            if flow.items:
                fake = State()
                fake.flow, fake.pp, fake.cp = flow, dict(flow.last_pp), {}
                self.end_paragraph(fake)
            self.close_tables(flow, 0)
            if any(not isinstance(b, Paragraph) or b.items for b in flow.blocks):
                f.kind, f.blocks = "textbox", flow.blocks
        return f

    # --- sections ----------------------------------------------------------------------------------

    def section_word(self, word: str, value: int | None) -> None:
        doc_words = {"paperw": "page_width", "paperh": "page_height", "margl": "left", "margr": "right", "margt": "top",
                     "margb": "bottom", "gutter": "gutter"}
        sect_words = {"pgwsxn": "page_width", "pghsxn": "page_height", "marglsxn": "left", "margrsxn": "right",
                      "margtsxn": "top", "margbsxn": "bottom", "guttersxn": "gutter", "headery": "header",
                      "footery": "footer", "colsx": "column_space"}
        if word in doc_words:
            self.doc_section[doc_words[word]] = _tw(value)
        elif word in sect_words:
            self.sect[sect_words[word]] = _tw(value)
        elif word == "cols":
            self.sect["columns"] = max(1, min(value or 1, 12))
        elif word == "colno":
            self.sect["col_at"] = min(max((value or 1) - 1, 0), 11)
        elif word in ("colw", "colsr"):  # a column of its own width, and the space after it
            own = self.sect.setdefault("col_list", [])
            at = self.sect.get("col_at")
            if at is None:
                at = len(own) if word == "colw" else len(own) - 1
            if 0 <= at < 12:
                while len(own) <= at:
                    own.append([0.0, 0.0])
                own[at][0 if word == "colw" else 1] = _tw(value)
        elif word in ("sbknone", "sbkpage", "sbkcol", "sbkeven", "sbkodd"):
            self.sect["kind"] = {"sbknone": "continuous", "sbkpage": "nextPage", "sbkcol": "nextColumn",
                                 "sbkeven": "evenPage", "sbkodd": "oddPage"}[word]
        elif word == "titlepg":
            self.sect["title_page"] = True
        elif word in RTF_PAGES:
            self.sect["page_format"] = RTF_PAGES[word]
        elif word == "pgnstarts":
            self.sect["page_start_value"] = value or 1
        elif word == "pgnrestart":
            self.sect["page_restart"] = True
        elif word == "linemod":
            self.sect["line_step"] = max(value or 0, 0)
        elif word == "linex":
            self.sect["line_distance"] = _tw(value)
        elif word in ("linerestart", "lineppage", "linecont"):
            self.sect["line_restart"] = {"linerestart": "newSection", "lineppage": "newPage", "linecont": "continuous"}[word]
        elif word == "deftab":
            self.doc.default_tab = max(_tw(value, 36.0), 1.0)
        elif word == "sectlinegrid":
            self.sect["grid_pitch"] = max(_tw(value), 0.0)
        elif word in ("sectspecifyl", "sectspecifycl", "sectspecifygen", "sectdefaultcl"):
            self.sect["on_grid"] = word != "sectdefaultcl"
        elif word == "nolnhtadjtbl":
            self.doc.grid_in_tables = False
        elif word == "htmautsp":
            self.doc.add_spacing = False
        elif word == "facingp":
            self.doc.even_and_odd = True
        elif word == "deff":
            self.default_font = value or 0
        elif word == "ansicpg":
            codec = f"cp{value}"
            try:
                "".encode(codec)
                self.codepage = codec
            except LookupError:
                pass
        elif word in ("rtlsect", "rtldoc"):
            pass

    def make_section(self) -> Section:
        d = {**self.doc_section, **self.sect}
        s = Section(d["page_width"], d["page_height"], d["top"], d["bottom"], d["left"], d["right"], d.get("header", 36.0),
                    d.get("footer", 36.0), d.get("gutter", 0.0), d.get("columns", 1), d.get("column_space", 36.0),
                    d.get("kind", "nextPage"), d.get("title_page", False), dict(self.sect_headers), dict(self.sect_footers))
        s.page_width = min(max(s.page_width, 72.0), 14400.0)
        s.page_height = min(max(s.page_height, 72.0), 14400.0)
        s.grid_pitch = d.get("grid_pitch", 0.0) if d.get("on_grid") else 0.0
        if d.get("page_restart") or "page_start_value" in d:
            s.page_start = d.get("page_start_value", 1)
        s.page_format = d.get("page_format", "decimal")
        s.note_format, s.note_start, s.note_restart = self.note_rule(False)
        if d.get("line_step"):
            s.line_numbers = (d["line_step"], d.get("line_distance", 18.0) or 18.0, d.get("line_restart", "newPage"))
        if s.columns > 1 and len(d.get("col_list", ())) == s.columns and all(w > 0 for w, _space in d["col_list"]):
            s.column_widths = tuple((w, space) for w, space in d["col_list"])
        if s.left + s.right + s.gutter > s.page_width - 36 or abs(s.top) + abs(s.bottom) > s.page_height - 36:
            s.left = s.right = s.top = s.bottom = 72.0
            s.gutter = 0.0
        s.left += s.gutter
        return s

    def note_rule(self, endnotes: bool) -> tuple:
        """How notes are numbered here: their format, the first number, where the count begins again."""
        said = {**self.doc_section, **self.sect}
        return (said.get((endnotes, "format"), "lowerRoman" if endnotes else "decimal"), said.get((endnotes, "start"), 1),
                said.get((endnotes, "restart"), "continuous"))

    def end_section(self, state: State) -> None:
        flow = self.body
        if flow.items or self.pard_open and not state.pp.get("intbl"):  # an empty paragraph begun by \pard is kept
            self.end_paragraph(state)
        self.close_tables(flow, 0)
        section = self.make_section()
        if not flow.blocks or not isinstance(flow.blocks[-1], Paragraph) or flow.blocks[-1].section is not None:
            flow.blocks.append(Paragraph({}, [], self.rp(state)))
        flow.blocks[-1].section = section
        self.sections.append(section)
        self.sect_headers, self.sect_footers = {}, {}  # the next section brings its own, or inherits these

    def finish(self) -> None:
        flow = self.body
        if flow.items:
            fake = State()
            fake.flow, fake.pp, fake.cp = flow, dict(flow.last_pp), {}
            self.end_paragraph(fake)
        self.close_tables(flow, 0)
        self.doc.blocks = flow.blocks
        self.doc.final_section = self.make_section()
        previous = None
        for section in [*self.sections, self.doc.final_section]:
            if previous is not None:
                for which in ("default", "first", "even"):
                    for group, before in ((section.headers, previous.headers), (section.footers, previous.footers)):
                        if which not in group and which in before:
                            group[which] = before[which]
            previous = section


def _int(value, default: int) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def read(path: str | Path) -> Document:
    """Reads an .rtf file. Raises OfficeportError for files that are not RTF or are damaged."""
    return Reader(path).read()
