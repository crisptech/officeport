"""Writes officeport's document model as a Rich Text Format document (.rtf), so a Word document or OpenDocument
text becomes an RTF file that opens in Word or LibreOffice with the pages it had.

As the Word writer does, paragraphs and runs carry their resolved properties as direct formatting (no stylesheet to
resolve another way): each run is its own group starting from \\plain. List labels become list-table levels whose
text is the label as it was shown (\\levelnfc23, shown as it is), with the label also in \\listtext for readers that
take it from there. Sections (\\sectd), headers and footers, notes (\\footnote with \\chftn), tables with spans and
merges (nested ones by \\itap and \\nesttableprops), pictures (\\pict, PNG, JPEG, EMF or WMF bytes as they were, other
bitmaps as PNG) and text boxes and anchored pictures (\\shp) are written as Word writes them. Source: Microsoft's Rich
Text Format specification, version 1.9.1 (2008).
"""

from __future__ import annotations

import io
import itertools
import re
import struct
import zipfile
import zlib
from dataclasses import replace
from pathlib import Path

from . import borders, counting, textframes
from .common import sniff
from .model import (
    Document,
    Floating,
    Inline,
    Paragraph,
    Picture,
    Section,
    Table,
    heading_level,
    kept_link,
    spaced_styles,
    word_bookmark,
)
from .numbering import FORMATS, List, field_switch, plan
from .rtfdraw import Drawings

_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_WIDE = re.compile("[^\x20-\x7e]")
_BORDER = {kind: word for word, kind in reversed(borders.RTF.items())}
_HIGHLIGHT = {"yellow": "FFFF00", "green": "00FF00", "cyan": "00FFFF", "magenta": "FF00FF", "blue": "0000FF",
              "red": "FF0000", "darkBlue": "000080", "darkCyan": "008080", "darkGreen": "008000",
              "darkMagenta": "800080", "darkRed": "800000", "darkYellow": "808000", "darkGray": "808080",
              "lightGray": "C0C0C0", "black": "000000", "white": "FFFFFF"}
_BLIP = {"png": "pngblip", "jpg": "jpegblip", "emf": "emfblip", "wmf": "wmetafile8"}


def tw(value: float) -> int:
    return round((value or 0.0) * 20)


def _wide(m: re.Match) -> str:
    ch = m.group(0)
    if ch == "\t":
        return "\\tab "
    if ch in "\r\n\v":
        return "\\line "
    code = ord(ch)
    if code > 0xFFFF:
        code -= 0x10000
        units = (0xD800 + (code >> 10), 0xDC00 + (code & 0x3FF))
    else:
        units = (code,)
    return "".join(f"\\u{u - 65536 if u > 32767 else u}?" for u in units)


_PAGE_WORDS = {fmt: word for word, fmt in counting.RTF_PAGES.items() if fmt != "decimal"}
_NOTE_WORDS = {fmt: word for word, fmt in counting.RTF_NOTES.items()}


def note_words(s: Section, prefix: str) -> str:
    """How footnotes are numbered, for the document or for a section."""
    restart = {"eachPage": "rstpg", "eachSect": "restart"}.get(s.note_restart, "rstcont")
    return f"{prefix}{_NOTE_WORDS.get(s.note_format, 'nar')}{prefix}start{s.note_start}{prefix}{restart}"


def frame_words(frame: dict) -> str:
    """A text frame's words (`frame`: named as in a .docx, textframes.framed)."""
    out = ["\\ph" + {"page": "pg", "margin": "mrg"}.get(frame["hAnchor"], "col"),
           "\\pv" + {"page": "pg", "margin": "mrg"}.get(frame["vAnchor"], "para")]
    for axis, letters in (("x", "lcrio"), ("y", "tcb")):
        side, at = frame.get(axis + "Align"), int(frame.get(axis, 0))
        if side in ("left", "center", "right", "inside", "outside", "top", "bottom"):
            out.append(f"\\pos{axis}" + ({"inside": "in", "outside": "out"}.get(side, side[0]) if letters == "tcb" else side[0]))
        elif at:
            out.append(f"\\pos{'neg' if at < 0 else ''}{axis}{at}")
    if "w" in frame:
        out.append(f"\\absw{frame['w']}")
    if "h" in frame:
        out.append(f"\\absh{'-' if frame.get('hRule') == 'exact' else ''}{frame['h']}")
    if "vSpace" in frame:
        out.append(f"\\dfrmtxty{frame['vSpace']}")
    if "hSpace" in frame:
        out.append(f"\\dfrmtxtx{frame['hSpace']}")
    if "dropCap" in frame:
        out.append(f"\\dropcapli{frame['lines']}\\dropcapt{1 if frame['dropCap'] == 'drop' else 2}")
    out.append({"none": "\\overlay", "notBeside": "\\nowrap"}.get(frame["wrap"], "\\wraparound"))
    return "".join(out)


def esc(value: str) -> str:
    value = _BAD.sub("", value).replace("\\", "\\\\").replace("{", "\\{").replace("}", "\\}")
    return _WIDE.sub(_wide, value)


def hexcolor(value: str | None) -> str | None:
    if not value or len(value) != 6 or not all(c in "0123456789abcdefABCDEF" for c in value):
        return None
    return value.upper()


def _blank_png() -> bytes:
    """A clear picture of one pixel, which keeps the room of what stands over it."""
    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(b"\x00\xff\xff\xff\x00")) + chunk(b"IEND", b""))


class Writer:
    escaped = staticmethod(esc)

    def __init__(self, doc: Document, source: str | Path | None):
        self.doc = doc
        self.source = source
        self.pkg = None
        self.fonts: dict = {("Times New Roman", 0): 0}  # (face, charset) -> index
        self.colors: dict = {}  # hex -> index (from 1; 0 is auto)
        self.headings: set = set()  # the levels used
        sections = [doc.final_section, *(b.section for b in doc.blocks if isinstance(b, Paragraph) and b.section is not None)]
        self.numbered_notes = any((s.note_format, s.note_start, s.note_restart) != ("decimal", 1, "continuous") for s in sections)
        coded = counting.FORMATS & counting.NUMBERS.keys()  # an .rtf names a list's format by its number
        self.counting = plan(doc.blocks, formats={*FORMATS, *coded})  # the paragraphs whose label a list gives
        self.spaced = spaced_styles(doc)  # the other styles named
        self.lists: dict = {}  # key -> ls index
        self.list_defs: list[str] = []
        self.pictures: dict = {}  # part -> (blip word, bytes, px w, px h) or None
        self.written_pictures = 0
        self.notes = 0
        self.anchors: list = []  # bookmarks waiting for a paragraph that shows
        self.shapes = 0
        self.drawings = Drawings(self)
        self.unsupported: dict = {}

    def note_count(self, what: str) -> None:
        self.unsupported[what] = self.unsupported.get(what, 0) + 1

    def font(self, face: str | None, symbol: bool = False) -> int:
        key = (face or "Times New Roman", 2 if symbol else 0)
        if key not in self.fonts:
            self.fonts[key] = len(self.fonts)
        return self.fonts[key]

    def color(self, value: str | None) -> int:
        value = hexcolor(value)
        if not value:
            return 0
        if value not in self.colors:
            self.colors[value] = len(self.colors) + 1
        return self.colors[value]

    # --- properties ---------------------------------------------------------------------------------

    def cp(self, rp: dict | None) -> str:
        """Character properties as control words (after \\plain, so only what is on is written)."""
        rp = rp or {}
        sym = bool(rp.get("symbol"))
        ascii_face = rp.get("font_ascii")
        out = []
        cs = rp.get("font_cs")
        if cs or rp.get("szCs") or rp.get("bCs") or rp.get("iCs"):
            # the right-to-left half: after \ltrch, LibreOffice takes \ab and \ai for bold and italic of all text
            out.append("\\rtlch" + (f"\\af{self.font(cs)}" if cs else "") +
                       (f"\\afs{round(rp['szCs'] * 2)}" if rp.get("szCs") else "") + ("\\ab" if rp.get("bCs") else "") +
                       ("\\ai" if rp.get("iCs") else "") + "\\ltrch")
        hansi = rp.get("font_hAnsi")
        if hansi and hansi != ascii_face:
            out.append(f"\\hich\\af{self.font(hansi, sym)}")
        ea = rp.get("font_eastAsia")
        if ea:
            out.append(f"\\dbch\\af{self.font(ea)}")
        out.append(f"\\loch\\f{self.font(ascii_face, sym)}")
        out.append(f"\\fs{round((rp.get('sz') or 10.0) * 2)}")
        for key, word in (("b", "b"), ("i", "i"), ("caps", "caps"),
                          ("smallCaps", "scaps"), ("strike", "strike"), ("dstrike", "striked1"), ("vanish", "v")):
            if rp.get(key):
                out.append("\\" + word)
        if hexcolor(rp.get("color")):
            out.append(f"\\cf{self.color(rp['color'])}")
        if rp.get("spacing"):
            out.append(f"\\expnd{round(rp['spacing'] * 4)}\\expndtw{tw(rp['spacing'])}")
        if rp.get("scale") and rp["scale"] != 100:
            out.append(f"\\charscalex{int(rp['scale'])}")
        if rp.get("kern"):
            out.append(f"\\kerning{max(round(rp['kern'] * 2), 2)}")
        position = rp.get("position")
        if position is None and rp.get("position_pct") and rp.get("sz"):
            position = rp["sz"] * rp["position_pct"] / 100
        if position:
            out.append(f"\\up{round(position * 2)}" if position > 0 else f"\\dn{round(-position * 2)}")
        hl = rp.get("highlight")
        hl = _HIGHLIGHT.get(hl) or hexcolor(hl) if isinstance(hl, str) else None
        if hl:
            out.append(f"\\highlight{self.color(hl)}")
        if rp.get("u"):
            out.append("\\ul")
        if hexcolor(rp.get("shd")):
            out.append(f"\\chshdng0\\chcbpat{self.color(rp['shd'])}")
        if rp.get("vert") == "superscript":
            out.append("\\super")
        elif rp.get("vert") == "subscript":
            out.append("\\sub")
        if rp.get("rtl"):
            out.append("\\rtlch")
        return "".join(out) + " "

    @staticmethod
    def border_words(b) -> str:
        if not b:
            return ""
        style, width, space, _col = b
        if style in (None, "none", "nil", "hidden") or not width:
            return ""
        return f"\\{_BORDER.get(style, 'brdrs')}\\brdrw{max(1, min(75, tw(width)))}\\brsp{tw(space or 0)}"

    def border(self, prefix: str, b) -> str:
        words = self.border_words(b)
        if not words:
            return ""
        col = b[3]
        cf =f"\\brdrcf{self.color(col)}" if hexcolor(col) else ""
        return f"\\{prefix}" + words + cf

    def pp(self, para: Paragraph, depth: int) -> str:
        pp = para.pp
        out = ["\\pard\\plain"]
        heading = heading_level(self.doc, para)
        if heading:
            self.headings.add(heading)
            out.append(f"\\s{heading}")
        elif pp.get("pStyle") in self.spaced:
            out.append(f"\\s{self.spaced[pp['pStyle']][0] + 9}")
        if depth:
            out.append("\\intbl" + (f"\\itap{depth}" if depth > 1 else ""))
        if pp.get("keepNext"):
            out.append("\\keepn")
        if pp.get("keepLines"):
            out.append("\\keep")
        if pp.get("pageBreakBefore") or pp.get("break_before") == "page":
            out.append("\\pagebb")
        out.append("\\widctlpar" if pp.get("widowControl", True) else "\\nowidctlpar")
        if pp.get("no_line_numbers"):
            out.append("\\noline")
        borders = pp.get("borders") or {}
        for edge, word in (("top", "brdrt"), ("left", "brdrl"), ("bottom", "brdrb"), ("right", "brdrr")):
            out.append(self.border(word, borders.get(edge)))
        if hexcolor(pp.get("shd")):
            out.append(f"\\cbpat{self.color(pp['shd'])}")
        for pos, kind, leader in pp.get("tabs") or ():
            if kind == "clear":
                continue
            ld = {"dot": "\\tldot", "hyphen": "\\tlhyph", "underscore": "\\tlul", "middleDot": "\\tlmdot",
                  "heavy": "\\tlth"}.get(leader, "")
            if kind == "bar":
                out.append(f"\\tb{tw(pos)}")
                continue
            al = {"decimal": "\\tqdec", "right": "\\tqr", "end": "\\tqr", "center": "\\tqc"}.get(kind, "")
            out.append(f"{al}{ld}\\tx{tw(pos)}")
        if pp.get("overflowPunct") is False:
            out.append("\\nooverflow")
        if pp.get("autoSpaceDE") is not False:
            out.append("\\aspalpha")
        if pp.get("autoSpaceDN") is not False:
            out.append("\\aspnum")
        if pp.get("bidi"):
            out.append("\\rtlpar")
        if pp.get("snapToGrid") is False:
            out.append("\\nosnaplinegrid")
        out.append(f"\\sb{tw(pp.get('sp_before', 0.0) or 0.0)}\\sa{tw(pp.get('sp_after', 0.0) or 0.0)}")
        if pp.get("auto_before"):
            out.append("\\sbauto1")
        if pp.get("auto_after"):
            out.append("\\saauto1")
        line, rule = pp.get("line"), pp.get("line_rule") or "auto"
        if line:
            line = int(line)
            out.append(f"\\sl-{abs(line)}\\slmult0" if rule == "exact" else
                       f"\\sl{line}\\slmult0" if rule == "atLeast" else f"\\sl{line}\\slmult1")
        left, right = tw(pp.get("ind_left", 0.0) or 0.0), tw(pp.get("ind_right", 0.0) or 0.0)
        out.append(f"\\li{left}\\ri{right}\\lin{left}\\rin{right}\\fi{tw(pp.get('ind_first', 0.0) or 0.0)}")
        if pp.get("contextualSpacing"):
            out.append("\\contextualspace")
        start, end = ("\\qr", "\\ql") if pp.get("bidi") else ("\\ql", "\\qr")  # the page's sides
        out.append({"left": start, "right": end, "center": "\\qc", "both": "\\qj", "distribute": "\\qd"}.get(pp.get("jc"), start))
        outline = pp.get("outline")
        if isinstance(outline, int) and 0 <= outline <= 8:
            out.append(f"\\outlinelevel{outline}")
        return "".join(out)

    # --- lists --------------------------------------------------------------------------------------

    @staticmethod
    def level(para: Paragraph) -> int:
        try:
            return min(max(int(para.pp.get("ilvl") or 0), 0), 8)
        except (TypeError, ValueError):
            return 0

    def list_of(self, found: List) -> int:
        """The number of a list that counts. A level's text holds each counter as its level's number, and \\levelnumbers
        says where those stand (from 1, the length before the text)."""
        n = self.lists.get(found.number)
        if n is None:
            n = self.lists[found.number] = len(self.lists) + 1
            levels = []
            for k in range(9):
                lvl = found.levels.get(k)
                suffix, jc, rp = found.looks.get(k, ("tab", "left", None))
                nfc = counting.NUMBERS.get(lvl.fmt, 0) if lvl is not None else 0
                size, text, places = 0, [], []
                for piece in re.split("(%[1-9])", lvl.text if lvl is not None else ""):
                    if re.fullmatch("%[1-9]", piece):
                        size += 1
                        places.append(f"\\'{size:02x}")
                        text.append(f"\\'{int(piece[1]) - 1:02x}")
                    else:
                        size += len(piece)
                        text.append(esc(piece))
                follow = {"tab": 0, "space": 1, "nothing": 2}.get(suffix, 0)
                ljc = {"center": 1, "right": 2}.get(jc, 0)
                levels.append(f"{{\\listlevel\\levelnfc{nfc}\\levelnfcn{nfc}\\leveljc{ljc}\\leveljcn{ljc}\\levelfollow{follow}"
                              f"\\levelstartat{lvl.start if lvl is not None else 1}"
                              + ("\\levellegal1" if lvl is not None and lvl.legal else "")
                              + f"{{\\leveltext\\'{min(size, 255):02x}{''.join(text)};}}{{\\levelnumbers{''.join(places)};}}"
                              f"{self.cp(rp) if rp else ''}\\fi-360\\li{360 * (k + 1)}\\lin{360 * (k + 1)}}}")
            self.list_defs.append(f"{{\\list\\listtemplateid{n}{''.join(levels)}{{\\listname ;}}\\listid{n}}}")
        return n

    def list_index(self, para: Paragraph) -> int:
        label = para.label
        level = self.level(para)
        suffix, jc = label.data if isinstance(label.data, tuple) and len(label.data) == 2 else ("tab", "left")
        first = para.pp.get("ind_first", 0.0) or 0.0
        left = para.pp.get("ind_left", 0.0) or 0.0
        key = (label.text, level, suffix, jc, self.cp(label.rp), round(left, 2), round(first, 2))
        found = self.lists.get(key)
        if found is not None:
            return found
        n = len(self.lists) + 1
        self.lists[key] = n
        levels = []
        for k in range(9):
            text = label.text.replace("%", "") if k == level else ""
            follow = {"tab": 0, "space": 1, "nothing": 2}.get(suffix, 0)
            ljc = {"center": 1, "right": 2}.get(jc, 0)
            ind = f"\\fi{tw(first)}\\li{tw(left)}\\lin{tw(left)}" if k == level else "\\fi0\\li0\\lin0"
            chars = self.cp(label.rp) if k == level else ""
            nfc = 0 if len(text) > 1 else 23  # LibreOffice shows only the first character of a bullet
            levels.append(f"{{\\listlevel\\levelnfc{nfc}\\levelnfcn{nfc}\\leveljc{ljc}\\leveljcn{ljc}\\levelfollow{follow}"
                          f"\\levelstartat1{{\\leveltext\\'{min(len(text), 255):02x}{esc(text)};}}{{\\levelnumbers;}}"
                          f"{chars}{ind}}}")
        self.list_defs.append(f"{{\\list\\listtemplateid{n}{''.join(levels)}{{\\listname ;}}\\listid{n}}}")
        return n

    # --- blocks -------------------------------------------------------------------------------------

    def blocks(self, blocks: list, depth: int = 0, end: str = "\\par", last_end: str | None = None) -> str:
        """The blocks in order; the last paragraph ends with last_end (a cell's \\cell, a section's \\sect, nothing
        in a note), every other with \\par."""
        last_end = end if last_end is None else last_end
        out = []
        for k, block in enumerate(blocks):
            last = k == len(blocks) - 1
            if isinstance(block, Paragraph):
                out.append(self.paragraph(block, depth, last_end if last else end))
            elif isinstance(block, Table):
                out.append(self.table(block, depth + 1))
                if last and last_end not in ("\\par", ""):
                    out.append(self.empty(depth, last_end))
            else:
                self.note_count("a block kind the RTF writer does not write")
        if not blocks and last_end:
            out.append(self.empty(depth, last_end))
        return "".join(out)

    def empty(self, depth: int, end: str) -> str:
        return "\\pard\\plain" + ("\\intbl" + (f"\\itap{depth}" if depth > 1 else "") if depth else "") + end + " "

    def paragraph(self, para: Paragraph, depth: int, end: str, frame: dict | None = None) -> str:
        frames, items = textframes.of(para)
        out = [self.paragraph(b, depth, "\\par", textframes.framed(f)) for f in frames for b in f.blocks]
        label = para.label is not None and bool(para.label.text)
        if label:
            counted = self.counting.get(id(para))
            n, level = (self.list_of(counted[0]), counted[1]) if counted else (self.list_index(para), self.level(para))
            suffix = para.label.data[0] if isinstance(para.label.data, tuple) and len(para.label.data) == 2 else "tab"
            sep = {"tab": "\\tab ", "space": " "}.get(suffix, "")
            out.append(f"{{\\listtext\\pard\\plain{self.cp(para.label.rp)}{esc(para.label.text)}{sep}}}")
        if any(i.kind == "math" for i in items):  # Word stands an equation where it says, others where its paragraph does
            from .maths import alone

            side = alone(items)
            para = replace(para, pp={**para.pp, "jc": side}) if side else para
        out.append(self.pp(para, depth))
        if frame:
            out.append(frame_words(frame))
        if label:
            out.append(f"\\ls{n}\\ilvl{level}")
        out.append(self.cp(para.mark_rp))
        self.anchors += para.anchors
        if para.items or not (para.mark_rp or {}).get("vanish"):  # a hidden paragraph shows once it holds a bookmark
            for a in dict.fromkeys(word_bookmark(a) for a in self.anchors):
                out.append(f"{{\\*\\bkmkstart {esc(a)}}}{{\\*\\bkmkend {esc(a)}}}")
            self.anchors = []
        out.append(self.runs(items))
        out.append(end + " " if end else "")
        return "".join(out)

    def runs(self, items: list) -> str:
        out = []
        for link, group in itertools.groupby(items, key=lambda item: kept_link(item.link)):
            group = list(group)
            inner = self.plain_runs(group)
            if link:
                where = f'\\l "{word_bookmark(link[1:])}"' if link.startswith("#") else '"' + link.replace('"', "%22") + '"'
                inner = f"{{\\field{{\\*\\fldinst{{HYPERLINK {esc(where)}}}}}{{\\fldrslt{{{inner}}}}}}}"
                # LibreOffice gives a link in a note what the text before it had, and an underline, unless told
                inner = f"{{\\plain{self.cp(group[0].rp)}{'' if (group[0].rp or {}).get('u') else chr(92) + 'ulnone '}{inner}}}"
            out.append(inner)
        return "".join(out)

    def plain_runs(self, items) -> str:
        out = []
        for item in items:
            if item.kind == "t":
                if item.text:
                    out.append(f"{{\\plain{self.cp(item.rp)}{esc(item.text)}}}")
            elif item.kind == "tab":
                out.append(f"{{\\plain{self.cp(item.rp)}\\tab}}")
            elif item.kind == "br":
                word = {"page": "\\page", "column": "\\column"}.get(item.data, "\\line")
                out.append(f"{{\\plain{self.cp(item.rp)}{word}}}")
            elif item.kind in ("page", "pages"):
                instr = "PAGE" if item.kind == "page" else "NUMPAGES"
                if item.data:
                    instr += field_switch(item.data).replace("\\", "\\\\")
                r = self.cp(item.rp)
                out.append(f"{{\\field{{\\*\\fldinst{{\\plain{r}{instr} }}}}{{\\fldrslt{{\\plain{r}{esc(item.text or '1')}}}}}}}")
            elif item.kind == "chftn":
                out.append(f"{{\\plain{self.cp(item.rp)}\\chftn}}")
            elif item.kind == "fn":
                out.append(self.footnote(item))
            elif item.kind == "math":
                from .maths import FONT, omml_rtf

                inner = f"{{\\*\\moMath {omml_rtf(item.data.row, self.cp({**(item.rp or {}), 'font_ascii': FONT, 'font_hAnsi': FONT}), esc)}}}"
                if item.data.display:
                    inner = f"{{\\*\\moMathPara {{\\*\\moMathParaPr {{\\mjc {item.data.align or 'centerGroup'}}}}}{inner}}}"
                out.append(f"{{\\mmath {inner}}}")
            elif item.kind == "img" and isinstance(item.data, Picture):
                out.append(f"{{\\plain{self.cp(item.rp)}{self.inline_picture(item.data)}}}")
            elif item.kind == "anchor" and isinstance(item.data, Floating):
                out.append(f"{{\\plain{self.cp(item.rp)}{self.floating(item.data)}}}")
            else:
                self.note_count(f"inline {item.kind} not written")
        return "".join(out)

    def footnote(self, item: Inline) -> str:
        self.notes += 1
        blocks = list(self.doc.footnotes.get(item.data) or [])
        if item.data in self.doc.own_marks:
            # a mark of its own: text before the note, and at its start. LibreOffice knows it by the note standing in the
            # group whose \super raises the mark.
            raised = "" if (item.rp or {}).get("vert") else "\\nosupersub"
            look = self.cp({k: v for k, v in (item.rp or {}).items() if k != "vert" or v == "subscript"})
            note = self.blocks(blocks, 0, "\\par", "")
            return f"{{\\plain\\super{raised}{look}{esc(item.text)}{{\\footnote{note}}}}}"
        mark_rp = {**(item.rp or {}), "vert": "superscript"} if not (item.rp or {}).get("vert") else item.rp
        if blocks and isinstance(blocks[0], Paragraph):
            first = blocks[0]
            items = list(first.items)
            # the reader put the note's own mark at its start (ODF has no mark of its own there): \chftn shows it
            if items and items[0].kind == "t" and item.text and items[0].text.startswith(item.text):
                rest = items[0].text[len(item.text):]
                note_mark_rp = items[0].rp
                items = ([Inline("t", rest, items[0].rp, None, items[0].link)] if rest else []) + items[1:]
            else:
                note_mark_rp = {**(first.mark_rp or {}), "vert": "superscript"}
            items.insert(0, Inline("chftn", "", note_mark_rp))
            blocks[0] = Paragraph(first.pp, items, first.mark_rp, first.label, first.section, first.anchors)
        else:
            blocks = [Paragraph({}, [Inline("chftn", "", {"vert": "superscript"})], {})]
        inner = self.blocks(blocks, 0, "\\par", "")
        return f"{{\\plain{self.cp(mark_rp)}\\chftn}}{{\\footnote{inner}}}"

    # --- pictures -----------------------------------------------------------------------------------

    def picture_data(self, part: str | None):
        if not part:
            return None
        if part not in self.pictures:
            found = None
            try:
                data = None
                if part in self.doc.pictures:
                    data = self.doc.pictures[part]
                elif self.source is not None and zipfile.is_zipfile(self.source):
                    from .package import Package
                    if self.pkg is None:
                        self.pkg = Package(self.source)
                    data = self.pkg.read(part)
                if data:
                    ext, _mime = sniff(data, part)
                    px = (0, 0)
                    if ext not in _BLIP:
                        from PIL import Image
                        with Image.open(io.BytesIO(data)) as im:
                            im.load()
                            buf = io.BytesIO()
                            im.convert("RGBA" if "A" in im.getbands() or im.mode == "P" else "RGB").save(buf, "PNG")
                            px = im.size
                        data, ext = buf.getvalue(), "png"
                    elif ext in ("png", "jpg"):
                        from PIL import Image
                        with Image.open(io.BytesIO(data)) as im:
                            px = im.size
                    if ext == "wmf" and data[:4] == b"\xd7\xcd\xc6\x9a":
                        data = data[22:]  # RTF holds the metafile without its placeable header
                    found = (_BLIP[ext], data, px)
            except Exception:  # noqa: BLE001 - a picture that can't be read stays an empty frame
                found = None
            self.pictures[part] = found
        return self.pictures[part]

    def pict(self, found, w: float, h: float) -> str:
        blip, data, (pw, ph) = found
        if blip in ("emfblip", "wmetafile8"):
            pw, ph = round(w * 2540 / 72), round(h * 2540 / 72)  # hundredths of a millimetre
        pw, ph = pw or round(w * 4 / 3), ph or round(h * 4 / 3)
        hexed = data.hex()
        lines = "\n".join(hexed[k:k + 128] for k in range(0, len(hexed), 128))
        return (f"{{\\pict\\picscalex100\\picscaley100\\picw{pw}\\pich{ph}\\picwgoal{tw(w)}\\pichgoal{tw(h)}"
                f"\\{blip}\n{lines}}}")

    def room(self, w: float, h: float) -> str:
        """An empty picture of that size."""
        return self.pict(("pngblip", _blank_png(), (1, 1)), w, h)

    def inline_picture(self, pic: Picture) -> str:
        w, h = max(pic.width, 0.1), max(pic.height, 0.1)
        if pic.kind == "picture" and pic.chart is None and pic.part:
            found = self.picture_data(pic.part)
            if found:
                self.written_pictures += 1
                return self.pict(found, w, h)
        if pic.kind == "chart":
            found = self.drawings.chart(pic.chart, w, h)
            if found:
                return self.pict(found, w, h)
        elif pic.chart is not None:
            one = self.drawings.in_line(pic)
            if one:
                return one
        if pic.kind != "picture" or pic.part:
            self.note_count(f"{pic.kind} kept as an empty frame")
        return self.room(w, h)

    def floating(self, f: Floating) -> str:
        one = self.drawings.floating(f)
        if one is None:
            self.note_count(f"floating {f.kind} kept as an empty frame")
            f = Floating(f.width, f.height, "textbox", f.h_rel, f.h_off, f.h_align, f.v_rel, f.v_off, f.v_align, wrap=f.wrap, behind=f.behind)
            one = self.drawings.floating(f) or ""
        return one

    # --- tables -------------------------------------------------------------------------------------

    def table(self, t: Table, depth: int) -> str:
        grid = [max(g, 0.1) for g in t.grid] or [max(sum(c.width for c in r.cells), 1.0) for r in t.rows[:1]] or [72.0]
        edges_x = [0.0]
        for g in grid:
            edges_x.append(edges_x[-1] + g)
        out = []
        last_row = len(t.rows) - 1
        # where the table's edge is: before Word 2013 an indent was that of the text in the first cell
        indent = (t.indent or 0.0) - (0.0 if self.doc.compat >= 15 or t.align in ("center", "right")
                                      else (t.margins or {}).get("left", 5.4))
        for r, row in enumerate(t.rows):
            skip = 0
            if row.before:
                skip = min(range(len(edges_x)), key=lambda k: abs(edges_x[k] - row.before))
            rowdef = [f"\\trowd\\irow{r}\\irowband{r}" + ("\\rtlrow" if t.rtl else "\\ltrrow")]
            margins = t.margins or {}
            rowdef.append(f"\\trgaph{tw(margins.get('left', 5.4))}\\trleft{tw(indent + edges_x[skip])}")
            if t.align in ("center", "right"):
                rowdef.append("\\trqc" if t.align == "center" else "\\trqr")
            if row.height:
                rowdef.append(f"\\trrh{-tw(row.height) if row.exact else tw(row.height)}")
            if row.cant_split:
                rowdef.append("\\trkeep")
            if row.header:
                rowdef.append("\\trhdr")
            for edge, word in (("top", "trbrdrt"), ("left", "trbrdrl"), ("bottom", "trbrdrb"), ("right", "trbrdrr"),
                               ("insideH", "trbrdrh"), ("insideV", "trbrdrv")):
                rowdef.append(self.border(word, t.borders.get(edge)))
            for edge, word in (("top", "trpaddt"), ("left", "trpaddl"), ("bottom", "trpaddb"), ("right", "trpaddr")):
                if edge in margins:
                    rowdef.append(f"\\{word}{tw(margins[edge])}\\{word[:-1]}f{word[-1]}3")
            rowdef.append("\\trautofit0")
            col = skip
            x = edges_x[skip]
            last_col = len(row.cells) - 1
            for c, cell in enumerate(row.cells):
                span = max(cell.span, 1)
                if col + span < len(edges_x):
                    right_edge = edges_x[col + span]
                else:  # more cells than the grid has columns: placed by their own widths
                    right_edge = (edges_x[col] if col < len(edges_x) else x) + cell.width
                x = right_edge
                defs = []
                if cell.vmerge == "restart":
                    defs.append("\\clvmgf")
                elif cell.vmerge == "continue":
                    defs.append("\\clvmrg")
                if cell.valign in ("center", "bottom"):
                    defs.append("\\clvertalc" if cell.valign == "center" else "\\clvertalb")
                else:
                    defs.append("\\clvertalt")
                if cell.turn:
                    defs.append("\\cltxbtlr" if cell.turn == 270 else "\\cltxtbrl")
                if cell.hide_mark:
                    defs.append("\\clhidemark")
                for edge, word, outer, inner, is_outer in (
                        ("top", "clbrdrt", "top", "insideH", r == 0), ("left", "clbrdrl", "left", "insideV", c == 0),
                        ("bottom", "clbrdrb", "bottom", "insideH", r == last_row),
                        ("right", "clbrdrr", "right", "insideV", c == last_col)):
                    b = cell.borders.get(edge) if edge in cell.borders else t.borders.get(outer if is_outer else inner)
                    defs.append(self.border(word, b))
                if hexcolor(cell.fill):
                    defs.append(f"\\clcbpat{self.color(cell.fill)}")
                # Word writes a cell's left padding as \clpadt and its top as \clpadl (swapped against their names)
                for edge, word in (("left", "clpadt"), ("top", "clpadl"), ("right", "clpadr"), ("bottom", "clpadb")):
                    if edge in (cell.margins or {}):
                        defs.append(f"\\{word}{tw(cell.margins[edge])}\\clpadf{word[-1]}3")
                defs.append(f"\\clftsWidth3\\clwWidth{tw(cell.width)}")
                defs.append(f"\\cellx{tw(indent + right_edge)}")
                rowdef.append("".join(defs))
                col += span
            rowdef = "".join(rowdef)
            cell_end = "\\cell" if depth == 1 else "\\nestcell"
            cells = "".join(self.blocks(cell.blocks, depth, "\\par", cell_end) for cell in row.cells)
            if depth == 1:
                out.append(rowdef + " " + cells + rowdef + "\\row ")
            else:
                out.append(cells + "{\\*\\nesttableprops" + rowdef + "\\nestrow}")
        return "".join(out)

    # --- sections -----------------------------------------------------------------------------------

    def sections(self) -> list[tuple[list, Section]]:
        out, current = [], []
        for block in self.doc.blocks:
            current.append(block)
            if isinstance(block, Paragraph) and block.section is not None:
                out.append((current, block.section))
                current = []
        if current or not out:
            out.append((current, self.doc.final_section))
        return out

    def sect_words(self, s: Section) -> str:
        out = ["\\sectd"]
        out.append({"continuous": "\\sbknone", "nextColumn": "\\sbkcol", "evenPage": "\\sbkeven",
                    "oddPage": "\\sbkodd"}.get(s.kind, "\\sbkpage"))
        out.append(f"\\pgwsxn{tw(s.page_width)}\\pghsxn{tw(s.page_height)}\\marglsxn{tw(s.left - s.gutter)}"
                   f"\\margrsxn{tw(s.right)}\\margtsxn{tw(s.top)}\\margbsxn{tw(s.bottom)}\\guttersxn{tw(s.gutter)}"
                   f"\\headery{tw(s.header)}\\footery{tw(s.footer)}")
        if s.page_width > s.page_height:
            out.append("\\lndscpsxn")
        if s.line_numbers:
            step, distance, restart = s.line_numbers
            out.append(f"\\linemod{step}\\linex{tw(distance)}" +
                       {"newPage": "\\lineppage", "continuous": "\\linecont"}.get(restart, "\\linerestart"))
        if s.page_start:
            out.append(f"\\pgnstarts{s.page_start}\\pgnrestart")
        if s.page_format in _PAGE_WORDS:
            out.append("\\" + _PAGE_WORDS[s.page_format])
        if self.numbered_notes:
            out.append(note_words(s, "\\sftn"))
        if s.columns > 1:
            out.append(f"\\cols{s.columns}\\colsx{tw(s.column_space)}")
            for k, (w, after) in enumerate(s.column_widths or ()):
                out.append(f"\\colno{k + 1}\\colw{tw(w)}\\colsr{tw(after)}")
        if s.title_page:
            out.append("\\titlepg")
        if s.grid_pitch:
            out.append(f"\\sectlinegrid{tw(s.grid_pitch)}\\sectspecifyl")
        for kind, group in (("header", s.headers), ("footer", s.footers)):
            for which in ("default", "even", "first"):
                blocks = group.get(which)
                if blocks is None:
                    if (which == "default" and any(group.values()) or which == "first" and s.title_page
                            and any(group.values()) or which == "even" and self.doc.even_and_odd and any(group.values())):
                        blocks = []
                    else:
                        continue
                word = {"default": "r" if self.doc.even_and_odd else "", "even": "l", "first": "f"}[which]
                out.append(f"{{\\{kind}{word}" + self.blocks(blocks or [Paragraph({}, [], {})]) + "}")
        return "".join(out)

    def write(self, target: str | Path) -> dict:
        groups = self.sections()
        body = []
        for k, (blocks, s) in enumerate(groups):
            last = k == len(groups) - 1
            body.append(self.sect_words(s))
            if last:
                body.append(self.blocks(blocks) if blocks else self.empty(0, "\\par"))
                for note in self.doc.endnotes:  # endnotes at the document's end, as Word shows them
                    body.append(self.blocks(note))
            else:
                body.append(self.blocks(blocks, 0, "\\par", "\\sect") + "\n")
        first = groups[0][1]
        fonts = "".join(f"{{\\f{n}\\fnil\\fcharset{cs} {esc(face)};}}" for (face, cs), n in self.fonts.items())
        colors = ";" + "".join(f"\\red{int(h[0:2], 16)}\\green{int(h[2:4], 16)}\\blue{int(h[4:6], 16)};"
                               for h in self.colors)
        head = [f"{{\\rtf1\\ansi\\ansicpg1252\\deff0\\uc1{{\\fonttbl{fonts}}}\n{{\\colortbl{colors}}}\n"]
        if self.headings or self.spaced:  # a heading's look is written on the paragraph; the style only makes it one
            head.append("{\\stylesheet{\\s0 Normal;}" + "".join(
                f"{{\\s{k}\\outlinelevel{k - 1}\\sbasedon0\\snext0 heading {k};}}" for k in sorted(self.headings)) + "".join(
                f"{{\\s{k + 9}\\sbasedon0 {esc(name.replace(';', ' '))};}}" for k, name in self.spaced.values()) + "}\n")
        if self.list_defs:
            head.append("{\\*\\listtable" + "".join(self.list_defs) + "}\n{\\*\\listoverridetable" + "".join(
                f"{{\\listoverride\\listid{n}\\listoverridecount0\\ls{n}}}" for n in self.lists.values()) + "}\n")
        head.append(f"\\paperw{tw(first.page_width)}\\paperh{tw(first.page_height)}\\margl{tw(first.left - first.gutter)}"
                    f"\\margr{tw(first.right)}\\margt{tw(first.top)}\\margb{tw(first.bottom)}\\gutter{tw(first.gutter)}"
                    f"\\deftab{tw(self.doc.default_tab or 36.0)}\\widowctrl\\ftnbj"
                    + ("" if self.doc.grid_in_tables else "\\nolnhtadjtbl") + ("" if self.doc.add_spacing else "\\htmautsp")  # the larger of two spaces counts, not their sum
                    + ("\\facingp" if self.doc.even_and_odd else "")
                    + (note_words(first, "\\ftn") if self.numbered_notes else "") + "\n")  # LibreOffice reads them only here
        if self.pkg is not None:
            self.pkg.close()
        Path(target).write_bytes(("".join(head) + "".join(body) + "}").encode("ascii"))
        return {"pictures": self.written_pictures, "notes": self.notes,
                "not_written": dict(sorted(self.unsupported.items()))}


def write(doc: Document, target: str | Path, source: str | Path | None = None) -> dict:
    return Writer(doc, source).write(target)
