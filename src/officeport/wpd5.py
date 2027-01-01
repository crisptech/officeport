"""Reading a WordPerfect 5.0 or 5.1 document (.wpd, .wp5, .w51) into the document model.

Written from WordPerfect Corporation's WordPerfect 5.1 Developer's Toolkit ("WordPerfect 5.1 Document Format"). The
file starts with the same 16-byte header as later versions (0xFF "WPC", the offset of the document area, product 1,
file type 10, major version 0, minor version 0 for 5.0 and 1 for 5.1, an encryption key, two reserved bytes); the
prefix packets between the header and the document area hold fonts, styles and the summary, which the text does not
need.

The document area is a stream of bytes: 0x01-0x1F are control characters (0x0A hard return, 0x0B soft page, 0x0C
hard page, 0x0D soft return, 0x02 the page number); 0x20-0x7E are ASCII text; 0x80-0xBF are single-byte functions
(hard and soft hyphens, the hard space, returns WordPerfect itself deletes); 0xC0-0xCF are fixed-length functions,
the code at both ends, each of a set length (an extended character as character, character set; tabs, centring and
flush right; indents; attributes on and off as the attribute's number); 0xD0-0xFF are variable-length functions:
code, subfunction, a 16-bit length (the bytes after it), the data, the length again, the subfunction and the code
again. Headers, footers and notes hold their text inside their function, with the same codes as the body.

Read: paragraphs, soft returns as spaces, page breaks, tabs and indents (as tabs), centred and flush right lines,
hard spaces and hyphens, bold, italic, underline, double underline, strikeout, superscript, subscript and small caps,
tables as rows of cells (their column widths from the table definition, cells joined across and down), headers and
footers, footnotes and endnotes, fonts and sizes (5.1's font list or 5.0's), paragraph numbers (counted as
WordPerfect counts them). Not read (counted in the report): graphics boxes and lines, styles, font changes of a
fast-saved document. Extended characters outside the ASCII set are mapped in wpd.char().
"""

from __future__ import annotations

import re
import struct

from .model import Cell, Document, Inline, Paragraph, Row, Table
from .wpd import ATTRS, CELL_MARGINS, WPU, char

# fixed-length functions: their whole length, the code at both ends (0xC8-0xCF are reserved, of these lengths)
FIXED = {0xC0: 4, 0xC1: 9, 0xC2: 11, 0xC3: 3, 0xC4: 3, 0xC5: 5, 0xC6: 6, 0xC7: 7,
         0xC8: 4, 0xC9: 5, 0xCA: 6, 0xCB: 6, 0xCC: 8, 0xCD: 10, 0xCE: 10, 0xCF: 12}
EXT_CHAR, TAB, INDENT, ATTR_ON, ATTR_OFF = 0xC0, 0xC1, 0xC2, 0xC3, 0xC4

# control characters and single-byte functions
PAGE_NUMBER, HARD_RETURN, SOFT_PAGE, HARD_PAGE, SOFT_RETURN = 0x02, 0x0A, 0x0B, 0x0C, 0x0D
RETURN_SOFT_PAGE, NOTE_NUMBER, DORMANT_RETURN = 0x8C, 0x8D, 0x99
HARD_SPACE = 0xA0
HARD_HYPHENS = {0xA9, 0xAA, 0xAB}  # in a line, at the end of a line, at the end of a page
SOFT_HYPHEN_AT_END = {0xAD, 0xAE}  # where the line or page broke: no space at the soft return after it
# 0x90, 0x91: returns the formatter adds and deletes (a word too long for the line); 0x93-0x95: invisible returns;
# 0x83, 0x8F: the end of centred or aligned text; 0xAC: a soft hyphen in a line. None of them adds anything.

# variable-length groups
DEFINITION, NUMBER_DEF, TABLE_DEF = 0xD2, 0x02, 0x0B
DISPLAY, PARAGRAPH_NUMBER = 0xD8, 0x01
HEADER_FOOTER, NOTE = 0xD5, 0xD6
BOX = 0xDA
TABLE_EOL, TABLE_EOP = 0xDC, 0xDD  # the table codes, at the end of a line or of a page
CELL, ROW, TABLE_OFF, ROW_PAGE_BREAK = 0x00, 0x01, 0x02, 0x03

FONT, FONT_CHANGE = 0xD1, 0x01
PAGE_FORMAT, MARGINS, SPACING, TAB_SET, TOP_BOTTOM, JUSTIFICATION = 0xD0, 0x01, 0x02, 0x04, 0x05, 0x06
MAX_DEPTH = 4  # notes and headers inside notes and headers
# paragraph numbers: each of the 8 levels is 3 bytes (the punctuation before, the style, the punctuation after; a
# zero first byte makes the other two a bullet character, as character and set). WordPerfect's own "Paragraph"
# style is in force until a definition comes.
NUMBER_LEVELS = 8
DEFAULT_NUMBERING = b" 1. a. i.(1)(a)(i) 1) a)"

# prefix packets: the index blocks start right after the header (type 0xFFFB, entry count, block size, the next
# block's offset), each entry 10 bytes (packet type, length, offset)
INDEX_BLOCK, FONTS_50, INITIAL_CODES, FONT_NAMES, FONTS = 0xFFFB, 2, 3, 7, 15
FONT_BLOCK = 86  # a font's block in packet 15: the name's offset in packet 7 at 18, the point size at 23 + 24

# printer fonts as the families that print like them (WordPerfect 5 names its fonts after the printer's)
_FAMILIES = (("courier", "Courier New"), ("line printer", "Courier New"), ("prestige", "Courier New"),
             ("letter gothic", "Courier New"), ("pica", "Courier New"), ("elite", "Courier New"),
             ("helv", "Arial"), ("univers", "Arial"), ("swiss", "Arial"), ("triumvirate", "Arial"),
             ("arial", "Arial"), ("tms", "Times New Roman"), ("times", "Times New Roman"),
             ("dutch", "Times New Roman"), ("roman", "Times New Roman"),
             ("cpi", "Courier New"), ("pitch", "Courier New"))  # any other font sold by characters per inch
_POINTS = re.compile(r"(\d+(?:\.\d+)?) ?pt\b", re.IGNORECASE)
_PER_INCH = re.compile(r"(\d+(?:\.\d+)?) ?(?:cpi|pitch)\b", re.IGNORECASE)


def named_size(name: str) -> float | None:
    """The point size a font's name gives: "Dutch Roman 12pt"; "Courier 12cpi" as the size Courier New is that
    many characters to the inch at (120 / 12 = 10 points). WordPerfect 5.0 keeps only the printer's cell height
    of a font, which for these printer fonts is under the size they print at (5.1 keeps both: 9 or 10 points of
    cell for Courier 10cpi at 12)."""
    m = _POINTS.search(name)
    if m and 4.0 <= float(m.group(1)) <= 144.0:
        return float(m.group(1))
    m = _PER_INCH.search(name)
    if m and 1.0 <= float(m.group(1)) <= 30.0:
        return round(120.0 / float(m.group(1)), 2)
    return None


def family(name: str) -> str | None:
    """A font name from the font list ("TmsRmn 12pt (AD)", "Courier 10cpi", "Times New Roman (Bold)  (TT)") as a
    family to set the text in; None for an empty name."""
    low = name.lower()
    for key, fam in _FAMILIES:
        if key in low:
            return fam
    base = name.split("(")[0].strip()
    return " ".join(w for w in base.split() if not w[:1].isdigit()) or None


def numeral(style: int, n: int) -> str:
    """n in a paragraph number's style: "1" Arabic, "I" or "i" Roman, "A" or "a" letters (z, then aa)."""
    s = chr(style)
    if s in "Ii" and 0 < n < 4000:
        out = ""
        for value, letters in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"),
                               (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            while n >= value:
                out += letters
                n -= value
        return out.upper() if s == "I" else out
    if s in "Aa" and n > 0:
        letter = chr(ord(s) + (n - 1) % 26)
        return letter * ((n - 1) // 26 + 1)
    return str(n)


def prefix(data: bytes) -> dict:
    """The prefix packets by type: (offset, length) of the first of each that lies inside the file."""
    out: dict = {}
    at, seen = 16, set()
    while 16 <= at <= len(data) - 10 and at not in seen and len(seen) < 64:
        seen.add(at)
        kind, count, _size, after = struct.unpack_from("<HHHI", data, at)
        if kind != INDEX_BLOCK:
            break
        for k in range(min(count, 512)):
            e = at + 10 + 10 * k
            if e + 10 > len(data):
                break
            t, length, pos = struct.unpack_from("<HII", data, e)
            if t and t not in out and pos + length <= len(data):
                out[t] = (pos, length)
        at = after
    return out


class Reader:
    def __init__(self, data: bytes, doc_at: int):
        self.data = data
        self.start = doc_at
        self.doc = Document()
        self.packets = prefix(data[:doc_at])
        self.fonts = self.font_list()
        self.rp: dict = {"sz": 12.0, "szCs": 12.0}
        if self.fonts:  # before the first font change, the first font in the list
            self.set_font(0, 0)
        self.base_rp = dict(self.rp)
        self.home: list = self.doc.blocks  # where paragraphs and tables go outside a table
        self.blocks: list = self.home  # where finished paragraphs go (the body, a cell, a note)
        self.items: list = []
        self.pp: dict = {}
        self.table: Table | None = None
        self.in_cell = False
        self.grid: list = []
        self.page_next = False
        self.after_soft_hyphen = False
        self.label = ""  # the note number, inside a note
        self.notes = 0
        self.depth = 0
        # the page format in force: margins from the paper's edges, justification, line spacing, tab stops
        self.margins = (72.0, 72.0)
        self.format: dict = {}
        self.headers_seen: set = set()
        # paragraph numbering: each level's 3 bytes, whether it carries the level above (5.1's "attach"), the
        # count so far at each level
        self.numbering = DEFAULT_NUMBERING
        self.attach = 0
        self.counts = [0] * NUMBER_LEVELS

    # page format ----------------------------------------------------------------------------------------------
    def started(self) -> bool:
        """Whether text has come yet (a format code before it sets the page; after it, the paragraphs)."""
        return bool(self.doc.blocks or self.items or self.depth)

    def page_format(self, sub: int, a: int, b: int) -> None:
        data = self.data
        if sub == MARGINS and b - a >= 8:  # left and right, from the paper's left and right edges
            left, right = (v * WPU for v in struct.unpack_from("<HH", data, a + 4))
            if not (0 <= left < 400 and 0 <= right < 400):
                return
            sec = self.doc.final_section
            if not self.started():
                sec.left, sec.right = left, right
            self.margins = (left, right)
            fmt = {k: v for k, v in self.format.items() if k not in ("ind_left", "ind_right")}
            if left != sec.left:
                fmt["ind_left"] = left - sec.left
            if right != sec.right:
                fmt["ind_right"] = right - sec.right
            self.format = fmt
        elif sub == TOP_BOTTOM and b - a >= 8 and not self.started():
            top, bottom = (v * WPU for v in struct.unpack_from("<HH", data, a + 4))
            if 0 <= top < 400 and 0 <= bottom < 400:
                self.doc.final_section.top, self.doc.final_section.bottom = top, bottom
        elif sub == JUSTIFICATION and b - a >= 2:
            self.format = {**self.format, "jc": {0: "left", 1: "both", 2: "center", 3: "right"}.get(data[a + 1],
                                                                                                    "left")}
        elif sub == SPACING and b - a >= 4:
            new = struct.unpack_from("<H", data, a + 2)[0]  # lines (high byte) and 256ths of a line
            lines = (new >> 8) + (new & 255) / 256.0
            if 0.5 <= lines <= 10:
                self.format = {**self.format, "line": round(240 * lines), "line_rule": "auto"}
        elif sub == TAB_SET and b - a >= 200:
            self.tab_set(a)

    def tab_set(self, a: int) -> None:
        """The new tab stops: 40 positions (0xFFFF unused) at offset 100, then 40 types a nibble each (left,
        centre, right, decimal; 4 and up the same with a dot leader). 5.1 adds the left margin relative tabs are
        measured from (0xFFFF: the positions are from the paper's edge)."""
        data = self.data
        positions = struct.unpack_from("<40H", data, a + 100)
        kinds = data[a + 180:a + 200]
        left = self.margins[0]
        tabs = []
        for k, pos in enumerate(positions):
            if pos == 0xFFFF:
                continue
            nib = kinds[k // 2] >> 4 if k % 2 == 0 else kinds[k // 2] & 15
            at = pos * WPU - left
            if 0 < at < 2000:
                tabs.append((at, ("left", "center", "right", "decimal")[nib & 3], "dot" if nib & 4 else "none"))
        self.format = {**self.format, "tabs": tuple(sorted(tabs))[:64]}

    # fonts ----------------------------------------------------------------------------------------------------
    def font_list(self) -> list:
        """The fonts as (family, point size, hash): packet 15 in WordPerfect 5.1 (the hash at 21, the size in its
        descriptor at 23 + 24), packet 2 in 5.0 (the printer's point size at 22, the hash at 24); both 86-byte
        blocks with the name's offset in packet 7 at 18."""
        data = self.data
        kind = FONTS if FONTS in self.packets else FONTS_50
        if kind not in self.packets or FONT_NAMES not in self.packets:
            return []
        size_at, hash_at = (23 + 24, 21) if kind == FONTS else (22, 24)
        at, length = self.packets[kind]
        pool_at, pool_len = self.packets[FONT_NAMES]
        out = []
        for k in range(min(length // FONT_BLOCK, 256)):
            e = at + FONT_BLOCK * k
            name_at = struct.unpack_from("<H", data, e + 18)[0]
            name = ""
            if name_at < pool_len:
                end = data.find(b"\0", pool_at + name_at, pool_at + pool_len)
                name = data[pool_at + name_at:end if end >= 0 else pool_at + pool_len].decode("latin-1")
            size = struct.unpack_from("<H", data, e + size_at)[0] / 50.0  # 3600ths of an inch
            if kind == FONTS_50:
                size = named_size(name) or size
            out.append((family(name), size, struct.unpack_from("<H", data, e + hash_at)[0]))
        return out

    def set_font(self, matched: int, size: float, hashed: int | None = None) -> None:
        """Font `matched` of the list from here on. A font change carries the hash of the font it was matched to;
        when that is not the listed font's (the document was saved without formatting, "fast save"), the font it
        means cannot be found: the text stays in the font it is in, at the change's own point size (5.1) if it
        has one."""
        if matched >= len(self.fonts):
            return
        fam, listed, listed_hash = self.fonts[matched]
        if hashed is not None and hashed != listed_hash:  # its point size (5.1) is its own, so that still holds
            self.doc.unsupported["Font changes of a fast-saved document"] += 1
            fam = listed = None
        size = size if 4.0 <= size <= 144.0 else listed
        rp = dict(self.rp)
        if fam:
            rp["font_ascii"] = rp["font_hAnsi"] = fam
        if size is not None and 4.0 <= size <= 144.0:
            rp["sz"] = rp["szCs"] = size
        self.rp = rp

    # paragraphs and text -------------------------------------------------------------------------------------
    def text(self, s: str) -> None:
        if self.table is not None and not self.in_cell:
            self.cell(1, False, 1)
        self.after_soft_hyphen = False
        if self.items and self.items[-1].kind == "t" and self.items[-1].rp == self.rp:
            self.items[-1].text += s
        else:
            self.items.append(Inline("t", s, dict(self.rp)))

    def inline(self, kind: str, data=None) -> None:
        if self.table is not None and not self.in_cell:
            self.cell(1, False, 1)
        self.after_soft_hyphen = False
        self.items.append(Inline(kind, rp=dict(self.rp), data=data))

    def end_paragraph(self) -> None:
        if self.table is not None and not self.in_cell:
            self.cell(1, False, 1)
        items = self.items
        if self.page_next:
            items.insert(0, Inline("br", rp=dict(self.rp), data="page"))
            self.page_next = False
        pp = {**self.format, **self.pp}
        if self.in_cell:  # the page's margins are not the cell's
            pp.pop("ind_left", None)
            pp.pop("ind_right", None)
        self.blocks.append(Paragraph(pp, items, dict(self.rp)))
        self.items = []
        self.pp = {}

    def soft_return(self) -> None:
        if not self.after_soft_hyphen:
            self.text(" ")
        self.after_soft_hyphen = False

    def at_line_start(self) -> bool:
        return all(i.kind == "t" and not i.text.strip() for i in self.items)

    # tables ---------------------------------------------------------------------------------------------------
    def row(self) -> None:
        if self.table is None:
            if self.items:  # text before the table without a return of its own
                self.end_paragraph()
            self.table = Table([], list(self.grid), margins=dict(CELL_MARGINS))
            self.home.append(self.table)
        elif self.in_cell:
            self.end_cell()
        self.table.rows.append(Row([]))

    def cell(self, span: int, continued: bool, down: int) -> None:
        if self.table is None or not self.table.rows:
            self.row()
        elif self.in_cell:
            self.end_cell()
        row = self.table.rows[-1]
        col = sum(c.span for c in row.cells)
        grid = self.table.grid
        width = sum(grid[col:col + span]) if col + span <= len(grid) else 72.0 * span
        vmerge = "continue" if continued else ("restart" if down > 1 else None)
        row.cells.append(Cell([], width, span, vmerge))
        self.blocks = row.cells[-1].blocks
        self.in_cell = True

    def end_cell(self) -> None:
        if self.items or not self.blocks:
            self.end_paragraph()
        self.in_cell = False

    def table_off(self) -> None:
        if self.table is None:
            return
        if self.in_cell:
            self.end_cell()
        table = self.table
        table.rows = [r for r in table.rows if r.cells]
        width = max((sum(c.span for c in r.cells) for r in table.rows), default=0)
        while len(table.grid) < width:
            table.grid.append(72.0)
        for row in table.rows:  # a short row's last cell spans the rest
            short = width - sum(c.span for c in row.cells)
            if short > 0:
                row.cells[-1].span += short
            col = 0
            for cell in row.cells:  # each cell as wide as the grid columns it spans
                cell.width = sum(table.grid[col:col + cell.span])
                col += cell.span
        self.table = None
        self.in_cell = False
        self.grid = []
        self.blocks = self.home

    def table_definition(self, a: int, b: int) -> None:
        """The column widths: the definition holds the old values, then the new ones (the same fields), each with
        24 fixed bytes and 5 bytes per column (a width, attributes and an alignment); the new ones count."""
        data = self.data
        if b - a < 24:
            return
        old = struct.unpack_from("<H", data, a + 2)[0]
        new_at = a + 24 + 5 * old
        at, count = (new_at, struct.unpack_from("<H", data, new_at + 2)[0]) if new_at + 24 <= b else (a, old)
        if not 0 < count <= 32 or at + 24 + 2 * count > b:
            return
        widths = struct.unpack_from(f"<{count}H", data, at + 24)
        self.grid = [w * WPU if 1.0 <= w * WPU <= 2000.0 else 72.0 for w in widths]

    # paragraph numbers ----------------------------------------------------------------------------------------
    def number_definition(self, a: int, b: int) -> None:
        """The new definition (8 levels of 3 bytes at offset 40), the count each level starts from (8 shorts at 64)
        and, in 5.1, the levels that carry the one above (a bit each, at 100). The definition's old values come
        first; the new ones count."""
        data = self.data
        if b - a < 80:
            return
        self.numbering = data[a + 40:a + 64]
        self.counts = [n if n < 10000 else 0 for n in struct.unpack_from("<8H", data, a + 64)]
        self.attach = data[a + 100] if b - a >= 120 else sum(
            1 << k for k in range(NUMBER_LEVELS) if self.numbering[3 * k] == 0x2E)  # 5.0: ".1" carries the level

    def paragraph_number(self, a: int, b: int) -> None:
        """A paragraph number: its level (bits 0-6, kept when bit 7 is set; otherwise the tabs before it on the line
        say it), the counts before it, then the formatter's text of it. That text is only refreshed when WordPerfect
        5.1 formats the document (5.0 leaves "1" on every one), so the number is counted here: one more at its level,
        the levels under it back to nothing."""
        if b <= a:
            return
        flags = self.data[a]
        if flags & 0x80:
            level = flags & 0x7F
        elif all(i.kind == "tab" or (i.kind == "t" and not i.text.strip()) for i in self.items):
            level = sum(1 for i in self.items if i.kind == "tab")
        else:
            level = 0
        level = min(level, NUMBER_LEVELS - 1)
        counts = self.counts
        counts[level] += 1
        for k in range(level + 1, NUMBER_LEVELS):
            counts[k] = 0
        self.text(self.number_text(level))

    def number_text(self, level: int) -> str:
        before, style, after = self.numbering[3 * level:3 * level + 3]
        if before == 0:  # a bullet: character, set
            return char(style, after) or "\u2022"
        out = numeral(style, self.counts[level])
        k = level
        while k > 0 and self.attach >> k & 1:  # "1.1.2": the levels above, each in its own style
            k -= 1
            out = numeral(self.numbering[3 * k + 1], self.counts[k]) + chr(before) + out
            before = self.numbering[3 * k]
        return (chr(before) if before > 0x20 else "") + out + (chr(after) if after > 0x20 else "")

    # text held inside a function (headers, footers, notes) -----------------------------------------------------
    def nested(self, a: int, b: int, label: str = "") -> list:
        saved = (self.home, self.blocks, self.items, self.pp, self.rp, self.table, self.in_cell, self.grid,
                 self.page_next, self.after_soft_hyphen, self.label, self.format, self.margins)
        out: list = []
        self.home = self.blocks = out
        self.items, self.pp, self.rp = [], {}, dict(self.base_rp)
        self.table, self.in_cell, self.grid, self.page_next, self.after_soft_hyphen = None, False, [], False, False
        self.label = label
        self.depth += 1
        if self.depth <= MAX_DEPTH:
            self.stream(a, b)
        self.finish()
        self.depth -= 1
        (self.home, self.blocks, self.items, self.pp, self.rp, self.table, self.in_cell, self.grid,
         self.page_next, self.after_soft_hyphen, self.label, self.format, self.margins) = saved
        return out

    def finish(self) -> None:
        if self.table is not None:
            self.table_off()
        if self.items or not self.home:
            self.end_paragraph()

    def header_footer(self, sub: int, a: int, b: int) -> None:
        """Header A or B, footer A or B: the occurrence (1 every page, 2 odd pages, 4 even pages, 0 discontinued)
        at offset 7 of the data, the text from offset 18. The document keeps one header and footer of each kind for
        all its pages: the first A and the first B of each (B under A); a later one that replaces it (a chapter's
        own) is not kept."""
        if b - a < 18:
            return
        occurs = self.data[a + 7]
        key = "even" if occurs & 4 and not occurs & 3 else "default"
        if not occurs or (sub, key) in self.headers_seen:
            return
        self.headers_seen.add((sub, key))
        blocks = self.nested(a + 18, b)
        group = self.doc.final_section.headers if sub in (0, 1) else self.doc.final_section.footers
        if occurs & 6 and not occurs & 1:
            self.doc.even_and_odd = True
        group[key] = group[key] + blocks if key in group else blocks

    def note(self, sub: int, a: int, b: int) -> None:
        """A footnote (0) or endnote (1): flags (bit 7: characters, not numbers; bits 0-3 how many), the number,
        then (footnotes) the formatter's lines for each page it runs to, then the text."""
        data = self.data
        if b - a < 7:
            return
        flags, number = data[a], struct.unpack_from("<H", data, a + 1)[0]
        label = "*" * max(1, flags & 15) if flags & 0x80 else str(number)
        if sub == 0:
            text_at = a + 4 + 2 * (data[a + 3] + 1) + 9
        else:
            text_at = a + 7
        if text_at > b:
            return
        blocks = self.nested(text_at, b, label)
        rp = {**self.rp, "vert": "superscript"}
        if sub == 0:
            self.notes += 1
            self.doc.footnotes[self.notes] = blocks
            self.items.append(Inline("fn", label, rp, self.notes))
        else:
            if len(self.doc.endnotes) < 10000:
                self.doc.endnotes.append(blocks)
            self.items.append(Inline("t", label, rp))

    # the document area ----------------------------------------------------------------------------------------
    def read(self) -> Document:
        if INITIAL_CODES in self.packets:  # the document's initial codes (a font, attributes), as if at its start
            at, length = self.packets[INITIAL_CODES]
            self.blocks = []
            self.stream(at, at + length)
            self.blocks, self.items, self.pp, self.page_next = self.home, [], {}, False
            self.base_rp = dict(self.rp)
        self.stream(self.start, len(self.data))
        self.finish()
        return self.doc

    def stream(self, i: int, end: int) -> None:
        data = self.data
        unsupported = self.doc.unsupported
        while i < end:
            c = data[i]
            if 0x20 <= c < 0x7F:
                j = i
                while j < end and 0x20 <= data[j] < 0x7F:
                    j += 1
                self.text(data[i:j].decode("latin-1"))
                i = j
                continue
            if c < 0x80:
                self.control(c)
                i += 1
                continue
            if c < 0xC0:
                self.single(c)
                i += 1
                continue
            if c < 0xD0:
                size = FIXED[c]
                if i + size > end or data[i + size - 1] != c:
                    unsupported["Damaged WordPerfect codes skipped"] += 1
                    i += 1
                    continue
                self.fixed(c, i + 1)
                i += size
                continue
            if i + 4 > end:
                break
            sub = data[i + 1]
            size = 4 + struct.unpack_from("<H", data, i + 2)[0]
            if size < 8 or i + size > end or data[i + size - 1] != c or data[i + size - 2] != sub:
                unsupported["Damaged WordPerfect codes skipped"] += 1
                i += 1
                continue
            self.group(c, sub, i + 4, i + size - 4)
            i += size

    def control(self, c: int) -> None:
        if c == HARD_RETURN:
            self.end_paragraph()
        elif c in (SOFT_RETURN, SOFT_PAGE):
            self.soft_return()
        elif c == HARD_PAGE:
            if self.table is None:
                self.end_paragraph()
                self.page_next = True
        elif c == PAGE_NUMBER:
            self.inline("page")

    def single(self, c: int) -> None:
        if c in (RETURN_SOFT_PAGE, DORMANT_RETURN):
            self.end_paragraph()
        elif c == HARD_SPACE:
            self.text("\u00a0")
        elif c in HARD_HYPHENS:
            self.text("-")
        elif c in SOFT_HYPHEN_AT_END:
            self.after_soft_hyphen = True
        elif c == NOTE_NUMBER and self.label:
            self.text(self.label)

    def fixed(self, c: int, a: int) -> None:
        data = self.data
        if c == EXT_CHAR:
            s = char(data[a], data[a + 1])
            if s is None:
                self.doc.unsupported[f"WordPerfect characters not mapped (set {data[a + 1]})"] += 1
                s = "\ufffd"
            self.text(s)
        elif c == TAB:
            kind, flags = data[a] >> 6, data[a]
            if kind == 2:  # left margin release
                return
            if kind == 3 and flags & 0x20 and self.at_line_start():  # centred between the margins
                self.pp = {**self.pp, "jc": "center"}
            elif kind == 1 and flags & 0x28 == 0x28 and self.at_line_start():  # flush right to the margin
                self.pp = {**self.pp, "jc": "right"}
            else:
                self.inline("tab")
        elif c == INDENT:
            self.inline("tab")
        elif c in (ATTR_ON, ATTR_OFF):
            key, value = ATTRS.get(data[a], (None, None))
            if key is None:
                return
            self.rp = dict(self.rp)
            if c == ATTR_ON:
                self.rp[key] = value
            else:
                self.rp.pop(key, None)

    def group(self, c: int, sub: int, a: int, b: int) -> None:
        if c in (TABLE_EOL, TABLE_EOP):
            if sub == CELL and c == TABLE_EOL and b - a >= 4:
                spans = self.data[a + 2]
                self.cell(max(1, spans & 0x3F), bool(spans & 0x80), self.data[a + 3])
            elif sub in (ROW, ROW_PAGE_BREAK):
                self.row()
            elif sub == TABLE_OFF:
                self.table_off()
        elif c == PAGE_FORMAT:
            self.page_format(sub, a, b)
        elif c == FONT and sub == FONT_CHANGE and b - a >= 28:
            # the old font, the wanted font's descriptor, the matched font (its block in the font list), its hash,
            # then in 5.1 the point size (3600ths of an inch); 5.0's font change ends at the hash
            size = struct.unpack_from("<H", self.data, a + 28)[0] / 50.0 if b - a >= 31 else 0.0
            self.set_font(self.data[a + 25], size, struct.unpack_from("<H", self.data, a + 26)[0])
        elif c == DEFINITION and sub == TABLE_DEF:
            self.table_definition(a, b)
        elif c == DEFINITION and sub == NUMBER_DEF:
            self.number_definition(a, b)
        elif c == HEADER_FOOTER and sub <= 3:
            self.header_footer(sub, a, b)
        elif c == NOTE and sub <= 1:
            self.note(sub, a, b)
        elif c == BOX:
            self.doc.unsupported["Graphics boxes and lines"] += 1
        elif c == DISPLAY and sub == PARAGRAPH_NUMBER:
            self.paragraph_number(a, b)
