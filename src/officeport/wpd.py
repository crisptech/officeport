"""Reading a WordPerfect document (WordPerfect 6 and later, .wpd) into the document model, as text.

Written from Corel's published WordPerfect file format layouts. A WordPerfect 6+ file starts with a 16-byte header:
0xFF "WPC", the offset of the document area (32 bits), the product type (1, WordPerfect), the file type (10, a
document), the major and minor version (major 2 for WordPerfect 6 and later; 0 for 5.x), an encryption key (0 when
the file has no password) and the offset of the index area. The index area (the prefix) is a 14-byte index header
(flags, type, entry count) and 14-byte entries (flags, packet type, use count, hidden count, data size, data offset)
naming the packets: fonts, styles, the document summary and so on.

The document area is a stream of bytes: 0x20-0x7F are ASCII text; 0x80-0xCF are single-byte functions (soft and
hard spaces, hyphens, the unformatted hard return 0xCC); 0xD0-0xEF are variable-length functions (code, subgroup,
16-bit size, data, the size again, the code again: end-of-line codes in 0xD0, table definitions in 0xD4, tabs in
0xE0 and so on); 0xF0-0xFF are fixed-length functions closed by their own code (an extended character as
character, character set; attributes on and off as the attribute's number).

Read: paragraphs (hard returns), soft returns as spaces, page and column breaks, tabs, hard spaces and hyphens,
tables as rows of cells (their column widths from the table definition), bold, italic, underline, strikeout,
superscript, subscript and small caps where they are simple on and off codes, extended characters in the ASCII and
Greek character sets, and the letters of the default set (bytes under 32) seen so far. Not read: password-protected files and WordPerfect 4.2 and earlier (refused with the reason),
other character sets (counted), headers, footers and notes, graphics, equations, fonts and sizes, styles.
WordPerfect 5.0 and 5.1 documents (major version 0) are read by wpd5.py.
"""

from __future__ import annotations

import os
import struct
from pathlib import Path

from .errors import OfficeportError
from .model import Cell, Document, Inline, Paragraph, Row, Table

MAX_SIZE = 256 << 20
WPU = 72.0 / 1200.0  # WordPerfect units (1/1200 inch) to points
CELL_MARGINS = {"left": 5.4, "right": 5.4, "top": 0.0, "bottom": 0.0}  # WordPerfect's default 0.075 inch

# WordPerfect 6's bytes 0x01-0x1F are characters of a default set; no table of them was found, so these are the
# ones LibreOffice's text of the tuning files showed (French and German letters)
_DEFAULT_SET = {0x05: "\u00e4", 0x06: "\u00c4", 0x07: "\u00e1", 0x08: "\u00e0", 0x09: "\u00e2", 0x0C: "\u00e7",
                0x0F: "\u00e9", 0x11: "\u00e8", 0x12: "\u00ea", 0x1A: "\u00f6", 0x1B: "\u00d6", 0x1C: "\u00fc", 0x1D: "\u00dc"}

# attributes (the number in an attribute on or off code) the model keeps
ATTRS = {8: ("i", True), 12: ("b", True), 14: ("u", "single"), 11: ("u", "double"), 13: ("strike", True),
         5: ("vert", "superscript"), 6: ("vert", "subscript"), 15: ("smallCaps", True)}

# fixed-length functions whose length is known; others are closed by their own code
FIXED = {0xF0: 4, 0xF1: 5, 0xF2: 3, 0xF3: 3}

# character set 8 (Greek): capital and small letters in alphabet order, two places each, with variant forms after
# beta (positions 4, 5), theta and others left out
_GREEK = {0: "\u0391", 1: "\u03b1", 2: "\u0392", 3: "\u03b2", 6: "\u0393", 7: "\u03b3", 8: "\u0394", 9: "\u03b4",
          10: "\u0395", 11: "\u03b5"}

# Character set 1 (Multinational 1) from 26: accented letters, each capital followed by its small letter, a letter's
# accents in the order acute, circumflex, diaeresis, grave (A adds ring and AE; C cedilla follows). No published
# table was found; the layout was read from LibreOffice's text of WordPerfect 5 files (A and a with diaeresis and
# ring, E and e with acute at 30-31, 34-35, 40-41), and the rest of the block follows it. Characters elsewhere in
# sets 1, 3, 4 and 6 are only the ones those files showed.
_LATIN = "".join(c + c.lower() for c in "\u00c1\u00c2\u00c4\u00c0\u00c5\u00c6\u00c7\u00c9\u00ca\u00cb\u00c8\u00cd"
                 "\u00ce\u00cf\u00cc\u00d1\u00d3\u00d4\u00d6\u00d2\u00da\u00db\u00dc\u00d9")
_SETS = {1: {9: "\u0313", 23: "\u00df", **{26 + k: c for k, c in enumerate(_LATIN)}, 74: "\u0178", 75: "\u00ff"},
         3: {8: "\u2500", 9: "\u2502", 10: "\u250c", 11: "\u2510", 13: "\u2514", 14: "\u251c", 15: "\u252c",
             19: "\u2550", 20: "\u2551", 21: "\u2554", 22: "\u2557", 23: "\u255d", 24: "\u255a", 25: "\u2560",
             30: "\u2552", 33: "\u2558"},
         4: {0: "\u25cf", 2: "\u25a0", 6: "\u00a7", 17: "\u00bd", 18: "\u00bc", 19: "\u00a2", 23: "\u00a9",
             28: "\u2019", 29: "\u2018", 31: "\u201d", 32: "\u201c", 38: "\u25a1"},
         6: {2: "\u2264", 3: "\u2265", 20: "\u00ac", 21: "\u2192", 22: "\u2190", 23: "\u2191", 24: "\u2193",
             36: "\u00b0"},
         8: _GREEK}

# single-byte functions
SOFT_SPACE, HARD_SPACE, SOFT_HYPHEN, SOFT_HYPHEN_EOL, HARD_HYPHEN = 0x80, 0x81, 0x82, 0x83, 0x84
DORMANT_HARD_RETURN, HARD_RETURN = 0x87, 0xCC

# the end-of-line group (0xD0): what each subgroup does
EOL = 0xD0
SOFT_EOL = {0x00, 0x01, 0x02, 0x03}  # soft end of line, of column, of page: a space where the line wrapped
HARD_EOL = {0x04, 0x05, 0x06, 0x14, 0x15, 0x16}  # hard return (and at the end of a column or page; deletable)
HARD_EOC = {0x07, 0x08}  # hard column break
HARD_EOP = {0x09, 0x17}  # hard page break
CELL = 0x0A
ROW = {0x0B, 0x0C, 0x0D, 0x0E, 0x0F, 0x10}  # a new row (at a column or page end, hard or soft)
TABLE_OFF = {0x11, 0x12, 0x13}
FORMAT = 0xD4  # format group: the table definition
TABLE_ON, TABLE_DEF_OFF, TABLE_COLUMN = 0x2A, 0x2B, 0x2C
TAB = 0xE0
EXT_CHAR, ATTR_ON, ATTR_OFF = 0xF0, 0xF2, 0xF3
# groups whose content the reader does not take, by name for the report (subgroups not listed are formatting
# the text does not need)
_NOT_READ = {0xD5: "Headers and footers", 0xD6: "Footnotes and endnotes", 0xDA: "Graphics boxes",
             0xD9: "Styles"}


def _bad(what: str) -> OfficeportError:
    return OfficeportError(f"The WordPerfect document can't be read: {what}")


def header(data: bytes) -> dict:
    """The file header's fields; refuses what is not a WordPerfect 6+ document, with the reason."""
    if len(data) < 16 or data[:4] != b"\xffWPC":
        raise OfficeportError("Not a WordPerfect document (WordPerfect 4.2 and earlier have no header)")
    doc_at, product, kind, major, minor, key, index_at = struct.unpack_from("<IBBBBHH", data, 4)
    if product != 1 or kind != 10:
        raise OfficeportError("Not a WordPerfect document (another WordPerfect Corporation file type)")
    if key:
        raise OfficeportError("Password-protected WordPerfect documents are not read")
    if major not in (0, 2):  # 0: WordPerfect 5.0 and 5.1 (wpd5.py); 2: WordPerfect 6 and later
        raise OfficeportError(f"WordPerfect file version {major}.{minor} is not read")
    if not 16 <= doc_at <= len(data):
        raise _bad("the document area is outside the file")
    return {"doc_at": doc_at, "major": major, "minor": minor, "index_at": index_at}


def packets(data: bytes, index_at: int) -> list[tuple[int, int, int]]:
    """The prefix's index entries as (packet type, offset, size), the ones that lie inside the file."""
    out = []
    if not 16 <= index_at <= len(data) - 14:
        return out
    count = struct.unpack_from("<H", data, index_at + 2)[0]
    at = index_at + 14
    for _ in range(count):
        if at + 14 > len(data):
            break
        _flags, kind, _use, _hidden, size, offset = struct.unpack_from("<BBHHII", data, at)
        at += 14
        if kind and offset + size <= len(data):
            out.append((kind, offset, size))
    return out


def char(ch: int, cset: int) -> str | None:
    """An extended character (its place in a WordPerfect character set) as Unicode, None when not mapped."""
    if cset == 0 and 0x20 <= ch < 0x7F:
        return chr(ch)
    table = _SETS.get(cset)
    return table.get(ch) if table else None


class Reader:
    def __init__(self, data: bytes):
        self.data = data
        self.head = header(data)
        if self.head["major"] != 2:
            raise OfficeportError("Not a WordPerfect 6 or later document (wpd5.Reader reads 5.0 and 5.1)")
        self.doc = Document()
        self.rp: dict = {"sz": 12.0, "szCs": 12.0}
        self.blocks: list = self.doc.blocks  # where finished paragraphs go (the body, or a cell)
        self.items: list = []
        self.table: Table | None = None
        self.grid: list = []
        self.page_next = False
        self.after_soft_hyphen = False

    # paragraphs and text -------------------------------------------------------------------------------------
    def text(self, s: str) -> None:
        self.after_soft_hyphen = False
        if self.items and self.items[-1].kind == "t" and self.items[-1].rp == self.rp:
            self.items[-1].text += s
        else:
            self.items.append(Inline("t", s, dict(self.rp)))

    def end_paragraph(self) -> None:
        items = self.items
        if self.page_next:
            items.insert(0, Inline("br", rp=dict(self.rp), data="page"))
            self.page_next = False
        self.blocks.append(Paragraph({}, items, dict(self.rp)))
        self.items = []

    # tables ---------------------------------------------------------------------------------------------------
    def new_row(self) -> None:
        if self.table is None:
            if self.items:  # text before the table without a return of its own
                self.end_paragraph()
            self.table = Table([], list(self.grid), margins=dict(CELL_MARGINS))
            self.doc.blocks.append(self.table)
        else:
            self.end_cell()
        self.table.rows.append(Row([]))
        self.new_cell()

    def new_cell(self) -> None:
        row = self.table.rows[-1]
        col = len(row.cells)
        width = self.grid[col] if col < len(self.grid) else 72.0
        row.cells.append(Cell([], width))
        self.blocks = row.cells[-1].blocks

    def end_cell(self) -> None:
        if self.items or not self.blocks:
            self.end_paragraph()

    def table_off(self) -> None:
        if self.table is None:
            return
        self.end_cell()
        table = self.table
        width = max(len(r.cells) for r in table.rows) if table.rows else 0
        while len(table.grid) < width:
            table.grid.append(72.0)
        for row in table.rows:  # a short row's last cell spans the rest
            if row.cells and len(row.cells) < width:
                row.cells[-1].span += width - len(row.cells)
            col = 0
            for cell in row.cells:  # each cell as wide as the grid columns it spans
                cell.width = sum(table.grid[col:col + cell.span])
                col += cell.span
        self.table = None
        self.grid = []
        self.blocks = self.doc.blocks

    # the document area ----------------------------------------------------------------------------------------
    def read(self) -> Document:
        data = self.data
        i = self.head["doc_at"]
        n = len(data)
        ascii_run = bytearray()
        unsupported = self.doc.unsupported
        while i < n:
            c = data[i]
            if 0x20 <= c <= 0x7F:
                j = i
                while j < n and 0x20 <= data[j] <= 0x7F:
                    j += 1
                ascii_run[:] = data[i:j]
                self.text(ascii_run.decode("latin-1").replace("\x7f", ""))
                i = j
                continue
            if c < 0x20:
                if c in _DEFAULT_SET:
                    self.text(_DEFAULT_SET[c])
                else:
                    unsupported["WordPerfect characters not mapped (default set)"] += 1
                i += 1
                continue
            if c < 0xD0:
                self.single(c)
                i += 1
                continue
            if c < 0xF0:
                if i + 4 > n:
                    break
                size = struct.unpack_from("<H", data, i + 2)[0]
                if size < 4 or i + size > n:
                    unsupported["Damaged WordPerfect codes skipped"] += 1
                    i += 1
                    continue
                self.group(c, data[i + 1], data[i + 4:i + size])
                i += size
                continue
            size = FIXED.get(c)
            if size is None:
                close = data.find(bytes([c]), i + 1, i + 64)
                size = close - i + 1 if close > 0 else 1
                unsupported["WordPerfect codes not read"] += 1
            elif i + size > n or data[i + size - 1] != c:
                unsupported["Damaged WordPerfect codes skipped"] += 1
                i += 1
                continue
            self.fixed(c, data[i + 1:i + size - 1])
            i += size
        if self.table is not None:
            self.table_off()
        if self.items or not self.doc.blocks:
            self.end_paragraph()
        return self.doc

    def single(self, c: int) -> None:
        if c == SOFT_SPACE:
            self.text(" ")
        elif c == HARD_SPACE:
            self.text("\u00a0")
        elif c == HARD_HYPHEN:
            self.text("-")
        elif c in (SOFT_HYPHEN, SOFT_HYPHEN_EOL):
            self.after_soft_hyphen = c == SOFT_HYPHEN_EOL
        elif c in (HARD_RETURN, DORMANT_HARD_RETURN):
            self.end_paragraph()
        else:
            self.doc.unsupported["WordPerfect codes not read"] += 1

    def group(self, c: int, sub: int, body: bytes) -> None:
        if c == EOL:
            if sub in SOFT_EOL:
                if not self.after_soft_hyphen:
                    self.text(" ")
                self.after_soft_hyphen = False
            elif sub in HARD_EOL:
                self.end_paragraph()
            elif sub in HARD_EOC:
                self.items.append(Inline("br", rp=dict(self.rp), data="column"))
                self.end_paragraph()
            elif sub in HARD_EOP:
                self.end_paragraph()
                self.page_next = True
            elif sub == CELL:
                if self.table is None:
                    self.new_row()
                else:
                    self.end_cell()
                    self.new_cell()
            elif sub in ROW:
                self.new_row()
            elif sub in TABLE_OFF:
                self.table_off()
        elif c == FORMAT:
            if sub == TABLE_ON:
                self.grid = []
            elif sub == TABLE_COLUMN:
                self.grid.append(self.column_width(body))
        elif c == TAB:
            self.after_soft_hyphen = False
            self.items.append(Inline("tab", rp=dict(self.rp)))
        elif c in _NOT_READ:
            self.doc.unsupported[_NOT_READ[c]] += 1

    @staticmethod
    def column_width(body: bytes) -> float:
        """A table column's width: after the group's flags (and the prefix packet IDs it names, when flag 0x80 says
        there are some), the size of its non-deletable data, a byte of column flags and the width in WordPerfect
        units."""
        at = 1
        if body and body[0] & 0x80:
            at = 3 + 2 * struct.unpack_from("<H", body, 1)[0] if len(body) >= 3 else len(body)
        if len(body) < at + 5:
            return 72.0
        width = struct.unpack_from("<H", body, at + 3)[0] * WPU
        return width if 1.0 <= width <= 2000.0 else 72.0

    def fixed(self, c: int, body: bytes) -> None:
        if c == EXT_CHAR:
            s = char(body[0], body[1])
            if s is None:
                self.doc.unsupported[f"WordPerfect characters not mapped (set {body[1]})"] += 1
                s = "\ufffd"
            self.text(s)
        elif c in (ATTR_ON, ATTR_OFF):
            key, value = ATTRS.get(body[0], (None, None))
            if key is None:
                return
            self.rp = dict(self.rp)
            if c == ATTR_ON:
                self.rp[key] = value
            else:
                self.rp.pop(key, None)


def read(path: str | Path) -> Document:
    try:
        data = Path(path).read_bytes() if os.path.getsize(path) <= MAX_SIZE else None
    except OSError as e:
        raise OfficeportError(f"The WordPerfect document can't be opened ({type(e).__name__})") from None
    if data is None:
        raise OfficeportError("The WordPerfect document is too large")
    try:
        head = header(data)
        if head["major"] == 0:
            from .wpd5 import Reader as Reader5
            doc = Reader5(data, head["doc_at"]).read()
        else:
            doc = Reader(data).read()
        doc.font_table = {}
        return doc
    except OfficeportError:
        raise
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, UnicodeError) as e:
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The WordPerfect document can't be read ({type(e).__name__})") from None
