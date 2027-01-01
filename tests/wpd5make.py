"""Makes WordPerfect 5.0 and 5.1 documents for the tests, from WordPerfect Corporation's WordPerfect 5.1 Developer's
Toolkit, independent of officeport's reader: the 16-byte header, an index block (type 0xFFFB, entry count, block
size, next block) with 10-byte entries (packet type, length, offset) naming the prefix packets, and a document area
of text, control characters, single-byte functions, fixed-length functions (the code at both ends) and
variable-length functions (code, subfunction, length, data, length, subfunction, code; the length counts the bytes
after the first length word)."""

from __future__ import annotations

import struct
from pathlib import Path

HARD_RETURN, SOFT_PAGE, HARD_PAGE, SOFT_RETURN, PAGE_NUMBER = 0x0A, 0x0B, 0x0C, 0x0D, 0x02
RETURN_SOFT_PAGE, NOTE_NUMBER, DELETABLE_RETURN, DORMANT_RETURN = 0x8C, 0x8D, 0x90, 0x99
HARD_SPACE, HARD_HYPHEN, HARD_HYPHEN_EOL, SOFT_HYPHEN, SOFT_HYPHEN_EOL = 0xA0, 0xA9, 0xAA, 0xAC, 0xAD
END_CENTER = 0x83
BOLD, ITALIC, UNDERLINE, DOUBLE_UNDERLINE, STRIKEOUT, SUPERSCRIPT, SUBSCRIPT, SMALL_CAPS, LARGE = (
    12, 8, 14, 11, 13, 5, 6, 15, 2)
FIXED = {0xC0: 4, 0xC1: 9, 0xC2: 11, 0xC3: 3, 0xC4: 3, 0xC5: 5, 0xC6: 6, 0xC7: 7}


def fixed(code: int, data: bytes) -> bytes:
    out = bytes([code]) + data + bytes([code])
    assert len(out) == FIXED[code], (code, len(out))
    return out


def var(code: int, sub: int, data: bytes = b"") -> bytes:
    length = len(data) + 4
    return bytes([code, sub]) + struct.pack("<H", length) + data + struct.pack("<H", length) + bytes([sub, code])


def wpu(points: float) -> int:
    return round(points * 1200 / 72)


class Wpd5Make:
    def __init__(self):
        self.body = bytearray()
        self.packets: list[tuple[int, bytes]] = []
        self.fonts: list[tuple[str, float]] = []

    # the document area --------------------------------------------------------------------------------------------
    def raw(self, b: bytes) -> Wpd5Make:
        self.body += b
        return self

    def text(self, s: str) -> Wpd5Make:
        self.body += s.encode("ascii")
        return self

    def code(self, c: int) -> Wpd5Make:
        self.body.append(c)
        return self

    def char(self, ch: int, cset: int) -> Wpd5Make:
        return self.raw(fixed(0xC0, bytes([ch, cset])))

    def on(self, attr: int) -> Wpd5Make:
        return self.raw(fixed(0xC3, bytes([attr])))

    def off(self, attr: int) -> Wpd5Make:
        return self.raw(fixed(0xC4, bytes([attr])))

    def tab(self, flags: int = 0, at: float = 0.0) -> Wpd5Make:
        """Center/align/tab/left margin release (0xC1): flags (bits 6-7 the kind: 0 tab, 1 align, 2 margin release,
        3 center; bit 3 right or centred; bit 5 between the margins or to the right margin), the start of the text,
        the position, the screen column."""
        return self.raw(fixed(0xC1, bytes([flags]) + struct.pack("<HHH", wpu(at), wpu(at), 0)))

    def center(self) -> Wpd5Make:
        return self.tab(0xE0)

    def flush_right(self) -> Wpd5Make:
        return self.tab(0x68)

    def indent(self) -> Wpd5Make:
        return self.raw(fixed(0xC2, b"\x00" + bytes(8)))

    def font(self, matched: int, size: float, hashed: int = 0, wp50: bool = False) -> Wpd5Make:
        """A font change (0xD1, 1): the old font, the wanted font's 24-byte descriptor, the matched font, its hash,
        then (5.1 only; 5.0's ends at the hash) the point size in 3600ths of an inch and the typeface flags."""
        data = b"\x00" + bytes(24) + bytes([matched]) + struct.pack("<H", hashed)
        if not wp50:
            data += struct.pack("<H", round(size * 50)) + b"\x00"
        return self.raw(var(0xD1, 0x01, data))

    def number_definition(self, levels: bytes, starts: tuple = (0,) * 8, attach: int = 0,
                          wp50: bool = False) -> Wpd5Make:
        """A paragraph number definition (0xD2, 2): the old 8 levels (3 bytes each) and level numbers (8 shorts),
        the new ones; 5.1 adds the old and new attach flags, outline flags and style names, and the old level
        numbers again (length 140; 5.0's is 84)."""
        assert len(levels) == 24
        data = bytes(24) + bytes(16) + levels + struct.pack("<8H", *starts)
        if not wp50:
            data += bytes(20) + bytes([attach, 0]) + bytes(18) + bytes(16)
        assert len(data) + 4 == (84 if wp50 else 140)
        return self.raw(var(0xD2, 0x02, data))

    def number(self, level: int = 0, fixed: bool = True, stored: bytes = b"1") -> Wpd5Make:
        """A paragraph number (0xD8, 1): the level (bit 7: fixed), the old 8 level numbers, the formatter's text."""
        return self.raw(var(0xD8, 0x01, bytes([level | (0x80 if fixed else 0)]) + bytes(16) + stored))

    def margins(self, left: float, right: float) -> Wpd5Make:
        return self.raw(var(0xD0, 0x01, struct.pack("<HHHH", 0, 0, wpu(left), wpu(right))))

    def top_bottom(self, top: float, bottom: float) -> Wpd5Make:
        return self.raw(var(0xD0, 0x05, struct.pack("<HHHH", 0, 0, wpu(top), wpu(bottom))))

    def justify(self, mode: int) -> Wpd5Make:
        return self.raw(var(0xD0, 0x06, bytes([0, mode])))

    def spacing(self, lines: float) -> Wpd5Make:
        new = (int(lines) << 8) + round((lines - int(lines)) * 256)
        return self.raw(var(0xD0, 0x02, struct.pack("<HH", 0, new)))

    def tab_set(self, stops: list[tuple[float, int]]) -> Wpd5Make:
        """A tab set (0xD0, 4; WordPerfect 5.1): 40 old positions and 20 bytes of old types, 40 new positions (from
        the paper's left edge, 0xFFFF unused) and their types a nibble each (the first in the high nibble), the old
        and new left margin for relative tabs."""
        positions = [wpu(p) for p, _ in stops] + [0xFFFF] * (40 - len(stops))
        kinds = [k for _, k in stops] + [0] * (40 - len(stops))
        types = bytes((kinds[2 * k] << 4) | kinds[2 * k + 1] for k in range(20))
        return self.raw(var(0xD0, 0x04, bytes(80) + bytes(20) + struct.pack("<40H", *positions) + types
                            + struct.pack("<HH", 0xFFFF, 0xFFFF)))

    def table(self, rows: list[list], widths: list[float]) -> Wpd5Make:
        """A table: the definition (0xD2, 11; no old columns, then the new values: flags, shading, the column
        count, 20 more bytes, the widths, the attributes, the alignments), a row code (0xDC, 1) before each row, a
        cell code (0xDC, 0) before each cell, table off (0xDC, 2). A cell is text, or (text, columns across, rows
        down, continued from the row above)."""
        n = len(widths)
        new = (b"\x00\x00" + struct.pack("<H", n) + bytes(20) + b"".join(struct.pack("<H", wpu(w)) for w in widths)
               + bytes(2 * n) + bytes(n))
        self.raw(var(0xD2, 0x0B, b"\x00\x00" + struct.pack("<H", 0) + bytes(20) + new + bytes(2)))
        for row in rows:
            self.raw(var(0xDC, 0x01, bytes(10)))
            for k, cell in enumerate(row):
                text, across, down, cont = (cell, 1, 1, False) if isinstance(cell, str) else cell
                self.raw(var(0xDC, 0x00, bytes([0, k, across | (0x80 if cont else 0), down]) + bytes(7)))
                self.text(text)
        return self.raw(var(0xDC, 0x02, bytes(13)))

    def header(self, sub: int, occurs: int, body: Wpd5Make) -> Wpd5Make:
        """Header A (0), header B (1), footer A (2) or B (3): old flags and lines, new occurrence, lines, positions,
        the boxes inside, a hash (letters here, as a real hash can be: read as text, they would show), then the
        text."""
        return self.raw(var(0xD5, sub, bytes(7) + bytes([occurs]) + bytes(8) + b"Zq" + bytes(body.body)))

    def footnote(self, number: int, body: Wpd5Make) -> Wpd5Make:
        """A footnote (0xD6, 0): flags, the number, the extra pages (0: one page), a line count per page, the lines
        on the page, the note lines, the note pages, the boxes inside, a hash (letters, as in header()), then the
        text."""
        return self.raw(var(0xD6, 0x00, b"\x00" + struct.pack("<H", number) + b"\x00" + bytes(2) + bytes(7) + b"Zq"
                            + bytes(body.body)))

    def endnote(self, number: int, body: Wpd5Make) -> Wpd5Make:
        return self.raw(var(0xD6, 0x01, b"\x00" + struct.pack("<H", number) + bytes(4) + bytes(body.body)))

    # the prefix ---------------------------------------------------------------------------------------------------
    def font_list(self, *fonts: tuple, wp50: bool = False) -> Wpd5Make:
        """(name, point size[, hash]) each. 5.1: packet 15 (86-byte font blocks: the name's offset in packet 7 at
        18, the hash of the descriptor at 21, the descriptor at 23 with the point size at its offset 24). 5.0:
        packet 2 (86-byte blocks: the name's offset at 18, the printer's point size at 22, the hash at 24). Then
        packet 7 (the names, each ended by a zero byte)."""
        pool, blocks = b"", b""
        for name, size, *rest in fonts:
            block = bytearray(86)
            block[18:20] = struct.pack("<H", len(pool))
            size_at, hash_at = (22, 24) if wp50 else (23 + 24, 21)
            block[size_at:size_at + 2] = struct.pack("<H", round(size * 50))
            block[hash_at:hash_at + 2] = struct.pack("<H", rest[0] if rest else 0)
            blocks += bytes(block)
            pool += name.encode("latin-1") + b"\0"
        self.packets += [(7, pool), (2 if wp50 else 15, blocks)]
        return self

    def initial_codes(self, codes: Wpd5Make) -> Wpd5Make:
        self.packets.append((3, bytes(codes.body)))
        return self

    def build(self, major: int = 0, minor: int = 1, key: int = 0, index: bool = True) -> bytes:
        entries, blobs = b"", b""
        start = 16 + (10 + 10 * len(self.packets) if index else 0)
        for ptype, blob in self.packets:
            entries += struct.pack("<HII", ptype, len(blob), start + len(blobs))
            blobs += blob
        prefix = (struct.pack("<HHHI", 0xFFFB, len(self.packets), 10 * len(self.packets), 0) + entries
                  if index else b"")
        doc_at = 16 + len(prefix) + len(blobs)
        head = b"\xffWPC" + struct.pack("<IBBBBHH", doc_at, 1, 10, major, minor, key, 0)
        return head + prefix + blobs + bytes(self.body)

    def write(self, path: Path, **kw) -> Path:
        path.write_bytes(self.build(**kw))
        return path
