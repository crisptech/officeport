"""Makes WordPerfect 6+ documents (.wpd) for the tests, from Corel's published file format layouts, independent of
officeport's reader: the 16-byte header, the index area (index header and 14-byte entries) with a document summary
packet, and a document area built from text, single-byte functions, variable-length groups (code, subgroup, size,
data, size, code) and fixed-length functions (closed by their own code)."""

from __future__ import annotations

import struct
from pathlib import Path

SOFT_SPACE, HARD_SPACE, SOFT_HYPHEN, SOFT_HYPHEN_EOL, HARD_HYPHEN = 0x80, 0x81, 0x82, 0x83, 0x84
DORMANT_HARD_RETURN, HARD_RETURN = 0x87, 0xCC
BOLD, ITALIC, UNDERLINE, DOUBLE_UNDERLINE, STRIKEOUT, SUPERSCRIPT, SUBSCRIPT, SMALL_CAPS = 12, 8, 14, 11, 13, 5, 6, 15


def group(code: int, sub: int, data: bytes = b"") -> bytes:
    size = 4 + len(data) + 3
    return bytes([code, sub]) + struct.pack("<H", size) + data + struct.pack("<H", size) + bytes([code])


def fixed(code: int, data: bytes) -> bytes:
    return bytes([code]) + data + bytes([code])


class WpdMake:
    def __init__(self):
        self.body = bytearray()
        self.packets: list[tuple[int, bytes]] = []

    def raw(self, b: bytes) -> WpdMake:
        self.body += b
        return self

    def text(self, s: str) -> WpdMake:
        """ASCII text; a space is written as a soft space, as WordPerfect writes it."""
        for ch in s:
            self.body.append(SOFT_SPACE if ch == " " else ord(ch))
        return self

    def code(self, c: int) -> WpdMake:
        self.body.append(c)
        return self

    def eol(self, sub: int) -> WpdMake:
        """An end-of-line group (0xD0) with the formatter's line data (zeros here)."""
        self.body += group(0xD0, sub, bytes(9))
        return self

    def soft_return(self) -> WpdMake:
        return self.eol(0x01)

    def hard_return(self) -> WpdMake:
        return self.eol(0x04)

    def hard_page(self) -> WpdMake:
        return self.eol(0x09)

    def hard_column(self) -> WpdMake:
        return self.eol(0x07)

    def tab(self, sub: int = 0x11) -> WpdMake:
        self.body += group(0xE0, sub, bytes(3))
        return self

    def on(self, attr: int) -> WpdMake:
        self.body += fixed(0xF2, bytes([attr]))
        return self

    def off(self, attr: int) -> WpdMake:
        self.body += fixed(0xF3, bytes([attr]))
        return self

    def char(self, ch: int, cset: int) -> WpdMake:
        self.body += fixed(0xF0, bytes([ch, cset]))
        return self

    def table(self, rows: list[list[str]], widths: list[float], ids: tuple = ()) -> WpdMake:
        """A table: the definition (on, a column definition per width in points, off), then a row code before each
        row's first cell and a cell code before the others, then table off. ids: prefix packet IDs the column
        definitions name (flag 0x80)."""
        self.body += group(0xD4, 0x2A, b"\x00" + bytes(8))
        for w in widths:
            head = b"\x00" if not ids else b"\x80" + struct.pack("<H", len(ids)) + b"".join(struct.pack("<H", i) for i in ids)
            self.body += group(0xD4, 0x2C, head + struct.pack("<H", 0x11) + b"\x00"
                               + struct.pack("<H", round(w * 1200 / 72)) + bytes(6))
        self.body += group(0xD4, 0x2B, b"\x00")
        for row in rows:
            for k, cell in enumerate(row):
                self.eol(0x0B if k == 0 else 0x0A)
                for n, line in enumerate(cell.split("\n")):
                    if n:
                        self.hard_return()
                    self.text(line)
        return self.eol(0x11)

    def summary(self, *strings: str) -> WpdMake:
        """A document summary packet (type 0x12) holding the strings in UTF-16."""
        self.packets.append((0x12, b"".join(s.encode("utf-16-le") + b"\x00\x00" for s in strings)))
        return self

    def build(self, product: int = 1, kind: int = 10, major: int = 2, minor: int = 1, key: int = 0) -> bytes:
        index_at = 16
        count = len(self.packets)
        data_at = index_at + 14 + 14 * count
        entries = b""
        blobs = b""
        for ptype, blob in self.packets:
            entries += struct.pack("<BBHHII", 0x08, ptype, 1, 0, len(blob), data_at + len(blobs))
            blobs += blob
        doc_at = data_at + len(blobs)
        head = b"\xffWPC" + struct.pack("<IBBBBHH", doc_at, product, kind, major, minor, key, index_at)
        index = struct.pack("<BBH", 0x02, 0x00, count) + bytes(10)
        return head + index + entries + blobs + bytes(self.body)

    def write(self, path: Path, **kw) -> Path:
        path.write_bytes(self.build(**kw))
        return path
