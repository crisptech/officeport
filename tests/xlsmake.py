"""Small Excel 97-2003 (BIFF8) workbooks for the tests, written from [MS-XLS] record by record."""

from __future__ import annotations

import struct

from docmake import cfb


def rec(typ: int, data: bytes = b"") -> bytes:
    return struct.pack("<HH", typ, len(data)) + data


def ustr(text: str, short: bool = False) -> bytes:
    """An XLUnicodeString (u16 count) or, short, a ShortXLUnicodeString (u8 count); stored as 8-bit when it fits."""
    try:
        body, flag = text.encode("latin-1"), 0
    except UnicodeEncodeError:
        body, flag = text.encode("utf-16-le"), 1
    return (bytes([len(text)]) if short else struct.pack("<H", len(text))) + bytes([flag]) + body


def font(name: str = "Arial", size: float = 10.0, bold: bool = False, italic: bool = False, icv: int = 0x7FFF,
         script: int = 0, underline: int = 0) -> bytes:
    return rec(0x0031, struct.pack("<HHHHHBBBB", int(size * 20), 2 if italic else 0, icv, 700 if bold else 400, script,
                                   underline, 0, 0, 0) + ustr(name, short=True))


def xf(ifnt: int = 0, ifmt: int = 0, style: bool = False, fls: int = 0, fore: int = 64, back: int = 65) -> bytes:
    flags = 0x0001 | (0x0004 if style else 0) | (0xFFF0 if style else 0)
    b2 = fls << 26
    b3 = fore | (back << 7)
    return rec(0x00E0, struct.pack("<HHHBBBBIIH", ifnt, ifmt, flags, 0x20, 0, 0, 0, 0, b2, b3))


class XlsMake:
    def __init__(self):
        self.fonts = [font()] * 4  # font 4 is never written by Excel; four entries so a fifth would be index 5
        self.xfs = [xf(style=True)] * 15 + [xf()]  # 15 style formats, then the default cell format (15)
        self.strings: list[str] = []
        self.sst_split: int | None = None  # cut the shared strings into a CONTINUE this many bytes into the SST
        self.split_flag = True  # the cut is inside a string's characters, so the CONTINUE starts with their flag byte
        self.runs: dict[int, list] = {}  # a shared string's formatting runs: (first character, font index)
        self.names: list[bytes] = []
        self.sheets: list[tuple[str, list[bytes]]] = []
        self.encrypted = False
        self.extern = True
        self.more: list[bytes] = []  # further records about the whole workbook
        self.kinds: dict[str, int] = {}  # a sheet's name -> its type, when it is no worksheet

    def s(self, text: str) -> int:
        self.strings.append(text)
        return len(self.strings) - 1

    def add_font(self, data: bytes) -> int:
        """A FONT record more; the index that names it (there is no font 4)."""
        self.fonts.append(data)
        return len(self.fonts) - 1 if len(self.fonts) <= 4 else len(self.fonts)

    def rich_string(self, text: str, runs: list) -> int:
        self.runs[len(self.strings)] = runs
        return self.s(text)

    def _item(self, i: int, text: str) -> bytes:
        item = ustr(text)
        if i not in self.runs:
            return item
        runs = self.runs[i]
        return item[:2] + bytes([item[2] | 8]) + struct.pack("<H", len(runs)) + item[3:] \
            + b"".join(struct.pack("<HH", *r) for r in runs)

    def sheet(self, name: str, records: list[bytes]) -> None:
        self.sheets.append((name, records))

    def print_area(self, sheet: int, r1: int, r2: int, c1: int, c2: int) -> None:
        rgce = struct.pack("<BHHHHH", 0x3B, 0, r1, r2, c1, c2)
        self.names.append(struct.pack("<HBBHHH", 0x20, 0, 1, len(rgce), 0, sheet + 1) + b"\0" * 4 + b"\0\x06" + rgce)

    def bytes(self) -> bytes:
        g = rec(0x0809, struct.pack("<HHHHII", 0x0600, 5, 0, 0, 0, 0))
        if self.encrypted:
            g += rec(0x002F, b"\x01\x00" + b"\0" * 52)
        g += rec(0x0022, b"\0\0")
        g += b"".join(self.fonts) + b"".join(self.xfs)
        bound_at = []
        for name, _r in self.sheets:
            bound_at.append(len(g) + 4)
            g += rec(0x0085, b"\0\0\0\0" + bytes([0, self.kinds.get(name, 0)]) + ustr(name, short=True)[0:1] + ustr(name, short=True)[1:])
        if self.extern:
            g += rec(0x0017, struct.pack("<HHHH", 1, 0, 0, 0))
        for n in self.names:
            g += rec(0x0018, n)
        if self.strings:
            body = struct.pack("<II", len(self.strings), len(self.strings)) + b"".join(self._item(i, t) for i, t in enumerate(self.strings))
            if self.sst_split:
                g += rec(0x00FC, body[:self.sst_split])
                rest = body[self.sst_split:]
                # inside a string's characters the CONTINUE starts with the high-byte flag again
                g += rec(0x003C, (b"\0" if self.split_flag else b"") + rest)
            else:
                g += rec(0x00FC, body)
        g += b"".join(self.more) + rec(0x000A)
        out = bytearray(g)
        for k, (_name, records) in enumerate(self.sheets):
            struct.pack_into("<I", out, bound_at[k], len(out))
            out += rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x10, 0, 0, 0, 0)) + b"".join(records) + rec(0x000A)
        return bytes(out)

    def write(self, path, stream: str = "Workbook") -> None:
        with open(path, "wb") as f:
            f.write(cfb({stream: self.bytes()}))


def label(row: int, col: int, isst: int, ixfe: int = 15) -> bytes:
    return rec(0x00FD, struct.pack("<HHHI", row, col, ixfe, isst))


def number(row: int, col: int, x: float, ixfe: int = 15) -> bytes:
    return rec(0x0203, struct.pack("<HHHd", row, col, ixfe, x))


def colinfo(first: int, last: int, width: int, ixfe: int = 15) -> bytes:
    return rec(0x007D, struct.pack("<HHHHHH", first, last, width, ixfe, 0, 0))


def formula_string(row: int, col: int, text: str, ixfe: int = 15) -> list[bytes]:
    cached = b"\0\0\0\0\0\0\xff\xff"
    return [rec(0x0006, struct.pack("<HHH", row, col, ixfe) + cached + b"\0\0\0\0\0\0" + b"\x03\x00" + b"\x17\x00\x00"),
            rec(0x0207, ustr(text))]
