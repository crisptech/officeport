"""A minimal Hangul document writer for tests, made from Hancom's HWP 5.0 and OWPML documents: an HWP 5 compound file
(FileHeader, DocInfo, BodyText/Section0, BinData; records with a 32-bit header, streams raw-deflated) and an HWPX zip
(header.xml, section0.xml). Nothing of officeport's reader is used here.

    h = HwpMake()
    cs = h.char_shape(size=12, bold=True)
    h.para([("t", "Hello", cs)], segs=[(0, 0, 1200, 1020, 720)])
    h.write(path)
"""

from __future__ import annotations

import itertools
import struct
import zipfile
import zlib
from pathlib import Path

FREE, END, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def cfb(storages: dict[str, dict[str, bytes]]) -> bytes:
    """A version 3 compound file; `storages` maps a storage name ("" for the root) to its streams."""
    sectors: list[bytes] = []
    chains: list[int] = []
    entries: list[tuple] = []  # (name, kind, child, data start, size), the root first

    def put(data: bytes) -> int:
        data = data + b"\0" * max(0, 4096 - len(data))
        start = len(sectors)
        n = -(-len(data) // 512)
        for k in range(n):
            sectors.append(data[k * 512:(k + 1) * 512].ljust(512, b"\0"))
            chains.append(len(sectors) if k < n - 1 else END)
        return start

    root_children = []
    entries.append(["Root Entry", 5, FREE, END, 0, []])
    for storage, streams in storages.items():
        ids = []
        for name, data in streams.items():
            entries.append([name, 2, FREE, put(data), max(len(data), 4096), []])
            ids.append(len(entries) - 1)
        if storage:
            entries.append([storage, 1, FREE, 0, 0, ids])
            root_children.append(len(entries) - 1)
        else:
            root_children += ids
    entries[0][5] = root_children
    # each storage's children as a chain of right siblings
    right = {}
    child = {}
    for k, e in enumerate(entries):
        kids = e[5]
        if kids:
            child[k] = kids[0]
            for a, b in itertools.pairwise(kids):
                right[a] = b
    raw = b""
    for k, (name, kind, _c, start, size, _kids) in enumerate(entries):
        nm = name.encode("utf-16-le") + b"\0\0"
        raw += (nm.ljust(64, b"\0") + struct.pack("<HBB", len(nm), kind, 1)
                + struct.pack("<III", FREE, right.get(k, FREE), child.get(k, FREE)) + b"\0" * 36
                + struct.pack("<IQ", start if kind != 1 else 0, size))
    raw = raw.ljust(-(-len(raw) // 512) * 512, b"\0")
    dir_start = len(sectors)
    for k in range(len(raw) // 512):
        sectors.append(raw[k * 512:(k + 1) * 512])
        chains.append(len(sectors) if k < len(raw) // 512 - 1 else END)
    n_fat = 1
    while len(sectors) + n_fat > n_fat * 128:
        n_fat += 1
    fat_start = len(sectors)
    chains += [FATSECT] * n_fat
    chains += [FREE] * (n_fat * 128 - len(chains))
    fat = struct.pack(f"<{len(chains)}I", *chains)
    for k in range(n_fat):
        sectors.append(fat[k * 512:(k + 1) * 512])
    difat = [fat_start + k for k in range(n_fat)] + [FREE] * (109 - n_fat)
    header = (bytes.fromhex("d0cf11e0a1b11ae1") + b"\0" * 16 + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
              + struct.pack("<IIIIIIIII", 0, n_fat, dir_start, 0, 4096, END, 0, END, 0) + struct.pack("<109I", *difat))
    return header + b"".join(sectors)


def rec(tag: int, level: int, data: bytes) -> bytes:
    if len(data) >= 0xFFF:
        return struct.pack("<II", tag | (level << 10) | (0xFFF << 20), len(data)) + data
    return struct.pack("<I", tag | (level << 10) | (len(data) << 20)) + data


def wstr(s: str) -> bytes:
    return struct.pack("<H", len(s)) + s.encode("utf-16-le")


def ctrl_id(s: str) -> bytes:
    return s.encode("latin-1")[::-1]


def colorref(rgb: str) -> int:
    r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
    return r | (g << 8) | (b << 16)


class HwpMake:
    def __init__(self, compressed: bool = True, flags: int = 0, version: int = 0x05010100):
        self.compressed, self.flags, self.version = compressed, flags | (1 if compressed else 0), version
        self.faces = {"hangul": ["함초롬바탕"], "latin": ["Arial"]}
        self.css: list[bytes] = []
        self.pss: list[bytes] = []
        self.fills: list[bytes] = [self._fill(None, None)]
        self.tabs: list[bytes] = [struct.pack("<Ii", 0, 0)]
        self.nums: list[bytes] = []
        self.buls: list[bytes] = []
        self.bins: list[tuple[str, bytes]] = []
        self.body: list[bytes] = []
        self.section(59528, 84188, 8504, 8504, 5668, 4252, 4252, 4252)
        self.char_shape()
        self.para_shape()

    # DocInfo -------------------------------------------------------------------------------------------------

    def char_shape(self, size=10.0, bold=False, italic=False, underline=False, sup=False, color="000000", hangul=0,
                   latin=0, rel=100, ratio=100, spacing=0) -> int:
        attr = (1 if italic else 0) | (2 if bold else 0) | (4 if underline else 0) | (1 << 15 if sup else 0)
        faces = (hangul, latin, 0, 0, 0, 0, 0)
        d = (struct.pack("<7H", *faces) + bytes([ratio] * 7) + struct.pack("<7b", *[spacing] * 7) + bytes([rel] * 7)
             + struct.pack("<7b", *[0] * 7) + struct.pack("<iI", int(size * 100), attr) + b"\x0a\x0a"
             + struct.pack("<IIII", colorref(color), 0, 0xFFFFFFFF, 0xB2B2B2) + struct.pack("<HI", 1, 0))
        self.css.append(d)
        return len(self.css) - 1

    def para_shape(self, align=0, left=0, right=0, indent=0, prev=0, next=0, line_kind=0, line=160, head=0,
                   numbering=0, level=0, fill=1, tabs=0, page_before=False, wide=False) -> int:
        """Lengths in HWPUNIT (1/7200 inch) as a person sets them; written doubled, as Hangul writes them. wide: the
        paragraph border drawn across the column, its margins left out (attribute 1 bit 28)."""
        a1 = (align << 2) | (head << 23) | (level << 25) | ((1 << 19) if page_before else 0) | ((1 << 28) if wide else 0)
        d = (struct.pack("<Iiiiiii", a1, 2 * left, 2 * right, 2 * indent, 2 * prev, 2 * next, line)
             + struct.pack("<HHH", tabs, numbering, fill) + struct.pack("<4h", 0, 0, 0, 0)
             + struct.pack("<III", 0, line_kind, line if line_kind == 0 else 2 * line) + b"\0" * 4)
        self.pss.append(d)
        return len(self.pss) - 1

    @staticmethod
    def _fill(borders, fill) -> bytes:
        d = struct.pack("<H", 0)
        for kind, width, color in (borders or [(0, 0, "000000")] * 4):
            d += struct.pack("<BBI", kind, width, colorref(color))
        d += struct.pack("<BBI", 0, 0, 0)
        if fill:
            d += struct.pack("<IIIi", 1, colorref(fill), 0, -1)
        else:
            d += struct.pack("<I", 0)
        return d + b"\0" * 4

    def border_fill(self, borders=None, fill=None) -> int:
        """borders: [(line kind, width index, RRGGBB)] for left, right, top, bottom. Ids count from 1."""
        self.fills.append(self._fill(borders, fill))
        return len(self.fills)

    def tab_def(self, stops) -> int:
        d = struct.pack("<Ii", 0, len(stops))
        for pos, kind in stops:
            d += struct.pack("<IBBH", pos, kind, 0, 0)
        self.tabs.append(d)
        return len(self.tabs) - 1

    def numbering(self, levels: list[tuple[str, int]], start: int = 1) -> int:
        d = b""
        for text, fmt in (levels + [("", 0)] * 7)[:7]:
            d += struct.pack("<IHHI", fmt << 5, 0, 0, 0xFFFFFFFF) + wstr(text)
        d += struct.pack("<H", start) + struct.pack("<7I", *[start] * 7)
        self.nums.append(d)
        return len(self.nums)

    def bullet(self, char: str) -> int:
        self.buls.append(struct.pack("<IHHI", 0, 0, 0, 0xFFFFFFFF) + struct.pack("<H", ord(char)) + b"\0" * 8)
        return len(self.buls)

    def picture(self, ext: str, data: bytes) -> int:
        self.bins.append((ext, data))
        return len(self.bins)

    # body ----------------------------------------------------------------------------------------------------

    def section(self, w, h, left, right, top, bottom, header, footer, landscape=False, columns=1):
        self._section = (w, h, left, right, top, bottom, header, footer, landscape, columns)
        self._masters: list = []
        self._hide_master = False

    def master(self, paras, hide_first: bool = False) -> None:
        """A master page of the section (both pages', then odd and even pages' when given more): its paragraphs,
        whose drawing objects are drawn behind each page. hide_first: none on the section's first page (bit 2)."""
        self._masters.append(paras)
        self._hide_master = self._hide_master or hide_first

    def _sec_ctrl(self, level) -> bytes:
        w, h, left, right, top, bottom, header, footer, landscape, columns = self._section
        attr = 4 if self._hide_master else 0
        out = rec(0x47, level, ctrl_id("secd") + struct.pack("<IhhhI", attr, 1134, 0, 0, 8000) + b"\0" * 20)
        out += rec(0x49, level + 1, struct.pack("<9II", w, h, left, right, top, bottom, header, footer, 0,
                                                1 if landscape else 0))
        for paras in self._masters:
            # list header (paragraph count, attributes), the master's text width and height, two reference bytes
            out += rec(0x48, level + 1, struct.pack("<iIIIBB", len(paras), 0, w - left - right, h - top - bottom, 0, 0)
                       + b"\0" * 16)
            for k, (parts, segs) in enumerate(paras):
                out += self.para_records(parts, level + 1, segs=segs, last=k == len(paras) - 1)
        out += rec(0x47, level, ctrl_id("cold") + struct.pack("<Hh", (columns << 2) | 0x1000, 1134) + b"\0" * 8)
        return out

    def para_records(self, parts, level=0, shape=0, segs=None, brk=0, last=False, ctrls=None, first=False) -> bytes:
        """parts: ("t", text, cs), ("tab", cs), ("br", cs), ("ctl", record bytes builder, cs) where the builder takes
        the level and returns the CTRL_HEADER records. segs: (start, vpos, height, baseline, spacing)."""
        units: list[int] = []
        runs: list[tuple[int, int]] = []
        ctrl_recs = b""
        if first:
            units += [2] + [0] * 6 + [2] + [2] + [0] * 6 + [2]
            ctrl_recs += self._sec_ctrl(level + 1)
            # line starts are given in the paragraph's own text: past the two section controls here
            segs = [(st + 16 if st else st, *rest) for st, *rest in (segs or [])] or None
        for part in parts:
            kind, cs = part[0], part[-1]
            if not runs or runs[-1][1] != cs:
                runs.append((len(units), cs))
            if kind == "t":
                units += list(struct.unpack(f"<{len(part[1].encode('utf-16-le')) // 2}H", part[1].encode("utf-16-le")))
            elif kind == "tab":
                units += [9] + [0] * 6 + [9]
            elif kind == "br":
                units += [10]
            elif kind == "ctl":
                code = part[2] if len(part) > 3 else 11
                units += [code] + [0] * 6 + [code]
                ctrl_recs += part[1](level + 1)
        units.append(13)
        if not runs:
            runs.append((0, 0))
        n = len(units) | (0x80000000 if last else 0)
        out = rec(0x42, level, struct.pack("<IIHBBHHHIH", n, 0, shape, 0, brk, len(runs), 0, len(segs or []), 0, 0))
        out += rec(0x43, level + 1, struct.pack(f"<{len(units)}H", *units))
        out += rec(0x44, level + 1, b"".join(struct.pack("<II", a, b) for a, b in runs))
        if segs:
            out += rec(0x45, level + 1, b"".join(struct.pack("<IiiiiiiiI", s, v, hgt, hgt, base, sp, 0, 40000, 0x60000)
                                                 for s, v, hgt, base, sp in segs))
        return out + ctrl_recs

    def para(self, parts, shape=0, segs=None, brk=0):
        self.body.append(("p", parts, shape, segs, brk))

    # controls: each returns a builder of CTRL_HEADER records at a level

    @staticmethod
    def common(attr: int, width: int, height: int, v_off: int = 0, h_off: int = 0) -> bytes:
        return struct.pack("<IiiIIi4HIi", attr, v_off, h_off, width, height, 0, 0, 0, 0, 0, 0, 0) + wstr("")

    def table(self, cells, rows, cols, inline=False, fill=1, inner=(510, 510, 141, 141), height=2000):
        """cells: (row, col, rowspan, colspan, width, height, paragraphs, margins or None, border fill)."""
        def build(level):
            attr = (1 if inline else 0) | (2 << 3) | (3 << 8) | (1 << 21)
            width = sum(c[4] for c in cells if c[0] == 0)
            out = rec(0x47, level, ctrl_id("tbl ") + self.common(attr, width, height))
            per_row = [sum(1 for c in cells if c[0] == r) for r in range(rows)]
            out += rec(0x4D, level + 1, struct.pack("<IHHh4H", 4, rows, cols, 0, *inner)
                       + struct.pack(f"<{rows}H", *per_row) + struct.pack("<HH", fill, 0))
            for r, c, rs, cs_, w, h, paras, margins, bf in cells:
                m = margins or (0xFFFF,) * 4
                out += rec(0x48, level + 1, struct.pack("<iI", len(paras), 0) + struct.pack("<HHHHII4HH", c, r, cs_, rs,
                                                                                         w, h, *m, bf) + b"\0" * 13)
                for k, (parts, segs) in enumerate(paras):
                    out += self.para_records(parts, level + 1, segs=segs, last=k == len(paras) - 1)
            return out
        return build

    def head_foot(self, kind: str, paras, which=0):
        def build(level):
            out = rec(0x47, level, ctrl_id(kind) + struct.pack("<I", which))
            out += rec(0x48, level + 1, struct.pack("<iI", len(paras), 0) + struct.pack("<II", 40000, 4000) + b"\0" * 4)
            for k, (parts, segs) in enumerate(paras):
                out += self.para_records(parts, level + 1, segs=segs, last=k == len(paras) - 1)
            return out
        return build

    def footnote(self, paras):
        def build(level):
            out = rec(0x47, level, ctrl_id("fn  ") + struct.pack("<I", 1) + b"\0" * 8)
            out += rec(0x48, level + 1, struct.pack("<iI", len(paras), 0) + b"\0" * 8)
            for k, (parts, segs) in enumerate(paras):
                out += self.para_records(parts, level + 1, segs=segs, last=k == len(paras) - 1)
            return out
        return build

    @staticmethod
    def autonum(kind: int = 0):
        return lambda level: rec(0x47, level, ctrl_id("atno") + struct.pack("<IH", kind, 1) + b"\0" * 6)

    @staticmethod
    def page_number(pos: int = 5, dash: str = "-"):
        return lambda level: rec(0x47, level, ctrl_id("pgnp") + struct.pack("<IHHHH", pos << 8, 0, 0, 0, ord(dash)))

    def pic(self, bin_id: int, width: int, height: int, inline=True):
        def build(level):
            attr = (1 if inline else 0) | (2 << 3) | (3 << 8)
            out = rec(0x47, level, ctrl_id("gso ") + self.common(attr, width, height))
            comp = ctrl_id("$pic") * 2 + b"\0" * 40
            out += rec(0x4C, level + 1, comp)
            out += rec(0x55, level + 2, b"\0" * 71 + struct.pack("<H", bin_id) + b"\0" * 8)
            return out
        return build

    @staticmethod
    def component(sub: str, top: bool, x: int, y: int, w: int, h: int, line=None, fill=None, flip=0, rot=0,
                  children: int = 0) -> bytes:
        """A shape component record's data: the control id (twice for a drawing's top component), its place in its
        group, original and current size, flips, rotation, one scale and rotation step (matrices left zero), then
        for a drawn part its line (RRGGBB, width in HWPUNIT, line kind; None: kind 0) and its fill (RRGGBB, plain)."""
        d = ctrl_id(sub) * (2 if top else 1) + struct.pack("<iiHHIIiiI", x, y, 0, 1, w or 1, h or 1, w, h, flip)
        d += struct.pack("<hiiH", rot, w // 2, h // 2, 1) + b"\0" * (48 + 96)
        if sub == "$con":
            return d + struct.pack("<H", children) + ctrl_id("$rec") * children
        color, thick, kind = line if line else ("000000", 0, 0)
        d += struct.pack("<IiIB", colorref(color), thick, kind, 0)
        d += struct.pack("<IIIi", 1, colorref(fill), 0, -1) if fill else struct.pack("<I", 0)
        return d + b"\0" * 8

    def drawn_part(self, level: int, sub: str, top: bool, x: int, y: int, w: int, h: int, line=None, fill=None,
                   ends=(0, 0, 1, 1), ratio=0, flip=0, rot=0) -> bytes:
        out = rec(0x4C, level, self.component(sub, top, x, y, w, h, line, fill, flip, rot))
        if sub == "$lin":  # its two ends in its own (original) size, and an attribute
            ox, oy = w or 1, h or 1
            out += rec(0x4E, level + 1, struct.pack("<4iI", int(ends[0] * ox), int(ends[1] * oy), int(ends[2] * ox),
                                                    int(ends[3] * oy), 0))
        elif sub == "$rec":  # corner curvature (percent), then its four corners
            out += rec(0x4F, level + 1, bytes([ratio]) + struct.pack("<8i", 0, 0, w, 0, w, h, 0, h))
        elif sub == "$ell":  # attribute, centre, the ends of its two axes, arc start and end
            out += rec(0x50, level + 1, struct.pack("<I10i", 0, w // 2, h // 2, w, h // 2, w // 2, h, 0, 0, 0, 0))
        return out

    def drawing(self, sub: str, width: int, height: int, h_off: int = 0, v_off: int = 0, line=("000000", 33, 1),
                fill=None, ends=(0, 0, 1, 1), ratio=0, flip=0, rot=0, parts=None, behind=False, para=False):
        """A drawn line ($lin), rectangle ($rec) or ellipse ($ell) against the paper (para: against its paragraph
        and column); or a group ($con) whose parts are (sub, x, y, width, height, line, fill) in the group's own
        size (width, height)."""
        def build(level):
            attr = ((2 << 3) | (2 << 8) if para else 0) | ((2 if behind else 3) << 21)
            out = rec(0x47, level, ctrl_id("gso ") + self.common(attr, width, height, v_off, h_off))
            if sub == "$con":
                out += rec(0x4C, level + 1, self.component("$con", True, 0, 0, width, height, children=len(parts)))
                for psub, x, y, w, h, pline, pfill in parts:
                    out += self.drawn_part(level + 2, psub, False, x, y, w, h, pline, pfill)
            else:
                out += self.drawn_part(level + 1, sub, True, 0, 0, width, height, line, fill, ends, ratio, flip, rot)
            return out
        return build

    def text_box(self, paras, width: int, height: int, h_off: int = 0, v_off: int = 0, line=None):
        def build(level):
            attr = (0 << 3) | (0 << 8) | (3 << 21)  # against the paper, in front of the text
            out = rec(0x47, level, ctrl_id("gso ") + self.common(attr, width, height, v_off, h_off))
            out += rec(0x4C, level + 1, self.component("$rec", True, 0, 0, width, height, line) if line
                       else ctrl_id("$rec") * 2 + b"\0" * 40)
            out += rec(0x48, level + 2, struct.pack("<iI", len(paras), 0) + struct.pack("<4H", 283, 283, 141, 141)
                       + struct.pack("<I", width))
            for k, (parts, segs) in enumerate(paras):
                out += self.para_records(parts, level + 2, segs=segs, last=k == len(paras) - 1)
            out += rec(0x4F, level + 2, b"\0" * 33)
            return out
        return build

    # writing -------------------------------------------------------------------------------------------------

    def docinfo(self) -> bytes:
        faces = self.faces["hangul"] + self.faces["latin"] + ["Arial"] * 5
        counts = [len(self.bins), len(self.faces["hangul"]), len(self.faces["latin"]), 1, 1, 1, 1, 1,
                  len(self.fills), len(self.css), len(self.tabs), len(self.nums), len(self.buls), len(self.pss), 1, 0, 0, 0]
        out = rec(0x10, 0, struct.pack("<7H", 1, 1, 1, 1, 1, 1, 1) + b"\0" * 12)
        out += rec(0x11, 0, struct.pack("<18i", *counts))
        for k, (ext, _data) in enumerate(self.bins):
            out += rec(0x12, 1, struct.pack("<HH", 1, k + 1) + wstr(ext))
        for f in faces:
            out += rec(0x13, 1, b"\0" + wstr(f))
        for d in self.fills:
            out += rec(0x14, 1, d)
        for d in self.css:
            out += rec(0x15, 1, d)
        for d in self.tabs:
            out += rec(0x16, 1, d)
        for d in self.nums:
            out += rec(0x17, 1, d)
        for d in self.buls:
            out += rec(0x18, 1, d)
        for d in self.pss:
            out += rec(0x19, 1, d)
        return out

    def section_stream(self) -> bytes:
        out = b""
        for k, (_kind, parts, shape, segs, brk) in enumerate(self.body):
            out += self.para_records(parts, 0, shape, segs, brk, last=k == len(self.body) - 1, first=k == 0)
        return out

    def pack(self, data: bytes) -> bytes:
        if not self.compressed:
            return data
        c = zlib.compressobj(9, zlib.DEFLATED, -15)
        return c.compress(data) + c.flush()

    def write(self, path: Path, section: bytes | None = None) -> Path:
        head = b"HWP Document File".ljust(32, b"\0") + struct.pack("<II", self.version, self.flags) + b"\0" * 216
        storages = {"": {"FileHeader": head, "DocInfo": self.pack(self.docinfo())},
                    "BodyText": {"Section0": self.pack(section if section is not None else self.section_stream())}}
        if self.bins:
            storages["BinData"] = {f"BIN{k + 1:04X}.{ext}": self.pack(data) for k, (ext, data) in enumerate(self.bins)}
        Path(path).write_bytes(cfb(storages))
        return Path(path)


HWPX_NS = ('xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
           'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core"')


def hwpx(path: Path, header_body: str, section_body: str) -> Path:
    """An HWPX package from the inner XML of header.xml (hh:head) and section0.xml (hs:sec)."""
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/hwp+zip")
        z.writestr("Contents/header.xml", f'<?xml version="1.0" encoding="UTF-8"?><hh:head {HWPX_NS}>{header_body}</hh:head>')
        z.writestr("Contents/section0.xml", f'<?xml version="1.0" encoding="UTF-8"?><hs:sec {HWPX_NS}>{section_body}</hs:sec>')
    return Path(path)
