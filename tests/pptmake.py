"""A minimal PowerPoint 97-2003 (.ppt) writer made from [MS-PPT], [MS-ODRAW] and [MS-CFB], for tests: a compound file
holding the PowerPoint Document stream (DocumentContainer, one main master, the slides, a UserEditAtom and its
PersistDirectoryAtom), the Current User stream and, when pictures are given, the Pictures stream. Nothing of
officeport's reader is used here.

    m = PptMake()
    m.slide([sp(1, (576, 576, 2880, 1440), props={0x0181: 0x0000FF}, text=text_box("Hello"))])
    m.write(path)

Anchors are (left, top, right, bottom) in master units (576 an inch).
"""

from __future__ import annotations

import struct
import zlib
from pathlib import Path

from docmake import cfb


def rec(typ: int, body: bytes = b"", inst: int = 0, ver: int = 0) -> bytes:
    return struct.pack("<HHI", (inst << 4) | ver, typ, len(body)) + body


def box(typ: int, *children: bytes, inst: int = 0) -> bytes:
    return rec(typ, b"".join(children), inst, 0xF)


def fopt(props: dict) -> bytes:
    """An OfficeArtFOPT; a bytes value is complex (its data after the fixed part); `header_less` arrays keep their
    6-byte header out of the length, as some writers do."""
    fixed, extra = b"", b""
    for pid, v in props.items():
        if isinstance(v, tuple):  # ("header_less", data)
            data = v[1]
            fixed += struct.pack("<HI", pid | 0x8000, len(data) - 6)
            extra += data
        elif isinstance(v, bytes):
            fixed += struct.pack("<HI", pid | 0x8000, len(v))
            extra += v
        else:
            fixed += struct.pack("<HI", pid, v & 0xFFFFFFFF)
    return rec(0xF00B, fixed + extra, len(props), 3)


def points(pts: list, cb: int = 8) -> bytes:
    fmt = "<ii" if cb == 8 else "<hh"
    return struct.pack("<HHH", len(pts), len(pts), cb if cb == 8 else 0xFFF0) + b"".join(struct.pack(fmt, *p) for p in pts)


def segments(segs: list) -> bytes:
    return struct.pack("<HHH", len(segs), len(segs), 2) + b"".join(struct.pack("<H", s) for s in segs)


def pf(masks: int, fields: bytes = b"") -> bytes:
    return struct.pack("<I", masks) + fields


def cf(masks: int, fields: bytes = b"") -> bytes:
    return struct.pack("<I", masks) + fields


def text_box(text: str, ttype: int = 4, pfs=None, cfs=None, ruler: bytes | None = None, chars: bool = True,
             fields=()) -> bytes:
    """The records of an OfficeArtClientTextbox: TextHeaderAtom, the characters, StyleTextPropAtom (paragraph runs
    (count, level, pf bytes), character runs (count, cf bytes)), a ruler and field atoms (type, position)."""
    out = rec(0x0F9F, struct.pack("<I", ttype))
    out += rec(0x0FA0, text.encode("utf-16-le")) if chars else rec(0x0FA8, text.encode("latin-1"))
    n = len(text) + 1
    pfs = pfs or [(n, 0, pf(0))]
    cfs = cfs or [(n, cf(0))]
    style = b"".join(struct.pack("<IH", c, lvl) + p for c, lvl, p in pfs) + b"".join(struct.pack("<I", c) + x for c, x in cfs)
    out += rec(0x0FA1, style)
    if ruler is not None:
        out += rec(0x0FA6, ruler)
    for typ, pos in fields:
        out += rec(typ, struct.pack("<i", pos))
    return out


def sp(shape_type: int, anchor=None, props: dict | None = None, text: bytes | None = None, flags: int = 0xA00,
       spid: int = 0, child=None, placeholder: int | None = None, click: bytes = b"") -> bytes:
    parts = [rec(0xF00A, struct.pack("<II", spid, flags), shape_type, 2)]
    if props:
        parts.append(fopt(props))
    if child is not None:
        parts.append(rec(0xF00F, struct.pack("<iiii", *child)))
    if anchor is not None:
        left, top, right, bottom = anchor
        parts.append(rec(0xF010, struct.pack("<hhhh", top, left, right, bottom)))
    if placeholder is not None or click:
        parts.append(box(0xF011, rec(0x0BC3, struct.pack("<iBBH", 0, placeholder, 0, 0)) if placeholder is not None else b"", click))
    if text is not None:
        parts.append(box(0xF00D, text))
    return box(0xF004, *parts)


def click(link: int = 0, action: int = 4, jump: int = 0, over: bool = False) -> bytes:
    """An InteractiveInfo container: what a click (or the pointer passing over) does."""
    return box(0x0FF2, rec(0x0FF3, struct.pack("<IIBBBBB3s", 0, link, action, 0, jump, 0, 8, bytes(3))), inst=int(over))


def click_text(first: int, last: int, **what) -> bytes:
    return click(**what) + rec(0x0FDF, struct.pack("<ii", first, last), int(what.get("over", False)))


def group(anchor, child_rect, *children: bytes, flags: int = 0xA01, child=None) -> bytes:
    first = [rec(0xF009, struct.pack("<iiii", *child_rect), 0, 1), rec(0xF00A, struct.pack("<II", 0, flags), 0, 2)]
    if child is not None:
        first.append(rec(0xF00F, struct.pack("<iiii", *child)))
    if anchor is not None:
        left, top, right, bottom = anchor
        first.append(rec(0xF010, struct.pack("<hhhh", top, left, right, bottom)))
    return box(0xF003, box(0xF004, *first), *children)


def drawing(shapes: list, background: bytes | None = None) -> bytes:
    patriarch = box(0xF004, rec(0xF009, bytes(16), 0, 1), rec(0xF00A, struct.pack("<II", 0, 0x5), 0, 2))
    parts = [rec(0xF008, struct.pack("<II", len(shapes) + 1, 0)), box(0xF003, patriarch, *shapes)]
    if background is not None:
        parts.append(background)
    return box(0x040C, box(0xF002, *parts))


SCHEME = ["FFFFFF", "000000", "808080", "000000", "BBE0E3", "333399", "009999", "99CC00"]


def scheme(colors=SCHEME) -> bytes:
    return rec(0x07F0, b"".join(bytes.fromhex(c) + b"\0" for c in colors), 1)


def master_style(inst: int, levels: list) -> bytes:
    body = struct.pack("<H", len(levels))
    for k, (p, c) in enumerate(levels):
        if inst >= 5:
            body += struct.pack("<H", k)
        body += p + c
    return rec(0x0FA3, body, inst)


class PptMake:
    def __init__(self, width: int = 5760, height: int = 4320, fonts=("Arial",)):
        self.width, self.height = width, height
        self.fonts = list(fonts)
        self.slides: list = []  # (shapes, hidden, extra records)
        self.master_shapes: list = []
        self.master_styles: list = [master_style(0, [(pf(0), cf(0x20000, struct.pack("<H", 44)))]),
                                    master_style(1, [(pf(0), cf(0x20000, struct.pack("<H", 32)))]),
                                    master_style(4, [(pf(0), cf(0x20000, struct.pack("<H", 18)))])]
        self.master_background: bytes | None = None
        self.document_styles: list = []  # the Environment's TextMasterStyleAtoms (master_style records)
        self.pictures: list = []  # blip records for the Pictures stream
        self.headers_footers: bytes | None = None
        self.links = b""  # ExHyperlinkContainers
        self.outline: dict = {}  # slide -> the records of its texts in the document's outline
        self.tags = b""  # the document's ProgTags
        self.current_token = 0xE391C05F

    def slide(self, shapes: list, hidden: bool = False, extra: bytes = b"", flags: int = 0x7) -> None:
        self.slides.append((shapes, hidden, extra, flags))

    def png(self, data: bytes) -> int:
        self.pictures.append(rec(0xF01E, bytes(16) + b"\xff" + data, 0x6E0))
        return len(self.pictures)

    def dib(self, data: bytes) -> int:
        self.pictures.append(rec(0xF01F, bytes(16) + b"\xff" + data, 0x7A8))
        return len(self.pictures)

    def emf(self, data: bytes) -> int:
        packed = zlib.compress(data)
        header = struct.pack("<I", len(data)) + bytes(16) + bytes(8) + struct.pack("<I", len(packed)) + b"\x00\xfe"
        self.pictures.append(rec(0xF01A, bytes(16) + header + packed, 0x3D4))
        return len(self.pictures)

    def link(self, ident: int, address: str = "", place: str = "") -> None:
        texts = b"".join(rec(0x0FBA, t.encode("utf-16-le"), inst) for inst, t in ((0, "its name"), (1, address), (3, place)) if t)
        self.links += box(0x0FD7, rec(0x0FD3, struct.pack("<I", ident)), texts)

    def footer(self, flags: int, footer_text: str = "") -> None:
        body = rec(0x0FDA, struct.pack("<hH", 0, flags))
        if footer_text:
            body += rec(0x0FBA, footer_text.encode("utf-16-le"), 2)
        self.headers_footers = box(0x0FD9, body, inst=3)

    def write(self, path: Path, damage=None) -> None:
        stream, current = self.build(damage)
        streams = {"PowerPoint Document": stream, "Current User": current}
        if self.pictures:
            streams["Pictures"] = b"".join(self.pictures)
        Path(path).write_bytes(cfb(streams))

    def build(self, damage=None) -> tuple[bytes, bytes]:
        objects = {}  # persist id -> record bytes, written in id order after the document
        master_id, master_sid = 2, 0x80000000
        master = box(0x03F8, rec(0x03EF, struct.pack("<I8sIIHH", 0, bytes(8), 0, 0, 0, 0), 0, 2), scheme(),
                     *self.master_styles, drawing(self.master_shapes, self.master_background))
        objects[master_id] = master
        slide_list = b""
        for k, (shapes, hidden, extra, flags) in enumerate(self.slides):
            pid = 3 + k
            atoms = [rec(0x03EF, struct.pack("<I8sIIHH", 0, bytes(8), master_sid, 0, flags, 0), 0, 2)]
            if hidden:
                atoms.append(rec(0x03F9, struct.pack("<iiBBHB3s", 0, 0, 0, 0, 0x4, 0, bytes(3))))
            objects[pid] = box(0x03EE, *atoms, scheme(), drawing(shapes), extra)
            slide_list += rec(0x03F3, struct.pack("<IIIiI", pid, 0, 0, 256 + k, 0)) + self.outline.get(k, b"")
        named = [f if isinstance(f, tuple) else (f, 0x22) for f in self.fonts]  # (name, lfPitchAndFamily)
        fonts = b"".join(rec(0x0FB7, name.encode("utf-16-le").ljust(64, bytes(1)) + bytes([0, 0, 0, family]), k)
                         for k, (name, family) in enumerate(named))
        env = box(0x03F2, box(0x07D5, fonts), *self.document_styles)
        store = b""
        offset = 0
        for blip in self.pictures:
            store += rec(0xF007, struct.pack("<BB16sHIIIBBBB", 6, 6, bytes(16), 0, len(blip), 1, offset, 0, 0, 0, 0), 6, 2)
            offset += len(blip)
        dgg = box(0x040B, box(0xF000, box(0xF001, store, inst=len(self.pictures)))) if self.pictures else b""
        doc_atom = rec(0x03E9, struct.pack("<iiiiiiIIHHBBBB", self.width, self.height, 0, 0, 1, 1, 0, 0, 1, 0, 0, 0, 0, 0), 0, 1)
        doc = box(0x03E8, doc_atom, env, dgg, box(0x0FF0, rec(0x03F3, struct.pack("<IIIII", master_id, 0, 0, master_sid, 0)),
                                                  inst=1),
                  box(0x0409, rec(0x040A, struct.pack("<i", 9)), self.links) if self.links else b"", self.headers_footers or b"",
                  box(0x07D0, self.tags) if self.tags else b"", box(0x0FF0, slide_list, inst=0), rec(0x03EA))
        objects[1] = doc
        stream = b""
        offsets = {}
        for pid in sorted(objects):
            offsets[pid] = len(stream)
            stream += objects[pid]
        if damage == "slide_offset":
            offsets[3] = len(stream) + 1_000_000  # past the stream and its padding
        n = max(objects)
        directory = struct.pack("<I", 1 | (n << 20)) + b"".join(struct.pack("<I", offsets[k]) for k in range(1, n + 1))
        dir_off = len(stream)
        stream += rec(0x1772, directory)
        edit_off = len(stream)
        last_edit = edit_off if damage == "edit_loop" else 0
        stream += rec(0x0FF5, struct.pack("<IHBBIIIIHH", 0, 0, 0, 3, last_edit, dir_off, 1, n + 1, 1, 0))
        current = struct.pack("<II", 0, 0) + struct.pack("<III", 0x14, self.current_token, edit_off)
        current = struct.pack("<HHI", 0, 0x0FF6, len(current) - 8 + 8) + current[8:] + bytes(8)
        return stream, current
