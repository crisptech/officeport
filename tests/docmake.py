"""A minimal Word 97-2003 (.doc) writer made from [MS-DOC] and [MS-CFB], for tests: a compound file holding the
WordDocument stream (FIB, text, character and paragraph property pages) and the 1Table stream (style sheet, piece
table, property bin tables, sections and whatever other tables a test hands in). Nothing of officeport's reader is
used here.

    doc = DocMake()
    doc.para("Hello", papx=sprm(0x2403, b"\\x01"), runs=[(5, sprm(0x0835, b"\\x01"))])
    doc.write(path)

Text is the main document; `notes` (footnote text), `headers` (header text) follow it in that order, as Word lays the
stories out one after another. Sprm operands are given as bytes; `sprm()` packs one.
"""

from __future__ import annotations

import struct
from pathlib import Path

FREE, END, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def sprm(op: int, operand: bytes) -> bytes:
    spra = op >> 13
    if spra == 6 and op not in (0xD608,):
        return struct.pack("<HB", op, len(operand)) + operand
    if op == 0xD608:
        return struct.pack("<HH", op, len(operand) + 1) + operand
    return struct.pack("<H", op) + operand


def cfb(streams: dict[str, bytes], fat_damage=None) -> bytes:
    """A version 3 compound file with every stream in regular 512-byte sectors (each padded to 4096 bytes or more)."""
    names = list(streams)
    datas = [streams[n] + b"\0" * max(0, 4096 - len(streams[n])) for n in names]
    sectors: list[bytes] = []
    chains: list[int] = []  # the FAT
    starts = []
    for d in datas:
        n = -(-len(d) // 512)
        starts.append(len(sectors))
        for k in range(n):
            sectors.append(d[k * 512:(k + 1) * 512].ljust(512, b"\0"))
            chains.append(len(sectors) if k < n - 1 else END)
    # directory: root, then the streams; root's child is the first stream, the others its right siblings in turn
    entries = []

    def entry(name, kind, left, right, child, start, size):
        raw = name.encode("utf-16-le") + b"\0\0"
        return (raw.ljust(64, b"\0") + struct.pack("<HBB", len(raw), kind, 1) + struct.pack("<III", left, right, child)
                + b"\0" * 16 + b"\0" * 4 + b"\0" * 16 + struct.pack("<IQ", start, size))

    entries.append(entry("Root Entry", 5, FREE, FREE, 1 if names else FREE, END, 0))
    for i, (n, d) in enumerate(zip(names, datas)):
        right = i + 2 if i + 1 < len(names) else FREE
        entries.append(entry(n, 2, FREE, right, FREE, starts[i], len(d)))
    directory = b"".join(entries)
    directory = directory.ljust(-(-len(directory) // 512) * 512, b"\0")
    dir_start = len(sectors)
    for k in range(len(directory) // 512):
        sectors.append(directory[k * 512:(k + 1) * 512])
        chains.append(len(sectors) if k < len(directory) // 512 - 1 else END)
    n_fat = 1
    while (len(sectors) + n_fat) > n_fat * 128:
        n_fat += 1
    fat_start = len(sectors)
    chains += [FATSECT] * n_fat
    chains += [FREE] * (n_fat * 128 - len(chains))
    if fat_damage:
        fat_damage(chains, starts, dir_start)
    fat = struct.pack(f"<{len(chains)}I", *chains)
    for k in range(n_fat):
        sectors.append(fat[k * 512:(k + 1) * 512])
    difat = [fat_start + k for k in range(n_fat)] + [FREE] * (109 - n_fat)
    header = (bytes.fromhex("d0cf11e0a1b11ae1") + b"\0" * 16 + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
              + struct.pack("<IIIIIIIII", 0, n_fat, dir_start, 0, 4096, END, 0, END, 0)
              + struct.pack("<109I", *difat))
    return header + b"".join(sectors)


class DocMake:
    def __init__(self):
        self.main: list = []  # (text, papx grpprl, istd, runs) per paragraph; runs: [(length, chpx grpprl)]
        self.notes: list = []
        self.headers: list = []
        self.styles: list = []  # (stk, base, papx, chpx, name) by istd
        self.tables: dict[int, bytes] = {}  # FibRgFcLcb97 index -> table stream data
        self.sepx = b""
        self.encrypted = False
        self.data = b""
        self.extra_streams: dict[str, bytes] = {}
        self.ccp_extra: dict[int, int] = {}

    def para(self, text: str, papx: bytes = b"", istd: int = 0, runs=None, mark: str = "\r", story=None):
        """A paragraph: its text (marks such as \\x07 inside it are kept), its paragraph sprms and style, and character
        runs as (length, chpx) from its start (the rest of the text and the mark take no properties)."""
        (self.main if story is None else story).append((text + mark, papx, istd, runs or []))

    def style(self, istd: int, stk: int = 1, base: int = 0xFFF, papx: bytes = b"", chpx: bytes = b"", name: str = "S",
              sti: int = 0):
        while len(self.styles) <= istd:
            self.styles.append(None)
        self.styles[istd] = (stk, base, papx, chpx, name, sti)

    def stsh(self) -> bytes:
        styles = self.styles or [(1, 0xFFF, b"", b"", "Normal", 0)]
        stshi = struct.pack("<HHHHHH", len(styles), 10, 1, 15, 15, 0) + struct.pack("<HHH", 0, 0, 0) + b"\0" * 6
        out = struct.pack("<H", len(stshi)) + stshi
        for s in styles:
            if s is None:
                out += b"\0\0"
                continue
            stk, base, papx, chpx, name, sti = s
            cupx = 2 if stk == 1 else 1
            std = struct.pack("<HHHHH", sti, stk | base << 4, cupx | 0 << 4, 0, 0)
            std += struct.pack("<H", len(name)) + name.encode("utf-16-le") + b"\0\0"
            upxs = ([struct.pack("<H", 0) + papx, chpx] if stk == 1 else [chpx])
            for u in upxs:
                if len(std) % 2:
                    std += b"\0"
                std += struct.pack("<H", len(u)) + u
            if len(std) % 2:
                std += b"\0"
            out += struct.pack("<H", len(std)) + std
        return out

    def write(self, path: Path, unicode: bool = True) -> Path:
        stories = [self.main, self.notes, self.headers]
        text = "".join(t for story in stories for t, _p, _i, _r in story)
        enc = text.encode("utf-16-le") if unicode else text.encode("cp1252")
        width = 2 if unicode else 1
        fc_text = 1536
        wd = bytearray(fc_text)
        wd += enc
        while len(wd) % 512:
            wd.append(0)
        # character runs and paragraph runs as byte (FC) ranges
        chp_runs, pap_runs = [], []
        pos = 0
        for story in stories:
            for t, papx, istd, runs in story:
                start = fc_text + pos * width
                at = start
                for length, chpx in runs:
                    chp_runs.append((at, at + length * width, chpx))
                    at += length * width
                end = fc_text + (pos + len(t)) * width
                if at < end:
                    chp_runs.append((at, end, b""))
                pap_runs.append((start, end, istd, papx))
                pos += len(t)
        if not chp_runs:
            chp_runs = [(fc_text, fc_text + width, b"")]
            pap_runs = [(fc_text, fc_text + width, 0, b"")]

        def fkp_chp(runs):
            page = bytearray(512)
            n = len(runs)
            fcs = [r[0] for r in runs] + [runs[-1][1]]
            struct.pack_into(f"<{n + 1}I", page, 0, *fcs)
            top = 511
            for i, (_a, _b, grp) in enumerate(runs):
                if grp:
                    top -= len(grp) + 1
                    top -= top % 2
                    page[top] = len(grp)
                    page[top + 1:top + 1 + len(grp)] = grp
                    page[4 * (n + 1) + i] = top // 2
            page[511] = n
            return bytes(page)

        def fkp_pap(runs):
            page = bytearray(512)
            n = len(runs)
            fcs = [r[0] for r in runs] + [runs[-1][1]]
            struct.pack_into(f"<{n + 1}I", page, 0, *fcs)
            top = 511
            for i, (_a, _b, istd, grp) in enumerate(runs):
                body = struct.pack("<H", istd) + grp
                if len(body) % 2 == 0:  # a PapxInFkp holds 2 * cb - 1 bytes
                    body += b"\0"
                top -= len(body) + 1
                top -= top % 2
                page[top] = (len(body) + 1) // 2
                page[top + 1:top + 1 + len(body)] = body
                page[4 * (n + 1) + 13 * i] = top // 2
            page[511] = n
            return bytes(page)

        chp_pn = len(wd) // 512
        wd += fkp_chp(chp_runs)
        pap_pn = len(wd) // 512
        wd += fkp_pap(pap_runs)
        tb = bytearray()
        fclcb = {}

        def put(k, data):
            fclcb[k] = (len(tb), len(data))
            tb.extend(data)

        put(1, self.stsh())
        cps = [0, len(text)]
        fc_field = fc_text if unicode else (fc_text * 2) | 0x40000000
        pcd = struct.pack("<HIH", 0, fc_field, 0)
        plc = struct.pack("<II", *cps) + pcd
        put(33, b"\x02" + struct.pack("<I", len(plc)) + plc)
        put(12, struct.pack("<III", chp_runs[0][0], chp_runs[-1][1], chp_pn))
        put(13, struct.pack("<III", pap_runs[0][0], pap_runs[-1][1], pap_pn))
        main_len = sum(len(t) for t, *_ in self.main)
        sepx_at = len(wd)
        wd += struct.pack("<H", len(self.sepx)) + self.sepx
        put(6, struct.pack("<II", 0, main_len) + struct.pack("<HIHI", 0, sepx_at, 0, 0))
        for k, data in self.tables.items():
            put(k, data)
        # FIB: base, csw + fibRgW, cslw + fibRgLw, cbRgFcLcb + fibRgFcLcbBlob (93 pairs: Word 97)
        flags = 0x0200 | (0x0100 if self.encrypted else 0)
        base = struct.pack("<HHHHH", 0xA5EC, 0x00C1, 0, 0x0409, 0) + struct.pack("<H", flags) + b"\0" * 20
        rgw = struct.pack("<H", 14) + b"\0" * 28
        lw = [0] * 22
        lw[0] = len(wd)
        lw[3] = main_len
        lw[4] = sum(len(t) for t, *_ in self.notes)
        lw[5] = sum(len(t) for t, *_ in self.headers)
        for k, v in self.ccp_extra.items():
            lw[k] = v
        rglw = struct.pack("<H", 22) + struct.pack("<22i", *lw)
        blob = bytearray(8 * 93)
        for k, (fc, lcb) in fclcb.items():
            struct.pack_into("<II", blob, 8 * k, fc, lcb)
        fib = base + rgw + rglw + struct.pack("<H", 93) + bytes(blob)
        wd[:len(fib)] = fib
        streams = {"1Table": bytes(tb), "WordDocument": bytes(wd)}
        if self.data:
            streams["Data"] = self.data
        streams.update(self.extra_streams)
        Path(path).write_bytes(cfb(streams))
        return Path(path)
