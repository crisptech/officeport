"""Damaged Hangul documents through officeport.convert (M16 16j), on binary_damaged.py's harness (a child process
capped at 2 GB, a 60 s watchdog that stops the child by its own PID, crash and hang controls).

    python benchmarks/hwp_damaged.py --seeds <folder> --work <scratch> --out <json> --kind hwp|hwpx [--cases N] [--controls]

HWP 5 mutations reach inside the compressed streams: DocInfo or a BodyText section is inflated, its records damaged
(sizes past the end or zero, levels that jump, tags swapped, counts, ids and lengths set to extremes, bytes changed),
deflated again and the compound file rebuilt; besides, the compound file's own structures (binary_damaged.py's FAT,
DIFAT, directory and mini FAT damage), random bytes in the file and files cut short. HWPX mutations: attribute
values set to extremes (ids past the tables, huge or negative sizes and counts), elements removed, XML cut short,
random bytes in a part, the zip cut short."""

from __future__ import annotations

import io
import random
import re
import struct
import sys
import zipfile
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent / "tests"))
import binary_damaged as bd

EXTREMES = (0, 1, 0x7FFF, 0xFFFF, 0x7FFFFFFF, 0xFFFFFFFF, 0x80000000, 4095, 4096, 1 << 24)


def _records(data: bytes) -> list[tuple[int, int, int]]:
    """(offset of the header, offset of the body, body size) of each record, as far as they hold."""
    out, pos = [], 0
    while pos + 4 <= len(data) and len(out) < 200_000:
        h = struct.unpack_from("<I", data, pos)[0]
        size, body = h >> 20, pos + 4
        if size == 0xFFF:
            if body + 4 > len(data):
                break
            size = struct.unpack_from("<I", data, body)[0]
            body += 4
        out.append((pos, body, size))
        pos = body + size
    return out


def _damage_records(data: bytes, rng: random.Random) -> bytes:
    b = bytearray(data)
    recs = _records(data)
    if not recs:
        return data
    for _ in range(rng.randint(1, 8)):
        head, body, size = rng.choice(recs)
        what = rng.random()
        h = struct.unpack_from("<I", b, head)[0]
        if what < 0.2:  # the size
            new = rng.choice((0, 1, 0xFFF, 0xFFE, (h >> 20) + rng.randint(1, 64)))
            struct.pack_into("<I", b, head, (h & 0xFFFFF) | ((new & 0xFFF) << 20))
        elif what < 0.35:  # the level
            struct.pack_into("<I", b, head, (h & ~(0x3FF << 10)) | (rng.choice((0, 1, 5, 40, 1023)) << 10))
        elif what < 0.45:  # the tag
            struct.pack_into("<I", b, head, (h & ~0x3FF) | rng.choice((0x42, 0x43, 0x45, 0x47, 0x48, 0x4C, 0x4D, 0x55)))
        elif size >= 4:  # a field of the body
            off = body + rng.randrange(0, max(1, min(size, 80) - 3))
            if off + 4 <= len(b):
                if rng.random() < 0.5:
                    struct.pack_into("<H", b, off, rng.choice(EXTREMES) & 0xFFFF)
                else:
                    struct.pack_into("<I", b, off, rng.choice(EXTREMES))
    return bytes(b)


def _deflate(data: bytes) -> bytes:
    c = zlib.compressobj(6, zlib.DEFLATED, -15)
    return c.compress(data) + c.flush()


def mutate_hwp(data: bytes, rng: random.Random) -> bytes:
    from hwpmake import cfb

    from officeport.cfb import CompoundFile
    how = rng.random()
    if how < 0.55:
        try:
            cf = CompoundFile(data)
            head = cf.read("FileHeader")
            compressed = bool(struct.unpack_from("<I", head, 36)[0] & 1)
            storages: dict = {"": {}}
            for path in cf.streams:
                name = cf.entries[[e[0].lower() for e in cf.entries].index(path.split("/")[-1])][0]
                folder = path.split("/")[0] if "/" in path else ""
                folder = {"bodytext": "BodyText", "bindata": "BinData", "docoptions": "DocOptions",
                          "scripts": "Scripts"}.get(folder, folder)
                storages.setdefault(folder, {})[name] = cf.read(path)
            targets = [(f, n) for f, s in storages.items() for n in s if n.lower() == "docinfo" or n.lower().startswith("section")]
            folder, name = rng.choice(targets)
            raw = storages[folder][name]
            plain = zlib.decompress(raw, -15) if compressed else raw
            plain = _damage_records(plain, rng)
            storages[folder][name] = _deflate(plain) if compressed else plain
            return cfb(storages)
        except Exception:  # noqa: BLE001, S110 - a seed the rebuild can't take: fall back to damage of the file itself
            pass
    if how < 0.8:
        return bd.mutate(data, rng)
    b = bytearray(data)
    for _ in range(rng.randint(1, 40)):
        b[rng.randrange(len(b))] = rng.randrange(256)
    return bytes(b)


_ATTR = re.compile(rb'((?:id|IDRef|Ref|Cnt|width|height|vertpos|textpos|vertsize|baseline|spacing|colSpan|rowSpan|'
                   rb'colAddr|rowAddr|value|pos)="?)(-?\d+)')


def mutate_hwpx(data: bytes, rng: random.Random) -> bytes:
    how = rng.random()
    if how < 0.8:
        try:
            src = zipfile.ZipFile(io.BytesIO(data))
            parts = {i.filename: src.read(i) for i in src.infolist()}
            xmls = [n for n in parts if n.lower().endswith(".xml") and ("section" in n.lower() or "header" in n.lower())]
            name = rng.choice(xmls)
            x = parts[name]
            sub = rng.random()
            if sub < 0.6:
                hits = list(_ATTR.finditer(x))
                for m in rng.sample(hits, min(len(hits), rng.randint(1, 12))):
                    val = str(rng.choice((0, -1, 999999, 2147483647, -2147483648, 65535, 10 ** 12))).encode()
                    x = x[:m.start(2)] + val + x[m.end(2):] if len(x) > m.end(2) else x
                    hits = list(_ATTR.finditer(x))
                    if not hits:
                        break
            elif sub < 0.8:
                tags = [m.start() for m in re.finditer(rb"<hp:(?:p|run|tc|tr|lineseg|subList|tbl)[ >]", x)]
                if tags:
                    at = rng.choice(tags)
                    end = x.find(b">", at)
                    x = x[:at] + x[end + 1:]
            else:
                x = x[:rng.randrange(1, len(x))]
            parts[name] = x
            out = io.BytesIO()
            with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
                for n, d in parts.items():
                    z.writestr(n, d)
            return out.getvalue()
        except Exception:  # noqa: BLE001, S110 - as above
            pass
    b = bytearray(data)
    if how < 0.9:
        for _ in range(rng.randint(1, 40)):
            b[rng.randrange(len(b))] = rng.randrange(256)
        return bytes(b)
    return bytes(b[:rng.randrange(1, len(b))])


def mutate_any(data: bytes, rng: random.Random) -> bytes:
    return mutate_hwpx(data, rng) if data[:2] == b"PK" else mutate_hwp(data, rng)


if __name__ == "__main__":
    bd.mutate = mutate_any
    sys.exit(bd.main())
