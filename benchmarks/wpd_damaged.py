"""Damaged WordPerfect documents through officeport.convert (M16 16k), on binary_damaged.py's harness (a child
process capped at 2 GB, a 60 s watchdog that stops the child by its own PID, crash and hang controls).

    python benchmarks/wpd_damaged.py --seeds <folder> --work <scratch> --out <json> --kind wpd [--cases N] [--controls]

Mutations: the document area's variable-length groups (sizes set to extremes, past the end or zero, the closing
size or code changed, subgroups swapped), fixed-length codes left without their closing code, extended characters
and attributes set to every value, the header (document area offset, version, product and file type, index offset)
and the index area (entry count, packet sizes and offsets past the end), random bytes, files cut short."""

from __future__ import annotations

import random
import struct
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import binary_damaged as bd

EXTREMES = (0, 1, 3, 4, 5, 0x7FFF, 0xFFFF, 0x8000)


def _groups(data: bytes, start: int) -> list[int]:
    out, i = [], start
    while i + 4 <= len(data) and len(out) < 100_000:
        c = data[i]
        if 0xD0 <= c <= 0xEF:
            out.append(i)
            i += max(4, struct.unpack_from("<H", data, i + 2)[0])
        else:
            i += 1
    return out


def mutate(data: bytes, rng: random.Random) -> bytes:
    b = bytearray(data)
    if len(b) < 32:
        return bytes(b)
    doc_at = min(struct.unpack_from("<I", b, 4)[0], len(b))
    how = rng.random()
    if how < 0.35:  # the variable-length groups
        groups = _groups(data, doc_at)
        for _ in range(rng.randint(1, 10)):
            if not groups:
                break
            at = rng.choice(groups)
            what = rng.random()
            if what < 0.5:
                struct.pack_into("<H", b, at + 2, rng.choice(EXTREMES + (rng.randrange(65536),)))
            elif what < 0.7:
                size = struct.unpack_from("<H", b, at + 2)[0]
                if 4 <= size and at + size <= len(b):
                    b[at + size - 1] = rng.randrange(256)
            elif what < 0.85:
                b[at + 1] = rng.randrange(256)
            else:
                b[at] = rng.choice((0xD0, 0xD4, 0xE0, 0xF0, 0xF2))
    elif how < 0.5:  # fixed-length codes and characters
        spots = [i for i in range(doc_at, len(b) - 3) if b[i] in (0xF0, 0xF2, 0xF3)]
        for _ in range(rng.randint(1, 10)):
            if not spots:
                break
            at = rng.choice(spots)
            if rng.random() < 0.5:
                b[at + 1] = rng.randrange(256)
                b[at + 2] = rng.randrange(256)
            else:
                b[at + rng.choice((2, 3))] = rng.randrange(256)
    elif how < 0.65:  # the header and the index area
        index_at = struct.unpack_from("<H", b, 14)[0]
        what = rng.random()
        if what < 0.25:
            struct.pack_into("<I", b, 4, rng.choice((0, 15, 16, len(b) - 1, len(b), len(b) + 1, 0xFFFFFFFF)))
        elif what < 0.4:
            b[rng.choice((8, 9, 10, 11))] = rng.randrange(256)
        elif what < 0.55:
            struct.pack_into("<H", b, 14, rng.choice((0, 16, 0xFFFF, len(b) - 2)) & 0xFFFF)
        elif index_at + 30 <= len(b):
            if rng.random() < 0.4:
                struct.pack_into("<H", b, index_at + 2, rng.choice((0, 0xFFFF, 5000)))
            else:
                k = rng.randrange(max(1, struct.unpack_from("<H", b, index_at + 2)[0]))
                at = index_at + 14 + 14 * k
                if at + 14 <= len(b):
                    struct.pack_into("<II", b, at + 6, rng.choice((0, 0xFFFFFFFF, len(b))),
                                     rng.choice((0, 0xFFFFFFFF, len(b) - 1)))
    elif how < 0.9:  # random bytes in the document area
        for _ in range(rng.randint(1, 40)):
            b[rng.randrange(doc_at if doc_at < len(b) else 0, len(b))] = rng.randrange(256)
    else:
        b = b[:rng.randrange(1, len(b))]
    return bytes(b)


if __name__ == "__main__":
    bd.mutate = mutate
    sys.exit(bd.main())
