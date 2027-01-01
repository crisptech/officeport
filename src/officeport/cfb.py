"""Compound File Binary files ([MS-CFB], "OLE2"): the container of .doc, .xls and .ppt, read only.

A file is a 512-byte header followed by sectors of 512 bytes (version 3) or 4096 bytes (version 4). The header holds
the first 109 DIFAT entries (the sectors of the FAT); more continue in a chain of DIFAT sectors. The FAT gives, for
every sector, the next sector of its stream. The directory is a chain of 128-byte entries: name (UTF-16), type, the
left, right and child entries of a red-black tree per storage, a start sector and a size. Streams under 4096 bytes
live in 64-byte mini sectors inside the root entry's stream, chained through the mini FAT.

Every chain stops at the file's own sector count and may visit a sector once; every size is checked against the
file before anything is read; the directory tree may not reuse an entry. A damaged file raises OfficeportError.
"""

from __future__ import annotations

import struct

from .errors import OfficeportError

MAGIC = bytes.fromhex("d0cf11e0a1b11ae1")
_END = 0xFFFFFFFE
_FREE = 0xFFFFFFFF
_MAX_SECT = 0xFFFFFFFA


def _bad(what: str) -> OfficeportError:
    return OfficeportError(f"The file is damaged ({what})")


def is_cfb(data: bytes) -> bool:
    return data[:8] == MAGIC


class CompoundFile:
    """`streams` maps each stream's path (names joined by "/", compared without case) to its directory entry;
    `read(path)` returns the stream's bytes."""

    def __init__(self, data: bytes):
        if len(data) < 512 or data[:8] != MAGIC:
            raise OfficeportError("Not a compound file (the old binary Office format)")
        self.data = data
        _major, order, shift, mini_shift = struct.unpack_from("<HHHH", data, 26)
        if order != 0xFFFE or shift not in (9, 12) or mini_shift != 6:
            raise _bad("header")
        self.ss = 1 << shift
        _n_fat, dir_start = struct.unpack_from("<II", data, 44)
        self.cutoff, mini_fat_start, _n_mini_fat, difat_start, n_difat = struct.unpack_from("<IIIII", data, 56)
        self.count = max(0, (len(data) - self.ss) // self.ss)
        fat_sectors = [s for s in struct.unpack_from("<109I", data, 76) if s <= _MAX_SECT]
        seen: set[int] = set()
        s = difat_start
        while s <= _MAX_SECT and len(seen) < n_difat + 1:
            if s >= self.count or s in seen:
                raise _bad("DIFAT chain")
            seen.add(s)
            block = self._sector(s)
            per = self.ss // 4 - 1
            fat_sectors += [x for x in struct.unpack_from(f"<{per}I", block) if x <= _MAX_SECT]
            s = struct.unpack_from("<I", block, self.ss - 4)[0]
        if len(fat_sectors) > self.count:
            raise _bad("FAT larger than the file")
        fat = bytearray()
        for s in fat_sectors:
            if s >= self.count:
                raise _bad("FAT sector past the end")
            fat += self._sector(s)
        self.fat = struct.unpack(f"<{len(fat) // 4}I", bytes(fat))
        directory = self._chain_bytes(dir_start, None)
        self.entries = []
        for k in range(len(directory) // 128):
            e = directory[k * 128:(k + 1) * 128]
            nlen = struct.unpack_from("<H", e, 64)[0]
            name = e[:max(0, min(nlen, 64) - 2)].decode("utf-16-le", "replace")
            kind = e[66]
            left, right, child = struct.unpack_from("<III", e, 68)
            start, size = struct.unpack_from("<IQ", e, 116)
            if self.ss == 512:
                size &= 0xFFFFFFFF
            self.entries.append((name, kind, left, right, child, start, size))
        if not self.entries or self.entries[0][1] != 5:
            raise _bad("no root entry")
        root = self.entries[0]
        self.mini_fat: tuple = ()
        self._mini = b""
        if root[6]:
            self._mini = self._chain_bytes(root[5], root[6])
            mf = self._chain_bytes(mini_fat_start, None) if mini_fat_start <= _MAX_SECT else b""
            self.mini_fat = struct.unpack(f"<{len(mf) // 4}I", mf[:len(mf) // 4 * 4])
        self.streams: dict[str, tuple] = {}
        used: set[int] = set()
        stack = [(root[4], "")]
        while stack:
            sid, prefix = stack.pop()
            if sid > _MAX_SECT:
                continue
            if sid >= len(self.entries) or sid in used or sid == 0:
                raise _bad("directory tree")
            used.add(sid)
            name, kind, left, right, child, start, size = self.entries[sid]
            stack.append((left, prefix))
            stack.append((right, prefix))
            path = prefix + name
            if kind == 2:
                self.streams[path.lower()] = self.entries[sid]
            elif kind == 1:
                stack.append((child, path + "/"))

    def _sector(self, s: int) -> bytes:
        off = (s + 1) * self.ss
        if off + self.ss > len(self.data):
            raise _bad("sector past the end")
        return self.data[off:off + self.ss]

    def _chain_bytes(self, start: int, size: int | None) -> bytes:
        if size is not None and size > len(self.data):
            raise _bad("stream larger than the file")
        out = []
        seen: set[int] = set()
        s = start
        need = None if size is None else -(-size // self.ss)
        while s <= _MAX_SECT and (need is None or len(out) < need):
            if s >= self.count or s in seen or s >= len(self.fat):
                raise _bad("sector chain")
            seen.add(s)
            out.append(self._sector(s))
            s = self.fat[s]
        data = b"".join(out)
        if size is not None:
            if len(data) < size:
                raise _bad("stream cut short")
            data = data[:size]
        return data

    def exists(self, path: str) -> bool:
        return path.lower() in self.streams

    def read(self, path: str) -> bytes:
        e = self.streams.get(path.lower())
        if e is None:
            raise OfficeportError(f"The file has no {path} stream")
        start, size = e[5], e[6]
        if size == 0:
            return b""
        if size >= self.cutoff:
            return self._chain_bytes(start, size)
        if size > len(self._mini):
            raise _bad("mini stream")
        out = []
        seen: set[int] = set()
        s = start
        n = -(-size // 64)
        while len(out) < n:
            if s > _MAX_SECT or s >= len(self.mini_fat) or s in seen or (s + 1) * 64 > len(self._mini):
                raise _bad("mini sector chain")
            seen.add(s)
            out.append(self._mini[s * 64:(s + 1) * 64])
            s = self.mini_fat[s]
        return b"".join(out)[:size]
