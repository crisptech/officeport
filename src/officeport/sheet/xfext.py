"""What Excel 2007 and later add to an .xls beside its palette of 56 colours: the exact colours of cells and their text
([MS-XLS] 2.4.355 XFExt, 2.5.108 ExtProp, 2.5.155 FullColorExt), gradients, and the workbook's theme (2.4.326)."""

from __future__ import annotations

import io
import math
import struct

from ..errors import OfficeportError
from ..package import Package
from .bincf import OFFICE_2007
from .xlsx import THEME_ORDER, theme_colors, tint

FORE, BACK, GRADIENT, TOP, BOTTOM, LEFT, RIGHT, TEXT, INDENT = 4, 5, 6, 7, 8, 9, 10, 13, 15


def read(d: bytes) -> tuple[int, dict]:
    """An XFExt record: the cell format it is about, and its colours (kind, tint, value) by property."""
    out: dict = {}
    if len(d) < 20:
        return -1, out
    ixfe, count = struct.unpack_from("<H2xH", d, 14)
    at = 20
    for _ in range(count):
        if at + 4 > len(d):
            break
        kind, size = struct.unpack_from("<HH", d, at)
        if size < 4 or at + size > len(d):
            break
        if kind in (FORE, BACK, TOP, BOTTOM, LEFT, RIGHT, TEXT) and size >= 12:
            how, shade, value = struct.unpack_from("<HhI", d, at + 4)
            out[kind] = (how, shade / 32767, value)
        elif kind == GRADIENT and size >= 4 + 48 + 22:  # its first stop
            how, value, _place, shade = struct.unpack_from("<HIdd", d, at + 52)
            out[kind] = (how, shade if math.isfinite(shade) and -1 <= shade <= 1 else 0.0, value)
        elif kind == INDENT and size >= 6:
            out[kind] = struct.unpack_from("<H", d, at + 4)[0]
        at += size
    return ixfe, out


def theme(version: int, package: bytes) -> list:
    """The twelve colours in the order of their numbers."""
    if version == 0 and package:
        try:
            pkg = Package(io.BytesIO(package))
            name = next((n for n in pkg.members if n.startswith("theme/theme/theme") and n.endswith(".xml") and "manager" not in n), None)
            if name:
                found = theme_colors(pkg.xml(name))
                return [found.get(key, own) for key, own in zip(THEME_ORDER, OFFICE_2007, strict=True)]
        except OfficeportError:
            pass
    return list(OFFICE_2007)


def _far(a: str, b: str) -> int:
    return sum((int(a[i:i + 2], 16) - int(b[i:i + 2], 16)) ** 2 for i in (0, 2, 4))


def exact(said: tuple | None, near: str | None, colors: list, indexed) -> str | None:
    """The colour that is meant, near: the palette's own, which every such file states too."""
    if said is None:
        return near
    how, shade, value = said
    if how == 1:
        found = indexed(value)
        return tint(found, shade) if found else near
    if how == 2:
        return tint(value.to_bytes(4, "little")[:3].hex().upper(), shade)
    if how != 3 or value >= len(colors):
        return near
    found = tint(colors[value], shade)
    if value < 4 and near:
        # the specification numbers dark before light, SpreadsheetML the other way round: the palette's tells which
        found = min(found, tint(colors[value ^ 1], shade), key=lambda c: _far(c, near))
    return found
