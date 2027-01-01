"""Parsed formulas of the binary workbooks turned back into Excel's text: the tokens (Ptg) of [MS-XLS] 2.5.198 (BIFF8)
and of [MS-XLSB] 2.5.98 (BIFF12), which differ only in the width of rows, counts and strings.

A token list is in reverse Polish order. The parentheses Excel typed are tokens of their own; where a file has none and
the order of the operators needs them, they are added. Anything that can't be said rightly raises Unread."""

from __future__ import annotations

import math
import struct
from typing import NamedTuple

from . import ftab
from .model import MAX_COLS, MAX_ROWS, col_letter

MAX_TEXT = 8192  # Excel's longest formula
_MAX_DEPTH = 4096


class Unread(ValueError):
    """A token, function or reference that isn't read."""


class Layout(NamedTuple):
    row: str  # struct code of a row number
    rows: int  # rows a relative reference wraps round
    cols: int  # columns, likewise
    short_strings: bool  # a PtgStr counts its characters in one byte, with a flag byte for their width
    array_skip: int  # unused bytes after PtgArray
    err_skip: int  # unused bytes of PtgRefErr (PtgAreaErr has twice as many)


BIFF8 = Layout("H", 0x10000, 0x100, True, 7, 4)
BIFF12 = Layout("I", MAX_ROWS, MAX_COLS, False, 14, 6)

ERRORS = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?", 0x24: "#NUM!", 0x2A: "#N/A",
          0x2B: "#GETTING_DATA"}

# how tightly an operator holds: an operand that holds less than its operator needs parentheses
_ATOM, _RANGE, _AND, _UNION, _NEG, _PERCENT = 9, 8, 7, 6, 5, 4
_BINARY = {0x03: ("+", 1), 0x04: ("-", 1), 0x05: ("*", 2), 0x06: ("/", 2), 0x07: ("^", 3), 0x08: ("&", 0),
           0x09: ("<", -1), 0x0A: ("<=", -1), 0x0B: ("=", -1), 0x0C: (">=", -1), 0x0D: (">", -1), 0x0E: ("<>", -1),
           0x0F: (" ", _AND), 0x10: (",", _UNION), 0x11: (":", _RANGE)}
_UDF = 0xFF  # the function number of a call by name


_STRUCTS = {code: struct.Struct("<" + code) for code in "BHId"}


class _Bytes:
    __slots__ = ("d", "p")

    def __init__(self, d: bytes):
        self.d, self.p = d, 0

    def take(self, n: int) -> bytes:
        if self.p + n > len(self.d):
            raise Unread("a formula ends early")
        self.p += n
        return self.d[self.p - n:self.p]

    def byte(self) -> int:
        p = self.p
        if p >= len(self.d):
            raise Unread("a formula ends early")
        self.p = p + 1
        return self.d[p]

    def get(self, code: str):
        one = _STRUCTS[code]
        p, self.p = self.p, self.p + one.size
        if self.p > len(self.d):
            raise Unread("a formula ends early")
        return one.unpack_from(self.d, p)[0]


def number(x: float) -> str:
    if not math.isfinite(x):
        raise Unread("number")
    if x.is_integer() and abs(x) < 1e15:
        return str(int(x))
    return repr(x).replace("e", "E")


def _quoted(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


class _Decoder:
    def __init__(self, layout: Layout, refs, row: int, col: int):
        self.lay, self.refs, self.base_r, self.base_c = layout, refs, row, col

    def string(self, b: _Bytes) -> str:
        if self.lay.short_strings:
            n, flags = b.byte(), b.byte()
            if flags & 0x0C:
                raise Unread("a rich string")
            wide = flags & 1
            return b.take(n * (2 if wide else 1)).decode("utf-16-le" if wide else "latin-1", "replace")
        return b.take(2 * b.get("H")).decode("utf-16-le", "replace")

    def cell(self, row: int, grbit: int, offsets: bool) -> tuple[str, str, int, int]:
        """A location: the column's text, the row's text ("$A", "3"), then row and column as numbers."""
        lay = self.lay
        col = grbit & 0x3FFF
        col_rel, row_rel = bool(grbit & 0x4000), bool(grbit & 0x8000)
        if offsets:  # relative parts are offsets from the formula's own cell; a negative one wraps round
            if row_rel:
                row = (self.base_r + row) % lay.rows
            if col_rel:
                col = (self.base_c + col) % lay.cols
        if row >= MAX_ROWS or col >= min(MAX_COLS, lay.cols):
            raise Unread("a reference outside the sheet")
        return ("" if col_rel else "$") + col_letter(col), ("" if row_rel else "$") + str(row + 1), row, col

    def ref(self, b: _Bytes, offsets: bool) -> str:
        row = b.get(self.lay.row)
        c, r, _row, _col = self.cell(row, b.get("H"), offsets)
        return c + r

    def area(self, b: _Bytes, offsets: bool) -> str:
        r1, r2 = b.get(self.lay.row), b.get(self.lay.row)
        g1, g2 = b.get("H"), b.get("H")
        c1, w1, row1, col1 = self.cell(r1, g1, offsets)
        c2, w2, row2, col2 = self.cell(r2, g2, offsets)
        # all rows (not moving): whole columns; all columns: whole rows
        fixed_rows = not offsets or not (g1 | g2) & 0x8000
        fixed_cols = not offsets or not (g1 | g2) & 0x4000
        if fixed_rows and row1 == 0 and row2 == self.lay.rows - 1:
            return f"{c1}:{c2}"
        if fixed_cols and col1 == 0 and col2 == self.lay.cols - 1:
            return f"{w1}:{w2}"
        return f"{c1}{w1}:{c2}{w2}"

    def constants(self, extra: _Bytes) -> str:
        """An array constant, from the data after the tokens."""
        if self.lay is BIFF8:
            cols, rows = extra.byte() + 1, extra.get("H") + 1
        else:
            rows, cols = extra.get("I"), extra.get("I")
        if not (0 < rows <= 4096 and 0 < cols <= 4096) or rows * cols > 4096:
            raise Unread("array")
        # the types of a value, by layout
        num, text, truth, err = (1, 2, 4, 16) if self.lay is BIFF8 else (0, 1, 2, 4)
        out = []
        for _r in range(rows):
            values = []
            for _c in range(cols):
                t = extra.byte()
                if t == num:
                    values.append(number(extra.get("d")))
                elif t == text:
                    if self.lay is BIFF8:
                        n, flags = extra.get("H"), extra.byte()
                        said = extra.take(n * (2 if flags & 1 else 1)).decode("utf-16-le" if flags & 1 else "latin-1",
                                                                              "replace")
                    else:
                        said = extra.take(2 * extra.get("H")).decode("utf-16-le", "replace")
                    values.append(_quoted(said))
                elif t in (truth, err):
                    v = extra.byte()
                    extra.take(7 if self.lay is BIFF8 else 0 if t == truth else 3)
                    values.append(("TRUE" if v else "FALSE") if t == truth else ERRORS.get(v, "#VALUE!"))
                else:
                    raise Unread("array value")
            out.append(",".join(values))
        return "{" + ";".join(out) + "}"


def decode(rgce: bytes, rgcb: bytes, layout: Layout, refs, row: int = 0, col: int = 0, relative: bool = False) -> str:
    """The formula's text, without "=". (row, col): the cell relative references count from; relative: the references to
    other sheets hold offsets too (in names and shared formulas).

    refs: prefix(ixti) the text before a reference to another sheet ("" for none, None when the sheet is gone);
    name(index) a defined name's text; external(ixti, index) a PtgNameX's."""
    d = _Decoder(layout, refs, row, col)
    b, extra = _Bytes(rgce), _Bytes(rgcb)
    stack: list[tuple[str, int]] = []

    def push(text: str, holds: int = _ATOM) -> None:
        if len(text) > MAX_TEXT or len(stack) >= _MAX_DEPTH:
            raise Unread("too long")
        stack.append((text, holds))

    def operand(needs: int) -> str:
        if not stack:
            raise Unread("unbalanced")
        text, holds = stack.pop()
        return f"({text})" if holds < needs else text

    def call(name: str, count: int) -> None:
        if count > len(stack):
            raise Unread("bad argument count")
        args = [f"({t})" if h == _UNION else t for t, h in stack[len(stack) - count:]]
        del stack[len(stack) - count:]
        push(f"{name}({','.join(args)})")

    def other(ixti: int) -> str | None:
        return refs.prefix(ixti)

    def there(prefix: str | None, text: str) -> str:
        return "#REF!" if prefix is None else prefix + text

    while b.p < len(rgce):
        t = b.byte()
        if t in _BINARY:
            sign, holds = _BINARY[t]
            right = operand(holds + 1)
            left = operand(holds)
            push(left + sign + right, holds)
        elif t in (0x12, 0x13):
            push(("+" if t == 0x12 else "-") + operand(_PERCENT), _NEG)
        elif t == 0x14:
            push(operand(_PERCENT) + "%", _PERCENT)
        elif t == 0x15:
            push("(" + operand(-9) + ")")
        elif t == 0x16:
            push("")
        elif t == 0x17:
            push(_quoted(d.string(b)))
        elif t == 0x19:  # an attribute: a SUM of one argument is one, the rest only steers evaluation
            kind = b.byte()
            if kind & 0x04:  # CHOOSE: a table of jumps
                b.take(2 * (b.get("H") + 1))
            else:
                b.take(2)
                if kind & 0x10:
                    call("SUM", 1)
        elif t == 0x1C:
            push(ERRORS.get(b.byte(), "#VALUE!"))
        elif t == 0x1D:
            push("TRUE" if b.byte() else "FALSE")
        elif t == 0x1E:
            push(str(b.get("H")))
        elif t == 0x1F:
            text = number(b.get("d"))
            push(text, _NEG if text.startswith("-") else _ATOM)
        elif 0x20 <= t < 0x80:
            base = t & 0x1F
            if base == 0x00:
                b.take(layout.array_skip)
                push(d.constants(extra))
            elif base == 0x01:  # a function with a set number of arguments
                found = ftab.FTAB.get(b.get("H"))
                if found is None:
                    raise Unread("function")
                call(found[0], max(found[1], 0))
            elif base == 0x02:
                count, number_of = b.byte() & 0x7F, b.get("H")
                if number_of == _UDF:
                    if not 0 < count <= len(stack):
                        raise Unread("a function without a name")
                    name = stack.pop(len(stack) - count)[0]
                    if not name.startswith("_xlfn.") and not name.startswith("_xlws.") and name.upper() not in ftab.BY_NAME \
                            and not refs.callable(name):
                        raise Unread("unknown function")
                    call(name, count - 1)
                else:
                    found = ftab.FTAB.get(number_of)
                    if found is None:
                        raise Unread("function")
                    call(found[0], count)
            elif base == 0x03:
                push(refs.name(b.get("I")))
            elif base in (0x04, 0x0C):
                push(d.ref(b, base == 0x0C))
            elif base in (0x05, 0x0D):
                push(d.area(b, base == 0x0D))
            elif base == 0x06:  # the areas a subexpression gives: their list is after the tokens
                b.take(6)
                extra.take((8 if layout is BIFF8 else 16) * extra.get("H" if layout is BIFF8 else "I"))
            elif base in (0x07, 0x08):
                b.take(6)
            elif base == 0x09:
                b.take(2)
            elif base in (0x0A, 0x0B):
                b.take(layout.err_skip * (base - 0x09))
                push("#REF!")
            elif base == 0x19:
                push(refs.external(b.get("H"), b.get("I")))
            elif base == 0x1A:
                prefix = other(b.get("H"))
                push(there(prefix, d.ref(b, relative)))
            elif base == 0x1B:
                prefix = other(b.get("H"))
                push(there(prefix, d.area(b, relative)))
            elif base in (0x1C, 0x1D):
                prefix = other(b.get("H"))
                b.take(layout.err_skip * (base - 0x1B))
                push(there(prefix, "#REF!"))
            else:
                raise Unread("token")
        else:
            raise Unread("token")
    if len(stack) != 1:
        raise Unread("unbalanced")
    return stack[0][0]
