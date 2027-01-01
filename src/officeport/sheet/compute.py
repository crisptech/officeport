"""The formulas of conditional formatting worked out for one cell at a time, from the values the workbook holds.

    book = Book(wb, sheet)
    ask = book.formula("AND($B2>1,MOD(ROW(),2)=0)")   # Unworked: something in it is not worked out here
    ask(Here(row, col, down, right))                  # None, a float, a str, a bool or an Error

`down` and `right` are how far the cell lies from the first one of the rule's range: relative references move by them.
A formula is worked out as Excel does or not at all: an unknown function, a range where one value belongs (Excel would
work out an array) and a name whose cells move all raise Unworked before the first cell is asked."""

from __future__ import annotations

import calendar
import datetime as dt
import math
import re
import unicodedata
from bisect import bisect_right
from collections import Counter
from collections.abc import Callable
from decimal import ROUND_CEILING, ROUND_DOWN, ROUND_FLOOR, ROUND_HALF_UP, Decimal
from functools import lru_cache
from itertools import pairwise
from typing import NamedTuple

from . import formula as fx
from .model import (
    MAX_COLS,
    MAX_ROWS,
    Cell,
    Sheet,
    Workbook,
    col_number,
    datetime_to_serial,
    naive,
    serial_to_datetime,
    timedelta_to_days,
)
from .shown import general

MAX_PARTS = 400  # of one formula: its closures call each other
MAX_NESTED = 64  # as deep as Excel nests
MAX_VISITS = 6_000_000  # cells looked at for the ranges of one sheet's formulas
MAX_TEXT = 32767


class Unworked(ValueError):
    """A formula, or a part of one, that is not worked out here."""


class TooMany(Unworked):
    """The formulas of a sheet's rules ask for more cells than are looked at."""


class Error:
    """The value of a cell or a formula that is an error."""

    __slots__ = ("kind",)

    def __init__(self, kind: str):
        self.kind = kind


ERRORS = {kind: Error(kind) for kind in ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")}
DIV, VALUE, REF, NUM, NA = (ERRORS[k] for k in ("#DIV/0!", "#VALUE!", "#REF!", "#NUM!", "#N/A"))
OTHER = Error("")


class Nowhere(Exception):
    """The cells a function was to name are an error instead."""

    def __init__(self, error: Error):
        super().__init__(error.kind)
        self.error = error


class Here(NamedTuple):
    row: int
    col: int
    down: int = 0
    right: int = 0


def value(cell: Cell | None, date1904: bool):
    """None for a blank, a float, a str, a bool or an Error."""
    if cell is None or cell.kind is None or cell.value is None:
        return None
    v, kind = cell.value, cell.kind
    if kind == "s":
        return str(v)
    if kind == "b":
        return bool(v)
    if kind == "e":
        return ERRORS.get(str(v), OTHER)
    if kind == "d" and isinstance(v, (dt.datetime, dt.date)):
        return float(datetime_to_serial(v, date1904))
    if kind == "t" and isinstance(v, dt.timedelta):
        return float(timedelta_to_days(v))
    try:
        x = float(v)
    except (TypeError, ValueError, OverflowError):
        return None
    return x if math.isfinite(x) else NUM


# ---- comparing


def near(x: float) -> float:
    """A number as Excel compares it: its first 15 digits."""
    return float(f"{x:.15g}")


@lru_cache(maxsize=4096)
def collated(s: str) -> tuple:
    """Text as Excel sorts it: signs before digits before letters, accents only where nothing else differs."""
    plain = unicodedata.normalize("NFKD", s.casefold())
    base = [ch for ch in plain if not unicodedata.combining(ch)]
    return tuple((2 if ch.isalpha() else 1 if ch.isdigit() else 0, ch) for ch in base), plain


def order(v) -> tuple:
    """Excel compares numbers below text below TRUE/FALSE, text without regard to case."""
    if isinstance(v, bool):
        return 2, v
    if isinstance(v, str):
        return 1, v.lower()
    return 0, v


def compare(a, op: str, b) -> bool:
    if type(a) is Error or type(b) is Error:
        return False
    # a blank counts as the empty value of what it is compared with
    if a is None:
        a = "" if isinstance(b, str) else False if isinstance(b, bool) else 0.0
    if b is None:
        b = "" if isinstance(a, str) else False if isinstance(a, bool) else 0.0
    if type(a) is float and type(b) is float and a != b:
        a, b = near(a), near(b)
    x, y = order(a), order(b)
    if op == "=":
        return x == y
    if op == "<>":
        return x != y
    if x[0] == y[0] == 1:
        x, y = collated(a), collated(b)
    if op == "<":
        return x < y
    if op == ">":
        return x > y
    return x <= y if op == "<=" else x >= y


# ---- one value as another kind

_NUMERIC = re.compile(r"\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?\s*")


def number(v):
    """A value where a formula needs a number: a float, or an Error."""
    if type(v) is float or type(v) is Error:
        return v
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return float(v)
    if _NUMERIC.fullmatch(v):
        return finite(float(v))
    return VALUE


def finite(x: float):
    return x if math.isfinite(x) else NUM


def text(v):
    """A value where a formula needs text: a str, or an Error."""
    if type(v) is Error or isinstance(v, str):
        return v
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if v == 0 or 1e-9 <= abs(v) < 1e21:  # 15 digits, not the 11 places a cell's General has
        said = format(Decimal(f"{v:.15g}"), "f")
        return (said.rstrip("0").rstrip(".") if "." in said else said) if v else "0"
    return general(v)


def truth(v):
    """A value where a formula needs TRUE or FALSE: a bool, or an Error."""
    if type(v) is Error or isinstance(v, bool):
        return v
    if v is None:
        return False
    if type(v) is float:
        return v != 0
    return {"true": True, "false": False}.get(v.lower(), VALUE)


# ---- a formula's parts


class _Part:
    """get(here): the value. area(here): the cells it names, for a reference: (sheet, first row, first column, last row,
    last column); one that a function found (found) may raise Nowhere. many: it names more than one cell."""

    __slots__ = ("area", "constant", "found", "get", "many")

    def __init__(self, get: Callable, area: Callable | None = None, many: bool = False, constant=None, found: bool = False):
        self.get, self.area, self.many, self.constant, self.found = get, area, many, constant, found


_BINDS = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}


def _arithmetic(op: str, a, b):
    x = number(a)
    if type(x) is Error:
        return x
    y = number(b)
    if type(y) is Error:
        return y
    try:
        if op == "+":
            z = x + y
            return 0.0 if z and abs(z) < 1e-15 * max(abs(x), abs(y)) else finite(z)  # what is left of rounding counts as none
        if op == "-":
            z = x - y
            return 0.0 if z and abs(z) < 1e-15 * max(abs(x), abs(y)) else finite(z)
        if op == "*":
            return finite(x * y)
        if op == "/":
            return finite(x / y) if y else DIV
        if x == 0 and y <= 0:
            return NUM if y == 0 else DIV
        z = x ** y
        return finite(z) if isinstance(z, float) else NUM
    except OverflowError:
        return NUM


class Book:
    """What the formulas of one sheet's rules may ask of its workbook."""

    def __init__(self, wb: Workbook, sheet: Sheet | None = None):
        self.wb, self.sheet = wb, sheet
        self.sheets = {s.name.lower(): s for s in wb.sheets}
        self.visits = 0
        self.lists: dict = {}  # an area that doesn't move -> its values
        self.kinds: dict = {}  # an area -> how often each of its values comes, for COUNTIF
        self.lines: dict = {}  # a row or column -> _Line, for MATCH and VLOOKUP
        self.totals: dict = {}  # an area -> the values SUBTOTAL takes from it
        self.made: dict = {}
        self._names: dict | None = None
        now = dt.datetime.now().astimezone()  # the clock of the PC that prints, as the date in a header is
        self.now = datetime_to_serial(naive(now.year, now.month, now.day, now.hour, now.minute, now.second), wb.date1904)

    def formula(self, said: str) -> Callable:
        """What works the formula out: called with a Here."""
        found = self.made.get(said)
        if found is None:
            try:
                part = _Parser(self, said).whole()
                found = part.get
                if part.many:
                    found = Unworked("a range of cells")
            except (Unworked, RecursionError) as e:
                found = e if isinstance(e, Unworked) else Unworked("too deep")
            self.made[said] = found
        if isinstance(found, Unworked):
            raise found
        return found

    def name(self, said: str) -> str | None:
        """The formula of a defined name as this sheet sees it."""
        if self._names is None:
            self._names = {}
            for n in self.wb.names:
                own = n.sheet is not None
                if own and (n.sheet >= len(self.wb.sheets) or self.wb.sheets[n.sheet] is not self.sheet):
                    continue
                if own or n.name.lower() not in self._names:
                    self._names[n.name.lower()] = n.formula
        return self._names.get(said.lower())

    def visit(self, count: int) -> None:
        self.visits += count
        if self.visits > MAX_VISITS:
            raise TooMany("too many cells to look at")

    def cells(self, area: tuple):
        """The stored cells of an area."""
        sheet, r1, c1, r2, c2 = area
        rows = sheet.rows
        wanted = range(r1, r2 + 1) if r2 - r1 < len(rows) else [r for r in rows if r1 <= r <= r2]
        self.visit(len(wanted))
        for r in wanted:
            line = rows.get(r)
            if not line:
                continue
            if c2 - c1 < len(line):
                self.visit(c2 - c1 + 1)
                for c in range(c1, c2 + 1):
                    if c in line:
                        yield r, c, line[c]
            else:
                self.visit(len(line))
                for c, cell in line.items():
                    if c1 <= c <= c2:
                        yield r, c, cell

    def values(self, area: tuple) -> list:
        """The values of the cells of an area that hold one."""
        key = (id(area[0]), *area[1:])
        found = self.lists.get(key)
        if found is None:
            found = [v for _r, _c, cell in self.cells(area) if (v := value(cell, self.wb.date1904)) is not None]
            if len(self.lists) < 1000:
                self.lists[key] = found
        else:
            self.visit(len(found))
        return found

    def alike(self, area: tuple) -> Counter:
        """How often each value comes in an area."""
        key = (id(area[0]), *area[1:])
        found = self.kinds.get(key)
        if found is None:
            found = Counter(map(_alike, self.values(area)))
            if len(self.kinds) < 1000:
                self.kinds[key] = found
        return found

    def line(self, area: tuple) -> _Line:
        """The values of a row or column, to look things up in."""
        key = (id(area[0]), *area[1:])
        found = self.lines.get(key)
        if found is None:
            found = _Line((r - area[1] + c - area[2], value(cell, self.wb.date1904)) for r, c, cell in self.cells(area))
            if len(self.lines) < 1000:
                self.lines[key] = found
        return found


class _Line:
    """The values of a row or column by their place in it."""

    def __init__(self, given):
        self.given = sorted((at, v) for at, v in given if v is not None and type(v) is not Error)
        self.first: dict = {}  # a value -> its first place
        self._sorted: dict = {}
        for at, v in self.given:
            self.first.setdefault(self.key(v), at)

    @staticmethod
    def key(v) -> tuple:
        return order(near(v) if type(v) is float else v)

    def exact(self, said) -> int | None:
        """The first place of a value, or of text that a pattern with * or ? meets."""
        if isinstance(said, str) and any(ch in said for ch in "*?~"):
            meets = wildcards(said).fullmatch
            return next((at for at, v in self.given if isinstance(v, str) and meets(v)), None)
        return self.first.get(self.key(said))

    def nearest(self, said, down: bool = False) -> int | None:
        """The last place of what comes before a value or is it, in a list sorted up (down: sorted down). Excel halves the
        list to find it: what it gives for one that isn't sorted is not worked out here."""
        kind = order(said)[0]
        found = self._sorted.get((kind, down))
        if found is None:
            of_kind = [(collated(v) if kind == 1 else self.key(v), at) for at, v in self.given if order(v)[0] == kind]
            keys = [k for k, _at in of_kind]
            if down:
                keys.reverse()
            if any(a > b or down and a == b for a, b in pairwise(keys)):
                keys = None
            found = self._sorted[(kind, down)] = keys, [at for _k, at in of_kind]
        keys, places = found
        if keys is None:
            raise Unworked("a list that isn't sorted")
        sought = collated(said) if kind == 1 else self.key(said)
        k = bisect_right(keys, sought)
        if down:  # the smallest that is as large
            if k and keys[k - 1] == sought:
                k -= 1
            return places[len(keys) - 1 - k] if k < len(keys) else None
        return places[k - 1] if k else None


def _alike(v) -> tuple:
    """What two values COUNTIF takes as equal have in common: a number and the same number as text are."""
    if type(v) is Error:
        return 3, v.kind
    if isinstance(v, str) and _NUMERIC.fullmatch(v):
        v = float(v)
    return order(near(v) if type(v) is float and math.isfinite(v) else v)


class _Parser:
    def __init__(self, book: Book, said: str, nested: int = 0, named: tuple = (), read: int = 0):
        self.book, self.nested, self.named = book, nested, named  # named: the defined names this formula stands in
        self.toks = [(k, t) for k, t in fx.tokens(said) if k != "space"]
        self.at = 0
        self.read = read + len(self.toks)  # those of the names it uses count too
        if self.read > MAX_PARTS:
            raise Unworked("a long formula")

    def peek(self) -> tuple:
        return self.toks[self.at] if self.at < len(self.toks) else ("end", "")

    def take(self) -> tuple:
        tok = self.peek()
        self.at += 1
        return tok

    def whole(self) -> _Part:
        part = self.expression(0)
        if self.peek()[0] != "end":
            raise Unworked("more than one value")
        return part

    def expression(self, least: int) -> _Part:
        left = self.unary()
        while True:
            kind, op = self.peek()
            binds = _BINDS.get(op, -1) if kind == "op" else -1
            if binds <= least:
                return left
            self.at += 1
            left = self.joined(op, _single(left), _single(self.expression(binds)))

    @staticmethod
    def joined(op: str, left: _Part, right: _Part) -> _Part:
        a, b = left.get, right.get
        if op == "&":
            def joined(h):
                x, y = text(a(h)), text(b(h))
                return x if type(x) is Error else y if type(y) is Error else (x + y)[:MAX_TEXT + 1]
            return _Part(joined)
        if _BINDS[op] == 1:
            def compared(h):
                x, y = a(h), b(h)
                return x if type(x) is Error else y if type(y) is Error else compare(x, op, y)
            return _Part(compared)
        return _Part(lambda h: _arithmetic(op, a(h), b(h)))

    def unary(self) -> _Part:
        kind, tok = self.peek()
        if kind == "op" and tok in ("+", "-"):
            self.at += 1
            self.deeper()
            part = self.unary()
            self.nested -= 1
            if tok == "+":
                return part
            get = _single(part).get

            def minus(h):
                x = number(get(h))
                return x if type(x) is Error else -x
            return _Part(minus, constant=-part.constant if type(part.constant) is float else None)
        part = self.primary()
        while self.peek() == ("op", "%"):
            self.at += 1
            part = self.joined("/", _single(part), _Part(lambda h: 100.0))
        return part

    def deeper(self) -> None:
        self.nested += 1
        if self.nested > MAX_NESTED:
            raise Unworked("too deep")

    def primary(self) -> _Part:
        kind, tok = self.take()
        if kind == "num":
            if not math.isfinite(float(tok)):
                raise Unworked("a number past Excel's")
            return _constant(float(tok))
        if kind == "str":
            return _constant(tok[1:-1].replace('""', '"'))
        if kind == "err":
            return _constant(ERRORS.get(tok, OTHER))
        if kind == "ref":
            return self.reference(tok)
        if kind == "func":
            return self.call(tok.upper().removeprefix("_XLFN."))
        if kind == "name":
            return self.name(tok)
        if (kind, tok) == ("op", "("):
            self.deeper()
            part = self.expression(0)
            self.nested -= 1
            if self.take() != ("op", ")"):
                raise Unworked("a union, or a parenthesis left open")
            return part
        raise Unworked(tok or "nothing")

    def name(self, tok: str) -> _Part:
        if tok.upper() in ("TRUE", "FALSE"):
            return _constant(tok.upper() == "TRUE")
        said = self.book.name(tok)
        if said is None or tok.lower() in self.named:
            raise Unworked("a name")
        self.deeper()
        inner = _Parser(self.book, said.removeprefix("="), self.nested, (*self.named, tok.lower()), self.read)
        part = inner.whole()
        self.read = inner.read
        self.nested -= 1
        return part

    def reference(self, tok: str) -> _Part:
        where, area = fx.split_ref(tok)
        book = self.book
        sheet = book.sheet if where is None else book.sheets.get(where.lower())
        if where is not None and ":" in where:
            raise Unworked("several sheets")
        if sheet is None:
            return _constant(REF)
        ends = [_corner(p) for p in area.split(":")]
        first, last = ends[0], ends[-1]
        rows = [e[0] for e in ends], [e[1] for e in ends]
        cols = [e[2] for e in ends], [e[3] for e in ends]
        moves = not all((*rows[1], *cols[1]))
        if self.named and (moves or where is None):
            raise Unworked("a name whose cells move")
        if first[0] is None:  # whole columns
            rows = [0, MAX_ROWS - 1], [True, True]
        if first[2] is None:  # whole rows
            cols = [0, MAX_COLS - 1], [True, True]
        if max(rows[0]) >= MAX_ROWS or max(cols[0]) >= MAX_COLS:
            raise Unworked("cells outside the sheet")
        (r1, r2), (rf1, rf2) = (rows[0] * 2)[:2], (rows[1] * 2)[:2]
        (c1, c2), (cf1, cf2) = (cols[0] * 2)[:2], (cols[1] * 2)[:2]
        many = r1 != r2 or c1 != c2 or (rf1, cf1) != (rf2, cf2)

        def place(h) -> tuple:
            a, b = (r1 if rf1 else (r1 + h.down) % MAX_ROWS), (r2 if rf2 else (r2 + h.down) % MAX_ROWS)
            c, d = (c1 if cf1 else (c1 + h.right) % MAX_COLS), (c2 if cf2 else (c2 + h.right) % MAX_COLS)
            return sheet, min(a, b), min(c, d), max(a, b), max(c, d)

        date1904 = book.wb.date1904

        def get(h):
            _sheet, r, c, _r, _c = place(h)
            return value(sheet.cell(r, c), date1904)
        return _Part(get, place, many or last != first)

    def call(self, name: str) -> _Part:
        self.at += 1  # its opening parenthesis
        self.deeper()
        args: list = []
        if self.peek() == ("op", ")"):
            self.at += 1
        else:
            while True:
                if self.peek() in (("op", ","), ("op", ")")):
                    args.append(_OMITTED)
                else:
                    args.append(self.expression(0))
                end = self.take()
                if end == ("op", ")"):
                    break
                if end != ("op", ","):
                    raise Unworked("an argument")
        self.nested -= 1
        found = _FUNCTIONS.get(name)
        if found is None:
            raise Unworked(name)
        least, most, make = found
        if not least <= len(args) <= most:
            raise Unworked(f"{name} with {len(args)} arguments")
        made = make(self.book, args)
        if isinstance(made, _Part):
            return made
        return _Part(_guarded(name, made) if any(a.found for a in args) else made)


def _guarded(name: str, work: Callable) -> Callable:
    """A function of cells that another one finds: where that gives an error, so does this one."""
    def guarded(h):
        try:
            return work(h)
        except Nowhere as e:
            if name in ("COUNT", "COUNTA", "SUBTOTAL"):  # they count errors, or pass them over
                raise Unworked(f"{name} of an error") from None
            return e.error
    return guarded


def _constant(v) -> _Part:
    return _Part(lambda _h: v, constant=v)


_OMITTED = _constant(None)  # an argument that isn't there, between two commas


def _single(part: _Part) -> _Part:
    if part.many:
        raise Unworked("a range where one value belongs")
    return part


_CORNER = re.compile(r"(\$?)([A-Za-z]{0,3})(\$?)(\d{0,7})")


def _corner(said: str) -> tuple:
    """(row, doesn't move, column, doesn't move) of an end of a reference; None for the part it leaves out."""
    c_fixed, letters, r_fixed, digits = _CORNER.fullmatch(said).groups()
    if not letters:  # the row alone: its sign was taken for the column's
        c_fixed, r_fixed = "$", c_fixed or r_fixed
    row, col = int(digits) - 1 if digits else None, col_number(letters) if letters else None
    if row == -1:
        raise Unworked("row 0")
    return row, bool(r_fixed) or not digits, col, bool(c_fixed) or not letters


# ---- the functions: each makes, from its arguments, what works it out

_FUNCTIONS: dict = {}


def _function(name: str, least: int, most: int | None = None):
    def keep(make):
        _FUNCTIONS[name] = (least, least if most is None else most, make)
        return make
    return keep


def _plain(name: str, least: int, most: int | None = None, *, kinds: str):
    """A function of single values. kinds: what each argument is taken as (n number, t text, b TRUE or FALSE, v as it is),
    the last one for all that follow. An error in any of them is the result."""
    as_kind = {"n": number, "t": text, "b": truth, "v": lambda v: v}

    def keep(fn):
        def make(_book, args):
            gets = [(_single(a).get, as_kind[kinds[min(k, len(kinds) - 1)]]) for k, a in enumerate(args)]

            def work(h):
                given = []
                for get, turned in gets:
                    v = turned(get(h))
                    if type(v) is Error:
                        return v
                    given.append(v)
                try:
                    return fn(*given)
                except Unworked:
                    raise
                except (OverflowError, ValueError, ArithmeticError):
                    return NUM
            return work
        _FUNCTIONS[name] = (least, least if most is None else most, make)
        return fn
    return keep


@_function("IF", 2, 3)
def _if(_book, args):
    test, yes = _single(args[0]).get, _single(args[1]).get
    no = _single(args[2]).get if len(args) > 2 else lambda _h: False

    def work(h):
        v = truth(test(h))
        return v if type(v) is Error else yes(h) if v else no(h)
    return work


def _instead(name: str, caught: Callable) -> None:
    @_function(name, 2)
    def _make(_book, args):
        a, b = _single(args[0]).get, _single(args[1]).get

        def work(h):
            v = a(h)
            return b(h) if type(v) is Error and caught(v) else v
        return work


_instead("IFERROR", lambda _e: True)
_instead("IFNA", lambda e: e is NA)


def _logical(name: str, result: Callable) -> None:
    @_function(name, 1, 255)
    def _make(book, args):
        def work(h):
            found = []
            for a in args:
                if a.area is not None:  # text and blanks in cells don't count
                    area = a.area(h)
                    given = [value(area[0].cell(area[1], area[2]), book.wb.date1904)] if not a.many else book.values(area)
                    given = [v for v in given if v is not None and not isinstance(v, str)]
                else:
                    given = [a.get(h)]
                for v in given:
                    v = truth(v)
                    if type(v) is Error:
                        return v
                    found.append(v)
            return result(found) if found else VALUE
        return work


_logical("AND", all)
_logical("OR", any)
_logical("XOR", lambda found: sum(found) % 2 == 1)


@_plain("NOT", 1, kinds="b")
def _not(v):
    return not v


@_function("TRUE", 0)
def _true(_book, _args):
    return lambda _h: True


@_function("FALSE", 0)
def _false(_book, _args):
    return lambda _h: False


def _is(name: str, test: Callable) -> None:
    @_function(name, 1)
    def _make(_book, args):
        get = _single(args[0]).get
        return lambda h: test(get(h))


_is("ISBLANK", lambda v: v is None)
_is("ISNUMBER", lambda v: type(v) is float)
_is("ISTEXT", lambda v: isinstance(v, str))
_is("ISNONTEXT", lambda v: not isinstance(v, str))
_is("ISLOGICAL", lambda v: isinstance(v, bool))
_is("ISERROR", lambda v: type(v) is Error)
_is("ISERR", lambda v: type(v) is Error and v is not NA)
_is("ISNA", lambda v: v is NA)


@_function("ISFORMULA", 1)
def _isformula(_book, args):
    a = _single(args[0])
    if a.area is None:
        raise Unworked("ISFORMULA of a value")

    def work(h):
        sheet, r, c, _r, _c = a.area(h)
        cell = sheet.cell(r, c)
        return cell is not None and bool(cell.formula)
    return work


# numbers


def _to_digits(x: float, digits: float, how: str) -> float:
    n = int(digits)
    if n > 300 or x == 0:
        return x
    if n < -300:
        return 0.0
    return float(Decimal(repr(near(x))).quantize(Decimal(1).scaleb(-n), rounding=how)) if abs(x) < 1e15 else x


def _stepped(x: float, step: float, how: Callable):
    if x == 0 or step == 0:
        return 0.0 if x == 0 or how is math.ceil else DIV
    if x > 0 > step:
        return NUM
    return finite(how(near(x / step)) * step)


_plain("ABS", 1, kinds="n")(abs)
_plain("SIGN", 1, kinds="n")(lambda x: float((x > 0) - (x < 0)))
_plain("INT", 1, kinds="n")(lambda x: float(math.floor(near(x))))
_plain("SQRT", 1, kinds="n")(lambda x: math.sqrt(x) if x >= 0 else NUM)
_plain("POWER", 2, kinds="n")(lambda x, y: _arithmetic("^", x, y))
_plain("PI", 0, kinds="n")(lambda: math.pi)
_plain("MOD", 2, kinds="n")(lambda x, y: finite(x - y * math.floor(x / y)) if y else DIV)
_plain("ROUND", 2, kinds="n")(lambda x, n: _to_digits(x, n, ROUND_HALF_UP))
_plain("ROUNDUP", 2, kinds="n")(lambda x, n: _to_digits(x, n, ROUND_CEILING if x > 0 else ROUND_FLOOR))
_plain("ROUNDDOWN", 2, kinds="n")(lambda x, n: _to_digits(x, n, ROUND_DOWN))
_plain("TRUNC", 1, 2, kinds="n")(lambda x, n=0.0: _to_digits(x, n, ROUND_DOWN))
_plain("FLOOR", 2, kinds="n")(lambda x, y: _stepped(x, y, math.floor))
_plain("CEILING", 2, kinds="n")(lambda x, y: _stepped(x, y, math.ceil))
_plain("ISEVEN", 1, kinds="n")(lambda x: int(x) % 2 == 0)
_plain("ISODD", 1, kinds="n")(lambda x: int(x) % 2 == 1)


# text


_plain("LEN", 1, kinds="t")(lambda s: float(len(s.encode("utf-16-le", "surrogatepass")) // 2))
_plain("LEFT", 1, 2, kinds="tn")(lambda s, n=1.0: s[:int(n)] if n >= 0 else VALUE)
_plain("RIGHT", 1, 2, kinds="tn")(lambda s, n=1.0: (s[-int(n):] if int(n) else "") if n >= 0 else VALUE)
_plain("MID", 3, kinds="tn")(lambda s, at, n: s[int(at) - 1:int(at) - 1 + int(n)] if at >= 1 and n >= 0 else VALUE)
_plain("UPPER", 1, kinds="t")(lambda s: s.upper())
_plain("LOWER", 1, kinds="t")(lambda s: s.lower())
_plain("TRIM", 1, kinds="t")(lambda s: re.sub(" +", " ", s).strip(" "))
_plain("EXACT", 2, kinds="t")(lambda a, b: a == b)
_plain("CONCATENATE", 1, 255, kinds="t")(lambda *parts: "".join(parts)[:MAX_TEXT + 1])
_plain("VALUE", 1, kinds="v")(lambda v: VALUE if isinstance(v, bool) else number(v))


@_plain("FIND", 2, 3, kinds="ttn")
def _find(sought, s, at=1.0):
    k = s.find(sought, int(at) - 1) if 1 <= at <= len(s) + 1 else -1
    return float(k + 1) if k >= 0 else VALUE


@_plain("SEARCH", 2, 3, kinds="ttn")
def _search(sought, s, at=1.0):
    m = wildcards(sought).search(s, int(at) - 1) if 1 <= at <= len(s) + 1 else None
    return float(m.start() + 1) if m else VALUE


@_plain("SUBSTITUTE", 3, kinds="t")
def _substitute(s, old, new):
    if len(s) * max(len(new), 1) > 10 * MAX_TEXT:
        return VALUE
    return s.replace(old, new) if old else s


@lru_cache(maxsize=256)
def wildcards(said: str) -> re.Pattern:
    """Text with ? for a character, * for any, ~ before one meant as it is."""
    out, k = [], 0
    while k < len(said):
        ch = said[k]
        if ch == "~" and k + 1 < len(said):
            k += 1
            out.append(re.escape(said[k]))
        elif ch == "*":
            if out[-1:] != [".*"]:
                out.append(".*")
        else:
            out.append("." if ch == "?" else re.escape(ch))
        k += 1
    if out.count(".*") > 8:
        raise Unworked("too many places to look")
    return re.compile("".join(out), re.IGNORECASE | re.DOTALL)


# dates


def _dated(name: str, part: Callable) -> None:
    @_function(name, 1)
    def _make(book, args):
        get = _single(args[0]).get

        def work(h):
            x = number(get(h))
            if type(x) is Error:
                return x
            if not 0 <= x < 2_958_466:
                return NUM
            if not book.wb.date1904 and x < 1:  # 0 January 1900
                return {"YEAR": 1900.0, "MONTH": 1.0, "DAY": 0.0}[name]
            if not book.wb.date1904 and int(x) == 60:  # the 29 February 1900 only Excel knows
                return {"YEAR": 1900.0, "MONTH": 2.0, "DAY": 29.0}[name]
            return float(part(serial_to_datetime(math.floor(x), book.wb.date1904)))
        return work


_dated("YEAR", lambda d: d.year)
_dated("MONTH", lambda d: d.month)
_dated("DAY", lambda d: d.day)


@_function("TODAY", 0)
def _today(book, _args):
    day = float(math.floor(book.now))
    return lambda _h: day


@_function("NOW", 0)
def _now(book, _args):
    return lambda _h: book.now


@_function("DATE", 3)
def _date(book, args):
    gets = [_single(a).get for a in args]

    def work(h):
        given = [number(get(h)) for get in gets]
        for v in given:
            if type(v) is Error:
                return v
        if max(map(abs, given)) > 1e6:
            return NUM
        y, m, d = (math.floor(v) for v in given)
        y += 1900 if 0 <= y < 1900 else 0
        y, m = y + (m - 1) // 12, (m - 1) % 12
        if not 1900 <= y <= 9999:
            return NUM
        x = datetime_to_serial(naive(y, m + 1, 1), book.wb.date1904) + d - 1
        return float(x) if 0 <= x < 2_958_466 else NUM
    return work


def _months_on(name: str, day: Callable) -> None:
    @_function(name, 2)
    def _make(book, args):
        gets = [_single(a).get for a in args]

        def work(h):
            x, months = (number(get(h)) for get in gets)
            if type(x) is Error or type(months) is Error:
                return x if type(x) is Error else months
            if not 0 <= x < 2_958_466 or abs(months) > 120_000:
                return NUM
            d = serial_to_datetime(math.floor(x), book.wb.date1904)
            y, m, today = (d.year, d.month, d.day) if x >= 1 or book.wb.date1904 else (1900, 1, 0)  # a blank: 0 January 1900
            count = y * 12 + m - 1 + int(months)
            y, m = divmod(count, 12)
            if not 1900 <= y <= 9999:
                return NUM
            return float(datetime_to_serial(naive(y, m + 1, 1), book.wb.date1904) + day(today, calendar.monthrange(y, m + 1)[1]) - 1)
        return work


_months_on("EDATE", min)
_months_on("EOMONTH", lambda _day, last: last)


@_function("WEEKDAY", 1, 2)
def _weekday(book, args):
    get = _single(args[0]).get
    how = _single(args[1]).get if len(args) > 1 else lambda _h: 1.0

    def work(h):
        x, kind = number(get(h)), number(how(h))
        if type(x) is Error or type(kind) is Error:
            return x if type(x) is Error else kind
        if not 0 <= x < 2_958_466:
            return NUM
        sunday = (math.floor(x) + (1462 if book.wb.date1904 else 0) - 1) % 7  # 0: a Sunday
        kind = int(kind)
        if kind == 3:
            return float((sunday - 1) % 7)
        first = {1: 0, 2: 1}.get(kind, kind - 10 if 11 <= kind <= 17 else None)  # the day counted as 1
        return NUM if first is None else float((sunday - first) % 7 + 1)
    return work


# ranges


def _edge(name: str, at: int) -> None:
    @_function(name, 0, 1)
    def _make(_book, args):
        if not args:
            return lambda h: float(h[at] + 1)
        a = _single(args[0])
        if a.area is None:
            raise Unworked(f"{name} of a value")
        return lambda h: float(a.area(h)[1 + at] + 1)


_edge("ROW", 0)
_edge("COLUMN", 1)


def _extent(name: str, at: int) -> None:
    @_function(name, 1)
    def _make(_book, args):
        a = args[0]
        if a.area is None:
            raise Unworked(f"{name} of a value")

        def work(h):
            area = a.area(h)
            return float(area[3 + at] - area[1 + at] + 1)
        return work


_extent("ROWS", 0)
_extent("COLUMNS", 1)


def _over(name: str, result: Callable) -> None:
    """A function of all the numbers its arguments give: in cells only what is a number counts."""
    @_function(name, 1, 255)
    def _make(book, args):
        def work(h):
            found = []
            for a in args:
                if a.area is not None:
                    for v in book.values(a.area(h)):
                        if type(v) is Error:
                            return v
                        if type(v) is float:
                            found.append(v)
                else:
                    v = number(a.get(h))
                    if type(v) is Error:
                        return v
                    found.append(v)
            try:
                return result(found)
            except OverflowError:
                return NUM
        return work


_over("SUM", lambda n: finite(math.fsum(n)))
_over("MIN", lambda n: min(n, default=0.0))
_over("MAX", lambda n: max(n, default=0.0))
_over("AVERAGE", lambda n: finite(math.fsum(n) / len(n)) if n else DIV)


def _median(n: list):
    if not n:
        return NUM
    n = sorted(n)
    k = len(n) // 2
    return n[k] if len(n) % 2 else finite((n[k - 1] + n[k]) / 2)


_over("MEDIAN", _median)


def _ranked(name: str, last: bool) -> None:
    @_function(name, 2)
    def _make(book, args):
        a, get = args[0], _single(args[1]).get
        if a.area is None:
            raise Unworked(f"{name} of a value")

        def work(h):
            k = number(get(h))
            if type(k) is Error:
                return k
            given = book.values(a.area(h))
            wrong = next((v for v in given if type(v) is Error), None)
            if wrong is not None:
                return wrong
            n = sorted((v for v in given if type(v) is float), reverse=last)
            k = math.ceil(k)
            return n[k - 1] if 1 <= k <= len(n) else NUM
        return work


_ranked("LARGE", last=True)
_ranked("SMALL", last=False)


@_function("COUNT", 1, 255)
def _count(book, args):
    def work(h):
        n = 0
        for a in args:
            if a.area is not None:
                n += sum(type(v) is float for v in book.values(a.area(h)))
            else:
                n += type(number(a.get(h))) is float
        return float(n)
    return work


@_function("COUNTA", 1, 255)
def _counta(book, args):
    return lambda h: float(sum(len(book.values(a.area(h))) if a.area is not None else 1 for a in args))


@_function("COUNTBLANK", 1)
def _countblank(book, args):
    a = args[0]
    if a.area is None:
        raise Unworked("COUNTBLANK of a value")

    def work(h):
        area = a.area(h)
        return float((area[3] - area[1] + 1) * (area[4] - area[2] + 1) - sum(v != "" for v in book.values(area)))
    return work


_CRITERION = re.compile(r"(<=|>=|<>|<|>|=)?(.*)", re.DOTALL)


def _criterion(said) -> tuple:
    """(how it compares, with what, the pattern of its text when that has * or ?) of what COUNTIF and its like look for."""
    if said is None:
        return "=", 0.0, None
    if not isinstance(said, str):
        return "=", said, None
    op, rest = _CRITERION.fullmatch(said).groups()
    if rest.upper() in ERRORS:
        return op or "=", ERRORS[rest.upper()], None
    if _NUMERIC.fullmatch(rest):
        return op or "=", float(rest), None
    if rest.lower() in ("true", "false"):
        return op or "=", rest.lower() == "true", None
    if rest and op in (None, "=", "<>"):
        return op or "=", rest, wildcards(rest) if any(ch in rest for ch in "*?~") else None
    return op or "", rest, None


def _meets(v, op: str, sought, pattern) -> bool:
    """Whether a cell's value is what a criterion looks for. A blank cell (None) is only asked where several ranges are."""
    if type(v) is Error or type(sought) is Error:
        return (v is sought) == (op != "<>") and op in ("=", "<>")
    if sought == "" and isinstance(sought, str):  # "": blank or empty; "=": blank; "<>": not blank
        return {"": v is None or v == "", "=": v is None, "<>": v is not None}.get(op, False)
    if op == "<>":
        return not _meets(v, "=", sought, pattern)
    if v is None:
        return False
    if pattern is not None:
        return isinstance(v, str) and pattern.fullmatch(v) is not None
    if op == "=":
        return _alike(v) == _alike(sought)
    return order(v)[0] == order(sought)[0] and compare(v, op, sought)


def _size(area: tuple) -> int:
    return (area[3] - area[1] + 1) * (area[4] - area[2] + 1)


@_function("COUNTIF", 2)
def _countif(book, args):
    a, get = args[0], _single(args[1]).get
    if a.area is None:
        raise Unworked("COUNTIF of a value")

    def work(h):
        said = get(h)
        area = a.area(h)
        op, sought, pattern = _criterion(said)
        if op == "=" and pattern is None and sought != "":
            return float(book.alike(area)[_alike(sought)])
        given = book.values(area)
        n = sum(_meets(v, op, sought, pattern) for v in given)
        if _meets(None, op, sought, pattern):
            n += _size(area) - len(given)
        return float(n)
    return work


def _chosen(book, pairs: list, h):
    """The cells, as places inside their ranges, where every (range, criterion) is met; an Error for ranges of unlike size."""
    tests = []
    for a, get in pairs:
        said = get(h)
        area = a.area(h)
        tests.append((area, _criterion(said)))
    shape = {(t[0][3] - t[0][1], t[0][4] - t[0][2]) for t in tests}
    if len(shape) != 1:
        return VALUE
    found = None
    for area, (op, sought, pattern) in sorted(tests, key=lambda t: _meets(None, *t[1])):
        if found is None:
            if _meets(None, op, sought, pattern):
                raise Unworked("blank cells counted over several ranges")
            found = [(r - area[1], c - area[2]) for r, c, cell in book.cells(area) if _meets(value(cell, book.wb.date1904), op, sought, pattern)
                     and (cell.value is not None)]
        else:
            book.visit(len(found))
            found = [(r, c) for r, c in found
                     if _meets(value(area[0].cell(area[1] + r, area[2] + c), book.wb.date1904), op, sought, pattern)]
    return found


def _pairs(name: str, args: list) -> list:
    if len(args) % 2 or any(a.area is None for a in args[::2]):
        raise Unworked(f"{name} of a value")
    return [(a, _single(b).get) for a, b in zip(args[::2], args[1::2], strict=True)]


@_function("COUNTIFS", 2, 254)
def _countifs(book, args):
    pairs = _pairs("COUNTIFS", args)

    def work(h):
        found = _chosen(book, pairs, h)
        return found if type(found) is Error else float(len(found))
    return work


def _sum_where(book, of: _Part, pairs: list, h):
    found = _chosen(book, pairs, h)
    if type(found) is Error:
        return found
    sheet, r1, c1, _r2, _c2 = of.area(h)
    book.visit(len(found))
    given = [value(sheet.cell(r1 + r, c1 + c), book.wb.date1904) for r, c in found]
    wrong = next((v for v in given if type(v) is Error), None)
    return finite(math.fsum(v for v in given if type(v) is float)) if wrong is None else wrong


@_function("SUMIF", 2, 3)
def _sumif(book, args):
    pairs = _pairs("SUMIF", args[:2])
    of = args[-1] if len(args) == 3 else args[0]
    if of.area is None:
        raise Unworked("SUMIF of a value")
    return lambda h: _sum_where(book, of, pairs, h)


@_function("SUMIFS", 3, 255)
def _sumifs(book, args):
    pairs = _pairs("SUMIFS", args[1:])
    if args[0].area is None:
        raise Unworked("SUMIFS of a value")
    return lambda h: _sum_where(book, args[0], pairs, h)


@_function("MATCH", 2, 3)
def _match(book, args):
    get, a = _single(args[0]).get, args[1]
    how = _single(args[2]).get if len(args) > 2 else lambda _h: 1.0
    if a.area is None:
        raise Unworked("MATCH in a value")

    def work(h):
        said, kind = get(h), number(how(h))
        if type(said) is Error or type(kind) is Error:
            return said if type(said) is Error else kind
        area = a.area(h)
        if said is None or area[1] != area[3] and area[2] != area[4]:
            return NA
        line = book.line(area)
        at = line.exact(said) if kind == 0 else line.nearest(said, down=kind < 0)
        return NA if at is None else float(at + 1)
    return work


def _lookup(name: str, across: bool) -> None:
    @_function(name, 3, 4)
    def _make(book, args):
        get, a, which = _single(args[0]).get, args[1], _single(args[2]).get
        close = _single(args[3]).get if len(args) > 3 else lambda _h: True
        if a.area is None:
            raise Unworked(f"{name} in a value")

        def work(h):
            said, k, near_enough = get(h), number(which(h)), truth(close(h))
            wrong = next((v for v in (said, k, near_enough) if type(v) is Error), None)
            if wrong is not None:
                return wrong
            sheet, r1, c1, r2, c2 = a.area(h)
            k = math.floor(k)
            if k < 1:
                return VALUE
            if k > (r2 - r1 if across else c2 - c1) + 1:
                return REF
            if said is None:
                return NA
            line = book.line((sheet, r1, c1, r1, c2) if across else (sheet, r1, c1, r2, c1))
            at = line.nearest(said) if near_enough else line.exact(said)
            if at is None:
                return NA
            return value(sheet.cell(r1 + k - 1, c1 + at) if across else sheet.cell(r1 + at, c1 + k - 1), book.wb.date1904)
        return work


_lookup("VLOOKUP", across=False)
_lookup("HLOOKUP", across=True)


@_function("INDEX", 2, 3)
def _index(book, args):
    a, gets = args[0], [_single(x).get for x in args[1:]]
    if a.area is None:
        raise Unworked("INDEX in a value")
    # nothing or 0 names a whole row or column
    whole = any(x is _OMITTED or x.constant == 0 and not isinstance(x.constant, str) for x in args[1:])

    def place(h) -> tuple:
        sheet, r1, c1, r2, c2 = a.area(h)
        said = []
        for get in gets:
            v = number(get(h))
            if type(v) is Error:
                raise Nowhere(v)
            said.append(math.trunc(v))
        if min(said) < 0:
            raise Nowhere(VALUE)
        if len(said) == 1:
            if r1 != r2 and c1 != c2:
                raise Unworked("INDEX with a row and no column")  # a whole row, or #REF! before Excel 365
            said = [1, said[0]] if r1 == r2 else [said[0], 1]
            if r1 == r2 and c1 == c2 and said[1] == 0:
                said = [1, 1]
        r, c = said
        if r > r2 - r1 + 1 or c > c2 - c1 + 1:
            raise Nowhere(REF)
        return sheet, r1 + r - 1 if r else r1, c1 + c - 1 if c else c1, r1 + r - 1 if r else r2, c1 + c - 1 if c else c2

    def get(h):
        try:
            sheet, r1, c1, r2, c2 = place(h)
        except Nowhere as e:
            return e.error
        if r1 != r2 or c1 != c2:
            raise Unworked("a range where one value belongs")
        return value(sheet.cell(r1, c1), book.wb.date1904)
    return _Part(get, place, many=whole, found=True)


_SUBTOTAL = re.compile(r"\b(?:SUBTOTAL|AGGREGATE)\s*\(", re.IGNORECASE)


def _spread(n: list, of_all: bool):
    """The variance."""
    if len(n) < (1 if of_all else 2):
        return DIV
    mean = math.fsum(x / len(n) for x in n)
    return finite(math.fsum((x - mean) ** 2 for x in n) / (len(n) - (not of_all)))


def _rooted(x):
    return x if type(x) is Error else math.sqrt(x)


_TOTALS = {1: lambda n: finite(math.fsum(n) / len(n)) if n else DIV, 4: lambda n: max(n, default=0.0), 5: lambda n: min(n, default=0.0),
           6: lambda n: finite(math.prod(n)) if n else 0.0, 7: lambda n: _rooted(_spread(n, False)), 8: lambda n: _rooted(_spread(n, True)),
           9: lambda n: finite(math.fsum(n)), 10: lambda n: _spread(n, False), 11: lambda n: _spread(n, True)}


def _shown_values(book, area: tuple, by_hand: bool) -> list:
    """The values SUBTOTAL takes from an area: not those of other subtotals nor of rows a filter hides; by_hand: nor of rows
    hidden otherwise."""
    key = (id(area[0]), *area[1:], by_hand)
    found = book.totals.get(key)
    if found is None:
        sheet = area[0]
        f = sheet.autofilter
        last = f.ref[2] if f is not None and any(c.values or c.blank or c.custom or c.top for c in f.columns) else -1
        found = []
        for r, _c, cell in book.cells(area):
            if sheet.hides(r) and (by_hand or last >= 0 and f.ref[0] < r <= last):
                continue
            v = value(cell, book.wb.date1904)
            if v is not None and not (cell.formula and _SUBTOTAL.search(cell.formula)):
                found.append(v)
        if len(book.totals) < 1000:
            book.totals[key] = found
    else:
        book.visit(len(found))
    return found


@_function("SUBTOTAL", 2, 255)
def _subtotal(book, args):
    which, areas = _single(args[0]).get, args[1:]
    if any(a.area is None for a in areas):
        raise Unworked("SUBTOTAL of a value")

    def work(h):
        kind = number(which(h))
        if type(kind) is Error:
            return kind
        kind = math.trunc(kind)
        by_hand = kind > 100
        kind -= 100 * by_hand
        if not 1 <= kind <= 11:
            return VALUE
        given = [v for a in areas for v in _shown_values(book, a.area(h), by_hand)]
        if kind == 3:
            return float(len(given))
        if kind != 2:
            wrong = next((v for v in given if type(v) is Error), None)
            if wrong is not None:
                return wrong
        numbers = [v for v in given if type(v) is float]
        try:
            return float(len(numbers)) if kind == 2 else _TOTALS[kind](numbers)
        except OverflowError:
            return NUM
    return work
