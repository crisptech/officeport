"""What a binary worksheet ([MS-XLSB]) holds beside its cells, into the model SpreadsheetML's reader fills: comments
(their own part, BrtBeginComment and its kin), data validation (BrtDVal, BrtDVal14, BrtDValList), the autofilter and sort
state (BrtBeginAFilter, BrtBeginSortState), sheet protection (BrtSheetProtection, BrtSheetProtectionIso) and manual page
breaks (BrtBrk). Records between BrtACBegin and BrtACEnd or BrtFRTBegin and BrtFRTEnd are read like any other, each once.
A damaged record leaves its item out and names it; it never stops the workbook from being read.

`buf` and `records` come from the reader: a cursor over a record's payload, and the records of a part."""

from __future__ import annotations

import base64
import struct

from ..errors import OfficeportError
from . import filters, notes, protection, validation
from .model import MAX_COLS, MAX_ROWS, AutoFilter, FilterColumn, Note, Protection, Sheet, Sort, Validation, Workbook

_BAD = (OfficeportError, struct.error, IndexError, KeyError, ValueError, OverflowError, UnicodeError)

PROTECTION, PROTECTION_ISO = 535, 678
DVAL, DVAL14, DVAL_LIST = 64, 1053, 681
BEGIN_AFILTER, END_AFILTER, BEGIN_COLUMN, END_COLUMN, BEGIN_FILTERS, FILTER = 161, 162, 163, 164, 165, 167
COLOR_FILTER, ICON_FILTER, TOP10, DYNAMIC, CUSTOM, DATE_GROUP = 168, 169, 170, 171, 174, 175
BEGIN_SORT, END_SORT, SORT_KEY, SORT_KEY14 = 530, 531, 532, 1152
BEGIN_ROW_BREAKS, END_ROW_BREAKS, BEGIN_COL_BREAKS, END_COL_BREAKS, BREAK = 392, 393, 394, 395, 396
AUTHOR, BEGIN_COMMENT, END_COMMENT, COMMENT_TEXT = 632, 635, 636, 637
MAX_BREAKS = 1026
MAX_HASH, MAX_SPINS = 1024, 10_000_000  # of a password: bytes of a hash or salt, rounds

RECORDS = frozenset((PROTECTION, PROTECTION_ISO, DVAL, DVAL14, DVAL_LIST, SORT_KEY14, BEGIN_AFILTER, END_AFILTER, BEGIN_COLUMN, END_COLUMN, BEGIN_FILTERS, FILTER,
                     COLOR_FILTER, ICON_FILTER, TOP10, DYNAMIC, CUSTOM, DATE_GROUP, BEGIN_SORT, SORT_KEY,
                     END_SORT, BEGIN_ROW_BREAKS, END_ROW_BREAKS, BEGIN_COL_BREAKS, END_COL_BREAKS, BREAK))

_SIGNS = {1: "lessThan", 2: "equal", 3: "lessThanOrEqual", 4: "greaterThan", 5: "notEqual", 6: "greaterThanOrEqual"}


def _range(b) -> tuple | None:
    """An RfX as (first row, first column, last row, last column), None when it is no range of a sheet."""
    r1, r2, c1, c2 = b.u32(), b.u32(), b.u32(), b.u32()
    return (r1, c1, r2, c2) if r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS else None


def _ranges(b, count: int) -> tuple:
    """count RfX, all read (what follows them comes after the last), no more kept than a rule takes."""
    raw = b.take(16 * max(count, 0))
    found = (struct.unpack_from("<IIII", raw, 16 * k) for k in range(min(len(raw) // 16, validation.MAX_RANGES + 1)))
    return tuple((r1, c1, r2, c2) for r1, r2, c1, c2 in found if r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS)


def frt_header(b) -> tuple[tuple, list]:
    """An FRTHeader in front of a future record: (the ranges it names, its formulas as (rgce, rgcb))."""
    flags = b.u32()
    if flags & 8:
        raise ValueError("a relationship, which none of the records read here has")
    if flags & 1:
        b.take(20 * b.u32())  # references: bits and an RfX each
    ranges: tuple = ()
    if flags & 2:
        for _ in range(b.u32()):
            b.u32()
            ranges += _ranges(b, b.i32())
    formulas = []
    if flags & 4:
        for _ in range(b.u32()):
            b.u32()
            cce, cb = b.u32(), b.u32()  # unlike a cell's formula, both sizes come first
            formulas.append((b.take(cce), b.take(cb)))
    return ranges, formulas


class Kept:
    """One sheet part's records, fed in order. formula: (rgce, rgcb, row, column) -> text."""

    def __init__(self, sheet: Sheet, wb: Workbook, buf, formula):
        self.sheet, self.wb, self.buf, self.formula = sheet, wb, buf, formula
        self.filter: AutoFilter | None = None
        self.column: FilterColumn | None = None
        self.sort: Sort | None = None
        self.keys: list = []
        self.listed: str | None = None  # BrtDValList: the list of the next rule
        self.hashed: tuple | None = None  # BrtSheetProtectionIso's password
        self.conditions = 0  # custom filter records of the column
        self.breaks: list | None = None
        self.row_breaks: list = []
        self.col_breaks: list = []

    def feed(self, rt: int, payload: bytes) -> None:
        b = self.buf(payload)
        try:
            if rt == DVAL:
                self._validation(b)
            elif rt == DVAL14:
                self._validation14(b)
            elif rt == DVAL_LIST:
                self.listed = b.wstr()
            elif rt == PROTECTION:
                self._protection(b)
            elif rt == PROTECTION_ISO:
                self._protection_iso(b)
            elif rt == BREAK:
                self._break(b)
            elif rt in (BEGIN_ROW_BREAKS, BEGIN_COL_BREAKS):
                self.breaks = self.row_breaks if rt == BEGIN_ROW_BREAKS else self.col_breaks
            elif rt in (END_ROW_BREAKS, END_COL_BREAKS):
                self.breaks = None
            elif rt == BEGIN_SORT:
                self._sort(b)
            elif rt in (SORT_KEY, SORT_KEY14):
                self._key(b)
            elif rt == END_SORT:
                self._end_sort()
            else:
                self._filtering(rt, b)
        except _BAD:
            self.wb.note(validation.LEFT_OUT if rt in (DVAL, DVAL14, DVAL_LIST) else
                         protection.LEFT_OUT if rt in (PROTECTION, PROTECTION_ISO) else
                         "Manual page breaks left out" if rt == BREAK else filters.LEFT_OUT)

    def finish(self) -> None:
        """The sheet's breaks; a filter or sort that was cut off before its end is kept as far as it was read."""
        self._end_filter()
        self._end_sort()
        for name, limit, found in (("row_breaks", MAX_ROWS, self.row_breaks), ("col_breaks", MAX_COLS, self.col_breaks)):
            if found:
                setattr(self.sheet.page, name, tuple(sorted({i for i in found if 0 < i < limit}))[:MAX_BREAKS])

    def _break(self, b) -> None:
        at = b.u32()
        b.take(8)
        if b.u32() and self.breaks is not None:  # fMan
            self.breaks.append(at)

    # ---- data validation

    def _validation(self, b) -> None:
        listed, self.listed = self.listed, None
        flags = b.u32()
        ranges = _ranges(b, b.u32())
        said = [b.wstr(nullable=True) or "" for _ in range(4)]
        tokens = []
        for _ in range(2):
            rgce = b.take(b.u32())
            tokens.append((rgce, b.take(b.u32())))
        self._add_rule(flags, ranges, said, tokens, listed)

    def _validation14(self, b) -> None:
        listed, self.listed = self.listed, None
        ranges, formulas = frt_header(b)
        flags = b.u32()
        said = [b.wstr(nullable=True) or "" for _ in range(4)]
        none = (b"", b"")
        tokens = [formulas[0] if flags & 1 << 24 and formulas else none,
                  formulas[-1] if flags & 1 << 25 and formulas else none]
        self._add_rule(flags, ranges, said, tokens, listed)

    def _add_rule(self, flags: int, ranges: tuple, said: list, tokens: list, listed: str | None) -> None:
        error_title, error, prompt_title, prompt = said
        if not ranges:
            return
        kind, op = validation.TYPES[flags & 15], validation.OPERATORS[flags >> 20 & 15]
        style = validation.STYLES[flags >> 4 & 7]
        at = validation.first(ranges)
        one = two = ""
        if listed is not None:
            one = listed.removeprefix("=")
        if kind != "none" and (listed is not None or tokens[0][0]):
            one = one if listed is not None else self.formula(*tokens[0], *at)
            if kind == "list" and one.startswith('"') and "\0" in one:  # items typed out, apart by nulls
                items = one[1:-1].split("\0")
                if any("," in x for x in items):
                    self.wb.note(validation.COMMA)
                one = '"' + ",".join(items) + '"'
            if kind not in ("list", "custom") and op in ("between", "notBetween") and tokens[1][0]:
                two = self.formula(*tokens[1], *at)
        if flags >> 10 & 0xFF:
            self.wb.note(validation.INPUT_MODE)
        validation.add(self.wb, self.sheet, Validation(
            ranges, kind, op, one, two, bool(flags & 0x100), not flags & 0x200, bool(flags & 0x40000),
            bool(flags & 0x80000), style, prompt_title, prompt, error_title, error))

    # ---- protection

    def _protection(self, b) -> None:
        password = b.u16()
        allowed = self._allowed(b)
        if allowed is None:
            return
        hashed = (("password", f"{password:04X}"),) if password else ()
        keyed = bool(password)
        if self.hashed is not None and not password:  # the newer form's password, in the record before this one
            hashed, keyed = self.hashed, True
        self.sheet.protection = Protection(allowed, hashed, keyed)

    def _protection_iso(self, b) -> None:
        spins = b.u32()
        allowed = self._allowed(b)
        if allowed is None:
            return
        hashed, salt = b.take(b.u32()), b.take(b.u32())
        name = b.wstr(nullable=True) or ""
        if spins <= MAX_SPINS and len(hashed) <= MAX_HASH and len(salt) <= MAX_HASH and len(name) <= 64:
            self.hashed = (("algorithmName", name), ("hashValue", base64.b64encode(hashed).decode()),
                           ("saltValue", base64.b64encode(salt).decode()), ("spinCount", str(spins)))
        else:  # no hash that can be kept: protected, and the report says the password is gone
            self.hashed = ()
        self.sheet.protection = Protection(allowed, self.hashed, True)

    @staticmethod
    def _allowed(b) -> frozenset | None:
        """fLocked and the fifteen flags after it, each set where the thing is allowed; None: not switched on."""
        if not b.u32():
            return None
        flags = [b.u32() for _ in protection.ACTIONS]
        return frozenset(name for name, said in zip(protection.ACTIONS, flags, strict=True) if said)

    # ---- the autofilter

    def _filtering(self, rt: int, b) -> None:
        if rt == BEGIN_AFILTER:
            self._end_filter()
            ref = _range(b)
            if ref is None:
                self.wb.note(filters.LEFT_OUT)
            else:
                self.filter = AutoFilter(ref)
        elif self.filter is None:
            return
        elif rt == END_AFILTER:
            self._end_filter()
        elif rt == BEGIN_COLUMN:
            col, flags = b.u32(), b.u16()
            ref = self.filter.ref
            if col > ref[3] - ref[1]:
                self.wb.note(filters.CRITERIA)
            else:
                self.column, self.conditions = FilterColumn(col, button=not flags & 3), 0
        elif self.column is None:
            return
        elif rt == END_COLUMN:
            self._end_column()
        elif rt == BEGIN_FILTERS:
            self.column.blank = bool(b.u32())
        elif rt == FILTER:
            if len(self.column.values) < filters.MAX_VALUES:
                self.column.values += (b.wstr() or "",)
        elif rt == TOP10:
            flags, n = b.u8(), b.f64()
            if abs(n) < 1e300:  # not a NaN either
                self.column.top = (bool(flags & 1), bool(flags & 2), n)
        elif rt == CUSTOM:
            self.conditions += 1
            self._custom(b)
        elif rt in (COLOR_FILTER, ICON_FILTER, DYNAMIC, DATE_GROUP):
            self.wb.note(filters.CRITERIA)

    def _custom(self, b) -> None:
        kind, sign = b.u8(), b.u8()
        number = b.take(8)
        if kind == 4:
            value = struct.unpack("<d", number)[0]
            value = filters._text(value)
        elif kind == 6:
            value = b.wstr() or ""
        elif kind == 8 and not number[1]:
            value = "TRUE" if number[0] else "FALSE"
        elif kind in (0x0C, 0x0E):  # all blanks, all but them
            value, sign = ("", 2) if kind == 0x0C else (" ", 5)
        else:
            self.wb.note(filters.CRITERIA)
            return
        if len(self.column.custom) < 2:
            self.column.custom += ((_SIGNS[sign], value),)

    def _end_column(self) -> None:
        c = self.column
        if c is not None and self.conditions > 1:  # whether both must hold or one is unsure in the specification
            self.wb.note(filters.CRITERIA)
            c.custom = ()
        if c is not None and (c.values or c.blank or c.custom or c.top or not c.button):
            self.filter.columns.append(c)
        self.column = None

    def _end_filter(self) -> None:
        self._end_column()
        if self.filter is not None:
            self.sheet.autofilter = self.filter
        self.filter = None

    # ---- the sort state

    def _sort(self, b) -> None:
        flags = b.u16()
        ref = _range(b)
        self.keys = []
        if ref is None:
            self.wb.note(filters.LEFT_OUT)
            return
        self.sort = Sort(ref, (), bool(flags & 2), bool(flags & 1))

    def _key(self, b) -> None:
        if self.sort is None:
            return
        flags = b.u16()
        rng = _range(b)
        by = flags >> 1 & 0x0F  # 0: by the cells' values
        b.take(8)
        listed = b.wstr(nullable=True)  # a list of its own that gives the order
        if rng is None or by or listed:
            self.wb.note(filters.SORT_BY)
        if rng is not None and not by and len(self.keys) < filters.MAX_KEYS:
            self.keys.append((rng, bool(flags & 1)))

    def _end_sort(self) -> None:
        if self.sort is None:
            return
        self.sort.keys = tuple(self.keys)
        kept = self.filter or self.sheet.autofilter
        if kept is not None and (kept is self.filter or _within(self.sort.ref, kept.ref)):
            kept.sort = self.sort
        else:
            self.sheet.sort = self.sort
        self.sort = None


def _within(inner: tuple, outer: tuple) -> bool:
    return (outer[0] <= inner[0] and outer[1] <= inner[1] and inner[2] <= outer[2] and inner[3] <= outer[3])


# ---- comments

def comments(pkg, part: str, sheet: Sheet, wb: Workbook, records, buf, runs_of) -> None:
    """The comments of the worksheet in `part`: its binary comments part, the threads (XML, as in .xlsx) and the VML
    drawing that says which are shown. runs_of(text, marks) gives a comment's runs."""
    rels = pkg.rels(part)
    if not rels:
        return
    found = {}
    for typ, target in rels.values():
        kind = typ.rsplit("/", 1)[-1]
        if kind in ("comments", "threadedComment", "vmlDrawing") and pkg.has(target):
            found[kind] = target
    if "comments" in found:
        try:
            _part(records(pkg.read(found["comments"])), sheet, wb, buf, runs_of)
        except _BAD:
            wb.note(notes.LEFT_OUT)
    if "threadedComment" in found:
        try:
            notes._threaded(pkg, found["threadedComment"], sheet, wb, _a1)
        except _BAD:
            wb.note(notes.LEFT_OUT)
    if "vmlDrawing" in found:
        try:
            notes._vml(pkg.read(found["vmlDrawing"]), sheet, wb)
        except _BAD:
            wb.note(notes.CONTROLS)


def _a1(ref: str) -> tuple | None:
    from .xlsx import parse_ref
    return parse_ref(ref)


def _part(found, sheet: Sheet, wb: Workbook, buf, runs_of) -> None:
    authors: list = []
    at = who = None
    for rt, payload in found:
        b = buf(payload)
        try:
            if rt == AUTHOR:
                authors.append(b.wstr() or "")
            elif rt == BEGIN_COMMENT:
                who = b.u32()
                rng = _range(b)
                at = rng[:2] if rng else None
                if at is None:
                    wb.note(notes.LEFT_OUT)
            elif rt == COMMENT_TEXT and at is not None:
                text, marks = b.rich()
                notes.add(wb, sheet, *at, Note(text, authors[who] if who < len(authors) else "",
                                               runs_of(text, marks) if marks else None))
            elif rt == END_COMMENT:
                at = None
        except _BAD:
            wb.note(notes.LEFT_OUT)
            at = None
