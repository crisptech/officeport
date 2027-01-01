"""Conditional formatting as the pages draw it (ECMA-376 Part 1, 18.3.1.10 cfRule, 18.3.1.18 conditionalFormatting).

    cond = Conditions(wb, sheet)
    look = cond.at(row, col)   # None, or what the rules that hold there add to the cell

Drawn: rules whose result follows from values alone (comparisons, text, blanks, errors, duplicates, top and bottom,
averages), formulas (compute.py says which), color scales, data bars and icon sets. Everything else is counted by
left_out(). The workbook is never changed."""

from __future__ import annotations

import math
from collections import Counter
from dataclasses import replace

from .compute import Book, Error, Here, TooMany, Unworked, compare, order, value, wildcards
from .icons import SETS
from .model import Border, Fill, Rule, Sheet, Style, Workbook
from .shown import general

_OPERATORS = {"lessThan": "<", "lessThanOrEqual": "<=", "equal": "=", "notEqual": "<>", "greaterThanOrEqual": ">=",
              "greaterThan": ">", "between": "between", "notBetween": "notBetween"}
_TEXT = ("containsText", "notContainsText", "beginsWith", "endsWith")
_PLAIN = ("containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors", "duplicateValues",
          "uniqueValues", "top10", "aboveAverage")
_CFVO = ("min", "max", "num", "percent", "percentile", "formula")
# autoMin and autoMax come from the Excel 2010 twin of a data bar: the lowest or highest number, but never past zero
_ENDS = ("min", "max", "autoMin", "autoMax")
# rules that are the formula they come with: Excel writes that of a period (last week, this month) too
_WORKED = ("expression", "timePeriod")
# rules that may hold for a cell with nothing in it
_ON_BLANKS = ("cellIs", "expression", "timePeriod", "containsBlanks", "notContainsErrors", "notContainsText")


def worked(said: str, book: Book) -> bool:
    """Whether a rule's formula can be worked out."""
    try:
        book.formula(said)
    except Unworked:
        return False
    return True


def drawn(rule: Rule, book: Book) -> bool:
    """Whether the pages draw this rule."""
    t = rule.type
    if t == "cellIs":
        op = _OPERATORS.get(rule.operator)
        need = 2 if op in ("between", "notBetween") else 1
        return op is not None and len(rule.formulas) >= need and all(worked(f, book) for f in rule.formulas[:need])
    if t in _WORKED:
        return bool(rule.formulas) and worked(rule.formulas[0], book)
    if t in _TEXT:
        return bool(rule.text)
    if t in ("colorScale", "dataBar"):
        counts = (2, 3) if t == "colorScale" else (2,)
        colors = len(rule.cfvo) if t == "colorScale" else 1
        kinds = _CFVO + _ENDS if t == "dataBar" else _CFVO
        return (len(rule.cfvo) in counts and len(rule.colors) == colors and None not in rule.colors
                and all(kind in kinds and (kind in _ENDS or worked(val, book)) for kind, val in rule.cfvo))
    if t == "iconSet":
        steps = len(SETS.get(rule.icon_set, ()))
        return (steps > 0 and len(rule.cfvo) == steps and len(rule.gte) == steps
                and (not rule.custom or len(rule.custom) == steps and all(map(_an_icon, rule.custom)))
                and all(kind in _CFVO and (kind in _ENDS or worked(val, book)) for kind, val in rule.cfvo))
    return t in _PLAIN


def _an_icon(spec: tuple) -> bool:
    name, number = spec
    return name == "NoIcons" or 0 <= number < len(SETS.get(name, ()))


def icon_step(x: float, points: list, gte: tuple) -> int:
    """The step of an icon set x falls in: the highest whose point it reaches (or passes), the first else."""
    for k in range(len(points) - 1, 0, -1):
        if x > points[k] or (gte[k] and x == points[k]):
            return k
    return 0


def left_out(sheet: Sheet, wb: Workbook) -> Counter:
    """The notes for the rules of a sheet that are not drawn, with how many."""
    notes: Counter = Counter()
    book = Book(wb, sheet)
    for ranges, rules in sheet.conditions:
        for rule in rules:
            if not ranges:
                notes["Conditional formatting with no readable cell range left out"] += 1
            elif not drawn(rule, book):
                notes[f"Conditional formatting rules of type {rule.type or 'unknown'} left out"] += 1
    for kind in sheet.extended_rules:
        notes[f"Conditional formatting rules of type {kind} (Excel 2010 extension) left out"] += 1
    return notes


def _percentile(numbers: list, share: float) -> float:
    """Between the two nearest of sorted numbers, as PERCENTILE does."""
    at = (len(numbers) - 1) * min(max(share, 0.0), 1.0)
    low = int(at)
    high = min(low + 1, len(numbers) - 1)
    return numbers[low] + (numbers[high] - numbers[low]) * (at - low)


def _mix(a: str, b: str, share: float) -> str:
    if not 0 <= share <= 1:  # numbers too far apart to tell
        share = 0.0
    return "".join(f"{round(int(a[i:i + 2], 16) * (1 - share) + int(b[i:i + 2], 16) * share):02X}" for i in (0, 2, 4))


def scale_color(x: float, points: list, colors: tuple) -> str:
    """The color of x on a scale of two or three points."""
    if x <= points[0]:
        return colors[0]
    for k in range(1, len(points)):
        if x <= points[k]:
            width = points[k] - points[k - 1]
            return _mix(colors[k - 1], colors[k], (x - points[k - 1]) / width) if width > 0 else colors[k]
    return colors[-1]


def _bar(rule: Rule, v: float, low: float, high: float) -> tuple:
    """Where a data bar lies in its cell and how it looks (see Look.bar)."""
    color, border = rule.colors[0], rule.bar_border
    if rule.axis in ("automatic", "middle") and low < 0:  # bars grow both ways from zero
        low, high = min(low, 0.0), max(high, 0.0)
        if rule.axis == "middle":
            axis, unit = 0.5, 0.5 / max(-low, high)
        else:
            axis, unit = -low / (high - low), 1 / (high - low)
        end = min(max(axis + min(max(v, low), high) * unit, 0.0), 1.0)
        if not 0 <= end <= 1 or not 0 <= axis <= 1:  # numbers too far apart to tell
            axis = end = 0.0
        if v < 0:
            color, border = rule.negative or color, rule.negative_border
        span, line = ((end, axis) if v < 0 else (axis, end)), (axis, rule.axis_color or "000000")
    else:
        share = min(max((v - low) / (high - low), 0.0), 1.0) if high > low else float(v >= high)
        if not 0 <= share <= 1:
            share = 0.0
        least, most = min(max(rule.min_length, 0), 100), min(max(rule.max_length, 0), 100)
        span, line = (0.0, (least + (most - least) * share) / 100), None
        if v < 0 and rule.axis is not None:
            color, border = rule.negative or color, rule.negative_border
    fade = None
    if rule.gradient:
        fade = "left" if line is not None and v < 0 else "right"
    return (*span, color, fade, border, line)


class Look:
    """What the rules add to one cell. Of each property the rule with the first priority wins."""

    __slots__ = ("bar", "fill", "font", "hide", "icon", "numfmt", "sides")

    def __init__(self):
        self.font: dict = {}
        self.sides: dict = {}
        self.fill: Fill | None = None
        self.numfmt: str | None = None
        # a data bar: (from, to) as shares of the cell's width, color, the end it fades to (None: solid), border color
        # or None, the axis' share and color or None
        self.bar: tuple | None = None
        self.hide = False  # a data bar or icon with its value not shown
        self.icon: tuple | None = None  # (icon set, number), ("NoIcons", 0) for a step that has none

    def style(self, st: Style) -> Style:
        """The cell's style with what the rules say over it."""
        changes: dict = {}
        if self.font:
            changes["font"] = replace(st.font, **self.font)
        if self.fill is not None:
            changes["fill"] = self.fill
        if self.sides:
            changes["border"] = replace(st.border or Border(), **self.sides)
        if self.numfmt is not None:
            changes["numfmt"] = self.numfmt
        return replace(st, **changes) if changes else st


class _Block:
    """One conditionalFormatting element: its ranges and, once a rule asks, the values in them."""

    def __init__(self, wb: Workbook, sheet: Sheet, ranges: tuple):
        self.wb, self.sheet, self.ranges = wb, sheet, ranges
        self.top = min(r[0] for r in ranges)
        self.left = min(r[1] for r in ranges)
        self._values: list | None = None
        self._numbers: list | None = None
        self._counts: Counter | None = None

    def holds(self, c: int, r: int) -> bool:
        return any(r1 <= r <= r2 and c1 <= c <= c2 for r1, c1, r2, c2 in self.ranges)

    def values(self) -> list:
        """The values of the cells that have one, each cell once. Only stored cells are walked."""
        if self._values is None:
            found: dict = {}
            rows = self.sheet.rows
            for r1, c1, r2, c2 in self.ranges:
                wanted = range(r1, r2 + 1) if r2 - r1 < len(rows) else [r for r in rows if r1 <= r <= r2]
                for r in wanted:
                    for c, cell in rows.get(r, {}).items():
                        if c1 <= c <= c2 and cell.kind is not None:
                            found[(r, c)] = value(cell, self.wb.date1904)
            self._values = list(found.values())
        return self._values

    def numbers(self) -> list:
        """The numbers in the ranges, sorted."""
        if self._numbers is None:
            self._numbers = sorted(v for v in self.values() if type(v) is float)
        return self._numbers

    def counts(self) -> Counter:
        if self._counts is None:
            self._counts = Counter(order(v) for v in self.values() if v is not None and type(v) is not Error)
        return self._counts


class Conditions:
    """The rules of one sheet, asked cell by cell."""

    def __init__(self, wb: Workbook, sheet: Sheet):
        self.wb, self.sheet, self.book = wb, sheet, Book(wb, sheet)
        self.cut: dict = {}  # id -> the note on a rule given up partway
        rules = []
        self.blank_ranges: list = []  # where a cell with nothing in it may still get a look
        for ranges, found in sheet.conditions:
            usable = [r for r in found if drawn(r, self.book)]
            if not ranges or not usable:
                continue
            block = _Block(wb, sheet, ranges)
            rules += [(rule.priority, len(rules) + k, block, rule) for k, rule in enumerate(usable)]
            if any(r.type in _ON_BLANKS for r in usable):
                self.blank_ranges += ranges
        self.rules = [(block, rule) for _p, _k, block, rule in sorted(rules, key=lambda x: x[:2])]
        self._rows: dict = {}  # row -> the rules whose ranges cross it
        self._seen: dict = {}
        self._limits: dict = {}

    def at(self, r: int, c: int) -> Look | None:
        found = self._seen.get((r, c), False)
        if found is False:
            found = self._seen[(r, c)] = self._look(r, c)
        return found

    def _look(self, r: int, c: int) -> Look | None:
        here = self._rows.get(r)
        if here is None:
            here = self._rows[r] = [(b, rule) for b, rule in self.rules if any(a <= r <= z for a, _c, z, _d in b.ranges)]
        look = None
        v = None
        read = False
        for block, rule in here:
            if not block.holds(c, r):
                continue
            if not read:
                v, read = value(self.sheet.cell(r, c), self.wb.date1904), True
            if rule.type in ("colorScale", "dataBar", "iconSet"):
                if type(v) is not float:
                    continue
                look = look or Look()
                self._graded(look, block, rule, v)
                continue
            if id(rule) in self.cut:
                continue
            try:
                if not self._holds(block, rule, r, c, v):
                    continue
            except (Unworked, RecursionError) as e:
                why = "look at too many cells" if isinstance(e, TooMany) else "can't be worked out for every cell"
                self.cut[id(rule)] = f"Conditional formatting rules of type {rule.type} that {why} drawn in part"
                continue
            if rule.dxf is not None:
                look = look or Look()
                for name, said in rule.dxf.font:
                    look.font.setdefault(name, None if said == "none" else said)
                for name, side in rule.dxf.sides:
                    look.sides.setdefault(name, side)
                look.fill = look.fill or rule.dxf.fill
                look.numfmt = look.numfmt or rule.dxf.numfmt
            if rule.stop:
                break
        return look

    def _ask(self, said: str, here: Here):
        """The value of a rule's formula for one cell."""
        return self.book.formula(said)(here)

    def notes(self) -> Counter:
        """The note for the rules given up partway."""
        return Counter(self.cut.values())

    def _holds(self, block: _Block, rule: Rule, r: int, c: int, v) -> bool:
        t = rule.type
        here = Here(r, c, r - block.top, c - block.left)
        if t == "cellIs":
            if type(v) is Error:
                return False
            op = _OPERATORS[rule.operator]
            a = self._ask(rule.formulas[0], here)
            if op not in ("between", "notBetween"):
                return compare(v, op, a)
            b = self._ask(rule.formulas[1], here)
            if type(a) is Error or type(b) is Error:
                return False
            if compare(a, ">", b):
                a, b = b, a
            inside = compare(v, ">=", a) and compare(v, "<=", b)
            return inside if op == "between" else not inside
        if t in _WORKED:
            found = self._ask(rule.formulas[0], here)
            return found != 0 if type(found) is float else found is True
        if t in _TEXT:
            if type(v) is Error:
                return t == "notContainsText"
            said = "" if v is None else ("TRUE" if v else "FALSE") if isinstance(v, bool) \
                else general(v) if type(v) is float else v
            if t in ("containsText", "notContainsText"):  # the formula Excel stores for them searches with * and ?
                return (wildcards(rule.text).search(said) is not None) == (t == "containsText")
            said, sought = said.lower(), rule.text.lower()
            return said.startswith(sought) if t == "beginsWith" else said.endswith(sought)
        if t in ("containsBlanks", "notContainsBlanks"):
            if type(v) is Error:
                return False
            blank = v is None or (isinstance(v, str) and not v.strip())
            return blank == (t == "containsBlanks")
        if t in ("containsErrors", "notContainsErrors"):
            return (type(v) is Error) == (t == "containsErrors")
        if t in ("duplicateValues", "uniqueValues"):
            if v is None or type(v) is Error:
                return False
            return (block.counts()[order(v)] > 1) == (t == "duplicateValues")
        if type(v) is not float:
            return False
        limit = self._limit(block, rule)
        if limit is None:
            return False
        low, strict = (rule.bottom, False) if t == "top10" else (not rule.above, not rule.equal and not rule.std_dev)
        if rule.std_dev and t == "aboveAverage":
            strict = True
        if low:
            return v < limit if strict else v <= limit
        return v > limit if strict else v >= limit

    def _limit(self, block: _Block, rule: Rule) -> float | None:
        """The number a top, bottom or average rule measures against."""
        found = self._limits.get(id(rule), False)
        if found is not False:
            return found
        numbers = block.numbers()
        limit = None
        if numbers and rule.type == "top10":
            n = len(numbers) * min(rule.rank, 100) // 100 if rule.percent else rule.rank
            if rule.rank > 0:
                n = min(max(n, 1), len(numbers))
                limit = numbers[n - 1] if rule.bottom else numbers[-n]
        elif numbers:
            mean = math.fsum(x / len(numbers) for x in numbers)
            limit = mean
            if rule.std_dev:
                spread = math.hypot(*(x - mean for x in numbers)) / math.sqrt(len(numbers))
                limit = mean + (rule.std_dev if rule.above else -rule.std_dev) * spread
        self._limits[id(rule)] = limit
        return limit

    def _points(self, block: _Block, rule: Rule) -> list | None:
        """Where the points of a color scale or a data bar lie on the numbers of the range."""
        found = self._limits.get(id(rule), False)
        if found is not False:
            return found
        numbers = block.numbers()
        points: list | None = []
        for kind, val in rule.cfvo:
            if kind in _ENDS:
                x = numbers[0] if kind.endswith(("min", "Min")) else numbers[-1]
                points.append(min(x, 0.0) if kind == "autoMin" else max(x, 0.0) if kind == "autoMax" else x)
                continue
            try:
                x = self._ask(val, Here(block.top, block.left))
            except (Unworked, RecursionError):
                x = None
            if type(x) is not float:
                points = None
                break
            if kind == "percent":
                x = numbers[0] + (numbers[-1] - numbers[0]) * x / 100
            elif kind == "percentile":
                x = _percentile(numbers, x / 100)
            points.append(x)
        if points is not None and not all(map(math.isfinite, points)):
            points = None
        self._limits[id(rule)] = points
        return points

    def _graded(self, look: Look, block: _Block, rule: Rule, v: float) -> None:
        taken = {"colorScale": look.fill, "dataBar": look.bar, "iconSet": look.icon}[rule.type]
        if taken is not None:
            return
        points = self._points(block, rule)
        if points is None:
            return
        if rule.type == "colorScale":
            look.fill = Fill("solid", scale_color(v, points, rule.colors))
            return
        if rule.type == "iconSet":
            step = icon_step(v, points, rule.gte)
            if rule.custom:
                look.icon = rule.custom[step]
            else:
                look.icon = (rule.icon_set, len(points) - 1 - step if rule.reverse else step)
        else:
            look.bar = _bar(rule, v, *points)
        look.hide = look.hide or not rule.show_value
