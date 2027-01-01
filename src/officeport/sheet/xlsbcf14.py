"""The Excel 2010 conditional formatting of a binary worksheet ([MS-XLSB] BrtBeginConditionalFormatting14, BrtBeginCFRule14),
into the model SpreadsheetML's x14 rules are read into: the extension of a data bar, tied to its plain rule by a guid, and
icon sets with icons of their own. What .xlsx's reader names is named here too, as are icon sets without icons of their
own, whose direction the specification leaves unsure."""

from __future__ import annotations

from .bincf import _BAD, _ICON_SETS, CONDITIONS, MAX_RULES, XlsbRules, _number, typed
from .model import Rule
from .xlsbkept import frt_header

BEGIN_CF, BEGIN_RULE, CFVO, DATABAR, ICON_SET, COLOR, ICON = 1046, 1048, 1050, 1051, 1052, 1055, 1112
RECORDS = frozenset((BEGIN_CF, BEGIN_RULE, CFVO, DATABAR, ICON_SET, COLOR, ICON))

_SETS = (*_ICON_SETS, "3Stars", "3Triangles", "5Boxes")  # KPISets14
_KINDS = {1: "num", 2: "min", 3: "max", 4: "percent", 5: "percentile", 7: "formula", 8: "autoMin", 9: "autoMax"}
_AXES = ("automatic", "middle", "none")
_NONE = 0xFFFFFFFF  # KPINIL_14


class _Pending:
    """A rule of the extension while its records come."""

    def __init__(self, rule: Rule, guid: bytes | None, extends: bool):
        self.rule, self.guid, self.extends = rule, guid, extends
        self.points: list = []
        self.gte: list = []
        self.colors: list = []
        self.icons: list = []
        self.bar: tuple | None = None  # (shortest, longest, show value, axis, flags)
        self.icon_set: tuple | None = None  # (number, flags)


class Rules14:
    """One sheet part's records, fed in order; `plain` holds its ordinary rules and their guids."""

    def __init__(self, plain: XlsbRules):
        self.plain, self.sheet, self.wb = plain, plain.sheet, plain.wb
        self.ranges: tuple = ()
        self.own: list | None = None  # the block's icon set rules, in sheet.conditions
        self.pending: _Pending | None = None
        self.bars: list = []
        self.count = 0

    def feed(self, rt: int, b) -> None:
        try:
            if rt == BEGIN_CF:
                self._end_rule()
                self.own, self.ranges = None, ()
                self.ranges = frt_header(b)[0]
            elif rt == BEGIN_RULE:
                self._end_rule()
                self.count += 1
                if self.count <= MAX_RULES:
                    self._rule(b)
            elif self.pending is not None:
                self._part(rt, b)
        except _BAD:
            self.pending = None
            self.sheet.extended_rules.append("unknown")

    def finish(self) -> None:
        self._end_rule()
        for made in self.bars:
            rule = self.plain.twins.get(made.guid)
            if rule is not None and rule.type == "dataBar":
                _bar(rule, made)

    def _rule(self, b) -> None:
        frt_header(b)
        kind, template, _dxf, priority, param = b.u32(), b.u32(), b.u32(), b.i32(), b.i32()
        b.take(8)
        flags = b.u16()
        b.take(16)  # the formulas' sizes (they are in the header) and an unused number
        guid, has_guid = b.take(16), b.u32()
        text = b.wstr(nullable=True) or ""
        rule = Rule("unknown", priority=max(priority, 0), stop=bool(flags & 2))
        typed(rule, kind, template, param, flags, text)
        self.pending = _Pending(rule, guid if has_guid else None, priority == -1)

    def _part(self, rt: int, b) -> None:
        made = self.pending
        if rt == CFVO:
            formulas = frt_header(b)[1]
            kind, x = _KINDS.get(b.u32(), "unknown"), b.f64()
            saved, gte = b.u32(), b.u32()
            value = "" if kind in ("min", "max", "autoMin", "autoMax") else _number(x)
            if formulas and value:
                try:
                    value = self.plain.formula(*formulas[0], *self._base())
                except Exception:  # noqa: BLE001 - a formula the decoder can't read: the rule is not drawn
                    value = ""
            made.points.append((kind, value))
            made.gte.append(bool(gte) or not saved)
            return
        b.u32()  # FRTBlank
        if rt == DATABAR:
            short, long_, show = b.u8(), b.u8(), bool(b.u8())
            b.u8()  # the direction
            axis, flags = b.u8(), b.u16()
            made.bar = (short, long_, show, _AXES[axis], flags)
        elif rt == COLOR:
            made.colors.append(self.plain.color(b))
        elif rt == ICON_SET:
            made.icon_set = (b.u32(), b.u16())
        elif rt == ICON:
            which, at = b.u32(), b.u32()
            made.icons.append(("NoIcons", 0) if which == _NONE else (_SETS[which], at))

    def _base(self) -> tuple[int, int]:
        """The cell relative references are counted from."""
        return (min(r[0] for r in self.ranges), min(r[1] for r in self.ranges)) if self.ranges else (0, 0)

    def _end_rule(self) -> None:
        made, self.pending = self.pending, None
        if made is None:
            return
        if made.extends:  # without a guid, or with no rule of that guid, it says nothing
            if made.guid is not None and made.bar is not None:
                self.bars.append(made)
            return
        rule = made.rule
        if rule.type == "iconSet" and made.icon_set is not None:
            which, flags = made.icon_set
            # only icons of its own: else the direction of the set would be a guess
            if flags & 1 and which < len(_SETS) and len(made.icons) == len(made.points) > 0:
                rule.icon_set, rule.show_value = _SETS[which], not flags & 2
                rule.cfvo, rule.gte, rule.custom = tuple(made.points), tuple(made.gte), tuple(made.icons)
                if self.own is None:
                    self.own = []
                    self.sheet.conditions.append((self.ranges, self.own))
                    self.wb.note(CONDITIONS)
                self.own.append(rule)
                return
        self.sheet.extended_rules.append(rule.type)


def _bar(rule: Rule, made: _Pending) -> None:
    """How an Excel 2010 data bar looks and where it starts, over the plain rule it extends."""
    short, long_, show, axis, flags = made.bar
    colors = iter(made.colors)
    border = next(colors, None) if flags & 1 else None
    negative = next(colors, None) if flags & 4 else None
    negative_border = next(colors, None) if flags & 8 and flags & 1 else None
    axis_color = next(colors, None) if axis != "none" else None
    rule.min_length, rule.max_length, rule.show_value = short, long_, show
    rule.gradient, rule.axis = bool(flags & 2), axis
    if flags & 1:
        rule.bar_border = border or (rule.colors[0] if rule.colors else None)
        rule.negative_border = negative_border or rule.bar_border
    if flags & 4:
        rule.negative = negative or "FF0000"
    rule.axis_color = axis_color or "000000"
    if len(made.points) == 2:
        rule.cfvo = tuple(made.points)
