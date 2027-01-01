"""Conditional formatting of the binary workbooks, into the model SpreadsheetML's rules are read into (model.Rule):
.xlsb ([MS-XLSB] BrtBeginConditionalFormatting, BrtBeginCFRule, BrtDXF) and Excel 97-2003 ([MS-XLS] CondFmt, CF).
A damaged record leaves its rule out; it never stops the workbook from being read."""

from __future__ import annotations

import math
import re
import struct

from ..errors import OfficeportError
from . import ptg
from .model import MAX_COLS, MAX_ROWS, Dxf, Fill, Rule, Side
from .xlsx import tint

CONDITIONS = "Conditional formatting left out"  # as xlsx.py counts it for the writers
MAX_RULES = 4096  # of one sheet

_BAD = (OfficeportError, struct.error, IndexError, KeyError, ValueError, OverflowError, UnicodeError)

# ---- .xlsb

BEGIN_CF, END_CF, BEGIN_RULE, END_RULE, BEGIN_DATABAR, BEGIN_COLOR_SCALE, CFVO, COLOR, DXF = \
    461, 462, 463, 464, 467, 469, 471, 564, 507
RULE_EXT = 1146  # BrtCFRuleExt: the guid that ties an Excel 2010 data bar to this rule
XLSB_RECORDS = frozenset((BEGIN_CF, END_CF, BEGIN_RULE, END_RULE, BEGIN_DATABAR, BEGIN_COLOR_SCALE, CFVO, COLOR,
                          RULE_EXT))

_OPERATOR = {1: "between", 2: "notBetween", 3: "equal", 4: "notEqual", 5: "greaterThan", 6: "lessThan",
             7: "greaterThanOrEqual", 8: "lessThanOrEqual"}
_TEXT_OPERATOR = {0: "containsText", 1: "notContainsText", 2: "beginsWith", 3: "endsWith"}
_TEMPLATE = {7: "uniqueValues", 9: "containsBlanks", 10: "notContainsBlanks", 11: "containsErrors",
             12: "notContainsErrors", 27: "duplicateValues"}
_AVERAGE = {25: (True, False), 26: (False, False), 29: (True, True), 30: (False, True)}  # (above, equal)
_CFVO_TYPE = {1: "num", 2: "min", 3: "max", 4: "percent", 5: "percentile", 7: "formula"}
# the formula Excel stores with a rule about text, whose words are in it alone in .xls
_STRING = r'"((?:[^"]|"")*)"'
_WORDS = {"containsText": rf"NOT\(ISERROR\(SEARCH\({_STRING},[^\"]+\)\)\)", "notContainsText": rf"ISERROR\(SEARCH\({_STRING},[^\"]+\)\)",
          "beginsWith": rf"LEFT\([^\"]+,(?:\d+|LEN\({_STRING}\))\)={_STRING}", "endsWith": rf"RIGHT\([^\"]+,(?:\d+|LEN\({_STRING}\))\)={_STRING}"}
_XF_SIDES = {6: "top", 7: "bottom", 8: "left", 9: "right"}


def _number(x: float) -> str:
    return repr(int(x)) if math.isfinite(x) and x == int(x) and abs(x) < 1e15 else repr(x)


def xlsb_dxf(b, color, border_names: dict, fill_names: dict) -> Dxf:
    """A BrtDXF: its XFProps. color: reads a BrtColor from the buffer."""
    font: list = []
    sides: list = []
    pattern = fg = bg = numfmt = None
    try:
        b.u16()
        b.u16()
        for _ in range(min(b.u16(), 64)):
            kind, size = b.u16(), b.u16()
            data = type(b)(b.take(max(size - 4, 0)))
            if kind == 0:
                pattern = fill_names.get(data.u8())
            elif kind == 1:
                fg = color(data)
            elif kind == 2:
                bg = color(data)
            elif kind == 5:
                c = color(data)
                if c:
                    font.append(("color", c))
            elif kind in _XF_SIDES:
                c = color(data)
                style = border_names.get(data.u16())
                if style:
                    sides.append((_XF_SIDES[kind], Side(style, c)))
            elif kind == 0x19:
                font.append(("bold", data.u16() >= 0x2BC))
            elif kind == 0x1A:
                font.append(("underline", {0: "none", 1: "single", 2: "double"}.get(data.u16(), "single")))
            elif kind == 0x1C:
                font.append(("italic", bool(data.u8())))
            elif kind == 0x1D:
                font.append(("strike", bool(data.u8())))
            elif kind == 0x26:
                numfmt = data.take(2 * data.u16()).decode("utf-16-le", "replace") or None
    except _BAD:
        pass
    fill = None
    if pattern in (None, "solid"):
        if bg or fg:
            fill = Fill("solid", bg or fg)
    elif pattern != "none":
        fill = Fill(pattern, fg, bg)
    return Dxf(tuple(font), fill, tuple(sides), numfmt)


def typed(rule: Rule, kind: int, template: int, param: int, flags: int, text: str) -> None:
    """The rule's type and settings from the numbers BrtBeginCFRule and BrtBeginCFRule14 share."""
    if kind == 1 and param in _OPERATOR:
        rule.type, rule.operator = "cellIs", _OPERATOR[param]
    elif kind == 3:
        rule.type = "colorScale"
    elif kind == 4:
        rule.type = "dataBar"
    elif kind == 6:
        rule.type = "iconSet"
    elif kind == 5:
        rule.type, rule.rank = "top10", param
        rule.bottom, rule.percent = bool(flags & 8), bool(flags & 0x10)
    elif template == 8 and param in _TEXT_OPERATOR:
        rule.type, rule.text = _TEXT_OPERATOR[param], text
    elif template in _TEMPLATE:
        rule.type = _TEMPLATE[template]
    elif template in _AVERAGE:
        rule.type = "aboveAverage"
        rule.above, rule.equal = _AVERAGE[template]
        rule.std_dev = max(param, 0)
    elif template in (0, 1):
        rule.type = "expression"
    elif 15 <= template <= 24:
        rule.type = "timePeriod"


class XlsbRules:
    """The conditional formatting records of one sheet part, fed in order. formula: (rgce, rgcb, row, col) -> text."""

    def __init__(self, sheet, wb, color, formula):
        self.sheet, self.wb, self.color, self.formula = sheet, wb, color, formula
        self.block = None  # (ranges, rules) being read
        self.rule = None
        self.count = 0
        self.points: list = []
        self.colors: list = []
        self.twins: dict = {}  # guid -> the rule, for xlsbcf14

    def feed(self, rt: int, b) -> None:
        try:
            if rt == BEGIN_CF:
                self._ranges(b)
            elif rt == END_CF:
                self.block = self.rule = None
            elif self.block is None:
                return
            elif rt == BEGIN_RULE:
                self.rule = None
                self.points, self.colors = [], []
                self.count += 1
                if self.count <= MAX_RULES:
                    self._rule(b)
            elif self.rule is None:
                return
            elif rt == END_RULE:
                if self.rule.type in ("colorScale", "dataBar"):
                    self.rule.cfvo, self.rule.colors = tuple(self.points), tuple(self.colors)
                self.rule = None
            elif rt == RULE_EXT:
                b.u32()  # FRTBlank
                self.twins[b.take(16)] = self.rule
            elif rt == BEGIN_DATABAR:
                self.rule.min_length, self.rule.max_length, self.rule.show_value = b.u8(), b.u8(), bool(b.u8())
            elif rt == CFVO:
                self._point(b)
            elif rt == COLOR:
                self.colors.append(self.color(b))
        except _BAD:
            self.rule = None

    def _ranges(self, b) -> None:
        b.u32()  # the number of rules, which follow in records of their own
        b.u32()
        ranges = []
        for _ in range(min(b.u32(), 8192)):
            r1, r2, c1, c2 = b.u32(), b.u32(), b.u32(), b.u32()
            if r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS:
                ranges.append((r1, c1, r2, c2))
        self.block = (tuple(ranges), [])
        self.sheet.conditions.append(self.block)
        self.wb.note(CONDITIONS)

    def _formula(self, b) -> str:
        cce = b.u32()
        rgce = b.take(cce)
        rgcb = b.take(b.u32())
        ranges = self.block[0]
        # relative references are kept as seen from the first cell the rules cover
        base = (min(r[0] for r in ranges), min(r[1] for r in ranges)) if ranges else (0, 0)
        return self.formula(rgce, rgcb, *base)

    def _rule(self, b) -> None:
        kind, template, dxf, priority, param = b.u32(), b.u32(), b.u32(), b.u32(), b.i32()
        b.u32()
        b.u32()
        flags = b.u16()
        sizes = (b.u32(), b.u32(), b.u32())
        text = b.wstr(nullable=True) or ""
        rule = Rule("unknown", priority=priority if priority < 1 << 31 else 0, stop=bool(flags & 2),
                    dxf=self.wb.dxfs[dxf] if dxf < len(self.wb.dxfs) else None)
        formulas: list = []
        try:
            for size in sizes:
                if size:
                    formulas.append(self._formula(b))
        except Exception:  # noqa: BLE001 - a formula the decoder can't read: the rule is left out
            formulas = []
        rule.formulas = tuple(formulas)
        typed(rule, kind, template, param, flags, text)
        self.rule = rule
        self.block[1].append(rule)

    def _point(self, b) -> None:
        kind, x = _CFVO_TYPE.get(b.u32(), "unknown"), b.f64()
        b.u32()
        b.u32()
        value = _number(x)
        if b.u32():
            try:
                value = self._formula(b)
            except Exception:  # noqa: BLE001
                value = ""
        self.points.append((kind, value))


# ---- Excel 97-2003

_LINE = {1: "thin", 2: "medium", 3: "dashed", 4: "dotted", 5: "thick", 6: "double", 7: "hair", 8: "mediumDashed",
         9: "dashDot", 10: "mediumDashDot", 11: "dashDotDot", 12: "mediumDashDotDot", 13: "slantDashDot"}
_PATTERN = {1: "solid", 2: "mediumGray", 3: "darkGray", 4: "lightGray", 5: "darkHorizontal", 6: "darkVertical",
            7: "darkDown", 8: "darkUp", 9: "darkGrid", 10: "darkTrellis", 11: "lightHorizontal", 12: "lightVertical",
            13: "lightDown", 14: "lightUp", 15: "lightGrid", 16: "lightTrellis", 17: "gray125", 18: "gray0625"}


def _dxfn(d: bytes, at: int, color) -> tuple[Dxf, int]:
    """A DXFN at d[at:] and where it ends."""
    flags = struct.unpack_from("<I", d, at)[0]
    user_format = d[at + 4] & 1
    at += 6
    font: list = []
    fill = None
    sides: list = []
    numfmt = None

    def said(bit: int) -> bool:  # a set "ninch" bit: the condition says nothing of it
        return not flags >> bit & 1

    if flags >> 25 & 1:  # number format
        if user_format:
            size = struct.unpack_from("<H", d, at)[0]
            cch, wide = struct.unpack_from("<HB", d, at + 2)
            raw = d[at + 5:at + 5 + cch * (2 if wide & 1 else 1)]
            numfmt = raw.decode("utf-16-le" if wide & 1 else "latin-1", "replace") or None
            at += max(size, 2)
        else:
            at += 2
    if flags >> 26 & 1:  # DXFFntD
        f = d[at:at + 118]
        height, ts, bls, _sss, uls = struct.unpack_from("<iIHHB", f, 64)
        icv, _r, ts_no, _sss_no, uls_no, bls_no = struct.unpack_from("<iIIIII", f, 80)
        if height > 0:
            font.append(("size", min(height / 20, 409.0)))
        if not ts_no & 2:
            font.append(("italic", bool(ts & 2)))
        if not ts_no & 0x80:
            font.append(("strike", bool(ts & 0x80)))
        if not bls_no:
            font.append(("bold", bls >= 0x2BC))
        if not uls_no:
            font.append(("underline", {0: "none", 2: "double", 0x22: "double"}.get(uls, "single")))
        if icv >= 0 and color(icv):
            font.append(("color", color(icv)))
        at += 118
    if flags >> 27 & 1:  # alignment
        at += 8
    if flags >> 28 & 1:  # DXFBdr
        lines, icvs = struct.unpack_from("<II", d, at)
        styles = (lines & 15, lines >> 4 & 15, lines >> 8 & 15, lines >> 12 & 15)
        colors = (lines >> 16 & 0x7F, lines >> 23 & 0x7F, icvs & 0x7F, icvs >> 7 & 0x7F)
        for name, bit, style, icv in zip(("left", "right", "top", "bottom"), (10, 11, 12, 13), styles, colors, strict=True):
            if said(bit) and style in _LINE:
                sides.append((name, Side(_LINE[style], color(icv))))
        at += 8
    if flags >> 29 & 1:  # DXFPat
        pat, icvs = struct.unpack_from("<HH", d, at)
        fls = pat >> 10 if said(16) else 1
        fg = color(icvs & 0x7F) if said(17) else None
        bg = color(icvs >> 7 & 0x7F) if said(18) else None
        if fls == 1 and (bg or fg):
            fill = Fill("solid", bg or fg)
        elif fls > 1 and fls in _PATTERN:
            fill = Fill(_PATTERN[fls], fg, bg)
        at += 4
    if flags >> 30 & 1:  # protection
        at += 2
    return Dxf(tuple(font), fill, tuple(sides), numfmt), at


# the icon sets as CFMultistate numbers them: in the order SpreadsheetML lists them
_ICON_SETS = ("3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
              "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating",
              "5Quarters")
# what a theme colour is when the workbook keeps none: Office's own, in the order of CFColor's numbers
OFFICE_2007 = ("FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF",
          "800080")


def cf_color(d: bytes, at: int, color) -> str | None:
    """A CFColor: indexed, RGB or one of the theme's, with its tint."""
    kind, value = struct.unpack_from("<II", d, at)
    tone = struct.unpack_from("<d", d, at + 8)[0]
    if kind == 1:
        found = color(value)
    elif kind == 2:
        found = d[at + 4:at + 7].hex().upper()
    elif kind == 3:
        found = OFFICE_2007[value] if value < len(OFFICE_2007) else None
    else:
        found = "000000" if kind == 0 else None
    if found and tone and -1 <= tone <= 1:
        found = tint(found, tone)
    return found


def _cfvo(d: bytes, at: int, said) -> tuple[tuple, int]:
    """A CFVO at d[at:]: (its type and value) and where it ends. said: the text of a formula's tokens."""
    kind, cce = struct.unpack_from("<BH", d, at)
    at += 3
    value = ""
    if cce:
        try:
            value = said(d[at:at + cce])
        except _BAD:
            value = ""
        at += cce
    elif kind not in (2, 3):
        value = _number(struct.unpack_from("<d", d, at)[0])
        at += 8
    return (_CFVO_TYPE.get(kind, "unknown"), value), at


XLS_RECORDS = frozenset((0x01B0, 0x01B1, 0x0879, 0x087A, 0x087B))


class XlsRules:
    """The conditional formatting records of one sheet, fed in order: CondFmt and its CF records (Excel 97), CondFmt12 and
    CF12 (Excel 2007's colour scales, data bars, icon sets), and CFEx, which extends the older ones."""

    def __init__(self, sheet, wb, color, refs):
        self.sheet, self.wb, self.color, self.refs = sheet, wb, color, refs  # refs: what their formulas may name (ptg.decode)
        self.block = None
        self.count = 0
        self.ids: dict = {}  # the number of a CondFmt -> its (ranges, rules)

    def feed(self, typ: int, d: bytes) -> None:
        {0x01B0: self.ranges, 0x01B1: self.rule, 0x0879: self.ranges12, 0x087A: self.newer, 0x087B: self.extension}[typ](d)

    def text(self, tokens: bytes) -> str:
        """A condition's formula, its relative references counted from the first cell the rules cover."""
        ranges = self.block[0]
        base = (min(r[0] for r in ranges), min(r[1] for r in ranges)) if ranges else (0, 0)
        return ptg.decode(tokens, b"", ptg.BIFF8, self.refs, *base)

    def ranges(self, d: bytes) -> None:
        self.block = None
        try:
            found = []
            for k in range(min(struct.unpack_from("<H", d, 12)[0], 8192)):
                r1, r2, c1, c2 = struct.unpack_from("<HHHH", d, 14 + 8 * k)
                if r1 <= r2 and c1 <= c2 < MAX_COLS:
                    found.append((r1, c1, r2, c2))
        except _BAD:
            return
        self.block = (tuple(found), [])
        self.ids[struct.unpack_from("<H", d, 2)[0] >> 1] = self.block
        self.sheet.conditions.append(self.block)
        self.wb.note(CONDITIONS)

    def ranges12(self, d: bytes) -> None:
        """A CondFmt12: a CondFmt behind a future record header."""
        self.ranges(d[12:])

    def extension(self, d: bytes) -> None:
        """A CFEx: the priority and stop flag of an older rule, or the CondFmt the CF12 records after it belong to."""
        try:
            is12, number = struct.unpack_from("<IH", d, 12)
            found = self.ids.get(number)
            if is12:
                self.block = found
                return
            if found is None:
                return
            at, _cp, _template, priority, flags = struct.unpack_from("<HBBHB", d, 18)
            rule = found[1][at]
            rule.priority, rule.stop = priority, bool(flags & 2)
        except _BAD:
            return

    def newer(self, d: bytes) -> None:
        """A CF12, the Excel 2007 form of a condition."""
        if len(d) < 18 or self.count >= MAX_RULES:
            return
        self.count += 1
        ct = d[12]
        try:
            if self.block is None:
                raise ValueError("no ranges")
            self.block[1].append(self._rule12(d))
        except _BAD:  # named among what is left out; never a rule that could draw
            kind = {1: "cellIs", 2: "expression", 3: "colorScale", 4: "dataBar", 6: "iconSet"}.get(ct, "unknown")
            self.sheet.conditions.append((((0, 0, 0, 0),), [Rule(kind)]))
            self.wb.note(CONDITIONS)

    def _rule12(self, d: bytes) -> Rule:
        ct, cp, size1, size2 = struct.unpack_from("<BBHH", d, 12)
        at = 18
        said = struct.unpack_from("<I", d, at)[0]  # DXFN12: its size, then the DXFN (two unused bytes when none)
        dxf = _dxfn(d, at + 4, self.color)[0] if said else None
        at += 4 + (said or 2)
        formulas = []
        for size in (size1, size2):
            if size:
                try:
                    formulas.append(self.text(d[at:at + size]))
                except _BAD:
                    formulas.append("?()")
                at += size
        at += 2 + struct.unpack_from("<H", d, at)[0]  # the formula of whether the rule is active
        flags, priority, template, params = struct.unpack_from("<BHHB", d, at)
        at += 6
        first, count = struct.unpack_from("<BH", d, at)
        at += params
        rule = Rule("unknown", priority=priority, stop=bool(flags & 2), dxf=dxf, formulas=tuple(formulas))
        if ct == 3:
            self._scale(rule, d, at)
        elif ct == 4:
            self._bar(rule, d, at)
        elif ct == 6:
            self._icons(rule, d, at)
        elif ct == 5 and template == 5:
            rule.type, rule.rank, rule.bottom, rule.percent = "top10", count, not first & 1, bool(first & 2)
        elif template in _TEMPLATE:
            rule.type = _TEMPLATE[template]
        elif template in _AVERAGE:
            rule.type = "aboveAverage"
            rule.above, rule.equal = _AVERAGE[template]
            rule.std_dev = first | count << 8 & 0xFF00
        elif ct == 1 and cp in _OPERATOR:
            rule.type, rule.operator = "cellIs", _OPERATOR[cp]
        elif ct == 2 and formulas:  # its formula says all there is to it, whatever it was made from
            rule.type = "timePeriod" if 15 <= template <= 24 else "expression"
            if template == 8:
                self._words(rule, first)
        return rule

    @staticmethod
    def _words(rule: Rule, which: int) -> None:
        """A rule about text by its kind and words, where its formula is the one Excel makes for them."""
        kind = _TEXT_OPERATOR.get(which, "")
        found = re.fullmatch(_WORDS.get(kind, "$."), rule.formulas[0], re.DOTALL)
        if found and found[found.lastindex] and found[1] in (None, found[found.lastindex]):
            rule.type, rule.text = kind, found[found.lastindex].replace('""', '"')
            rule.operator = "notContains" if kind == "notContainsText" else kind

    def _scale(self, rule: Rule, d: bytes, at: int) -> None:
        """A CFGradient: the points, then the colour of each."""
        points, colors = struct.unpack_from("<BB", d, at + 3)
        if not 2 <= points <= 3 or colors != points:
            raise ValueError("a scale of another size")
        at += 6
        cfvo = []
        for _ in range(points):
            point, at = _cfvo(d, at, self.text)
            cfvo.append(point)
            at += 8  # where the point lies on the scale
        rule.type, rule.cfvo = "colorScale", tuple(cfvo)
        rule.colors = tuple(cf_color(d, at + 24 * k + 8, self.color) for k in range(points))

    def _bar(self, rule: Rule, d: bytes, at: int) -> None:
        """A CFDatabar."""
        flags, low, high = struct.unpack_from("<BBB", d, at + 3)
        rule.type, rule.show_value = "dataBar", bool(flags & 2)
        rule.min_length, rule.max_length = low, high
        rule.colors = (cf_color(d, at + 6, self.color),)
        first, at = _cfvo(d, at + 22, self.text)
        second, at = _cfvo(d, at, self.text)
        rule.cfvo = (first, second)

    def _icons(self, rule: Rule, d: bytes, at: int) -> None:
        """A CFMultistate."""
        steps, which, flags = struct.unpack_from("<BBB", d, at + 3)
        if which >= len(_ICON_SETS):
            raise ValueError("no such icon set")
        at += 6
        cfvo, gte = [], []
        for _ in range(steps):
            point, at = _cfvo(d, at, self.text)
            cfvo.append(point)
            gte.append(bool(d[at]))
            at += 5
        rule.type, rule.icon_set = "iconSet", _ICON_SETS[which]
        rule.show_value, rule.reverse = not flags & 1, bool(flags & 4)
        rule.cfvo, rule.gte = tuple(cfvo), tuple(gte)

    def rule(self, d: bytes) -> None:
        if self.block is None or self.count >= MAX_RULES:
            return
        self.count += 1
        try:
            ct, cp, size1, size2 = struct.unpack_from("<BBHH", d, 0)
            dxf, at = _dxfn(d, 6, self.color)
        except _BAD:
            return
        # Excel 97-2003 applies the first condition that holds and no other
        rule = Rule("expression", priority=self.count, stop=True, dxf=dxf)
        formulas = []
        for size in (size1, size2):
            if size:
                try:
                    formulas.append(self.text(d[at:at + size]))
                except _BAD:
                    formulas.append("?()")  # nothing the pages draw: the rule is reported
                at += size
        rule.formulas = tuple(formulas)
        if ct == 1 and cp in _OPERATOR:
            rule.type, rule.operator = "cellIs", _OPERATOR[cp]
        elif ct != 2:
            rule.type = "unknown"
        self.block[1].append(rule)


__all__ = ["CONDITIONS", "DXF", "XLSB_RECORDS", "XLS_RECORDS", "XlsRules", "XlsbRules", "xlsb_dxf"]
