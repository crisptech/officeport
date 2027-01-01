"""Conditional formatting written out: SpreadsheetML's conditionalFormatting with its dxfs and the Excel 2010 twin of
a data bar and the icon sets of Excel 2010 (ECMA-376 18.3.1.10, [MS-XLSX] 2.6.3), and LibreOffice's calcext:conditional-formats for OpenDocument.

A rule that can't be written as it was read is left out and named, as officeport.sheet.conditional names what the
pages don't draw."""

from __future__ import annotations

from collections import Counter

from . import formula as fx
from . import xmlio
from .icons import SETS
from .model import MAX_COLS, MAX_ROWS, Dxf, Rule, Sheet, Workbook, col_letter

LEFT_OUT = "Conditional formatting left out"  # the readers' note, taken back for what is written here
COMBINED = "Conditional formatting rules that add to one another kept as the first that holds"
ICONS = "Icon sets turned round, hiding the value or with icons picked one by one: kept, but LibreOffice shows plain ones"

_OPERATORS = ("lessThan", "lessThanOrEqual", "equal", "notEqual", "greaterThanOrEqual", "greaterThan", "between",
              "notBetween", "containsText", "notContains", "beginsWith", "endsWith")
# the formula Excel writes with each of these kinds, {c}: the first cell of the ranges, {t}: the text, quoted
_FORMULA = {"containsText": 'NOT(ISERROR(SEARCH({t},{c})))', "notContainsText": 'ISERROR(SEARCH({t},{c}))',
            "beginsWith": 'LEFT({c},LEN({t}))={t}', "endsWith": 'RIGHT({c},LEN({t}))={t}',
            "containsBlanks": 'LEN(TRIM({c}))=0', "notContainsBlanks": 'LEN(TRIM({c}))>0',
            "containsErrors": 'ISERROR({c})', "notContainsErrors": 'NOT(ISERROR({c}))'}
_TEXT_OPERATOR = {"containsText": "containsText", "notContainsText": "notContains", "beginsWith": "beginsWith",
                  "endsWith": "endsWith"}
_CFVO = ("min", "max", "num", "percent", "percentile", "formula", "autoMin", "autoMax")
_SETS_2010 = ("3Stars", "3Triangles", "5Boxes")  # these, and icons picked one by one, only the extension can say

X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"
BAR_URI = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
SHEET_URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"


def _first(ranges: tuple) -> tuple[int, int]:
    return min(r[0] for r in ranges), min(r[1] for r in ranges)


def writable(rule: Rule, ranges: tuple) -> bool:
    """Whether the model holds all of the rule that a file needs."""
    t = rule.type
    if not ranges or any("?()" in f for f in rule.formulas):
        return False
    if rule.priority <= 0 and rule.dxf is None and not rule.formulas and not rule.cfvo and ranges == ((0, 0, 0, 0),):
        return False  # a binary file's newer rule: only its kind was read
    if t == "cellIs":
        return rule.operator in _OPERATORS and len(rule.formulas) >= (2 if "etween" in rule.operator else 1)
    if t in ("expression", "timePeriod"):
        return bool(rule.formulas)
    if t in _TEXT_OPERATOR:
        return bool(rule.text)
    if t in ("containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors", "duplicateValues",
             "uniqueValues", "top10", "aboveAverage"):
        return True
    if t in ("colorScale", "dataBar"):
        if t == "colorScale":
            fits = len(rule.cfvo) in (2, 3) and len(rule.colors) == len(rule.cfvo)
        else:
            fits = len(rule.cfvo) == 2 and len(rule.colors) >= 1
        return fits and None not in rule.colors and all(kind in _CFVO for kind, _v in rule.cfvo)
    if t == "iconSet":
        steps = len(SETS.get(rule.icon_set, ()))
        return (steps > 0 and len(rule.cfvo) == len(rule.gte) == steps and len(rule.custom) in (0, steps)
                and all(name == "NoIcons" or 0 <= k < len(SETS.get(name, ())) for name, k in rule.custom)
                and all(kind in _CFVO[:6] and (value != "" or kind in ("min", "max")) for kind, value in rule.cfvo))
    return False


def formulas_of(rule: Rule, ranges: tuple) -> tuple:
    """The rule's formulas, or for a kind that was read without one the formula it stands for."""
    if rule.formulas or rule.type not in _FORMULA:
        return rule.formulas
    r, c = _first(ranges)
    said = '"' + rule.text.replace('"', '""') + '"'
    return (_FORMULA[rule.type].format(c=f"{col_letter(c)}{r + 1}", t=said),)


def left_out(wb: Workbook) -> Counter:
    """What of the workbook's conditional formatting is not written, by line."""
    notes: Counter = Counter()
    for sheet in wb.sheets:
        for ranges, rules in sheet.conditions:
            if not rules:
                notes["Conditional formatting with no readable rule left out"] += 1
            for rule in rules:
                if not writable(rule, ranges):
                    notes[f"Conditional formatting rules of type {rule.type or 'unknown'} left out"] += 1
        for kind in sheet.extended_rules:
            notes[f"Conditional formatting rules of type {kind} (Excel 2010 extension) left out"] += 1
    return notes


def report(wb: Workbook, more: Counter | None = None) -> None:
    """The workbook's notes after a writer that keeps conditional formatting: the readers' line goes, what is not
    written is named."""
    if not any(sheet.conditions or sheet.extended_rules for sheet in wb.sheets):
        return
    wb.lost.pop(LEFT_OUT, None)
    for line, count in (left_out(wb) + (more or Counter())).items():
        wb.lost[line] = max(wb.lost[line], count)


# ---- SpreadsheetML

def _color(tag: str, rgb: str) -> str:
    return f'<{tag} rgb="FF{rgb}"/>'


def dxf_xml(d: Dxf, numfmt_id) -> str:
    """One <dxf>; numfmt_id(code) gives the id of a number format in the style sheet."""
    out = ["<dxf>"]
    if d.font:
        parts = []
        for name, value in d.font:
            if name in ("bold", "italic", "strike"):
                tag = {"bold": "b", "italic": "i"}.get(name, name)
                parts.append(f"<{tag}/>" if value else f'<{tag} val="0"/>')
            elif name == "underline":
                parts.append("<u/>" if value in ("single", None) else f'<u val="{xmlio.attr(value)}"/>')
            elif name == "color" and value:
                parts.append(_color("color", value))
            elif name == "vert" and value:
                parts.append(f'<vertAlign val="{value}"/>')
        out.append("<font>" + "".join(parts) + "</font>")
    if d.numfmt:
        out.append(f'<numFmt numFmtId="{numfmt_id(d.numfmt)}" formatCode="{xmlio.attr(d.numfmt)}"/>')
    f = d.fill
    if f is not None:
        if f.pattern == "solid":
            out.append("<fill><patternFill>" + (_color("bgColor", f.fg or f.bg) if f.fg or f.bg else "")
                       + "</patternFill></fill>")
        else:
            out.append(f'<fill><patternFill patternType="{xmlio.attr(f.pattern)}">'
                       + (_color("fgColor", f.fg) if f.fg else "") + (_color("bgColor", f.bg) if f.bg else "")
                       + "</patternFill></fill>")
    if d.sides:
        sides = dict(d.sides)
        parts = []
        for name in ("left", "right", "top", "bottom"):
            s = sides.get(name)
            if s is not None:
                parts.append(f'<{name} style="{xmlio.attr(s.style)}">'
                             + (_color("color", s.color) if s.color else "") + f"</{name}>")
        out.append("<border>" + "".join(parts) + "</border>")
    out.append("</dxf>")
    return "".join(out)


def dxfs(wb: Workbook) -> dict:
    """Dxf -> its index, of the rules that are written."""
    table: dict = {}
    for sheet in wb.sheets:
        for ranges, rules in sheet.conditions:
            for rule in rules:
                if rule.dxf is not None and writable(rule, ranges):
                    table.setdefault(rule.dxf, len(table))
    return table


def _sqref(ranges: tuple) -> str:
    out = []
    for r1, c1, r2, c2 in ranges:
        a, b = f"{col_letter(c1)}{r1 + 1}", f"{col_letter(min(c2, MAX_COLS - 1))}{min(r2, MAX_ROWS - 1) + 1}"
        out.append(a if a == b else f"{a}:{b}")
    return " ".join(out)


def _cfvo(kind: str, value: str) -> str:
    val = f' val="{xmlio.attr(value)}"' if value != "" else ""
    return f'<cfvo type="{kind}"{val}/>'


def _has_twin(rule: Rule) -> bool:
    return (rule.axis is not None or not rule.gradient or rule.bar_border is not None or rule.negative is not None
            or any(kind.startswith("auto") for kind, _v in rule.cfvo))


def _twin_xml(rule: Rule, guid: str) -> str:
    """The x14:cfRule of a data bar."""
    same = rule.negative is None
    border = rule.bar_border is not None
    attrs = (f' minLength="{rule.min_length}" maxLength="{rule.max_length}"'
             + ("" if rule.show_value else ' showValue="0"') + ("" if rule.gradient else ' gradient="0"')
             + (' border="1"' if border else "")
             + f' axisPosition="{rule.axis or "none"}"'
             + (' negativeBarColorSameAsPositive="1"' if same else ""))
    other_border = border and rule.negative_border != rule.bar_border and rule.negative_border is not None
    if other_border:
        attrs += ' negativeBarBorderColorSameAsPositive="0"'
    points = "".join(
        f'<x14:cfvo type="{kind}"><xm:f>{xmlio.text(value)}</xm:f></x14:cfvo>'
        if value != "" and kind not in ("min", "max", "autoMin", "autoMax") else f'<x14:cfvo type="{kind}"/>'
        for kind, value in rule.cfvo)
    body = points
    if border:
        body += _color("x14:borderColor", rule.bar_border)
    if not same:
        body += _color("x14:negativeFillColor", rule.negative)
    if other_border:
        body += _color("x14:negativeBorderColor", rule.negative_border)
    if rule.axis_color:
        body += _color("x14:axisColor", rule.axis_color)
    return f'<x14:cfRule type="dataBar" id="{guid}"><x14:dataBar{attrs}>{body}</x14:dataBar></x14:cfRule>'


def _icons_2010(rule: Rule) -> bool:
    return rule.type == "iconSet" and (rule.icon_set in _SETS_2010 or bool(rule.custom))


def _icons_xml(rule: Rule, p: str = "") -> str:
    """The iconSet element; p: "x14:" for the extension's."""
    attrs = (f' iconSet="{rule.icon_set}"' + ("" if rule.show_value else ' showValue="0"')
             + (' reverse="1"' if rule.reverse else "") + (' custom="1"' if rule.custom else ""))
    points = ""
    for (kind, value), gte in zip(rule.cfvo, rule.gte, strict=True):
        more = "" if gte else ' gte="0"'
        if p:
            points += f'<x14:cfvo type="{kind}"{more}>' + (f"<xm:f>{xmlio.text(value)}</xm:f>" if value != "" else "") + "</x14:cfvo>"
        else:
            points += _cfvo(kind, value).replace("/>", more + "/>")
    points += "".join(f'<x14:cfIcon iconSet="{name}" iconId="{k}"/>' for name, k in rule.custom)
    return f"<{p}iconSet{attrs}>{points}</{p}iconSet>"


def _rule_xml(rule: Rule, ranges: tuple, priority: int, table: dict, guid: str | None) -> str:
    t = rule.type
    # timePeriod's period is not kept: the formula it came with says the same as an expression
    kind = "expression" if t == "timePeriod" else t
    attrs = f' type="{kind}"'
    if rule.dxf is not None:
        attrs += f' dxfId="{table[rule.dxf]}"'
    attrs += f' priority="{priority}"'
    if rule.stop:
        attrs += ' stopIfTrue="1"'
    if t == "cellIs":
        attrs += f' operator="{rule.operator}"'
    elif t in _TEXT_OPERATOR:
        attrs += f' operator="{_TEXT_OPERATOR[t]}" text="{xmlio.attr(rule.text)}"'
    elif t == "top10":
        attrs += (' percent="1"' if rule.percent else "") + (' bottom="1"' if rule.bottom else "") + f' rank="{rule.rank}"'
    elif t == "aboveAverage":
        attrs += (("" if rule.above else ' aboveAverage="0"') + (' equalAverage="1"' if rule.equal else "")
                  + (f' stdDev="{rule.std_dev}"' if rule.std_dev else ""))
    body = ""
    if t == "iconSet":
        body = _icons_xml(rule)
    elif t not in ("colorScale", "dataBar", "top10", "aboveAverage", "duplicateValues", "uniqueValues"):
        body = "".join(f"<formula>{xmlio.text(f)}</formula>" for f in formulas_of(rule, ranges)[:3])
    if t in ("colorScale", "dataBar"):
        points = "".join(_cfvo({"autoMin": "min", "autoMax": "max"}.get(k, k), v) for k, v in rule.cfvo)
        if t == "colorScale":
            body = f'<colorScale>{points}{"".join(_color("color", c) for c in rule.colors)}</colorScale>'
        else:
            extra = ((f' minLength="{rule.min_length}"' if rule.min_length != 10 else "")
                     + (f' maxLength="{rule.max_length}"' if rule.max_length != 90 else "")
                     + ("" if rule.show_value else ' showValue="0"'))
            body = f'<dataBar{extra}>{points}{_color("color", rule.colors[0])}</dataBar>'
    if guid:
        body += f'<extLst><ext xmlns:x14="{X14_NS}" uri="{BAR_URI}"><x14:id>{guid}</x14:id></ext></extLst>'
    return f"<cfRule{attrs}>{body}</cfRule>" if body else f"<cfRule{attrs}/>"


def sheet_xml(sheet: Sheet, index: int, table: dict) -> tuple[str, str]:
    """(the conditionalFormatting elements of a worksheet, its extLst): both "" without conditions to write."""
    blocks, twins = [], []
    used = [rule.priority for ranges, rules in sheet.conditions for rule in rules if writable(rule, ranges)]
    spare = max([p for p in used if p > 0], default=0)
    count = 0
    for ranges, rules in sheet.conditions:
        out = []
        for rule in rules:
            if not writable(rule, ranges):
                continue
            priority = rule.priority
            if priority <= 0:
                spare += 1
                priority = spare
            guid = None
            own = _icons_2010(rule)
            if own or rule.type == "dataBar" and _has_twin(rule):
                count += 1
                guid = f"{{{index:08X}-0000-4000-8000-{count:012X}}}"
                said = (f'<x14:cfRule type="iconSet" priority="{priority}" id="{guid}">{_icons_xml(rule, "x14:")}</x14:cfRule>'
                        if own else _twin_xml(rule, guid))
                twins.append(f'<x14:conditionalFormatting xmlns:xm="{XM_NS}">{said}'
                             f"<xm:sqref>{_sqref(ranges)}</xm:sqref></x14:conditionalFormatting>")
            if own:  # no plain rule beside it
                continue
            out.append(_rule_xml(rule, ranges, priority, table, guid))
        if out:
            blocks.append(f'<conditionalFormatting sqref="{_sqref(ranges)}">{"".join(out)}</conditionalFormatting>')
    ext = ""
    if twins:
        ext = (f'<extLst><ext xmlns:x14="{X14_NS}" uri="{SHEET_URI}"><x14:conditionalFormattings>{"".join(twins)}'
               "</x14:conditionalFormattings></ext></extLst>")
    return "".join(blocks), ext


# ---- OpenDocument (calcext)

_SIGN = {"equal": "=", "notEqual": "!=", "lessThan": "<", "greaterThan": ">", "lessThanOrEqual": "<=",
         "greaterThanOrEqual": ">="}
_POINT = {"min": "minimum", "max": "maximum", "autoMin": "auto-minimum", "autoMax": "auto-maximum", "num": "number",
          "percent": "percent", "percentile": "percentile", "formula": "formula"}
_WORDS = {"containsText": "contains-text", "notContainsText": "not-contains-text", "beginsWith": "begins-with",
          "endsWith": "ends-with"}


def _operand(f: str) -> str:
    return fx.to_odf(f)[4:]


def _condition(rule: Rule, ranges: tuple) -> str | None:
    """The calcext:value of a rule, None for one OpenDocument's conditions can't say."""
    t = rule.type
    if t == "cellIs":
        if rule.operator in _SIGN:
            return _SIGN[rule.operator] + _operand(rule.formulas[0])
        if rule.operator in ("between", "notBetween"):
            name = "between" if rule.operator == "between" else "not-between"
            return f"{name}({_operand(rule.formulas[0])},{_operand(rule.formulas[1])})"
        return None
    if t in ("expression", "timePeriod", "containsBlanks", "notContainsBlanks"):
        return f"formula-is({_operand(formulas_of(rule, ranges)[0])})"
    if t in ("containsText", "notContainsText") and any(ch in rule.text for ch in "*?~"):
        return f"formula-is({_operand(formulas_of(rule, ranges)[0])})"  # LibreOffice's own words take * as it is
    if t in _WORDS:
        said = rule.text.replace('"', '""')
        return f'{_WORDS[t]}("{said}")'
    if t == "duplicateValues":
        return "duplicate"
    if t == "uniqueValues":
        return "unique"
    if t == "containsErrors":
        return "is-error"
    if t == "notContainsErrors":
        return "is-no-error"
    if t == "top10":
        return f"{'bottom' if rule.bottom else 'top'}-{'percent' if rule.percent else 'elements'}({rule.rank})"
    if t == "aboveAverage" and not rule.std_dev:
        return f"{'above' if rule.above else 'below'}{'-equal' if rule.equal else ''}-average"
    return None


def _says(dxf: Dxf | None) -> set:
    """The properties a rule's style states."""
    if dxf is None:
        return set()
    return ({name for name, _v in dxf.font} | {side for side, _s in dxf.sides}
            | ({"fill"} if dxf.fill else set()) | ({"numfmt"} if dxf.numfmt else set()))


def _adds(rules: list) -> bool:
    """Whether a later rule could add to what an earlier one that doesn't stop says, as in Excel and not in
    OpenDocument (rules that state the same properties give the same look either way)."""
    return any(not a.stop and _says(b.dxf) - _says(a.dxf) for k, a in enumerate(rules) for b in rules[k + 1:])


class Ods:
    """The conditional formats of an OpenDocument spreadsheet: the named cell styles the conditions apply (styles.xml's
    office:styles) and each table's block."""

    def __init__(self, data_style):
        self.data_style = data_style  # code -> the name of its data style
        self.names: dict = {}
        self.styles: list[str] = []
        self.data: list[str] = []  # names of the data styles the condition styles use
        self.more: Counter = Counter()

    def _style(self, dxf: Dxf | None) -> str:
        dxf = dxf or Dxf()
        name = self.names.get(dxf)
        if name is None:
            name = self.names[dxf] = f"cf{len(self.names) + 1}"
            said = dict(dxf.font)
            text, cell = [], []
            if "bold" in said:
                w = "bold" if said["bold"] else "normal"
                text.append(f'fo:font-weight="{w}" style:font-weight-asian="{w}" style:font-weight-complex="{w}"')
            if "italic" in said:
                w = "italic" if said["italic"] else "normal"
                text.append(f'fo:font-style="{w}" style:font-style-asian="{w}" style:font-style-complex="{w}"')
            if "underline" in said:
                u = said["underline"]
                if u in (None, "none"):
                    text.append('style:text-underline-style="none"')
                else:
                    text.append('style:text-underline-style="solid" style:text-underline-width="auto" '
                                'style:text-underline-color="font-color"'
                                + (' style:text-underline-type="double"' if "double" in u else ""))
            if "strike" in said:
                text.append(f'style:text-line-through-style="{"solid" if said["strike"] else "none"}"')
            if said.get("color"):
                text.append(f'fo:color="#{said["color"]}"')
            if said.get("vert"):
                text.append(f'style:text-position="{"super" if said["vert"] == "superscript" else "sub"} 58%"')
            f = dxf.fill
            if f is not None and f.pattern != "none" and (f.fg or f.bg):
                cell.append(f'fo:background-color="#{f.fg or f.bg}"')
            from .ods import _side_out
            for side, s in dxf.sides:
                cell.append(f'fo:border-{side}="{_side_out(s)}"')
            ds = self.data_style(dxf.numfmt) if dxf.numfmt else None
            if ds:
                self.data.append(ds)
            out = (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"'
                   + (f' style:data-style-name="{ds}"' if ds else "") + ">")
            if cell:
                out += f"<style:table-cell-properties {' '.join(cell)}/>"
            if text:
                out += f"<style:text-properties {' '.join(text)}/>"
            self.styles.append(out + "</style:style>")
        return name

    def table(self, sheet: Sheet) -> str:
        """The calcext:conditional-formats of a sheet, "" without any to write."""
        groups: dict = {}
        for ranges, rules in sheet.conditions:
            for rule in rules:
                if writable(rule, ranges):
                    groups.setdefault(ranges, []).append(rule)
        if not groups:
            return ""
        if fx.quote_sheet(sheet.name) == sheet.name:
            name = sheet.name
        else:
            name = "'" + sheet.name.replace("'", "''") + "'"
        out = []
        for ranges, rules in sorted(groups.items(), key=lambda g: min(r.priority for r in g[1])):
            r, c = _first(ranges)
            base = f"{name}.{col_letter(c)}{r + 1}"
            items = []
            conditions = 0
            styled = [rule for rule in rules if rule.type not in ("colorScale", "dataBar", "iconSet")]
            if _adds(sorted(styled, key=lambda x: x.priority)):
                self.more[COMBINED] += 1
            for rule in sorted(rules, key=lambda x: x.priority):
                if rule.type == "colorScale":
                    items.append("<calcext:color-scale>" + "".join(
                        f'<calcext:color-scale-entry calcext:value="{xmlio.attr(self._point(k, v))}" '
                        f'calcext:type="{_POINT[k]}" calcext:color="#{color}"/>'
                        for (k, v), color in zip(rule.cfvo, rule.colors, strict=True)) + "</calcext:color-scale>")
                elif rule.type == "dataBar":
                    items.append(self._bar(rule))
                elif rule.type == "iconSet":
                    items.append(self._icons(rule))
                else:
                    value = _condition(rule, ranges)
                    if value is None:
                        self.more[f"Conditional formatting rules of type {rule.type} left out"] += 1
                        continue
                    conditions += 1
                    items.append(f'<calcext:condition calcext:apply-style-name="{self._style(rule.dxf)}" '
                                 f'calcext:value="{xmlio.attr(value)}" calcext:base-cell-address="{xmlio.attr(base)}"/>')
            if items:
                address = " ".join(f"{name}.{col_letter(c1)}{r1 + 1}:{name}.{col_letter(c2)}{r2 + 1}"
                                   for r1, c1, r2, c2 in ranges)
                out.append(f'<calcext:conditional-format calcext:target-range-address="{xmlio.attr(address)}">'
                           + "".join(items) + "</calcext:conditional-format>")
        return f"<calcext:conditional-formats>{''.join(out)}</calcext:conditional-formats>" if out else ""

    def _icons(self, rule: Rule) -> str:
        """LibreOffice's icon set: show-value stands on the first point; it has no word for turned round, so the icons
        are named one by one then."""
        custom = rule.custom
        if custom or rule.reverse or not rule.show_value:
            self.more[ICONS] += 1
        if rule.reverse and not custom:
            custom = tuple((rule.icon_set, k) for k in reversed(range(len(rule.cfvo))))
        out = f'<calcext:icon-set calcext:icon-set-type="{rule.icon_set}"' + (' calcext:custom="true"' if custom else "") + ">"
        for name, k in custom:
            name, k = ("3TrafficLights1", -1) if name == "NoIcons" else (name, k)  # as LibreOffice says no icon
            out += f'<calcext:custom-iconset calcext:custom-iconset-name="{name}" calcext:custom-iconset-index="{k}"/>'
        for at, ((kind, value), gte) in enumerate(zip(rule.cfvo, rule.gte, strict=True)):
            out += (f'<calcext:formatting-entry calcext:value="{xmlio.attr(self._point(kind, value))}" calcext:type="{_POINT[kind]}"'
                    + ("" if at or rule.show_value else ' calcext:show-value="false"')
                    + ("" if gte else ' calcext:greater_equal="false"') + "/>")
        return out + "</calcext:icon-set>"

    @staticmethod
    def _point(kind: str, value: str) -> str:
        if kind == "formula":
            return _operand(value) if value else "0"
        return value if value != "" else "0"

    def _bar(self, rule: Rule) -> str:
        attrs = f' calcext:positive-color="#{rule.colors[0]}"'
        attrs += f' calcext:min-length="{rule.min_length}" calcext:max-length="{rule.max_length}"'
        if not rule.gradient:
            attrs += ' calcext:gradient="false"'
        if not rule.show_value:
            attrs += ' calcext:show-value="false"'
        attrs += f' calcext:axis-position="{rule.axis or "none"}"'
        if rule.negative:
            attrs += f' calcext:negative-color="#{rule.negative}"'
        if rule.axis_color:
            attrs += f' calcext:axis-color="#{rule.axis_color}"'
        if rule.bar_border:
            self.more["Borders of data bars left out"] += 1
        points = "".join(f'<calcext:formatting-entry calcext:value="{xmlio.attr(self._point(k, v))}" '
                         f'calcext:type="{_POINT[k]}"/>' for k, v in rule.cfvo)
        return f"<calcext:data-bar{attrs}>{points}</calcext:data-bar>"
