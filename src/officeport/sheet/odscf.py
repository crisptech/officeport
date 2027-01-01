"""Conditional formatting of OpenDocument spreadsheets (calcext:conditional-formats, the extension LibreOffice writes),
into the model SpreadsheetML's rules are read into (model.Rule)."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from dataclasses import replace

from . import formula as fx
from .model import MAX_COLS, MAX_ROWS, Dxf, Fill, Rule, Sheet, Workbook, col_number

CALCEXT = "{urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0}"
STYLE = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"
CONDITIONS = "Conditional formatting left out"  # as xlsx.py counts it for the writers
MAX_RULES = 4096  # of one sheet

_CELL = re.compile(r"\.\$?([A-Z]{1,3})\$?(\d{1,7})")
_RANGE = re.compile(r"(?:'(?:[^']|'')*'|[^ ':]+)\.\$?[A-Z]{1,3}\$?\d{1,7}(?::(?:'(?:[^']|'')*'|[^ ':]*)\.\$?[A-Z]{1,3}\$?\d{1,7})?")
_CALL = re.compile(r"([a-z-]+)(?:\((.*)\))?", re.DOTALL)
_COMPARE = (("!=", "notEqual"), (">=", "greaterThanOrEqual"), ("<=", "lessThanOrEqual"), ("=", "equal"),
            (">", "greaterThan"), ("<", "lessThan"))
_TEXT = {"contains-text": "containsText", "not-contains-text": "notContainsText", "begins-with": "beginsWith",
         "ends-with": "endsWith"}
_PLAIN = {"duplicate": "duplicateValues", "unique": "uniqueValues", "is-error": "containsErrors",
          "is-no-error": "notContainsErrors"}
_TOP = {"top-elements": (False, False), "bottom-elements": (True, False), "top-percent": (False, True),
        "bottom-percent": (True, True)}  # (bottom, percent)
_AVERAGE = {"above-average": (True, False), "below-average": (False, False), "above-equal-average": (True, True),
            "below-equal-average": (False, True)}  # (above, equal)
_POINT = {"minimum": "min", "maximum": "max", "auto-minimum": "autoMin", "auto-maximum": "autoMax", "number": "num",
          "percent": "percent", "percentile": "percentile", "formula": "formula"}


def _color(v: str | None) -> str | None:
    return v[1:].upper() if v and re.fullmatch(r"#[0-9A-Fa-f]{6}", v) else None


def ranges_of(text: str) -> tuple:
    """(first row, first column, last row, last column) of each range of a target-range-address."""
    out = []
    for part in _RANGE.findall(text)[:8192]:
        cells = [(int(r) - 1, col_number(c)) for c, r in _CELL.findall(part)]
        if not cells:
            continue
        (r1, c1), (r2, c2) = cells[0], cells[-1]
        if 0 <= r1 <= r2 < MAX_ROWS and 0 <= c1 <= c2 < MAX_COLS:
            out.append((r1, c1, r2, c2))
    return tuple(out)


def _split(args: str) -> list[str]:
    """The arguments of a condition: cut at the commas and semicolons outside quotes and brackets."""
    out, depth, quoted, last = [], 0, False, 0
    for i, ch in enumerate(args):
        if ch == '"':
            quoted = not quoted
        elif not quoted:
            if ch in "([":
                depth += 1
            elif ch in ")]":
                depth -= 1
            elif ch in ",;" and not depth:
                out.append(args[last:i])
                last = i + 1
    out.append(args[last:])
    return out


def _formula(text: str, dr: int, dc: int) -> str | None:
    """An operand in OpenFormula as Excel's, its relative references seen from the first cell of the rules' ranges."""
    found = fx.from_odf("of:=" + text.strip())
    if found is None or not (dr or dc):
        return found
    return fx.shift(found, dr, dc)


def condition(value: str, dr: int = 0, dc: int = 0) -> Rule:
    """A calcext:value as a rule; one of type "unknown" when it is none that is understood."""
    value = value.strip()
    for sign, operator in _COMPARE:
        if value.startswith(sign):
            f = _formula(value[len(sign):], dr, dc)
            return Rule("cellIs", operator=operator, formulas=(f or "?()",))
    m = _CALL.fullmatch(value)
    if m is None:
        return Rule("unknown")
    name, args = m.group(1), _split(m.group(2)) if m.group(2) is not None else []
    if name in ("between", "not-between") and len(args) == 2:
        return Rule("cellIs", operator="between" if name == "between" else "notBetween",
                    formulas=tuple(_formula(a, dr, dc) or "?()" for a in args))
    if name == "formula-is" and m.group(2):
        return Rule("expression", formulas=(_formula(m.group(2), dr, dc) or "?()",))
    if name in _TEXT and args:
        said = args[0].strip()
        if len(said) >= 2 and said[0] == said[-1] == '"':
            return Rule(_TEXT[name], text=said[1:-1].replace('""', '"'))
        return Rule(_TEXT[name])
    if name in _PLAIN:
        return Rule(_PLAIN[name])
    if name in _TOP and args and re.fullmatch(r"\s*[0-9]{1,6}\s*", args[0]):
        bottom, percent = _TOP[name]
        return Rule("top10", rank=int(args[0]), bottom=bottom, percent=percent)
    if name in _AVERAGE:
        above, equal = _AVERAGE[name]
        return Rule("aboveAverage", above=above, equal=equal)
    return Rule("unknown")


def _dxf(name: str, styles, font_said) -> Dxf | None:
    """What a named cell style says beyond the defaults: its own properties and its parents'."""
    found = styles.cell.get(name)
    if found is None:
        found = next((el for el in styles.cell.values() if el.get(STYLE + "display-name") == name), None)
    if found is None:
        return None
    chain, seen = [], set()
    while found is not None and len(chain) < 16:
        chain.append(found)
        parent = found.get(STYLE + "parent-style-name")
        seen.add(found.get(STYLE + "name"))
        found = styles.cell.get(parent) if parent and parent != "Default" and parent not in seen else None
    props: dict = {}
    for el in reversed(chain):
        for child in el:
            if child.tag in (STYLE + "text-properties", STYLE + "table-cell-properties"):
                props.update({k.rsplit("}", 1)[-1]: v for k, v in child.attrib.items()})
    said = font_said(props)
    bg = _color(props.get("background-color"))
    sides = []
    for side in ("left", "right", "top", "bottom"):
        got = font_said.side(props.get(f"border-{side}", props.get("border")))
        if got:
            sides.append((side, got))
    font = tuple((k, ("none" if v is None and k == "underline" else v)) for k, v in said.items() if k not in ("name", "size"))
    return Dxf(font, Fill("solid", bg) if bg else None, tuple(sides))


class Said:
    """The reader's two ways of reading style properties: the fonts', and one border side's."""

    def __init__(self, font, side):
        self.font, self.side = font, side

    def __call__(self, props: dict) -> dict:
        return self.font(props)


def _graded(el: ET.Element) -> Rule | None:
    """A color scale or data bar."""
    if el.tag == CALCEXT + "color-scale":
        points = el.findall(CALCEXT + "color-scale-entry")
        rule = Rule("colorScale")
        rule.colors = tuple(_color(p.get(CALCEXT + "color")) for p in points)
    else:
        points = el.findall(CALCEXT + "formatting-entry")
        rule = Rule("dataBar")
        rule.colors = (_color(el.get(CALCEXT + "positive-color")) or "638EC6",)
        rule.gradient = el.get(CALCEXT + "gradient") != "false"
        axis = el.get(CALCEXT + "axis-position")
        if axis in ("automatic", "middle", "none"):
            rule.axis = axis
            rule.negative = _color(el.get(CALCEXT + "negative-color"))
            rule.axis_color = _color(el.get(CALCEXT + "axis-color"))
        for name, field in (("min-length", "min_length"), ("max-length", "max_length")):
            got = el.get(CALCEXT + name, "")
            if got.isdigit():
                setattr(rule, field, int(got))
        rule.show_value = el.get(CALCEXT + "show-value") != "false"
    cfvo = []
    for p in points:
        kind = _POINT.get(p.get(CALCEXT + "type", ""), "unknown")
        value = p.get(CALCEXT + "value", "")
        cfvo.append((kind, _formula(value, 0, 0) or "" if kind == "formula" else value))
    rule.cfvo = tuple(cfvo)
    return rule


def _icons(el: ET.Element) -> Rule:
    """An icon set, as LibreOffice writes it (show-value and greater_equal may stand on the first entry)."""
    points = el.findall(CALCEXT + "formatting-entry")
    rule = Rule("iconSet", icon_set=el.get(CALCEXT + "icon-set-type", ""))
    rule.show_value = all(x.get(CALCEXT + "show-value") != "false" for x in (el, *points))
    cfvo = []
    for p in points:
        kind = _POINT.get(p.get(CALCEXT + "type", ""), "unknown")
        value = p.get(CALCEXT + "value", "")
        cfvo.append((kind, _formula(value, 0, 0) or "" if kind == "formula" else value))
    rule.cfvo = tuple(cfvo)
    rule.gte = tuple(p.get(CALCEXT + "greater_equal") != "false" for p in points)
    if el.get(CALCEXT + "custom") == "true":
        said = [(x.get(CALCEXT + "custom-iconset-name", ""), x.get(CALCEXT + "custom-iconset-index", ""))
                for x in el.findall(CALCEXT + "custom-iconset")]
        rule.custom = tuple(("NoIcons", 0) if k == "-1" else (name, int(k) if k.isdigit() else -1) for name, k in said)
    return rule


def _map_value(text: str) -> str:
    """A style:map condition (OpenDocument 1.3 part 3, 19.474) in the words of a calcext:value."""
    said = text.strip().removeprefix("of:")
    for old, new in (("cell-content()", ""), ("cell-content-is-between(", "between("),
                     ("cell-content-is-not-between(", "not-between("), ("is-true-formula(", "formula-is(")):
        if said.startswith(old):
            return new + said[len(old):]
    return said


def maps_read(maps: list, ranges: list, sheet: Sheet, wb: Workbook, styles, said: Said, count: int) -> int:
    """The style:map conditions of one cell style, over the cells that have it; a file with no calcext:conditional-formats
    says its conditions this way only. count: how many rules the sheet has so far."""
    top, left = min(r[0] for r in ranges), min(r[1] for r in ranges)
    rules: list = []
    for el in maps:
        if count >= MAX_RULES:
            break
        count += 1
        dr = dc = 0
        base = _CELL.search(el.get(STYLE + "base-cell-address", ""))
        if base:
            dr, dc = top - (int(base.group(2)) - 1), left - col_number(base.group(1))
        rule = condition(_map_value(el.get(STYLE + "condition", "")), dr, dc)
        rule.dxf = _dxf(el.get(STYLE + "apply-style-name", ""), styles, said)
        rule.priority, rule.stop = count, True
        rules.append(rule)
    if rules:
        sheet.conditions.append((tuple(ranges), rules))
        wb.note(CONDITIONS)
    return count


def read(el: ET.Element, sheet: Sheet, wb: Workbook, styles, said: Said) -> None:
    """A table's calcext:conditional-formats."""
    count = 0
    dxfs: dict = {}
    for block in el.findall(CALCEXT + "conditional-format"):
        ranges = ranges_of(block.get(CALCEXT + "target-range-address", ""))
        rules: list = []
        for child in block:
            if count >= MAX_RULES:
                break
            count += 1
            if child.tag == CALCEXT + "condition":
                dr = dc = 0
                base = _CELL.search(child.get(CALCEXT + "base-cell-address", ""))
                if base and ranges:
                    dr = min(r[0] for r in ranges) - (int(base.group(2)) - 1)
                    dc = min(r[1] for r in ranges) - col_number(base.group(1))
                rule = condition(child.get(CALCEXT + "value", ""), dr, dc)
                name = child.get(CALCEXT + "apply-style-name", "")
                if name not in dxfs:
                    dxfs[name] = _dxf(name, styles, said)
                rule.dxf = dxfs[name]
                rule.stop = True  # of an OpenDocument's conditions the first that holds counts
            elif child.tag in (CALCEXT + "color-scale", CALCEXT + "data-bar"):
                rule = _graded(child)
            elif child.tag == CALCEXT + "icon-set":
                rule = _icons(child)
            else:
                rule = Rule("unknown")
            rules.append(replace(rule, priority=count))
        sheet.conditions.append((ranges, rules))
        wb.note(CONDITIONS)
