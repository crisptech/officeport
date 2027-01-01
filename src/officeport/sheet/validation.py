"""Data validation: read from SpreadsheetML's dataValidation (ECMA-376 18.3.1.32, its Excel 2010 form too), from BIFF8's
DV records ([MS-XLS] 2.4.89, their formulas decoded as 2.5.198 says) and OpenDocument's content validations (OpenDocument
1.3 Part 3, 9.4); written to SpreadsheetML and OpenDocument.

A formula's relative references are counted from the first row and column the ranges cover, as SpreadsheetML has it."""

from __future__ import annotations

import re
import struct

from . import formula as fx
from . import ptg, xmlio
from .model import MAX_COLS, MAX_ROWS, Sheet, Validation, Workbook, col_letter

LEFT_OUT = "Data validation left out"
INPUT_MODE = "Input method settings of data validation left out"
SORTED = "Sorting of data validation lists left out"
CUT = "Data validation titles and messages cut to Excel's length"
TOO_LONG = "Data validation with a formula longer than Excel takes left out"
COMMA = "Data validation list items with a comma in them split in two"
TYPES = ("none", "whole", "decimal", "list", "date", "time", "textLength", "custom")
OPERATORS = ("between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual",
             "lessThanOrEqual")
STYLES = ("stop", "warning", "information")
MAX_RANGES = 8192  # of one rule
MAX_RULES = 65534  # of one sheet
MAX_FORMULA = 8192  # characters Excel takes in a formula
_TITLE, _MESSAGE = 32, 255


def add(wb: Workbook, sheet: Sheet, rule: Validation) -> None:
    if not rule.ranges:
        return
    if len(sheet.validations) >= MAX_RULES:
        wb.note(LEFT_OUT)
        return
    if len(rule.ranges) > MAX_RANGES:
        rule.ranges = rule.ranges[:MAX_RANGES]
        wb.note(LEFT_OUT)
    sheet.validations.append(rule)


def first(ranges: tuple) -> tuple[int, int]:
    """The cell a rule's relative references are counted from."""
    return min(r[0] for r in ranges), min(r[1] for r in ranges)


# ---- SpreadsheetML

def _true(v, default: bool = False) -> bool:
    return default if v is None else v not in ("0", "false", "False")


def read_element(el, sheet: Sheet, wb: Workbook, sqref: str, ranges_of, formulas: tuple) -> None:
    """A dataValidation element; formulas: the text of its two formulas."""
    a = el.attrib
    kind, op, style = a.get("type", "none"), a.get("operator", "between"), a.get("errorStyle", "stop")
    if kind not in TYPES or op not in OPERATORS or style not in STYLES:
        wb.note(LEFT_OUT)
        return
    if a.get("imeMode", "noControl") != "noControl":
        wb.note(INPUT_MODE)
    one, two = (xmlio.unescape_x(f or "").lstrip("=") for f in formulas)
    said = [xmlio.unescape_x(a.get(k, "")) for k in ("promptTitle", "prompt", "errorTitle", "error")]
    add(wb, sheet, Validation(ranges_of(sqref), kind, op, one, two, _true(a.get("allowBlank")),
                              not _true(a.get("showDropDown")),  # the attribute says to hide it
                              _true(a.get("showInputMessage")), _true(a.get("showErrorMessage")), style, *said))


def _attr(name: str, value: str, limit: int, wb: Workbook) -> str:
    if len(value) > limit:
        value = value[:limit]
        wb.note(CUT)
    return f' {name}="{xmlio.attr(value.replace(chr(13), ""))}"' if value else ""


def xlsx_xml(sheet: Sheet, wb: Workbook) -> str:
    out = []
    for v in sheet.validations:
        if len(v.formula1) > MAX_FORMULA or len(v.formula2) > MAX_FORMULA or (
                v.type == "list" and v.formula1.startswith('"') and len(v.formula1) > _MESSAGE + 2):
            wb.note(TOO_LONG)
            continue
        attrs = "" if v.type == "none" else f' type="{v.type}"'
        if v.error_style != "stop":
            attrs += f' errorStyle="{v.error_style}"'
        if v.operator != "between":
            attrs += f' operator="{v.operator}"'
        if v.allow_blank:
            attrs += ' allowBlank="1"'
        if not v.dropdown:
            attrs += ' showDropDown="1"'
        if v.show_input:
            attrs += ' showInputMessage="1"'
        if v.show_error:
            attrs += ' showErrorMessage="1"'
        attrs += (_attr("errorTitle", v.error_title, _TITLE, wb) + _attr("error", v.error, _MESSAGE, wb)
                  + _attr("promptTitle", v.prompt_title, _TITLE, wb) + _attr("prompt", v.prompt, _MESSAGE, wb))
        sqref = " ".join(f"{col_letter(c1)}{r1 + 1}" + (f":{col_letter(c2)}{r2 + 1}" if (r1, c1) != (r2, c2) else "")
                         for r1, c1, r2, c2 in v.ranges)
        body = "".join(f"<formula{k}>{xmlio.text(f)}</formula{k}>" for k, f in ((1, v.formula1), (2, v.formula2)) if f)
        out.append(f'<dataValidation{attrs} sqref="{sqref}">{body}</dataValidation>')
    return f'<dataValidations count="{len(out)}">{"".join(out)}</dataValidations>' if out else ""


# ---- Excel 97-2003

class _Refs:
    """What a validation's formula may name: the defined names and the other sheets."""

    def __init__(self, names: list, prefix):
        self.names, self.prefix = names, prefix

    def name(self, k: int) -> str:
        if not 1 <= k <= len(self.names) or self.names[k - 1] is None:
            raise ptg.Unread("name")
        return self.names[k - 1]

    def external(self, ixti: int, index: int) -> str:
        raise ptg.Unread("external name")

    def callable(self, name: str) -> bool:
        return True


def decode(rgce: bytes, at: tuple, names: list, prefix) -> str:
    """The text of a formula's tokens. at: the cell relative references are counted from; names: the workbook's defined
    names as their records have them; prefix(ixti): the sheet's name before a reference. ValueError: what is not read."""
    return ptg.decode(rgce, b"", ptg.BIFF8, _Refs(names, prefix), *at)


def _string(d: bytes, at: int) -> tuple[str, int]:
    cch, wide = struct.unpack_from("<HB", d, at)
    size = cch * (2 if wide & 1 else 1)
    said = d[at + 3:at + 3 + size].decode("utf-16-le" if wide & 1 else "latin-1", "replace")
    return "" if said == "\0" else said, at + 3 + size


def xls_record(d: bytes, sheet: Sheet, wb: Workbook, names: list, prefix) -> None:
    """A DV record."""
    try:
        flags = struct.unpack_from("<I", d)[0]
        at = 4
        said = []
        for _k in range(4):  # prompt's title, error's title, prompt, error
            s, at = _string(d, at)
            said.append(s)
        tokens = []
        for _k in range(2):
            size = struct.unpack_from("<H", d, at)[0]
            tokens.append(d[at + 4:at + 4 + size])
            at += 4 + size
        count = struct.unpack_from("<H", d, at)[0]
        ranges = []
        for k in range(count):
            r1, r2, c1, c2 = struct.unpack_from("<HHHH", d, at + 2 + 8 * k)
            if r1 <= r2 < MAX_ROWS and c1 <= c2 < MAX_COLS:
                ranges.append((r1, c1, r2, c2))
        kind, style, op = TYPES[flags & 15], STYLES[flags >> 4 & 7], OPERATORS[flags >> 20 & 15]
        if not ranges:
            return
        cell = first(tuple(ranges))
        one = two = ""
        if kind != "none" and tokens[0]:
            one = decode(tokens[0], cell, names, prefix)
            if kind == "list" and flags & 0x80 and one.startswith('"'):
                items = one[1:-1].split("\0")
                if any("," in x for x in items):
                    wb.note(COMMA)
                one = '"' + ",".join(items) + '"'
            if kind not in ("list", "custom") and op in ("between", "notBetween") and tokens[1]:
                two = decode(tokens[1], cell, names, prefix)
        if flags >> 10 & 0xFF:
            wb.note(INPUT_MODE)
        add(wb, sheet, Validation(tuple(ranges), kind, op, one, two, bool(flags & 0x100), not flags & 0x200,
                                  bool(flags & 0x40000), bool(flags & 0x80000), style, said[0], said[2], said[1], said[3]))
    except (struct.error, IndexError, ValueError, KeyError):
        wb.note(LEFT_OUT)


# ---- OpenDocument

_TYPE_TESTS = {"cell-content-is-whole-number": "whole", "cell-content-is-decimal-number": "decimal",
               "cell-content-is-date": "date", "cell-content-is-time": "time"}
_ODF_OPS = {"=": "equal", "!=": "notEqual", "<>": "notEqual", "<": "lessThan", ">": "greaterThan",
            "<=": "lessThanOrEqual", ">=": "greaterThanOrEqual"}
_COMPARED = re.compile(r"(cell-content|cell-content-text-length)\(\)\s*(<=|>=|!=|<>|=|<|>)\s*(.*)$", re.DOTALL)
_CALL = re.compile(r"([a-z-]+)\((.*)\)$", re.DOTALL)


def _split(text: str) -> list[str]:
    """Arguments split at the commas and semicolons outside quotes, brackets and parentheses."""
    out, depth, quote, start = [], 0, "", 0
    for i, ch in enumerate(text):
        if quote:
            if ch == quote:
                quote = ""
        elif ch in "\"'":
            quote = ch
        elif ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
        elif ch in ",;" and not depth:
            out.append(text[start:i])
            start = i + 1
    out.append(text[start:])
    return [x.strip() for x in out]


def _excel(part: str, dr: int, dc: int) -> str:
    said = fx.from_odf("of:=" + part)
    if said is None:
        raise ValueError("another grammar")
    return fx.shift(said, dr, dc)


def odf_condition(text: str, dr: int, dc: int, wb: Workbook) -> tuple[str, str, str, str]:
    """(type, operator, formula1, formula2) of a table:condition; dr, dc: from its base cell to the ranges' first."""
    text = text.strip()
    if text.startswith("of:"):
        text = text[3:]
    elif re.match(r"[a-z]+:", text):
        raise ValueError("another grammar")
    if not text:
        return "none", "between", "", ""
    kind = None
    head, sep, rest = text.partition(" and ")
    if sep and head.strip().removesuffix("()") in _TYPE_TESTS:
        kind, text = _TYPE_TESTS[head.strip().removesuffix("()")], rest.strip()
    compared = _COMPARED.match(text)
    if compared:
        what, op, value = compared.groups()
        kind = "textLength" if what.endswith("length") else kind or "decimal"
        return kind, _ODF_OPS[op], _excel(value, dr, dc), ""
    call = _CALL.match(text)
    if not call:
        raise ValueError("condition")
    name, args = call.groups()
    if name == "is-true-formula":
        return "custom", "between", _excel(args, dr, dc), ""
    if name == "cell-content-is-in-list":
        items = _split(args)
        if all(len(x) > 1 and x[0] == x[-1] == '"' for x in items):
            plain = [x[1:-1].replace('""', '"') for x in items]
            if any("," in x for x in plain):
                wb.note(COMMA)
            return "list", "between", '"' + ",".join(x.replace('"', '""') for x in plain) + '"', ""
        if len(items) != 1:
            raise ValueError("list")
        return "list", "between", _excel(items[0], dr, dc), ""
    for stem, what in (("cell-content-text-length-is-", "textLength"), ("cell-content-is-", None)):
        if name in (stem + "between", stem + "not-between"):
            low, high = _split(args)
            return (what or kind or "decimal", "notBetween" if "not-" in name else "between",
                    _excel(low, dr, dc), _excel(high, dr, dc))
    raise ValueError("condition")


def _odf_value(formula: str) -> str:
    return fx.to_odf(formula)[4:]


def odf_condition_text(v: Validation) -> str:
    """The table:condition of a rule, "" for one that only says what to type."""
    if v.type == "none":
        return ""
    if v.type == "custom":
        return f"of:is-true-formula({_odf_value(v.formula1)})"
    if v.type == "list":
        f = v.formula1
        if len(f) > 1 and f[0] == f[-1] == '"':
            items = f[1:-1].replace('""', '"').split(",")
            return "of:cell-content-is-in-list(" + ";".join('"' + x.replace('"', '""') + '"' for x in items) + ")"
        return f"of:cell-content-is-in-list({_odf_value(f)})"
    length = v.type == "textLength"
    head = "" if length else next(k for k, t in _TYPE_TESTS.items() if t == v.type) + "() and "
    if v.operator in ("between", "notBetween"):
        stem = "cell-content-text-length-is-" if length else "cell-content-is-"
        name = stem + ("not-between" if v.operator == "notBetween" else "between")
        return f"of:{head}{name}({_odf_value(v.formula1)},{_odf_value(v.formula2 or v.formula1)})"
    op = next(k for k, o in _ODF_OPS.items() if o == v.operator)
    call = "cell-content-text-length()" if length else "cell-content()"
    return f"of:{head}{call}{op}{_odf_value(v.formula1)}"


def _paras(text: str) -> str:
    return "".join(f"<text:p>{xmlio.plain(p)}</text:p>" for p in text.replace("\r", "").split("\n"))


def odf_xml(v: Validation, name: str, sheet_name: str) -> str:
    r, c = first(v.ranges)
    condition = odf_condition_text(v)
    attrs = f' table:condition="{xmlio.attr(condition)}"' if condition else ""
    attrs += f' table:allow-empty-cell="{"true" if v.allow_blank else "false"}"'
    if v.type == "list":
        attrs += f' table:display-list="{"unsorted" if v.dropdown else "none"}"'
    sheet = sheet_name if re.fullmatch(r"\w+", sheet_name) else "'" + sheet_name.replace("'", "''") + "'"
    base = f"{sheet}.{col_letter(c)}{r + 1}"
    out = f'<table:content-validation table:name="{name}"{attrs} table:base-cell-address="{xmlio.attr(base)}">'
    if v.show_input or v.prompt or v.prompt_title:
        out += (f'<table:help-message table:title="{xmlio.attr(v.prompt_title)}" table:display="'
                f'{"true" if v.show_input else "false"}">{_paras(v.prompt)}</table:help-message>')
    if v.show_error or v.error or v.error_title or v.error_style != "stop":
        out += (f'<table:error-message table:message-type="{v.error_style}" table:title="{xmlio.attr(v.error_title)}" '
                f'table:display="{"true" if v.show_error else "false"}">{_paras(v.error)}</table:error-message>')
    return out + "</table:content-validation>"


def odf_rule(el, ranges: tuple, wb: Workbook, q, text_of) -> Validation | None:
    """One table:content-validation over `ranges`."""
    r, c = first(ranges)
    base = re.search(r"\.\$?([A-Za-z]{1,3})\$?(\d{1,7})$", el.get(q("base-cell-address")) or "")
    dr = dc = 0
    if base:
        col = 0
        for ch in base.group(1).upper():
            col = col * 26 + ord(ch) - 64
        dr, dc = r - (int(base.group(2)) - 1), c - (col - 1)
    try:
        kind, op, one, two = odf_condition(el.get(q("condition")) or "", dr, dc, wb)
    except (ValueError, IndexError, KeyError):
        wb.note(LEFT_OUT)
        return None
    shown = el.get(q("display-list"))
    if shown == "sort-ascending":
        wb.note(SORTED)
    rule = Validation(ranges, kind, op, one, two, el.get(q("allow-empty-cell")) != "false", shown != "none")
    help_ = el.find(q("help-message"))
    if help_ is not None:
        rule.show_input = help_.get(q("display")) == "true"
        rule.prompt_title = help_.get(q("title")) or ""
        rule.prompt = "\n".join(text_of(p) for p in help_)
    bad = el.find(q("error-message"))
    if bad is not None:
        rule.show_error = bad.get(q("display")) == "true"
        style = bad.get(q("message-type")) or "stop"
        rule.error_style = style if style in STYLES else "stop"
        rule.error_title = bad.get(q("title")) or ""
        rule.error = "\n".join(text_of(p) for p in bad)
    if el.find(q("error-macro")) is not None:
        wb.note("Macros left out")
    return rule
