"""AutoFilter ranges with their plain criteria and the sort state: read from SpreadsheetML's autoFilter and sortState
(ECMA-376 18.3.2), from BIFF8's AutoFilter records ([MS-XLS] 2.4.31, the range in the _FilterDatabase name) and from
OpenDocument's database ranges (OpenDocument 1.3 Part 3, 9.4); written to SpreadsheetML and OpenDocument. Which rows
are hidden is kept by the rows themselves."""

from __future__ import annotations

import math
import re
import struct

from . import xmlio
from .model import MAX_COLS, MAX_ROWS, AutoFilter, FilterColumn, Sheet, Sort, Workbook, col_letter, col_number

LEFT_OUT = "Filters left out"
CRITERIA = "Filter criteria by colour, icon, date or a moving range left out"
JOINED = "Filter criteria that join columns with or left out"
SORT_BY = "Sorting by colour, icon or a list of its own left out"
ACROSS = "Sorting from left to right left out"
NAME = "_xlnm._FilterDatabase"
OPERATORS = ("equal", "notEqual", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual")
MAX_VALUES = 10_000  # of one column
MAX_KEYS = 64


def _num(v) -> float | None:
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) else None


def _text(x: float) -> str:
    return str(int(x)) if x.is_integer() and abs(x) < 1e15 else repr(x)


def _a1(rng: tuple, absolute: bool = False) -> str:
    r1, c1, r2, c2 = rng
    d = "$" if absolute else ""
    return f"{d}{col_letter(c1)}{d}{r1 + 1}:{d}{col_letter(c2)}{d}{r2 + 1}"


# ---- SpreadsheetML

def _true(v) -> bool:
    return v not in (None, "0", "false", "False")


def read_filter(el, sheet: Sheet, wb: Workbook, parse_range, q) -> None:
    """An autoFilter element; q(tag): its namespace's name."""
    ref = parse_range(el.get("ref") or "")
    if ref is None:
        wb.note(LEFT_OUT)
        return
    made = AutoFilter(ref)
    for col in el.iterfind(q("filterColumn")):
        k = _num(col.get("colId"))
        if k is None or not 0 <= k <= ref[3] - ref[1]:
            wb.note(CRITERIA)
            continue
        one = FilterColumn(int(k), button=not _true(col.get("hiddenButton")) and col.get("showButton") not in ("0", "false"))
        for child in col:
            tag = xmlio.local(child.tag)
            if tag == "filters":
                one.blank = _true(child.get("blank"))
                one.values = tuple(xmlio.unescape_x(f.get("val") or "") for f in child.iterfind(q("filter")))[:MAX_VALUES]
                if child.find(q("dateGroupItem")) is not None:
                    wb.note(CRITERIA)
            elif tag == "customFilters":
                one.both = _true(child.get("and"))
                said = [(f.get("operator", "equal"), xmlio.unescape_x(f.get("val") or ""))
                        for f in child.iterfind(q("customFilter"))][:2]
                one.custom = tuple(x for x in said if x[0] in OPERATORS)
                if len(one.custom) != len(said):
                    wb.note(CRITERIA)
            elif tag == "top10":
                n = _num(child.get("val"))
                if n is not None:
                    one.top = (child.get("top") not in ("0", "false"), _true(child.get("percent")), n)
            elif tag != "extLst":
                wb.note(CRITERIA)
        if one.values or one.blank or one.custom or one.top or not one.button:
            made.columns.append(one)
    state = el.find(q("sortState"))
    if state is not None:
        made.sort = read_sort(state, wb, parse_range, q)
    sheet.autofilter = made


def read_sort(el, wb: Workbook, parse_range, q) -> Sort | None:
    ref = parse_range(el.get("ref") or "")
    if ref is None:
        wb.note(LEFT_OUT)
        return None
    keys = []
    for c in el.iterfind(q("sortCondition")):
        rng = parse_range(c.get("ref") or "")
        if rng is None or c.get("sortBy", "value") != "value" or c.get("customList"):
            wb.note(SORT_BY)
        if rng is not None and c.get("sortBy", "value") == "value":
            keys.append((rng, _true(c.get("descending"))))
    return Sort(ref, tuple(keys[:MAX_KEYS]), _true(el.get("caseSensitive")), _true(el.get("columnSort")))


def _sort_xml(s: Sort) -> str:
    attrs = (' columnSort="1"' if s.across else "") + (' caseSensitive="1"' if s.case_sensitive else "")
    keys = "".join(f'<sortCondition{" descending=" + chr(34) + "1" + chr(34) if down else ""} ref="{_a1(rng)}"/>'
                   for rng, down in s.keys)
    return f'<sortState{attrs} ref="{_a1(s.ref)}">{keys}</sortState>'


def xlsx_xml(sheet: Sheet) -> str:
    """autoFilter and the sheet's own sortState, in CT_Worksheet's order."""
    out = ""
    f = sheet.autofilter
    if f is not None:
        cols = []
        for c in f.columns:
            body = ""
            if c.values or c.blank:
                blank = ' blank="1"' if c.blank else ""
                body = f"<filters{blank}>" + "".join(f'<filter val="{xmlio.attr(v)}"/>' for v in c.values) + "</filters>"
            elif c.custom:
                said = "".join(f'<customFilter{"" if op == "equal" else f" operator={chr(34)}{op}{chr(34)}"} val="{xmlio.attr(v)}"/>'
                               for op, v in c.custom)
                body = f'<customFilters{" and=" + chr(34) + "1" + chr(34) if c.both else ""}>{said}</customFilters>'
            elif c.top:
                top, percent, n = c.top
                body = (f'<top10{"" if top else " top=" + chr(34) + "0" + chr(34)}'
                        f'{" percent=" + chr(34) + "1" + chr(34) if percent else ""} val="{_text(float(n))}"/>')
            hidden = "" if c.button else ' hiddenButton="1"'
            cols.append(f'<filterColumn colId="{c.col}"{hidden}>{body}</filterColumn>')
        inner = "".join(cols) + (_sort_xml(f.sort) if f.sort else "")
        out = f'<autoFilter ref="{_a1(f.ref)}">{inner}</autoFilter>' if inner else f'<autoFilter ref="{_a1(f.ref)}"/>'
    if sheet.sort is not None:
        out += _sort_xml(sheet.sort)
    return out


def defined_names(wb: Workbook, quote) -> list:
    """(sheet index, formula) of the _FilterDatabase names Excel wants beside its filters and the workbook lacks."""
    have = {d.sheet for d in wb.names if d.name.lower() == NAME.lower()}
    return [(i, f"{quote(s.name)}!{_a1(s.autofilter.ref, True)}")
            for i, s in enumerate(wb.sheets) if s.autofilter is not None and i not in have]


# ---- Excel 97-2003

_SIGNS = {1: "lessThan", 2: "equal", 3: "lessThanOrEqual", 4: "greaterThan", 5: "notEqual", 6: "greaterThanOrEqual"}


def xls_record(d: bytes, columns: list, wb: Workbook) -> None:
    """An AutoFilter record: the criteria of one column."""
    try:
        col, flags = struct.unpack_from("<HH", d)
        one = FilterColumn(col, both=not flags & 3)
        if flags & 0x10:
            one.top = (bool(flags & 0x20), bool(flags & 0x40), float(flags >> 7))
            one.both = False
            columns.append(one)
            return
        at, said = 24, []
        for k in (4, 14):
            vt, sign = d[k], d[k + 1]
            if vt == 0:
                continue
            if vt in (0x0C, 0x0E):
                said.append(("blank" if vt == 0x0C else "notEqual", " "))
                continue
            if vt == 2:
                rk = struct.unpack_from("<I", d, k + 2)[0]
                x = float(rk >> 2) - (1 << 30 if rk & 0x80000000 else 0) if rk & 2 else struct.unpack(
                    "<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0]
                value = _text(x / 100 if rk & 1 else x)
            elif vt == 4:
                value = _text(struct.unpack_from("<d", d, k + 2)[0])
            elif vt == 6:
                cch = d[k + 6]
                wide = d[at] & 1
                size = cch * (2 if wide else 1)
                value = d[at + 1:at + 1 + size].decode("utf-16-le" if wide else "latin-1", "replace")
                at += 1 + size
            elif vt == 8:
                value = ("TRUE" if d[k + 2] else "FALSE") if not d[k + 3] else None
                if value is None:
                    wb.note(CRITERIA)
                    continue
            else:
                wb.note(CRITERIA)
                continue
            said.append((_SIGNS[sign], value))
        one_of = len(said) == 1 or bool(flags & 3)
        if said and one_of and all(op == "blank" or (op == "equal" and not set("*?") & set(v)) for op, v in said):
            one.values = tuple(v for op, v in said if op == "equal")
            one.blank = any(op == "blank" for op, _v in said)
            one.both = False
        else:
            one.custom = tuple(("equal", "") if op == "blank" else (op, v) for op, v in said)
            one.both = one.both and len(one.custom) > 1
        if one.values or one.blank or one.custom:
            columns.append(one)
    except (struct.error, IndexError, KeyError, ValueError, OverflowError):
        wb.note(CRITERIA)


# ---- OpenDocument

_WILD = (("contains", "does-not-contain", "*", "*"), ("begins-with", "does-not-begin-with", "", "*"),
         ("ends-with", "does-not-end-with", "*", ""))
_ODF_OPS = {"=": "equal", "!=": "notEqual", ">": "greaterThan", ">=": "greaterThanOrEqual", "<": "lessThan",
            "<=": "lessThanOrEqual"}
_TOPS = {"top values": (True, False), "bottom values": (False, False), "top percent": (True, True),
         "bottom percent": (False, True)}
_ADDRESS = re.compile(r"\$?('(?:[^']|'')*'|[^.':]+)\.\$?([A-Za-z]{1,3})\$?(\d{1,7})")


def address(text: str) -> tuple | None:
    """(sheet's name, (r1, c1, r2, c2)) of "Sheet1.A1:Sheet1.D11"."""
    found = _ADDRESS.findall(text or "")
    if not found:
        return None
    sheet = found[0][0]
    if sheet.startswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    cells = [(int(r) - 1, col_number(c.upper())) for _s, c, r in (found[0], found[-1])]
    (r1, c1), (r2, c2) = cells
    if not (0 <= r1 <= r2 < MAX_ROWS and 0 <= c1 <= c2 < MAX_COLS):
        return None
    return sheet, (r1, c1, r2, c2)


def _conditions(el, q, depth: int = 0):
    """The filter tree as (and/or, children), a condition as itself."""
    tag = xmlio.local(el.tag)
    if tag == "filter-condition":
        return el
    if tag in ("filter-and", "filter-or") and depth < 4:
        return tag[7:], [x for x in (_conditions(c, q, depth + 1) for c in el) if x is not None]
    return None


def _groups(tree) -> list | None:
    """[(field, joined by and, conditions)] when every column's conditions stand together; None: columns joined by or."""
    def fields(node):
        if isinstance(node, tuple):
            return {f for c in node[1] for f in fields(c)}
        return {node.get(f"{{{node.tag[1:].partition('}')[0]}}}field-number")}

    def leaves(node):
        return [x for c in node[1] for x in leaves(c)] if isinstance(node, tuple) else [node]

    if not isinstance(tree, tuple):
        return [(next(iter(fields(tree))), False, [tree])]
    if len(fields(tree)) == 1:
        return [(next(iter(fields(tree))), tree[0] == "and", leaves(tree))]
    if tree[0] != "and":
        return None
    out: dict = {}
    for child in tree[1]:
        if len(fields(child)) != 1:
            return None
        field = next(iter(fields(child)))
        if field in out:  # two conditions of one column side by side: both must hold
            out[field] = (True, out[field][1] + leaves(child))
        else:
            out[field] = (isinstance(child, tuple) and child[0] == "and", leaves(child))
    return [(f, both, conds) for f, (both, conds) in out.items()]


def _column(k: int, both: bool, conds: list, q, wb: Workbook) -> FilterColumn | None:
    one = FilterColumn(k)
    said = []
    for c in conds:
        op, value = c.get(q("operator")) or "", c.get(q("value")) or ""
        items = [x.get(q("value")) or "" for x in c.iterfind(q("filter-set-item"))]
        if op == "=" and items:
            said += [("equal", v) if v else ("blank", "") for v in items]  # an empty one stands for the blanks
        elif op == "empty":
            said.append(("blank", ""))
        elif op == "!empty":
            said.append(("notEqual", " "))
        elif op in _TOPS and _num(value) is not None:
            one.top = (*_TOPS[op], _num(value))
        elif op in _ODF_OPS:
            said.append((_ODF_OPS[op], value))
        else:
            for plain, negated, before, after in _WILD:
                if op in (plain, negated):
                    said.append(("equal" if op == plain else "notEqual", before + value + after))
                    break
            else:
                wb.note(CRITERIA)
    wild = any(set("*?") & set(v) for _op, v in said)
    if said and all(op in ("equal", "blank") for op, _v in said) and not wild and (len(said) == 1 or not both):
        one.values = tuple(v for op, v in said if op == "equal")[:MAX_VALUES]
        one.blank = any(op == "blank" for op, _v in said)
    elif said:
        if len(said) > 2:
            wb.note(CRITERIA)
        one.custom = tuple(("equal", "") if op == "blank" else (op, v) for op, v in said[:2])
        one.both = both and len(one.custom) > 1
    return one if one.values or one.blank or one.custom or one.top else None


def odf_read(el, wb: Workbook, q) -> None:
    """A table:database-range: an autofilter when it has buttons, a sort state when it has a sort."""
    found = address(el.get(q("target-range-address")))
    sheet = next((s for s in wb.sheets if found and s.name == found[0]), None)
    buttons = el.get(q("display-filter-buttons")) == "true"
    tree = el.find(q("filter"))
    order = el.find(q("sort"))
    if sheet is None or (not buttons and order is None):
        if tree is not None:
            wb.note(LEFT_OUT)
        return
    ref = found[1]
    sort = None
    if order is not None:
        first = ref[0] + (el.get(q("contains-header")) != "false" and ref[0] < ref[2])
        keys = []
        for by in order.iterfind(q("sort-by")):
            k = _num(by.get(q("field-number")))
            if k is None or not 0 <= k <= ref[3] - ref[1]:
                wb.note(SORT_BY)
                continue
            keys.append(((first, ref[1] + int(k), ref[2], ref[1] + int(k)), by.get(q("order")) == "descending"))
        sort = Sort((first, ref[1], ref[2], ref[3]), tuple(keys[:MAX_KEYS]), order.get(q("case-sensitive")) == "true")
    if not buttons:
        sheet.sort = sort
        if tree is not None:
            wb.note(LEFT_OUT)
        return
    made = AutoFilter(ref, sort=sort)
    if tree is not None and len(tree):
        node = _conditions(tree[0], q)
        groups = _groups(node) if node is not None else None
        if groups is None:
            wb.note(JOINED)
        for field, both, conds in groups or ():
            k = _num(field)
            if k is None or not 0 <= k <= ref[3] - ref[1]:
                wb.note(CRITERIA)
                continue
            one = _column(int(k), both, conds, q, wb)
            if one:
                made.columns.append(one)
    sheet.autofilter = made


def _odf_condition(field: int, op: str, value: str, items: tuple = ()) -> str:
    # as LibreOffice writes them: only a top or bottom count is said to be a number (it drops the value of others so marked)
    kind = ' table:data-type="number"' if op in _TOPS else ""
    said = "".join(f'<table:filter-set-item table:value="{xmlio.attr(v)}"/>' for v in items)
    return (f'<table:filter-condition table:field-number="{field}" table:operator="{xmlio.attr(op)}" '
            f'table:value="{xmlio.attr(value)}"{kind}' + (f">{said}</table:filter-condition>" if said else "/>"))


def _odf_custom(field: int, op: str, value: str, wb: Workbook) -> str:
    if op == "notEqual" and value == " ":
        return _odf_condition(field, "!empty", "0")
    if op == "equal" and value == "":
        return _odf_condition(field, "empty", "0")
    if op in ("equal", "notEqual") and set("*?") & set(value):
        inner = value.strip("*")
        for plain, negated, before, after in _WILD:
            if not set("*?~") & set(inner) and value == before + inner + after:
                return _odf_condition(field, plain if op == "equal" else negated, inner)
        wb.note("Filter wildcards kept as plain text")
    return _odf_condition(field, next(k for k, v in _ODF_OPS.items() if v == op), value)


def _odf_column(c: FilterColumn, wb: Workbook) -> str:
    if c.values or c.blank:
        # ticked values and blanks go in one condition, with an empty item for the blanks: LibreOffice drops an "or"
        # inside the "and" that joins the columns
        items = (*c.values, "") if c.values and c.blank else c.values
        parts = [_odf_condition(c.col, "=", c.values[0], items if len(items) > 1 else ()) if c.values
                 else _odf_condition(c.col, "empty", "0")]
    elif c.custom:
        parts = [_odf_custom(c.col, op, v, wb) for op, v in c.custom]
    elif c.top:
        top, percent, n = c.top
        parts = [_odf_condition(c.col, next(k for k, v in _TOPS.items() if v == (top, percent)), _text(float(n)))]
    else:
        return ""
    if len(parts) == 1:
        return parts[0]
    tag = "filter-and" if c.both and c.custom else "filter-or"
    return f"<table:{tag}>{''.join(parts)}</table:{tag}>"


def _odf_sort(s: Sort, first_col: int, wb: Workbook) -> str:
    if s.across:
        wb.note(ACROSS)
        return ""
    keys = "".join(f'<table:sort-by table:field-number="{rng[1] - first_col}"'
                   + (' table:order="descending"' if down else ' table:order="ascending"') + "/>"
                   for rng, down in s.keys if rng[1] >= first_col)
    case = ' table:case-sensitive="true"' if s.case_sensitive else ""
    return f"<table:sort{case}>{keys}</table:sort>" if keys else ""


def odf_xml(wb: Workbook) -> str:
    """table:database-ranges, "" when the workbook has no filter and no sort state."""
    out = []
    for i, sheet in enumerate(wb.sheets):
        quoted = sheet.name if re.fullmatch(r"\w+", sheet.name) else "'" + sheet.name.replace("'", "''") + "'"

        def target(r, quoted=quoted):
            return xmlio.attr(f"{quoted}.{col_letter(r[1])}{r[0] + 1}:{quoted}.{col_letter(r[3])}{r[2] + 1}")

        f = sheet.autofilter
        if f is not None:
            cols = [x for x in (_odf_column(c, wb) for c in f.columns) if x]
            if any(not c.button for c in f.columns):
                wb.note("Hidden filter buttons shown again")
            body = ""
            if cols:
                body = f"<table:filter>{cols[0] if len(cols) == 1 else '<table:filter-and>' + ''.join(cols) + '</table:filter-and>'}</table:filter>"
            if f.sort:
                body += _odf_sort(f.sort, f.ref[1], wb)
            out.append(f'<table:database-range table:name="__Anonymous_Sheet_DB__{i}" table:target-range-address="{target(f.ref)}" '
                       f'table:display-filter-buttons="true">{body}</table:database-range>')
        if sheet.sort is not None:
            body = _odf_sort(sheet.sort, sheet.sort.ref[1], wb)
            if body and f is None:  # a sheet has one unnamed range here
                out.append(f'<table:database-range table:name="__Anonymous_Sheet_DB__{i}" table:target-range-address="{target(sheet.sort.ref)}" '
                           f'table:contains-header="false">{body}</table:database-range>')
            elif body:
                wb.note("A sheet's second sort state left out")
    return f"<table:database-ranges>{''.join(out)}</table:database-ranges>" if out else ""
