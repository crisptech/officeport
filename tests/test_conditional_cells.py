"""Conditional formatting on spreadsheet pages: each kind of rule with a cell it holds for and one it doesn't,
priorities and stopIfTrue, references that move with the cell, data bars and color scales, what is reported as
left out, and damaged input."""

from __future__ import annotations

import copy
import datetime as dt
import zipfile

import pytest

import officeport
from officeport.sheet import pages, read, write
from officeport.sheet.conditional import Conditions

openpyxl = pytest.importorskip("openpyxl")
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule, Rule
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle

RED, GREEN, BLUE = "FF0000", "00FF00", "0000FF"
CF = "Conditional formatting left out"


def fill(color: str = RED) -> PatternFill:
    return PatternFill(bgColor="FF" + color)  # a solid fill's color in a dxf is its background


def rule(kind: str, color: str = RED, **more) -> Rule:
    said = {k: more.pop(k) for k in ("font", "border") if k in more}
    paint = fill(color) if color else None
    return Rule(type=kind, dxf=DifferentialStyle(fill=paint, **said), **more)


def book(tmp_path, values, *rules, ranges: str | None = None, more=None):
    """A workbook with `values` down column A (or rows of them) and rules over `ranges`."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for r, row in enumerate(values, 1):
        for c, v in enumerate(row if isinstance(row, list) else [row], 1):
            if v is not None:
                ws.cell(r, c, v)
    ranges = ranges or f"A1:A{len(values)}"
    for one in rules:
        ws.conditional_formatting.add(ranges, one)
    if more:
        more(ws)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    return path


def looks(path) -> Conditions:
    wb = read(path)
    return Conditions(wb, wb.sheets[0])


def fills(path, rows: int, col: int = 0) -> list:
    """The fill color the rules give each cell of a column, None where they give none."""
    cond = looks(path)
    out = []
    for r in range(rows):
        look = cond.at(r, col)
        out.append(look.fill.fg if look and look.fill else None)
    return out


def held(tmp_path, values, *rules, **kw) -> str:
    """A string of x (the cell is filled) and . (it isn't) down column A."""
    return "".join("x" if f else "." for f in fills(book(tmp_path, values, *rules, **kw), len(values)))


@pytest.mark.parametrize(("operator", "formula", "want"), [
    ("lessThan", ["5"], "x...."), ("lessThanOrEqual", ["5"], "xx..."), ("equal", ["5"], ".x..."),
    ("notEqual", ["5"], "x.xxx"), ("greaterThanOrEqual", ["5"], ".xxx."), ("greaterThan", ["5"], "..xx."),
    ("between", ["5", "9"], ".xx.."), ("between", ["9", "5"], ".xx.."), ("notBetween", ["5", "9"], "x..xx"),
])
def test_cell_is(tmp_path, operator, formula, want):
    # the last cell is text: above every number, and between none
    values = [4, 5, 9, 10, "word"]
    if operator in ("greaterThan", "greaterThanOrEqual"):
        want = want[:4] + "x"
    assert held(tmp_path, values, CellIsRule(operator=operator, formula=formula, fill=fill())) == want


def test_cell_is_text_blank_and_error(tmp_path):
    values = ["Yes", "no", None, "#DIV/0!", "YES "]
    assert held(tmp_path, values, CellIsRule(operator="equal", formula=['"yes"'], fill=fill())) == "x...."
    # a blank counts as 0 next to a number and as "" next to text; an error holds for nothing
    assert held(tmp_path, [None, 1, "#N/A"], CellIsRule(operator="equal", formula=["0"], fill=fill())) == "x.."
    assert held(tmp_path, [None, "a", "#N/A"], CellIsRule(operator="equal", formula=['""'], fill=fill())) == "x.."
    assert held(tmp_path, [None, -1], CellIsRule(operator="lessThan", formula=["-0.5"], fill=fill())) == ".x"
    assert held(tmp_path, [True, 1], CellIsRule(operator="equal", formula=["TRUE"], fill=fill())) == "x."


def test_dates_compare_as_their_serial_numbers(tmp_path):
    values = [dt.datetime(2020, 1, 1), dt.datetime(2021, 1, 1)]  # noqa: DTZ001
    assert held(tmp_path, values, CellIsRule(operator="greaterThan", formula=["44000"], fill=fill())) == ".x"


def test_references_move_with_the_cell(tmp_path):
    values = [[1, 0], [2, 3], [5, 4]]
    greater = CellIsRule(operator="greaterThan", formula=["B1"], fill=fill())
    assert held(tmp_path, values, greater, ranges="A1:A3") == "x.x"
    fixed = CellIsRule(operator="greaterThan", formula=["$B$2"], fill=fill())
    assert held(tmp_path, values, fixed, ranges="A1:A3") == "..x"
    # relative to the top left of the range, not to A1
    low = CellIsRule(operator="greaterThan", formula=["B2"], fill=fill())
    assert held(tmp_path, values, low, ranges="A2:A3") == "..x"
    low = CellIsRule(operator="greaterThan", formula=["B2"], fill=fill())
    assert held(tmp_path, [[1, 0], [2, 1], [5, 9]], low, ranges="A2:A3") == ".x."


def test_references_move_across_columns_and_to_other_sheets(tmp_path):
    def other(ws):
        ws.parent.create_sheet("Lim its")["A1"] = 1

    over = CellIsRule(operator="greaterThan", formula=["'Lim its'!$A$1"], fill=fill())
    path = book(tmp_path, [[2, 4]], over, ranges="A1:B1", more=other)
    assert fills(path, 1) == [RED] and fills(path, 1, col=1) == [RED]
    right = CellIsRule(operator="greaterThan", formula=["C1"], fill=fill())
    path = book(tmp_path, [[5, 5, 1, 9]], right, ranges="A1:B1")
    assert fills(path, 1) == [RED] and fills(path, 1, col=1) == [None]
    gone = CellIsRule(operator="notEqual", formula=["Nowhere!A1"], fill=fill())
    assert held(tmp_path, [1], gone) == "."


@pytest.mark.parametrize(("kind", "want"), [
    ("containsText", "x.x.."), ("notContainsText", ".x.xx"), ("beginsWith", "x...."), ("endsWith", "..x.."),
])
def test_text_rules(tmp_path, kind, want):
    values = ["Apple pie", "banana", "pineAPPLE", None, "#N/A"]
    if kind == "beginsWith":
        values[2] = "pineAPPLE x"
    assert held(tmp_path, values, rule(kind, text="apple", formula=["TRUE"])) == want


def test_text_rules_read_numbers_as_shown(tmp_path):
    assert held(tmp_path, [12, 3.0, True], rule("endsWith", text="2")) == "x.."
    assert held(tmp_path, [12, 3.0, True], rule("containsText", text="3")) == ".x."


def test_blanks_and_errors(tmp_path):
    values = [None, "  ", 0, "#REF!"]
    assert held(tmp_path, values, rule("containsBlanks")) == "xx.."
    assert held(tmp_path, values, rule("notContainsBlanks")) == "..x."
    assert held(tmp_path, values, rule("containsErrors")) == "...x"
    assert held(tmp_path, values, rule("notContainsErrors")) == "xxx."


def test_duplicates_and_uniques(tmp_path):
    values = ["a", "A", 1, "1", 1, 2, None, None]
    assert held(tmp_path, values, rule("duplicateValues")) == "xx x . ..".replace(" ", "")[:3] + ".x..."
    assert held(tmp_path, values, rule("uniqueValues")) == "...x.x.."


def test_duplicates_count_the_whole_range_once(tmp_path):
    # two ranges that overlap don't make a value its own duplicate
    assert held(tmp_path, [7, 8], rule("duplicateValues"), ranges="A1:A2 A1:A1") == ".."
    assert held(tmp_path, [7, 7], rule("duplicateValues"), ranges="A1 A2") == "xx"


@pytest.mark.parametrize(("more", "want"), [
    ({"rank": 2}, "...xx."), ({"rank": 2, "bottom": True}, "xx...."), ({"rank": 40, "percent": True}, "...xx."),
    ({"rank": 39, "percent": True}, "....x."), ({"rank": 1, "percent": True}, "....x."), ({"rank": 0}, "......"),
    ({"rank": 99}, "xxxxx."),
])
def test_top_and_bottom(tmp_path, more, want):
    assert held(tmp_path, [1, 2, 3, 4, 5, "text"], rule("top10", **more)) == want


def test_top_keeps_ties(tmp_path):
    assert held(tmp_path, [5, 4, 4, 1], rule("top10", rank=2)) == "xxx."


@pytest.mark.parametrize(("more", "want"), [
    ({}, "...xx"), ({"aboveAverage": False}, "xx..."), ({"equalAverage": True}, "..xxx"),
    ({"aboveAverage": False, "equalAverage": True}, "xxx.."), ({"stdDev": 1}, "....x"),
    ({"aboveAverage": False, "stdDev": 1}, "x....",),
])
def test_above_and_below_average(tmp_path, more, want):
    # mean 3, standard deviation of the values 1.41
    assert held(tmp_path, [1, 2, 3, 4, 5], rule("aboveAverage", **more)) == want


def test_statistics_over_no_numbers(tmp_path):
    values = ["a", None]
    assert held(tmp_path, values, rule("top10"), rule("aboveAverage")) == ".."
    scale = ColorScaleRule(start_type="percentile", start_value=10, start_color=RED, end_type="percent",
                           end_value=90, end_color=BLUE)
    path = book(tmp_path, values, scale, DataBarRule(start_type="min", end_type="max", color=RED))
    assert fills(path, 2) == [None, None] and looks(path).at(0, 0) is None


def test_one_comparison_as_a_formula(tmp_path):
    values = [[1, 2], [3, 2], [None, -1]]
    assert held(tmp_path, values, FormulaRule(formula=["A1>B1"], fill=fill()), ranges="A1:A3") == ".xx"
    assert held(tmp_path, values, FormulaRule(formula=["$B1<=2"], fill=fill()), ranges="A1:A3") == "xxx"
    assert held(tmp_path, values, FormulaRule(formula=["3=A1"], fill=fill()), ranges="A1:A3") == ".x."


@pytest.mark.parametrize("formula", ["OFFSET(A1,1,0)>1", "LOOKUP(A1,A1:A2)>1", "A1:A2>1", "SUM((A1:A2>1)*1)", "Nowhere>1", "INDIRECT(\"A1\")>1"])
def test_formulas_not_worked_out_are_reported_not_drawn(tmp_path, formula):
    path = book(tmp_path, [2, 2], FormulaRule(formula=[formula], fill=fill()), rule("containsBlanks", color=BLUE))
    assert fills(path, 2) == [None, None]
    wb = read(path)
    _pages, notes = pages.layout(wb)
    assert notes["Conditional formatting rules of type expression left out"] == 1
    assert sum(notes.values()) == 1


def test_priority_and_stop_if_true(tmp_path):
    def both(stop, first=1, second=2):
        a = rule("cellIs", RED, operator="greaterThan", formula=["1"], stopIfTrue=stop, font=Font(bold=True))
        b = rule("cellIs", BLUE, operator="greaterThan", formula=["0"], font=Font(italic=True))
        a.priority, b.priority = first, second
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([2])
        ws.append([1])
        for one in (a, b):
            ws.conditional_formatting.add("A1:A2", one)
        for block in ws.conditional_formatting:  # openpyxl numbers them as added
            block.rules[0].priority, block.rules[1].priority = first, second
        wb.save(tmp_path / "p.xlsx")
        cond = looks(tmp_path / "p.xlsx")
        return cond.at(0, 0), cond.at(1, 0)

    look, low = both(False)
    assert look.fill.fg == RED and look.font == {"bold": True, "italic": True}  # each property from the first
    assert low.fill.fg == BLUE and low.font == {"italic": True}
    look, low = both(True)
    assert look.font == {"bold": True} and low.fill.fg == BLUE  # stop only where the rule holds
    def colors(ws):
        for color in (RED, BLUE):
            ws.conditional_formatting.add("A1", rule("cellIs", None, operator="greaterThan", formula=["0"],
                                                     font=Font(color="FF" + color)))

    assert looks(book(tmp_path, [1], more=colors)).at(0, 0).font == {"color": RED}
    look, _low = both(False, first=2, second=1)
    assert look.fill.fg == BLUE


def test_priority_over_two_elements(tmp_path):
    def two(ws):
        ws.conditional_formatting.add("A1", CellIsRule(operator="greaterThan", formula=["0"], fill=fill(RED)))
        ws.conditional_formatting.add("A1:A2", CellIsRule(operator="greaterThan", formula=["0"], fill=fill(BLUE)))

    assert fills(book(tmp_path, [1, 1], more=two), 2) == [RED, BLUE]


def test_color_scales(tmp_path):
    two = ColorScaleRule(start_type="min", start_color="FF000000", end_type="max", end_color="FF00C800")
    path = book(tmp_path, [0, 5, 10, "word", None], two)
    assert fills(path, 5) == ["000000", "006400", "00C800", None, None]
    three = ColorScaleRule(start_type="num", start_value=2, start_color="FF0000", mid_type="percent", mid_value=50,
                           mid_color="FFFFFF", end_type="num", end_value=8, end_color="0000FF")
    assert fills(book(tmp_path, [0, 2, 5, 8, 10], three), 5) == ["FF0000", "FF0000", "FFFFFF", "0000FF", "0000FF"]
    # the middle percentile of 0, 1, 2, 3, 100 is 2
    mid = ColorScaleRule(start_type="min", start_color="FF0000", mid_type="percentile", mid_value=50,
                         mid_color="00FF00", end_type="max", end_color="0000FF")
    assert fills(book(tmp_path, [0, 1, 2, 3, 100], mid), 5)[2] == "00FF00"
    # a point given by a cell
    cell = ColorScaleRule(start_type="num", start_value="B1", start_color="FF0000", end_type="max", end_color="0000FF")
    assert fills(book(tmp_path, [[0, 4], [4], [8]], cell, ranges="A1:A3"), 3) == ["FF0000", "FF0000", "0000FF"]


def test_color_scale_and_fill_rules_share_the_fill_by_priority(tmp_path):
    def pair():  # fresh each time: openpyxl numbers a rule once
        return (ColorScaleRule(start_type="min", start_color="000000", end_type="max", end_color="FFFFFF"),
                CellIsRule(operator="greaterThan", formula=["5"], fill=fill()))

    scale, red = pair()
    assert fills(book(tmp_path, [0, 10], red, scale), 2) == ["000000", RED]
    scale, red = pair()
    assert fills(book(tmp_path, [0, 10], scale, red), 2) == ["000000", "FFFFFF"]


def test_data_bars(tmp_path):
    bar = DataBarRule(start_type="min", end_type="max", color="FF638EC6")
    cond = looks(book(tmp_path, [0, 5, 10, "word", None], bar))
    assert [cond.at(r, 0).bar[:3] for r in range(3)] == [(0.0, 0.1, "638EC6"), (0.0, 0.5, "638EC6"), (0.0, 0.9, "638EC6")]
    assert cond.at(3, 0) is None and cond.at(4, 0) is None and not cond.at(0, 0).hide
    full = DataBarRule(start_type="num", start_value=0, end_type="num", end_value=4, color=RED, showValue=False,
                       minLength=0, maxLength=100)
    cond = looks(book(tmp_path, [-1, 1, 9], full))
    assert [cond.at(r, 0).bar[1] for r in range(3)] == [0.0, 0.25, 1.0] and cond.at(1, 0).hide
    same = looks(book(tmp_path, [3, 3], bar))
    assert same.at(0, 0).bar[1] == 0.9


def ops_of(path, kind: str):
    made, notes = pages.layout(read(path))
    return [op for p in made for op in p["ops"] if op[0] == kind], notes


def bar_widths(path) -> list:
    """The widths of the fading data bars on the pages."""
    return [op[3][2] - op[3][0] for op in ops_of(path, "SH")[0]]


def test_drawn_on_the_page(tmp_path):
    thick = Side(style="thick", color="FF00FF00")
    look = rule("cellIs", operator="equal", formula=["1"], font=Font(color="FF0000FF", bold=True),
                border=Border(left=thick, bottom=thick))
    path = book(tmp_path, [1, 2], look, more=lambda ws: ws.__setitem__("C2", "."))
    rects, notes = ops_of(path, "R")
    assert [r[5] for r in rects] == [RED] and not notes
    lines, _ = ops_of(path, "L")
    assert [line[6] for line in lines] == [GREEN, GREEN]
    texts, _ = ops_of(path, "T")
    assert [t[7] for t in texts][:2] == [BLUE, "000000"]


def test_rule_color_wins_over_number_format_and_off_values_are_off(tmp_path):
    def styled(ws):
        ws["A1"].number_format = "[Green]0"
        ws["A1"].font = Font(bold=True, underline="single")

    plain = rule("cellIs", None, operator="equal", formula=["1"], font=Font(color="FF0000FF"))
    path = book(tmp_path, [1], plain, more=styled)
    # openpyxl leaves out what is off: say it as Excel does
    path = patched(tmp_path, path, "<dxf><font>", '<dxf><font><b val="0"/><u val="none"/>', part="xl/styles.xml")
    texts, _ = ops_of(path, "T")
    assert [t[7] for t in texts] == [BLUE]
    wb = read(path)
    st = wb.styles[wb.sheets[0].cell(0, 0).style]
    got = Conditions(wb, wb.sheets[0]).at(0, 0).style(st)
    assert not got.font.bold and got.font.underline is None and st.font.bold


def test_empty_cells_in_the_printed_area(tmp_path):
    def corner(ws):
        ws["C4"] = "."

    path = book(tmp_path, [1], rule("containsBlanks"), ranges="B1:B1048576", more=corner)
    rects, _ = ops_of(path, "R")
    assert len(rects) == 4  # B1 to B4: the printed rows, not the whole column
    whole = patched(tmp_path, path, 'sqref="B1:B1048576"', 'sqref="B:B"')
    assert len(ops_of(whole, "R")[0]) == 4
    whole = patched(tmp_path, path, 'sqref="B1:B1048576"', 'sqref="$2:$2"')
    assert len(ops_of(whole, "R")[0]) == 3


def test_merged_cells_take_the_top_left(tmp_path):
    def merge(ws):
        ws.merge_cells("A1:B2")
        ws["D4"] = "."

    over = CellIsRule(operator="greaterThan", formula=["0"], fill=fill(), border=Border(right=Side("thin")))
    path = book(tmp_path, [5], over, ranges="A1:B2", more=merge)
    rects, _ = ops_of(path, "R")
    lines, _ = ops_of(path, "L")
    assert len(rects) == 1 and rects[0][5] == RED
    assert len(lines) == 2 and len({line[1] for line in lines}) == 1  # its right edge, both rows
    def styled(ws):  # a cell inside the merge that the file stores: it takes the top left cell's look
        merge(ws)
        ws.cell(1, 2).border = Border(top=Side("thin", color="FF" + GREEN))

    right = CellIsRule(operator="greaterThan", formula=["0"], border=Border(right=Side("thin", color="FF" + BLUE)))
    lines, _ = ops_of(book(tmp_path, [5], right, ranges="A1", more=styled), "L")
    assert [line[6] for line in lines].count(BLUE) == 2  # both rows of the right edge
    bar = DataBarRule(start_type="num", start_value=0, end_type="num", end_value=5, color=BLUE, maxLength=100)
    wide = bar_widths(book(tmp_path, [5], bar, more=merge))
    assert len(wide) == 1 and wide[0] > 90  # two columns wide


def test_bar_drawn_and_value_hidden(tmp_path):
    hidden = DataBarRule(start_type="num", start_value=0, end_type="num", end_value=10, color=BLUE, showValue=False)
    bars, _ = ops_of(book(tmp_path, [5, "label"], hidden), "SH")
    assert [b[4][0] for b in bars] == [(0.0, BLUE)]
    texts, _ = ops_of(book(tmp_path, [5, "label"], hidden), "T")
    assert len(texts) == 1
    full = DataBarRule(start_type="num", start_value=0, end_type="num", end_value=5, color=BLUE, maxLength=100)
    half = DataBarRule(start_type="num", start_value=0, end_type="num", end_value=10, color=BLUE, maxLength=100,
                       minLength=0)
    wide = bar_widths(book(tmp_path, [5], full))[0]
    assert bar_widths(book(tmp_path, [5], half))[0] == pytest.approx(wide / 2)


def patched(tmp_path, path, old: str, new: str, part: str = "xl/worksheets/sheet1.xml"):
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    assert old.encode() in parts[part]
    parts[part] = parts[part].replace(old.encode(), new.encode(), 1)
    target = tmp_path / "patched.xlsx"
    with zipfile.ZipFile(target, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return target


@pytest.mark.parametrize(("old", "new"), [
    ('dxfId="0"', ""), ('dxfId="0"', 'dxfId="7"'), ('dxfId="0"', 'dxfId="-1"'), ('dxfId="0"', 'dxfId="x"'),
])
def test_a_missing_format_draws_nothing(tmp_path, old, new):
    path = book(tmp_path, [1], CellIsRule(operator="equal", formula=["1"], fill=fill()))
    assert held(tmp_path, [1], CellIsRule(operator="equal", formula=["1"], fill=fill())) == "x"
    assert fills(patched(tmp_path, path, old, new), 1) == [None]


@pytest.mark.parametrize(("old", "new"), [
    ('sqref="A1:A2"', 'sqref="nonsense"'), ('sqref="A1:A2"', 'sqref="ZZZZ:ZZZZ 0:0"'), ('sqref="A1:A2"', ""),
    ('operator="equal"', 'operator="sideways"'), ("<formula>1</formula>", ""), ('type="cellIs"', ""),
    ("<formula>1</formula>", "<formula>1e999</formula>"),
])
def test_damaged_rules_are_left_out_without_an_error(tmp_path, old, new):
    path = book(tmp_path, [1, 1], CellIsRule(operator="equal", formula=["1"], fill=fill()))
    out = officeport.convert(patched(tmp_path, path, old, new), tmp_path / "out.pdf")
    assert sum(n for line, n in out["unsupported"].items() if line.startswith("Conditional")) == 1


@pytest.mark.parametrize(("old", "new"), [
    ('<cfvo type="max"', '<cfvo type="strange"'), ('<cfvo type="max"', '<cfvo type="num" val="nope"'),
    ("<color ", "<nocolor "),
])
def test_damaged_scales(tmp_path, old, new):
    scale = ColorScaleRule(start_type="min", start_color=RED, end_type="max", end_color=BLUE)
    path = patched(tmp_path, book(tmp_path, [1, 2], scale), old, new)
    assert fills(path, 2) == [None, None]
    assert officeport.convert(path, tmp_path / "out.pdf")["unsupported"] == {
        "Conditional formatting rules of type colorScale left out": 1}


def test_absurd_numbers(tmp_path):
    scale = ColorScaleRule(start_type="percent", start_value=1e308, start_color=RED, end_type="percentile",
                           end_value=-1e308, end_color=BLUE)
    path = book(tmp_path, [1e308, -1e308, 0], scale, rule("top10", rank=10**12), rule("aboveAverage", stdDev=1))
    officeport.convert(path, tmp_path / "out.pdf")
    # points too far apart to be numbers: nothing is colored
    scale = ColorScaleRule(start_type="percent", start_value=10, start_color=RED, end_type="max", end_color=BLUE)
    assert fills(book(tmp_path, [1e308, -1e308], scale), 2) == [None, None]


def test_rules_not_drawn_are_counted_with_the_extensions(tmp_path):
    path = book(tmp_path, [1], IconSetRule("3Arrows", "percent", [0, 33, 67]), rule("timePeriod", timePeriod="today"))
    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    newer = (f'<extLst><ext xmlns:x14="{x14}" uri="x"><x14:conditionalFormattings><x14:conditionalFormatting>'
             '<x14:cfRule type="dataBar" id="{A}"/><x14:cfRule type="iconSet" id="{B}"/></x14:conditionalFormatting>'
             "</x14:conditionalFormattings></ext></extLst></worksheet>")
    path = patched(tmp_path, path, "</worksheet>", newer)
    # one of the newer rules is the plain rule's twin: that one is drawn (or counted) as the plain rule
    twin = f'<extLst><ext xmlns:x14="{x14}" uri="y"><x14:id>{{A}}</x14:id></ext></extLst></cfRule>'
    path = patched(tmp_path, path, "</cfRule>", twin)
    assert officeport.convert(path, tmp_path / "out.pdf")["unsupported"] == {
        "Conditional formatting rules of type timePeriod left out": 1,
        "Conditional formatting rules of type iconSet (Excel 2010 extension) left out": 1}


def test_all_drawn_reports_nothing_and_writing_keeps_them(tmp_path):
    path = book(tmp_path, [1, 2], CellIsRule(operator="equal", formula=["1"], fill=fill()))
    assert officeport.convert(path, tmp_path / "out.pdf")["unsupported"] == {}
    wb = read(path)
    before = copy.deepcopy((wb.styles, wb.sheets[0].rows))
    pages.layout(wb)
    assert (wb.styles, wb.sheets[0].rows) == before and wb.lost[CF] == 1
    write(wb, tmp_path / "back.xlsx")
    assert b"conditionalFormatting" in zipfile.ZipFile(tmp_path / "back.xlsx").read("xl/worksheets/sheet1.xml")
    assert officeport.write_workbook(path, tmp_path / "again.xlsx")["not_written"] == {}


def test_dxf_pattern_fills(tmp_path):
    striped = Rule(type="containsBlanks", dxf=DifferentialStyle(
        fill=PatternFill(patternType="darkGray", fgColor="FF000000", bgColor="FFFFFFFF")))
    got = looks(book(tmp_path, [None], striped)).at(0, 0).fill
    assert (got.pattern, got.fg, got.bg) == ("darkGray", "000000", "FFFFFF")
    solid = Rule(type="containsBlanks", dxf=DifferentialStyle(
        fill=PatternFill(patternType="solid", fgColor="FF000000", bgColor="FF0000FF")))
    assert looks(book(tmp_path, [None], solid)).at(0, 0).fill.fg == BLUE
