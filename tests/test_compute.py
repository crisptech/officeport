"""Formulas of conditional formatting worked out as Excel does (sheet.compute), and drawn"""

from __future__ import annotations

import datetime as dt

import openpyxl
import pytest
from openpyxl.formatting.rule import FormulaRule, Rule
from openpyxl.styles import PatternFill
from openpyxl.styles.differential import DifferentialStyle

from officeport.sheet import compute, pages, read
from officeport.sheet.compute import Book, Here, Unworked
from officeport.sheet.conditional import Conditions
from officeport.sheet.model import Cell, Name, naive

ROWS = [[1, "abc", naive(2024, 1, 31), True, 5], [2, "ABD", naive(2024, 2, 29), False, "5"],
        [None, "a.c", None, None, -3], [4, None, naive(2025, 7, 6), True, 2.5], ["x", "", 60, "TRUE", 1 / 3],
        ["#N/A", "~x", 366, False, 1234.565]]
RED = PatternFill("solid", bgColor="FF0000")


@pytest.fixture(scope="module")
def book(tmp_path_factory):
    wb = openpyxl.Workbook()
    wb.active.title = "Data"
    for row in ROWS:
        wb.active.append(row)
    wb.create_sheet("Other one")["B2"] = 2.5
    path = tmp_path_factory.mktemp("c") / "a.xlsx"
    wb.save(path)
    made = read(path)
    made.sheets[0].rows[4][1] = Cell("", "s")  # as a formula that gives no text leaves it
    made.names += [Name("Limit", "'Other one'!$B$2"), Name("Moves", "Data!A1"), Name("Round", "Round+1"), Name("Own", "1"), Name("Own", "2", 0),
                   Name("Own", "3", 1)]
    return Book(made, made.sheets[0])


LISTS = [[-3, "low", 1, "a.c", 9, 1], [0, "nil", 2, "abc", 5, 2], [1, "one", 3, "ABD", 2, 4], [2, "two", 4, "end", 0, 8],
         [2, "two again", 5, 7, -1, "=SUBTOTAL(9,F1:F4)"], [4, None, 6, None, None, "t"], [50, "many", True, "x", None, 16]]


@pytest.fixture(scope="module")
def lists(tmp_path_factory):
    """Sorted lists: numbers up (A), text up (D, with a number in it), numbers down (E), and what SUBTOTAL passes over (F)."""
    wb = openpyxl.Workbook()
    for row in LISTS:
        wb.active.append(row)
    path = tmp_path_factory.mktemp("l") / "a.xlsx"
    wb.save(path)
    made = read(path)
    made.sheets[0].rows[4][5].value, made.sheets[0].rows[4][5].kind = 15, "n"
    made.sheets[0].row_hidden |= {1, 3}
    return Book(made, made.sheets[0])


def said(book, formula: str, row: int = 1):
    v = book.formula(formula)(Here(row - 1, 0, row - 1, 0))
    return v.kind if type(v) is compute.Error else v


@pytest.mark.parametrize(("formula", "row", "meant"), [
    # operators: how they bind, what they make of other kinds
    ("-2^2", 1, 4.0), ("2^3^2", 1, 64.0), ("(1+2)*3-4/2", 1, 7.0), ("10%*5", 1, 0.5), ("1=1=1", 1, False), ("2^-1", 1, 0.5), ("2*3^2", 1, 18.0), ("1-0.9-0.1=0", 1, True),
    ("0.1+0.2=0.3", 1, True), ("0.1+0.2>0.3", 1, False), ("1-0.9-0.1", 1, 0.0), ('"5"+1', 1, 6.0), ('"a"+1', 1, "#VALUE!"),
    ("A1+1", 3, 1.0), ("D1+1", 1, 2.0), ("1/0", 1, "#DIV/0!"), ("0^0", 1, "#NUM!"), ("10^400", 1, "#NUM!"), ("A1&B1", 1, "1abc"),
    ('E1&""', 5, "0.333333333333333"), ('1E+20&"|"&D1', 1, "100000000000000000000|TRUE"),
    # comparisons: numbers below text below TRUE, text without case, blanks as the other side's empty value
    ('B1="ABC"', 1, True), ("A1<B1", 1, True), ("D1>B1", 1, True), ("D1=1", 1, False), ('A1=""', 3, True), ("A1=0", 3, True),
    ('"b">"~x"', 1, True), ('"é">"f"', 1, False), ('"2">"a"', 1, False), ("A1=1", 6, "#N/A"),
    # logic
    ('IF(A1="",1,0)', 3, 1.0), ("IF(A1>1,1)", 1, False), ("IF(FALSE,1/0,2)", 1, 2.0), ("AND(A1>1,A1<3)", 2, True), ("AND(A1:E1)", 2, False),
    ("OR(B1:B2)", 1, "#VALUE!"), ("XOR(TRUE,TRUE,TRUE)", 1, True), ('IFERROR(A1,"e")', 6, "e"), ("IFNA(1/0,2)", 1, "#DIV/0!"),
    ("IFNA(A1,2)", 6, 2.0), ("NOT(D1)", 1, False), ("ISERR(A1)", 6, False), ("ISNA(A1)", 6, True), ("ISBLANK(B1)", 4, True), ("ISBLANK(B1)", 5, False),
    # numbers
    ("MOD(ROW(),2)", 3, 1.0), ("MOD(-7,3)", 1, 2.0), ("MOD(7,-3)", 1, -2.0), ("INT(-2.5)", 1, -3.0), ("TRUNC(-2.5)", 1, -2.0),
    ("ROUND(2.5,0)", 1, 3.0), ("ROUND(-2.5,0)", 1, -3.0), ("ROUND(1.005,2)", 1, 1.01), ("ROUNDUP(-1.1,0)", 1, -2.0), ("ROUND(E1,-2)", 6, 1200.0),
    ("FLOOR(E1,1)", 4, 2.0), ("CEILING(5.1,0.25)", 1, 5.25), ("FLOOR(5,-1)", 1, "#NUM!"), ("ISODD(3)", 1, True), ("SQRT(-1)", 1, "#NUM!"),
    # text
    ("LEN(E1)", 5, 17.0), ('RIGHT("abc",0)', 1, ""), ('MID("abcd",2,2)', 1, "bc"), ('FIND("B",B1)', 1, "#VALUE!"), ('SEARCH("B",B1)', 1, 2.0),
    ('SEARCH("a?c",B1)', 3, 1.0), ('SEARCH("~?","a?")', 1, 2.0), ('TRIM("  a   b ")', 1, "a b"), ('EXACT("a","A")', 1, False),
    ('SUBSTITUTE("abab","b","x")', 1, "axax"), ('LEFT("abc",-1)', 1, "#VALUE!"),
    # dates
    ("YEAR(C1)*100+MONTH(C1)", 1, 202401.0), ("DAY(C1)", 2, 29.0), ("DAY(C1)", 5, 29.0), ("DAY(C1)", 3, 0.0), ("WEEKDAY(C1)", 4, 1.0),
    ("WEEKDAY(C1,2)", 4, 7.0), ("WEEKDAY(C1,3)", 4, 6.0), ("WEEKDAY(C1,17)", 4, 1.0), ("WEEKDAY(C1,9)", 4, "#NUM!"),
    ("EDATE(C1,1)=C2", 1, True), ("EOMONTH(C1,0)=DATE(2024,1,31)", 1, True), ("DATE(2024,14,1)=DATE(2025,2,1)", 1, True), ("INT(NOW())=TODAY()", 1, True),
    ("DATE(24,5,6)=DATE(1924,5,6)", 1, True), ("EDATE(C1,1)", 3, 31.0), ("EDATE(C1,-1)", 3, "#NUM!"), ("EOMONTH(C1,1)", 3, 59.0),
    # ranges
    ("SUM(A$1:A1)", 4, 7.0), ("SUM(D1:D4)", 1, 0.0), ("SUM(A1:A6)", 1, "#N/A"), ("AVERAGE(B1:B3)", 1, "#DIV/0!"), ("MEDIAN(E1,1,2,9)", 1, 3.5),
    ("MAX($E$1:$E$6)=E1", 6, True), ("LARGE($E$1:$E$6,2)", 1, 5.0), ("SMALL($E$1:$E$6,9)", 1, "#NUM!"), ("COUNT(A1:E1)", 1, 3.0),
    ("COUNTA(A1:E1)", 5, 5.0), ("COUNTBLANK(A1:E1)", 5, 1.0), ("COUNTBLANK(A1:E1)", 3, 3.0), ("ROWS(A$1:A1)", 4, 4.0), ("COLUMNS(A:C)", 1, 3.0),
    ("COUNTIF($E$1:$E$6,5)", 1, 2.0), ('COUNTIF($B$1:$B$6,"a?c")', 1, 2.0), ('COUNTIF($B$1:$B$6,"a*")', 1, 3.0), ('COUNTIF($A$1:$A$6,">=2")', 1, 2.0),
    ('COUNTIF($A$1:$A$6,"<>")', 1, 5.0), ('COUNTIF($A$1:$A$6,"<>1")', 1, 5.0), ('COUNTIF($A$1:$A$6,"")', 1, 1.0), ("COUNTIF($A$1:$A$6,A1)", 6, 1.0),
    ('COUNTIF($B$1:$B$6,"~~x")', 1, 1.0), ('COUNTIFS($A$1:$A$6,">0",$E$1:$E$6,">2")', 1, 2.0), ('COUNTIFS(A1:A2,1,B1:B3,"a")', 1, "#VALUE!"),
    ('SUMIF($A$1:$A$6,">1",$E$1:$E$6)', 1, 2.5), ('SUMIFS(E1:E6,A1:A6,">0",E1:E6,"<5")', 1, 2.5),
    ("MATCH(A1,$A$1:$A$6,0)", 4, 4.0), ("MATCH(5,$A1:$E1,0)", 1, 5.0), ('MATCH("zz",$B$1:$B$6,0)', 1, "#N/A"), ('MATCH("*d",$B$1:$B$6,0)', 1, 2.0),
    # elsewhere
    ("'Other one'!B2*2", 1, 5.0), ("Limit*2", 3, 5.0), ("Own", 1, 2.0), ("Gone!A1", 1, "#REF!"),
])
def test_what_formulas_give(book, formula, row, meant):
    found = said(book, formula, row)
    assert type(found) is type(meant)
    assert found == (pytest.approx(meant, rel=1e-14) if type(meant) is float else meant)


@pytest.mark.parametrize("formula", [
    "", "1+", "(1", "1 2", "FOO(1)", "A1:A2", "A1:A2+1", "SUM((A1:A2)*1)", "AND(A1:A2>1)", "IF(A1:A2,1,2)", "Moves", "Round", "Nobody",
    "MATCH(1,2,0)", "VLOOKUP(1,5,1)", "INDEX(5,1)", "INDEX(A1:E6,0,2)", "INDEX(A1:E6,2,)", "SUBTOTAL(9,5)", "SUBTOTAL(9)", "COUNTIF(5,5)", "A1 B1", "(A1,B1)", "{1,2}", "Data:Other!A1", "LEN()", "LEN(1,2)", "ROW(1)",
    "ROW(A1:A2)", "A0", "-" * 70 + "1", "(" * 70 + "1" + ")" * 70, "+".join("1" * 300)])
def test_what_is_not_worked_out_says_so_at_once(book, formula):
    for _ in range(2):  # the second time from memory
        with pytest.raises(Unworked):
            book.formula(formula)


def test_names_that_use_the_next_one_twice_are_not_read_for_ever(book):
    book.wb.names += [Name(f"n_{k}", f"n_{k + 1}+n_{k + 1}") for k in range(40)] + [Name("n_40", "1")]
    book._names = None
    with pytest.raises(Unworked):
        book.formula("n_0")
    assert said(book, "n_36") == 16.0


def painted(tmp_path, values: list, *rules, ranges: str = "A1:B6") -> list:
    wb = openpyxl.Workbook()
    for row in values:
        wb.active.append(row)
    for rule in rules:
        wb.active.conditional_formatting.add(ranges, rule)
    wb.save(tmp_path / "p.xlsx")
    made = read(tmp_path / "p.xlsx")
    look = Conditions(made, made.sheets[0])
    return ["".join("x" if look.at(r, c) and look.at(r, c).fill else "." for c in range(2)) for r in range(6)]


def test_striped_rows_reach_blank_cells_too(tmp_path):
    values = [[1, None], [2, None], [None, None], [None, None], [5, 6], [7, 8]]
    assert painted(tmp_path, values, FormulaRule(formula=["MOD(ROW(),2)=0"], fill=RED)) == ["..", "xx"] * 3
    made = read(tmp_path / "p.xlsx")
    assert Conditions(made, made.sheets[0]).blank_ranges == [(0, 0, 5, 1)]
    drawn, notes = pages.layout(made)
    assert not notes and len(drawn) == 1


def test_a_whole_row_follows_its_first_cell(tmp_path):
    values = [[v, k] for k, v in enumerate(["late", "ok", "LATE", None, "late", "ok"])]
    assert painted(tmp_path, values, FormulaRule(formula=['$A1="late"'], fill=RED)) == ["xx", "..", "xx", "..", "xx", ".."]


def test_repeats_after_the_first(tmp_path):
    values = [[v, None] for v in ("a", "b", "A", "a", "c", "b")]
    assert painted(tmp_path, values, FormulaRule(formula=["COUNTIF(A$1:A1,A1)>1"], fill=RED), ranges="A1:A6") == ["..", "..", "x.", "x.", "..", "x."]


def test_text_and_errors_draw_nothing(tmp_path):
    values = [["x", 1]] * 6
    for formula in ('"TRUE"', "1/0", "A1", "0", "FALSE"):
        assert painted(tmp_path, values, FormulaRule(formula=[formula], fill=RED), ranges="A1:A6") == [".."] * 6
    assert painted(tmp_path, values, FormulaRule(formula=["-1"], fill=RED), ranges="A1:A6") == ["x."] * 6


def test_a_period_is_the_formula_it_comes_with(tmp_path):
    today = dt.datetime.now().astimezone().date()
    values = [[today - dt.timedelta(days=k), None] for k in range(-1, 5)]
    rule = Rule(type="timePeriod", timePeriod="last7Days", formula=["AND(TODAY()-FLOOR(A1,1)<=2,FLOOR(A1,1)<=TODAY())"], dxf=DifferentialStyle(fill=RED))
    assert painted(tmp_path, values, rule, ranges="A1:A6") == ["..", "x.", "x.", "x.", "..", ".."]


def test_a_rule_that_looks_at_too_many_cells_is_given_up_and_named(tmp_path, monkeypatch):
    monkeypatch.setattr(compute, "MAX_VISITS", 8)
    values = [[1, None]] * 6
    assert painted(tmp_path, values, FormulaRule(formula=["SUM(A$1:A1)>0"], fill=RED), ranges="A1:A6")[-1] == ".."
    _drawn, notes = pages.layout(read(tmp_path / "p.xlsx"))
    assert notes["Conditional formatting rules of type expression that look at too many cells drawn in part"] == 1


T, S = "$A$1:$C$7", "$F$1:$F$7"


@pytest.mark.parametrize(("formula", "row", "meant"), [
    (f"VLOOKUP(3,{T},2)", 1, "two again"), (f"VLOOKUP(2,{T},2,TRUE)", 1, "two again"), (f"VLOOKUP(2,{T},2,FALSE)", 1, "two"),
    (f"VLOOKUP(3,{T},2,0)", 1, "#N/A"), (f"VLOOKUP(-4,{T},2)", 1, "#N/A"), (f"VLOOKUP(9E9,{T},3)", 1, True), (f"VLOOKUP(4,{T},2)", 1, None),
    (f'VLOOKUP(4,{T},2)=""', 1, True), (f"VLOOKUP(1,{T},4)", 1, "#REF!"), (f"VLOOKUP(1,{T},0)", 1, "#VALUE!"), (f"VLOOKUP(1/0,{T},2)", 1, "#DIV/0!"),
    (f"VLOOKUP(TRUE,{T},2)", 1, "#N/A"), (f"VLOOKUP(1,{T},2.9)", 1, "one"), (f"VLOOKUP(B6,{T},2)", 1, "#N/A"), ('VLOOKUP("AB*",$D$1:$F$7,3,0)', 1, 2.0),
    ('VLOOKUP("b",$D$1:$F$7,3)', 1, 4.0), ('VLOOKUP("a?c",$D$1:$F$7,3)', 1, 1.0), ("VLOOKUP(7,$D$1:$F$7,3)", 1, 15.0), ("VLOOKUP(A1,A:C,3,0)", 3, 3.0),
    ("HLOOKUP(1,$A$3:$F$5,3,0)", 1, 2.0), ('HLOOKUP("ONE",$A$3:$F$5,2,FALSE)', 1, "two"), ('HLOOKUP("one",$A$3:$F$5,4,FALSE)', 1, "#REF!"),
    ("MATCH(3,$A$1:$A$7)", 1, 5.0), ("MATCH(3,$A$1:$A$7,1)", 1, 5.0), ("MATCH(3,$E$1:$E$7,-1)", 1, 2.0), ("MATCH(5,$E$1:$E$7,-1)", 1, 2.0),
    ("MATCH(10,$E$1:$E$7,-1)", 1, "#N/A"), ("MATCH(-9,$E$1:$E$7,-1)", 1, 5.0), ("MATCH(3,$A$1:$B$7,0)", 1, "#N/A"), ("MATCH(1,1:1,0)", 1, 3.0),
    ("INDEX($A$1:$F$7,2,3)", 1, 2.0), ("INDEX($A$1:$A$7,ROW())", 4, 2.0), ("INDEX($A$2:$F$2,2)", 1, "nil"), ("INDEX($A$1:$F$7,8,1)", 1, "#REF!"),
    ("INDEX($A$1:$F$7,1,7)", 1, "#REF!"), ("INDEX($A$1:$F$7,-1,1)", 1, "#VALUE!"), ("INDEX($A$1:$F$7,1/0,1)", 1, "#DIV/0!"),
    ("INDEX($B$1:$B$7,MATCH(A1,$A$1:$A$7,0))", 7, "many"), ("SUM(INDEX($A$1:$F$7,0,3))", 1, 21.0), ("SUM(INDEX($A$1:$F$7,2,))", 1, 9.0),
    ("SUM(INDEX($A$1:$F$7,9,1))", 1, "#REF!"), ("ISERROR(INDEX($A$1:$F$7,9,1))", 1, True), ("ROW(INDEX($A$1:$F$7,3,2))", 1, 3.0),
    ("INDEX(A1:B2,2,1)", 3, 2.0), ("COUNTA(INDEX($A$1:$F$7,,4))", 1, 6.0),
    # subtotals: not of the subtotal among them, 101 to 111 not of rows 2 and 4, which are hidden
    (f"SUBTOTAL(9,{S})", 1, 31.0), (f"SUBTOTAL(109,{S})", 1, 21.0), (f"SUBTOTAL(1,{S})", 1, 6.2), (f"SUBTOTAL(101,{S})", 1, 7.0), (f"SUBTOTAL(2,{S})", 1, 5.0),
    (f"SUBTOTAL(3,{S})", 1, 6.0), (f"SUBTOTAL(103,{S})", 1, 4.0), (f"SUBTOTAL(4,{S})", 1, 16.0), (f"SUBTOTAL(5,{S})", 1, 1.0), (f"SUBTOTAL(6,{S})", 1, 1024.0),
    (f"SUBTOTAL(110,{S})", 1, 63.0), (f"SUBTOTAL(111,{S})", 1, 42.0), (f"SUBTOTAL(107,{S})", 1, 63 ** 0.5), (f"SUBTOTAL(108,{S})", 1, 42 ** 0.5),
    (f"SUBTOTAL(9,{S},A1)", 1, 28.0), ("SUBTOTAL(10,A1)", 1, "#DIV/0!"), ("SUBTOTAL(1,$B$1:$B$7)", 1, "#DIV/0!"), (f"SUBTOTAL(12,{S})", 1, "#VALUE!"),
    ("SUBTOTAL(9,F$1:F1)", 3, 7.0),
])
def test_looking_up_and_subtotals(lists, formula, row, meant):
    found = said(lists, formula, row)
    assert type(found) is type(meant)
    assert found == (pytest.approx(meant, rel=1e-14) if type(meant) is float else meant)


@pytest.mark.parametrize("formula", ["MATCH(3,$C$1:$F$1)", "VLOOKUP(3,$E$1:$F$7,2)", "MATCH(3,$A$1:$A$7,-1)", "INDEX($A$1:$F$7,ROW())", "INDEX($A$1:$F$7,ROW()-1,1)",
                                     "COUNT(INDEX($A$1:$F$7,9,1))", 'SEARCH("*a*b*c*d*e*f*g*h*i",B1)'])
def test_what_depends_on_how_excel_searches_is_not_guessed(lists, formula):
    ask = lists.formula(formula)
    with pytest.raises(Unworked):
        ask(Here(0, 0))


def test_rows_a_filter_hides_are_in_no_subtotal():
    """1 to 11 pass over what the filter hides, not what was hidden by hand below it."""
    from officeport.sheet.model import AutoFilter, FilterColumn, Sheet, Workbook

    s = Sheet("S")
    for r in range(8):
        s.set(r, 0, Cell(float(2 ** r), "n"))
    s.row_hidden = {0, 2, 6}
    wb = Workbook(sheets=[s])
    s.autofilter = AutoFilter((0, 0, 4, 0))
    ask = ("SUBTOTAL(9,A1:A8)", "SUBTOTAL(109,A1:A8)")
    assert [said(Book(wb, s), f) for f in ask] == [255.0, 255.0 - 1 - 4 - 64]  # its buttons alone hide nothing
    s.autofilter.columns = [FilterColumn(0, values=("2",))]
    assert [said(Book(wb, s), f) for f in ask] == [255.0 - 4, 255.0 - 1 - 4 - 64]


def test_a_long_list_is_read_once(monkeypatch):
    """20,000 rows each looking in 20,000: one reading of the list, not 400 million."""
    from officeport.sheet.model import Sheet, Workbook

    s = Sheet("S")
    for r in range(20_000):
        s.set(r, 0, Cell(float(r), "n"))
    book = Book(Workbook(sheets=[s]), s)
    ask = [book.formula(f) for f in ("VLOOKUP(A1,$A$1:$A$20000,1,FALSE)", "VLOOKUP(A1,$A$1:$A$20000,1)", "MATCH(A1,$A$1:$A$20000,0)-1", "SUBTOTAL(4,$A$1:$A$20000)")]
    assert [[a(Here(r, 0, r, 0)) for r in (0, 777, 19_999)] for a in ask] == [[0.0, 777.0, 19_999.0]] * 3 + [[19_999.0] * 3]
    for r in range(20_000):
        assert ask[0](Here(r, 0, r, 0)) == r
    assert book.visits < 200_000


def test_a_rule_that_stops_making_sense_partway_says_so(tmp_path):
    values = [[1, 0], [2, 0], [5, 1], [3, 0]]  # looked up in a list that isn't sorted, from the third row on
    painted(tmp_path, values, FormulaRule(formula=["IF($B1=1,MATCH(3,$A$1:$A$4),TRUE)"], fill=RED), ranges="A1:A4")
    notes = pages.layout(read(tmp_path / "p.xlsx"))[1]
    assert dict(notes) == {"Conditional formatting rules of type expression that can't be worked out for every cell drawn in part": 1}
