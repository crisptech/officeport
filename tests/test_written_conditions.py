"""Conditional formatting written to .xlsx and .ods: each kind of rule read back as it was, what can't be written
named, and the package strict enough for Excel."""

from __future__ import annotations

import re
import zipfile

import pytest
from xlsxcheck import check

from officeport import sheet as sheets
from officeport.sheet import condwrite
from officeport.sheet.model import Cell, Dxf, Fill, Rule, Sheet, Side, Workbook

RED = Dxf(fill=Fill("solid", "FF0000"))
LOOK = Dxf((("bold", True), ("italic", False), ("underline", "double"), ("strike", True), ("color", "0000FF")),
           Fill("solid", "FFFF00"), (("left", Side("thin", "00FF00")), ("bottom", Side("thick", "112233"))), "0.000")
ON = ((0, 0, 9, 0),)
OFF = "Conditional formatting left out"


def book(*blocks, name="S") -> Workbook:
    s = Sheet(name)
    for r in range(10):
        s.set(r, 0, Cell(float(r), "n"))
    s.conditions = list(blocks)
    wb = Workbook(sheets=[s])
    if blocks:
        wb.lost[OFF] = len(blocks)
    return wb


def rules_of(wb) -> list:
    return [(ranges, list(rules)) for ranges, rules in wb.sheets[0].conditions]


def part(path, name: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8")


def round_trip(tmp_path, wb, fmt="xlsx"):
    path = tmp_path / f"out.{fmt}"
    sheets.write(wb, path)
    if fmt == "xlsx":
        assert check(path) == []
    return path, sheets.read(path)


SIMPLE = [
    Rule("cellIs", 1, True, RED, "lessThan", ("0",)),
    Rule("cellIs", 2, False, LOOK, "between", ("1", "$B$1")),
    Rule("cellIs", 3, False, RED, "notEqual", ('"a<b"',)),
    Rule("expression", 4, False, RED, formulas=("MOD(A1,2)=0",)),
    Rule("top10", 5, False, RED, rank=3, percent=True, bottom=True),
    Rule("top10", 6, False, RED, rank=2),
    Rule("aboveAverage", 7, False, RED, above=False, equal=True),
    Rule("aboveAverage", 8, False, RED, std_dev=2),
    Rule("duplicateValues", 9, False, RED),
    Rule("uniqueValues", 10, False, None),
    Rule("colorScale", 11, cfvo=(("min", ""), ("percentile", "50"), ("max", "")), colors=("FF0000", "FFFF00", "00FF00")),
    Rule("colorScale", 12, cfvo=(("num", "0"), ("formula", "$A$10")), colors=("FFFFFF", "000000")),
    Rule("dataBar", 13, cfvo=(("min", ""), ("max", "")), colors=("638EC6",), min_length=0, max_length=100),
    Rule("dataBar", 14, cfvo=(("num", "1"), ("percent", "90")), colors=("638EC6",), show_value=False),
    Rule("containsText", 15, False, RED, "containsText", ('NOT(ISERROR(SEARCH("a&""b",A1)))',), 'a&"b'),
]


def test_every_kind_comes_back_as_it_was(tmp_path):
    wb = book((ON, SIMPLE), (((0, 1, 1048575, 1), (2, 3, 4, 5)), [Rule("cellIs", 16, False, LOOK, "equal", ("7",))]))
    path, back = round_trip(tmp_path, wb)
    assert rules_of(back) == rules_of(wb)
    assert OFF not in wb.lost and not [k for k in wb.lost if "onditional" in k]
    assert back.dxfs == [RED, LOOK]
    # a dxf's solid fill is its background colour, as Excel writes it
    assert '<fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill>' in part(path, "xl/styles.xml")
    # conditionalFormatting after mergeCells, and LOOK's number format is a numFmt of the dxf
    assert 'formatCode="0.000"' in part(path, "xl/styles.xml")


def test_the_formula_excel_wants_is_made_for_a_kind_read_without_one(tmp_path):
    rules = [Rule(kind, k, False, RED, text='x"y' if kind in ("containsText", "notContainsText", "beginsWith", "endsWith")
                  else "") for k, kind in enumerate(("containsText", "notContainsText", "beginsWith", "endsWith",
                                                      "containsBlanks", "notContainsBlanks", "containsErrors",
                                                      "notContainsErrors"), 1)]
    wb = book((((2, 1, 9, 1), (4, 3, 5, 3)), rules))
    _path, back = round_trip(tmp_path, wb)
    got = rules_of(back)[0][1]
    assert [r.formulas[0] for r in got] == [
        'NOT(ISERROR(SEARCH("x""y",B3)))', 'ISERROR(SEARCH("x""y",B3))', 'LEFT(B3,LEN("x""y"))="x""y"',
        'RIGHT(B3,LEN("x""y"))="x""y"', "LEN(TRIM(B3))=0", "LEN(TRIM(B3))>0", "ISERROR(B3)", "NOT(ISERROR(B3))"]
    assert [r.operator for r in got[:4]] == ["containsText", "notContains", "beginsWith", "endsWith"]
    assert [r.text for r in got[:4]] == ['x"y'] * 4


TWINS = [
    Rule("dataBar", 1, cfvo=(("autoMin", ""), ("autoMax", "")), colors=("638EC6",), min_length=0, max_length=100,
         gradient=False, axis="middle", axis_color="112233", negative="FF0000", bar_border="000000",
         negative_border="00FF00"),
    Rule("dataBar", 2, cfvo=(("num", "-5"), ("num", "5")), colors=("FF8800",), axis="automatic", axis_color="000000",
         show_value=False, min_length=5, max_length=60, bar_border="FF8800", negative_border="FF8800"),
    Rule("dataBar", 3, cfvo=(("min", ""), ("max", "")), colors=("638EC6",), axis="none", axis_color="000000"),
]


def test_a_data_bars_excel_2010_twin(tmp_path):
    wb = book((ON, TWINS[:2]), (((0, 2, 9, 2),), TWINS[2:]))
    path, back = round_trip(tmp_path, wb)
    assert rules_of(back) == rules_of(wb)
    xml = part(path, "xl/worksheets/sheet1.xml")
    assert xml.count("<x14:cfRule") == 3 and len(set(re.findall(r'id="(\{[^}]+\})"', xml))) == 3
    assert not back.sheets[0].extended_rules
    # autoMin and autoMax are the twin's words: the plain rule's points say min and max
    assert 'type="auto' not in xml.split("<extLst><ext xmlns:x14")[0] and '<cfvo type="min"/><cfvo type="max"/>' in xml
    assert '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>' in xml


def test_a_plain_bar_gets_no_twin(tmp_path):
    wb = book((ON, [Rule("dataBar", 1, cfvo=(("min", ""), ("max", "")), colors=("638EC6",))]))
    path, _back = round_trip(tmp_path, wb)
    assert "x14" not in part(path, "xl/worksheets/sheet1.xml")


def icons(name="3Arrows", kinds=("percent", "num", "formula"), **more) -> Rule:
    values = {"percent": "0", "num": "2.5", "formula": "$A$5", "min": "", "max": "", "percentile": "80"}
    n = int(name[0])
    return Rule("iconSet", icon_set=name, cfvo=tuple((k, values[k]) for k in (kinds * n)[:n]),
                gte=more.pop("gte", (True,) * n), **more)


ICON_SETS = [
    icons(priority=1), icons("4Rating", ("min", "percentile"), gte=(True, False, True, False), reverse=True, priority=2),
    icons("5Quarters", show_value=False, stop=False, priority=3),
    icons("3Stars", priority=4), icons("5Boxes", gte=(True, True, False, True, True), show_value=False, reverse=True, priority=5),
    icons(custom=(("3Signs", 0), ("NoIcons", 0), ("5Quarters", 4)), priority=6),
]


def test_icon_sets(tmp_path):
    wb = book(*((ON, [r]) for r in ICON_SETS))
    path, back = round_trip(tmp_path, wb)
    assert rules_of(back) == rules_of(wb)
    assert not [k for k in wb.lost if "onditional" in k] and not back.sheets[0].extended_rules
    xml = part(path, "xl/worksheets/sheet1.xml")
    plain, twins = xml.split("<extLst><ext xmlns:x14", 1)
    # the sets of Excel 97 to 2007 are plain rules, the others only the extension has
    assert plain.count("<iconSet ") == 3 and twins.count("<x14:iconSet ") == 3 and plain.count("<conditionalFormatting ") == 3
    assert '<cfvo type="percentile" val="80" gte="0"/>' in plain and '<x14:cfvo type="num" gte="0"><xm:f>2.5</xm:f>' not in plain
    assert len(set(re.findall(r'id="(\{[^}]+\})"', twins))) == 3


def test_icon_sets_in_ods(tmp_path):
    from officeport.sheet.conditional import Conditions

    def seen(wb):
        cond = Conditions(wb, wb.sheets[0])
        return [(look := cond.at(r, 0)) and (look.icon, look.hide) for r in range(10)]

    for k, rule in enumerate(ICON_SETS):
        wb = book((ON, [rule]))
        path, back = round_trip(tmp_path, wb, "ods")
        (got,) = rules_of(back)[0][1]
        assert (got.type, ends(got.cfvo), got.gte, got.show_value) == ("iconSet", ends(rule.cfvo), rule.gte, rule.show_value)
        assert seen(back) == seen(wb) and len({s[0] for s in seen(wb)}) > 1
        assert ('custom-iconset-name="3TrafficLights1" calcext:custom-iconset-index="-1"' in part(path, "content.xml")) is (k == 5)
        assert (condwrite.ICONS in wb.lost) is (k not in (0, 3)) and OFF not in wb.lost


@pytest.mark.parametrize("rule", [
    icons("3Arrows", gte=(True, True)), icons("9Moons"), icons(custom=(("3Signs", 3),) * 3), icons(custom=(("3Signs", 0),)),
    Rule("iconSet", icon_set="3Arrows", cfvo=(("num", "1"), ("num", "2")), gte=(True, True)),
    Rule("iconSet", icon_set="3Arrows", cfvo=(("num", "1"), ("num", ""), ("num", "3")), gte=(True,) * 3),
    Rule("iconSet", icon_set="3Arrows", cfvo=(("num", "1"), ("sum", "2"), ("num", "3")), gte=(True,) * 3),
])
def test_icon_sets_that_say_too_little_are_named(tmp_path, rule):
    for into in ("xlsx", "ods"):
        wb = book((ON, [rule]))
        _path, back = round_trip(tmp_path, wb, into)
        assert rules_of(back) == [] and wb.lost["Conditional formatting rules of type iconSet left out"] == 1


def test_words_with_wildcards_stay_wildcards_in_ods(tmp_path):
    wb = book((ON, [Rule("containsText", 1, True, RED, text="a?c"), Rule("notContainsText", 2, True, RED, text="a~*")]))
    path, back = round_trip(tmp_path, wb, "ods")
    assert [r.type for r in rules_of(back)[0][1]] == ["expression", "expression"]
    assert "contains-text" not in part(path, "content.xml")


def test_what_cannot_be_written_is_named(tmp_path):
    bad = [Rule("iconSet", 1), Rule("unknown", 2), Rule("cellIs", 3, False, RED, "equal", ("?()",)),
           Rule("cellIs", 4, False, RED, "between", ("1",)), Rule("expression", 5, False, RED),
           Rule("colorScale", 6, cfvo=(("min", ""),), colors=("FF0000",)),
           Rule("colorScale", 7, cfvo=(("min", ""), ("max", "")), colors=("FF0000", None)),
           Rule("dataBar", 8, cfvo=(("min", ""), ("sum", "")), colors=("FF0000",)),
           Rule("containsText", 9, False, RED)]
    good = Rule("cellIs", 10, False, RED, "equal", ("1",))
    wb = book((ON, [*bad, good]), (((0, 0, 0, 0),), [Rule("top10")]), (ON, []))
    wb.sheets[0].extended_rules = ["iconSet"]
    path, back = round_trip(tmp_path, wb)
    assert rules_of(back) == [(ON, [good])]
    name = "Conditional formatting rules of type {} left out"
    assert dict(wb.lost) == {
        name.format("iconSet"): 1, name.format("unknown"): 1, name.format("cellIs"): 2, name.format("expression"): 1,
        name.format("colorScale"): 2, name.format("dataBar"): 1, name.format("containsText"): 1, name.format("top10"): 1,
        name.format("iconSet") .replace(" left out", " (Excel 2010 extension) left out"): 1,
        "Conditional formatting with no readable rule left out": 1}
    assert part(path, "xl/worksheets/sheet1.xml").count("<cfRule") == 1


def test_a_period_rule_is_written_as_its_formula(tmp_path):
    wb = book((ON, [Rule("timePeriod", 1, False, RED, formulas=("FLOOR(A1,1)=TODAY()",))]))
    _path, back = round_trip(tmp_path, wb)
    got = rules_of(back)[0][1][0]
    assert (got.type, got.formulas) == ("expression", ("FLOOR(A1,1)=TODAY()",))


def test_a_rule_without_a_priority_is_given_the_next(tmp_path):
    wb = book((ON, [Rule("cellIs", 0, False, RED, "equal", ("1",)), Rule("cellIs", 4, False, RED, "equal", ("2",))]))
    _path, back = round_trip(tmp_path, wb)
    assert [r.priority for r in rules_of(back)[0][1]] == [5, 4]


def test_without_conditions_nothing_changes(tmp_path):
    wb = book()
    path, _back = round_trip(tmp_path, wb)
    assert '<dxfs count="0"/>' in part(path, "xl/styles.xml")
    assert "conditionalFormatting" not in part(path, "xl/worksheets/sheet1.xml") and not wb.lost
    ods, _back = round_trip(tmp_path, book(), "ods")
    assert "conditional" not in part(ods, "content.xml") and 'style:name="cf' not in part(ods, "styles.xml")


def test_csv_after_xlsx_still_says_what_it_leaves_out(tmp_path):
    wb = book((ON, SIMPLE[:1]))
    sheets.write(wb, tmp_path / "a.xlsx")
    assert OFF not in wb.lost
    sheets.write(wb, tmp_path / "a.csv")
    assert wb.lost[OFF] == 1


def test_write_workbook_reports_nothing_left_out(tmp_path):
    from officeport import write_workbook

    sheets.write(book((ON, SIMPLE)), tmp_path / "in.xlsx")
    for into in ("xlsx", "ods"):
        report = write_workbook(tmp_path / "in.xlsx", tmp_path / f"w.{into}")
        assert OFF not in report["not_written"]


def as_ods(rule: Rule) -> Rule:
    """A rule as OpenDocument gives it back: its conditions stop at the first that holds, and a style's size and name
    are not read."""
    from dataclasses import replace

    if rule.type in ("colorScale", "dataBar"):
        return rule
    return replace(rule, stop=True)


ODS = [r for r in SIMPLE if not r.std_dev and r.type != "containsText"]


def ends(cfvo: tuple) -> tuple:
    """The points of a scale or bar; the value of a lowest or highest one says nothing (OpenDocument writes 0)."""
    return tuple((kind, "" if kind in ("min", "max", "autoMin", "autoMax") else value) for kind, value in cfvo)


def test_ods_takes_every_kind_it_can_say(tmp_path):
    words = [Rule(kind, 16 + k, True, RED, text='a""b') for k, kind in
             enumerate(("containsText", "notContainsText", "beginsWith", "endsWith"))]
    plain = [Rule(kind, 20 + k, True, RED) for k, kind in enumerate(("containsErrors", "notContainsErrors"))]
    signs = [Rule("cellIs", 30 + k, True, RED, operator, ("1", "2")[: 2 if "etween" in operator else 1])
             for k, operator in enumerate(("lessThanOrEqual", "greaterThan", "greaterThanOrEqual", "equal", "notBetween"))]
    off = [Rule("cellIs", 40, True, Dxf((("bold", False), ("underline", "none"), ("strike", False))), "equal", ("1",))]
    rules = [*ODS, *words, *plain, *signs, *off]
    wb = book((ON, rules), name="My sheet")
    _path, back = round_trip(tmp_path, wb, "ods")
    (ranges, got), = rules_of(back)
    assert ranges == ON
    assert [(r.type, r.operator, r.formulas, r.text, r.rank, r.percent, r.bottom, r.above, r.equal, r.stop) for r in got] == \
        [(r.type, r.operator, r.formulas, r.text, r.rank, r.percent, r.bottom, r.above, r.equal, as_ods(r).stop)
         for r in rules]
    assert dict(got[-1].dxf.font) == {"bold": False, "underline": "none", "strike": False}
    styled = next(r for r in got if r.type == "cellIs" and r.operator == "between")
    assert dict(styled.dxf.font) == {"bold": True, "italic": False, "underline": "double", "strike": True, "color": "0000FF"}
    assert styled.dxf.fill == LOOK.fill and dict(styled.dxf.sides).keys() == {"left", "bottom"}
    assert [(ends(r.cfvo), r.colors) for r in got if r.type == "colorScale"] == \
        [(ends(r.cfvo), r.colors) for r in rules if r.type == "colorScale"]
    assert OFF not in wb.lost


def test_ods_data_bars(tmp_path):
    from dataclasses import replace

    wb = book((ON, [TWINS[0]]), (((0, 2, 9, 2),), [TWINS[1]]))
    _path, back = round_trip(tmp_path, wb, "ods")
    got = [rules[0] for _ranges, rules in rules_of(back)]
    for read, made in zip(got, TWINS[:2], strict=True):
        assert replace(read, cfvo=ends(read.cfvo)) == replace(made, priority=read.priority, bar_border=None,
                                                              negative_border=None, stop=False)
    assert wb.lost["Borders of data bars left out"] == 2


def test_ods_names_a_spread_of_values_it_cannot_say(tmp_path):
    wb = book((ON, [Rule("aboveAverage", 1, False, RED, std_dev=1), Rule("iconSet", 2)]))
    _path, back = round_trip(tmp_path, wb, "ods")
    assert rules_of(back) == []
    assert wb.lost["Conditional formatting rules of type aboveAverage left out"] == 1
    assert wb.lost["Conditional formatting rules of type iconSet left out"] == 1


@pytest.mark.parametrize(("first", "second", "stop", "noted"), [
    (RED, Dxf((("bold", True),)), False, True),
    (RED, RED, False, False),
    (RED, Dxf((("bold", True),)), True, False),
])
def test_ods_says_when_rules_would_have_added_up(tmp_path, first, second, stop, noted):
    wb = book((ON, [Rule("cellIs", 1, stop, first, "greaterThan", ("1",)),
                    Rule("cellIs", 2, False, second, "greaterThan", ("2",))]))
    sheets.write(wb, tmp_path / "a.ods")
    assert (condwrite.COMBINED in wb.lost) is noted


def test_ods_ranges_are_kept(tmp_path):
    spread = ((0, 0, 3, 0), (5, 2, 8, 4))
    wb = book((spread, [Rule("cellIs", 1, True, RED, "equal", ("1",))]), name="It's")
    _path, back = round_trip(tmp_path, wb, "ods")
    assert rules_of(back)[0][0] == spread
