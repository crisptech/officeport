"""Comments, data validation, filters, sorting, sheet protection, manual page breaks and icon sets of binary
workbooks, into the model SpreadsheetML's reader fills. The records are made by xlsbkit from [MS-XLSB]."""

from __future__ import annotations

import base64
import struct
import zipfile

import pytest
import xlsbkit as kit
import xlsbmake

import officeport
from officeport.sheet import read, write
from officeport.sheet.model import AutoFilter, FilterColumn, Font, Protection, Sort, Validation

openpyxl = pytest.importorskip("openpyxl")
pdfium = pytest.importorskip("pypdfium2")

ROWS = [["name", "qty", "when"], ["a", 1, 5], ["b", 2, 6], ["c", 3, 7], ["d", 4, 8]]


def plain(tmp_path, rows=ROWS, name="p.xlsb", names=()):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for row in rows:
        ws.append(row)
    wb.create_sheet("T")["A1"] = 1
    from openpyxl.workbook.defined_name import DefinedName
    for label, text, local in names:
        wb.defined_names[label] = DefinedName(label, attr_text=text, localSheetId=local)
    path = tmp_path / name
    xlsbmake.write(wb, path)
    return path


def with_records(tmp_path, where: tuple, more: bytes, sheet: int = 1, name="k.xlsb"):
    made = kit.parts(plain(tmp_path))
    kit.add_records(made, sheet, where, more)
    return kit.save(made, tmp_path / name)


def commented(tmp_path, comments=None, shown=((2, 0),), authors=("Ann", "Bo"), name="c.xlsb"):
    made = kit.parts(plain(tmp_path))
    comments = comments or [(1, 1, 0, "Ann:\nfirst note", [(0, 0), (4, 1)]), (2, 0, 1, "second", [])]
    types = kit.add_comments(made, 1, list(authors), comments, shown)
    return kit.save(made, tmp_path / name, types)


# ---- comments

def test_comments_with_their_authors_runs_and_which_are_shown(tmp_path):
    wb = read(commented(tmp_path))
    notes = wb.sheets[0].notes
    assert {at: (n.text, n.author, n.shown) for at, n in notes.items()} == {
        (1, 1): ("Ann:\nfirst note", "Ann", False), (2, 0): ("second", "Bo", True)}
    assert [t for t, _f in notes[(1, 1)].runs] == ["Ann:", "\nfirst note"]
    assert notes[(2, 0)].runs is None and not wb.sheets[1].notes and "Comments left out" not in wb.lost


def test_an_author_that_is_not_there_is_nobody(tmp_path):
    wb = read(commented(tmp_path, [(0, 0, 9, "x", [])], ()))
    assert wb.sheets[0].notes[(0, 0)].author == ""


def test_comments_are_written_to_spreadsheetml_and_opendocument(tmp_path):
    wb = read(commented(tmp_path))
    for ext in ("xlsx", "ods"):
        out = tmp_path / f"w.{ext}"
        write(wb, out)
        got = read(out).sheets[0].notes
        assert got[(1, 1)].author == "Ann" and got[(2, 0)].shown and not got[(1, 1)].shown, ext


def test_a_sheet_without_comments_has_none(tmp_path):
    wb = read(plain(tmp_path))
    assert not wb.sheets[0].notes and not wb.lost


def test_threaded_comments_are_kept_as_plain_ones(tmp_path):
    made = kit.parts(commented(tmp_path, [(0, 0, 0, "the plain one", [])], ()))
    ns = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
    made["xl/threadedComments/threadedComment1.xml"] = (
        f'<ThreadedComments xmlns="{ns}"><threadedComment ref="C3" personId="p"><text>a thread</text></threadedComment>'
        "</ThreadedComments>")
    made["xl/persons/person.xml"] = f'<personList xmlns="{ns}"><person id="p" displayName="Cy"/></personList>'
    kit.add_rel(made, kit.sheet_part(1), "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment",
                "../threadedComments/threadedComment1.xml")
    wb = read(kit.save(made, tmp_path / "t.xlsb"))
    assert wb.sheets[0].notes[(2, 2)].text == "a thread" and wb.sheets[0].notes[(2, 2)].author == "Cy"
    assert wb.lost["Threaded comments kept as plain ones"]


# ---- data validation

RULES = [
    kit.dval([(1, 4, 1, 1)], "whole", "between", kit.ptg_int(1), kit.ptg_int(10), blank=True, show_input=True,
             show_error=True, style="warning", titles=("Bad", "out of range", "Ask", "type a number")),
    kit.dval([(1, 4, 0, 0)], "list", one=kit.ptg_str("x\0y\0z"), typed_list=True),
    kit.dval([(1, 4, 2, 2), (6, 7, 2, 2)], "list", one=kit.ptg_str("p,q"), hide_arrow=True),
    kit.dval([(6, 8, 3, 3)], "decimal", "greaterThan", kit.ptg_area(1, 4, 1, 1), kit.ptg_int(3)),
]


def test_data_validation(tmp_path):
    wb = read(with_records(tmp_path, kit.BEFORE_DVALS, kit.dvals(RULES)))
    assert wb.sheets[0].validations == [
        Validation(((1, 1, 4, 1),), "whole", "between", "1", "10", True, True, True, True, "warning", "Ask",
                   "type a number", "Bad", "out of range"),
        Validation(((1, 0, 4, 0),), "list", "between", '"x,y,z"', ""),
        Validation(((1, 2, 4, 2), (6, 2, 7, 2)), "list", "between", '"p,q"', "", False, False),
        Validation(((6, 3, 8, 3),), "decimal", "greaterThan", "$B$2:$B$5", ""),  # one value only takes one formula
    ]
    assert "Data validation left out" not in wb.lost and not wb.sheets[1].validations


def test_a_relative_reference_of_a_rule_counts_from_its_first_cell(tmp_path):
    ref = b"\x2c" + struct.pack("<iH", 0, 1 | 0xC000)  # PtgRefN: this row, one column on
    wb = read(with_records(tmp_path, kit.BEFORE_DVALS, kit.dvals(
        [kit.dval([(2, 4, 0, 0)], "custom", one=ref)])))
    assert wb.sheets[0].validations[0].formula1 == "B3"


def test_validation_is_written(tmp_path):
    wb = read(with_records(tmp_path, kit.BEFORE_DVALS, kit.dvals(RULES)))
    for ext in ("xlsx", "ods"):
        write(wb, tmp_path / f"w.{ext}")
        got = read(tmp_path / f"w.{ext}").sheets[0].validations
        assert sorted((v.type, v.operator, v.formula1) for v in got) == sorted(
            (v.type, v.operator, v.formula1) for v in read(tmp_path / "k.xlsb").sheets[0].validations), ext


def test_a_list_past_255_characters_replaces_the_next_rules_first_formula(tmp_path):
    long = ",".join(f"item{n}" for n in range(60))
    data = (kit.record(37, struct.pack("<H", 0)) + kit.dval_list(f'"{long}"') + kit.record(38)
            + kit.dval([(1, 4, 0, 0)], "list", one=kit.ptg_str("short")) + kit.dval([(1, 4, 1, 1)], "list", one=kit.ptg_str("p")))
    wb = read(with_records(tmp_path, kit.BEFORE_DVALS, kit.record(573, struct.pack("<HIIII", 0, 0, 0, 0, 2)) + data
                           + kit.record(574)))
    assert [(v.formula1, v.ranges) for v in wb.sheets[0].validations] == [
        (f'"{long}"', ((1, 0, 4, 0),)), ('"p"', ((1, 1, 4, 1),))]


def test_validation_of_2010(tmp_path):
    other = b"\x3a" + struct.pack("<HIH", 0, 1, 0xC000 | 0)  # PtgRef3d: the other sheet
    data = (kit.record(35, bytes(4)) + kit.dval14([(1, 4, 0, 0)], "list", one=other, hide_arrow=True)
            + kit.dval14([(1, 4, 2, 2), (6, 7, 2, 2)], "whole", "between", kit.ptg_int(1), kit.ptg_int(9), blank=True,
                         show_input=True, show_error=True, style="information", titles=("a", "b", "c", "d"))
            + kit.dval14([(1, 4, 3, 3)], "decimal", "greaterThan", kit.ptg_int(3))
            + kit.dval_list('"x,y"') + kit.dval14([(1, 4, 4, 4)], "list", one=kit.ptg_str("no"))
            + kit.record(36))
    wb = read(with_records(tmp_path, kit.BEFORE_PRINT, data))
    one, two, three, four = wb.sheets[0].validations
    assert (one.type, one.ranges, one.formula2, one.dropdown) == ("list", ((1, 0, 4, 0),), "", False)
    assert one.formula1.endswith("!A2")
    assert two == Validation(((1, 2, 4, 2), (6, 2, 7, 2)), "whole", "between", "1", "9", True, True, True, True,
                             "information", "c", "d", "a", "b")
    assert (three.operator, three.formula1, three.formula2) == ("greaterThan", "3", "")
    assert four.formula1 == '"x,y"' and "Data validation left out" not in wb.lost


# ---- filters and sorting

def filtered(tmp_path):
    sort = kit.sort_state((1, 4, 0, 2), [((1, 4, 1, 1), True, 0), ((1, 4, 2, 2), False, 0)], case=True)
    columns = [(0, 0, kit.values(["a", "b"], True)),
               (1, 1, kit.custom([("greaterThan", 1.5)], True)),
               (2, 0, kit.top10(3, top=False, percent=True))]
    return with_records(tmp_path, kit.AFTER_DATA, kit.autofilter((0, 4, 0, 2), columns, sort))


def test_the_autofilter_and_its_sort(tmp_path):
    wb = read(filtered(tmp_path))
    assert wb.sheets[0].autofilter == AutoFilter((0, 0, 4, 2), [
        FilterColumn(0, ("a", "b"), True),
        FilterColumn(1, custom=(("greaterThan", "1.5"),), button=False),
        FilterColumn(2, top=(False, True, 3.0))],
        Sort((1, 0, 4, 2), (((1, 1, 4, 1), True), ((1, 2, 4, 2), False)), True))
    assert wb.sheets[0].sort is None and "Filters left out" not in wb.lost and wb.sheets[1].autofilter is None
    write(wb, tmp_path / "w.xlsx")
    assert read(tmp_path / "w.xlsx").sheets[0].autofilter == wb.sheets[0].autofilter


def test_blank_and_text_criteria(tmp_path):
    columns = [(0, 0, kit.custom([("equal", "abc")])), (1, 2, b""), (2, 0, kit.custom([("notEqual", None)]))]
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.autofilter((0, 4, 0, 2), columns)))
    assert wb.sheets[0].autofilter.columns == [
        FilterColumn(0, custom=(("equal", "abc"),)), FilterColumn(1, button=False),
        FilterColumn(2, custom=(("notEqual", " "),))]
    assert not wb.lost


@pytest.mark.parametrize("both", [False, True])
def test_two_conditions_are_named_because_and_or_or_is_unsure(tmp_path, both):
    two = kit.custom([("greaterThan", 1.0), ("lessThan", 4.0)], both)
    columns = [(0, 0, two), (1, 0, kit.values(["a"])), (2, 2, two)]
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.autofilter((0, 4, 0, 2), columns)))
    assert wb.sheets[0].autofilter.columns == [FilterColumn(1, ("a",)), FilterColumn(2, button=False)]
    assert wb.lost["Filter criteria by colour, icon, date or a moving range left out"] == 2


def test_a_sort_after_the_filter_within_it_is_the_filters(tmp_path):
    data = kit.autofilter((0, 4, 0, 2), []) + kit.sort_state((1, 4, 0, 2), [((1, 4, 1, 1), True, 0)])
    wb = read(with_records(tmp_path, kit.AFTER_DATA, data))
    assert wb.sheets[0].autofilter.sort == Sort((1, 0, 4, 2), (((1, 1, 4, 1), True),))
    assert wb.sheets[0].sort is None


def test_a_sort_after_the_filter_outside_it_is_the_sheets(tmp_path):
    data = kit.autofilter((0, 4, 0, 1), []) + kit.sort_state((1, 4, 0, 2), [((1, 4, 2, 2), False, 0)])
    wb = read(with_records(tmp_path, kit.AFTER_DATA, data))
    assert wb.sheets[0].autofilter.sort is None and wb.sheets[0].sort.ref == (1, 0, 4, 2)


def test_a_sort_by_a_list_of_its_own_is_named(tmp_path):
    sort = kit.sort_state((1, 4, 0, 2), [((1, 4, 0, 0), False, 0, "d,c,b,a")])
    wb = read(with_records(tmp_path, kit.AFTER_DATA, sort))
    assert wb.sheets[0].sort.keys == (((1, 0, 4, 0), False),)
    assert wb.lost["Sorting by colour, icon or a list of its own left out"] == 1


def test_the_newer_sort_condition_is_read_too(tmp_path):
    sort = kit.sort_state((1, 4, 0, 2), [((1, 4, 0, 0), True, 0)])
    sort = sort.replace(kit.record(532, sort[sort.index(b"\x01\0\x01\0\0\0"):][:0]), b"") if False else sort
    start, end = next((a, b) for a, b, t in kit.walk(sort) if t == 532)
    newer = sort[:start] + kit.record(1152, sort[start + 3:end]) + sort[end:]
    wb = read(with_records(tmp_path, kit.AFTER_DATA, newer))
    assert wb.sheets[0].sort.keys == (((1, 0, 4, 0), True),)


@pytest.mark.parametrize("record", [168, 169, 171, 175])
def test_criteria_by_colour_or_date_are_named(tmp_path, record):
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.autofilter(
        (0, 4, 0, 2), [(0, 0, kit.record(record, bytes(16)))])))
    assert wb.lost["Filter criteria by colour, icon, date or a moving range left out"] == 1
    assert wb.sheets[0].autofilter.columns == []


def test_a_sort_of_the_sheet_and_one_by_colour(tmp_path):
    sort = kit.sort_state((1, 4, 0, 2), [((1, 4, 1, 1), False, 0), ((1, 4, 2, 2), False, 1)], across=True)
    wb = read(with_records(tmp_path, kit.AFTER_DATA, sort))
    assert wb.sheets[0].sort == Sort((1, 0, 4, 2), (((1, 1, 4, 1), False),), False, True)
    assert wb.sheets[0].autofilter is None
    assert wb.lost["Sorting by colour, icon or a list of its own left out"] == 1


def test_a_column_outside_the_filter_is_named(tmp_path):
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.autofilter((0, 4, 0, 2), [(7, 0, kit.values(["a"]))])))
    assert wb.sheets[0].autofilter.columns == [] and wb.lost


# ---- protection

def test_sheet_protection_says_what_is_still_allowed(tmp_path):
    allowed = {"formatCells", "selectLockedCells", "insertRows", "sort"}
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.protection(allowed, password=0xCF5A)))
    assert wb.sheets[0].protection == Protection(frozenset(allowed), (("password", "CF5A"),), True)
    assert wb.sheets[1].protection is None and "Sheet protection left out" not in wb.lost
    write(wb, tmp_path / "w.xlsx")
    assert read(tmp_path / "w.xlsx").sheets[0].protection == wb.sheets[0].protection


def test_one_means_allowed_for_objects_and_scenarios_too(tmp_path):
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.protection({"objects", "autoFilter"})))
    assert wb.sheets[0].protection == Protection(frozenset({"objects", "autoFilter"}))


HASHED, SALT = bytes(range(64)), bytes(range(100, 116))
SAID = (("algorithmName", "SHA-512"), ("hashValue", base64.b64encode(HASHED).decode()),
        ("saltValue", base64.b64encode(SALT).decode()), ("spinCount", "100000"))


def test_the_newer_password_is_kept_and_the_old_record_does_not_undo_it(tmp_path):
    data = kit.protection_iso({"sort"}, HASHED, SALT) + kit.protection({"sort"})
    wb = read(with_records(tmp_path, kit.AFTER_DATA, data))
    assert wb.sheets[0].protection == Protection(frozenset({"sort"}), SAID, True) and wb.sheets[1].protection is None
    write(wb, tmp_path / "w.xlsx")
    assert read(tmp_path / "w.xlsx").sheets[0].protection == wb.sheets[0].protection
    assert "password" not in str(wb.lost)


@pytest.mark.parametrize("hashed,salt,spins", [(bytes(1025), SALT, 1), (HASHED, bytes(1025), 1),
                                               (HASHED, SALT, 10_000_001)])
def test_a_password_past_the_caps_is_not_kept_and_said_so(tmp_path, hashed, salt, spins):
    data = kit.protection_iso({"sort"}, hashed, salt, spins=spins) + kit.protection({"sort"})
    wb = read(with_records(tmp_path, kit.AFTER_DATA, data))
    assert wb.sheets[0].protection == Protection(frozenset({"sort"}), (), True)
    write(wb, tmp_path / "w.xlsx")
    assert any("passwords left out" in k for k in wb.lost)


def test_the_newer_record_alone_protects(tmp_path):
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.protection_iso({"sort"}, HASHED, SALT)))
    assert wb.sheets[0].protection == Protection(frozenset({"sort"}), SAID, True)


def test_protection_that_is_not_switched_on_is_none(tmp_path):
    wb = read(with_records(tmp_path, kit.AFTER_DATA, kit.protection(set(), on=False)))
    assert wb.sheets[0].protection is None and not wb.lost


# ---- page breaks and names

def test_manual_page_breaks(tmp_path):
    path = with_records(tmp_path, kit.END, kit.breaks((3, 2, 3, 0), (1,)))
    wb = read(path)
    assert wb.sheets[0].page.row_breaks == (2, 3) and wb.sheets[0].page.col_breaks == (1,)
    assert wb.sheets[1].page.row_breaks == ()
    out = tmp_path / "o.pdf"
    assert officeport.convert(path, out)["pages"] > officeport.convert(plain(tmp_path), tmp_path / "p.pdf")["pages"]


def test_a_break_that_is_not_manual_is_not_one(tmp_path):
    data = kit.record(392, struct.pack("<II", 1, 0)) + kit.record(396, struct.pack("<IIIII", 2, 0, 16383, 0, 0)) \
        + kit.record(393)
    assert read(with_records(tmp_path, kit.END, data)).sheets[0].page.row_breaks == ()


def test_print_areas_and_titles_and_names_of_a_sheet(tmp_path):
    names = [("_xlnm.Print_Area", "S!$A$1:$B$2", 0), ("top", "S!$A$1", None), ("own", "T!$A$1", 1)]
    wb = read(plain(tmp_path, names=names))
    assert [(n.name, n.formula, n.sheet) for n in wb.names] == [
        ("_xlnm.Print_Area", "S!$A$1:$B$2", 0), ("top", "S!$A$1", None), ("own", "T!$A$1", 1)]


def test_a_built_in_name_gets_its_prefix(tmp_path):
    made = kit.parts(plain(tmp_path, names=[("Print_Area", "S!$A$1:$B$2", 0)]))
    old = struct.pack("<I", 0) + b"\0" + struct.pack("<I", 0) + xlsbmake.wstr("Print_Area")
    assert old in made["xl/workbook.bin"]
    made["xl/workbook.bin"] = made["xl/workbook.bin"].replace(old, struct.pack("<I", 0x20) + old[4:])
    wb = read(kit.save(made, tmp_path / "b.xlsb"))
    assert [n.name for n in wb.names] == ["_xlnm.Print_Area"]


# ---- icon sets

def iconed(tmp_path, *blocks: bytes, name="i.xlsb"):
    made = kit.parts(plain(tmp_path, [[r * 10] * 4 for r in range(1, 11)], "ip.xlsb"))
    kit.add_records(made, 1, kit.BEFORE_DVALS, b"".join(blocks))
    return kit.save(made, tmp_path / name)


POINTS = [kit.cfvo(4, 0), kit.cfvo(4, 33), kit.cfvo(4, 67)]


def test_an_icon_set_of_2007_is_named_not_guessed(tmp_path):
    path = iconed(tmp_path, kit.icon_block((0, 9, 0, 0), "3Arrows", POINTS),
                  kit.icon_block((0, 9, 1, 1), "4Rating", POINTS, show=False, priority=2))
    result = officeport.convert(path, tmp_path / "i.pdf")
    assert result["unsupported"]["Conditional formatting rules of type iconSet left out"] == 2


# ---- conditional formatting of 2010

GUID = bytes(range(16))


def barred(tmp_path, *records: bytes, name="b.xlsb", guid=GUID, ext: bytes = GUID):
    legacy = kit.data_bar((0, 9, 0, 0), "638EC6", [kit.cfvo(2, 0), kit.cfvo(3, 0)], ext)
    new = kit.cf14((0, 9, 0, 0), kit.rule14(4, -1, guid, *records))
    return iconed(tmp_path, legacy, new, name=name)


def bar_of(path):
    wb = read(path)
    (rule,), = (rules for _r, rules in wb.sheets[0].conditions)
    return wb, rule


def test_the_extension_of_a_data_bar(tmp_path):
    wb, rule = bar_of(barred(tmp_path, kit.databar14(short=0, long=100, gradient=False, border=True, negative=True,
                                                     negative_border=True, axis=1),
                             kit.cfvo14(8), kit.cfvo14(9), kit.color14("111111"), kit.color14("222222"),
                             kit.color14("333333"), kit.color14("444444")))
    assert (rule.gradient, rule.min_length, rule.max_length, rule.axis) == (False, 0, 100, "middle")
    assert (rule.bar_border, rule.negative, rule.negative_border, rule.axis_color) == (
        "111111", "222222", "333333", "444444")
    assert rule.colors == ("638EC6",) and rule.cfvo == (("autoMin", ""), ("autoMax", ""))
    assert not wb.sheets[0].extended_rules
    write(wb, tmp_path / "w.xlsx")
    again = read(tmp_path / "w.xlsx").sheets[0].conditions[0][1][0]
    assert (again.gradient, again.axis, again.negative, again.axis_color, again.cfvo) == (
        False, "middle", "222222", "444444", rule.cfvo)


def test_a_data_bar_with_no_colours_of_its_own(tmp_path):
    _wb, rule = bar_of(barred(tmp_path, kit.databar14(axis=2, show=False), kit.cfvo14(1, 5), kit.cfvo14(7, 0, True,
                                                                                                       kit.ptg_int(70)),
                             kit.color14("999999")))  # one more than the flags call for
    assert (rule.gradient, rule.axis, rule.bar_border, rule.negative, rule.show_value) == (True, "none", None, None, False)
    assert rule.axis_color == "000000" and rule.cfvo == (("num", "5"), ("formula", "70"))


def test_colours_go_by_the_flags_in_their_order(tmp_path):
    _wb, rule = bar_of(barred(tmp_path, kit.databar14(negative=True, negative_border=True), kit.cfvo14(8),
                              kit.cfvo14(9), kit.color14("AAAAAA"), kit.color14("BBBBBB")))
    # no border: the first colour is the negative bar's, a negative border needs a border
    assert (rule.negative, rule.bar_border, rule.negative_border, rule.axis, rule.axis_color) == (
        "AAAAAA", None, None, "automatic", "BBBBBB")
    _wb, rule = bar_of(barred(tmp_path, kit.databar14(border=True, axis=2), kit.cfvo14(8), kit.cfvo14(9),
                              kit.color14("CCCCCC"), name="d.xlsb"))
    assert (rule.bar_border, rule.negative_border) == ("CCCCCC", "CCCCCC")


def test_an_extension_with_another_guid_says_nothing(tmp_path):
    for k, kwargs in enumerate(({"guid": bytes(16)}, {"guid": None, "ext": bytes(16)}, {"ext": bytes(16)})):
        wb, rule = bar_of(barred(tmp_path, kit.databar14(gradient=False), kit.cfvo14(8), kit.cfvo14(9),
                                 name=f"g{k}.xlsb", **kwargs))
        assert rule.gradient and rule.axis is None and not wb.sheets[0].extended_rules


def thresholds(*points):
    return [kit.cfvo14(4, x) for x in points]


@pytest.mark.parametrize("only,reverse", [(True, False), (False, True)])
def test_an_icon_set_with_icons_of_its_own(tmp_path, only, reverse):
    rule = kit.rule14(6, 1, None, kit.iconset14(0, custom=True, only=only, reverse=reverse),
                      kit.cfvo14(4, 0), kit.cfvo14(4, 33, False), kit.cfvo14(7, 0, True, kit.ptg_int(67)),
                      kit.icon(17, 2), kit.icon(-1, -1), kit.icon(19, 4))
    wb = read(iconed(tmp_path, kit.cf14((0, 9, 1, 1), rule)))
    (ranges, (got,)), = wb.sheets[0].conditions
    assert ranges == ((0, 1, 9, 1),) and (got.type, got.icon_set, got.show_value, got.reverse) == (
        "iconSet", "3Arrows", not only, False)
    assert got.custom == (("3Stars", 2), ("NoIcons", 0), ("5Boxes", 4)) and got.gte == (True, False, True)
    assert got.cfvo == (("percent", "0"), ("percent", "33"), ("formula", "67"))
    assert not wb.sheets[0].extended_rules
    result = officeport.convert(tmp_path / "i.xlsb", tmp_path / "i.pdf")
    assert not any("rules" in k for k in result["unsupported"])
    write(wb, tmp_path / "w.xlsx")
    assert not any("onditional" in k for k in wb.lost)
    (back_at, (back,)), = read(tmp_path / "w.xlsx").sheets[0].conditions
    assert back_at == ranges
    for field in ("type", "icon_set", "show_value", "reverse", "custom", "gte", "cfvo"):
        assert getattr(back, field) == getattr(got, field), field


@pytest.mark.parametrize("kind,name", [(6, "iconSet"), (4, "dataBar"), (3, "colorScale"), (1, "expression")])
def test_a_rule_of_2010_that_is_not_read_is_named(tmp_path, kind, name):
    more = [kit.iconset14(0), *thresholds(0, 33, 67)] if kind == 6 else []
    path = iconed(tmp_path, kit.cf14((0, 9, 0, 0), kit.rule14(kind, 1, None, *more)))
    wb = read(path)
    assert wb.sheets[0].conditions == [] and wb.sheets[0].extended_rules == [name]
    result = officeport.convert(path, tmp_path / "i.pdf")
    assert result["unsupported"][f"Conditional formatting rules of type {name} (Excel 2010 extension) left out"] == 1


def test_icons_on_a_set_not_marked_as_having_its_own_are_not_taken(tmp_path):
    rule = kit.rule14(6, 1, None, kit.iconset14(0, reverse=True), *thresholds(0, 33, 67),
                      kit.icon(0, 0), kit.icon(0, 1), kit.icon(0, 2))
    wb = read(iconed(tmp_path, kit.cf14((0, 9, 0, 0), rule)))
    assert wb.sheets[0].conditions == [] and wb.sheets[0].extended_rules == ["iconSet"]


def test_icons_of_its_own_that_do_not_match_the_points_are_named(tmp_path):
    rule = kit.rule14(6, 1, None, kit.iconset14(0, custom=True), *thresholds(0, 33, 67), kit.icon(0, 0))
    wb = read(iconed(tmp_path, kit.cf14((0, 9, 0, 0), rule)))
    assert wb.sheets[0].conditions == [] and wb.sheets[0].extended_rules == ["iconSet"]


# ---- damage

def damaged(payload: bytes):
    for k in range(len(payload)):
        yield payload[:k]
        yield payload[:k] + bytes([payload[k] ^ 0xFF]) + payload[k + 1:]
    yield b"\xff" * len(payload)


def every_record(tmp_path):
    """A workbook with each new record kind on sheet 1, and the records' types."""
    sort = kit.sort_state((1, 4, 0, 2), [((1, 4, 1, 1), True, 0)])
    columns = [(0, 0, kit.values(["a"], True)), (1, 0, kit.custom([("equal", "x"), ("lessThan", 2.0)])),
               (2, 0, kit.top10(3))]
    made = kit.parts(commented(tmp_path, name="base.xlsb"))
    kit.add_records(made, 1, kit.AFTER_DATA, kit.protection({"sort"}, 7) + kit.autofilter((0, 4, 0, 2), columns, sort))
    kit.add_records(made, 1, kit.BEFORE_DVALS, kit.dvals(RULES) + kit.icon_block((0, 4, 1, 1), "3Arrows", POINTS))
    newer = (kit.protection_iso({"sort"}, HASHED, SALT) + kit.dval_list('"q,r"')
             + kit.dval14([(1, 4, 3, 3)], "whole", "between", kit.ptg_int(1), kit.ptg_int(2)))
    kit.add_records(made, 1, kit.BEFORE_DVALS, newer)
    bar = kit.data_bar((0, 4, 0, 0), "638EC6", [kit.cfvo(2, 0), kit.cfvo(3, 0)], GUID)
    ext = kit.rule14(4, -1, GUID, kit.databar14(border=True, axis=1), kit.cfvo14(8), kit.cfvo14(9, 0, True, kit.ptg_int(3)),
                     kit.color14("111111"), kit.color14("222222"))
    own = kit.rule14(6, 2, None, kit.iconset14(0, custom=True), *thresholds(0, 33, 67), kit.icon(0, 0), kit.icon(0, 1),
                     kit.icon(0, 2))
    kit.add_records(made, 1, kit.BEFORE_DVALS, bar + kit.cf14((0, 4, 0, 0), ext, own))
    kit.add_records(made, 1, kit.END, kit.breaks((2,), (1,)))
    return made


@pytest.mark.parametrize("record", [535, 678, 161, 163, 165, 167, 170, 174, 530, 532, 64, 681, 1053, 396,
                                    465, 471, 1046, 1048, 1050, 1051, 1052, 1055, 1112, 1146, 632, 635, 637])
def test_damaged_records_never_raise(tmp_path, record):
    made = every_record(tmp_path)
    part = "xl/comments1.bin" if record in (632, 635, 637) else kit.sheet_part(1)
    data = made[part]
    start, end = next((a, b) for a, b, t in kit.walk(data) if t == record)
    header = 1 + (record >= 128)
    while data[start + header] & 0x80:  # the size takes a byte per seven bits
        header += 1
    payload = data[start + header + 1:end]
    assert kit.record(record, payload) == data[start:end]
    for one in damaged(payload):
        made[part] = data[:start] + kit.record(record, one) + data[end:]
        kit.save(made, tmp_path / "bad.xlsb")
        try:
            write(read(tmp_path / "bad.xlsb"), tmp_path / "bad.xlsx")
            officeport.convert(tmp_path / "bad.xlsb", tmp_path / "bad.pdf")
        except officeport.OfficeportError:
            continue  # said, not crashed


def test_parts_cut_anywhere_never_raise(tmp_path):
    made = every_record(tmp_path)
    for part in (kit.sheet_part(1), "xl/comments1.bin"):
        data = made[part]
        for start, end, _t in kit.walk(data):
            for k in (start + 1, end - 1):
                made[part] = data[:k]
                try:
                    read(kit.save(made, tmp_path / "cut.xlsb"))
                except officeport.OfficeportError:
                    continue
        made[part] = data


def test_a_damaged_comments_part_is_named(tmp_path):
    made = kit.parts(commented(tmp_path))
    made["xl/comments1.bin"] = made["xl/comments1.bin"][:-9] + b"\x7f\xff"
    wb = read(kit.save(made, tmp_path / "bad.xlsb"))
    assert wb.lost["Comments left out"] and wb.sheets[0].cell(0, 0).value == "name"


def test_the_written_package_holds_the_runs(tmp_path):
    write(read(commented(tmp_path)), tmp_path / "w.xlsx")
    with zipfile.ZipFile(tmp_path / "w.xlsx") as z:
        assert z.read("xl/comments1.xml").count(b"<r>") >= 2
    assert Font().name  # runs keep fonts of their own
