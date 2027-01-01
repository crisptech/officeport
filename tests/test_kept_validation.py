"""Data validation is read from .xlsx, .xls and .ods and written to .xlsx and .ods."""

from __future__ import annotations

import struct
import zipfile
from xml.etree import ElementTree as ET

import openpyxl
import pytest
from openpyxl.worksheet.datavalidation import DataValidation
from test_kept_notes import rewrite
from test_m16f_xls import book
from xlsmake import XlsMake, label, rec
from xlsxcheck import check

import officeport
from officeport.sheet import validation
from officeport.sheet.model import Validation

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

RULES = [
    ("E1:E5", {"type": "list", "formula1": '"yes,no,maybe"', "allow_blank": True, "showInputMessage": True, "promptTitle": "Pick",
               "prompt": "one of\nthem <&>", "showErrorMessage": True, "errorTitle": "No", "error": "not that", "errorStyle": "warning"}),
    ("G2:G1000", {"type": "list", "formula1": "$A$1:$A$5"}),
    ("H1", {"type": "whole", "operator": "between", "formula1": "1", "formula2": "10"}),
    ("H2", {"type": "decimal", "operator": "notBetween", "formula1": "1.5", "formula2": "B2"}),
    ("H3", {"type": "date", "operator": "greaterThan", "formula1": "45000"}),
    ("H4", {"type": "time", "operator": "lessThanOrEqual", "formula1": "0.5"}),
    ("H5", {"type": "textLength", "operator": "notEqual", "formula1": "3"}),
    ("H6 H8:I9", {"type": "custom", "formula1": "AND(ISNUMBER(H6),H6>SUM($B$1:$B$3))", "errorStyle": "information",
                  "showErrorMessage": True}),
    ("J1", {"type": "textLength", "operator": "notBetween", "formula1": "1", "formula2": "5"}),
    ("J2", {"type": "whole", "operator": "equal", "formula1": "7"}),
    ("J3", {"type": "whole", "operator": "lessThan", "formula1": "7"}),
    ("J4", {"type": "whole", "operator": "greaterThanOrEqual", "formula1": "Other!$A$1"}),
    ("K1", {"type": None, "showInputMessage": True, "prompt": "just a note"}),
    ("K2", {"type": "list", "formula1": '"a ""b"",c"', "showDropDown": True}),
]


def source(tmp_path, rules=RULES):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "My data"
    ws["A1"], ws["H2"] = "one", 2
    wb.create_sheet("Other")["A1"] = 5
    for where, kw in rules:
        d = DataValidation(**kw)
        for part in where.split():
            d.add(part)
        ws.add_data_validation(d)
    p = tmp_path / "in.xlsx"
    wb.save(p)
    return p


def cells(ranges):
    return frozenset((r, c) for r1, c1, r2, c2 in ranges for r in range(r1, r2 + 1) for c in range(c1, c2 + 1))


def said(wb, i=0):
    """The rules by the cells they cover (a file may cut the ranges otherwise)."""
    return {cells(v.ranges): (v.type, v.operator if v.type not in ("list", "custom", "none") else "", v.formula1, v.formula2, v.allow_blank,
                              v.dropdown if v.type == "list" else True, v.show_input, v.show_error, v.error_style if v.show_error else "",
                              v.prompt_title, v.prompt, v.error_title, v.error) for v in wb.sheets[i].validations}


def at(wb, row, col):
    return next(v for v in wb.sheets[0].validations if (row, col) in cells(v.ranges))


def test_read_from_xlsx(tmp_path):
    wb = officeport.sheet.read(source(tmp_path))
    assert not wb.lost and len(wb.sheets[0].validations) == len(RULES)
    first = at(wb, 0, 4)
    assert (first.type, first.formula1, first.error_style, first.prompt, first.error_title) == (
        "list", '"yes,no,maybe"', "warning", "one of\nthem <&>", "No")
    assert first.allow_blank and first.dropdown and first.show_input and first.show_error
    assert at(wb, 7, 8).ranges == ((5, 7, 5, 7), (7, 7, 8, 8))
    assert not at(wb, 1, 10).dropdown and at(wb, 0, 10).type == "none"
    assert wb.sheets[1].validations == []


@pytest.mark.parametrize("kind", ["xlsx", "ods"])
def test_written_and_read_back_the_same(tmp_path, kind):
    wb = officeport.sheet.read(source(tmp_path))
    out = tmp_path / f"out.{kind}"
    officeport.sheet.write(wb, out)
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    back = officeport.sheet.read(out)
    assert not back.lost and said(back) == said(wb)
    assert back.sheets[0].cell(0, 0).value == "one" and back.sheets[0].cell(1, 7).value == 2
    assert back.sheets[0].cell(3, 4) is None  # a validated cell stays empty
    assert back.sheets[1].validations == []
    if kind == "xlsx":
        assert check(out) == []
        other = openpyxl.load_workbook(out)["My data"]
        got = {str(d.sqref): (d.type, d.formula1, d.formula2) for d in other.data_validations.dataValidation}
        assert got["H1"] == ("whole", "1", "10") and got["H6 H8:I9"][1] == "AND(ISNUMBER(H6),H6>SUM($B$1:$B$3))"
        assert got["G2:G1000"] == ("list", "$A$1:$A$5", None)
    else:
        with zipfile.ZipFile(out) as z:
            content = z.read("content.xml").decode()
        root = ET.fromstring(content)
        t = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
        conditions = [x.get(t + "condition") for x in root.iter(t + "content-validation")]
        assert "of:cell-content-is-whole-number() and cell-content-is-between(1,10)" in conditions
        assert 'of:cell-content-is-in-list("yes";"no";"maybe")' in conditions
        assert "of:is-true-formula(AND(ISNUMBER([.H6]);[.H6]>SUM([.$B$1:.$B$3])))" in conditions
        assert "of:cell-content-text-length()!=3" in conditions
        assert content.index("<table:content-validations>") < content.index("<table:table ")


def test_an_excel_2010_list_from_another_sheet(tmp_path):
    src = source(tmp_path, RULES[2:3])
    with zipfile.ZipFile(src) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    x14 = ('<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">'
           '<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="list" allowBlank="1">'
           "<x14:formula1><xm:f>Other!$A$1:$A$9</xm:f></x14:formula1><xm:sqref>B3:B4 D:D</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>")
    wb = officeport.sheet.read(rewrite(src, tmp_path / "x.xlsx", {"xl/worksheets/sheet1.xml": sheet.replace("</worksheet>", x14 + "</worksheet>").encode()}))
    assert [(v.type, v.formula1, v.allow_blank) for v in wb.sheets[0].validations] == [("whole", "1", False), ("list", "Other!$A$1:$A$9", True)]
    assert wb.sheets[0].validations[1].ranges == ((2, 1, 3, 1), (0, 3, 1048575, 3))
    for name in ("out.xlsx", "out.ods"):
        officeport.sheet.write(wb, tmp_path / name)
        back = officeport.sheet.read(tmp_path / name)
        assert {r for v in back.sheets[0].validations if v.type == "list" for r in v.ranges} == {(2, 1, 3, 1), (0, 3, 1048575, 3)}, name


def test_without_any_nothing_is_written_or_named(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, []))
    for name in ("out.xlsx", "out.ods", "out.csv"):
        officeport.sheet.write(wb, tmp_path / name)
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        assert "dataValidation" not in z.read("xl/worksheets/sheet1.xml").decode()
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        assert "validation" not in z.read("content.xml").decode()


def test_pages_and_csv_name_it(tmp_path):
    p = source(tmp_path)
    assert officeport.convert(p, tmp_path / "o.pdf")["unsupported"]["Data validation left out"] == 1
    assert officeport.write_workbook(p, tmp_path / "o.csv")["not_written"]["Data validation left out"] == 1
    assert officeport.write_workbook(p, tmp_path / "o.ods")["not_written"] == {}


def test_what_excel_has_no_room_for_is_named(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, []))
    s = wb.sheets[0]
    validation.add(wb, s, Validation(((0, 0, 0, 0),), "list", formula1='"' + ",".join(["item"] * 80) + '"'))
    validation.add(wb, s, Validation(((1, 0, 1, 0),), "whole", formula1="1", formula2="2", prompt="p" * 300, prompt_title="t" * 40))
    officeport.sheet.write(wb, tmp_path / "out.xlsx")
    assert wb.lost[validation.TOO_LONG] == 1 and wb.lost[validation.CUT] == 2
    back = officeport.sheet.read(tmp_path / "out.xlsx").sheets[0].validations
    assert [(len(v.prompt), len(v.prompt_title)) for v in back] == [(255, 32)]


def test_one_over_another_and_under_a_merge_in_ods(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, []))
    s = wb.sheets[0]
    validation.add(wb, s, Validation(((0, 1, 9, 3),), "whole", formula1="1", formula2="2"))
    validation.add(wb, s, Validation(((5, 2, 5, 6),), "date", formula1="3", formula2="4"))
    s.merges.append((2, 0, 3, 2))
    officeport.sheet.write(wb, tmp_path / "out.ods")
    back = officeport.sheet.read(tmp_path / "out.ods").sheets[0]
    got = {v.type: cells(v.ranges) for v in back.validations}
    assert got["whole"] == cells([(0, 1, 9, 3)])
    assert got["date"] == cells([(5, 4, 5, 6)])  # where two lie on a cell, the first has it
    assert back.merges == [(2, 0, 3, 2)] and back.cell(0, 0).value == "one"


def test_damaged_xlsx_rules_are_named(tmp_path):
    src = source(tmp_path, [])
    with zipfile.ZipFile(src) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    bad = ('<dataValidations><dataValidation type="nonsense" sqref="A1"/><dataValidation operator="x" sqref="A1"/>'
           '<dataValidation type="list" sqref="??"><formula1>1</formula1></dataValidation>'
           '<dataValidation type="list" imeMode="on" sqref="A2"><formula1>$A$1</formula1></dataValidation></dataValidations>')
    wb = officeport.sheet.read(rewrite(src, tmp_path / "d.xlsx", {"xl/worksheets/sheet1.xml": sheet.replace("</sheetData>", "</sheetData>" + bad).encode()}))
    assert [v.ranges for v in wb.sheets[0].validations] == [((1, 0, 1, 0),)]
    assert wb.lost[validation.LEFT_OUT] == 2 and wb.lost[validation.INPUT_MODE] == 1


# ---- .xls

def text(s: str) -> bytes:
    s = s or "\0"
    return struct.pack("<HB", len(s), 0) + s.encode("latin-1")


def dv(flags: int, one: bytes, two: bytes = b"", ranges=((0, 0, 0, 0),), said=("", "", "", "")) -> bytes:
    body = struct.pack("<I", flags) + b"".join(text(s) for s in said)
    for f in (one, two):
        body += struct.pack("<HH", len(f), 0) + f
    body += struct.pack("<H", len(ranges)) + b"".join(struct.pack("<HHHH", r1, r2, c1, c2) for r1, c1, r2, c2 in ranges)
    return rec(0x01BE, body)


def num(x: int) -> bytes:
    return struct.pack("<BH", 0x1E, x)


def refn(dr: int, dc: int, rel: int = 0xC000) -> bytes:
    return struct.pack("<BHH", 0x2C, dr & 0xFFFF, rel | (dc & 0xFF))


def area(r1, r2, c1, c2) -> bytes:
    return struct.pack("<BHHHH", 0x25, r1, r2, c1, c2)


def xls_book(tmp_path, *records, more=()):
    m = XlsMake()
    m.sheet("Data", [label(0, 0, m.s("x")), *records])
    m.sheet("Far off", [label(0, 0, m.s("y"))])
    m.more.extend(more)
    return book(tmp_path, m)


def test_xls_rules(tmp_path):
    lst = b"\x17\x09\x00yes\0no\0me"
    custom = (refn(0, 0) + struct.pack("<BH", 0x41, 128) + refn(-1, 1) + area(0, 2, 1, 1) + b"\x19\x10\0\0" + b"\x0d"
              + struct.pack("<BBH", 0x42, 2, 36))
    wb = xls_book(
        tmp_path,
        dv(3 | 1 << 4 | 1 << 7 | 1 << 8 | 1 << 18 | 1 << 19, lst, ranges=((0, 4, 4, 4),), said=("Pick", "No", "one", "not")),
        dv(1, num(1), num(10), ranges=((0, 7, 0, 7),)),
        dv(7 | 2 << 4, custom, ranges=((5, 7, 5, 7), (7, 7, 7, 7))),
        dv(3 | 1 << 9, area(0, 0xFFFF, 0, 0), ranges=((0, 8, 0, 8),)),
        dv(2 | 4 << 20, b"\x1f" + struct.pack("<d", 2.5), ranges=((0, 9, 0, 9),)),
        dv(0 | 1 << 18, b"", said=("", "", "type here", ""), ranges=((0, 10, 0, 10),)),
        dv(1, b"\x3a" + struct.pack("<HHH", 0, 0, 0xC000), ranges=((0, 11, 0, 11),)))
    assert not wb.lost.keys() - {"Sheets left out"}  # the CSV holds the first sheet only
    got = {v.ranges[0]: v for v in wb.sheets[0].validations}
    v = got[(0, 4, 4, 4)]
    assert (v.type, v.formula1, v.error_style, v.prompt_title, v.error_title, v.prompt, v.error) == (
        "list", '"yes,no,me"', "warning", "Pick", "No", "one", "not")
    assert v.allow_blank and v.dropdown and v.show_input and v.show_error
    assert (got[(0, 7, 0, 7)].formula1, got[(0, 7, 0, 7)].formula2, got[(0, 7, 0, 7)].operator) == ("1", "10", "between")
    assert got[(5, 7, 5, 7)].formula1 == "AND(ISNUMBER(H6),I5>SUM($B$1:$B$3))"
    assert got[(5, 7, 5, 7)].error_style == "information" and got[(5, 7, 5, 7)].ranges[1] == (7, 7, 7, 7)
    assert got[(0, 8, 0, 8)].formula1 == "$A:$A" and not got[(0, 8, 0, 8)].dropdown
    assert (got[(0, 9, 0, 9)].formula1, got[(0, 9, 0, 9)].operator) == ("2.5", "greaterThan")
    assert (got[(0, 10, 0, 10)].type, got[(0, 10, 0, 10)].prompt) == ("none", "type here")
    assert got[(0, 11, 0, 11)].formula1 == "Data!A1"
    officeport.sheet.write(wb, tmp_path / "out.xlsx")
    assert check(tmp_path / "out.xlsx") == []


def test_xls_names_and_what_is_not_read(tmp_path):
    rgce = struct.pack("<BHHHH", 0x3B, 0, 0, 1, 1)
    name = rec(0x0018, struct.pack("<HBBHHH", 0, 0, 5, len(rgce), 0, 0) + b"\0" * 4 + b"\0items" + rgce)
    wb = xls_book(tmp_path, dv(3, struct.pack("<BI", 0x23, 1)), dv(3, struct.pack("<BI", 0x23, 9), ranges=((1, 0, 1, 0),)),
                  dv(1, b"\x18\x01\x02\x03\x04\x05", ranges=((2, 0, 2, 0),)), rec(0x01BE, b"\x01\0\0"), more=(name,))
    assert [v.formula1 for v in wb.sheets[0].validations] == ["items"]
    assert wb.lost[validation.LEFT_OUT] == 3


def test_xls_reference_into_another_workbook_is_left_out(tmp_path):
    ref = struct.pack("<BHHH", 0x3A, 0, 0, 0)
    other = rec(0x01AE, struct.pack("<H", 1) + b"\x02\x00xx")
    wb = xls_book(tmp_path, dv(1, ref), more=(other,))
    assert wb.sheets[0].validations == [] and wb.lost[validation.LEFT_OUT] == 1
    wb = xls_book(tmp_path, dv(1, ref), more=(rec(0x01AE, struct.pack("<HH", 2, 0x0401)),))
    assert [v.formula1 for v in wb.sheets[0].validations] == ["Data!$A$1"]


# ---- .ods as others write it

def odf(condition: str, base: str = "S.A1", more: str = "", attrs: str = "") -> str:
    return (f'<table:content-validation table:name="v" table:condition="{condition}" table:base-cell-address="{base}" {attrs}>'
            f"{more}</table:content-validation>")


def ods_rule(tmp_path, one: str, row: str = ""):
    row = row or ('<table:table-row><table:table-cell/></table:table-row><table:table-row><table:table-cell/>'
                  '<table:table-cell table:content-validation-name="v" table:number-columns-repeated="2"/></table:table-row>')
    from officeport.sheet import ods
    p = tmp_path / "r.ods"
    content = ('<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
               'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">'
               f'<office:body><office:spreadsheet><table:content-validations>{one}</table:content-validations>'
               f'<table:table table:name="S">{row}</table:table></office:spreadsheet></office:body></office:document-content>')
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("mimetype", ods.MIME)
        z.writestr("content.xml", content)
    return ods.read(p)


@pytest.mark.parametrize(("condition", "want"), [
    ("of:cell-content-is-whole-number() and cell-content()&gt;=[.A1]", ("whole", "greaterThanOrEqual", "B2", "")),
    ("cell-content-is-between(1;9)", ("decimal", "between", "1", "9")),
    ("of:cell-content-is-between(MAX([.A1];5);9)", ("decimal", "between", "MAX(B2,5)", "9")),
    ("of:cell-content-is-date() and cell-content-is-not-between([.$A$1];[.C3])", ("date", "notBetween", "$A$1", "D4")),
    ("of:cell-content-text-length-is-not-between(2,3)", ("textLength", "notBetween", "2", "3")),
    ("of:cell-content-is-in-list([$S.$A$1:.$A$3])", ("list", "between", "S!$A$1:$A$3", "")),
    ("of:cell-content-is-in-list(&quot;a;b&quot;;&quot;c&quot;)", ("list", "between", '"a;b,c"', "")),
    ("of:is-true-formula(MAX([.A1];5)&lt;&gt;5)", ("custom", "between", "MAX(B2,5)<>5", "")),
])


def test_ods_conditions(tmp_path, condition, want):
    wb = ods_rule(tmp_path, odf(condition, "S.A1"))
    v = wb.sheets[0].validations[0]
    assert (v.type, v.operator, v.formula1, v.formula2) == want
    assert v.ranges == ((1, 1, 1, 2),) and not wb.lost


@pytest.mark.parametrize("condition", ["msoxl:=A1", "of:cell-content-is-odd()", "of:cell-content-is-in-list(1;2)", "of:junk"])
def test_ods_conditions_that_are_not_read(tmp_path, condition):
    wb = ods_rule(tmp_path, odf(condition))
    assert wb.sheets[0].validations == [] and wb.lost[validation.LEFT_OUT] == 1


def test_ods_messages_defaults_and_repeated_rows(tmp_path):
    more = ('<table:help-message table:title="H" table:display="true"><text:p>a</text:p><text:p>b</text:p></table:help-message>'
            '<table:error-message table:message-type="information" table:title="E" table:display="true"><text:p>c</text:p></table:error-message>')
    rows = ('<table:table-row table:number-rows-repeated="5000"><table:table-cell table:content-validation-name="v"/></table:table-row>'
            '<table:table-row><table:table-cell table:content-validation-name="nobody"/></table:table-row>')
    wb = ods_rule(tmp_path, odf("of:cell-content-is-in-list([.A1])", "S.A1", more, 'table:display-list="sort-ascending"'), rows)
    v = wb.sheets[0].validations[0]
    assert v.ranges == ((0, 0, 4999, 0),) and v.allow_blank and v.dropdown
    assert (v.show_input, v.prompt_title, v.prompt) == (True, "H", "a\nb")
    assert (v.show_error, v.error_style, v.error_title, v.error) == (True, "information", "E", "c")
    assert len(wb.sheets[0].validations) == 1 and wb.lost[validation.SORTED] == 1


def test_commas_in_a_list_item_are_named(tmp_path):
    wb = ods_rule(tmp_path, odf("of:cell-content-is-in-list(&quot;a,b&quot;)"))
    assert wb.lost[validation.COMMA] == 1


def test_xlsb_names_each_rule_it_does_not_read(tmp_path):
    import openpyxl
    from xlsbmake import record
    from xlsbmake import write as write_xlsb

    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    write_xlsb(wb, tmp_path / "plain.xlsb")
    assert "Data validation left out" not in officeport.sheet.read(tmp_path / "plain.xlsb").lost
    end = record(130)
    with zipfile.ZipFile(tmp_path / "plain.xlsb") as z, zipfile.ZipFile(tmp_path / "v.xlsb", "w") as out:
        for name in z.namelist():
            data = z.read(name)
            if name.startswith("xl/worksheets/") and data.endswith(end):
                data = data[:-len(end)] + record(64, bytes(16)) * 2 + end
            out.writestr(name, data)
    assert officeport.sheet.read(tmp_path / "v.xlsb").lost["Data validation left out"] == 2
