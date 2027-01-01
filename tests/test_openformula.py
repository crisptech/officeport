"""Formulas between Excel's grammar and OpenFormula, both ways, and what an .ods says beside them: the cells of an array
formula and the names of one sheet. The function names are those LibreOffice gives the same functions."""

from __future__ import annotations

import re
import zipfile

import pytest

from officeport import sheet
from officeport.sheet import formula as fx
from officeport.sheet import ftab
from officeport.sheet.model import Cell, Name, Sheet, Workbook

BOTH_WAYS = {
    # a comma between arguments, and one that joins areas
    "SUM((A1,B2),4)": "SUM(([.A1]~[.B2]);4)",
    "IF(A1>0,(B1+1)*2,C1)": "IF([.A1]>0;([.B1]+1)*2;[.C1])",
    "SUM({1,2;3,4},A1)": "SUM({1;2|3;4};[.A1])",
    "{1,2;3,4}*2": "{1;2|3;4}*2",
    # a space between areas is what they share, elsewhere nothing
    "SUM(A1:C3 B2:D4)": "SUM([.A1:.C3]![.B2:.D4])",
    "rate (A1:A9)": "rate!([.A1:.A9])",
    "A1 + B1": "[.A1] + [.B1]",
    "IF(A1, B1 , C1)": "IF([.A1]; [.B1] ; [.C1])",
    # other sheets, the cells of the sheets between, names of one sheet
    "Data!A1:B2": "[$Data.A1:.B2]",
    "SUM(Data:Third!A1)": "SUM([$Data.A1:$Third.A1])",
    "SUM('My s:Third'!A1:B2)": "SUM([$'My s'.A1:$Third.B2])",
    "Data!rate*2": "'Data'.rate*2",
    "'It''s'!rate+1": "'It''s'.rate+1",
    "SUM(A1:Data!B2)": "SUM([.A1]:[$Data.B2])",
    # what stands in quotes is not a sheet's name or a reference
    '"it\'s $5.00, [.A1] #REF!"&A1': '"it\'s $5.00, [.A1] #REF!"&[.A1]',
    "#REF!+1": "#REF!+1",
    "Table1[Col]": "Table1[Col]",
    # functions
    "FDIST(A1,2,3)": "LEGACY.FDIST([.A1];2;3)",
    "_xlfn.F.DIST(A1,2,3,TRUE)": "FDIST([.A1];2;3;TRUE())",
    "CEILING(A1,2)": "COM.MICROSOFT.CEILING([.A1];2)",
    "_xlfn.STDEV.S(A1:A3)": "COM.MICROSOFT.STDEV.S([.A1:.A3])",
    "_xlfn._xlws.SORT(A1:A3)": "COM.MICROSOFT.SORT([.A1:.A3])",
    "_xlfn.XOR(A1,A2)": "XOR([.A1];[.A2])",
    "_xlfn.FORMULATEXT(A1)": "FORMULA([.A1])",
    "_xlfn.SKEW.P(A1:A3)": "SKEWP([.A1:.A3])",
    "NETWORKDAYS.INTL(A1,A2)": "COM.MICROSOFT.NETWORKDAYS.INTL([.A1];[.A2])",
    "STDEV(A1:A3)": "STDEV([.A1:.A3])",
    "myfunc(1,2)": "myfunc(1;2)",
}


@pytest.mark.parametrize("excel", BOTH_WAYS)
def test_a_formula_goes_there_and_back(excel):
    assert fx.to_odf(excel) == "of:=" + BOTH_WAYS[excel]
    assert fx.from_odf("of:=" + BOTH_WAYS[excel]) == excel


def test_every_function_comes_back_as_it_was():
    for name in [*ftab.BY_NAME, *ftab.FUTURE]:
        there = fx.to_odf(name + "(A1)")
        assert "_xl" not in there, name
        # three that are newer are written without the prefix
        want = name.removeprefix("_xlfn.") if name.endswith((".INTL", ".ISO.CEILING")) else name
        assert fx.from_odf(there) == want + "(A1)"


def test_opendocuments_own_rounding_functions_are_the_newer_ones_of_excel():
    # CEILING there takes a negative number as CEILING.MATH does, not as Excel's CEILING
    assert fx.from_odf("of:=CEILING([.A1];2)") == "_xlfn.CEILING.MATH(A1,2)"
    assert fx.from_odf("of:=FLOOR([.A1];2)") == "_xlfn.FLOOR.MATH(A1,2)"


def written(wb: Workbook, tmp_path) -> str:
    sheet.write(wb, tmp_path / "o.ods")
    with zipfile.ZipFile(tmp_path / "o.ods") as z:
        return z.read("content.xml").decode()


def test_an_array_formula_says_which_cells_it_fills(tmp_path):
    s = Sheet("Data")
    for r in range(3):
        s.set(r, 0, Cell(r + 1, "n"))
        s.set(r, 1, Cell(2 * (r + 1), "n"))
    s.cell(0, 1).formula, s.cell(0, 1).array = "A1:A3*2", "B1:B3"
    s.set(4, 0, Cell(28, "n", formula="SUM(A1:A3*B1:B3)", array="A5"))
    s.set(5, 0, Cell(6, "n", formula="SUM(A1:A3)"))
    x = written(Workbook([s]), tmp_path)
    cells = [m for m in re.findall(r"<table:table-cell[^>]*>", x) if "table:formula" in m]
    said = [re.findall(r'number-matrix-(?:columns|rows)-spanned="(\d+)"', m) for m in cells]
    assert said == [["1", "3"], ["1", "1"], []]
    back = sheet.read(tmp_path / "o.ods").sheets[0]
    assert (back.cell(0, 1).array, back.cell(4, 0).array, back.cell(5, 0).array) == ("B1:B3", "A5", None)


def test_a_name_of_one_sheet_stays_with_it(tmp_path):
    wb = Workbook([Sheet("Data"), Sheet("Other")])
    wb.names = [Name("rate", "0.05"), Name("rate", "Other!$A$1", 1), Name("whole", "Data!$A$1:$A$3")]
    x = written(wb, tmp_path)
    data, other = re.findall(r"<table:table .*?</table:table>", x, re.DOTALL)
    assert "named-" not in data
    assert re.findall(r'<table:named-\w+ table:name="(\w+)"', other) == ["rate"]
    rest = x[x.index(other) + len(other):]
    assert re.findall(r'<table:named-\w+ table:name="(\w+)"', rest) == ["rate", "whole"]
    back = sheet.read(tmp_path / "o.ods").names
    assert {(n.name, n.formula, n.sheet) for n in back} == {("rate", "0.05", None), ("rate", "Other!$A$1", 1), ("whole", "Data!$A$1:$A$3", None)}


def test_an_array_formula_of_several_columns_and_one_in_a_repeated_row(tmp_path):
    s = Sheet("Data")
    s.set(1, 2, Cell(1, "n", formula="TRANSPOSE(A1:A3)", array="C2:E2"))
    s.set(3, 0, Cell(9, "n", formula="SUM(A1:A3*2)", array="A4"))
    x = written(Workbook([s]), tmp_path)
    assert 'number-matrix-columns-spanned="3" table:number-matrix-rows-spanned="1"' in x
    assert sheet.read(tmp_path / "o.ods").sheets[0].cell(1, 2).array == "C2:E2"
    row = x.rindex("<table:table-row", 0, x.rindex("table:number-matrix-columns-spanned"))  # said of two rows at once
    x = x[:row] + '<table:table-row table:number-rows-repeated="2"' + x[row + 16:]
    with zipfile.ZipFile(tmp_path / "o.ods") as z, zipfile.ZipFile(tmp_path / "r.ods", "w") as out:
        for n in z.namelist():
            out.writestr(n, x if n == "content.xml" else z.read(n))
    back = sheet.read(tmp_path / "r.ods").sheets[0]
    assert [(back.cell(r, 0).formula, back.cell(r, 0).array) for r in (3, 4)] == [("SUM(A1:A3*2)", None)] * 2
