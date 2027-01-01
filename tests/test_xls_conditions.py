"""The formulas of conditional formatting in .xls workbooks: every function, names and cells counted from the range's corner"""

from __future__ import annotations

import struct

import pytest
from test_xls_formulas import formula, func, lbl, make, name, num, ref, ref3d, text, var
from xlsmake import rec

from officeport.sheet import read, write


def condition(*rules, ranges=((7, 2481, 25, 26),)) -> list:
    """CondFmt with a CF for each (kind, operator, first formula, second)."""
    bound = (min(r[0] for r in ranges), max(r[1] for r in ranges), min(r[2] for r in ranges), max(r[3] for r in ranges))
    out = [rec(0x01B0, struct.pack("<HH4HH", len(rules), 2, *bound, len(ranges)) + b"".join(struct.pack("<4H", *r) for r in ranges))]
    flags = (0x3FFFFF | 1 << 29) & ~(7 << 16)
    look = struct.pack("<IHHH", flags, 0, 1 << 10, 10 | 10 << 7)
    for ct, cp, first, second in rules:
        out.append(rec(0x01B1, struct.pack("<BBHH", ct, cp, len(first), len(second)) + look + first + second))
    return out


def made(tmp_path, records, names=(), extra_sheet=False):
    sheets = [("Data", [formula(0, 0, num(1)), *records])] + [("Later on", [formula(0, 0, num(1))])] * extra_sheet
    return make(tmp_path, sheets, names, xti=((0, 0, 0), (0, 1, 1)))


def said(wb) -> list:
    return [r.formulas for _ranges, rules in wb.sheets[0].conditions for r in rules]


HERE = ref(0, 0, token=0x4C)  # the cell itself


def test_a_function_and_the_two_ends_beside_it(tmp_path):
    rules = condition((2, 0, HERE + text("") + b"\x0b" + num(1) + num(0) + var(3, 1), b""),
                      (1, 1, struct.pack("<Bd", 0x1F, 5e-7) + b"\x13", struct.pack("<Bd", 0x1F, 5e-7)))
    wb = made(tmp_path, rules)
    assert said(wb)[0] == ('IF(Z8="",1,0)',)
    assert [float(f) for f in said(wb)[1]] == [-5e-7, 5e-7]
    assert [r.type for r in wb.sheets[0].conditions[0][1]] == ["expression", "cellIs"]


@pytest.mark.parametrize(("tokens", "meant"), [
    (ref(-1, 0, token=0x4C) + HERE + b"\x0b", "Z7=Z8"),
    (ref(3, 2, True, True, token=0x44) + num(2) + b"\x05" + HERE + b"\x0d", "$C$4*2>Z8"),
    (HERE + num(2) + func(39) + num(0) + b"\x0b", "MOD(Z8,2)=0"),
    (struct.pack("<BHHHH", 0x2D, 0, 2, 0xC000, 0xC001) + var(1, 4) + num(9) + b"\x0d", "SUM(Z8:AA10)>9"),
])
def test_formulas_count_from_the_first_cell_of_the_range(tmp_path, tokens, meant):
    assert said(made(tmp_path, condition((2, 0, tokens, b"")))) == [(meant,)]


def test_the_corner_of_several_ranges(tmp_path):
    rules = condition((2, 0, HERE + num(1) + b"\x0b", b""), ranges=((9, 12, 4, 5), (2, 3, 6, 7)))
    assert said(made(tmp_path, rules)) == [("E3=1",)]


def test_a_defined_name_on_a_later_sheet(tmp_path):
    names = (lbl("Limit", ref3d(1, 0, 0)),)
    wb = made(tmp_path, condition((2, 0, HERE + name(1) + b"\x0d", b"")), names, extra_sheet=True)
    assert said(wb) == [("Z8>Limit",)]
    assert [n.name for n in wb.names] == ["Limit"]


def test_a_name_that_is_not_there_leaves_its_rule_out(tmp_path):
    wb = made(tmp_path, condition((2, 0, HERE + name(9) + b"\x0d", b""), (2, 0, HERE + num(1) + b"\x0b", b"")))
    assert said(wb)[1] == ("Z8=1",)
    write(wb, tmp_path / "o.xlsx")
    assert said(read(tmp_path / "o.xlsx")) == [("Z8=1",)]


@pytest.mark.parametrize("kind", ["xlsx", "ods"])
def test_they_are_written(tmp_path, kind):
    wb = made(tmp_path, condition((2, 0, HERE + text("") + b"\x0b" + num(1) + num(0) + var(3, 1), b"")))
    write(wb, tmp_path / f"o.{kind}")
    assert said(read(tmp_path / f"o.{kind}")) == [('IF(Z8="",1,0)',)]


def test_a_name_of_the_sheets_own_is_said_without_the_sheet(tmp_path):
    names = (lbl("Own", ref3d(0, 0, 0), itab=1), lbl("Other", ref3d(1, 0, 0), itab=2))
    rules = condition((2, 0, HERE + name(1) + b"\x0d", b""), (2, 0, HERE + name(2) + b"\x0d", b""))
    assert said(made(tmp_path, rules, names, extra_sheet=True)) == [("Z8>Own",), ("Z8>'Later on'!Other",)]


def test_a_threshold_that_is_a_formula(tmp_path):
    from test_sheet_icons import cf12, gradient, new_style, rgb

    top = num(4) + num(2) + b"\x05"
    points = [struct.pack("<BHd", 1, 0, 0.0), struct.pack("<BH", 1, len(top)) + top]
    path = new_style(tmp_path, cf12(3, gradient(points, [rgb("FFFFFF"), rgb("FF0000")])))
    assert read(path).sheets[0].conditions[0][1][0].cfvo == (("num", "0"), ("num", "4*2"))
