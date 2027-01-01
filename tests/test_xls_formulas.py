"""The formulas of .xls workbooks: each token of [MS-XLS] 2.5.198 said as Excel's text, and what can't be said rightly left as
its value and counted."""

from __future__ import annotations

import random
import struct

import pytest
from xlsmake import XlsMake, rec, ustr

import officeport
from officeport.errors import OfficeportError
from officeport.sheet import ptg, read, xls

KEPT = "Formulas kept as their values"
NAMES = "Defined names that can't be read left out"


def ref(row, col, row_abs=False, col_abs=False, token=0x44):
    return struct.pack("<BHH", token, row & 0xFFFF, (col & 0x3FFF if col >= 0 else col & 0xFF) | (0 if col_abs else 0x4000)
                       | (0 if row_abs else 0x8000))


def area(r1, r2, c1, c2, absolute=False, token=0x25):
    flags = 0 if absolute else 0xC000
    return struct.pack("<BHHHH", token, r1 & 0xFFFF, r2 & 0xFFFF, c1 & 0x3FFF | flags, c2 & 0x3FFF | flags)


def ref3d(ixti, row, col, token=0x3A):
    return struct.pack("<BHHH", token, ixti, row, col)


def num(n):
    return struct.pack("<BH", 0x1E, n)


def text(s):
    return b"\x17" + ustr(s, short=True)


def func(n):
    return struct.pack("<BH", 0x41, n)


def var(count, n):
    return struct.pack("<BBH", 0x42, count, n)


def name(n):
    return struct.pack("<BI", 0x43, n)


def namex(ixti, n):
    return struct.pack("<BHHH", 0x39, ixti, n, 0)


def formula(row, col, rgce, value=1.0, extra=b""):
    body = struct.pack("<HHHd", row, col, 15, value) + bytes(6) + struct.pack("<H", len(rgce)) + rgce + extra
    return rec(0x0006, body)


def shared(r1, r2, c1, c2, rgce):
    return rec(0x04BC, struct.pack("<HHBBBBH", r1, r2, c1, c2, 0, 0, len(rgce)) + rgce)


def array(r1, r2, c1, c2, rgce, extra=b""):
    return rec(0x0221, struct.pack("<HHBBHIH", r1, r2, c1, c2, 0, 0, len(rgce)) + rgce + extra)


def exp(row, col):
    return struct.pack("<BHH", 0x01, row, col)


def lbl(said, rgce, itab=0, flags=0, extra=b""):
    return struct.pack("<HBBHHH", flags, 0, len(said), len(rgce), 0, itab) + bytes(4) + b"\0" + said.encode("latin-1") \
        + rgce + extra


SELF_BOOK = rec(0x01AE, struct.pack("<HH", 3, 0x0401))


def externals(*xti, books=(SELF_BOOK,)):
    return b"".join(books) + rec(0x0017, struct.pack("<H", len(xti)) + b"".join(struct.pack("<HHH", *x) for x in xti))


def make(tmp_path, sheets, names=(), xti=((0, 0, 0),), books=(SELF_BOOK,)):
    m = XlsMake()
    m.extern = False
    m.more = [externals(*xti, books=books)]
    m.names = list(names)
    for title, records in sheets:
        m.sheet(title, records)
    m.write(tmp_path / "f.xls")
    return read(tmp_path / "f.xls")


def one(tmp_path, rgce, extra=b"", **kw):
    """The formula of one cell C3, or None when it was kept as its value."""
    wb = make(tmp_path, [("Data", [formula(2, 2, rgce, 7.0, extra)])], **kw)
    cell = wb.sheets[0].cell(2, 2)
    assert cell.value == 7.0 and cell.kind == "n"
    assert (cell.formula is None) == bool(kept(wb))
    return cell.formula


def kept(wb) -> int:
    return sum(n for k, n in wb.lost.items() if k.startswith(KEPT))


@pytest.mark.parametrize("rgce, said", [
    (num(1) + num(2) + num(3) + b"\x05\x03", "1+2*3"),
    (num(1) + num(2) + b"\x03\x15" + num(3) + b"\x05", "(1+2)*3"),
    (num(1) + num(2) + b"\x03" + num(3) + b"\x05", "(1+2)*3"),  # no PtgParen: the order still holds
    (num(2) + num(3) + num(4) + b"\x04\x04", "2-(3-4)"),
    (num(2) + num(3) + b"\x04" + num(4) + b"\x04", "2-3-4"),
    (num(2) + b"\x13" + num(2) + b"\x07", "-2^2"),
    (num(2) + num(2) + b"\x07\x13", "-(2^2)"),
    (num(5) + b"\x14", "5%"),
    (num(5) + b"\x12", "+5"),
    (num(1) + num(2) + b"\x08" + num(3) + b"\x0b", "1&2=3"),
    (b"".join(num(k) for k in (1, 2)) + b"\x09", "1<2"),
    (num(1) + num(2) + b"\x0a", "1<=2"),
    (num(1) + num(2) + b"\x0c", "1>=2"),
    (num(1) + num(2) + b"\x0d", "1>2"),
    (num(1) + num(2) + b"\x0e", "1<>2"),
    (num(1) + num(2) + b"\x06", "1/2"),
    (b"\x1f" + struct.pack("<d", 1.5), "1.5"),
    (b"\x1f" + struct.pack("<d", 1e20), "1E+20"),
    (b"\x1f" + struct.pack("<d", -3.0) + num(2) + b"\x07", "-3^2"),
    (b"\x1d\x01", "TRUE"),
    (b"\x1d\x00", "FALSE"),
    (b"\x1c\x07", "#DIV/0!"),
    (b"\x1c\x2a", "#N/A"),
    (text('say "hi"'), '"say ""hi"""'),
    (text("☃"), '"☃"'),
    (text("") , '""'),
])
def test_operators_and_constants(tmp_path, rgce, said):
    assert one(tmp_path, rgce) == said


@pytest.mark.parametrize("rgce, said", [
    (ref(0, 0), "A1"),
    (ref(0, 0, True, True), "$A$1"),
    (ref(4, 1, row_abs=True), "B$5"),
    (ref(4, 1, col_abs=True), "$B5"),
    (ref(65535, 255), "IV65536"),
    (area(0, 2, 0, 1), "A1:B3"),
    (area(0, 2, 0, 1, absolute=True), "$A$1:$B$3"),
    (area(0, 0xFFFF, 0, 1, absolute=True), "$A:$B"),
    (area(1, 2, 0, 0xFF, absolute=True), "$2:$3"),
    (b"\x2a\0\0\0\0", "#REF!"),
    (b"\x2b" + bytes(8), "#REF!"),
])
def test_references(tmp_path, rgce, said):
    assert one(tmp_path, rgce) == said


@pytest.mark.parametrize("rgce, said", [
    (ref(0, 0) + ref(1, 0) + b"\x11", "A1:A2"),
    (area(0, 1, 0, 1) + area(1, 2, 1, 2) + b"\x0f", "A1:B2 B2:C3"),
    (b"\x29\x0b\x00" + ref(0, 0) + ref(0, 2) + b"\x10\x15" + func(75), "AREAS((A1,C1))"),
    (ref(0, 0) + ref(0, 2) + b"\x10" + var(1, 4), "SUM((A1,C1))"),  # a union as one argument keeps its parentheses
    (ref(0, 0) + ref(0, 2) + var(2, 4), "SUM(A1,C1)"),
    (area(0, 4, 0, 0) + b"\x19\x10\0\0", "SUM(A1:A5)"),
    (ref(0, 0) + b"\x19\x02\x07\0" + num(1) + b"\x19\x08\x03\0" + b"\x16" + var(3, 1), "IF(A1,1,)"),
    (ref(0, 0) + b"\x19\x04\x02\0" + bytes(6) + num(1) + num(2) + var(3, 100), "CHOOSE(A1,1,2)"),
    (b"\x19\x40\x00\x02" + num(1) + b"\x19\x01\0\0", "1"),  # spaces and a volatile mark add nothing
    (ref(0, 0) + ref(0, 1) + func(117), "EXACT(A1,B1)"),
    (text("x") + func(211), 'LENB("x")'),
    (num(1) + text("m") + text("ft") + var(3, 468), 'CONVERT(1,"m","ft")'),
    (func(19), "PI()"),
    (num(1) + text("m") + text("ft") + func(468), 'CONVERT(1,"m","ft")'),
    (num(1) + var(1, 0x8000 | 4), None),
    (ref(0, 0) + var(1, 8), "ROW(A1)"),
])
def test_functions_and_areas(tmp_path, rgce, said):
    assert one(tmp_path, rgce) == said


def test_array_constants_with_every_type_after_a_memory_area(tmp_path):
    constants = bytes([2]) + struct.pack("<H", 1)  # 3 columns, 2 rows
    constants += b"\x01" + struct.pack("<d", 1.5) + b"\x02" + struct.pack("<HB", 2, 0) + b'a"' + b"\x04\x01" + bytes(7)
    constants += b"\x10\x2a" + bytes(7) + b"\x04\x00" + bytes(7) + b"\x01" + struct.pack("<d", -2)
    rects = struct.pack("<H", 2) + bytes(16)  # the areas of the PtgMemArea come first
    rgce = b"\x26" + bytes(4) + b"\x0b\x00" + ref(0, 0) + ref(1, 0) + b"\x11" + b"\x60" + bytes(7) + b"\x42\x02\x04\x00"
    assert one(tmp_path, rgce, rects + constants) == 'SUM(A1:A2,{1.5,"a""",TRUE;#N/A,FALSE,-2})'


def test_other_sheets_spans_quoted_names_and_deleted_ones(tmp_path):
    sheets = [("Data", [formula(0, 0, ref3d(0, 1, 0xC001)), formula(0, 1, ref3d(1, 1, 0xC001)),
                        formula(0, 2, ref3d(2, 1, 1)), formula(0, 3, ref3d(3, 1, 0xC001)),
                        formula(0, 4, ref3d(3, 1, 0xC001, token=0x3C)[:3] + bytes(4)),
                        formula(0, 5, struct.pack("<BHHHHH", 0x3B, 1, 0, 2, 0xC000, 0xC000))]),
              ("Other one", []), ("it's", [])]
    wb = make(tmp_path, sheets, xti=((0, 1, 1), (0, 2, 2), (0, 0, 2), (0, 0xFFFF, 0xFFFF)))
    said = [wb.sheets[0].cell(0, c).formula for c in range(6)]
    assert said == ["'Other one'!B2", "'it''s'!B2", "'Data:it''s'!$B$2", "#REF!", "#REF!", "'it''s'!A1:A3"]
    assert not kept(wb)


def test_another_workbooks_reference_keeps_the_value_and_is_counted(tmp_path):
    other = rec(0x01AE, struct.pack("<HHB", 1, 1, 0) + b"x")
    wb = make(tmp_path, [("Data", [formula(0, 0, ref3d(0, 0, 0), 3.5), formula(0, 1, ref(0, 0))])],
              xti=((0, 0, 0),), books=(other,))
    assert wb.sheets[0].cell(0, 0).value == 3.5 and wb.sheets[0].cell(0, 0).formula is None
    assert wb.sheets[0].cell(0, 1).formula == "A1"
    assert kept(wb) == 1


def test_defined_names_scopes_and_texts(tmp_path):
    cells = lambda *tokens: [formula(5, k, t) for k, t in enumerate(tokens)]
    names = [lbl("rate", b"\x1f" + struct.pack("<d", 0.05)),
             lbl("mine", ref3d(0, 1, 1), itab=1),
             lbl("mine", ref3d(1, 1, 1), itab=2),
             lbl("Both", ref3d(0, 0, 0) + ref3d(0, 0, 1) + b"\x10"),
             lbl("Total", struct.pack("<BHHHHH", 0x3B, 0, 0, 9, 0, 0)),
             lbl("loop", name(6)),
             lbl("broken", b"\x02" + bytes(4))]
    sheets = [("Data", cells(name(1), name(2), name(3), name(6), name(7), name(99))), ("Two", cells(name(2)))]
    wb = make(tmp_path, sheets, names, xti=((0, 0, 0), (0, 1, 1)))
    data, two = wb.sheets
    assert [data.cell(5, k).formula for k in range(3)] == ["rate", "mine", "Two!mine"]
    assert [data.cell(5, k).formula for k in range(3, 6)] == [None, None, None]
    assert two.cell(5, 0).formula == "Data!mine"
    assert kept(wb) == 3 and wb.lost[NAMES] == 2
    assert [(n.name, n.formula, n.sheet) for n in wb.names] == [
        ("rate", "0.05", None), ("mine", "Data!$B$2", 0), ("mine", "Two!$B$2", 1), ("Both", "Data!$A$1,Data!$B$1", None),
        ("Total", "Data!$A$1:$A$10", None)]  # a name of the whole workbook stays one


def test_a_name_of_the_workbook_hidden_by_the_sheets_own_is_not_said(tmp_path):
    names = [lbl("x", num(1)), lbl("x", num(2), itab=1)]
    wb = make(tmp_path, [("Data", [formula(0, 0, name(1)), formula(0, 1, name(2))]), ("Two", [formula(0, 0, name(1))])], names)
    assert [c.formula for c in (wb.sheets[0].cell(0, 0), wb.sheets[0].cell(0, 1), wb.sheets[1].cell(0, 0))] == [None, "x", "x"]


def test_newer_functions_add_ins_and_unknown_ones(tmp_path):
    addin = rec(0x01AE, struct.pack("<HH", 1, 0x3A01)) + b"".join(
        rec(0x0023, struct.pack("<HHH", 0, 0, 0) + ustr(n, short=True)) for n in ("ISEVEN", "MyOwn"))
    names = [lbl("_xlfn.IFERROR", b"\x1c\x1d", flags=0x0F), lbl("_xlfn.STDEV.S", b"\x1c\x1d", flags=0x0F),
             lbl("Macro", num(1), flags=0x0E), lbl("plain", num(1))]
    rgces = [name(1) + num(1) + num(2) + var(3, 0xFF), name(2) + num(1) + var(2, 0xFF), namex(1, 1) + num(4) + var(2, 0xFF),
             namex(1, 2) + num(4) + var(2, 0xFF), name(3) + var(1, 0xFF), namex(0, 1) + var(1, 0xFF),
             namex(2, 1) + var(1, 0xFF), name(4) + num(1) + var(2, 0xFF), namex(1, 2)]
    other = rec(0x01AE, struct.pack("<HHB", 1, 1, 0) + b"x")
    wb = make(tmp_path, [("Data", [formula(0, k, t) for k, t in enumerate(rgces)])], names,
              xti=((0, 0xFFFE, 0xFFFE), (1, 0xFFFE, 0xFFFE), (2, 0xFFFE, 0xFFFE)), books=(SELF_BOOK, addin, other))
    said = [wb.sheets[0].cell(0, k).formula for k in range(9)]
    assert said == ["IFERROR(1,2)", "_xlfn.STDEV.S(1)", "ISEVEN(4)", None, None, "IFERROR()", None, None, None]
    assert kept(wb) == 5 and [n.name for n in wb.names] == ["plain"] and NAMES not in wb.lost


def test_shared_formulas_move_and_wrap_at_the_formats_limits(tmp_path):
    # offsets: one row up (wraps to 65536 on row 1), one column left (wraps to IV in column A); an absolute row
    tokens = ref(-1, -1, token=0x4C) + ref(4, 1, row_abs=True, col_abs=True, token=0x4C) + b"\x03" \
        + struct.pack("<BHHHH", 0x2D, 0, 1, 0xC000, 0xC001) + var(1, 4) + b"\x03"
    wb = make(tmp_path, [("Data", [formula(0, 0, exp(0, 0), 1.0), shared(0, 1, 0, 1, tokens), formula(0, 1, exp(0, 0), 2.0),
                                   formula(1, 1, exp(0, 0), 3.0), formula(9, 9, exp(0, 0), 4.0)])])
    s = wb.sheets[0]
    assert s.cell(0, 0).formula == "IV65536+$B$5+SUM(A1:B2)"
    assert s.cell(0, 1).formula == "A65536+$B$5+SUM(B1:C2)"
    assert s.cell(1, 1).formula == "A1+$B$5+SUM(B2:C3)"
    assert s.cell(9, 9).formula is None and s.cell(9, 9).value == 4.0 and kept(wb) == 1


def test_other_sheets_in_a_shared_formula_are_offsets_and_elsewhere_are_not(tmp_path):
    tokens = struct.pack("<BHHH", 0x5A, 0, 1, 0xC001)
    wb = make(tmp_path, [("Data", [formula(3, 3, exp(3, 3)), shared(3, 3, 3, 3, tokens), formula(5, 5, tokens)])])
    assert wb.sheets[0].cell(3, 3).formula == "Data!E5"
    assert wb.sheets[0].cell(5, 5).formula == "Data!B2"


def test_an_array_formula_stands_on_its_top_left_cell_alone(tmp_path):
    tokens = area(0, 1, 0, 0) + area(0, 1, 1, 1) + b"\x05"
    wb = make(tmp_path, [("Data", [formula(0, 3, exp(0, 3), 2.0), array(0, 1, 3, 3, tokens), formula(1, 3, exp(0, 3), 8.0)])])
    s = wb.sheets[0]
    assert (s.cell(0, 3).formula, s.cell(0, 3).array) == ("A1:A2*B1:B2", "D1:D2")
    assert (s.cell(1, 3).formula, s.cell(1, 3).array, s.cell(1, 3).value) == (None, None, 8.0)
    assert not kept(wb)


def test_a_data_table_keeps_its_values_and_is_named_once(tmp_path):
    table = rec(0x0236, bytes(16))
    wb = make(tmp_path, [("Data", [formula(0, 0, b"\x02\0\0\0\0", 5.0), table, formula(1, 0, b"\x02\0\0\0\0", 6.0)])])
    assert wb.lost["What-if data tables kept as their values"] == 1 and not kept(wb)
    assert [wb.sheets[0].cell(r, 0).value for r in (0, 1)] == [5.0, 6.0]


def test_a_formula_longer_than_its_record_goes_on_in_a_continue(tmp_path):
    rgce = num(1) + num(2) + b"\x03"
    body = formula(0, 0, rgce)[4:]
    cut = len(body) - 3
    wb = make(tmp_path, [("Data", [rec(0x0006, body[:cut]), rec(0x003C, body[cut:])])])
    assert wb.sheets[0].cell(0, 0).formula == "1+2"


def test_the_cached_result_of_every_kind_stays_and_the_formula_is_kept(tmp_path):
    def cached(row, kind, v):
        value = bytes([kind, 0, v, 0, 0, 0, 0xFF, 0xFF])
        rgce = num(row)
        return rec(0x0006, struct.pack("<HHH", row, 0, 15) + value + bytes(6) + struct.pack("<H", len(rgce)) + rgce)
    wb = make(tmp_path, [("Data", [cached(0, 0, 0), rec(0x0207, ustr("words")), cached(1, 1, 1), cached(2, 2, 0x07),
                                   cached(3, 3, 0)])])
    got = [(c.value, c.kind, c.formula) for c in (wb.sheets[0].cell(r, 0) for r in range(4))]
    assert got == [("words", "s", "0"), (True, "b", "1"), ("#DIV/0!", "e", "2"), ("", "s", "3")]


@pytest.mark.parametrize("rgce", [
    b"", b"\x03", num(1) + num(2), b"\x1e\x01", b"\x18\x01" + bytes(4), b"\x80", b"\x00", func(4000), var(9, 4),
    var(0, 0xFF), var(1, 0x8000 | 4), ref(0, 300), b"\x17\x05\x00ab", b"\x60" + bytes(7), num(1) + b"\x15" * 5000,
    text("x" * 255) + (text("x" * 255) + b"\x08") * 40,  # longer than a formula may be
    num(1) * 5000,  # deeper than one may be
], ids=[str(k) for k in range(17)])
def test_what_cant_be_said_keeps_the_value(tmp_path, rgce):
    assert one(tmp_path, rgce) is None


def test_a_formula_of_the_longest_length_is_still_read(tmp_path):
    assert len(one(tmp_path, text("x" * 250) + (text("x" * 250) + b"\x08") * 20)) == 21 * 252 + 20


def test_damaged_formulas_never_raise(tmp_path):
    pick = random.Random(7)
    records = [formula(k, 0, bytes(pick.choice((pick.randrange(256), 0x1E, 0x24, 0x44, 0x3A, 0x41, 0x42, 0x03, 0x19, 0x01))
                                   for _ in range(pick.randrange(1, 40))), extra=bytes(pick.randrange(256) for _ in range(9)))
               for k in range(1500)]
    records += [shared(0, 9, 0, 0, b"\x01\x00"), array(0, 9, 0, 0, b"\xff"), rec(0x04BC, b"\x00"), rec(0x0221, b"\0" * 13),
                rec(0x0006, struct.pack("<HHHd", 2000, 0, 15, 1.0) + bytes(6) + struct.pack("<H", 900) + b"\x1e")]
    names = [lbl("n", bytes(pick.randrange(256) for _ in range(12)), itab=pick.randrange(3)) for _ in range(50)]
    try:
        wb = make(tmp_path, [("Data", records)], names)
    except OfficeportError:
        pytest.fail("a damaged formula refused the whole workbook")
    assert wb.sheets[0].cell(2000, 0).value == 1.0 and wb.sheets[0].cell(2000, 0).formula is None


def test_many_cells_sharing_one_long_formula_stop_at_a_limit(tmp_path, monkeypatch):
    monkeypatch.setattr(xls, "MAX_TOKENS", 20)
    tokens = num(1) + num(2) + b"\x03"
    wb = make(tmp_path, [("Data", [formula(0, 0, exp(0, 0)), shared(0, 9, 0, 0, tokens)]
                          + [formula(r, 0, exp(0, 0)) for r in range(1, 10)])])
    said = [wb.sheets[0].cell(r, 0).formula for r in range(10)]
    assert said[:3] == ["1+2"] * 3 and said[-1] is None and kept(wb) == said.count(None)


def test_written_as_xlsx_and_ods_the_formulas_work(tmp_path):
    names = [lbl("rate", b"\x1f" + struct.pack("<d", 0.5))]
    m = XlsMake()
    m.names = names
    m.extern = False
    m.more = [externals((0, 0, 0))]
    m.sheet("Data", [formula(0, 0, num(2)), formula(0, 1, ref(0, 0) + name(1) + b"\x05", 1.0)])
    m.write(tmp_path / "f.xls")
    for kind in ("xlsx", "ods"):
        report = officeport.write_workbook(tmp_path / "f.xls", tmp_path / f"o.{kind}")
        assert not [k for k in report["not_written"] if k.startswith(KEPT)]
        wb = read(tmp_path / f"o.{kind}")
        assert wb.sheets[0].cell(0, 1).formula == "A1*rate" and wb.sheets[0].cell(0, 1).value == 1.0
        assert [(n.name, n.formula) for n in wb.names] == [("rate", "0.5")]


def test_the_binary_2007_layout_uses_the_same_decoder():
    class Refs:
        def callable(self, _name):
            return True

    ref12 = lambda r, c: struct.pack("<BIH", 0x4C, r & 0xFFFFFFFF, c & 0x3FFF | 0xC000)
    assert ptg.decode(ref12(-1, -1) + ref12(0, 1) + struct.pack("<BH", 0x41, 117), b"", ptg.BIFF12, Refs(), 0, 0) \
        == "EXACT(XFD1048576,B1)"
    constants = struct.pack("<II", 1, 2) + b"\x00" + struct.pack("<d", 2) + b"\x02\x01"
    assert ptg.decode(b"\x20" + bytes(14), constants, ptg.BIFF12, Refs()) == "{2,TRUE}"
    wide = struct.pack("<BIIHH", 0x25, 0, 1048575, 0, 1)
    assert ptg.decode(wide, b"", ptg.BIFF12, Refs()) == "$A:$B"
