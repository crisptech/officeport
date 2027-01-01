"""Icon sets of conditional formatting on spreadsheet pages (which icon a value gets, how each file kind says it, where
the icon stands) and the newer rules of .xls workbooks and OpenDocument style maps."""

from __future__ import annotations

import struct
import zipfile

import pytest
from test_xls_formulas import func, ref, text, var
from xlsmake import XlsMake, label, number, rec

import officeport
from officeport.sheet import icons, pages, read, write
from officeport.sheet.conditional import Conditions, icon_step

openpyxl = pytest.importorskip("openpyxl")
from openpyxl.formatting.rule import IconSetRule
from openpyxl.styles import Alignment

X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
CF = "Conditional formatting left out"


def book(tmp_path, values, *rules, extra=b"", more=None, ranges=None):
    """A workbook with `values` down column A, rules over them and, for the Excel 2010 ones, raw XML at the sheet's end."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for r, v in enumerate(values, 1):
        if v is not None:
            ws.cell(r, 1, v)
    ranges = ranges or f"A1:A{len(values)}"
    for one in rules:
        ws.conditional_formatting.add(ranges, one)
    if more:
        more(ws)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    if extra:
        out = tmp_path / "extended.xlsx"
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item)
                if item.filename == "xl/worksheets/sheet1.xml":
                    data = data.replace(b"</worksheet>", extra + b"</worksheet>")
                zout.writestr(item, data)
        return out
    return path


def steps(path, rows: int) -> list:
    """The icon (set, number) each cell of column A gets, None where none."""
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    return [(look := cond.at(r, 0)) and look.icon for r in range(rows)]


def numbers(path, rows: int) -> str:
    return "".join("." if s is None else str(s[1]) for s in steps(path, rows))


def x14(sqref: str, name: str, points: list, attrs: str = "", cf_icons: str = "", kind: str = "percent") -> bytes:
    said = "".join(f'<x14:cfvo type="{kind}"{extra}><xm:f>{v}</xm:f></x14:cfvo>' for v, extra in
                   (p if isinstance(p, tuple) else (p, "") for p in points))
    return (f'<extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}" xmlns:x14="{X14}"><x14:conditionalFormattings>'
            f'<x14:conditionalFormatting xmlns:xm="{XM}"><x14:cfRule type="iconSet" priority="1" id="{{1}}">'
            f'<x14:iconSet iconSet="{name}"{attrs}>{said}{cf_icons}</x14:iconSet></x14:cfRule><xm:sqref>{sqref}</xm:sqref>'
            f'</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>').encode()


VALUES = [0, 10, 20, 30, 40, 50, 100]


def test_percent_of_the_span_not_of_the_count(tmp_path):
    rule = IconSetRule("3Arrows", "percent", [0, 33, 67])
    # 33 % of 0..100 is 33, 67 % is 67
    assert numbers(book(tmp_path, VALUES, rule), 7) == "0000112"
    # from 100 to 300 the points are 166 and 234
    assert numbers(book(tmp_path, [100, 150, 166, 167, 200, 240, 300], rule), 7) == "0011122"


def test_percentile_counts_values(tmp_path):
    rule = IconSetRule("3Arrows", "percentile", [0, 33, 67])
    # the 33rd percentile of the seven values is just under 20, the 67th 40.2
    assert numbers(book(tmp_path, VALUES, rule), 7) == "0011122"


def test_numbers_and_the_value_itself_is_enough(tmp_path):
    assert numbers(book(tmp_path, VALUES, IconSetRule("3Arrows", "num", [0, 20, 40])), 7) == "0011222"


def test_gte_off_needs_more_than_the_point(tmp_path):
    rule = IconSetRule("3Arrows", "num", [0, 20, 40])
    rule.iconSet.cfvo[1].gte = False
    assert numbers(book(tmp_path, VALUES, rule), 7) == "0001222"


def test_step_of_a_value_below_the_first_point_is_the_first():
    assert icon_step(-5, [0, 1, 2], (True, True, True)) == 0
    assert icon_step(2, [0, 1, 2], (True, True, True)) == 2
    assert icon_step(2, [0, 1, 2], (True, True, False)) == 1


def test_formula_points_are_cells(tmp_path):
    def more(ws):
        ws["C1"], ws["C2"] = 25, 45
    rule = IconSetRule("3Arrows", "formula", ["0", "$C$1", "$C$2"])
    assert numbers(book(tmp_path, VALUES, rule, more=more), 7) == "0001122"


def test_reverse_turns_the_icons_round(tmp_path):
    rule = IconSetRule("3Arrows", "num", [0, 20, 40], reverse=True)
    assert numbers(book(tmp_path, VALUES, rule), 7) == "2211000"


def test_text_and_blanks_get_no_icon(tmp_path):
    values = [1, "x", None, True, 3]
    assert numbers(book(tmp_path, values, IconSetRule("3Arrows", "num", [0, 2, 3])), 5) == "0...2"


def test_show_value_off_hides_the_value(tmp_path):
    for shown, rule in ((True, IconSetRule("3Arrows", "num", [0, 20, 40])),
                        (False, IconSetRule("3Arrows", "num", [0, 20, 40], showValue=False))):
        wb = read(book(tmp_path, VALUES, rule))
        assert Conditions(wb, wb.sheets[0]).at(0, 0).hide is (not shown)
        said = [op for page in pages.layout(wb)[0] for op in page["ops"] if op[0] == "T"]
        assert bool(said) is shown


@pytest.mark.parametrize("name", sorted(icons.SETS))
def test_every_set_has_as_many_icons_as_its_name_says_and_each_draws_something(name):
    count = int(name[0])
    assert len(icons.SETS[name]) == count
    drawn = [icons.icon_ops(name, k, 0, 0, 12) for k in range(count)]
    assert all(drawn) and len({str(d) for d in drawn}) == count
    assert icons.icon_ops(name, count, 0, 0, 12) == [] and icons.icon_ops("9Nothing", 0, 0, 0, 12) == []


def test_icons_stay_inside_their_square():
    for name, made in icons.SETS.items():
        for k in range(len(made)):
            for op in icons.icon_ops(name, k, 100, 200, 16):
                for seg in op[1]:
                    xs, ys = seg[1::2], seg[2::2]
                    assert all(99.5 <= v <= 116.5 for v in xs) and all(199.5 <= v <= 216.5 for v in ys), (name, k, seg)


def test_excel_2010_sets_are_read_from_the_extension(tmp_path):
    path = book(tmp_path, VALUES, extra=x14("A1:A7", "3Stars", [0, 33, 67]))
    assert [s[0] for s in steps(path, 7)] == ["3Stars"] * 7
    assert numbers(path, 7) == "0000112"
    report = officeport.convert(path)
    assert not any("iconSet" in k or "Conditional" in k for k in report["unsupported"])


def test_extension_keeps_gte_reverse_and_show_value(tmp_path):
    path = book(tmp_path, VALUES, extra=x14("A1:A7", "3Triangles", [0, (20, ' gte="0"'), 40], ' showValue="0"', kind="num"))
    assert numbers(path, 7) == "0001222"
    wb = read(path)
    assert Conditions(wb, wb.sheets[0]).at(0, 0).hide
    path = book(tmp_path, VALUES, extra=x14("A1:A7", "5Boxes", [0, 20, 40, 60, 80], ' reverse="1"', kind="num"))
    assert numbers(path, 7) == "4433220"


def test_custom_icons_and_no_icon(tmp_path):
    custom = ('<x14:cfIcon iconSet="3Signs" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="0"/>'
              '<x14:cfIcon iconSet="3Flags" iconId="2"/>')
    path = book(tmp_path, VALUES, extra=x14("A1:A7", "3Arrows", [0, 20, 40], ' custom="1" reverse="1"', custom, "num"))
    # reverse says nothing to icons chosen one by one
    assert steps(path, 7) == [("3Signs", 0)] * 2 + [("NoIcons", 0)] * 2 + [("3Flags", 2)] * 3
    wb = read(path)
    made = [op for page in pages.layout(wb)[0] for op in page["ops"] if op[0] == "PATH"]
    want = 2 * len(icons.icon_ops("3Signs", 0, 0, 0, 12)) + 3 * len(icons.icon_ops("3Flags", 2, 0, 0, 12))
    assert len(made) == want


def test_a_step_with_no_icon_takes_no_room(tmp_path):
    def left(ws):
        ws["A1"].alignment = Alignment(horizontal="left")
    custom = '<x14:cfIcon iconSet="NoIcons" iconId="0"/>' * 3
    plain = cell_box(book(tmp_path, [5], more=left))[1][0][1]
    path = book(tmp_path, [5], more=left, extra=x14("A1", "3Arrows", [0, 1, 2], ' custom="1"', custom, "num"))
    made, text = cell_box(path)
    assert not made and text[0][1] == pytest.approx(plain)


def test_an_icon_that_is_not_there_is_reported_and_not_drawn(tmp_path):
    bad = '<x14:cfIcon iconSet="3Signs" iconId="7"/>' * 3
    path = book(tmp_path, VALUES, extra=x14("A1:A7", "3Arrows", [0, 20, 40], ' custom="1"', bad, "num"))
    assert steps(path, 7) == [None] * 7
    assert any("iconSet" in k for k in officeport.convert(path)["unsupported"])


@pytest.mark.parametrize("rule", [
    IconSetRule("3Arrows", "num", [0, 20]),  # a point short
    IconSetRule("3Arrows", "formula", ["0", "OFFSET(A1,1,0)", "2"]),  # a function that is not worked out
])
def test_rules_that_cannot_be_followed_are_named(tmp_path, rule):
    path = book(tmp_path, VALUES, rule)
    assert steps(path, 7) == [None] * 7
    assert officeport.convert(path)["unsupported"] == {"Conditional formatting rules of type iconSet left out": 1}


def test_the_first_icon_rule_wins(tmp_path):
    first, second = IconSetRule("3Arrows", "num", [0, 20, 40]), IconSetRule("3Flags", "num", [0, 20, 40])
    assert {s[0] for s in steps(book(tmp_path, VALUES, first, second), 7)} == {"3Arrows"}


def cell_box(path, **layout):
    """(page ops of the icons, the text ops) of the first page."""
    ops = pages.layout(read(path))[0][0]["ops"]
    return [o for o in ops if o[0] == "PATH"], [o for o in ops if o[0] == "T"]


def bounds(made: list) -> tuple:
    xs = [v for op in made for seg in op[1] for v in seg[1::2]]
    ys = [v for op in made for seg in op[1] for v in seg[2::2]]
    return min(xs), min(ys), max(xs), max(ys)


def test_icon_stands_at_the_left_of_the_cell_and_scales_with_the_page(tmp_path):
    def place(scale, **more):
        def set_up(ws):
            ws.row_dimensions[1].height = 45
            ws.column_dimensions["A"].width = 20
            ws.page_setup.scale = scale
            for k, v in more.items():
                ws["A1"].alignment = Alignment(**{k: v})
        made, _text = cell_box(book(tmp_path, [5], IconSetRule("3TrafficLights1", "num", [0, 1, 2]), more=set_up))
        return bounds(made)

    x0, y0, x1, _y1 = place(100)
    # a 16 pixel square (the circle inside it: 14 of its 16 units), by the left margin, at the bottom of a tall cell
    assert x1 - x0 == pytest.approx(12 * 14 / 16, abs=0.05) and 54 <= x0 <= 57
    half = place(50)
    assert half[2] - half[0] == pytest.approx((x1 - x0) / 2, abs=0.05)
    assert place(100, vertical="top")[1] < place(100, vertical="center")[1] < y0


def test_left_aligned_value_starts_after_the_icon(tmp_path):
    def left(ws):
        ws["A1"].alignment = Alignment(horizontal="left")
    plain = cell_box(book(tmp_path, [5], more=left))[1][0][1]
    with_icon = cell_box(book(tmp_path, [5], IconSetRule("3Arrows", "num", [0, 1, 2]), more=left))[1][0][1]
    assert with_icon == pytest.approx(plain + 12, abs=0.1)
    right = cell_box(book(tmp_path, [5]))[1][0][1]
    assert cell_box(book(tmp_path, [5], IconSetRule("3Arrows", "num", [0, 1, 2])))[1][0][1] == pytest.approx(right)


ODS = ('<?xml version="1.0" encoding="UTF-8"?><office:document-content '
       'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
       'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
       'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
       'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
       'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
       'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" office:version="1.3">')


def ods(tmp_path, values, inner: str):
    cells = "".join(f'<table:table-row><table:table-cell office:value-type="float" office:value="{v}"><text:p>{v}</text:p>'
                    '</table:table-cell></table:table-row>' for v in values)
    body = (f'{ODS}<office:body><office:spreadsheet><table:table table:name="S">{cells}<calcext:conditional-formats>'
            f'<calcext:conditional-format calcext:target-range-address="S.A1:S.A{len(values)}">{inner}</calcext:conditional-format>'
            '</calcext:conditional-formats></table:table></office:spreadsheet></office:body></office:document-content>')
    path = tmp_path / "book.ods"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", body)
    return path


def entry(value, kind="number", more="") -> str:
    return f'<calcext:formatting-entry calcext:value="{value}" calcext:type="{kind}"{more}/>'


def test_ods_icon_set(tmp_path):
    inner = ('<calcext:icon-set calcext:icon-set-type="3Flags">' + entry(0, more=' calcext:show-value="false"')
             + entry(20, more=' calcext:greater_equal="false"') + entry(40) + "</calcext:icon-set>")
    path = ods(tmp_path, VALUES, inner)
    assert steps(path, 7) == [("3Flags", k) for k in (0, 0, 0, 1, 2, 2, 2)]
    wb = read(path)
    assert Conditions(wb, wb.sheets[0]).at(0, 0).hide


def test_ods_custom_icons(tmp_path):
    custom = "".join(f'<calcext:custom-iconset calcext:custom-iconset-name="{n}" calcext:custom-iconset-index="{k}"/>'
                     for n, k in (("3Signs", 0), ("3TrafficLights1", -1), ("3Flags", 2)))
    inner = ('<calcext:icon-set calcext:icon-set-type="3Arrows" calcext:custom="true">' + custom
             + entry(0) + entry(20) + entry(40) + "</calcext:icon-set>")
    assert steps(ods(tmp_path, VALUES, inner), 7) == [("3Signs", 0)] * 2 + [("NoIcons", 0)] * 2 + [("3Flags", 2)] * 3


# ---- Excel 97-2003: CondFmt12, CF12 and CFEx, built from [MS-XLS]


def frt(kind: int) -> bytes:
    return struct.pack("<HH", kind, 0) + bytes(8)


def condfmt(cells: list, count: int = 1, number: int = 1) -> bytes:
    """The body of a CondFmt: how many rules, its number, the bounds and the ranges (first and last row, column)."""
    bound = struct.pack("<HHHH", min(c[0] for c in cells), max(c[1] for c in cells), min(c[2] for c in cells), max(c[3] for c in cells))
    return struct.pack("<HH", count, number << 1) + bound + struct.pack("<H", len(cells)) + b"".join(struct.pack("<HHHH", *c) for c in cells)


def rgb(color: str) -> bytes:
    return struct.pack("<I", 2) + bytes.fromhex(color) + b"\xff" + struct.pack("<d", 0)


def theme(number: int, tone: float = 0.0) -> bytes:
    return struct.pack("<IId", 3, number, tone)


def cfvo(kind: int, value: float | None = None) -> bytes:
    """kind: 1 number, 2 lowest, 3 highest, 4 percent, 5 percentile."""
    return struct.pack("<BH", kind, 0) + (b"" if kind in (2, 3) else struct.pack("<d", value))


def cf12(ct: int, detail: bytes = b"", cp: int = 0, first: bytes = b"", second: bytes = b"", dxf: bytes = b"", priority: int = 1,
         stop: bool = False, template: int = 0, params: bytes = bytes(16)) -> bytes:
    said = struct.pack("<I", len(dxf)) + (dxf or bytes(2))
    body = struct.pack("<BBHH", ct, cp, len(first), len(second)) + said + first + second + struct.pack("<H", 0)
    return rec(0x087A, frt(0x087A) + body + struct.pack("<BHHB", 2 if stop else 0, priority, template, 16) + params + detail)


def gradient(points: list, colors: list) -> bytes:
    n = len(points)
    return (bytes(3) + bytes([n, n, 3]) + b"".join(p + struct.pack("<d", 0) for p in points)
            + b"".join(struct.pack("<d", 0) + c for c in colors))


def databar(color: bytes, low: bytes, high: bytes, show: bool = True, least: int = 0, most: int = 100) -> bytes:
    return bytes(3) + bytes([2 if show else 0, least, most]) + color + low + high


def multistate(which: int, points: list, show: bool = True, reverse: bool = False, gte: list | None = None) -> bytes:
    gte = gte or [True] * len(points)
    flags = (0 if show else 1) | (4 if reverse else 0)
    return bytes(3) + bytes([len(points), which, flags]) + b"".join(p + bytes([g]) + bytes(4) for p, g in zip(points, gte, strict=True))


def integer(x: int) -> bytes:
    return b"\x1e" + struct.pack("<H", x)


def red_fill() -> bytes:
    """A DXFN that says a solid fill, palette colour 10 (red), and nothing else."""
    flags = 0x3FFFFF | 1 << 29  # every "not said" bit set except the pattern's three
    flags &= ~(7 << 16)
    return struct.pack("<IH", flags, 0) + struct.pack("<HH", 1 << 10, 64 | 10 << 7)


def xls_book(tmp_path, values: list, *rules: bytes, name: str = "b.xls"):
    """Numbers down column A, and the records of conditional formatting after them."""
    m = XlsMake()
    m.sheet("S", [number(r, 0, v) for r, v in enumerate(values)] + list(rules))
    path = tmp_path / name
    m.write(path)
    return path


def new_style(tmp_path, *rules: bytes, values: list = VALUES):
    return xls_book(tmp_path, values, rec(0x0879, frt(0x0879) + condfmt([(0, len(values) - 1, 0, 0)], len(rules))), *rules)


def fills_of(path, rows: int) -> list:
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    return [(look := cond.at(r, 0)) and look.fill and look.fill.fg for r in range(rows)]


def left_out(path) -> dict:
    return officeport.convert(path)["unsupported"]


def test_xls_icon_set(tmp_path):
    points = [cfvo(4, 0), cfvo(1, 20), cfvo(1, 40)]
    path = new_style(tmp_path, cf12(6, multistate(2, points, gte=[True, False, True]), template=4))
    assert steps(path, 7) == [("3Flags", k) for k in (0, 0, 0, 1, 2, 2, 2)]
    assert left_out(path) == {}
    wb = read(path)
    assert not Conditions(wb, wb.sheets[0]).at(0, 0).hide


def test_xls_icon_set_turned_round_with_the_values_hidden(tmp_path):
    points = [cfvo(4, 0), cfvo(1, 20), cfvo(1, 40)]
    path = new_style(tmp_path, cf12(6, multistate(5, points, show=False, reverse=True), template=4))
    assert steps(path, 7) == [("3Signs", k) for k in (2, 2, 1, 1, 0, 0, 0)]
    wb = read(path)
    assert Conditions(wb, wb.sheets[0]).at(0, 0).hide


@pytest.mark.parametrize("colors", [[rgb("FF0000"), rgb("00FF00")], [theme(4), theme(4, 0.5)]])
def test_xls_color_scale(tmp_path, colors):
    path = new_style(tmp_path, cf12(3, gradient([cfvo(2), cfvo(3)], colors), template=2))
    fills = fills_of(path, 7)
    want = ("FF0000", "00FF00") if colors[0] == rgb("FF0000") else ("4F81BD", "A7C0DE")
    assert (fills[0], fills[6]) == want and len(set(fills)) == 7
    assert left_out(path) == {}


def test_xls_data_bar(tmp_path):
    path = new_style(tmp_path, cf12(4, databar(rgb("638EC6"), cfvo(2), cfvo(3), least=20, most=80), template=3))
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    assert [round(cond.at(r, 0).bar[1], 2) for r in (0, 5, 6)] == [0.2, 0.5, 0.8]
    assert not cond.at(0, 0).hide and cond.at(0, 0).bar[2] == "638EC6"
    path = new_style(tmp_path, cf12(4, databar(rgb("638EC6"), cfvo(1, 0), cfvo(1, 200), show=False), template=3))
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    assert cond.at(6, 0).hide and cond.at(6, 0).bar[1] == pytest.approx(0.5)  # half way from 0 to 200, of 0 to 100 %


def test_xls_comparison_and_top_rules_of_the_newer_kind(tmp_path):
    path = new_style(tmp_path, cf12(1, cp=5, first=integer(25), dxf=red_fill()))
    assert fills_of(path, 7) == [None, None, None, "FF0000", "FF0000", "FF0000", "FF0000"]
    path = new_style(tmp_path, cf12(5, dxf=red_fill(), template=5, params=bytes([1]) + struct.pack("<H", 2) + bytes(13)))
    assert fills_of(path, 7) == [None] * 5 + ["FF0000"] * 2
    path = new_style(tmp_path, cf12(5, dxf=red_fill(), template=5, params=bytes([0]) + struct.pack("<H", 2) + bytes(13)))
    assert fills_of(path, 7) == ["FF0000"] * 2 + [None] * 5
    path = new_style(tmp_path, cf12(2, dxf=red_fill(), template=0x19))  # above the average, 35.7
    assert fills_of(path, 7) == [None] * 4 + ["FF0000"] * 3
    path = new_style(tmp_path, cf12(2, dxf=red_fill(), template=0x1A))  # below it
    assert fills_of(path, 7) == ["FF0000"] * 4 + [None] * 3


@pytest.mark.parametrize("rule", [
    cf12(6, multistate(99, [cfvo(1, 0)] * 3), template=4),  # no such icon set
    cf12(6, multistate(0, [cfvo(1, 0)] * 2), template=4),  # a point short
    cf12(3, gradient([cfvo(1, 0)] * 4, [rgb("FF0000")] * 4), template=2),
    cf12(3, gradient([cfvo(2), cfvo(3)], [rgb("FF0000"), rgb("00FF00")]).replace(bytes([2, 2, 3]), bytes([2, 3, 3]), 1)
         + struct.pack("<d", 0) + rgb("0000FF"), template=2),  # two points, three colours
    cf12(5, template=8),
    cf12(2, template=8),  # a text rule without the formula its words are in
    cf12(2, first=b"\x7f\x63", template=8),  # a formula that can't be read
    cf12(3, gradient([cfvo(2), cfvo(3)], [rgb("FF0000"), rgb("00FF00")])[:20], template=2),  # cut short
])
def test_xls_rules_that_cannot_be_read_are_named(tmp_path, rule):
    path = new_style(tmp_path, rule)
    assert steps(path, 7) == [None] * 7 and fills_of(path, 7) == [None] * 7
    said = left_out(path)
    assert len(said) == 1 and "Conditional formatting rules of type" in next(iter(said))


def words(kind: int) -> bytes:
    """A CFExTextTemplateParams."""
    return struct.pack("<H", kind) + bytes(14)


HERE = ref(0, 0, token=0x4C)
NOT, ISERROR, SEARCH = func(38), func(3), var(2, 82)


def found(said: str) -> bytes:
    return text(said) + HERE + SEARCH + ISERROR


def edge_is(said: str, which: int, length: bytes) -> bytes:
    """LEFT (115) or RIGHT (116) of the cell is the words."""
    return HERE + length + var(2, which) + text(said) + b"\x0b"


TEXTS = ["apple pie", "Pineapple", 'say "hi"', "pie", 5.0]


@pytest.mark.parametrize(("which", "first", "kind", "said", "hits"), [
    (0, found("APPLE") + NOT, "containsText", "APPLE", "xx..."),
    (0, found("p?e") + NOT, "containsText", "p?e", "xx.x."),  # as SEARCH looks for it
    (0, found('"hi"') + NOT, "containsText", '"hi"', "..x.."),
    (1, found("pie"), "notContainsText", "pie", ".xx.x"),
    (2, edge_is("pi", 115, integer(2)), "beginsWith", "pi", ".x.x."),
    (2, edge_is("pi", 115, text("pi") + func(32)), "beginsWith", "pi", ".x.x."),
    (3, edge_is("pie", 116, integer(3)), "endsWith", "pie", "x..x."),
    # not the formula Excel makes of the words: worked out as what it is
    (0, found("pie"), "expression", "", ".xx.x"),
    (3, edge_is("pi", 116, text("pie") + func(32)), "expression", "", "....."),
    (7, found("pie"), "expression", "", ".xx.x"),
])
def test_xls_rules_about_text(tmp_path, which, first, kind, said, hits):
    m = XlsMake()
    cells = [number(r, 0, v) if isinstance(v, float) else label(r, 0, m.s(v)) for r, v in enumerate(TEXTS)]
    m.sheet("S", [*cells, rec(0x0879, frt(0x0879) + condfmt([(0, 4, 0, 0)])),
                  cf12(2, first=first, dxf=red_fill(), template=8, params=words(which))])
    path = tmp_path / "b.xls"
    m.write(path)
    wb = read(path)
    (rule,) = wb.sheets[0].conditions[0][1]
    assert (rule.type, rule.text) == (kind, said)
    assert "".join("x" if f else "." for f in fills_of(path, 5)) == hits
    assert left_out(path) == {}
    # and on into the newer workbook
    write(wb, tmp_path / "b.xlsx")
    (back,) = read(tmp_path / "b.xlsx").sheets[0].conditions[0][1]
    assert (back.type, back.text, back.formulas) == (kind, said, rule.formulas)
    assert "".join("x" if f else "." for f in fills_of(tmp_path / "b.xlsx", 5)) == hits


@pytest.mark.parametrize("template", range(15, 25))
def test_xls_rules_about_dates_are_the_formula_they_come_with(tmp_path, template):
    path = new_style(tmp_path, cf12(2, first=HERE + func(221) + b"\x0a", dxf=red_fill(), template=template),
                     values=[1, 99999])  # at or before today, or not
    (rule,) = read(path).sheets[0].conditions[0][1]
    assert (rule.type, rule.formulas) == ("timePeriod", ("A1<=TODAY()",))
    assert fills_of(path, 2) == ["FF0000", None] and left_out(path) == {}


def test_xls_newer_rule_with_no_range_before_it_is_named(tmp_path):
    path = xls_book(tmp_path, VALUES, cf12(3, gradient([cfvo(2), cfvo(3)], [rgb("FF0000"), rgb("00FF00")])))
    assert fills_of(path, 7) == [None] * 7 and left_out(path)


def test_xls_extension_orders_and_stops_the_older_rules(tmp_path):
    def cf(cp, value):  # an old CF record: a comparison with its DXFN
        return rec(0x01B1, struct.pack("<BBHH", 1, cp, 3, 0) + red_fill() + integer(value))

    def ex(at, priority, stop, number=1):
        return rec(0x087B, frt(0x087B) + struct.pack("<IHHBBHBBB", 0, number, at, 0, 0, priority, 1 | (2 if stop else 0), 0, 16)
                   + bytes(16))

    head = rec(0x01B0, condfmt([(0, 6, 0, 0)], 2))
    plain = xls_book(tmp_path, VALUES, head, cf(5, 0), cf(5, 40), name="a.xls")
    wb = read(plain)
    assert [(r.priority, r.stop) for r in wb.sheets[0].conditions[0][1]] == [(1, True), (2, True)]
    path = xls_book(tmp_path, VALUES, head, cf(5, 0), cf(5, 40), ex(0, 7, False), ex(1, 3, True), name="b.xls")
    wb = read(path)
    assert [(r.priority, r.stop) for r in wb.sheets[0].conditions[0][1]] == [(7, False), (3, True)]
    # another CondFmt's number, or a rule that is not there, changes nothing
    path = xls_book(tmp_path, VALUES, head, cf(5, 0), ex(0, 7, False, number=2), ex(5, 7, False), name="c.xls")
    assert [(r.priority, r.stop) for r in read(path).sheets[0].conditions[0][1]] == [(1, True)]


def test_xls_newer_rules_behind_an_extension_belong_to_its_condfmt(tmp_path):
    first = rec(0x01B0, condfmt([(0, 6, 0, 0)], 0, number=3))
    second = rec(0x01B0, condfmt([(0, 6, 2, 2)], 0, number=4))
    bind = rec(0x087B, frt(0x087B) + struct.pack("<IH", 1, 3))
    path = xls_book(tmp_path, VALUES, first, second, bind, cf12(6, multistate(0, [cfvo(1, 0), cfvo(1, 20), cfvo(1, 40)]), template=4))
    assert [s[0] for s in steps(path, 7)] == ["3Arrows"] * 7


def test_xls_damaged_condition_records_never_raise(tmp_path):
    whole = cf12(6, multistate(0, [cfvo(1, 0), cfvo(1, 20), cfvo(1, 40)]), template=4)[4:]
    for cut in range(0, len(whole), 3):
        path = xls_book(tmp_path, VALUES, rec(0x0879, frt(0x0879) + condfmt([(0, 6, 0, 0)])), rec(0x087A, whole[:cut]),
                        rec(0x087B, whole[:cut]), rec(0x0879, whole[:cut]))
        officeport.convert(path)


# ---- OpenDocument: style:map, where a file has no calcext form


def mapped_ods(tmp_path, body: str, maps: str, more_styles: str = "", calcext: str = ""):
    """A table whose cells take conditions from their cell style "m"; style "hit" is what they apply."""
    ns = ODS[:-1] + ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2">'
    styles = ('<office:automatic-styles><style:style style:name="hit" style:family="table-cell">'
              '<style:table-cell-properties fo:background-color="#ff0000"/></style:style>'
              f'<style:style style:name="m" style:family="table-cell">{maps}</style:style>{more_styles}</office:automatic-styles>')
    text = (f'{ns}{styles}<office:body><office:spreadsheet><table:table table:name="S">{body}{calcext}</table:table>'
            '</office:spreadsheet></office:body></office:document-content>')
    path = tmp_path / "map.ods"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", text)
    return path


def when(condition: str, base: str = "S.A1", apply: str = "hit") -> str:
    return f'<style:map style:condition="{condition}" style:apply-style-name="{apply}" style:base-cell-address="{base}"/>'


def cell(value, style: str = "", repeated: int = 1) -> str:
    name = f' table:style-name="{style}"' if style else ""
    many = f' table:number-columns-repeated="{repeated}"' if repeated > 1 else ""
    return f'<table:table-cell{name}{many} office:value-type="float" office:value="{value}"><text:p>{value}</text:p></table:table-cell>'


def rows(*cells: str) -> str:
    return "".join(f"<table:table-row>{c}</table:table-row>" for c in cells)


def reds(path, size: tuple) -> list:
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    return ["".join("x" if (look := cond.at(r, c)) and look.fill else "." for c in range(size[1])) for r in range(size[0])]


@pytest.mark.parametrize(("condition", "want"), [
    ("cell-content()&gt;20", "...xxxx"), ("cell-content()&lt;=10", "xx....."), ("cell-content()!=0", ".xxxxxx"),
    ("of:cell-content()=30", "...x..."), ("cell-content-is-between(10,30)", ".xxx..."),
    ("cell-content-is-not-between(10,30)", "x...xxx"), ("is-true-formula([.A1]&gt;25)", "...xxxx"),
])
def test_ods_style_map_conditions(tmp_path, condition, want):
    body = rows(*(cell(v, "m") for v in VALUES))
    assert "".join(reds(mapped_ods(tmp_path, body, when(condition)), (7, 1))) == want


def test_ods_style_map_formula_counts_from_the_base_cell(tmp_path):
    # the condition is written for B2, the style stands on A1: [.C2] of the base is B1 of the first cell
    body = rows(cell(1, "m") + cell(9), cell(1, "m") + cell(0))
    assert reds(mapped_ods(tmp_path, body, when("is-true-formula([.C2]&gt;5)", "S.B2")), (2, 1)) == ["x", "."]


def test_ods_style_map_first_condition_wins_and_only_the_styled_cells_have_it(tmp_path):
    green = ('<style:style style:name="go" style:family="table-cell">'
             '<style:table-cell-properties fo:background-color="#00ff00"/></style:style>')
    body = rows(cell(50, "m") + cell(50), cell(5, "m"))
    path = mapped_ods(tmp_path, body, when("cell-content()&gt;20") + when("cell-content()&gt;0", apply="go"), green)
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    assert cond.at(0, 0).fill.fg == "FF0000" and cond.at(1, 0).fill.fg == "00FF00" and cond.at(0, 1) is None


def test_ods_style_map_rows_one_under_another_are_one_area(tmp_path):
    path = mapped_ods(tmp_path, rows(cell(50, "m"), cell(5, "m"), cell(30, "m")), when("cell-content()&gt;20"))
    assert read(path).sheets[0].conditions[0][0] == ((0, 0, 2, 0),)


def test_ods_style_map_a_later_condition_adds_nothing(tmp_path):
    bold = '<style:style style:name="go" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>'
    path = mapped_ods(tmp_path, rows(cell(50, "m")), when("cell-content()&gt;20") + when("cell-content()&gt;0", apply="go"), bold)
    wb = read(path)
    assert "bold" not in Conditions(wb, wb.sheets[0]).at(0, 0).font


def test_ods_style_map_through_column_defaults_and_repeats(tmp_path):
    body = ('<table:table-column table:default-cell-style-name="m"/><table:table-column/>'
            '<table:table-column table:default-cell-style-name="m"/>'
            + f'<table:table-row table:number-rows-repeated="3">{cell(50, repeated=3)}</table:table-row>')
    path = mapped_ods(tmp_path, body, when("cell-content()&gt;20"))
    assert reds(path, (4, 4)) == ["x.x.", "x.x.", "x.x.", "...."]
    ranges = read(path).sheets[0].conditions[0][0]
    assert sorted(ranges) == [(0, 0, 2, 0), (0, 2, 2, 2)]  # rows one under another are one area


def test_ods_calcext_form_is_used_and_the_maps_are_not(tmp_path):
    said = ('<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.A1:S.A1">'
            '<calcext:condition calcext:apply-style-name="hit" calcext:value="&gt;100" calcext:base-cell-address="S.A1"/>'
            '</calcext:conditional-format></calcext:conditional-formats>')
    path = mapped_ods(tmp_path, rows(cell(50, "m")), when("cell-content()&gt;20"), calcext=said)
    assert reds(path, (1, 1)) == ["."] and len(read(path).sheets[0].conditions) == 1


def test_ods_style_map_that_cannot_be_followed_is_named(tmp_path):
    path = mapped_ods(tmp_path, rows(cell(50, "m")), when("cell-content-is-something(1)"))
    assert reds(path, (1, 1)) == ["."]
    assert officeport.convert(path)["unsupported"] == {"Conditional formatting rules of type unknown left out": 1}
