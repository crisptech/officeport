"""More of spreadsheets on pages: data bars that fade and their Excel 2010 settings, conditional formatting of the
binary and OpenDocument formats, shrink to fit, turned text in cells with borders, and raised and lowered cells."""

from __future__ import annotations

import math
import struct
import zipfile

import pytest

from officeport.sheet import pages, read, write
from officeport.sheet.conditional import Conditions

openpyxl = pytest.importorskip("openpyxl")
from openpyxl.formatting.rule import DataBarRule

BLUE, RED, BLACK = "638EC6", "FF0000", "000000"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"


def ops_of(path, kind: str) -> list:
    made, _notes = pages.layout(read(path))
    return [op for p in made for op in p["ops"] if op[0] == kind]


def patch(tmp_path, path, change, part: str = "xl/worksheets/sheet1.xml", name: str = "patched.xlsx"):
    out = tmp_path / name
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(out, "w") as w:
        for n in z.namelist():
            data = z.read(n)
            if n == part:
                data = change(data.decode("utf-8")).encode("utf-8")
            w.writestr(n, data)
    return out


def bars(tmp_path, values, x14: str | None = None, inner: str = "", link: bool = True, rtl: bool = False, **more):
    """A column of values with a data bar rule; x14: the attributes of its Excel 2010 twin."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.column_dimensions["A"].width = 20
    ws.sheet_view.rightToLeft = rtl
    for r, v in enumerate(values, 1):
        ws.cell(r, 1, v)
    ws.conditional_formatting.add(f"A1:A{len(values)}", DataBarRule("min", end_type="max", color="FF" + BLUE, **more))
    path = tmp_path / "bars.xlsx"
    wb.save(path)
    if x14 is None:
        return path
    guid = "{00000000-0000-0000-0000-000000000001}"

    def change(xml: str) -> str:
        said = guid if link else "{00000000-0000-0000-0000-000000000002}"
        twin = f'<extLst><ext xmlns:x14="{X14}" uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}"><x14:id>{said}</x14:id></ext></extLst>'
        end = xml.index("</cfRule>")
        xml = xml[:end] + twin + xml[end:]
        ext = (f'<extLst><ext xmlns:x14="{X14}" uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings>'
               f'<x14:conditionalFormatting xmlns:xm="{XM}"><x14:cfRule type="dataBar" id="{guid}">'
               f'<x14:dataBar minLength="0" maxLength="100" {x14}><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>{inner}'
               f'</x14:dataBar></x14:cfRule><xm:sqref>A1:A{len(values)}</xm:sqref></x14:conditionalFormatting>'
               "</x14:conditionalFormattings></ext></extLst>")
        return xml.replace("</worksheet>", ext + "</worksheet>")

    return patch(tmp_path, path, change)


def looks(path) -> list:
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    return [cond.at(r, 0).bar for r in range(len(wb.sheets[0].rows))]


def span(op) -> tuple:
    """(left, right) of a bar's gradient or rectangle on the page."""
    if op[0] == "R":
        return op[1], op[1] + op[3]
    xs = [seg[1] for seg in op[1][:-1]]
    return min(xs), max(xs)


def test_a_plain_bar_fades_to_nearly_white(tmp_path):
    path = bars(tmp_path, [5, 10])
    drawn = ops_of(path, "SH")
    assert len(drawn) == 2 and not ops_of(path, "R") and not ops_of(path, "PATH")
    for op in drawn:
        (at0, start), (at1, end) = op[4]
        assert (at0, start, at1) == (0.0, BLUE, 1.0)
        assert all(int(end[i:i + 2], 16) > 225 for i in (0, 2, 4)) and end != "FFFFFF"
        assert op[3][0] == pytest.approx(span(op)[0]) and op[3][2] == pytest.approx(span(op)[1])
    assert span(drawn[0])[0] == span(drawn[1])[0] and span(drawn[0])[1] < span(drawn[1])[1]


def test_a_solid_bar_with_a_border(tmp_path):
    path = bars(tmp_path, [5, 10], 'gradient="0" border="1"', '<x14:borderColor rgb="FF00FF00"/>')
    assert [op[5] for op in ops_of(path, "R")] == [BLUE, BLUE] and not ops_of(path, "SH")
    assert [op[3] for op in ops_of(path, "PATH")] == ["00FF00", "00FF00"]
    # no border unless the twin asks, and a gradient unless it says otherwise
    path = bars(tmp_path, [5, 10], "", '<x14:borderColor rgb="FF00FF00"/>')
    assert len(ops_of(path, "SH")) == 2 and not ops_of(path, "PATH") and not ops_of(path, "R")


def test_a_twin_of_another_rule_changes_nothing(tmp_path):
    path = bars(tmp_path, [5, 10], 'gradient="0"', link=False)
    assert len(ops_of(path, "SH")) == 2 and not ops_of(path, "R")


def test_the_twin_sets_lengths_and_ends(tmp_path):
    # autoMin is zero for numbers above zero, and the lengths run from 0 to 100
    assert [b[:2] for b in looks(bars(tmp_path, [5, 10], ""))] == [(0.0, 0.5), (0.0, 1.0)]
    assert [b[:2] for b in looks(bars(tmp_path, [5, 10]))] == [(0.0, 0.1), (0.0, 0.9)]


def test_negative_numbers_grow_left_of_an_axis(tmp_path):
    path = bars(tmp_path, [-10, 5, 30], 'gradient="0"', '<x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF00FF00"/>')
    got = looks(path)
    assert [b[:3] for b in got] == [(0.0, 0.25, RED), (0.25, 0.375, BLUE), (0.25, 1.0, BLUE)]
    assert [b[5] for b in got] == [(0.25, "00FF00")] * 3
    lines = ops_of(path, "PATH")
    assert len(lines) == 3 and {op[3] for op in lines} == {"00FF00"} and lines[0][5]  # dashed
    assert len({op[1][0][1] for op in lines}) == 1
    low = ops_of(path, "R")[0]
    assert span(low)[1] == pytest.approx(lines[0][1][0][1])
    # numbers all above zero have no axis
    path = bars(tmp_path, [1, 5], 'gradient="0"')
    assert not ops_of(path, "PATH") and all(b[5] is None for b in looks(path))


def test_the_axis_in_the_middle_and_none(tmp_path):
    got = looks(bars(tmp_path, [-10, 5], 'axisPosition="middle"'))
    assert [b[:2] for b in got] == [(0.0, 0.5), (0.5, 0.75)] and got[0][3] == "left" and got[1][3] == "right"
    got = looks(bars(tmp_path, [-10, 5], 'axisPosition="none"'))
    assert [b[5] for b in got] == [None, None] and [b[1] for b in got] == [0.0, 1.0]
    assert [b[2] for b in got] == [RED, BLUE] and [b[3] for b in got] == ["right", "right"]


def test_negative_bars_of_the_same_color(tmp_path):
    got = looks(bars(tmp_path, [-10, 5], 'negativeBarColorSameAsPositive="1"', '<x14:negativeFillColor rgb="FFFF0000"/>'))
    assert [b[2] for b in got] == [BLUE, BLUE]


def test_a_fading_bar_is_mirrored_on_a_right_to_left_sheet(tmp_path):
    left = ops_of(bars(tmp_path, [5]), "SH")[0]
    right = ops_of(bars(tmp_path, [5], rtl=True), "SH")[0]
    assert left[4][0][1] == BLUE and left[4][-1][1] != BLUE
    assert right[4][-1] == (1.0, BLUE) and right[4][0][1] != BLUE


# ---- conditional formatting of the binary formats

YELLOW, GREEN, ITALIC_GREEN = "FFFF00", "00FF00", "00B050"


def _record(rtype: int, data: bytes = b"") -> bytes:
    import xlsbmake
    return xlsbmake.record(rtype, data)


def dxf(fill: str | None = None, font: str | None = None, bold: bool = False, bottom: str | None = None) -> bytes:
    """BrtDXF: the XFProps of a condition ([MS-XLSB] 2.5)."""
    from xlsbmake import color
    props = []
    for kind, data in ((2, color(fill) if fill else None), (5, color(font) if font else None),
                       (0x19, struct.pack("<H", 700) if bold else None),
                       (7, color(bottom) + struct.pack("<H", 5) if bottom else None)):
        if data is not None:
            props.append(struct.pack("<HH", kind, 4 + len(data)) + data)
    return _record(507, struct.pack("<HHH", 0, 0, len(props)) + b"".join(props))


def rgce(*parts) -> bytes:
    out = b""
    for p in parts:
        if isinstance(p, int):
            out += struct.pack("<BH", 0x1E, p)
        elif isinstance(p, tuple):  # a relative cell, as offsets from the first cell
            out += struct.pack("<BiH", 0x4C, p[0], (p[1] & 0x3FFF) | 0xC000)
        elif p == "=":
            out += b"\x0b"
        else:
            out += struct.pack("<BH", 0x17, len(p)) + p.encode("utf-16-le")
    return out


def bin_rule(kind: int, template: int, dxf_id: int, priority: int, param: int = 0, formulas=(), text: str | None = None,
             flags: int = 0, more: bytes = b"") -> bytes:
    said = [struct.pack("<I", len(f)) + f + struct.pack("<I", 0) for f in formulas]
    sizes = [len(s) for s in said] + [0] * (3 - len(said))
    head = struct.pack("<IIIIiIIH", kind, template, dxf_id, priority, param, 0, 0, flags) + struct.pack("<III", *sizes)
    head += struct.pack("<I", 0xFFFFFFFF) if text is None else struct.pack("<I", len(text)) + text.encode("utf-16-le")
    return _record(463, head + b"".join(said)) + more + _record(464)


def bin_block(col: int, *rules: bytes, first: int = 0, last: int = 4) -> bytes:
    return (_record(461, struct.pack("<IIIIIII", len(rules), 0, 1, first, last, col, col)) + b"".join(rules)
            + _record(462))


def cfvo(kind: int, value: float = 0.0) -> bytes:
    return _record(471, struct.pack("<IdIII", kind, value, 0, 1, 0))


def cf_xlsb(tmp_path, blocks: list, dxfs: list, values=(1, 5, 9, 5, "apple"), cols: int = 8):
    import xlsbmake
    from xlsbmake import color
    wb = openpyxl.Workbook()
    ws = wb.active
    for c in range(cols):
        ws.column_dimensions["ABCDEFGHIJ"[c]].width = 14
        for r, v in enumerate(values, 1):
            ws.cell(r, c + 1, v)
    plain = tmp_path / "plain.xlsb"
    xlsbmake.write(wb, plain, {})
    out = tmp_path / "cf.xlsb"
    empty = _record(505, struct.pack("<I", 0)) + _record(506)
    with zipfile.ZipFile(plain) as z, zipfile.ZipFile(out, "w") as w:
        for n in z.namelist():
            data = z.read(n)
            if n.endswith("styles.bin"):
                assert empty in data
                data = data.replace(empty, _record(505, struct.pack("<I", len(dxfs))) + b"".join(dxfs) + _record(506))
            if "worksheets/" in n:
                end = _record(146)
                data = data.replace(end, end + b"".join(blocks))
            w.writestr(n, data)
    assert color(None)
    return out


def sample_xlsb(tmp_path):
    dxfs = [dxf(fill=RED), dxf(fill=RED, font=BLACK, bold=True), dxf(fill=YELLOW, bottom=GREEN)]
    bar = (_record(467, bytes([0, 100, 1])) + cfvo(2) + cfvo(3) + _record(564, xlsb_color(BLUE)) + _record(468))
    scale = (_record(469) + cfvo(2) + cfvo(3) + _record(564, xlsb_color(RED)) + _record(564, xlsb_color(GREEN))
             + _record(470))
    blocks = [
        bin_block(0, bin_rule(1, 0, 0, 1, 5, [rgce(4)])),  # greater than 4
        bin_block(1, bin_rule(1, 0, 1, 2, 1, [rgce(2), rgce(6)])),  # between 2 and 6
        bin_block(2, bin_rule(5, 5, 0, 3, 1)),  # the top one
        bin_block(3, bin_rule(2, 1, 2, 4, 0, [rgce((-1, 0), 1, "=")]), first=1),  # the cell above is 1
        bin_block(4, bin_rule(2, 8, 0, 5, 0, [rgce(1)], text="pp")),
        bin_block(5, bin_rule(2, 27, 0, 6, 0, [rgce(1)])),  # duplicates
        bin_block(6, bin_rule(3, 2, 0xFFFFFFFF, 7, more=scale)),
        bin_block(7, bin_rule(4, 3, 0xFFFFFFFF, 8, more=bar)),
    ]
    return cf_xlsb(tmp_path, blocks, dxfs)


def xlsb_color(rgb: str) -> bytes:
    from xlsbmake import color
    return color(rgb)


def filled(path) -> list[str]:
    """Which cells of each column are filled by a rule, "x" or "."."""
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    out = []
    for c in range(8):
        said = ""
        for r in range(5):
            look = cond.at(r, c)
            said += "x" if look and look.fill else "."
        out.append(said)
    return out


def test_xlsb_conditions(tmp_path):
    path = sample_xlsb(tmp_path)
    wb = read(path)
    assert wb.lost["Conditional formatting left out"] == 8 and not wb.sheets[0].extended_rules
    assert [r.type for _ranges, rules in wb.sheets[0].conditions for r in rules] == [
        "cellIs", "cellIs", "top10", "expression", "containsText", "duplicateValues", "colorScale", "dataBar"]
    assert filled(path) == [".xxxx", ".x.x.", "..x..", ".x...", "....x", ".x.x.", "xxxx.", "....."]
    cond = Conditions(wb, wb.sheets[0])
    both = cond.at(1, 1)
    assert both.fill.fg == RED and both.font == {"color": BLACK, "bold": True}
    assert cond.at(1, 3).fill.fg == YELLOW and cond.at(1, 3).sides["bottom"].color == GREEN
    assert cond.at(1, 3).sides["bottom"].style == "thick"
    assert cond.at(2, 6).fill.fg == GREEN and cond.at(0, 7).bar[2] == BLUE


def test_xlsb_damaged_conditions_are_left_out(tmp_path):
    whole = bin_rule(1, 0, 0, 1, 5, [rgce(4)])
    cut = _record(463, b"\x01\x00")
    bad_formula = bin_rule(1, 0, 0, 2, 5, [b"\xff\xff"])
    path = cf_xlsb(tmp_path, [bin_block(0, cut + whole), bin_block(1, bad_formula)], [dxf(fill=RED)])
    assert filled(path)[:2] == [".xxxx", "....."]
    _made, notes = pages.layout(read(path))
    assert notes["Conditional formatting rules of type cellIs left out"] == 1


def xls_cf(tmp_path, ct: int, cp: int, first: bytes, second: bytes = b"", fill: int = 10, ranges=(0, 4, 0, 0)):
    from xlsmake import XlsMake, label, rec

    head = struct.pack("<HH", 1, 1) + struct.pack("<HHHH", *ranges) + struct.pack("<HHHHH", 1, *ranges)
    flags = 0x3FFFFF | 1 << 29  # every "not said" bit, and a pattern follows
    flags &= ~(1 << 16 | 1 << 17 | 1 << 18)
    pattern = struct.pack("<HH", 1 << 10, fill | fill << 7)
    body = struct.pack("<BBHH", ct, cp, len(first), len(second)) + struct.pack("<IH", flags, 0) + pattern + first + second
    make = XlsMake()
    make.sheet("One", [label(r, 0, make.s(str(v))) for r, v in enumerate("abcab")] + [rec(0x1B0, head), rec(0x1B1, body)])
    path = tmp_path / "cf.xls"
    make.write(path)
    return path


def test_xls_conditions(tmp_path):
    text = b"\x17\x01\x00b"  # the string "b"
    path = xls_cf(tmp_path, 1, 3, text)
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    assert [bool(cond.at(r, 0)) for r in range(5)] == [False, True, False, False, True]
    assert cond.at(1, 0).fill.fg == RED and wb.lost["Conditional formatting left out"] == 1
    # a formula with a relative cell: the one above is "a"
    above = struct.pack("<BhH", 0x4C, -1, 0xC000) + b"\x17\x01\x00a" + b"\x0b"
    wb = read(xls_cf(tmp_path, 2, 0, above, ranges=(1, 4, 0, 0)))
    cond = Conditions(wb, wb.sheets[0])
    assert [bool(cond.at(r, 0)) for r in range(5)] == [False, True, False, False, True]


def test_xls_only_the_first_condition_that_holds_counts(tmp_path):
    from xlsmake import XlsMake, label, rec

    head = struct.pack("<HH", 2, 1) + struct.pack("<HHHH", 0, 0, 0, 0) + struct.pack("<HHHHH", 1, 0, 0, 0, 0)
    make = XlsMake()
    records = [label(0, 0, make.s("b")), rec(0x1B0, head)]
    for fill in (10, 11):  # red, then green
        flags = (0x3FFFFF | 1 << 29) & ~(1 << 16 | 1 << 17 | 1 << 18)
        body = struct.pack("<BBHH", 1, 3, 4, 0) + struct.pack("<IH", flags, 0) + struct.pack("<HH", 1 << 10, fill | fill << 7)
        records.append(rec(0x1B1, body + b"\x17\x01\x00b"))
    make.sheet("One", records)
    path = tmp_path / "two.xls"
    make.write(path)
    wb = read(path)
    assert Conditions(wb, wb.sheets[0]).at(0, 0).fill.fg == RED
    assert [r.stop for r in wb.sheets[0].conditions[0][1]] == [True, True]


def test_xls_condition_that_cannot_be_read_is_reported(tmp_path):
    wb = read(xls_cf(tmp_path, 2, 0, b"\x41\x00\x00"))  # a function
    assert Conditions(wb, wb.sheets[0]).at(1, 0) is None
    _made, notes = pages.layout(wb)
    assert notes["Conditional formatting rules of type expression left out"] == 1


CE = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"


def cf_ods(tmp_path, blocks: str, values=(1, 5, 9, 5, "apple")):
    """A column (A to C) of values with calcext conditional formats and two named styles."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for c in range(3):
        for r, v in enumerate(values, 1):
            ws.cell(r, c + 1, v)
    wb.save(tmp_path / "plain.xlsx")
    write(read(tmp_path / "plain.xlsx"), tmp_path / "plain.ods")
    styles = ('<style:style style:name="Base" style:family="table-cell"><style:text-properties fo:font-style="italic"/></style:style>'
              '<style:style style:name="Mark_5f_1" style:display-name="Mark_1" style:family="table-cell" style:parent-style-name="Base">'
              '<style:table-cell-properties fo:background-color="#ff0000" fo:border-bottom="2.5pt solid #00ff00"/>'
              '<style:text-properties fo:font-weight="bold" fo:color="#0000ff"/></style:style>')

    def change(xml: str) -> str:
        xml = xml.replace("<office:automatic-styles>", "<office:automatic-styles>" + styles, 1)
        at = xml.index("</table:table>")
        return xml[:at] + f'<calcext:conditional-formats xmlns:calcext="{CE}">{blocks}</calcext:conditional-formats>' + xml[at:]

    return patch(tmp_path, tmp_path / "plain.ods", change, "content.xml", "cf.ods")


def ods_block(col: str, value: str, base: int = 1, first: int = 1) -> str:
    return (f'<calcext:conditional-format calcext:target-range-address="Sheet.{col}{first}:Sheet.{col}5"><calcext:condition '
            f'calcext:apply-style-name="Mark_1" calcext:value="{value}" calcext:base-cell-address="Sheet.{col}{base}"/>'
            "</calcext:conditional-format>")


def ods_filled(path, col: int = 0) -> str:
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    return "".join("x" if (look := cond.at(r, col)) and look.fill else "." for r in range(5))


@pytest.mark.parametrize(("value", "want"), [
    ("&gt;4", ".xxxx"), ("&gt;=9", "..x.x"), ("&lt;5", "x...."), ("!=5", "x.x.x"), ("=5", ".x.x."),
    ("between(2,6)", ".x.x."), ("not-between(2,6)", "x.x.x"), ("formula-is([.A1]=1)", "x...."),
    ("contains-text(&quot;pp&quot;)", "....x"), ("begins-with(&quot;ap&quot;)", "....x"), ("duplicate", ".x.x."),
    ("top-elements(1)", "..x.."), ("bottom-elements(1)", "x...."), ("above-average", "..x.."),
])
def test_ods_conditions(tmp_path, value, want):
    assert ods_filled(cf_ods(tmp_path, ods_block("A", value))) == want


def test_ods_style_of_a_condition(tmp_path):
    path = cf_ods(tmp_path, ods_block("A", "&gt;4"))
    wb = read(path)
    look = Conditions(wb, wb.sheets[0]).at(1, 0)
    assert look.fill.fg == RED and look.sides["bottom"].color == GREEN
    # its own properties and its parent style's
    assert look.font == {"bold": True, "color": "0000FF", "italic": True}
    assert wb.lost["Conditional formatting left out"] == 1


def test_ods_references_are_seen_from_the_base_cell(tmp_path):
    # the formula is written for the base cell A1 while the range starts at A2: each cell asks about itself
    path = cf_ods(tmp_path, ods_block("A", "formula-is([.A1]=5)", base=1, first=2))
    assert ods_filled(path) == ".x.x."


def test_ods_first_condition_that_holds_counts(tmp_path):
    both = ('<calcext:conditional-format calcext:target-range-address="Sheet.A1:Sheet.A5">'
            '<calcext:condition calcext:apply-style-name="none" calcext:value="&gt;4"/>'
            '<calcext:condition calcext:apply-style-name="Mark_1" calcext:value="&gt;0"/></calcext:conditional-format>')
    assert ods_filled(cf_ods(tmp_path, both)) == "x...."


def test_ods_bars_scales_and_what_is_unknown(tmp_path):
    point = '<calcext:{tag} calcext:type="{kind}" calcext:value="0"{extra}/>'
    scale = ('<calcext:conditional-format calcext:target-range-address="Sheet.B1:Sheet.B4"><calcext:color-scale>'
             + point.format(tag="color-scale-entry", kind="minimum", extra=' calcext:color="#ff0000"')
             + point.format(tag="color-scale-entry", kind="maximum", extra=' calcext:color="#00ff00"')
             + "</calcext:color-scale></calcext:conditional-format>")
    bar = ('<calcext:conditional-format calcext:target-range-address="Sheet.C1:Sheet.C4"><calcext:data-bar '
           'calcext:positive-color="#638ec6" calcext:gradient="false">'
           + point.format(tag="formatting-entry", kind="minimum", extra="")
           + point.format(tag="formatting-entry", kind="maximum", extra="")
           + "</calcext:data-bar></calcext:conditional-format>")
    path = cf_ods(tmp_path, scale + bar + ods_block("A", "something-else(1)"))
    wb = read(path)
    cond = Conditions(wb, wb.sheets[0])
    assert cond.at(0, 1).fill.fg == RED and cond.at(2, 1).fill.fg == GREEN
    assert cond.at(2, 2).bar[1:4] == (0.9, BLUE, None) and cond.at(0, 0) is None
    assert cond.at(0, 2).bar[1] == 0.1
    _made, notes = pages.layout(wb)
    assert notes["Conditional formatting rules of type unknown left out"] == 1


# ---- shrink to fit


def shrunk(tmp_path, value, width: float = 10, rich: bool = False, rtl: bool = False, **align):
    """The text operations of one cell, and the cell's width on the page."""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Alignment

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.column_dimensions["A"].width = width
    ws["A1"] = CellRichText([TextBlock(InlineFont(sz=20), value + " "), TextBlock(InlineFont(b=True), value)]) if rich else value
    ws["A1"].alignment = Alignment(**align)
    wb.save(tmp_path / "s.xlsx")
    texts = ops_of(tmp_path / "s.xlsx", "T")
    clip = ops_of(tmp_path / "s.xlsx", "Q+")[-1]
    return texts, clip


LONG = "a long line of text that cannot fit"


def test_long_text_is_made_small_enough(tmp_path):
    texts, clip = shrunk(tmp_path, LONG, shrinkToFit=True)
    plain, _ = shrunk(tmp_path, LONG)
    assert 0 < texts[0][4] < plain[0][4] == 11
    assert "".join(t[6] if isinstance(t[6], str) else "".join(t[6]) for t in texts) == LONG
    assert clip[3] < 60  # the text stays in its own cell instead of running on
    wider, _ = shrunk(tmp_path, LONG, width=20, shrinkToFit=True)
    assert texts[0][4] < wider[0][4] < 11


def test_text_that_fits_wraps_or_is_turned_keeps_its_size(tmp_path):
    assert shrunk(tmp_path, "short", shrinkToFit=True)[0][0][4] == 11
    assert shrunk(tmp_path, LONG, shrinkToFit=True, wrap_text=True)[0][0][4] == 11
    assert shrunk(tmp_path, LONG, shrinkToFit=True, textRotation=45)[0][0][4] == 11
    assert shrunk(tmp_path, "one line\nand another", shrinkToFit=True)[0][0][4] == 11


def test_a_number_is_shrunk_whole_not_hashed(tmp_path):
    def said(texts) -> str:
        return "".join("".join(t[6]) for t in texts)

    for width in (3, 4, 5):  # whole pixels a digit must not turn the shrunk number into ####
        assert said(shrunk(tmp_path, 1234567890, width=width, shrinkToFit=True)[0]) == "1234567890"
    assert "#" in said(shrunk(tmp_path, 1234567890, width=5)[0]) or "E+" in said(shrunk(tmp_path, 1234567890, width=5)[0])


def test_mixed_formats_shrink_together(tmp_path):
    texts, _ = shrunk(tmp_path, "several words", rich=True, shrinkToFit=True)
    sizes = [t[4] for t in texts]
    assert 0 < sizes[-1] < 11 and sizes[0] == pytest.approx(sizes[-1] * 20 / 11)
    plain, _ = shrunk(tmp_path, "several words", rich=True)
    assert next(t[4] for t in plain) == 20


# ---- turned text in cells with borders or a fill


def turned(tmp_path, rotation: int, border: bool = True, fill: bool = False, horizontal: str | None = None,
           rtl: bool = False, merge: bool = False, value="Heading", sides=("left", "right", "top", "bottom"), vertical: str | None = None,
           name: str = "t.xlsx"):
    """One tall turned cell at B2 among three columns."""
    from openpyxl.styles import Alignment, Border, PatternFill, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.sheet_view.rightToLeft = rtl
    ws.row_dimensions[2].height = 90
    ws["A1"], ws["C3"] = "a", "c"
    cell = ws["B2"]
    cell.value = value
    cell.alignment = Alignment(textRotation=rotation, horizontal=horizontal, vertical=vertical)
    if border:
        cell.border = Border(**{side: Side("thin") for side in sides})
    if fill:
        cell.fill = PatternFill("solid", fgColor="FF" + RED)
    if merge:
        ws.merge_cells("B2:C2")
    wb.save(tmp_path / name)
    return tmp_path / name


def lines_of(path) -> dict:
    """The borders of the turned cell: horizontal ones by height, the two others."""
    lines = ops_of(path, "L")
    flat = sorted((op for op in lines if op[2] == op[4]), key=lambda op: op[2])
    steep = sorted((op for op in lines if op[2] != op[4]), key=lambda op: op[1])
    return {"top": flat[0], "bottom": flat[-1], "sides": steep}


@pytest.mark.parametrize(("rotation", "lean"), [(45, 90.0), (60, 90 / 1.7320508), (135, -90.0), (150, -90 / 1.7320508), (120, -90 * 1.7320508)])
def test_a_bordered_cell_leans_with_its_text(tmp_path, rotation, lean):
    got = lines_of(turned(tmp_path, rotation))
    top, bottom, sides = got["top"], got["bottom"], got["sides"]
    assert top[1] - bottom[1] == pytest.approx(lean, rel=5e-3) and top[3] - bottom[3] == pytest.approx(lean, rel=5e-3)
    assert len(sides) == 2
    for op in sides:  # from the moved top corner down to the corner that stayed
        upper, lower = sorted((op[1:3], op[3:5]), key=lambda p: p[1])
        assert upper[0] - lower[0] == pytest.approx(lean, rel=5e-3) and upper[1] == pytest.approx(top[2])


@pytest.mark.parametrize("rotation", [0, 90, 180, 255])
def test_upright_cells_stay_upright(tmp_path, rotation):
    got = lines_of(turned(tmp_path, rotation))
    assert got["top"][1] == pytest.approx(got["bottom"][1]) and got["sides"][0][1] == got["sides"][0][3]


def test_fill_and_borders_decide_whether_a_cell_leans(tmp_path):
    (shape,) = ops_of(turned(tmp_path, 45, border=False, fill=True), "P")
    points = shape[3]
    assert points[0][0] - points[3][0] == pytest.approx(90, rel=5e-3) and points[0][1] == 0 and shape[4] == RED
    assert not ops_of(turned(tmp_path, 45, border=False, fill=True), "R")
    plain = turned(tmp_path, 45, border=False)
    assert not ops_of(plain, "P") and not ops_of(plain, "L")
    assert not any(op[1] == 0.0 and op[3] > 500 for op in ops_of(plain, "Q+"))
    lone = ops_of(turned(tmp_path, 45, sides=("left",)), "L")
    assert lone[0][1] - lone[0][3] == pytest.approx(90, rel=5e-3)


def test_right_to_left_sheets_and_merged_cells_do_not_lean(tmp_path):
    for path in (turned(tmp_path, 45, rtl=True, name="rtl.xlsx"), turned(tmp_path, 45, merge=True)):
        assert all(op[1] == pytest.approx(op[3]) or op[2] == pytest.approx(op[4]) for op in ops_of(path, "L"))


def test_a_merged_cell_places_its_text_as_before(tmp_path):
    boxed = _text_at(turned(tmp_path, 45, merge=True, name="boxed.xlsx"))
    assert boxed == pytest.approx(_text_at(turned(tmp_path, 45, merge=True, border=False)))


def test_text_higher_up_moves_along_the_slant(tmp_path):
    low = _text_at(turned(tmp_path, 45, vertical="bottom"))
    high = _text_at(turned(tmp_path, 45, vertical="center"))
    assert low[1] - high[1] > 10 and high[0] - low[0] == pytest.approx(low[1] - high[1], rel=5e-3)


def _text_at(path) -> tuple:
    op = next(op for op in ops_of(path, "T") if "H" in "".join(op[6]))
    return op[1], op[2]


@pytest.mark.parametrize("rotation", [45, 135])
def test_the_text_lies_along_the_slant(tmp_path, rotation):
    left, center, right = (_text_at(turned(tmp_path, rotation, horizontal=h)) for h in ("left", "center", "right"))
    assert left[0] < center[0] < right[0] and left[1] == pytest.approx(right[1])
    assert center[0] - left[0] == pytest.approx(right[0] - center[0])
    assert _text_at(turned(tmp_path, rotation)) == pytest.approx(left)
    bottom = lines_of(turned(tmp_path, rotation))["bottom"]
    x, y = _text_at(turned(tmp_path, rotation))
    lean = (bottom[2] - y) / math.tan(math.radians(45 if rotation == 45 else -45))
    # between the two slanted edges, at the height the line starts
    assert min(bottom[1], bottom[3]) + lean < x < max(bottom[1], bottom[3]) + lean


def test_a_leaning_cell_is_not_cut_at_its_sides(tmp_path):
    path = turned(tmp_path, 45)
    assert any(op[1] == 0.0 and op[3] > 500 for op in ops_of(path, "Q+"))
    assert not any(op[1] == 0.0 and op[3] > 500 for op in ops_of(turned(tmp_path, 0), "Q+"))


# ---- a cell that is all superscript or subscript


def scripted(tmp_path, vert: str | None, value="raised", **align):
    from openpyxl.styles import Alignment, Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.column_dimensions["A"].width = align.pop("width", 20)
    ws.row_dimensions[1].height = 60
    ws["A1"] = value
    ws["A1"].font = Font(vertAlign=vert, sz=20)
    ws["A1"].alignment = Alignment(**align)
    wb.save(tmp_path / "v.xlsx")
    return ops_of(tmp_path / "v.xlsx", "T")[0]


@pytest.mark.parametrize("align", [{}, {"textRotation": 255}, {"vertical": "center"}])
def test_a_scripted_cell_is_smaller_and_moved(tmp_path, align):
    plain, up, down = (scripted(tmp_path, v, **dict(align)) for v in (None, "superscript", "subscript"))
    assert plain[4] == 20 and up[4] == down[4] == pytest.approx(20 * 2 / 3)
    # page y runs downwards
    assert up[2] < plain[2] < down[2]
    assert plain[2] - up[2] == pytest.approx(20 * 0.48) and down[2] - plain[2] == pytest.approx(20 * 0.18)


def test_a_turned_scripted_cell_moves_across_the_line(tmp_path):
    plain, up = (scripted(tmp_path, v, textRotation=90) for v in (None, "superscript"))
    assert up[4] < plain[4] and up[1] < plain[1]


def test_a_scripted_number_fits_by_its_drawn_size(tmp_path):
    said = "".join(scripted(tmp_path, "superscript", 123456, width=10)[6])
    assert said == "123456" and "".join(scripted(tmp_path, None, 123456, width=10)[6]) != "123456"


def test_a_scripted_cell_that_shrinks(tmp_path):
    long = "a long line of text that cannot fit"
    plain = scripted(tmp_path, None, long, width=10, shrinkToFit=True)
    up = scripted(tmp_path, "superscript", long, width=10, shrinkToFit=True)
    # drawn smaller already, so both end up filling the cell
    assert up[4] == pytest.approx(plain[4], rel=0.05)


def test_shrunk_text_stands_by_its_own_size(tmp_path):
    long = "a long line of text that cannot fit"
    plain = scripted(tmp_path, None, long, width=10, vertical="top")
    small = scripted(tmp_path, None, long, width=10, vertical="top", shrinkToFit=True)
    assert small[4] < 8 and plain[2] - small[2] > 8  # its ascent shrinks with it: the baseline is nearer the top


def test_xls_conditions_of_the_newer_form_are_reported(tmp_path):
    from xlsmake import XlsMake, label, rec

    make = XlsMake()
    make.sheet("One", [label(0, 0, make.s("b")), rec(0x087A, b"\0" * 12 + b"\x03\0" + b"\0" * 8), rec(0x087A, b"\0" * 4)])
    path = tmp_path / "newer.xls"
    make.write(path)
    wb = read(path)
    assert Conditions(wb, wb.sheets[0]).at(0, 0) is None and wb.lost["Conditional formatting left out"] == 1
    _made, notes = pages.layout(wb)
    assert notes["Conditional formatting rules of type colorScale left out"] == 1
