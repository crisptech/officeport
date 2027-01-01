"""What Excel 2007 and later write into an .xls beside the old records: exact colours, a theme, first and even headers.
The records are made here from [MS-XLS]; no file saved by Excel is at hand."""

from __future__ import annotations

import io
import struct
import zipfile

import pytest
from xlsmake import XlsMake, font, label, rec

from officeport import sheet
from officeport.sheet import xfext
from officeport.sheet.xlsx import GRADIENTS, tint


def ext(kind: int, how: int, value: int, shade: int = 0) -> bytes:
    return struct.pack("<HHHhI8x", kind, 20, how, shade, value)


def xfe(ixfe: int, *props: bytes, count: int | None = None) -> bytes:
    return rec(0x087D, struct.pack("<H10xHHHH", 0x087D, 0, ixfe, 0, len(props) if count is None else count) + b"".join(props))


def rgb(s: str) -> int:
    return int.from_bytes(bytes.fromhex(s) + b"\xff", "little")


def xf(fls: int = 0, fore: int = 64, back: int = 65, lines: int = 0, ifnt: int = 0) -> bytes:
    """A cell format with thin red lines of the palette, when it has some."""
    red = 10
    b1 = lines and (0x1111 | red << 16 | red << 23)
    b2 = (red | red << 7 if lines else 0) | fls << 26
    return rec(0x00E0, struct.pack("<HHHBBBBIIH", ifnt, 0, 1, 0x20, 0, 0, 0, b1, b2, fore | back << 7))


def crc(count: int) -> bytes:
    return rec(0x087C, struct.pack("<H10xHHI", 0x087C, 0, count, 0))


def themed(tmp_path, name: str = "theme/theme/theme1.xml", **colours) -> bytes:
    raw = io.BytesIO()
    with zipfile.ZipFile(raw, "w", zipfile.ZIP_STORED) as z:
        z.writestr("theme/theme/themeManager.xml", "<a/>")
        z.writestr(name, '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x">'
                   + "".join(f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>' for k, v in colours.items())
                   + "</a:clrScheme></a:themeElements></a:theme>")
    return raw.getvalue()


def made(tmp_path, xf_record: bytes, *more: bytes, fonts: tuple = (), records: tuple = ()):
    x = XlsMake()
    x.s("x")
    for f in fonts:
        x.add_font(f)
    x.xfs.append(xf_record)
    x.more = list(more)
    x.sheet("T", [label(0, 0, 0, 16), *records])
    x.write(tmp_path / "a.xls")
    wb = sheet.read(tmp_path / "a.xls")
    return wb, wb.styles[wb.sheets[0].cell(0, 0).style]


def test_exact_colours_count_over_the_palette(tmp_path):
    say = xfe(16, ext(4, 2, rgb("123456")), ext(7, 2, rgb("111111")), ext(8, 2, rgb("222222")), ext(9, 2, rgb("333333")),
              ext(10, 2, rgb("444444")), ext(13, 2, rgb("AB0000")))
    wb, st = made(tmp_path, xf(1, 10, 65, 1), say, crc(17))
    b = st.border
    assert (st.fill.fg, st.font.color) == ("123456", "AB0000")
    assert (b.left.color, b.right.color, b.top.color, b.bottom.color) == ("333333", "444444", "111111", "222222")
    plain = wb.styles[0]
    assert (plain.fill, plain.font.color) == (None, None)
    # a pattern has two colours
    _wb, st = made(tmp_path, xf(2, 10, 11), xfe(16, ext(4, 2, rgb("123456")), ext(5, 2, rgb("654321"))), crc(17))
    assert (st.fill.pattern, st.fill.fg, st.fill.bg) == ("mediumGray", "123456", "654321")


def test_exact_colours_written_for_other_formats_are_left(tmp_path):
    _wb, st = made(tmp_path, xf(1, 10), xfe(16, ext(4, 2, rgb("123456"))), crc(40))
    assert st.fill.fg == "FF0000"


@pytest.mark.parametrize(("how", "value", "shade", "meant"), [
    (0, 0, 0, "FF0000"), (4, 0, 0, "FF0000"), (1, 11, 0, "00FF00"), (1, 200, 0, "FF0000"), (3, 4, 0, "4F81BD"),
    (3, 9, 16384, tint("F79646", 16384 / 32767)), (3, 5, -32767, tint("C0504D", -1.0)), (3, 12, 0, "FF0000"), (3, 1 << 31, 0, "FF0000"), (2, rgb("102030"), 0, "102030")])
def test_the_kinds_of_colours(tmp_path, how, value, shade, meant):
    _wb, st = made(tmp_path, xf(1, 10), xfe(16, ext(4, how, value, shade)), crc(17))
    assert st.fill.fg == meant


@pytest.mark.parametrize("value", [0, 1])
@pytest.mark.parametrize(("icv", "meant"), [(8, "000000"), (9, "FFFFFF")])
def test_dark_and_light_are_told_apart_by_the_palette(tmp_path, value, icv, meant):
    _wb, st = made(tmp_path, xf(1, icv), xfe(16, ext(4, 3, value)), crc(17))
    assert st.fill.fg == meant


def test_text_in_the_theme_s_dark_colour_stays_automatic(tmp_path):
    _wb, st = made(tmp_path, xf(1, 10), xfe(16, ext(13, 3, 1)), crc(17))
    assert st.font.color is None
    _wb, st = made(tmp_path, xf(1, 10, ifnt=5), xfe(16, ext(13, 3, 0)), crc(17), fonts=(font(icv=9),))
    assert st.font.color == "FFFFFF"


def test_the_workbook_s_own_theme(tmp_path):
    data = themed(tmp_path, accent1="ABCDEF", dk1="010101", lt1="FEFEFE")
    head = struct.pack("<H10xI", 0x0896, 0)
    say = (rec(0x0896, head + data[:300]), rec(0x087F, struct.pack("<H10x", 0x087F) + data[300:500]), rec(0x087F, struct.pack("<H10x", 0x087F) + data[500:]))
    assert made(tmp_path, xf(1, 10), xfe(16, ext(4, 3, 4)), crc(17), *say)[1].fill.fg == "ABCDEF"
    assert made(tmp_path, xf(1, 10), xfe(16, ext(4, 3, 5)), crc(17), *say)[1].fill.fg == "C0504D"  # it says no other
    # one that can't be read, and Office's own
    assert made(tmp_path, xf(1, 10), xfe(16, ext(4, 3, 4)), crc(17), say[0])[1].fill.fg == "4F81BD"
    own = rec(0x0896, struct.pack("<H10xI", 0x0896, 124226) + data)
    assert made(tmp_path, xf(1, 10), xfe(16, ext(4, 3, 4)), crc(17), own)[1].fill.fg == "4F81BD"


def test_a_gradient_is_its_first_colour_and_named(tmp_path):
    stops = b"".join(struct.pack("<HIdd", 2, rgb(c), p, 0.0) for c, p in (("112233", 0.0), ("445566", 1.0)))
    grad = struct.pack("<HH", 6, 4 + 48 + len(stops)) + struct.pack("<Iddddd", 0, 90.0, 0, 0, 0, 0) + struct.pack("<I", 2) + stops
    wb, st = made(tmp_path, xf(1, 10), xfe(16, grad), crc(17))
    assert (st.fill.pattern, st.fill.fg, wb.lost[GRADIENTS]) == ("solid", "112233", 1)


def test_a_deeper_indent(tmp_path):
    _wb, st = made(tmp_path, xf(), xfe(16, struct.pack("<HHH", 15, 6, 40), ext(13, 2, rgb("AB0000"))), crc(17))
    assert (st.align.indent, st.font.color) == (40, "AB0000")


def test_a_property_too_short_to_be_one_ends_the_reading(tmp_path):
    odd = struct.pack("<HHH", 99, 2, 4) + ext(4, 2, rgb("123456"))  # read on from its 2 bytes, a colour would come up
    _wb, st = made(tmp_path, xf(1, 10), xfe(16, odd, count=3), crc(17))
    assert st.fill.fg == "FF0000"


def test_damaged_records_do_no_harm(tmp_path):
    whole = xfe(16, ext(4, 2, rgb("123456")), ext(13, 3, 4), struct.pack("<HHH", 15, 6, 40))[4:]
    for n in range(len(whole)):
        made(tmp_path, xf(1, 10), rec(0x087D, whole[:n]), rec(0x0896, whole[:n]), crc(17))
    assert xfext.read(xfe(16, struct.pack("<HH", 4, 0), count=65535)[4:]) == (16, {})


def hf(flags: int, *said: str, view: int = 0) -> bytes:
    body = struct.pack("<H10x", 0x089C) + bytes([view]) * 16 + struct.pack("<H", flags) + b"".join(struct.pack("<H", len(s)) for s in said)
    return rec(0x089C, body + b"".join(struct.pack("<HB", len(s), 0) + s.encode("latin-1") for s in said if s))


def test_headers_of_the_first_and_the_even_pages(tmp_path):
    first = rec(0x0014, struct.pack("<HB", 5, 0) + b"&Lodd")
    page = made(tmp_path, xf(), records=(first, hf(3 | 4, "&Leven", "", "&Lfirst", "&Rf")))[0].sheets[0].page
    assert (page.header, page.even_header, page.even_footer, page.first_header, page.first_footer) == ("&Lodd", "&Leven", "", "&Lfirst", "&Rf")
    assert (page.hf_scale, page.hf_margins) == (True, False)
    page = made(tmp_path, xf(), records=(first, hf(8, "", "", "", "")))[0].sheets[0].page
    assert (page.even_header, page.first_header, page.hf_scale, page.hf_margins) == (None, None, False, True)
    # another view's
    page = made(tmp_path, xf(), records=(first, hf(3, "&Leven", "", "&Lfirst", "", view=7)))[0].sheets[0].page
    assert (page.even_header, page.first_header) == (None, None)
