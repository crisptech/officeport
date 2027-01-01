"""Pictures, shapes, groups and charts over the cells of .xls workbooks (officeport.sheet.xlsdraw and .xlschart), written here
record by record from [MS-XLS] and [MS-ODRAW]."""

from __future__ import annotations

import struct

import pytest
from test_html import PNG
from test_m16f_xls import book
from xlsmake import XlsMake, colinfo, label, number, rec

import officeport
from officeport.sheet import xlschart, xlsdraw

BEGIN, END = rec(0x1033), rec(0x1034)


def art(typ: int, data: bytes = b"", inst: int = 0, ver: int = 0) -> bytes:
    return struct.pack("<HHI", inst << 4 | ver, typ, len(data)) + data


def box(typ: int, *kids: bytes) -> bytes:
    return art(typ, b"".join(kids), ver=15)


def anchor(c1: int, x1: int, r1: int, y1: int, c2: int, x2: int, r2: int, y2: int) -> bytes:
    return art(0xF010, struct.pack("<9H", 0, c1, x1, r1, y1, c2, x2, r2, y2))


def shape(kind: int, where: bytes, props: dict | None = None, behind: bool = True, flags: int = 0xA00, before: bytes = b"") -> bytes:
    table = art(0xF00B, b"".join(struct.pack("<HI", k, v & 0xFFFFFFFF) for k, v in sorted((props or {}).items())), inst=len(props or {}), ver=3)
    return box(0xF004, before, art(0xF00A, struct.pack("<II", 1025, flags), inst=kind, ver=2), table, where, art(0xF011) if behind else b"")


def obj(kind: int) -> bytes:
    return rec(0x005D, struct.pack("<HHHHH", 0x15, 0x12, kind, 1, 0) + b"\0" * 16)


def words(text: str, runs: tuple = ((0, 0),), across: int = 1, down: int = 1) -> bytes:
    table = b"".join(struct.pack("<HHI", at, font, 0) for at, font in (*runs, (len(text), 0)))
    return (rec(0x01B6, struct.pack("<HHHHHHHH", across << 1 | down << 4, 0, 0, 0, 0, len(text), len(table), 0) + b"\0\0")
            + rec(0x003C, b"\0" + text.encode("latin-1")) + rec(0x003C, table))


def drawings(*shapes: tuple) -> list[bytes]:
    """The records of a sheet's drawings: each a shape, and the records of what stands behind it."""
    whole = shape(0, b"", behind=False, flags=5, before=art(0xF009, struct.pack("<4i", 0, 0, 0, 0), ver=1))
    pieces, behind = [whole], [b""]
    for part, after in shapes:
        pieces.append(part)
        behind.append(after)
    size = sum(map(len, pieces))
    head = box(0xF002, box(0xF003, *pieces))[:-size]  # the containers' lengths count all pieces, which lie in several records
    return [rec(0x00EC, head + whole)] + [r for part, after in zip(pieces[1:], behind[1:], strict=True) for r in (rec(0x00EC, part), after)]


def pictures(*data: bytes) -> bytes:
    """The workbook's store of pictures."""
    kept = []
    for png in data:
        blip = art(0xF01E, b"\x11" * 16 + b"\xff" + png, inst=0x6E0)
        kept.append(art(0xF007, b"\x06\x06" + b"\x11" * 16 + struct.pack("<HIIIBBBB", 0xFF, len(blip), 1, 0, 0, 0, 0, 0) + blip, inst=6, ver=2))
    return rec(0x00EB, box(0xF000, box(0xF001, *kept)))


HERE = anchor(1, 512, 2, 128, 3, 256, 5, 64)


def made(tmp_path, *shapes: tuple, more: tuple = (), cells: tuple = ()):
    m = XlsMake()
    m.more = list(more)
    m.sheet("S", [label(0, 0, m.s("x")), *cells, *drawings(*shapes)])
    return book(tmp_path, m)


# ---- pictures and shapes

def test_a_picture_stands_where_its_cells_say(tmp_path):
    wb = made(tmp_path, (shape(75, HERE, {0x0104: 1}), obj(8)), more=(pictures(PNG),))
    pic, = wb.sheets[0].drawings
    assert (pic.kind, wb.pictures[pic.part]) == ("picture", PNG)
    assert pic.start == (2, 0.5, 1, 0.5) and pic.end == (5, 0.25, 3, 0.25) and pic.shares


def test_each_picture_is_its_own_and_as_wide_as_its_cells_say(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    wb = made(tmp_path, (shape(75, anchor(1, 0, 2, 0, 2, 0, 5, 0), {0x0104: 1}), obj(8)), (shape(75, anchor(1, 512, 6, 0, 2, 0, 9, 0), {0x0104: 2}), obj(8)),
              more=(pictures(PNG, PNG + b"\0"),), cells=(colinfo(0, 5, 2560),))
    assert [wb.pictures[d.part] for d in wb.sheets[0].drawings] == [PNG, PNG + b"\0"]
    officeport.convert(tmp_path / "b.xls", tmp_path / "b.pdf")
    whole, half = (o.get_bounds() if hasattr(o, "get_bounds") else o.get_pos() for o in pdfium.PdfDocument(tmp_path / "b.pdf")[0].get_objects() if o.type == 3)
    assert half[2] == pytest.approx(whole[2], abs=0.1) and half[2] - half[0] == pytest.approx((whole[2] - whole[0]) / 2, abs=0.1)


def test_a_picture_the_store_does_not_hold(tmp_path):
    wb = made(tmp_path, (shape(75, HERE, {0x0104: 7}), obj(8)), more=(pictures(PNG),))
    assert not [d for d in wb.sheets[0].drawings if d.kind == "picture"]
    assert officeport.convert(tmp_path / "b.xls", tmp_path / "b.pdf")["pages"] == 1


def test_a_shape_with_words_in_two_fonts(tmp_path):
    from xlsmake import font
    m = XlsMake()
    m.fonts = [font(), font(), font("Arial", 14, True), font()]
    m.sheet("S", [label(0, 0, m.s("x")), *drawings((shape(202, HERE, {0x0181: 0x0000FF, 0x0081: 25400}), obj(6) + words("One two\nthree", ((0, 0), (4, 2)), 2, 3)))])
    it, = book(tmp_path, m).sheets[0].drawings
    assert it.kind == "shape" and it.shape is not None
    (first, side), (second, _side) = it.words.paragraphs
    assert [(t, f.size, f.bold) for t, f in first] == [("One ", 10.0, False), ("two", 14.0, True)]
    assert [t for t, _f in second] == ["three"]
    assert (side, it.words.down, it.words.insets) == ("center", "bottom", (2.0, 3.6, 7.2, 3.6))
    plain, = made(tmp_path, (shape(202, HERE), obj(6) + words("x"))).sheets[0].drawings
    assert plain.words.insets == (7.2, 3.6, 7.2, 3.6) and plain.words.down == "top"
    report = officeport.convert(tmp_path / "b.xls", tmp_path / "b.pdf")
    assert not [what for what in report["unsupported"] if "hape" in what]


def test_the_members_of_a_group_share_its_place(tmp_path):
    units = art(0xF009, struct.pack("<4i", 100, 100, 300, 200), ver=1)

    def member(*place) -> bytes:
        return shape(1, art(0xF00F, struct.pack("<4i", *place)), {0x0181: 0x0000FF})
    group = box(0xF003, shape(0, HERE, flags=0x201, before=units), member(100, 100, 200, 200), member(300, 150, 250, 200))
    wb = made(tmp_path, (group, obj(0) + obj(2) + obj(2)))
    one, two = wb.sheets[0].drawings
    assert one.inside == (0.0, 0.0, 0.5, 1.0) and two.inside == pytest.approx((0.75, 0.5, 0.25, 0.5))
    assert one.start == two.start == (2, 0.5, 1, 0.5)


@pytest.mark.parametrize("kind", [xlsdraw.DROPDOWN, xlsdraw.NOTE])
def test_filter_buttons_and_notes_are_not_drawn_nor_missed(tmp_path, kind):
    wb = made(tmp_path, (shape(201, HERE), obj(kind)), (shape(1, HERE, {0x0181: 0x0000FF}), obj(2)))
    assert [d.kind for d in wb.sheets[0].drawings] == ["shape"]
    assert not [what for what in wb.lost if "control" in what]


def test_a_control_is_named_in_the_report(tmp_path):
    wb = made(tmp_path, (shape(201, HERE), obj(11)))
    assert not wb.sheets[0].drawings and wb.lost["Form controls over cells left out"] == 1


def test_a_hidden_shape_and_one_that_is_not_printed(tmp_path):
    wb = made(tmp_path, *((shape(1, HERE, {0x0181: 255, 0x03BF: bits}), obj(2)) for bits in (0x00020002, 0x00010000, 0x00010001)))
    assert len(wb.sheets[0].drawings) == 1


def test_a_damaged_drawing_leaves_the_cells(tmp_path):
    whole = drawings((shape(1, HERE, {0x0181: 255}), obj(2)))
    for cut in range(8, len(whole[0]), 7):
        m = XlsMake()
        data = whole[0][4:cut]
        m.sheet("S", [label(0, 0, m.s("kept")), rec(0x00EC, data), obj(5), rec(0x01B6, b"\1\2")])
        assert book(tmp_path, m).sheets[0].cell(0, 0).value == "kept"


# ---- charts

def link(what: int, cells: tuple | None = None, count: bool = True) -> bytes:
    tokens = struct.pack("<BHHHHH", 0x3B, 0, *cells) if cells else b""
    return rec(0x1051, struct.pack("<BBHHH", what, 2 if cells else 1, 0, 0, len(tokens)) + tokens)


def fill(rgb: str, index: int = 64) -> bytes:
    return rec(0x100A, bytes.fromhex(rgb) + b"\0" + b"\xff\xff\xff\0" + struct.pack("<HHHH", 1, 0, index, 65))


def pen(rgb: str, index: int = 64, weight: int = 0) -> bytes:
    return rec(0x1007, bytes.fromhex(rgb) + b"\0" + struct.pack("<HhHH", 0, weight, 0, index))


def dataformat(point: int, *looks: bytes) -> bytes:
    return rec(0x1006, struct.pack("<HHHH", point, 0, 0, 0)) + BEGIN + b"".join(looks) + END


def chart(body: bytes, *formats: bytes, kept: bytes = b"", links: bytes | None = None, varied: int = 0, name: str = "Rain", more: bytes = b"") -> bytes:
    """A chart with one series over A2:B4."""
    links = links if links is not None else link(0) + link(1, (1, 3, 1, 1)) + link(2, (1, 3, 0, 0))
    said = rec(0x100D, b"\0\0" + bytes([len(name), 0]) + name.encode()) if name else b""
    series = rec(0x1003, struct.pack("<6H", 3, 1, 3, 3, 1, 0)) + BEGIN + links + said + b"".join(formats) + rec(0x1045, b"\0\0") + END
    axes = b"".join(rec(0x101D, struct.pack("<H", k) + b"\0" * 16) + BEGIN + END for k in (0, 1))
    group = rec(0x1014, b"\0" * 16 + struct.pack("<HH", varied, 0)) + BEGIN + body + more + END
    return (rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x20, 0, 0, 0, 0)) + rec(0x1002, b"\0" * 16) + BEGIN + series
            + rec(0x1041, b"\0" * 18) + BEGIN + axes + group + END + END + kept + rec(0x000A))


BAR = rec(0x1017, struct.pack("<hHH", 0, 150, 0))
CELLS = (label(1, 0, 0), number(1, 1, 3.0), number(2, 0, 2024.0), number(2, 1, 5.0), number(3, 1, 4.0))


def one(tmp_path, records: bytes):
    wb = made(tmp_path, (shape(201, HERE), obj(5) + records), cells=CELLS)
    it, = wb.sheets[0].drawings
    assert it.kind == "chart"
    return it.chart


def test_a_chart_takes_its_values_from_the_cells_when_it_keeps_no_copy(tmp_path):
    ch = one(tmp_path, chart(BAR))
    s, = ch.series
    assert (ch.kind, s.name, s.vals, s.cats[:2]) == ("col", "Rain", [3.0, 5.0, 4.0], ["x", "2024"])
    named = one(tmp_path, chart(BAR, name="", links=link(0, (1, 1, 0, 0)) + link(1, (1, 3, 1, 1)) + link(2)))
    assert named.series[0].name == "x"


def test_a_charts_own_copy_goes_before_the_cells(tmp_path):
    kept = rec(0x1065, b"\1\0") + b"".join(rec(0x0203, struct.pack("<HHHd", k, 0, 0, v)) for k, v in enumerate((7.0, 8.0, 9.0)))
    kept += rec(0x1065, b"\2\0") + b"".join(rec(0x0204, struct.pack("<HHHH", k, 0, 0, 2) + b"\0q" + b"%d" % k) for k in range(3))
    s, = one(tmp_path, chart(BAR, kept=kept)).series
    assert (s.vals, s.cats) == ([7.0, 8.0, 9.0], ["q0", "q1", "q2"])


def test_a_series_and_a_point_have_colours_of_their_own(tmp_path):
    s, = one(tmp_path, chart(BAR, dataformat(0xFFFF, pen("112233"), fill("C00000")), dataformat(1, pen("445566", weight=1), fill("00AA00")))).series
    assert s.color == "C00000" and (s.points[1].fill, s.points[1].edge) == ("00AA00", ("445566", 1.5))


def test_a_colour_kept_only_as_a_place_in_the_palette(tmp_path):
    """LibreOffice leaves the colour itself white and fills in the place alone."""
    red = one(tmp_path, chart(BAR, dataformat(0xFFFF, pen("000000"), fill("FFFFFF", 16)))).series[0].color
    assert red == "800000"
    assert one(tmp_path, chart(BAR, dataformat(0xFFFF, pen("000000"), fill("FFFFFF", 9)))).series[0].color == "FFFFFF"
    assert one(tmp_path, chart(BAR, dataformat(0xFFFF, pen("000000"), fill("FFFFFF", 43)))).series[0].color == "FFFFFF"  # not far from FFFF99
    assert one(tmp_path, chart(BAR, dataformat(0xFFFF, pen("000000"), fill("123456", 16)))).series[0].color == "123456"


def test_a_pie_is_turned_and_a_ring_has_its_hole(tmp_path):
    out = dataformat(2, rec(0x100B, struct.pack("<H", 30)))
    pie = one(tmp_path, chart(rec(0x1019, struct.pack("<HHH", 60, 0, 0)), out, varied=1))
    assert (pie.kind, pie.turned) == ("pie", 60) and pie.series[0].points[2].out == pytest.approx(0.3)
    ring = one(tmp_path, chart(rec(0x1019, struct.pack("<HHH", 0, 40, 0)), varied=1))
    assert (ring.kind, ring.hole) == ("doughnut", 40)


def test_labels_and_legend(tmp_path):
    says = dataformat(0xFFFF, rec(0x100C, struct.pack("<H", 0x11)))
    legend = rec(0x1015, b"\0" * 16 + b"\2\1\0\0") + BEGIN + END
    ch = one(tmp_path, chart(BAR, says, more=legend))
    assert ch.series[0].says == ("x", "y") and ch.legend == "t"


def test_a_kind_that_is_not_drawn_is_named(tmp_path):
    wb = made(tmp_path, (shape(201, HERE), obj(5) + chart(rec(0x103F, b"\0\0"))), cells=CELLS)
    assert not wb.sheets[0].drawings and wb.lost["Chart kinds not drawn yet left out"] == 1


def test_a_sheet_that_is_only_a_chart_is_named(tmp_path):
    m = XlsMake()
    m.kinds = {"Graph": 2, "Macros": 1}
    m.sheet("S", [label(0, 0, m.s("x"))])
    m.sheet("Graph", [])
    m.sheet("Macros", [])
    wb = book(tmp_path, m)
    assert [s.name for s in wb.sheets] == ["S"] and wb.lost["Chart sheets and dialog sheets left out"] == 1


def test_a_chart_cut_short_or_deeply_nested_is_no_error():
    reader = xlschart.Reader(lambda k: None, lambda k: "000000", lambda k: "General")
    recs = [(0x1002, b"")] + [(0x1033, b""), (0x1014, b"")] * 500
    assert reader.read(recs) is None and reader.read([]) is None
    data = chart(BAR, dataformat(0xFFFF, pen("112233"), fill("C00000")))
    whole, at = [], 0
    while at < len(data):
        typ, size = struct.unpack_from("<HH", data, at)
        whole.append((typ, data[at + 4:at + 4 + size]))
        at += 4 + size
    for k in range(len(whole)):
        reader.read(whole[:k])
        reader.read([(t, d[:len(d) // 2]) if n == k else (t, d) for n, (t, d) in enumerate(whole)])


def test_the_page_shows_picture_shape_and_chart(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    places = [anchor(1, 0, r, 0, 4, 0, r + 8, 0) for r in (5, 15, 25)]
    made(tmp_path, (shape(75, places[0], {0x0104: 1}), obj(8)), (shape(1, places[1], {0x0181: 0x0000FF, 0x01C0: 0x0000FF}), obj(2)),
         (shape(201, places[2]), obj(5) + chart(BAR, dataformat(0xFFFF, pen("00AA00"), fill("00AA00")))), more=(pictures(PNG),), cells=(*CELLS, colinfo(0, 5, 2560)))
    report = officeport.convert(tmp_path / "b.xls", tmp_path / "b.pdf")
    assert not [what for what in report["unsupported"] if "left out" in what and "Formula" not in what]
    page = pdfium.PdfDocument(tmp_path / "b.pdf")[0]
    seen = [c for n, c in page.render(scale=1).to_pil().convert("RGB").getcolors(100000) if n > 100]
    for want in ((255, 0, 0), (0, 170, 0)):
        assert any(max(abs(a - b) for a, b in zip(c, want, strict=True)) < 3 for c in seen), want
    picture, = (o for o in page.get_objects() if o.type == 3)
    left, foot, right, top = picture.get_bounds()
    down = (top - foot) * 10 / 8  # the shape is as large and begins ten rows further down
    image = page.render(scale=2).to_pil().convert("RGB")
    high = page.get_height()

    def at(x: float, y: float) -> tuple:
        return image.getpixel((round(x * 2), round((high - y + down) * 2)))
    inside = [(left + 3, top - 3), (right - 3, top - 3), (left + 3, foot + 3), (right - 3, foot + 3)]
    outside = [(left - 3, top - 3), (right + 3, foot + 3), (left + 3, top + 3), (left + 3, foot - 3)]
    assert [at(*p) for p in inside] == [(255, 0, 0)] * 4 and (255, 0, 0) not in [at(*p) for p in outside]
