"""Mixed formatting inside one spreadsheet cell: read from .xlsx, .xls, .xlsb and .ods, drawn run by run on the pages,
written back to .xlsx, and reported where it can't be kept.

The pages are judged in the PDF itself (pypdfium2): where each piece of text stands, its size, font and colour."""

from __future__ import annotations

import ctypes
import re
import struct
import zipfile
from dataclasses import dataclass
from itertools import pairwise

import pytest
from xlsmake import XlsMake, colinfo, font, label, rec, xf

import officeport
from officeport.errors import OfficeportError
from officeport.fonts import FontBook
from officeport.sheet import pages, read, write
from officeport.sheet.model import RICH, Font, split_runs

openpyxl = pytest.importorskip("openpyxl")
pdfium = pytest.importorskip("pypdfium2")

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


@dataclass
class Text:
    text: str
    x: float
    y: float  # baseline, up from the foot of the page
    size: float
    font: str
    color: tuple


def texts(path, tmp_path) -> list[Text]:
    """The text objects of the PDF a workbook makes."""
    from pypdfium2 import raw

    target = tmp_path / "out.pdf"
    officeport.convert(path, target)
    doc = pdfium.PdfDocument(target)
    out = []
    for page in doc:
        tp = page.get_textpage()
        for obj in page.get_objects(filter=[raw.FPDF_PAGEOBJ_TEXT]):
            size = ctypes.c_float()
            raw.FPDFTextObj_GetFontSize(obj, ctypes.byref(size))
            m = obj.get_matrix()
            rgb = [ctypes.c_uint() for _ in range(4)]
            raw.FPDFPageObj_GetFillColor(obj, *rgb)
            n = raw.FPDFTextObj_GetText(obj, tp.raw, None, 0)
            buf = (ctypes.c_ushort * n)()
            raw.FPDFTextObj_GetText(obj, tp.raw, buf, n)
            face = ctypes.create_string_buffer(100)
            raw.FPDFFont_GetBaseFontName(raw.FPDFTextObj_GetFont(obj), face, 100)
            out.append(Text(bytes(buf).decode("utf-16-le").rstrip("\0"), m.e, m.f, size.value * m.d if m.d else size.value,
                            face.value.decode(), tuple(c.value for c in rgb[:3])))
    doc.close()
    return out


def find(found: list, text: str) -> Text:
    hits = [t for t in found if t.text.strip() == text]
    assert len(hits) == 1, (text, [t.text for t in found])
    return hits[0]


def r(text: str, props: str | None = None) -> str:
    rpr = "" if props is None else f"<rPr>{props}</rPr>"
    return f'<r>{rpr}<t xml:space="preserve">{text}</t></r>'


ARIAL = '<rFont val="Arial"/><sz val="11"/>'


def book(tmp_path, cells: dict, shared: bool = True, setup=None, name: str = "a.xlsx"):
    """An .xlsx whose cells hold the given <r> runs. cells: ref -> (runs xml, openpyxl cell settings)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for ref, (_xml, look) in cells.items():
        cell = ws[ref]
        cell.value = f"@{ref}"
        cell.font = openpyxl.styles.Font(name="Arial", sz=11)
        for key, value in look.items():
            setattr(cell, key, value)
    if setup:
        setup(ws)
    path = tmp_path / name
    wb.save(tmp_path / "plain.xlsx")
    refs = list(cells)
    with zipfile.ZipFile(tmp_path / "plain.xlsx") as src, zipfile.ZipFile(path, "w") as out:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "xl/sharedStrings.xml":
                continue
            if item.filename == "xl/worksheets/sheet1.xml":
                def put(m):
                    ref, style = m.group(1), re.search(r' s="(\d+)"', m.group(0))
                    s = f' s="{style.group(1)}"' if style else ""
                    if ref not in cells:
                        return m.group(0)
                    if shared:
                        return f'<c r="{ref}"{s} t="s"><v>{refs.index(ref)}</v></c>'
                    return f'<c r="{ref}"{s} t="inlineStr"><is>{cells[ref][0]}</is></c>'
                data = re.sub(r'<c r="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</c>)', put, data.decode()).encode()
            if item.filename == "[Content_Types].xml" and b"sharedStrings" not in data:
                data = data.replace(b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                                    b'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
            if item.filename == "xl/_rels/workbook.xml.rels" and b"sharedStrings" not in data:
                data = data.replace(b"</Relationships>", b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.'
                                    b'org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
                                    b"</Relationships>")
            out.writestr(item.filename, data)
        out.writestr("xl/sharedStrings.xml", f'<sst xmlns="{NS}">'
                     + "".join(f"<si>{xml}</si>" for xml, _look in cells.values()) + "</sst>")
    return path


def align(**kw):
    return {"alignment": openpyxl.styles.Alignment(**kw)}


def wide(width: float):
    def setup(ws):
        ws.column_dimensions["A"].width = width
    return setup


def engine_of(path):
    wb = read(path)
    engine = pages.Pages(wb, FontBook(), "xlsx")
    return engine, engine.all()


# ---- reading

@pytest.mark.parametrize("shared", [True, False])
def test_the_value_stays_a_str_and_the_runs_stand_beside_it(tmp_path, shared):
    path = book(tmp_path, {"A1": (r("CO") + r("2", ARIAL + '<vertAlign val="subscript"/>'), {})}, shared=shared)
    wb = read(path)
    sheet = wb.sheets[0]
    assert sheet.cell(0, 0).value == "CO2"
    (first, none), (second, sub) = sheet.rich[(0, 0)]
    assert (first, none, second) == ("CO", None, "2")
    assert sub.vert == "subscript" and sub.name == "Arial" and sub.size == 11
    assert RICH not in wb.lost  # read in full: nothing is lost yet


def test_a_string_whose_runs_say_nothing_is_plain(tmp_path):
    path = book(tmp_path, {"A1": (r("one ") + r("two"), {})})
    wb = read(path)
    assert wb.sheets[0].cell(0, 0).value == "one two" and not wb.sheets[0].rich


def test_runs_of_one_font_are_joined(tmp_path):
    path = book(tmp_path, {"A1": (r("a", ARIAL) + r("b", ARIAL) + r("c"), {})})
    assert [t for t, _f in read(path).sheets[0].rich[(0, 0)]] == ["ab", "c"]


def test_a_shared_string_of_a_formula_keeps_its_runs(tmp_path):
    path = book(tmp_path, {"A1": (r("x") + r("y", ARIAL + "<b/>"), {})})
    with zipfile.ZipFile(path) as src:
        parts = {n: src.read(n) for n in src.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"]
    parts["xl/worksheets/sheet1.xml"] = sheet.replace(b"<v>0</v>", b"<f>B1</f><v>0</v>")
    with zipfile.ZipFile(path, "w") as out:
        for n, data in parts.items():
            out.writestr(n, data)
    s = read(path).sheets[0]
    assert s.cell(0, 0).formula == "B1" and (0, 0) in s.rich


def test_more_runs_than_allowed_are_kept_plain_and_said(tmp_path):
    xml = "".join(r("a", ARIAL + ("<b/>" if k % 2 else "")) for k in range(1100))
    wb = read(book(tmp_path, {"A1": (xml, {})}))
    assert wb.sheets[0].cell(0, 0).value == "a" * 1100 and not wb.sheets[0].rich and wb.lost[RICH] == 1


def test_a_size_no_font_has_is_the_default(tmp_path):
    path = book(tmp_path, {"A1": (r("x", '<rFont val="Arial"/><sz val="1e9"/>') + r("y", '<sz val="-3"/>'), {})})
    runs = read(path).sheets[0].rich[(0, 0)]
    assert [f.size for _t, f in runs] == [11.0, 11.0]


# ---- the pages

def test_a_subscript_stands_lower_and_smaller_and_a_superscript_higher(tmp_path):
    xml = r("CO") + r("2", ARIAL + '<vertAlign val="subscript"/>') + r(" and m") \
        + r("3", ARIAL + '<vertAlign val="superscript"/>')
    found = texts(book(tmp_path, {"A1": (xml, {})}), tmp_path)
    co, two, m, three = find(found, "CO"), find(found, "2"), find(found, "and m"), find(found, "3")
    assert two.size == pytest.approx(co.size * 2 / 3, abs=0.05)
    assert co.y - two.y == pytest.approx(11 * 0.18, abs=0.1)
    assert three.y - m.y == pytest.approx(11 * 0.48, abs=0.1)
    assert co.y == pytest.approx(m.y, abs=0.01)
    assert co.x < two.x < m.x < three.x
    assert two.x - co.x == pytest.approx(FontBook().face("Arial", False, False).measure("CO")[0] / 2048 * 11, abs=0.2)


def test_one_bold_red_word(tmp_path):
    xml = r("one ") + r("bold", ARIAL + '<b/><color rgb="FFFF0000"/>') + r(" word")
    found = texts(book(tmp_path, {"A1": (xml, {})}), tmp_path)
    one, bold, word = find(found, "one"), find(found, "bold"), find(found, "word")
    assert "Bold" in bold.font and "Bold" not in one.font and "Bold" not in word.font
    assert bold.color == (255, 0, 0) and one.color == word.color == (0, 0, 0)
    assert one.x < bold.x < word.x and one.y == bold.y == word.y


def test_a_run_without_properties_has_the_cells_font_and_one_with_them_takes_nothing_from_it(tmp_path):
    look = {"font": openpyxl.styles.Font(name="Courier New", sz=16, b=True, color="FF00FF00", u="single")}
    xml = r("cells ") + r("own", "<i/>")
    path = book(tmp_path, {"A1": (xml, look)})
    found = texts(path, tmp_path)
    cells, own = find(found, "cells"), find(found, "own")
    assert "Courier" in cells.font and cells.size == pytest.approx(16, abs=0.05) and cells.color == (0, 255, 0)
    # nothing of the cell's: the workbook's default font (openpyxl's is Calibri 11), no colour
    assert own.size == pytest.approx(11, abs=0.05) and own.color == (0, 0, 0) and "Courier" not in own.font
    assert "Bold" not in own.font and "Italic" in own.font
    _engine, made = engine_of(path)
    lines = [op for op in made[0]["ops"] if op[0] == "L"]
    assert len(lines) == 1  # only the cell's own run is underlined
    assert lines[0][3] - lines[0][1] < 100


def test_strike_and_double_underline_go_with_their_run(tmp_path):
    xml = r("aaaa ") + r("bbbb", ARIAL + '<strike/>') + r(" ") + r("cccc", ARIAL + '<u val="double"/>')
    _engine, made = engine_of(book(tmp_path, {"A1": (xml, {})}))
    lines = [op for op in made[0]["ops"] if op[0] == "L"]
    at = {op[5][0]: op[1] for op in made[0]["ops"] if op[0] == "T"}
    assert len(lines) == 3
    strike, under, again = sorted(lines, key=lambda op: op[1])
    assert len(at) >= 3 and strike[1] < under[1] == again[1] and under[2] != again[2]


def test_wrapping_goes_on_across_the_runs(tmp_path):
    xml = r("alpha beta ") + r("gamma delta", ARIAL + "<b/>") + r(" epsilon zeta")
    path = book(tmp_path, {"A1": (xml, align(wrap_text=True))}, setup=wide(11))
    found = texts(path, tmp_path)
    words = [w for t in found for w in t.text.split()]
    assert words == ["alpha", "beta", "gamma", "delta", "epsilon", "zeta"]
    first = find(found, "alpha beta")
    bold = [t for t in found if "Bold" in t.font]
    assert len(bold) == 2  # the bold run is cut by the line end
    assert bold[0].text.strip() == "gamma" and bold[0].y < first.y
    delta, rest = bold[1], find(found, "epsilon zeta")
    assert delta.text.strip() == "delta" and delta.y <= bold[0].y
    lines = sorted({round(t.y, 1) for t in found}, reverse=True)
    steps = [a - b for a, b in pairwise(lines)]
    assert max(steps) - min(steps) < 0.11 and rest.x > 0
    # each line begins at the cell's left
    assert len({round(min(t.x for t in found if round(t.y, 1) == y), 1) for y in lines}) == 1


def test_a_word_wider_than_the_line_is_broken_between_letters(tmp_path):
    xml = r("abcdefgh") + r("ijklmnopqrstuvwxyz", ARIAL + "<b/>")
    found = texts(book(tmp_path, {"A1": (xml, align(wrap_text=True))}, setup=wide(8)), tmp_path)
    assert "".join(t.text for t in found) == "abcdefghijklmnopqrstuvwxyz"
    assert len({round(t.y, 1) for t in found}) >= 3


def test_a_row_grows_to_its_runs_largest_font(tmp_path):
    big = r("small ") + r("BIG", '<rFont val="Arial"/><sz val="36"/>')
    cells = {"A1": ('<t>top</t>', {}), "A2": (big, {}), "A3": ('<t>low</t>', {})}
    found = texts(book(tmp_path, cells), tmp_path)
    top, small, huge, low = (find(found, t) for t in ("top", "small", "BIG", "low"))
    assert huge.size == pytest.approx(36, abs=0.1) and small.y == huge.y
    assert top.y - small.y > 36 * 0.9  # the row is as high as the 36 pt font, and text stands on its foot
    assert small.y - low.y == pytest.approx(15 + (36 - 11) * FontBook().face("Arial", False, False).descent, abs=0.5)


def test_wrapped_rows_are_as_high_as_their_lines(tmp_path):
    xml = r("aaaa bbbb ") + r("CCCC", '<rFont val="Arial"/><sz val="24"/>') + r(" dddd eeee")
    cells = {"A1": (xml, align(wrap_text=True)), "A2": ('<t>under</t>', {})}
    found = texts(book(tmp_path, cells, setup=wide(15)), tmp_path)
    lines = sorted({round(t.y, 1) for t in found}, reverse=True)
    big = find(found, "CCCC")
    assert len(lines) == 4 and round(big.y, 1) == lines[1]  # three of the cell, and the one under it
    assert lines[0] - lines[1] > 20 > lines[1] - lines[2] > 10  # the big line is a taller one, the small ones stay
    assert lines[2] - lines[3] > 10  # and the row below clears the last of them


def test_centred_and_right_aligned_runs_share_one_edge(tmp_path):
    xml = r("wide text ") + r("B", ARIAL + "<b/>")
    cells = {"A1": (xml, align(horizontal="left")), "A2": (xml, align(horizontal="center")),
             "A3": (xml, align(horizontal="right"))}
    path = book(tmp_path, cells, setup=wide(30))
    found = texts(path, tmp_path)
    firsts = sorted((t for t in found if t.text.startswith("wide")), key=lambda t: -t.y)
    bolds = sorted((t for t in found if t.text == "B"), key=lambda t: -t.y)
    width = bolds[0].x - firsts[0].x + FontBook().face("Arial", True, False).measure("B")[0] / 2048 * 11
    column = (30 * 7 * 0.75 + 5 * 0.75) * engine_of(path)[0].stretch  # about, as wide as it is printed
    left, centre, right = (t.x for t in firsts)
    assert centre - left == pytest.approx((right - left) / 2, abs=1.5)
    assert right - left == pytest.approx(column - width - 5 * 0.75, abs=4)
    for a, b in zip(firsts, bolds, strict=True):
        assert b.x - a.x == pytest.approx(bolds[0].x - firsts[0].x, abs=0.03)


@pytest.mark.parametrize("vertical", ["top", "center", "bottom"])
def test_lines_of_two_sizes_stay_inside_their_cell(tmp_path, vertical):
    xml = r("big", '<rFont val="Arial"/><sz val="20"/>') + r("\nsmall", ARIAL)

    def setup(ws):
        ws.row_dimensions[1].height = 90
    path = book(tmp_path, {"A1": (xml, align(vertical=vertical, wrap_text=True))}, setup=setup)
    found = texts(path, tmp_path)
    big, small = find(found, "big"), find(found, "small")
    _engine, made = engine_of(path)
    clip = next(op for op in made[0]["ops"] if op[0] == "Q+" and op[4] == pytest.approx(90.12))  # one of the printer's dots more
    top, foot = made[0]["height"] - clip[2], made[0]["height"] - clip[2] - clip[4]
    ascent, descent = FontBook().face("Arial", False, False).ascent, FontBook().face("Arial", False, False).descent
    above, below = top - (big.y + 20 * ascent), (small.y - 11 * descent) - foot
    assert above >= -0.1 and below >= -0.1
    if vertical == "top":
        assert above < 1.5
    elif vertical == "bottom":
        assert below < 1.5
    else:
        assert above == pytest.approx(below, abs=1.5)
    assert 11 < big.y - small.y < 20


def test_shrunk_column_text_runs_over_into_empty_cells_and_is_cut_at_full_ones(tmp_path):
    xml = r("a rather long piece of ") + r("text", ARIAL + "<b/>")
    cells = {"A1": (xml, {}), "A2": (xml, {}), "B2": ("<t>full</t>", {})}
    path = book(tmp_path, cells)
    _engine, made = engine_of(path)
    widths = [op[3] for op in made[0]["ops"] if op[0] == "Q+" and op[4] == pytest.approx(15.12)]  # the cells', not the part's
    assert widths == pytest.approx([3 * widths[1], widths[1], widths[1]]) and 48 < widths[1] < 53  # A1 over two empty cells, A2 cut at B2


@pytest.mark.parametrize("turn", [45, 90, 135])
def test_turned_text_keeps_its_runs_along_the_turned_line(tmp_path, turn):
    xml = r("CO") + r("2", ARIAL + '<vertAlign val="subscript"/>') + r(" mass", ARIAL + "<b/>")

    def setup(ws):
        ws.row_dimensions[1].height = 120
    _engine, made = engine_of(book(tmp_path, {"A1": (xml, align(text_rotation=turn))}, setup=setup))
    ops = [op for op in made[0]["ops"] if op[0] == "T"]
    assert len(ops) == 3
    angle = turn if turn <= 90 else -(turn - 90)
    assert [op[10] for op in ops] == [angle] * 3
    import math
    along = (math.cos(math.radians(angle)), -math.sin(math.radians(angle)))
    across = (-math.sin(math.radians(angle)), -math.cos(math.radians(angle)))  # up from the baseline
    d = [(op[1] - ops[0][1], op[2] - ops[0][2]) for op in ops]
    ups = [x * across[0] + y * across[1] for x, y in d]
    runs = [x * along[0] + y * along[1] for x, y in d]
    assert ups[1] == pytest.approx(-11 * 0.18, abs=0.01) and ups[2] == pytest.approx(0, abs=0.01)
    assert 0 < runs[1] < runs[2]


def test_a_turned_cells_row_is_high_enough_for_its_runs(tmp_path):
    cells = {"A1": (r("a long heading ") + r("in runs", '<rFont val="Arial"/><sz val="20"/>'), align(text_rotation=90))}
    engine, _made = engine_of(book(tmp_path, cells))
    geo = engine.geometry(engine.wb.sheets[0], 2, 2)
    face = engine.face(Font(name="Arial"))
    least = (face.measure("a long heading ")[0] * 11 + face.measure("in runs")[0] * 20) / face.upm
    assert least * 0.97 < geo.row_h(0) < least * 1.15


def test_the_pages_say_nothing_of_runs_they_draw(tmp_path):
    path = book(tmp_path, {"A1": (r("a") + r("b", ARIAL + "<b/>"), {})})
    assert RICH not in officeport.convert(path, tmp_path / "a.pdf")["unsupported"]


@pytest.mark.parametrize(("look", "setup", "value"), [
    (align(text_rotation=255), None, "ab"),
    ({"number_format": '"id "@'}, None, "ab"),
    ({}, lambda ws: setattr(ws.sheet_view, "rightToLeft", True), "ab"),
    ({}, None, "\u05d0\u05d1"),
])
def test_what_cant_be_drawn_in_runs_is_drawn_in_the_cells_font_and_said(tmp_path, look, setup, value):
    path = book(tmp_path, {"A1": (r(value[0]) + r(value[1], ARIAL + '<b/><color rgb="FFFF0000"/>'), look)}, setup=setup)
    report = officeport.convert(path, tmp_path / "a.pdf")
    assert report["unsupported"][RICH] == 1
    found = texts(path, tmp_path)
    assert found and all(t.color == (0, 0, 0) and "Bold" not in t.font for t in found)


def test_a_cell_printed_on_every_page_is_said_once(tmp_path):
    def setup(ws):
        ws.print_title_rows = "1:1"
        ws.sheet_view.rightToLeft = True
        for k in range(2, 200):
            ws.cell(k, 1, k)
    path = book(tmp_path, {"A1": (r("a") + r("b", ARIAL + "<b/>"), {})}, setup=setup)
    report = officeport.convert(path, tmp_path / "a.pdf")
    assert report["pages"] > 2 and report["unsupported"][RICH] == 1


def test_a_number_formats_colour_is_over_the_runs(tmp_path):
    cells = {"A1": (r("a ") + r("b", ARIAL + '<color rgb="FFFF0000"/>'), {"number_format": "[Blue]@"})}
    found = texts(book(tmp_path, cells), tmp_path)
    assert [t.color for t in found] == [(0, 0, 255)] * 2


def test_a_value_changed_after_reading_is_drawn_as_it_is_now(tmp_path):
    wb = read(book(tmp_path, {"A1": (r("old") + r("er", ARIAL + "<b/>"), {})}))
    wb.sheets[0].cell(0, 0).value = "new"
    engine = pages.Pages(wb, FontBook(), "xlsx")
    ops = [op for op in engine.all()[0]["ops"] if op[0] == "T"]
    assert len(ops) == 1 and "".join(ops[0][6]) == "new" and not engine.notes[RICH]
    write(wb, tmp_path / "w.xlsx")
    assert read(tmp_path / "w.xlsx").sheets[0].cell(0, 0).value == "new"


# ---- writing

def test_xlsx_keeps_the_runs_and_the_other_kinds_say_they_dont(tmp_path):
    xml = r("CO") + r("2", '<rFont val="Arial"/><sz val="9"/><vertAlign val="subscript"/><i/><color rgb="FF112233"/>') \
        + r(" &amp; ") + r("x ", '<rFont val="Arial"/><sz val="11"/><b/><strike/><u val="double"/>')
    path = book(tmp_path, {"A1": (xml, {}), "A2": ("<t>CO2 &amp; x </t>", {})})
    before = read(path).sheets[0]
    report = officeport.write_workbook(path, tmp_path / "w.xlsx")
    assert RICH not in report["not_written"]
    after = read(tmp_path / "w.xlsx").sheets[0]
    assert after.rich == before.rich and after.cell(0, 0).value == before.cell(0, 0).value == "CO2 & x "
    assert (1, 0) not in after.rich  # the same words plain stay plain
    theirs = openpyxl.load_workbook(tmp_path / "w.xlsx", rich_text=True).active
    assert [str(p) for p in theirs["A1"].value] == ["CO", "2", " & ", "x "]
    assert theirs["A1"].value[1].font.vertAlign == "subscript" and theirs["A2"].value == "CO2 & x "
    assert RICH not in officeport.write_workbook(path, tmp_path / "w.ods")["not_written"]
    assert officeport.write_workbook(path, tmp_path / "w.csv")["not_written"][RICH] == 1


def test_a_workbook_without_runs_says_nothing_when_written(tmp_path):
    path = book(tmp_path, {"A1": ("<t>plain</t>", {})})
    assert RICH not in officeport.write_workbook(path, tmp_path / "w.ods")["not_written"]


# ---- damaged files

@pytest.mark.parametrize("keep", [0.3, 0.6, 0.95])
def test_a_cut_short_file_is_an_error_not_a_crash(tmp_path, keep):
    path = book(tmp_path, {"A1": (r("a") + r("b", ARIAL + "<b/>"), {})})
    data = path.read_bytes()
    path.write_bytes(data[: int(len(data) * keep)])
    with pytest.raises(OfficeportError):
        officeport.convert(path, tmp_path / "a.pdf")


def test_runs_out_of_order_or_past_the_end_are_left_out():
    b, i = Font(bold=True), Font(italic=True)
    assert split_runs("abcdef", [(2, b), (1, i), (2, i), (4, i), (6, b), (900, b)]) == (("ab", None), ("cd", b), ("ef", i))
    assert split_runs("abc", [(0, b)]) == (("abc", b),)
    assert split_runs("abc", [(7, b)]) is None and split_runs("abc", []) is None and split_runs("abc", [(1, None)]) is None
    assert split_runs("a\U0001F600b", [(1, b), (3, None)]) == (("a", None), ("\U0001F600", b), ("b", None))
    assert split_runs("a\U0001F600b", [(2, b)]) is None  # inside the character
    assert len(split_runs("x" * 3000, [(k, b if k % 2 else i) for k in range(3000)])) == 1024


# ---- .xls

def xls(tmp_path, text: str, runs: list, setup=None, **kw):
    x = XlsMake()
    x.add_font(font("Arial", 10, bold=True))  # named by 5
    x.add_font(font("Arial", 8, italic=True, icv=10, script=2))  # 6: red, subscript
    x.xfs.append(xf())
    isst = x.rich_string(text, runs)
    for key, value in kw.items():
        setattr(x, key, value)
    x.sheet("S", [colinfo(0, 0, 40 * 256), label(0, 0, isst)] + (setup or []))
    path = tmp_path / "a.xls"
    x.write(path)
    return path


def test_xls_runs_are_read_and_drawn(tmp_path):
    path = xls(tmp_path, "plain bold sub", [(6, 5), (11, 6)])
    runs = read(path).sheets[0].rich[(0, 0)]
    assert [t for t, _f in runs] == ["plain ", "bold ", "sub"] and runs[0][1] is None
    assert runs[1][1].bold and runs[2][1].vert == "subscript" and runs[2][1].color == "FF0000"
    found = texts(path, tmp_path)
    plain, bold, sub = find(found, "plain"), find(found, "bold"), find(found, "sub")
    assert "Bold" in bold.font and sub.size == pytest.approx(8 * 2 / 3, abs=0.05) and sub.y < plain.y
    assert sub.color == (255, 0, 0) and plain.x < bold.x < sub.x


def test_xls_runs_of_a_font_that_is_not_there_are_the_cells(tmp_path):
    assert not read(xls(tmp_path, "abc", [(1, 99)])).sheets[0].rich


def test_xls_runs_out_of_order_and_past_the_text(tmp_path):
    path = xls(tmp_path, "abcdef", [(4, 5), (2, 6), (50, 6)])
    assert [t for t, _f in read(path).sheets[0].rich[(0, 0)]] == ["abcd", "ef"]


@pytest.mark.parametrize(("cut", "flag"), [(8 + 5 + 3, True), (8 + 5 + 14 + 2, False), (8 + 5 + 14 + 5, False)])
def test_xls_runs_cut_by_a_continue_record(tmp_path, cut, flag):
    path = xls(tmp_path, "plain bold sub", [(6, 5), (11, 6)], sst_split=cut, split_flag=flag)
    sheet = read(path).sheets[0]
    assert sheet.cell(0, 0).value == "plain bold sub"
    assert [t for t, _f in sheet.rich[(0, 0)]] == ["plain ", "bold ", "sub"]


def test_xls_rstring_records(tmp_path):
    text = b"\x07\x00\x00ab cdef"
    record = rec(0x00D6, struct.pack("<HHH", 1, 0, 15) + text + struct.pack("<HHH", 1, 3, 5))
    sheet = read(xls(tmp_path, "x", [], setup=[record])).sheets[0]
    assert sheet.cell(1, 0).value == "ab cdef"
    assert [(t, f and f.bold) for t, f in sheet.rich[(1, 0)]] == [("ab ", None), ("cdef", True)]


def test_xls_rstring_with_a_count_past_the_record(tmp_path):
    record = rec(0x00D6, struct.pack("<HHH", 1, 0, 15) + b"\x02\x00\x00ab" + struct.pack("<HHH", 60000, 1, 5) + b"\x01")
    sheet = read(xls(tmp_path, "x", [], setup=[record])).sheets[0]
    assert [t for t, _f in sheet.rich[(1, 0)]] == ["a", "b"]


def test_xls_cut_short_in_the_runs_is_an_error(tmp_path):
    x = XlsMake()
    x.rich_string("abc", [(1, 5)])
    x.runs[0] = [(1, 5)] * 3
    x.sheet("S", [label(0, 0, 0)])
    body = x.bytes()
    sst = body.index(b"\xfc\x00")
    size = struct.unpack_from("<H", body, sst + 2)[0]
    cut = body[: sst + 2] + struct.pack("<H", size - 6) + body[sst + 4: sst + 4 + size - 6] + body[sst + 4 + size:]
    from docmake import cfb

    path = tmp_path / "cut.xls"
    path.write_bytes(cfb({"Workbook": cut}))
    with pytest.raises(OfficeportError):
        read(path)


# ---- .xlsb

def test_xlsb_runs_are_read(tmp_path):
    import xlsbmake

    wb = openpyxl.Workbook()
    wb.active["A1"] = "one bold two"
    wb.active["A2"] = "plain"
    bold = ("Arial", 14.0, True, False, None, False, "FF0000", None)
    again = ("Calibri", 11.0, False, False, None, False, None, None)
    path = tmp_path / "a.xlsb"
    xlsbmake.write(wb, path, rich={"one bold two": [(4, bold), (8, again)]})
    sheet = read(path).sheets[0]
    assert [t for t, _f in sheet.rich[(0, 0)]] == ["one ", "bold", " two"] and (1, 0) not in sheet.rich
    assert sheet.rich[(0, 0)][1][1].color == "FF0000" and sheet.rich[(0, 0)][1][1].size == 14
    found = texts(path, tmp_path)
    assert "Bold" in find(found, "bold").font and find(found, "bold").color == (255, 0, 0)


# ---- .ods

def ods(tmp_path, body: str, repeat: str = ""):
    names = {k: f"urn:oasis:names:tc:opendocument:xmlns:{v}:1.0" for k, v in
             (("office", "office"), ("style", "style"), ("text", "text"), ("table", "table"))}
    names["fo"] = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
    ns = " ".join(f'xmlns:{k}="{v}"' for k, v in names.items())
    xml = f"""<office:document-content {ns}><office:automatic-styles>
<style:style style:name="ce1" style:family="table-cell"><style:text-properties fo:font-size="14pt" fo:color="#0000ff"/></style:style>
<style:style style:name="T0" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>
<style:style style:name="T1" style:family="text" style:parent-style-name="T0"><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="T2" style:family="text"><style:text-properties style:text-position="sub 58%"/></style:style>
<style:style style:name="T3" style:family="text"><style:text-properties style:text-position="0% 100%" fo:font-weight="normal"/></style:style>
</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row{repeat}>
<table:table-cell table:style-name="ce1" office:value-type="string"{' table:number-columns-repeated="2"' if repeat else ''}>{body}</table:table-cell>
</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"""
    path = tmp_path / "a.ods"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", xml)
    return path


def test_ods_spans_are_runs_over_the_cells_font(tmp_path):
    body = ('<text:p>a<text:s text:c="2"/><text:span text:style-name="T1">bold<text:span text:style-name="T3">not'
            '</text:span></text:span> H<text:span text:style-name="T2">2</text:span>O</text:p><text:p>next</text:p>')
    sheet = read(ods(tmp_path, body)).sheets[0]
    assert sheet.cell(0, 0).value == "a  boldnot H2O\nnext"
    runs = sheet.rich[(0, 0)]
    assert [t for t, _f in runs] == ["a  ", "bold", "not", " H", "2", "O\nnext"]
    bold, plain, two = runs[1][1], runs[2][1], runs[4][1]
    assert bold.bold and bold.italic and bold.size == 14 and bold.color == "0000FF"
    assert plain.italic and not plain.bold
    assert two.vert == "subscript" and two.size == 14 and runs[0][1] is None


def test_ods_repeated_cells_and_rows_have_their_runs(tmp_path):
    body = '<text:p>x<text:span text:style-name="T1">y</text:span></text:p>'
    sheet = read(ods(tmp_path, body, repeat=' table:number-rows-repeated="3"')).sheets[0]
    assert sorted(sheet.rich) == [(r_, c) for r_ in range(3) for c in range(2)]


def test_ods_spans_that_change_nothing_leave_the_cell_plain(tmp_path):
    body = '<text:p>x<text:span text:style-name="nothing">y</text:span></text:p>'
    assert not read(ods(tmp_path, body)).sheets[0].rich


def test_ods_string_value_that_the_spans_dont_spell_is_said(tmp_path):
    path = ods(tmp_path, '<text:p>x<text:span text:style-name="T1">y</text:span></text:p>')
    with zipfile.ZipFile(path) as src:
        parts = {n: src.read(n) for n in src.namelist()}
    parts["content.xml"] = parts["content.xml"].replace(b'office:value-type="string"',
                                                        b'office:value-type="string" office:string-value="other"')
    with zipfile.ZipFile(path, "w") as out:
        for n, data in parts.items():
            out.writestr(n, data)
    wb = read(path)
    assert wb.sheets[0].cell(0, 0).value == "other" and not wb.sheets[0].rich and wb.lost[RICH] == 1


def test_what_a_run_leaves_out_is_the_workbooks_default_font(tmp_path):
    path = book(tmp_path, {"A1": (r("a") + r("b", "<b/>"), {})})
    with zipfile.ZipFile(path) as src:
        parts = {n: src.read(n) for n in src.namelist()}
    styles = parts["xl/styles.xml"].decode()
    first = re.search(r"<font>.*?</font>", styles, re.DOTALL).group(0)
    parts["xl/styles.xml"] = styles.replace(first, '<font><name val="Times New Roman"/><sz val="9"/></font>', 1).encode()
    with zipfile.ZipFile(path, "w") as out:
        for n, data in parts.items():
            out.writestr(n, data)
    (_a, none), (_b, said) = read(path).sheets[0].rich[(0, 0)]
    assert none is None and (said.name, said.size, said.bold) == ("Times New Roman", 9, True)


def test_a_wrapped_rows_height_is_the_sum_of_its_lines(tmp_path):
    xml = r("aaaa bbbb ") + r("cccc dddd ", ARIAL + "<b/>") + r("eeee ffff gggg hhhh")
    engine, _made = engine_of(book(tmp_path, {"A1": (xml, align(wrap_text=True))}, setup=wide(11)))
    geo = engine.geometry(engine.wb.sheets[0], 1, 1)
    assert geo.row_h(0) >= 4 * engine.font_row_px(Font(name="Arial")) * 0.75


def test_the_second_paragraph_is_wrapped_by_its_own_runs(tmp_path):
    xml = r("iiii iiii iiii\n") + r("WWWW WWWW WWWW", '<rFont val="Arial"/><sz val="14"/>')
    found = texts(book(tmp_path, {"A1": (xml, align(wrap_text=True))}, setup=wide(16)), tmp_path)
    wides = [t.text.strip() for t in found if "W" in t.text]
    assert wides == ["WWWW", "WWWW", "WWWW"]  # 14 pt: one to a line; weighed by the first paragraph's run, two
    assert [t.text.strip() for t in found if "i" in t.text] == ["iiii iiii iiii"]


def test_wrapped_lines_leave_their_spaces_at_the_right_edge(tmp_path):
    xml = r("alpha alpha alpha ") + r("alpha alpha alpha", ARIAL + "<i/>")
    path = book(tmp_path, {"A1": (xml, align(wrap_text=True, horizontal="right"))}, setup=wide(13))
    _engine, made = engine_of(path)
    ops = [op for op in made[0]["ops"] if op[0] == "T"]
    ends: dict = {}
    for op in ops:
        face, size = op[3], op[4]
        end = op[1] + face.measure("".join(op[6]).rstrip())[0] * size / face.upm  # where its last letter ends
        ends[op[2]] = max(end, ends.get(op[2], 0))
    assert len(ends) >= 3 and max(ends.values()) - min(ends.values()) < 0.6


def test_raised_and_lowered_letters_leave_a_row_as_high_as_it_was_and_large_ones_dont(tmp_path):
    small = r("CO") + r("2", ARIAL + '<vertAlign val="subscript"/>') + r(" m") + r("3", ARIAL + '<vertAlign val="superscript"/>')
    large = r("x") + r("2", '<rFont val="Arial"/><sz val="24"/><vertAlign val="superscript"/>')
    engine, _made = engine_of(book(tmp_path, {"A1": (small, {}), "A2": (large, {})}))
    geo = engine.geometry(engine.wb.sheets[0], 2, 1)
    plain = engine.default_row_px * 0.75
    assert geo.row_h(0) == pytest.approx(plain, abs=0.01)
    face = engine.face(Font(name="Arial"))
    top = 24 * 0.48 + face.ascent * 16  # the raised 2's reach above the baseline
    assert geo.row_h(1) >= top + face.descent * 24 - 0.75


def test_a_subscript_leaves_the_baseline_where_plain_cells_have_it(tmp_path):
    xml = r("CO") + r("2", ARIAL + '<vertAlign val="subscript"/>')
    found = texts(book(tmp_path, {"A1": (xml, {}), "B1": ("<t>plain</t>", {})}), tmp_path)
    assert find(found, "CO").y == pytest.approx(find(found, "plain").y, abs=0.01)
