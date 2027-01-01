"""Pictures, charts, shapes and text boxes over the cells, written to .xlsx and .ods (officeport.sheet.drawwrite
and .drawods)."""

from __future__ import annotations

import hashlib
import re
import xml.etree.ElementTree as ET
import zipfile

import drawbook
import pytest
from test_html import PNG
from test_xls_drawings import HERE, made, obj, pictures, shape
from xlsxcheck import check

from officeport import sheet

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
LEFT_OUT = "Charts, pictures and shapes left out"


@pytest.fixture
def source(tmp_path):
    return drawbook.build(tmp_path / "in.xlsx")


def write(source, out):
    wb = sheet.read(source)
    sheet.write(wb, out)
    return wb


def seen(d):
    """What a reader makes of one object, rounded."""
    ch = d.chart
    return (d.kind, tuple(round(v, 1) if isinstance(v, float) else v for v in (*d.start, *(d.end or d.size))),
            d.inside and tuple(round(v, 3) for v in d.inside), round(d.turn, 1), d.link,
            ch and (ch.kind, ch.title, ch.legend, [(s.name, s.vals) for s in ch.series]),
            d.words and [[(t, f.bold, f.size, f.color) for t, f in runs] for runs, _side in d.words.paragraphs],
            d.words and (d.words.down, [s for _r, s in d.words.paragraphs], tuple(round(v, 1) for v in d.words.insets)))


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def drawing(path) -> str:
    return parts(path)["xl/drawings/drawing1.xml"].decode()


# ---- .xlsx

def test_every_object_comes_back_as_it_was_read(tmp_path, source):
    write(source, tmp_path / "out.xlsx")
    before, after = sheet.read(source).sheets[0].drawings, sheet.read(tmp_path / "out.xlsx").sheets[0].drawings
    assert len(before) == 11
    assert [seen(d) for d in after] == [seen(d) for d in before]
    assert check(tmp_path / "out.xlsx") == []


def test_what_is_written_is_no_longer_named_and_what_is_not_is(tmp_path, source):
    wb = write(source, tmp_path / "out.xlsx")
    assert LEFT_OUT not in wb.lost
    assert wb.lost["Hidden and unprintable drawings over cells left out"] == 1
    assert wb.lost["Charts written with their values, not linked to the cells"] == 1


def test_a_picture_is_in_the_file_once_however_often_it_shows(tmp_path, source):
    write(source, tmp_path / "out.xlsx")
    media = {n: d for n, d in parts(tmp_path / "out.xlsx").items() if n.startswith("xl/media/")}
    assert list(media.values()) == [drawbook.png()]
    assert len(re.findall(r"<xdr:pic>", drawing(tmp_path / "out.xlsx"))) == 6


def test_crop_turn_mirror_and_link_are_kept(tmp_path, source):
    write(source, tmp_path / "out.xlsx")
    x = drawing(tmp_path / "out.xlsx")
    assert '<a:srcRect l="50000" />' in x and 'rot="5400000"' in x and 'flipH="1"' in x and 'flipV="1"' in x and 'rot="1200000"' in x
    assert "https://example.org/page" in parts(tmp_path / "out.xlsx")["xl/drawings/_rels/drawing1.xml.rels"].decode()


def test_a_group_is_written_as_a_group(tmp_path, source):
    write(source, tmp_path / "out.xlsx")
    assert drawing(tmp_path / "out.xlsx").count("<xdr:grpSp>") == 1


def test_a_size_from_one_corner_stays_a_size(tmp_path, source):
    write(source, tmp_path / "out.xlsx")
    x = drawing(tmp_path / "out.xlsx")
    assert x.count("<xdr:oneCellAnchor>") == 1 and '<xdr:ext cx="914400" cy="457200" />' in x


def test_drawings_and_links_in_cells_share_a_sheet(tmp_path, source):
    wb = sheet.read(source)
    wb.sheets[0].links = [(0, 0, 0, 0, "https://example.org/cell")]
    sheet.write(wb, tmp_path / "out.xlsx")
    assert check(tmp_path / "out.xlsx") == []
    rels = parts(tmp_path / "out.xlsx")["xl/worksheets/_rels/sheet1.xml.rels"].decode()
    assert "example.org/cell" in rels and "drawing1.xml" in rels


def test_a_binary_workbooks_pictures_are_written_where_they_stood(tmp_path):
    wb = made(tmp_path, (shape(75, HERE, {0x0104: 1}), obj(8)), more=(pictures(PNG),))
    sheet.write(wb, tmp_path / "out.xlsx")
    back = sheet.read(tmp_path / "out.xlsx")
    pic, = back.sheets[0].drawings
    assert back.media[pic.part] == PNG and check(tmp_path / "out.xlsx") == []
    row, down, col, along = pic.start
    assert (row, col) == (2, 1) and down == pytest.approx(7.5, abs=0.01) and along > 0


def test_a_workbook_without_drawings_gets_no_drawing_part(tmp_path):
    wb = sheet.read(drawbook.build(tmp_path / "in.xlsx", drawing=""))
    assert not wb.sheets[0].drawings
    sheet.write(wb, tmp_path / "out.xlsx")
    names = parts(tmp_path / "out.xlsx")
    assert not any(n.startswith(("xl/drawings", "xl/media", "xl/charts")) for n in names)
    assert b"<drawing " not in names["xl/worksheets/sheet1.xml"]


def test_text_names_what_it_has_no_room_for(tmp_path, source):
    wb = write(source, tmp_path / "out.csv")
    assert wb.lost[LEFT_OUT] == 11


def test_a_picture_whose_bytes_are_gone_is_named(tmp_path, source):
    wb = sheet.read(source)
    wb.media.clear()
    sheet.write(wb, tmp_path / "out.xlsx")
    assert wb.lost["Pictures that can't be written left out"] == 6
    assert check(tmp_path / "out.xlsx") == []


# ---- .ods

def frames(path):
    root = ET.fromstring(parts(path)["content.xml"])
    out = []
    for row_index, row in enumerate(root.iter(f"{{{TABLE}}}table-row")):
        out += [(row_index, el) for cell in row for el in cell if el.tag.startswith(f"{{{DRAW}}}") and el.tag != f"{{{DRAW}}}a"]
        out += [(row_index, el) for cell in row for a in cell if a.tag == f"{{{DRAW}}}a" for el in a]
    return out


def kinds(path):
    return sorted((el.tag.split("}")[1], el[0].tag.split("}")[1] if len(el) else "") for _r, el in frames(path))


def test_ods_holds_a_frame_for_every_object(tmp_path, source):
    wb = write(source, tmp_path / "out.ods")
    got = kinds(tmp_path / "out.ods")
    assert got.count(("frame", "image")) == 6 and got.count(("frame", "object")) == 1
    assert ("rect", "") in got and [t for t, _c in got].count("custom-shape") == 1 and ("ellipse", "") in got and ("line", "") in got
    assert LEFT_OUT not in wb.lost and wb.lost["Grouped drawings written one by one"] == 2


def test_ods_frames_are_placed_from_their_cell(tmp_path, source):
    write(source, tmp_path / "out.ods")
    first = next(el for _r, el in frames(tmp_path / "out.ods") if el.get(f"{{{DRAW}}}name") == "Object 1")
    assert (first.get(f"{{{SVG}}}x"), first.get(f"{{{SVG}}}y")) == ("0.000pt", "0.000pt")
    assert first.get(f"{{{TABLE}}}end-cell-address") == "'My sheet'.C6" and first.get(f"{{{TABLE}}}end-x") == "0.000pt"
    one = next(el for _r, el in frames(tmp_path / "out.ods") if el.get(f"{{{DRAW}}}name") == "Object 11")
    assert (one.get(f"{{{SVG}}}x"), one.get(f"{{{SVG}}}y")) == ("1.000pt", "0.500pt")


def test_ods_a_turned_object_has_no_end_cell(tmp_path, source):
    write(source, tmp_path / "out.ods")
    turned = [el for _r, el in frames(tmp_path / "out.ods") if el.get(f"{{{DRAW}}}transform")]
    level = [el for _r, el in frames(tmp_path / "out.ods") if not el.get(f"{{{DRAW}}}transform") and el.tag != f"{{{DRAW}}}line"]
    assert len(turned) == 2 and not any(el.get(f"{{{TABLE}}}end-cell-address") for el in turned)
    assert all(el.get(f"{{{TABLE}}}end-cell-address") for el in level)


def test_ods_files_are_listed_and_a_picture_is_in_once(tmp_path, source):
    write(source, tmp_path / "out.ods")
    got = parts(tmp_path / "out.ods")
    manifest = got["META-INF/manifest.xml"].decode()
    pics = [n for n in got if n.startswith("Pictures/")]
    assert [hashlib.sha256(got[n]).digest() for n in pics] == [hashlib.sha256(drawbook.png()).digest()]
    for name in (*pics, "Object 1/content.xml", "Object 1/"):
        assert f'manifest:full-path="{name}"' in manifest
    assert "application/vnd.oasis.opendocument.chart" in manifest
    ET.fromstring(got["Object 1/content.xml"])


def test_ods_crop_mirror_fill_and_words(tmp_path, source):
    write(source, tmp_path / "out.ods")
    x = parts(tmp_path / "out.ods")["content.xml"].decode()
    assert 'fo:clip="rect(0pt, 0pt, 0pt, 15pt)"' in x and 'style:mirror="horizontal"' in x and 'draw:fill-color="#FFF2CC"' in x
    assert "A text box" in x and 'fo:color="#000080"' in x and 'xlink:href="https://example.org/page"' in x


def test_ods_another_outline_is_a_custom_shape(tmp_path):
    two = drawbook.two((1, 1), (3, 4), drawbook.shape(2, preset="star5"))
    wb = write(drawbook.build(tmp_path / "in.xlsx", drawing=two), tmp_path / "out.ods")
    assert "Shapes of other outlines over cells left out" not in wb.lost
    assert kinds(tmp_path / "out.ods") == [("custom-shape", "enhanced-geometry")]
    assert 'draw:type="ooxml-star5"' in parts(tmp_path / "out.ods")["content.xml"].decode()


def test_ods_an_outline_it_has_no_shape_for_is_named(tmp_path):
    two = drawbook.two((1, 1), (3, 4), drawbook.shape(2, preset="noSuchShape"))
    wb = write(drawbook.build(tmp_path / "in.xlsx", drawing=two), tmp_path / "out.ods")
    assert wb.lost["Shapes of other outlines over cells left out"] == 1
    assert frames(tmp_path / "out.ods") == []


def test_ods_without_drawings_says_nothing_of_drawing(tmp_path):
    write(drawbook.build(tmp_path / "in.xlsx", drawing=""), tmp_path / "out.ods")
    got = parts(tmp_path / "out.ods")
    assert b"draw:" not in got["content.xml"] and b"xmlns:draw" not in got["content.xml"]
    assert not any(n.startswith(("Pictures/", "Object ")) for n in got)


def test_ods_keeps_the_values_of_the_cells_a_frame_stands_in(tmp_path, source):
    write(source, tmp_path / "out.ods")
    before, after = sheet.read(source).sheets[0].rows, sheet.read(tmp_path / "out.ods").sheets[0].rows
    held = lambda rows: {(r, c): cell.value for r, row in rows.items() for c, cell in row.items() if cell.value is not None}
    assert held(after) == held(before) and len(held(before)) == 60


def test_ods_a_frame_past_the_last_cell_gets_its_row_and_column(tmp_path):
    two = drawbook.two((20, 50), (22, 53), drawbook.shape(2))
    write(drawbook.build(tmp_path / "in.xlsx", drawing=two), tmp_path / "out.ods")
    (row, el), = frames(tmp_path / "out.ods")
    assert el.get(f"{{{TABLE}}}end-cell-address") == "'My sheet'.W54" and row > 30


@pytest.mark.parametrize("kind", ["xlsx", "ods"])
def test_damaged_numbers_in_a_drawing_never_raise(tmp_path, kind):
    two = (drawbook.two((1, 1), (3, 4), drawbook.pic(2, crop='l="x" t="1e3"', rot=90).replace('cx="1270000"', 'cx="x"'))
           + drawbook.two((1, 5), (3, 8), drawbook.shape(3).replace('w="19050"', 'w="wide"')))
    write(drawbook.build(tmp_path / "in.xlsx", drawing=two), tmp_path / f"out.{kind}")
    with zipfile.ZipFile(tmp_path / f"out.{kind}") as z:
        assert z.testzip() is None
