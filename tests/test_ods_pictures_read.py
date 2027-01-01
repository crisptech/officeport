"""The .ods reader reads the pictures over the cells, where they stand and as they are cut and turned."""

from __future__ import annotations

import base64
import io
import zipfile

import pytest

import officeport
from officeport import sheet
from officeport.sheet import odspictures

PIL = pytest.importorskip("PIL.Image")

NS = " ".join(f'xmlns:{k}="urn:oasis:names:tc:opendocument:xmlns:{v}:1.0"' for k, v in
              (("office", "office"), ("table", "table"), ("text", "text"), ("draw", "drawing"), ("style", "style"),
               ("svg", "svg-compatible"), ("fo", "xsl-fo-compatible"))) + ' xmlns:xlink="http://www.w3.org/1999/xlink"'


def png(width: int = 96, height: int = 48) -> bytes:
    out = io.BytesIO()
    PIL.new("RGB", (width, height), "red").save(out, "PNG")
    return out.getvalue()


def image(href: str = "Pictures/a.png") -> str:
    return f'<draw:image xlink:href="{href}" xlink:type="simple"/>'


def frame(x=10, y=5, w=72, h=36, more: str = "", inner: str | None = None) -> str:
    return (f'<draw:frame svg:x="{x}pt" svg:y="{y}pt" svg:width="{w}pt" svg:height="{h}pt" {more}>'
            f'{image() if inner is None else inner}</draw:frame>')


def made(tmp_path, cell: str = "", shapes: str = "", styles: str = "", files: dict | None = None, before: str = ""):
    """An .ods of 100 pt columns and 20 pt rows; `cell` is inside C2."""
    before = before or '<table:table-cell table:number-columns-repeated="2"/>'
    content = (f'<office:document-content {NS}><office:automatic-styles>'
               '<style:style style:name="co" style:family="table-column"><style:table-column-properties style:column-width="100pt"/></style:style>'
               '<style:style style:name="ro" style:family="table-row"><style:table-row-properties style:row-height="20pt"/></style:style>'
               f'{styles}</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S">'
               + (f"<table:shapes>{shapes}</table:shapes>" if shapes else "")
               + '<table:table-column table:style-name="co" table:number-columns-repeated="8"/>'
               '<table:table-row table:style-name="ro"><table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell></table:table-row>'
               f'<table:table-row table:style-name="ro">{before}<table:table-cell>{cell}</table:table-cell></table:table-row>'
               + '<table:table-row table:style-name="ro" table:number-rows-repeated="6"><table:table-cell/></table:table-row>'
               "</table:table></office:spreadsheet></office:body></office:document-content>")
    path = tmp_path / "a.ods"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", content)
        for name, data in ({"Pictures/a.png": png()} if files is None else files).items():
            z.writestr(name, data)
    return path


def read(tmp_path, **more):
    wb = sheet.read(made(tmp_path, **more))
    return wb, wb.sheets[0].drawings


def test_a_picture_in_a_cell_stands_where_the_cell_and_its_offsets_say(tmp_path):
    wb, (d,) = read(tmp_path, cell=frame())
    assert (d.kind, d.start, d.size, d.end) == ("picture", (1, 5.0, 2, 10.0), (72.0, 36.0), None)
    assert wb.pictures[d.part] == png() and not wb.lost


def test_repeated_cells_before_the_anchor_are_counted(tmp_path):
    _wb, (d,) = read(tmp_path, cell=frame(), before='<table:table-cell table:number-columns-repeated="5"/>')
    assert d.start[2] == 5


def test_a_picture_that_ends_where_its_cells_say_moves_with_them(tmp_path):
    _wb, (d,) = read(tmp_path, cell=frame(more='table:end-cell-address="S.C4" table:end-x="82pt" table:end-y="1pt"'))
    assert d.end == (3, 1.0, 2, 82.0) and d.size is None


def test_end_cells_that_disagree_with_the_size_leave_the_size(tmp_path):
    _wb, (d,) = read(tmp_path, cell=frame(more='table:end-cell-address="S.H9" table:end-x="1pt" table:end-y="1pt"'))
    assert d.end is None and d.size == (72.0, 36.0)


def test_a_picture_of_the_sheets_shapes_stands_on_the_cell_under_it(tmp_path):
    _wb, (d,) = read(tmp_path, shapes=frame(x=230, y=50))
    assert d.start == (2, 10.0, 2, 30.0) and d.size == (72.0, 36.0)


GR = '<style:style style:name="{0}" style:family="graphic" {2}><style:graphic-properties {1}/></style:style>'


def test_a_cropped_picture_has_its_shares(tmp_path):
    # 96 x 48 pixels at 96 dpi: 72 x 36 pt
    styles = GR.format("g", 'fo:clip="rect(9pt, 18pt, 0pt, 0pt)"', "")
    _wb, (d,) = read(tmp_path, cell=frame(more='draw:style-name="g"'), styles=styles)
    rect = d.shape.sp.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect")
    assert d.kind == "shape" and rect.attrib == {"t": "25000", "r": "25000", "b": "0", "l": "0"}


@pytest.mark.parametrize("clip", ["rect(0pt, 0pt, 0pt, 0pt)", "auto"])
def test_a_crop_of_nothing_is_a_whole_picture(tmp_path, clip):
    _wb, (d,) = read(tmp_path, cell=frame(more='draw:style-name="g"'), styles=GR.format("g", f'fo:clip="{clip}"', ""))
    assert d.kind == "picture"


def test_a_crop_that_takes_everything_is_drawn_whole_and_named(tmp_path):
    styles = GR.format("g", 'fo:clip="rect(30pt, 0pt, 30pt, 0pt)"', "")
    wb, (d,) = read(tmp_path, cell=frame(more='draw:style-name="g"'), styles=styles)
    assert d.kind == "picture" and wb.lost["Cropped pictures drawn whole"] == 1


def test_a_style_takes_what_its_parent_says_and_mirrors(tmp_path):
    styles = GR.format("base", 'style:mirror="horizontal"', "") + GR.format("g", "", 'style:parent-style-name="base"')
    _wb, (d,) = read(tmp_path, cell=frame(more='draw:style-name="g"'), styles=styles)
    assert d.shape.flipped("flipH") and not d.shape.flipped("flipV")


def test_a_picture_on_its_side_has_the_anchor_that_covers_it(tmp_path):
    # 72 x 36 pt turned a quarter: it covers 36 x 72 pt about the same middle
    turned = ('<draw:frame svg:width="72pt" svg:height="36pt" draw:transform="rotate(-1.5707963267949) translate(60pt 10pt)">'
              f"{image()}</draw:frame>")
    _wb, (d,) = read(tmp_path, shapes=turned)
    assert d.size is None and d.end == (4, pytest.approx(2.0), 0, pytest.approx(60.0))
    assert d.inside == pytest.approx((-0.5, 0.25, 2.0, 0.5))
    assert d.start == (0, pytest.approx(10.0), 0, pytest.approx(24.0))
    sheet.write(sheet.read(tmp_path / "a.ods"), tmp_path / "a.xlsx")
    back, = sheet.read(tmp_path / "a.xlsx").sheets[0].drawings
    assert back.inside == pytest.approx((-0.5, 0.25, 2.0, 0.5), abs=1e-3)


def test_a_turned_picture_keeps_its_angle(tmp_path):
    turned = ('<draw:frame svg:width="72pt" svg:height="36pt" draw:transform="rotate(-0.5235987755983) translate(100pt 40pt)">'
              f"{image()}</draw:frame>")
    _wb, (d,) = read(tmp_path, shapes=turned)
    xfrm = d.shape.sp.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
    assert xfrm.get("rot") == "1800000" and d.inside is None


def test_a_link_round_a_picture_and_a_group(tmp_path):
    cell = f'<draw:a xlink:href="https://example.org/p"><draw:g>{frame()}</draw:g></draw:a>{frame(y=1)}'
    _wb, (one, two) = read(tmp_path, cell=cell)
    assert {one.link, two.link} == {"https://example.org/p", None}


def test_pictures_are_stacked_in_their_order(tmp_path):
    files = {"Pictures/a.png": png(), "Pictures/b.png": png(8, 8)}
    cell = frame(more='draw:z-index="5"') + frame(inner=image("Pictures/b.png"), more='draw:z-index="1"')
    _wb, drawn = read(tmp_path, cell=cell, files=files)
    assert [d.part for d in drawn] == ["Pictures/b.png", "Pictures/a.png"]


def test_a_bitmap_is_taken_before_its_svg(tmp_path):
    files = {"Pictures/a.svg": b"<svg xmlns='http://www.w3.org/2000/svg'/>", "Pictures/a.png": png()}
    _wb, (d,) = read(tmp_path, cell=frame(inner=image("Pictures/a.svg") + image()), files=files)
    assert d.part == "Pictures/a.png"


def test_a_picture_written_into_the_content(tmp_path):
    inner = f"<draw:image><office:binary-data>{base64.b64encode(png()).decode()}</office:binary-data></draw:image>"
    wb, (d,) = read(tmp_path, cell=frame(inner=inner), files={})
    assert wb.pictures[d.part] == png()


@pytest.mark.parametrize("inner", [
    image("Pictures/missing.png"), image("https://example.org/a.png"), image("../a.png"), image(""),
    image("Pictures/junk.png"), "<draw:image><office:binary-data>!!!not base64</office:binary-data></draw:image>",
])
def test_a_picture_that_cannot_be_read_is_named_and_never_raises(tmp_path, inner):
    wb, drawn = read(tmp_path, cell=frame(inner=inner), files={"Pictures/junk.png": b"not a picture", "../a.png": png()})
    assert drawn == [] and wb.lost[odspictures.MISSING] == 1
    assert officeport.convert(tmp_path / "a.ods", tmp_path / "a.pdf")["pages"] == 1


@pytest.mark.parametrize("more", [{"w": 0}, {"w": -4}, {"w": "1e400"}, {"h": 0}, {"w": 1e9}])
def test_a_frame_with_no_sensible_size_is_named(tmp_path, more):
    _wb, drawn = read(tmp_path, cell=frame(**more))
    assert drawn == []


def test_a_damaged_transform_and_z_index_raise_nothing(tmp_path):
    cell = frame(more='draw:transform="rotate(x) matrix(1) translate()" draw:z-index="top"')
    _wb, drawn = read(tmp_path, cell=cell)
    assert len(drawn) <= 1


def test_an_object_and_a_shape_are_no_more_pictures_than_they_hold(tmp_path):
    chart = '<draw:object xlink:href="./Object 1"/>' + image()
    cell = frame(inner=chart) + '<draw:rect svg:width="4pt" svg:height="4pt"/>' + frame(inner="<draw:text-box/>")
    wb, drawn = read(tmp_path, cell=cell)
    assert [d.kind for d in drawn] == ["picture", "shape", "shape"]  # the object's stand-in, the rectangle and the box
    assert wb.lost[odspictures.REPLACED] == 1


def test_a_comment_is_no_drawing(tmp_path):
    wb, drawn = read(tmp_path, cell="<office:annotation><text:p>hello</text:p></office:annotation><text:p>b</text:p>" + frame())
    assert len(drawn) == 1 and not wb.lost


def test_more_pictures_than_a_sheet_may_hold(tmp_path, monkeypatch):
    monkeypatch.setattr(odspictures, "MAX_DRAWINGS", 2)
    wb, drawn = read(tmp_path, cell=frame() * 3)
    assert len(drawn) == 2 and wb.unprinted == 1


def test_it_goes_on_to_xlsx_ods_and_pdf(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    wb = sheet.read(made(tmp_path, cell=frame()))
    for ext in ("xlsx", "ods"):
        sheet.write(wb, tmp_path / f"b.{ext}")
        d, = sheet.read(tmp_path / f"b.{ext}").sheets[0].drawings
        assert d.start[0] == 1 and d.start[2] == 2
    officeport.convert(tmp_path / "a.ods", tmp_path / "a.pdf")
    page = pdfium.PdfDocument(tmp_path / "a.pdf")[0]
    assert sum(o.type == 3 for o in page.get_objects()) == 1


def test_a_sheet_of_nothing_but_a_picture_has_a_page(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    path = made(tmp_path, shapes=frame())
    officeport.convert(path, tmp_path / "a.pdf")
    assert sum(o.type == 3 for o in pdfium.PdfDocument(tmp_path / "a.pdf")[0].get_objects()) == 1
