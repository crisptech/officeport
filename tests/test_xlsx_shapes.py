# SPDX-License-Identifier: MIT OR Apache-2.0
"""Shapes, text boxes, lines, groups and cropped pictures over the cells of .xlsx workbooks."""

from __future__ import annotations

import io
import zipfile

import pytest
from test_sheet_charts import workbook

import officeport

pdfium = pytest.importorskip("pypdfium2")
Image = pytest.importorskip("PIL.Image")

XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RED, GREEN, BLUE, WHITE = (255, 0, 0), (0, 255, 0), (0, 0, 255), (255, 255, 255)


def fill(color: str = "FF0000") -> str:
    return f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'


def xfrm(x: float, y: float, w: float, h: float, more: str = "", tag: str = "a:xfrm", inner: str = "") -> str:
    x, y, w, h = (round(v * 12700) for v in (x, y, w, h))
    return f'<{tag}{more}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/>{inner}</{tag}>'


def sp(place: str, look: str = "", preset: str = "rect", text: str = "", style: str = "", tag: str = "sp", name: str = "") -> str:
    return (f'<xdr:{tag}><xdr:nvSpPr><xdr:cNvPr id="2" name="s"{name}/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{place}<a:prstGeom prst="{preset}">'
            f'<a:avLst/></a:prstGeom>{look or fill() + "<a:ln><a:noFill/></a:ln>"}</xdr:spPr>{style}{text}</xdr:{tag}>')


def group(x: float, y: float, w: float, h: float, child: tuple, *members: str, more: str = "") -> str:
    cx, cy, cw, ch = child
    inner = f'<a:chOff x="{round(cx * 12700)}" y="{round(cy * 12700)}"/><a:chExt cx="{round(cw * 12700)}" cy="{round(ch * 12700)}"/>'
    return (f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="g"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>'
            f'{xfrm(x, y, w, h, more, inner=inner)}</xdr:grpSpPr>{"".join(members)}</xdr:grpSp>')


def at(x: float, y: float, w: float, h: float, what: str, prints: str = "") -> str:
    x, y, w, h = (round(v * 12700) for v in (x, y, w, h))
    return (f'<xdr:absoluteAnchor><xdr:pos x="{x}" y="{y}"/><xdr:ext cx="{w}" cy="{h}"/>{what}<xdr:clientData{prints}/></xdr:absoluteAnchor>')


def over(row: int, col: int, row2: int, col2: int, what: str) -> str:
    def marker(tag: str, r: int, c: int) -> str:
        return f"<xdr:{tag}><xdr:col>{c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>"
    return f'<xdr:twoCellAnchor>{marker("from", row, col)}{marker("to", row2, col2)}{what}<xdr:clientData/></xdr:twoCellAnchor>'


def drawn(tmp_path, *anchors: str, picture: bytes | None = None):
    """A workbook with these drawings over its cells."""
    wb, ws = workbook(1)
    ws["J40"] = "."  # the page's far corner
    wb.save(tmp_path / "plain.xlsx")
    with zipfile.ZipFile(tmp_path / "plain.xlsx") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(
        b"</worksheet>", f'<drawing xmlns:r="{REL}" r:id="rId1"/></worksheet>'.encode())
    head = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = f'{head}<Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>'.encode()
    parts["xl/drawings/_rels/drawing1.xml.rels"] = (
        f'{head}<Relationship Id="rId1" Type="{REL}/image" Target="../media/p.png"/>'
        f'<Relationship Id="rId2" Type="{REL}/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>').encode()
    parts["xl/drawings/drawing1.xml"] = f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{MAIN}" xmlns:r="{REL}">{"".join(anchors)}</xdr:wsDr>'.encode()
    kinds = b'<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"</Types>", kinds)
    if picture is not None:
        parts["xl/media/p.png"] = picture
    path = tmp_path / "shapes.xlsx"
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


class Page:
    """The first page in pixels, two to a point; places count from the sheet's corner."""

    def __init__(self, path):
        out = path.with_suffix(".pdf")
        self.report = officeport.convert(path, out)["unsupported"]
        self.page = pdfium.PdfDocument(out)[0]
        self.image = self.page.render(scale=2).to_pil().convert("RGB")

    def at(self, *places) -> list:
        return [self.image.getpixel((round((x + LEFT) * 2), round((y + TOP) * 2))) for x, y in places]

    def words(self, text: str) -> tuple:
        """Where a text begins (from the sheet's corner) and where it ends."""
        words = self.page.get_textpage()
        k = words.get_text_range().index(text)
        high = self.page.get_height()
        (left, low, _r, _t), (_l, _b, right, _u) = words.get_charbox(k), words.get_charbox(k + len(text) - 1)
        return left - LEFT, high - low - TOP, right - LEFT


def body(text: str, about: str = "", para: str = "", run: str = ">", listed: str = "") -> str:
    return (f'<xdr:txBody><a:bodyPr {about}/><a:lstStyle>{listed}</a:lstStyle><a:p><a:pPr{para}/><a:r><a:rPr{run}</a:rPr>'
            f'<a:t>{text}</a:t></a:r></a:p></xdr:txBody>')


def png(*quarters: tuple) -> bytes:
    """A picture of four coloured quarters: top left, top right, bottom left, bottom right."""
    im = Image.new("RGB", (40, 40))
    for k, color in enumerate(quarters):
        im.paste(color, (20 * (k % 2), 20 * (k // 2), 20 * (k % 2) + 20, 20 * (k // 2) + 20))
    out = io.BytesIO()
    im.save(out, "PNG")
    return out.getvalue()


def pic(place: str, crop: str = "") -> str:
    return (f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="5" name="p"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/>{crop}'
            f'<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{place}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>')


LEFT, TOP = 54.0, 72.0  # the margins openpyxl writes
FOUR = (RED, GREEN, BLUE, WHITE)
TURN = ' rot="5400000"'


def test_a_shape_stands_where_its_anchor_says(tmp_path):
    page = Page(drawn(tmp_path, at(100, 50, 80, 40, sp(xfrm(0, 0, 80, 40), preset="ellipse")),
                      at(200, 50, 60, 40, sp(xfrm(0, 0, 60, 40), '<a:ln w="50800">' + fill("0000FF") + "</a:ln>", preset="line", tag="cxnSp"))))
    assert page.at((140, 70), (102, 70), (102, 52), (178, 88)) == [RED, RED, WHITE, WHITE]
    assert page.at((230, 70), (205, 85), (255, 55)) == [BLUE, WHITE, WHITE]
    assert not page.report


def test_a_shape_on_a_page_that_is_scaled_is_scaled_in_its_place(tmp_path):
    path = drawn(tmp_path, at(100, 50, 80, 40, sp(xfrm(0, 0, 80, 40), text=body("Half"))),
                 at(100, 150, 80, 80, sp(xfrm(0, 0, 80, 80, ' rot="10800000"'), text=body("Turned"))))
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"]
    parts["xl/worksheets/sheet1.xml"] = sheet.replace(b"<drawing ", b'<pageSetup scale="50"/><drawing ')
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    page = Page(path)
    assert page.at((52, 27), (88, 43), (48, 27), (92, 43), (70, 49)) == [RED, RED, WHITE, WHITE, WHITE]
    x, y, end = page.words("Turned")
    assert end < x < 90 and x == pytest.approx(83.8, abs=0.5) and 105 < y < 114  # from the lower right corner to the left
    assert page.words("Half")[0] == pytest.approx(53.6, abs=1)


def test_a_turned_shape_lies_over_the_cells_its_anchor_names(tmp_path):
    page = Page(drawn(tmp_path, over(8, 5, 18, 6, sp(xfrm(0, 0, 150, 50, TURN), preset="rightArrow", text=body("Down")))))
    arrow = [(x, y) for x in range(200, 360) for y in range(60, 340) if page.at((x, y)) == [RED]]
    left, right, top, foot = min(x for x, _ in arrow), max(x for x, _ in arrow), min(y for _, y in arrow), max(y for _, y in arrow)
    assert (left, right) == (pytest.approx(259, abs=2), pytest.approx(309, abs=2)) and foot - top == pytest.approx(151, abs=3)
    assert top == pytest.approx(121, abs=2)
    assert sum(1 for _x, y in arrow if y == foot - 24) > sum(1 for _x, y in arrow if y == top + 24)  # its head is below
    x, y, _ = page.words("Down")
    assert left < x < right and top < y < top + 30  # the text begins at the tail and runs with it


def test_only_cells_name_the_box_a_turned_shape_covers(tmp_path):
    page = Page(drawn(tmp_path, at(100, 100, 100, 40, sp(xfrm(0, 0, 100, 40, TURN))), over(20, 1, 30, 2, sp(xfrm(0, 0, 150, 50, ' rot="16200000"')))))
    assert page.at((150, 72), (150, 168), (133, 120), (110, 120)) == [RED, RED, RED, WHITE]  # a stated place is the shape's before it is turned
    assert page.at((77, 310), (77, 445), (40, 380), (115, 380)) == [RED, RED, WHITE, WHITE]


@pytest.mark.parametrize("way", ["vert", "vert270"])
def test_text_set_down_or_up_a_shape(tmp_path, way):
    about = f'vert="{way}" lIns="0" tIns="0" rIns="0" bIns="0"'
    page = Page(drawn(tmp_path, at(100, 100, 100, 200, sp(xfrm(0, 0, 100, 200), text=body("Along", about))),
                      at(300, 100, 100, 200, sp(xfrm(0, 0, 100, 200), text=body("Along", about.replace('lIns="0"', f'lIns="{20 * 12700}"').replace('rIns="0"', f'rIns="{40 * 12700}"'))))))
    boxes = page.page.get_textpage()
    text = boxes.get_text_range()
    first, second = text.index("Along"), text.rindex("Along")
    high = page.page.get_height()

    def middle(k: int) -> tuple:
        left, low, right, top = boxes.get_charbox(k)
        return (left + right) / 2 - LEFT, high - (low + top) / 2 - TOP
    a, last, b = middle(first), middle(first + 4), middle(second)
    assert abs(a[0] - (193 if way == "vert" else 107)) < 5 and abs(a[1] - (103 if way == "vert" else 297)) < 6
    assert (last[1] > a[1] + 15) if way == "vert" else (last[1] < a[1] - 15)
    assert b[0] - a[0] == pytest.approx(200 + (-40 if way == "vert" else 20), abs=0.5) and b[1] == pytest.approx(a[1], abs=0.5)


def test_text_takes_its_side_its_font_and_the_theme(tmp_path):
    style = '<xdr:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"><a:srgbClr val="00FF00"/></a:fontRef></xdr:style>'
    listed = '<a:lvl1pPr algn="r"><a:defRPr sz="2000" i="1"/></a:lvl1pPr>'
    run = ' sz="1450" b="1" u="sng" strike="sngStrike" baseline="30000">' + fill("0000FF") + '<a:latin typeface="Arial"/>'
    path = drawn(tmp_path, at(0, 100, 200, 60, sp(xfrm(0, 0, 200, 60), text=body("a", 'anchor="b"', ' algn="ctr"', run, listed), style=style)),
                 at(0, 200, 200, 60, sp(xfrm(0, 0, 200, 60), text=body("b", 'anchor="ctr" wrap="none"', listed=listed), style=style)),
                 at(0, 300, 200, 60, sp(xfrm(0, 0, 200, 60), text=body("c", 'lIns="0" tIns="12700"'))))
    a, b, c = (d.words for d in officeport.sheet.read(path).sheets[0].drawings)
    (((text, font),), side), = a.paragraphs
    assert (text, side, a.down, a.wrap) == ("a", "center", "bottom", True)
    assert (font.name, font.size, font.bold, font.italic, font.underline, font.strike, font.vert, font.color) == (
        "Arial", 14.5, True, True, "single", True, "superscript", "0000FF")
    (((_t, font),), side), = b.paragraphs
    assert (font.name, font.size, font.bold, font.color, side, b.down, b.wrap) == ("Calibri", 20.0, False, "00FF00", "right", "center", False)
    (((_t, font),), side), = c.paragraphs
    assert (font.size, font.color, side, c.down) == (11.0, None, "left", "top") and c.insets == (0.0, 1.0, 7.2, 3.6)


def test_lines_fields_and_breaks_of_a_text(tmp_path):
    text = ('<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>one</a:t></a:r><a:br/><a:fld id="{0}" type="TxLink"><a:t>two</a:t></a:fld></a:p><a:p/>'
            '<a:p><a:r><a:t>three</a:t></a:r></a:p></xdr:txBody>')
    words = officeport.sheet.read(drawn(tmp_path, at(0, 100, 200, 90, sp(xfrm(0, 0, 200, 90), text=text)))).sheets[0].drawings[0].words
    assert [[t for t, _f in runs] for runs, _side in words.paragraphs] == [["one"], ["two"], [], ["three"]]


def test_the_text_of_a_round_shape_keeps_inside_its_outline(tmp_path):
    words = officeport.sheet.read(drawn(tmp_path, at(0, 100, 200, 100, sp(xfrm(0, 0, 200, 100), preset="ellipse", text=body("a"))))).sheets[0].drawings[0].words
    assert words.insets == pytest.approx((7.2 + 29.29, 3.6 + 14.64, 7.2 + 29.29, 3.6 + 14.64), abs=0.01)


def test_the_members_of_groups_stand_in_their_places(tmp_path):
    inner = group(60, 0, 60, 80, (500, 700, 30, 40), sp(xfrm(500, 720, 30, 20), fill("0000FF") + "<a:ln><a:noFill/></a:ln>"))
    page = Page(drawn(tmp_path, at(100, 100, 240, 160, group(100, 100, 240, 160, (0, 0, 120, 80), sp(xfrm(0, 0, 40, 80)), inner))))
    assert page.at((102, 102), (178, 258), (182, 150), (222, 182), (338, 258), (222, 178), (345, 250), (330, 264)) == [
        RED, RED, WHITE, BLUE, BLUE, WHITE, WHITE, WHITE]
    assert not page.report


def test_groups_in_groups_without_end_are_named(tmp_path):
    deep = sp(xfrm(0, 0, 10, 10))
    for _ in range(12):
        deep = group(0, 0, 10, 10, (0, 0, 10, 10), deep)
    book = officeport.sheet.read(drawn(tmp_path, at(100, 100, 100, 100, deep)))
    assert not book.sheets[0].drawings and book.lost["Groups of drawings that can't be read left out"] == 1


def test_groups_that_are_turned_or_say_no_place(tmp_path):
    bad = '<xdr:grpSp><xdr:nvGrpSpPr/><xdr:grpSpPr/></xdr:grpSp>'
    page = Page(drawn(tmp_path, at(100, 100, 100, 100, group(100, 100, 100, 100, (0, 0, 10, 10), sp(xfrm(0, 0, 10, 10)), more=TURN)), at(0, 0, 10, 10, bad)))
    assert page.at((150, 150)) == [RED]
    assert page.report == {"Turned groups of drawings over cells drawn upright": 1, "Groups of drawings that can't be read left out": 1}


def test_pictures_are_cropped_and_turned(tmp_path):
    page = Page(drawn(tmp_path, at(100, 100, 60, 60, pic(xfrm(0, 0, 60, 60))), at(200, 100, 60, 60, pic(xfrm(0, 0, 60, 60), '<a:srcRect l="50000" b="50000"/>')),
                      at(300, 100, 60, 60, pic(xfrm(0, 0, 60, 60, TURN))), picture=png(*FOUR)))
    assert page.at((115, 115), (145, 115), (115, 145)) == [RED, GREEN, BLUE]
    assert page.at((215, 115), (245, 145)) == [GREEN, GREEN]
    assert page.at((345, 115), (345, 145), (315, 115)) == [RED, GREEN, BLUE]


def test_what_is_hidden_or_does_not_print_is_left_out(tmp_path):
    shape = sp(xfrm(0, 0, 40, 40))
    page = Page(drawn(tmp_path, at(100, 100, 40, 40, sp(xfrm(0, 0, 40, 40), name=' hidden="1"')), at(200, 100, 40, 40, shape, ' fPrintsWithSheet="0"'),
                      at(300, 100, 40, 40, shape, ' fPrintsWithSheet="1"')))
    assert page.at((120, 120), (220, 120), (320, 120)) == [WHITE, WHITE, RED] and not page.report


def test_a_shape_keeps_its_link_and_newer_drawings_are_named(tmp_path):
    shape = sp(xfrm(0, 0, 40, 40)).replace('name="s"/>', 'name="s"><a:hlinkClick r:id="rId2"/></xdr:cNvPr>')
    newer = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"/>'
    path = drawn(tmp_path, at(100, 100, 40, 40, shape), at(200, 100, 40, 40, newer))
    book = officeport.sheet.read(path)
    assert book.sheets[0].drawings[0].link == "https://example.org/"
    assert book.lost["Drawings of a newer kind over cells left out"] == 1
