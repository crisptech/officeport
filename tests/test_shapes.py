"""Shapes, groups, text boxes and WordArt in Word, OpenDocument and RTF files, as the finished page shows them: colours at
points of the page (72 to the inch), so what is tested is the drawing, not how it is held."""

import zipfile

import pypdfium2 as pdfium
import pytest
import typeport
from docmake import DocMake
from fixtures import para, write_docx
from pptmake import fopt, group, points, segments, sp

import officeport
from officeport import doc, docx, guides, ppt, rtf
from officeport.model import held, inside

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
VML = ('xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
       'xmlns:w10="urn:schemas-microsoft-com:office:word"')
RED, GREEN, BLUE, WHITE = (255, 0, 0), (0, 255, 0), (0, 0, 255), (255, 255, 255)


@pytest.fixture(autouse=True)
def arial():
    if typeport.find_font("Arial") is None:
        pytest.skip("Arial is not installed")


class Page:
    """The first page of a document as it is drawn, 4 pixels to a point."""

    def __init__(self, path):
        out = path.with_name(path.stem + "-" + path.suffix[1:] + ".pdf")
        self.report = officeport.convert(path, out)
        self.pdf = pdfium.PdfDocument(out)
        self.image = self.pdf[0].render(scale=4).to_pil().convert("RGB")

    def at(self, *spots) -> list:
        return [self.image.getpixel((round(x * 4), round(y * 4))) for x, y in spots]

    def words(self) -> list:
        """(text, left, top, right, bottom) of each run of text on the page."""
        text, height = self.pdf[0].get_textpage(), self.pdf[0].get_height()
        out = []
        for k in range(text.count_rects()):
            left, bottom, right, top = text.get_rect(k)
            out.append((text.get_text_bounded(left, bottom, right, top).strip(), left, height - top, right, height - bottom))
        return out


# --- the newer drawings (.docx) -----------------------------------------------------------------------------------------

def solid(rgb: str) -> str:
    return f'<a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill>'


def wsp(geometry: str, w: float, h: float, fill: str = solid("FF0000"), adj: str = "", xfrm: str = "", x: float = 0, y: float = 0,
        box: str = "", body: str = "<wps:bodyPr/>") -> str:
    return (f'<wps:wsp xmlns:wps="{WPS}"><wps:spPr><a:xfrm {xfrm}><a:off x="{round(x * 12700)}" y="{round(y * 12700)}"/>'
            f'<a:ext cx="{round(w * 12700)}" cy="{round(h * 12700)}"/></a:xfrm><a:prstGeom prst="{geometry}"><a:avLst>{adj}</a:avLst>'
            f'</a:prstGeom>{fill}</wps:spPr>' + (f"<wps:txbx><w:txbxContent>{box}</w:txbxContent></wps:txbx>" if box else "") +
            f"{body}</wps:wsp>")


def anchored(inner: str, w: float, h: float, x: float = 100, y: float = 100, uri: str = WPS) -> str:
    return (f'<w:p><w:r><w:drawing><wp:anchor behindDoc="0" xmlns:a="{A}"><wp:positionH relativeFrom="page"><wp:posOffset>'
            f'{round(x * 12700)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>{round(y * 12700)}'
            f'</wp:posOffset></wp:positionV><wp:extent cx="{round(w * 12700)}" cy="{round(h * 12700)}"/><wp:wrapNone/><a:graphic>'
            f'<a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>')


def grouped(*members: str, w: float = 200, h: float = 100, space: tuple = (0, 0, 200, 100), xfrm: str = "") -> str:
    cx, cy, cw, ch = (round(v * 12700) for v in space)
    return (f'<wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm {xfrm}><a:off x="0" y="0"/><a:ext cx="{round(w * 12700)}" '
            f'cy="{round(h * 12700)}"/><a:chOff x="{cx}" y="{cy}"/><a:chExt cx="{cw}" cy="{ch}"/></a:xfrm></wpg:grpSpPr>'
            + "".join(members) + "</wpg:wgp>")


GUIDES = '<a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val 50000"/>'


def test_an_arrow_is_drawn_with_its_adjustments_and_turned_over(tmp_path):
    # 100 by 50: the head is half the height long (25), the shaft half as high (12.5 to 37.5)
    plain = Page(write_docx(tmp_path / "a.docx", anchored(wsp("rightArrow", 100, 50, adj=GUIDES), 100, 50)))
    assert plain.at((103, 125), (103, 103), (173, 108), (177, 108)) == [RED, WHITE, WHITE, RED]
    over = Page(write_docx(tmp_path / "b.docx", anchored(wsp("rightArrow", 100, 50, adj=GUIDES, xfrm='flipH="1"'), 100, 50)))
    assert over.at((197, 125), (197, 103), (127, 108), (123, 108)) == [RED, WHITE, WHITE, RED]


def test_a_turned_shape_stands_round_its_middle(tmp_path):
    page = Page(write_docx(tmp_path / "a.docx", anchored(wsp("rect", 100, 20, xfrm='rot="5400000"'), 100, 20)))
    assert page.at((150, 62), (150, 158), (105, 110), (195, 110)) == [RED, RED, WHITE, WHITE]


def test_a_groups_members_stand_where_its_own_measure_puts_them(tmp_path):
    inner = grouped(wsp("rect", 100, 100, x=1000, y=500), wsp("ellipse", 100, 100, solid("0000FF"), x=1300, y=500),
                    space=(1000, 500, 400, 100), h=50)
    page = Page(write_docx(tmp_path / "a.docx", anchored(inner, 200, 50, uri=WPG)))
    # half as big: a square at 100-150 and a circle at 250-300
    assert page.at((102, 102), (148, 148), (152, 125), (275, 125), (251, 101)) == [RED, RED, WHITE, BLUE, WHITE]


def test_a_flipped_group_mirrors_its_members_and_where_they_stand(tmp_path):
    inner = grouped(wsp("rtTriangle", 50, 50), w=100, h=50, space=(0, 0, 100, 50), xfrm='flipH="1"')
    page = Page(write_docx(tmp_path / "a.docx", anchored(inner, 100, 50, uri=WPG)))
    # the right angle was at the lower left of 100-150; now it is at the lower right of 150-200
    assert page.at((197, 147), (155, 105), (103, 147)) == [RED, WHITE, WHITE]


def test_a_text_box_has_its_fill_and_its_text_inside_the_insets(tmp_path):
    body = '<wps:bodyPr lIns="254000" tIns="127000" anchor="b"/>'
    page = Page(write_docx(tmp_path / "a.docx", anchored(wsp("rect", 150, 80, solid("00FF00"), box=para("Inside"), body=body), 150, 80)))
    ((text, left, _top, right, bottom),) = page.words()
    assert text == "Inside" and left == pytest.approx(120.0, abs=1.5) and right < 170
    assert 165 < bottom < 180 and page.at((105, 105), (245, 175)) == [GREEN, GREEN]


@pytest.mark.parametrize(("vert", "upward"), [("vert", False), ("vert270", True)])
def test_text_on_its_side_runs_down_or_up(tmp_path, vert, upward):
    inner = wsp("rect", 60, 200, box=para("Sideways words"), body=f'<wps:bodyPr vert="{vert}"/>')
    page = Page(write_docx(tmp_path / "a.docx", anchored(inner, 60, 200)))
    text = page.pdf[0].get_textpage()
    first, last = text.get_charbox(0), text.get_charbox(13)
    assert abs(first[0] - last[0]) < 6 and (last[1] > first[3]) == upward


def test_text_that_does_not_wrap_stays_on_one_line(tmp_path):
    words = "one two three four five six"
    wide = [len({round(w[4]) for w in Page(write_docx(tmp_path / f"{wrap}.docx", anchored(
        wsp("rect", 60, 60, box=para(words), body=f'<wps:bodyPr wrap="{wrap}"/>'), 60, 60))).words()}) for wrap in ("none", "square")]
    assert wide[0] == 1 and wide[1] >= 3


# --- the older drawings (VML) -------------------------------------------------------------------------------------------

def pict(shape: str) -> str:
    return f"<w:p><w:r><w:pict {VML}>{shape}</w:pict></w:r></w:p>"


def style(x: float, y: float, w: float, h: float, more: str = "") -> str:
    return (f"position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{w}pt;height:{h}pt;z-index:1;"
            f"mso-position-horizontal-relative:page;mso-position-vertical-relative:page{more}")


def test_a_vml_path_with_formulas_follows_its_adjustment(tmp_path):
    kind = ('<v:shapetype id="_x0000_t700" coordsize="21600,21600" adj="5400" path="m@0,l21600,,21600,21600@0,21600xe"><v:formulas>'
            '<v:f eqn="val #0"/></v:formulas></v:shapetype>')
    page = Page(write_docx(tmp_path / "a.docx", pict(
        kind + f'<v:shape type="#_x0000_t700" adj="10800" style="{style(100, 100, 100, 50)}" fillcolor="red" stroked="f"/>')))
    assert page.at((147, 125), (153, 125), (197, 125)) == [WHITE, RED, RED]  # half, not the type's quarter


def test_a_numbered_vml_shape_without_its_outline_is_drawn_from_the_number(tmp_path):
    page = Page(write_docx(tmp_path / "a.docx", pict(
        f'<v:shape type="#_x0000_t13" adj="16200,5400" style="{style(100, 100, 100, 50)}" fillcolor="#f00" stroked="f"/>')))
    assert page.at((103, 125), (103, 103), (173, 105), (177, 105)) == [RED, WHITE, WHITE, RED]


def test_a_vml_text_box_and_line_and_group(tmp_path):
    box = (f'<v:rect style="{style(100, 100, 120, 40)}" fillcolor="lime" stroked="f"><v:textbox inset="10pt,5pt,0,0"><w:txbxContent>'
           f'{para("Old box")}</w:txbxContent></v:textbox></v:rect>')
    group_ = (f'<v:group style="{style(300, 100, 100, 50)}" coordorigin="1000,2000" coordsize="200,100"><v:rect fillcolor="blue" '
              'stroked="f" style="position:absolute;left:1000;top:2000;width:100;height:100"/><v:line from="1100,2050" to="1200,2050" '
              'strokecolor="red" strokeweight="4pt"/></v:group>')
    page = Page(write_docx(tmp_path / "a.docx", pict(box) + pict(group_)))
    ((text, left, top, *_),) = page.words()
    assert text == "Old box" and left == pytest.approx(110, abs=1.5) and 104 < top < 112
    assert page.at((102, 102), (302, 102), (348, 148), (375, 125), (375, 110)) == [GREEN, BLUE, BLUE, RED, WHITE]


def test_a_vml_watermark_is_stretched_over_its_box_and_see_through(tmp_path):
    page = Page(write_docx(tmp_path / "a.docx", pict(
        f'<v:shape type="#_x0000_t136" style="{style(100, 200, 300, 100)}" fillcolor="red" stroked="f"><v:fill opacity=".5"/>'
        '<v:textpath style="font-family:&quot;Arial&quot;" string="IIII"/></v:shape>')))
    colors = {page.image.getpixel((x, 1000)) for x in range(400, 1600)}
    assert any(c[0] == 255 and 120 <= c[1] <= 135 for c in colors) and RED not in colors  # half red over white
    painted = [x / 4 for x in range(200, 2000) if page.image.getpixel((x, 1000)) != WHITE]
    assert 100 <= min(painted) < 130 and 370 < max(painted) <= 400
    assert abs(min(painted) - 100 - (400 - max(painted))) < 3


def test_a_shapes_text_that_is_not_drawn_is_kept_for_the_text_outputs(tmp_path):
    source = write_docx(tmp_path / "a.docx", f'<w:p><w:r><w:object {VML}><w:txbxContent>{para("Kept words")}</w:txbxContent></w:object>'
                        "</w:r></w:p>")
    (what,) = [i.data for b in docx.read(source).blocks for i in b.items if i.kind == "anchor"]
    assert [i.text for b in held(what)[0] for i in b.items] == ["Kept words"]


@pytest.mark.parametrize(("path", "spots"), [
    ("m,10800qy10800,,21600,10800,10800,21600,,10800xe", [((101, 101), WHITE), ((110, 110), WHITE), ((120, 120), RED), ((150, 103), RED)]),
    ("wa,,21600,21600,,10800,21600,10800l21600,21600,,21600xe", [((101, 101), WHITE), ((150, 103), RED), ((102, 197), RED)]),
    ("at,,21600,21600,,10800,21600,10800l21600,,,xe", [((101, 199), WHITE), ((150, 197), RED), ((102, 103), RED)]),
    ("m,l21600,r,21600l,21600xe", [((102, 102), RED), ((198, 198), RED)]),
    ("m,21600c,,21600,,21600,21600xe", [((102, 104), WHITE), ((150, 130), RED), ((150, 120), WHITE)]),
])
def test_each_kind_of_curve_in_a_path(tmp_path, path, spots):
    page = Page(write_docx(tmp_path / "a.docx", pict(
        f'<v:shape coordsize="21600,21600" path="{path}" style="{style(100, 100, 100, 100)}" fillcolor="red" stroked="f"/>')))
    assert page.at(*(s for s, _c in spots)) == [c for _s, c in spots]


def test_a_path_with_a_stretch_point_keeps_its_corners(tmp_path):
    kind = ('<v:shapetype id="_x0000_t701" coordsize="21600,21600" path="m10800,l,10800r10800,10800l21600,10800,10800,xe"><v:path '
            'limo="10800,10800"/></v:shapetype>')
    page = Page(write_docx(tmp_path / "a.docx", pict(
        kind + f'<v:shape type="#_x0000_t701" style="{style(100, 100, 200, 100)}" fillcolor="red" stroked="f"/>')))
    # a diamond stretched past its middle point: its sides keep their 45 degrees at the ends, the points at 10800 stand mid-way
    assert page.at((103, 150), (200, 103), (120, 110)) == [RED, RED, WHITE]


# --- formulas and older adjustments ------------------------------------------------------------------------------------

def test_formulas_give_what_the_format_says():
    results = guides.written(["val #0", "sum width 0 @0", "prod @1 1 2", "if @0 7 9", "mid 10 20", "sqrt 81", "mod 3 4 0",
                              "ellipse 0 5 8", "cos 100 @8", "prod 1 1 0", "min 3 4", "max 3 4", "abs -5", "sumangle 0 2 1"], [600], 1000, 1000)
    assert results == pytest.approx([600, 400, 200, 7, 15, 9, 5, 8, 100, 0, 3, 4, 5, 65536])


@pytest.mark.parametrize(("kind", "old", "size", "new"), [
    (2, [3600], (100, 100), [("adj", 16667)]), (13, [16200, 5400], (100, 50), [("adj1", 50000), ("adj2", 50000)]),
    (66, [5400, 5400], (100, 50), [("adj1", 50000), ("adj2", 50000)]), (22, [5400], (50, 50), [("adj", 25000)]),
    (47, [-8280, 24300, -1800, 4050], (50, 50), [("adj1", 18750), ("adj2", -8333), ("adj3", 112500), ("adj4", -38333)]),
    (187, [8100], (50, 50), [("adj", 12500)]), (34, [10800], (50, 50), [("adj1", 50000)]), (2, [None], (50, 50), None),
])
def test_the_older_defaults_are_the_newer_ones(kind, old, size, new):
    assert guides.adjustments(kind, old, *size) == new


# --- .rtf ---------------------------------------------------------------------------------------------------------------

def shp(kind: int, x: float, y: float, w: float, h: float, **props) -> str:
    words = "".join(f"{{\\sp{{\\sn {k}}}{{\\sv {v}}}}}" for k, v in {"shapeType": kind, "posrelh": 1, "posrelv": 1, **props}.items())
    left, top, right, bottom = (round(v * 20) for v in (x, y, x + w, y + h))
    return f"{{\\shp{{\\*\\shpinst\\shpleft{left}\\shptop{top}\\shpright{right}\\shpbottom{bottom}\\shpwr3{words}}}}}"


def rtf_file(tmp_path, body: str, head: str = ""):
    path = tmp_path / "a.rtf"
    path.write_text(f"{{\\rtf1\\ansi{{\\fonttbl{{\\f0 Arial;}}}}{head}\\paperw12240\\paperh15840 {body}\\par}}", encoding="ascii")
    return path


PLAIN = {"fillColor": 255, "fLine": 0}  # red


def test_an_rtf_shape_has_its_outline_adjustment_fill_and_turn(tmp_path):
    page = Page(rtf_file(tmp_path, shp(13, 100, 100, 100, 50, adjustValue=16200, adjust2Value=5400, **PLAIN)
                         + shp(1, 340, 60, 20, 100, rotation=90 * 65536, **{**PLAIN, "fillColor": 255 << 16})))
    assert page.at((103, 125), (103, 103), (173, 105), (177, 105)) == [RED, WHITE, WHITE, RED]
    # on its side, a shape is given the box it covers: 20 by 100, though it is 100 wide itself
    assert page.at((350, 62), (350, 158), (305, 110)) == [BLUE, BLUE, WHITE]


@pytest.mark.parametrize(("color", "clear"), [(4278190079, True), (-16777217, True), (4294967295, True), (-1, True), (16777215, False)])
def test_a_fill_of_no_colour_lets_what_is_behind_it_show(tmp_path, color, clear):
    path = rtf_file(tmp_path, shp(1, 100, 100, 100, 50, **PLAIN) + shp(1, 100, 100, 50, 50, fillColor=color, fLine=0))
    assert Page(path).at((125, 125), (175, 125)) == [RED if clear else WHITE, RED]
    assert not officeport.read_document(path).unsupported


def test_an_rtf_outline_may_use_formulas(tmp_path):
    ref = -(1 << 31)
    props = {"geoRight": 1000, "geoBottom": 1000, "adjustValue": 250, "pGuides": "8;1;(8192,327,0,0)",
             "pVerticies": f"8;4;({ref},0);(1000,0);(1000,1000);({ref},1000)", "pSegmentInfo": "2;4;16384;3;24577;32768"}
    page = Page(rtf_file(tmp_path, shp(0, 100, 100, 100, 100, **props, **PLAIN)))
    assert page.at((122, 150), (128, 150), (197, 197)) == [WHITE, RED, RED]


def test_an_rtf_groups_members_stand_in_its_measure(tmp_path):
    def member(left, top, right, bottom, color):
        place = {"relLeft": left, "relTop": top, "relRight": right, "relBottom": bottom, "fRelFlipH": 0}
        return shp(1, 0, 0, 0, 0, **place, fillColor=color, fLine=0)

    head = {"groupLeft": 100, "groupTop": 0, "groupRight": 300, "groupBottom": 100, "posrelh": 1, "posrelv": 1}
    words = "".join(f"{{\\sp{{\\sn {k}}}{{\\sv {v}}}}}" for k, v in head.items())
    body = (f"{{\\shpgrp{{\\*\\shpinst\\shpleft2000\\shptop2000\\shpright4000\\shpbottom3000\\shpwr3{words}"
            + member(100, 0, 200, 100, 255) + member(250, 50, 300, 100, 255 << 16) + "}}")
    page = Page(rtf_file(tmp_path, body))
    assert page.at((103, 103), (147, 147), (153, 125), (180, 130), (197, 147)) == [RED, RED, WHITE, BLUE, BLUE]


def test_the_copy_of_a_shape_for_older_readers_is_left_out(tmp_path):
    body = shp(1, 100, 100, 50, 50, **PLAIN)[:-1] + "{\\shprslt\\pard Twice\\par}}"
    page = Page(rtf_file(tmp_path, body + "Once"))
    assert [w[0] for w in page.words()] == ["Once"] and page.at((125, 125)) == [RED]


@pytest.mark.parametrize(("head", "color"), [("{\\*\\generator LibreOffice/24.2;}", RED), ("{\\*\\generator Riched20;}", WHITE)])
def test_a_fill_libreoffice_left_out_is_none_and_anothers_is_white(tmp_path, head, color):
    page = Page(rtf_file(tmp_path, shp(1, 100, 100, 100, 100, **PLAIN) + shp(1, 120, 120, 50, 50, fLine=0), head))
    assert page.at((105, 105), (145, 145)) == [RED, color]


def test_right_and_left_in_an_rtf_are_the_pages_sides(tmp_path):
    arabic = "\\u1575?\\u1604?\\u1605?"
    page = Page(rtf_file(tmp_path, f"\\pard\\rtlpar\\qr {arabic}\\par\\pard\\rtlpar\\ql {arabic}\\par\\pard\\qr abc"))
    right, left, plain = (w[1] for w in page.words())
    assert right > 450 and left < 120 and plain > 450


@pytest.mark.parametrize("jc", ["left", "right"])
def test_an_arabic_paragraph_written_as_rtf_names_the_pages_side(tmp_path, jc):
    source = write_docx(tmp_path / "s.docx", para("\u0627\u0644\u0645", f'<w:bidi/><w:jc w:val="{jc}"/>'))
    officeport.write_document(source, tmp_path / "s.rtf")
    raw = (tmp_path / "s.rtf").read_text(encoding="ascii")
    assert ("\\qr" in raw.split("\\rtlpar")[1]) == (jc == "left")
    assert rtf.read(tmp_path / "s.rtf").blocks[0].pp["jc"] == jc


# --- .doc ---------------------------------------------------------------------------------------------------------------

def doc_reader(tmp_path):
    d = DocMake()
    d.para("text")
    path = tmp_path / "a.doc"
    d.write(path)
    reader = doc.Reader(path)
    reader.read()
    return reader


def test_a_doc_group_and_its_members_are_read_with_flips_and_own_outlines(tmp_path):
    reader = doc_reader(tmp_path)
    shape = {0x0140: 0, 0x0141: 0, 0x0142: 100, 0x0143: 100, 0x0145: points([(0, 0), (100, 100), (0, 100)]),
             0x0146: segments([0x4000, 2, 0x6001, 0x8000]), 0x0181: 255}
    blob = group(None, (0, 0, 400, 200), sp(0, props=shape, child=(0, 0, 100, 200), flags=0xA42), sp(20, child=(200, 100, 400, 100)))
    found = reader.group(blob, 8, len(blob), 0)
    f = reader.drawn(found, False, 200.0, 100.0, 0)
    first, line = inside(f.chart)
    assert (first.width, first.height, line.kind, line.h_off, line.v_off, line.width) == (50.0, 100.0, "line", 100.0, 50.0, 100.0)
    assert first.chart.flipped("flipH") and first.chart.sp.find(f".//{{{A}}}custGeom") is not None


def test_a_doc_shapes_picture_comes_from_the_store_once(tmp_path):
    reader = doc_reader(tmp_path)
    reader.blip_parts = {1: "p.png"}
    blob = sp(75, props={0x0104: 1, 0x0102: 16384}, spid=7)
    shape = reader.shape(blob, 8, len(blob))
    f = reader.drawn(shape, False, 50.0, 50.0, 0)
    assert (f.kind, f.part) == ("picture", "p.png") and f.chart.sp.find(f".//{{{A}}}srcRect").get("l") == "25000"


@pytest.mark.parametrize(("ops", "jc"), [([(0x2403, 2), (0x2441, 1)], "left"), ([(0x2403, 0), (0x2441, 1)], "right"),
                                         ([(0x2403, 2), (0x2441, 1), (0x2461, 0)], "left"), ([(0x2403, 2)], "right")])
def test_a_doc_paragraphs_side_or_end(tmp_path, ops, jc):
    reader = doc_reader(tmp_path)
    pp: dict = {}
    for op, value in ops:
        doc.apply_pap(pp, op, bytes([value]))
    blocks: list = []
    reader.end_para(blocks, pp, [], ({}, {}))
    assert blocks[0].pp["jc"] == jc


def test_numbered_arcs_in_an_office_97_outline(tmp_path):
    # a full turn of an ellipse (msopathEscapeAngleEllipse): centre, radii, from 0 through 360 degrees
    props = {0x0142: 200, 0x0143: 200, 0x0145: points([(100, 100), (100, 50), (0, 360 * 65536)]), 0x0146: segments([0xA203, 0x6001, 0x8000])}
    outline = ppt.PptDeck.custom({k: ppt.read_props(fopt({k: v}), ppt.Rec(3, 1, 0xF00B, 8, len(fopt({k: v}))), {}) or v
                                  for k, v in props.items()}, [], (100.0, 100.0))
    found = [(int(p.get("x")), int(p.get("y"))) for p in outline.iter(f"{{{A}}}pt")]
    assert found[0] == (200, 100) and (100, 150) in found and (0, 100) in found and (100, 50) in found


# --- .odt ---------------------------------------------------------------------------------------------------------------

def test_an_odt_preset_takes_its_adjustments_by_their_own_names(tmp_path):
    source = write_docx(tmp_path / "s.docx", para("x"))
    officeport.write_document(source, tmp_path / "s.odt")
    shape = ('<draw:custom-shape xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:'
             'opendocument:xmlns:svg-compatible:1.0" text:anchor-type="as-char" draw:style-name="gg" svg:width="100pt" svg:height="50pt">'
             '<draw:enhanced-geometry draw:type="ooxml-hexagon" draw:modifiers="50000 115470" svg:viewBox="0 0 0 0" '
             'draw:enhanced-path="M 0 0 L 1 1 Z N"/></draw:custom-shape>')
    with zipfile.ZipFile(tmp_path / "s.odt") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    content = parts["content.xml"].decode()
    own = ('<style:style style:name="gg" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000" '
           'draw:stroke="none" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"/></style:style>')
    content = content.replace("</office:automatic-styles>", own + "</office:automatic-styles>").replace(">x<", f">{shape}<", 1)
    parts["content.xml"] = content.encode()
    with zipfile.ZipFile(tmp_path / "t.odt", "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    page = Page(tmp_path / "t.odt")
    red = [(x, y) for y in range(200, 1000) for x in range(200, 1000) if page.image.getpixel((x, y)) == RED]
    top = min(y for _x, y in red) + 4
    row = [x for x, y in red if y == top]
    assert max(row) - min(row) == pytest.approx(200, abs=24)  # 25 pt cut from each end of 100


@pytest.mark.parametrize("grouped", [False, True])
def test_only_what_an_odt_draws_apart_is_named_as_not_drawn(tmp_path, grouped):
    source = write_docx(tmp_path / "s.docx", para("x"))
    officeport.write_document(source, tmp_path / "s.odt")
    names = 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"'
    inner = ('<draw:custom-shape {} svg:width="100pt" svg:height="50pt"><text:p>words</text:p><draw:glue-point/><draw:image-map/>'
             '<draw:enhanced-geometry draw:type="ooxml-rect" svg:viewBox="0 0 0 0" draw:enhanced-path="M 0 0 L 1 1 Z N"/></draw:custom-shape>'
             '<draw:control {} svg:width="10pt" svg:height="10pt"/>')
    anchored = f'text:anchor-type="as-char" {names}'
    shapes_ = f"<draw:g {anchored}><draw:glue-point/>" + inner.format("", "") + "</draw:g>" if grouped else inner.format(anchored, anchored)
    with zipfile.ZipFile(tmp_path / "s.odt") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["content.xml"] = parts["content.xml"].decode().replace(">x<", f">{shapes_}<", 1).encode()
    with zipfile.ZipFile(tmp_path / "t.odt", "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    found = officeport.read_document(tmp_path / "t.odt")
    assert dict(found.unsupported) == {"drawn object of a kind not drawn": 1}  # the control
    assert any(i.kind in ("img", "anchor") and i.data.kind in ("textbox", "group") for i in found.blocks[0].items)


# --- pages without a header ---------------------------------------------------------------------------------------------

def test_a_page_without_a_header_starts_at_its_margin(tmp_path):
    section = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="200" '
               'w:header="1440" w:footer="1440" w:gutter="0"/></w:sectPr>')
    page = Page(write_docx(tmp_path / "a.docx", para("Top"), section))
    assert page.words()[0][2] < 20

