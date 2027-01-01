"""The Visio drawing reader (officeport.vsdx): each rule on a small .vsdx built in code (tests/vsdxmake.py)."""

from __future__ import annotations

import io
import math
import zipfile

import pytest
import typeport
from vsdxmake import cells, page_sheet, rect_geometry, shadow, shape, write_vsdx

import officeport
from officeport import vsdx
from officeport.errors import OfficeportError


@pytest.fixture(autouse=True)
def arial():
    if typeport.find_font("Arial") is None:
        pytest.skip("Arial is not installed")


def draw(tmp_path, shapes: str = "", pages: list | None = None, **kw):
    pages = pages or [({"ID": "0", "Name": "P"}, page_sheet(), shapes)]
    return vsdx.layout(write_vsdx(tmp_path / "d.vsdx", pages, **kw))


def texts(pg: dict) -> list[tuple]:
    """(x, baseline, text, size, colour, angle) of each text operation on a page."""
    return [(op[1], op[2], "".join(op[6]), op[4], op[7]) for op in pg["ops"] if op[0] == "T"]


def words(pg: dict) -> str:
    return " ".join(t[2] for t in texts(pg))


def fills(pg: dict, color: str) -> list:
    return [op for op in pg["ops"] if op[0] == "PATH" and op[2] == color]


def strokes(pg: dict, color: str = "000000") -> list:
    return [op for op in pg["ops"] if op[0] == "PATH" and op[3] == color]


def points(op) -> list:
    return [(round(s[-2], 2), round(s[-1], 2)) for s in op[1] if s[0] != "z"]


def extent(op) -> tuple:
    pts = points(op)
    return (min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts))


def red(sid=1, x=2.0, y=3.0, w=2.0, h=1.0, body="", **more) -> str:
    return shape(sid, x, y, w, h, cells(FillForegnd="#ff0000", LinePattern=0) + body, **more)


# --- pages ---------------------------------------------------------------------------------------------------------

def test_each_page_has_its_own_size_and_background_pages_print_only_behind(tmp_path):
    pages = [({"ID": "5", "Name": "Back", "Background": "1"}, page_sheet(), red(1, body="<Text>Behind</Text>")),
             ({"ID": "6", "Name": "One", "BackPage": "5"}, page_sheet(8.5, 11), shape(2, 4, 5, 1, 1, "<Text>Front</Text>")),
             ({"ID": "7", "Name": "Two"}, page_sheet(11, 8.5), shape(3, 4, 5, 1, 1, "<Text>Alone</Text>"))]
    out, _ = draw(tmp_path, pages=pages)
    assert [(p["width"], p["height"]) for p in out] == [(612, 792), (792, 612)]
    assert words(out[0]) == "Behind Front"
    assert words(out[1]) == "Alone"


def test_a_drawing_scale_puts_drawing_units_on_paper(tmp_path):
    # 1 inch of paper is 10 inches of drawing: a 20 inch wide shape is 2 inches (144 points) on the page
    sheet = page_sheet(85, 110, cells(PageScale=1, DrawingScale=10))
    out, _ = draw(tmp_path, pages=[({"ID": "0"}, sheet, red(1, 40, 50, 20, 10))])
    assert (out[0]["width"], out[0]["height"]) == (612, 792)
    x0, y0, x1, y1 = extent(fills(out[0], "FF0000")[0])
    assert (round(x1 - x0), round(y1 - y0)) == (144, 72)


# --- placement ------------------------------------------------------------------------------------------------------

def test_the_pin_places_the_shape_with_y_up_from_the_page_foot(tmp_path):
    out, _ = draw(tmp_path, red(1, 2, 3, 2, 1))
    assert extent(fills(out[0], "FF0000")[0]) == (72, 540, 216, 612)


def test_the_angle_turns_counterclockwise_about_the_pin(tmp_path):
    out, _ = draw(tmp_path, red(1, 2, 3, 2, 1, Angle=math.pi / 2))
    x0, y0, x1, y1 = extent(fills(out[0], "FF0000")[0])
    assert (x0, y0, x1, y1) == (108, 504, 180, 648)


def test_a_flip_mirrors_about_the_local_pin(tmp_path):
    # a triangle with its corner at the left: flipped, the corner is at the right
    tri = ("<Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'>" + cells(X=0, Y=0) + "</Row><Row T='LineTo' IX='2'>"
           + cells(X=2, Y=0) + "</Row><Row T='LineTo' IX='3'>" + cells(X=0, Y=1) + "</Row><Row T='LineTo' IX='4'>"
           + cells(X=0, Y=0) + "</Row></Section>")
    body = cells(FillForegnd="#ff0000", LinePattern=0) + tri
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, body, geometry=False, FlipX=1))
    pts = points(fills(out[0], "FF0000")[0])
    assert (216.0, 540.0) in pts and (72.0, 540.0) not in pts


def test_a_group_places_its_members_in_its_own_coordinates(tmp_path):
    member = red(2, 0.5, 0.5, 1, 1)
    group = (f"<Shape ID='1' Type='Group' LineStyle='0' FillStyle='0' TextStyle='0'>"
             f"{cells(PinX=4, PinY=4, Width=2, Height=2, LocPinX=1, LocPinY=1, Angle=math.pi)}<Shapes>{member}</Shapes></Shape>")
    out, _ = draw(tmp_path, group)
    # the member sits in the group's lower left; the group turned half round puts it upper right
    assert extent(fills(out[0], "FF0000")[0]) == (288, 432, 360, 504)


# --- inheritance -----------------------------------------------------------------------------------------------------

def test_an_instance_takes_its_masters_geometry_text_and_cells_and_overrides_them(tmp_path):
    master = ("<Shape ID='5' Type='Shape' LineStyle='0' FillStyle='0' TextStyle='0'>"
              + cells(PinX=1, PinY=1, Width=2, Height=1, LocPinX=1, LocPinY=0.5, FillForegnd="#00ff00", LinePattern=0)
              + rect_geometry(2, 1) + "<Text>From the master</Text></Shape>")
    plain = "<Shape ID='1' Type='Shape' Master='9'>" + cells(PinX=2, PinY=3) + "</Shape>"
    own = ("<Shape ID='2' Type='Shape' Master='9'>" + cells(PinX=5, PinY=3, FillForegnd="#0000ff")
           + "<Section N='Geometry' IX='0'><Row T='LineTo' IX='3'>" + cells(Y=2) + "</Row></Section>"
           + "<Text>Its own</Text></Shape>")
    out, _ = draw(tmp_path, plain + own, masters={"9": master})
    assert extent(fills(out[0], "00FF00")[0]) == (72, 540, 216, 612)
    # one row's cells changed in the instance, the others from the master's row
    assert (432.0, 468.0) in points(fills(out[0], "0000FF")[0])
    assert words(out[0]) == "From the master Its own"


def test_a_deleted_row_or_section_is_gone_from_the_instance(tmp_path):
    master = ("<Shape ID='5' Type='Shape' LineStyle='0' FillStyle='0' TextStyle='0'>"
              + cells(PinX=1, PinY=1, Width=2, Height=1, LocPinX=1, LocPinY=0.5, FillForegnd="#00ff00", LinePattern=0)
              + rect_geometry(2, 1) + rect_geometry(1, 1, ix=1) + "</Shape>")
    inst = ("<Shape ID='1' Type='Shape' Master='9'>" + cells(PinX=2, PinY=3)
            + "<Section N='Geometry' IX='1' Del='1'/></Shape>")
    out, _ = draw(tmp_path, inst, masters={"9": master})
    assert len(fills(out[0], "00FF00")) == 1 and len(points(fills(out[0], "00FF00")[0])) == 5


def test_styles_give_cells_through_their_parents(tmp_path):
    styles = ("<StyleSheet ID='3' Name='Base' LineStyle='0' FillStyle='0' TextStyle='0'>"
              + cells(FillForegnd="#123456", LineColor="#654321", LineWeight=0.0277777) + "</StyleSheet>"
              "<StyleSheet ID='4' Name='Child' LineStyle='3' FillStyle='3' TextStyle='3'>" + cells(LinePattern=2) + "</StyleSheet>")
    s = shape(1, 2, 3, 2, 1, attrs="").replace("LineStyle='0' FillStyle='0' TextStyle='0'", "LineStyle='4' FillStyle='4' TextStyle='4'")
    out, _ = draw(tmp_path, s, styles=styles)
    assert fills(out[0], "123456")
    line = strokes(out[0], "654321")[0]
    assert round(line[4], 1) == 2.0 and line[5]  # 2 points, dashed


def test_colour_indexes_read_the_table_and_the_documents_own_colours(tmp_path):
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, cells(FillForegnd=2, LinePattern=0))
                  + shape(2, 5, 3, 2, 1, cells(FillForegnd=24, LinePattern=0)), colors="<ColorEntry IX='24' RGB='#ABCDEF'/>")
    assert fills(out[0], "FF0000") and fills(out[0], "ABCDEF")


THEME = ("<?xml version='1.0'?><a:theme xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' name='T'>"
         "<a:themeElements><a:clrScheme name='c'><a:dk1><a:srgbClr val='000000'/></a:dk1><a:lt1><a:srgbClr val='FFFFFF'/>"
         "</a:lt1><a:dk2><a:srgbClr val='111111'/></a:dk2><a:lt2><a:srgbClr val='EEEEEE'/></a:lt2>"
         "<a:accent1><a:srgbClr val='336699'/></a:accent1><a:accent2><a:srgbClr val='993366'/></a:accent2>"
         "<a:accent3><a:srgbClr val='669933'/></a:accent3><a:accent4><a:srgbClr val='000099'/></a:accent4>"
         "<a:accent5><a:srgbClr val='990000'/></a:accent5><a:accent6><a:srgbClr val='009900'/></a:accent6>"
         "<a:hlink><a:srgbClr val='0000FF'/></a:hlink><a:folHlink><a:srgbClr val='800080'/></a:folHlink></a:clrScheme>"
         "<a:fontScheme name='f'><a:majorFont><a:latin typeface='Arial'/></a:majorFont><a:minorFont><a:latin typeface='Arial'/>"
         "</a:minorFont></a:fontScheme><a:fmtScheme name='m'><a:fillStyleLst><a:solidFill><a:schemeClr val='phClr'/></a:solidFill>"
         "<a:solidFill><a:schemeClr val='phClr'><a:tint val='50000'/></a:schemeClr></a:solidFill></a:fillStyleLst>"
         "<a:lnStyleLst><a:ln w='25400'><a:solidFill><a:schemeClr val='phClr'/></a:solidFill></a:ln></a:lnStyleLst>"
         "</a:fmtScheme></a:themeElements></a:theme>")


def test_themed_cells_take_the_theme_through_the_quick_style_cells(tmp_path):
    styles = ("<StyleSheet ID='6' Name='Theme' LineStyle='0' FillStyle='0' TextStyle='0'>"
              "<Cell N='FillForegnd' V='Themed'/><Cell N='FillPattern' V='Themed'/><Cell N='LineColor' V='Themed'/>"
              "<Cell N='LineWeight' V='Themed'/><Cell N='LinePattern' V='Themed'/></StyleSheet>")
    s = shape(1, 2, 3, 2, 1, cells(QuickStyleFillColor=3, QuickStyleFillMatrix=1, QuickStyleLineColor=2,
                                   QuickStyleLineMatrix=1)).replace("LineStyle='0' FillStyle='0' TextStyle='0'",
                                                                    "LineStyle='6' FillStyle='6' TextStyle='6'")
    tinted = shape(2, 5, 3, 2, 1, cells(QuickStyleFillColor=2, QuickStyleFillMatrix=2, QuickStyleLineMatrix=0)).replace(
        "LineStyle='0' FillStyle='0' TextStyle='0'", "LineStyle='6' FillStyle='6' TextStyle='6'")
    out, _ = draw(tmp_path, s + tinted, styles=styles, theme=THEME)
    assert fills(out[0], "993366")  # accent2, fill style 1
    line = strokes(out[0], "336699")[0]  # accent1, line style 1: 2 points wide
    assert round(line[4], 1) == 2.0
    tint = [op for op in out[0]["ops"] if op[0] == "PATH" and op[2] not in (None, "993366", "FFFFFF")]
    assert tint and tint[0][2] not in ("336699",)  # accent1 tinted half way to white
    assert all(int(tint[0][2][i:i + 2], 16) > int("336699"[i:i + 2], 16) for i in (0, 2, 4))


VT = "xmlns:vt='http://schemas.microsoft.com/office/visio/2012/theme'"
VARIATIONS = (f"<a:extLst><a:ext uri='{{DDD2D869-C2EF-471E-B8FA-914AFA308C9F}}'><vt:variationClrSchemeLst {VT}>"
              + "".join("<vt:variationClrScheme>" + "".join(f"<vt:varColor{i}><a:srgbClr val='{c}'/></vt:varColor{i}>"
                                                          for i in range(1, 8)) + "</vt:variationClrScheme>"
                        for c in ("000000", "5B9BD5", "777777", "0070C0"))
              + f"</vt:variationClrSchemeLst></a:ext><a:ext uri='{{494B4D6B-9E9C-4F50-B5EE-1E3C1F5C2C8E}}'>"
              f"<vt:variationStyleSchemeLst {VT}>"
              + "".join("<vt:variationStyleScheme>" + f"<vt:varStyle fillIdx='{k}' lineIdx='{k}' effectIdx='1' fontIdx='1'/>" * 4
                        + "</vt:variationStyleScheme>" for k in (1, 2, 1, 1))
              + "</vt:variationStyleSchemeLst></a:ext></a:extLst>")
VAR_THEME = (THEME.replace("</a:clrScheme>", VARIATIONS + "</a:clrScheme>")
             .replace("<a:lnStyleLst><a:ln w='25400'>", "<a:lnStyleLst><a:ln w='12700'><a:solidFill><a:schemeClr val='phClr'/>"
                      "</a:solidFill></a:ln><a:ln w='50800'>"))


def test_a_variation_index_of_65534_follows_the_page_and_variation_styles_pick_the_themes_lists(tmp_path):
    styles = ("<StyleSheet ID='6' Name='Theme' LineStyle='0' FillStyle='0' TextStyle='0'>"
              "<Cell N='LineColor' V='Themed'/><Cell N='LineWeight' V='Themed'/><Cell N='LinePattern' V='Themed'/>"
              "<Cell N='VariationColorIndex' V='65534'/><Cell N='VariationStyleIndex' V='65534'/></StyleSheet>")
    s = shape(1, 2, 3, 2, 1, cells(QuickStyleLineColor=100, QuickStyleLineMatrix=100, FillPattern=0)).replace(
        "LineStyle='0' FillStyle='0' TextStyle='0'", "LineStyle='6' FillStyle='6' TextStyle='6'")
    # no index on the page: variation 0 (black, the theme's first line style: 1 point)
    out, _ = draw(tmp_path, s, styles=styles, theme=VAR_THEME)
    line = strokes(out[0], "000000")
    assert line and round(line[0][4], 1) == 1.0, [op[:5] for op in out[0]["ops"] if op[0] == "PATH"]
    # the page says variation 1: its first colour (5B9BD5) and its line style (the theme's second: 4 points)
    pages = [({"ID": "0", "Name": "P"}, page_sheet(extra=cells(VariationColorIndex=1, VariationStyleIndex=1)), s)]
    out, _ = draw(tmp_path, pages=pages, styles=styles, theme=VAR_THEME)
    line = strokes(out[0], "5B9BD5")
    assert line and round(line[0][4], 1) == 4.0, [op[:5] for op in out[0]["ops"] if op[0] == "PATH"]


# --- geometry -------------------------------------------------------------------------------------------------------

def one(tmp_path, rows: str, w=2.0, h=1.0, extra_cells="", every=False) -> list:
    geo = f"<Section N='Geometry' IX='0'><Cell N='NoFill' V='1'/>{rows}</Section>"
    out, _ = draw(tmp_path, shape(1, 2, 3, w, h, cells(LineColor="#000000") + extra_cells + geo, geometry=False))
    return [op for op in out[0]["ops"] if op[0] == "PATH"] if every else strokes(out[0])


def test_arcto_bows_to_the_right_of_its_way_for_a_positive_bow(tmp_path):
    rows = (f"<Row T='MoveTo' IX='1'>{cells(X=0, Y=0)}</Row><Row T='ArcTo' IX='2'>{cells(X=2, Y=0, A=0.5)}</Row>")
    op = one(tmp_path, rows)[0]
    # going right along the foot, right of the way is down (y up): the arc dips below the foot, lower on the page
    assert extent(op)[3] == pytest.approx(612 + 36, abs=0.5)
    rows = rows.replace("V='0.5'", "V='-0.5'")
    assert extent(one(tmp_path, rows)[0])[1] == pytest.approx(612 - 36, abs=0.5)


def test_an_elliptical_arc_passes_through_its_control_point(tmp_path):
    rows = (f"<Row T='MoveTo' IX='1'>{cells(X=0, Y=0)}</Row>"
            f"<Row T='EllipticalArcTo' IX='2'>{cells(X=2, Y=0, A=1, B=0.25, C=0, D=4)}</Row>")
    op = one(tmp_path, rows)[0]
    assert extent(op)[1] == pytest.approx(612 - 18, abs=0.5)  # 0.25 in above the foot at its middle


def test_a_nurbs_curve_ends_at_its_point_and_follows_its_control_points(tmp_path):
    # one cubic span: the same curve as a Bezier from (0,0) through controls (0,1) and (2,1) to (2,0)
    rows = (f"<Row T='MoveTo' IX='1'>{cells(X=0, Y=0)}</Row><Row T='NURBSTo' IX='2'>{cells(X=2, Y=0, A=0, B=1, C=0, D=1)}"
            "<Cell N='E' V='NURBS(1, 3, 0, 0, 0,1,0,1, 1,1,0,1)'/></Row>")
    op = one(tmp_path, rows)[0]
    pts = points(op)
    assert pts[-1] == (216.0, 612.0)
    assert extent(op)[1] == pytest.approx(612 - 0.75 * 72, abs=0.6)  # a Bezier's middle is 3/4 of its control height


def test_polyline_ellipse_and_relative_rows(tmp_path):
    rows = (f"<Row T='MoveTo' IX='1'>{cells(X=0, Y=0)}</Row><Row T='PolylineTo' IX='2'>{cells(X=2, Y=0)}"
            "<Cell N='A' V='POLYLINE(0, 1, 0.5,0.5, 0.5,1)'/></Row>")
    assert (144.0, 576.0) in points(one(tmp_path, rows)[0])  # x as a share of the width, y in inches
    rows = f"<Row T='Ellipse' IX='1'>{cells(X=1, Y=0.5, A=2, B=0.5, C=1, D=1)}</Row>"
    assert extent(one(tmp_path, rows)[0]) == (72, 540, 216, 612)
    rows = (f"<Row T='RelMoveTo' IX='1'>{cells(X=0, Y=0)}</Row><Row T='RelLineTo' IX='2'>{cells(X=0.5, Y=1)}</Row>"
            f"<Row T='RelCubBezTo' IX='3'>{cells(X=1, Y=0, A=1, B=1, C=1, D=0.5)}</Row>")
    pts = points(one(tmp_path, rows)[0])
    assert pts[1] == (144.0, 540.0) and pts[-1] == (216.0, 612.0)


def test_nofill_noline_noshow_and_open_paths(tmp_path):
    open_path = (f"<Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'>{cells(X=0, Y=0)}</Row>"
                 f"<Row T='LineTo' IX='2'>{cells(X=2, Y=1)}</Row></Section>")
    hidden = rect_geometry(1, 1, ix=1, extra="<Cell N='NoShow' V='1'/>")
    no_line = rect_geometry(2, 1, ix=2, extra="<Cell N='NoLine' V='1'/>")
    body = cells(FillForegnd="#ff0000", LineColor="#000000") + open_path + hidden + no_line
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, body, geometry=False))
    filled = fills(out[0], "FF0000")
    assert len(filled) == 1 and len(points(filled[0])) == 5  # only the closed section is filled
    lines = strokes(out[0])
    assert len(lines) == 1 and len(points(lines[0])) == 2  # the open one is stroked, the NoLine one is not


def test_filled_sections_are_one_outline_filled_even_odd(tmp_path):
    ring = (f"<Section N='Geometry' IX='0'><Row T='Ellipse' IX='1'>{cells(X=1, Y=1, A=2, B=1, C=1, D=2)}</Row></Section>"
            f"<Section N='Geometry' IX='1'><Row T='Ellipse' IX='1'>{cells(X=1, Y=1, A=1.5, B=1, C=1, D=1.5)}</Row></Section>")
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 2, cells(FillForegnd="#ff0000", LinePattern=0) + ring, geometry=False))
    op = fills(out[0], "FF0000")
    assert len(op) == 1
    segs = op[0][1]

    def area(loop):
        pts = [(s[-2], s[-1]) for s in loop if s[0] != "z"]
        return sum(pts[k][0] * pts[k - 1][1] - pts[k - 1][0] * pts[k][1] for k in range(len(pts)))

    loops, cur = [], []
    for s in segs:
        if s[0] == "m" and cur:
            loops.append(cur)
            cur = []
        cur.append(s)
    loops.append(cur)
    assert len(loops) == 2 and (area(loops[0]) > 0) != (area(loops[1]) > 0)  # the hole runs the other way


def test_rounding_cuts_the_corners_with_arcs(tmp_path):
    out, _ = draw(tmp_path, red(1, 2, 3, 2, 1, cells(Rounding=0.25)))
    segs = fills(out[0], "FF0000")[0][1]
    assert sum(1 for s in segs if s[0] == "c") == 4
    assert (72.0, 540.0) not in points(fills(out[0], "FF0000")[0])


# --- lines and fills ------------------------------------------------------------------------------------------------

def test_line_weight_colour_pattern_cap_and_transparency(tmp_path):
    body = cells(FillPattern=0, LineWeight=1 / 36, LineColor="#00ff00", LinePattern=3, LineCap=2, LineColorTrans=0.5)
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, body))
    op = strokes(out[0], "00FF00")[0]
    assert round(op[4], 1) == 2.0 and op[5] and op[7] == pytest.approx(0.5) and op[8] == 2
    assert not [o for o in out[0]["ops"] if o[0] == "PATH" and o[2] is not None and o[2] != "FFFFFF"]


def test_arrowheads_sit_at_the_ends_of_a_line(tmp_path):
    rows = (f"<Row T='MoveTo' IX='1'>{cells(X=0, Y=0)}</Row><Row T='LineTo' IX='2'>{cells(X=2, Y=0)}</Row>")
    lines = one(tmp_path, rows, extra_cells=cells(EndArrow=4, EndArrowSize=4, BeginArrow=0), every=True)
    filled = [op for op in lines if op[2] == "000000"]  # the arrowhead: filled in the line's colour
    assert filled
    x0, _y0, x1, _y1 = extent(filled[0])
    assert x1 == pytest.approx(216, abs=0.1) and x1 - x0 == pytest.approx(12.0, abs=0.5)


def test_old_gradient_and_pattern_fills_and_gradient_stops(tmp_path):
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, cells(FillForegnd="#ff0000", FillBkgnd="#0000ff", FillPattern=25)))
    assert [op for op in out[0]["ops"] if op[0] == "SH" and op[2] == "axial"]
    stops = ("<Section N='FillGradient'><Row IX='0'>" + cells(GradientStopColor="#00ff00", GradientStopPosition=0)
             + "</Row><Row IX='1'>" + cells(GradientStopColor="#ffff00", GradientStopPosition=1) + "</Row></Section>")
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, cells(FillGradientEnabled=1, FillGradientDir=0) + stops))
    sh = next(op for op in out[0]["ops"] if op[0] == "SH")
    assert [c for _p, c in sh[4]] == ["00FF00", "FFFF00"]
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, cells(FillForegnd="#000000", FillBkgnd="#ffffff", FillPattern=3)))
    assert fills(out[0], "AAAAAA")  # a pattern as its mixed colour


# --- text -----------------------------------------------------------------------------------------------------------

def test_character_and_paragraph_rows_by_cp_and_pp(tmp_path):
    body = ("<Section N='Character'><Row IX='0'>" + cells(Size=0.25, Color="#ff0000") + "</Row><Row IX='1'>"
            + cells(Size=1 / 6, Style=1, Font="Arial") + "</Row></Section>"
            "<Section N='Paragraph'><Row IX='0'>" + cells(HorzAlign=0) + "</Row><Row IX='1'>" + cells(HorzAlign=2)
            + "</Row></Section><Text><cp IX='0'/><pp IX='0'/>Big <cp IX='1'/>bold\n<pp IX='1'/>Right</Text>")
    out, _ = draw(tmp_path, shape(1, 3, 5, 4, 1, cells(FillPattern=0, LinePattern=0) + body))
    t = texts(out[0])
    assert [x[2] for x in t] == ["Big ", "bold", "Right"]
    assert t[0][3] == 18 and t[0][4] == "FF0000" and t[1][3] == 12 and t[1][4] == "000000"
    assert t[0][0] == pytest.approx(72, abs=0.5)  # left aligned in a box from 1 to 5 inches
    assert t[2][0] > 300  # right aligned


def test_vertical_alignment_margins_and_the_text_transform(tmp_path):
    body = (cells(FillPattern=0, LinePattern=0, VerticalAlign=0, LeftMargin=0.5, TxtPinX=1, TxtPinY=-1, TxtWidth=2,
                  TxtHeight=1, TxtLocPinX=1, TxtLocPinY=0.5) + "<Section N='Paragraph'><Row IX='0'>" + cells(HorzAlign=0)
            + "</Row></Section><Text>Below</Text>")
    out, _ = draw(tmp_path, shape(1, 3, 5, 2, 1, body))
    x, y, *_ = texts(out[0])[0]
    # the text block sits a block's height under the shape (y up: TxtPinY -1 from its foot), top aligned, 0.5 in in
    assert x == pytest.approx(144 + 36, abs=0.5)
    assert 6 * 72 + 0.5 * 72 < y < 6 * 72 + 1.5 * 72


def test_turned_text_and_fields_as_saved(tmp_path):
    body = cells(FillPattern=0, LinePattern=0, TxtAngle=math.pi / 2) + "<Text>Up <fld IX='0'>42</fld></Text>"
    out, _ = draw(tmp_path, shape(1, 3, 5, 2, 1, body))
    assert words(out[0]) == "Up 42"
    turns = [op for op in out[0]["ops"] if op[0] == "X+"]
    assert turns and turns[0][1] == pytest.approx(0, abs=1e-6) and turns[0][2] == pytest.approx(-1, abs=1e-6)


def test_text_in_a_flipped_shape_stays_readable(tmp_path):
    body = cells(FillPattern=0, LinePattern=0) + "<Text>Readable</Text>"
    out, _ = draw(tmp_path, shape(1, 3, 5, 2, 1, body, FlipY=1) + shape(2, 3, 2, 2, 1, body, FlipX=1))
    assert not [op for op in out[0]["ops"] if op[0] == "X+"]


def test_a_digit_in_a_small_circle_is_centred(tmp_path):
    body = cells(FillPattern=0, LinePattern=0) + "<Section N='Character'><Row IX='0'>" + cells(Size=1 / 12) + "</Row></Section><Text>9</Text>"
    out, _ = draw(tmp_path, shape(1, 3, 5, 0.1, 0.12, body))
    x = texts(out[0])[0][0]
    assert 216 - 3.6 < x < 216  # the digit's left edge inside the 7.2 point box, not past its right edge


def test_text_background_and_hidden_text(tmp_path):
    body = cells(FillPattern=0, LinePattern=0, TextBkgnd="#00ffff") + "<Text>On cyan</Text>"
    out, _ = draw(tmp_path, shape(1, 3, 5, 2, 1, body) + shape(2, 3, 2, 2, 1, cells(HideText=1) + "<Text>Hidden</Text>"))
    assert fills(out[0], "00FFFF") and words(out[0]) == "On cyan"


# --- pictures, layers -------------------------------------------------------------------------------------------------

def test_a_bitmap_is_placed_in_its_image_box(tmp_path):
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (4, 4), (255, 0, 0)).save(buf, "PNG")
    pic = ("<Shape ID='1' Type='Foreign' LineStyle='0' FillStyle='0' TextStyle='0'>"
           + cells(PinX=2, PinY=3, Width=2, Height=1, LocPinX=1, LocPinY=0.5, ImgOffsetX=0, ImgOffsetY=0, ImgWidth=2,
                   ImgHeight=1)
           + "<ForeignData ForeignType='Bitmap' CompressionType='PNG'><Rel r:id='rIdP'/></ForeignData></Shape>")
    rels = {1: [("rIdP", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "../media/image1.png")]}
    out, _ = draw(tmp_path, pic, media={"image1.png": buf.getvalue()}, page_rels=rels)
    images = [op for op in out[0]["ops"] if op[0] == "I"]
    assert images and [round(v) for v in images[0][1:5]] == [72, 540, 144, 72] and images[0][5] == "visio/media/image1.png"


def test_shapes_on_hidden_or_unprinted_layers_and_non_printing_shapes_are_left_out(tmp_path):
    layers = ("<Section N='Layer'><Row IX='0'>" + cells(Name="A", Visible=1, Print=0) + "</Row><Row IX='1'>"
              + cells(Name="B", Visible=1, Print=1) + "</Row></Section>")
    shapes = (shape(1, 2, 3, 1, 1, cells(LayerMember=0) + "<Text>Unprinted</Text>")
              + shape(2, 2, 5, 1, 1, cells(LayerMember="0;1") + "<Text>Printed</Text>")
              + shape(3, 2, 7, 1, 1, cells(NonPrinting=1) + "<Text>Never</Text>"))
    out, _ = draw(tmp_path, pages=[({"ID": "0"}, page_sheet(extra=layers), shapes)])
    assert words(out[0]) == "Printed"


# --- files ----------------------------------------------------------------------------------------------------------

def test_a_vsdx_converts_to_a_pdf_and_damaged_ones_are_refused(tmp_path):
    src = write_vsdx(tmp_path / "d.vsdx", [({"ID": "0"}, page_sheet(), red(1, body="<Text>Hello</Text>"))])
    for kind in ("vsdx", "vsdm", "vstx", "vssx"):
        assert kind in officeport.SLIDES
    report = officeport.convert(src, tmp_path / "d.pdf")
    assert report["pages"] == 1 and (tmp_path / "d.pdf").read_bytes()[:5] == b"%PDF-"
    bad = tmp_path / "bad.vsdx"
    bad.write_bytes(b"not a zip")
    with pytest.raises(OfficeportError):
        officeport.convert(bad, tmp_path / "b.pdf")
    empty = tmp_path / "e.vsdx"
    with zipfile.ZipFile(empty, "w") as z:
        z.writestr("visio/document.xml", "<x/>")
    with pytest.raises(OfficeportError):
        officeport.convert(empty, tmp_path / "e.pdf")
    only_back = write_vsdx(tmp_path / "o.vsdx", [({"ID": "0", "Background": "1"}, page_sheet(), "")])
    with pytest.raises(OfficeportError, match="no foreground pages"):
        officeport.convert(only_back, tmp_path / "o.pdf")


# --- shadows, no-theme values and dash lengths (16g-2) ---------------------------------------------------------------

def test_a_shadow_is_drawn_under_the_shape_at_its_offset(tmp_path):
    out, _ = draw(tmp_path, red(body=shadow()))
    ops = out[0]["ops"]
    green, body = fills(out[0], "00FF00"), fills(out[0], "FF0000")
    assert green and body and ops.index(green[0]) < ops.index(body[0])  # under the shape
    gx0, gy0, gx1, gy1 = extent(green[0])
    rx0, ry0, rx1, ry1 = extent(body[0])
    assert (round(gx0 - rx0, 1), round(gy0 - ry0, 1)) == (7.2, 7.2)  # 0.1 in right, 0.1 in down (y up in the shape)
    assert (round(gx1 - gx0, 1), round(gy1 - gy0, 1)) == (round(rx1 - rx0, 1), round(ry1 - ry0, 1))


def test_shadow_pattern_0_and_inner_shadows_draw_nothing(tmp_path):
    out, _ = draw(tmp_path, red(body=shadow().replace("'ShdwPattern' V='1'", "'ShdwPattern' V='0'")))
    assert not fills(out[0], "00FF00")
    out, painter = draw(tmp_path, red(body=shadow(kind=3)))
    assert not fills(out[0], "00FF00")
    assert painter.unsupported["inner shadows (not drawn)"] == 1


def test_shadow_type_0_takes_the_page_default_shadow(tmp_path):
    sheet = page_sheet(extra=cells(ShdwType=1, ShdwOffsetX=0.2, ShdwOffsetY=0.3))
    out, _ = draw(tmp_path, pages=[({"ID": "0", "Name": "P"}, sheet, red(body=shadow(kind=0, dx=0.9, dy=0.9)))])
    gx0, gy0, *_ = extent(fills(out[0], "00FF00")[0])
    rx0, ry0, *_ = extent(fills(out[0], "FF0000")[0])
    assert (round(gx0 - rx0, 1), round(gy0 - ry0, 1)) == (14.4, -21.6)


def test_shadow_transparency_and_scale(tmp_path):
    out, _ = draw(tmp_path, red(body=shadow(dx=0, dy=0, ShdwForegndTrans=0.6, ShapeShdwScaleFactor=2)))
    green = fills(out[0], "00FF00")[0]
    assert round(green[6], 2) == 0.4
    gx0, _gy0, gx1, _gy1 = extent(green)
    rx0, _ry0, rx1, _ry1 = extent(fills(out[0], "FF0000")[0])
    assert round(gx1 - gx0, 1) == round(2 * (rx1 - rx0), 1) and round((gx0 + gx1) / 2, 1) == round((rx0 + rx1) / 2, 1)


def test_a_line_casts_its_shadow_as_a_line(tmp_path):
    line = shape(1, 2, 3, 2, 1, cells(LineColor="#000000", LineWeight=1 / 72) + shadow("#0000ff"),
                 geometry=False) + ""
    line = line.replace("</Shape>", "<Section N='Geometry' IX='0'>" + cells(NoFill=1)
                        + "<Row T='MoveTo' IX='1'>" + cells(X=0, Y=0) + "</Row><Row T='LineTo' IX='2'>"
                        + cells(X=2, Y=0) + "</Row></Section></Shape>")
    out, _ = draw(tmp_path, line)
    blue = strokes(out[0], "0000FF")
    assert blue and not fills(out[0], "0000FF")


THEME_SHADOW = THEME.replace("</a:fmtScheme>", "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>"
                             "<a:effectStyle><a:effectLst><a:outerShdw dist='91440' dir='5400000' blurRad='0'>"
                             "<a:srgbClr val='0000FF'><a:alpha val='50000'/></a:srgbClr></a:outerShdw></a:effectLst>"
                             "</a:effectStyle></a:effectStyleLst></a:fmtScheme>")


def test_a_themed_shadow_comes_from_the_theme_effect_style(tmp_path):
    themed = cells(ShdwPattern="Themed", ShdwForegnd="Themed", ShdwForegndTrans="Themed", ShapeShdwType="Themed",
                   ShapeShdwOffsetX="Themed", ShapeShdwOffsetY="Themed")
    out, _ = draw(tmp_path, red(body=themed + cells(QuickStyleEffectsMatrix=2)), theme=THEME_SHADOW)
    blue = fills(out[0], "0000FF")
    assert blue and round(blue[0][6], 2) == 0.5
    gx0, gy0, *_ = extent(blue[0])
    rx0, ry0, *_ = extent(fills(out[0], "FF0000")[0])
    assert (round(gx0 - rx0, 1), round(gy0 - ry0, 1)) == (0.0, 7.2)  # 0.1 in straight down
    out, _ = draw(tmp_path, red(body=themed + cells(QuickStyleEffectsMatrix=1)), theme=THEME_SHADOW)
    assert not fills(out[0], "0000FF")  # an effect style with no outer shadow


def test_with_no_theme_themed_cells_take_the_no_theme_values(tmp_path):
    styles = ("<StyleSheet ID='6' Name='Theme' LineStyle='0' FillStyle='0' TextStyle='0'>"
              "<Cell N='FillForegnd' V='Themed'/><Cell N='FillPattern' V='Themed'/><Cell N='LineColor' V='Themed'/>"
              "<Cell N='LinePattern' V='Themed'/><Cell N='LineWeight' V='Themed'/></StyleSheet>")
    s = shape(1, 2, 3, 2, 1).replace("LineStyle='0' FillStyle='0' TextStyle='0'", "LineStyle='6' FillStyle='6' TextStyle='6'")
    out, _ = draw(tmp_path, s, styles=styles)
    assert fills(out[0], "96AFCF")  # FillColor's "No Theme" value; FillPattern from the root style sheet (1)
    line = strokes(out[0], "1F477D")[0]  # LineColor's; LineWeight from the root style sheet (0.75 pt)
    assert round(line[4], 2) == 0.75


def test_dash_lengths_follow_the_line_weight(tmp_path):
    def dash(pattern, weight):
        body = cells(LinePattern=pattern, LineWeight=weight / 72, LineColor="#000000", FillPattern=0)
        out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, body))
        return [round(v, 2) for v in strokes(out[0])[0][5]]

    assert dash(2, 1) == [7.0, 5.0] and dash(2, 2) == [14.0, 10.0]  # as Visio's PDFs: 7 and 5 line weights
    assert dash(3, 2) == [2.0, 8.0] and dash(23, 1.5) == [1.5, 3.0]
    assert dash(9, 2) == [6.0, 2.0]  # not measured: the nearest preset (sysDash) still


def test_an_unfilled_shape_casts_only_its_outline(tmp_path):
    body = cells(FillPattern=0, LineColor="#000000") + shadow("#0000ff")
    out, _ = draw(tmp_path, shape(1, 2, 3, 2, 1, body))
    assert strokes(out[0], "0000FF") and not fills(out[0], "0000FF")


def test_a_variation_style_picks_the_theme_effect_for_the_shadow(tmp_path):
    theme = THEME_SHADOW.replace("</a:clrScheme>", VARIATIONS.replace("effectIdx='1'", "effectIdx='2'") + "</a:clrScheme>")
    themed = cells(ShdwPattern="Themed", ShdwForegnd="Themed", ShapeShdwType="Themed", ShapeShdwOffsetX="Themed",
                   ShapeShdwOffsetY="Themed", QuickStyleEffectsMatrix=100, VariationStyleIndex=0)
    out, _ = draw(tmp_path, red(body=themed), theme=theme)
    assert fills(out[0], "0000FF")  # variation style 0: effectIdx 2, the effect style with the outer shadow
