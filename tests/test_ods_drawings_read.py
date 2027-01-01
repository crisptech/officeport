# SPDX-License-Identifier: MIT OR Apache-2.0
"""The .ods reader reads the charts, shapes, lines and text boxes over the cells, keeps a chart's ranges, and names what it
leaves out."""

from __future__ import annotations

import io
import zipfile
from xml.etree import ElementTree as ET

import pytest
from xlsxcheck import check

import officeport
from officeport import sheet
from officeport.sheet import odscharts, odspictures

pdfium = pytest.importorskip("pypdfium2")
PIL = pytest.importorskip("PIL.Image")

NS = " ".join(f'xmlns:{k}="urn:oasis:names:tc:opendocument:xmlns:{v}:1.0"' for k, v in
              (("office", "office"), ("table", "table"), ("text", "text"), ("draw", "drawing"), ("style", "style"),
               ("svg", "svg-compatible"), ("fo", "xsl-fo-compatible"), ("chart", "chart"), ("number", "datastyle"),
               ("presentation", "presentation"), ("script", "script"))) + (
    ' xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"')
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

STYLES = (
    '<style:style style:name="co" style:family="table-column"><style:table-column-properties style:column-width="100pt"/></style:style>'
    '<style:style style:name="ro" style:family="table-row"><style:table-row-properties style:row-height="20pt"/></style:style>'
    '<style:style style:name="red" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000" '
    'draw:stroke="solid" svg:stroke-color="#0000ff" svg:stroke-width="2pt" draw:textarea-vertical-align="middle"/></style:style>'
    '<style:style style:name="dash" style:family="graphic"><style:graphic-properties draw:fill="none" draw:stroke="dash" '
    'draw:stroke-dash="D" svg:stroke-color="#008000" svg:stroke-width="2pt" draw:marker-end="Arrow" draw:marker-end-width="6pt"/></style:style>'
    '<style:style style:name="grad" style:family="graphic"><style:graphic-properties draw:fill="gradient" draw:fill-gradient-name="G" '
    'draw:stroke="none"/></style:style>'
    '<style:style style:name="bitmap" style:family="graphic"><style:graphic-properties draw:fill="bitmap" draw:fill-image-name="Img" '
    'draw:stroke="none"/></style:style>'
    '<style:style style:name="Pmid" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>'
    '<style:style style:name="Tbig" style:family="text"><style:text-properties fo:font-size="14pt" fo:font-weight="bold" '
    'fo:color="#c00000"/></style:style>')
COMMON = (
    '<draw:gradient draw:name="G" draw:style="linear" draw:start-color="#000000" draw:end-color="#ffffff" draw:angle="0deg"/>'
    '<draw:stroke-dash draw:name="D" draw:style="rect" draw:dots1="1" draw:dots1-length="300%" draw:distance="100%"/>'
    '<draw:marker draw:name="Arrow" svg:viewBox="0 0 20 30" svg:d="m10 0-10 30h20z"/>'
    '<draw:fill-image draw:name="Img" xlink:href="Pictures/a.png"/>')


def png() -> bytes:
    out = io.BytesIO()
    PIL.new("RGB", (8, 8), "blue").save(out, "PNG")
    return out.getvalue()


def cell(value) -> str:
    if value is None:
        return "<table:table-cell/>"
    if isinstance(value, str):
        return f'<table:table-cell office:value-type="string"><text:p>{value}</text:p></table:table-cell>'
    return f'<table:table-cell office:value-type="float" office:value="{value}"><text:p>{value}</text:p></table:table-cell>'


DATA = (("Quarter", "North", "South"), ("Q1", 10, 14), ("Q2", 20, 11), ("Q3", 15, 18))


def made(tmp_path, drawn: str = "", shapes: str = "", charts: dict | None = None, hidden_row: int | None = None,
         data=DATA, extra_styles: str = "", files: dict | None = None):
    """An .ods of 100 pt columns and 20 pt rows with `data` from A1; `drawn` is inside E2."""
    rows = ""
    for r, values in enumerate(data):
        mark = ' table:visibility="collapse"' if r == hidden_row else ""
        here = f"<table:table-cell/><table:table-cell>{drawn}</table:table-cell>" if r == 1 else ""
        rows += (f'<table:table-row table:style-name="ro"{mark}>' + "".join(cell(v) for v in values)
                 + (here if r == 1 else "") + "</table:table-row>")
    content = (f'<office:document-content {NS}><office:automatic-styles>{STYLES}{extra_styles}</office:automatic-styles>'
               '<office:body><office:spreadsheet><table:table table:name="S">'
               + (f"<table:shapes>{shapes}</table:shapes>" if shapes else "")
               + '<table:table-column table:style-name="co" table:number-columns-repeated="8"/>' + rows
               + '<table:table-row table:style-name="ro" table:number-rows-repeated="6"><table:table-cell/></table:table-row>'
               "</table:table></office:spreadsheet></office:body></office:document-content>")
    path = tmp_path / "a.ods"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", content)
        z.writestr("styles.xml", f"<office:document-styles {NS}><office:styles>{COMMON}</office:styles></office:document-styles>")
        z.writestr("Pictures/a.png", png())
        for name, text in {**(charts or {}), **(files or {})}.items():
            z.writestr(name, text)
    return path


def read(tmp_path, **more):
    wb = sheet.read(made(tmp_path, **more))
    return wb, wb.sheets[0].drawings


# ---- charts

def obj(name: str = "Object 1", x: float = 0, y: float = 0, w: float = 200, h: float = 100, more: str = "") -> str:
    return (f'<draw:frame svg:x="{x}pt" svg:y="{y}pt" svg:width="{w}pt" svg:height="{h}pt" {more}>'
            f'<draw:object xlink:href="./{name}"/></draw:frame>')


def chart(kind: str = "bar", series: str = "", plot: str = "", table: str = "", axes: str | None = None, legend: str = "bottom",
          extra: str = "") -> str:
    """A chart object's content.xml over cells B1:C4 of S."""
    if axes is None:
        axes = ('<chart:axis chart:dimension="x" chart:name="primary-x"><chart:title><text:p>Period</text:p></chart:title>'
                '<chart:categories table:cell-range-address="S.A2:S.A4"/></chart:axis>'
                '<chart:axis chart:dimension="y" chart:name="primary-y"><chart:title><text:p>Units</text:p></chart:title></chart:axis>')
    series = series or (
        '<chart:series chart:style-name="s1" chart:values-cell-range-address="S.B2:S.B4" chart:label-cell-address="S.B1:S.B1"/>'
        '<chart:series chart:style-name="s2" chart:values-cell-range-address="S.C2:S.C4" chart:label-cell-address="S.C1:S.C1"/>')
    return (f'<office:document-content {NS}><office:automatic-styles>'
            '<style:style style:name="pl" style:family="chart"><style:chart-properties ' + plot + "/></style:style>"
            '<style:style style:name="s1" style:family="chart"><style:graphic-properties draw:fill-color="#112233"/></style:style>'
            '<style:style style:name="s2" style:family="chart"><style:chart-properties chart:data-label-number="value"/>'
            '<style:graphic-properties draw:fill-color="#445566"/></style:style>'
            f"{extra}</office:automatic-styles><office:body><office:chart>"
            f'<chart:chart chart:class="chart:{kind}" svg:width="200pt" svg:height="100pt">'
            "<chart:title><text:p>Sales</text:p></chart:title>"
            f'<chart:legend chart:legend-position="{legend}"/><chart:plot-area chart:style-name="pl">{axes}{series}</chart:plot-area>'
            f"{table}</chart:chart></office:chart></office:body></office:document-content>")


def charted(tmp_path, content: str, cells=DATA, **more):
    wb = sheet.read(made(tmp_path, drawn=obj(), charts={"Object 1/content.xml": content}, data=cells, **more))
    (d,) = wb.sheets[0].drawings
    return wb, d, d.chart


def test_a_chart_is_read_with_its_cells_and_ranges(tmp_path):
    wb, d, ch = charted(tmp_path, chart())
    assert (d.kind, ch.kind, ch.title, ch.legend) == ("chart", "col", "Sales", "b")
    assert (ch.cat_title.text, ch.val_title.text) == ("Period", "Units")
    north, south = ch.series
    assert (north.name, north.vals, north.cats, north.color) == ("North", [10.0, 20.0, 15.0], ["Q1", "Q2", "Q3"], "112233")
    assert (south.labels, south.color, north.labels) == (True, "445566", False)
    assert (north.val_ref, north.name_ref, north.cat_ref) == ("S!$B$2:$B$4", "S!$B$1", "S!$A$2:$A$4")
    assert d.start == (1, 0.0, 4, 0.0) and d.size == (200.0, 100.0) and not wb.lost


@pytest.mark.parametrize("plot, grouping, kind", [
    ('chart:stacked="true"', "stacked", "col"), ('chart:percentage="true"', "percentStacked", "col"),
    ('chart:vertical="true"', "clustered", "bar"), ("", "clustered", "col")])
def test_stacking_and_bars(tmp_path, plot, grouping, kind):
    _wb, _d, ch = charted(tmp_path, chart(plot=plot))
    assert (ch.grouping, ch.kind) == (grouping, kind)


@pytest.mark.parametrize("name, kind", [("line", "line"), ("area", "area"), ("circle", "pie"), ("ring", "doughnut"),
                                        ("radar", "radar"), ("scatter", "scatter"), ("bubble", "bubble")])
def test_every_kind_the_slides_read(tmp_path, name, kind):
    series = ""
    if name in ("scatter", "bubble"):
        domains = '<chart:domain table:cell-range-address="S.C2:S.C4"/>' if name == "bubble" else ""
        values = "S.D2:S.D4" if name == "bubble" else "S.C2:S.C4"  # a bubble series' values are its sizes
        series = (f'<chart:series chart:values-cell-range-address="{values}">' + domains
                  + '<chart:domain table:cell-range-address="S.B2:S.B4"/></chart:series>')
    four = (("Quarter", "North", "South", "Size"), ("Q1", 10, 14, 3), ("Q2", 20, 11, 5), ("Q3", 15, 18, 4))
    wb, _d, ch = charted(tmp_path, chart(name, series=series), cells=four)
    assert ch.kind == kind and ch.series and not wb.lost
    one = ch.series[0]
    if name == "scatter":
        assert (one.xs, one.vals, one.cat_ref, one.val_ref) == ([10.0, 20.0, 15.0], [14.0, 11.0, 18.0], "S!$B$2:$B$4", "S!$C$2:$C$4")
    elif name == "bubble":
        assert (one.vals, one.sizes, one.size_ref) == ([14.0, 11.0, 18.0], [3.0, 5.0, 4.0], "S!$D$2:$D$4")
        assert (one.cat_ref, one.val_ref) == ("S!$B$2:$B$4", "S!$C$2:$C$4")


def test_a_second_value_axis(tmp_path):
    axes = ('<chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="S.A2:S.A4"/></chart:axis>'
            '<chart:axis chart:dimension="y" chart:name="primary-y"/><chart:axis chart:dimension="y" chart:name="secondary-y">'
            "<chart:title><text:p>Far</text:p></chart:title></chart:axis>")
    series = ('<chart:series chart:values-cell-range-address="S.B2:S.B4"/>'
              '<chart:series chart:values-cell-range-address="S.C2:S.C4" chart:class="chart:line" chart:attached-axis="secondary-y"/>')
    _wb, _d, ch = charted(tmp_path, chart(series=series, axes=axes))
    assert [s.second for s in ch.series] == [False, True] and ch.series[1].kind == "line" and ch.second.title.text == "Far"
    _wb, _d, ch = charted(tmp_path, chart())
    assert ch.second is None


def test_the_cells_win_over_the_charts_own_table(tmp_path):
    table = ('<table:table table:name="local-table"><table:table-row><table:table-cell/><table:table-cell><text:p>Old</text:p></table:table-cell>'
             '</table:table-row><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell>'
             '<table:table-cell office:value-type="float" office:value="99"><text:p>99</text:p></table:table-cell></table:table-row></table:table>')
    _wb, _d, ch = charted(tmp_path, chart(table=table))
    assert ch.series[0].vals == [10.0, 20.0, 15.0]


def test_hidden_rows_are_left_out_of_a_chart(tmp_path):
    _wb, _d, ch = charted(tmp_path, chart(), hidden_row=2)
    assert ch.series[0].vals == [10.0, 15.0] and ch.series[0].cats == ["Q1", "Q3"]
    included = chart(extra='<style:style style:name="h" style:family="chart"><style:chart-properties chart:include-hidden-cells="true"/></style:style>')
    _wb, _d, ch = charted(tmp_path, included, hidden_row=2)
    assert ch.series[0].vals == [10.0, 20.0, 15.0]


def table_of(*rows) -> str:
    def one(v):
        if v is None:
            return "<table:table-cell/>"
        if isinstance(v, tuple):  # (value, the range it stands for)
            return (f'<table:table-cell office:value-type="float" office:value="{v[0]}"><text:p>{v[0]}</text:p>'
                    f"<draw:g><svg:desc>{v[1]}</svg:desc></draw:g></table:table-cell>")
        return f"<table:table-cell><text:p>{v}</text:p></table:table-cell>"
    return '<table:table table:name="local-table">' + "".join(
        "<table:table-row>" + "".join(one(v) for v in row) + "</table:table-row>" for row in rows) + "</table:table>"


def test_a_range_of_another_file_reads_the_charts_own_table(tmp_path):
    series = ("<chart:series chart:values-cell-range-address=\"'other.ods'#Sheet.D2:'other.ods'#Sheet.D3\" "
              'chart:label-cell-address="S.B1:S.B1"/>')
    table = table_of((None, "Old"), ("a", (5, "'other.ods'#Sheet.D2:'other.ods'#Sheet.D3")), ("b", 7))
    axes = '<chart:axis chart:dimension="x" chart:name="primary-x"/><chart:axis chart:dimension="y" chart:name="primary-y"/>'
    wb, _d, ch = charted(tmp_path, chart(series=series, table=table, axes=axes))
    assert ch.series[0].vals == [5.0, None] or ch.series[0].vals == [5.0, 7.0]
    assert ch.series[0].val_ref == "" and not wb.lost


def test_a_literal_series_name(tmp_path):
    series = '<chart:series chart:values-cell-range-address="S.B2:S.B4" loext:label-string="&quot;Mine&quot;"/>'
    _wb, _d, ch = charted(tmp_path, chart(series=series))
    assert ch.series[0].name == "Mine" and ch.series[0].name_ref == ""


def test_a_chart_of_a_kind_not_drawn_is_named(tmp_path):
    wb = sheet.read(made(tmp_path, drawn=obj(), charts={"Object 1/content.xml": chart("surface")}))
    assert wb.sheets[0].drawings == []
    assert wb.lost[f"{odscharts.KINDS_LEFT_OUT} (surface)"] == 1


@pytest.mark.parametrize("content", ["<not xml", f"<office:document-content {NS}><chart:chart/></office:document-content>"])
def test_a_damaged_chart_is_named(tmp_path, content):
    wb = sheet.read(made(tmp_path, drawn=obj(), charts={"Object 1/content.xml": content}))
    assert wb.sheets[0].drawings == [] and wb.lost[odscharts.LEFT_OUT] == 1


def test_an_object_that_is_no_chart_is_drawn_from_its_picture_or_named(tmp_path):
    math = f"<office:document-content {NS}/>"
    picture = '<draw:image xlink:href="Pictures/a.png"/>'
    with_picture = obj().replace("</draw:frame>", picture + "</draw:frame>")
    wb = sheet.read(made(tmp_path, drawn=with_picture, charts={"Object 1/content.xml": math}))
    assert [d.kind for d in wb.sheets[0].drawings] == ["picture"] and wb.lost[odspictures.REPLACED] == 1
    wb = sheet.read(made(tmp_path, drawn=obj(), charts={"Object 1/content.xml": math}))
    assert wb.sheets[0].drawings == [] and wb.lost[odspictures.OBJECTS] == 1


def test_a_chart_is_written_linked_to_its_cells(tmp_path):
    wb = sheet.read(made(tmp_path, drawn=obj(), charts={"Object 1/content.xml": chart()}))
    sheet.write(wb, tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        text = z.read("xl/charts/chart1.xml").decode()
    assert "S!$B$2:$B$4" in text and "S!$C$1" in text and "S!$A$2:$A$4" in text
    assert check(tmp_path / "out.xlsx") == []
    back = sheet.read(tmp_path / "out.xlsx")
    assert back.sheets[0].drawings[0].chart.series[1].vals == [14.0, 11.0, 18.0]
    sheet.write(wb, tmp_path / "out.ods")
    again = sheet.read(tmp_path / "out.ods")
    (d,) = again.sheets[0].drawings
    assert [s.val_ref for s in d.chart.series] == ["S!$B$2:$B$4", "S!$C$2:$C$4"] and d.chart.title == "Sales"


def test_a_chart_on_the_sheet_and_no_frame_when_the_file_says_none(tmp_path):
    wb = sheet.read(made(tmp_path, shapes=obj(x=10, y=15), charts={"Object 1/content.xml": chart()}))
    (d,) = wb.sheets[0].drawings
    assert d.start == (0, 15.0, 0, 10.0) and d.frame is False


# ---- shapes and text boxes

def shape(tag: str = "custom-shape", kind: str = "ooxml-rightArrow", x=10, y=5, w=80, h=40, more: str = "", inner: str = "",
          style: str = "red", geometry: str = "") -> str:
    eg = ""
    if tag == "custom-shape":
        eg = f'<draw:enhanced-geometry draw:type="{kind}" svg:viewBox="0 0 21600 21600" {geometry}/>'
    at = f'svg:x="{x}pt" svg:y="{y}pt" svg:width="{w}pt" svg:height="{h}pt"' if x is not None else f'svg:width="{w}pt" svg:height="{h}pt"'
    return f'<draw:{tag} {at} draw:style-name="{style}" {more}>{inner}{eg}</draw:{tag}>'


TEXT = ('<text:p text:style-name="Pmid"><text:span text:style-name="Tbig">Big</text:span> small</text:p>')


def one(tmp_path, drawn: str, **more):
    wb, drawings = read(tmp_path, drawn=drawn, **more)
    assert len(drawings) == 1, (drawings, wb.lost)
    return wb, drawings[0]


def geometry(d) -> ET.Element:
    props = d.shape.sp.find(P + "spPr")
    return props.find(A + "prstGeom") if props.find(A + "prstGeom") is not None else props.find(A + "custGeom")


def test_a_preset_shape_keeps_its_name_and_modifiers(tmp_path):
    wb, d = one(tmp_path, shape(geometry='draw:modifiers="30000 60000"'))
    g = geometry(d)
    assert d.kind == "shape" and g.get("prst") == "rightArrow" and [x.get("fmla") for x in g.iter(A + "gd")] == ["val 30000", "val 60000"]
    assert d.start == (1, 5.0, 4, 10.0) and d.size == (80.0, 40.0) and not wb.lost


@pytest.mark.parametrize("drawn, name", [
    (shape("rect"), "rect"), (shape("ellipse"), "ellipse"), (shape("rect", more='draw:corner-radius="8pt"'), "roundRect"),
    (shape(kind="ellipse"), "ellipse")])
def test_plain_shapes(tmp_path, drawn, name):
    _wb, d = one(tmp_path, drawn)
    assert geometry(d).get("prst") == name
    props = d.shape.sp.find(P + "spPr")
    assert props.find(f"{A}solidFill/{A}srgbClr").get("val") == "FF0000" and props.find(f"{A}ln").get("w") == "25400"


def test_a_path_of_its_own_is_in_whole_numbers(tmp_path):
    custom = shape(kind="non-primitive", geometry='draw:enhanced-path="M 0 0 L 21600 0 10800.5 21600 Z N"')
    _wb, d = one(tmp_path, custom)
    g = geometry(d)
    assert g.tag == A + "custGeom"
    values = [v for el in g.iter() for k, v in el.attrib.items() if k in ("x", "y", "w", "h")]
    assert values and all(v.lstrip("-").isdigit() for v in values)


def test_polygon_path_connector_and_line(tmp_path):
    poly = '<draw:polygon svg:x="0pt" svg:y="0pt" svg:width="40pt" svg:height="40pt" svg:viewBox="0 0 10 10" draw:points="0,0 10,0 5,10" draw:style-name="red"/>'
    path = '<draw:path svg:x="0pt" svg:y="0pt" svg:width="40pt" svg:height="40pt" svg:viewBox="0 0 10 10" svg:d="M0 0 L10 10" draw:style-name="dash"/>'
    line = '<draw:line svg:x1="90pt" svg:y1="30pt" svg:x2="10pt" svg:y2="30pt" draw:style-name="dash"/>'
    bent = ('<draw:connector svg:x1="0pt" svg:y1="0pt" svg:x2="36pt" svg:y2="36pt" svg:d="M0 0h1270v1270" svg:viewBox="0 0 1271 1271" '
            'draw:style-name="dash"/>')
    straight = ('<draw:connector svg:x1="0pt" svg:y1="0pt" svg:x2="36pt" svg:y2="18pt" svg:d="M0 0l1270 635" svg:viewBox="0 0 1271 636" '
                'draw:style-name="dash"/>')
    wb, drawn = read(tmp_path, drawn=poly + path + line + bent + straight)
    names = [geometry(d).get("prst") for d in drawn]
    assert names == [None, None, "line", None, "line"] and not wb.lost
    assert len(drawn[0].shape.sp.findall(f".//{A}lnTo")) == 2
    flat = drawn[2]
    assert flat.size == (80.0, 0.0) and flat.shape.sp.find(f"{P}spPr/{A}xfrm").get("flipH") == "1"
    ln = drawn[3].shape.sp.find(f"{P}spPr/{A}ln")
    assert ln.find(A + "tailEnd") is not None and (ln.find(A + "prstDash") is not None or ln.find(A + "custDash") is not None)


def test_flips_turns_and_the_text(tmp_path):
    turned = shape(x=None, more='draw:transform="rotate (-0.523598775598299) translate (20pt 30pt)"', inner=TEXT,
                   geometry='draw:mirror-horizontal="true" draw:mirror-vertical="true"')
    _wb, d = one(tmp_path, turned)
    xfrm = d.shape.sp.find(f"{P}spPr/{A}xfrm")
    assert (xfrm.get("flipH"), xfrm.get("flipV")) == ("1", "1") and d.turn == pytest.approx(30, abs=0.1) and d.inside is None
    words = d.words
    ((runs, side),) = words.paragraphs
    assert side == "center" and words.down == "center"
    assert [(t, f.size, f.bold, f.color) for t, f in runs] == [("Big", 14.0, True, "C00000"), (" small", 18.0, False, "000000")]


def test_a_shape_on_its_side_has_the_anchor_that_covers_it(tmp_path):
    side = shape(x=None, more='draw:transform="rotate (-1.5707963267949) translate (30pt 90pt)"')
    _wb, d = one(tmp_path, side)
    assert d.end is not None and d.inside is not None and d.turn == pytest.approx(90, abs=0.1)


def test_a_group_shares_one_anchor(tmp_path):
    grouped = "<draw:g>" + shape(x=0, y=0, w=20, h=20) + shape("ellipse", x=60, y=20, w=20, h=20) + "</draw:g>"
    wb, drawn = read(tmp_path, drawn=grouped)
    assert [d.inside for d in drawn] == [(0.0, 0.0, 0.25, 0.5), (0.75, 0.5, 0.25, 0.5)]
    assert {(d.start, d.size) for d in drawn} == {((1, 0.0, 4, 0.0), (80.0, 40.0))} and not wb.lost


def test_a_text_box_frame(tmp_path):
    box = f'<draw:frame svg:x="0pt" svg:y="0pt" svg:width="90pt" svg:height="30pt" draw:style-name="red"><draw:text-box>{TEXT}</draw:text-box></draw:frame>'
    _wb, d = one(tmp_path, box)
    assert geometry(d).get("prst") == "rect" and d.words.paragraphs[0][0][0][0] == "Big"
    empty = box.replace(TEXT, "")
    _wb, d = one(tmp_path, empty)
    assert d.words is None


def test_shapes_of_the_sheet_and_links(tmp_path):
    linked = f'<draw:a xlink:href="https://example.org/">{shape("rect")}</draw:a>'
    wb, drawings = read(tmp_path, shapes=linked)
    (d,) = drawings
    assert d.link == "https://example.org/" and d.start == (0, 5.0, 0, 10.0) and not wb.lost
    click = ('<office:event-listeners><presentation:event-listener script:event-name="dom:click" presentation:action="show" '
             'xlink:href="https://example.org/click"/></office:event-listeners>')
    _wb, (d,) = read(tmp_path, shapes=shape("rect", inner=click))
    assert d.link == "https://example.org/click"


def test_z_order(tmp_path):
    _wb, drawn = read(tmp_path, drawn=shape("ellipse", more='draw:z-index="5"') + shape("rect", more='draw:z-index="1"'))
    assert [geometry(d).get("prst") for d in drawn] == ["rect", "ellipse"]


def test_fills_that_are_gradients_and_pictures(tmp_path):
    wb, drawn = read(tmp_path, drawn=shape("rect", style="grad") + shape("rect", style="bitmap"))
    assert drawn[0].shape.sp.find(f"{P}spPr/{A}gradFill") is not None
    assert drawn[1].shape.sp.find(f"{P}spPr/{A}blipFill") is not None
    assert wb.pictures["Pictures/a.png"] == png() and not wb.lost


def test_what_is_not_read_is_named(tmp_path):
    cells = ('<draw:control svg:x="0pt" svg:y="0pt" svg:width="9pt" svg:height="9pt"/>'
             '<draw:measure svg:x1="0pt" svg:y1="0pt" svg:x2="9pt" svg:y2="9pt"/>'
             + shape("rect", more='draw:display="none"'))
    wb, drawn = read(tmp_path, drawn=cells)
    assert drawn == []
    assert wb.lost[odspictures.CONTROLS] == 1 and wb.lost[odspictures.OTHERS] == 1 and wb.unprinted == 1


def test_bullets_and_links_in_shape_text_are_named(tmp_path):
    bullets = ('<text:list text:style-name="L"><text:list-item><text:p><text:a xlink:href="https://example.org/">a</text:a></text:p>'
               '</text:list-item></text:list>')
    style = ('<text:list-style style:name="L"><text:list-level-style-bullet text:level="1" text:bullet-char="*"/></text:list-style>')
    wb, _d = one(tmp_path, shape("rect", inner=bullets), extra_styles=style)
    assert wb.lost["Bullets and numbers in the text of shapes over cells left out"] == 1
    assert wb.lost["Links in the text of shapes over cells left out"] == 1
    wb, _d = one(tmp_path, shape("rect", inner=TEXT))
    assert not wb.lost


@pytest.mark.parametrize("more", [{"w": 0, "h": 0}, {"w": -5}, {"w": "1e400"}, {"w": 1e9}, {"x": "nonsense", "w": "nonsense"}])
def test_a_shape_with_no_sensible_size_is_named(tmp_path, more):
    wb, drawn = read(tmp_path, drawn=shape("rect", **more))
    assert drawn == [] and wb.lost[odspictures.UNREADABLE] == 1


@pytest.mark.parametrize("damage", [
    'draw:transform="rotate(x) matrix(1) translate()"', 'draw:z-index="top"',
    'draw:corner-radius="1e999pt"', 'draw:id="x" svg:rx="nonsense"'])
def test_damage_never_raises(tmp_path, damage):
    read(tmp_path, drawn=shape("rect", more=damage))
    read(tmp_path, drawn=shape("rect", style="nothing"))


def test_deep_groups_and_many_shapes(tmp_path, monkeypatch):
    deep = "<draw:g>" * 200 + shape("rect") + "</draw:g>" * 200
    wb, drawn = read(tmp_path, drawn=deep)
    assert drawn == [] and wb.lost[odspictures.UNREADABLE] >= 1
    monkeypatch.setattr(odspictures, "MAX_DRAWINGS", 3)
    wb, drawn = read(tmp_path, drawn="<draw:g>" + shape("rect") * 10 + "</draw:g>")
    assert len(drawn) <= 3 and wb.unprinted >= 1


def test_a_damaged_path_never_raises(tmp_path):
    for path in ("M", "M 1e999 0 L ?f9 $7 Z N", "G 1 2", "Z Z Z N N", "M 0 0 L " + "1 " * 9999):
        read(tmp_path, drawn=shape(kind="non-primitive", geometry=f'draw:enhanced-path="{path}"'))


def test_writers_keep_the_shapes(tmp_path):
    drawn = (shape(inner=TEXT, geometry='draw:modifiers="30000 60000"') + shape("ellipse", style="grad")
             + shape("rect", style="dash") + shape("rect", style="bitmap")
             + '<draw:line svg:x1="0pt" svg:y1="0pt" svg:x2="90pt" svg:y2="40pt" draw:style-name="dash"/>'
             + shape(x=None, more='draw:transform="rotate (-1.5707963267949) translate (30pt 90pt)"')
             + "<draw:g>" + shape(x=0, y=0, w=20, h=20) + shape("ellipse", x=60, y=20, w=20, h=20) + "</draw:g>")
    wb = sheet.read(made(tmp_path, drawn=drawn))
    before = len(wb.sheets[0].drawings)
    sheet.write(wb, tmp_path / "out.xlsx")
    assert check(tmp_path / "out.xlsx") == [] and len(sheet.read(tmp_path / "out.xlsx").sheets[0].drawings) == before
    wb = sheet.read(made(tmp_path, drawn=drawn))
    sheet.write(wb, tmp_path / "out.ods")
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        content, styles = z.read("content.xml").decode(), z.read("styles.xml").decode()
    ET.fromstring(content)
    ET.fromstring(styles)
    assert "stroke-dash" in styles and "gradient" in styles and "marker" in styles and "fill-image" in styles
    back = sheet.read(tmp_path / "out.ods")
    assert len(back.sheets[0].drawings) == before
    assert back.sheets[0].drawings[0].words.paragraphs[0][0][0][0] == "Big"


def test_the_shapes_are_painted(tmp_path):
    officeport.convert(made(tmp_path, shapes=shape("rect", x=20, y=200, w=100, h=60)), tmp_path / "a.pdf")
    page = pdfium.PdfDocument(tmp_path / "a.pdf")[0].render(scale=1).to_pil().convert("RGB")
    reds = sum(c for c, p in page.getcolors(1_000_000) if p == (255, 0, 0))
    assert reds > 100 * 60 * 0.8
    officeport.convert(made(tmp_path), tmp_path / "b.pdf")
    page = pdfium.PdfDocument(tmp_path / "b.pdf")[0].render(scale=1).to_pil().convert("RGB")
    assert not any(p == (255, 0, 0) for _c, p in page.getcolors(1_000_000))


def test_a_line_of_no_length_is_named(tmp_path):
    wb, drawn = read(tmp_path, drawn='<draw:line svg:x1="5pt" svg:y1="5pt" svg:x2="5pt" svg:y2="5pt" draw:style-name="dash"/>')
    assert drawn == [] and wb.lost[odspictures.UNREADABLE] == 1
