"""Writing presentations as OpenDocument presentations (officeport.odpwrite, M16 16i): one test per writer rule, on
decks built in code (deckmake). Each is shown failing with its piece of the writer taken out."""

from __future__ import annotations

import base64
import io
import zipfile
from xml.etree import ElementTree as ET

import pytest
from deckmake import OD, deck, para, sp

import officeport
from officeport import odpwrite

N = odpwrite.NS
PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEklEQVR4nGP4z8DAwMDAxAAAAB8ABOHX2fQAAAAASUVORK5CYII=")


def q(name: str) -> str:
    prefix, local = name.split(":")
    return "{" + N[prefix] + "}" + local


def write(tmp_path, *args, **kwargs):
    src = deck(tmp_path / "in.pptx", *args, **kwargs)
    out = tmp_path / "out.odp"
    report = officeport.write_slides(src, out)
    z = zipfile.ZipFile(out)
    return report, z, ET.fromstring(z.read("content.xml")), ET.fromstring(z.read("styles.xml"))


def styles_of(*roots) -> dict:
    """style name -> {kind: {attr: value}} over the automatic and common styles of the roots."""
    out = {}
    for root in roots:
        for st in root.iter(q("style:style")):
            props = {}
            for child in st:
                props[child.tag.split("}")[1]] = {k.split("}")[1] if "}" in k else k: v for k, v in child.attrib.items()}
            out[st.get(q("style:name"))] = props
    return out


def pages(content):
    return content.findall(".//" + q("draw:page"))


def texts(el) -> list:
    return ["".join(p.itertext()) for p in el.iter(q("text:p"))]


def test_the_package_is_valid_odf(tmp_path):
    _r, z, _c, _s = write(tmp_path, [sp("t", 10, 10, 200, 50, para("Hello"))],
                          parts={"ppt/media/image1.png": PNG},
                          slide_rels=[f'<Relationship Id="rId5" Type="{OD}/image" Target="../media/image1.png"/>'])
    infos = z.infolist()
    assert infos[0].filename == "mimetype" and infos[0].compress_type == zipfile.ZIP_STORED
    assert z.read("mimetype") == b"application/vnd.oasis.opendocument.presentation"
    man = ET.fromstring(z.read("META-INF/manifest.xml"))
    listed = {e.get(q("manifest:full-path")) for e in man.iter(q("manifest:file-entry"))}
    assert {i.filename for i in infos} - {"mimetype", "META-INF/manifest.xml"} <= listed
    assert {"/", "content.xml", "styles.xml", "meta.xml"} <= listed
    for name in ("content.xml", "styles.xml", "meta.xml"):
        root = ET.fromstring(z.read(name))
        assert root.get(q("office:version")) == "1.3"


def test_the_slide_size_is_the_page_layout(tmp_path):
    _r, _z, _c, styles = write(tmp_path, [""], size=(960, 540))
    props = styles.find(".//" + q("style:page-layout-properties"))
    assert props.get(q("fo:page-width")) == "960pt" and props.get(q("fo:page-height")) == "540pt"


def test_master_and_layout_shapes_go_on_the_master_page_not_the_slides(tmp_path):
    _r, _z, content, styles = write(tmp_path, [sp("own", 10, 10, 100, 40, para("Slide text")), ""],
                                    layout_tree=sp("lay", 0, 500, 720, 40, para("Layout band")),
                                    master_tree=sp("mas", 0, 0, 720, 20, para("Master band")),
                                    slide_attrs=["", 'showMasterSp="0"'])
    masters = styles.findall(".//" + q("style:master-page"))
    assert len(masters) == 1
    assert texts(masters[0]) == ["Master band", "Layout band"]  # the master's first, under the layout's
    assert texts(pages(content)[0]) == ["Slide text"]
    st = styles_of(content)
    second = st[pages(content)[1].get(q("draw:style-name"))]["drawing-page-properties"]
    assert second["background-objects-visible"] == "false"


def test_hidden_slides_stay_hidden(tmp_path):
    _r, _z, content, _s = write(tmp_path, ["", ""], slide_attrs=["", 'show="0"'])
    st = styles_of(content)
    assert pages(content)[0].get(q("draw:style-name")) is None
    assert st[pages(content)[1].get(q("draw:style-name"))]["drawing-page-properties"]["visibility"] == "hidden"


def test_a_slides_own_background_is_its_drawing_page_fill(tmp_path):
    bg = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
    _r, _z, content, styles = write(tmp_path, [""], bg=bg)
    dp = styles_of(content)[pages(content)[0].get(q("draw:style-name"))]["drawing-page-properties"]
    assert dp["fill"] == "solid" and dp["fill-color"] == "#123456"
    master_dp = styles_of(styles)[styles.find(".//" + q("style:master-page")).get(q("draw:style-name"))]
    assert master_dp["drawing-page-properties"]["fill-color"] == "#ffffff"  # no background in the master: paper


def test_a_preset_shape_is_its_path_with_its_text_area(tmp_path):
    shape = sp("tri", 100, 100, 200, 100, geom="triangle").replace(
        '<a:avLst/>', '<a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst>')
    oval = sp("o", 100, 300, 200, 100, para("In the oval"), geom="ellipse")
    _r, _z, content, _s = write(tmp_path, [shape + oval])
    tri, ell = (s.find(q("draw:enhanced-geometry")) for s in content.iter(q("draw:custom-shape")))
    assert tri.get(q("draw:type")) == "non-primitive" and tri.get(q("svg:viewBox")) == "0 0 20000 10000"
    # the standard's path: the bottom left corner, the apex at a quarter of the width (adj 25 %), the bottom right
    assert tri.get(q("draw:enhanced-path")).startswith("M 0 10000 L 5000 0 L 20000 10000 Z")
    # an ellipse's text area is the rectangle inside it (20.1.9.18: l = w/2 - w/2 cos 45 degrees)
    assert ell.get(q("draw:text-areas")) == "2929 1464 17071 8536"


def test_the_reader_takes_a_text_area_given_in_numbers_as_padding(tmp_path):
    src = deck(tmp_path / "in.pptx", [sp("o", 100, 100, 200, 100, para("In the oval"), geom="ellipse")])
    out = tmp_path / "out.odp"
    officeport.write_slides(src, out)
    from officeport import odp
    d = odp.OdpDeck(out)
    body_pr = d.xml(d.slides[0]).find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr")
    # 7.2 pt of inset plus the 29.29 pt from the box's left to the ellipse's text area
    assert abs(int(body_pr.get("lIns")) / 12700 - (7.2 + 29.29)) < 0.05


def test_a_turned_shape_has_its_turn_and_a_flipped_one_its_path_mirrored(tmp_path):
    turned = sp("r", 100, 100, 200, 100, geom="rtTriangle").replace('<a:xfrm>', '<a:xfrm rot="5400000">')
    flipped = sp("f", 100, 300, 200, 100, geom="rtTriangle").replace('<a:xfrm>', '<a:xfrm flipH="1">')
    _r, _z, content, _s = write(tmp_path, [turned + flipped])
    shapes = content.findall(".//" + q("draw:custom-shape"))
    tr = shapes[0].get(q("draw:transform"))
    assert tr.startswith("rotate(-1.570796)"), tr
    assert "translate(250pt 50pt)" in tr  # the box's top left corner turned about the centre (200, 150)
    plain = shapes[1].find(q("draw:enhanced-geometry")).get(q("draw:enhanced-path"))
    # the standard's path (bottom left, top left, bottom right) mirrored: the right angle moved to the bottom right
    assert plain.startswith("M 20000 10000 L 20000 0 L 0 10000 Z"), plain
    assert shapes[1].find(q("draw:enhanced-geometry")).get(q("draw:type")) == "non-primitive"


def test_a_group_places_its_children_on_the_slide(tmp_path):
    child = sp("c", 0, 0, 100, 100, geom="ellipse")
    group = ('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
             '<a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="2540000"/><a:chOff x="0" y="0"/>'
             f'<a:chExt cx="1270000" cy="1270000"/></a:xfrm></p:grpSpPr>{child}</p:grpSp>')
    _r, _z, content, _s = write(tmp_path, [group])
    g = content.find(".//" + q("draw:g"))
    shape = g.find(q("draw:custom-shape"))
    assert (shape.get(q("svg:x")), shape.get(q("svg:y")), shape.get(q("svg:width"))) == ("100pt", "100pt", "200pt")


def test_a_line_is_a_draw_line_with_its_arrowheads_and_dashes(tmp_path):
    ln = ('<a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/>'
          '<a:tailEnd type="triangle" w="lg" len="lg"/></a:ln>')
    _r, _z, content, styles = write(tmp_path, [sp("l", 100, 100, 200, 0, geom="line", sppr=ln).replace(
        '<a:xfrm>', '<a:xfrm flipV="1">')])
    line = content.find(".//" + q("draw:line"))
    assert [line.get(q(k)) for k in ("svg:x1", "svg:y1", "svg:x2", "svg:y2")] == ["100pt", "100pt", "300pt", "100pt"]
    g = styles_of(content)[line.get(q("draw:style-name"))]["graphic-properties"]
    assert g["stroke"] == "dash" and g["stroke-color"] == "#ff0000" and g["stroke-width"] == "2pt"
    assert g["marker-end"].startswith("Triangle") and g["marker-end-width"] == "10pt" and "marker-start" not in g
    names = {m.get(q("draw:name")) for m in styles.iter(q("draw:marker"))}
    assert g["marker-end"] in names
    dash = styles.find(".//" + q("draw:stroke-dash"))
    assert dash.get(q("draw:dots1-length")) == "400%" and dash.get(q("draw:distance")) == "300%"


def test_fills_solid_with_alpha_and_gradients(tmp_path):
    solid = '<a:solidFill><a:srgbClr val="00FF00"><a:alpha val="40000"/></a:srgbClr></a:solidFill>'
    grad = ('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000">'
            '<a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>')
    _r, _z, content, styles = write(tmp_path, [sp("a", 0, 0, 100, 100, sppr=solid, geom="ellipse") +
                                               sp("b", 0, 0, 100, 100, sppr=grad, geom="ellipse")])
    st = styles_of(content)
    a, b = (st[s.get(q("draw:style-name"))]["graphic-properties"] for s in content.iter(q("draw:custom-shape")))
    assert a["fill"] == "solid" and a["fill-color"] == "#00ff00" and a["opacity"] == "40%"
    assert b["fill"] == "gradient"
    gr = styles.find(".//" + q("draw:gradient"))
    assert gr.get(q("draw:name")) == b["fill-gradient-name"]
    # DrawingML 0 degrees runs left to right: ODF's angle counts from top to bottom, counter-clockwise
    assert gr.get(q("draw:angle")) == "90deg" and gr.get(q("draw:start-color")) == "#000000"


def test_a_shadow_goes_under_a_filled_shape(tmp_path):
    eff = ('<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst><a:outerShdw dist="38100" dir="0">'
           '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst>')
    _r, _z, content, _s = write(tmp_path, [sp("s", 0, 0, 100, 100, sppr=eff, geom="ellipse")])
    g = styles_of(content)[content.find(".//" + q("draw:custom-shape")).get(q("draw:style-name"))]["graphic-properties"]
    assert g["shadow"] == "visible" and g["shadow-offset-x"] == "3pt" and g["shadow-offset-y"] == "0pt"


def test_autofit_text_is_written_at_the_size_powerpoint_draws(tmp_path):
    body = para("Shrunk", 'sz="2200"', '<a:pPr><a:lnSpc><a:spcPct val="100000"/></a:lnSpc></a:pPr>')
    _r, _z, content, _s = write(tmp_path, [sp("t", 10, 10, 300, 60, body, bodypr='<a:normAutofit fontScale="92500" '
                                              'lnSpcReduction="10000"/>').replace('<a:bodyPr <a:normAutofit',
                                                                                     '<a:bodyPr><a:normAutofit')
                                           .replace('lnSpcReduction="10000"/>/>', 'lnSpcReduction="10000"/></a:bodyPr>')])
    st = styles_of(content)
    span = content.find(".//" + q("text:span"))
    assert st[span.get(q("text:style-name"))]["text-properties"]["font-size"] == "20pt"  # 22 at 92.5 %: 20
    p = content.find(".//" + q("text:p"))
    pp = st[p.get(q("text:style-name"))]["paragraph-properties"]
    assert pp["line-height"] == "90%" and pp["font-independent-line-spacing"] == "true"
    frame_style = st[content.find(".//" + q("draw:frame")).get(q("draw:style-name"))]["graphic-properties"]
    assert frame_style["shrink-to-fit"] == "false" and frame_style["auto-grow-height"] == "false"


def test_run_properties_and_paragraph_spacing(tmp_path):
    body = (para("First", 'sz="2000" b="1" i="1"', '<a:pPr algn="ctr"><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr>')
            + para("Second", 'sz="2000" u="sng"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:rPr',
                   '<a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr>'))
    _r, _z, content, _s = write(tmp_path, [sp("t", 10, 10, 300, 100, body)])
    st = styles_of(content)
    ps = content.findall(".//" + q("text:p"))
    first, second = (st[p.get(q("text:style-name"))]["paragraph-properties"] for p in ps)
    assert first["margin-top"] == "0pt" and second["margin-top"] == "12pt"  # a box's first paragraph has no space before
    assert first["text-align"] == "center"
    t1 = st[ps[0].find(q("text:span")).get(q("text:style-name"))]["text-properties"]
    assert t1["font-weight"] == "bold" and t1["font-style"] == "italic" and t1["font-name"] == "Arial"
    t2 = st[ps[1].find(q("text:span")).get(q("text:style-name"))]["text-properties"]
    assert t2["color"] == "#ff0000" and t2["text-underline-style"] == "solid"


def test_bullets_and_numbers_are_lists_nested_by_level(tmp_path):
    body = (para("One", ppr='<a:pPr marL="342900" indent="-342900"><a:buFont typeface="Wingdings"/><a:buChar char="&#167;"/></a:pPr>')
            + para("Sub", ppr='<a:pPr lvl="1"/>')
            + para("Plain", ppr='<a:pPr><a:buNone/></a:pPr>')
            + para("Num", ppr='<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicParenR" startAt="3"/></a:pPr>'))
    _r, _z, content, _s = write(tmp_path, [sp("b", 10, 10, 400, 300, body, ph='<p:ph type="body" idx="1"/>')])
    tb = content.find(".//" + q("draw:text-box"))
    kinds = [c.tag.split("}")[1] for c in tb]
    assert kinds == ["list", "p", "list"], kinds
    first = tb[0]
    items = first.findall(q("text:list-item"))
    assert texts(items[0]) == ["One"] and items[1].find(q("text:list")) is not None  # "Sub" one level in
    style = {s.get(q("style:name")): s for s in content.iter(q("text:list-style"))}
    lv1 = style[first.get(q("text:style-name"))].find(q("text:list-level-style-bullet"))
    assert lv1.get(q("text:bullet-char")) == "§"
    assert lv1.find(q("style:text-properties")).get(q("style:font-name")) == "Wingdings"
    assert lv1.find(q("style:list-level-properties")).get(q("text:min-label-width")) == "27pt"
    lv2 = style[first.get(q("text:style-name"))].findall(q("text:list-level-style-bullet"))[1]
    assert lv2.get(q("text:level")) == "2" and lv2.get(q("text:bullet-char")) == "-"  # the master's level 2
    num = style[tb[2].get(q("text:style-name"))].find(q("text:list-level-style-number"))
    assert (num.get(q("style:num-format")), num.get(q("style:num-suffix")), num.get(q("text:start-value"))) == ("1", ")", "3")


def test_placeholders_are_frames_with_their_class(tmp_path):
    title = sp("t", 10, 10, 600, 80, para("A title"), ph='<p:ph type="title"/>')
    empty = sp("e", 10, 100, 600, 300, "", ph='<p:ph type="body" idx="1"/>').replace("<p:spPr>", "<p:spPr>")
    _r, _z, content, _s = write(tmp_path, [title + empty])
    frames = content.findall(".//" + q("draw:frame"))
    assert [f.get(q("presentation:class")) for f in frames] == ["title", "outline"]
    assert frames[1].get(q("presentation:placeholder")) == "true" and frames[0].get(q("presentation:placeholder")) is None
    assert texts(frames[0]) == ["A title"]


def test_pictures_are_images_with_their_crop(tmp_path):
    pic = ('<p:pic><p:nvPicPr><p:cNvPr id="4" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>'
           '<a:blip r:embed="rId5"/><a:srcRect l="25000" r="25000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
           '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>'
           '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    report, z, content, _s = write(tmp_path, [pic], parts={"ppt/media/image1.png": PNG},
                                   slide_rels=[f'<Relationship Id="rId5" Type="{OD}/image" Target="../media/image1.png"/>'])
    img = content.find(".//" + q("draw:image"))
    href = img.get(q("xlink:href"))
    assert z.read(href) == PNG and report["pictures"] == 1
    man = ET.fromstring(z.read("META-INF/manifest.xml"))
    kinds = {e.get(q("manifest:full-path")): e.get(q("manifest:media-type")) for e in man.iter(q("manifest:file-entry"))}
    assert kinds.get(href) == "image/png"  # every picture listed in the manifest with its type
    g = styles_of(content)[content.find(".//" + q("draw:frame")).get(q("draw:style-name"))]["graphic-properties"]
    assert g["clip"] == "rect(0pt, 0.75pt, 0pt, 0.75pt)"  # a 4 x 2 pixel picture at 96 dpi is 3 x 1.5 pt


def test_tables_keep_columns_spans_fills_and_borders(tmp_path):
    cell = ('<a:tc{a}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{t}</a:t></a:r></a:p>'
            '</a:txBody><a:tcPr><a:lnB w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:lnB>'
            '<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></a:tcPr></a:tc>')
    tbl = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="t"/><p:cNvGraphicFramePr/><p:nvPr/>'
           '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="508000"/></p:xfrm><a:graphic>'
           '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>'
           '<a:gridCol w="1270000"/><a:gridCol w="1270000"/></a:tblGrid>'
           f'<a:tr h="254000">{cell.format(a=" gridSpan=" + chr(34) + "2" + chr(34), t="Wide")}<a:tc hMerge="1"><a:txBody>'
           '<a:bodyPr/><a:p/></a:txBody></a:tc></a:tr>'
           f'<a:tr h="254000">{cell.format(a="", t="A")}{cell.format(a="", t="B")}</a:tr></a:tbl></a:graphicData></a:graphic>'
           '</p:graphicFrame>')
    _r, _z, content, _s = write(tmp_path, [tbl])
    table = content.find(".//" + q("table:table"))
    st = styles_of(content)
    cols = [st[c.get(q("table:style-name"))]["table-column-properties"]["column-width"] for c in table.iter(q("table:table-column"))]
    assert cols == ["100pt", "100pt"]
    rows = table.findall(q("table:table-row"))
    assert rows[0][0].get(q("table:number-columns-spanned")) == "2" and rows[0][1].tag == q("table:covered-table-cell")
    ce = st[rows[1][0].get(q("table:style-name"))]
    assert ce["graphic-properties"]["fill-color"] == "#ffff00"
    assert ce["paragraph-properties"]["border-bottom"] == "1pt solid #0000ff"
    assert texts(table) == ["Wide", "A", "B"]


CHART = ('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
         'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart>'
         '<c:barDir val="col"/><c:grouping val="stacked"/><c:ser><c:idx val="0"/><c:tx><c:strRef><c:strCache><c:pt idx="0">'
         '<c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:strCache><c:ptCount val="2"/>'
         '<c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat>'
         '<c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>7</c:v>'
         '</c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>')


def test_charts_become_chart_objects_with_their_own_table(tmp_path):
    frame = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="c"/><p:cNvGraphicFramePr/><p:nvPr/>'
             '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="2540000"/></p:xfrm><a:graphic>'
             '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart '
             'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId7"/></a:graphicData></a:graphic>'
             '</p:graphicFrame>')
    report, z, content, _s = write(tmp_path, [frame], parts={"ppt/charts/chart1.xml": CHART},
                                   slide_rels=[f'<Relationship Id="rId7" Type="{OD}/chart" Target="../charts/chart1.xml"/>'])
    obj = content.find(".//" + q("draw:object"))
    folder = obj.get(q("xlink:href")).removeprefix("./")
    chart = ET.fromstring(z.read(folder + "/content.xml"))
    ch = chart.find(".//" + q("chart:chart"))
    assert ch.get(q("chart:class")) == "chart:bar" and report["charts"] == 1
    assert [c.get(q("office:value")) for c in ch.iter(q("table:table-cell")) if c.get(q("office:value"))] == ["3.0", "7.0"]
    assert "Sales" in texts(ch) and "North" in texts(ch)
    stacked = [p for p in chart.iter(q("style:chart-properties")) if p.get(q("chart:stacked"))]
    assert stacked and stacked[0].get(q("chart:stacked")) == "true"
    man = ET.fromstring(z.read("META-INF/manifest.xml"))
    kinds = {e.get(q("manifest:full-path")): e.get(q("manifest:media-type")) for e in man.iter(q("manifest:file-entry"))}
    assert kinds[folder + "/"] == "application/vnd.oasis.opendocument.chart"


NOTES = ('<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
         'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr>'
         '<p:cNvPr id="2" name="n"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
         '<p:txBody><a:bodyPr/><a:p><a:r><a:t>Say this aloud</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>'
         '</p:notes>')


def test_speaker_notes_are_kept(tmp_path):
    _r, _z, content, _s = write(tmp_path, [""], parts={"ppt/notesSlides/notesSlide1.xml": NOTES},
                                slide_rels=[(f'<Relationship Id="rId9" Type="{OD}/notesSlide" '
                                            'Target="../notesSlides/notesSlide1.xml"/>')])
    notes = content.find(".//" + q("presentation:notes"))
    assert notes is not None and texts(notes) == ["Say this aloud"]


def test_spaces_and_tabs_survive_odfs_white_space_rules(tmp_path):
    _r, _z, content, _s = write(tmp_path, [sp("t", 10, 10, 300, 60, para("a  b\tc"))])
    span = content.find(".//" + q("text:span"))
    kinds = [c.tag.split("}")[1] for c in span]
    assert span.text == "a " and kinds == ["s", "tab"], (span.text, kinds)


def test_a_slide_number_field_stays_a_field(tmp_path):
    fld = ('<a:p><a:fld id="{1}" type="slidenum"><a:rPr lang="en-US"/><a:t>&lt;#&gt;</a:t></a:fld></a:p>')
    _r, _z, content, _s = write(tmp_path, ["", sp("n", 10, 10, 100, 30, fld)])
    num = pages(content)[1].find(".//" + q("text:page-number"))
    assert num is not None and num.text == "2"


def test_the_written_deck_reads_back_with_its_slides_text_and_pictures(tmp_path):
    pic = ('<p:pic><p:nvPicPr><p:cNvPr id="4" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>'
           '<a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/>'
           '<a:ext cx="127000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    src = deck(tmp_path / "in.pptx", [sp("t", 10, 10, 300, 60, para("Crème brûlée")) + pic, sp("u", 10, 10, 300, 60,
                                                                                                para("Second"))],
               parts={"ppt/media/image1.png": PNG},
               slide_rels=[f'<Relationship Id="rId5" Type="{OD}/image" Target="../media/image1.png"/>', ""])
    out = tmp_path / "out.odp"
    officeport.write_slides(src, out)
    from officeport import odp
    d = odp.OdpDeck(out)
    assert len(d.slides) == 2
    words = ["".join(t.text or "" for t in d.xml(part).iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t"))
             for part in d.slides]
    assert words == ["Crème brûlée", "Second"]
    assert sum(1 for part in d.slides for _ in d.xml(part).iter("{http://schemas.openxmlformats.org/presentationml/2006/main}pic")) == 1
    pdf = tmp_path / "back.pdf"
    assert officeport.convert(out, pdf)["pages"] == 2


@pytest.mark.parametrize("cut", [0, 200, 2000])
def test_a_damaged_deck_gives_officeports_error(tmp_path, cut):
    src = deck(tmp_path / "in.pptx", [sp("t", 10, 10, 300, 60, para("x"))])
    data = src.read_bytes()
    src.write_bytes(data[:cut] if cut else b"not a zip at all")
    with pytest.raises(officeport.OfficeportError):
        officeport.write_slides(src, tmp_path / "out.odp")


def test_the_odp_reader_s_deck_writes_too(tmp_path):
    src = deck(tmp_path / "in.pptx", [sp("t", 10, 10, 300, 60, para("Round"))])
    first, second = tmp_path / "a.odp", tmp_path / "b.odp"
    officeport.write_slides(src, first)
    report = officeport.write_slides(first, second)
    assert report["slides"] == 1
    content = ET.fromstring(zipfile.ZipFile(io.BytesIO(second.read_bytes())).read("content.xml"))
    assert "Round" in "".join(texts(content))


def test_body_properties_insets_anchor_wrap_vertical_text_and_right_to_left(tmp_path):
    body = para("Turned", ppr='<a:pPr rtl="1"/>')
    shape = sp("t", 10, 10, 300, 100, body, bodypr='lIns="0" tIns="25400" anchor="ctr" anchorCtr="1" wrap="none" '
               'vert="vert270" numCol="2" spcCol="127000"', geom="ellipse")
    _r, _z, content, _s = write(tmp_path, [shape])
    st = styles_of(content)
    g = st[content.find(".//" + q("draw:custom-shape")).get(q("draw:style-name"))]["graphic-properties"]
    assert (g["padding-left"], g["padding-top"], g["padding-right"]) == ("0pt", "2pt", "7.2pt")
    assert g["textarea-vertical-align"] == "middle" and g["textarea-horizontal-align"] == "center"
    assert g["wrap-option"] == "no-wrap" and g["writing-mode"] == "tb-lr"
    assert g["column-count"] == "2" and g["column-gap"] == "10pt"
    pp = st[content.find(".//" + q("text:p")).get(q("text:style-name"))]["paragraph-properties"]
    assert pp["writing-mode"] == "rl-tb"


def test_tab_stops_are_kept(tmp_path):
    body = para("a\tb", ppr='<a:pPr defTabSz="457200"><a:tabLst><a:tab pos="914400" algn="r"/></a:tabLst></a:pPr>')
    _r, _z, content, _s = write(tmp_path, [sp("t", 10, 10, 300, 100, body)])
    style = next(s for s in content.iter(q("style:style")) if s.get(q("style:name")) ==
                 content.find(".//" + q("text:p")).get(q("text:style-name")))
    pp = style.find(q("style:paragraph-properties"))
    assert pp.get(q("style:tab-stop-distance")) == "36pt"
    stop = pp.find(q("style:tab-stops") + "/" + q("style:tab-stop"))
    assert stop.get(q("style:position")) == "72pt" and stop.get(q("style:type")) == "right"


def test_a_written_chart_reads_back_as_a_chart(tmp_path):
    frame = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="c"/><p:cNvGraphicFramePr/><p:nvPr/>'
             '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="2540000"/></p:xfrm><a:graphic>'
             '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart '
             'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId7"/></a:graphicData></a:graphic>'
             '</p:graphicFrame>')
    src = deck(tmp_path / "in.pptx", [frame], parts={"ppt/charts/chart1.xml": CHART},
               slide_rels=[f'<Relationship Id="rId7" Type="{OD}/chart" Target="../charts/chart1.xml"/>'])
    out = tmp_path / "out.odp"
    officeport.write_slides(src, out)
    from officeport import odp
    d = odp.OdpDeck(out)
    (ch, _points), = d.charts.values()  # an object with no replacement picture is read from its own content
    assert ch.grouping == "stacked" and ch.series[0].vals == [3.0, 7.0] and ch.series[0].cats == ["North", "South"]


@pytest.mark.parametrize(("effect", "props"), [
    ("<a:grayscl/>", {"color-mode": "greyscale"}),
    ('<a:biLevel thresh="50000"/>', {"color-mode": "mono"}),
    ('<a:lum bright="70000" contrast="-70000"/>', {"color-mode": "watermark"}),
    ('<a:lum bright="20000" contrast="-10000"/>', {"luminance": "20%", "contrast": "-10%"}),
])
def test_a_pictures_colour_effect_is_its_odf_colour_mode(tmp_path, effect, props):
    pic = ('<p:pic><p:nvPicPr><p:cNvPr id="4" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>'
           f'<a:blip r:embed="rId5">{effect}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
           '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>'
           '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    _r, _z, content, _s = write(tmp_path, [pic], parts={"ppt/media/image1.png": PNG},
                                slide_rels=[f'<Relationship Id="rId5" Type="{OD}/image" Target="../media/image1.png"/>'])
    g = styles_of(content)[content.find(".//" + q("draw:frame")).get(q("draw:style-name"))]["graphic-properties"]
    assert {k: g.get(k) for k in props} == props
    # and back: officeport reads the .odp it wrote with the same effect on the picture
    pages, _ = officeport.odp.layout(tmp_path / "out.odp")
    part = next(op for op in pages[0]["ops"] if op[0] == "I")[5]
    assert isinstance(part, tuple) and part[1]


def test_a_duotone_picture_is_reported_as_lost(tmp_path):
    pic = ('<p:pic><p:nvPicPr><p:cNvPr id="4" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>'
           '<a:blip r:embed="rId5"><a:duotone><a:srgbClr val="000000"/><a:srgbClr val="00FF00"/></a:duotone></a:blip>'
           '<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/>'
           '<a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    report, *_ = write(tmp_path, [pic], parts={"ppt/media/image1.png": PNG},
                       slide_rels=[f'<Relationship Id="rId5" Type="{OD}/image" Target="../media/image1.png"/>'])
    assert any("duotone" in k for k in report["not_written"])


def test_spaces_an_odf_reader_would_drop_are_written_as_elements():
    """A plain space at the start of a paragraph, or right after a tab or a line break, is dropped (ODF 1.3 Part 3,
    6.1.2), so all of them are text:s there; between words the first one stays plain."""
    def spaces(text):
        el = odpwrite.E("text:p")
        odpwrite._add_text(el, text)
        out = [("plain", el.text or "")]
        for child in el:
            count = next((v for k, v in child.attrib.items() if k.endswith("c")), "1")
            out.append((child.tag.rsplit("}", 1)[-1], count, child.tail or ""))
        return out

    assert spaces("   a") == [("plain", ""), ("s", "3", "a")]
    assert spaces(" a") == [("plain", ""), ("s", "1", "a")]
    assert spaces("a   b") == [("plain", "a "), ("s", "2", "b")]
    assert spaces("a b") == [("plain", "a b")]
    assert spaces("\t b") == [("plain", ""), ("tab", "1", ""), ("s", "1", "b")]
    assert spaces("a\n  b") == [("plain", "a"), ("line-break", "1", ""), ("s", "2", "b")]


def tab_stops(content) -> list:
    """Each paragraph's tab stops in points."""
    by_name = {el.get(q("style:name")): el for el in content.iter(q("style:style"))}
    return [[t.get(q("style:position")) for t in by_name[p.get(q("text:style-name"))].iter(q("style:tab-stop"))]
            for p in content.iter(q("text:p"))]


def test_tabs_stand_where_powerpoint_has_them(tmp_path):
    """LibreOffice reads the tab distance from the settings only and counts stops from the text's indent."""
    body = (para("a\tb") + para("a\tb", "", '<a:pPr marL="381000" indent="0"/>')
            + para("a\tb", "", '<a:pPr defTabSz="457200"/>') + para("no tab", "", '<a:pPr defTabSz="457200"/>')
            + para("a\tb\tc", "", '<a:pPr marL="381000" indent="0"><a:tabLst><a:tab pos="1270000" algn="r"/></a:tabLst></a:pPr>'))
    _r, z, content, _s = write(tmp_path, [sp("t", 10, 10, 400, 200, body)])
    settings = ET.fromstring(z.read("settings.xml"))
    assert b'xmlns:ooo="http://openoffice.org/2004/office"' in z.read("settings.xml")
    assert [(i.get(q("config:name")), i.text) for i in settings.iter(q("config:config-item"))] == [("DefaultTabStop", "2540")]
    assert 'full-path="settings.xml"' in z.read("META-INF/manifest.xml").decode()
    plain, indented, half, none, own = tab_stops(content)
    assert plain == [] and none == []  # the settings' inch does
    assert indented[:3] == ["42pt", "114pt", "186pt"]  # 72, 144 and 216 from the box's edge, 30 of it indent
    assert half[:3] == ["36pt", "72pt", "108pt"]
    assert own[:3] == ["70pt", "114pt", "186pt"]


def test_a_decks_tabs_come_back_as_they_were(tmp_path):
    from pypdfium2 import PdfDocument

    body = (para("a\tX") + para("a\tX", "", '<a:pPr marL="381000" indent="0"/>')
            + para("a\tX\tX", "", '<a:pPr marL="254000" indent="0"><a:tabLst><a:tab pos="1270000" algn="l"/></a:tabLst></a:pPr>'))
    write(tmp_path, [sp("t", 10, 10, 400, 200, body)])
    places = []
    for name in ("in.pptx", "out.odp"):
        officeport.convert(tmp_path / name, tmp_path / (name + ".pdf"))
        text = PdfDocument(tmp_path / (name + ".pdf"))[0].get_textpage()
        places.append([round(text.get_charbox(i, loose=True)[0]) for i, c in enumerate(text.get_text_range()) if c == "X"])
    assert places[0] == places[1] == [89, 89, 117, 161]
