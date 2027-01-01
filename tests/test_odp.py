"""The OpenDocument presentation reader (officeport.odp): each rule on a small .odp built in code."""

from __future__ import annotations

import io
import zipfile

import pytest
import typeport

import officeport
from officeport import odp
from officeport.errors import OfficeportError

NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
      'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
      'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
      'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
      'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
      'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
      'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
      'xmlns:xlink="http://www.w3.org/1999/xlink" '
      'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" '
      'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" '
      'xmlns:drawooo="http://openoffice.org/2010/draw"')
DEFAULT = ('<style:default-style style:family="graphic"><style:graphic-properties draw:fill="none" draw:stroke="none"/>'
           '<style:text-properties style:font-name="Arial" fo:font-size="20pt"/></style:default-style>')


@pytest.fixture(autouse=True)
def arial():
    if typeport.find_font("Arial") is None:
        pytest.skip("Arial is not installed")


def write_odp(path, pages: str, auto: str = "", styles: str = "", master: str = "", master_auto: str = "",
              decls: str = "", size=("25.4cm", "19.05cm"), pictures: dict | None = None, master_style: str = ""):
    """An .odp with one master page ("M") holding `master`, the slides `pages` (draw:page elements)."""
    styles_xml = (f'<office:document-styles {NS}><office:font-face-decls><style:font-face style:name="Arial" '
                  'svg:font-family="Arial"/></office:font-face-decls>'
                  f'<office:styles>{DEFAULT}{styles}</office:styles><office:automatic-styles>'
                  f'<style:page-layout style:name="PM1"><style:page-layout-properties fo:page-width="{size[0]}" '
                  f'fo:page-height="{size[1]}"/></style:page-layout>{master_auto}</office:automatic-styles>'
                  f'<office:master-styles><style:master-page style:name="M" style:page-layout-name="PM1" '
                  f'{master_style}>{master}</style:master-page></office:master-styles></office:document-styles>')
    content = (f'<office:document-content {NS}><office:automatic-styles>{auto}</office:automatic-styles>'
               f'<office:body><office:presentation>{decls}{pages}</office:presentation></office:body>'
               '</office:document-content>')
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.presentation")
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles_xml)
        for name, data in (pictures or {}).items():
            z.writestr(name, data)
    return path


def page(body: str, style: str = "", master: str = "M", extra: str = "") -> str:
    st = f' draw:style-name="{style}"' if style else ""
    return f'<draw:page draw:name="s"{st} draw:master-page-name="{master}"{extra}>{body}</draw:page>'


def box(text: str, x="1in", y="1in", w="4in", h="1in", style: str = "", extra: str = "") -> str:
    st = f' draw:style-name="{style}"' if style else ""
    return (f'<draw:frame{st} svg:x="{x}" svg:y="{y}" svg:width="{w}" svg:height="{h}"{extra}><draw:text-box>{text}'
            '</draw:text-box></draw:frame>')


def gstyle(name: str, graphic: str = "", text: str = "", para: str = "", parent: str = "", family="graphic") -> str:
    par = f' style:parent-style-name="{parent}"' if parent else ""
    out = f'<style:style style:name="{name}" style:family="{family}"{par}>'
    if graphic:
        out += f'<style:graphic-properties {graphic}/>'
    if para:
        out += f'<style:paragraph-properties {para}/>'
    if text:
        out += f'<style:text-properties {text}/>'
    return out + "</style:style>"


def pages_of(tmp_path, *args, **kw):
    pages, painter = odp.layout(write_odp(tmp_path / "d.odp", *args, **kw))
    return pages, painter


def texts(pg: dict) -> list[tuple]:
    """(x, baseline, text, size, colour) of each text operation on a page."""
    return [(op[1], op[2], "".join(op[6]), op[4], op[7]) for op in pg["ops"] if op[0] == "T"]


def words(pg: dict) -> str:
    return " ".join(t[2] for t in texts(pg))


def paths(pg: dict, fill: str) -> list:
    return [op for op in pg["ops"] if op[0] == "PATH" and op[2] == fill]


def extent(op) -> tuple:
    xs = [s[-2] for s in op[1] if s[0] != "z"]
    ys = [s[-1] for s in op[1] if s[0] != "z"]
    return (min(xs), min(ys), max(xs), max(ys))


# --- slides, masters, backgrounds ---------------------------------------------------------------------------------

def test_the_page_layout_sets_the_slide_size_and_hidden_slides_are_left_out(tmp_path):
    auto = '<style:style style:name="dp9" style:family="drawing-page"><style:drawing-page-properties presentation:visibility="hidden"/></style:style>'
    pages, _ = pages_of(tmp_path, page(box("<text:p>One</text:p>")) + page(box("<text:p>Gone</text:p>"), "dp9")
                        + page(box("<text:p>Three</text:p>")), auto=auto, size=("8in", "5in"))
    assert [(p["width"], p["height"]) for p in pages] == [(576, 360), (576, 360)]
    assert [words(p) for p in pages] == ["One", "Three"]


def test_master_shapes_are_drawn_but_its_placeholders_and_empty_slide_placeholders_are_not(tmp_path):
    master = (box("<text:p>Logo</text:p>") + box("<text:p>Prompt</text:p>", extra=' presentation:class="title"'))
    slide = (box("<text:p>Body</text:p>", y="3in")
             + box("<text:p>Click</text:p>", y="4in", extra=' presentation:class="outline" presentation:placeholder="true"'))
    pages, _ = pages_of(tmp_path, page(slide), master=master)
    assert words(pages[0]) == "Logo Body"
    auto = ('<style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties '
            'presentation:background-objects-visible="false"/></style:style>')
    pages, _ = pages_of(tmp_path, page(slide, "dp1"), master=master, auto=auto)
    assert words(pages[0]) == "Body"


def test_the_slide_background_or_else_the_masters_fills_the_page(tmp_path):
    auto = ('<style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" '
            'draw:fill-color="#112233"/></style:style>')
    master_auto = ('<style:style style:name="Mdp" style:family="drawing-page"><style:drawing-page-properties '
                   'draw:fill="solid" draw:fill-color="#445566"/></style:style>')
    pages, _ = pages_of(tmp_path, page("", "dp1") + page(""), auto=auto, master_auto=master_auto,
                        master_style='draw:style-name="Mdp"')
    assert paths(pages[0], "112233") and not paths(pages[0], "445566")
    assert paths(pages[1], "445566")


def test_the_masters_footer_and_slide_number_show_as_the_slide_asks(tmp_path):
    auto = ('<style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties '
            'presentation:display-footer="true" presentation:display-page-number="true"/></style:style>')
    master = (box("<text:p><presentation:footer/></text:p>", extra=' presentation:class="footer"')
              + box("<text:p>No. <text:page-number>&lt;n&gt;</text:page-number></text:p>", y="2in",
                    extra=' presentation:class="page-number"')
              + box("<text:p>p<text:page-number>&lt;n&gt;</text:page-number></text:p>", y="3in"))
    decls = '<presentation:footer-decl presentation:name="ftr1">Crisp footer</presentation:footer-decl>'
    pages, _ = pages_of(tmp_path, page("", "dp1", extra=' presentation:use-footer-name="ftr1"') + page("") + page("", "dp1"),
                        auto=auto, master=master, decls=decls)
    assert words(pages[0]) == "Crisp footer No. 1 p1"
    assert words(pages[1]) == "p2"  # footers off; the master's own numbered shape still shows this slide's number
    assert words(pages[2]) == "No. 3 p3"  # footer shown but no footer text declared for this slide


# --- placing and drawing shapes ------------------------------------------------------------------------------------

def test_a_transform_turns_the_shape_about_its_centre(tmp_path):
    auto = gstyle("gr1", 'draw:fill="solid" draw:fill-color="#FF0000"')
    # 100 x 50 pt, turned 90 degrees anticlockwise about its top left, then moved to (100, 200)
    shape = ('<draw:custom-shape draw:style-name="gr1" svg:width="100pt" svg:height="50pt" '
             'draw:transform="rotate (1.5707963267949) translate (100pt 200pt)"><draw:enhanced-geometry '
             'draw:type="ooxml-rect"/></draw:custom-shape>')
    pages, _ = pages_of(tmp_path, page(shape), auto=auto)
    turn = next(op for op in pages[0]["ops"] if op[0] == "X+")
    assert turn[1:5] == pytest.approx((0, -1, 1, 0), abs=1e-6)  # 270 degrees clockwise
    red = paths(pages[0], "FF0000")[0]
    # unturned box centred where the turned one is: corners (100, 200), (150, 200), (100, 100) -> centre (125, 150)
    x0, y0, x1, y1 = extent(red)
    assert ((x0 + x1) / 2, (y0 + y1) / 2) == pytest.approx((125, 150), abs=0.01)


def test_styles_take_their_parents_and_the_default_style(tmp_path):
    styles = gstyle("base", 'draw:fill="solid" draw:fill-color="#00FF00"', 'fo:color="#0000FF"')
    auto = gstyle("gr1", "", 'fo:font-weight="bold"', parent="base")
    pages, _ = pages_of(tmp_path, page(box("<text:p>Hi</text:p>", style="gr1")), auto=auto, styles=styles)
    (_x, _y, text, size, col), = texts(pages[0])
    assert (text, size, col) == ("Hi", 20, "0000FF")  # size from the default style, colour from the parent
    assert paths(pages[0], "00FF00")


def test_preset_shapes_take_their_modifiers(tmp_path):
    auto = gstyle("gr1", 'draw:fill="solid" draw:fill-color="#FF0000"')

    def corner(mod):
        shape = ('<draw:custom-shape draw:style-name="gr1" svg:x="0pt" svg:y="0pt" svg:width="100pt" svg:height="100pt">'
                 f'<draw:enhanced-geometry draw:type="ooxml-roundRect" draw:modifiers="{mod}"/></draw:custom-shape>')
        pages, _ = pages_of(tmp_path, page(shape), auto=auto)
        red = paths(pages[0], "FF0000")[0]
        return red[1][0][1:3]  # where the outline starts: the foot of the top left arc (the standard's path)

    assert corner(10000) == pytest.approx((0, 10), abs=0.01)
    assert corner(40000) == pytest.approx((0, 40), abs=0.01)


def test_an_enhanced_path_is_worked_out_from_its_equations_in_its_own_space(tmp_path):
    auto = gstyle("gr1", 'draw:fill="solid" draw:fill-color="#FF0000"')
    shape = ('<draw:custom-shape draw:style-name="gr1" svg:x="10pt" svg:y="20pt" svg:width="200pt" svg:height="100pt">'
             '<draw:enhanced-geometry svg:viewBox="0 0 0 0" drawooo:sub-view-size="1000 500" draw:type="ooxml-non-primitive" '
             'draw:enhanced-path="M 0 0 L ?f0 0 ?f1 ?f2 Z N"><draw:equation draw:name="f0" draw:formula="logwidth/2"/>'
             '<draw:equation draw:name="f1" draw:formula="?f0 +250"/><draw:equation draw:name="f2" draw:formula="logheight"/>'
             '</draw:enhanced-geometry></draw:custom-shape>')
    pages, _ = pages_of(tmp_path, page(shape), auto=auto)
    red = paths(pages[0], "FF0000")[0]
    assert [s[1:3] for s in red[1] if s[0] in "ml"] == [pytest.approx((10, 20)), pytest.approx((110, 20)),
                                                        pytest.approx((160, 120))]


def test_a_formula_reads_functions_and_modifiers():
    f = odp.Formula({"width": 100.0}, {"a": "max(3, $0) * 2", "b": "?a - width/4 + sqrt(16)"}, [5.0])
    assert f.ref("?a") == 10 and f.ref("?b") == -11
    assert odp.Formula({}, {"x": "?x + 1"}, []).ref("?x") == 1.0  # a loop gives 0 for the looping part, not a hang


def test_gradients_opacity_dashes_and_arrowheads(tmp_path):
    styles = ('<draw:gradient draw:name="g1" draw:style="linear" draw:start-color="#FF0000" draw:end-color="#0000FF" '
              'draw:angle="90deg"/><draw:stroke-dash draw:name="d1" draw:dots1="1" draw:dots1-length="300%" '
              'draw:distance="300%"/><draw:marker draw:name="Arrow" svg:viewBox="0 0 20 30" svg:d="M10 0l10 30h-20z"/>')
    auto = (gstyle("gr1", 'draw:fill="gradient" draw:fill-gradient-name="g1"')
            + gstyle("gr2", 'draw:fill="solid" draw:fill-color="#00FF00" draw:opacity="40%"')
            + gstyle("gr3", 'draw:stroke="dash" draw:stroke-dash="d1" svg:stroke-width="2pt" svg:stroke-color="#123456" '
                     'draw:marker-end="Arrow" draw:marker-end-width="6pt"'))
    body = (box("", style="gr1") + box("", style="gr2", y="3in")
            + '<draw:line draw:style-name="gr3" svg:x1="0pt" svg:y1="300pt" svg:x2="200pt" svg:y2="300pt"/>')
    pages, _ = pages_of(tmp_path, page(body), auto=auto, styles=styles)
    ops = pages[0]["ops"]
    sh = next(op for op in ops if op[0] == "SH")
    assert [s[1] for s in sh[4]] == ["FF0000", "0000FF"]
    assert sh[3][0] < sh[3][2] and sh[3][1] == pytest.approx(sh[3][3])  # ODF 90 degrees: left to right
    assert paths(pages[0], "00FF00")[0][6] == pytest.approx(0.4)
    line = next(op for op in ops if op[0] == "PATH" and op[3] == "123456" and op[5])
    assert line[5] and len(line[5]) == 2  # dashed
    assert any(op[0] == "PATH" and op[2] == "123456" for op in ops)  # the arrowhead, filled in the line's colour


def test_a_transparency_gradient_draws_the_fill_at_its_clearest(tmp_path):
    styles = ('<draw:opacity draw:name="o1" draw:style="linear"><loext:opacity-stop svg:offset="0" svg:stop-opacity="0.5"/>'
              '<loext:opacity-stop svg:offset="1" svg:stop-opacity="0.25"/></draw:opacity>')
    auto = gstyle("gr1", 'draw:fill="solid" draw:fill-color="#00FF00" draw:opacity-name="o1"')
    pages, painter = pages_of(tmp_path, page(box("", style="gr1")), auto=auto, styles=styles)
    assert paths(pages[0], "00FF00")[0][6] == pytest.approx(0.25)
    assert painter.unsupported["transparency gradients (drawn at their clearest)"] == 1


def test_no_shadow_under_a_see_through_shape(tmp_path):
    shadow = 'draw:shadow="visible" draw:shadow-offset-x="3pt" draw:shadow-offset-y="3pt" draw:shadow-color="#000000"'
    auto = (gstyle("gr1", f'draw:fill="solid" draw:fill-color="#00FF00" {shadow}')
            + gstyle("gr2", f'draw:fill="solid" draw:fill-color="#00FF00" draw:opacity="30%" {shadow}'))
    for style, n in (("gr1", 1), ("gr2", 0)):
        pages, _ = pages_of(tmp_path, page(box("", style=style)), auto=auto)
        assert len(paths(pages[0], "000000")) == n


def test_a_bent_connector_follows_its_path(tmp_path):
    auto = gstyle("gr1", 'draw:stroke="solid" svg:stroke-color="#00AA00" svg:stroke-width="1pt"')
    # 1/100 mm on the page: (0, 0) -> (2540, 0) -> (2540, 2540) is 0 -> 72 pt across, then 72 pt down
    con = ('<draw:connector draw:style-name="gr1" svg:x1="0cm" svg:y1="0cm" svg:x2="2.54cm" svg:y2="2.54cm" '
           'svg:viewBox="0 0 2540 2540" svg:d="M0 0h2540v2540"/>')
    pages, _ = pages_of(tmp_path, page(con), auto=auto)
    line = next(op for op in pages[0]["ops"] if op[0] == "PATH" and op[3] == "00AA00")
    assert [tuple(round(v, 2) for v in s[1:3]) for s in line[1]] == [(0, 0), (72, 0), (72, 72)]


def test_a_group_draws_its_members(tmp_path):
    auto = gstyle("gr1", 'draw:fill="solid" draw:fill-color="#FF0000"')
    g = f'<draw:g>{box("", style="gr1")}<draw:g>{box("<text:p>In</text:p>", y="3in")}</draw:g></draw:g>'
    pages, _ = pages_of(tmp_path, page(g), auto=auto)
    assert paths(pages[0], "FF0000") and words(pages[0]) == "In"


# --- text ---------------------------------------------------------------------------------------------------------

def test_paragraph_and_span_styles_and_spaces(tmp_path):
    auto = (gstyle("P1", para='fo:text-align="end"', family="paragraph")
            + gstyle("T1", text='fo:font-size="200%" fo:color="#FF0000"', family="text"))
    text = '<text:p text:style-name="P1">  a   b<text:s text:c="2"/><text:span text:style-name="T1">c</text:span></text:p>'
    pages, _ = pages_of(tmp_path, page(box(text, x="0pt", w="300pt")), auto=auto)
    ts = texts(pages[0])
    assert "".join(t[2] for t in ts).strip() == "a b  c" or [t[2].strip() for t in ts] == ["a", "b", "c"]
    assert ts[-1][2].strip() == "c" and ts[-1][3:] == (40, "FF0000")
    right = max(t[0] for t in ts)
    assert right > 200  # aligned to the end of a 300 pt box


def test_a_list_takes_its_bullet_and_its_label_room(tmp_path):
    lists = ('<text:list-style style:name="L1"><text:list-level-style-bullet text:level="1" text:bullet-char="*">'
             '<style:list-level-properties text:min-label-width="36pt"/></text:list-level-style-bullet>'
             '<text:list-level-style-number text:level="2" style:num-format="1" style:num-suffix=".">'
             '<style:list-level-properties text:space-before="36pt" text:min-label-width="18pt"/>'
             '</text:list-level-style-number></text:list-style>')
    text = ('<text:list text:style-name="L1"><text:list-item><text:p>Top</text:p><text:list><text:list-item><text:p>A'
            '</text:p></text:list-item><text:list-item><text:p>B</text:p></text:list-item></text:list></text:list-item>'
            '</text:list>')
    pages, _ = pages_of(tmp_path, page(box(text, x="0pt", y="0pt", w="400pt", h="200pt")), auto=lists)
    ts = texts(pages[0])
    assert [t[2] for t in ts if t[2] in ("*", "1.", "2.")] == ["*", "1.", "2."]
    top = next(t for t in ts if t[2] == "Top")
    star = next(t for t in ts if t[2] == "*")
    a = next(t for t in ts if t[2] == "A")
    one = next(t for t in ts if t[2] == "1.")
    assert top[0] - star[0] == pytest.approx(36, abs=0.01)  # the label hangs in its room
    assert a[0] - star[0] == pytest.approx(54, abs=0.01) and one[0] - star[0] == pytest.approx(36, abs=0.01)


def test_deeper_outline_levels_take_the_masters_outline_style(tmp_path):
    styles = (gstyle("M-outline1", text='fo:font-size="32pt"', family="presentation")
              + gstyle("M-outline2", text='fo:font-size="20pt"', parent="M-outline1", family="presentation"))
    auto = gstyle("pr1", 'draw:fill="none"', parent="M-outline1", family="presentation")
    lists = ('<text:list-style style:name="L1"><text:list-level-style-bullet text:level="1" text:bullet-char="-"/>'
             '<text:list-level-style-bullet text:level="2" text:bullet-char="-"/></text:list-style>')
    text = ('<text:list text:style-name="L1"><text:list-item><text:p>One</text:p><text:list><text:list-item><text:p>Two'
            '</text:p></text:list-item></text:list></text:list-item></text:list>')
    frame = (f'<draw:frame presentation:style-name="pr1" presentation:class="outline" svg:x="0pt" svg:y="0pt" '
             f'svg:width="500pt" svg:height="300pt"><draw:text-box>{text}</draw:text-box></draw:frame>')
    pages, _ = pages_of(tmp_path, page(frame), auto=auto + lists, styles=styles)
    sizes = {t[2]: t[3] for t in texts(pages[0])}
    assert sizes["One"] == 32 and sizes["Two"] == 20


def test_text_that_overflows_a_shrinking_box_is_made_smaller(tmp_path):
    shrink = gstyle("gr1", 'style:shrink-to-fit="true" fo:padding-top="0pt" fo:padding-bottom="0pt"')
    plain = gstyle("gr2", 'fo:padding-top="0pt" fo:padding-bottom="0pt"')
    text = "".join(f"<text:p>Line {k}</text:p>" for k in range(8))
    sizes = {}
    for style in ("gr1", "gr2"):
        pages, _ = pages_of(tmp_path, page(box(text, style=style, h="100pt")), auto=shrink + plain)
        ts = texts(pages[0])
        sizes[style] = (ts[0][3], max(t[1] for t in ts) - min(t[1] for t in ts))
    assert sizes["gr2"][0] == 20 and sizes["gr1"][0] < 20
    assert sizes["gr1"][1] < 100 < sizes["gr2"][1]
    # one of PowerPoint's own steps (sizes round to whole points, halves up)
    assert sizes["gr1"][0] in {int(20 * sc + 0.5) for sc, _r in odp.SHRINK_STEPS} - {20}


# --- pictures and tables -------------------------------------------------------------------------------------------

def png(w: int, h: int) -> bytes:
    Image = pytest.importorskip("PIL.Image")
    out = io.BytesIO()
    Image.new("RGB", (w, h), (0, 128, 255)).save(out, "PNG", dpi=(72, 72))
    return out.getvalue()


def test_a_picture_is_cropped_by_its_clip(tmp_path):
    # a 200 x 100 pixel picture at 72 dpi is 200 x 100 pt; a quarter of its width cut off on the left
    auto = gstyle("gr1", 'fo:clip="rect(0pt, 0pt, 0pt, 50pt)"')
    pic = ('<draw:frame draw:style-name="gr1" svg:x="100pt" svg:y="0pt" svg:width="150pt" svg:height="100pt">'
           '<draw:image xlink:href="Pictures/a.png"/></draw:frame>')
    pages, _ = pages_of(tmp_path, page(pic), auto=auto, pictures={"Pictures/a.png": png(200, 100)})
    image = next(op for op in pages[0]["ops"] if op[0] == "I")
    assert image[1] == pytest.approx(50, abs=0.05) and image[3] == pytest.approx(200, abs=0.05)


def test_an_svg_picture_is_drawn_in_vector_and_a_starview_one_by_its_bitmap(tmp_path):
    svg_data = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><rect width="10" height="10" fill="#00ff00"/></svg>'
    pic = ('<draw:frame svg:x="0pt" svg:y="0pt" svg:width="100pt" svg:height="100pt"><draw:image xlink:href="Pictures/a.svg"/>'
           '<draw:image xlink:href="Pictures/a.png"/></draw:frame>'
           '<draw:frame svg:x="0pt" svg:y="0pt" svg:width="100pt" svg:height="100pt"><draw:image xlink:href="Pictures/b.svm"/>'
           '<draw:image xlink:href="Pictures/a.png"/></draw:frame>')
    pages, _ = pages_of(tmp_path, page(pic), pictures={"Pictures/a.svg": svg_data, "Pictures/a.png": png(4, 4),
                                                         "Pictures/b.svm": b"VCLMTF"})
    ops = pages[0]["ops"]
    assert paths(pages[0], "00FF00")
    assert len([op for op in ops if op[0] == "I"]) == 1  # the metafile's bitmap; the SVG's not needed


def test_a_table_places_its_cells_with_their_fill_and_spans(tmp_path):
    auto = ('<style:style style:name="co1" style:family="table-column"><style:table-column-properties '
            'style:column-width="100pt"/></style:style><style:style style:name="ro1" style:family="table-row">'
            '<style:table-row-properties style:row-height="40pt"/></style:style>'
            + gstyle("ce1", 'draw:fill="solid" draw:fill-color="#FFCC00" fo:padding-left="0pt"', family="table-cell"))
    tbl = ('<draw:frame svg:x="0pt" svg:y="0pt" svg:width="200pt" svg:height="80pt"><table:table>'
           '<table:table-column table:style-name="co1" table:number-columns-repeated="2"/>'
           '<table:table-row table:style-name="ro1" table:default-cell-style-name="ce1"><table:table-cell '
           'table:number-columns-spanned="2"><text:p>Wide</text:p></table:table-cell><table:covered-table-cell/>'
           '</table:table-row><table:table-row table:style-name="ro1"><table:table-cell><text:p>L</text:p>'
           '</table:table-cell><table:table-cell><text:p>R</text:p></table:table-cell></table:table-row>'
           '</table:table></draw:frame>')
    pages, _ = pages_of(tmp_path, page(tbl), auto=auto)
    ts = {t[2]: t for t in texts(pages[0])}
    assert ts["Wide"][0] == pytest.approx(0, abs=0.01)
    assert ts["R"][0] - ts["L"][0] == pytest.approx(100, abs=0.01)
    assert ts["L"][1] - ts["Wide"][1] == pytest.approx(40, abs=0.5)
    fill = paths(pages[0], "FFCC00")[0]
    assert extent(fill)[2] - extent(fill)[0] == pytest.approx(200, abs=0.01)  # the spanned cell is both columns wide


CHART_NS = NS + ' xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0"'


def chart_object(kind: str = "chart:bar", props: str = "") -> bytes:
    rows = "".join(f'<table:table-row><table:table-cell office:value-type="string"><text:p>{c}</text:p></table:table-cell>'
                   f'<table:table-cell office:value-type="float" office:value="{a}"/><table:table-cell '
                   f'office:value-type="float" office:value="{b}"/></table:table-row>' for c, a, b in (("Qa", 1, 3), ("Qb", 2, 2)))
    return (f'<office:document-content {CHART_NS}><office:automatic-styles>'
            f'<style:style style:name="ch2" style:family="chart"><style:chart-properties {props}/></style:style>'
            '<style:style style:name="s1" style:family="chart"><style:graphic-properties draw:fill-color="#AA0000"/></style:style>'
            '<style:style style:name="s2" style:family="chart"><style:graphic-properties draw:fill-color="#00AA00"/></style:style>'
            f'</office:automatic-styles><office:body><office:chart><chart:chart chart:class="{kind}">'
            '<chart:plot-area chart:style-name="ch2"><chart:axis chart:dimension="x"><chart:categories '
            'table:cell-range-address="local-table.$A$2:.$A$3"/></chart:axis><chart:axis chart:dimension="y"/>'
            '<chart:series chart:style-name="s1" chart:values-cell-range-address="local-table.$B$2:.$B$3"/>'
            '<chart:series chart:style-name="s2" chart:values-cell-range-address="local-table.$C$2:.$C$3"/></chart:plot-area>'
            '<table:table table:name="local-table"><table:table-header-rows><table:table-row><table:table-cell/>'
            '<table:table-cell office:value-type="string"><text:p>One</text:p></table:table-cell><table:table-cell '
            'office:value-type="string"><text:p>Two</text:p></table:table-cell></table:table-row></table:table-header-rows>'
            f'<table:table-rows>{rows}</table:table-rows></table:table></chart:chart></office:chart></office:body>'
            '</office:document-content>').encode()


def test_a_chart_object_is_drawn_from_its_own_table(tmp_path):
    frame = ('<draw:frame svg:x="0pt" svg:y="0pt" svg:width="400pt" svg:height="300pt"><draw:object xlink:href="./Object 1"/>'
             '<draw:image xlink:href="./ObjectReplacements/Object 1"/></draw:frame>')

    def bars(kind="chart:bar", props=""):
        pages, painter = pages_of(tmp_path, page(frame), pictures={"Object 1/content.xml": chart_object(kind, props),
                                                                  "ObjectReplacements/Object 1": b"VCLMTF"})
        ops = pages[0]["ops"]
        return ([(op[1], op[2], op[1] + op[3], op[2] + op[4]) for op in ops if op[0] == "R" and op[5] in ("AA0000", "00AA00")],
                words(pages[0]), painter)

    clustered, text, _ = bars()
    assert len(clustered) == 4 and "Qa" in text and "Qb" in text
    stacked, _, _ = bars(props='chart:stacked="true"')
    # stacked: each category's two bars share their left and right edges, one on the other
    assert len({(round(b[0], 2), round(b[2], 2)) for b in stacked}) == 2
    assert len({(round(b[0], 2), round(b[2], 2)) for b in clustered}) == 4
    none, _, painter = bars(kind="chart:stock")
    assert none == [] and painter.unsupported["charts drawn from their picture"] == 1


# --- the whole route -----------------------------------------------------------------------------------------------

def test_an_odp_converts_to_a_pdf_and_damaged_ones_are_refused(tmp_path):
    src = write_odp(tmp_path / "d.odp", page(box("<text:p>First</text:p>")) + page(box("<text:p>Second</text:p>")))
    out = tmp_path / "d.pdf"
    report = officeport.convert(src, out)
    assert out.read_bytes().startswith(b"%PDF-") and report["pages"] == 2
    pdfium = pytest.importorskip("pypdfium2")
    doc = pdfium.PdfDocument(str(out))
    try:
        assert "Second" in doc[1].get_textpage().get_text_range()
    finally:
        doc.close()
    bad = tmp_path / "bad.odp"
    bad.write_bytes(b"PK\x03\x04 not really a zip")
    with pytest.raises(OfficeportError):
        officeport.convert(bad, tmp_path / "bad.pdf")
    for name, data in (("content.xml", b"<office:document-content"), ("mimetype", b"application/vnd.oasis.opendocument.text")):
        with zipfile.ZipFile(src) as z:
            entries = {n: z.read(n) for n in z.namelist()}
        entries[name] = data
        cut = tmp_path / "cut.odp"
        with zipfile.ZipFile(cut, "w") as z:
            for n, d in entries.items():
                z.writestr(n, d)
        with pytest.raises(OfficeportError):
            officeport.convert(cut, tmp_path / "cut.pdf")


# --- drawings (.odg, .otg): the same shapes under office:drawing, each page at its own size -------------------------

MIME_ODG = "application/vnd.oasis.opendocument.graphics"


def write_odg(path, pages: str, auto: str = "", sizes: dict | None = None, mime: str = MIME_ODG,
              pictures: dict | None = None):
    """An .odg: office:drawing holding `pages`; `sizes` maps each master page's name to (width, height)."""
    sizes = sizes or {"M": ("8in", "5in")}
    layouts = "".join(f'<style:page-layout style:name="PL{n}"><style:page-layout-properties fo:page-width="{w}" '
                      f'fo:page-height="{h}"/></style:page-layout>' for n, (w, h) in sizes.items())
    masters = "".join(f'<style:master-page style:name="{n}" style:page-layout-name="PL{n}"/>' for n in sizes)
    styles_xml = (f'<office:document-styles {NS}><office:font-face-decls><style:font-face style:name="Arial" '
                  'svg:font-family="Arial"/></office:font-face-decls>'
                  f'<office:styles>{DEFAULT}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles>'
                  f'<office:master-styles>{masters}</office:master-styles></office:document-styles>')
    content = (f'<office:document-content {NS}><office:automatic-styles>{auto}</office:automatic-styles>'
               f'<office:body><office:drawing>{pages}</office:drawing></office:body></office:document-content>')
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", mime)
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles_xml)
        for name, data in (pictures or {}).items():
            z.writestr(name, data)
    return path


def test_a_drawing_is_drawn_a_page_at_a_time_each_page_at_its_own_size(tmp_path):
    pages, _ = odp.layout(write_odg(
        tmp_path / "d.odg", page(box("<text:p>Wide</text:p>"), master="A") + page(box("<text:p>Tall</text:p>"), master="B")
        + page(box("<text:p>Wide again</text:p>"), master="A"),
        sizes={"A": ("8in", "5in"), "B": ("4in", "10in")}))
    assert [(p["width"], p["height"]) for p in pages] == [(576, 360), (288, 720), (576, 360)]
    assert [words(p) for p in pages] == ["Wide", "Tall", "Wide again"]
    # the paper under each page is as big as the page
    assert [(op[3], op[4]) for op in (next(o for o in p["ops"] if o[0] == "R") for p in pages)] == [(576, 360), (288, 720), (576, 360)]


def test_shapes_connectors_text_boxes_and_pictures_in_a_drawing(tmp_path):
    auto = (gstyle("gr1", 'draw:fill="solid" draw:fill-color="#FF0000" draw:stroke="none"')
            + gstyle("gr2", 'draw:stroke="solid" svg:stroke-color="#00AA00" svg:stroke-width="1pt"'))
    shape = ('<draw:custom-shape draw:style-name="gr1" svg:x="10pt" svg:y="10pt" svg:width="100pt" svg:height="50pt">'
             '<draw:enhanced-geometry draw:type="ooxml-rect" svg:viewBox="0 0 21600 21600"/></draw:custom-shape>')
    con = ('<draw:connector draw:style-name="gr2" svg:x1="0cm" svg:y1="0cm" svg:x2="2.54cm" svg:y2="2.54cm" '
           'svg:viewBox="0 0 2540 2540" svg:d="M0 0h2540v2540"/>')
    pic = ('<draw:frame svg:x="150pt" svg:y="100pt" svg:width="40pt" svg:height="20pt">'
           '<draw:image xlink:href="Pictures/a.png"/></draw:frame>')
    pages, _ = odp.layout(write_odg(tmp_path / "d.odg", page(shape + con + pic + box("<text:p>Label</text:p>", x="200pt")),
                                    auto=auto, pictures={"Pictures/a.png": png(4, 4)}))
    pg = pages[0]
    assert paths(pg, "FF0000") and any(op[0] == "PATH" and op[3] == "00AA00" for op in pg["ops"])
    assert len([op for op in pg["ops"] if op[0] == "I"]) == 1 and words(pg) == "Label"


def test_a_drawing_template_is_read_and_other_mimetypes_or_bodies_are_refused(tmp_path):
    ok = write_odg(tmp_path / "t.otg", page(box("<text:p>T</text:p>")), mime=MIME_ODG + "-template")
    assert odp.layout(ok)[0][0]["width"] == 576
    with pytest.raises(OfficeportError):
        odp.layout(write_odg(tmp_path / "w.odg", page(box("<text:p>T</text:p>")), mime="application/vnd.oasis.opendocument.text"))
    # a body that is neither a presentation nor a drawing
    src = write_odg(tmp_path / "b.odg", page(box("<text:p>T</text:p>")))
    with zipfile.ZipFile(src) as z:
        entries = {n: z.read(n) for n in z.namelist()}
    entries["content.xml"] = entries["content.xml"].replace(b"office:drawing", b"office:spreadsheet")
    bad = tmp_path / "s.odg"
    with zipfile.ZipFile(bad, "w") as z:
        for n, d in entries.items():
            z.writestr(n, d)
    with pytest.raises(OfficeportError):
        odp.layout(bad)


def test_an_odg_converts_to_a_pdf_with_its_pages_at_their_sizes(tmp_path):
    src = write_odg(tmp_path / "d.odg", page(box("<text:p>One</text:p>"), master="A") + page(box("<text:p>Two</text:p>"), master="B"),
                    sizes={"A": ("8in", "5in"), "B": ("4in", "10in")})
    out = tmp_path / "d.pdf"
    assert officeport.convert(src, out)["pages"] == 2
    pdfium = pytest.importorskip("pypdfium2")
    doc = pdfium.PdfDocument(str(out))
    try:
        assert [tuple(round(v) for v in doc[i].get_size()) for i in range(2)] == [(576, 360), (288, 720)]
        assert "Two" in doc[1].get_textpage().get_text_range()
    finally:
        doc.close()
    assert "odg" in officeport.SLIDES and "otg" in officeport.SLIDES


@pytest.mark.parametrize(("graphic", "effects"), [
    ('draw:color-mode="greyscale"', (("gray",),)),
    ('draw:color-mode="mono"', (("bilevel", 0.5),)),
    ('draw:color-mode="watermark"', (("lum", 0.7, -0.7),)),
    ('draw:luminance="20%" draw:contrast="-10%"', (("lum", 0.2, -0.1),)),
    ('draw:color-mode="standard"', ()),
])
def test_a_pictures_colour_mode_reaches_the_picture_drawn(tmp_path, graphic, effects):
    # watermark is PowerPoint's washout: LibreOffice turns <a:lum bright="70000" contrast="-70000"/> into it
    pic = ('<draw:frame draw:style-name="gr1" svg:x="0pt" svg:y="0pt" svg:width="100pt" svg:height="100pt">'
           '<draw:image xlink:href="Pictures/a.png"/></draw:frame>')
    pages, _ = pages_of(tmp_path, page(pic), auto=gstyle("gr1", graphic), pictures={"Pictures/a.png": png(4, 4)})
    part = next(op for op in pages[0]["ops"] if op[0] == "I")[5]
    if effects:
        assert [fx[0] for fx in part[1]] == [fx[0] for fx in effects] and part[0].endswith("a.png")
        assert [v for fx in part[1] for v in fx[1:]] == pytest.approx([v for fx in effects for v in fx[1:]])
    else:
        assert isinstance(part, str)  # no effect: the picture as it is


def test_a_greyscale_picture_is_grey_in_the_pdf(tmp_path):
    pymupdf = pytest.importorskip("pymupdf")
    pic = ('<draw:frame draw:style-name="gr1" svg:x="0pt" svg:y="0pt" svg:width="720pt" svg:height="540pt">'
           '<draw:image xlink:href="Pictures/a.png"/></draw:frame>')
    src = write_odp(tmp_path / "d.odp", page(pic), auto=gstyle("gr1", 'draw:color-mode="greyscale"'),
                    pictures={"Pictures/a.png": png(8, 8)})
    officeport.convert(src, tmp_path / "d.pdf")
    pix = pymupdf.open(tmp_path / "d.pdf")[0].get_pixmap(dpi=20)
    r, g, b = pix.pixel(pix.width // 2, pix.height // 2)
    assert r == g == b and abs(r - 104) <= 3  # (0, 128, 255) in ITU-R 601 grey; drawn as blue before


def test_tabs_go_by_the_settings_distance_counted_from_the_indent(tmp_path):
    from pypdfium2 import PdfDocument

    auto = (gstyle("ind", para='fo:margin-left="30pt"', family="paragraph")
            + gstyle("wide", para='style:tab-stop-distance="54pt"', family="paragraph"))
    body = box("<text:p>a<text:tab/>X</text:p><text:p text:style-name=\"ind\">a<text:tab/>X</text:p>"
               "<text:p text:style-name=\"wide\">a<text:tab/>X</text:p>")
    places = {}
    for name, distance in (("own", None), ("inch", "2540"), ("bad", "x")):
        path = write_odp(tmp_path / f"{name}.odp", page(body), auto)
        if distance is not None:
            with zipfile.ZipFile(path, "a") as z:
                z.writestr("settings.xml", '<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                           'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"><office:settings><config:config-item '
                           f'config:name="DefaultTabStop">{distance}</config:config-item></office:settings></office:document-settings>')
        officeport.convert(path, tmp_path / "out.pdf")
        text = PdfDocument(tmp_path / "out.pdf")[0].get_textpage()
        at = [text.get_charbox(i, loose=True)[0] for i, c in enumerate(text.get_text_range()) if c in "aX"]
        places[name] = [round(at[k + 1] - at[k]) for k in (0, 2, 4)]
    assert places == {"own": [36, 36, 54], "inch": [72, 72, 54], "bad": [36, 36, 54]}
