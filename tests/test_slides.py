"""The PresentationML reader (officeport.pptx): each rule on a small deck built in code. The numbers in the comments
are what PowerPoint's own PDFs of the tuning decks show."""

from __future__ import annotations

import math
import zipfile

import pytest
import typeport
from deckmake import deck, para, sp

import officeport
from officeport import chart, geometry, pptx, svg
from officeport.errors import OfficeportError

TITLE_PH = '<p:ph type="title"/>'
BODY_PH = '<p:ph idx="1"/>'


@pytest.fixture(autouse=True)
def arial():
    if typeport.find_font("Arial") is None:
        pytest.skip("Arial is not installed")


def texts(page: dict) -> list[tuple]:
    """(x, baseline, text, size, colour) of each text operation on a page."""
    return [(op[1], op[2], "".join(op[6]), op[4], op[7]) for op in page["ops"] if op[0] == "T"]


def words(page: dict) -> str:
    return " ".join(t[2] for t in texts(page))


def arial_descent() -> float:
    """The part of a single Arial line below its baseline per point: 1.2 shared as the font's win ascent and descent."""
    m = typeport.Font(typeport.find_font("Arial").path).metrics
    return 1.2 * m.win_descent / (m.win_ascent + m.win_descent)


def pages_of(tmp_path, *slides, **extra):
    pages, painter = pptx.layout(deck(tmp_path / "d.pptx", list(slides), **extra))
    return pages, painter


def test_a_placeholder_takes_its_place_from_the_layout_and_its_look_from_the_master(tmp_path):
    layout = sp("Title", 36, 20, 648, 80, para("x"), ph=TITLE_PH)
    pages, _ = pages_of(tmp_path, sp("T", 0, 0, 0, 0, para("Hello"), ph=TITLE_PH), layout_tree=layout)
    (x, y, text, size, color), = texts(pages[0])
    assert text == "Hello"
    assert size == 44  # the master's titleStyle
    assert color == "222222"  # tx2 through the master's colour map to dk2
    assert x == pytest.approx(36 + 7.2, abs=0.01)  # the layout's box and the default left inset
    # anchored at the top: inset 3.6, baseline a single line's descent above the foot of a 1.2 x 44 pt line
    assert y == pytest.approx(20 + 3.6 + 1.2 * 44 - arial_descent() * 44, abs=0.01)


def test_a_line_is_one_point_two_times_its_size_times_the_spacing(tmp_path):
    # Arial at 115 % in PowerPoint's PDFs: 18 pt lines 24.84 pt apart; the extra room is above the baseline
    # (tuning deck 020: Arial 25 pt at 140 %, lines 42.0 pt apart, the first baseline 36.1 below the text's top)
    body = (para("One", 'sz="1800"', '<a:pPr><a:lnSpc><a:spcPct val="115000"/></a:lnSpc></a:pPr>')
            + para("Two", 'sz="1800"', '<a:pPr><a:lnSpc><a:spcPct val="115000"/></a:lnSpc></a:pPr>'))
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 400, 200, body))
    a, b = texts(pages[0])
    assert b[1] - a[1] == pytest.approx(1.2 * 18 * 1.15, abs=0.01)
    assert a[1] == pytest.approx(3.6 + 1.2 * 18 * 1.15 - arial_descent() * 18, abs=0.01)


def test_a_bullet_larger_than_its_text_leaves_the_line_as_tall_as_the_text(tmp_path):
    # tuning deck 020: 20 pt text with buSzPct 110 % bullets, lines 24.0 pt apart (plus 12 pt before) in PowerPoint's PDF
    ppr = ('<a:pPr marL="381000" indent="-368935"><a:spcBef><a:spcPts val="1200"/></a:spcBef><a:buSzPct val="110000"/>'
           '<a:buFont typeface="Arial"/><a:buChar char="&#9642;"/></a:pPr>')
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 500, 200, para("One", 'sz="2000"', ppr) + para("Two", 'sz="2000"', ppr)))
    lines = sorted({round(t[1], 3) for t in texts(pages[0])})
    assert len(lines) == 2 and lines[1] - lines[0] == pytest.approx(12 + 24, abs=0.01)


def test_a_missing_symbol_font_stands_in_as_a_face_the_text_does_not_use(tmp_path):
    # tuning deck 019: Wingdings 3 bullets (not installed) drawn in Arial gave Arial's "u" the symbol U+F075 in the
    # text layer, so every "u" on the deck read as nothing
    if typeport.find_font("Wingdings 3") is not None or typeport.find_font("Segoe UI Symbol") is None:
        pytest.skip("Wingdings 3 is installed or Segoe UI Symbol is not")
    ppr = '<a:pPr marL="228600" indent="-228600"><a:buFont typeface="Wingdings 3"/><a:buChar char="\uf075"/></a:pPr>'
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 400, 100, para("Our support", "", ppr)))
    (bullet, *_), (text, *_) = [(op[3], op[6]) for op in pages[0]["ops"] if op[0] == "T"]
    assert bullet is not text  # its own font resource in the PDF, with its own text mapping
    assert "segoe" in str(bullet.font.path).lower() or "seguisym" in str(bullet.font.path).lower()


def test_autofit_sizes_round_to_whole_points_halves_up(tmp_path):
    # 22 pt at 92.5 % is 20.35 -> 20; at 77.5 % 17.05 -> 17; 20 pt at 92.5 % is 18.5 -> 19
    for scale, size, want in ((92500, 2200, 20), (77500, 2200, 17), (92500, 2000, 19)):
        shape = sp("B", 0, 0, 400, 200, para("Fit", f'sz="{size}"')).replace(
            "<a:bodyPr />", f'<a:bodyPr><a:normAutofit fontScale="{scale}"/></a:bodyPr>')
        pages, _ = pages_of(tmp_path, shape)
        assert texts(pages[0])[0][3] == want


def test_hidden_slides_and_hidden_shapes_are_left_out(tmp_path):
    pages, _ = pages_of(tmp_path, sp("A", 0, 0, 300, 50, para("Shown")) + sp("H", 0, 60, 300, 50, para("Hidden"), hidden=True),
                        sp("B", 0, 0, 300, 50, para("Not printed")), slide_attrs=["", 'show="0"'])
    assert len(pages) == 1
    assert words(pages[0]) == "Shown"


def test_body_text_takes_the_masters_bullet_and_indent(tmp_path):
    layout = sp("Body", 36, 100, 648, 300, para("x"), ph=BODY_PH)
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 0, 0, para("Point"), ph=BODY_PH), layout_tree=layout)
    (bx, _y1, bullet, _bsize, _c), (x, _y2, text, size, _c2) = texts(pages[0])
    assert bullet == "\u2022" and text == "Point" and size == 28
    assert bx == pytest.approx(36 + 7.2, abs=0.01)  # marL 18 pt with a hanging indent of 18 pt
    assert x == pytest.approx(36 + 7.2 + 18, abs=0.01)


def test_symbol_font_characters_are_drawn_in_the_runs_symbol_font(tmp_path):
    run = '<a:p><a:r><a:rPr lang="en-US"><a:sym typeface="Wingdings"/></a:rPr><a:t>\uf0e0</a:t></a:r></a:p>'
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 300, 60, run))
    op = next(op for op in pages[0]["ops"] if op[0] == "T")
    if typeport.find_font("Wingdings") is None:
        pytest.skip("Wingdings is not installed")
    assert "wingding" in str(op[3].font.path).lower()


def test_text_in_two_columns_starts_the_second_at_the_column_gap(tmp_path):
    body = "".join(para(f"Line {k}", 'sz="1800"') for k in range(12))
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 400, 150, body, bodypr='numCol="2" spcCol="36000"'))
    xs = sorted({round(t[0], 3) for t in texts(pages[0])})
    gap = 36000 / 12700
    assert xs == [7.2, pytest.approx(7.2 + (400 - 14.4 - gap) / 2 + gap, abs=0.01)]


def test_a_group_maps_its_childrens_coordinates(tmp_path):
    child = sp("C", 0, 0, 100, 100, "", sppr='<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>')
    group = ('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
             f'<a:off x="{100 * 12700}" y="{50 * 12700}"/><a:ext cx="{200 * 12700}" cy="{200 * 12700}"/>'
             f'<a:chOff x="0" y="0"/><a:chExt cx="{100 * 12700}" cy="{100 * 12700}"/></a:xfrm></p:grpSpPr>'
             f'{child}</p:grpSp>')
    pages, _ = pages_of(tmp_path, group)
    green = [op for op in pages[0]["ops"] if op[0] == "PATH" and op[2] == "00FF00"]
    xs = [s[1] for s in green[0][1] if s[0] in "ml"]
    ys = [s[2] for s in green[0][1] if s[0] in "ml"]
    assert (min(xs), max(xs), min(ys), max(ys)) == (100, 300, 50, 250)


def test_a_rotated_shape_is_drawn_through_a_rotation(tmp_path):
    shape = sp("R", 100, 100, 100, 50, "", sppr='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>').replace(
        "<a:xfrm>", '<a:xfrm rot="5400000">')
    pages, _ = pages_of(tmp_path, shape)
    turn = next(op for op in pages[0]["ops"] if op[0] == "X+")
    assert turn[1:5] == pytest.approx((0, 1, -1, 0), abs=1e-9)
    # about the box's centre (150, 125)
    assert turn[5] == pytest.approx(150 + 125, abs=1e-6) and turn[6] == pytest.approx(125 - 150, abs=1e-6)


def test_theme_fills_take_the_style_reference_colour(tmp_path):
    style = ('<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr '
             'val="accent2"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef '
             'idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>')
    pages, _ = pages_of(tmp_path, sp("S", 10, 10, 100, 100, para("On"), style=style))
    assert any(op[0] == "PATH" and op[2] == "00B050" for op in pages[0]["ops"])
    assert texts(pages[0])[0][4] == "FFFFFF"  # the font reference's colour


def test_colour_transforms_lighten_in_hls(tmp_path):
    fill = ('<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="20000"/><a:lumOff val="80000"/></a:schemeClr>'
            '</a:solidFill>')
    pages, _ = pages_of(tmp_path, sp("S", 0, 0, 100, 100, "", sppr=fill))
    color = next(op[2] for op in pages[0]["ops"] if op[0] == "PATH" and op[2] != "FFFFFF")
    # C00000 is hue 0, saturation 1, luminance 0.376; at 20 % plus 80 % the luminance is 0.875, so 0.75 x 255 = BF
    assert color == "FFBFBF"


def test_a_gradient_fill_is_a_shading(tmp_path):
    grad = ('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr '
            'val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>')
    pages, _ = pages_of(tmp_path, sp("G", 0, 0, 200, 100, "", sppr=grad))
    sh = next(op for op in pages[0]["ops"] if op[0] == "SH")
    assert sh[2] == "axial"
    assert [s[1] for s in sh[4]] == ["FF0000", "0000FF"]
    assert sh[3][0] < sh[3][2] and sh[3][1] == pytest.approx(sh[3][3])  # left to right


def test_preset_geometry_follows_its_definition():
    paths, _text = geometry.preset("ellipse", 200, 100, {})
    assert paths[0][0][0][0] == "m" and any(s[0] == "c" for s in paths[0][0])
    xs = [v for s in paths[0][0] for v in s[1::2] if s[0] != "z"]
    assert min(xs) == pytest.approx(0, abs=1e-6) and max(xs) == pytest.approx(200, abs=1e-6)
    _p, rect = geometry.preset("roundRect", 100, 100, {"adj": 50000})
    assert rect[0] == pytest.approx(50 * 0.29289, abs=0.01)  # the text box sits inside the corner arcs
    paths, _t = geometry.preset("circularArrow", 200, 200, {})
    assert paths[0][1]


def test_text_in_rectangles_with_two_round_corners_keeps_inside_the_arcs():
    # tuning deck 025: a round2DiagRect 277 by 188.5 pt; PowerPoint wraps its text inside the 16.667 % corners
    r = 188.5 * 0.16667 * 0.29289
    _p, rect = geometry.preset("round2DiagRect", 277, 188.5, {})
    assert rect == pytest.approx((r, r, 277 - r, 188.5 - r), abs=0.01)
    _p, rect = geometry.preset("round2SameRect", 277, 188.5, {})
    assert rect == pytest.approx((r, r, 277 - r, 188.5), abs=0.01)  # the bottom pair is square by default


def test_custom_geometry_evaluates_its_guides():
    import xml.etree.ElementTree as ET
    geom = ET.fromstring('<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gdLst>'
                         '<a:gd name="half" fmla="*/ w 1 2"/></a:gdLst><a:pathLst><a:path w="3810000" h="2540000">'
                         '<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="half" y="h"/></a:lnTo><a:close/>'
                         '</a:path></a:pathLst></a:custGeom>')
    paths = geometry.custom(geom, 300, 200, "{http://schemas.openxmlformats.org/drawingml/2006/main}")
    assert paths[0][0][1] == ("l", pytest.approx(150), pytest.approx(200))


SVG = (b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><style>.a{fill:#00ff00}</style>'
       b'<rect class="a" x="0" y="0" width="10" height="5"/><text x="0" y="9" font-size="4">Hi</text></svg>')
PNG = bytes.fromhex("89504e470d0a1a0a0000000d4948445200000001000000010806000000"
                    "1f15c4890000000d49444154789c6360f8ffff3f0005fe02fea7d6a4ca0000000049454e44ae426082")


def picture(extra: str = "", stretch: str = "<a:fillRect/>") -> str:
    return ('<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>'
            f'<a:blip r:embed="rId5">{extra}</a:blip><a:stretch>{stretch}</a:stretch></p:blipFill><p:spPr><a:xfrm>'
            f'<a:off x="{100 * 12700}" y="0"/><a:ext cx="{100 * 12700}" cy="{100 * 12700}"/></a:xfrm><a:prstGeom '
            'prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


PIC_RELS = ('<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="../media/a.png"/><Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/'
            '2006/relationships/image" Target="../media/a.svg"/>')
SVG_EXT = ('<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.'
           'microsoft.com/office/drawing/2016/SVG/main" r:embed="rId6"/></a:ext></a:extLst>')


def test_an_svg_picture_is_drawn_in_vector_with_its_text(tmp_path):
    pages, _ = pages_of(tmp_path, picture(SVG_EXT), slide_rels=[PIC_RELS],
                        parts={"ppt/media/a.png": PNG, "ppt/media/a.svg": SVG})
    ops = pages[0]["ops"]
    assert not any(op[0] == "I" for op in ops)  # not the bitmap stand-in
    assert any(op[0] == "PATH" and op[2] == "00FF00" for op in ops)  # the class rule's colour
    assert words(pages[0]) == "Hi"


def test_an_unreadable_svg_falls_back_to_its_bitmap(tmp_path):
    pages, painter = pages_of(tmp_path, picture(SVG_EXT), slide_rels=[PIC_RELS],
                              parts={"ppt/media/a.png": PNG, "ppt/media/a.svg": b"<svg"})
    assert any(op[0] == "I" for op in pages[0]["ops"])
    assert painter.unsupported["SVG pictures that could not be read (their bitmap drawn)"] == 1


def test_a_picture_keeps_its_opacity_and_stretch_rectangle(tmp_path):
    pages, _ = pages_of(tmp_path, picture('<a:alphaModFix amt="40000"/>', '<a:fillRect l="-50000"/>'),
                        slide_rels=[PIC_RELS], parts={"ppt/media/a.png": PNG})
    ops = pages[0]["ops"]
    assert ("A+", 0.4) in ops
    image = next(op for op in ops if op[0] == "I")
    assert image[1] == pytest.approx(50) and image[3] == pytest.approx(150)  # grown half a box to the left


def _png(pixels: list, alpha: int = 255) -> bytes:
    import io

    from PIL import Image
    im = Image.new("RGBA", (len(pixels), 1))
    im.putdata([(*c, alpha) for c in pixels])
    out = io.BytesIO()
    im.save(out, "PNG")
    return out.getvalue()


def _pixels(data: bytes) -> list:
    import io

    from PIL import Image
    with Image.open(io.BytesIO(data)) as im:
        rgba = im.convert("RGBA")
        return [rgba.getpixel((x, 0)) for x in range(rgba.width)]


# Red, PowerPoint's blue, white, black, mid grey.
COLOURS = [(255, 0, 0), (26, 131, 194), (255, 255, 255), (0, 0, 0), (128, 128, 128)]
DUOTONE = ('<a:duotone><a:srgbClr val="102030"/><a:prstClr val="white"/></a:duotone>')


@pytest.mark.parametrize(("extra", "effects"), [
    ("<a:grayscl/>", (("gray",),)),
    ('<a:biLevel thresh="75000"/>', (("bilevel", 0.75),)),
    (DUOTONE, (("duotone", "102030", "FFFFFF"),)),
    ('<a:lum bright="70000" contrast="-70000"/>', (("lum", 0.7, -0.7),)),
    ("<a:lum/>", ()),  # no change: nothing to apply
    ('<a:alphaModFix amt="50000"/>', ()),  # opacity is not a colour effect
])
def test_a_pictures_colour_effects_go_with_it_to_the_pdf(tmp_path, extra, effects):
    pages, _ = pages_of(tmp_path, picture(extra), slide_rels=[PIC_RELS], parts={"ppt/media/a.png": PNG})
    image = next(op for op in pages[0]["ops"] if op[0] == "I")
    assert image[5] == (("ppt/media/a.png", effects) if effects else "ppt/media/a.png")


def test_grayscale_and_black_and_white_follow_the_brightness_of_each_pixel():
    from officeport.pdf import _recolored
    gray = _pixels(_recolored(_png(COLOURS), (("gray",),)))
    assert all(r == g == b for r, g, b, _a in gray)
    assert [r for r, *_ in gray] == [76, 107, 255, 0, 128]  # ITU-R 601: 0.299 R + 0.587 G + 0.114 B
    two = _pixels(_recolored(_png(COLOURS), (("bilevel", 0.5),)))
    assert [r for r, *_ in two] == [0, 0, 255, 0, 255]


def test_duotone_runs_from_the_dark_colour_at_black_to_the_light_one_at_white():
    from officeport.pdf import _recolored
    out = _pixels(_recolored(_png(COLOURS), (("duotone", "102030", "FFFFFF"),)))
    assert out[3][:3] == (0x10, 0x20, 0x30) and out[2][:3] == (255, 255, 255)
    assert out[4][:3] == (136, 144, 152)  # mid grey halfway


def test_washout_matches_powerpoints_pdf_of_the_tuning_deck():
    # Deck 017's picture (bright 70 %, contrast -70 %): PowerPoint's PDF shows the blue 26,131,194 as 213,244,255.
    from officeport.pdf import _recolored
    out = _pixels(_recolored(_png(COLOURS), (("lum", 0.7, -0.7),)))
    assert all(abs(a - b) <= 6 for a, b in zip(out[1][:3], (213, 244, 255)))
    assert out[2][:3] == (255, 255, 255) and out[3][:3] == (205, 205, 205)


def test_recolouring_keeps_transparency_and_a_photo_stays_a_jpeg():
    import io

    from PIL import Image

    from officeport.pdf import _recolored
    assert {a for *_c, a in _pixels(_recolored(_png(COLOURS, alpha=90), (("gray",),)))} == {90}
    jpg = io.BytesIO()
    Image.new("RGB", (8, 8), (200, 30, 30)).save(jpg, "JPEG")
    assert _recolored(jpg.getvalue(), (("gray",),))[:3] == b"\xff\xd8\xff"


def test_a_grayscale_picture_is_gray_in_the_pdf(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    src = deck(tmp_path / "d.pptx", [picture("<a:grayscl/>")], slide_rels=[PIC_RELS],
               parts={"ppt/media/a.png": _png([(255, 0, 0)])})
    officeport.convert(src, tmp_path / "d.pdf")
    doc = pdfium.PdfDocument(str(tmp_path / "d.pdf"))
    r, g, b = doc[0].render(scale=1).to_pil().convert("RGB").getpixel((150, 50))
    assert r == g == b == 76, (r, g, b)


def table(style_id: str) -> str:
    cell = '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>c</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>'
    return ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="T"/><p:cNvGraphicFramePr/><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="762000"/></p:xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr>'
            f'<a:tableStyleId>{style_id}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="1270000"/><a:gridCol '
            f'w="1270000"/></a:tblGrid><a:tr h="381000">{cell}{cell}</a:tr><a:tr h="381000">{cell}{cell}</a:tr>'
            '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')


def test_the_built_in_table_grid_style_draws_its_lines(tmp_path):
    pages, _ = pages_of(tmp_path, table("{5940675A-B579-460E-94D1-54222C63F5DA}"))
    lines = [op for op in pages[0]["ops"] if (op[0] == "L" and op[6] == "111111") or (op[0] == "PATH" and op[3] == "111111")]
    assert len(lines) >= 6  # 3 across and 3 down at least
    assert words(pages[0]) == "c c c c"


def test_a_missing_heavy_face_stands_in_bold(tmp_path):
    body = '<a:p><a:r><a:rPr lang="en-US"><a:latin typeface="Nowhere SemiBold"/></a:rPr><a:t>Heavy</a:t></a:r></a:p>'
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 300, 60, body))
    face = next(op[3] for op in pages[0]["ops"] if op[0] == "T")
    assert "bd" in str(face.font.path).lower() or "bold" in str(face.font.path).lower()


def test_poppins_stands_in_as_verdana(tmp_path):
    if typeport.find_font("Poppins") is not None or typeport.find_font("Verdana") is None:
        pytest.skip("Poppins is installed or Verdana is not")
    body = '<a:p><a:r><a:rPr lang="en-US"><a:latin typeface="Poppins"/></a:rPr><a:t>Wide</a:t></a:r></a:p>'
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 300, 60, body))
    face = next(op[3] for op in pages[0]["ops"] if op[0] == "T")
    assert "verdana" in str(face.font.path).lower()
    # the baseline as Poppins's own metrics put it (a quarter of the 1.2 x 18 pt line below it), not Verdana's
    assert texts(pages[0])[0][1] == pytest.approx(3.6 + 1.2 * 18 * 0.75, abs=0.01)


def test_alternate_content_takes_the_fallback(tmp_path):
    alt = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice '
           'Requires="p14">' + sp("C", 0, 0, 300, 50, para("Choice")) + '</mc:Choice><mc:Fallback>'
           + sp("F", 0, 0, 300, 50, para("Fallback")) + '</mc:Fallback></mc:AlternateContent>')
    pages, _ = pages_of(tmp_path, alt)
    assert words(pages[0]) == "Fallback"


def test_a_chart_kind_whose_series_are_all_filtered_out_gives_way_to_the_next():
    # tuning deck 019: a barChart whose only series sits in c15:filteredBarSeries, then a lineChart with the data
    import xml.etree.ElementTree as ET
    c_ns = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    ser = ('<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0">'
           '<c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>')
    root = ET.fromstring(f'<c:chartSpace xmlns:c="{c_ns}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>'
                         f'</c:barChart><c:lineChart>{ser}</c:lineChart></c:plotArea></c:chart></c:chartSpace>')
    got = chart.read(root)
    assert got.kind == "line" and [s.vals for s in got.series] == [[1.0, 2.0]]
    assert "a second chart kind in one chart" not in got.unsupported


def test_horizontal_bars_put_the_first_category_at_the_bottom():
    c = chart.Chart()
    assert chart._place(c, 0, 3, True) == 2  # bottom of three slots counted from the top
    assert chart._place(c, 0, 3, False) == 0  # columns: first on the left
    c.cat_reverse = True
    assert chart._place(c, 0, 3, True) == 0


def test_svg_paths_arcs_and_transforms():
    seg = svg.path("M0 0 A10 10 0 0 1 20 0 z")
    assert seg[0] == ("m", 0.0, 0.0) and seg[-1] == ("z",)
    ends = [s[-2:] for s in seg if s[0] == "c"]
    assert ends[-1] == pytest.approx((20, 0), abs=1e-9)
    assert min(s[-1] for s in seg if s[0] == "c") == pytest.approx(-10, abs=1e-6)  # through the top of the circle
    assert svg.transform("translate(5 6) scale(2)") == pytest.approx((2, 0, 0, 2, 5, 6))
    assert svg.transform("rotate(90)") == pytest.approx((0, 1, -1, 0, 0, 0), abs=1e-12)


def test_a_slide_deck_converts_to_a_pdf_page_per_shown_slide(tmp_path):
    src = deck(tmp_path / "d.pptx", [sp("A", 0, 0, 300, 50, para("First")), sp("B", 0, 0, 300, 50, para("Second"))],
               size=(960, 540))
    out = tmp_path / "d.pdf"
    report = officeport.convert(src, out)
    assert out.read_bytes().startswith(b"%PDF-") and report["pages"] == 2
    pdfium = pytest.importorskip("pypdfium2")
    doc = pdfium.PdfDocument(str(out))
    try:
        assert [tuple(round(v) for v in doc[k].get_size()) for k in range(len(doc))] == [(960, 540), (960, 540)]
        assert "Second" in doc[1].get_textpage().get_text_range()  # the text is searchable
    finally:
        doc.close()


@pytest.mark.parametrize("kind", ["pptm", "potx", "ppsx"])
def test_the_other_presentation_kinds_convert_too(tmp_path, kind):
    src = deck(tmp_path / f"d.{kind}", [sp("A", 0, 0, 300, 50, para("Kind"))])
    report = officeport.convert(src, tmp_path / "d.pdf")
    assert report["pages"] == 1


def test_a_damaged_deck_is_refused_cleanly(tmp_path):
    bad = tmp_path / "bad.pptx"
    bad.write_bytes(b"PK\x03\x04 not really a zip")
    with pytest.raises(OfficeportError):
        officeport.convert(bad, tmp_path / "bad.pdf")
    src = deck(tmp_path / "d.pptx", [sp("A", 0, 0, 300, 50, para("x"))])
    with zipfile.ZipFile(src) as z:
        entries = {n: z.read(n) for n in z.namelist()}
    entries["ppt/slides/slide1.xml"] = b"<p:sld"  # cut short
    with zipfile.ZipFile(src, "w") as z:
        for name, data in entries.items():
            z.writestr(name, data)
    with pytest.raises(OfficeportError):
        officeport.convert(src, tmp_path / "d.pdf")


def test_text_that_does_not_wrap_centres_on_its_box(tmp_path):
    # tuning deck 022: a centred label in a box narrower than its text, wrap="none": it spills out evenly both sides
    body = para("A label wider than its box", 'sz="1800"', '<a:pPr algn="ctr"/>')
    pages, _ = pages_of(tmp_path, sp("B", 100, 100, 20, 30, body, bodypr='wrap="none"'))
    (x, _y, _t, _s, _c), = texts(pages[0])
    op = next(op for op in pages[0]["ops"] if op[0] == "T")
    width = sum(op[3].measure("A label wider than its box")[0:1]) * 18 / op[3].upm
    assert x + width / 2 == pytest.approx(110, abs=0.05)


def test_a_link_takes_the_themes_hyperlink_colour_over_its_own(tmp_path):
    # tuning deck 018: runs with a solid fill and a hlinkClick print in the theme's hlink colour, underlined
    link = ('<a:p><a:r><a:rPr lang="en-US"><a:solidFill><a:srgbClr val="265D71"/></a:solidFill><a:hlinkClick '
            'r:id="rId7"/></a:rPr><a:t>Link</a:t></a:r><a:r><a:rPr lang="en-US"><a:solidFill><a:srgbClr val="265D71"/>'
            '</a:solidFill><a:hlinkClick r:id="rId7"><a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}">'
            '<ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/>'
            '</a:ext></a:extLst></a:hlinkClick></a:rPr><a:t> Kept</a:t></a:r></a:p>')
    rels = ('<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            'Target="https://example.org/" TargetMode="External"/>')
    pages, _ = pages_of(tmp_path, sp("B", 0, 0, 300, 60, link), slide_rels=[rels])
    colours = {t[2].strip(): t[4] for t in texts(pages[0])}
    assert colours == {"Link": "0563C1", "Kept": "265D71"}


def test_a_background_with_no_fill_is_white_paper(tmp_path):
    # tuning deck 017: <p:bg><p:bgPr><a:noFill/> on every slide; PowerPoint prints white
    pages, _ = pages_of(tmp_path, sp("A", 0, 0, 300, 50, para("x")),
                        bg="<p:bg><p:bgPr><a:noFill/><a:effectLst/></p:bgPr></p:bg>")
    assert pages[0]["ops"][0] == ("R", 0, 0, 720, 540, "FFFFFF")


def test_effects_not_drawn_are_named_in_the_report(tmp_path):
    fx = ('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:effectLst><a:glow rad="63500"><a:srgbClr val="FFFF00"/>'
          '</a:glow><a:reflection/></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" '
          'dir="t"/></a:scene3d>')
    shape = sp("S", 0, 0, 100, 100, para("Arc"), sppr=fx).replace("<a:bodyPr />", '<a:bodyPr><a:prstTxWarp prst="textArchUp"/></a:bodyPr>')
    _pages, painter = pages_of(tmp_path, shape)
    named = {k: v for k, v in painter.unsupported.items() if v}
    assert named == {"glow (not drawn)": 1, "reflections (not drawn)": 1, "3-D effects (drawn flat)": 1,
                     "text along a path (drawn straight)": 1}


def test_a_bent_up_arrow_has_its_corners_from_the_preset_formulas():
    # 100 x 100, adjust values 25 %: shaft 25 wide (x 62.5-87.5), head 50 wide and 25 tall, foot 25 tall
    paths, _t = geometry.preset("bentUpArrow", 100, 100, {})
    pts = [(round(s[1], 3), round(s[2], 3)) for s in paths[0][0] if s[0] in ("m", "l")]
    assert pts == [(0, 75), (62.5, 75), (62.5, 25), (50, 25), (75, 0), (100, 25), (87.5, 25), (87.5, 100),
                             (0, 100)]


def test_a_bent_up_arrow_takes_the_shapes_adjust_values():
    paths, _t = geometry.preset("bentUpArrow", 100, 100, {"adj1": 50000, "adj3": 40000})
    pts = [(round(s[1], 3), round(s[2], 3)) for s in paths[0][0] if s[0] in ("m", "l")]
    assert pts[0] == (0, 50) and pts[2] == (50, 40)  # a foot 50 tall, a head 40 tall


def test_a_bent_arrow_bends_round_and_points_right():
    paths, _t = geometry.preset("bentArrow", 200, 100, {})
    seg = paths[0][0]
    # 200 x 100, defaults: up the shaft to y 56.25, then a quarter circle (radius 43.75) to (43.75, 12.5)
    up = next(i for i, s in enumerate(seg) if s[0] == "l" and (round(s[1], 3), round(s[2], 3)) == (0, 56.25))
    bend = []
    for s in seg[up + 1:]:
        if s[0] != "c":
            break
        bend.append(s)
    assert bend and (round(bend[-1][5], 3), round(bend[-1][6], 3)) == (43.75, 12.5)
    xs = [s[-2] for s in seg if s[0] != "z"]
    ys = [s[-1] for s in seg if s[0] != "z"]
    assert (round(max(xs), 3), round(max(ys), 3), round(min(ys), 3)) == (200, 100, 0)
    tip = next(s for s in seg if s[0] == "l" and round(s[1], 3) == 200)
    assert round(tip[2], 3) == 25  # the head's point is half the head width (aw2) down


def test_a_delay_flowchart_shape_is_round_on_its_right_half():
    paths, _t = geometry.preset("flowChartDelay", 100, 50, {})
    seg = paths[0][0]
    ends = [(round(s[-2], 3), round(s[-1], 3)) for s in seg if s[0] != "z"]
    assert ends[:2] == [(0, 0), (50, 0)] and ends[-1] == (0, 50)
    assert max(x for x, _y in ends) == 100 and (100, 25) in ends  # the half ellipse reaches the right side mid-height


def test_every_shape_the_standard_defines_is_drawn_from_its_definition():
    from officeport._presets import DEFS

    assert len(DEFS) == 186  # the standard lists upDownArrow twice, the same both times
    for name in [*DEFS, "upArrow"]:
        for w, h in ((120, 80), (80, 120), (100, 100), (300, 40), (40, 300)):
            paths, text = geometry.preset(name, w, h, {})
            points = [v for seg, _f, _s in paths for step in seg for v in step[1:]]
            assert points, name
            assert all(abs(v) < 1000 for v in points), name
            assert 0 <= text[0] <= text[2] <= w and 0 <= text[1] <= text[3] <= h, (name, w, h)


def test_a_multiply_sign_has_its_corners_from_the_standard():
    # 100 x 100, adj1 23520: arms along the diagonals, 23.52 thick; worked out by hand from the guides
    paths, _t = geometry.preset("mathMultiply", 100, 100, {})
    pts = [(s[1], s[2]) for s in paths[0][0] if s[0] in ("m", "l")]
    assert len(pts) == 12
    assert pts[0] == pytest.approx((15.702, 32.333), abs=0.01)  # xA, yA
    assert pts[1] == pytest.approx((32.333, 15.702), abs=0.01)  # xB, yB
    assert pts[2] == pytest.approx((50.0, 33.369), abs=0.01)  # hc, yC: where the arms cross


def test_a_standard_shape_takes_the_shapes_adjust_values():
    paths, _t = geometry.preset("mathMultiply", 100, 100, {"adj1": 10000})
    first = next(s for s in paths[0][0] if s[0] == "m")
    assert (first[1], first[2]) == pytest.approx((20.481, 27.553), abs=0.01)  # arms 10 thick


def test_a_standard_shapes_text_goes_in_the_rectangle_it_defines():
    _p, text = geometry.preset("flowChartOr", 100, 100, {})
    inset = 50 - 50 * 0.70710678  # il = hc - wd2 * cos 45
    assert text == pytest.approx((inset, inset, 100 - inset, 100 - inset), abs=0.01)


def test_the_darker_part_of_a_curved_arrow_is_drawn_darker(tmp_path):
    paths, _t = geometry.preset("curvedRightArrow", 60, 120, {})
    assert [f for _seg, f, _st in paths].count("darkenLess") == 1
    red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
    pages, _ = pages_of(tmp_path, sp("A", 10, 10, 60, 120, "", geom="curvedRightArrow", sppr=red))
    fills = [op[2] for op in pages[0]["ops"] if op[0] == "PATH" and op[2]]
    assert sorted(fills) == ["CC0000", "FF0000"]


@pytest.mark.parametrize(("mode", "colour"), [
    ("darken", "993366"), ("darkenLess", "CC4488"), ("lighten", "FF99CC"), ("lightenLess", "FF77BB"), (True, "FF55AA"),
])
def test_shaded_parts_of_a_shape_are_darker_or_lighter_by_their_mode(mode, colour):
    assert pptx._shaded(("solid", "FF55AA", 0.5), mode) == ("solid", colour, 0.5)


def test_a_name_the_standard_doesnt_define_is_not_drawn():
    assert geometry.preset("futureShape", 100, 100, {}) is None


def test_a_right_arrows_text_sits_in_its_shaft():
    # 200 x 100, defaults: shaft from y 25 to 75, head from x 150; text up to x2 = x1 + y1 * dx1 / hd2 = 175
    _p, text = geometry.preset("rightArrow", 200, 100, {})
    assert text == pytest.approx((0, 25, 175, 75))


def test_a_heart_has_the_standards_curves():
    # 96 x 96: from (hc, hd4) a curve through (hc + 10w/48, -hd3) and (hc + 49w/48, hd4) down to (hc, b)
    paths, text = geometry.preset("heart", 96, 96, {})
    seg = paths[0][0]
    assert seg[0] == ("m", 48, 24)
    assert seg[1] == pytest.approx(("c", 68, -32, 146, 24, 48, 96))
    assert text == pytest.approx((16, 24, 80, 64))


def test_a_five_point_star_fills_its_box():
    # hf and vf stretch the star so its points reach every side, as PowerPoint draws it
    paths, _t = geometry.preset("star5", 100, 100, {})
    pts = [s[1:3] for s in paths[0][0] if s[0] in ("m", "l")]
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    assert (min(xs), max(xs), min(ys), max(ys)) == pytest.approx((0, 100, 0, 100), abs=0.01)
    svc = 50 * 1.10557
    assert pts[0] == pytest.approx((50 - 50 * 1.05146 * math.cos(math.radians(18)), svc - svc * math.sin(math.radians(18))))


def test_a_curved_connector_curves_and_is_not_filled():
    paths, _t = geometry.preset("curvedConnector3", 100, 60, {})
    seg, filled, stroked = paths[0]
    assert not filled and stroked
    assert [s[0] for s in seg] == ["m", "c", "c"]
    assert seg[1] == pytest.approx(("c", 25, 0, 50, 15, 50, 30)) and seg[2][5:] == pytest.approx((100, 60))


def test_a_pies_text_rectangle_is_the_right_way_round():
    # the standard's file says t="ir" r="it"; the square inside the ellipse is (hc -+ wd2 cos 45, vc -+ hd2 sin 45)
    _p, text = geometry.preset("pie", 120, 80, {})
    c = math.cos(math.radians(45))
    assert text == pytest.approx((60 - 60 * c, 40 - 40 * c, 60 + 60 * c, 40 + 40 * c))


def test_an_up_arrow_is_a_down_arrow_turned_over():
    # the standard's file has no upArrow (upDownArrow is in it twice); 100 x 200, defaults: shaft 50 wide, head 50 tall
    paths, text = geometry.preset("upArrow", 100, 200, {})
    pts = [s[1:3] for s in paths[0][0] if s[0] in ("m", "l")]
    assert pts == [(0, 50), (25, 50), (25, 200), (75, 200), (75, 50), (100, 50), (50, 0)]
    assert text == pytest.approx((25, 25, 75, 200))
