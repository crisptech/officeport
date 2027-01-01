"""SVG pictures (officeport.svg): pictures embedded as data: URIs, clip paths and gradient fills, checked on the drawn
pixels and on the operations, each with a case that must not happen."""

from __future__ import annotations

import base64
import io

import pytest
from PIL import Image

from officeport import pdf, svg

pdfium = pytest.importorskip("pypdfium2")


def draw(body: str, defs: str = "", notes: dict | None = None) -> list:
    text = (f'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="100" height="100" '
            f'viewBox="0 0 100 100"><defs>{defs}</defs>{body}</svg>')
    return svg.Drawer(lambda *a: None, {} if notes is None else notes).draw(text.encode(), 0, 0, 100, 100)


def pixels(ops: list, scale: int = 2) -> Image.Image:
    data = pdf.PdfOut().write([{"width": 100, "height": 100, "ops": ops}])
    return pdfium.PdfDocument(data)[0].render(scale=scale).to_pil().convert("RGB")


def shown(body: str, defs: str = "", notes: dict | None = None):
    im = pixels(draw(body, defs, notes))
    return lambda x, y: im.getpixel((round(x * 2), round(y * 2)))


def near(got: tuple, want: tuple, within: int = 8) -> bool:
    return all(abs(a - b) <= within for a, b in zip(got, want, strict=True))


WHITE, RED, GREEN, BLUE, BLACK = (255, 255, 255), (255, 0, 0), (0, 128, 0), (0, 0, 255), (0, 0, 0)


def uri(kind: str = "PNG", size=(4, 2), colour="#ff0000", mime: str | None = None) -> str:
    buf = io.BytesIO()
    Image.new("RGB", size, colour).save(buf, kind)
    return f"data:{mime or 'image/' + kind.lower()};base64," + base64.b64encode(buf.getvalue()).decode()


def image(href: str, more: str = "", x=10, y=10, w=40, h=40) -> str:
    return f'<image x="{x}" y="{y}" width="{w}" height="{h}" xlink:href="{href}" {more}/>'


# --- embedded pictures ---------------------------------------------------------------------------------------------

@pytest.mark.parametrize("kind", ["PNG", "JPEG"])
def test_a_picture_in_a_data_uri_is_drawn_and_nothing_is_counted(kind):
    notes: dict = {}
    at = shown(image(uri(kind, (8, 8))), notes=notes)
    assert near(at(30, 30), RED, 12) and at(60, 30) == WHITE and notes == {}


def test_a_plain_href_works_too():
    at = shown(image(uri()).replace("xlink:href", "href"))
    assert near(at(30, 30), RED)


def test_a_picture_keeps_its_shape_in_the_middle_of_its_box():
    at = shown(image(uri(size=(4, 2))))  # 40 x 40 box, 2 : 1 picture: 40 x 20 from y 20
    assert at(30, 15) == WHITE and near(at(30, 30), RED) and at(30, 45) == WHITE


def test_preserve_aspect_ratio_none_stretches_and_min_min_goes_to_the_top():
    at = shown(image(uri(size=(4, 2)), 'preserveAspectRatio="none"'))
    assert near(at(30, 15), RED) and near(at(30, 45), RED)
    at = shown(image(uri(size=(4, 2)), 'preserveAspectRatio="xMidYMin meet"'))
    assert near(at(30, 15), RED) and at(30, 45) == WHITE
    at = shown(image(uri(size=(4, 2)), 'preserveAspectRatio="xMidYMax meet"'))
    assert at(30, 15) == WHITE and near(at(30, 45), RED)


def test_slice_fills_the_box_and_is_cut_to_it():
    at = shown(image(uri(size=(4, 2)), 'preserveAspectRatio="xMidYMid slice"'))  # 80 x 40 from x -10
    assert near(at(30, 15), RED) and at(5, 30) == WHITE and at(55, 30) == WHITE


def test_a_picture_takes_its_transform_and_opacity():
    at = shown(image(uri(size=(2, 2)), 'transform="translate(40,0)" opacity="0.5"'))
    assert at(30, 30) == WHITE and near(at(70, 30), (255, 128, 128), 4)


def test_a_picture_without_a_size_takes_its_own():
    at = shown(f'<image x="10" y="10" xlink:href="{uri(size=(20, 10))}"/>')
    assert near(at(28, 18), RED) and at(35, 18) == WHITE and at(28, 24) == WHITE


@pytest.mark.parametrize("href", [
    "logo.png", "file:///c:/windows/win.ini", "http://example.com/a.png", "",
    "data:image/png;base64,AAAA", "data:image/svg+xml;base64,PHN2Zy8+", "data:image/png,%89PNG", "data:image/png;base64,!!!",
    uri("BMP", mime="image/png"), uri("PNG", mime="image/gif")])
def test_anything_but_a_readable_data_picture_stays_out_and_is_named(href):
    notes: dict = {}
    ops = draw(image(href), notes=notes)
    assert not any(op[0] == "I" for op in ops) and notes == {"SVG embedded pictures left out": 1}


@pytest.mark.parametrize("size", ['width="50%" height="10"', 'width="10" height="50%"'])
def test_a_size_in_percent_is_named_not_read_as_units(size):
    notes: dict = {}
    ops = draw(f'<image {size} xlink:href="{uri()}"/>', notes=notes)
    assert not any(op[0] == "I" for op in ops) and notes == {"SVG embedded pictures left out": 1}


def test_a_tall_picture_is_centred_across():
    at = shown(image(uri(size=(2, 4))))  # 20 x 40 from x 20
    assert at(15, 30) == WHITE and near(at(30, 30), RED) and at(45, 30) == WHITE
    at = shown(image(uri(size=(2, 4)), 'preserveAspectRatio="xMaxYMid"'))
    assert at(25, 30) == WHITE and near(at(45, 30), RED)


def test_one_side_given_takes_the_other_from_the_picture():
    for side in ('height="20"', 'width="40"'):
        at = shown(f'<image x="10" y="10" {side} xlink:href="{uri(size=(20, 10))}"/>')
        assert near(at(45, 25), RED) and at(55, 25) == WHITE and at(45, 35) == WHITE


def test_a_huge_picture_is_not_decoded(monkeypatch):
    from bookport import limits

    monkeypatch.setattr(limits, "MAX_PIXELS", 100)
    notes: dict = {}
    assert not any(op[0] == "I" for op in draw(image(uri(size=(20, 20))), notes=notes))
    assert notes == {"SVG embedded pictures left out": 1}
    assert any(op[0] == "I" for op in draw(image(uri(size=(10, 10)))))


def test_a_picture_used_twice_is_embedded_once():
    href = uri(size=(8, 8))
    data = pdf.PdfOut().write([{"width": 100, "height": 100, "ops": draw(image(href) + image(href, x=55))}])
    assert data.count(b"/Subtype /Image") + data.count(b"/Subtype/Image") == 1


# --- clip paths ----------------------------------------------------------------------------------------------------

def clip(body: str, more: str = "") -> str:
    return f'<clipPath id="c" {more}>{body}</clipPath>'


FULL = '<rect width="100" height="100" fill="#ff0000" clip-path="url(#c)"/>'


@pytest.mark.parametrize("shape", [
    '<rect x="10" y="10" width="40" height="40"/>', '<circle cx="30" cy="30" r="20"/>',
    '<ellipse cx="30" cy="30" rx="20" ry="18"/>', '<polygon points="10,10 50,10 50,50 10,50"/>',
    '<path d="M10 10H50V50H10Z"/>'])
def test_each_plain_shape_clips(shape):
    notes: dict = {}
    at = shown(FULL, clip(shape), notes)
    assert at(30, 30) == RED and at(70, 70) == WHITE and notes == {}


def test_a_clip_given_in_style_applies_too():
    at = shown(FULL.replace('clip-path="url(#c)"', 'style="clip-path:url(#c)"'), clip('<rect width="40" height="40"/>'))
    assert at(20, 20) == RED and at(70, 70) == WHITE


def test_a_group_is_clipped_and_what_follows_is_not():
    at = shown('<g clip-path="url(#c)"><rect width="100" height="50" fill="#f00"/></g>'
               '<rect y="60" width="100" height="40" fill="#00f"/>', clip('<rect width="40" height="100"/>'))
    assert at(20, 20) == RED and at(60, 20) == WHITE and at(80, 80) == BLUE


def test_the_clip_follows_the_elements_transform_and_its_own():
    at = shown('<g transform="translate(50,0)">' + FULL + '</g>', clip('<rect width="20" height="20"/>', 'transform="translate(10,10)"'))
    assert at(70, 20) == RED and at(20, 20) == WHITE and at(55, 5) == WHITE


HOLED = '<path d="M10 10h60v60h-60z M25 25h30v30h-30z" clip-rule="evenodd"/>'


def test_clip_rule_evenodd_leaves_the_hole():
    at = shown(FULL, clip(HOLED))
    assert at(15, 15) == RED and at(40, 40) == WHITE
    at = shown(FULL, clip(HOLED.replace(' clip-rule="evenodd"', "")))
    assert at(40, 40) == RED  # nonzero, both outlines going the same way


def test_clip_rule_is_inherited_from_the_clip_path():
    at = shown(FULL, clip(HOLED.replace(' clip-rule="evenodd"', ""), 'clip-rule="evenodd"'))
    assert at(40, 40) == WHITE


def test_object_bounding_box_units():
    defs = clip('<rect width="0.5" height="1"/>', 'clipPathUnits="objectBoundingBox"')
    at = shown('<rect x="20" y="20" width="60" height="60" fill="#f00" clip-path="url(#c)"/>', defs)
    assert at(30, 50) == RED and at(60, 50) == WHITE
    at = shown('<g clip-path="url(#c)"><rect x="20" y="20" width="20" height="20" fill="#f00"/>'
               '<circle cx="70" cy="30" r="10" fill="#f00"/></g>', defs)
    assert at(25, 30) == RED and at(70, 30) == WHITE  # the group's box is 20..80


def test_two_shapes_clip_to_their_union():
    two = '<rect x="10" y="10" width="20" height="60"/><rect x="50" y="10" width="20" height="60"/>'
    at = shown(FULL, clip(two))
    assert at(20, 30) == RED and at(60, 30) == RED and at(40, 30) == WHITE
    over = '<rect width="40" height="40"/><circle cx="40" cy="40" r="20"/>'  # both go round the same way
    at = shown(FULL, clip(over))
    assert at(35, 35) == RED and at(10, 10) == RED and at(50, 50) == RED


def test_shapes_apart_clip_to_both_whichever_way_they_go():
    notes: dict = {}
    other = '<rect width="30" height="30"/><polygon points="50,50 50,90 90,90 90,50"/>'
    at = shown(FULL, clip(other), notes)
    assert at(10, 10) == RED and at(70, 70) == RED and at(40, 40) == WHITE and notes == {}


def test_overlapping_shapes_that_would_cancel_are_named_not_guessed():
    notes: dict = {}
    at = shown(FULL, clip('<rect width="40" height="40"/><polygon points="20,20 20,60 60,60 60,20"/>'), notes)
    assert notes == {"SVG clip paths left out": 1} and at(30, 30) == RED and at(80, 80) == RED


def test_an_empty_clip_path_hides_and_a_missing_one_does_not():
    notes: dict = {}
    assert shown(FULL, clip(""), notes)(30, 30) == WHITE and notes == {}
    assert shown(FULL, "", notes)(30, 30) == RED and notes == {"SVG clip paths left out": 1}


@pytest.mark.parametrize("body", ['<text x="1" y="9">A</text>', '<rect width="9" height="9" clip-path="url(#c)"/>'])
def test_clip_paths_of_more_than_plain_shapes_are_named(body):
    notes: dict = {}
    assert shown(FULL, clip(body), notes)(30, 30) == RED and notes == {"SVG clip paths left out": 1}


def test_a_clip_path_through_use():
    defs = '<rect id="s" width="40" height="40"/>' + clip('<use xlink:href="#s" x="10"/>')
    at = shown(FULL, defs)
    assert at(45, 20) == RED and at(5, 20) == WHITE


def test_masks_and_filters_stay_named_and_the_shape_is_drawn():
    notes: dict = {}
    at = shown('<rect width="50" height="50" fill="#f00" mask="url(#m)"/><rect x="60" width="20" height="20" filter="url(#f)"/>',
               notes=notes)
    assert notes == {"SVG masks and filters left out": 2} and at(20, 20) == RED


def test_the_clip_budget_is_kept(monkeypatch):
    monkeypatch.setattr(svg, "MAX_CLIP_SEGMENTS", 12)
    notes: dict = {}
    draw(FULL * 4, clip('<rect width="40" height="40"/>'), notes)
    assert notes == {"SVG clip paths left out": 2}


# --- gradients -----------------------------------------------------------------------------------------------------

def linear(more: str = "", stops: str = '<stop offset="0" stop-color="#f00"/><stop offset="1" stop-color="#00f"/>') -> str:
    return f'<linearGradient id="g" {more}>{stops}</linearGradient>'


BAR = '<rect x="10" y="10" width="80" height="40" fill="url(#g)"/>'


def test_a_linear_gradient_runs_across_its_box():
    notes: dict = {}
    at = shown(BAR, linear(), notes)
    assert near(at(11, 30), RED, 12) and near(at(89, 30), BLUE, 12) and near(at(50, 30), (128, 0, 128))
    assert at(5, 30) == WHITE and at(50, 55) == WHITE and notes == {}


def test_gradient_vector_and_percentages():
    at = shown(BAR, linear('x2="0" y2="100%"'))
    assert near(at(50, 11), RED, 14) and near(at(50, 49), BLUE, 14) and at(11, 30) == at(89, 30)


def test_gradient_transform_and_user_space():
    at = shown(BAR, linear('gradientTransform="rotate(90)"'))
    assert near(at(50, 11), RED, 14) and near(at(50, 49), BLUE, 14)
    at = shown(BAR, linear('gradientUnits="userSpaceOnUse" x1="10" x2="50"'))
    assert near(at(11, 30), RED, 12) and near(at(70, 30), BLUE, 3)
    at = shown(BAR, linear('gradientUnits="userSpaceOnUse" x1="0" x2="20" gradientTransform="translate(40)"'))
    assert near(at(30, 30), RED, 3) and near(at(70, 30), BLUE, 3)


def test_hard_stops_keep_their_order():
    at = shown(BAR, linear('', '<stop offset="0" stop-color="#f00"/><stop offset="50%" stop-color="#f00"/>'
                           '<stop offset="50%" style="stop-color:#000"/><stop offset="1" stop-color="#000"/>'))
    assert at(40, 30) == RED and near(at(60, 30), BLACK)


def test_a_radial_gradient_and_its_focus():
    defs = '<radialGradient id="g"><stop offset="0" stop-color="#f00"/><stop offset="1" stop-color="#00f"/></radialGradient>'
    at = shown(BAR, defs)
    assert near(at(50, 30), RED, 16) and near(at(12, 30), BLUE, 20) and near(at(88, 30), BLUE, 20)
    moved = shown(BAR, defs.replace('id="g"', 'id="g" fx="0.25"'))
    assert near(moved(30, 30), RED, 16) and not near(moved(50, 30), RED, 40)


def test_stops_and_attributes_come_from_the_gradient_referred_to():
    defs = linear().replace('id="g"', 'id="base"') + '<linearGradient id="g" xlink:href="#base" x2="0" y2="1"/>'
    at = shown(BAR, defs)
    assert near(at(50, 11), RED, 14) and near(at(50, 49), BLUE, 14)


def test_a_reference_loop_ends():
    defs = '<linearGradient id="g" xlink:href="#h"/><linearGradient id="h" xlink:href="#g"/>'
    assert shown(BAR, defs)(50, 30) == BLACK


def test_a_shape_with_a_gradient_keeps_its_stroke_and_opacity():
    at = shown(BAR.replace("/>", ' stroke="#008000" stroke-width="6" fill-opacity="0.5"/>'), linear())
    assert near(at(10, 30), GREEN) and near(at(50, 30), (191, 128, 191))


def test_one_colour_and_no_box_need_no_shading():
    assert not any(op[0] == "SH" for op in draw(BAR, linear('', '<stop offset="0" stop-color="#f00"/>')))
    notes: dict = {}
    ops = draw('<line x1="0" y1="5" x2="50" y2="5" fill="url(#g)"/>', linear(), notes)
    assert not any(op[0] == "SH" or op[0] == "PATH" and op[2] for op in ops)


def test_what_a_gradient_cannot_say_is_named():
    notes: dict = {}
    draw(BAR, linear('spreadMethod="reflect"'), notes)
    assert notes == {"SVG repeating gradients painted once": 1}
    notes = {}
    draw(BAR, linear('', '<stop offset="0" stop-color="#f00"/><stop offset="1" stop-color="#f00" stop-opacity="0"/>'), notes)
    assert notes == {"SVG gradients that fade painted at one opacity": 1}
    notes = {}
    draw(BAR.replace('fill="url(#g)"', 'fill="none" stroke="url(#g)"'), linear(), notes)
    assert notes == {"SVG gradient strokes and text painted in one colour": 1}


@pytest.mark.parametrize("bad", [
    'gradientTransform="scale(0)"', 'x1="1" x2="1"', 'gradientTransform="nonsense(("', 'x1="abc"'])
def test_damaged_gradients_still_draw(bad):
    pixels(draw(BAR, linear(bad)))


@pytest.mark.parametrize("text", [
    '<image width="-1" height="5" xlink:href="' + uri() + '"/>', '<image width="50%" height="5" xlink:href="' + uri() + '"/>',
    '<rect width="9" height="9" clip-path="url(#"/>', '<rect width="9" height="9" clip-path="url(#c)"/>'])
def test_damaged_input_never_raises(text):
    pixels(draw(text, clip('<path d="M" transform="matrix(0 0 0 0 0 0)"/>')))
