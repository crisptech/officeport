"""PowerPoint 97-2003 presentations (.ppt): officeport.ppt, written from [MS-PPT] and [MS-ODRAW] (M16 16f)."""

from __future__ import annotations

import io
import struct

import pypdfium2 as pdfium
import pytest
from PIL import Image
from pptmake import PptMake, cf, group, pf, points, rec, segments, sp, text_box

import officeport
from officeport import ppt
from officeport.errors import OfficeportError
from officeport.pptx import A, P, R


def deck(tmp_path, m: PptMake, name: str = "d.ppt", damage=None):
    p = tmp_path / name
    m.write(p, damage)
    return ppt.PptDeck(p)


def slide_xml(d, k: int = 0):
    return d.xml(d.slides[k])


def texts(root) -> list:
    return ["".join(t.text or "" for t in p.iter(A + "t")) for p in root.iter(A + "p")]


def test_the_slide_size_comes_from_the_document_atom(tmp_path):
    m = PptMake(width=7680, height=4320)
    m.slide([])
    d = deck(tmp_path, m)
    assert (d.width, d.height) == (960.0, 540.0)


def test_slides_come_in_the_slide_list_order_and_a_hidden_one_is_left_out(tmp_path):
    m = PptMake()
    for word in ("one", "two", "three"):
        m.slide([sp(202, (100, 100, 2000, 600), text=text_box(word))], hidden=word == "two")
    p = tmp_path / "h.ppt"
    m.write(p)
    pages, _painter = ppt.layout(p)
    assert len(pages) == 2
    d = ppt.PptDeck(p)
    assert [texts(slide_xml(d, k))[0] for k in range(3)] == ["one", "two", "three"]
    assert slide_xml(d, 1).get("show") == "0"


def test_text_comes_from_chars_and_bytes_atoms_with_paragraphs_and_line_breaks(tmp_path):
    m = PptMake()
    m.slide([sp(202, (0, 0, 3000, 1000), text=text_box("first\rsecond\x0bline", chars=True)),
             sp(202, (0, 1000, 3000, 2000), text=text_box("bytes text", chars=False))])
    root = slide_xml(deck(tmp_path, m))
    assert texts(root) == ["first", "secondline", "bytes text"]
    assert len(list(root.iter(A + "br"))) == 1


def test_character_runs_set_bold_size_colour_and_font(tmp_path):
    m = PptMake(fonts=("Arial", "Georgia"))
    runs = [(4, cf(0x1 | 0x10000 | 0x20000 | 0x40000, struct.pack("<HHH", 1, 1, 24) + bytes.fromhex("112233fe"))),
            (5, cf(0))]
    m.slide([sp(202, (0, 0, 3000, 1000), text=text_box("Boldrest", cfs=runs))])
    rprs = list(slide_xml(deck(tmp_path, m)).iter(A + "rPr"))
    assert rprs[0].get("b") == "1" and rprs[0].get("sz") == "2400"
    assert rprs[0].find(A + "latin").get("typeface") == "Georgia"
    assert rprs[0].find(A + "solidFill/" + A + "srgbClr").get("val") == "112233"
    assert rprs[1].get("b") == "0" and rprs[1].get("sz") == "1800"  # the master's "other" style: 18 pt


def test_a_title_placeholder_takes_the_masters_title_size(tmp_path):
    m = PptMake()
    m.slide([sp(1, (0, 0, 3000, 1000), text=text_box("Title", ttype=0), placeholder=13)])
    rpr = next(slide_xml(deck(tmp_path, m)).iter(A + "rPr"))
    assert rpr.get("sz") == "4400"


def test_a_scheme_colour_index_takes_the_slides_scheme(tmp_path):
    m = PptMake()
    m.slide([sp(1, (0, 0, 1000, 1000), props={0x0181: 0x08000005, 0x01BF: 0x00100010})])
    fill = slide_xml(deck(tmp_path, m)).find(".//" + P + "spPr/" + A + "solidFill/" + A + "srgbClr")
    assert fill.get("val") == "333399"


def test_a_bullet_with_room_hangs_and_one_without_room_sits_right_before_the_text(tmp_path):
    m = PptMake()
    bullet = pf(0x1 | 0x80 | 0x100 | 0x400, struct.pack("<HHhh", 1, 0x2022, 216, 0))
    tight = pf(0x1 | 0x80 | 0x100 | 0x400, struct.pack("<HHhh", 1, 0x2013, 0, 0))
    m.slide([sp(202, (0, 0, 4000, 1000), text=text_box("hangs", pfs=[(6, 0, bullet)])),
             sp(202, (0, 1000, 4000, 2000), text=text_box("tight", pfs=[(6, 0, tight)]))])
    ps = list(slide_xml(deck(tmp_path, m)).iter(A + "p"))
    hang = ps[0].find(A + "pPr")
    assert hang.find(A + "buChar").get("char") == "•"
    assert hang.get("marL") == str(int(216 * ppt.UNIT)) and hang.get("indent") == str(-int(216 * ppt.UNIT))
    assert ps[1].find(A + "pPr/" + A + "buNone") is not None
    assert texts([ps[1]][0]) == ["–tight"]


def test_the_ruler_sets_a_levels_margins(tmp_path):
    m = PptMake()
    ruler = struct.pack("<I", 0x8 | 0x100) + struct.pack("<hh", 288, 72)
    m.slide([sp(202, (0, 0, 4000, 1000), text=text_box("ruled", ruler=ruler))])
    ppr = next(slide_xml(deck(tmp_path, m)).iter(A + "pPr"))
    assert ppr.get("marL") == str(int(288 * ppt.UNIT)) and ppr.get("indent") == str(int(-216 * ppt.UNIT))


def test_shape_types_flips_and_a_quarter_turn_swap_the_box(tmp_path):
    m = PptMake()
    m.slide([sp(3, (0, 0, 1152, 576), flags=0xA00 | 0x40),
             sp(1, (0, 0, 1152, 576), props={0x0004: 90 << 16})])
    shapes = slide_xml(deck(tmp_path, m)).findall(".//" + P + "sp")
    assert shapes[0].find(".//" + A + "prstGeom").get("prst") == "ellipse"
    assert shapes[0].find(".//" + A + "xfrm").get("flipH") == "1"
    x = shapes[1].find(".//" + A + "xfrm")
    ext, off = x.find(A + "ext"), x.find(A + "off")
    assert x.get("rot") == "5400000"
    assert (int(ext.get("cx")), int(ext.get("cy"))) == (int(576 * ppt.UNIT), int(1152 * ppt.UNIT))
    assert int(off.get("x")) == int(288 * ppt.UNIT)


def test_a_group_keeps_its_child_coordinates(tmp_path):
    m = PptMake()
    m.slide([group((576, 576, 1728, 1152), (0, 0, 100, 50), sp(1, child=(0, 0, 50, 50), flags=0xA02))])
    g = slide_xml(deck(tmp_path, m)).find(".//" + P + "grpSp")
    x = g.find(P + "grpSpPr/" + A + "xfrm")
    assert x.find(A + "chExt").get("cx") == "100" and x.find(A + "chExt").get("cy") == "50"
    child = g.find(P + "sp/" + P + "spPr/" + A + "xfrm/" + A + "ext")
    assert child.get("cx") == "50"


def test_fill_and_line_bits_count_only_with_their_use_bits(tmp_path):
    m = PptMake()
    # fFilled off with its fUse bit: no fill; a geometry flag word with fLineOK off but no fUse bit: the line stays
    m.slide([sp(1, (0, 0, 1000, 1000), props={0x01BF: 0x00100000, 0x017F: 0x00001001, 0x01FF: 0x00080008})])
    sp_pr = slide_xml(deck(tmp_path, m)).find(".//" + P + "spPr")
    assert sp_pr.find(A + "noFill") is not None
    assert sp_pr.find(A + "ln/" + A + "solidFill") is not None


def test_drawn_shapes_read_header_less_vertex_arrays_and_an_empty_geometry_box(tmp_path):
    m = PptMake()
    verts = points([(0, 0), (1000, 0), (1000, 500)])
    segs = segments([0x4000, 0x0002, 0x6001, 0x8000])
    m.slide([sp(0, (0, 0, 1000, 500), props={0x0142: 0, 0x0143: 0, 0x0145: ("header_less", verts), 0x0146: segs})])
    geom = slide_xml(deck(tmp_path, m)).find(".//" + A + "custGeom")
    path = geom.find(".//" + A + "path")
    assert (path.get("w"), path.get("h")) == ("1000", "500")
    assert [e.tag.split("}")[1] for e in path] == ["moveTo", "lnTo", "lnTo", "close"]


def png_bytes() -> bytes:
    b = io.BytesIO()
    Image.new("RGB", (4, 3), "red").save(b, "PNG")
    return b.getvalue()


def test_a_picture_comes_from_the_pictures_stream_and_a_dib_gets_a_bitmap_header(tmp_path):
    m = PptMake()
    one = m.png(png_bytes())
    b = io.BytesIO()
    Image.new("RGB", (2, 2), "blue").save(b, "BMP")
    two = m.dib(b.getvalue()[14:])
    m.slide([sp(75, (0, 0, 576, 576), props={0x4104 & 0x3FFF: one}),
             sp(75, (576, 0, 1152, 576), props={0x0104: two})])
    d = deck(tmp_path, m)
    pics = slide_xml(d).findall(".//" + P + "pic")
    assert len(pics) == 2
    parts = [d.rels(d.slides[0])[p.find(".//" + A + "blip").get(R + "embed")][1] for p in pics]
    assert Image.open(io.BytesIO(d.blobs[parts[0]])).size == (4, 3)
    assert d.blobs[parts[1]][:2] == b"BM" and Image.open(io.BytesIO(d.blobs[parts[1]])).size == (2, 2)


def test_a_slide_number_field_shows_the_slides_number(tmp_path):
    m = PptMake()
    for _ in range(2):
        m.slide([sp(202, (0, 0, 2000, 500), text=text_box("Page *", fields=[(0x0FD8, 5)]))])
    d = deck(tmp_path, m)
    assert texts(slide_xml(d, 1)) == ["Page 2"]


def test_the_masters_footer_shows_on_slides_when_the_footers_say_so(tmp_path):
    m = PptMake()
    m.master_shapes = [sp(1, (100, 4000, 3000, 4300), placeholder=9, text=text_box("*", fields=[(0x0FFA, 0)])),
                       sp(1, (0, 0, 5760, 1000), placeholder=1, text=text_box("Click to edit", ttype=0))]
    m.footer(0x20, "Crisp footer")
    m.slide([])
    d = deck(tmp_path, m)
    assert texts(slide_xml(d)) == ["Crisp footer"]
    master = d.xml(next(iter(d.masters.values())).part)
    assert texts(master) == []  # the master's placeholders are prompts, not drawn


def test_an_encrypted_presentation_is_refused(tmp_path):
    m = PptMake()
    m.current_token = 0xF3D1C4DF
    m.slide([])
    with pytest.raises(OfficeportError, match="encrypted"):
        deck(tmp_path, m)


def test_a_looping_edit_chain_and_an_object_past_the_end_do_not_hang_or_crash(tmp_path):
    m = PptMake()
    m.slide([sp(202, (0, 0, 2000, 500), text=text_box("x"))])
    d = deck(tmp_path, m, "loop.ppt", damage="edit_loop")
    assert len(d.slides) == 1
    d = deck(tmp_path, m, "past.ppt", damage="slide_offset")
    assert d.slides == [] and d.unsupported["slides missing from the file"] == 1


def test_convert_draws_a_ppt_as_a_pdf_with_its_text(tmp_path):
    m = PptMake()
    m.slide([sp(202, (576, 576, 4000, 1200), text=text_box("Crisp slide text"))])
    m.slide([sp(3, (576, 576, 2000, 2000), props={0x0181: 0x0000FF, 0x01BF: 0x00100010})])
    src = tmp_path / "deck.ppt"
    m.write(src)
    for kind in ("ppt", "pps", "pot"):
        target = tmp_path / f"out-{kind}.pdf"
        report = officeport.convert(src, target, kind=kind)
        assert report["pages"] == 2
        pdf = pdfium.PdfDocument(target)
        try:
            assert len(pdf) == 2 and tuple(round(v) for v in pdf[0].get_size()) == (720, 540)
            assert "Crisp slide text" in pdf[0].get_textpage().get_text_range()
        finally:
            pdf.close()


def test_a_style_record_cut_short_leaves_the_text_plain(tmp_path):
    m = PptMake()
    bad = rec(0x0F9F, struct.pack("<I", 4)) + rec(0x0FA0, "abc".encode("utf-16-le")) + rec(0x0FA1, b"\x04\x00\x00\x00\x00\x00\xff\xff")
    m.slide([sp(202, (0, 0, 2000, 500), text=bad)])
    src = tmp_path / "bad.ppt"
    m.write(src)
    assert officeport.convert(src, tmp_path / "bad.pdf")["pages"] == 1


def test_text_outside_placeholders_takes_the_documents_style_and_the_masters_typeface(tmp_path):
    from pptmake import master_style
    m = PptMake(fonts=("Calibri", "Arial"))
    m.master_styles = [master_style(4, [(pf(0x1000, struct.pack("<h", 100)), cf(0x10000 | 0x20000, struct.pack("<HH", 0, 18)))])]
    m.document_styles = [master_style(4, [(pf(0x1000, struct.pack("<h", 91)), cf(0x10000 | 0x20000, struct.pack("<HH", 1, 12)))])]
    m.slide([sp(202, (0, 0, 3000, 1000), text=text_box("box text")),
             sp(1, (0, 1000, 3000, 2000), text=text_box("placeholder text", ttype=4), placeholder=14)])
    ps = list(slide_xml(deck(tmp_path, m)).iter(A + "p"))
    box_rpr, ph_rpr = ps[0].find(A + "r/" + A + "rPr"), ps[1].find(A + "r/" + A + "rPr")
    assert box_rpr.get("sz") == "1200" and box_rpr.find(A + "latin").get("typeface") == "Calibri"
    assert ps[0].find(A + "pPr/" + A + "lnSpc/" + A + "spcPct").get("val") == "91000"
    assert ph_rpr.get("sz") == "1800" and ps[1].find(A + "pPr/" + A + "lnSpc/" + A + "spcPct").get("val") == "100000"


def test_text_turned_back_against_a_quarter_turn_stands_upright(tmp_path):
    m = PptMake()
    # a shape turned 90 degrees whose text is turned 270 (cdirFont 3): the insets cut the text area from the unturned
    # shape (an inch square), here 2.5 inches wide and a quarter inch high once upright
    props = {0x0004: 90 << 16, 0x0089: 3, 0x0081: -int(0.75 * 914400), 0x0083: -int(0.75 * 914400),
             0x0082: int(0.375 * 914400), 0x0084: int(0.375 * 914400)}
    m.slide([sp(1, (576, 576, 1152, 1152), props=props, text=text_box("upright"))])
    shapes = slide_xml(deck(tmp_path, m)).findall(P + "cSld/" + P + "spTree/" + P + "sp")
    assert shapes[0].find(P + "txBody") is None and shapes[1].find(P + "txBody") is not None
    x = shapes[1].find(".//" + A + "xfrm")
    assert x.get("rot") is None
    assert int(x.find(A + "ext").get("cx")) == int(2.5 * 914400) and int(x.find(A + "ext").get("cy")) == 914400 // 4


@pytest.mark.parametrize(("turned", "back", "upright"), [(180, 2, True), (270, 1, True), (180, 1, False), (180, 0, False)])
def test_text_is_turned_back_only_when_it_ends_upright(tmp_path, turned, back, upright):
    m = PptMake()
    m.slide([sp(1, (576, 576, 1152, 1152), props={0x0004: turned << 16, 0x0089: back}, text=text_box("upright"))])
    shapes = slide_xml(deck(tmp_path, m)).findall(P + "cSld/" + P + "spTree/" + P + "sp")
    held = [s for s in shapes if s.find(P + "txBody") is not None]
    assert len(held) == 1 and (held[0].find(".//" + A + "xfrm").get("rot") is None) is upright


def test_a_missing_serif_font_stands_in_as_a_serif(tmp_path):
    m = PptMake(fonts=("Arial", ("Crisp Nonexistent Face", 0x12)))
    m.slide([sp(202, (0, 0, 3000, 1000), text=text_box("serif", cfs=[(6, cf(0x10000, struct.pack("<H", 1)))]))])
    src = tmp_path / "serif.ppt"
    m.write(src)
    _pages, painter = ppt.layout(src)
    assert painter.engine.fonts.table["Crisp Nonexistent Face"]["family"] == "roman"
    assert painter.engine.fonts.missing["Crisp Nonexistent Face"] == "Times New Roman"


@pytest.mark.parametrize(("props", "effects"), [
    ({0x013F: 0x40004}, [("grayscl", {})]),  # fUsefPictureGray + fPictureGray (LibreOffice's copy of deck 008)
    ({0x013F: 0x20002}, [("biLevel", {"thresh": "50000"})]),
    ({0x013F: 0x00004}, []),  # the flag without its "use" bit says nothing
    ({0x0108: 0x4CCC, 0x0109: 0x596A}, [("lum", {"bright": "70000", "contrast": "-70000"})]),  # washout, deck 017
    ({0x0108: 0x20000}, [("lum", {"bright": "0", "contrast": "50000"})]),  # contrast doubled
    ({0x0108: 0x10000, 0x0109: 0}, []),  # the defaults
])
def test_a_pictures_colour_effects_come_from_its_blip_properties(tmp_path, props, effects):
    m = PptMake()
    pib = m.png(png_bytes())
    m.slide([sp(75, (0, 0, 576, 576), props={0x0104: pib, **props})])
    blip = slide_xml(deck(tmp_path, m)).find(".//" + A + "blip")
    assert [(e.tag.split("}")[1], dict(e.attrib)) for e in blip] == effects


def test_a_grayscale_ppt_picture_is_grey_in_the_pdf(tmp_path):
    m = PptMake()
    pib = m.png(png_bytes())
    m.slide([sp(75, (0, 0, 5760, 4320), props={0x0104: pib, 0x013F: 0x40004})])
    m.write(tmp_path / "d.ppt")
    officeport.convert(tmp_path / "d.ppt", tmp_path / "d.pdf")
    r, g, b = pdfium.PdfDocument(str(tmp_path / "d.pdf"))[0].render(scale=0.25).to_pil().convert("RGB").getpixel((20, 20))
    assert r == g == b, (r, g, b)
