"""Text frames (Word's framePr): paragraphs that stand out of the flow, read from .docx, .doc and .rtf, laid out, and written
as frames again; and objects anchored where the text isn't the page's own: in a cell, in a frame, in a text box."""

from __future__ import annotations

import re
import struct
import zipfile

import pytest
from docmake import DocMake, sprm
from fixtures import SECTION, para, write_docx

import officeport
from officeport import docx, layout
from officeport.model import Paragraph

RIGHT, FOOT = 595.3 - 72, 841.9 - 72
TIGHT = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'


def drawn(path) -> list:
    pages, _engine = layout.layout(officeport.read_document(path))
    return pages


def words(page: dict) -> dict:
    """text -> (x, baseline) of the text operations on a page."""
    return {"".join(op[6]): (op[1], op[2]) for op in page["ops"] if op[0] == "T"}


def framed(attrs: str, text: str = "Frame", more: str = "") -> str:
    return para(text, f"<w:framePr {attrs}/>{TIGHT}{more}")


def page_of(tmp_path, body: str, **extra) -> dict:
    return words(drawn(write_docx(tmp_path / "a.docx", body, **extra))[0])


def test_a_frame_stands_where_it_says_and_the_text_after_it_does_not_move(tmp_path):
    plain = page_of(tmp_path, para("Above", TIGHT) + para("Below", TIGHT))
    at = page_of(tmp_path, para("Above", TIGHT) + framed('w:w="2000" w:wrap="none" w:vAnchor="text" w:hAnchor="margin" w:x="4000" w:y="200"')
                 + para("Below", TIGHT))
    assert at["Above"] == plain["Above"] and at["Below"] == plain["Below"]
    assert at["Frame"][0] == pytest.approx(72 + 200, abs=0.1)
    assert at["Frame"][1] == pytest.approx(plain["Below"][1] + 10, abs=0.1)  # y counts from the paragraph it is anchored to
    page = page_of(tmp_path, framed('w:w="2000" w:vAnchor="page" w:hAnchor="page" w:x="1000" w:y="600"') + para("Below", TIGHT))
    assert page["Frame"][0] == pytest.approx(50, abs=0.1) and page["Frame"][1] == pytest.approx(30 + 10, abs=1.5)


def test_a_frame_without_a_width_is_as_wide_as_its_text(tmp_path):
    for align, end in (("right", RIGHT), ("center", None)):
        at = page_of(tmp_path, framed(f'w:wrap="none" w:vAnchor="text" w:hAnchor="margin" w:xAlign="{align}" w:y="1"', "7") + para("Below"))
        assert at["7"][0] == pytest.approx(end - 6.67 if end else (72 + RIGHT) / 2 - 3.34, abs=0.1)


def test_a_height_is_the_least_one_unless_it_is_exact(tmp_path):
    foot = 'w:w="4000" w:hAnchor="margin" w:yAlign="bottom"'
    alone = page_of(tmp_path, framed(foot) + para("Below"))["Frame"][1]
    low = page_of(tmp_path, framed(foot + ' w:h="200"') + para("Below"))["Frame"][1]
    tall = page_of(tmp_path, framed(foot + ' w:h="800"') + para("Below"))["Frame"][1]
    exact = page_of(tmp_path, framed(foot + ' w:h="200" w:hRule="exact"') + para("Below"))["Frame"][1]
    assert low == pytest.approx(alone, abs=0.01)  # its one line of 12 pt is taller than 10 pt already
    assert tall == pytest.approx(alone - 28, abs=0.01) and exact == pytest.approx(alone + 2, abs=0.01)


def test_a_frame_keeps_to_the_margins_of_its_own_section(tmp_path):
    first = SECTION.replace('w:bottom="1440"', 'w:bottom="2880"')
    low = 'w:w="4000" w:hAnchor="margin" w:yAlign="bottom"'
    body = f'<w:p><w:pPr>{first}</w:pPr><w:r><w:t>First</w:t></w:r></w:p>' + framed(low) + para("Below")
    last = SECTION.replace("<w:sectPr>", '<w:sectPr><w:type w:val="continuous"/>')
    at = page_of(tmp_path, body, section=last)
    alone = page_of(tmp_path, framed(low) + para("Below"))
    assert at["Frame"][1] == pytest.approx(alone["Frame"][1], abs=0.01)  # the page's own bottom margin is 72 pt higher


def test_neighbours_with_the_same_frame_share_it_and_others_do_not(tmp_path):
    one, two = (f'w:w="2000" w:wrap="none" w:vAnchor="text" w:hAnchor="margin" w:x="{x}" w:y="1"' for x in (1000, 5000))
    path = write_docx(tmp_path / "a.docx", framed(one, "First") + framed(one, "Second") + framed(two, "Third") + para("Below"))
    doc = docx.read(path)
    frames = [i.data for b in doc.blocks if isinstance(b, Paragraph) for i in b.items if i.kind == "anchor"]
    assert [["".join(i.text for i in b.items) for b in f.blocks] for f in frames] == [["First", "Second"], ["Third"]]
    assert not any("frame" in b.pp for f in frames for b in f.blocks) and not doc.unsupported
    at = words(drawn(path)[0])
    assert at["Second"][1] == pytest.approx(at["First"][1] + 12, abs=0.01) and at["Third"][0] == pytest.approx(72 + 250, abs=0.1)


def test_a_frame_that_ends_a_section_keeps_the_section(tmp_path):
    wide = SECTION.replace('w:w="11906"', 'w:w="16000"')
    body = para("One") + f'<w:p><w:pPr><w:framePr w:w="2000" w:hAnchor="margin" w:x="1" w:y="1"/>{wide}</w:pPr><w:r><w:t>Frame</w:t></w:r></w:p>' \
        + para("Two")
    pages = drawn(write_docx(tmp_path / "a.docx", body))
    assert [round(p["width"]) for p in pages] == [800, 595] and "Frame" in words(pages[0]) and "Two" in words(pages[1])


def test_text_goes_below_a_wide_frame_with_nothing_beside_it(tmp_path):
    wide = 'w:w="9000" w:h="1000" w:hRule="exact" w:vAnchor="text" w:hAnchor="margin" w:x="1" w:y="1"'
    plain = page_of(tmp_path, para("Below", TIGHT))["Below"][1]
    assert page_of(tmp_path, framed(wide + ' w:wrap="notBeside"') + para("Below", TIGHT))["Below"][1] == pytest.approx(plain + 50, abs=0.2)
    assert page_of(tmp_path, framed(wide + ' w:wrap="none"') + para("Below", TIGHT))["Below"][1] == pytest.approx(plain, abs=0.01)


SHAPE = ('<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">'
         '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" '
         'layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{x}</wp:posOffset>'
         '</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>{y}</wp:posOffset></wp:positionV><wp:extent cx="635000" '
         'cy="254000"/><wp:wrapNone/><wp:docPr id="1" name="s"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
         '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp '
         'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:xfrm><a:off x="0" y="0"/>'
         '<a:ext cx="635000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{fill}"/>'
         '</a:solidFill></wps:spPr>{text}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic>'
         '</wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>')


def shape(x: float, y: float, fill: str = "FF0000", text: str = "") -> str:
    held = f"<wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx>" if text else ""
    return SHAPE.format(x=round(x * 12700), y=round(y * 12700), fill=fill, text=held)


def filled(page: dict, fill: str) -> tuple:
    """The left and top of what is filled with a colour."""
    for op in page["ops"]:
        if op[0] == "PATH" and op[2] == fill:
            points = [(seg[k], seg[k + 1]) for seg in op[1] for k in range(1, len(seg) - 1, 2)]
            return min(p[0] for p in points), min(p[1] for p in points)
        if op[0] == "R" and op[5] == fill:
            return op[1], op[2]
    raise AssertionError(f"nothing is filled with {fill}")


def anchored(text: str, drawing: str, ppr: str = TIGHT) -> str:
    return f"<w:p><w:pPr>{ppr}</w:pPr>{drawing}<w:r><w:t>{text}</w:t></w:r></w:p>"


def test_an_object_anchored_in_a_frame_is_drawn_from_the_frames_corner(tmp_path):
    attrs = '<w:framePr w:w="3000" w:wrap="none" w:vAnchor="page" w:hAnchor="page" w:x="2000" w:y="4000"/>'
    body = framed(attrs[11:-2], "First") + anchored("Frame", shape(5, -3), attrs + TIGHT) + para("Below")
    page = drawn(write_docx(tmp_path / "a.docx", body))[0]
    assert filled(page, "FF0000") == pytest.approx((100 + 5, 200 + 12 - 3), abs=0.05)


def test_an_object_anchored_in_a_text_box_is_drawn_from_the_boxs_corner(tmp_path):
    body = anchored("Body", shape(100, 50, "00FF00", anchored("Inner", shape(4, 2))))
    page = drawn(write_docx(tmp_path / "a.docx", body))[0]
    x, y = filled(page, "00FF00")
    assert filled(page, "FF0000") == pytest.approx((x + 4, y + 2), abs=0.05)


def test_an_object_anchored_in_a_cell_is_drawn_from_the_cells_text(tmp_path):
    def cell(content: str, props: str = "") -> str:
        return f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>{props}</w:tcPr>{content}</w:tc>'

    inner = f'<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr>{cell(anchored("Deep", shape(3, 1, "0000FF")))}</w:tr></w:tbl>'
    body = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>' + cell(para("A") * 6 + inner + para("z"))
            + cell(para("Up", TIGHT) + anchored("Low", shape(10, 5)), '<w:vAlign w:val="bottom"/>') + "</w:tr></w:tbl>" + para("after"))
    page = drawn(write_docx(tmp_path / "a.docx", body))[0]
    at = words(page)
    x, y = filled(page, "FF0000")
    assert x == pytest.approx(at["Low"][0] + 10, abs=0.05)
    down = page_of(tmp_path, para("Up", TIGHT))["Up"][1] - 72  # from the top of such a line to its baseline
    assert y == pytest.approx(at["Low"][1] - down + 5, abs=0.05)
    deep = filled(page, "0000FF")
    assert deep[0] == pytest.approx(at["Deep"][0] + 3, abs=0.05) and at["Deep"][1] - 12 < deep[1] < at["Deep"][1]


def test_a_cells_object_moves_with_the_cells_text(tmp_path):
    def body(valign: str) -> str:
        return ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="2000"/></w:trPr><w:tc><w:tcPr>'
                f'<w:tcW w:w="3000" w:type="dxa"/><w:vAlign w:val="{valign}"/></w:tcPr>{anchored("Low", shape(0, 0))}</w:tc></w:tr></w:tbl>' + para("x"))

    tops = [filled(drawn(write_docx(tmp_path / "a.docx", body(v)))[0], "FF0000")[1] for v in ("top", "center", "bottom")]
    assert tops[1] - tops[0] == pytest.approx(44, abs=0.05) and tops[2] - tops[0] == pytest.approx(88, abs=0.05)


def test_an_old_word_file_has_the_same_frames(tmp_path):
    d = DocMake()
    d.para("Frame", papx=sprm(0x261B, b"\x90") + sprm(0x8418, struct.pack("<h", 2000)) + sprm(0x8419, struct.pack("<h", 4000))
           + sprm(0x841A, struct.pack("<h", 3000)) + sprm(0x442B, struct.pack("<H", 0x8000 | 900)) + sprm(0x2423, b"\x03"))
    d.para("Foot", papx=sprm(0x261B, b"\x40") + sprm(0x8418, struct.pack("<h", -8)) + sprm(0x8419, struct.pack("<h", -12))
           + sprm(0x442B, struct.pack("<H", 600)) + sprm(0x842E, struct.pack("<H", 120)))
    d.para("Below")
    doc = officeport.read_document(d.write(tmp_path / "t.doc"))
    assert len([b for b in doc.blocks if isinstance(b, Paragraph) and "".join(i.text for i in b.items).strip()]) == 1  # only "Below" flows
    frame, foot = (i.data for b in doc.blocks for i in b.items if i.kind == "anchor")
    assert (frame.h_rel, frame.h_off, frame.v_rel, frame.v_off, frame.width) == ("page", 100.0, "page", 200.0, 150.0)
    assert (frame.height, frame.least, frame.wrap) == (0.0, 45.0, "none")
    assert (foot.h_rel, foot.h_align, foot.v_rel, foot.v_align, foot.height, foot.dist) == ("margin", "right", "margin", "bottom", 30.0, (6.0, 6.0))


def rtf_file(path, body: str):
    path.write_bytes((r"{\rtf1\ansi\deff0{\fonttbl{\f0\fswiss Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440"
                      + body + "}").encode("latin-1"))
    return path


def test_rtf_says_frames_with_words_of_its_own(tmp_path):
    body = (r"\pard\plain\f0\fs24\phpg\pvpg\posx2000\posy4000\absw3000\absh900\overlay Frame\par"
            r"\pard\plain\f0\fs24\phmrg\posxr\posyb\absh-600\dfrmtxty120\nowrap Foot\par\pard\plain\f0\fs24 Below\par")
    doc = officeport.read_document(rtf_file(tmp_path / "a.rtf", body))
    frame, foot = (i.data for b in doc.blocks for i in b.items if i.kind == "anchor")
    assert (frame.h_rel, frame.h_off, frame.v_rel, frame.v_off, frame.width) == ("page", 100.0, "page", 200.0, 150.0)
    assert (frame.height, frame.least, frame.wrap) == (0.0, 45.0, "none")
    assert (foot.h_rel, foot.h_align, foot.v_rel, foot.v_align, foot.height, foot.wrap) == ("margin", "right", "margin", "bottom", 30.0, "topAndBottom")


ROUND = (framed('w:w="3000" w:h="900" w:vSpace="120" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="2000" w:y="4000"', "One")
         + framed('w:w="3000" w:h="900" w:vSpace="120" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="2000" w:y="4000"', "Two")
         + para("Between") + framed('w:h="600" w:hRule="exact" w:wrap="none" w:hAnchor="margin" w:xAlign="right" w:yAlign="bottom"', "Three")
         + para("Last") + framed('w:wrap="none" w:vAnchor="text" w:hAnchor="text" w:x="-300" w:y="-100"', "Four") + para("End"))


@pytest.mark.parametrize("kind", ["docx", "rtf", "odt"])
def test_frames_are_written_as_frames(tmp_path, kind):
    source = write_docx(tmp_path / "a.docx", ROUND)
    officeport.write_document(source, tmp_path / f"b.{kind}")
    want, got = words(drawn(source)[0]), words(drawn(tmp_path / f"b.{kind}")[0])
    assert set(got) == set(want)
    for text, place in want.items():
        assert got[text] == pytest.approx(place, abs=0.3), text
    if kind == "docx":
        with zipfile.ZipFile(tmp_path / "b.docx") as z:
            made = z.read("word/document.xml").decode()
        assert len(re.findall("<w:framePr ", made)) == 4 and "<w:drawing>" not in made
    elif kind == "rtf":
        made = (tmp_path / "b.rtf").read_text("latin-1")
        assert made.count("\\absw3000") == 2 and "\\posnegx-300" in made and "\\absh-600" in made and "\\shpinst" not in made
    else:
        with zipfile.ZipFile(tmp_path / "b.odt") as z:
            assert z.read("content.xml").decode().count("fo:min-width") == 2  # the two that are as wide as their text


def test_a_frame_at_the_end_with_no_paragraph_after_it_is_kept(tmp_path):
    cell = framed('w:w="2000" w:hAnchor="page" w:x="3000" w:vAnchor="page" w:y="3000"', "Alone")
    body = f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{cell}</w:tc></w:tr></w:tbl>' + para("x")
    assert page_of(tmp_path, body)["Alone"][0] == pytest.approx(150, abs=0.1)


@pytest.mark.parametrize("kind", ["docx", "rtf"])
def test_how_text_goes_round_a_frame_and_its_room_are_written(tmp_path, kind):
    waits = ("none", "around", "notBeside")
    body = "".join(framed(f'w:w="2000" w:vSpace="{40 * k}" w:wrap="{w}" w:hAnchor="page" w:x="{900 * k + 900}" w:y="1"', w) + para("x")
                   for k, w in enumerate(waits))
    source = write_docx(tmp_path / "a.docx", body)
    officeport.write_document(source, tmp_path / f"b.{kind}")
    for path in (source, tmp_path / f"b.{kind}"):
        frames = [i.data for b in officeport.read_document(path).blocks for i in b.items if i.kind == "anchor"]
        assert [(f.wrap, f.dist) for f in frames] == [("none", (0.0, 0.0)), ("square", (2.0, 2.0)), ("topAndBottom", (4.0, 4.0))]


def test_text_keeps_clear_of_a_frame_at_the_foot_of_its_own_section(tmp_path):
    first = f"<w:p><w:pPr>{SECTION}</w:pPr><w:r><w:t>First</w:t></w:r></w:p>"
    last = SECTION.replace("<w:sectPr>", '<w:sectPr><w:type w:val="continuous"/>').replace('w:bottom="1440"', 'w:bottom="2880"')
    foot = 'w:w="9000" w:h="1000" w:hRule="exact" w:wrap="notBeside" w:hAnchor="margin" w:x="1" w:yAlign="bottom"'
    body = first + framed(foot) + "".join(para(f"line {k}", TIGHT) for k in range(80))
    at = page_of(tmp_path, body, section=last)
    top = 841.9 - 144 - 50
    lines = [y for text, (_x, y) in at.items() if text.startswith("line")]
    assert top < at["Frame"][1] < top + 50 and not [y for y in lines if top < y < top + 52]  # (a line's top is some 10 above its y)
    assert len(lines) > 40
