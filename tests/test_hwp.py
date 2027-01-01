"""M16 16j: Hangul documents (.hwp HWP 5, .hwpx) read into the document model, one test per reader rule, on files
made by hwpmake.py (written from Hancom's HWP 5.0 and OWPML documents, independent of the reader); and the layout
keys the reader sets (fixed lines, line boxes, soft breaks, the room above a page's first line, flat borders)."""

from __future__ import annotations

import struct
import zlib

import pytest
from hwpmake import HwpMake, ctrl_id, hwpx, rec

import officeport
from officeport import hwp
from officeport.errors import OfficeportError
from officeport.model import Document, Floating, Paragraph, Section, Table

SEG = (0, 0, 1000, 850, 600)  # a 10 pt line with 6 pt of line spacing below it, at the top


def read(tmp_path, h: HwpMake, name: str = "t.hwp"):
    return hwp.read(h.write(tmp_path / name))


def paras(doc):
    return [b for b in doc.blocks if isinstance(b, Paragraph)]


def text(p: Paragraph) -> str:
    return "".join(i.text for i in p.items if i.kind == "t")


# --- the file -----------------------------------------------------------------------------------------------------

def test_compressed_and_plain_streams_read_the_same(tmp_path):
    out = []
    for compressed in (True, False):
        h = HwpMake(compressed=compressed)
        h.para([("t", "가나다 abc", 0)], segs=[SEG])
        out.append(text(paras(read(tmp_path, h, f"c{compressed}.hwp"))[0]))
    assert out == ["가나다 abc", "가나다 abc"]


@pytest.mark.parametrize(("flag", "word"), [(0x2, "password"), (0x4, "distribution"), (0x10, "protected")])
def test_protected_documents_are_refused_with_the_reason(tmp_path, flag, word):
    h = HwpMake(flags=flag)
    h.para([("t", "x", 0)], segs=[SEG])
    with pytest.raises(OfficeportError, match=word):
        read(tmp_path, h)


def test_hwp3_is_refused_by_name(tmp_path):
    f = tmp_path / "old.hwp"
    f.write_bytes(b"HWP Document File V3.00 \x1a\x01\x02\x03\x04\x05" + b"\0" * 200)
    with pytest.raises(OfficeportError, match="HWP 3.0"):
        hwp.read(f)


def test_a_record_with_the_long_size_form_is_read(tmp_path):
    h = HwpMake()
    long_text = "가" * 2100  # more than 0xFFF bytes of text: the size goes in a second word
    h.para([("t", long_text, 0)], segs=[SEG])
    assert text(paras(read(tmp_path, h))[0]) == long_text


def test_a_record_past_its_stream_is_damage(tmp_path):
    h = HwpMake()
    h.para([("t", "x", 0)], segs=[SEG])
    stream = h.section_stream()[:-6]
    with pytest.raises(OfficeportError, match="damaged"):
        hwp.read(h.write(tmp_path / "d.hwp", section=stream[:-1] + struct.pack("<I", 0x043 | (60 << 20))))


def test_records_nest_by_level():
    data = rec(0x42, 0, b"a") + rec(0x43, 1, b"b") + rec(0x47, 1, b"c") + rec(0x49, 2, b"d") + rec(0x42, 0, b"e")
    roots = hwp.records(data)
    assert [r.tag for r in roots] == [0x42, 0x42]
    assert [k.tag for k in roots[0].kids] == [0x43, 0x47]
    assert roots[0].kids[1].kids[0].data == b"d"


def test_a_level_that_skips_joins_the_record_before_it():
    roots = hwp.records(rec(0x42, 0, b"a") + rec(0x43, 3, b"b") + rec(0x44, 4, b"c"))
    assert len(roots) == 1 and roots[0].kids[0].level == 1 and roots[0].kids[0].kids[0].data == b"c"


# --- text and its controls --------------------------------------------------------------------------------------

def test_text_controls(tmp_path):
    h = HwpMake()
    h.para([("t", "a", 0), ("tab", 0), ("t", "b", 0), ("br", 0), ("t", "c#d e", 0)], segs=[SEG])
    # code 30 binds the words around it (a non-breaking space), code 31 is a fixed-width space
    stream = h.section_stream().replace("#".encode("utf-16-le"), b"\x1e\x00")
    stream = stream.replace(" e".encode("utf-16-le"), b"\x1f\x00e\x00")
    p = paras(hwp.read(h.write(tmp_path / "c.hwp", section=stream)))[0]
    kinds = [i.kind for i in p.items]
    assert kinds == ["t", "tab", "t", "br", "t"]
    assert p.items[3].data == "line" and text(p) == "abc\u00a0d e"

def test_surrogate_pairs_become_one_character_and_a_lone_one_does_not_reach_the_text(tmp_path):
    h = HwpMake()
    h.para([("t", "\U0002070e", 0)], segs=[SEG])
    p = paras(read(tmp_path, h))[0]
    assert text(p) == "\U0002070e"
    h2 = HwpMake()
    h2.para([("t", "x", 0)], segs=[SEG])
    stream = h2.section_stream().replace("x".encode("utf-16-le"), b"\x01\xd8")
    p2 = paras(hwp.read(h2.write(tmp_path / "s.hwp", section=stream)))[0]
    assert text(p2) == "�"


def test_character_shape_runs(tmp_path):
    h = HwpMake()
    h.faces["latin"] = ["Arial", "Times New Roman"]
    bold = h.char_shape(size=14, bold=True, italic=True, underline=True, color="FF0000", latin=1)
    sup = h.char_shape(size=10, sup=True, ratio=90, spacing=-10)
    h.para([("t", "보통", 0), ("t", "굵게", bold), ("t", "위", sup)], segs=[SEG])
    items = paras(read(tmp_path, h))[0].items
    plain, b, s = (i.rp for i in items)
    assert plain["sz"] == 10.0 and plain["font_eastAsia"] == "함초롬바탕" and plain["font_ascii"] == "Arial"
    assert b["sz"] == 14.0 and b["b"] and b["i"] and b["u"] and b["color"] == "FF0000"
    assert b["font_ascii"] == "Times New Roman"
    assert s["vert"] == "superscript" and s["scale"] == 90 and s["spacing"] == -1.0


def test_paragraph_shape_lengths_are_halved_and_a_negative_indent_hangs(tmp_path):
    h = HwpMake()
    ps = h.para_shape(align=3, left=2000, right=1000, indent=-1500, prev=800, next=400)
    h.para([("t", "x", 0)], shape=ps)
    p = paras(read(tmp_path, h))[0]
    assert p.pp["jc"] == "center"
    assert p.pp["ind_left"] == 35.0 and p.pp["ind_first"] == -15.0 and p.pp["ind_right"] == 10.0
    assert p.pp["sp_before"] == 8.0 and p.pp["sp_after"] == 4.0


@pytest.mark.parametrize(("align", "jc"), [(0, "both"), (1, "left"), (2, "right"), (3, "center"), (4, "distribute"), (5, "distribute")])
def test_alignment(tmp_path, align, jc):
    h = HwpMake()
    h.para([("t", "x", 0)], shape=h.para_shape(align=align), segs=[SEG])
    assert paras(read(tmp_path, h))[0].pp["jc"] == jc


# --- Hancom's lines -----------------------------------------------------------------------------------------------

def test_lines_start_where_hancom_started_them_at_its_heights(tmp_path):
    h = HwpMake()
    h.para([("t", "첫째 줄 둘째 줄", 0)], segs=[(0, 0, 1000, 850, 600), (5, 1600, 1400, 1200, 700)])
    p = paras(read(tmp_path, h))[0]
    assert [i.kind for i in p.items] == ["t", "br", "t"] and p.items[0].text == "첫째 줄 "
    assert p.pp["fixed_lines"] and p.pp["line_boxes"] == ((16.0, 8.5), (21.0, 12.0))


def test_the_gap_to_the_previous_line_is_the_space_before(tmp_path):
    h = HwpMake()
    h.para([("t", "a", 0)], segs=[(0, 0, 1000, 850, 600)])
    h.para([("t", "b", 0)], segs=[(0, 2600, 1000, 850, 600)])
    a, b = paras(read(tmp_path, h))
    assert a.pp["sp_after"] == 0.0 and b.pp["sp_before"] == 10.0


def test_a_line_placed_higher_starts_a_page_softly_with_its_room_above(tmp_path):
    h = HwpMake()
    h.para([("t", "a", 0)], segs=[(0, 70000, 1000, 850, 600)])
    h.para([("t", "b", 0)], shape=h.para_shape(prev=500), segs=[(0, 1200, 1000, 850, 600)])
    b = paras(read(tmp_path, h))[1]
    assert b.pp.get("softPageBreak") and not b.pp.get("pageBreakBefore")
    assert b.pp["sp_before_top"] == 12.0 and b.pp["sp_before"] == 5.0


def test_with_two_columns_the_first_reset_is_a_column(tmp_path):
    h = HwpMake()
    h.section(59528, 84188, 8504, 8504, 5668, 4252, 4252, 4252, columns=2)
    h.para([("t", "a", 0)], segs=[(0, 70000, 1000, 850, 600)])
    h.para([("t", "b", 0)], segs=[(0, 0, 1000, 850, 600)])
    h.para([("t", "c", 0)], segs=[(0, 0, 1000, 850, 600)])
    _, b, c = paras(read(tmp_path, h))
    assert b.pp.get("softColumnBreak") and c.pp.get("softPageBreak")


def test_a_page_break_inside_a_paragraph(tmp_path):
    h = HwpMake()
    h.para([("t", "a", 0)], segs=[(0, 70000, 1000, 850, 600)])
    h.para([("t", "bbbbcccc", 0)], segs=[(0, 72000, 1000, 850, 600), (4, 0, 1000, 850, 600)])
    b = paras(read(tmp_path, h))[1]
    assert [i.data for i in b.items if i.kind == "br"] == ["page"]


def test_an_explicit_page_break_is_hard(tmp_path):
    h = HwpMake()
    h.para([("t", "a", 0)], segs=[SEG])
    h.para([("t", "b", 0)], segs=[SEG], brk=4)
    assert paras(read(tmp_path, h))[1].pp.get("pageBreakBefore")


def test_the_last_line_in_a_cell_takes_no_spacing_below(tmp_path):
    h = HwpMake()
    cell = (0, 0, 1, 1, 10000, 1000, [([("t", "가", 0)], [SEG])], None, 1)
    h.para([("ctl", h.table([cell], 1, 1), 0)], segs=[(0, 0, 1000, 850, 600)])
    t = next(b for b in read(tmp_path, h).blocks if isinstance(b, Table))
    assert t.rows[0].cells[0].blocks[0].pp["line_boxes"] == ((10.0, 8.5),)


# --- sections ------------------------------------------------------------------------------------------------------

def test_page_size_and_margins_header_inside_the_top(tmp_path):
    h = HwpMake()
    h.section(59528, 84188, 8504, 7000, 5668, 4252, 4252, 3000)
    h.para([("t", "x", 0)])
    s = read(tmp_path, h).final_section
    assert (s.page_width, s.page_height) == (595.28, 841.88)
    assert s.left == 85.04 and s.right == 70.0
    assert s.top == pytest.approx(99.2) and s.header == 56.68
    assert s.bottom == pytest.approx(72.52) and s.footer == 42.52


def test_landscape_swaps_the_paper(tmp_path):
    h = HwpMake()
    h.section(59528, 84188, 8504, 8504, 5668, 4252, 4252, 4252, landscape=True)
    h.para([("t", "x", 0)])
    s = read(tmp_path, h).final_section
    assert s.page_width > s.page_height


def test_column_count(tmp_path):
    h = HwpMake()
    h.section(59528, 84188, 8504, 8504, 5668, 4252, 4252, 4252, columns=3)
    h.para([("t", "x", 0)])
    assert read(tmp_path, h).final_section.columns == 3


def test_the_text_area_keeps_room_for_the_last_lines_spacing(tmp_path):
    h = HwpMake()
    h.para([("t", "x", 0)], segs=[(0, 0, 1000, 850, 800)])
    s = read(tmp_path, h).final_section
    assert s.bottom == pytest.approx(42.52 + 42.52 - 8.0)


# --- tables ----------------------------------------------------------------------------------------------------------

def test_table_cells_spans_and_merges(tmp_path):
    h = HwpMake()
    bf = h.border_fill([(1, 1, "000000")] * 4, fill="FFFF00")
    one = [([("t", "가", 0)], [SEG])]
    cells = [(0, 0, 2, 1, 5000, 1000, one, (100, 100, 50, 50), bf), (0, 1, 1, 2, 10000, 1000, one, None, 1),
             (1, 1, 1, 1, 5000, 1000, one, None, 1), (1, 2, 1, 1, 5000, 1000, one, None, 1)]
    h.para([("ctl", h.table(cells, 2, 3), 0)], segs=[SEG])
    t = next(b for b in read(tmp_path, h).blocks if isinstance(b, Table))
    assert t.grid == [50.0, 50.0, 50.0]
    r0, r1 = t.rows
    assert [c.span for c in r0.cells] == [1, 2] and r0.cells[0].vmerge == "restart"
    assert r1.cells[0].vmerge == "continue" and [c.span for c in r1.cells] == [1, 1, 1]
    first = r0.cells[0]
    assert first.fill == "FFFF00" and first.borders["top"][0] == "single"
    assert first.margins == {"left": 1.0, "right": 1.0, "top": 0.5, "bottom": 0.5}
    assert r0.cells[1].margins["left"] == 5.1  # the table's own margins where the cell has none


def test_a_table_placed_as_a_character_cuts_its_paragraph(tmp_path):
    h = HwpMake()
    cell = (0, 0, 1, 1, 10000, 1000, [([("t", "셀", 0)], [SEG])], None, 1)
    h.para([("t", "앞", 0), ("ctl", h.table([cell], 1, 1, inline=True), 0), ("t", "뒤", 0)],
           segs=[(0, 0, 1000, 850, 600), (1, 1600, 2000, 1700, 600), (9, 4200, 1000, 850, 600)])
    blocks = read(tmp_path, h).blocks
    assert [type(b).__name__ for b in blocks] == ["Paragraph", "Table", "Paragraph"]
    assert text(blocks[0]) == "앞" and text(blocks[2]) == "뒤"


# --- headers, notes, numbers, pictures, boxes -----------------------------------------------------------------------

def test_header_and_footer(tmp_path):
    h = HwpMake()
    head = h.head_foot("head", [([("t", "머리말", 0)], [SEG])])
    foot = h.head_foot("foot", [([("t", "꼬리말", 0)], [SEG])], which=1)
    h.para([("ctl", head, 16, 0), ("ctl", foot, 16, 0), ("t", "본문", 0)], segs=[SEG])
    doc = read(tmp_path, h)
    s = doc.final_section
    assert text(s.headers["default"][0]) == "머리말" and text(s.footers["even"][0]) == "꼬리말"
    assert doc.even_and_odd


def test_footnote(tmp_path):
    h = HwpMake()
    note = h.footnote([([("ctl", h.autonum(1), 18, 0), ("t", " 주석", 0)], [SEG])])
    h.para([("t", "본문", 0), ("ctl", note, 17, 0)], segs=[SEG])
    doc = read(tmp_path, h)
    fn = [i for i in paras(doc)[0].items if i.kind == "fn"]
    assert len(fn) == 1 and fn[0].text == "1"
    assert text(doc.footnotes[fn[0].data][0]) == "1 주석"


def test_page_number_field_and_position(tmp_path):
    h = HwpMake()
    h.para([("ctl", h.autonum(0), 18, 0), ("ctl", h.page_number(5, "-"), 21, 0)], segs=[SEG])
    doc = read(tmp_path, h)
    assert [i.kind for i in paras(doc)[0].items] == ["page"]
    foot = doc.final_section.footers["default"][0]
    assert foot.pp["jc"] == "center" and [i.kind for i in foot.items] == ["t", "page", "t"]


def test_picture_from_bindata(tmp_path):
    h = HwpMake()
    png = bytes.fromhex("89504e470d0a1a0a") + b"\0" * 40
    bid = h.picture("png", png)
    h.para([("ctl", h.pic(bid, 7200, 3600), 0)], segs=[(0, 0, 3600, 3400, 600)])
    doc = read(tmp_path, h)
    img = next(i for i in paras(doc)[0].items if i.kind == "img")
    assert (img.data.width, img.data.height) == (72.0, 36.0)
    assert doc.pictures[img.data.part] == png


def test_text_box_is_a_floating_box_with_its_paragraphs(tmp_path):
    h = HwpMake()
    box = h.text_box([([("t", "상자", 0)], [SEG])], 20000, 5000, h_off=1000, v_off=2000)
    h.para([("ctl", box, 0), ("t", "본문", 0)], segs=[SEG])
    p = paras(read(tmp_path, h))[0]
    fl = next(i.data for i in p.items if i.kind == "anchor")
    assert isinstance(fl, Floating) and fl.kind == "textbox" and fl.h_rel == "page" and fl.v_off == 20.0
    assert text(fl.blocks[0]) == "상자" and fl.wrap == "none"


def test_numbered_and_bulleted_paragraphs(tmp_path):
    h = HwpMake()
    nid = h.numbering([("^1.", 0), ("^1.^2)", 8)])
    bid = h.bullet("●")
    p1 = h.para_shape(head=2, numbering=nid, level=0)
    p2 = h.para_shape(head=2, numbering=nid, level=1)
    p3 = h.para_shape(head=3, numbering=bid)
    for shape in (p1, p2, p2, p1, p3):
        h.para([("t", "x", 0)], shape=shape, segs=[SEG])
    labels = [p.label.text.strip() if p.label else None for p in paras(read(tmp_path, h))]
    assert labels == ["1.", "1.가)", "1.나)", "2.", "●"]


def test_paragraph_borders_take_no_room(tmp_path):
    h = HwpMake()
    bf = h.border_fill([(1, 2, "000000")] * 4)
    h.para([("t", "x", 0)], shape=h.para_shape(fill=bf), segs=[SEG])
    p = paras(read(tmp_path, h))[0]
    assert p.pp["borders"]["top"][0] == "single" and p.pp["borders_flat"]


@pytest.mark.parametrize(("n", "fmt", "out"), [(3, 0, "3"), (2, 1, "②"), (4, 2, "IV"), (3, 5, "c"), (2, 8, "나"),
                                               (3, 10, "ㄷ"), (12, 12, "일이"), (2, 15, "을")])
def test_number_formats(n, fmt, out):
    assert hwp.number_text(n, fmt) == out


# --- HWPX ------------------------------------------------------------------------------------------------------------

HEADER = ('<hh:refList><hh:fontfaces><hh:fontface lang="HANGUL"><hh:font id="0" face="함초롬바탕"/></hh:fontface>'
          '<hh:fontface lang="LATIN"><hh:font id="0" face="Arial"/></hh:fontface></hh:fontfaces>'
          '<hh:borderFills><hh:borderFill id="1"><hh:leftBorder type="NONE" width="0.1 mm" color="#000000"/>'
          '</hh:borderFill><hh:borderFill id="2"><hh:leftBorder type="SOLID" width="0.4 mm" color="#FF0000"/>'
          '<hh:topBorder type="SOLID" width="0.12 mm" color="#000000"/><hc:fillBrush><hc:winBrush faceColor="#00FF00"/>'
          '</hc:fillBrush></hh:borderFill></hh:borderFills>'
          '<hh:charProperties><hh:charPr id="0" height="1000" textColor="#000000"><hh:fontRef hangul="0" latin="0"/>'
          '</hh:charPr><hh:charPr id="1" height="1600" textColor="#0000FF"><hh:fontRef hangul="0" latin="0"/>'
          '<hh:bold/><hh:underline type="BOTTOM"/></hh:charPr></hh:charProperties>'
          '<hh:paraProperties><hh:paraPr id="0"><hh:align horizontal="JUSTIFY"/></hh:paraPr>'
          '<hh:paraPr id="1"><hh:align horizontal="CENTER"/><hp:switch><hp:case hp:required-namespace="x">'
          '<hh:margin><hc:intent value="-1000"/><hc:left value="2000"/><hc:right value="0"/><hc:prev value="300"/>'
          '<hc:next value="0"/></hh:margin></hp:case><hp:default><hh:margin><hc:intent value="-2000"/>'
          '<hc:left value="4000"/><hc:right value="0"/><hc:prev value="600"/><hc:next value="0"/></hh:margin>'
          '</hp:default></hp:switch></hh:paraPr><hh:paraPr id="2"><hh:margin><hc:left value="4000"/></hh:margin>'
          '</hh:paraPr></hh:paraProperties></hh:refList>')
SEC_PR = ('<hp:secPr><hp:pagePr landscape="WIDELY" width="59528" height="84188"><hp:margin header="4252" '
          'footer="4252" left="8504" right="8504" top="5668" bottom="4252" gutter="0"/></hp:pagePr></hp:secPr>')
LINE = '<hp:linesegarray><hp:lineseg textpos="0" vertpos="{v}" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="40000" flags="0"/></hp:linesegarray>'


def test_hwpx_paragraphs_runs_and_properties(tmp_path):
    body = (f'<hp:p paraPrIDRef="1"><hp:run charPrIDRef="0">{SEC_PR}<hp:t>보통<hp:tab/>탭</hp:t></hp:run>'
            f'<hp:run charPrIDRef="1"><hp:t>굵게<hp:lineBreak/>줄</hp:t></hp:run>{LINE.format(v=0)}</hp:p>'
            f'<hp:p paraPrIDRef="2"><hp:run charPrIDRef="0"><hp:t>둘째</hp:t></hp:run>{LINE.format(v=2000)}</hp:p>')
    doc = hwp.read(hwpx(tmp_path / "t.hwpx", HEADER, body))
    a, b = paras(doc)
    assert [i.kind for i in a.items] == ["t", "tab", "t", "t", "br", "t"]
    assert a.items[3].rp["b"] and a.items[3].rp["sz"] == 16.0 and a.items[3].rp["color"] == "0000FF"
    assert a.pp["jc"] == "center" and a.pp["ind_left"] == 30.0 and a.pp["ind_first"] == -10.0
    assert b.pp["ind_left"] == 20.0  # a margin outside the switch is written doubled, as HWP 5 writes it
    assert b.pp["sp_before"] == 4.0 and doc.final_section.page_width == 595.28


def test_hwpx_table(tmp_path):
    cell = ('<hp:tc borderFillIDRef="2"><hp:subList vertAlign="CENTER"><hp:p paraPrIDRef="0"><hp:run charPrIDRef="0">'
            '<hp:t>셀</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr colAddr="{c}" rowAddr="0"/>'
            '<hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="5000" height="1000"/></hp:tc>')
    tbl = (f'<hp:tbl rowCnt="1" colCnt="2" borderFillIDRef="1"><hp:sz width="10000" height="1000"/>'
           f'<hp:pos treatAsChar="0" vertRelTo="PARA" horzRelTo="COLUMN"/><hp:inMargin left="510" right="510" top="141" '
           f'bottom="141"/><hp:tr>{cell.format(c=0)}{cell.format(c=1)}</hp:tr></hp:tbl>')
    body = f'<hp:p paraPrIDRef="0"><hp:run charPrIDRef="0">{SEC_PR}{tbl}<hp:t/></hp:run>{LINE.format(v=0)}</hp:p>'
    doc = hwp.read(hwpx(tmp_path / "t.hwpx", HEADER, body))
    t = next(b for b in doc.blocks if isinstance(b, Table))
    c = t.rows[0].cells[0]
    assert t.grid == [50.0, 50.0] and c.valign == "center" and c.fill == "00FF00"
    assert c.borders["left"] == ("single", pytest.approx(1.134, abs=0.001), 0.0, "FF0000")


def test_a_damaged_package_is_refused(tmp_path):
    f = tmp_path / "t.hwpx"
    f.write_bytes(b"PK\x03\x04" + b"\0" * 40)
    with pytest.raises(OfficeportError):
        hwp.read(f)


# --- officeport.convert and the layout keys ---------------------------------------------------------------------------

def test_convert_writes_pages_for_both_kinds(tmp_path):
    h = HwpMake()
    h.para([("t", "한글 문서 Hangul", 0)], segs=[SEG])
    report = officeport.convert(h.write(tmp_path / "t.hwp"), tmp_path / "t.pdf")
    assert report["pages"] == 1 and (tmp_path / "t.pdf").read_bytes().startswith(b"%PDF")
    body = f'<hp:p paraPrIDRef="0"><hp:run charPrIDRef="0">{SEC_PR}<hp:t>한글</hp:t></hp:run>{LINE.format(v=0)}</hp:p>'
    assert officeport.convert(hwpx(tmp_path / "t.hwpx", HEADER, body), tmp_path / "x.pdf")["pages"] == 1
    assert "hwp" in officeport.WORD_KINDS and "hwpx" in officeport.WORD_KINDS


def _layout(blocks, section=None):
    """The pages before drawing: each with its placed lines as (frag, top, ...)."""
    from officeport import layout
    s = section or Section()
    engine = layout.Layout(Document(blocks=blocks, final_section=s), None)
    return engine.paginate(engine.blocks(blocks, s.page_width - s.left - s.right), [s])


def _para(txt, **pp):
    return Paragraph(dict(pp), [officeport.model.Inline("t", txt, {"sz": 10.0})], {"sz": 10.0})


def test_fixed_lines_do_not_wrap():
    words = " ".join(["word"] * 60)
    free = _layout([_para(words)])
    fixed = _layout([_para(words, fixed_lines=True)])
    assert len(free[0]["placed"]) > 1 and len(fixed[0]["placed"]) == 1


def test_line_boxes_set_height_and_baseline():
    pages = _layout([_para("a", line_boxes=((30.0, 20.0),)), _para("b", line_boxes=((30.0, 20.0),))])
    placed = pages[0]["placed"]
    assert placed[1][1] - placed[0][1] == pytest.approx(30.0)
    assert placed[0][0].baseline == 20.0


def test_soft_page_break_taken_on_a_page_begun_at_a_break():
    pages = _layout([_para("a"), _para("b", softPageBreak=True, sp_before_top=40.0, sp_before=3.0)])
    assert len(pages) == 2
    top = pages[1]["top"]
    assert pages[1]["placed"][0][1] == pytest.approx(top + 40.0)


def test_soft_page_break_skipped_on_a_page_this_layout_began_early():
    s = Section(page_height=300.0, top=36.0, bottom=36.0)
    filler = [_para(f"line {k}", line_boxes=((20.0, 15.0),)) for k in range(12)]  # 240 pt: one line too many
    pages = _layout([*filler, _para("b", softPageBreak=True)], s)
    hard = _layout([*filler, _para("b", pageBreakBefore=True)], s)
    assert len(pages) == 2 and len(hard) == 3


def test_flat_borders_take_no_room():
    border = {"top": ("single", 2.0, 4.0, "000000"), "bottom": ("single", 2.0, 4.0, "000000")}
    roomy = _layout([_para("a", borders=border), _para("b")])
    flat = _layout([_para("a", borders=border, borders_flat=True), _para("b")])
    gap = lambda pages: pages[0]["placed"][1][1] - pages[0]["placed"][0][1]
    assert gap(flat) < gap(roomy)


def test_zlib_bomb_in_a_stream_is_refused(tmp_path):
    h = HwpMake()
    h.para([("t", "x", 0)], segs=[SEG])
    c = zlib.compressobj(9, zlib.DEFLATED, -15)
    bomb = c.compress(b"\0" * (300 << 20)) + c.flush()
    path = h.write(tmp_path / "b.hwp")
    data = path.read_bytes()
    assert hwp.MAX_SIZE < 300 << 20
    with pytest.raises(OfficeportError, match="too large"):
        hwp._inflate(bomb)
    assert data[:8] == bytes.fromhex("d0cf11e0a1b11ae1")


def test_controls_are_identified_by_their_four_letters():
    assert ctrl_id("tbl ")[::-1] == b"tbl "


# --- 16j-2: alignment, breaks, master pages, drawn shapes, wide borders ------------------------------------------

def _xs(frag) -> list:
    """(x, text) of each text run of a laid-out line."""
    return [(op[1], "".join(op[6])) for op in frag.ops if isinstance(op, tuple) and op[0] == "T" and "".join(op[6]).strip()]


def test_distributed_and_divided_alignment_read(tmp_path):
    h = HwpMake()
    h.para([("t", "가", 0)], shape=h.para_shape(align=4), segs=[SEG])
    h.para([("t", "나", 0)], shape=h.para_shape(align=5), segs=[(0, 1600, 1000, 850, 600)])
    h.para([("t", "다", 0)], shape=h.para_shape(align=0), segs=[(0, 3200, 1000, 850, 600)])
    a, b, c = paras(read(tmp_path, h))
    assert a.pp["jc"] == "distribute" and "fill_by" not in a.pp
    assert b.pp["jc"] == "distribute" and b.pp["fill_by"] == "words"
    assert c.pp["jc"] == "both" and "fill_by" not in c.pp


def test_distribute_fills_a_last_line_by_characters():
    pages = _layout([_para("가나 다", jc="distribute")])
    runs = _xs(pages[0]["placed"][0][0])
    assert [t for _x, t in runs] == ["가", "나", "다"]
    assert runs[0][0] == 0.0 and runs[2][0] > 400  # every gap stretched, the last character at the right edge
    assert runs[1][0] - runs[0][0] > 100


def test_distribute_puts_room_after_latin_words_too():
    runs = _xs(_layout([_para("ab가", jc="distribute")])[0]["placed"][0][0])
    assert runs[-1][1] == "가" and runs[-1][0] > 400  # justified text would leave a Latin word's end alone


def test_distribute_by_words_moves_only_words():
    pages = _layout([_para("가나 다라", jc="distribute", fill_by="words")])
    runs = _xs(pages[0]["placed"][0][0])
    assert runs[0][1].startswith("가") and runs[0][0] == 0.0
    last = runs[-1]
    assert last[1].endswith("라") and last[0] > 400
    assert len(runs) == 2  # 가나 stays one run: no room between its characters


def test_justified_last_line_left_alone_unless_marked():
    plain = _xs(_layout([_para("가 나", jc="both")])[0]["placed"][0][0])
    filled = _xs(_layout([_para("가 나", jc="both", justify_last=True, fill_by="words")])[0]["placed"][0][0])
    assert plain[-1][0] < 50 and filled[-1][0] > 400


def test_ragged_lines_are_not_filled():
    two = lambda **pp: Paragraph(dict(jc="both", fixed_lines=True, **pp),
                                 [officeport.model.Inline("t", "가 나", {"sz": 10.0}),
                                  officeport.model.Inline("br", "", {"sz": 10.0}, "line"),
                                  officeport.model.Inline("t", "다", {"sz": 10.0})], {"sz": 10.0})
    filled = _xs(_layout([two()])[0]["placed"][0][0])
    ragged = _xs(_layout([two(ragged_lines=frozenset({0}))])[0]["placed"][0][0])
    assert filled[-1][0] > 400 and ragged[-1][0] < 50


def test_a_line_cut_by_a_table_is_filled_by_words(tmp_path):
    h = HwpMake()
    cell = (0, 0, 1, 1, 10000, 1000, [([("t", "셀", 0)], [SEG])], None, 1)
    h.para([("t", "앞 가 뒤", 0), ("ctl", h.table([cell], 1, 1, inline=True), 0)],
           segs=[(0, 0, 1000, 850, 600), (5, 1600, 2000, 1700, 600)])
    first = read(tmp_path, h).blocks[0]
    assert first.pp.get("justify_last") and first.pp.get("fill_by") == "words"


def test_a_line_break_before_a_table_keeps_the_line_ragged(tmp_path):
    h = HwpMake()
    cell = (0, 0, 1, 1, 10000, 1000, [([("t", "셀", 0)], [SEG])], None, 1)
    h.para([("t", "앞", 0), ("br", 0), ("ctl", h.table([cell], 1, 1, inline=True), 0)],
           segs=[(0, 0, 1000, 850, 600), (2, 1600, 2000, 1700, 600)])
    assert not read(tmp_path, h).blocks[0].pp.get("justify_last")


def test_a_writers_line_break_marks_its_line_ragged(tmp_path):
    h = HwpMake()
    h.para([("t", "가 나", 0), ("br", 0), ("t", "다", 0)], segs=[(0, 0, 1000, 850, 600), (4, 1600, 1000, 850, 600)])
    assert paras(read(tmp_path, h))[0].pp["ragged_lines"] == frozenset({0})


def test_a_writers_column_break_is_one_column_not_a_page(tmp_path):
    h = HwpMake()
    h.section(59528, 84188, 8504, 8504, 5668, 4252, 4252, 4252, columns=2)
    h.para([("t", "왼쪽", 0)], segs=[(0, 0, 1000, 850, 600)])
    h.para([("t", "오른쪽", 0)], segs=[(0, 0, 1000, 850, 600)], brk=8)
    second = paras(read(tmp_path, h))[1]
    assert second.pp.get("softColumnBreak") and not second.pp.get("softPageBreak")


def test_a_writers_page_break_starts_the_columns_again(tmp_path):
    h = HwpMake()
    h.section(59528, 84188, 8504, 8504, 5668, 4252, 4252, 4252, columns=2)
    h.para([("t", "1", 0)], segs=[(0, 0, 1000, 850, 600)])
    h.para([("t", "2", 0)], segs=[(0, 0, 1000, 850, 600)], brk=4)
    h.para([("t", "3", 0)], segs=[(0, 0, 1000, 850, 600)])
    third = paras(read(tmp_path, h))[2]
    assert third.pp.get("softColumnBreak") and not third.pp.get("softPageBreak")


def test_a_column_break_in_the_last_column_starts_a_page(tmp_path):
    h = HwpMake()
    h.para([("t", "앞", 0)], segs=[(0, 0, 1000, 850, 600)])
    h.para([("t", "뒤", 0)], segs=[(0, 0, 1000, 850, 600)], brk=8)
    second = paras(read(tmp_path, h))[1]
    assert second.pp.get("softPageBreak") and not second.pp.get("softColumnBreak")


def test_after_a_table_hancom_split_the_next_drop_is_no_break(tmp_path):
    def doc(cell_reach):
        h = HwpMake()
        segs = [(0, k * 1600, 1000, 850, 600) for k in range(cell_reach // 1600)]
        cell = (0, 0, 1, 1, 30000, 1000, [([("t", "코드 " * len(segs), 0)], segs)], None, 1)
        h.para([("t", "위", 0)], segs=[(0, 60000, 1000, 850, 600)])
        h.para([("ctl", h.table([cell], 1, 1, height=2000), 0)], segs=[(0, 61600, 1000, 850, 600)])
        h.para([("t", "아래", 0)], segs=[(0, 9000, 1000, 850, 600)])
        return paras(read(tmp_path, h, f"s{cell_reach}.hwp"))[-1]
    assert not doc(30000).pp.get("softPageBreak")  # the table ran past the page: its rest is the 9000 above
    assert doc(1600).pp.get("softPageBreak")  # a short table: the line placed higher is a new page


def test_a_line_taller_than_the_page_room_spills(tmp_path):
    h = HwpMake()
    h.para([("t", "위", 0)], segs=[(0, 0, 1000, 850, 600)])
    h.para([("t", "큰", 0)], segs=[(0, 60000, 20000, 850, 600)])
    h.para([("t", "다음", 0)], segs=[(0, 3000, 1000, 850, 600)])
    assert not paras(read(tmp_path, h))[-1].pp.get("softPageBreak")


def _master_floats(blocks) -> list:
    return [it.data for b in blocks for it in b.items if it.kind == "anchor"]


def test_master_page_objects_behind_every_page_as_header_paragraphs_of_no_height(tmp_path):
    h = HwpMake()
    rule = h.drawing("$lin", 40000, 0, h_off=8504, v_off=5000, line=("000000", 50, 1))
    h.master([([("ctl", rule, 0)], [SEG])])
    h.para([("t", "본문", 0)], segs=[SEG])
    doc = read(tmp_path, h)
    s = doc.final_section
    fl = _master_floats(s.headers["default"])
    assert len(fl) == 1 and fl[0].behind and fl[0].kind == "shape" and fl[0].v_off == 50.0
    assert s.headers["default"][0].pp["line_boxes"] == ((0.01, 0.0),) and not s.title_page
    assert not doc.even_and_odd


def test_master_page_hidden_on_the_first_page(tmp_path):
    h = HwpMake()
    box = h.drawing("$rec", 5000, 3000)
    h.master([([("ctl", box, 0)], [SEG])], hide_first=True)
    h.para([("t", "본문", 0)], segs=[SEG])
    s = read(tmp_path, h).final_section
    assert s.title_page and _master_floats(s.headers["first"]) == [] and len(_master_floats(s.headers["default"])) == 1


def test_master_pages_both_then_odd(tmp_path):
    h = HwpMake()
    h.master([([("ctl", h.drawing("$rec", 5000, 3000, h_off=1000), 0)], [SEG])])
    h.master([([("ctl", h.drawing("$rec", 5000, 3000, h_off=50000), 0)], [SEG])])
    h.para([("t", "본문", 0)], segs=[SEG])
    doc = read(tmp_path, h)
    s = doc.final_section
    assert doc.even_and_odd
    assert _master_floats(s.headers["default"])[0].h_off == 500.0  # odd pages: the odd master
    assert _master_floats(s.headers["even"])[0].h_off == 10.0  # even pages: both pages' master


def test_master_page_object_against_its_paragraph_is_against_the_text_area(tmp_path):
    h = HwpMake()
    h.master([([("ctl", h.drawing("$rec", 5000, 3000, v_off=1000, para=True), 0)], [SEG])])
    h.para([("t", "본문", 0)], segs=[SEG])
    fl = _master_floats(read(tmp_path, h).final_section.headers["default"])[0]
    assert fl.behind and fl.v_rel == "margin" and fl.v_off == 10.0


def test_with_odd_and_even_pages_a_footer_is_on_both(tmp_path):
    h = HwpMake()
    h.master([([("ctl", h.drawing("$rec", 5000, 3000), 0)], [SEG])])
    h.master([([("ctl", h.drawing("$rec", 5000, 3000, h_off=50000), 0)], [SEG])])
    foot = h.head_foot("foot", [([("t", "꼬리", 0)], [SEG])])
    h.para([("ctl", foot, 0), ("t", "본문", 0)], segs=[SEG])
    s = read(tmp_path, h).final_section
    assert s.footers["even"] is s.footers["default"]


def test_shape_outline_of_its_own_points_and_corner_radius():
    from officeport import shapes
    assert shapes.outline(shapes.Shape("line", points=((0, 1), (1, 0))), 10.0, 20.0) == [(0.0, 20.0), (10.0, 0.0)]
    tight = shapes.outline(shapes.Shape("roundRect", radius=0.1), 100.0, 100.0)
    round_ = shapes.outline(shapes.Shape("roundRect", radius=0.5), 100.0, 100.0)
    corner = lambda pts: min(x + y for x, y in pts)  # how far the outline keeps from the box's corner
    assert corner(tight) < 10 < corner(round_)


def _shape_floats(tmp_path, *ctls, name="d.hwp") -> list:
    h = HwpMake()
    h.para([("ctl", c, 0) for c in ctls] + [("t", "x", 0)], segs=[SEG])
    p = paras(read(tmp_path, h, name))[0]
    return [i.data for i in p.items if i.kind == "anchor"][::-1]  # in the order of the document


def test_drawn_rectangle_line_and_fill(tmp_path):
    h = HwpMake()
    fl, = _shape_floats(tmp_path, h.drawing("$rec", 10000, 5000, h_off=2000, line=("FF0000", 100, 1), fill="00FF00"))
    sh = fl.chart
    assert fl.kind == "shape" and (fl.width, fl.height, fl.h_off) == (100.0, 50.0, 20.0)
    assert (sh.geometry, sh.line, sh.width, sh.fill) == ("rect", "FF0000", 1.0, "00FF00")


def test_drawn_shape_with_line_kind_none_and_no_fill_is_not_drawn(tmp_path):
    h = HwpMake()
    assert _shape_floats(tmp_path, h.drawing("$rec", 10000, 5000, line=None)) == []
    fl, = _shape_floats(tmp_path, h.drawing("$rec", 10000, 5000, line=None, fill="FFFFFF"), name="e.hwp")
    assert fl.chart.line is None and fl.chart.fill == "FFFFFF"


def test_rounded_rectangle_and_ellipse(tmp_path):
    h = HwpMake()
    r, e = _shape_floats(tmp_path, h.drawing("$rec", 10000, 4000, ratio=20), h.drawing("$ell", 6000, 6000))
    assert r.chart.geometry == "roundRect" and r.chart.radius == pytest.approx(0.2)
    assert e.chart.geometry == "ellipse"


def test_drawn_line_ends_and_flips(tmp_path):
    h = HwpMake()
    a, b, c = _shape_floats(tmp_path, h.drawing("$lin", 10000, 0), h.drawing("$lin", 10000, 4000, flip=1),
                            h.drawing("$lin", 10000, 4000, ends=(0, 1, 1, 0), flip=2))
    assert a.chart.geometry == "line" and a.chart.points == ((0.0, 0.0), (1.0, 1.0)) and a.height == 0.0  # flat: across
    assert b.chart.points == ((1.0, 0.0), (0.0, 1.0))  # flipped across
    assert c.chart.points == ((0.0, 0.0), (1.0, 1.0))  # its ends (0, 1)-(1, 0) flipped up and down


def test_a_vertical_line_keeps_a_width_above_nothing(tmp_path):
    h = HwpMake()
    fl, = _shape_floats(tmp_path, h.drawing("$lin", 0, 30000))
    assert 0 < fl.width < 1 and fl.height == 300.0


def test_group_parts_each_at_their_place_scaled(tmp_path):
    h = HwpMake()
    parts = [("$rec", 0, 0, 4000, 3000, ("000000", 33, 1), None), ("$ell", 6000, 1000, 4000, 2000, ("000000", 33, 1), None)]
    # the group is 10000 by 3000 of its own, drawn 20000 by 6000: every part twice the size
    g = h.drawing("$con", 10000, 3000, h_off=1000, v_off=500, parts=parts)

    def build(level):  # the control's size set to twice the group's own
        out = g(level)
        return out[:20] + struct.pack("<II", 20000, 6000) + out[28:]  # record header, id, attr, offsets
    a, b = _shape_floats(tmp_path, build)
    assert (a.h_off, a.v_off, a.width, a.height) == (10.0, 5.0, 80.0, 60.0)
    assert (b.h_off, b.v_off, b.width, b.height) == (10.0 + 120.0, 5.0 + 20.0, 80.0, 40.0)
    assert b.chart.geometry == "ellipse"


def test_rotated_drawing_noted(tmp_path):
    h = HwpMake()
    h.para([("ctl", h.drawing("$rec", 10000, 5000, rot=45), 0)], segs=[SEG])
    doc = read(tmp_path, h)
    assert any("rotated" in k for k in doc.unsupported)


def test_text_box_outline_from_its_line(tmp_path):
    h = HwpMake()
    box = h.text_box([([("t", "상자", 0)], [SEG])], 20000, 5000, line=("0000FF", 50, 1))
    fl, = _shape_floats(tmp_path, box)
    assert fl.kind == "textbox" and fl.chart.line == "0000FF" and fl.chart.width == 0.5


def test_drawn_shapes_reach_the_pdf(tmp_path):
    h = HwpMake()
    h.master([([("ctl", h.drawing("$lin", 40000, 0, v_off=5000), 0)], [SEG])])
    h.para([("ctl", h.drawing("$ell", 10000, 5000, v_off=20000), 0), ("t", "본문", 0)], segs=[SEG])
    path = h.write(tmp_path / "p.hwp")
    out = tmp_path / "p.pdf"
    officeport.convert(path, out)
    import pypdfium2 as pdfium
    page = pdfium.PdfDocument(str(out))[0]
    paths = [o.get_bounds() for o in page.get_objects() if o.type == 2]
    assert any(b[2] - b[0] > 350 and b[3] - b[1] < 2 for b in paths)  # the master's rule across the page
    assert any(abs((b[2] - b[0]) - 100) < 2 and abs((b[3] - b[1]) - 50) < 2 for b in paths)  # the ellipse


def test_wide_borders_read_and_drawn_across_the_column(tmp_path):
    h = HwpMake()
    bf = h.border_fill([(1, 2, "000000")] * 4)
    h.para([("t", "x", 0)], shape=h.para_shape(fill=bf, left=2000, right=2000, wide=True), segs=[SEG])
    h.para([("t", "y", 0)], shape=h.para_shape(fill=bf, left=2000, right=2000), segs=[(0, 1600, 1000, 850, 600)])
    a, b = paras(read(tmp_path, h))
    assert a.pp.get("borders_wide") and not b.pp.get("borders_wide")
    border = {"left": ("single", 1.0, 0.0, "000000")}
    lefts = []
    for wide in (True, False):
        frag = _layout([_para("x", ind_left=20.0, borders=border, borders_flat=True, borders_wide=wide)])[0]["placed"][0][0]
        lefts.append(min(op[1] for op in frag.ops if op[0] == "L"))
    assert lefts[0] < 1.0 and lefts[1] > 18.0
