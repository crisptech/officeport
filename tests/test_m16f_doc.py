"""M16 16f: Word 97-2003 documents (.doc) read into the document model, one test per reader rule, on files made by
docmake.py (written from [MS-DOC] and [MS-CFB], independent of the reader)."""

from __future__ import annotations

import struct

import pytest
from docmake import DocMake, cfb, sprm

import officeport
from officeport import doc as word97
from officeport.cfb import CompoundFile
from officeport.errors import OfficeportError
from officeport.model import Floating, Paragraph, Table


def read(tmp_path, d: DocMake, unicode: bool = True):
    return word97.read(d.write(tmp_path / "t.doc", unicode))


def paras(document):
    return [b for b in document.blocks if isinstance(b, Paragraph)]


def text(p: Paragraph) -> str:
    return "".join(i.text for i in p.items if i.kind == "t")


def test_unicode_and_8bit_pieces_give_the_same_text(tmp_path):
    for unicode in (True, False):
        d = DocMake()
        d.para("“Quoted” café")
        assert text(paras(read(tmp_path, d, unicode))[0]) == "“Quoted” café"


def test_character_runs_carry_bold_size_and_colour(tmp_path):
    d = DocMake()
    d.para("Bold rest", runs=[(4, sprm(0x0835, b"\x01") + sprm(0x4A43, struct.pack("<H", 28)) + sprm(0x6870, b"\x11\x22\x33\x00"))])
    items = paras(read(tmp_path, d))[0].items
    assert items[0].text == "Bold" and items[0].rp.get("b") and items[0].rp["sz"] == 14.0 and items[0].rp["color"] == "112233"
    assert not items[1].rp.get("b") and items[1].rp["sz"] == 10.0


def test_a_toggle_of_0x81_turns_the_style_bold_off(tmp_path):
    d = DocMake()
    d.style(0, papx=b"", chpx=sprm(0x0835, b"\x01"), name="Normal")
    d.para("Plain bold", runs=[(5, sprm(0x0835, b"\x81"))])
    items = paras(read(tmp_path, d))[0].items
    assert not items[0].rp.get("b") and items[1].rp.get("b")


def test_paragraph_properties_justification_indents_spacing_and_line(tmp_path):
    d = DocMake()
    pp = (sprm(0x2403, b"\x01") + sprm(0x845E, struct.pack("<h", 720)) + sprm(0x8460, struct.pack("<h", -360))
          + sprm(0xA413, struct.pack("<H", 240)) + sprm(0x6412, struct.pack("<hh", -300, 0)))
    d.para("Centred", papx=pp)
    p = paras(read(tmp_path, d))[0].pp
    assert (p["jc"], p["ind_left"], p["ind_first"], p["sp_before"]) == ("center", 36.0, -18.0, 12.0)
    assert (p["line"], p["line_rule"]) == (300, "exact")


def test_a_style_inherits_from_its_base(tmp_path):
    d = DocMake()
    d.style(0, papx=sprm(0xA414, struct.pack("<H", 200)), name="Normal")
    d.style(1, base=0, papx=sprm(0x2403, b"\x02"), chpx=sprm(0x0836, b"\x01"), name="Child")
    d.para("Styled", istd=1)
    p = paras(read(tmp_path, d))[0]
    assert p.pp["jc"] == "right" and p.pp["sp_after"] == 10.0 and p.items[0].rp.get("i")


def test_a_page_field_shows_the_page_and_hides_its_code(tmp_path):
    d = DocMake()
    d.para("Page \x13 PAGE \x141\x15 of \x13 NUMPAGES \x149\x15 \x13 REF x \x14shown\x15")
    items = paras(read(tmp_path, d))[0].items
    kinds = [i.kind for i in items]
    assert "page" in kinds and "pages" in kinds
    joined = "".join(i.text for i in items if i.kind == "t")
    assert "PAGE" not in joined and "REF" not in joined and "shown" in joined


def test_hidden_and_deleted_text_is_left_out(tmp_path):
    d = DocMake()
    d.para("keepHIDEgoneend", runs=[(4, b""), (4, sprm(0x083C, b"\x01")), (4, sprm(0x0800, b"\x01"))])
    assert text(paras(read(tmp_path, d))[0]) == "keepend"


def tdef(widths, merged=()):
    centers = [0]
    for w in widths:
        centers.append(centers[-1] + w)
    tcs = b"".join(struct.pack("<HH", 2 if k in merged else 0, 0) + b"\0" * 16 for k in range(len(widths)))
    return sprm(0xD608, bytes([len(widths)]) + struct.pack(f"<{len(centers)}h", *centers) + tcs)


def test_table_cells_end_at_cell_marks_and_the_row_mark_gives_widths_and_merges(tmp_path):
    d = DocMake()
    intbl = sprm(0x2416, b"\x01")
    d.para("A", papx=intbl, mark="\x07")
    d.para("B", papx=intbl, mark="\x07")
    d.para("C", papx=intbl, mark="\x07")
    d.para("", papx=intbl + sprm(0x2417, b"\x01") + tdef([1440, 2880, 720], merged=(2,)), mark="\x07")
    for t in "DEF":
        d.para(t, papx=intbl, mark="\x07")
    d.para("", papx=intbl + sprm(0x2417, b"\x01") + tdef([1440, 2880, 720]), mark="\x07")
    d.para("after")
    blocks = read(tmp_path, d).blocks
    table = blocks[0]
    assert isinstance(table, Table)
    cells = table.rows[0].cells
    assert len(cells) == 2 and cells[0].width == 72.0 and cells[1].width == 180.0 and cells[1].span == 2
    assert text(cells[0].blocks[0]) == "A" and text(blocks[1]) == "after" and len(table.rows[1].cells) == 3


def test_the_section_sets_page_size_and_margins(tmp_path):
    d = DocMake()
    d.sepx = (sprm(0xB01F, struct.pack("<H", 11906)) + sprm(0xB020, struct.pack("<H", 16838))
              + sprm(0xB021, struct.pack("<H", 1134)) + sprm(0x9023, struct.pack("<h", 1417)))
    d.para("x")
    s = read(tmp_path, d).final_section
    assert (round(s.page_width, 1), round(s.page_height, 1), round(s.left, 1), round(s.top, 2)) == (595.3, 841.9, 56.7, 70.85)


def lists(two=False):
    """PlfLst with one list (decimal, "%1.", indent 720/-360) and PlfLfo with one or two LFOs pointing at it."""
    lvls = b""
    for lvl in range(9):
        papx = sprm(0x845E, struct.pack("<h", 720 * (lvl + 1))) + sprm(0x8460, struct.pack("<h", -360))
        xst = (chr(lvl) + ".").encode("utf-16-le")
        lvlf = struct.pack("<iBB", 1, 0, 0) + bytes([1, 0, 0, 0, 0, 0, 0, 0, 0]) + b"\x00" + struct.pack("<iI", 0, 0)
        lvlf += bytes([0, len(papx), 0, 0])
        lvls += lvlf + papx + struct.pack("<H", 2) + xst
    lstf = struct.pack("<ii", 77, 0) + b"\0" * 18 + bytes([0, 0])
    plflst = struct.pack("<h", 1) + lstf + lvls
    if not two:
        plflfo = struct.pack("<i", 1) + struct.pack("<iiiBBBB", 77, 0, 0, 0, 0, 0, 0) + struct.pack("<I", 0)
        return {73: plflst, 74: plflfo}
    # the second LFO starts level 1 at 5 (an LFOLVL with fStartAt); the first has no overrides but its LFOData
    lfos = struct.pack("<iiiBBBB", 77, 0, 0, 0, 0, 0, 0) + struct.pack("<iiiBBBB", 77, 0, 0, 1, 0, 0, 0)
    data = struct.pack("<I", 0) + struct.pack("<I", 0) + struct.pack("<iI", 5, 0x10)
    return {73: plflst, 74: struct.pack("<i", 2) + lfos + data}


def test_list_numbers_count_up_and_the_level_gives_the_indent(tmp_path):
    d = DocMake()
    d.tables.update(lists())
    li = sprm(0x460B, struct.pack("<H", 1)) + sprm(0x260A, b"\x00")
    d.para("one", papx=li)
    d.para("two", papx=li)
    ps = paras(read(tmp_path, d))
    assert [p.label.text for p in ps] == ["1.", "2."]
    assert ps[0].pp["ind_left"] == 36.0 and ps[0].pp["ind_first"] == -18.0


def test_a_paragraphs_own_indent_wins_over_its_list_level(tmp_path):
    d = DocMake()
    d.tables.update(lists())
    d.para("own", papx=sprm(0x460B, struct.pack("<H", 1)) + sprm(0x845E, struct.pack("<h", 2880)))
    assert paras(read(tmp_path, d))[0].pp["ind_left"] == 144.0


def test_every_lfo_has_its_data_so_the_second_list_is_found(tmp_path):
    d = DocMake()
    d.tables.update(lists(two=True))
    d.para("second", papx=sprm(0x460B, struct.pack("<H", 2)))
    assert paras(read(tmp_path, d))[0].label.text == "5."


def test_automatic_spacing_is_read_beside_the_written_spacing(tmp_path):
    d = DocMake()
    d.para("x", papx=sprm(0xA413, struct.pack("<H", 100)) + sprm(0x245B, b"\x01"))
    pp = paras(read(tmp_path, d))[0].pp
    assert pp["sp_before"] == 5.0 and pp.get("auto_before") is True


def test_a_frame_at_the_foot_of_the_text_floats_on_the_next_paragraph(tmp_path):
    d = DocMake()
    frame = sprm(0x261B, b"\x80") + sprm(0x8419, struct.pack("<h", -12)) + sprm(0x841A, struct.pack("<h", 4000))
    d.para("note text", papx=frame)
    d.para("body")
    ps = paras(read(tmp_path, d))
    assert len(ps) == 1 and text(ps[0]) == "body"
    anchor = ps[0].items[0]
    assert anchor.kind == "anchor" and isinstance(anchor.data, Floating) and anchor.data.v_align == "bottom"
    assert anchor.data.h_rel == "page" and anchor.data.width == 200.0 and text(anchor.data.blocks[0]) == "note text"


def test_footnote_references_become_notes_with_their_text(tmp_path):
    d = DocMake()
    d.para("Main\x02 text", runs=[(4, b""), (1, sprm(0x0855, b"\x01"))])
    d.para("\x02 The note.", story=d.notes, runs=[(1, sprm(0x0855, b"\x01"))])
    d.tables[2] = struct.pack("<iih", 4, 12, 1)  # PlcffndRef: the reference at cp 4, one FRD (auto-numbered)
    d.tables[3] = struct.pack("<iii", 0, 12, 13)  # PlcffndTxt: the note's text, then the guard
    document = read(tmp_path, d)
    fn = [i for i in paras(document)[0].items if i.kind == "fn"]
    assert len(fn) == 1 and fn[0].text == "1"
    assert "The note." in text(document.footnotes[fn[0].data][0])


def test_a_header_story_goes_to_its_section(tmp_path):
    d = DocMake()
    d.para("body")
    d.para("Head", story=d.headers)
    d.para("", story=d.headers)
    # PlcfHdd: 6 separator stories (empty), then even header (empty) and odd header 0..5, then the rest empty
    cps = [0] * 7 + [0, 5] + [6] * 5
    d.tables[11] = struct.pack(f"<{len(cps)}i", *cps)
    s = read(tmp_path, d).final_section
    assert text(s.headers["default"][0]) == "Head"


def test_an_encrypted_document_is_refused_with_a_reason(tmp_path):
    d = DocMake()
    d.encrypted = True
    d.para("secret")
    with pytest.raises(OfficeportError, match="encrypted"):
        read(tmp_path, d)


def test_convert_lays_out_a_doc_as_a_pdf(tmp_path):
    d = DocMake()
    d.para("Hello from a Word 97 file")
    src = d.write(tmp_path / "t.doc")
    report = officeport.convert(src, tmp_path / "t.pdf")
    assert report["pages"] == 1 and (tmp_path / "t.pdf").read_bytes()[:5] == b"%PDF-"


@pytest.mark.parametrize("damage", ["loop", "past_end", "cut_short"])
def test_damaged_compound_files_raise_and_never_hang(damage):
    def hurt(chains, starts, dir_start):
        if damage == "loop":
            chains[starts[1]] = starts[1]  # a chain that points at itself
        elif damage == "past_end":
            chains[starts[1]] = 9999
        else:
            chains[starts[1]] = 0xFFFFFFFE  # the chain ends before the stream's size

    data = cfb({"1Table": b"t" * 5000, "WordDocument": b"w" * 9000}, fat_damage=hurt)
    with pytest.raises(OfficeportError):
        cf = CompoundFile(data)
        cf.read("WordDocument")
        cf.read("1Table")


def test_a_difat_that_points_past_the_file_raises():
    data = bytearray(cfb({"WordDocument": b"w" * 5000}))
    struct.pack_into("<II", data, 68, 7, 5)  # first DIFAT sector far past the end, 5 of them
    with pytest.raises(OfficeportError):
        CompoundFile(bytes(data))


def test_a_story_that_starts_before_the_text_is_an_error_not_a_crash(tmp_path, monkeypatch):
    # found by the 16f-2 damaged-file run: a PlcfHdd position before the start of the text raised an IndexError
    d = DocMake()
    d.para("body")
    d.para("Head", story=d.headers)
    cps = [0] * 7 + [-100000, 5] + [6] * 5
    d.tables[11] = struct.pack(f"<{len(cps)}i", *cps)
    path = d.write(tmp_path / "t.doc")
    with pytest.raises(OfficeportError, match="can't be read"):
        word97.read(path)
    with pytest.raises(OfficeportError, match="can't be read"):
        officeport.write_document(path, tmp_path / "t.docx")
    monkeypatch.setenv("OFFICEPORT_DEBUG", "1")
    with pytest.raises(IndexError):
        word97.read(path)
