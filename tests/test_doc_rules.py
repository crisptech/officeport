# SPDX-License-Identifier: MIT OR Apache-2.0
"""Rules seen in Word's own PDFs of old .doc files: line numbers, notes with their own marks, characters put in by number,
very low lines, a tall line at the foot of a page, and a number after an opening page break."""

from __future__ import annotations

import struct
import sys
from pathlib import Path

import pytest
from docmake import DocMake, sprm
from fixtures import DOC_RELS, SECTION, para, write_docx
from pptmake import box, rec, sp
from test_beside import EXACT, parts

import officeport
from officeport import layout
from officeport.model import Floating, in_line

SPECIAL = sprm(0x0855, b"\x01")


def pages_of(path) -> list:
    return layout.layout(officeport.read_document(path))[0]


def texts(page: dict) -> list:
    return [line[3] for line in parts(page)]


# --- line numbers ---

def numbered(tmp_path, more: bytes = b"", skip: int = -1) -> Path:
    """Two pages of three lines each."""
    d = DocMake()
    d.style(0, name="Normal")
    d.style(1, stk=2, chpx=sprm(0x4A43, struct.pack("<H", 40)), name="Zeilennummer", sti=40)
    for k in range(6):
        d.para(f"word{k}", papx=(sprm(0x2407, b"\x01") if k == 3 else b"") + (sprm(0x240C, b"\x01") if k == skip else b""))
    d.sepx = sprm(0x5015, struct.pack("<H", 1)) + more
    return d.write(tmp_path / "a.doc")


def numbers(page: dict) -> list:
    return ["".join(op[6]) for op in page["ops"] if op[0] == "T" and "".join(op[6]).isdigit()]


@pytest.mark.parametrize(("restart", "second"), [(b"\0", "123"), (b"\1", "456"), (b"\2", "456")])
def test_line_numbers_begin_again_where_the_file_says(tmp_path, restart, second):
    found = [numbers(p) for p in pages_of(numbered(tmp_path, sprm(0x3013, restart)))]
    assert found == [list("123"), list(second)]


def test_the_restart_of_line_numbers_is_read(tmp_path):
    for value, name in ((b"\0", "newPage"), (b"\1", "newSection"), (b"\2", "continuous")):
        assert officeport.read_document(numbered(tmp_path, sprm(0x3013, value))).final_section.line_numbers[2] == name


def test_line_numbers_begin_again_on_every_page_when_nothing_is_said(tmp_path):
    assert [numbers(p) for p in pages_of(numbered(tmp_path))] == [list("123"), list("123")]


def test_a_paragraph_can_go_without_line_numbers(tmp_path):
    page = pages_of(numbered(tmp_path, skip=1))[0]
    assert numbers(page) == ["1", "2"]
    at = {"".join(op[6]): op[2] for op in page["ops"] if op[0] == "T"}
    assert at["2"] == at["word2"]


def test_line_numbers_stand_as_far_from_the_text_as_the_file_says(tmp_path):
    def gap(more):
        ops = [op for op in pages_of(numbered(tmp_path, more))[0]["ops"] if op[0] == "T"]
        return next(op[1] for op in ops if "".join(op[6]) == "word0") - next(op[1] for op in ops if "".join(op[6]) == "1")
    assert gap(sprm(0x9016, struct.pack("<H", 800))) - gap(sprm(0x9016, struct.pack("<H", 400))) == pytest.approx(20)


def test_line_numbers_wear_their_own_style_whatever_its_name(tmp_path):
    ops = [op for op in pages_of(numbered(tmp_path))[0]["ops"] if op[0] == "T"]
    assert {op[4] for op in ops if "".join(op[6]).isdigit()} == {20.0}
    assert {op[4] for op in ops if "".join(op[6]).startswith("word")} == {10.0}


def test_line_numbers_begin_again_in_a_new_section_only(tmp_path):
    lines = '<w:lnNumType w:countBy="1" w:restart="newSection"/></w:sectPr>'
    first = SECTION.replace("</w:sectPr>", lines)
    body = para("a") + '<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>b</w:t></w:r></w:p>' + para("c", first) + para("d")
    found = [numbers(p) for p in pages_of(write_docx(tmp_path / "a.docx", body, first))]
    assert found[0][0] == "1" and found[1][-1] == str(int(found[1][0]) + len(found[1]) - 1) and int(found[1][0]) > 1
    assert found[2] == ["1"]


# --- notes ---

def noted(tmp_path, mark: str, runs: list, kinds: tuple, tables: tuple = (2, 3)) -> Path:
    """'Aa<mark> bb<02> cc' with a note for each mark."""
    d = DocMake()
    at = 2, 2 + len(mark) + 3
    d.para(f"Aa{mark} bb\x02 cc", runs=[(2, b""), *runs, (3, b""), (1, SPECIAL)])
    d.para(f"{mark} own note", story=d.notes, runs=runs)
    d.para("\x02 counted note", story=d.notes, runs=[(1, SPECIAL)])
    own, total = len(mark) + 10, len(mark) + 10 + 15
    d.tables[tables[0]] = struct.pack("<iiihh", *at, len(mark) + 10, *kinds)
    d.tables[tables[1]] = struct.pack("<iiii", 0, own, total, total + 1)
    if tables[0] != 2:  # endnotes: their text comes after the (empty) footnotes and headers
        d.ccp_extra = {4: 0, 8: total}
    return d.write(tmp_path / "a.doc")


def test_a_note_with_its_own_mark_is_kept_and_not_counted(tmp_path):
    path = noted(tmp_path, "*", [(1, b"")], (0, 1))
    document = officeport.read_document(path)
    marks = [i for i in document.blocks[0].items if i.kind == "fn"]
    assert [i.text for i in marks] == ["*", "1"]
    assert [i.data in document.own_marks for i in marks] == [True, False]  # the writers have to know
    assert "".join(i.text for i in document.blocks[0].items) == "Aa* bb1 cc"
    assert ["".join(i.text for i in document.footnotes[i.data][0].items) for i in marks] == ["* own note", "1 counted note"]
    foot = " ".join(texts(pages_of(path)[0]))
    assert "own note" in foot and "counted note" in foot


def test_a_mark_of_its_own_can_be_a_character_put_in_by_number(tmp_path):
    symbol = sprm(0x6A09, struct.pack("<HH", 0, 0x2020))
    document = officeport.read_document(noted(tmp_path, "(", [(1, symbol)], (0, 1)))
    assert [i.text for i in document.blocks[0].items if i.kind == "fn"] == ["†", "1"]


def test_an_endnote_with_its_own_mark_is_kept_and_not_counted(tmp_path):
    document = officeport.read_document(noted(tmp_path, "*", [(1, b"")], (0, 1), (46, 47)))
    assert [i.text for i in document.blocks[0].items if i.data and i.data[0] == "endnote"] == ["*", "i"]
    assert len(document.endnotes) == 2


@pytest.mark.parametrize("flag", [b"", SPECIAL])
def test_a_character_put_in_by_number_is_shown_with_or_without_its_flag(tmp_path, flag):
    d = DocMake()
    d.para("a(b(", runs=[(1, b""), (1, sprm(0x6A09, struct.pack("<HH", 0, 0x2020)) + flag)])
    document = officeport.read_document(d.write(tmp_path / "a.doc"))
    assert "".join(i.text for i in document.blocks[0].items) == "a†b("


def test_a_notes_number_looks_as_its_own_mark_says(tmp_path):
    raised = sprm(0x2A48, b"\x01") + sprm(0x4A43, struct.pack("<H", 28))
    d = DocMake()
    d.para("Main\x02 text", runs=[(4, b""), (1, SPECIAL)])
    d.para("\x02 The note.", story=d.notes, runs=[(1, SPECIAL + raised)])
    d.tables[2] = struct.pack("<iih", 4, 12, 1)
    d.tables[3] = struct.pack("<iii", 0, 12, 13)
    document = officeport.read_document(d.write(tmp_path / "a.doc"))
    call = next(i for i in document.blocks[0].items if i.kind == "fn")
    first, rest = document.footnotes[call.data][0].items
    assert (call.text, call.rp.get("vert")) == ("1", None)  # nothing says it is raised
    assert (first.text, first.rp.get("vert"), first.rp["sz"]) == ("1", "superscript", 14.0) and rest.text == " The note."


def test_a_note_without_a_mark_at_its_start_shows_none(tmp_path):
    d = DocMake()
    d.para("Main\x02 text", runs=[(4, b""), (1, SPECIAL)])
    d.para("The note.", story=d.notes)
    d.tables[2] = struct.pack("<iih", 4, 10, 1)
    d.tables[3] = struct.pack("<iii", 0, 10, 11)
    document = officeport.read_document(d.write(tmp_path / "a.doc"))
    assert ["".join(i.text for i in b[0].items) for b in document.footnotes.values()] == ["The note."]


def test_text_after_an_endnote_in_the_same_run_is_not_part_of_its_mark(tmp_path):
    notes = ('<?xml version="1.0" encoding="UTF-8"?><w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
             '<w:endnote w:id="2"><w:p><w:r><w:t>end</w:t></w:r></w:p></w:endnote></w:endnotes>')
    rels = DOC_RELS.replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                                                'relationships/endnotes" Target="endnotes.xml"/></Relationships>')
    path = write_docx(tmp_path / "a.docx", '<w:p><w:r><w:t>a</w:t><w:endnoteReference w:id="2"/><w:t>b</w:t></w:r></w:p>',
                      extra={"word/endnotes.xml": notes, "word/_rels/document.xml.rels": rels})
    items = officeport.read_document(path).blocks[0].items
    assert [i.text for i in items] == ["a", "i", "b"] and items[1].data == ("endnote", "2")


# --- bold and the like, relative to the style ---

@pytest.mark.parametrize(("para_style", "char_style", "own", "bold"), [
    (0, None, 0x81, True), (1, None, 0x81, False), (1, None, 0x80, True), (0, None, 0x80, False),
    (0, 2, None, True), (1, 2, None, False),  # the character style says "the opposite" too
    (0, 2, 0x81, False), (1, 2, 0x81, True), (0, 2, 0x80, True), (0, 3, None, True), (0, 3, 0, False)])
def test_bold_that_is_the_opposite_of_the_style_counts_the_character_style(tmp_path, para_style, char_style, own, bold):
    d = DocMake()
    d.style(0, name="Normal")
    d.style(1, chpx=sprm(0x0835, b"\x01"), name="Bold paragraph")
    d.style(2, stk=2, chpx=sprm(0x0835, b"\x81"), name="Strong")
    d.style(3, stk=2, base=2, name="Based on strong")
    chpx = (sprm(0x4A30, struct.pack("<H", char_style)) if char_style else b"") + (
        sprm(0x0835, bytes([own])) if own is not None else b"")
    d.para("word", istd=para_style, runs=[(4, chpx)])
    items = officeport.read_document(d.write(tmp_path / "a.doc")).blocks[0].items
    assert bool(items[0].rp.get("b")) == bold


# --- the height of lines ---

def test_a_line_of_a_twip_or_two_takes_no_more_than_that(tmp_path):
    def last(filler):
        body = para("a", EXACT) + para("", f'<w:spacing w:before="0" w:after="0" w:line="{filler}" w:lineRule="exact"/>') * 10 + para("b", EXACT)
        return parts(pages_of(write_docx(tmp_path / "a.docx", body))[0])[-1][0]
    assert last(21) - last(1) == pytest.approx(10.0)
    assert last(2) - last(1) == pytest.approx(0.5)


ROOM = 697.9  # the text height of the fixtures' page


def foot(tmp_path, last: str, used: int) -> list:
    """Pages of `used` lines of 20 pt, a filler of 10 pt, and one more line."""
    filler = '<w:spacing w:before="0" w:after="0" w:line="{}" w:lineRule="exact"/>'
    body = para("x", EXACT) * 33 + para("y", filler.format(used)) + para("last", last)
    return pages_of(write_docx(tmp_path / "a.docx", body))


def test_only_the_letters_of_a_widely_spaced_line_have_to_fit_at_the_foot_of_a_page(tmp_path):
    double = '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="auto"/><w:widowControl w:val="0"/>'
    single = double.replace("480", "240")
    fits = int((ROOM - 660 - 16) * 20)  # room for the letters, not for the space below them
    assert len(foot(tmp_path, single, fits)) == 1
    assert len(foot(tmp_path, double, fits)) == 1
    assert len(foot(tmp_path, double, int((ROOM - 660 - 8) * 20))) == 2  # no room for the letters
    least = '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="atLeast"/>'
    assert len(foot(tmp_path, least, fits)) == 2


# --- a number after a page break ---

NUMBER = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'


def test_a_number_stands_after_the_page_break_that_opens_its_paragraph(tmp_path):
    def body(run):
        return para("before") + f"<w:p><w:pPr>{NUMBER}</w:pPr>{run}<w:r><w:t>Heading</w:t></w:r></w:p>"
    broken = '<w:r><w:br w:type="page"/></w:r>'
    one, two = pages_of(write_docx(tmp_path / "a.docx", body(broken)))
    assert texts(one) == ["before"]
    alone = [t for t in texts(pages_of(write_docx(tmp_path / "b.docx", body("")))[0]) if t != "before"]
    assert texts(two) == alone and " ".join(alone) != "Heading"
    marks = [op for op in two["ops"] if op[0] == "T"]
    assert len({round(op[2], 1) for op in marks}) == 1  # on one line


def test_only_the_first_line_after_the_break_has_the_first_lines_indent(tmp_path):
    ppr = NUMBER + '<w:ind w:left="1440" w:hanging="720"/>'
    long = "word " * 60
    body = f'<w:p><w:pPr>{ppr}</w:pPr><w:r><w:br w:type="page"/></w:r><w:r><w:t>{long}</w:t></w:r></w:p>'
    found = parts(pages_of(write_docx(tmp_path / "a.docx", body))[1])
    lefts = [round(line[1]) for line in found]
    assert lefts[0] == 72 + 36 and set(lefts[1:]) == {72 + 72} and len(lefts) >= 3


# --- the scorer ---

def test_the_scorer_reads_a_size_that_is_in_the_matrix(tmp_path):
    pytest.importorskip("pypdfium2")
    sys.path.insert(0, str(Path(__file__).parents[1] / "benchmarks"))
    import scoring

    def pdf(content: bytes) -> Path:
        objects = [b"<</Type/Catalog/Pages 2 0 R>>", b"<</Type/Pages/Kids[3 0 R]/Count 1>>",
                   b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 600 800]/Contents 4 0 R/Resources<</Font<</F 5 0 R>>>>>>",
                   b"<</Length %d>>stream\n%s\nendstream" % (len(content), content),
                   b"<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>"]
        out, at = bytearray(b"%PDF-1.4\n"), []
        for k, o in enumerate(objects, 1):
            at.append(len(out))
            out += b"%d 0 obj" % k + o + b"endobj\n"
        start = len(out)
        out += b"xref\n0 6\n0000000000 65535 f \n" + b"".join(b"%010d 00000 n \n" % a for a in at)
        out += b"trailer<</Size 6/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % start
        path = tmp_path / "a.pdf"
        path.write_bytes(out)
        return path

    # two words 12 pt apart: one line at 12 points, however the size is written
    plain = scoring.extract(pdf(b"BT /F 12 Tf 100 700 Td (one) Tj 33 0 Td (two) Tj ET"))
    mac = scoring.extract(pdf(b"BT /F 1 Tf 12 0 0 12 100 700 Tm (one) Tj 12 0 0 12 133 700 Tm (two) Tj ET"))
    assert plain.lines == mac.lines and [line.text for line in mac.lines[0]] == ["onetwo"]



# --- drawn objects in the line of text ---

def drawn_in_line(tmp_path, frame: bytes | None, width: int = 2000, height: int = 1000, relative: tuple = (3, 3), anchor: bool = True,
                  turn: int = 0, held: bytes | None = None) -> Path:
    """A letter, an object of 100 x 50 pt anchored there, the frame that keeps its place (its property record), a letter; then a paragraph."""
    m = DocMake()
    props = {0x0390: relative[0], 0x0392: relative[1], 0x0181: 0x0000FF, 0x0004: turn << 16}
    drawing = box(0xF002, box(0xF003, box(0xF004, rec(0xF009, bytes(16), 0, 1), rec(0xF00A, struct.pack("<II", 1024, 5), 0, 2)),
                              sp(1, props=props, spid=1025)))
    m.tables[50] = box(0xF000) + b"\0" + drawing
    m.tables[40] = struct.pack("<ii", 1, 6) + struct.pack("<iiiiiHi", 1025, 0, 0, 2000, 1000, 3 << 5, 0)
    inner = box(0xF004, rec(0xF00A, struct.pack("<II", 1026, 0xA00), 75, 2), frame or b"") if held is None else held
    m.data = struct.pack("<iHh", 68 + len(inner), 68, 0x64) + bytes(20) + struct.pack("<hhHH", width, height, 1000, 1000) + bytes(32) + inner
    pic = SPECIAL + sprm(0x6A03, struct.pack("<I", 0))
    m.para("A" + ("\x08" if anchor else "") + "\x01B", runs=[(1, b""), *([(1, SPECIAL)] if anchor else []), (1, pic)])
    m.para("C")
    return m.write(tmp_path / "in.doc")


IN_LINE = rec(0xF122, struct.pack("<HI", 0x053F, 0x00010001), 1, 3)


def test_an_object_in_the_line_of_an_old_word_file_takes_its_place_there(tmp_path):
    path = drawn_in_line(tmp_path, IN_LINE)
    doc = officeport.read_document(path)
    assert [i.kind for i in doc.blocks[0].items] == ["t", "img", "t"]
    found = doc.blocks[0].items[1].data
    assert (found.kind, found.width, found.height) == ("shape", 100.0, 50.0) and not doc.unsupported
    a, b, c = parts(pages_of(path)[0])
    assert b[1] - a[1] > 100 and b[0] == a[0] and c[0] - b[0] < 20  # B stands past the object, on its foot


def test_what_is_turned_in_the_line_stays_turned(tmp_path):
    found = officeport.read_document(drawn_in_line(tmp_path, IN_LINE, turn=30)).blocks[0].items[1].data
    assert found.kind == "group" and found.chart[0].turn == 30.0


def test_only_a_plain_object_goes_into_the_line_without_a_group():
    plain = in_line(Floating(10.0, 5.0, "shape", part="p.png"), None).data
    assert (plain.kind, plain.part, plain.width, plain.height) == ("shape", "p.png", 10.0, 5.0)
    for f in (Floating(10.0, 5.0, "textbox"), Floating(10.0, 5.0, "shape", h_off=1.0), Floating(10.0, 5.0, "shape", v_off=1.0)):
        found = in_line(f, None).data
        assert found.kind == "group" and found.chart == [f]


@pytest.mark.parametrize("more", [{"anchor": False}, {"relative": (2, 3)}, {"relative": (3, 2)}])
def test_a_frame_beside_no_object_in_the_line_only_keeps_its_place(tmp_path, more):
    doc = officeport.read_document(drawn_in_line(tmp_path, IN_LINE, **more))
    frame = doc.blocks[0].items[-2]
    assert (frame.kind, frame.data.kind, frame.data.width) == ("img", "box", 100.0) and not doc.unsupported


@pytest.mark.parametrize("frame", [None, rec(0xF122, struct.pack("<HI", 0x053F, 0x00010000), 1, 3)])
def test_an_empty_frame_is_named_and_keeps_its_place(tmp_path, frame):
    doc = officeport.read_document(drawn_in_line(tmp_path, frame))
    assert [i.kind for i in doc.blocks[0].items] == ["t", "anchor", "img", "t"] and doc.blocks[0].items[2].data.height == 50.0
    assert dict(doc.unsupported) == {"pictures the file has only an empty frame for": 1}
    doc = officeport.read_document(drawn_in_line(tmp_path, None, held=box(0xF004)))  # a frame that says nothing of itself
    assert dict(doc.unsupported) == {"pictures the file has only an empty frame for": 1}


def test_a_frame_of_no_size_and_a_picture_that_is_broken_are_left_out(tmp_path):
    doc = officeport.read_document(drawn_in_line(tmp_path, IN_LINE, width=0))
    assert [i.kind for i in doc.blocks[0].items] == ["t", "anchor", "t"]
    assert dict(doc.unsupported) == {"pictures that could not be read": 1}
    doc = officeport.read_document(drawn_in_line(tmp_path, None, held=rec(0xF01A, bytes(6))))  # too short for a metafile
    assert [i.kind for i in doc.blocks[0].items] == ["t", "anchor", "t"]
    assert dict(doc.unsupported) == {"pictures that could not be read": 1}
