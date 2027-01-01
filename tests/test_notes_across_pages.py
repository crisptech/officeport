# SPDX-License-Identifier: MIT OR Apache-2.0
"""Footnotes that go on at the foot of the next page, as Word's PDFs show them: the line that calls a note stays when the
note's beginning fits, the note fills the page and its other lines come first at the foot of the next one."""

from __future__ import annotations

import pytest
from fixtures import NS, SECTION, para, write_docx
from test_beside import EXACT, parts
from test_rows_across_pages import NOTES_RELS

import officeport
from officeport import layout

ROOM = 34  # lines of 20 pt on the fixtures' page
SINGLE = '<w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/>'  # notes: lines of 10 pt
LOOSE = '<w:widowControl w:val="0"/>'


def note(k: int, lines: int, ppr: str = SINGLE) -> str:
    inner = "<w:r><w:br/></w:r>".join(f"<w:r><w:t>note{k} {j}</w:t></w:r>" for j in range(lines))
    return f'<w:footnote w:id="{k}"><w:p><w:pPr>{ppr}</w:pPr>{inner}</w:p></w:footnote>'


def calls(text: str, *ids, ppr: str = EXACT) -> str:
    marks = "".join(f'<w:r><w:footnoteReference w:id="{k}"/></w:r>' for k in ids)
    return f"<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>{text}</w:t></w:r>{marks}</w:p>"


def pages(tmp_path, body: str, notes: str, section: str = SECTION, side: str = "") -> list:
    rule = f'<w:footnote w:type="separator" w:id="0"><w:p><w:pPr>{side}{SINGLE}</w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
    extra = {"word/footnotes.xml": f'<?xml version="1.0"?><w:footnotes {NS}>{rule}{notes}</w:footnotes>',
             "word/_rels/document.xml.rels": NOTES_RELS}
    return layout.layout(officeport.read_document(write_docx(tmp_path / "a.docx", body, section, extra)))[0]


def words(page: dict, start: str) -> list:
    return [t for *_rest, t in parts(page) if t.startswith(start)]


def body(before: int, *ids, after: int = 3) -> str:
    return "".join(para(f"line {k}", EXACT) for k in range(before)) + calls("call", *ids) + "".join(
        para(f"more {k}", EXACT) for k in range(after))


def test_the_line_stays_and_the_note_goes_on_at_the_foot_of_the_next_page(tmp_path):
    # 698 pt: 30 lines and the line with the note take 620, the rule 10, which leaves 67.9 pt for the note
    one, two = pages(tmp_path, body(30, 2), note(2, 12))
    assert words(one, "call") and words(one, "note2") == [f"note2 {j}" for j in range(6)]
    assert words(two, "note2") == [f"note2 {j}" for j in range(6, 12)]
    assert words(two, "more") == ["more 0", "more 1", "more 2"]
    foot = {t: y for y, _x0, _x1, t in parts(two)}
    whole = {t: y for y, _x0, _x1, t in parts(pages(tmp_path, body(3, 2), note(2, 12))[0])}
    assert foot["note2 11"] == pytest.approx(whole["note2 11"])  # its last line stands at the very foot


def test_the_line_above_a_note_that_goes_on_is_as_wide_as_the_text(tmp_path):
    one, two = pages(tmp_path, body(30, 2), note(2, 12))
    wide = [[op[3] - op[1] for op in page["ops"] if op[0] == "L"] for page in (one, two)]
    assert wide[0] == [144.0] and wide[1] == [pytest.approx(451.3, abs=0.1)]


def test_the_pages_own_notes_follow_the_one_that_goes_on_without_a_second_line(tmp_path):
    two = pages(tmp_path, body(30, 2) + calls("later", 3), note(2, 12) + note(3, 2))[1]
    assert words(two, "note") == [f"note2 {j}" for j in range(6, 12)] + ["note3 0", "note3 1"]
    assert sum(op[0] == "L" for op in two["ops"]) == 1
    at = {t: y for y, _x0, _x1, t in parts(two)}
    assert at["note3 0"] - at["note2 11"] == pytest.approx(10)
    alone = {t: y for y, _x0, _x1, t in parts(pages(tmp_path, body(3, 2), note(2, 12))[0])}
    assert at["note3 1"] == pytest.approx(alone["note2 11"])  # at the very foot


def test_the_line_above_it_begins_at_the_edge_on_either_side(tmp_path):
    for side in ("", "<w:bidi/>"):
        two = pages(tmp_path, body(30, 2), note(2, 12), side=side)[1]
        assert [op[1] for op in two["ops"] if op[0] == "L"] == [pytest.approx(72)]


def test_a_note_that_goes_on_is_not_begun_again_by_a_second_call(tmp_path):
    one, two = pages(tmp_path, body(30, 2, after=0) + calls("again", 2, ppr=SINGLE), note(2, 7))
    assert words(one, "again") and [len(words(p, "note2")) for p in (one, two)] == [5, 2]


def test_no_single_line_of_a_note_stands_alone_on_either_page(tmp_path):
    assert [len(words(p, "note2")) for p in pages(tmp_path, body(30, 2), note(2, 7))] == [5, 2]
    assert [len(words(p, "note2")) for p in pages(tmp_path, body(30, 2), note(2, 7, SINGLE + LOOSE))] == [6, 1]


def test_the_line_goes_over_when_the_notes_beginning_does_not_fit(tmp_path):
    one, two = pages(tmp_path, body(33, 2), note(2, 6))  # 17.9 pt below the line, 10 of them for the rule
    assert not words(one, "call") and not words(one, "note") and len(words(two, "note2")) == 6
    assert words(two, "call")


def test_a_note_that_fits_is_not_broken(tmp_path):
    found = pages(tmp_path, body(30, 2, after=0), note(2, 6))
    assert len(found) == 1 and len(words(found[0], "note2")) == 6


def test_the_later_notes_of_a_line_wait_for_the_next_page(tmp_path):
    one, two = pages(tmp_path, body(30, 2, 3, 4), note(2, 3) + note(3, 8) + note(4, 2))
    assert words(one, "note") == [f"note2 {j}" for j in range(3)] + [f"note3 {j}" for j in range(3)]
    assert words(two, "note") == [f"note3 {j}" for j in range(3, 8)] + ["note4 0", "note4 1"]


def test_a_note_longer_than_a_page_goes_on_until_it_ends(tmp_path):
    found = pages(tmp_path, body(30, 2, after=0), note(2, 160))
    assert [t for p in found for t in words(p, "note2")] == [f"note2 {j}" for j in range(160)]
    assert len(found) == 4 and [len(words(p, "note2")) for p in found] == [6, 68, 68, 18]


def test_a_page_full_of_a_note_leaves_room_for_a_line_of_text(tmp_path):
    found = pages(tmp_path, body(30, 2, after=9), note(2, 160))
    assert [t for p in found for t in words(p, "note2")] == [f"note2 {j}" for j in range(160)]
    assert [len(words(p, "more")) for p in found] == [0, 1, 1, 7]
    for page in found[1:]:
        at = {t: y for y, _x0, _x1, t in parts(page)}
        assert max(y for t, y in at.items() if t.startswith("more")) + 10 < min(y for t, y in at.items() if t.startswith("note"))


def test_a_note_goes_on_beside_text_columns_too(tmp_path):
    section = SECTION.replace("</w:sectPr>", '<w:cols w:num="2" w:space="720"/></w:sectPr>')
    found = pages(tmp_path, body(64, 2), note(2, 12), section)
    assert [t for p in found for t in words(p, "note2")] == [f"note2 {j}" for j in range(12)] and len(found) == 2


def test_a_page_laid_out_again_for_an_object_keeps_the_note_that_goes_on(tmp_path):
    from test_beside import box, text
    late = text("beside", obj=box(100, 60, y=200, vrel="page"))
    found = pages(tmp_path, body(30, 2) + late + text("x " * 200), note(2, 12))
    assert [t for p in found for t in words(p, "note2")] == [f"note2 {j}" for j in range(12)]
