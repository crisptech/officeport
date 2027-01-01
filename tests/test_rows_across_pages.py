"""Table rows that reach the foot of a page: what stays, what goes on, and that nothing is lost."""

from __future__ import annotations

import pytest
from fixtures import NS, SECTION, para, write_docx

from officeport import docx, layout

FOOT = 841.9 - 72  # where the text area of the tests' page ends
NOTES_RELS = ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
              '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" '
              'Target="footnotes.xml"/></Relationships>')


def pages_of(tmp_path, body: str, **extra) -> list:
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body, **extra)))
    return pages


def lines(page: dict) -> list:
    """(baseline, text) of each line that starts with one of the tests' words, down the page."""
    rows: dict = {}
    for op in page["ops"]:
        if op[0] == "T":
            rows.setdefault(round(op[2], 1), []).append((op[1], "".join(op[6])))
    return [(y, "".join(t for _x, t in sorted(row))) for y, row in sorted(rows.items())]


def cell(content: str, borders: str = "") -> str:
    lines_ = f"<w:tcBorders>{borders}</w:tcBorders>" if borders else ""
    return f'<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>{lines_}</w:tcPr>{content}</w:tc>'


def table(*rows: str, borders: str = "", head: int = 0) -> str:
    look = f"<w:tblBorders>{borders}</w:tblBorders>" if borders else ""
    made = [f'<w:tr>{"<w:trPr><w:tblHeader/></w:trPr>" if k < head else ""}{row}</w:tr>' for k, row in enumerate(rows)]
    return f'<w:tbl><w:tblPr>{look}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>{"".join(made)}</w:tbl>' + para("after")


def words(n: int, name: str = "cell", ppr: str = "") -> str:
    return "".join(para(f"{name} {k}", ppr) for k in range(n))


@pytest.mark.parametrize("ppr", ["", "<w:keepNext/>", "<w:keepLines/>", '<w:spacing w:after="400"/>'],
                         ids=["plain", "kept with the next", "lines kept", "far apart"])
@pytest.mark.parametrize("before", [1, 30])
def test_a_row_taller_than_a_page_loses_nothing(tmp_path, before, ppr):
    """All 200 lines come, in order and inside their pages, and the header row comes again on each."""
    pages = pages_of(tmp_path, words(before, "line") + table(cell(para("heading")), cell(words(200, ppr=ppr)), head=1))
    shown = [t for p in pages for _y, t in lines(p) if t.startswith("cell")]
    assert shown == [f"cell {k}" for k in range(200)]
    assert max(y for p in pages for y, _t in lines(p)) < FOOT
    held = [p for p in pages if any(t.startswith("cell") for _y, t in lines(p))]
    assert len(held) >= 4
    assert all(sum(t == "heading" for _y, t in lines(p)) == 1 for p in held)


def test_a_row_that_asks_for_more_than_a_page_breaks_too(tmp_path):
    tall = table(cell(words(120))).replace("<w:tr>", '<w:tr><w:trPr><w:trHeight w:val="20000"/></w:trPr>')
    pages = pages_of(tmp_path, words(5, "line") + tall)
    assert [t for p in pages for _y, t in lines(p) if t.startswith("cell")] == [f"cell {k}" for k in range(120)]
    assert max(y for p in pages for y, _t in lines(p)) < FOOT


def test_a_table_inside_a_cell_breaks_inside_its_rows(tmp_path):
    inner = table(cell(words(120))).removesuffix(para("after"))
    pages = pages_of(tmp_path, words(5, "line") + table(cell(inner + para("end"))))
    assert [t for p in pages for _y, t in lines(p) if t.startswith("cell")] == [f"cell {k}" for k in range(120)]
    assert max(y for p in pages for y, _t in lines(p)) < FOOT
    assert sum(t.startswith("cell") for _y, t in lines(pages[0])) > 30


def fitting(tmp_path) -> int:
    """How many lines of text a page holds."""
    return sum(t.startswith("line") for _y, t in lines(pages_of(tmp_path, words(90, "line"))[0]))


@pytest.mark.parametrize(("room", "stay"), [(9, 8), (8, 8), (2, 2), (1, 0)])
def test_a_paragraph_in_a_cell_keeps_two_lines_on_either_side(tmp_path, room, stay):
    """Ten lines of one paragraph with room for nine: eight stay, for the last would go on alone (Word's PDFs, 5 rows)."""
    text = "<w:p>" + "<w:br/>".join(f"<w:r><w:t>cell {k}</w:t></w:r>".replace("</w:r>", "") for k in range(10)).replace(
        "<w:br/>", "<w:br/></w:r>") + "</w:r></w:p>"
    full = fitting(tmp_path)
    pages = pages_of(tmp_path, words(full - room, "line") + table(cell(text)))
    assert sum(t.startswith("cell") for _y, t in lines(pages[0])) == stay
    assert sum(t.startswith("cell") for _y, t in lines(pages[1])) == 10 - stay


def test_the_last_line_in_a_cell_needs_room_for_the_space_below_it(tmp_path):
    """Six lines fit, their paragraph's 20 pt of space do not: two lines go on (Word's PDF: 6 of 8 stay)."""
    text = "<w:p>{}" + "".join(f"<w:r><w:t>cell {k}</w:t>{'<w:br/>' if k < 5 else ''}</w:r>" for k in range(6)) + "</w:p>"
    full = fitting(tmp_path)
    for space, stay in ((400, 4), (0, 6)):
        body = words(full - 6, "line") + table(cell(text.format(f'<w:pPr><w:spacing w:after="{space}"/></w:pPr>')))
        assert sum(t.startswith("cell") for _y, t in lines(pages_of(tmp_path, body)[0])) == stay


THICK = '<w:{} w:val="single" w:sz="12" w:space="0" w:color="008000"/>'


@pytest.mark.parametrize(("own", "width"), [("", 1.5), (THICK.format("bottom").replace('"12"', '"4"'), 0.5)], ids=["none", "own"])
def test_a_row_cut_at_the_foot_is_closed_with_the_tables_outer_line(tmp_path, own, width):
    borders = THICK.format("top") + THICK.format("bottom")
    pages = pages_of(tmp_path, words(20, "line") + table(cell(words(120), own), cell(para("last")), borders=borders))
    assert len(pages) == 3
    for page in pages[:2]:
        last = max(y for y, _t in lines(page))
        assert [op[5] for op in page["ops"] if op[0] == "L" and op[2] == op[4] and op[2] > last] == [width]


def test_automatic_space_is_not_kept_at_the_edges_of_a_cell(tmp_path):
    auto = '<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/>'
    plain = lines(pages_of(tmp_path, table(cell(para("one") + para("two"))))[0])
    spaced = lines(pages_of(tmp_path, table(cell(para("one", auto) + para("two", auto))))[0])
    assert [t for _y, t in spaced] == ["one", "two", "after"]
    assert spaced[0][0] == plain[0][0]
    assert spaced[1][0] - spaced[0][0] == pytest.approx(plain[1][0] - plain[0][0] + 14, abs=0.11)
    assert spaced[2][0] - spaced[1][0] == pytest.approx(plain[2][0] - plain[1][0], abs=0.11)


def test_the_notes_of_a_rows_first_part_stand_on_its_page(tmp_path):
    mark = '<w:p><w:r><w:t>cell</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>'
    notes = f'<?xml version="1.0"?><w:footnotes {NS}><w:footnote w:id="2">{para("the note")}</w:footnote></w:footnotes>'
    pages = pages_of(tmp_path, words(20, "line") + table(cell(mark + words(60))),
                     extra={"word/footnotes.xml": notes, "word/_rels/document.xml.rels": NOTES_RELS})
    shown = [[t for _y, t in lines(p)] for p in pages]
    assert [sum(t == "the note" for t in p) for p in shown] == [1, 0]
    assert sum(t.startswith("cell ") for p in shown for t in p) == 60
    note = next(y for y, t in lines(pages[0]) if t == "the note")
    assert max(y for y, t in lines(pages[0]) if t.startswith("cell")) + 10 < note < FOOT


def test_the_next_column_ends_above_those_notes(tmp_path):
    mark = '<w:p><w:r><w:t>cell</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>'
    notes = f'<?xml version="1.0"?><w:footnotes {NS}><w:footnote w:id="2">{para("the note") * 6}</w:footnote></w:footnotes>'
    page = pages_of(tmp_path, table(cell(mark + words(60))) + words(60, "line"),
                    section=SECTION.replace("</w:sectPr>", '<w:cols w:num="2" w:space="720"/></w:sectPr>'),
                    extra={"word/footnotes.xml": notes, "word/_rels/document.xml.rels": NOTES_RELS})[0]
    spots = [(op[2], "".join(op[6])) for op in page["ops"] if op[0] == "T"]
    note = min(y for y, t in spots if t.startswith("the note"))
    assert any(t.startswith("line") for _y, t in spots)
    assert max(y for y, t in spots if t.startswith(("cell", "line"))) + 10 < note
