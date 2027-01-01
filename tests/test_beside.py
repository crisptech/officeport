"""Text beside floating objects: which parts of a line it goes in, in the text, in cells and in headers, how pages are begun
again for it, drop capitals, and what the readers and writers keep of the sides and distances."""

from __future__ import annotations

import re
import struct
import zipfile

import pytest
from docmake import DocMake, sprm
from fixtures import SECTION, para, write_docx
from test_shapes import VML
from test_text_frames import SHAPE

import officeport
from officeport import doc, layout
from officeport.model import Paragraph

LEFT, RIGHT, TOP = 72.0, 595.3 - 72, 72.0
LINE = 20.0
EXACT = f'<w:spacing w:before="0" w:after="0" w:line="{int(LINE * 20)}" w:lineRule="exact"/>'
WORDS = "The quick brown fox jumps over the lazy dog while seven wizards box with five jugs of liquid and nobody minds. "


def box(width, height, x=0.0, y=0.0, align=None, sides="bothSides", wrap="wrapSquare", far=(0, 0, 0, 0), vrel="paragraph", hrel="column"):
    """A shape; far: the distances kept above, below, left and right."""
    size = {"635000": round(width * 12700), "254000": round(height * 12700)}
    s = re.sub("635000|254000", lambda m: str(size[m[0]]), SHAPE).format(x=0, y=round(y * 12700), fill="FFC000", text="")
    where = f"<wp:align>{align}</wp:align>" if align else f"<wp:posOffset>{round(x * 12700)}</wp:posOffset>"
    s = s.replace("<wp:posOffset>0</wp:posOffset></wp:positionH>", where + "</wp:positionH>")
    for name, v in zip(("distT", "distB", "distL", "distR"), far, strict=True):
        s = s.replace(f'{name}="0"', f'{name}="{round(v * 12700)}"')
    how = f'<wp:{wrap} wrapText="{sides}"/>' if wrap == "wrapSquare" else f"<wp:{wrap}/>"
    s = s.replace('positionV relativeFrom="paragraph"', f'positionV relativeFrom="{vrel}"')
    return s.replace('positionH relativeFrom="column"', f'positionH relativeFrom="{hrel}"').replace("<wp:wrapNone/>", how)


def text(words: str, more: str = "", obj: str = "", spacing: str = EXACT) -> str:
    return f'<w:p><w:pPr>{spacing}{more}</w:pPr>{obj}<w:r><w:t xml:space="preserve">{words}</w:t></w:r></w:p>'


def cell(inner: str, width: int = 7000) -> str:
    return (f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>'
            f'</w:tcPr>{inner}</w:tc></w:tr></w:tbl>')


def width(op: tuple) -> float:
    advances = [op[3].font.advances(ch)[1][0] for ch in "".join(op[6]).rstrip()]
    return sum(a * op[4] / op[3].upm for a in advances) + op[8] * (len(advances) - 1)


def parts(page: dict) -> list:
    """The parts of the lines on a page, top to bottom: [baseline, left, right, text]; a gap wider than 14 pt ends one."""
    out: list = []
    for op in sorted((op for op in page["ops"] if op[0] == "T" and "".join(op[6]).strip()), key=lambda op: (round(op[2], 1), op[1])):
        said, end = "".join(op[6]), op[1] + width(op)
        if out and abs(out[-1][0] - op[2]) < 0.2 and op[1] - out[-1][2] < 14:
            out[-1][2], out[-1][3] = end, out[-1][3] + " " + said.strip()
        else:
            out.append([op[2], op[1], end, said.strip()])
    return out


def laid(tmp_path, body: str, **extra) -> list:
    pages, _engine = layout.layout(officeport.read_document(write_docx(tmp_path / "a.docx", body, **extra)))
    return pages


def lines(tmp_path, body: str, **extra) -> list:
    return parts(laid(tmp_path, body, **extra)[0])


def lefts(found: list) -> list:
    return [round(line[1] - LEFT) for line in found]


def said(found: list) -> str:
    return " ".join(" ".join(line[3] for line in found).split())


# --- which parts of a line text goes in -----------------------------------------------------------------------------

def test_lines_beside_an_object_on_the_left_begin_after_it(tmp_path):
    found = lines(tmp_path, text(WORDS * 4, obj=box(100, 50)))
    assert lefts(found)[:4] == [100, 100, 100, 0]  # 50 pt reach into the third line of 20 pt
    assert said(found) == (WORDS * 4).strip()  # nothing lost or said twice
    assert found[1][0] - found[0][0] == pytest.approx(LINE)


def test_lines_beside_an_object_on_the_right_end_before_it(tmp_path):
    found = lines(tmp_path, text(WORDS * 4, obj=box(100, 50, align="right")))
    assert set(lefts(found)) == {0}
    assert all(line[2] <= RIGHT - 100 + 0.1 for line in found[:3]) and found[3][2] > RIGHT - 60


def test_an_object_in_the_middle_has_text_on_both_sides_on_one_baseline(tmp_path):
    found = lines(tmp_path, text(WORDS * 4, obj=box(100, 50, x=170)))
    assert lefts(found)[:7] == [0, 270, 0, 270, 0, 270, 0]
    assert [round(line[0] - found[0][0]) for line in found[:7]] == [0, 0, 20, 20, 40, 40, 60]
    assert said(found) == (WORDS * 4).strip()  # left, then right, then the next line


@pytest.mark.parametrize(("sides", "x", "at"), [("left", 200, [0, 0, 0, 0]), ("right", 200, [300, 300, 300, 0]), ("largest", 200, [0, 0, 0, 0]),
                                                ("largest", 120, [220, 220, 220, 0]), ("bothSides", 120, [0, 220, 0, 220])])
def test_text_keeps_to_the_side_the_object_asks_for(tmp_path, sides, x, at):
    found = lines(tmp_path, text(WORDS * 4, obj=box(100, 50, x=x, sides=sides)))
    assert lefts(found)[:4] == at
    if sides == "left":
        assert max(line[2] for line in found[:3]) <= LEFT + x + 0.1


def test_the_distances_of_an_object_are_kept(tmp_path):
    found = lines(tmp_path, text(WORDS * 5, obj=box(100, 36, x=170, y=22, far=(4, 6, 10, 30))))
    # from 18 to 64 pt: all four of the first lines (0-80 pt) meet it
    assert lefts(found)[:9] == [0, 300, 0, 300, 0, 300, 0, 300, 0]
    assert max(line[2] for line in found[:8:2]) <= LEFT + 160 + 0.1
    bare = lines(tmp_path, text(WORDS * 5, obj=box(100, 36, x=170, y=22)))
    assert lefts(bare)[:6] == [0, 0, 270, 0, 270, 0]


def test_nothing_goes_beside_an_object_with_text_above_and_below_only(tmp_path):
    found = lines(tmp_path, text(WORDS * 4, obj=box(100, 50, y=20, wrap="wrapTopAndBottom", far=(0, 5, 0, 0))))
    assert set(lefts(found)) == {0}
    assert found[1][0] - found[0][0] == pytest.approx(LINE + 55)


def test_text_ignores_an_object_that_does_not_wrap(tmp_path):
    plain = lines(tmp_path, text(WORDS * 4))
    assert lines(tmp_path, text(WORDS * 4, obj=box(100, 50, wrap="wrapNone"))) == plain
    assert lines(tmp_path, text(WORDS * 4, obj=box(100, 50, wrap="wrapNone").replace('behindDoc="0"', 'behindDoc="1"'))) == plain
    # one that wraps does so behind the text as well
    assert lefts(lines(tmp_path, text(WORDS * 4, obj=box(100, 50).replace('behindDoc="0"', 'behindDoc="1"'))))[0] == 100


def test_a_part_narrower_than_an_inch_stays_empty_in_word_files(tmp_path):
    room = RIGHT - LEFT
    assert lefts(lines(tmp_path, text("a b c " + WORDS * 2, obj=box(room - 74, 50))))[0] == round(room - 74)
    below = lines(tmp_path, text("a b c " + WORDS * 2, obj=box(room - 70, 50)))
    assert lefts(below)[0] == 0 and below[0][0] > TOP + 50


def test_a_word_too_wide_for_its_part_goes_to_the_next_or_below(tmp_path):
    long = "Incomprehensibilities"  # 109 pt at 12 pt
    found = lines(tmp_path, text(f"{long} {WORDS * 2}", obj=box(100, 50, x=80)))
    assert found[0][1] == pytest.approx(LEFT + 180, abs=1) and found[0][3].startswith(long)
    found = lines(tmp_path, text(f"{long} {WORDS * 2}", obj=box(370, 50)))
    alone = lines(tmp_path, text(long))
    assert found[0][1] == pytest.approx(LEFT, abs=1) and found[0][3].startswith(long)
    assert found[0][0] == pytest.approx(alone[0][0] + 50)  # just below the object, not a line further


def test_an_object_in_the_margin_pushes_no_text_in_word_files(tmp_path):
    at = {"far": (0, 0, 9, 9)}
    assert set(lefts(lines(tmp_path, text(WORDS * 2, obj=box(60, 50, x=-60, **at))))) == {0}
    assert lefts(lines(tmp_path, text(WORDS * 2, obj=box(60, 50, x=-58, **at))))[0] == 11  # two points of it in the column
    right = lines(tmp_path, text("i " * 300, obj=box(60, 50, x=RIGHT - LEFT, **at)))
    assert right[0][2] == pytest.approx(RIGHT, abs=6) and right[0][2] == right[-2][2]
    # LibreOffice's do
    source = write_docx(tmp_path / "a.docx", text(WORDS * 2, obj=box(60, 50, x=-60, **at)))
    officeport.write_document(source, tmp_path / "a.odt")
    pages, _engine = layout.layout(officeport.read_document(tmp_path / "a.odt"))
    assert lefts(parts(pages[0]))[0] == 9


def test_two_objects_leave_the_room_between_them(tmp_path):
    found = lines(tmp_path, text(WORDS * 5, obj=box(100, 30) + box(80, 50, align="right")))
    assert lefts(found)[:4] == [100, 100, 0, 0]
    assert max(line[2] for line in found[:3]) <= RIGHT - 80 + 0.1 < found[3][2]


# --- indents, alignment, tabs, numbers ------------------------------------------------------------------------------

def test_the_left_indents_count_from_the_objects_edge_and_the_right_one_from_the_columns(tmp_path):
    found = lines(tmp_path, text(WORDS * 4, '<w:ind w:left="720" w:right="1000" w:firstLine="360"/>', box(100, 50)))
    assert lefts(found)[:4] == [100 + 36 + 18, 136, 136, 36]
    found = lines(tmp_path, text(WORDS * 4, '<w:ind w:right="1000"/>', box(30, 50, align="right")))
    assert RIGHT - 50 - 40 < max(line[2] for line in found[:3]) <= RIGHT - 50 + 0.1  # 50 pt are more than the object's 30
    found = lines(tmp_path, text("i " * 500, '<w:ind w:left="720" w:right="400" w:firstLine="360"/>', box(100, 50, x=170)))
    assert lefts(found)[:4] == [54, 270, 36, 270]  # none for the second part of a line
    assert found[0][2] == pytest.approx(LEFT + 170, abs=7) and found[1][2] == pytest.approx(RIGHT - 20, abs=7)


def test_each_part_of_a_line_is_aligned_by_itself(tmp_path):
    middle = box(100, 50, x=170)
    ends = lines(tmp_path, text(WORDS * 4, '<w:jc w:val="right"/>', middle))
    assert ends[0][2] == pytest.approx(LEFT + 170, abs=0.3) and ends[1][2] == pytest.approx(RIGHT, abs=0.3)
    just = lines(tmp_path, text(WORDS * 4, '<w:jc w:val="both"/>', middle))
    assert (just[0][1], just[0][2]) == (pytest.approx(LEFT, abs=0.3), pytest.approx(LEFT + 170, abs=0.3))
    assert (just[1][1], just[1][2]) == (pytest.approx(LEFT + 270, abs=0.3), pytest.approx(RIGHT, abs=0.3))
    centred = lines(tmp_path, text(WORDS * 4, '<w:jc w:val="center"/>', middle))
    assert (centred[1][1] + centred[1][2]) / 2 == pytest.approx((LEFT + 270 + RIGHT) / 2, abs=0.3)


def test_a_right_to_left_line_fills_the_right_part_first(tmp_path):
    words = " ".join(f"{k:03}" for k in range(100))
    found = lines(tmp_path, text(words, "<w:bidi/>", box(100, 30, x=170)))
    right, left = (next(sorted(line[3].split()) for line in found[:2] if (line[1] > LEFT + 200) == side) for side in (True, False))
    assert right[0] == "000" and int(left[0]) == len(right) and int(left[-1]) == len(right) + len(left) - 1


def test_a_line_break_ends_the_line_and_not_only_its_part(tmp_path):
    body = (f'<w:p><w:pPr>{EXACT}</w:pPr>{box(100, 50, x=170)}<w:r><w:t>one</w:t><w:br/><w:t>two</w:t><w:br/><w:t>three</w:t></w:r></w:p>')
    found = lines(tmp_path, body)
    assert [line[3] for line in found] == ["one", "two", "three"] and lefts(found) == [0, 0, 0]
    assert found[1][0] - found[0][0] == pytest.approx(LINE)


def test_the_parts_of_a_line_share_the_baseline_and_height_of_the_tallest(tmp_path):
    big = '<w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:t xml:space="preserve">Large words here and more of them after </w:t></w:r>'
    body = f'<w:p>{box(100, 60, x=170)}<w:r><w:t xml:space="preserve">Small words to begin the line with </w:t></w:r>{big}</w:p>'
    found = lines(tmp_path, body)
    assert found[0][0] == pytest.approx(found[1][0]) and "Large" in found[1][3] and "Small" in found[0][3]
    assert found[2][0] - found[0][0] == pytest.approx(27.6, abs=0.2)  # a line of 24 pt letters


# --- the following text ---------------------------------------------------------------------------------------------

def test_the_paragraphs_after_it_go_beside_an_object_too(tmp_path):
    found = lines(tmp_path, text("One", obj=box(100, 50)) + text("Two") + text("Three") + text("Four"))
    assert lefts(found) == [100, 100, 100, 0]


def test_a_paragraph_broken_again_keeps_the_space_before_it(tmp_path):
    space = EXACT.replace('w:before="0"', 'w:before="600"')
    under = EXACT.replace('w:after="0"', 'w:after="400"')  # the larger of the two counts
    found = lines(tmp_path, text("One", obj=box(100, 90), spacing=under) + text("Two", spacing=space) + text("Three"))
    assert lefts(found) == [100, 100, 100] and found[1][0] - found[0][0] == pytest.approx(LINE + 30)
    near = "<w:contextualSpacing/>"  # none between paragraphs of one style
    found = lines(tmp_path, text("One", near, box(100, 90), under) + text("Two", near, spacing=space) + text("Three"))
    assert lefts(found) == [100, 100, 100] and found[1][0] - found[0][0] == pytest.approx(LINE)


def test_an_object_that_does_not_wrap_takes_no_room_from_one_that_does(tmp_path):
    loose = box(200, 50, wrap="wrapNone")
    assert lefts(lines(tmp_path, text(WORDS * 4, obj=loose + box(100, 50))))[:4] == [100, 100, 100, 0]


@pytest.mark.parametrize("count", [65, 75])
def test_a_page_never_ends_inside_a_line_of_two_parts(tmp_path, count):
    # 34 lines fit: of the last paragraph's five one would stand alone on the next page, so two go there. (75: two lines
    # beside the object would go there, which are one at the whole width.)
    words = " ".join(f"{k:03}" for k in range(count))  # 7 and 7 on a line beside the object, 19 on a whole one
    body = "".join(text(f"Line {k}") for k in range(30)) + text(words, obj=box(100, 120, x=170))
    pages = laid(tmp_path, body)
    first, second = parts(pages[0])[30:], parts(pages[1])
    assert lefts(first) == [0, 270] * 3 and lefts(second)[0] == 0
    assert (said(first) + " " + said(second)).split() == words.split()


def test_a_first_line_of_two_parts_does_not_stay_alone(tmp_path):
    body = "".join(text(f"Line {k}") for k in range(33)) + text(" ".join(f"{k:03}" for k in range(60)), obj=box(100, 120, x=170))
    pages = laid(tmp_path, body)
    assert len(parts(pages[0])) == 33 and lefts(parts(pages[1]))[:2] == [0, 270]


def test_a_page_begun_again_keeps_each_object_with_its_own_paragraph(tmp_path):
    top = box(100, 18, x=LEFT, y=TOP + 1, vrel="page", hrel="page")
    body = text(WORDS * 4, obj=box(100, 50, y=22)) + text("Second " + WORDS * 2, obj=box(200, 38, x=251)) + text("Third", obj=top)
    found = lines(tmp_path, body)
    assert lefts(found)[:4] == [100, 100, 100, 100]
    second = next(k for k, line in enumerate(found) if line[3].startswith("Second"))
    # only its own two lines end before the object of the second paragraph
    assert [line[2] < LEFT + 252 for line in found[:second - 1]] == [False] * (second - 1)
    assert [line[2] < LEFT + 252 for line in found[second:second + 3]] == [True, True, False]


def test_an_object_anchored_in_the_part_of_a_paragraph_on_the_next_page(tmp_path):
    body = "".join(text(f"Line {k}") for k in range(30)) + (
        f'<w:p><w:pPr>{EXACT}</w:pPr><w:r><w:t xml:space="preserve">{WORDS * 6}</w:t></w:r>{box(100, 50)}'
        f'<w:r><w:t xml:space="preserve">{WORDS * 3}</w:t></w:r></w:p>')
    pages = laid(tmp_path, body)
    assert set(lefts(parts(pages[0]))) == {0} and lefts(parts(pages[1]))[:4] == [100, 100, 100, 0]


def test_one_object_that_goes_to_the_next_page_leaves_the_other_where_it_is(tmp_path):
    first, late = (box(100, 38, x=x, y=TOP + y, vrel="page", hrel="page") for x, y in ((LEFT, 21), (LEFT, 101)))
    body = text(WORDS * 2) + text("Its paragraph", obj=first) + "".join(text(f"Line {k}") for k in range(29)) + text(WORDS, obj=late)
    pages = laid(tmp_path, body + text(WORDS * 6))
    assert lefts(parts(pages[0]))[:8] == [0, 100, 100, 0, 0, 0, 0, 0]
    assert [k for k, left in enumerate(lefts(parts(pages[1]))) if left] == [5, 6]


def test_an_object_placed_against_the_page_narrows_the_lines_before_its_paragraph(tmp_path):
    at = box(100, 38, x=LEFT, y=TOP + 21, vrel="page", hrel="page")
    found = lines(tmp_path, text(WORDS * 3) + text("Its paragraph", obj=at))
    assert lefts(found)[:4] == [0, 100, 100, 0]  # lines 2 and 3 were set before it was met
    assert said(found) == (WORDS * 3).strip() + " Its paragraph"


def test_an_object_whose_paragraph_goes_to_the_next_page_goes_with_it(tmp_path):
    at = box(100, 38, x=LEFT, y=TOP + 21, vrel="page", hrel="page")
    # 34 lines of 20 pt fit; the object's paragraph is the 35th, unless the narrowed lines push others over as well
    pages = laid(tmp_path, "".join(text(f"Line {k}") for k in range(34)) + text("Its paragraph", obj=at) + text(WORDS * 2))
    assert set(lefts(parts(pages[0]))) == {0} and len(parts(pages[0])) == 34
    assert lefts(parts(pages[1]))[:4] == [0, 100, 100, 0]


def test_lines_that_go_to_the_next_page_have_the_whole_width_there(tmp_path):
    body = "".join(text(f"Line {k}") for k in range(32)) + text(WORDS * 5, obj=box(200, 90))
    pages = laid(tmp_path, body)
    assert lefts(parts(pages[0]))[-2:] == [200, 200]
    assert set(lefts(parts(pages[1]))) == {0}
    late = said(parts(pages[0])[32:]) + " " + said(parts(pages[1]))
    assert late == (WORDS * 5).strip()


def test_columns_have_their_own_objects(tmp_path):
    two = SECTION.replace("</w:sectPr>", '<w:cols w:num="2" w:space="720"/></w:sectPr>')
    body = text(WORDS, obj=box(60, 30)) + '<w:p><w:r><w:br w:type="column"/></w:r></w:p>' + text(WORDS, obj=box(60, 30))
    found = parts(laid(tmp_path, body, section=two)[0])
    second = (RIGHT - LEFT - 36) / 2 + 36
    assert {0, 60} <= set(lefts(found)) and {round(second), round(second + 60)} <= set(lefts(found))


# --- cells, headers, tables -----------------------------------------------------------------------------------------

def test_text_in_a_cell_goes_beside_the_objects_there(tmp_path):
    found = lines(tmp_path, cell(text(WORDS * 3, obj=box(100, 50))) + text("After"))
    inset = round(found[3][1] - LEFT)
    assert [k - inset for k in lefts(found)[:4]] == [100, 100, 100, 0]


def test_an_object_in_a_cells_later_paragraph(tmp_path):
    space = EXACT.replace('w:after="0"', 'w:after="400"')
    found = lines(tmp_path, cell(text("One") + text("Two", spacing=space, obj=box(100, 50)) + text("Three") + text("Four")))
    inset = round(found[0][1] - LEFT)
    assert [k - inset for k in lefts(found)] == [0, 100, 100, 0]


def test_a_cell_is_as_high_as_the_object_in_it(tmp_path):
    short = lines(tmp_path, cell(text("Few", obj=box(100, 90))) + text("After"))
    assert short[1][0] - short[0][0] == pytest.approx(90, abs=1.0)
    loose = lines(tmp_path, cell(text("Few", obj=box(100, 90, wrap="wrapNone"))) + text("After"))
    assert loose[1][0] - loose[0][0] == pytest.approx(LINE, abs=1.0)


def test_text_in_a_header_goes_beside_the_objects_there_and_the_header_does_not_grow(tmp_path):
    def page(obj: str) -> dict:
        path = write_docx(tmp_path / "h.docx", text("Body"), section=SECTION.replace(
            "<w:sectPr>", '<w:sectPr><w:headerReference w:type="default" r:id="rId90"/>'))
        done = tmp_path / "h2.docx"
        spaces = re.search(r"<w:document[^>]*>", SHAPE_DOC)[0].replace("<w:document", "<w:hdr")
        with zipfile.ZipFile(path) as z, zipfile.ZipFile(done, "w") as out:
            names = z.namelist()
            for name in names:
                data = z.read(name).decode("utf-8")
                if name == "word/_rels/document.xml.rels":
                    data = data.replace("</Relationships>", RELATION + "</Relationships>")
                out.writestr(name, data)
            if "word/_rels/document.xml.rels" not in names:
                out.writestr("word/_rels/document.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                             f'relationships">{RELATION}</Relationships>')
            out.writestr("word/header9.xml", spaces + text("Head", obj=obj) + "</w:hdr>")
        return {line[3]: (line[1], line[0]) for line in parts(layout.layout(officeport.read_document(done))[0][0])}

    RELATION = ('<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" '
                'Target="header9.xml"/>')
    with zipfile.ZipFile(write_docx(tmp_path / "s.docx", text("x", obj=box(1, 1)))) as z:
        SHAPE_DOC = z.read("word/document.xml").decode("utf-8")
    plain, beside = page(""), page(box(100, 200))
    assert beside["Head"][0] == pytest.approx(plain["Head"][0] + 100, abs=0.1)
    assert beside["Body"] == plain["Body"]


def floating(rows: int, width: int = 2000, x: str = 'w:tblpX="1"', words: str = "cell") -> str:
    row = f'<w:tr><w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{text(words)}</w:tc></w:tr>'
    return (f'<w:tbl><w:tblPr><w:tblpPr w:leftFromText="200" w:rightFromText="200" w:vertAnchor="text" {x} w:tblpY="1"/>'
            f'<w:tblW w:w="{width}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid>{row * rows}</w:tbl>')


def test_text_goes_beside_a_narrow_floating_table(tmp_path):
    found = lines(tmp_path, floating(2) + text(WORDS * 3))
    own = [line for line in found if line[3] != "cell"]
    assert len(found) - len(own) == 2 and own[0][1] == pytest.approx(LEFT + 100 + 10, abs=1.0)
    assert lefts(own)[2:4] == [0, 0] or lefts(own)[3] == 0
    right = lines(tmp_path, floating(2, x='w:tblpXSpec="right"') + text(WORDS * 3))
    assert min(line[1] for line in right if line[3].startswith("cell")) > RIGHT - 101


def test_a_wide_or_long_floating_table_stays_in_the_flow(tmp_path):
    wide = lines(tmp_path, floating(2, 8000) + text(WORDS))
    assert [line[3] for line in wide[:2]] == ["cell", "cell"] and wide[2][1] == pytest.approx(LEFT, abs=1)
    # near the page's foot it breaks across the pages like any table
    pages = laid(tmp_path, "".join(text(f"Line {k}") for k in range(32)) + floating(6, 8000) + text(WORDS))
    assert [line[3] for line in parts(pages[0])[-2:]] == ["cell", "cell"]
    pages = laid(tmp_path, floating(50) + text("After"))
    assert len(pages) == 2 and sum(line[3].startswith("cell") for page in pages for line in parts(page)) == 50


# --- drop capitals --------------------------------------------------------------------------------------------------

def cap(kind: str = "drop") -> str:
    return (f'<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="{kind}" w:lines="3" w:hSpace="100" w:wrap="around" w:vAnchor="text" '
            f'w:hAnchor="text"/>{EXACT}</w:pPr><w:r><w:rPr><w:sz w:val="100"/></w:rPr><w:t>T</w:t></w:r></w:p>')


def test_a_drop_capital_stands_on_its_last_lines_baseline_with_the_text_beside_it(tmp_path):
    pages = laid(tmp_path, cap() + text(WORDS[1:] * 4))
    letter = next(op for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]) == "T")
    own = [line for line in parts({"ops": [op for op in pages[0]["ops"] if op is not letter]})]
    assert letter[1] == pytest.approx(LEFT, abs=0.1) and letter[2] == pytest.approx(own[2][0], abs=0.1)
    begin = own[0][1]
    assert LEFT + 28 < begin < LEFT + 40 and [round(line[1] - begin) for line in own[:3]] == [0, 0, 0]
    assert own[3][1] == pytest.approx(LEFT, abs=0.1)


def test_a_drop_capital_in_the_margin_leaves_the_text_its_width(tmp_path):
    pages = laid(tmp_path, cap("margin") + text(WORDS[1:] * 4))
    letter = next(op for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]) == "T")
    assert LEFT - 45 < letter[1] < LEFT - 30
    assert set(lefts(parts({"ops": [op for op in pages[0]["ops"] if op is not letter]}))) == {0}


@pytest.mark.parametrize("ext", ["docx", "rtf"])
def test_a_drop_capital_is_written_as_one(tmp_path, ext):
    source = write_docx(tmp_path / "a.docx", cap() + text(WORDS))
    officeport.write_document(source, tmp_path / f"b.{ext}")
    back = officeport.read_document(tmp_path / f"b.{ext}")
    fl = next(i.data for b in back.blocks if isinstance(b, Paragraph) for i in b.items if i.kind == "anchor")
    assert (fl.cap, fl.h_align, fl.apart[1]) == (3, None, pytest.approx(5))
    officeport.write_document(write_docx(tmp_path / "m.docx", cap("margin") + text(WORDS)), tmp_path / f"m2.{ext}")
    back = officeport.read_document(tmp_path / f"m2.{ext}")
    assert next(i.data for b in back.blocks for i in b.items if i.kind == "anchor").h_align == "before"


def odt(tmp_path, content: str, style: str) -> object:
    names = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{u}:1.0"' for p, u in (
        ("office", "office"), ("text", "text"), ("style", "style"), ("draw", "drawing"), ("fo", "xsl-fo-compatible"), ("svg", "svg-compatible")))
    path = tmp_path / "a.odt"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", f'<?xml version="1.0"?><office:document-content {names}><office:automatic-styles>{style}'
                                  f'</office:automatic-styles><office:body><office:text>{content}</office:text></office:body></office:document-content>')
    return officeport.read_document(path)


def test_an_odt_drop_capital_takes_the_first_letters(tmp_path):
    style = ('<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>'
             '<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties><style:drop-cap style:lines="3" '
             'style:length="2" style:distance="0.1in"/></style:paragraph-properties></style:style>')
    doc = odt(tmp_path, '<text:p text:style-name="P1">Once <text:span text:style-name="T1">upon</text:span> a time</text:p><text:p>Next</text:p>', style)
    first, second = doc.blocks[:2]
    fl = first.items[0].data
    assert (fl.cap, fl.apart[1]) == (3, pytest.approx(7.2)) and "".join(i.text for i in fl.blocks[0].items) == "On"
    assert "".join(i.text for i in first.items) == "ce upon a time"
    # two lines of 1.15 times 12 pt between its foot and the first line's, and that line's capital: 0.7 of the letters' size
    assert fl.blocks[0].items[0].rp["sz"] == pytest.approx((2 * 1.15 * 12 + 0.7 * 12) / 0.7, abs=0.1)
    assert not any(i.kind == "anchor" for i in second.items)
    # more letters than the paragraph has: none
    short = odt(tmp_path, '<text:p text:style-name="P1">O</text:p>', style)
    assert [i.kind for i in short.blocks[0].items] == ["t"]


# --- the sides and distances in the files ---------------------------------------------------------------------------

@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
@pytest.mark.parametrize("sides", ["left", "right", "largest", "both"])
def test_sides_and_distances_survive(tmp_path, ext, sides):
    source = write_docx(tmp_path / "a.docx", text(WORDS, obj=box(100, 50, x=120, sides={"both": "bothSides"}.get(sides, sides), far=(3, 4, 5, 6))))
    officeport.write_document(source, tmp_path / f"b.{ext}")
    back = officeport.read_document(tmp_path / f"b.{ext}")
    fl = next(i.data for b in back.blocks if isinstance(b, Paragraph) for i in b.items if i.kind == "anchor")
    assert fl.sides == sides and fl.wrap == "square"
    assert fl.dist == pytest.approx((3, 4), abs=0.1) and fl.apart == pytest.approx((5, 6), abs=0.1)


def test_a_frame_keeps_its_distance_to_the_text_beside_it(tmp_path):
    frame = '<w:framePr w:w="2000" w:hSpace="200" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="1" w:y="1"/>'
    body = para("Frame", frame + EXACT) + text(WORDS * 2)
    assert lines(tmp_path, body)[1][1] == pytest.approx(LEFT + 100 + 10, abs=0.2)
    source = write_docx(tmp_path / "a.docx", body)
    for ext in ("docx", "rtf"):
        officeport.write_document(source, tmp_path / f"b.{ext}")
        back = officeport.read_document(tmp_path / f"b.{ext}")
        assert next(i.data for b in back.blocks for i in b.items if i.kind == "anchor").apart == pytest.approx((10, 10))


@pytest.mark.parametrize(("side", "sides"), [(0, "both"), (1, "left"), (2, "right"), (3, "largest")])
def test_a_doc_shape_has_its_side_and_distances(tmp_path, side, sides):
    made = DocMake()
    made.para("text")
    reader = doc.Reader(made.write(tmp_path / "a.doc"))
    reader.read()
    far = {0x0384 + k: v * 12700 for k, v in enumerate((5, 3, 6, 4))}
    reader.shapes = {7: {"type": 1, "flags": 0, "members": None, "props": far}, 8: {"type": 1, "flags": 0, "members": None, "props": {}}}
    # square, on that side, below the text: what text goes round isn't behind it
    reader.anchors = {(False, 0): (7, 0, 0, 2000, 1000, 2 << 5 | side << 9 | 0x4000), (False, 1): (8, 0, 0, 2000, 1000, 3 << 5 | 0x4000)}
    f = reader.floating(False, 0, {}).data
    assert (f.wrap, f.sides, f.behind, f.apart, f.dist) == ("square", sides, False, (5, 6), (3, 4))
    f = reader.floating(False, 1, {}).data
    assert (f.wrap, f.behind, f.apart, f.dist) == ("none", True, (9, 9), (0, 0))


def test_an_older_drawing_has_its_side_and_distances(tmp_path):
    def read(wrap: str, more: str = ""):
        shape = (f'<v:rect style="position:absolute;margin-left:120pt;margin-top:0;width:100pt;height:50pt;z-index:-1{more}">'
                 f'{wrap}</v:rect>')
        path = write_docx(tmp_path / "a.docx", f"<w:p><w:r><w:pict {VML}>{shape}</w:pict></w:r></w:p>")
        return next(i.data for b in officeport.read_document(path).blocks for i in b.items if i.kind == "anchor")

    f = read('<w10:wrap type="square" side="right"/>', ";mso-wrap-distance-left:5pt;mso-wrap-distance-right:6pt")
    assert (f.wrap, f.sides, f.behind, f.apart) == ("square", "right", False, (5, 6))
    f = read('<w10:wrap type="square"/>')
    assert (f.sides, f.apart) == ("both", (9, 9))
    f = read("")
    assert (f.wrap, f.behind) == ("none", True)


def test_a_doc_frame_has_its_distance_and_its_drop_capital(tmp_path):
    made = DocMake()
    frame = sprm(0x841A, struct.pack("<h", 2000)) + sprm(0x842F, struct.pack("<h", 300))
    made.para("Frame", papx=frame)
    made.para("Body " + WORDS)
    made.para("T", papx=sprm(0x442C, struct.pack("<H", 3 << 3 | 1)) + sprm(0x842F, struct.pack("<h", 40)))
    made.para("he rest " + WORDS)
    path = made.write(tmp_path / "a.doc")
    found = [i.data for b in officeport.read_document(path).blocks if isinstance(b, Paragraph) for i in b.items if i.kind == "anchor"]
    assert [(f.cap, f.apart) for f in found] == [(0, (15.0, 15.0)), (3, (2.0, 2.0))]


def test_an_rtf_object_text_goes_round_is_not_behind_it(tmp_path):
    for wrap, behind in ((2, False), (3, True)):
        path = tmp_path / "a.rtf"
        path.write_text(r"{\rtf1\ansi{\shp{\*\shpinst\shpleft0\shptop0\shpright1300\shpbottom500\shpbxcolumn\shpbypara\shpwr" + f"{wrap}"
                        r"\shpfblwtxt1{\sp{\sn shapeType}{\sv 1}}{\sp{\sn fBehindDocument}{\sv 1}}}}Text\par}", "ascii")
        assert next(i.data for b in officeport.read_document(path).blocks for i in b.items if i.kind == "anchor").behind is behind


def test_libreoffices_rtf_places_far_objects_against_the_page(tmp_path):
    def placed(generator: str, top: int) -> str:
        path = tmp_path / "a.rtf"
        path.write_text(r"{\rtf1\ansi{\*\generator " + generator + r"}{\shp{\*\shpinst\shpleft600\shptop" + f"{top}" + r"\shpright1300\shpbottom"
                        + f"{top + 500}" + r"\shpwr2\shpbxignore\shpbyignore{\sp{\sn shapeType}{\sv 1}}{\sp{\sn posrelh}{\sv 3}}}}Text\par}", "ascii")
        fl = next(i.data for b in officeport.read_document(path).blocks for i in b.items if i.kind == "anchor")
        return fl.h_rel, fl.v_rel

    assert placed("LibreOffice/25.2;", 15555) == ("page", "page")
    assert placed("LibreOffice/25.2;", 600)[1] == "paragraph"
    assert placed("Riched20 10.0;", 15555)[1] == "paragraph"
