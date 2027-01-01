# SPDX-License-Identifier: MIT OR Apache-2.0
"""Lines laid on a section's document grid, read from and written to every kind of Word file. The places are the ones
LibreOffice and two of Word's own PDFs show: a line takes whole steps, its letters in the middle of them."""

from __future__ import annotations

import itertools
import struct

import pytest
from docmake import DocMake, sprm
from fixtures import DOC_RELS, SECTION, SETTINGS, document, para, write_docx
from test_beside import box
from test_m16c2 import write_rtf

import officeport
from officeport import layout
from officeport.model import Paragraph, Table

GRID = SECTION.replace("</w:sectPr>", '<w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>')
NONE = '<w:spacing w:before="0" w:after="0"/>'
WORDS = "The quick brown fox jumps over the lazy dog while seven wizards box with five jugs of liquid and nobody minds. "


def spacing(line: int, rule: str = "auto") -> str:
    return f'<w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="{rule}"/>'


def baselines(path) -> list:
    pages, _engine = layout.layout(officeport.read_document(path))
    return [sorted({round(op[2], 2) for op in page["ops"] if op[0] == "T" and "".join(op[6]).strip()}) for page in pages]


def on(tmp_path, body: str, section: str = GRID, **extra) -> list:
    return baselines(write_docx(tmp_path / "a.docx", body, section, extra or None))[0]


def steps(found: list) -> list:
    return [round(b - a, 1) for a, b in itertools.pairwise(found)]


def size(points: int) -> str:
    return f'<w:sz w:val="{points * 2}"/>'


def test_every_line_takes_one_step_and_its_letters_stand_in_the_middle(tmp_path):
    body = para("one", NONE) + para("two", NONE) + para("three", NONE)
    plain, grid = on(tmp_path, body, SECTION), on(tmp_path, body)
    height = steps(plain)[0]
    assert height < 18 and steps(grid) == [18, 18]
    assert grid[0] - plain[0] == pytest.approx((18 - height) / 2, abs=0.1)


@pytest.mark.parametrize(("points", "takes"), [(8, 18), (15, 18), (16, 36), (28, 36), (40, 54)])
def test_a_line_too_tall_for_a_step_takes_as_many_as_it_needs(tmp_path, points, takes):
    found = on(tmp_path, para("a", NONE, size(points)) + para("b", NONE, size(points)))
    assert steps(found) == [takes]


def test_line_spacing_multiplies_the_steps_and_never_goes_below_single(tmp_path):
    for line, takes in ((240, 18), (276, 20.7), (360, 27), (480, 36), (192, 18)):
        found = on(tmp_path, para("a", spacing(line)) * 3)
        assert steps(found) == [takes, takes]
        assert found[0] == on(tmp_path, para("a", NONE))[0]  # the extra room is below the letters


def test_exact_lines_leave_the_grid_and_at_least_lines_begin_from_it(tmp_path):
    assert steps(on(tmp_path, para("a", spacing(300, "exact")) * 3)) == [15, 15]
    assert steps(on(tmp_path, para("a", spacing(200, "atLeast")) * 3)) == [18, 18]
    assert steps(on(tmp_path, para("a", spacing(600, "atLeast")) * 3)) == [30, 30]
    assert on(tmp_path, para("a", spacing(600, "atLeast")))[0] == pytest.approx(on(tmp_path, para("a", NONE))[0] + 6, abs=0.02)


def test_a_paragraph_can_leave_the_grid(tmp_path):
    off = '<w:snapToGrid w:val="0"/>' + NONE
    assert on(tmp_path, para("a", off) * 2) == on(tmp_path, para("a", NONE) * 2, SECTION)


def test_a_grid_that_is_only_measured_moves_nothing(tmp_path):
    only = SECTION.replace("</w:sectPr>", '<w:docGrid w:linePitch="360"/></w:sectPr>')
    assert on(tmp_path, para("a", NONE) * 3, only) == on(tmp_path, para("a", NONE) * 3, SECTION)


def table(inner: str) -> str:
    return ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/>'
            f'</w:tcPr>{inner}</w:tc></w:tr></w:tbl>')


def test_lines_in_tables_keep_to_the_grid_only_when_the_file_says_so(tmp_path):
    body = table(para("a", NONE) * 3) + para("b", NONE) * 2
    alone = steps(on(tmp_path, para("a", NONE) * 3, SECTION))
    found = steps(on(tmp_path, body))
    assert found[:2] == alone and found[-1] == 18
    switch = '<?xml version="1.0" encoding="UTF-8"?>' + SETTINGS.replace(
        "</w:settings>", "<w:compat><w:adjustLineHeightInTable/></w:compat></w:settings>")
    assert "adjustLineHeightInTable" in switch
    assert steps(on(tmp_path, body, **{"word/settings.xml": switch}))[:2] == [18, 18]
    switch = switch.replace("InTable/>", 'InTable w:val="0"/>')
    assert steps(on(tmp_path, body, **{"word/settings.xml": switch}))[:2] == alone


def test_lines_broken_again_beside_an_object_stay_on_the_grid(tmp_path):
    def body(obj):
        return f'<w:p><w:pPr>{NONE}</w:pPr>{obj}<w:r><w:t xml:space="preserve">{WORDS * 4}</w:t></w:r></w:p>' + para("after", NONE)
    beside, alone = on(tmp_path, body(box(150, 60))), on(tmp_path, body(""))
    assert len(beside) > len(alone)
    assert set(steps(beside)) == {18}


def test_the_lines_of_a_header_keep_off_the_grid(tmp_path):
    rels = DOC_RELS.replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                                                'relationships/header" Target="header1.xml"/></Relationships>')
    head = '<?xml version="1.0" encoding="UTF-8"?>' + document(para("h", NONE) * 3, "").split("?>", 1)[1].replace(
        "w:document", "w:hdr").replace("<w:body>", "").replace("</w:body>", "")
    section = GRID.replace("<w:sectPr>", '<w:sectPr><w:headerReference w:type="default" r:id="rId99"/>')
    body = f'<w:p><w:pPr>{NONE}</w:pPr>{box(150, 60)}<w:r><w:t>{WORDS * 4}</w:t></w:r></w:p>'
    found = on(tmp_path, body, section, **{"word/header1.xml": head, "word/_rels/document.xml.rels": rels})
    assert steps(found)[:2] == steps(on(tmp_path, para("h", NONE) * 3, SECTION)) and steps(found)[-1] == 18


def test_every_section_has_its_own_grid(tmp_path):
    first = GRID.replace("<w:sectPr>", '<w:sectPr><w:type w:val="continuous"/>').replace('"360"', '"600"')
    last = SECTION.replace("<w:sectPr>", '<w:sectPr><w:type w:val="continuous"/>')
    found = steps(on(tmp_path, para("a", NONE) * 2 + para("a", NONE + first) + para("b", NONE) * 3, last))
    assert found[:2] == [30, 30] and found[-2:] == steps(on(tmp_path, para("b", NONE) * 3, SECTION))


# --- .doc ---

def old(tmp_path, kind: int | None, pitch: int = 360, dop: int | None = None, papx: bytes = b"") -> object:
    d = DocMake()
    for word in ("one", "two", "three"):
        d.para(word, papx=papx)
    d.sepx = (sprm(0x5032, struct.pack("<H", kind)) if kind is not None else b"") + sprm(0x9031, struct.pack("<H", pitch))
    if dop is not None:
        d.tables[31] = bytes(512) + struct.pack("<I", dop)
    return d.write(tmp_path / "a.doc")


@pytest.mark.parametrize(("kind", "pitch"), [(None, 0), (0, 0), (1, 18), (2, 18), (3, 18)])
def test_the_grid_of_an_old_word_file(tmp_path, kind, pitch):
    path = old(tmp_path, kind)
    assert officeport.read_document(path).final_section.grid_pitch == pitch
    assert (steps(baselines(path)[0]) == [18, 18]) == bool(pitch)


def test_a_paragraph_of_an_old_word_file_can_leave_the_grid(tmp_path):
    assert steps(baselines(old(tmp_path, 2, papx=sprm(0x2447, b"\0")))[0]) != [18, 18]


def test_an_old_word_file_says_whether_tables_keep_to_the_grid(tmp_path):
    assert officeport.read_document(old(tmp_path, 2, dop=0)).grid_in_tables
    assert not officeport.read_document(old(tmp_path, 2, dop=8)).grid_in_tables
    assert not officeport.read_document(old(tmp_path, 2)).grid_in_tables


# --- RTF ---

def test_the_grid_of_an_rtf_file(tmp_path):
    def rich(words):
        return write_rtf(tmp_path / "a.rtf", words + r"\pard one\par two\par three\par")
    assert steps(baselines(rich(r"\sectd\sectlinegrid360\sectspecifyl"))[0]) == [18, 18]
    assert steps(baselines(rich(r"\sectd\sectlinegrid360\sectspecifycl"))[0]) == [18, 18]
    assert steps(baselines(rich(r"\sectd\sectlinegrid360"))[0]) != [18, 18]
    assert steps(baselines(rich(r"\sectd\sectlinegrid360\sectdefaultcl"))[0]) != [18, 18]


def test_a_paragraph_of_an_rtf_file_can_leave_the_grid(tmp_path):
    path = write_rtf(tmp_path / "a.rtf", r"\sectd\sectlinegrid400\sectspecifyl\pard\nosnaplinegrid one\par two\par\pard three\par four\par")
    found = steps(baselines(path)[0])
    assert found[0] < 18 and found[2] == 20


def test_tables_of_an_rtf_file_keep_to_the_grid_unless_it_says_no(tmp_path):
    assert officeport.read_document(write_rtf(tmp_path / "a.rtf", r"\pard one\par")).grid_in_tables
    assert not officeport.read_document(write_rtf(tmp_path / "a.rtf", r"\nolnhtadjtbl\pard one\par")).grid_in_tables
    libre = r"{\*\generator LibreOffice/25.2;}\pard one\par"
    assert not officeport.read_document(write_rtf(tmp_path / "a.rtf", libre)).grid_in_tables


# --- written files ---

@pytest.mark.parametrize("kind", ["docx", "odt", "rtf"])
def test_the_grid_is_kept_in_written_files(tmp_path, kind):
    off = '<w:snapToGrid w:val="0"/>' + NONE
    src = write_docx(tmp_path / "a.docx", para("a", NONE) * 3 + para("b", off) * 3 + table(para("c", NONE) * 3), GRID)
    officeport.write_document(src, tmp_path / f"b.{kind}")
    again = officeport.read_document(tmp_path / f"b.{kind}")
    assert again.final_section.grid_pitch == pytest.approx(18, abs=0.05)
    found = [b.pp.get("snapToGrid", True) for b in again.blocks if isinstance(b, Paragraph)]
    assert found[:6] == [True] * 3 + [False] * 3
    assert any(isinstance(b, Table) for b in again.blocks)
    if kind != "odt":  # an .odt file has no such switch
        assert not again.grid_in_tables
    first, second = baselines(src)[0], baselines(tmp_path / f"b.{kind}")[0]
    assert steps(second) == pytest.approx(steps(first), abs=0.11)


@pytest.mark.parametrize("kind", ["docx", "rtf"])
def test_the_switch_for_tables_is_written_too(tmp_path, kind):
    officeport.write_document(old(tmp_path, 2, dop=0), tmp_path / f"b.{kind}")
    assert officeport.read_document(tmp_path / f"b.{kind}").grid_in_tables
