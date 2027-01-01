# SPDX-License-Identifier: MIT OR Apache-2.0
"""Paragraph spacing left to Word ("automatic"): 14 pt by the web's rules, 5 pt in files that say not to use them (measured
in Word's PDFs of three .doc files and in LibreOffice's pages of 32 small documents)."""

from __future__ import annotations

import itertools
import struct

import pytest
from docmake import DocMake, sprm
from fixtures import NUMBERING, SECTION, SETTINGS, para, write_docx
from test_m16c2 import write_rtf
from test_numbering import doc_lists

import officeport
from officeport import layout

AUTO = '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/>'
FLAT = '<w:spacing w:before="0" w:after="0"/>'
SWITCH = '<?xml version="1.0" encoding="UTF-8"?>' + SETTINGS.replace(
    "</w:settings>", "<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>")
LIST = '<w:numPr><w:ilvl w:val="{}"/><w:numId w:val="{}"/></w:numPr>'


def gaps(path) -> list:
    """The room between the lines beyond their height; the first number: how far the first line is below its place."""
    pages, _engine = layout.layout(officeport.read_document(path))
    ys = sorted({round(op[2], 2) for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]).strip()})
    return ys


def room(tmp_path, body: str, plain: str, web: bool) -> list:
    extra = {} if web else {"word/settings.xml": SWITCH}
    a = gaps(write_docx(tmp_path / "a.docx", body, extra=extra))
    b = gaps(write_docx(tmp_path / "b.docx", plain, extra=extra))
    assert len(a) == len(b)
    down = [round(x - y, 1) for x, y in zip(a, b, strict=True)]
    return [down[0], *(round(y - x, 1) for x, y in itertools.pairwise(down))]


def both(shape) -> tuple:
    return shape(AUTO), shape(FLAT)


@pytest.mark.parametrize(("web", "found"), [(True, [0, 14, 0]), (False, [5, 5, 0])])
def test_nothing_above_a_documents_first_paragraph_by_the_webs_rules(tmp_path, web, found):
    assert room(tmp_path, *both(lambda s: para("a", s) + para("b", FLAT) + para("c", FLAT)), web) == found


@pytest.mark.parametrize(("web", "found"), [(True, [0, 14, 14, 14]), (False, [0, 5, 10, 5])])
def test_the_larger_space_counts_by_the_webs_rules_and_the_sum_by_the_old_ones(tmp_path, web, found):
    assert room(tmp_path, *both(lambda s: para("a", FLAT) + para("b", s) + para("c", s) + para("d", FLAT)), web) == found


def test_the_space_between_two_sections_is_kept(tmp_path):
    flowing = SECTION.replace("<w:sectPr>", '<w:sectPr><w:type w:val="continuous"/>')

    def shape(which):
        def make(s):
            first, second = (s, FLAT) if which else (FLAT, s)
            return para("a", FLAT) + para("b", first + flowing) + para("c", second) + para("d", FLAT)
        return make
    for which, found in ((0, [0, 0, 14, 14]), (1, [0, 14, 14, 0])):
        a, b = (write_docx(tmp_path / f"{n}.docx", shape(which)(s), flowing) for n, s in (("a", AUTO), ("b", FLAT)))
        down = [round(x - y, 1) for x, y in zip(gaps(a), gaps(b), strict=True)]
        assert [down[0], *(round(y - x, 1) for x, y in itertools.pairwise(down))] == found


def table(inner: str) -> str:
    return ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/>'
            f'</w:tcPr>{inner}</w:tc></w:tr></w:tbl>')


@pytest.mark.parametrize(("web", "found"), [(True, [0, 0, 14, 0]), (False, [0, 5, 10, 5])])
def test_nothing_at_the_edges_of_a_cell_by_the_webs_rules(tmp_path, web, found):
    assert room(tmp_path, *both(lambda s: para("a", FLAT) + table(para("b", s) + para("c", s)) + para("d", FLAT)), web) == found


@pytest.mark.parametrize(("web", "ends"), [(True, 14), (False, 5)])
def test_nothing_between_the_paragraphs_of_one_list_whatever_their_level(tmp_path, web, ends):
    def shape(s):
        return (para("x", FLAT) + para("a", LIST.format(0, 1) + s) + para("b", LIST.format(1, 1) + s)
                + para("c", LIST.format(0, 1) + s) + para("d", FLAT))
    assert room(tmp_path, *both(shape), web) == [0, ends, 0, 0, ends]


def test_two_lists_keep_the_space_between_them(tmp_path):
    more = {"word/numbering.xml": '<?xml version="1.0" encoding="UTF-8"?>' + NUMBERING.replace(
        "</w:numbering>", '<w:num w:numId="77"><w:abstractNumId w:val="0"/></w:num></w:numbering>')}

    def shape(s):
        return para("x", FLAT) + para("a", LIST.format(0, 1) + s) + para("b", LIST.format(0, 77) + s)
    a, b = (gaps(write_docx(tmp_path / "a.docx", shape(s), extra=more)) for s in (AUTO, FLAT))
    assert [round(x - y, 1) for x, y in zip(a, b, strict=True)] == [0, 14, 28]


def test_a_given_space_is_kept_between_the_paragraphs_of_a_list(tmp_path):
    given = '<w:spacing w:before="0" w:after="200"/>'

    def shape(s):
        return para("a", LIST.format(0, 1) + (given if s is AUTO else s)) + para("b", LIST.format(0, 1) + s)
    assert room(tmp_path, *both(shape), True) == [0, 10]


@pytest.mark.parametrize(("dop", "found"), [(0, [0, 14, 28]), (4, [5, 15, 25])])
def test_automatic_space_of_an_old_word_file(tmp_path, dop, found):
    def old(name, papx):
        d = DocMake()
        for word in ("a", "b", "c"):
            d.para(word, papx=papx)
        d.tables[31] = bytes(512) + struct.pack("<I", dop)
        return gaps(d.write(tmp_path / name))
    given = sprm(0xA413, struct.pack("<H", 100)) + sprm(0xA414, struct.pack("<H", 100))
    a, b = old("a.doc", given + sprm(0x245B, b"\x01") + sprm(0x245C, b"\x01")), old("b.doc", b"")
    assert [round(x - y, 1) for x, y in zip(a, b, strict=True)] == found


def test_the_two_automatic_spaces_of_an_old_word_file_are_read_each_and_lists_have_none(tmp_path):
    def old(papx):
        d = DocMake()
        for word in ("a", "b", "c"):
            d.para(word, papx=papx if word == "b" else b"")
        d.tables[31] = bytes(516)
        return gaps(d.write(tmp_path / "a.doc"))
    flat = old(b"")
    assert [round(x - y, 1) for x, y in zip(old(sprm(0x245B, b"\x01")), flat, strict=True)] == [0, 14, 14]
    assert [round(x - y, 1) for x, y in zip(old(sprm(0x245C, b"\x01")), flat, strict=True)] == [0, 0, 14]

    def listed(papx):
        d = DocMake()
        d.para("x")
        for word in ("a", "b"):
            d.para(word, papx=sprm(0x260A, b"\0") + sprm(0x460B, struct.pack("<h", 1)) + papx)
        d.tables.update({**doc_lists(), 31: bytes(516)})
        return gaps(d.write(tmp_path / "a.doc"))
    pair = zip(listed(sprm(0x245B, b"\x01") + sprm(0x245C, b"\x01")), listed(b""), strict=True)
    assert [round(x - y, 1) for x, y in pair] == [0, 14, 14]


@pytest.mark.parametrize(("web", "found"), [("\\htmautsp", [0, 14, 28]), ("", [5, 15, 25])])
def test_automatic_space_of_an_rtf_file(tmp_path, web, found):
    def rich(s):
        return gaps(write_rtf(tmp_path / "a.rtf", web + rf"\pard{s} a\par b\par c\par"))
    a, b = rich(r"\sb100\sbauto1\sa100\saauto1"), rich("")
    assert [round(x - y, 1) for x, y in zip(a, b, strict=True)] == found


@pytest.mark.parametrize("web", [True, False])
@pytest.mark.parametrize("start", ["", '<w:pgNumType w:start="5"/>'])
@pytest.mark.parametrize("kind", ["docx", "odt", "rtf"])
def test_written_files_stand_as_the_source(tmp_path, kind, start, web):
    body = (para("a", AUTO) + para("b", LIST.format(0, 1) + AUTO) + para("c", LIST.format(0, 1) + AUTO) + para("d", AUTO)
            + table(para("e", AUTO) + para("f", AUTO)) + para("g", AUTO))
    src = write_docx(tmp_path / "a.docx", body, SECTION.replace("</w:sectPr>", start + "</w:sectPr>"),
                     {} if web else {"word/settings.xml": SWITCH})
    officeport.write_document(src, tmp_path / f"b.{kind}")
    first, second = gaps(src), gaps(tmp_path / f"b.{kind}")
    assert second == pytest.approx(first, abs=0.6)
