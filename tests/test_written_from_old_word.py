"""What a document of an old Word keeps when it is written anew: the way it breaks its lines and pages, columns to the
twentieth of a point, breaks at the start of a paragraph, spaces, and footnotes that have marks of their own."""

from __future__ import annotations

import re
import zipfile

import pytest
from fixtures import DOC_RELS, NS, SECTION, para, write_docx
from test_m16c2 import write_odt, write_rtf

import officeport
from officeport import layout
from officeport.model import Cell, Paragraph, Row, shared_columns


def mode(value: int) -> dict:
    return {"word/settings.xml": f'<w:settings {NS}><w:compat><w:compatSetting w:name="compatibilityMode" '
                                 f'w:uri="http://schemas.microsoft.com/office/word" w:val="{value}"/></w:compat></w:settings>'}


def written(tmp_path, body: str, kind: str = "odt", value: int = 15, section: str = SECTION, extra: dict | None = None):
    source = write_docx(tmp_path / "a.docx", body, section, {**mode(value), **(extra or {})})
    officeport.write_document(source, tmp_path / f"out.{kind}")
    return tmp_path / f"out.{kind}"


def part(path, name: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode()


def settings(path) -> dict:
    return dict(re.findall(r'config:name="([^"]+)" config:type="[^"]+">([^<]*)<', part(path, "settings.xml")))


# --- the mode ---------------------------------------------------------------------------------------

BY_MODE = {"JustifyLinesWithShrinking": ("false", "true"), "TabOverMargin": ("true", "false"), "AddFrameOffsets": ("true", "false"),
           "MsWordCompMinLineHeightByFly": ("true", "false"), "DoNotCaptureDrawObjsOnPage": ("true", "false")}


@pytest.mark.parametrize(("value", "new"), [(11, 0), (12, 0), (14, 0), (15, 1)])
def test_an_odt_says_whether_it_is_laid_out_as_before_word_2013(tmp_path, value, new):
    out = written(tmp_path, para("text"), value=value)
    said = settings(out)
    assert {name: said[name] for name in BY_MODE} == {name: both[new] for name, both in BY_MODE.items()}
    assert said["TabsRelativeToIndent"] == "false"  # the others are the same in every mode
    assert (officeport.read_document(out).compat >= 15) is bool(new)


def test_an_odt_that_says_nothing_of_it_reads_as_before(tmp_path):
    assert officeport.read_document(write_odt(tmp_path / "a.odt", "<text:p>text</text:p>")).compat == 15


def test_a_line_grid_is_words_and_not_libreoffices_own(tmp_path):
    styles = part(written(tmp_path, para("text")), "styles.xml")
    found = re.search(r"<style:default-page-layout>.*?</style:default-page-layout>", styles)
    assert found and 'style:layout-grid-standard-mode="true"' in found.group(0)


# --- columns ----------------------------------------------------------------------------------------

def rows(*lines) -> list:
    return [Row([Cell([], width=w) for w in widths], before=before) for before, *widths in lines]


def test_columns_keep_their_twentieths_of_a_point():
    table = rows((5.0, 32.55, 34.15, 28.15))
    assert shared_columns(table) == (5.0, [32.55, 34.15, 28.15])
    assert [c.span for c in table[0].cells] == [1, 1, 1] and table[0].before == 0.0


def test_edges_a_twentieth_apart_are_one_and_two_twentieths_are_two():
    near = rows((0.0, 50.0, 50.0), (0.0, 50.05, 49.95))
    assert shared_columns(near) == (0.0, [50.0, 50.0]) and [[c.span for c in r.cells] for r in near] == [[1, 1], [1, 1]]
    apart = rows((0.0, 50.0, 50.0), (0.0, 50.1, 49.9))
    left, grid = shared_columns(apart)
    assert left == 0.0 and grid == pytest.approx([50.0, 0.1, 49.9]) and [[c.span for c in r.cells] for r in apart] == [[1, 2], [2, 1]]


def test_a_row_may_start_at_an_odd_twentieth():
    assert shared_columns(rows((0.0, 52.55), (32.55, 20.0))) == (0.0, [32.55, 20.0])


def test_a_row_that_starts_further_in_and_cells_over_several_columns():
    table = rows((10.0, 20.0, 30.0), (30.0, 30.0), (10.0, 50.0))
    assert shared_columns(table) == (10.0, [20.0, 30.0])
    assert [r.before for r in table] == [0.0, 20.0, 0.0] and [[c.span for c in r.cells] for r in table] == [[1, 1], [1], [2]]


def test_an_rtf_tables_columns_come_out_as_wide_as_the_file_says(tmp_path):
    row = r"\trowd\trleft0\cellx651\cellx1334\pard\intbl a\cell b\cell\row"
    table = officeport.read_document(write_rtf(tmp_path / "a.rtf", row + r"\pard x\par")).blocks[0]
    assert table.grid == [32.55, 34.15]


@pytest.mark.parametrize("kind", ["odt", "rtf", "docx"])
@pytest.mark.parametrize(("value", "left"), [(14, 72.0), (15, 77.4)])
@pytest.mark.parametrize("indent", [0, 300])
def test_a_tables_text_stands_where_the_mode_puts_it(tmp_path, kind, value, left, indent):
    cells = "".join(f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{para(t)}</w:tc>' for t in ("Cell", "Two"))
    table = (f'<w:tbl><w:tblPr><w:tblInd w:w="{indent}" w:type="dxa"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/>'
             '<w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>'
             f"</w:tblGrid><w:tr>{cells}</w:tr></w:tbl>")
    out = written(tmp_path, para("Body") + table + para("end"), kind, value)
    for path in (tmp_path / "a.docx", out):
        pages_, _engine = layout.layout(officeport.read_document(path))
        at = {"".join(op[6]): op[1] for op in pages_[0]["ops"] if op[0] == "T"}
        assert at["Cell"] == pytest.approx(left + indent / 20, abs=0.1) and at["Two"] == pytest.approx(at["Cell"] + 100, abs=0.1)


# --- breaks -----------------------------------------------------------------------------------------

BREAK = '<w:r><w:br w:type="page"/></w:r>'
TEXT = "<w:r><w:t>next</w:t></w:r>"
LINES = SECTION.replace("</w:sectPr>", '<w:lnNumType w:countBy="1"/></w:sectPr>')


def pages(path) -> list:
    """Each page's paragraphs as (label, text), told by the breaks before them."""
    out: list = [[]]
    for p in officeport.read_document(path).blocks:
        assert isinstance(p, Paragraph)
        if p.pp.get("pageBreakBefore") or p.pp.get("break_before") == "page":
            out.append([])
        out[-1].append((p.label.text if p.label else "", "".join(i.text for i in p.items if i.kind == "t")))
    return out


@pytest.mark.parametrize("value", [14, 15])
def test_a_break_that_opens_a_paragraph_leaves_no_empty_line_behind(tmp_path, value):
    out = written(tmp_path, para("one") + f"<w:p>{BREAK}{TEXT}</w:p>", value=value)
    assert pages(out) == [[("", "one")], [("", "next")]]


def test_the_empty_line_stays_where_it_counts(tmp_path):
    opening = f"<w:p>{BREAK}{TEXT}</w:p>"
    assert pages(written(tmp_path, opening)) == [[("", "")], [("", "next")]]  # all its page has
    after = f"<w:p><w:r><w:t>one</w:t></w:r>{BREAK}</w:p>"
    assert pages(written(tmp_path, after + opening)) == [[("", "one")], [("", "")], [("", "next")]]
    assert pages(written(tmp_path, para("one") + opening, section=LINES)) == [[("", "one"), ("", "")], [("", "next")]]
    lined = '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="000000"/></w:pBdr></w:pPr>' + BREAK + TEXT + "</w:p>"
    assert pages(written(tmp_path, para("one") + lined)) == [[("", "one"), ("", "")], [("", "next")]]
    twice = f"<w:p>{BREAK}{BREAK}{TEXT}</w:p>"
    assert pages(written(tmp_path, para("one") + twice)) == [[("", "one")], [("", "")], [("", "next")]]


@pytest.mark.parametrize("section", [SECTION, LINES])
def test_a_number_goes_with_its_text_to_the_new_page(tmp_path, section):
    numbered = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
    plain = pages(written(tmp_path, para("one") + f"<w:p>{numbered}{TEXT}</w:p>", section=section))[0][1][0]
    out = pages(written(tmp_path, para("one") + f"<w:p>{numbered}{BREAK}{TEXT}</w:p>", section=section))
    assert plain and out[-1] == [(plain, "next")] and all(not label for label, _t in out[0])

    def indents(ppr: str, brk: str) -> tuple:
        path = written(tmp_path, para("one") + f"<w:p>{ppr}{brk}{TEXT}</w:p>", section=section)
        pp = officeport.read_document(path).blocks[-1].pp
        return pp.get("ind_left"), pp.get("ind_first")

    assert indents(numbered, "") == indents(numbered, BREAK) != (0.0, 0.0)


def test_the_tab_after_a_number_keeps_its_stop_on_the_new_page(tmp_path):
    numbered = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
    content = part(written(tmp_path, para("one") + f"<w:p>{numbered}{BREAK}{TEXT}</w:p>"), "content.xml")
    style = next(s for s in re.findall(r"<style:style .*?</style:style>", content) if "fo:break-before" in s)
    assert 'style:tab-stop style:position="36pt"' in style


def test_a_bookmark_and_the_first_page_survive_a_break_at_the_start(tmp_path):
    named = f'<w:p><w:bookmarkStart w:id="0" w:name="here"/><w:bookmarkEnd w:id="0"/>{BREAK}{TEXT}</w:p>'
    out = written(tmp_path, para("one") + named)
    assert part(out, "content.xml").count('text:name="here"') == 1 and len(pages(out)) == 2
    assert "style:master-page-name" in part(out, "content.xml")


def test_the_mark_after_a_break_that_ends_a_paragraph_stood_on_the_new_page_before_2013(tmp_path):
    body = f"<w:p><w:r><w:t>one</w:t></w:r>{BREAK}</w:p>" + para("two")
    assert pages(written(tmp_path, body, value=15)) == [[("", "one")], [("", "two")]]
    assert pages(written(tmp_path, body, value=14)) == [[("", "one")], [("", ""), ("", "two")]]


# --- spaces -----------------------------------------------------------------------------------------

@pytest.mark.parametrize("words", [" one", "  one", "   one  two ", "one   two", "  "])
def test_every_space_is_kept(tmp_path, words):
    out = written(tmp_path, para(words))
    assert "".join(i.text for i in officeport.read_document(out).blocks[0].items) == words
    body = part(out, "content.xml").split("<office:text>")[1]
    assert not re.search(r"<text:(?:p|span)[^>]*[^/]> ", body)  # a plain space at the start would be dropped by a reader


# --- notes with marks of their own ------------------------------------------------------------------

def noted(tmp_path, kind: str, mark: str, own: str):
    def note(nid: int, inner: str, text: str) -> str:
        return f'<w:footnote w:id="{nid}"><w:p><w:r>{inner}</w:r><w:r><w:t xml:space="preserve"> {text}</w:t></w:r></w:p></w:footnote>'

    notes = f'<w:footnotes {NS}>{note(2, own, "author")}{note(3, "<w:footnoteRef/>", "second")}</w:footnotes>'
    body = (f'<w:p><w:r><w:t>one</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows="1" w:id="2"/>{mark}</w:r>'
            '<w:r><w:t>two</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p>')
    rels = DOC_RELS.replace("</Relationships>", '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                                                'relationships/footnotes" Target="footnotes.xml"/></Relationships>')
    return written(tmp_path, body, kind, extra={"word/footnotes.xml": notes, "word/_rels/document.xml.rels": rels})


def shown(path) -> tuple:
    doc = officeport.read_document(path)
    marks = [(i.text, i.data) for p in doc.blocks if isinstance(p, Paragraph) for i in p.items if i.kind == "fn"]
    texts = ["".join(i.text for i in doc.footnotes[nid][0].items) for _m, nid in marks]
    return [m for m, _nid in marks], [nid in doc.own_marks for _m, nid in marks], texts


@pytest.mark.parametrize("kind", ["docx", "odt", "rtf"])
@pytest.mark.parametrize("mark", ["*", "†", "1"])
def test_a_notes_own_mark_is_written_and_the_next_note_is_the_first_counted(tmp_path, kind, mark):
    out = noted(tmp_path, kind, f"<w:t>{mark}</w:t>", f"<w:t>{mark}</w:t>")
    assert shown(out) == ([mark, "1"], [True, False], [f"{mark} author", "1 second"])
    if kind == "docx":
        assert part(out, "word/document.xml").count("customMarkFollows") == 1
    if kind == "odt":
        assert re.findall(r"<text:note-citation([^>]*)>([^<]*)<", part(out, "content.xml")) == [(f' text:label="{mark}"', mark), ("", "1")]


@pytest.mark.parametrize("kind", ["docx", "odt", "rtf"])
def test_a_symbol_can_be_a_notes_own_mark(tmp_path, kind):
    symbol = '<w:sym w:font="Symbol" w:char="F02A"/>'
    source = noted(tmp_path, kind, symbol, symbol)
    assert shown(tmp_path / "a.docx") == shown(source) == (["\uf02a", "1"], [True, False], ["\uf02a author", "1 second"])


def test_a_note_that_asks_for_its_mark_gets_the_symbol(tmp_path):
    noted(tmp_path, "docx", '<w:sym w:font="Symbol" w:char="F02A"/>', "<w:footnoteRef/>")
    assert shown(tmp_path / "a.docx")[2] == ["\uf02a author", "1 second"]


def test_an_odt_note_with_a_label_is_not_counted(tmp_path):
    def note(cite: str) -> str:
        return (f'<text:note text:note-class="footnote">{cite}<text:note-body><text:p>text</text:p></text:note-body></text:note>')

    labelled = '<text:note-citation text:label="*">*</text:note-citation>'
    path = write_odt(tmp_path / "a.odt", f"<text:p>a{note(labelled)}b{note('<text:note-citation/>')}</text:p>")
    assert shown(path)[:2] == (["*", "1"], [True, False])


def test_an_rtf_notes_own_mark_stands_where_the_file_puts_it(tmp_path):
    def look(mark: str) -> dict:
        path = write_rtf(tmp_path / "a.rtf", r"\pard\plain a" + mark + r"{\footnote\pard\plain * text}\par")
        return next(i for i in officeport.read_document(path).blocks[0].items if i.kind == "fn").rp

    assert not look("{*}").get("vert") and look(r"{\super *}")["vert"] == "superscript"


# --- RTF as LibreOffice understands it --------------------------------------------------------------

def test_bold_and_italic_of_right_to_left_text_stay_in_its_half(tmp_path):
    """After \\ltrch LibreOffice makes all of the run bold with \\ab."""
    out = written(tmp_path, para("plain", "", "<w:bCs/><w:iCs/>") + para("fat", "", "<w:b/>"), "rtf")
    runs = [r for r in re.findall(r"\{\\plain([^{}]*)\}", out.read_text("latin-1")) if r.endswith((" plain", " fat"))]
    halves = [r.split("\\ltrch") for r in runs]
    assert "\\ab\\ai" in halves[0][0] and not re.search(r"\\a[bi]\b|\\b\b", halves[0][-1])
    assert re.search(r"\\b\b", halves[1][-1]) and "\\ab" not in runs[1]
    first, second = (p.items[0].rp for p in officeport.read_document(out).blocks[:2])
    assert first.get("bCs") and first.get("iCs") and not first.get("b") and not first.get("i")
    assert second.get("b") and not second.get("bCs")


def test_a_notes_own_mark_and_its_note_share_the_group_that_raises_it(tmp_path):
    text = noted(tmp_path, "rtf", "<w:t>*</w:t>", "<w:t>*</w:t>").read_text("latin-1")
    found = re.search(r"\{\\plain\\super(\\nosupersub)?[^{}]* \*\{\\footnote", text)
    assert found and found.group(1)  # this mark isn't raised in the document
    mark = next(i for i in officeport.read_document(tmp_path / "out.rtf").blocks[0].items if i.kind == "fn")
    assert not mark.rp.get("vert")
