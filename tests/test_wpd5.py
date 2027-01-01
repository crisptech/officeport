"""WordPerfect 5.0 and 5.1 documents read into the document model, one test per reader rule, on files made by
wpd5make.py (written from the WordPerfect 5.1 Developer's Toolkit, independent of the reader); and 5.x to every
output officeport writes."""

from __future__ import annotations

import pytest
from wpd5make import (
    BOLD,
    DELETABLE_RETURN,
    DORMANT_RETURN,
    DOUBLE_UNDERLINE,
    END_CENTER,
    HARD_HYPHEN,
    HARD_HYPHEN_EOL,
    HARD_PAGE,
    HARD_RETURN,
    HARD_SPACE,
    ITALIC,
    LARGE,
    NOTE_NUMBER,
    PAGE_NUMBER,
    RETURN_SOFT_PAGE,
    SMALL_CAPS,
    SOFT_HYPHEN,
    SOFT_HYPHEN_EOL,
    SOFT_PAGE,
    SOFT_RETURN,
    STRIKEOUT,
    SUBSCRIPT,
    SUPERSCRIPT,
    UNDERLINE,
    Wpd5Make,
    var,
)

import officeport
from officeport import wpd
from officeport.errors import OfficeportError
from officeport.model import Paragraph, Table


def read(tmp_path, w: Wpd5Make, **kw):
    return wpd.read(w.write(tmp_path / "t.wpd", **kw))


def paras(blocks):
    return [b for b in blocks if isinstance(b, Paragraph)]


def text(p: Paragraph) -> str:
    return "".join(i.text for i in p.items if i.kind in ("t", "fn"))


def texts(blocks) -> list[str]:
    return [text(p) for p in paras(blocks)]


def runs(doc) -> list:
    return [(i.text, i.rp) for p in paras(doc.blocks) for i in p.items if i.kind == "t"]


# the header and the text ---------------------------------------------------------------------------------------------
@pytest.mark.parametrize("minor", [0, 1])
def test_a_wordperfect_5_document_is_read_not_refused(tmp_path, minor):
    w = Wpd5Make().text("First").code(HARD_RETURN).text("Second")
    assert texts(read(tmp_path, w, minor=minor).blocks) == ["First", "Second"]


def test_a_document_with_no_prefix_packets_is_read(tmp_path):
    w = Wpd5Make().text("Plain")
    assert texts(read(tmp_path, w, index=False).blocks) == ["Plain"]


def test_a_password_protected_5_document_is_refused(tmp_path):
    with pytest.raises(OfficeportError, match="Password-protected"):
        read(tmp_path, Wpd5Make().text("Secret"), key=0x1234)


def test_soft_returns_and_soft_pages_are_spaces_and_hard_returns_end_paragraphs(tmp_path):
    w = (Wpd5Make().text("one").code(SOFT_RETURN).text("two").code(SOFT_PAGE).text("three").code(HARD_RETURN)
         .text("four").code(RETURN_SOFT_PAGE).text("five").code(DORMANT_RETURN).text("six"))
    assert texts(read(tmp_path, w).blocks) == ["one two three", "four", "five", "six"]


def test_a_hard_page_starts_the_next_paragraph_on_a_new_page(tmp_path):
    doc = read(tmp_path, Wpd5Make().text("before").code(HARD_PAGE).text("after"))
    after = paras(doc.blocks)[1]
    assert texts(doc.blocks) == ["before", "after"]
    assert after.items[0].kind == "br" and after.items[0].data == "page"


def test_hard_spaces_and_hyphens_are_kept_and_soft_ones_are_not(tmp_path):
    w = (Wpd5Make().text("a").code(HARD_SPACE).text("b").code(HARD_HYPHEN).text("c").code(HARD_HYPHEN_EOL)
         .text("d").code(SOFT_HYPHEN).text("e").code(SOFT_HYPHEN_EOL).code(SOFT_RETURN).text("f")
         .code(DELETABLE_RETURN).text("g").code(SOFT_RETURN).text("h"))
    assert texts(read(tmp_path, w).blocks) == ["a\u00a0b-c-defg h"]


def test_extended_characters_come_from_their_character_set(tmp_path):
    w = (Wpd5Make().char(ord("A"), 0).char(41, 1).char(30, 1).char(23, 1).char(32, 4).char(31, 4).char(9, 3)
         .char(21, 6).char(200, 11))
    doc = read(tmp_path, w)
    assert texts(doc.blocks) == ["A\u00e9\u00c4\u00df\u201c\u201d\u2502\u2192\ufffd"]
    assert doc.unsupported["WordPerfect characters not mapped (set 11)"] == 1


@pytest.mark.parametrize(("attr", "key", "value"), [
    (BOLD, "b", True), (ITALIC, "i", True), (UNDERLINE, "u", "single"), (DOUBLE_UNDERLINE, "u", "double"),
    (STRIKEOUT, "strike", True), (SUPERSCRIPT, "vert", "superscript"), (SUBSCRIPT, "vert", "subscript"),
    (SMALL_CAPS, "smallCaps", True)])
def test_attributes_turn_on_and_off(tmp_path, attr, key, value):
    doc = read(tmp_path, Wpd5Make().text("a").on(attr).text("b").off(attr).text("c"))
    (a, ra), (b, rb), (c, rc) = runs(doc)
    assert (a, b, c) == ("a", "b", "c")
    assert key not in ra and rb[key] == value and key not in rc


def test_a_size_attribute_is_not_read_and_changes_nothing(tmp_path):
    doc = read(tmp_path, Wpd5Make().text("a").on(LARGE).text("b").off(LARGE))
    assert texts(doc.blocks) == ["ab"] and len(runs(doc)) == 1


# tabs, centring, indents -----------------------------------------------------------------------------------------
def test_a_tab_and_an_indent_are_tabs_and_a_margin_release_is_nothing(tmp_path):
    w = Wpd5Make().tab(0x80).text("a").tab().text("b").indent().text("c")
    items = paras(read(tmp_path, w).blocks)[0].items
    assert [i.kind for i in items] == ["t", "tab", "t", "tab", "t"]


def test_a_line_centred_between_the_margins_is_a_centred_paragraph(tmp_path):
    w = Wpd5Make().center().text("Title").code(END_CENTER).code(HARD_RETURN).text("Body")
    first, second = paras(read(tmp_path, w).blocks)
    assert first.pp.get("jc") == "center" and text(first) == "Title" and "jc" not in second.pp


def test_a_line_flush_right_is_a_right_aligned_paragraph(tmp_path):
    w = Wpd5Make().flush_right().text("Date").code(END_CENTER)
    assert paras(read(tmp_path, w).blocks)[0].pp.get("jc") == "right"


def test_centring_after_text_on_the_line_is_a_tab(tmp_path):
    w = Wpd5Make().text("Left").center().text("Mid")
    p = paras(read(tmp_path, w).blocks)[0]
    assert "jc" not in p.pp and [i.kind for i in p.items] == ["t", "tab", "t"]


# tables --------------------------------------------------------------------------------------------------------------
def test_a_table_is_rows_of_cells_with_the_definitions_widths(tmp_path):
    w = Wpd5Make().text("Before").code(HARD_RETURN).table([["a", "b"], ["c", "d"]], [108, 54]).text("After")
    doc = read(tmp_path, w)
    table = next(b for b in doc.blocks if isinstance(b, Table))
    assert [[texts(c.blocks) for c in r.cells] for r in table.rows] == [[["a"], ["b"]], [["c"], ["d"]]]
    assert table.grid == [108.0, 54.0] and [c.width for c in table.rows[0].cells] == [108.0, 54.0]
    assert texts(doc.blocks) == ["Before", "After"]


def test_cells_joined_across_and_down(tmp_path):
    w = Wpd5Make().table([[("wide", 2, 1, False)], [("tall", 1, 2, False), "x"], [("", 1, 1, True), "y"]],
                         [36, 72])
    table = next(b for b in read(tmp_path, w).blocks if isinstance(b, Table))
    assert table.rows[0].cells[0].span == 2 and table.rows[0].cells[0].width == 108.0
    assert table.rows[1].cells[0].vmerge == "restart" and table.rows[2].cells[0].vmerge == "continue"


# headers, footers and notes ------------------------------------------------------------------------------------------
def test_headers_and_footers_hold_their_text_and_the_page_number(tmp_path):
    w = (Wpd5Make().header(0, 1, Wpd5Make().text("Report")).header(2, 1, Wpd5Make().text("Page ").code(PAGE_NUMBER))
         .text("Body"))
    doc = read(tmp_path, w)
    sec = doc.final_section
    assert texts(sec.headers["default"]) == ["Report"] and texts(doc.blocks) == ["Body"]
    assert [i.kind for i in paras(sec.footers["default"])[0].items] == ["t", "page"]


def test_header_b_goes_under_header_a_and_a_later_header_a_is_not_kept(tmp_path):
    w = (Wpd5Make().header(0, 1, Wpd5Make().text("A")).header(1, 1, Wpd5Make().text("B")).text("Body")
         .header(0, 1, Wpd5Make().text("Chapter two")))
    assert texts(read(tmp_path, w).final_section.headers["default"]) == ["A", "B"]


def test_an_even_page_header_and_a_discontinued_one(tmp_path):
    w = Wpd5Make().header(0, 4, Wpd5Make().text("Even")).header(1, 0, Wpd5Make().text("Off")).text("x")
    doc = read(tmp_path, w)
    assert doc.even_and_odd and texts(doc.final_section.headers["even"]) == ["Even"]
    assert "default" not in doc.final_section.headers


def test_a_footnote_is_marked_in_the_text_and_holds_its_own_number(tmp_path):
    w = Wpd5Make().text("Claim").footnote(3, Wpd5Make().code(NOTE_NUMBER).text(" Source.")).text(" more")
    doc = read(tmp_path, w)
    items = paras(doc.blocks)[0].items
    mark = next(i for i in items if i.kind == "fn")
    assert mark.text == "3" and mark.rp["vert"] == "superscript"
    assert texts(doc.footnotes[mark.data]) == ["3 Source."] and texts(doc.blocks) == ["Claim3 more"]


def test_an_endnote_goes_to_the_end_with_a_raised_number(tmp_path):
    doc = read(tmp_path, Wpd5Make().text("Fact").endnote(1, Wpd5Make().text("Note text")))
    assert [texts(b) for b in doc.endnotes] == [["Note text"]]
    assert runs(doc)[-1][0] == "1" and runs(doc)[-1][1]["vert"] == "superscript"


# fonts and the page format -------------------------------------------------------------------------------------------
def test_the_first_font_in_the_list_sets_the_text_until_a_font_change(tmp_path):
    w = (Wpd5Make().font_list(("Courier 10cpi", 12), ("TmsRmn 14pt (AD)", 14), ("Helv 10pt", 10))
         .text("start").font(1, 14).text("then").font(2, 0).text("last"))
    (a, ra), (b, rb), (c, rc) = runs(read(tmp_path, w))
    assert (a, b, c) == ("start", "then", "last")
    assert (ra["font_ascii"], ra["sz"]) == ("Courier New", 12.0)
    assert (rb["font_ascii"], rb["sz"]) == ("Times New Roman", 14.0)
    assert (rc["font_ascii"], rc["sz"]) == ("Arial", 10.0)  # no size in the change: the list's


def test_a_wordperfect_5_0_font_list_and_its_shorter_font_changes(tmp_path):
    # 5.0 keeps the printer's cell height, under the size printer fonts print at: the name's size counts first
    w = (Wpd5Make().font_list(("Dutch Roman 12pt (HP Roman 8)", 11.54, 7), ("Courier 12cpi", 9, 8),
                              ("Helv", 11, 9), wp50=True)
         .text("start").font(1, 0, hashed=8, wp50=True).text("then").font(2, 0, hashed=9, wp50=True).text("last"))
    (a, ra), (b, rb), (c, rc) = runs(read(tmp_path, w, minor=0))
    assert (a, b, c) == ("start", "then", "last")
    assert (ra["font_ascii"], ra["sz"]) == ("Times New Roman", 12.0)
    assert (rb["font_ascii"], rb["sz"]) == ("Courier New", 10.0)  # 12 to the inch: 120 / 12 points
    assert (rc["font_ascii"], rc["sz"]) == ("Arial", 11.0)


@pytest.mark.parametrize("wp50", [False, True])
def test_a_font_change_whose_hash_is_not_the_fonts_is_not_followed(tmp_path, wp50):
    # a fast-saved document: the matched font is not the one meant, so the text stays in its font
    w = (Wpd5Make().font_list(("Courier 10cpi", 12, 1), ("Helv 10pt", 10, 2), wp50=wp50)
         .text("start").font(1, 14, hashed=3, wp50=wp50).text("then"))
    doc = read(tmp_path, w, minor=0 if wp50 else 1)
    ra, rb = runs(doc)[0][1], runs(doc)[-1][1]
    assert "".join(t for t, _ in runs(doc)) == "startthen"
    assert rb["font_ascii"] == ra["font_ascii"] == "Courier New"
    assert rb["sz"] == (12.0 if wp50 else 14.0)  # 5.1's change has a point size of its own
    assert doc.unsupported["Font changes of a fast-saved document"] == 1


def test_the_initial_codes_apply_from_the_start(tmp_path):
    w = Wpd5Make().initial_codes(Wpd5Make().on(BOLD)).text("Bold from the start")
    assert runs(read(tmp_path, w))[0][1].get("b") is True


def test_margins_set_before_the_text_are_the_pages_and_after_it_indent_the_paragraphs(tmp_path):
    w = (Wpd5Make().margins(54, 90).top_bottom(36, 48).text("first").code(HARD_RETURN).margins(90, 90)
         .text("second"))
    doc = read(tmp_path, w)
    sec = doc.final_section
    assert (sec.left, sec.right, sec.top, sec.bottom) == (54.0, 90.0, 36.0, 48.0)
    first, second = paras(doc.blocks)
    assert "ind_left" not in first.pp and second.pp["ind_left"] == 36.0


@pytest.mark.parametrize(("mode", "jc"), [(0, "left"), (1, "both"), (2, "center"), (3, "right")])
def test_justification_sets_the_paragraphs_after_it(tmp_path, mode, jc):
    w = Wpd5Make().justify(mode).text("x")
    assert paras(read(tmp_path, w).blocks)[0].pp["jc"] == jc


def test_line_spacing_and_tab_stops_carry_to_the_paragraphs(tmp_path):
    w = Wpd5Make().spacing(1.5).tab_set([(108, 0), (288, 2), (360, 7)]).text("x")
    pp = paras(read(tmp_path, w).blocks)[0].pp
    assert (pp["line"], pp["line_rule"]) == (360, "auto")
    assert pp["tabs"] == ((36.0, "left", "none"), (216.0, "right", "none"), (288.0, "decimal", "dot"))


# what is not read, damaged files ---------------------------------------------------------------------------------
def test_graphics_are_counted_not_read(tmp_path):
    doc = read(tmp_path, Wpd5Make().raw(var(0xDA, 0x00, bytes(20))).text("x"))
    assert texts(doc.blocks) == ["x"]
    assert doc.unsupported["Graphics boxes and lines"] == 1

# paragraph numbers -----------------------------------------------------------------------------------------------
def numbered(w: Wpd5Make, levels: list[int], **kw) -> Wpd5Make:
    for k, level in enumerate(levels):
        w.number(level, **kw).text(f" item{k}").code(HARD_RETURN)
    return w


def test_paragraph_numbers_are_counted_in_wordperfects_own_style_until_a_definition(tmp_path):
    doc = read(tmp_path, numbered(Wpd5Make(), [0, 1, 1, 0, 1, 2]))
    assert texts(doc.blocks) == ["1. item0", "a. item1", "b. item2", "2. item3", "a. item4", "i. item5"]
    assert "Paragraph numbers" not in doc.unsupported


def test_the_stored_number_text_is_not_trusted(tmp_path):
    # WordPerfect 5.0 leaves its formatter's "1" in every number it has not reformatted
    doc = read(tmp_path, numbered(Wpd5Make(), [0, 0, 0], stored=b"1"))
    assert [t[:2] for t in texts(doc.blocks)] == ["1.", "2.", "3."]


def test_a_definition_sets_the_styles_and_the_counts_to_start_from(tmp_path):
    outline = b" I. A. 1. a.(1)(a) i) a)"
    w = numbered(Wpd5Make().number_definition(outline, starts=(3, 0, 0, 0, 0, 0, 0, 0)), [0, 1, 1, 2, 3, 4, 6])
    assert [t.split()[0] for t in texts(read(tmp_path, w).blocks)] == ["IV.", "A.", "B.", "1.", "a.", "(1)", "i)"]


@pytest.mark.parametrize("wp50", [False, True])
def test_legal_numbers_carry_the_levels_above(tmp_path, wp50):
    legal = b" 1..1 .1 .1 .1 .1 .1 .1 "
    w = numbered(Wpd5Make().number_definition(legal, attach=0xFE, wp50=wp50), [0, 1, 1, 2, 0, 1])
    # 5.1 says which levels carry the one above; 5.0 has no such flags, and ".1" is how its legal style reads
    assert [t.split()[0] for t in texts(read(tmp_path, w).blocks)] == ["1.", "1.1", "1.2", "1.2.1", "2.", "2.1"]


def test_a_number_without_a_fixed_level_takes_it_from_the_tabs_before_it(tmp_path):
    w = Wpd5Make().number(0, fixed=False).text("top").code(HARD_RETURN)
    w.tab().tab().number(0, fixed=False).text("deep").code(HARD_RETURN)
    w.tab().number(0, fixed=False).text("middle").code(HARD_RETURN)
    assert [t.replace("\t", "") for t in texts(read(tmp_path, w).blocks)] == ["1.top", "i.deep", "a.middle"]


def test_bullet_levels_show_their_character(tmp_path):
    bullets = bytes([0, 0, 4]) * 4 + bytes([0, 250, 99]) * 4  # set 4's large bullet; then an unknown character
    w = numbered(Wpd5Make().number_definition(bullets), [0, 5])
    assert [t.split()[0] for t in texts(read(tmp_path, w).blocks)] == ["\u25cf", "\u2022"]


def test_numerals():
    from officeport.wpd5 import numeral
    assert [numeral(ord("I"), n) for n in (1, 4, 9, 14, 40, 1994)] == ["I", "IV", "IX", "XIV", "XL", "MCMXCIV"]
    assert [numeral(ord("a"), n) for n in (1, 26, 27, 53)] == ["a", "z", "aa", "aaa"]
    assert [numeral(ord("1"), n) for n in (1, 10)] == ["1", "10"]


def test_a_damaged_code_is_skipped_and_counted(tmp_path):
    bad = bytearray(var(0xD1, 0x01, bytes(31)))
    bad[-1] = 0x00  # the closing code is wrong
    doc = read(tmp_path, Wpd5Make().text("a").raw(bytes(bad)).text("b"))
    assert doc.unsupported["Damaged WordPerfect codes skipped"] >= 1 and texts(doc.blocks)[0].startswith("a")


def test_a_cut_short_document_reads_or_says_why_at_every_length(tmp_path):
    full = (Wpd5Make().font_list(("Courier 10cpi", 12)).text("Hello").on(BOLD).text("there").off(BOLD)
            .table([["a", "b"]], [50, 50]).footnote(1, Wpd5Make().text("n")).code(HARD_RETURN).build())
    for n in range(len(full)):
        (tmp_path / "t.wpd").write_bytes(full[:n])
        try:
            wpd.read(tmp_path / "t.wpd")
        except OfficeportError:
            pass


# to every output -----------------------------------------------------------------------------------------------------
@pytest.mark.parametrize("ext", ["pdf", "docx", "odt", "rtf", "txt"])
def test_a_wordperfect_5_document_converts_to_every_output(tmp_path, ext):
    src = (Wpd5Make().center().text("Minutes").code(END_CENTER).code(HARD_RETURN).text("Present: ").on(BOLD)
           .text("all").off(BOLD).code(HARD_RETURN).table([["Item", "Owner"]], [150, 100])
           .write(tmp_path / "t.wpd"))
    out = tmp_path / f"out.{ext}"
    if ext == "pdf":
        officeport.convert(src, out)
    else:
        officeport.write_document(src, out, kind="wpd")
    assert out.stat().st_size > 0
    if ext == "txt":
        body = out.read_text(encoding="utf-8")
        assert "Minutes" in body and "Present: all" in body and "Owner" in body
