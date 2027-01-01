"""What LibreOffice's RTF leaves out or writes its own way, and how it is read back. Every rule has a twin without the
generator's name: the same words from another program keep their plain meaning."""

import pytest

from officeport import rtf
from officeport.model import Paragraph

FONTS = (r"{\fonttbl{\f0\froman\fcharset0 Times New Roman;}{\f1\froman\fcharset2 Symbol;}{\f2\fswiss\fcharset0 Arial;}"
         r"{\f3\fnil\fcharset0 SimSun;}}{\colortbl;\red255\green0\blue0;}")
STYLES = (r"{\stylesheet{\s0\fs24 Normal;}{\s1\sbasedon0\keepn\sb100\sa200\contextualspace First;}"
          r"{\s2\sbasedon1\li300 Plain;}{\s3\sbasedon1\outlinelevel1\b Heading;}{\s4\sbasedon1\sb40 Spaced;}}")
LISTS = (r"{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0\leveljc0\levelstartat1\levelfollow0"
         r"{\leveltext \'02\'00.;}{\levelnumbers\'01;}\fi-360\li720}\listid1}"
         r"{\list\listtemplateid2{\listlevel\levelnfc23\leveljc0\levelstartat1\levelfollow0"
         r"{\leveltext \'01\u61623 ?;}{\levelnumbers;}\f9\fi-360\li720}\listid2}}"
         r"{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}{\listoverride\listid2\listoverridecount0\ls2}}")
NAME = r"{\*\generator LibreOffice/24.8.4.2$Windows_X86_64}"


def read(tmp_path, body: str, by: bool = True):
    path = tmp_path / "a.rtf"
    path.write_bytes((r"{\rtf1\ansi\ansicpg1252\deff0" + FONTS + STYLES + LISTS + (NAME if by else "") + body + "}").encode("latin-1"))
    return rtf.read(path)


def words(paragraph) -> str:
    return "".join(i.text for i in paragraph.items)


# --- styles ------------------------------------------------------------------------------------------------------------
@pytest.mark.parametrize("by", [True, False])
def test_keep_with_next_is_inherited_by_headings_alone(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\s1 a\par\pard\plain\s2 b\par\pard\plain\s3 c\par", by)
    keeps = [bool(p.pp.get("keepNext")) for p in doc.blocks[:3]]
    assert keeps == [True, False, True]  # whoever wrote it: a style that turns it off has no word for that


@pytest.mark.parametrize("by", [True, False])
def test_spaces_written_without_the_contextual_word_turn_it_off(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\s1 a\par\pard\plain\s4 b\par\pard\plain\s1\sb60 c\par"
                         r"\pard\plain\s1\sb60\contextualspace d\par", by)
    assert [bool(p.pp.get("contextualSpacing")) for p in doc.blocks[:4]] == [True, False, False, True]


def test_a_new_run_of_tab_stops_replaces_the_one_before(tmp_path):
    doc = read(tmp_path, r"\pard\plain\tx720\tqr\tx1440\sb0\tx2880 a\par", False)
    assert [t[0] for t in doc.blocks[0].pp["tabs"]] == [144.0]
    doc = read(tmp_path, r"\pard\plain\tx720\tqr\tx1440 a\par", False)
    assert [t[:2] for t in doc.blocks[0].pp["tabs"]] == [(36.0, "left"), (72.0, "right")]


@pytest.mark.parametrize("by", [True, False])
def test_a_style_without_pard_begins_a_paragraph_afresh(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\s0\li500\b a\par \s2 b\par", by)
    b = doc.blocks[1]
    assert words(b) == "b" and bool(b.items[0].rp.get("b")) is not by
    assert b.pp["ind_left"] == 15.0


# --- characters --------------------------------------------------------------------------------------------------------
def test_east_asian_text_has_its_own_size_and_weight(tmp_path):
    doc = read(tmp_path, r"\pard\plain\fs20\b0\dbch\af3\afs32\ab \loch Latin{\dbch\af3\afs32\ab \u23383 ?}\par")
    latin = next(i for i in doc.blocks[0].items if "Latin" in i.text)
    han = next(i for i in doc.blocks[0].items if "字" in i.text)
    assert (latin.rp["sz"], bool(latin.rp.get("b"))) == (10.0, False)
    assert (han.rp["sz"], bool(han.rp.get("b")), han.rp.get("hint")) == (16.0, True, "eastAsia")


@pytest.mark.parametrize("by", [True, False])
def test_marks_both_fonts_have_are_wide_among_east_asian_text(tmp_path, by):
    han = r"{\dbch\af3 " + r"\u23383 ?" * 12 + "}"
    doc = read(tmp_path, r"\pard\plain " + han + r"{\loch 3\u183 ?23\u8221 ?}" + han + r"\par"
                         r"\pard\plain{\loch Mostly Latin \u8220 ?letters\u8221 ? here}{\dbch\af3 \u23383 ?}\par", by)
    first, second = doc.blocks[:2]
    wide = "".join(i.text for i in first.items if i.rp.get("hint") == "eastAsia" and "字" not in i.text)
    assert wide == ("·”" if by else "") and words(first) == "字" * 12 + "3·23”" + "字" * 12
    assert [i.text for i in second.items if i.rp.get("hint") == "eastAsia"] == ["字"]


@pytest.mark.parametrize("by", [True, False])
def test_east_asian_text_stands_off_from_latin_unless_asked_not_to(tmp_path, by):
    p = read(tmp_path, r"\pard\plain a\par", by).blocks[0]
    assert (p.pp.get("autoSpaceDE"), p.pp.get("autoSpaceDN")) == ((None, None) if by else (False, False))


@pytest.mark.parametrize("by", [True, False])
def test_the_mark_of_a_paragraph_is_as_tall_as_its_last_text(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\fs24{\fs40 tall}{\fs16  }\par", by)
    assert doc.blocks[0].mark_rp["sz"] == (20.0 if by else 12.0)


# --- groups, headers and sections --------------------------------------------------------------------------------------
@pytest.mark.parametrize("by", [True, False])
def test_a_paragraph_begun_in_a_group_goes_on_after_it(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\li100 before\par{\pard\plain\li900 inside} after\par", by)
    assert words(doc.blocks[1]) == "inside after"
    assert doc.blocks[1].pp["ind_left"] == (45.0 if by else 5.0)


@pytest.mark.parametrize("by", [True, False])
def test_an_empty_first_page_header_is_left_out(tmp_path, by):
    doc = read(tmp_path, r"\sectd\titlepg{\headerf\pard\plain\par}{\header\pard\plain Head\par}\pard\plain a\par", by)
    assert bool(doc.final_section.headers.get("first")) is not by
    doc = read(tmp_path, r"\sectd\titlepg{\headerf\pard\plain First\par}\pard\plain a\par", by)
    assert words(doc.final_section.headers["first"][0]) == "First"


# --- lists -------------------------------------------------------------------------------------------------------------
def item(own: str, label: str, text: str) -> str:
    return r"\pard\plain\s0" + own + r"{\listtext\pard\plain" + label + r"\tab}\ilvl0\ls1 " + text + r"\par"


@pytest.mark.parametrize("by", [True, False])
def test_a_list_items_indent_is_its_levels(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\s2{\listtext\pard\plain 1.\tab}\ilvl0\ls1\fi-360\li1020\lin1020 one\par"
                         r"\pard\plain\s2{\listtext\pard\plain 2.\tab}\ilvl0\ls1\fi-360\li1020\lin1020\li1500\lin1500 two\par", by)
    one, two = doc.blocks[:2]
    assert one.pp["ind_left"] == (36.0 if by else 51.0) and one.pp["ind_first"] == -18.0
    assert two.pp["ind_left"] == 75.0  # the second one is the paragraph's own


def test_a_label_looks_like_its_paragraph_but_for_what_it_says(tmp_path):
    doc = read(tmp_path, item("", r"  1.", r"{\fs36\b\cf1 big}") + item("", r"\fs16  2.", r"{\fs36\b big}")
               + item("", r"  3.", r"{\fs36 one}{\fs20 two}"))
    one, two, three = (p.label for p in doc.blocks[:3])
    assert [x.text for x in (one, two, three)] == ["1.", "2.", "3."]
    assert (one.rp["sz"], bool(one.rp.get("b")), one.rp.get("color")) == (18.0, True, "FF0000")
    assert (two.rp["sz"], bool(two.rp.get("b"))) == (8.0, True)
    assert three.rp["sz"] == 12.0  # its text has no one size: the style's


@pytest.mark.parametrize(("text", "link", "red"), [("", r"\cf1", False), (r"\cf1", "", True)])
def test_a_label_takes_the_colour_of_the_text_and_not_of_a_link_in_it(tmp_path, text, link, red):
    field = r'{\field{\*\fldinst HYPERLINK "http://a.example/"}{\fldrslt{' + link + " link}}}"
    label = read(tmp_path, item("", r"  1.", "{" + text + " text }" + field)).blocks[0].label
    assert (label.rp.get("color") == "FF0000") is red


def test_a_labels_look_does_not_come_from_the_files_defaults(tmp_path):
    doc = read(tmp_path, r"{\*\defchp\fs44}" + item("", r"  1.", r"{\fs36 text}"))
    assert doc.blocks[0].label.rp["sz"] == 18.0


def test_the_space_before_a_label_of_an_unknown_list_goes_too(tmp_path):
    doc = read(tmp_path, r"\pard\plain\s0{\listtext\pard\plain  (x)\tab}\ilvl0\ls7 a\par")
    assert doc.blocks[0].label.text == "(x)"


def test_two_notes_with_their_own_marks_keep_their_own_texts(tmp_path):
    doc = read(tmp_path, r"\pard\plain a" + note("*", "First.") + "b" + note("+", "Second.") + r"\par")
    ids = [i.data for i in doc.blocks[0].items if i.kind == "fn"]
    assert [words(doc.footnotes[k][0]) for k in ids] == ["*First.", "+Second."]


@pytest.mark.parametrize("by", [True, False])
def test_a_bullet_of_a_font_missing_from_the_table_is_wingdings(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\s0{\listtext\pard\plain \u61623 ?\tab}\ilvl0\ls2 a\par", by)
    label = doc.blocks[0].label
    assert label.rp["font_ascii"] == ("Wingdings" if by else "Symbol") and label.rp["symbol"]


# --- drawings ----------------------------------------------------------------------------------------------------------
def shape(top: int, bottom: int, left: int = 0) -> str:
    place = rf"\shpleft{left}\shptop{top}\shpright{left + 1000}\shpbottom{bottom}"
    return (r"{\field{\*\fldinst SHAPE}{\fldrslt{\shp{\*\shpinst" + place + r"\shpwr3\shpbypara"
            r"{\sp{\sn shapeType}{\sv 1}}{\sp{\sn posrelh}{\sv 2}}{\sp{\sn fLine}{\sv 1}}}}}}")


@pytest.mark.parametrize(("by", "top", "bottom", "left", "inline"), [
    (True, -800, 0, 0, True), (False, -800, 0, 0, False), (True, 200, 900, 0, False), (True, -800, 0, 700, False)])
def test_a_shape_that_stands_on_its_line_is_part_of_it(tmp_path, by, top, bottom, left, inline):
    items = read(tmp_path, r"\pard\plain a" + shape(top, bottom, left) + r"b\par", by).blocks[0].items
    pictures = [i for i in items if i.kind == "img"]
    assert bool(pictures) is inline and any(i.kind == "anchor" for i in items) is not inline
    if inline:
        assert (round(pictures[0].data.width), round(pictures[0].data.height)) == (50, 40)


@pytest.mark.parametrize(("by", "top", "posv", "found"), [
    (True, 9440, 3, "margin"), (False, 9440, 3, "paragraph"), (True, 7000, 3, "paragraph"), (True, 9440, 0, "paragraph")])
def test_what_is_lined_up_far_below_its_paragraph_is_lined_up_with_the_text_area(tmp_path, by, top, posv, found):
    body = (rf"{{\shp{{\*\shpinst\shpwr1\shpleft0\shptop{top}\shpright1000\shpbottom{top + 400}{{\sp{{\sn shapeType}}{{\sv 1}}}}"
            rf"{{\sp{{\sn posrelv}}{{\sv 2}}}}{{\sp{{\sn posv}}{{\sv {posv}}}}}}}}}")
    f, = (i.data for i in read(tmp_path, r"\pard\plain a" + body + r"b\par", by).blocks[0].items if i.kind == "anchor")
    assert (f.v_rel, f.v_align) == (found, "bottom" if posv else None)


# --- notes -------------------------------------------------------------------------------------------------------------
def note(mark: str, text: str, inside: str | None = None) -> str:
    return r"{\super " + mark + r"{\*\footnote " + (mark if inside is None else inside) + r"\pard\plain\fs18 " + text + "}}"


@pytest.mark.parametrize("by", [True, False])
def test_a_note_with_its_own_mark_is_not_counted(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain Title" + note("*", "Own.") + " and" + note(r"\chftn ", "Counted.") + r"\par", by)
    line = doc.blocks[0]
    assert words(line) == "Title* and1"
    marks = [i for i in line.items if i.kind == "fn"]
    assert [i.text for i in marks] == ["*", "1"] and all(i.rp["vert"] == "superscript" for i in marks)
    assert [words(next(b for b in doc.footnotes[i.data] if isinstance(b, Paragraph))) for i in marks] == ["*Own.", "1Counted."]


def test_a_note_that_does_not_begin_with_the_mark_before_it_is_counted(tmp_path):
    doc = read(tmp_path, r"\pard\plain End" + note("", "Text.", "") + r"\par")
    assert words(doc.blocks[0]) == "End1"


@pytest.mark.parametrize("by", [True, False])
def test_a_notes_number_is_as_big_as_the_notes_text(tmp_path, by):
    doc = read(tmp_path, r"\pard\plain\fs24 a{\super\chftn{\*\footnote\chftn\pard\plain\fs24{\fs17 Text.}}}\par", by)
    first = next(iter(doc.footnotes.values()))[0].items[0]
    assert first.text == "1" and first.rp["sz"] == (8.5 if by else 12.0)
