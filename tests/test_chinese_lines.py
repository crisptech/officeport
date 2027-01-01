"""How Word fills and spaces a line of Chinese text: closing marks that stand past the margin, the room next to Latin
letters that gives way and fills up first, the height of a line, and right tabs past the margin. The rules were measured
in Word's own PDFs of two Chinese documents; the numbers here follow from them at 12 pt, where a Chinese character is
12 pt wide and a digit of the same font 6."""

import zipfile

import pytest
import typeport
from docmake import DocMake, sprm
from fixtures import NS, para, write_docx
from test_m16c2 import write_odt, write_rtf

import officeport
from officeport import docx, layout, odt, rtf
from officeport.fonts import FontBook

WIDTH = 451.3  # of the fixtures' page between its margins
LEFT = TOP = 72.0
FONT = "SimSun"


@pytest.fixture(autouse=True)
def simsun():
    if typeport.find_font("SimSun") is None or typeport.find_font("Arial") is None:
        pytest.skip("SimSun or Arial is not installed")


def look(font=FONT, latin=None, more=""):
    return f'<w:rFonts w:ascii="{latin or font}" w:hAnsi="{latin or font}" w:eastAsia="{font}"{more}/><w:sz w:val="24"/>'


def settings(mode):
    return {"word/settings.xml": f'<w:settings {NS}><w:compat><w:compatSetting w:name="compatibilityMode" '
            f'w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>'}


def pages(tmp_path, body, mode=15):
    doc = docx.read(write_docx(tmp_path / "a.docx", body, extra=settings(mode)))
    return layout.layout(doc, FontBook(doc.font_table, word_lines=True))[0]


def characters(page):
    """The page's lines from the top: for each, its characters with where they start."""
    lines = {}
    for op in page["ops"]:
        if op[0] == "T":
            x = op[1]
            for ch, (glyph, width) in zip(op[6], placed(op), strict=True):
                lines.setdefault(round(op[2], 2), []).append((ch, round(x - LEFT, 2)))
                x += width
    return [sorted(lines[y], key=lambda c: c[1]) for y in sorted(lines)]


def placed(op):
    face, size = op[3], op[4]
    return [(g, face.font.advances(ch)[1][0] * size / face.upm) for g, ch in zip(op[5], op[6], strict=True)]


def lines_of(tmp_path, text, width, more="", jc="both", mode=15, run=None):
    body = para(text, f'{more}<w:ind w:right="{round((WIDTH - width) * 20)}"/><w:jc w:val="{jc}"/>', run or look())
    return characters(pages(tmp_path, body, mode)[0])


def said(line):
    return "".join(ch for ch, _x in line)


def at(line):
    return [x for _ch, x in line]


OFF = '<w:overflowPunct w:val="0"/>'


@pytest.mark.parametrize("mark", "、。，．")
def test_one_closing_mark_stands_past_the_margin(tmp_path, mark):
    first, second = lines_of(tmp_path, "中" * 10 + mark + "中" * 5, 120)
    assert said(first) == "中" * 10 + mark
    assert at(first) == [12.0 * k for k in range(11)]  # nothing is moved for it
    assert said(second) == "中" * 5


@pytest.mark.parametrize("text, more", [("中" * 10 + "、中", OFF), ("中" * 10 + "》中", ""), ("中" * 10 + "中、", "")],
                         ids=["turned off", "a bracket", "a character too many"])
def test_nothing_else_does(tmp_path, text, more):
    first = lines_of(tmp_path, text, 120, more)[0]
    assert len(first) < 11
    assert first[-1][1] == pytest.approx(108, abs=0.02)  # ends at the margin


def test_a_line_that_is_not_justified_lets_the_mark_out_too(tmp_path):
    assert said(lines_of(tmp_path, "中" * 10 + "、中中", 120, jc="left")[0]) == "中" * 10 + "、"


MIXED = "中中中2中中中中中中中中中中"  # the first ten: 36, a room of 3, the digit's 6, a room of 3, 72


@pytest.mark.parametrize("width, first_room, pitch", [
    (120.0, 3.0, 12.0),   # full as it is
    (123.0, 4.5, 12.0),   # what is left over goes to the two rooms
    (126.0, 6.0, 12.0),   # up to twice what they were
    (128.0, 6.0, 12.25),  # and then to every character: 2 pt between ten pieces, less the digit's two sides
])
def test_the_room_next_to_latin_letters_takes_what_is_left_over_first(tmp_path, width, first_room, pitch):
    first = lines_of(tmp_path, MIXED, width)[0]
    assert said(first) == MIXED[:10]
    xs = at(first)
    if pitch == 12.0:
        assert xs[:4] == pytest.approx([0, 12, 24, 36 + first_room], abs=0.02)
    else:
        assert 12.0 < xs[1] < 12.5 and xs[2] - xs[1] == pytest.approx(xs[1], abs=0.02)
        assert xs[3] - 3 * xs[1] == pytest.approx(first_room, abs=0.02)
    assert xs[-1] + 12 == pytest.approx(width, abs=0.02)


def test_that_room_gives_way_for_one_more_character(tmp_path):
    first = lines_of(tmp_path, MIXED, 130)[0]  # one more needs 2 pt; without it 10 pt would be left over
    assert said(first) == MIXED[:11]
    assert at(first)[:4] == pytest.approx([0, 12, 24, 36 + 2], abs=0.02)
    assert at(first)[-1] + 12 == pytest.approx(130, abs=0.02)


@pytest.mark.parametrize("width, more", [(129.0, {}), (127.0, {}), (130.0, {"jc": "left"}), (130.0, {"mode": 14})],
                         ids=["bent as much as filling", "more than half of it", "not justified", "Word 2010"])
def test_and_not_when_that_would_be_no_better(tmp_path, width, more):
    assert said(lines_of(tmp_path, MIXED, width, **more)[0]) == MIXED[:10]


def test_it_never_gives_up_more_than_half(tmp_path):
    # four digits need 6 of the 9 pt; 21 pt are left over without them
    assert said(lines_of(tmp_path, "中中中2中中中中中中8888中中中", 141)[0]) == "中中中2中中中中中中"


def test_a_mark_inside_the_margin_is_part_of_the_line(tmp_path):
    first = lines_of(tmp_path, "中" * 8 + "、中中中", 114)[0]
    assert said(first) == "中" * 8 + "、" and at(first)[-1] == pytest.approx(102, abs=0.02)


def test_the_last_line_keeps_its_room(tmp_path):
    line, = lines_of(tmp_path, "中2中", 120)
    assert at(line) == [0.0, 15.0, 24.0]


def test_the_room_after_a_lines_last_piece_counts_for_nothing(tmp_path):
    first = lines_of(tmp_path, "中" * 9 + "2中中中", 117, OFF)[0]  # 108, the room, the digit: exactly 117
    assert said(first) == "中" * 9 + "2" and at(first)[-1] == pytest.approx(111, abs=0.02)


def test_a_mark_of_both_scripts_comes_from_the_font_the_run_hints_at(tmp_path):
    def third(hint):
        return at(lines_of(tmp_path, "中·中", 200, run=look(latin="Arial", more=hint))[0])[2]
    assert third(' w:hint="eastAsia"') == pytest.approx(24.0, abs=0.02)  # as wide as a character
    assert third("") < 20


# --- how high a line is ------------------------------------------------------------------------------------

def baselines(tmp_path, font, latin=None, text="中"):
    page = pages(tmp_path, "".join(para(text, "", look(font, latin)) for _ in range(3)))[0]
    return sorted({round(op[2], 3) for op in page["ops"] if op[0] == "T"})


@pytest.mark.parametrize("font", ["SimSun", "SimHei", "KaiTi", "黑体"])  # installed or not
def test_a_line_of_a_chinese_font_is_three_tenths_higher_than_the_font(tmp_path, font):
    a, b, c = baselines(tmp_path, font)
    assert b - a == pytest.approx(15.6, abs=0.01) and c - b == pytest.approx(15.6, abs=0.01)
    assert a - TOP == pytest.approx(12 * (220 / 256 + 0.15), abs=0.01)  # half of it above


def test_a_latin_line_and_other_kinds_of_file_keep_the_fonts_own_height(tmp_path):
    a, b, _c = baselines(tmp_path, "Arial", text="abc")
    assert b - a == pytest.approx(13.8, abs=0.02)
    face = FontBook().face("SimSun", False, False)
    assert face.ascent + face.descent == pytest.approx(1.0, abs=0.001) and face.gap > 0.1


def test_the_letters_of_a_chinese_font_that_is_missing_are_half_as_wide(tmp_path):
    assert at(lines_of(tmp_path, "abc", 200, run=look("KaiTi"))[0]) == [0.0, 6.0, 12.0]


# --- a right tab past the margin ----------------------------------------------------------------------------

@pytest.mark.parametrize("mode, kind, end", [(15, "right", WIDTH), (14, "right", WIDTH + 15), (15, "left", WIDTH + 15 + 6)])
def test_a_right_tab_past_the_margin_stops_at_it(tmp_path, mode, kind, end):
    body = (f'<w:p><w:pPr><w:tabs><w:tab w:val="{kind}" w:pos="{round((WIDTH + 15) * 20)}"/></w:tabs></w:pPr>'
            f"<w:r><w:rPr>{look()}</w:rPr><w:t>1</w:t><w:tab/><w:t>7</w:t></w:r></w:p>")
    lines = [c for line in characters(pages(tmp_path, body, mode)[0]) for c in line]
    where = next(x for ch, x in lines if ch == "7")
    if kind == "right":
        assert where + 6 == pytest.approx(end, abs=0.02)
    else:
        assert where != pytest.approx(WIDTH - 6, abs=0.5)


# --- reading and writing the setting --------------------------------------------------------------------------

BODY = para("on") + para("off", OFF)


@pytest.mark.parametrize("kind", ["docx", "odt", "rtf"])
def test_written_files_say_whether_a_mark_may_stand_past_the_margin(tmp_path, kind):
    src = write_docx(tmp_path / "in.docx", BODY)
    officeport.write_document(src, tmp_path / f"out.{kind}")
    back = officeport.read_document(tmp_path / f"out.{kind}")
    assert [p.pp.get("overflowPunct", True) for p in back.blocks][:2] == [True, False]


def test_a_docx_says_so_even_where_it_is_words_default(tmp_path):
    officeport.write_document(write_docx(tmp_path / "in.docx", BODY), tmp_path / "out.docx")
    text = zipfile.ZipFile(tmp_path / "out.docx").read("word/document.xml").decode()
    assert text.count("<w:overflowPunct/>") == 1 and text.count('<w:overflowPunct w:val="0"/>') == 1


def test_the_readers_know_the_setting(tmp_path):
    styles = "".join(f'<style:style style:name="{name}" style:family="paragraph"><style:paragraph-properties '
                     f'style:punctuation-wrap="{value}"/></style:style>' for name, value in (("A", "hanging"), ("B", "simple")))
    doc = odt.read(write_odt(tmp_path / "a.odt", '<text:p text:style-name="A">x</text:p><text:p text:style-name="B">y</text:p>'
                             "<text:p>z</text:p>", styles=styles))
    assert [p.pp.get("overflowPunct") for p in doc.blocks] == [True, False, None]
    doc = rtf.read(write_rtf(tmp_path / "a.rtf", r"\pard x\par\pard\nooverflow y\par"))
    assert [p.pp.get("overflowPunct", True) for p in doc.blocks] == [True, False]
    made = DocMake()
    made.para("x", sprm(0x2435, b"\x00"))
    made.para("y", sprm(0x2435, b"\x01"))
    doc = officeport.read_document(made.write(tmp_path / "t.doc"))
    assert [p.pp.get("overflowPunct") for p in doc.blocks[:2]] == [False, True]
