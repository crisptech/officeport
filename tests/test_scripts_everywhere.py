"""Text set outside paragraphs (chart titles and labels, worksheet cells, SVG pictures, WordArt, charts written as
metafiles) in scripts its font hasn't got: each letter in a font that has it, joined and ordered as the script is written."""

import itertools
import re

import pytest
import typeport
from fixtures import para, write_docx
from test_m16c import chart_docx, chart_xml
from test_m16d2 import book, lay
from test_shapes import pict, style
from test_slides import PIC_RELS, PNG, SVG_EXT, pages_of, picture

import officeport
from officeport import chart, docx, emfwrite, layout
from officeport.fonts import FontBook, Shaped
from officeport.sheet.model import Align, Cell, Font, Sheet
from officeport.sheet.model import Style as CellStyle

HINDI, THAI, CHINESE, ARABIC = "हिन्दी", "ภาษาไทย", "售价", "مرحبا"
pytestmark = pytest.mark.skipif(not all(map(typeport.find_font, ("Nirmala UI", "Leelawadee UI", "Microsoft YaHei"))),
                                reason="Windows' own fonts for these scripts aren't here")


def drawn(ops) -> list:
    return [op for op in ops if op[0] == "T" and op[5]]


def check(ops, *words) -> None:
    """Every word is drawn, no letter as an empty box, Hindi and Thai by the shaping engine, one piece after the other."""
    ops = drawn(ops)
    said = "".join(op[5].text if isinstance(op[5], Shaped) else "".join(op[6]) for op in ops)
    for word in words:
        assert word in said, said
    for op in ops:
        glyphs, text = op[5], op[6]
        assert not any(g == 0 for g in glyphs), (text, op[3])
        assert isinstance(glyphs, Shaped) == any(map(typeport.is_complex, "".join(text)))


def test_a_charts_title(tmp_path):
    pages, _engine = layout.layout(docx.read(chart_docx(tmp_path, chart_xml(title=f"Net {HINDI} {CHINESE}"))))
    check(pages[0]["ops"], "Net ", HINDI, CHINESE, "2020")
    net, hindi, chinese = (next(op for op in drawn(pages[0]["ops"]) if word in "".join(op[6])) for word in ("Net", "ह", "售"))
    assert net[1] < hindi[1] < chinese[1] and net[2] == hindi[2] == chinese[2]
    assert net[1] + end(chinese) == pytest.approx(2 * 72 + 300, abs=0.2)  # in the middle of its 300 points, all of it


def test_arabic_in_a_charts_title_is_joined_and_reads_from_the_right(tmp_path):
    pages, _engine = layout.layout(docx.read(chart_docx(tmp_path, chart_xml(title=ARABIC))))
    op = next(op for op in drawn(pages[0]["ops"]) if "ح" in "".join(op[6]))
    assert "".join(op[6]) == ARABIC[::-1]
    face = op[3]
    assert op[5][-1] == face.char("\ufee3")[0]  # the first letter in its first-of-a-word form, at the right end


def test_worksheet_cells(tmp_path):
    sheet = Sheet("s")
    sheet.set(0, 0, Cell(f"Net {HINDI} {THAI}", "s"))
    sheet.set(1, 0, Cell(CHINESE, "s"))
    pages, _notes = lay(book(sheet))
    check(pages[0]["ops"], "Net ", HINDI, THAI, CHINESE)


def test_a_wrapped_cell_breaks_thai_between_words_and_hindi_between_syllables():
    from officeport.sheet.pages import _letters, _tokens
    assert "".join(_tokens(f"a {THAI} b")) == f"a {THAI} b"
    if any(typeport.line_breaks(THAI, words=True)[:-1]):
        assert _tokens(f"a {THAI} b") == ["a", " ", "ภาษา", "ไทย", " ", "b"]
    assert _letters("क्षिप्रa1") == ["क्षि", "प्र", "a", "1"] and _letters("abc") == ["a", "b", "c"] and _tokens("one two") == ["one", " ", "two"]

    def lines(text, size):
        sheet = Sheet("s")
        sheet.set(0, 0, Cell(text, "s", style=1))
        pages, _notes = lay(book(sheet, styles=[CellStyle(font=Font(name="Calibri", size=size), align=Align(wrap=True))]))
        found = [op[5].text for op in drawn(pages[0]["ops"]) if isinstance(op[5], Shaped)]
        assert len(found) > 1 and "".join(found) == text
        return found
    for size in range(8, 16):
        assert all(re.fullmatch("(क्षि|प्र|र्कि)+", line) for line in lines("क्षिप्रर्कि" * 8, size)), size
        if any(typeport.line_breaks(THAI, words=True)[:-1]):
            assert all(re.fullmatch("(ภาษา|ไทย)+", line) for line in lines(THAI * 6, size)), size


def test_a_joiner_stays_in_the_word_it_joins():
    fonts = FontBook()
    ((face, glyphs, *_rest),) = fonts.line("क्\u200dष", fonts.face("Arial", False, False))
    assert isinstance(glyphs, Shaped) and glyphs.text == "क्\u200dष" and face.has("क")


def end(op) -> float:
    return op[1] + (sum(op[5].advances) if isinstance(op[5], Shaped) else op[3].measure("".join(op[6]))[0]) * op[4] / op[3].upm


def test_an_svg_pictures_text(tmp_path):
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="200" height="50"><text x="100" y="30" text-anchor="middle" '
           f'font-family="Arial" font-size="12">Net {HINDI} {CHINESE}</text></svg>').encode()
    pages, _painter = pages_of(tmp_path, picture(SVG_EXT), slide_rels=[PIC_RELS], parts={"ppt/media/a.png": PNG, "ppt/media/a.svg": svg})
    check(pages[0]["ops"], "Net ", HINDI, CHINESE)
    ops = drawn(pages[0]["ops"])
    assert all(b[1] == pytest.approx(end(a), abs=0.01) for a, b in itertools.pairwise(ops))
    alone = drawn(pages_of(tmp_path, picture(SVG_EXT), slide_rels=[PIC_RELS], parts={
        "ppt/media/a.png": PNG, "ppt/media/a.svg": re.sub("Net .*?<", "Net<", svg.decode()).encode()})[0][0]["ops"])
    assert ops[0][1] + end(ops[-1]) == pytest.approx(alone[0][1] + end(alone[0]), abs=0.05)  # about the same middle


def test_word_art(tmp_path):
    path = write_docx(tmp_path / "a.docx", pict(
        f'<v:shape type="#_x0000_t136" style="{style(100, 200, 300, 100)}" fillcolor="red" stroked="f">'
        f'<v:textpath style="font-family:&quot;Arial&quot;" string="Net {HINDI}"/></v:shape>'))
    pages, _engine = layout.layout(docx.read(path))
    check(pages[0]["ops"], "Net ", HINDI)
    scale = next(op for op in pages[0]["ops"] if op[0] == "X+")[1]
    first, last = drawn(pages[0]["ops"])[0], drawn(pages[0]["ops"])[-1]
    end = last[1] + sum(last[5].advances) * last[4] / last[3].upm
    assert first[1] == 0.0 and abs(end * scale - 300) < 0.1  # stretched over its whole box, all of its pieces


def test_a_chart_written_as_a_metafile_keeps_its_letters_and_their_steps():
    what = chart.Chart(kind="col", title=f"Net {HINDI}", series=[chart.Series("A", [CHINESE, ARABIC], [1.0, 2.0], "FF0000")])
    said = []
    old = emfwrite.Emf.text
    try:
        emfwrite.Emf.text = lambda self, x, y, chars, steps, *rest: said.append((chars, steps)) or old(self, x, y, chars, steps, *rest)
        emfwrite.chart(what, 300.0, 200.0, FontBook())
    finally:
        emfwrite.Emf.text = old
    said = dict(said)
    assert {f"Net {HINDI}", CHINESE, ARABIC} <= set(said)  # as typed: whoever draws it joins and orders it
    steps = said[f"Net {HINDI}"]
    face = FontBook().face("Nirmala UI", False, False)
    size = what.title_style.size
    hindi = sum(face.measure(HINDI)[1].advances) * size / face.upm
    assert abs(sum(steps[4:]) - hindi) < 0.01 and steps[5] == 0.0 and steps[4] > 0  # the vowel sign goes with its letter


def read_back(tmp_path, *texts, rtl=False) -> str:
    import pypdfium2 as pdfium
    props = ("<w:bidi/>", '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:rtl/>') if rtl else ()
    officeport.convert(write_docx(tmp_path / "a.docx", "".join(para(t, *props) for t in texts)), tmp_path / "a.pdf")
    return pdfium.PdfDocument(tmp_path / "a.pdf")[0].get_textpage().get_text_bounded().replace("\r", "")


def test_arabic_words_read_back_as_typed(tmp_path):
    text = "العملاء الأول لا إله سلام"  # lam-alef is one glyph; each of its letters is read, in their order
    assert text in read_back(tmp_path, text, rtl=True)


def test_a_non_joiner_is_drawn_as_nothing(tmp_path):
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", para("می\u200cخواهم", "<w:bidi/>", '<w:rFonts w:cs="Arial"/><w:rtl/>'))))
    (op,) = drawn(pages[0]["ops"])
    assert len(op[5]) == len(op[6]) == 7 and "\u200c" not in "".join(op[6])
    assert op[5][-2:] == tuple(op[3].char(ch)[0] for ch in "\ufbfd\ufee3")  # and the yeh before it ends its word


def test_thai_words_that_touch_and_the_space_after_a_mark_read_back_as_typed(tmp_path):
    thai = "พจนานุกรมช่วยในการแบ่งคำให้ถูกต้องตามความหมาย"
    lines = read_back(tmp_path, thai, "में क्षिप्र", "र्क ख").split("\n")
    assert lines[:3] == [thai, "में क्षिप्र", "र्क ख"]


def test_a_cells_numbers_keep_their_order_in_right_to_left_text():
    sheet = Sheet("s")
    sheet.set(0, 0, Cell("الساعة 10:30 السعر 12.5", "s"))
    pages, _notes = lay(book(sheet))
    text = "".join("".join(op[6]) for op in sorted(drawn(pages[0]["ops"]), key=lambda op: op[1]))
    assert "10:30" in text and "12.5" in text and text.index("12.5") < text.index("10:30")


def test_what_is_drawn_for_lam_alef_is_the_ligature(tmp_path):
    """Against the same form asked for by its own character."""
    import pypdfium2 as pdfium

    def drawn_as(text):
        officeport.convert(write_docx(tmp_path / "a.docx", para(text, "<w:bidi/>", '<w:rFonts w:cs="Arial"/><w:rtl/>')), tmp_path / f"{ord(text[-1])}.pdf")
        return pdfium.PdfDocument(tmp_path / f"{ord(text[-1])}.pdf")[0].render(scale=4).to_pil().convert("L")
    ours = drawn_as("لا")
    assert ours.getextrema()[0] < 100
    assert ours.tobytes() == drawn_as("\ufefb").tobytes() != drawn_as("\ufee1").tobytes()


def test_a_cells_brackets_are_turned_round_in_right_to_left_text():
    book_ = FontBook()
    face = book_.face("Arial", False, False)
    for text, want in (("سلام (abc) 5", "5 (abc) "), ("שלום [12] <", "> [12] "), ("(שלום)", "(")):
        shown = [(ch, g) for f, glyphs, chars, _u, _a in book_.line(text, face, rtl=True) for ch, g in zip(chars, glyphs, strict=True)]
        assert "".join(ch for ch, _g in shown).startswith(want)
        assert all(g == face.char(ch)[0] for ch, g in shown if ch in "()[]<>")
