"""Text whose letters change shape, order and place with their neighbours (Hindi, Bengali, Tamil, Thai, Khmer, Burmese):
drawn with the font's own rules by the system's shaping engine, said in the PDF as it was typed, and broken into lines
between words."""

import re

import pytest
import typeport

import officeport
from officeport import pdf as pdfs
from officeport.fonts import FontBook, Shaped
from officeport.pdf import _shaped

pdfium = pytest.importorskip("pypdfium2")
engine = typeport.Font(typeport.find_font("Arial" if typeport.find_font("Arial") else "DejaVu Sans").path).shape_script("a")
pytestmark = pytest.mark.skipif(engine is None, reason="no shaping engine on this system")

HINDI, THAI = "Nirmala UI", "Leelawadee UI"
SAID = {HINDI: ["नमस्ते दुनिया", "क्षत्रिय ज्ञान श्रृंखला कार्यालय", "আমার সোনার বাংলা", "தமிழ் கொடுப்போம்", "తెలుగు క్షేత్రం"],
        THAI: ["ที่มีวรรณยุกต์และน้ำ ก็", "ភាសាខ្មែរ ស្រី"]}


def needs(font):
    return pytest.mark.skipif(typeport.find_font(font) is None, reason=f"{font} isn't installed")


def rtf(text, font, more=""):
    escaped = "".join(f"\\u{ord(c)}?" if ord(c) > 127 else c for c in text)
    return ("{\\rtf1\\ansi{\\fonttbl{\\f0 " + font + ";}}\\paperw6000\\margl500\\margr500\\pard\\plain\\f0\\af0\\fs28\\afs28" + more + " "
            + escaped + "\\par}").encode()


def pdf(tmp_path, text, font, more=""):
    source = tmp_path / "in.rtf"
    source.write_bytes(rtf(text, font, more))
    officeport.convert(source, tmp_path / "out.pdf")
    return pdfium.PdfDocument(tmp_path / "out.pdf")


def said(document):
    return "".join(" ".join(page.get_textpage().get_text_range().split()) for page in document)


def ink(document, k=2):
    page = document[0].render(scale=k, grayscale=True).to_numpy()
    rows = [i for i, row in enumerate(page) if (row < 128).any()]
    columns = [i for i, row in enumerate(page.T) if (row < 128).any()]
    return page[rows[0]:rows[-1] + 1, columns[0]:columns[-1] + 1]


@pytest.mark.parametrize("font,text", [pytest.param(f, t, marks=needs(f)) for f, ts in SAID.items() for t in ts])
@pytest.mark.parametrize("more", ["", "\\expndtw40", "\\charscalex80", "\\b"])
def test_the_pdf_says_what_was_typed(tmp_path, font, text, more):
    assert said(pdf(tmp_path, text, font, more)).replace(" ", "") == text.replace(" ", "")


@needs(HINDI)
def test_a_vowel_sign_is_drawn_before_its_letter():
    face = FontBook().face(HINDI, False, False)
    units, glyphs, advances, _chars = face.measure("कि")
    assert isinstance(glyphs, Shaped) and len(glyphs) == 2 and glyphs[1] == face.char("क")[0]
    assert glyphs.starts == (True, False) and glyphs.text == "कि" and units == sum(advances)
    assert face.measure("abc")[1].__class__ is tuple  # the control: Latin is left as it was


@pytest.mark.parametrize("font", ["Arial", "Mangal", "Nobody Has This"])
@needs(HINDI)
def test_a_document_naming_no_font_for_the_script_still_shows_letters(tmp_path, font):
    """Not one box: each letter differs from the next, and the word looks as it does in the font Windows has for it."""
    want = ink(pdf(tmp_path, "नमस्ते", HINDI))
    got = ink(pdf(tmp_path, "नमस्ते", font))
    assert got.shape == want.shape and (abs(got.astype(int) - want) > 60).mean() < 0.02


@needs(HINDI)
def test_letter_spacing_goes_between_syllables(tmp_path):
    word = "क्षि" * 6  # each syllable of several glyphs
    plain, wide = (ink(pdf(tmp_path, word, HINDI, more)).shape[1] / 2 for more in ("", "\\expndtw100"))
    assert abs(wide - plain - 5 * 5) < 1.0  # five gaps of 5 points, whatever the number of glyphs


@needs(HINDI)
def test_letter_spacing_moves_the_next_word_by_syllables(tmp_path):
    text = "क्षि" * 6 + " क"
    plain, wide = (ink(pdf(tmp_path, text, HINDI, more)).shape[1] / 2 for more in ("", "\\expndtw100"))
    assert abs(wide - plain - 7 * 5) < 1.0  # six syllables and the space


@pytest.mark.parametrize("font,word", [pytest.param(HINDI, "शक्ति", marks=needs(HINDI)), pytest.param(HINDI, "క్షేత్రం", marks=needs(HINDI)),
                                       pytest.param(HINDI, "ಕ್ಷೇತ್ರ", marks=needs(HINDI)),
                                       pytest.param(THAI, "ที่ผู้น้ำ", marks=needs(THAI)), pytest.param(THAI, "ខ្មែរស្រី", marks=needs(THAI))])
@pytest.mark.parametrize("spacing", [0.0, 3.0])
def test_every_glyph_is_written_where_the_shaping_engine_puts_it(font, word, spacing):
    """The page's text operators followed as a reader follows them."""
    face = FontBook().face(font, False, False)
    glyphs = face.measure(word)[1]
    unit, size = 20.0 / face.upm, 20.0
    widths = dict(zip(glyphs, glyphs.widths, strict=True))  # as the page's font says them (/W), in whole thousandths
    got, x, y = [], 0.0, 0.0
    for line in _shaped(100.0, 50.0, size, glyphs, spacing, 1.0, 0.0, face):
        if line.endswith(" Tm"):
            x, y = map(float, line.split()[4:6])
        for hexed, moved in re.findall(r"<([0-9A-F]{4})>|(-?[\d.]+)(?= )", line) if line.endswith("TJ") else ():
            if moved:
                x -= float(moved) * size / 1000
            else:
                got.append((int(hexed, 16), x, y))
                x += round(widths.get(int(hexed, 16), face.char(" ")[1]) * 1000 / face.upm) * size / 1000 + spacing
    got = [g for g in got if g[0] != face.char(" ")[0]]
    want, at = [], 100.0
    for i, g in enumerate(glyphs):
        want.append((g, at + glyphs.shifts[i][0] * unit, 50.0 + glyphs.shifts[i][1] * unit))
        at += glyphs.advances[i] * unit + (spacing if i + 1 == len(glyphs) or glyphs.starts[i + 1] else 0.0)
    assert [g[0] for g in got] == [g[0] for g in want]
    assert all(abs(a[1] - b[1]) < 0.02 and abs(a[2] - b[2]) < 0.05 for a, b in zip(got, want, strict=True)), (got, want)


@needs(HINDI)
def test_the_font_named_for_complex_scripts_is_the_one_used(tmp_path):
    source = rtf("क", "Arial").replace(b"{\\f0 Arial;}", b"{\\f0 Arial;}{\\f1 Nowhere Script;}").replace(b"\\af0", b"\\af1")
    (tmp_path / "in.rtf").write_bytes(source)
    assert "Nowhere Script" in officeport.convert(tmp_path / "in.rtf")["fonts_missing"]


@needs(THAI)
def test_thai_lines_end_between_words(tmp_path):
    words = ["ภาษา", "ไทย", "เป็น", "ภาษา", "ที่", "สวยงาม", "และ", "มี", "ประวัติศาสตร์", "ยาวนาน"]
    text = "".join(words) * 3
    ends = {sum(map(len, (words * 3)[:i])) for i in range(1, 31)}
    if not any(typeport.line_breaks(text, words=True)[:20]):
        pytest.skip("no dictionary on this system")
    lines = [line for line in pdf(tmp_path, text, THAI)[0].get_textpage().get_text_range().split("\r\n") if line.strip()]
    at = 0
    assert len(lines) > 2 and "".join(lines) == text
    for line in lines:
        at += len(line)
        assert at in ends, line


@needs(HINDI)
def test_a_word_too_long_for_its_line_is_never_cut_inside_a_syllable(tmp_path, monkeypatch):
    pieces = []
    drawn = pdfs._shaped
    monkeypatch.setattr(pdfs, "_shaped", lambda x, y, size, glyphs, *rest: pieces.append(glyphs) or drawn(x, y, size, glyphs, *rest))
    syllables = ["क्षि", "त्रि", "ज्ञा", "र्कि"] * 12
    lines = pdf(tmp_path, "".join(syllables), HINDI)[0].get_textpage().get_text_range().split()
    assert len(lines) > 2 and "".join(lines) == "".join(syllables)
    assert all(re.fullmatch("(क्षि|त्रि|ज्ञा|र्कि)+", line) for line in lines), lines
    assert len(pieces) == len(lines) and all(p.starts[0] for p in pieces)
    whole = FontBook().face(HINDI, False, False).measure("".join(syllables))[1]
    for k in range(1, len(whole)):
        cut = whole.cut(k)
        assert cut >= 1 and (cut == len(whole) or whole.starts[cut])
        assert cut <= k or not any(whole.starts[1:k + 1])


@needs(HINDI)
def test_hindi_in_a_right_to_left_line_stays_whole(tmp_path):
    text = "نص नमस्ते نص"
    got = said(pdf(tmp_path, text, HINDI, "\\rtlpar\\rtlch"))
    assert "नमस्ते" in got


@needs(HINDI)
@pytest.mark.parametrize("scheme,first", [("hindiAlphaPeriod", "अ."), ("hindiAlpha1Period", "क."), ("thaiNumParenR", "๑)")])
def test_numbers_of_slides_in_these_scripts(scheme, first):
    from officeport.numbering import slide_label
    label = slide_label(scheme, 1)
    face = FontBook().fallback(label[0], False, False)
    assert label == first and face is not None and face.has(label[0])
