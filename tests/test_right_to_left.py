"""The order of a right-to-left line's pieces, as Word puts them (measured in its PDFs of Arabic documents)."""

from __future__ import annotations

import pytest
from fixtures import para, write_docx

from officeport import docx, fonts, layout

ALEF, BA, TA = "\u0627", "\u0628", "\u062a"


def shown(text: str, marks: str | None, rtl: bool = True) -> str:
    """The text as it stands on the page from left to right. `marks`: "r" under each character whose run is marked."""
    levels = layout.bidi_levels(list(text), None if marks is None else [m == "r" for m in marks], rtl)
    return "".join(text[k] for k in layout.display_order(levels))


@pytest.mark.parametrize(("text", "marks", "want"), [
    ("AB 12", "rrrrr", "12 AB"),  # a number stands left of what comes before it, and reads its own way
    ("12.5 AB", "rrrrrrr", "BA 12.5".replace("BA", "AB")),
    (f"{ALEF}{BA} 1,234.5", "rrrrrrrrrr", f"1,234.5 {BA}{ALEF}"),  # marks inside a number belong to it
    (f"{ALEF}12/5{BA}", "rrrrrr", f"{BA}5/12{ALEF}"),  # a slash parts two numbers, the first one stays right
    (f"{ALEF}12-5{BA}", "rrrrrr", f"{BA}5-12{ALEF}"),
    (f"{ALEF} ab cd {BA}", "rr.....rr", f"{BA} ab cd {ALEF}"),  # the space between two words of an unmarked run is theirs
    (f"{ALEF} ab cd {BA}", "rrrrrrrrr", f"{BA} cd ab {ALEF}"),  # in a marked run the words go from right to left
    (f"{ALEF}(1)", "rrrr", f")1({ALEF}"),
], ids=["number", "point", "thousands", "slash", "hyphen", "words", "marked words", "brackets"])
def test_everything_but_letters_and_digits_follows_its_run(text, marks, want):
    assert shown(text, marks) == want


def test_without_marks_the_text_around_decides(tmp_path):
    """OpenDocument has no mark on its runs: what stands between two Latin words goes with them."""
    assert shown(f"{ALEF} ab cd {BA}", None) == f"{BA} ab cd {ALEF}"
    assert shown(f"{ALEF} 12/5 {BA}", None) == f"{BA} 12/5 {ALEF}"
    assert shown(f"ab {ALEF} {BA} cd", None, rtl=False) == f"ab {BA} {ALEF} cd"


def test_the_layout_puts_the_pieces_in_that_order(tmp_path):
    body = para(f"{ALEF}{BA} 12/5", "<w:bidi/>", "<w:rtl/>")
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body)))
    ops = sorted((op[1], "".join(op[6])) for op in pages[0]["ops"] if op[0] == "T")
    text = "".join(t for _x, t in ops)
    assert text.index("5") < text.index("/") < text.index("12") < min(text.index(ALEF), text.index(BA))


@pytest.mark.parametrize("kind", ["lowKashida", "mediumKashida", "highKashida", "both"])
def test_text_justified_by_drawing_out_letters_fills_its_lines(tmp_path, kind):
    text = " ".join([ALEF + BA + TA] * 200)
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", para(text, f'<w:bidi/><w:jc w:val="{kind}"/>', "<w:rtl/>"))))
    rows: dict = {}
    for op in pages[0]["ops"]:
        if op[0] == "T" and "".join(op[6]).strip():
            rows.setdefault(round(op[2], 1), []).append(op[1])
    starts = [min(xs) for _y, xs in sorted(rows.items())]
    assert len(starts) > 2
    assert starts[:-1] == pytest.approx([72.0] * (len(starts) - 1), abs=0.01)
    assert starts[-1] > 80


@pytest.mark.parametrize(("family", "want"), [("roman", "Times New Roman"), ("swiss", "Arial")])
def test_a_missing_arabic_font_with_serifs_becomes_one_with_serifs(family, want):
    if fonts.typeport.find_font(want) is None:
        pytest.skip(f"{want} is not installed")
    book = fonts.FontBook({"No Such Arabic": {"family": family}})
    book.face("No Such Arabic", False, False, "cs")
    assert book.missing["No Such Arabic"] == want
