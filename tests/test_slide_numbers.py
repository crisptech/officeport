"""Automatic numbers of slides: every scheme's look, read from .ppt too, and written to .odp and back."""

import re
import struct
import zipfile

import pytest
from deckmake import deck as pptx_deck
from deckmake import para
from deckmake import sp as shape
from pptmake import PptMake, box, cf, pf, rec, sp, text_box
from pypdfium2 import PdfDocument

import officeport
from officeport.numbering import slide_label


@pytest.mark.parametrize(("scheme", "said"), [
    ("arabicPeriod", {1: "1.", 12: "12."}), ("arabicPlain", {3: "3"}), ("arabicParenBoth", {3: "(3)"}),
    ("alphaLcPeriod", {1: "a.", 26: "z.", 27: "aa.", 28: "ab."}), ("alphaUcParenR", {28: "AB)"}),
    ("romanLcParenBoth", {4: "(iv)"}), ("romanUcPeriod", {9: "IX."}),
    ("circleNumDbPlain", {1: "①", 10: "⑩", 11: "11"}), ("circleNumWdWhitePlain", {2: "②"}),
    ("circleNumWdBlackPlain", {1: "❶", 10: "❿", 11: "11"}),
    ("arabicDbPeriod", {12: "１２．"}), ("arabicDbPlain", {1: "１"}),
    ("ea1ChsPeriod", {1: "一.", 12: "十二."}), ("ea1ChsPlain", {20: "二十"}), ("ea1ChtPlain", {21: "二十一"}),
    ("ea1JpnChsDbPeriod", {3: "三．"}), ("ea1JpnKorPlain", {10: "十"}), ("ea1JpnKorPeriod", {11: "十一."}),
    ("arabic1Minus", {2: "ب-"}), ("arabic2Minus", {3: "ج-"}), ("hebrew2Minus", {1: "א-"}),
    ("thaiAlphaPeriod", {1: "ก."}), ("thaiNumParenR", {12: "๑๒)"}), ("hindiNumPeriod", {12: "१२."}),
    ("hindiAlphaPeriod", {1: "अ."}), ("hindiAlpha1Period", {1: "क."})])
def test_each_scheme_writes_its_numbers(scheme, said):
    assert {n: slide_label(scheme, n) for n in said} == said


def style9(*numbers) -> bytes:
    """A StyleTextProp9Atom: (scheme, first number) or None for each run; extra parts that have to be stepped over."""
    out = b""
    for k, number in enumerate(numbers):
        blip = 0x800000 if k % 2 else 0
        out += struct.pack("<I", blip | (0x3000000 if number else 0)) + (b"\xff\xff" if blip else b"")
        out += struct.pack("<HHH", 1, *number) if number else b""
        out += struct.pack("<II", 0x100000, 8) if k % 3 == 1 else bytes(4)
        out += struct.pack("<IHH", 0x3, 0, 0x409) if k % 3 == 2 else struct.pack("<II3I", 0x200, 2, 7, 8, 9)[:16] if k % 3 == 0 else bytes(4)
    return rec(0x0FAC, out)


def tagged(*records: bytes) -> bytes:
    return box(0x1388, box(0x138A, rec(0x0FBA, "___PPT9".encode("utf-16-le")), rec(0x138B, b"".join(records))))


BULLET = pf(0x1 | 0x80 | 0x100 | 0x400, struct.pack("<HHhh", 1, 0x2022, 288, 0))


def deck(texts: list, numbers: list, **more) -> PptMake:
    """A text box whose paragraphs are character runs of their own, numbered as `numbers` says."""
    d = PptMake()
    text = "\r".join(texts)
    runs = [(len(t) + 1, cf(0x3C00, struct.pack("<H", (k % 16) << 10))) for k, t in enumerate(texts)]
    made = text_box(text, pfs=[(len(text) + 1, 0, BULLET)], cfs=runs)
    d.slide([sp(202, (300, 300, 5000, 4000), text=made, click=tagged(style9(*numbers)), **more)])
    return d


def shown(path, tmp_path) -> list:
    officeport.convert(path, tmp_path / "out.pdf")
    text = PdfDocument(tmp_path / "out.pdf")[0].get_textpage().get_text_range()
    return [line.split() for line in text.splitlines() if line.strip()]


def test_a_ppt_files_numbered_list_counts(tmp_path):
    deck(["one", "two", "three", "four"], [(3, 4), (3, 4), None, (0, 2)]).write(tmp_path / "a.ppt")
    assert shown(tmp_path / "a.ppt", tmp_path) == [["4.", "one"], ["5.", "two"], ["•", "three"], ["b.", "four"]]


def test_a_number_that_is_turned_off_is_a_dot(tmp_path):
    d = PptMake()
    off = struct.pack("<IHHH", 0x3000000, 0, 3, 1) + bytes(8)
    d.slide([sp(202, (300, 300, 5000, 4000), text=text_box("one", pfs=[(4, 0, BULLET)], cfs=[(4, cf(0))]),
                click=tagged(rec(0x0FAC, off)))])
    d.write(tmp_path / "a.ppt")
    assert shown(tmp_path / "a.ppt", tmp_path) == [["•", "one"]]


def test_a_ppt_text_with_more_than_sixteen_runs_keeps_its_numbers(tmp_path):
    names = [f"t{k}" for k in range(20)]
    deck(names, [(2, 1) if k != 17 else None for k in range(20)]).write(tmp_path / "a.ppt")
    labels = [line[0] for line in shown(tmp_path / "a.ppt", tmp_path)]
    assert labels[:17] == [f"{k})" for k in range(1, 18)] and labels[17] == "•"


def test_a_ppt_files_numbered_list_is_written_as_one(tmp_path):
    deck(["one", "two"], [(0x12, 3), (0x12, 3)]).write(tmp_path / "a.ppt")
    officeport.write_slides(tmp_path / "a.ppt", tmp_path / "a.pptx")
    with zipfile.ZipFile(tmp_path / "a.pptx") as z:
        slide = z.read("ppt/slides/slide1.xml").decode()
    assert re.findall(r'<a:buAutoNum type="(\w+)" startAt="(\d)"', slide) == [("circleNumDbPlain", "3")] * 2


def test_a_damaged_numbering_record_is_left_out(tmp_path):
    d = PptMake()
    made = text_box("one", pfs=[(4, 0, BULLET)], cfs=[(4, cf(0))])
    d.slide([sp(202, (300, 300, 5000, 4000), text=made, click=tagged(rec(0x0FAC, b"\xff" * 13)))])
    d.write(tmp_path / "a.ppt")
    assert shown(tmp_path / "a.ppt", tmp_path)[0][1] == "one"


def test_numbers_of_a_ppt_files_outline_texts_go_to_the_right_text(tmp_path):
    """Texts of the same type on a slide are told apart by their order."""
    d = PptMake()
    ref = [rec(0x0F9E, struct.pack("<i", k)) for k in range(3)]
    d.slide([sp(202, (300, 300 + 1200 * k, 5000, 1400 + 1200 * k), text=ref[k]) for k in range(3)])
    d.outline[0] = b"".join(text_box(t, ttype=kind, pfs=[(4, 0, BULLET)], cfs=[(4, cf(0))])
                            for t, kind in (("one", 4), ("two", 1), ("tri", 4)))
    head = [rec(0x0FAF, struct.pack("<iI", 256, kind)) for kind in (4, 1, 4)]
    d.tags = tagged(box(0x0FAE, head[0], style9(None), head[1], style9((3, 7)), head[2], style9((1, 2))))
    d.write(tmp_path / "a.ppt")
    assert shown(tmp_path / "a.ppt", tmp_path) == [["•", "one"], ["7.", "two"], ["B.", "tri"]]


@pytest.mark.parametrize(("scheme", "fmt", "affixes", "back"), [
    ("circleNumDbPlain", "①, ②, ③, ...", ("", ""), "circleNumDbPlain"),
    ("circleNumWdBlackPlain", "①, ②, ③, ...", ("", ""), "circleNumDbPlain"),
    ("ea1ChsPeriod", "一, 二, 三, ...", ("", "."), "ea1ChsPeriod"), ("ea1JpnKorPlain", "一, 二, 三, ...", ("", ""), "ea1ChsPlain"),
    ("hebrew2Minus", "א, ב, ג, ...", ("", "-"), "hebrew2Minus"), ("thaiAlphaParenBoth", "ก, ข, ค, ...", ("(", ")"), "thaiAlphaParenBoth"),
    ("hindiNumPeriod", "1", ("", "."), "arabicPeriod"), ("romanLcParenR", "i", ("", ")"), "romanLcParenR")])
def test_schemes_have_their_name_in_an_odp_file(tmp_path, scheme, fmt, affixes, back):
    ppr = f'<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="{scheme}" startAt="3"/></a:pPr>'
    pptx_deck(tmp_path / "a.pptx", [shape("Text", 50, 50, 300, 100, para("one", ppr=ppr))])
    officeport.write_slides(tmp_path / "a.pptx", tmp_path / "a.odp")
    with zipfile.ZipFile(tmp_path / "a.odp") as z:
        said = [level for level in re.findall("<text:list-level-style-number[^>]*>", z.read("content.xml").decode()) if 'start-value="3"' in level]
    assert said and all(f'num-format="{fmt}"' in level for level in said)
    for name, text in zip(("prefix", "suffix"), affixes):
        assert (f'num-{name}="{text}"' in said[0]) if text else (f"num-{name}" not in said[0])
    officeport.write_slides(tmp_path / "a.odp", tmp_path / "b.pptx")
    with zipfile.ZipFile(tmp_path / "b.pptx") as z:
        assert f'<a:buAutoNum type="{back}" startAt="3"' in z.read("ppt/slides/slide1.xml").decode()
