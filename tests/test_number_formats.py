"""Page numbers, notes and lists in other number formats than 1, 2, 3 (ECMA-376 17.18.59)."""

from __future__ import annotations

import re
import struct
import zipfile

import pytest
from docmake import DocMake, sprm
from fixtures import NS, SECTION, write_docx
from pypdfium2 import PdfDocument
from test_m16c2 import write_rtf

import officeport
from officeport import counting
from officeport.numbering import Level, counted_as, field_format, format_number

FOOTER = ('<w:ftr {ns}><w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
          '<w:r><w:instrText> PAGE {switch} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>'
          '<w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')
RELS = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(f'<Relationship Id="{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{t}" Target="{f}"/>'
                  for i, t, f in (("rs", "styles", "styles.xml"), ("rn", "numbering", "numbering.xml"),
                                  ("re", "settings", "settings.xml"), ("rf", "footer", "footer1.xml"),
                                  ("rt", "footnotes", "footnotes.xml"))) + "</Relationships>")
FOOT = ('<w:footerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'w:type="default" r:id="rf"/>')
BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


def section(inner: str = "") -> str:
    """A section that has the footer, with `inner` after its margins."""
    head, tail = SECTION.split(">", 1)
    return f"{head}>{FOOT}{tail.replace('</w:sectPr>', inner + '</w:sectPr>')}"


def noted(n: int) -> str:
    return (f'<w:p><w:r><w:t>text{n}</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
            f'<w:footnoteReference w:id="{n}"/></w:r></w:p>')


def book(tmp_path, body: str, last: str, switch: str = "", notes: int = 0, name: str = "in.docx"):
    made = "".join(f'<w:footnote w:id="{n}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> note{n}</w:t></w:r>'
                   f"</w:p></w:footnote>" for n in range(1, notes + 1))
    return write_docx(tmp_path / name, body, last, {
        "word/_rels/document.xml.rels": RELS, "word/footer1.xml": FOOTER.format(ns=NS, switch=switch),
        "word/footnotes.xml": f"<w:footnotes {NS}>{made}</w:footnotes>"})


def pages(path, tmp_path) -> list:
    officeport.convert(path, tmp_path / "out.pdf")
    return [p.get_textpage().get_text_range() for p in PdfDocument(tmp_path / "out.pdf")]


def footers(path, tmp_path) -> list:
    return [re.search(r"Page (.*)", text)[1].strip() for text in pages(path, tmp_path)]


def front_matter(tmp_path, switch: str = ""):
    first = f'<w:p><w:pPr>{section(chr(60) + "w:pgNumType w:fmt=" + chr(34) + "lowerRoman" + chr(34) + "/>")}</w:pPr></w:p>'
    return book(tmp_path, f"<w:p/>{BREAK}<w:p/>{first}<w:p/>{BREAK}<w:p/>", section('<w:pgNumType w:start="1"/>'), switch)


def test_the_front_matter_counts_in_roman_and_the_chapters_begin_at_1(tmp_path):
    assert footers(front_matter(tmp_path), tmp_path) == ["i", "ii", "1", "2"]


def test_a_fields_own_format_goes_before_its_sections(tmp_path):
    assert footers(front_matter(tmp_path, r"\* ALPHABETIC \* MERGEFORMAT"), tmp_path) == ["A", "B", "A", "B"]
    assert [field_format(f"PAGE {s}") for s in ("", r"\* MERGEFORMAT", r"\* roman", r"\* Roman", r"\*ROMAN", r"\* Arabic")] \
        == [None, None, "lowerRoman", "upperRoman", "upperRoman", "decimal"]


def test_notes_have_their_format_and_first_number(tmp_path):
    source = book(tmp_path, noted(1) + noted(2), section(
        '<w:footnotePr><w:numFmt w:val="decimalEnclosedCircle"/><w:numStart w:val="3"/></w:footnotePr>'), notes=2)
    text = pages(source, tmp_path)[0]
    assert re.findall(r"text\d(.)", text) == ["③", "④"] and re.findall(r"(\S+) note", text) == ["③", "④"]


@pytest.mark.parametrize(("restart", "want"), [("continuous", "12345"), ("eachSect", "12312"), ("eachPage", "12112")])
def test_notes_begin_again_where_the_section_says(tmp_path, restart, want):
    rule = f'<w:footnotePr><w:numRestart w:val="{restart}"/></w:footnotePr>'
    body = noted(1) + noted(2) + BREAK + noted(3) + f"<w:p><w:pPr>{section(rule)}</w:pPr></w:p>" + noted(4) + noted(5)
    text = "\n".join(pages(book(tmp_path, body, section(rule), notes=5), tmp_path))
    assert "".join(re.findall(r"text\d(\d)", text)) == want
    assert "".join(re.findall(r"(\d) note", text)) == want


# --- the other formats, read back after being written -------------------------------------------------

def preface(tmp_path):
    """A preface with Roman page numbers and lettered notes that begin at b on each page, then a part from page D."""
    rule = ('<w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numStart w:val="2"/><w:numRestart w:val="eachPage"/></w:footnotePr>')
    first = section('<w:pgNumType w:fmt="lowerRoman"/>').replace(FOOT, FOOT + rule)
    last = section('<w:pgNumType w:fmt="upperLetter" w:start="4"/>').replace(FOOT, FOOT + rule)
    body = noted(1) + noted(2) + BREAK + noted(3) + f"<w:p><w:pPr>{first}</w:pPr></w:p>" + noted(4)
    return book(tmp_path, body, last, notes=4)


@pytest.mark.parametrize("kind", ["docx", "rtf", "odt"])
def test_written_files_keep_page_and_note_formats(tmp_path, kind):
    source = preface(tmp_path)
    if kind == "docx":  # through another format: a .docx is written from what was read
        officeport.write_document(source, tmp_path / "way.rtf")
        source = tmp_path / "way.rtf"
    officeport.write_document(source, tmp_path / f"o.{kind}")
    text = pages(tmp_path / f"o.{kind}", tmp_path)
    assert [re.search(r"Page (\S+)", t)[1] for t in text] == ["i", "ii", "D"]
    joined = "\n".join(text)
    assert "".join(re.findall(r"text\d(\w)", joined)) == "bcbb" and "".join(re.findall(r"(\w)\s+note", joined)) == "bcbb"


@pytest.mark.parametrize("kind", ["docx", "rtf", "odt"])
def test_written_files_keep_a_fields_own_format(tmp_path, kind):
    source = front_matter(tmp_path, r"\* ALPHABETIC")
    if kind == "docx":
        officeport.write_document(source, tmp_path / "way.rtf")
        source = tmp_path / "way.rtf"
    officeport.write_document(source, tmp_path / f"o.{kind}")
    assert footers(tmp_path / f"o.{kind}", tmp_path) == ["A", "B", "A", "B"]


# --- counting in other scripts ------------------------------------------------------------------------

@pytest.mark.parametrize(("fmt", "want"), [
    ("chineseCountingThousand", {1: "一", 10: "十", 11: "十一", 20: "二十", 101: "一百零一", 110: "一百一十", 1001: "一千零一", 10001: "一万零一"}),
    ("chineseCounting", {10: "十", 99: "九十九", 100: "一○○"}),
    ("japaneseCounting", {10: "十", 100: "百", 101: "百一", 1000: "千", 10000: "一万"}),
    ("ideographLegalTraditional", {3: "參", 10: "壹拾", 101: "壹佰零壹"}),
    (counting.CODES[42], {2: "이"}), (counting.CODES[43], {2: "둘"}),
    ("koreanCounting", {10: "십", 21: "이십일", 100: "백", 10000: "만"}), ("koreanLegal", {1: "하나", 21: "스물하나", 100: "100"}),
    ("ideographDigital", {10: "一〇"}), ("decimalFullWidth", {12: "１２"}), ("thaiNumbers", {10: "๑๐"}),
    ("decimalEnclosedCircle", {1: "①", 20: "⑳", 21: "21"}), ("ideographTraditional", {1: "甲", 10: "癸", 11: "11"}),
    ("ideographZodiacTraditional", {1: "甲子", 13: "丙子", 60: "癸亥"}), ("aiueoFullWidth", {1: "ア", 46: "ン", 47: "ア"}),
    ("ganada", {14: "하", 15: "가"}), ("hebrew1", {15: "טו", 16: "טז", 17: "יז", 115: "קטו", 1000: "1000"}),
    ("hebrew2", {22: "ת", 23: "תא"}), ("arabicAbjad", {1: "أ", 3: "ج", 28: "غ", 29: "أأ"}), ("russianLower", {1: "а", 29: "я", 30: "аа"}),
    ("hindiConsonants", {16: "औ", 17: "अं"}), ("thaiCounting", {11: "สิบเอ็ด", 21: "ยี่สิบเอ็ด", 100: "หนึ่งร้อย"}),
    ("chicago", {1: "*", 4: "§", 5: "**"}), ("numberInDash", {4: "- 4 -"}), ("hex", {31: "1F"}), ("unheardOf", {7: "7"})])
def test_counting(fmt, want):
    assert {n: format_number(n, fmt) for n in want} == want


@pytest.mark.parametrize(("fmt", "want"), [  # the examples ECMA-376 17.18.59 gives
    ("bahtText", ["หนึ่งบาทถ้วน", "สองบาทถ้วน", "สามบาทถ้วน"]),
    ("dollarText", ["one and 00/100", "two and 00/100", "three and 00/100"]),
    ("hindiCounting", ["एक", "दो", "तीन", "चार", "पाँच", "छः", "सात", "आठ", "नौ", "दस"]),
    ("thaiCounting", ["หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า", "สิบ"]),
    ("vietnameseCounting", ["một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín", "mười"])])
def test_the_standards_examples(fmt, want):
    assert [format_number(n, fmt) for n in range(1, len(want) + 1)] == want


@pytest.mark.parametrize(("fmt", "want"), [
    ("hindiCounting", {0: "0", 11: "ग्यारह", 19: "उन्नीस", 20: "बीस", 21: "इक्कीस", 29: "उनतीस", 30: "तीस", 39: "उनतालीस",
                       40: "चालीस", 49: "उनचास", 50: "पचास", 59: "उनसठ", 60: "साठ", 69: "उनहत्तर", 70: "सत्तर",
                       79: "उनासी", 80: "अस्सी", 89: "नवासी", 90: "नब्बे", 99: "निन्यानवे", 100: "एक सौ", 101: "101"}),
    ("vietnameseCounting", {
        0: "không", 11: "mười một", 14: "mười bốn", 15: "mười lăm", 20: "hai mươi", 21: "hai mươi mốt",
        25: "hai mươi lăm", 31: "ba mươi mốt", 100: "một trăm", 101: "một trăm linh một", 105: "một trăm linh năm",
        111: "một trăm mười một", 1000: "một nghìn", 1005: "một nghìn không trăm linh năm",
        1050: "một nghìn không trăm năm mươi", 21000: "hai mươi mốt nghìn", 100005: "một trăm nghìn không trăm linh năm",
        999999: "chín trăm chín mươi chín nghìn chín trăm chín mươi chín", 1000000: "1000000"}),
    ("bahtText", {0: "ศูนย์บาทถ้วน", 11: "สิบเอ็ดบาทถ้วน", 20: "ยี่สิบบาทถ้วน", 101: "หนึ่งร้อยเอ็ดบาทถ้วน",
                  1000000: "1000000"}),
    ("dollarText", {0: "zero and 00/100", 21: "twenty-one and 00/100", 100: "one hundred and 00/100",
                    1000000: "1000000"})])
def test_number_words(fmt, want):
    assert {n: format_number(n, fmt) for n in want} == want


def test_hindi_has_a_word_of_its_own_for_every_number_up_to_a_hundred():
    words = [format_number(n, "hindiCounting") for n in range(1, 101)]
    assert len(set(words)) == 100 and not any(w.isdigit() for w in words)


def word_list(tmp_path, fmt: str):
    levels = (f'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="%1)"/>'
              '<w:lvlJc w:val="left"/></w:lvl>')
    item = '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    return write_docx(tmp_path / "in.docx", item * 3, extra={"word/numbering.xml": (
        f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0">{levels}</w:abstractNum><w:num w:numId="1">'
        '<w:abstractNumId w:val="0"/></w:num></w:numbering>')})


@pytest.mark.parametrize("kind", ["docx", "rtf", "odt"])
@pytest.mark.parametrize("fmt", ["bahtText", "dollarText", "hindiCounting", "vietnameseCounting"])
def test_a_list_in_words_keeps_its_labels_in_a_written_file(tmp_path, fmt, kind):
    source = word_list(tmp_path, fmt)
    want = [f"{format_number(n, fmt)})" for n in (1, 2, 3)]
    doc = officeport.read_document(source)
    assert [b.label.text for b in doc.blocks if b.label] == want
    assert not any("numbering format" in k for k in doc.unsupported)
    officeport.write_document(source, tmp_path / f"o.{kind}")
    assert [b.label.text for b in officeport.read_document(tmp_path / f"o.{kind}").blocks if b.label] == want


@pytest.mark.parametrize(("fmt", "code"), [("hindiCounting", 52), ("vietnameseCounting", 56)])
def test_an_rtf_list_counts_in_these_words(tmp_path, fmt, code):
    officeport.write_document(word_list(tmp_path, fmt), tmp_path / "o.rtf")
    assert f"\\levelnfc{code}\\" in (tmp_path / "o.rtf").read_text("latin-1")
    counted = [b.counted for b in officeport.read_document(tmp_path / "o.rtf").blocks if b.label]
    assert len(counted) == 3 and all(c and c.levels[0].fmt == fmt for c in counted)


def test_an_rtf_has_no_list_for_words_it_has_no_number_for(tmp_path):
    officeport.write_document(word_list(tmp_path, "bahtText"), tmp_path / "o.rtf")
    # a level that holds a counter would count 1, 2, 3 from there on: the labels stay fixed text instead
    assert "\\levelnumbers\\'" not in (tmp_path / "o.rtf").read_text("latin-1")
    officeport.write_document(word_list(tmp_path, "vietnameseCounting"), tmp_path / "v.rtf")
    assert "\\levelnumbers\\'" in (tmp_path / "v.rtf").read_text("latin-1")


def test_the_codes_of_the_old_formats_name_formats_we_can_count():
    known = {*counting.FORMATS, "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter", "ordinal", "cardinalText",
             "ordinalText", "decimalZero", "bullet", "none"}
    assert {fmt for fmt in counting.CODES.values() if fmt not in known} == set()
    assert [counting.CODES[k] for k in (0, 4, 12, 18, 22, 24, 31, 38, 39, 44, 48, 59)] == [
        "decimal", "lowerLetter", "aiueo", "decimalEnclosedCircle", "decimalZero", "ganada", "ideographZodiac",
        "chineseLegalSimplified", "chineseCountingThousand", "koreanDigital2", "arabicAbjad", "russianUpper"]


@pytest.mark.parametrize("kind", ["docx", "rtf", "odt"])
def test_a_chinese_list_counts_again_in_a_written_file(tmp_path, kind):
    levels = ('<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="chineseCountingThousand"/><w:lvlText w:val="第%1章"/>'
              '<w:lvlJc w:val="left"/></w:lvl>')
    item = '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    source = write_docx(tmp_path / "in.docx", item * 11, extra={"word/numbering.xml": (
        f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0">{levels}</w:abstractNum><w:num w:numId="1">'
        '<w:abstractNumId w:val="0"/></w:num></w:numbering>')})
    if kind == "docx":
        officeport.write_document(source, tmp_path / "way.rtf")
        source = tmp_path / "way.rtf"
    officeport.write_document(source, tmp_path / f"o.{kind}")
    doc = officeport.read_document(tmp_path / f"o.{kind}")
    assert [b.label.text for b in doc.blocks if b.label][::5] == ["第一章", "第六章", "第十一章"]
    counted = [b.counted for b in doc.blocks if b.label]  # a list, not fixed text
    assert all(c and c.levels[0].fmt == "chineseCountingThousand" for c in counted)
    assert not any("numbering format" in k for k in doc.unsupported)


def test_a_file_that_makes_no_sense_of_its_numbers_still_opens(tmp_path):
    rule = '<w:footnotePr><w:numFmt/><w:numStart w:val="-4"/><w:numRestart w:val="never"/></w:footnotePr>'
    source = book(tmp_path, noted(1), section('<w:pgNumType w:fmt="nonsense"/>').replace(FOOT, FOOT + rule), notes=1)
    assert footers(source, tmp_path) == ["1"]
    assert zipfile.is_zipfile(source)


# --- .doc and .rtf files, and the number formats' other names ------------------------------------------

@pytest.mark.parametrize(("own", "want"), [
    (b"", ["II", "III"]),  # as the document says
    (sprm(0x5040, struct.pack("<H", 4)) + sprm(0x503F, struct.pack("<H", 3)), ["c", "d"]),  # as its section does
    (sprm(0x5040, struct.pack("<H", 18)), ["②", "③"])])
def test_doc_notes_are_numbered_as_the_file_says(tmp_path, own, want):
    d = DocMake()
    d.para("a\x02 b\x02", runs=[(1, b""), (1, sprm(0x0855, b"\1")), (2, b""), (1, sprm(0x0855, b"\1"))])
    d.para("\x02 one", story=d.notes, runs=[(1, sprm(0x0855, b"\1"))])
    d.para("\x02 two", story=d.notes, runs=[(1, sprm(0x0855, b"\1"))])
    d.tables[2] = struct.pack("<3I2h", 1, 4, 6, 1, 1)
    d.tables[3] = struct.pack("<4I", 0, 6, 12, 13)
    dop = bytearray(500)
    struct.pack_into("<H", dop, 2, 2 << 2)
    struct.pack_into("<HH", dop, 492, 1, 2)
    d.tables[31] = bytes(dop)
    d.sepx = own + sprm(0x300E, b"\2") + sprm(0x501C, struct.pack("<H", 7))
    doc = officeport.read_document(d.write(tmp_path / "a.doc"))
    assert [i.text for i in doc.blocks[0].items if i.kind == "fn"] == want
    assert [doc.footnotes[i.data][0].items[0].text for i in doc.blocks[0].items if i.kind == "fn"] == want
    assert (doc.final_section.page_format, doc.final_section.page_start) == ("lowerRoman", 7)


def test_rtf_sections_go_before_the_document_in_numbering_notes(tmp_path):
    note = r"{\super\chftn}{\footnote\pard\plain{\super\chftn} n}"
    path = write_rtf(tmp_path / "a.rtf", r"\ftnnauc\ftnstart3\aftnnar\aftnstart5\sectd\pgnucrm\pard\plain a" + note + note
                     + r"\par\sect\sectd\sftnnalc\sftnrestart\sftnstart1\pard\plain b" + note
                     + r"\par\sect\sectd\pard\plain c" + note + r"\par")
    doc = officeport.read_document(path)
    assert [i.text for b in doc.blocks for i in b.items if i.kind == "fn"] == ["C", "D", "a", "B"]  # the last section says nothing: the document's way
    assert doc.blocks[0].section.page_format == "upperRoman" and doc.final_section.page_format == "decimal"
    end = write_rtf(tmp_path / "b.rtf", r"\aftnnar\aftnstart5\sectd\pard\plain a{\super\chftn}{\footnote\ftnalt\pard\plain n}\par")
    assert "5" in [i.text for i in officeport.read_document(end).blocks[0].items]


def test_odt_notes_begin_again_on_each_page(tmp_path):
    officeport.write_document(preface(tmp_path), tmp_path / "o.odt")
    with zipfile.ZipFile(tmp_path / "o.odt") as z:
        styles = z.read("styles.xml").decode()
    said = re.search(r"<text:notes-configuration[^>]*>", styles)[0]
    assert 'start-value="1"' in said and 'start-numbering-at="page"' in said and 'num-format="a"' in said
    section_read = officeport.read_document(tmp_path / "o.odt").final_section
    assert (section_read.note_format, section_read.note_start, section_read.note_restart) == ("lowerLetter", 2, "eachPage")


def test_an_rtf_files_sections_keep_their_own_way_of_numbering_notes(tmp_path):
    """And the head says the first section's: LibreOffice reads it only there."""
    rule = '<w:footnotePr><w:numFmt w:val="upperRoman"/><w:numStart w:val="4"/></w:footnotePr>'
    first = section().replace(FOOT, FOOT + rule)
    again = section().replace(FOOT, FOOT + '<w:footnotePr><w:numStart w:val="1"/><w:numRestart w:val="eachSect"/></w:footnotePr>')
    body = noted(1) + noted(2) + f"<w:p><w:pPr>{first}</w:pPr></w:p>" + noted(3)
    officeport.write_document(book(tmp_path, body, again, notes=3), tmp_path / "o.rtf")
    text = (tmp_path / "o.rtf").read_text("latin-1")
    assert "\\ftnnruc\\ftnstart4\\ftnrstcont" in text[:text.index("\\sectd")]
    doc = officeport.read_document(tmp_path / "o.rtf")
    assert [i.text for b in doc.blocks for i in b.items if i.kind == "fn"] == ["IV", "V", "1"]
    assert (doc.final_section.note_format, doc.final_section.note_restart) == ("decimal", "eachSect")


def test_a_label_in_another_script_says_which_number_it_is():
    levels = {0: Level("chineseCountingThousand", "第%1章"), 1: Level("decimal", "%1.%2")}
    assert counted_as(levels, 0, "第十二章") == {0: 12} and counted_as(levels, 0, "第x章") == {}
    assert counted_as(levels, 1, "三.4") == {0: 3, 1: 4}


# --- sections that begin on a left or a right page ------------------------------------------------------

def shown_pages(tmp_path, before: int, kind: str, first: str = "", last: str = "") -> list:
    """The page numbers of a section of `before` pages and one of `kind` after it; None for an empty page."""
    rule = '<w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr>'
    body = (noted(1) + BREAK) * (before - 1) + f"<w:p><w:pPr>{section(first).replace(FOOT, FOOT + rule)}</w:pPr></w:p>" + noted(2)
    path = book(tmp_path, body, section(last).replace(FOOT, FOOT + rule + f'<w:type w:val="{kind}"/>'), notes=2)
    return [re.search(r"Page (\S+)", text)[1] if text else None for text in pages(path, tmp_path)]


@pytest.mark.parametrize(("before", "kind", "want"), [
    (1, "oddPage", ["1", None, "3"]), (2, "oddPage", ["1", "2", "3"]), (1, "evenPage", ["1", "2"]),
    (2, "evenPage", ["1", "2", None, "4"]), (1, "nextPage", ["1", "2"])])
def test_an_empty_page_goes_before_a_section_on_the_other_side(tmp_path, before, kind, want):
    assert shown_pages(tmp_path, before, kind) == want


@pytest.mark.parametrize(("before", "want"), [(1, ["i", None, "1"]), (2, ["i", "ii", "1"])])
def test_a_right_page_that_numbers_from_one_follows_a_left_one(tmp_path, before, want):
    first, last = '<w:pgNumType w:fmt="lowerRoman"/>', '<w:pgNumType w:start="1"/>'
    assert shown_pages(tmp_path, before, "oddPage", first, last) == want
