"""M16 16k: WordPerfect 6+ documents (.wpd) read into the document model as text and tables, one test per reader
rule, on files made by wpdmake.py (written from Corel's published file format layouts, independent of the reader);
the plain-text writer; and .wpd to every output officeport writes."""

from __future__ import annotations

import pytest
from wpdmake import (
    BOLD,
    DORMANT_HARD_RETURN,
    DOUBLE_UNDERLINE,
    HARD_HYPHEN,
    HARD_RETURN,
    HARD_SPACE,
    ITALIC,
    SMALL_CAPS,
    SOFT_HYPHEN,
    SOFT_HYPHEN_EOL,
    STRIKEOUT,
    SUBSCRIPT,
    SUPERSCRIPT,
    UNDERLINE,
    WpdMake,
    fixed,
    group,
)

import officeport
from officeport import txtwrite, wpd
from officeport.errors import OfficeportError
from officeport.model import Paragraph, Table


def read(tmp_path, w: WpdMake, **kw):
    return wpd.read(w.write(tmp_path / "t.wpd", **kw))


def paras(doc):
    return [b for b in doc.blocks if isinstance(b, Paragraph)]


def text(p: Paragraph) -> str:
    return "".join(i.text for i in p.items if i.kind == "t")


def texts(doc) -> list[str]:
    return [text(p) for p in paras(doc)]


# the header ----------------------------------------------------------------------------------------------------------
def test_a_file_without_the_wpc_header_is_not_a_wordperfect_document(tmp_path):
    (tmp_path / "t.wpd").write_bytes(b"\x00WPC" + bytes(40))
    with pytest.raises(OfficeportError, match="have no header"):
        wpd.read(tmp_path / "t.wpd")


@pytest.mark.parametrize(("kw", "why"), [({"product": 2}, "another WordPerfect"), ({"kind": 11}, "another WordPerfect"),
                                         ({"key": 0x1234}, "Password-protected"),
                                         ({"major": 3}, "version 3.1")])
def test_files_that_are_not_wordperfect_6_documents_are_refused_with_the_reason(tmp_path, kw, why):
    with pytest.raises(OfficeportError, match=why):
        read(tmp_path, WpdMake().text("Hello"), **kw)


def test_a_document_area_past_the_end_is_refused(tmp_path):
    data = bytearray(WpdMake().text("Hello").build())
    data[4:8] = (len(data) + 10).to_bytes(4, "little")
    (tmp_path / "t.wpd").write_bytes(bytes(data))
    with pytest.raises(OfficeportError, match="outside the file"):
        wpd.read(tmp_path / "t.wpd")


def test_the_index_area_names_the_prefix_packets(tmp_path):
    data = WpdMake().summary("Subject line", "Author").text("Body").build()
    found = wpd.packets(data, 16)
    assert [(k, s) for k, _, s in found] == [(0x12, len("Subject line") * 2 + 2 + len("Author") * 2 + 2)]
    _kind, offset, size = found[0]
    assert data[offset:offset + size].decode("utf-16-le").startswith("Subject line")
    assert wpd.packets(data, len(data)) == []  # an index past the end: no packets
    cut = bytearray(data)
    cut[16 + 14 + 6:16 + 14 + 10] = len(data).to_bytes(4, "little")  # the packet's size runs past the end
    assert wpd.packets(bytes(cut), 16) == []


# text and single-byte functions ------------------------------------------------------------------------------------
def test_ascii_text_and_soft_spaces(tmp_path):
    assert texts(read(tmp_path, WpdMake().text("Quarterly report for the board"))) == ["Quarterly report for the board"]


def test_a_hard_space_is_a_no_break_space_and_a_hard_hyphen_a_hyphen(tmp_path):
    w = WpdMake().text("MS").code(HARD_HYPHEN).text("275").code(HARD_SPACE).text("mg")
    assert texts(read(tmp_path, w)) == ["MS-275\u00a0mg"]


def test_a_soft_hyphen_is_left_out_and_one_at_a_line_end_joins_the_word(tmp_path):
    w = WpdMake().text("inter").code(SOFT_HYPHEN).text("national ").text("hyphen").code(SOFT_HYPHEN_EOL)
    w.soft_return().text("ation")
    doc = read(tmp_path, w)
    assert texts(doc) == ["international hyphenation"] and not doc.unsupported


def test_a_soft_return_is_a_space(tmp_path):
    w = WpdMake().text("trypan").soft_return().text("blue")
    assert texts(read(tmp_path, w)) == ["trypan blue"]


def test_a_hard_return_ends_a_paragraph(tmp_path):
    w = WpdMake().text("One").hard_return().text("Two")
    assert texts(read(tmp_path, w)) == ["One", "Two"]


@pytest.mark.parametrize("sub", [0x05, 0x06, 0x14, 0x15, 0x16])
def test_hard_returns_at_a_column_or_page_end_and_deletable_ones_end_a_paragraph(tmp_path, sub):
    w = WpdMake().text("One").eol(sub).text("Two")
    assert texts(read(tmp_path, w)) == ["One", "Two"]


def test_the_unformatted_hard_return_ends_a_paragraph(tmp_path):
    w = WpdMake().text("One").code(HARD_RETURN).code(HARD_RETURN).text("Two")
    assert texts(read(tmp_path, w)) == ["One", "", "Two"]


def test_a_dormant_hard_return_ends_a_paragraph(tmp_path):
    w = WpdMake().text("One").code(DORMANT_HARD_RETURN).text("Two")
    assert texts(read(tmp_path, w)) == ["One", "Two"]


def test_a_hard_page_break_starts_the_next_paragraph_on_a_new_page(tmp_path):
    w = WpdMake().text("One").hard_return().hard_page().text("Two")
    ps = paras(read(tmp_path, w))
    assert [text(p) for p in ps] == ["One", "", "Two"]
    assert ps[2].items[0].kind == "br" and ps[2].items[0].data == "page"
    assert not any(i.kind == "br" for p in ps[:2] for i in p.items)


def test_a_hard_column_break(tmp_path):
    ps = paras(read(tmp_path, WpdMake().text("One").hard_column().text("Two")))
    assert [i.data for i in ps[0].items if i.kind == "br"] == ["column"] and text(ps[1]) == "Two"


def test_a_tab(tmp_path):
    ps = paras(read(tmp_path, WpdMake().tab().text("indented")))
    assert [i.kind for i in ps[0].items] == ["tab", "t"]


def test_characters_under_32_not_seen_yet_are_counted_not_guessed(tmp_path):
    doc = read(tmp_path, WpdMake().text("a").raw(bytes([1])).text("b"))
    assert texts(doc) == ["ab"] and doc.unsupported["WordPerfect characters not mapped (default set)"] == 1


def test_the_default_sets_french_and_german_letters(tmp_path):
    # "meuniere (a la)", "pate", "Umlaut": the places LibreOffice's text of real WordPerfect 6 files showed
    w = WpdMake().text("meuni").raw(bytes([0x11])).text("re (").raw(bytes([7])).text(" la) p").raw(bytes([9]))
    w.text("t").raw(bytes([0x0F])).text(" ").raw(bytes([0x0C, 8, 0x12, 5, 6, 0x1A, 0x1B, 0x1C, 0x1D]))
    doc = read(tmp_path, w)
    expected = "meuni" + chr(0xE8) + "re (" + chr(0xE1) + " la) p" + chr(0xE2) + "t" + chr(0xE9) + " " + "".join(
        chr(c) for c in (0xE7, 0xE0, 0xEA, 0xE4, 0xC4, 0xF6, 0xD6, 0xFC, 0xDC))
    assert texts(doc) == [expected] and not doc.unsupported


def test_unknown_single_byte_codes_are_counted(tmp_path):
    doc = read(tmp_path, WpdMake().text("a").code(0xA2).text("b"))
    assert texts(doc) == ["ab"] and doc.unsupported["WordPerfect codes not read"] == 1


# attributes ---------------------------------------------------------------------------------------------------------
@pytest.mark.parametrize(("attr", "key", "value"), [(BOLD, "b", True), (ITALIC, "i", True), (UNDERLINE, "u", "single"),
                                                   (DOUBLE_UNDERLINE, "u", "double"), (STRIKEOUT, "strike", True),
                                                   (SUPERSCRIPT, "vert", "superscript"),
                                                   (SUBSCRIPT, "vert", "subscript"), (SMALL_CAPS, "smallCaps", True)])
def test_attribute_on_and_off(tmp_path, attr, key, value):
    w = WpdMake().text("plain ").on(attr).text("marked").off(attr).text(" plain")
    items = paras(read(tmp_path, w))[0].items
    assert [i.text for i in items] == ["plain ", "marked", " plain"]
    assert key not in items[0].rp and items[1].rp[key] == value and key not in items[2].rp


def test_an_attribute_the_model_does_not_keep_changes_nothing(tmp_path):
    w = WpdMake().text("a").on(9).text("b").off(9).text("c")  # shadow
    assert [i.text for i in paras(read(tmp_path, w))[0].items] == ["abc"]


# extended characters --------------------------------------------------------------------------------------------------
def test_extended_characters_in_the_ascii_and_greek_sets(tmp_path):
    w = WpdMake().char(ord("A"), 0).char(3, 8).char(7, 8).char(1, 8).char(0, 8)
    assert texts(read(tmp_path, w)) == ["A\u03b2\u03b3\u03b1\u0391"]


def test_an_extended_character_not_mapped_is_a_replacement_character_and_counted(tmp_path):
    doc = read(tmp_path, WpdMake().text("x").char(200, 11))
    assert texts(doc) == ["x\ufffd"] and doc.unsupported["WordPerfect characters not mapped (set 11)"] == 1


# tables -------------------------------------------------------------------------------------------------------------
def test_a_table_is_rows_of_cells_with_the_definition_s_column_widths(tmp_path):
    w = WpdMake().text("Before").hard_return().table([["Agent", "Dose"], ["MS-275", "0.25"]], [99.0, 81.0])
    w.text("After")
    doc = read(tmp_path, w)
    assert isinstance(doc.blocks[1], Table)
    t = doc.blocks[1]
    assert t.grid == pytest.approx([99.0, 81.0])
    assert [[text(c.blocks[0]) for c in r.cells] for r in t.rows] == [["Agent", "Dose"], ["MS-275", "0.25"]]
    assert [text(b) for b in doc.blocks if isinstance(b, Paragraph)] == ["Before", "After"]


def test_column_widths_after_prefix_packet_ids(tmp_path):
    t = read(tmp_path, WpdMake().table([["a", "b"]], [54.0, 150.0], ids=(3, 4))).blocks[0]
    assert t.grid == pytest.approx([54.0, 150.0])


def test_a_column_width_out_of_range_or_cut_short_is_an_inch(tmp_path):
    w = WpdMake().raw(group(0xD4, 0x2A, bytes(9))).raw(group(0xD4, 0x2C, b"\x00\x11")).eol(0x0B).text("a").eol(0x11)
    assert read(tmp_path, w).blocks[0].grid == [72.0]
    assert wpd.Reader.column_width(b"\x00\x11\x00\x00\x00\x00\x00") == 72.0  # width 0


def test_a_column_definition_before_the_table_definition_is_not_one_of_its_columns(tmp_path):
    w = WpdMake().raw(group(0xD4, 0x2C, b"\x00\x11\x00\x00" + (1200).to_bytes(2, "little") + bytes(6)))
    t = read(tmp_path, w.table([["a", "b"]], [54.0, 150.0])).blocks[0]
    assert t.grid == pytest.approx([54.0, 150.0])


def test_a_cell_keeps_its_own_paragraphs(tmp_path):
    t = read(tmp_path, WpdMake().table([["Concentration\n(mM)", "x"]], [72.0, 72.0])).blocks[0]
    assert [text(p) for p in t.rows[0].cells[0].blocks] == ["Concentration", "(mM)"]


def test_a_short_row_s_last_cell_spans_the_rest(tmp_path):
    t = read(tmp_path, WpdMake().table([["a", "b", "c"], ["wide"]], [72.0] * 3)).blocks[0]
    assert [c.span for c in t.rows[1].cells] == [3] and [c.span for c in t.rows[0].cells] == [1, 1, 1]
    assert [c.width for c in t.rows[1].cells] == [216.0] and t.margins["left"] == t.margins["right"] == 5.4


def test_cells_with_no_definition_still_make_a_table_and_one_left_open_is_closed(tmp_path):
    w = WpdMake().text("lead").eol(0x0A).text("a").eol(0x0A).text("b")
    doc = read(tmp_path, w)
    assert texts(doc) == ["lead"]
    t = doc.blocks[1]
    assert [[text(p) for c in r.cells for p in c.blocks] for r in t.rows] == [["a", "b"]] and len(t.grid) == 2


def test_an_empty_cell_has_one_empty_paragraph(tmp_path):
    t = read(tmp_path, WpdMake().table([["", "x"]], [72.0, 72.0])).blocks[0]
    assert [len(c.blocks) for c in t.rows[0].cells] == [1, 1]


# what is not read, and damage ---------------------------------------------------------------------------------------
def test_headers_and_notes_are_counted_not_read(tmp_path):
    w = WpdMake().text("a").raw(group(0xD5, 0x00, bytes(6))).raw(group(0xD6, 0x00, bytes(6))).text("b")
    doc = read(tmp_path, w)
    assert texts(doc) == ["ab"]
    assert doc.unsupported["Headers and footers"] == 1 and doc.unsupported["Footnotes and endnotes"] == 1


def test_a_group_whose_size_runs_past_the_end_is_skipped(tmp_path):
    doc = read(tmp_path, WpdMake().text("ok").raw(b"\xd4\x1a\xff\x7f").text("tail"))
    assert "ok" in texts(doc)[0] and doc.unsupported["Damaged WordPerfect codes skipped"] >= 1


def test_a_fixed_code_without_its_closing_code_is_skipped(tmp_path):
    doc = read(tmp_path, WpdMake().text("a").raw(b"\xf2\x0c").text("b"))
    assert "".join(texts(doc)).startswith("a") and doc.unsupported["Damaged WordPerfect codes skipped"] == 1


def test_a_fixed_code_of_unknown_length_is_closed_by_its_own_code(tmp_path):
    doc = read(tmp_path, WpdMake().text("a").raw(fixed(0xF8, b"\x01\x02\x03")).text("b"))
    assert texts(doc) == ["ab"] and doc.unsupported["WordPerfect codes not read"] == 1


def test_a_cut_file_reads_what_is_there(tmp_path):
    data = WpdMake().text("Hello").hard_return().text("World").build()
    (tmp_path / "t.wpd").write_bytes(data[:-3] + b"\xd0\x04")
    assert texts(wpd.read(tmp_path / "t.wpd"))[0] == "Hello"


def test_an_empty_document_area_is_one_empty_paragraph(tmp_path):
    assert texts(read(tmp_path, WpdMake())) == [""]


# the plain-text writer and the outputs --------------------------------------------------------------------------------
def test_plain_text_is_a_line_a_paragraph_and_a_tab_between_cells(tmp_path):
    w = WpdMake().text("Title").hard_return().table([["a\nb", "c"], ["d", "e"]], [72.0, 72.0]).tab().text("end")
    assert txtwrite.text(read(tmp_path, w)) == "Title\na\nb\tc\nd\te\n\tend\n"


@pytest.mark.parametrize("into", ["txt", "docx", "odt", "rtf"])
def test_a_wordperfect_document_is_written_and_reopens(tmp_path, into):
    w = WpdMake().text("Quarterly ").on(BOLD).text("report").off(BOLD).hard_return()
    w.table([["Agent", "Dose"], ["MS-275", "0.25"]], [99.0, 81.0]).text("Second paragraph").char(3, 8)
    src = w.write(tmp_path / "t.wpd")
    report = officeport.write_document(src, tmp_path / f"out.{into}", kind="wpd")
    out = tmp_path / f"out.{into}"
    back = out.read_text(encoding="utf-8") if into == "txt" else txtwrite.text(officeport.read_document(out, into))
    for word in ("Quarterly report", "Agent", "MS-275", "0.25", "Second paragraph\u03b2"):
        assert word in back, (word, back)
    assert report["not_read"] == {}


def test_a_wordperfect_document_to_pdf(tmp_path):
    import pypdfium2 as pdfium
    w = WpdMake().text("Quarterly report for the board").hard_column().text("next").hard_page()
    w.table([["Agent", "Dose"], ["wide"]], [99.0, 81.0]).text("Last page")
    report = officeport.convert(w.write(tmp_path / "t.wpd"), tmp_path / "out.pdf")
    pdf = pdfium.PdfDocument(str(tmp_path / "out.pdf"))
    first = pdf[0].get_textpage().get_text_range()
    last = pdf[len(pdf) - 1].get_textpage().get_text_range()
    assert report["pages"] == 2 and "Quarterly report for the board" in first and "Agent" in last and "Last page" in last
    pdf.close()


def test_what_the_reader_left_out_is_in_the_written_report(tmp_path):
    src = WpdMake().text("a").raw(group(0xD5, 0x00, bytes(6))).write(tmp_path / "t.wpd")
    assert officeport.write_document(src, tmp_path / "o.txt", kind="wpd")["not_read"] == {"Headers and footers": 1}


def test_wpd_is_a_word_kind_and_a_kind_officeport_does_not_write_is_refused(tmp_path):
    assert "wpd" in officeport.WORD_KINDS
    with pytest.raises(OfficeportError, match="does not write .pdf"):
        officeport.write_document(tmp_path / "missing.wpd", tmp_path / "o.pdf")
