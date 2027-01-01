"""Hyperlinks, cross-references and note marks in the PDFs officeport writes, read back through PDFium."""

import ctypes
import struct
import zipfile

import pytest
from docmake import DocMake
from fixtures import NS
from test_html import BAD, LINK, REL, make, p, rels, run

import officeport

pdfium = pytest.importorskip("pypdfium2")
R = pytest.importorskip("pypdfium2.raw")


def links(path) -> list:
    """(page, the text under the link, its address or the (page, height) it goes to) of every link annotation."""
    doc = pdfium.PdfDocument(path)
    out = []
    try:
        for n, page in enumerate(doc):
            text = page.get_textpage()
            for i in range(R.FPDFPage_GetAnnotCount(page)):
                annot = R.FPDFPage_GetAnnot(page, i)
                if R.FPDFAnnot_GetSubtype(annot) == R.FPDF_ANNOT_LINK:
                    r = R.FS_RECTF()
                    R.FPDFAnnot_GetRect(annot, r)
                    link = R.FPDFAnnot_GetLink(annot)
                    action = R.FPDFLink_GetAction(link)
                    under = text.get_text_bounded(r.left, r.bottom, r.right, r.top).strip()
                    if action:
                        buf = ctypes.create_string_buffer(2048)
                        size = R.FPDFAction_GetURIPath(doc, action, buf, 2048)
                        out.append((n, under, buf.raw[:size - 1].decode("ascii")))
                    else:
                        dest = R.FPDFLink_GetDest(doc, link)
                        has = [ctypes.c_int() for _ in range(3)]
                        at = [ctypes.c_float() for _ in range(3)]
                        R.FPDFDest_GetLocationInPage(dest, *has, *at)
                        out.append((n, under, (R.FPDFDest_GetDestPageIndex(doc, dest), round(at[1].value, 1))))
                R.FPDFPage_CloseAnnot(annot)
            text.close()
    finally:
        doc.close()
    return out


def pdf(tmp_path, body, extra=None):
    officeport.convert(make(tmp_path, body, extra), tmp_path / "t.pdf")
    return links(tmp_path / "t.pdf")


def field(instr: str, shown: str) -> str:
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ' + instr + " </w:instrText></w:r>"
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run(shown) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


BREAK = p('<w:r><w:br w:type="page"/></w:r>')
MARK = '<w:bookmarkStart w:id="1" w:name="_Toc1"/><w:bookmarkEnd w:id="1"/>'


def test_a_web_link_covers_its_words_and_nothing_else(tmp_path):
    body = p(run("before "), f'<w:hyperlink r:id="rId20">{run("two ")}{run("words", "<w:b/>")}</w:hyperlink>', run(" after"))
    assert pdf(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK)}) == [(0, "two words", "https://example.org/a?x=1&y=2")]


def test_a_link_across_lines_has_a_place_on_each(tmp_path):
    words = " ".join(f"word{k}" for k in range(40))
    found = pdf(tmp_path, p(f'<w:hyperlink r:id="rId20">{run(words)}</w:hyperlink>'), {"word/_rels/document.xml.rels": rels(LINK)})
    assert len(found) >= 3 and " ".join(f[1] for f in found) == words
    assert {f[2] for f in found} == {"https://example.org/a?x=1&y=2"}


def test_a_justified_line_is_one_link_not_one_a_word(tmp_path):
    words = " ".join(f"word{k}" for k in range(40))
    body = p(f'<w:hyperlink r:id="rId20">{run(words)}</w:hyperlink>', ppr='<w:jc w:val="both"/>')
    assert 3 <= len(pdf(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK)})) <= 6


def test_two_links_side_by_side_stay_two(tmp_path):
    other = f'<Relationship Id="rId23" Type="{REL}hyperlink" Target="mailto:a@example.org" TargetMode="External"/>'
    body = p(f'<w:hyperlink r:id="rId20">{run("web")}</w:hyperlink>', f'<w:hyperlink r:id="rId23">{run("mail")}</w:hyperlink>')
    found = pdf(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK, other)})
    assert [f[2] for f in found] == ["https://example.org/a?x=1&y=2", "mailto:a@example.org"]


@pytest.mark.parametrize("link", [f'<w:hyperlink w:anchor="_Toc1">{run("go")}</w:hyperlink>', field("REF _Toc1 \\h", "go"),
                                  field("PAGEREF _Toc1 \\h", "go"), field('HYPERLINK \\l "_Toc1"', "go"),
                                  f'<w:fldSimple w:instr=" REF _Toc1 \\h ">{run("go")}</w:fldSimple>'])
def test_a_link_inside_the_document_goes_to_its_bookmark(tmp_path, link):
    (found,) = pdf(tmp_path, p(link) + BREAK + p(run("first")) + p(MARK, run("the place")))
    page, under, (to, height) = found
    assert (page, under, to) == (0, "go", 1)
    doc = pdfium.PdfDocument(tmp_path / "t.pdf")
    text = doc[1].get_textpage()
    index = text.get_text_range().index("the place")
    top = text.get_charbox(index)[3]
    text.close()
    doc.close()
    assert top <= height <= top + 12  # the line's top edge


@pytest.mark.parametrize("link", [field("REF _Toc1", "go"), field("REF _Gone \\h", "go"),
                                  f'<w:hyperlink w:anchor="_Gone">{run("go")}</w:hyperlink>'])
def test_no_link_without_a_place_to_go_or_without_the_switch(tmp_path, link):
    assert pdf(tmp_path, p(link) + p(MARK, run("the place"))) == []


@pytest.mark.parametrize("target", ["javascript:alert(1)", "file:///C:/Users/me/x.docx", "C:\\\\Users\\\\me\\\\x.docx",
                                    "data:text/html,x", "\\\\\\\\server\\\\share\\\\x.docx", "//server/x"])
def test_addresses_that_run_something_or_name_a_file_on_a_computer_are_left_out(tmp_path, target):
    bad = BAD.replace("javascript:alert(1)", target)
    assert target in bad
    assert pdf(tmp_path, p(f'<w:hyperlink r:id="rId21">{run("go")}</w:hyperlink>'), {"word/_rels/document.xml.rels": rels(bad)}) == []


def test_an_address_with_other_letters_is_percent_encoded(tmp_path):
    item = LINK.replace("https://example.org/a?x=1&amp;y=2", "https://example.org/é(1)%20\\")
    (found,) = pdf(tmp_path, p(f'<w:hyperlink r:id="rId20">{run("go")}</w:hyperlink>'), {"word/_rels/document.xml.rels": rels(item)})
    assert found[2] == "https://example.org/%C3%A9(1)%20\\"


def test_a_file_kept_with_the_document_is_linked_as_word_does(tmp_path):
    item = LINK.replace("https://example.org/a?x=1&amp;y=2", "model\\uml\\Plan 1.png")
    (found,) = pdf(tmp_path, p(f'<w:hyperlink r:id="rId20">{run("go")}</w:hyperlink>'), {"word/_rels/document.xml.rels": rels(item)})
    assert found[2] == "model/uml/Plan%201.png"


def test_a_bookmark_between_two_paragraphs_is_the_next_ones(tmp_path):
    (found,) = pdf(tmp_path, p(f'<w:hyperlink w:anchor="_Toc1">{run("go")}</w:hyperlink>') + BREAK + MARK + p(run("the place")))
    assert found[1:] == ("go", (1, found[2][1]))


def test_a_link_in_a_table_cell_is_where_its_text_is(tmp_path):
    cells = "".join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{c}</w:tc>'
                    for c in (p(run("one")), p(f'<w:hyperlink r:id="rId20">{run("two")}</w:hyperlink>')))
    body = f'<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>{cells}</w:tr></w:tbl>' + p(run("x"))
    assert [f[1] for f in pdf(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK)})] == ["two"]


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
def test_a_notes_mark_goes_to_the_note(tmp_path, kind):
    note = (f'<w:{kind}s {NS}><w:{kind} w:id="5">' + p(f'<w:r><w:{kind}Ref/></w:r>', run(" the note")) + f"</w:{kind}></w:{kind}s>")
    body = p(run("text"), f'<w:r><w:{kind}Reference w:id="5"/></w:r>')
    extra = {f"word/{kind}s.xml": note, "word/_rels/document.xml.rels": rels(
        f'<Relationship Id="rId30" Type="{REL}{kind}s" Target="{kind}s.xml"/>')}
    (found,) = pdf(tmp_path, body, extra)
    page, under, (to, height) = found
    assert (page, to) == (0, 0) and under.endswith({"footnote": "1", "endnote": "i"}[kind]) and len(under) <= 2
    doc = pdfium.PdfDocument(tmp_path / "t.pdf")
    text = doc[0].get_textpage()
    top = text.get_charbox(text.get_text_range().index("the note"))[3]
    text.close()
    doc.close()
    assert top - 1 <= height <= top + 12


def test_a_document_without_links_has_no_annotations(tmp_path):
    officeport.convert(make(tmp_path, p(MARK, run("plain"))), tmp_path / "t.pdf")
    assert links(tmp_path / "t.pdf") == []


KINDS = ["docx", "odt", "rtf"]


@pytest.mark.parametrize("last", KINDS)
@pytest.mark.parametrize("first", KINDS)
def test_links_survive_word_opendocument_and_rtf(tmp_path, first, last):
    """docx -> first -> last -> PDF: the same links to the same places as docx -> PDF."""
    note = f'<w:footnotes {NS}><w:footnote w:id="5">' + p("<w:r><w:footnoteRef/></w:r>", run(" see "),
        f'<w:hyperlink w:anchor="_Toc1">{run("above")}</w:hyperlink>') + "</w:footnote></w:footnotes>"
    more = (f'<Relationship Id="rId23" Type="{REL}hyperlink" Target="mailto:a@example.org" TargetMode="External"/>',
            f'<Relationship Id="rId24" Type="{REL}hyperlink" Target="model/Plan 1.png" TargetMode="External"/>',
            f'<Relationship Id="rId30" Type="{REL}footnotes" Target="footnotes.xml"/>')
    body = (p(run("before "), f'<w:hyperlink r:id="rId20">{run("two ")}{run("words", "<w:b/>")}</w:hyperlink>', run(" after "),
              f'<w:hyperlink r:id="rId23">{run("mail")}</w:hyperlink>', run(" "), f'<w:hyperlink r:id="rId24">{run("plan")}</w:hyperlink>')
            + p(run("go to "), field("REF _Toc1 \\h", "the place"), '<w:r><w:footnoteReference w:id="5"/></w:r>') + BREAK + p(run("x"))
            + p(MARK, run("the place")))
    source = make(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK, *more), "word/footnotes.xml": note})
    officeport.convert(source, tmp_path / "straight.pdf")
    middle, end = tmp_path / f"middle.{first}", tmp_path / f"end.{last}"
    officeport.write_document(source, middle, into=first)
    officeport.write_document(middle, end, into=last)
    officeport.convert(end, tmp_path / "round.pdf")

    def seen(path):
        return [(n, to if isinstance(to, str) else to[0]) for n, _under, to in links(path)]
    want = seen(tmp_path / "straight.pdf")
    assert sorted(str(w[1]) for w in want) == ["0", "1", "1", "https://example.org/a?x=1&y=2", "mailto:a@example.org",
                                               "model/Plan%201.png"]
    assert seen(tmp_path / "round.pdf") == want


@pytest.mark.parametrize("kind", KINDS)
def test_a_link_that_runs_something_is_not_written(tmp_path, kind):
    source = make(tmp_path, p(f'<w:hyperlink r:id="rId21">{run("click")}</w:hyperlink>'), {"word/_rels/document.xml.rels": rels(BAD)})
    officeport.write_document(source, tmp_path / f"o.{kind}", into=kind)
    assert not any(item.link for block in officeport.read_document(tmp_path / f"o.{kind}").blocks for item in block.items)


def test_the_text_of_a_link_keeps_its_look_and_the_text_after_it_none(tmp_path):
    body = p(run("a"), f'<w:hyperlink r:id="rId20">{run("b")}</w:hyperlink>', run("c"))
    source = make(tmp_path, body, {"word/_rels/document.xml.rels": rels(LINK)})
    for kind in KINDS:
        officeport.write_document(source, tmp_path / f"o.{kind}", into=kind)
        (para,) = officeport.read_document(tmp_path / f"o.{kind}").blocks[:1]
        assert [(i.text, i.link) for i in para.items] == [("a", None), ("b", "https://example.org/a?x=1&y=2"), ("c", None)], kind
        assert len({(i.rp.get("u"), i.rp.get("color")) for i in para.items}) == 1, kind


def test_a_hidden_empty_paragraph_gives_its_bookmark_to_the_next_in_rtf(tmp_path):
    body = p(f'<w:hyperlink w:anchor="_Toc1">{run("go")}</w:hyperlink>') + p(MARK, ppr="<w:rPr><w:vanish/></w:rPr>") + p(run("next"))
    officeport.write_document(make(tmp_path, body), tmp_path / "o.rtf", into="rtf")
    blocks = officeport.read_document(tmp_path / "o.rtf").blocks
    assert [b.anchors for b in blocks if "".join(i.text for i in b.items) == "next"] == [["_Toc1"]]
    assert sum(len(b.anchors) for b in blocks) == 1


def test_the_files_say_it_as_word_and_libreoffice_do(tmp_path):
    more = f'<Relationship Id="rId24" Type="{REL}hyperlink" Target="model/Plan 1.png" TargetMode="External"/>'
    body = (p(f'<w:hyperlink r:id="rId24">{run("plan")}</w:hyperlink>', f'<w:hyperlink w:anchor="_Toc1">{run("go")}</w:hyperlink>')
            + p(MARK, run("the place")))
    source = make(tmp_path, body, {"word/_rels/document.xml.rels": rels(more)})
    for kind in KINDS:
        officeport.write_document(source, tmp_path / f"o.{kind}", into=kind)
    rtf = (tmp_path / "o.rtf").read_text("latin-1")
    assert 'HYPERLINK "model/Plan 1.png"' in rtf and 'HYPERLINK \\\\l "_Toc1"' in rtf
    with zipfile.ZipFile(tmp_path / "o.odt") as z:
        content = z.read("content.xml").decode()
    assert 'href="../model/Plan 1.png"' in content and 'href="#_Toc1"' in content  # seen from inside the package
    with zipfile.ZipFile(tmp_path / "o.docx") as z:
        assert 'w:anchor="_Toc1"' in z.read("word/document.xml").decode()
        assert 'Target="model/Plan 1.png" TargetMode="External"' in z.read("word/_rels/document.xml.rels").decode()


def test_an_old_word_file_has_its_links_and_bookmarks(tmp_path):
    """Fields between the characters 0x13, 0x14 and 0x15, a field in a field's result, and [MS-DOC]'s bookmark tables."""
    d = DocMake()
    first = 'a\x13 HYPERLINK "https://example.org/a" \x14web\x15b\x13 HYPERLINK \\l "Here" \x14on \x13 PAGEREF Here \\h \x142\x15.\x15c'
    d.para(first)
    d.para("the place")
    names = ["Here", "_GoBack"]
    d.tables[21] = struct.pack("<HHH", 0xFFFF, 2, 0) + b"".join(struct.pack("<H", len(n)) + n.encode("utf-16-le") for n in names)
    d.tables[22] = struct.pack("<3I", len(first) + 1, len(first) + 3, 99) + struct.pack("<HHHH", 0, 0, 1, 0)
    blocks = officeport.read_document(d.write(tmp_path / "t.doc")).blocks
    assert [(i.text, i.link) for i in blocks[0].items] == [("a", None), ("web", "https://example.org/a"), ("b", None),
                                                           ("on 2.", "#Here"), ("c", None)]
    assert [b.anchors for b in blocks[:2]] == [[], ["Here"]]


def test_damaged_bookmark_tables_give_no_bookmarks_and_no_error(tmp_path):
    for sttb, plc in ((b"\xff\xff\x05", b"\0" * 12), (struct.pack("<HHH", 0xFFFF, 60000, 60000), b"\0" * 12),
                      (struct.pack("<HHHH", 0xFFFF, 1, 0, 65535), struct.pack("<3I", 0, 1, 0)), (b"", b"\0\0\0\0")):
        d = DocMake()
        d.para("text")
        d.tables[21], d.tables[22] = sttb, plc
        (block,) = officeport.read_document(d.write(tmp_path / "t.doc")).blocks
        assert "".join(i.text for i in block.items) == "text"
