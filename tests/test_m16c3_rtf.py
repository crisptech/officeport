"""M16 16c-3: Word documents written as RTF (rtfwrite): what the model holds comes back when the .rtf is read again,
so the pages look the same."""

from __future__ import annotations

import io
import zipfile

import pytest
from fixtures import para, write_docx

import officeport
from officeport import docx, rtf, rtfwrite
from officeport.model import Floating, Paragraph, Table

RESTART = '<w:vMerge w:val="restart"/>'
SPAN2 = '<w:gridSpan w:val="2"/>'
NOTES_RELS = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
              '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
              '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
              '<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.gif"/>'
              '</Relationships>')
NOTES = ('<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
         '<w:footnote w:id="5"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> The note.</w:t></w:r></w:p>'
         '</w:footnote></w:footnotes>')


def both(tmp_path, body: str, section: str | None = None, extra: dict | None = None):
    src = write_docx(tmp_path / "a.docx", body, **({"section": section} if section else {}), extra=extra)
    report = officeport.write_document(src, tmp_path / "a.rtf")
    both.report = report
    return docx.read(src), rtf.read(tmp_path / "a.rtf")


def paragraphs(doc) -> list:
    return [b for b in doc.blocks if isinstance(b, Paragraph)]


def text(p: Paragraph) -> str:
    return "".join(i.text if i.kind == "t" else "\t" if i.kind == "tab" else "" for i in p.items)


def test_text_is_escaped_and_every_character_comes_back(tmp_path):
    words = "Braces {and} back\\slash, café, 中文, عربي and a clef 𝄞"
    _a, b = both(tmp_path, para(words))
    assert text(paragraphs(b)[0]) == words
    raw = (tmp_path / "a.rtf").read_bytes()
    assert raw.isascii() and b"\\u-10188?\\u-8930?" in raw  # outside the first plane: two UTF-16 halves


def test_paragraph_and_run_properties_come_back(tmp_path):
    body = para("One", '<w:spacing w:before="120" w:after="60" w:line="360" w:lineRule="exact"/><w:jc w:val="center"/>',
                '<w:color w:val="336699"/><w:u w:val="single"/><w:sz w:val="30"/><w:b/><w:vertAlign w:val="superscript"/>') + \
        para("Two", '<w:ind w:left="1000" w:right="500" w:hanging="300"/><w:jc w:val="both"/>'
             '<w:spacing w:line="300" w:lineRule="auto"/><w:keepNext/>',
             '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="SimSun"/><w:i/>') + \
        para("Three", '<w:spacing w:line="280" w:lineRule="atLeast"/>')
    a, b = both(tmp_path, body)
    for pa, pb in zip(paragraphs(a), paragraphs(b), strict=True):
        for key in ("ind_left", "ind_right", "ind_first", "sp_before", "sp_after", "line", "line_rule"):
            assert pb.pp.get(key, 0.0 if key.startswith(("ind", "sp")) else None) == pytest.approx(
                pa.pp.get(key, 0.0 if key.startswith(("ind", "sp")) else None)), key
        assert pb.pp.get("jc", "left") == pa.pp.get("jc", "left")
        ra, rb = pa.items[0].rp, pb.items[0].rp
        for key in ("b", "i", "sz", "color", "u", "font_ascii", "font_eastAsia", "vert"):
            assert bool(rb.get(key)) == bool(ra.get(key)) and (rb.get(key) == ra.get(key) or key in ("u", "b", "i")), key
        assert text(pa) == text(pb)
    assert paragraphs(b)[1].pp.get("keepNext") is True


def test_a_list_label_is_written_in_the_list_table_and_as_listtext(tmp_path):
    body = para("First", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + \
        para("Inner", '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>') + \
        para("Dash", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    a, b = both(tmp_path, body)
    assert [text(p) for p in paragraphs(b)] == ["First", "Inner", "Dash"]
    assert [p.label.text for p in paragraphs(b)] == [p.label.text for p in paragraphs(a)] == ["1.", "(a)", "2."]
    assert [p.pp["ind_left"] for p in paragraphs(b)] == [p.pp["ind_left"] for p in paragraphs(a)]
    raw = (tmp_path / "a.rtf").read_text("ascii")
    assert raw.count("{\\listlevel") == 9 and raw.count("\\ls1") == 4  # one list of 9 levels, its override and three uses
    assert "{\\leveltext\\'03(\\'01);}{\\levelnumbers\\'02;}" in raw and "(a)" in raw  # the counter, and the label as shown


def test_a_notes_mark_is_chftn_and_its_text_comes_back_once(tmp_path):
    body = '<w:p><w:r><w:t>See</w:t></w:r><w:r><w:footnoteReference w:id="5"/></w:r></w:p>'
    a, b = both(tmp_path, body, extra={"word/_rels/document.xml.rels": NOTES_RELS, "word/footnotes.xml": NOTES})
    assert [text(n[0]) for n in b.footnotes.values()] == [text(n[0]) for n in a.footnotes.values()] == ["1 The note."]
    assert (tmp_path / "a.rtf").read_text("ascii").count("\\chftn") == 2


def test_table_spans_merges_and_empty_cells_come_back(tmp_path):
    def cell(t: str, pr: str = "") -> str:
        return f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{pr}</w:tcPr>{para(t)}</w:tc>'
    tbl = ('<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>'
           '<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
           f'<w:tr>{cell("A", RESTART)}{cell("B", SPAN2)}</w:tr>'
           f'<w:tr>{cell("", "<w:vMerge/>")}{cell("")}{cell("D")}</w:tr></w:tbl>')
    a, b = both(tmp_path, tbl + para("after"))
    ta = next(x for x in a.blocks if isinstance(x, Table))
    tb = next(x for x in b.blocks if isinstance(x, Table))
    assert [round(w) for w in tb.grid] == [round(w) for w in ta.grid] == [100, 100, 100]
    assert [[(c.span, c.vmerge) for c in r.cells] for r in tb.rows] == [[(1, "restart"), (2, None)],
                                                                      [(1, "continue"), (1, None), (1, None)]]
    assert text(tb.rows[0].cells[0].blocks[0]) == "A" and text(tb.rows[1].cells[2].blocks[0]) == "D"
    # an empty cell keeps its (empty) paragraph, so its row keeps a line's height
    assert [len(c.blocks) for c in tb.rows[1].cells] == [1, 1, 1]
    assert text(paragraphs(b)[-1]) == "after"


def test_a_table_in_a_cell_comes_back_nested(tmp_path):
    inner = ('<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>'
             f'</w:tcPr>{para("in")}</w:tc></w:tr></w:tbl>')
    tbl = ('<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>'
           f'</w:tcPr>{para("out")}{inner}{para("")}</w:tc></w:tr></w:tbl>')
    _a, b = both(tmp_path, tbl + para("after"))
    t = next(x for x in b.blocks if isinstance(x, Table))
    blocks = t.rows[0].cells[0].blocks
    assert text(blocks[0]) == "out" and isinstance(blocks[1], Table) and text(blocks[1].rows[0].cells[0].blocks[0]) == "in"


def test_sections_page_size_and_the_first_page_header_come_back(tmp_path):
    hdr = ('<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
           '<w:p><w:r><w:t>First head</w:t></w:r></w:p></w:hdr>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
            '</Relationships>')
    first = ('<w:p><w:pPr><w:sectPr><w:headerReference w:type="first" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>'
             '<w:pgMar w:top="2000" w:right="1300" w:bottom="1800" w:left="1700" w:header="600" w:footer="500"/><w:titlePg/>'
             '</w:sectPr></w:pPr></w:p>')
    landscape = ('<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>'
                 '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>')
    a, b = both(tmp_path, para("one") + first + para("two"), section=landscape,
                extra={"word/_rels/document.xml.rels": rels, "word/header1.xml": hdr})
    sa = [p.section for p in paragraphs(a) if p.section]
    sb = [p.section for p in paragraphs(b) if p.section]
    assert len(sb) == len(sa) == 1 and [text(p) for p in paragraphs(b)] == [text(p) for p in paragraphs(a)]
    for key in ("page_width", "page_height", "top", "left", "header", "footer", "title_page"):
        assert getattr(sb[0], key) == pytest.approx(getattr(sa[0], key)), key
    assert text(sb[0].headers["first"][0]) == "First head"
    assert b.final_section.page_width == 792.0 and b.final_section.page_height == 612.0


def test_a_picture_is_written_as_pict_and_a_gif_becomes_png(tmp_path):
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (4, 2), (255, 0, 0)).save(buf, "GIF")
    drawing = ('<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/>'
               '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData '
               'uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic '
               'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip '
               'r:embed="rId7"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>'
               '</wp:inline></w:drawing></w:r></w:p>')
    _a, b = both(tmp_path, drawing, extra={"word/_rels/document.xml.rels": NOTES_RELS, "word/media/p.gif": buf.getvalue()})
    pics = [i.data for i in paragraphs(b)[0].items if i.kind == "img"]
    assert len(pics) == 1 and (pics[0].width, pics[0].height) == pytest.approx((100.0, 50.0))
    assert b.pictures[pics[0].part][:4] == b"\x89PNG" and both.report["pictures"] == 1


def test_a_text_box_comes_back_as_a_floating_box_with_its_text(tmp_path):
    from officeport.model import Document, Inline
    doc = Document()
    box = Floating(144.0, 36.0)
    box.kind, box.blocks, box.h_rel, box.v_rel, box.h_off, box.v_off = "textbox", [Paragraph({}, [Inline("t", "boxed", {})], {})], "page", "page", 72.0, 100.0
    doc.blocks = [Paragraph({}, [Inline("t", "body", {}), Inline("anchor", "", {}, box)], {})]
    rtfwrite.write(doc, tmp_path / "b.rtf")
    back = rtf.read(tmp_path / "b.rtf")
    f = next(i.data for i in back.blocks[0].items if i.kind == "anchor")
    assert f.kind == "textbox" and (f.width, f.height, f.h_off, f.v_off) == pytest.approx((144.0, 36.0, 72.0, 100.0))
    assert (f.h_rel, f.v_rel) == ("page", "page") and text(f.blocks[0]) == "boxed"


def test_page_number_fields_come_back_as_fields(tmp_path):
    body = ('<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r>'
            '</w:fldSimple></w:p>')
    _a, b = both(tmp_path, body)
    assert [i.kind for i in paragraphs(b)[0].items][-1] == "page"


def test_an_empty_paragraph_that_ends_a_section_keeps_it(tmp_path):
    sect = ('<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" '
            'w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:pPr></w:p>')
    a, b = both(tmp_path, para("one") + sect + para("two"))
    assert [(text(p), p.section is not None) for p in paragraphs(b)] == \
        [(text(p), p.section is not None) for p in paragraphs(a)] == [("one", False), ("", True), ("two", False)]


def test_the_rtf_is_a_plain_ascii_rtf1_document_with_balanced_groups(tmp_path):
    _a, _b = both(tmp_path, para("x"))
    raw = (tmp_path / "a.rtf").read_text("ascii")
    depth = 0
    for k, ch in enumerate(raw):
        if ch in "{}" and (k == 0 or raw[k - 1] != "\\"):
            depth += 1 if ch == "{" else -1
            assert depth >= 0
    assert raw.startswith("{\\rtf1\\ansi") and depth == 0
    assert not zipfile.is_zipfile(tmp_path / "a.rtf")
