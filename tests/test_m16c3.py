"""M16 16c-3: Word documents written as OpenDocument text (odtwrite): what the model holds comes back when the .odt
is read again, so the pages look the same."""

from __future__ import annotations

import re
import zipfile
from xml.etree import ElementTree as ET

import pytest
from fixtures import para, write_docx

import officeport
from officeport import docx, odt, odtwrite
from officeport.errors import OfficeportError
from officeport.model import Paragraph, Table

RESTART = '<w:vMerge w:val="restart"/>'
SPAN2 = '<w:gridSpan w:val="2"/>'


def both(tmp_path, body: str, section: str | None = None, extra: dict | None = None):
    src = write_docx(tmp_path / "a.docx", body, **({"section": section} if section else {}), extra=extra)
    officeport.write_document(src, tmp_path / "a.odt")
    return docx.read(src), odt.read(tmp_path / "a.odt")


def paragraphs(doc) -> list:
    return [b for b in doc.blocks if isinstance(b, Paragraph)]


def text(p: Paragraph) -> str:
    return "".join(i.text if i.kind == "t" else "\t" if i.kind == "tab" else "" for i in p.items)


def test_paragraph_and_run_properties_come_back(tmp_path):
    body = para("One", '<w:pStyle w:val="Child"/><w:spacing w:before="120" w:line="360" w:lineRule="exact"/>',
                '<w:color w:val="336699"/><w:u w:val="single"/><w:sz w:val="30"/>') + \
        para("Two", '<w:ind w:left="1000" w:right="500" w:firstLine="300"/><w:jc w:val="right"/>'
             '<w:spacing w:line="300" w:lineRule="auto"/><w:keepNext/>', '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>')
    a, b = both(tmp_path, body)
    for pa, pb in zip(paragraphs(a), paragraphs(b), strict=True):
        for key in ("ind_left", "ind_right", "ind_first", "sp_before", "sp_after", "line", "line_rule", "jc"):
            assert pb.pp.get(key, 0.0 if key.startswith(("ind", "sp")) else None) == pytest.approx(
                pa.pp.get(key, 0.0 if key.startswith(("ind", "sp")) else None)), key
        ra, rb = pa.items[0].rp, pb.items[0].rp
        for key in ("b", "i", "sz", "color", "u", "font_ascii"):
            assert bool(rb.get(key)) == bool(ra.get(key)) and (rb.get(key) == ra.get(key) or key in ("u", "b", "i")), key
        assert text(pa) == text(pb)
    assert paragraphs(b)[1].pp.get("keepNext") is True
    # the style's stop at 72 pt is cleared by the style based on it: it is not written
    tabs = paragraphs(a)[0].pp["tabs"]
    cleared = {pos for pos, kind, _ in tabs if kind == "clear"}
    assert [t[0] for t in paragraphs(b)[0].pp["tabs"]] == [pos for pos, kind, _ in tabs if pos not in cleared] == [144.0]


def test_the_header_distance_is_the_page_margin_and_the_text_starts_at_words_top_margin(tmp_path):
    section = ('<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>'
               '<w:pgMar w:top="2000" w:right="1300" w:bottom="1800" w:left="1700" w:header="600" w:footer="500"/></w:sectPr>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
            '</Relationships>')
    header = ('<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
              '<w:p><w:r><w:t>Head</w:t></w:r></w:p></w:hdr>')
    a, b = both(tmp_path, para("Body"), section, {"word/_rels/document.xml.rels": rels, "word/header1.xml": header})
    sa, sb = a.final_section, b.final_section
    for key in ("page_width", "page_height", "top", "bottom", "left", "right", "header"):
        assert getattr(sb, key) == pytest.approx(getattr(sa, key)), key
    assert text(sb.headers["default"][0]) == "Head"


def test_table_spans_and_merged_cells_come_back(tmp_path):
    def cell(t: str, pr: str = "") -> str:
        return f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{pr}</w:tcPr>{para(t)}</w:tc>'
    tbl = ('<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>'
           '<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
           f'<w:tr>{cell("A", RESTART)}{cell("B", SPAN2)}</w:tr>'
           f'<w:tr>{cell("", "<w:vMerge/>")}{cell("C")}{cell("D")}</w:tr></w:tbl>')
    a, b = both(tmp_path, tbl + para("after"))
    ta = next(x for x in a.blocks if isinstance(x, Table))
    tb = next(x for x in b.blocks if isinstance(x, Table))
    assert [round(w) for w in tb.grid] == [round(w) for w in ta.grid]
    shape = [[(c.span, c.vmerge) for c in r.cells] for r in tb.rows]
    assert shape == [[(1, "restart"), (2, None)], [(1, "continue"), (1, None), (1, None)]]
    assert text(tb.rows[0].cells[0].blocks[0]) == "A" and text(tb.rows[1].cells[2].blocks[0]) == "D"


def test_a_notes_own_mark_is_not_written_twice(tmp_path):
    notes = ('<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
             '<w:footnote w:id="5"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> The note.</w:t></w:r></w:p>'
             '</w:footnote></w:footnotes>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
            '</Relationships>')
    body = '<w:p><w:r><w:t>See</w:t></w:r><w:r><w:footnoteReference w:id="5"/></w:r></w:p>'
    a, b = both(tmp_path, body, extra={"word/_rels/document.xml.rels": rels, "word/footnotes.xml": notes})
    na = text(next(iter(a.footnotes.values()))[0])
    nb = text(next(iter(b.footnotes.values()))[0])
    assert na == "1 The note." and nb == na


def test_spaces_tabs_and_breaks_are_kept_as_they_are(tmp_path):
    body = ('<w:p><w:r><w:t xml:space="preserve"> lead   three  two</w:t></w:r><w:r><w:tab/><w:t>x</w:t>'
            '<w:br/><w:t>y</w:t><w:br w:type="page"/><w:t>z</w:t></w:r></w:p>')
    _a, b = both(tmp_path, body)
    pb = paragraphs(b)
    assert text(pb[0]) == " lead   three  two\tx" + "y" and any(i.kind == "br" for i in pb[0].items)
    assert text(pb[1]) == "z" and pb[1].pp.get("pageBreakBefore") is True


def test_a_list_label_is_a_list_label_showing_the_text_word_numbered(tmp_path):
    body = para("First", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + \
        para("Inner", '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>') + \
        para("Dash", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    a, b = both(tmp_path, body)
    assert [text(p) for p in paragraphs(b)] == ["First", "Inner", "Dash"]
    assert [p.label.text for p in paragraphs(b)] == [p.label.text for p in paragraphs(a)] == ["1.", "(a)", "2."]
    assert [p.pp["ind_left"] for p in paragraphs(b)] == [p.pp["ind_left"] for p in paragraphs(a)]
    with zipfile.ZipFile(tmp_path / "a.odt") as z:
        content = z.read("content.xml").decode()
    assert content.count("<text:list ") == 3 and content.count("<text:list>") == 1  # the second paragraph one deeper


def test_the_package_is_an_opendocument_text(tmp_path):
    _a, _b = both(tmp_path, para("x"))
    with zipfile.ZipFile(tmp_path / "a.odt") as z:
        infos = z.infolist()
        assert infos[0].filename == "mimetype" and infos[0].compress_type == zipfile.ZIP_STORED
        assert z.read("mimetype") == odtwrite.MIME.encode()
        listed = {e.get("{urn:oasis:names:tc:opendocument:xmlns:manifest:1.0}full-path")
                  for e in ET.fromstring(z.read("META-INF/manifest.xml"))}
        assert {"/", "content.xml", "styles.xml", "settings.xml", "meta.xml"} <= listed
        for name in ("content.xml", "styles.xml", "settings.xml", "meta.xml"):
            ET.fromstring(z.read(name))


def test_a_kind_it_does_not_write_is_refused(tmp_path):
    src = write_docx(tmp_path / "a.docx", para("x"))
    with pytest.raises(OfficeportError):
        officeport.write_document(src, tmp_path / "a.xyz")


def test_a_span_names_what_its_paragraph_mark_sets_and_the_run_does_not(tmp_path):
    # the mark is bold and 15 pt; the run is neither: in ODF a span would inherit them from its paragraph
    body = '<w:p><w:pPr><w:rPr><w:b/><w:sz w:val="30"/></w:rPr></w:pPr><w:r><w:t>plain</w:t></w:r></w:p>'
    a, b = both(tmp_path, body)
    ra, rb = paragraphs(a)[0].items[0].rp, paragraphs(b)[0].items[0].rp
    assert not ra.get("b") and not rb.get("b")
    assert rb.get("sz", 10.0) == ra.get("sz", 10.0) == 12.0


def test_east_asian_spacing_stays_on_unless_the_paragraph_turns_it_off(tmp_path):
    body = para("on") + para("off", '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>')
    _a, b = both(tmp_path, body)
    assert [p.pp.get("autoSpaceDE") for p in paragraphs(b)] == [True, False]


def test_a_page_break_that_ends_a_paragraph_starts_the_next_block_on_a_new_page(tmp_path):
    body = '<w:p><w:r><w:t>one</w:t><w:br w:type="page"/></w:r></w:p>' + para("two")
    _a, b = both(tmp_path, body)
    assert [text(p) for p in paragraphs(b)] == ["one", "two"]
    assert paragraphs(b)[1].pp.get("pageBreakBefore") is True


def test_a_continuous_section_goes_on_in_the_same_page(tmp_path):
    first = ('<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
             'w:left="1440" w:header="708" w:footer="708"/></w:sectPr>')
    second = ('<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" '
              'w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708"/></w:sectPr>')
    body = para("one", first) + para("two")
    src = write_docx(tmp_path / "a.docx", body, second)
    officeport.write_document(src, tmp_path / "a.odt")
    assert officeport.convert(tmp_path / "a.odt")["pages"] == officeport.convert(src)["pages"] == 1


def test_line_numbers_only_where_word_numbers_lines(tmp_path):
    numbered = ('<w:sectPr><w:type w:val="continuous"/><w:lnNumType w:countBy="1" w:distance="360"/>'
                '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
                'w:header="708" w:footer="708"/></w:sectPr>')
    body = para("plain", '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" '
                         'w:bottom="1440" w:left="1440" w:header="708" w:footer="708"/></w:sectPr>') + para("counted")
    src = write_docx(tmp_path / "a.docx", body, numbered)
    officeport.write_document(src, tmp_path / "a.odt")
    b = odt.read(tmp_path / "a.odt")
    assert b.final_section.line_numbers is not None
    assert [bool(p.pp.get("no_line_numbers")) for p in paragraphs(b)] == [True, False]


# --- Word documents written from the model (docxwrite): .docx -> .odt -> .docx comes back as it was ------------


def chain(tmp_path, body: str, extra: dict | None = None):
    src = write_docx(tmp_path / "a.docx", body, extra=extra)
    officeport.write_document(src, tmp_path / "b.odt")
    officeport.write_document(tmp_path / "b.odt", tmp_path / "c.docx")
    return docx.read(src), docx.read(tmp_path / "c.docx")


def test_paragraphs_runs_and_lists_come_back_through_odt_and_docx(tmp_path):
    body = para("One", '<w:pStyle w:val="Child"/><w:spacing w:before="120" w:line="360" w:lineRule="exact"/>',
                '<w:color w:val="336699"/><w:u w:val="single"/>') + \
        para("First", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + \
        para("Inner", '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>')
    a, c = chain(tmp_path, body)
    for pa, pc in zip(paragraphs(a), paragraphs(c), strict=True):
        assert text(pa) == text(pc)
        for key in ("ind_left", "ind_first", "sp_before", "line", "line_rule", "jc"):
            assert pc.pp.get(key, 0.0) == pytest.approx(pa.pp.get(key, 0.0)) or (key == "jc" and pc.pp.get(key) in (None, "left")), key
        assert (pc.label.text if pc.label else None) == (pa.label.text if pa.label else None)
        ra, rc = pa.items[0].rp, pc.items[0].rp
        assert (ra.get("color"), bool(ra.get("u")), bool(ra.get("i")), ra.get("sz")) == \
            (rc.get("color"), bool(rc.get("u")), bool(rc.get("i")), rc.get("sz"))


def test_a_notes_own_mark_comes_back_once_through_odt_and_docx(tmp_path):
    notes = ('<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
             '<w:footnote w:id="5"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> The note.</w:t></w:r></w:p>'
             '</w:footnote></w:footnotes>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
            '</Relationships>')
    body = '<w:p><w:r><w:t>See</w:t></w:r><w:r><w:footnoteReference w:id="5"/></w:r></w:p>'
    a, c = chain(tmp_path, body, {"word/_rels/document.xml.rels": rels, "word/footnotes.xml": notes})
    assert [text(n[0]) for n in c.footnotes.values()] == [text(n[0]) for n in a.footnotes.values()] == ["1 The note."]


def test_table_spans_and_merges_come_back_through_odt_and_docx(tmp_path):
    def cell(t: str, pr: str = "") -> str:
        return f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{pr}</w:tcPr>{para(t)}</w:tc>'
    tbl = ('<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>'
           '<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
           f'<w:tr>{cell("A", RESTART)}{cell("B", SPAN2)}</w:tr>'
           f'<w:tr>{cell("", "<w:vMerge/>")}{cell("C")}{cell("D")}</w:tr></w:tbl>')
    _a, c = chain(tmp_path, tbl + para("after"))
    t = next(x for x in c.blocks if isinstance(x, Table))
    assert [[(x.span, x.vmerge) for x in r.cells] for r in t.rows] == [[(1, "restart"), (2, None)],
                                                                      [(1, "continue"), (1, None), (1, None)]]


def test_the_word_package_has_its_required_parts_and_every_relationship_resolves(tmp_path):
    chain(tmp_path, para("x"))
    with zipfile.ZipFile(tmp_path / "c.docx") as z:
        names = set(z.namelist())
        types = z.read("[Content_Types].xml").decode()
        assert 'PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"' in types
        root = ET.fromstring(z.read("_rels/.rels"))
        assert [r.get("Target") for r in root] == ["word/document.xml"]
        rels = ET.fromstring(z.read("word/_rels/document.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels}
        assert all("word/" + t in names for t in targets.values())
        used = set(re.findall(r'r:(?:id|embed)="([^"]+)"', z.read("word/document.xml").decode()))
        assert used <= set(targets)
        for name in names:
            if name.endswith((".xml", ".rels")):
                ET.fromstring(z.read(name))
