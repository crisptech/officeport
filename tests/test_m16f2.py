"""M16 16f-2: Word 97-2003 documents written as .docx and Excel 97-2003 workbooks written as .xlsx (write_document and
write_workbook), on files made by docmake.py and xlsmake.py (written from the specs, independent of the readers)."""

from __future__ import annotations

import zipfile

import pytest
from docmake import DocMake, sprm
from xlsmake import XlsMake, colinfo, font, formula_string, label, number, xf

import officeport
from officeport import docx as word_docx
from officeport.errors import OfficeportError
from officeport.model import Paragraph
from officeport.sheet import read as read_sheet


def make_doc(tmp_path, name: str = "t.doc"):
    d = DocMake()
    d.para("Bold then plain", papx=sprm(0x2403, b"\x01"), runs=[(4, sprm(0x0835, b"\x01"))])
    d.para("Second paragraph")
    return d.write(tmp_path / name)


def make_xls(tmp_path, name: str = "t.xls"):
    m = XlsMake()
    m.fonts = [font("Arial", 10)] * 4 + [font("Arial", 10, bold=True)]
    m.xfs[15] = xf(ifnt=0)
    m.xfs.append(xf(ifnt=5))  # 16: bold
    m.sheet("Data", [colinfo(0, 0, 30 * 256), label(0, 0, m.s("Region")), label(0, 1, m.s("Total"), ixfe=16),
                     number(1, 1, 2.5), *formula_string(2, 0, "made by a formula")])
    m.sheet("Second", [label(0, 0, m.s("other sheet"))])
    m.write(tmp_path / name)
    return tmp_path / name


def text(p: Paragraph) -> str:
    return "".join(i.text for i in p.items if i.kind == "t")


def test_a_doc_is_written_as_a_docx_that_reads_back_with_its_text_runs_and_alignment(tmp_path):
    report = officeport.write_document(make_doc(tmp_path), tmp_path / "a.docx")
    assert isinstance(report["not_written"], dict)
    doc = word_docx.read(tmp_path / "a.docx")
    paras = [b for b in doc.blocks if isinstance(b, Paragraph)]
    assert [text(p) for p in paras] == ["Bold then plain", "Second paragraph"]
    assert paras[0].pp["jc"] == "center"
    assert paras[0].items[0].text == "Bold" and paras[0].items[0].rp.get("b")
    assert not paras[0].items[1].rp.get("b")


def test_a_dot_template_is_written_as_a_docx_too(tmp_path):
    officeport.write_document(make_doc(tmp_path, "t.dot"), tmp_path / "a.docx")
    with zipfile.ZipFile(tmp_path / "a.docx") as z:
        assert "word/document.xml" in z.namelist()
    assert word_docx.read(tmp_path / "a.docx").blocks


def test_the_target_kind_comes_from_its_name_or_from_into_and_a_doc_goes_to_odt_and_rtf_as_well(tmp_path):
    src = make_doc(tmp_path)
    officeport.write_document(src, tmp_path / "noext", into="docx")
    assert zipfile.is_zipfile(tmp_path / "noext")
    officeport.write_document(src, tmp_path / "a.odt")
    assert zipfile.ZipFile(tmp_path / "a.odt").namelist()[0] == "mimetype"
    officeport.write_document(src, tmp_path / "a.rtf")
    assert (tmp_path / "a.rtf").read_bytes().startswith(b"{\\rtf")
    with pytest.raises(OfficeportError, match="does not write"):
        officeport.write_document(src, tmp_path / "a.doc")


def test_the_docx_made_from_a_doc_lays_out_as_pages(tmp_path):
    officeport.write_document(make_doc(tmp_path), tmp_path / "a.docx")
    assert officeport.convert(tmp_path / "a.docx", tmp_path / "a.pdf")["pages"] == 1


def test_an_encrypted_or_damaged_doc_is_refused_not_written(tmp_path):
    d = DocMake()
    d.encrypted = True
    d.para("x")
    with pytest.raises(OfficeportError):
        officeport.write_document(d.write(tmp_path / "e.doc"), tmp_path / "e.docx")
    (tmp_path / "cut.doc").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100)
    with pytest.raises(OfficeportError):
        officeport.write_document(tmp_path / "cut.doc", tmp_path / "cut.docx")


def test_an_xls_is_written_as_an_xlsx_with_values_styles_widths_and_every_sheet(tmp_path):
    report = officeport.write_workbook(make_xls(tmp_path), tmp_path / "a.xlsx")
    assert report["sheets"] == 2
    assert not [k for k in report["not_written"] if k.startswith("Formulas kept as their values")]  # its formula is read
    wb = read_sheet(tmp_path / "a.xlsx")
    assert [s.name for s in wb.sheets] == ["Data", "Second"]
    s = wb.sheets[0]
    assert s.cell(0, 0).value == "Region" and s.cell(1, 1).value == 2.5
    assert wb.styles[s.cell(0, 1).style].font.bold and not wb.styles[s.cell(0, 0).style].font.bold
    assert abs(s.col_widths[0] - read_sheet(tmp_path / "t.xls").sheets[0].col_widths[0]) < 0.5
    assert wb.sheets[1].cell(0, 0).value == "other sheet"
    assert s.cell(2, 0).value == "made by a formula"


def test_an_xlt_template_is_written_too_and_the_kind_can_be_told(tmp_path):
    src = make_xls(tmp_path, "t.xlt")
    officeport.write_workbook(src, tmp_path / "a.xlsx")
    assert read_sheet(tmp_path / "a.xlsx").sheets[0].cell(0, 0).value == "Region"
    other = make_xls(tmp_path, "t.bin")
    officeport.write_workbook(other, tmp_path / "b.xlsx", kind="xls")
    assert read_sheet(tmp_path / "b.xlsx").sheets[0].cell(0, 0).value == "Region"


def test_the_workbook_target_kind_comes_from_its_name_or_into_and_others_are_refused(tmp_path):
    src = make_xls(tmp_path)
    officeport.write_workbook(src, tmp_path / "noext", into="xlsx")
    assert zipfile.is_zipfile(tmp_path / "noext")
    officeport.write_workbook(src, tmp_path / "a.csv")
    assert (tmp_path / "a.csv").read_text(encoding="utf-8-sig").splitlines()[0].startswith("Region,Total")
    with pytest.raises(OfficeportError, match="does not write .xls spreadsheets"):
        officeport.write_workbook(src, tmp_path / "a.xls")
    assert not (tmp_path / "a.xls").exists()


def test_an_encrypted_or_damaged_xls_is_refused_with_no_file_left(tmp_path):
    m = XlsMake()
    m.encrypted = True
    m.sheet("S", [])
    m.write(tmp_path / "e.xls")
    with pytest.raises(OfficeportError, match="encrypted"):
        officeport.write_workbook(tmp_path / "e.xls", tmp_path / "e.xlsx")
    (tmp_path / "cut.xls").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100)
    with pytest.raises(OfficeportError):
        officeport.write_workbook(tmp_path / "cut.xls", tmp_path / "cut.xlsx")
    assert not (tmp_path / "e.xlsx").exists() and not (tmp_path / "cut.xlsx").exists()


def test_the_xlsx_made_from_an_xls_prints_with_the_pages_the_xls_does(tmp_path):
    src = make_xls(tmp_path)
    officeport.write_workbook(src, tmp_path / "a.xlsx")
    assert (officeport.convert(tmp_path / "a.xlsx", tmp_path / "a.pdf")["pages"]
            == officeport.convert(src, tmp_path / "b.pdf")["pages"])
