"""The command line writes what the output's name says, or nothing, and no call writes over the file it reads."""

from __future__ import annotations

import zipfile

import pytest
from fixtures import para, write_docx

import officeport
from officeport.__main__ import main
from officeport.errors import OfficeportError


def start(path) -> bytes:
    return path.read_bytes()[:5]


@pytest.fixture
def letter(tmp_path):
    return write_docx(tmp_path / "letter.docx", para("Dear reader"))


@pytest.fixture
def book(tmp_path):
    path = tmp_path / "book.csv"
    path.write_text("name,price\npen,2\n", encoding="utf-8")
    return path


def test_the_outputs_name_says_what_is_written(tmp_path, letter, book):
    out = {name: tmp_path / name for name in ("a.pdf", "a.docx", "a.odt", "a.rtf", "a.txt", "a.html", "b.pdf", "b.xlsx",
                                              "b.ods", "b.tsv")}
    for name, path in out.items():
        assert main([str(letter if name[0] == "a" else book), str(path)]) == 0, name
    assert start(out["a.pdf"]) == start(out["b.pdf"]) == b"%PDF-"
    assert "word/document.xml" in zipfile.ZipFile(out["a.docx"]).namelist()
    assert "xl/workbook.xml" in zipfile.ZipFile(out["b.xlsx"]).namelist()
    assert zipfile.ZipFile(out["a.odt"]).read("mimetype") == b"application/vnd.oasis.opendocument.text"
    assert zipfile.ZipFile(out["b.ods"]).read("mimetype") == b"application/vnd.oasis.opendocument.spreadsheet"
    assert start(out["a.rtf"]) == b"{\\rtf"
    assert "Dear reader" in out["a.txt"].read_text(encoding="utf-8")
    assert "Dear reader" in out["a.html"].read_text(encoding="utf-8")
    assert "pen\t2" in out["b.tsv"].read_text(encoding="utf-8-sig")


@pytest.mark.parametrize("name", ["a.xlsx", "a.pptx", "a.png", "a"])
def test_a_kind_it_cannot_write_is_refused(tmp_path, letter, capsys, name):
    assert main([str(letter), str(tmp_path / name)]) == 1
    said = capsys.readouterr().err
    assert ".pdf" in said and ".odt" in said  # what it can write instead
    assert not (tmp_path / name).exists()


def test_a_mistyped_option_is_no_file_name(tmp_path, letter, capsys, monkeypatch):
    monkeypatch.chdir(tmp_path)
    assert main([str(letter), "--reprot"]) == 2
    assert "--reprot" in capsys.readouterr().err
    assert [p.name for p in tmp_path.iterdir()] == ["letter.docx"]


def test_a_folder_that_is_not_there_is_an_error_not_a_traceback(tmp_path, letter, capsys):
    assert main([str(letter), str(tmp_path / "none" / "a.pdf")]) == 1
    assert capsys.readouterr().err.startswith("officeport: ")


def test_no_call_writes_over_the_file_it_reads(tmp_path, letter, book, monkeypatch):
    from officeport import sheet

    monkeypatch.chdir(tmp_path)
    calls = [(letter, lambda to: officeport.convert(letter, to)), (letter, lambda to: officeport.write_document(letter, to)),
             (letter, lambda to: officeport.to_docx(letter, to)), (book, lambda to: officeport.convert(book, to)),
             (book, lambda to: officeport.write_workbook(book, to)),
             (book, lambda to: officeport.convert_workbook(sheet.read(book, "csv"), to, book, "csv")),
             (letter, lambda to: officeport.to_pptx(letter, to)), (letter, lambda to: officeport.to_xlsx(letter, to)),
             (letter, lambda to: officeport.write_slides(letter, to, "pptx", "odp")),
             (letter, lambda to: officeport.convert_slides(letter, to, "pptx"))]
    for number, (source, call) in enumerate(calls):
        before = source.read_bytes()
        for same in (source, source.name, tmp_path / "." / source.name.upper()):
            if not (tmp_path / same).exists():
                continue  # upper case names another file where the file system tells them apart
            with pytest.raises(OfficeportError, match="same file"):
                call(same)
            assert source.read_bytes() == before, number
    assert main([str(letter), str(letter)]) == 1
    officeport.convert(letter, tmp_path / "new.pdf")  # control: another name works, also over an older output
    officeport.convert(letter, tmp_path / "new.pdf")


@pytest.mark.parametrize("ending", ["wp5", "w51"])
def test_the_older_wordperfect_endings_are_wordperfect(tmp_path, ending):
    path = tmp_path / f"a.{ending}"
    path.write_bytes(b"not one")
    for call in (officeport.read_document, officeport.convert):
        with pytest.raises(OfficeportError) as by_name:
            call(path)
        with pytest.raises(OfficeportError) as as_wpd:
            call(path, kind="wpd")
        assert str(by_name.value) == str(as_wpd.value)
