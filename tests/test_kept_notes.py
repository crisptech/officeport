"""Comments on cells are read from .xlsx (threaded ones as plain text), .xls and .ods and written to .xlsx and .ods."""

from __future__ import annotations

import io
import struct
import zipfile
from xml.etree import ElementTree as ET

import openpyxl
import pytest
from openpyxl.comments import Comment
from test_m16f_xls import book
from test_xls_drawings import words
from xlsmake import XlsMake, label, rec, ustr
from xlsxcheck import check

import officeport
from officeport.sheet import notes, ods, xlsx
from officeport.sheet.model import Font, Note

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def source(tmp_path, comments=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"], ws["B1"] = "one", 2
    if comments:
        ws["A1"].comment = Comment("first line\nsecond <line> & more", "Ann <A>")
        ws["D7"].comment = Comment("on an empty cell", "Bob")
    p = tmp_path / "in.xlsx"
    wb.save(p)
    return p


def rewrite(path, out, changes: dict):
    """A package with parts replaced, added (name -> bytes) or dropped (name -> None)."""
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(out, "w") as w:
        for name in z.namelist():
            if name not in changes:
                w.writestr(name, z.read(name))
        for name, data in changes.items():
            if data is not None:
                w.writestr(name, data)
    return out


def said(wb, i=0):
    return {at: (n.text, n.author, n.shown) for at, n in wb.sheets[i].notes.items()}


WANT = {(0, 0): ("first line\nsecond <line> & more", "Ann <A>", False), (6, 3): ("on an empty cell", "Bob", False)}


def test_read_and_written_to_xlsx(tmp_path):
    wb = officeport.sheet.read(source(tmp_path))
    assert said(wb) == WANT
    assert not wb.lost
    out = tmp_path / "out.xlsx"
    officeport.sheet.write(wb, out)
    assert not wb.lost
    assert check(out) == []
    back = openpyxl.load_workbook(out)["Data"]
    assert back["A1"].comment.text == WANT[(0, 0)][0] and back["A1"].comment.author == "Ann <A>"
    assert back["D7"].comment.text == "on an empty cell" and back["B1"].comment is None
    assert said(officeport.sheet.read(out)) == WANT
    with zipfile.ZipFile(out) as z:
        vml = z.read("xl/drawings/vmlDrawing1.vml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert vml.count('ObjectType="Note"') == 2 and "<x:Row>6</x:Row><x:Column>3</x:Column>" in vml
    assert "visibility:hidden" in vml and "<x:Visible/>" not in vml
    assert "<legacyDrawing r:id=" in sheet


def test_read_and_written_to_ods(tmp_path):
    wb = officeport.sheet.read(source(tmp_path))
    out = tmp_path / "out.ods"
    officeport.sheet.write(wb, out)
    assert not wb.lost
    back = officeport.sheet.read(out)
    assert said(back) == WANT and not back.lost
    assert back.sheets[0].cell(0, 0).value == "one"
    assert back.sheets[0].cell(6, 3) is None  # the comment alone does not make a cell
    with zipfile.ZipFile(out) as z:
        content = z.read("content.xml").decode()
    ET.fromstring(content)
    assert content.index("<office:annotation") < content.index("<text:p>one</text:p>")


def test_a_workbook_without_comments_has_none_of_their_parts(tmp_path):
    wb = officeport.sheet.read(source(tmp_path, comments=False))
    assert said(wb) == {}
    for name in ("out.xlsx", "out.ods", "out.csv"):
        officeport.sheet.write(wb, tmp_path / name)
    assert not wb.lost
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        assert not any("comments" in n or "vml" in n for n in z.namelist())
        assert "vml" not in z.read("[Content_Types].xml").decode()
        assert "legacyDrawing" not in z.read("xl/worksheets/sheet1.xml").decode()
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        assert "annotation" not in z.read("content.xml").decode()


def test_pages_and_csv_name_them(tmp_path):
    p = source(tmp_path)
    assert officeport.convert(p, tmp_path / "o.pdf")["unsupported"]["Comments left out"] == 2
    report = officeport.write_workbook(p, tmp_path / "o.csv")
    assert report["not_written"]["Comments left out"] == 2
    assert officeport.write_workbook(p, tmp_path / "o.xlsx")["not_written"] == {}
    plain = source(tmp_path, comments=False)
    assert "Comments left out" not in officeport.convert(plain, tmp_path / "o.pdf")["unsupported"]


def test_comments_of_two_sheets_stay_on_their_own(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"].comment = Comment("first sheet", "a")
    wb.create_sheet("Empty")["A1"] = 1
    wb.create_sheet("Third")["C3"].comment = Comment("third sheet", "a")
    wb.save(tmp_path / "in.xlsx")
    got = officeport.sheet.read(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    officeport.sheet.write(got, out)
    assert check(out) == []
    back = openpyxl.load_workbook(out)
    assert back.worksheets[0]["A1"].comment.text == "first sheet"
    assert back.worksheets[1]["A1"].comment is None
    assert back["Third"]["C3"].comment.text == "third sheet"
    with zipfile.ZipFile(out) as z:
        a, b = z.read("xl/drawings/vmlDrawing1.vml").decode(), z.read("xl/drawings/vmlDrawing3.vml").decode()
    assert '_x0000_s1025"' in a and '_x0000_s3073"' in b and 'data="3"' in b


RICH = (f'<comments xmlns="{NS}"><authors><author>Ann</author></authors><commentList><comment ref="A1" authorId="0"><text>'
        '<r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t>Ann:</t></r><r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr>'
        '<t xml:space="preserve"> do it</t></r><rPh sb="0" eb="1"><t>sounds</t></rPh></text></comment></commentList></comments>')


def test_runs_are_kept(tmp_path):
    p = rewrite(source(tmp_path), tmp_path / "rich.xlsx", {"xl/comments/comment1.xml": RICH.encode()})
    wb = officeport.sheet.read(p)
    note = wb.sheets[0].notes[(0, 0)]
    assert note.text == "Ann: do it"
    assert [(t, f.bold, f.name) for t, f in note.runs] == [("Ann:", True, "Tahoma"), (" do it", False, "Tahoma")]
    for name in ("out.xlsx", "out.ods"):
        officeport.sheet.write(wb, tmp_path / name)
        back = officeport.sheet.read(tmp_path / name).sheets[0].notes[(0, 0)]
        assert [(t, bool(f and f.bold)) for t, f in back.runs] == [("Ann:", True), (" do it", False)], name
    assert openpyxl.load_workbook(tmp_path / "out.xlsx").active["A1"].comment.text == "Ann: do it"
    # runs that no longer make the text are not written
    wb.sheets[0].notes[(0, 0)] = Note("changed", "Ann", note.runs)
    for name in ("out.xlsx", "out.ods"):
        officeport.sheet.write(wb, tmp_path / name)
        back = officeport.sheet.read(tmp_path / name).sheets[0].notes[(0, 0)]
        assert (back.text, back.runs) == ("changed", None), name


def threaded(tmp_path, legacy: bool):
    ns = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
    people = f'<personList xmlns="{ns}"><person id="p1" displayName="Carl"/><person id="p2" displayName="Dana"/></personList>'
    thread = (f'<ThreadedComments xmlns="{ns}"><threadedComment ref="A1" personId="p1" id="a"><text>Why?</text></threadedComment>'
              '<threadedComment ref="A1" personId="p2" id="b" parentId="a"><text>Because.</text></threadedComment></ThreadedComments>')
    src = source(tmp_path)
    with zipfile.ZipFile(src) as z:
        rels = z.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
    rels = rels.replace("</Relationships>", '<Relationship Id="rIdT" Type="http://schemas.microsoft.com/office/2017/10/relationships/'
                        'threadedComment" Target="/xl/threadedComments/threadedComment1.xml"/></Relationships>')
    changes = {"xl/worksheets/_rels/sheet1.xml.rels": rels.encode(), "xl/persons/person.xml": people.encode(),
               "xl/threadedComments/threadedComment1.xml": thread.encode()}
    if not legacy:
        changes["xl/comments/comment1.xml"] = None
    return rewrite(src, tmp_path / "t.xlsx", changes)


def test_a_thread_alone_becomes_one_plain_comment(tmp_path):
    wb = officeport.sheet.read(threaded(tmp_path, legacy=False))
    assert said(wb) == {(0, 0): ("Why?\nDana: Because.", "Carl", False)}
    assert wb.lost[notes.THREADS] == 1


def test_beside_a_thread_the_plain_comment_stays(tmp_path):
    wb = officeport.sheet.read(threaded(tmp_path, legacy=True))
    assert said(wb) == WANT
    assert wb.lost[notes.THREADS] == 1


def with_vml(tmp_path, body: str, comments=True):
    src = source(tmp_path)
    with zipfile.ZipFile(src) as z:
        name = next(n for n in z.namelist() if n.endswith(".vml"))
    changes = {name: f'<xml xmlns:x="urn:schemas-microsoft-com:office:excel">{body}</xml>'.encode()}
    return rewrite(src, tmp_path / "v.xlsx", changes)


def data(kind: str, row: int, col: int, more: str = "") -> str:
    return f'<x:ClientData ObjectType="{kind}"><x:Row>{row}</x:Row><x:Column>{col}</x:Column>{more}</x:ClientData>'


def test_a_shown_comment_stays_shown_and_controls_are_named(tmp_path):
    body = data("Note", 0, 0, "<x:Visible/>") + data("Note", 6, 3) + data("Button", 2, 2, "<x:Visible/>")
    wb = officeport.sheet.read(with_vml(tmp_path, body))
    assert [n.shown for _at, n in sorted(wb.sheets[0].notes.items())] == [True, False]
    assert dict(wb.lost) == {notes.CONTROLS: 1}
    for name in ("out.xlsx", "out.ods"):
        officeport.sheet.write(wb, tmp_path / name)
        back = officeport.sheet.read(tmp_path / name)
        assert [n.shown for _at, n in sorted(back.sheets[0].notes.items())] == [True, False], name
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        vml = z.read("xl/drawings/vmlDrawing1.vml").decode()
    assert vml.count("<x:Visible/>") == 1 and "visibility:visible" in vml


def test_damaged_comment_parts_do_not_raise(tmp_path):
    src = source(tmp_path)
    for body in (b"<comments", f'<comments xmlns="{NS}"><commentList><comment ref="ZZZZ0"><text/></comment></commentList></comments>'.encode()):
        wb = officeport.sheet.read(rewrite(src, tmp_path / "d.xlsx", {"xl/comments/comment1.xml": body}))
        assert said(wb) == {} and wb.lost["Comments left out"] >= 1


def test_no_more_comments_than_the_cap(tmp_path, monkeypatch):
    monkeypatch.setattr(notes, "MAX_NOTES", 1)
    wb = officeport.sheet.read(source(tmp_path))
    assert len(wb.sheets[0].notes) == 1 and wb.lost["Comments left out"] == 1


def test_a_long_comment_is_cut_and_named(tmp_path):
    wb = xlsx.read(source(tmp_path))
    notes.add(wb, wb.sheets[0], 3, 3, Note("x" * 40000, "a"))
    assert len(wb.sheets[0].notes[(3, 3)].text) == 32767
    assert wb.lost["Comments longer than a cell holds cut short"] == 1


def test_xlsb_names_the_comments_it_cannot_read(tmp_path):
    import xlsbmake

    p = tmp_path / "b.xlsb"
    xlsbmake.write(openpyxl.load_workbook(source(tmp_path)), p)
    assert "Comments left out" not in officeport.sheet.read(p).lost
    with zipfile.ZipFile(p) as z:
        sheet = next(n for n in z.namelist() if n.startswith("xl/worksheets/") and n.endswith(".bin"))
    base = sheet.rsplit("/", 1)
    rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.bin"/></Relationships>')
    out = rewrite(p, tmp_path / "c.xlsb", {f"{base[0]}/_rels/{base[1]}.rels": rels.encode(), "xl/comments1.bin": b"\x7f\xff"})
    assert officeport.sheet.read(out).lost["Comments left out"] == 1


# ---- .xls

def noted(row: int, col: int, ident: int, author: str, flags: int = 0) -> bytes:
    return rec(0x001C, struct.pack("<HHHH", row, col, flags, ident) + ustr(author) + b"\0")


def obj(ident: int, kind: int = 0x19) -> bytes:
    return rec(0x005D, struct.pack("<HHHHH", 0x15, 0x12, kind, ident, 0) + b"\0" * 16)


def test_xls_comments(tmp_path):
    m = XlsMake()
    bold = m.add_font(__import__("xlsmake").font(bold=True))
    m.sheet("Data", [label(0, 0, m.s("x")), obj(7), words("Ann:\nfix it", ((0, bold), (4, 0))), obj(8), words("shown one"),
                     noted(0, 0, 7, "Ann"), noted(4, 2, 8, "Bob", flags=2), noted(5, 5, 99, "nobody")])
    wb = book(tmp_path, m)
    assert said(wb) == {(0, 0): ("Ann:\nfix it", "Ann", False), (4, 2): ("shown one", "Bob", True)}
    assert wb.lost["Comments left out"] == 1  # the one whose text is nowhere
    assert [(t, bool(f and f.bold)) for t, f in wb.sheets[0].notes[(0, 0)].runs] == [("Ann:", True), ("\nfix it", False)]


def test_an_xls_text_box_is_no_comment(tmp_path):
    m = XlsMake()
    m.sheet("Data", [label(0, 0, m.s("x")), obj(7, kind=6), words("a text box"), noted(0, 0, 7, "Ann")])
    wb = book(tmp_path, m)
    assert said(wb) == {} and wb.lost["Comments left out"] == 1


# ---- .ods as others write it

ODS = ('<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
       'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
       'xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/"><office:body><office:spreadsheet>'
       '<table:table table:name="S">{rows}</table:table></office:spreadsheet></office:body></office:document-content>')


def made(tmp_path, rows: str):
    p = tmp_path / "h.ods"
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("mimetype", ods.MIME)
        z.writestr("content.xml", ODS.format(rows=rows))
    return ods.read(p)


def test_a_link_in_a_comment_is_not_the_cells_and_repeats_are_bounded(tmp_path):
    a = ('<office:annotation office:display="true"><dc:creator>Eve</dc:creator><text:list><text:list-item><text:p>'
         '<text:a xlink:href="http://x.invalid/">see</text:a></text:p></text:list-item></text:list></office:annotation>')
    wb = made(tmp_path, f'<table:table-row><table:table-cell office:value-type="string">{a}<text:p>v</text:p></table:table-cell>'
              '</table:table-row>'
              f'<table:table-row table:number-rows-repeated="100000"><table:table-cell table:number-columns-repeated="3">{a}'
              '</table:table-cell></table:table-row>')
    assert wb.sheets[0].links == []
    assert wb.sheets[0].notes[(0, 0)].text == "see" and wb.sheets[0].notes[(0, 0)].shown
    assert wb.sheets[0].cell(0, 0).value == "v"
    assert len(wb.sheets[0].notes) == 1 + 64 * 3


def test_a_comment_in_a_covered_and_in_a_far_cell_is_written(tmp_path):
    wb = officeport.sheet.read(source(tmp_path))
    s = wb.sheets[0]
    s.merges.append((0, 0, 1, 2))
    notes.add(wb, s, 1, 1, Note("under the merge", "m"))
    notes.add(wb, s, 5000, 200, Note("far away", "f"))
    s.rich.clear()
    assert Font() is not None
    for name in ("out.ods", "out.xlsx"):
        officeport.sheet.write(wb, tmp_path / name)
        back = officeport.sheet.read(tmp_path / name)
        assert said(back) == {**WANT, (1, 1): ("under the merge", "m", False), (5000, 200): ("far away", "f", False)}, name


@pytest.mark.parametrize("kind", ["xlsx", "ods"])
def test_written_twice_the_same(tmp_path, kind):
    wb = officeport.sheet.read(source(tmp_path))
    officeport.sheet.write(wb, tmp_path / f"a.{kind}")
    officeport.sheet.write(officeport.sheet.read(tmp_path / f"a.{kind}"), tmp_path / f"b.{kind}")
    assert said(officeport.sheet.read(tmp_path / f"b.{kind}")) == WANT


def test_comments_beside_a_picture_and_a_link(tmp_path):
    from openpyxl.drawing.image import Image
    from PIL import Image as Pil

    png = io.BytesIO()  # openpyxl leaves a file it is given by name open
    Pil.new("RGB", (8, 8), "red").save(png, "PNG")
    wb = openpyxl.load_workbook(source(tmp_path))
    ws = wb.active
    ws.add_image(Image(png), "C3")
    ws["A1"].hyperlink = "http://example.invalid/"
    wb.save(tmp_path / "all.xlsx")
    got = officeport.sheet.read(tmp_path / "all.xlsx")
    for name in ("out.xlsx", "out.ods"):
        officeport.sheet.write(got, tmp_path / name)
        back = officeport.sheet.read(tmp_path / name)
        assert said(back) == WANT and len(back.sheets[0].links) == 1, name
    assert len(officeport.sheet.read(tmp_path / "out.xlsx").sheets[0].drawings) == 1
    with zipfile.ZipFile(tmp_path / "out.ods") as z:  # the .ods reader takes no pictures back
        assert z.read("content.xml").count(b"<draw:frame") == 1
    assert check(tmp_path / "out.xlsx") == []
