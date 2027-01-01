"""What an OpenDocument sheet says of its printing: print areas, the rows and columns on every page, a sheet that is not
printed, headers and footers; and formatted empty cells that run to the sheet's edge. The files LibreOffice makes and what
it prints of them were the measure."""

from __future__ import annotations

import re
import zipfile

import pytest

import officeport
from officeport import sheet
from officeport.sheet import hfcode, odsprint
from officeport.sheet.model import Cell, Font, Name, Sheet, Workbook

pdfium = pytest.importorskip("pypdfium2")

NS = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{u}:1.0"' for p, u in (
    ("office", "office"), ("table", "table"), ("text", "text"), ("style", "style"), ("fo", "xsl-fo-compatible")))
FILLED = ('<style:style style:name="grey" style:family="table-cell"><style:table-cell-properties fo:background-color="#cccccc"/>'
          '</style:style><style:style style:name="bold" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>')


def text(*said) -> str:
    return "".join(f'<table:table-cell office:value-type="string"><text:p>{t}</text:p></table:table-cell>' for t in said)


def row(cells: str, more: str = "") -> str:
    return f"<table:table-row{more}>{cells}</table:table-row>"


def table(name: str, rows: str, more: str = "") -> str:
    return f'<table:table table:name="{name}"{more}>{rows}</table:table>'


def ods(path, tables: str, styles: str = ""):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", f'<office:document-content {NS}><office:automatic-styles>{FILLED}</office:automatic-styles>'
                                  f"<office:body><office:spreadsheet>{tables}</office:spreadsheet></office:body></office:document-content>")
        if styles:
            z.writestr("styles.xml", f"<office:document-styles {NS}>{styles}</office:document-styles>")
    return path


def pages(source, tmp_path) -> list[str]:
    officeport.convert(str(source), str(tmp_path / "p.pdf"))
    return [" ".join(p.get_textpage().get_text_bounded().split()) for p in pdfium.PdfDocument(tmp_path / "p.pdf")]


THREE = "".join(row(text(f"a{i}", f"b{i}")) for i in range(3))


# ---- print areas, titles, sheets that are not printed

def test_only_the_print_areas_are_printed(tmp_path):
    f = ods(tmp_path / "a.ods", table("My sheet", THREE, " table:print-ranges=\"'My sheet'.A2:'My sheet'.A3 .B1:.B1\"") + table("T", THREE))
    wb = sheet.read(f)
    assert [(n.name, n.formula, n.sheet) for n in wb.names] == [("_xlnm.Print_Area", "'My sheet'!$A$2:$A$3,'My sheet'!$B$1", 0)]
    assert pages(f, tmp_path) == ["a1 a2", "b0", "a0 b0 a1 b1 a2 b2"]


def test_an_area_of_whole_columns_ends_with_the_cells(tmp_path):
    f = ods(tmp_path / "a.ods", table("T", THREE, ' table:print-ranges="T.B1:T.B1048576"'))
    assert pages(f, tmp_path) == ["b0 b1 b2"]
    wb = sheet.read(f)
    wb.names = [Name("_xlnm.Print_Area", "T!$A:$A", 0)]
    sheet.write(wb, tmp_path / "w.xlsx")
    assert pages(tmp_path / "w.xlsx", tmp_path) == ["a0 a1 a2"]
    wb.names = [Name("_xlnm.Print_Area", "T!$2:$3", 0)]
    sheet.write(wb, tmp_path / "w.xlsx")
    assert pages(tmp_path / "w.xlsx", tmp_path) == ["a1 b1 a2 b2"]


def test_title_rows_and_columns_stand_on_every_page(tmp_path):
    many = "".join(row(text(f"r{i}", "x")) for i in range(1, 80))
    f = ods(tmp_path / "a.ods", table("T", f"<table:table-header-columns><table:table-column/></table:table-header-columns><table:table-column/>"
                                           f"<table:table-header-rows>{row(text('HEAD'))}</table:table-header-rows>{many}"))
    assert [(n.name, n.formula) for n in sheet.read(f).names] == [("_xlnm.Print_Titles", "T!$A:$A,T!$1:$1")]
    made = pages(f, tmp_path)
    assert len(made) == 2
    assert all(p.startswith("HEAD r") for p in made)


def test_a_sheet_not_to_be_printed_is_left_out_unless_all_are(tmp_path):
    no = ' table:print="false"'
    assert pages(ods(tmp_path / "a.ods", table("A", row(text("one")), no) + table("B", row(text("two")))), tmp_path) == ["two"]
    assert pages(ods(tmp_path / "b.ods", table("A", row(text("one")), no)), tmp_path) == ["one"]
    # an area says to print it after all
    area = no + ' table:print-ranges="A.A1:A.A1"'
    assert pages(ods(tmp_path / "c.ods", table("A", row(text("one", "more")), area) + table("B", row(text("two")))), tmp_path) == ["one", "two"]


def test_the_table_s_own_word_counts_over_a_name_from_excel(tmp_path):
    names = ('<table:named-expressions><table:named-range table:name="_xlnm.Print_Area" table:base-cell-address="$T.$A$1" '
             'table:cell-range-address="$T.$A$1:.$B$3"/></table:named-expressions>')
    wb = sheet.read(ods(tmp_path / "a.ods", table("T", THREE + names, ' table:print-ranges="T.A1:T.A1"')))
    assert [n.formula for n in wb.names] == ["T!$A$1"]


def test_written_ods_says_what_is_printed_in_its_own_words(tmp_path):
    a, b, c = Sheet("My 'x' sheet"), Sheet("T"), Sheet("No", printed=False)
    for s in (a, b, c):
        for r in range(6):
            for k in range(5):
                s.set(r, k, Cell(f"{r}{k}", "s"))
    wb = Workbook([a, b, c])
    wb.names = [Name("_xlnm.Print_Area", "'My ''x'' sheet'!$A$1:$B$4,'My ''x'' sheet'!$D$2", 0),
                Name("_xlnm.Print_Titles", "'My ''x'' sheet'!$B:$C,'My ''x'' sheet'!$2:$3", 0), Name("_xlnm.Print_Titles", "T!$J:$K,T!$20:$20", 1),
                Name("_xlnm.Print_Titles", "No!$1:$1", 2)]
    sheet.write(wb, tmp_path / "w.ods")
    x = zipfile.ZipFile(tmp_path / "w.ods").read("content.xml").decode()
    assert "_xlnm" not in x
    one, two, three = re.findall(r"<table:table .*?</table:table>", x, re.DOTALL)
    q = "&apos;" if "&apos;" in one else "'"
    name = f"{q}My {q}{q}x{q}{q} sheet{q}"
    assert f'table:print-ranges="{name}.A1:{name}.B4 {name}.D2:{name}.D2"' in one
    cols = re.search(r"<table:table-header-columns>(.*?)</table:table-header-columns>", one, re.DOTALL)[1]
    assert re.findall(r"<table:table-column[^>]*>", cols) == [re.match(r"<[^>]*>", cols)[0]]
    assert 'number-columns-repeated="2"' in cols
    held = re.search(r"<table:table-header-rows>(.*?)</table:table-header-rows>", one, re.DOTALL)[1]
    assert re.findall(r"<text:p>(\d)0</text:p>", held) == ["1", "2"]
    assert "</table:table-header-rows>" in two  # past the last cell
    assert "</table:table-header-columns>" in two
    assert ' table:print="false"' in three
    assert ' table:print="false"' not in one + two
    back = sheet.read(tmp_path / "w.ods")
    assert sorted((n.name, n.formula, n.sheet) for n in back.names) == sorted((n.name, n.formula, n.sheet) for n in wb.names)
    assert [s.printed for s in back.sheets] == [True, True, False]


@pytest.mark.parametrize("said", ["", "   ", "'", "A.A1:", "A.ZZZZ1:A.B2", "A.A0", "'x.A1:A.A1", "A.A1:A.A1 " * 3000, "&#9;.A1"])
def test_nonsense_print_ranges_do_no_harm(tmp_path, said):
    assert pages(ods(tmp_path / "a.ods", table("A", row(text("one")), f' table:print-ranges="{said}"')), tmp_path)[0].startswith("one")


def test_addresses_are_split_outside_quotes():
    assert odsprint.split(" 'a b'.A1:'a b'.B2  c.A1 'it''s it'.C3") == ["'a b'.A1:'a b'.B2", "c.A1", "'it''s it'.C3"]


# ---- formatted cells to the sheet's edge

def edge(style: str, columns: int, more: str = "") -> str:
    return f'<table:table-cell table:style-name="{style}" table:number-columns-repeated="{columns}"{more}/>'


def test_formatting_to_the_edges_is_the_columns_not_seventeen_billion_cells(tmp_path):
    rows = (row(text("a") + edge("grey", 16383), ' table:number-rows-repeated="800"')
            + row(edge("grey", 1) + edge("grey", 16383), ' table:number-rows-repeated="1047776"'))
    wb = sheet.read(ods(tmp_path / "a.ods", table("T", rows)))
    s = wb.sheets[0]
    assert sum(len(cells) for cells in s.rows.values()) == 800
    grey = {c: wb.styles[st].fill.fg for c, st in s.col_styles.items()}
    assert (len(grey), set(grey.values())) == (16384, {"CCCCCC"})
    assert not wb.lost
    made = pages(tmp_path / "a.ods", tmp_path)
    assert (sum(p.count("a") for p in made), len(made) < 30) == (800, True)  # nothing but the 800 rows is printed


def test_a_fill_below_does_not_come_into_the_rows_above(tmp_path):
    rows = row(text("a")) + row(edge("grey", 2) + edge("bold", 16382), ' table:number-rows-repeated="1048575"')
    wb = sheet.read(ods(tmp_path / "a.ods", table("T", rows)))
    s = wb.sheets[0]
    # A: every row above has a cell of its own; B has none in the first row, so the fill can't be the column's
    assert wb.styles[s.col_styles[0]].fill.fg == "CCCCCC"
    assert 1 not in s.col_styles
    assert wb.styles[s.col_styles[2]].font.bold
    assert wb.lost == {"Fills and borders of empty cells to the edge of a sheet left out": 1}
    # a fill to the right edge of some rows only
    wb = sheet.read(ods(tmp_path / "b.ods", table("T", row(text("a") + edge("grey", 16383)) + row(text("b")))))
    assert (len(wb.sheets[0].rows[0]), wb.sheets[0].col_styles, sum(wb.lost.values())) == (1, {}, 1)
    wb = sheet.read(ods(tmp_path / "c.ods", table("T", row(text("a") + edge("bold", 16383)) + row(text("b")))))
    assert (len(wb.sheets[0].rows[0]), sum(wb.lost.values())) == (1, 0)


def test_shorter_runs_stay_cells(tmp_path):
    wb = sheet.read(ods(tmp_path / "a.ods", table("T", row(edge("grey", 300), ' table:number-rows-repeated="900"'))))
    assert sum(len(cells) for cells in wb.sheets[0].rows.values()) == 270_000


# ---- headers and footers

BASE = Font(name="Calibri", size=11)


@pytest.mark.parametrize("code", ['&Lleft&Cmid && more&Rright', "&CPage &P of &N", '&L&16&"Arial,Bold"5 big&K FF000', "&R&A&F&D&T&Z",
                                  '&C&12&"Calibri,Regular"7 up&U line&U no', '&L&"Arial,Bold Italic"x&"Calibri,Regular"y&S z', "&Ctwo\nlines"])
def test_a_code_taken_apart_is_put_together_the_same(code):
    parts = hfcode.parse(code, BASE)
    again = hfcode.build(parts, BASE)
    assert hfcode.parse(again, BASE) == parts
    assert any(parts.values())


def test_the_runs_of_a_code():
    parts = hfcode.parse('plain&L&"Arial,Bold"&16Big&KFF0000red&P&R&&&8&I5', BASE)
    big = Font(name="Arial", size=16, bold=True)
    assert parts["C"] == [(BASE, "", "plain")]
    assert parts["L"] == [(big, "", "Big"), (Font(name="Arial", size=16, bold=True, color="FF0000"), "", "red"),
                          (Font(name="Arial", size=16, bold=True, color="FF0000"), "P", "")]
    assert parts["R"] == [(BASE, "", "&"), (Font(name="Calibri", size=8, italic=True), "", "5")]
    assert hfcode.parse("&1234", BASE)["C"] == [(Font(name="Calibri", size=123), "", "4")]


MASTER = ('<office:automatic-styles><style:page-layout style:name="p"><style:page-layout-properties fo:margin-top="0.3in" fo:margin-bottom="0.4in"/>'
          '<style:header-style><style:header-footer-properties fo:min-height="0.5in"/></style:header-style></style:page-layout>'
          '<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold" fo:font-size="20pt"/></style:style>'
          '</office:automatic-styles><office:master-styles><style:master-page style:name="Default" style:page-layout-name="p">{}</style:master-page></office:master-styles>')


def test_an_opendocument_header_is_read_with_its_fonts_and_pages(tmp_path):
    said = ('<style:header><style:region-left><text:p>a<text:s text:c="2"/>&amp; <text:span text:style-name="B">2<text:page-number>9</text:page-number></text:span> z</text:p><text:p>two</text:p>'
            '</style:region-left></style:header><style:header-left style:display="false"/><style:header-first><text:p>first</text:p></style:header-first>'
            '<style:footer><text:p><text:sheet-name>?</text:sheet-name></text:p></style:footer><style:footer-left><text:p>even</text:p></style:footer-left>')
    page = sheet.read(ods(tmp_path / "a.ods", table("T", THREE), MASTER.format(said))).sheets[0].page
    left = hfcode.parse(page.header, sheet.read(tmp_path / "a.ods").styles[0].font)["L"]
    assert "".join(t or f"<{k}>" for _f, k, t in left) == "a  & 2<P> z\ntwo"
    assert [(f.bold, f.size) for f, k, t in left if k or t == "2"] == [(True, 20), (True, 20)]
    assert (page.first_header, page.first_footer) == ("&Cfirst", "&C&A")
    assert (page.even_header, page.even_footer) == (page.header, "&Ceven")
    assert page.hf_scale is False
    assert page.margins[2:] == pytest.approx((0.8, 0.4, 0.3, 0.4))


def headed() -> Workbook:
    s = Sheet("A & b")
    for r in range(120):
        s.set(r, 0, Cell(f"r{r}", "s"))
    p = s.page
    p.header, p.footer = '&L&"Arial,Bold"&16Big &KFF0000red&C&A&Rtwo\nlines', "&CPage &P of &N&R&&D &Uline"
    p.first_header, p.first_footer, p.even_header, p.even_footer = "&CFIRST", "&Lf1", "&Le", "&CEVEN &P"
    p.margins = (0.75, 0.75, 1.0, 1.0, 0.5, 0.5)
    return Workbook([s, Sheet("none", rows={0: {0: Cell("y", "s")}})])


def test_headers_and_footers_are_kept_in_ods(tmp_path):
    wb = headed()
    sheet.write(wb, tmp_path / "h.ods")
    back = sheet.read(tmp_path / "h.ods")
    base = back.styles[0].font
    was, now = wb.sheets[0].page, back.sheets[0].page
    for name in ("header", "footer", "first_header", "first_footer", "even_header", "even_footer"):
        assert hfcode.parse(getattr(now, name), base) == hfcode.parse(getattr(was, name), base), name
    assert now.margins == pytest.approx(was.margins, abs=0.001)
    assert (back.sheets[1].page.header, back.sheets[1].page.first_header) == ("", None)
    assert pages(tmp_path / "h.ods", tmp_path)[2].count("Page 3 of 4") == 1
    assert not wb.lost


def test_a_first_page_without_a_header(tmp_path):
    wb = headed()
    wb.sheets[0].page.first_header = ""
    sheet.write(wb, tmp_path / "h.ods")
    page = sheet.read(tmp_path / "h.ods").sheets[0].page
    assert (page.first_header, page.first_footer[-2:]) == ("", "f1")
    assert "Big" in page.header


def test_a_header_that_shrinks_with_its_sheet_is_written_small(tmp_path):
    wb = headed()
    wb.sheets[0].page.scale = 50
    wb.sheets[0].page.header = "&L&20half&G"
    wb.sheets[1].page.scale, wb.sheets[1].page.header, wb.sheets[1].page.hf_scale = 50, "&L&20whole", False
    sheet.write(wb, tmp_path / "h.ods")
    back = sheet.read(tmp_path / "h.ods")
    assert [hfcode.parse(s.page.header, BASE)["L"][0][0].size for s in back.sheets] == [10, 20]
    assert wb.lost == {hfcode.PICTURE: 1}


def test_escaped_line_breaks_in_an_xlsx_header(tmp_path):
    wb = headed()
    wb.sheets[0].page.header = "&Lone_x000a_two"
    sheet.write(wb, tmp_path / "h.xlsx")
    data = {n: zipfile.ZipFile(tmp_path / "h.xlsx").read(n) for n in zipfile.ZipFile(tmp_path / "h.xlsx").namelist()}
    with zipfile.ZipFile(tmp_path / "i.xlsx", "w") as z:
        for n, x in data.items():
            z.writestr(n, x.replace(b"_x005F_x000a_", b"_x000a_"))
    assert sheet.read(tmp_path / "i.xlsx").sheets[0].page.header == "&Lone\ntwo"

