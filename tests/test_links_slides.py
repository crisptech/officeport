"""Hyperlinks of slides and sheets: in the PDFs, and in the files written in another format."""

import struct
import zipfile

import pytest
import typeport
from deckmake import OD, deck, sp
from test_links import links
from test_odp import box as odp_box
from test_odp import gstyle, write_odp

import officeport
from officeport.sheet import links as cell_links
from officeport.sheet import model, ods, xls, xlsb, xlsx

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WEB = f'<Relationship Id="rId5" Type="{OD}/hyperlink" Target="https://example.org/a?b=1&amp;c=2" TargetMode="External"/>'
SLIDE2 = f'<Relationship Id="rId6" Type="{OD}/slide" Target="slide2.xml"/>'
WEB_URL = "https://example.org/a?b=1&c=2"


@pytest.fixture(autouse=True)
def arial():
    if typeport.find_font("Arial") is None:
        pytest.skip("Arial is not installed")


def click(rid: str = "rId5", action: str = "") -> str:
    return f'<a:hlinkClick r:id="{rid}"' + (f' action="ppaction://{action}"' if action else "") + "/>"


def words(*runs) -> str:
    """A paragraph: each run its text, or (text, what its properties hold)."""
    out = ""
    for r in runs:
        text, props = r if isinstance(r, tuple) else (r, "")
        out += f'<a:r><a:rPr lang="en-US" sz="1800">{props}</a:rPr><a:t>{text}</a:t></a:r>'
    return f"<a:p>{out}</a:p>"


def linked_shape(shape: str, link: str) -> str:
    return shape.replace('name="s"/>', f'name="s">{link}</p:cNvPr>', 1)


def slides(tmp_path, trees: list, first_rels: str = WEB, **more) -> list:
    deck(tmp_path / "d.pptx", trees, slide_rels=[first_rels] + [""] * (len(trees) - 1), **more)
    officeport.convert(tmp_path / "d.pptx", tmp_path / "d.pdf")
    return links(tmp_path / "d.pdf")


# --- slides ---------------------------------------------------------------------------------------------------------

def test_a_link_on_a_slide_covers_its_words_only(tmp_path):
    found = slides(tmp_path, [sp("s", 50, 50, 500, 60, words("before ", ("the words", click()), " after"))])
    assert found == [(0, "the words", WEB_URL)]


def test_a_word_cut_across_lines_is_linked_on_each(tmp_path):
    found = slides(tmp_path, [sp("s", 50, 50, 150, 200, words(("https://example.org/a/very/long/address/without/spaces", click())))])
    assert len(found) >= 2 and {t for _n, _w, t in found} == {WEB_URL}
    assert "".join(w for _n, w, _t in found) == "https://example.org/a/very/long/address/without/spaces"


def test_a_linked_shape_is_one_place_and_the_link_of_its_text_lies_over_it(tmp_path):
    rels = WEB + f'<Relationship Id="rId7" Type="{OD}/hyperlink" Target="mailto:a@example.org" TargetMode="External"/>'
    shape = linked_shape(sp("s", 50, 50, 300, 60, words(("text", click("rId7")))), click())
    found = slides(tmp_path, [shape], rels)
    assert [t for _n, _w, t in found] == [WEB_URL, "mailto:a@example.org"]  # the later of two is on top


def first_area(path) -> list:
    """Left, top, right and bottom of the first page's first link, from the page's top left corner."""
    import pypdfium2
    from pypdfium2 import raw
    doc = pypdfium2.PdfDocument(path)
    try:
        page = doc[0]
        annot = raw.FPDFPage_GetAnnot(page, 0)
        r = raw.FS_RECTF()
        raw.FPDFAnnot_GetRect(annot, r)
        raw.FPDFPage_CloseAnnot(annot)
        return [r.left, page.get_height() - r.top, r.right, page.get_height() - r.bottom]
    finally:
        doc.close()


def test_a_turned_shape_has_its_link_where_it_stands(tmp_path):
    shape = linked_shape(sp("s", 100, 200, 300, 40), click()).replace("<a:xfrm>", '<a:xfrm rot="5400000">', 1)
    slides(tmp_path, [shape])
    assert [round(v) for v in first_area(tmp_path / "d.pdf")] == [230, 70, 270, 370]


@pytest.mark.parametrize(("action", "page"), [("hlinksldjump", 1), ("hlinkshowjump?jump=nextslide", 1),
                                              ("hlinkshowjump?jump=lastslide", 2), ("hlinkshowjump?jump=firstslide", 0)])
def test_a_link_to_a_slide_goes_to_its_page(tmp_path, action, page):
    rid = "rId6" if action == "hlinksldjump" else ""
    body = [linked_shape(sp("s", 50, 50, 300, 60), click(rid, action)), "", ""]
    found = slides(tmp_path, body, SLIDE2)
    assert [(n, to[0]) for n, _w, to in found] == [(0, page)]


@pytest.mark.parametrize("action", ["noaction", "media", "macro?name=x", "program", "hlinkshowjump?jump=previousslide",
                                    "hlinkshowjump?jump=lastslideviewed", "hlinkshowjump?jump=endshow"])
def test_actions_that_run_something_or_need_the_show_are_no_link(tmp_path, action):
    assert slides(tmp_path, [linked_shape(sp("s", 50, 50, 300, 60), click("rId5", action)), ""]) == []


def test_a_link_to_a_hidden_slide_is_left_out(tmp_path):
    body = [linked_shape(sp("s", 50, 50, 300, 60), click("rId6", "hlinksldjump")), ""]
    assert slides(tmp_path, body, SLIDE2, slide_attrs=["", 'show="0"']) == []


# --- old PowerPoint files ---------------------------------------------------------------------------------------------

def test_an_old_presentation_has_its_links(tmp_path):
    from pptmake import PptMake, click, click_text, text_box
    from pptmake import sp as old_sp
    m = PptMake()
    m.link(7, WEB_URL)
    m.link(8, place="257,2,Second")
    text = text_box("see the page now") + click_text(4, 12, link=7) + click_text(13, 16, link=7, over=True)
    m.slide([old_sp(202, (0, 0, 3000, 1000), text=text), old_sp(1, (0, 1500, 1000, 2000), click=click(8)),
             old_sp(1, (0, 2500, 1000, 3000), click=click(action=3, jump=4)), old_sp(1, (0, 3500, 1000, 4000), click=click(7, action=2)),
             old_sp(1, (2000, 3500, 3000, 4000), click=click(7, over=True))])  # only the pointer passing over: no link
    m.slide([])
    m.slide([])
    m.write(tmp_path / "d.ppt")
    officeport.convert(tmp_path / "d.ppt", tmp_path / "d.pdf")
    found = links(tmp_path / "d.pdf")
    assert found[0] == (0, "the page", WEB_URL)
    assert [to[0] for _n, _w, to in found[1:]] == [1, 2]
    # drawn as PowerPoint draws it: underlined, in the colour scheme's colour for links
    from officeport.ppt import PptDeck
    run = next(r for r in PptDeck(tmp_path / "d.ppt").xml("ppt/slides/slide1.xml").iter(A + "r") if r.findtext(A + "t") == "the page")
    assert run.find(A + "rPr").get("u") == "sng"
    assert run.find(f"{A}rPr/{A}solidFill/{A}srgbClr").get("val") == "009999"


def test_a_link_on_an_old_presentations_master_is_on_every_slide(tmp_path):
    from pptmake import PptMake, click, click_text, text_box
    from pptmake import sp as old_sp
    m = PptMake()
    m.link(7, WEB_URL)
    m.master_shapes = [old_sp(202, (0, 3000, 3000, 3600), text=text_box("our site") + click_text(0, 8, link=7)),
                       old_sp(1, (4000, 3000, 5000, 3600), click=click(7))]
    m.slide([])
    m.slide([])
    m.write(tmp_path / "d.ppt")
    officeport.convert(tmp_path / "d.ppt", tmp_path / "d.pdf")
    assert [(n, w, to) for n, w, to in links(tmp_path / "d.pdf") if w] == [(0, "our site", WEB_URL), (1, "our site", WEB_URL)]
    assert len(links(tmp_path / "d.pdf")) == 4


# --- OpenDocument presentations -----------------------------------------------------------------------------------------

def odp_page(name: str, body: str = "") -> str:
    return f'<draw:page draw:name="{name}" draw:master-page-name="M">{body}</draw:page>'


def listener(what: str) -> str:
    return ('<office:event-listeners><presentation:event-listener script:event-name="dom:click" '
            f'xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" {what}/></office:event-listeners>')


def test_an_opendocument_presentation_has_its_links(tmp_path):
    rect = '<draw:rect draw:style-name="g" svg:x="1in" svg:y="{}in" svg:width="1in" svg:height="0.5in">{}</draw:rect>'
    body = (odp_box('<text:p>see <text:a xlink:href="https://example.org/a">the page</text:a> now</text:p>')
            + rect.format(3, listener('presentation:action="show" xlink:href="#Last"'))
            + rect.format(4, listener('presentation:action="next-page"'))
            + rect.format(5, listener('presentation:action="sound" xlink:href="x.wav"'))
            + '<draw:a xlink:href="../notes.odt">' + rect.format(6, "") + "</draw:a>")
    write_odp(tmp_path / "d.odp", odp_page("First", body) + odp_page("Second") + odp_page("Last"),
              auto=gstyle("g", 'draw:fill="solid" draw:fill-color="#ff0000"'))
    officeport.convert(tmp_path / "d.odp", tmp_path / "d.pdf")
    found = links(tmp_path / "d.pdf")
    assert found[0] == (0, "the page", "https://example.org/a")
    assert [to[0] if isinstance(to, tuple) else to for _n, _w, to in found[1:]] == [2, 1, "notes.odt"]


@pytest.mark.parametrize("fmt", ["pptx", "odp"])
def test_links_survive_the_other_formats(tmp_path, fmt):
    text = sp("s", 50, 50, 500, 60, words("before ", ("the words", click()), " after"))
    shape = linked_shape(sp("s", 50, 200, 300, 60, sppr='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'),
                         click("rId6", "hlinksldjump"))
    deck(tmp_path / "d.pptx", [text + shape, ""], slide_rels=[WEB + SLIDE2, ""])
    officeport.write_slides(tmp_path / "d.pptx", tmp_path / "e.odp")
    last = tmp_path / "e.odp"
    if fmt == "pptx":
        last = tmp_path / "f.pptx"
        officeport.write_slides(tmp_path / "e.odp", last)
    officeport.convert(last, tmp_path / "e.pdf")
    found = links(tmp_path / "e.pdf")
    assert found[0] == (0, "the words", WEB_URL) and [to[0] for _n, _w, to in found[1:]] == [1]


def test_a_link_that_runs_something_is_not_written_into_a_presentation(tmp_path):
    bad = WEB.replace("https://example.org/a?b=1&amp;c=2", "javascript:alert(1)")
    deck(tmp_path / "d.pptx", [sp("s", 50, 50, 500, 60, words(("the words", click())))], slide_rels=[bad])
    officeport.write_slides(tmp_path / "d.pptx", tmp_path / "e.odp")
    content = zipfile.ZipFile(tmp_path / "e.odp").read("content.xml")
    assert b"the words" in content and b"javascript" not in content


# --- sheets -------------------------------------------------------------------------------------------------------------

TARGETS = ["https://example.org/a?b=1&c=2#part", "mailto:a@example.org", "other.docx", "../up/a b.txt", "#'It''s two'!B3"]


def book() -> model.Workbook:
    wb = model.Workbook()
    if not wb.styles:
        wb.styles.append(model.Style())
    one, two = model.Sheet("One"), model.Sheet("It's two")
    for r, target in enumerate(TARGETS):
        one.set(r, 0, model.Cell(f"cell {r}", "s"))
        cell_links.add(one, r, 0, r, 0, target)
    two.set(0, 0, model.Cell("top", "s"))
    two.set(2, 1, model.Cell("here", "s"))
    wb.sheets += [one, two]
    return wb


def page_links(wb, tmp_path) -> list:
    officeport.convert_workbook(wb, tmp_path / "s.pdf")
    return links(tmp_path / "s.pdf")


def test_a_cells_link_covers_its_text_and_goes_to_its_cell(tmp_path):
    found = page_links(book(), tmp_path)
    assert [(w, to) for _n, w, to in found[:4]] == [(f"cell {r}", t.replace(" ", "%20")) for r, t in enumerate(TARGETS[:4])]
    assert found[4][1] == "cell 4" and found[4][2][0] == 1
    height = found[4][2][1]
    assert 650 < height < 700  # the third row of the second sheet, below the page's top margin of an inch


def test_a_link_to_a_cell_that_is_not_printed_goes_to_its_sheet_and_to_a_hidden_sheet_nowhere(tmp_path):
    wb = book()
    wb.sheets[0].links = [(0, 0, 0, 0, "#'It''s two'!Z900"), (1, 0, 1, 0, "#Gone!A1"), (2, 0, 2, 0, "#Named")]
    wb.names.append(model.Name("Named", "'It''s two'!$B$3", None, False))
    found = page_links(wb, tmp_path)
    assert [(w, to[0]) for _n, w, to in found] == [("cell 0", 1), ("cell 2", 1)]
    assert found[0][2][1] > found[1][2][1]
    wb.sheets[1].state = "hidden"
    assert page_links(wb, tmp_path) == []


def test_a_cells_link_lies_on_its_text_and_not_on_the_empty_part_of_the_cell(tmp_path):
    wb = book()
    wb.sheets[0].col_widths[0] = 200.0
    page_links(wb, tmp_path)
    left = first_area(tmp_path / "s.pdf")
    wb.styles.append(model.Style(align=model.Align(horizontal="right")))
    wb.sheets[0].set(0, 0, model.Cell("cell 0", "s", style=len(wb.styles) - 1))
    page_links(wb, tmp_path)
    right = first_area(tmp_path / "s.pdf")
    assert left[2] - left[0] < 60 and abs((right[2] - right[0]) - (left[2] - left[0])) < 1
    assert right[0] > left[2] + 50


def test_of_two_links_on_a_cell_the_later_one_counts(tmp_path):
    """As in Excel's own PDFs (the eGRID tables of the test files)."""
    wb = book()
    wb.sheets[0].links = [(0, 0, 0, 0, "https://example.org/old"), (0, 0, 0, 5, "https://example.org/new")]
    assert [to for _n, _w, to in page_links(wb, tmp_path)] == ["https://example.org/new"]
    ods.write(wb, tmp_path / "s.ods")
    assert ods.read(tmp_path / "s.ods").sheets[0].links == [(0, 0, 0, 0, "https://example.org/new")]


def test_a_hyperlink_formula_is_a_link_in_the_pdf(tmp_path):
    wb = book()
    wb.sheets[0].links = []
    wb.sheets[0].set(0, 0, model.Cell("go", "s", 'HYPERLINK("#\'It\'\'s two\'!B3","go")'))
    wb.sheets[0].set(1, 0, model.Cell("web", "s", 'HYPERLINK("https://example.org/a""b","web")'))
    wb.sheets[0].set(2, 0, model.Cell("no", "s", 'HYPERLINK(A9,"no")'))
    found = page_links(wb, tmp_path)
    assert found[0][1:] == ("go", (1, found[0][2][1])) and found[1][1:] == ("web", 'https://example.org/a"b') and len(found) == 2


@pytest.mark.parametrize(("module", "ext"), [(xlsx, "xlsx"), (ods, "ods")])
def test_a_written_sheet_keeps_its_links(tmp_path, module, ext):
    wb = book()
    cell_links.add(wb.sheets[0], 0, 0, 0, 0, "javascript:alert(1)")  # runs something: not written
    module.write(wb, tmp_path / f"s.{ext}")
    again = module.read(tmp_path / f"s.{ext}")
    assert again.sheets[0].links == [(r, 0, r, 0, t) for r, t in enumerate(TARGETS)]
    assert not again.sheets[1].links


def test_openpyxl_reads_and_writes_the_same_links(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    xlsx.write(book(), tmp_path / "s.xlsx")
    ws = openpyxl.load_workbook(tmp_path / "s.xlsx").worksheets[0]
    assert [ws.cell(r + 1, 1).hyperlink.target for r in range(4)] == TARGETS[:4]
    assert ws["A5"].hyperlink.location == TARGETS[4][1:]
    theirs = openpyxl.Workbook()
    theirs.active["B2"] = "x"
    theirs.active["B2"].hyperlink = WEB_URL
    theirs.save(tmp_path / "t.xlsx")
    assert xlsx.read(tmp_path / "t.xlsx").sheets[0].links == [(1, 1, 1, 1, WEB_URL)]


def test_a_sheet_without_links_is_written_without_a_trace_of_them(tmp_path):
    wb = book()
    wb.sheets[0].links = []
    xlsx.write(wb, tmp_path / "s.xlsx")
    ods.write(wb, tmp_path / "s.ods")
    z = zipfile.ZipFile(tmp_path / "s.xlsx")
    assert b"hyperlink" not in z.read("xl/worksheets/sheet1.xml") and not any("worksheets/_rels" in n for n in z.namelist())
    assert b"xlink" not in zipfile.ZipFile(tmp_path / "s.ods").read("content.xml")


def _hstring(text: str) -> bytes:
    data = (text + "\0").encode("utf-16-le")
    return struct.pack("<I", len(data) // 2) + data


URL = bytes.fromhex("E0C9EA79F9BACE118C8200AA004BA90B")
FILE = bytes.fromhex("0303000000000000C000000000000046")
WIDE_URL = "https://example.org/ü".encode("utf-16-le") + b"\0\0"
WIDE_PATH = "Größe Ω.txt".encode("utf-16-le")


@pytest.mark.parametrize(("data", "goes"), [
    (struct.pack("<II", 2, 0x17) + _hstring("shown") + URL + struct.pack("<I", len(WIDE_URL)) + WIDE_URL, "https://example.org/ü"),
    (struct.pack("<II", 2, 0x1B) + _hstring("shown") + URL + struct.pack("<I", len(WIDE_URL)) + WIDE_URL + _hstring("part"),
     "https://example.org/ü#part"),
    (struct.pack("<II", 2, 0x08) + _hstring("'It''s two'!B3"), "#'It''s two'!B3"),
    (struct.pack("<II", 2, 0x101) + _hstring("saved.txt"), "saved.txt"),
    (struct.pack("<II", 2, 0x01) + FILE + struct.pack("<HI", 1, 6) + b"a.txt\0" + bytes(24) + struct.pack("<I", 0), "../a.txt"),
    (struct.pack("<II", 2, 0x01) + FILE + struct.pack("<HI", 0, 9) + b"Gr__e _\0\0" + bytes(24)
     + struct.pack("<IIH", len(WIDE_PATH) + 6, len(WIDE_PATH), 3) + WIDE_PATH, "Größe Ω.txt"),
    (struct.pack("<II", 2, 0x01) + bytes(16) + b"unknown", None), (struct.pack("<II", 1, 0x08) + _hstring("A1"), None),
    (struct.pack("<II", 2, 0x08) + struct.pack("<I", 1 << 30), None), (b"\2", None)])
def test_the_hyperlink_object_of_old_files(data, goes):
    assert cell_links.hlink_object(data) == goes


def test_an_old_workbook_has_its_links(tmp_path):
    from xlsmake import XlsMake, label, rec
    m = XlsMake()
    text = m.s("the cell")
    obj = struct.pack("<II", 2, 3) + URL + struct.pack("<I", len(WIDE_URL)) + WIDE_URL
    m.sheet("S", [label(1, 2, text), rec(0x01B8, struct.pack("<HHHH", 1, 1, 2, 2) + bytes(16) + obj),
                  rec(0x01B8, struct.pack("<HHHH", 5, 4, 2, 2) + bytes(16) + obj)])  # the second: a range upside down
    m.write(tmp_path / "s.xls")
    assert xls.read(tmp_path / "s.xls").sheets[0].links == [(1, 2, 1, 2, "https://example.org/ü")]


def test_a_binary_workbook_has_its_links(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    import xlsbmake
    wb = openpyxl.Workbook()
    wb.active["B2"] = "x"
    xlsbmake.write(wb, tmp_path / "a.xlsb")

    def nullable(s):
        return b"\xff\xff\xff\xff" if s is None else xlsbmake.wstr(s)

    def hlink(cell, rid, where):
        return xlsbmake.record(494, struct.pack("<IIII", cell[0], cell[0], cell[1], cell[1]) + nullable(rid) + nullable(where)
                               + xlsbmake.wstr("tip") + xlsbmake.wstr("shown"))

    end = xlsbmake.record(130)
    with zipfile.ZipFile(tmp_path / "a.xlsb") as src, zipfile.ZipFile(tmp_path / "b.xlsb", "w") as out:
        name = next(n for n in src.namelist() if "worksheets/sheet1" in n and n.endswith(".bin"))
        for n in src.namelist():
            data = src.read(n)
            if n == name:
                assert data.endswith(end)
                data = data[:-len(end)] + hlink((1, 1), "rId1", "part") + hlink((2, 1), None, "Sheet1!A1") + end
            out.writestr(n, data)
        folder, base = name.rsplit("/", 1)
        out.writestr(f"{folder}/_rels/{base}.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                     f'<Relationship Id="rId1" Type="{OD}/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>')
    assert xlsb.read(tmp_path / "b.xlsb").sheets[0].links == [(1, 1, 1, 1, "https://example.org/#part"), (2, 1, 2, 1, "#Sheet1!A1")]
