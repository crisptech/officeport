"""How tables look: what a table style gives its rows, columns and corners (tblStylePr, tblLook), kinds of lines, patterns,
hidden cell marks, header rows, and rows and cells wrapped in other elements."""

from __future__ import annotations

import struct
import zipfile

import pytest
from fixtures import STYLES, para, write_docx

import officeport
from officeport import borders, docx, layout
from officeport.model import Table

PARTS = {"wholeTable": "111111", "band1Vert": "222222", "band2Vert": "333333", "band1Horz": "444444", "band2Horz": "555555",
         "firstCol": "666666", "lastCol": "777777", "firstRow": "888888", "lastRow": "999999", "nwCell": "AAAAAA",
         "neCell": "BBBBBB", "swCell": "CCCCCC", "seCell": "DDDDDD"}


def shd(fill: str) -> str:
    return f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>'


def line(edge: str, color: str, kind: str = "single", eighths: int = 8) -> str:
    return f'<w:{edge} w:val="{kind}" w:sz="{eighths}" w:space="0" w:color="{color}"/>'


def style(parts: dict, bands: tuple = (1, 1), table: str = "", more: str = "", name: str = "Look") -> str:
    made = "".join(f'<w:tblStylePr w:type="{part}">{props}</w:tblStylePr>' for part, props in parts.items())
    return (f'<w:style w:type="table" w:styleId="{name}"><w:name w:val="{name}"/>{more}<w:tblPr><w:tblStyleRowBandSize w:val="{bands[0]}"/>'
            f'<w:tblStyleColBandSize w:val="{bands[1]}"/>{table}</w:tblPr>{made}</w:style>')


def look(first_row=0, last_row=0, first_column=0, last_column=0, hbands=0, vbands=0) -> str:
    return (f'<w:tblLook w:firstRow="{first_row}" w:lastRow="{last_row}" w:firstColumn="{first_column}" w:lastColumn="{last_column}" '
            f'w:noHBand="{1 - hbands}" w:noVBand="{1 - vbands}"/>')


def grid(rows: int, columns: int, props: str = "", cell: str = "", ppr: str = "") -> str:
    made = "".join("<w:tr>" + "".join(f'<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>{cell}</w:tcPr>{para(f"{r}{c}", ppr)}</w:tc>'
                                      for c in range(columns)) + "</w:tr>" for r in range(rows))
    columns_ = '<w:gridCol w:w="1000"/>' * columns
    return f'<w:tbl><w:tblPr><w:tblStyle w:val="Look"/>{props}</w:tblPr><w:tblGrid>{columns_}</w:tblGrid>{made}</w:tbl>' + para("after")


def styled(tmp_path, body: str, styles: str):
    return write_docx(tmp_path / "a.docx", body, extra={"word/styles.xml": STYLES.replace("</w:styles>", styles + "</w:styles>")})


def table_of(tmp_path, body: str, styles: str) -> Table:
    doc = docx.read(styled(tmp_path, body, styles))
    assert not doc.unsupported
    return next(b for b in doc.blocks if isinstance(b, Table))


def fills(table: Table) -> list:
    return ["".join((c.fill or "-")[0] for c in row.cells) for row in table.rows]


FILLED = style({part: f"<w:tcPr>{shd(fill)}</w:tcPr>" for part, fill in PARTS.items()})


@pytest.mark.parametrize(("shown", "want"), [
    (look(), ["1111"] * 5),
    (look(hbands=1), ["4444", "5555", "4444", "5555", "4444"]),
    (look(vbands=1), ["2323"] * 5),
    (look(hbands=1, vbands=1), ["4444", "5555", "4444", "5555", "4444"]),
    (look(first_row=1, hbands=1), ["8888", "4444", "5555", "4444", "5555"]),  # bands count from the row after the header
    (look(1, 1, 1, 1, 1, 1), ["A88B", "6447", "6557", "6447", "C99D"]),
    (look(last_row=1, vbands=1), ["2323"] * 4 + ["9999"]),
    (look(first_column=1, vbands=1), ["6232"] * 5),
    ("", ["A888", "6444", "6555", "6444", "6555"]),  # nothing said: header row, first column and row bands
    ('<w:tblLook w:val="0420"/>', ["8888", "4444", "5555", "4444", "5555"]),  # the same bits as a number (Word 2007)
    ('<w:tblLook w:val="0640"/>', ["9999" if r == 4 else "1111" for r in range(5)]),
])
def test_each_part_of_a_table_has_the_look_its_style_gives_it(tmp_path, shown, want):
    assert fills(table_of(tmp_path, grid(5, 4, shown), FILLED)) == want


def test_bands_can_be_several_rows_or_columns_wide(tmp_path):
    styles = FILLED.replace('RowBandSize w:val="1"', 'RowBandSize w:val="2"').replace('ColBandSize w:val="1"', 'ColBandSize w:val="3"')
    assert fills(table_of(tmp_path, grid(6, 2, look(first_row=1, hbands=1)), styles)) == ["88", "44", "44", "55", "55", "44"]
    assert fills(table_of(tmp_path, grid(2, 7, look(vbands=1)), styles)) == ["2223332"] * 2


def test_a_cells_own_fill_goes_before_its_styles(tmp_path):
    assert fills(table_of(tmp_path, grid(2, 2, look(first_row=1), shd("EEEEEE")), FILLED)) == ["EE", "EE"]


def test_a_style_is_built_on_another(tmp_path):
    base = style({"firstRow": f"<w:rPr><w:b/></w:rPr><w:tcPr>{shd('123456')}</w:tcPr>", "band1Horz": f"<w:tcPr>{shd('234567')}</w:tcPr>"},
                 name="Under")
    over = style({"firstRow": f"<w:tcPr>{shd('345678')}</w:tcPr>"}, more='<w:basedOn w:val="Under"/>')
    table = table_of(tmp_path, grid(3, 1, look(first_row=1, hbands=1)), base + over)
    assert [row.cells[0].fill for row in table.rows] == ["345678", "234567", None]
    assert [bool(row.cells[0].blocks[0].items[0].rp.get("b")) for row in table.rows] == [True, False, False]


def test_a_parts_lines_go_round_the_part_and_inside_it(tmp_path):
    lined = style({"band1Horz": "<w:tcPr><w:tcBorders>" + line("top", "AA0000") + line("bottom", "00AA00") + line("insideH", "0000AA")
                   + line("insideV", "AAAA00") + "</w:tcBorders></w:tcPr>",
                   "firstCol": "<w:tcPr><w:tcBorders>" + line("right", "00AAAA") + "</w:tcBorders></w:tcPr>"}, bands=(2, 1))
    table = table_of(tmp_path, grid(5, 3, look(first_column=1, hbands=1)), lined)

    def edge(r: int, c: int, name: str):
        found = table.rows[r].cells[c].borders.get(name)
        return found[3] if found and found[0] != "none" else None

    assert [edge(r, 1, "top") for r in range(5)] == ["AA0000", "0000AA", None, None, "AA0000"]
    assert [edge(r, 1, "bottom") for r in range(5)] == ["0000AA", "00AA00", None, None, "00AA00"]
    assert [edge(0, c, "right") for c in range(3)] == ["00AAAA", "AAAA00", None]
    assert [edge(2, c, "right") for c in range(3)] == ["00AAAA", None, None]


def test_a_column_bands_lines_go_round_it_too(tmp_path):
    lined = style({"band1Vert": "<w:tcPr><w:tcBorders>" + line("left", "AA0000") + line("right", "00AA00") + line("insideV", "0000AA")
                   + "</w:tcBorders></w:tcPr>"}, bands=(1, 2))
    cells = table_of(tmp_path, grid(1, 5, look(vbands=1)), lined).rows[0].cells
    found = [tuple((c.borders.get(e) or ("none",) * 4)[3] for e in ("left", "right")) for c in cells]
    assert found[0] == ("AA0000", "0000AA") and found[1] == ("0000AA", "00AA00") and found[4] == ("AA0000", "00AA00")


def test_a_row_or_column_with_a_look_of_its_own_is_in_no_band(tmp_path):
    bands = style({part: f"<w:tcPr>{shd(PARTS[part])}</w:tcPr>" for part in ("band1Horz", "band2Horz", "band1Vert", "band2Vert")})
    assert fills(table_of(tmp_path, grid(4, 2, look(first_row=1, last_row=1, hbands=1)), bands)) == ["--", "44", "55", "--"]
    assert fills(table_of(tmp_path, grid(1, 4, look(first_column=1, last_column=1, vbands=1)), bands)) == ["-23-"]


def test_the_thick_side_of_a_line_is_on_the_outside_of_its_cell(tmp_path):
    edges = "<w:tblBorders>" + "".join(line(e, "123456", "thickThinSmallGap", 24) for e in ("top", "bottom", "left", "right")) + "</w:tblBorders>"
    ops = [op for op in layout.layout(docx.read(write_docx(tmp_path / "a.docx", grid(1, 1, edges))))[0][0]["ops"] if op[0] == "L"]
    assert len(ops) == 8
    for level in (True, False):
        lines_ = sorted((op[2] if level else op[1], op[5]) for op in ops if (op[2] == op[4]) == level)
        assert [width for _at, width in lines_] == [3.0, 0.75, 0.75, 3.0]


def test_the_tables_own_lines_go_before_its_styles(tmp_path):
    lined = style({"firstRow": "<w:tcPr><w:tcBorders>" + line("top", "AA0000") + line("bottom", "00AA00") + "</w:tcBorders></w:tcPr>"})
    own = "<w:tblBorders>" + line("top", "123456") + "</w:tblBorders>"
    table = table_of(tmp_path, grid(2, 1, own + look(first_row=1)), lined)
    cell = table.rows[0].cells[0]
    assert (cell.borders.get("top") or table.borders["top"])[3] == "123456" and cell.borders["bottom"][3] == "00AA00"


def test_a_parts_text_and_paragraphs_follow_the_style_unless_the_document_says_otherwise(tmp_path):
    text = style({"firstRow": '<w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>',
                  "firstCol": "<w:rPr><w:i/></w:rPr>"})
    table = table_of(tmp_path, grid(2, 2, look(first_row=1, first_column=1)), text)
    runs = [[row.cells[c].blocks[0].items[0].rp for c in range(2)] for row in table.rows]
    assert [[bool(rp.get("b")) for rp in row] for row in runs] == [[True, True], [False, False]]
    assert [[bool(rp.get("i")) for rp in row] for row in runs] == [[True, False], [True, False]]
    assert runs[0][0]["color"] == "FF0000" and table.rows[0].cells[0].blocks[0].pp["jc"] == "right"
    assert table.rows[1].cells[0].blocks[0].pp.get("jc") != "right"
    own = table_of(tmp_path, grid(1, 1, look(first_row=1), ppr='<w:jc w:val="center"/>'), text)
    assert own.rows[0].cells[0].blocks[0].pp["jc"] == "center"


def test_patterns_are_mixed_from_their_two_colours(tmp_path):
    def fill(attrs: str):
        return table_of(tmp_path, grid(1, 1, look(), f"<w:shd {attrs}/>"), FILLED).rows[0].cells[0].fill

    assert fill('w:val="pct25" w:color="000000" w:fill="FFFFFF"') == "BFBFBF"
    assert fill('w:val="solid" w:color="336699" w:fill="FFFFFF"') == "336699"
    assert fill('w:val="clear" w:color="336699" w:fill="ABCDEF"') == "ABCDEF"


@pytest.mark.parametrize("wrap", ["sdt", "customXml", "ins", "moveTo"])
def test_rows_and_cells_inside_other_elements_are_all_read(tmp_path, wrap):
    def around(content: str) -> str:
        return f"<w:sdt><w:sdtPr/><w:sdtContent>{content}</w:sdtContent></w:sdt>" if wrap == "sdt" else f'<w:{wrap} w:id="1">{content}</w:{wrap}>'

    def cell(text: str) -> str:
        return f'<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>{para(text)}</w:tc>'

    rows = around("<w:tr>" + around(cell("a") + cell("b")) + "</w:tr><w:tr>" + cell("c") + around(cell("d")) + "</w:tr>")
    body = f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>{rows}</w:tbl>' + para("after")
    table = table_of(tmp_path, body, "")
    assert [["".join(i.text for i in c.blocks[0].items) for c in row.cells] for row in table.rows] == [["a", "b"], ["c", "d"]]


# --- hidden cell marks and header rows ----------------------------------------------------------------------------------

def marked(hidden: str, content: str) -> str:
    return (f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>{hidden}</w:tcPr>'
            f"{content}</w:tc></w:tr></w:tbl>" + para("after"))


def after(path) -> float:
    pages, _engine = layout.layout(officeport.read_document(path))
    return next(op[2] for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]) == "after")


def test_a_hidden_cell_mark_makes_no_line_of_its_own(tmp_path):
    height = 12 * 2355 / 2048  # Arial's line at 12 points
    text, hide = para("text"), "<w:hideMark/>"
    at = {name: after(write_docx(tmp_path / "a.docx", marked(*given))) for name, given in {
        "shown": ("", text + para()), "hidden": (hide, text + para()), "off": ('<w:hideMark w:val="0"/>', text + para()),
        "words": (hide, text + para("more")), "one": ("", text)}.items()}
    assert at["shown"] - at["one"] == pytest.approx(height, abs=0.05) and at["hidden"] == pytest.approx(at["one"], abs=0.01)
    assert at["off"] == at["shown"] == at["words"]


@pytest.mark.parametrize("kind", ["docx", "rtf"])
def test_a_hidden_cell_mark_is_written_again(tmp_path, kind):
    source = write_docx(tmp_path / "a.docx", marked("<w:hideMark/>", para("text") + para()))
    officeport.write_document(source, tmp_path / f"b.{kind}")
    assert after(tmp_path / f"b.{kind}") == pytest.approx(after(source), abs=0.05)


TALL = '<w:spacing w:before="0" w:after="0" w:line="1000" w:lineRule="exact"/>'


def test_header_rows_stay_with_each_other_and_the_row_they_head(tmp_path):
    def table(headers: int) -> str:
        rows = "".join(f'<w:tr><w:trPr>{"<w:tblHeader/>" if r < headers else ""}</w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>'
                       f'{para(f"row {r}", TALL)}</w:tc></w:tr>' for r in range(4))
        return f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>' + para("after")

    room = para("x", TALL) * 11  # 697.9 points hold 13 such lines: the table's first two rows

    def first(headers: int) -> list:
        pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", room + table(headers))))
        return ["".join(op[6]) for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]).startswith("row")]

    assert first(0) == ["row 0", "row 1"] and first(1) == ["row 0", "row 1"]
    assert first(2) == [] and first(3) == []


# --- lines --------------------------------------------------------------------------------------------------------------

def test_how_wide_each_kind_of_line_is_and_what_it_is_made_of():
    def made(kind: str, width: float = 2.0) -> tuple:
        return borders.bands((kind, width, 0.0, None))

    assert made("single") == made("dotted") == (2.0,) and made("double") == (2.0, 2.0, 2.0) and made("triple") == (2.0,) * 5
    assert made("thinThickSmallGap") == (0.75, 0.75, 2.0) and made("thickThinSmallGap") == (2.0, 0.75, 0.75)
    assert made("thinThickMediumGap") == (1.0, 1.0, 2.0) and made("thinThickThinMediumGap") == (1.0, 1.0, 2.0, 1.0, 1.0)
    assert made("thickThinLargeGap") == (1.5, 2.0, 0.75)
    for kind in set(borders.RTF.values()) | set(borders.DOC.values()):
        assert len(made(kind)) % 2 == 1 and borders.width((kind, 2.0, 0.0, None)) >= 2.0


def test_a_lines_parts_run_from_the_outside_in():
    outer = borders.draw(("thickThinSmallGap", 3.0, 0.0, "123456"), 10, 50, 110, 50)
    assert [(op[2], op[5]) for op in outer] == [(pytest.approx(50 - 2.25 + 1.5), 3.0), (pytest.approx(50 + 2.25 - 0.375), 0.75)]
    foot = borders.draw(("thickThinSmallGap", 3.0, 0.0, "123456"), 10, 50, 110, 50, -1.0)
    assert [(op[2], op[5]) for op in foot] == [(pytest.approx(50 + 2.25 - 1.5), 3.0), (pytest.approx(50 - 2.25 + 0.375), 0.75)]
    side = borders.draw(("double", 1.0, 0.0, None), 20, 5, 20, 95)
    assert [(op[1], op[2], op[3], op[4]) for op in side] == [(19, 5, 19, 95), (21, 5, 21, 95)]
    (dashes,) = borders.draw(("dashed", 0.5, 0.0, None), 0, 0, 9, 0)
    assert dashes[0] == "PATH" and dashes[5] == (2.0, 2.0) and dashes[3] == "000000"


def test_a_double_line_is_drawn_as_two_and_makes_its_row_taller(tmp_path):
    def page(kind: str) -> tuple:
        edges = "<w:tblBorders>" + "".join(line(e, "123456", kind, 8) for e in ("top", "bottom")) + "</w:tblBorders>"
        path = write_docx(tmp_path / "a.docx", grid(1, 1, edges))
        ops = layout.layout(docx.read(path))[0][0]["ops"]
        return [op for op in ops if op[0] == "L" and op[6] == "123456"], after(path)

    (one, single), (two, double) = page("single"), page("double")
    assert len(one) == 2 and len(two) == 4 and {op[5] for op in two} == {1.0}
    assert double - single == pytest.approx(4.0, abs=0.01)  # each is 3 pt instead of 1


def test_a_paragraphs_double_line_takes_three_widths(tmp_path):
    def at(kind: str) -> float:
        framed = para("in", "<w:pBdr>" + line("top", "123456", kind) + line("bottom", "123456", kind) + "</w:pBdr>")
        return after(write_docx(tmp_path / "a.docx", framed + para("after")))

    assert at("double") - at("single") == pytest.approx(4.0, abs=0.01)


@pytest.mark.parametrize("kind", ["docx", "rtf", "odt"])
def test_lines_keep_their_kind_and_width_in_every_format(tmp_path, kind):
    kinds = {"single": "single", "double": "double", "dotted": "dotted", "dashed": "dashed", "dotDash": "dotDash", "inset": "inset",
             "threeDEngrave": "threeDEngrave", "triple": "double", "thinThickSmallGap": "double"}
    rows = "".join(f'<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders>{line("top", "123456", k)}</w:tcBorders></w:tcPr>'
                   f'{para(k)}</w:tc></w:tr>' for k in kinds)
    body = f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>' + para("after")
    source = write_docx(tmp_path / "a.docx", body)
    officeport.write_document(source, tmp_path / f"b.{kind}")

    def tops(path) -> list:
        table = next(b for b in officeport.read_document(path).blocks if isinstance(b, Table))
        return [row.cells[0].borders["top"] for row in table.rows]

    for name, was, now in zip(kinds, tops(source), tops(tmp_path / f"b.{kind}"), strict=True):
        assert was[0] == name and now[0] == (kinds[name] if kind == "odt" else name) and now[3] == "123456"
        assert borders.width(now) == pytest.approx(borders.width(was), abs=0.06), name


def test_an_old_word_files_lines_have_the_same_kinds():
    from officeport.doc import _brc

    assert _brc(struct.pack("<IBBH", 0, 8, 3, 0)) == ("double", 1.0, 0.0, "000000")
    assert [_brc(struct.pack("<IBBH", 0, 8, k, 0))[0] for k in (11, 12, 20, 24, 26, 27)] == [
        "thinThickSmallGap", "thickThinSmallGap", "wave", "threeDEmboss", "outset", "inset"]


def test_an_opendocument_double_line_is_as_wide_as_it_says(tmp_path):
    source = write_docx(tmp_path / "a.docx", grid(1, 1, "<w:tblBorders>" + line("top", "123456", "double", 4) + "</w:tblBorders>"))
    officeport.write_document(source, tmp_path / "b.odt")
    with zipfile.ZipFile(tmp_path / "b.odt") as z:
        assert '"1.5pt double #123456"' in z.read("content.xml").decode()
