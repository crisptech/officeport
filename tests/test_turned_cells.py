"""Text that runs up or down the page in a table's cell: where its lines stand, how high its row is, and that every kind of
file it is read from or written to says so."""

from __future__ import annotations

import struct
import zipfile
from xml.etree import ElementTree as ET

import pytest
from docmake import DocMake, sprm
from fixtures import para, write_docx
from test_m16f_doc import read as read_doc
from test_m16f_doc import tdef

import officeport
from officeport import docx, layout, odt, rtf


def cell(text: str, way: str = "", width: int = 1440, more: str = "") -> str:
    turned = f'<w:textDirection w:val="{way}"/>' if way else ""
    return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{turned}{more}</w:tcPr>{para(text)}</w:tc>'


def table(*rows: str, cells: int = 2, margins: str = "") -> str:
    return (f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="0" w:type="dxa"/>{margins}</w:tblPr><w:tblGrid>'
            + '<w:gridCol w:w="1440"/>' * cells + "</w:tblGrid>" + "".join(rows) + "</w:tbl>" + para("after"))


def row(*cells: str, height: int = 0, rule: str = "exact") -> str:
    return "<w:tr>" + (f'<w:trPr><w:trHeight w:hRule="{rule}" w:val="{height}"/></w:trPr>' if height else "") + "".join(cells) + "</w:tr>"


def spots(ops) -> dict:
    """Each text's start on the page and the way it runs, (x, y, (dx, dy)), whatever it was turned with."""
    out, turns = {}, []
    for op in ops:
        if op[0] == "X+":
            turns.append(op[1:7])
        elif op[0] == "X-":
            turns.pop()
        elif op[0] == "T":
            x, y, dx, dy = op[1], op[2], 1.0, 0.0
            for a, b, c, d, e, f in reversed(turns):
                x, y, dx, dy = a * x + c * y + e, b * x + d * y + f, a * dx + c * dy, b * dx + d * dy
            out["".join(op[6]).strip()] = (x, y, (round(dx), round(dy)))
    return out


def page(tmp_path, body: str) -> dict:
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body)))
    return spots(pages[0]["ops"])


def test_text_reads_upwards_from_the_cells_foot_or_downwards_from_its_top(tmp_path):
    shown = page(tmp_path, table(row(cell("up", "btLr"), cell("down", "tbRl"), cell("flat"), height=2000), cells=3))
    top = min(y for _x, y, _way in shown.values()) - 20
    up, down, flat = shown["up"], shown["down"], shown["flat"]
    assert (up[2], down[2], flat[2]) == ((0, -1), (0, 1), (1, 0))
    left = flat[0] - 144 - 5.4
    assert left < up[0] < left + 20  # its first line stands at the left side
    assert left + 144 - 20 < down[0] < left + 144  # and this one's at the right
    assert up[1] - down[1] == pytest.approx(100, abs=0.6)  # from the foot of 100 points to the top
    assert top < down[1] < flat[1]


@pytest.mark.parametrize("rule", ["exact", "atLeast"])
def test_turned_lines_break_at_the_height_of_the_row(tmp_path, rule):
    words = "one two three four five six"
    tall = page(tmp_path, table(row(cell(words, "btLr"), cell("flat"), height=4000, rule=rule)))
    low = page(tmp_path, table(row(cell(words, "btLr"), cell("flat"), height=1000, rule=rule)))
    assert words in tall and words not in low
    lines = [v for k, v in low.items() if k not in ("flat", "after")]
    assert len(lines) > 2 and len({round(x, 1) for x, _y, _w in lines}) == len(lines)  # beside each other
    assert max(y for _x, y, _w in lines) - min(y for _x, y, _w in lines) < 0.1  # all from the foot


def test_a_row_without_a_height_makes_room_for_the_longest_line(tmp_path):
    words = "a line that is longer than its cell is wide"
    shown = page(tmp_path, table(row(cell(words, "btLr"), cell("flat"))))
    assert words in shown
    short = page(tmp_path, table(row(cell("up", "btLr"), cell("flat"))))
    assert shown["after"][1] - short["after"][1] > 100


def test_a_turned_cell_over_two_rows_uses_both(tmp_path):
    words = "one two three four"
    first = row(cell(words, "btLr", more='<w:vMerge w:val="restart"/>').replace(
        '<w:textDirection w:val="btLr"/><w:vMerge w:val="restart"/>', '<w:vMerge w:val="restart"/><w:textDirection w:val="btLr"/>'),
        cell("flat"), height=1000)
    second = row(cell("", more="<w:vMerge/>"), cell("low"), height=1000)
    shown = page(tmp_path, table(first, second))
    assert words in shown  # 100 points hold what 50 do not
    assert shown[words][1] > shown["low"][1]


@pytest.mark.parametrize(("align", "where"), [("top", 0.0), ("center", 0.5), ("bottom", 1.0)])
def test_vertical_alignment_moves_turned_lines_across_the_cell(tmp_path, align, where):
    def x(value):
        return page(tmp_path, table(row(cell("up", "btLr", more=f'<w:vAlign w:val="{value}"/>'), cell("flat"), height=2000)))["up"][0]

    room = x("bottom") - x("top")
    assert 40 < room < 62  # 72 points less the margins and a line
    assert x(align) - x("top") == pytest.approx(room * where, abs=0.1)


def ways(document) -> list:
    return [c.turn for b in document.blocks if hasattr(b, "rows") for r in b.rows for c in r.cells]


@pytest.mark.parametrize(("ext", "module"), [("docx", docx), ("odt", odt), ("rtf", rtf)])
def test_a_written_file_keeps_which_way_the_text_runs(tmp_path, ext, module):
    src = write_docx(tmp_path / "a.docx", table(row(cell("up", "btLr"), cell("down", "tbRl"), cell("flat"), height=2000), cells=3))
    officeport.write_document(src, tmp_path / f"o.{ext}")
    assert ways(module.read(tmp_path / f"o.{ext}")) == [270, 90, 0]


@pytest.mark.parametrize(("props", "turn"), [
    ('style:writing-mode="tb-rl"', 90), ('loext:writing-mode="bt-lr"', 270), ('style:rotation-angle="90"', 270),
    ('style:rotation-angle="270"', 90), ('style:writing-mode="lr-tb"', 0), ('style:rotation-angle="0"', 0),
    ('style:rotation-angle="0deg"', 0), ("", 0)])
def test_opendocument_says_it_in_several_ways(tmp_path, props, turn):
    src = write_docx(tmp_path / "a.docx", table(row(cell("up", "btLr"), height=2000), cells=1))
    officeport.write_document(src, tmp_path / "o.odt")
    out = tmp_path / "p.odt"
    with zipfile.ZipFile(tmp_path / "o.odt") as a, zipfile.ZipFile(out, "w") as b:
        for name in a.namelist():
            data = a.read(name)
            if name == "content.xml":
                assert data.count(b'loext:writing-mode="bt-lr"') == 1
                data = data.replace(b'loext:writing-mode="bt-lr"', props.encode())
                ET.fromstring(data)
            b.writestr(name, data)
    document = odt.read(out)
    assert ways(document) == [turn] and not document.unsupported["rotated text in a table cell"]


def old_table(flow: tuple = (0, 0), more: bytes = b"") -> DocMake:
    d = DocMake()
    intbl = sprm(0x2416, b"\x01")
    d.para("A", papx=intbl, mark="\x07")
    d.para("B", papx=intbl, mark="\x07")
    cells = bytearray(tdef((2000, 2000)))
    at = len(cells) - 40
    for k, way in enumerate(flow):
        struct.pack_into("<H", cells, at + 20 * k, way << 2)
    d.para("", papx=intbl + sprm(0x2417, b"\x01") + bytes(cells) + more, mark="\x07")
    d.para("after")
    return d


@pytest.mark.parametrize(("flow", "more", "found"), [
    ((3, 1), b"", [270, 90]), ((0, 5), b"", [0, 90]), ((0, 0), sprm(0x7629, struct.pack("<BBH", 1, 2, 3)), [0, 270]),
    ((3, 3), sprm(0x7629, struct.pack("<BBH", 0, 1, 0)), [0, 270])])
def test_an_old_word_file_says_it_in_the_cells_or_in_a_property_of_their_own(tmp_path, flow, more, found):
    assert ways(read_doc(tmp_path, old_table(flow, more))) == found


@pytest.mark.parametrize(("height", "whole"), [(0, False), (400, False), (3000, True)])
def test_a_row_that_asks_for_a_height_breaks_only_where_that_height_fits(tmp_path, height, whole):
    """Word moves the row to the next page when the height it asks for does not fit, though its first lines would."""
    fill = "".join(para(f"line {k}") for k in range(200))
    lines = "".join(para(f"cell {k}") for k in range(12))
    tall = (f'<w:tr><w:trPr><w:trHeight w:val="{height}"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>{lines}</w:tc></w:tr>')
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", fill)))
    per_page = sum("line" in "".join(op[6]) for op in pages[0]["ops"] if op[0] == "T")
    body = "".join(para(f"line {k}") for k in range(per_page - 5)) + table(tall, cells=2)
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "b.docx", body)))
    first = [t for t in spots(pages[0]["ops"]) if t.startswith("cell")]
    assert len(pages) == 2
    assert (first == []) if whole else (2 <= len(first) <= 5)
