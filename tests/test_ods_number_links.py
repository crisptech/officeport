"""A link on a number, a date or a formula's result survives .ods, and the cell stays what it was."""

from __future__ import annotations

import datetime as dt
import zipfile
from xml.etree import ElementTree as ET

import pytest

import officeport
from officeport import sheet
from officeport.sheet import links
from officeport.sheet.model import Cell, Sheet, Style, Workbook

TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
XLINK = "{http://www.w3.org/1999/xlink}"
CELLS = [
    Cell(1234.5, "n", style=1),
    Cell(dt.datetime(2026, 3, 5), "d", style=2),  # noqa: DTZ001
    Cell(12, "n", formula="6*2"),
    Cell("ab", "s", formula='"a"&"b"'),
    Cell(True, "b"),
    Cell(0.25, "n", style=3),
    Cell(dt.timedelta(hours=5), "t", style=4),
    Cell(7, "n"),
]


def written(tmp_path, cells=CELLS, linked: bool = True):
    wb = Workbook()
    wb.styles += [Style(numfmt=f) for f in ("0.00", "d mmm yyyy", "0%", "h:mm")]
    s = Sheet("S")
    wb.sheets.append(s)
    for r, c in enumerate(cells):
        s.set(r, 0, c)
        if linked:
            links.add(s, r, 0, r, 0, f"https://example.org/{r}")
    p = tmp_path / "o.ods"
    sheet.write(wb, p)
    with zipfile.ZipFile(p) as z:
        return p, ET.fromstring(z.read("content.xml"))


def cells_of(root):
    return [row.find(TABLE + "table-cell") for row in root.iter(TABLE + "table-row")]


def test_every_kind_of_cell_has_its_link_inside_its_paragraph(tmp_path):
    _p, root = written(tmp_path)
    for r, cell in enumerate(cells_of(root)):
        a, = cell.findall(f"{TEXT}p/{TEXT}a")
        assert a.get(XLINK + "href") == f"https://example.org/{r}"


def test_a_linked_cell_keeps_its_value_and_type(tmp_path):
    plain = cells_of(written(tmp_path, linked=False)[1])
    linked = cells_of(written(tmp_path)[1])
    assert len(plain) == len(linked) == len(CELLS)
    for a, b in zip(plain, linked, strict=True):
        keep = [k for k in a.attrib if k.startswith((OFFICE, TABLE + "formula"))]
        assert keep and all(a.get(k) == b.get(k) for k in keep)
        assert "".join(a.itertext()) == "".join(b.itertext())


def test_an_unlinked_cell_has_no_link(tmp_path):
    _p, root = written(tmp_path, linked=False)
    assert not list(root.iter(TEXT + "a"))


def test_our_reader_takes_the_links_back(tmp_path):
    p, _root = written(tmp_path)
    s = sheet.read(p).sheets[0]
    assert sorted(s.links) == [(r, 0, r, 0, f"https://example.org/{r}") for r in range(len(CELLS))]
    assert [(s.cell(r, 0).kind, s.cell(r, 0).value) for r in range(len(CELLS))] == [(c.kind, c.value) for c in CELLS]


def test_a_read_workbook_without_links_has_none(tmp_path):
    p, _root = written(tmp_path, linked=False)
    assert sheet.read(p).sheets[0].links == []


def test_a_link_on_a_number_is_clickable_in_the_pdf(tmp_path):
    pytest.importorskip("pypdfium2.raw")
    from test_links import links as annotations

    p, _root = written(tmp_path, cells=CELLS[:1])
    officeport.convert(p, tmp_path / "o.pdf")
    assert [(under, to) for _page, under, to in annotations(tmp_path / "o.pdf")] == [("1234.50", "https://example.org/0")]


def test_a_link_on_formatted_text_of_a_formula_is_kept(tmp_path):
    wb = Workbook()
    s = Sheet("S")
    wb.sheets.append(s)
    s.set(0, 0, Cell("ab", "s", formula='"ab"'))
    from officeport.sheet.model import Font

    s.rich[0, 0] = (("a", Font(bold=True)), ("b", None))
    links.add(s, 0, 0, 0, 0, "https://example.org/x")
    sheet.write(wb, tmp_path / "o.ods")
    assert sheet.read(tmp_path / "o.ods").sheets[0].links == [(0, 0, 0, 0, "https://example.org/x")]
