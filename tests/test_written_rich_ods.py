"""Mixed formatting inside one cell, written to .ods as spans."""

from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from dataclasses import replace

import pytest

from officeport.sheet import read, write
from officeport.sheet.model import RICH, Cell, Font, Sheet, Style, Workbook

PLAIN = Font("Arial", 11.0)
ALL = Font("Arial", 11.0, bold=True, italic=True, underline="single", strike=True, color="C00000", vert="superscript")


def book(runs, style=PLAIN, link: bool = False) -> Workbook:
    text = "".join(t for t, _f in runs)
    sheet = Sheet("S", rows={0: {0: Cell(text, "s", style=1)}}, rich={(0, 0): tuple(runs)})
    if link:
        sheet.links = [(0, 0, 0, 0, "https://example.org/")]
    return Workbook(sheets=[sheet], styles=[Style(), Style(font=style)])


def back(wb, tmp_path):
    write(wb, tmp_path / "out.ods")
    return read(tmp_path / "out.ods")


def shown(wb):
    """Each character with the font it is shown in."""
    s = wb.sheets[0]
    own = wb.styles[s.cell(0, 0).style].font
    runs = s.rich.get((0, 0)) or ((s.cell(0, 0).value, None),)
    return [(ch, own if f is None else f) for t, f in runs for ch in t]


def content(tmp_path) -> str:
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        data = z.read("content.xml")
    ET.fromstring(data)
    return data.decode()


@pytest.mark.parametrize("change", [{"bold": True}, {"italic": True}, {"underline": "single"}, {"underline": "double"},
                                    {"strike": True}, {"color": "00AA00"}, {"vert": "subscript"}, {"size": 16.0},
                                    {"name": "Courier New"}])
def test_each_property_of_a_run_comes_back(tmp_path, change):
    wb = book([("ab ", None), ("cd", replace(PLAIN, **change)), (" ef", None)])
    got = back(wb, tmp_path)
    assert shown(got) == shown(wb)
    assert RICH not in wb.lost


def test_a_run_without_what_its_cell_has_says_so(tmp_path):
    wb = book([("all ", None), ("none", PLAIN)], style=ALL)
    assert shown(back(wb, tmp_path)) == shown(wb)


def test_spaces_tabs_and_lines_across_runs(tmp_path):
    bold = replace(PLAIN, bold=True)
    wb = book([("a  ", bold), ("  b\nc ", None), ("\n\td & <e>", bold), ("\n", None)])
    got = back(wb, tmp_path)
    assert got.sheets[0].cell(0, 0).value == wb.sheets[0].cell(0, 0).value
    # a line break stands between two paragraphs, where no span can give it a font
    assert [x for x in shown(got) if x[0] != "\n"] == [x for x in shown(wb) if x[0] != "\n"]


def test_spaces_and_line_breaks_are_written_as_odf_has_them(tmp_path):
    wb = book([("a\nb  ", replace(PLAIN, bold=True))])
    write(wb, tmp_path / "out.ods")
    x = content(tmp_path)
    assert x.count("<text:p><text:span ") == 2 and '<text:s text:c="1"/>' in x


def test_a_link_and_runs_together(tmp_path):
    wb = book([("go ", None), ("here", replace(PLAIN, bold=True))], link=True)
    got = back(wb, tmp_path)
    assert shown(got) == shown(wb) and got.sheets[0].links
    assert content(tmp_path).count("<text:a ") == 1


def test_runs_of_one_font_share_a_style_and_their_font_is_declared(tmp_path):
    other = Font("Courier New", 11.0)
    wb = book([("a", other), ("b", None), ("c", other)])
    write(wb, tmp_path / "out.ods")
    x = content(tmp_path)
    assert x.count('style:family="text"') == 1 and x.count("<text:span ") == 2
    assert '<style:font-face style:name="Courier New"' in x


def test_plain_cells_get_no_spans(tmp_path):
    wb = book([("plain", None)])
    wb.sheets[0].rich = {}
    write(wb, tmp_path / "out.ods")
    x = content(tmp_path)
    assert "text:span" not in x and 'style:family="text"' not in x


def test_runs_that_do_not_spell_the_cell_are_named(tmp_path):
    wb = book([("ab", replace(PLAIN, bold=True))])
    wb.sheets[0].rows[0][0].value = "other"
    got = back(wb, tmp_path)
    assert got.sheets[0].cell(0, 0).value == "other" and not got.sheets[0].rich
    assert wb.lost[RICH] == 1


def test_text_files_still_name_them(tmp_path):
    wb = book([("ab", replace(PLAIN, bold=True))])
    write(wb, tmp_path / "out.csv")
    assert wb.lost[RICH] == 1


def test_rows_with_larger_text_size_themselves_and_others_keep_the_sheets_height(tmp_path):
    big = Style(font=replace(PLAIN, size=30.0))
    wb = book([("a", None), ("b", replace(PLAIN, size=24.0))])
    s = wb.sheets[0]
    wb.styles.append(big)
    for r, style in ((1, len(wb.styles) - 1), (2, 0), (3, len(wb.styles) - 1), (5, len(wb.styles) - 1)):
        s.set(r, 0, Cell(f"row {r}", "s", style=style))
    s.merges.append((3, 0, 4, 0))  # a merged cell does not size its row
    s.row_heights[5] = 20.0  # nor does text where the row has a height
    write(wb, tmp_path / "out.ods")
    got = read(tmp_path / "out.ods").sheets[0]
    assert not {0, 1} & set(got.row_heights)
    assert [got.row_heights.get(r, 15.0) for r in (2, 3, 5)] == pytest.approx([15.0, 15.0, 20.0], abs=0.01)
    x = content(tmp_path)
    tall = [72 * float(s.split('row-height="')[1].split('in"')[0]) for s in x.split('<style:table-row-properties')[1:] if 'height="true"' in s.split('/>')[0]]
    assert len(tall) == 2 and 29 < min(tall) < 33 and 37 < max(tall) < 41


def test_zeros_print(tmp_path):
    wb = book([("a", None)])
    write(wb, tmp_path / "out.ods")
    with zipfile.ZipFile(tmp_path / "out.ods") as z:
        said = z.read("styles.xml").decode()
    assert "zero-values" in said and "zeros" not in said
