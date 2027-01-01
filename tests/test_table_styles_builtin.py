"""PowerPoint's built-in table styles named by a deck that carries no definition of them (officeport.tablestyles). The
deck theme's accents are C00000, 00B050, 0070C0, 7030A0, FFC000 and 00B0F0; dk1 is 111111, lt1 white."""

from __future__ import annotations

import pytest
import typeport
from deckmake import OD, deck

from officeport import pptx, tablestyles


@pytest.fixture(autouse=True)
def arial():
    if typeport.find_font("Arial") is None:
        pytest.skip("Arial is not installed")


ACCENTS = {1: "C00000", 2: "00B050", 3: "0070C0", 4: "7030A0", 5: "FFC000", 6: "00B0F0"}
MEDIUM2 = {0: "073A0DAA-6AF3-43AB-8588-CEC1D06C72B9", 1: "5C22544A-7EE6-4342-B048-85BDC9FD1C3A",
           2: "21E4AEA4-8DFA-4A89-87EB-49C32662AFE0", 3: "F5AB1C69-6EDB-4FF4-983F-18BD219EF322",
           4: "00A15C55-8517-42AA-B614-E9B94910E393", 5: "7DF18680-E054-41AD-8BC1-D1AEF772440D",
           6: "93296810-A885-4BE3-A3E7-6D5BEEA58F35"}
LIGHT1 = "9D7B26C5-4107-4FEC-AEDC-1716B250A1EF"


def table(guid: str, rows: int = 3) -> str:
    cell = '<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>c</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>'
    trs = f'<a:tr h="381000">{cell}{cell}</a:tr>' * rows
    return ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="T"/><p:cNvGraphicFramePr/><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1143000"/></p:xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" '
            f'bandRow="1"><a:tableStyleId>{{{guid}}}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="1270000"/>'
            f'<a:gridCol w="1270000"/></a:tblGrid>{trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')


def drawn(tmp_path, guid: str, **more):
    pages, painter = pptx.layout(deck(tmp_path / "t.pptx", [table(guid)], **more))
    ops = pages[0]["ops"]
    fills = [(op[2], op[6]) for op in ops if op[0] == "PATH" and op[2]]
    lines = [(op[3], op[4]) for op in ops if op[0] == "PATH" and op[3]]
    colours = [op[7] for op in ops if op[0] == "T"]
    return fills, lines, colours, painter.unsupported


def mix(colour: str, part: float) -> str:
    """A tint as DrawingML makes it (in linear light)."""
    def lin(v):
        return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4

    def srgb(v):
        return v * 12.92 if v <= 0.0031308 else 1.055 * v ** (1 / 2.4) - 0.055

    return "".join(f"{round(srgb(lin(int(colour[i:i + 2], 16) / 255) * part + 1 - part) * 255):02X}" for i in (0, 2, 4))


@pytest.mark.parametrize("accent", [0, 1, 2, 3, 4, 5, 6])
def test_medium_style_2_takes_its_accent(tmp_path, accent):
    colour = ACCENTS.get(accent, "111111")
    fills, lines, colours, unsupported = drawn(tmp_path, MEDIUM2[accent])
    assert [f for f, _a in fills] == [colour, colour, mix(colour, 0.4), mix(colour, 0.4), mix(colour, 0.2), mix(colour, 0.2)]
    assert ("FFFFFF", 3.0) in lines and ("FFFFFF", 1.0) in lines
    assert colours == ["FFFFFF"] * 2 + ["111111"] * 4 and not unsupported


def test_light_style_1_draws_rules_and_a_see_through_band(tmp_path):
    fills, lines, colours, unsupported = drawn(tmp_path, LIGHT1)
    assert [(f, round(a, 2)) for f, a in fills] == [("111111", 0.2), ("111111", 0.2)] and not unsupported
    assert {c for c, _w in lines} == {"111111"} and colours == ["111111"] * 6


def test_a_header_rows_own_edges_are_drawn_inside_the_table(tmp_path):
    pages, _ = pptx.layout(deck(tmp_path / "t.pptx", [table(LIGHT1)]))
    across = sorted({op[1][0][2] for op in pages[0]["ops"] if op[0] == "PATH" and op[3] and op[1][0][2] == op[1][1][2]})
    assert len(across) == 3 and across[0] == 0  # the top, under the header, the bottom; nothing between the other rows


@pytest.mark.parametrize(("part", "edge", "want"), [("firstRow", "bottom", 1), ("lastRow", "top", 2), ("firstCol", "right", 3),
                                                    ("lastCol", "left", 4), ("wholeTbl", "bottom", 0)])
def test_each_parts_own_inner_edge(tmp_path, part, edge, want):
    """A definition giving only this edge: a region's own edge is drawn inside the table, the whole table's only at its
    rim."""
    own = (f'<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:tblStyle styleId="{{{LIGHT1}}}">'
           f'<a:{part}><a:tcStyle><a:tcBdr><a:{edge}><a:ln w="63500"><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill>'
           f'</a:ln></a:{edge}></a:tcBdr></a:tcStyle></a:{part}></a:tblStyle></a:tblStyleLst>').encode()
    text = table(LIGHT1).replace('firstRow="1" ', 'firstRow="1" lastRow="1" firstCol="1" lastCol="1" ')
    pages, _ = pptx.layout(deck(tmp_path / "t.pptx", [text], parts={"ppt/tableStyles.xml": own},
                                pres_rels=f'<Relationship Id="rId99" Type="{OD}/tableStyles" Target="tableStyles.xml"/>'))
    found = [op[1] for op in pages[0]["ops"] if op[0] == "PATH" and op[3] == "ABCDEF"]
    flat = {s[0][2] for s in found if s[0][2] == s[1][2]}
    tall = {s[0][1] for s in found if s[0][1] == s[1][1]}
    height = max(flat or {0})
    if want == 1:
        assert len(flat) == 1 and height < 45 and not tall  # under row 0 of three 30 pt rows
    elif want == 2:
        assert len(flat) == 1 and height > 45 and not tall
    elif want in (3, 4):
        assert tall == {100.0} and not flat
    else:
        assert len(flat) == 1 and height > 75  # only the table's bottom


def test_light_style_2_fills_its_header_from_the_theme(tmp_path):
    fills, _lines, colours, unsupported = drawn(tmp_path, "F2DE63D5-997A-4646-A377-4702673A728D")
    assert [f for f, _a in fills] == ["0070C0", "0070C0"] and colours[:2] == ["FFFFFF"] * 2 and not unsupported


@pytest.mark.parametrize(("guid", "accent"), [("3C2FFA5D-87B4-456A-9821-1D502468CF0F", 1),
                                              ("08FB837D-C827-4EFA-A057-4D05807E0F7C", 6),
                                              ("D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7", 1)])
def test_a_themed_style_paints_behind_the_whole_table(tmp_path, guid, accent):
    fills, _lines, _colours, unsupported = drawn(tmp_path, guid)
    assert fills[0][0] == ACCENTS[accent] and not unsupported


def test_dark_style_1_and_medium_style_4(tmp_path):
    fills, _lines, colours, unsupported = drawn(tmp_path, "125E5076-3810-47DD-B79F-674D7AD40C01")
    assert fills[0][0] == "111111" and ACCENTS[1] in [f for f, _a in fills] and colours == ["FFFFFF"] * 6 and not unsupported
    fills, lines, _colours, unsupported = drawn(tmp_path, "69CF1AB2-1976-4502-BF36-3FF5EA218861")
    assert fills[0][0] == mix("C00000", 0.2) and ("C00000", 1.0) in lines and not unsupported


@pytest.mark.parametrize("guid", ["8EC20E35-A176-4012-BC5E-935CFFF8708E", "0E3FDE45-AF77-4B5C-9715-49D594BDF05E", "nonsense"])
def test_a_style_that_is_not_known_stays_named_and_uncoloured(tmp_path, guid):
    fills, lines, _colours, unsupported = drawn(tmp_path, guid)
    assert not fills and not lines and unsupported["built-in table styles not in the file"] == 1


def test_the_definition_in_the_file_wins(tmp_path):
    own = (f'<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:tblStyle styleId="{{{LIGHT1}}}">'
           '<a:wholeTbl><a:tcStyle><a:fill><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl>'
           '</a:tblStyle></a:tblStyleLst>').encode()
    fills, _lines, _colours, unsupported = drawn(
        tmp_path, LIGHT1, parts={"ppt/tableStyles.xml": own},
        pres_rels=f'<Relationship Id="rId99" Type="{OD}/tableStyles" Target="tableStyles.xml"/>')
    assert {f for f, _a in fills} == {"ABCDEF"} and not unsupported


def test_every_built_in_definition_reads(tmp_path):
    for guid in tablestyles._BY_GUID:
        style = tablestyles.builtin(guid)
        assert style.get("styleId") == guid and "{x}" not in str(list(style.iter()))
        assert not drawn(tmp_path, guid.strip("{}"))[3]
    assert len(tablestyles._BY_GUID) == 19 and tablestyles.builtin("") is None
