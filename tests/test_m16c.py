"""The rules of M16 16c, each on a small document built in code: East Asian lines spread when justified, right-to-left
paragraphs and Arabic joining, vertically merged cells, charts from their cached values, preset shapes, text keeping
its colour and width after a fill in the PDF, floating tables and endnotes."""

from __future__ import annotations

import itertools

import pytest
import typeport
from fixtures import NS, para, write_docx

import officeport
from officeport import chart as charts
from officeport import docx, layout, pdf


def texts(page: dict) -> list[tuple[float, float, str]]:
    return [(op[1], op[2], "".join(op[6])) for op in page["ops"] if op[0] == "T"]


def pages_of(tmp_path, body: str, **extra) -> list:
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "a.docx", body, **extra)))
    return pages


def need(family: str) -> None:
    if typeport.find_font(family) is None:
        pytest.skip(f"{family} is not installed")


# --- East Asian lines -----------------------------------------------------------------------------------------------

def test_a_justified_chinese_line_spreads_its_room_between_the_characters(tmp_path):
    need("SimSun")
    text = "在计划和预算委员会第三十九届会议上秘书处提交了关于设立多雇主计划最新情况的文件" * 3
    rpr = '<w:rFonts w:ascii="SimSun" w:eastAsia="SimSun" w:hAnsi="SimSun"/><w:sz w:val="22"/>'
    page = pages_of(tmp_path, para(text, '<w:jc w:val="both"/>', rpr))[0]
    first = [op for op in page["ops"] if op[0] == "T"]
    # the first line reaches the right margin (595.3 - 72 = 523.3 pt) although 11 pt characters don't fill it exactly
    line = [op for op in first if abs(op[2] - first[0][2]) < 0.01]
    last = max(line, key=lambda op: op[1])
    assert last[1] + 11.0 == pytest.approx(523.3, abs=0.05)
    gaps = sorted({round(b[1] - a[1], 3) for a, b in itertools.pairwise(line)})
    assert len(line) > 30 and min(gaps) > 11.0  # every character moved apart, not only at spaces


# --- right to left --------------------------------------------------------------------------------------------------

RTL = '<w:rFonts w:cs="Arial"/><w:rtl/><w:sz w:val="24"/><w:szCs w:val="24"/>'


def test_a_right_to_left_paragraph_starts_at_the_right_margin(tmp_path):
    need("Arial")
    page = pages_of(tmp_path, para("مرحبا بالعالم", "<w:bidi/>", RTL))[0]
    ops = [op for op in page["ops"] if op[0] == "T"]
    words = sorted(op[1] for op in ops if "".join(op[6]).strip())
    assert words[0] > 400  # the two words sit at the right end of a line from 72 to 523.3 pt
    assert words[-1] > words[0]  # the first word read ("مرحبا") is the one on the right


def test_in_a_right_to_left_paragraph_right_alignment_is_the_left_margin(tmp_path):
    need("Arial")
    page = pages_of(tmp_path, para("مرحبا بالعالم", '<w:bidi/><w:jc w:val="right"/>', RTL))[0]
    ops = [op for op in page["ops"] if op[0] == "T"]
    assert min(op[1] for op in ops) == pytest.approx(72.0, abs=0.01)


def test_arabic_letters_are_joined_and_the_text_layer_keeps_the_letters(tmp_path):
    need("Arial")
    page = pages_of(tmp_path, para("سلام", "<w:bidi/>", RTL))[0]
    (op,) = [op for op in page["ops"] if op[0] == "T"]
    face = op[3]
    # seen, lam, alef, meem: from left to right an isolated meem, the lam-alef ligature (joined to the seen before it)
    # and an initial seen; each glyph's text is its letters
    assert op[5] == tuple(face.char(ch)[0] for ch in "ﻡﻼﺳ")
    assert op[6] == ("م", "لا", "س")


def test_numbers_and_latin_words_keep_their_order_inside_right_to_left_text(tmp_path):
    need("Arial")
    page = pages_of(tmp_path, para("في عام 2026 قال WIPO", "<w:bidi/>", RTL))[0]
    shown = [(op[1], "".join(op[6])) for op in page["ops"] if op[0] == "T" and "".join(op[6]).strip()]
    shown.sort()
    words = [t for _x, t in shown]
    assert words == ["WIPO", "لاق", "2026", "ماع", "يف"]


def test_complex_script_text_takes_its_own_size(tmp_path):
    need("Arial")
    page = pages_of(tmp_path, para("سلام", "<w:bidi/>", '<w:rFonts w:cs="Arial"/><w:rtl/><w:sz w:val="20"/><w:szCs w:val="32"/>'))[0]
    (op,) = [op for op in page["ops"] if op[0] == "T"]
    assert op[4] == 16.0


def test_brackets_in_right_to_left_text_are_mirrored(tmp_path):
    need("Arial")
    page = pages_of(tmp_path, para("(سلام)", "<w:bidi/>", RTL))[0]
    (op,) = [op for op in page["ops"] if op[0] == "T"]
    text = "".join(op[6])
    assert text[0] == "(" and text[-1] == ")"  # the closing bracket of the reading order is drawn on the left as "("


# --- vertically merged cells ----------------------------------------------------------------------------------------

def cell(text: str, merge: str = "") -> str:
    vm = f'<w:vMerge w:val="{merge}"/>' if merge == "restart" else ("<w:vMerge/>" if merge else "")
    return f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{vm}</w:tcPr>{para(text)}</w:tc>'


def table(rows: list[str]) -> str:
    return ('<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>'
            '<w:gridCol w:w="2000"/></w:tblGrid>' + "".join(f"<w:tr>{r}</w:tr>" for r in rows) + "</w:tbl>")


def test_a_merged_cell_does_not_make_its_first_row_taller(tmp_path):
    need("Arial")
    tall = "</w:t></w:r></w:p><w:p><w:r><w:t>".join(["line"] * 3)
    body = table([cell(tall, "restart") + cell("A"), cell("", "continue") + cell("B"), cell("", "continue") + cell("C")])
    page = pages_of(tmp_path, body + para("after"))[0]
    by_text = {t: y for _x, y, t in texts(page)}
    # three rows of one line each hold the three lines of the merged cell: rows A, B, C one line apart
    assert by_text["B"] - by_text["A"] == pytest.approx(by_text["C"] - by_text["B"], abs=0.01)
    assert by_text["B"] - by_text["A"] < 20


def test_a_merged_cell_taller_than_its_rows_makes_the_last_one_taller(tmp_path):
    need("Arial")
    tall = "</w:t></w:r></w:p><w:p><w:r><w:t>".join(["line"] * 6)
    body = table([cell(tall, "restart") + cell("A"), cell("", "continue") + cell("B")])
    page = pages_of(tmp_path, body + para("after"))[0]
    lines = [y for _x, y, t in texts(page) if t == "line"]
    by_text = {t: y for _x, y, t in texts(page)}
    assert by_text["after"] > max(lines)  # the text after the table comes after all six lines


# --- charts ---------------------------------------------------------------------------------------------------------

C_NS = ('xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')


def chart_xml(kind: str = "bar", extra: str = "", labels: str = '<c:dLbls><c:showVal val="1"/></c:dLbls>',
              values=(28, 22, 19, 30), fmt: str = "General", title: str = "VC deals") -> str:
    pts = "".join(f'<c:pt idx="{k}"><c:v>{v}</c:v></c:pt>' for k, v in enumerate(values))
    cats = "".join(f'<c:pt idx="{k}"><c:v>{2020 + k}</c:v></c:pt>' for k in range(len(values)))
    body = {"bar": '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>',
            "line": '<c:lineChart><c:grouping val="standard"/>',
            "pie": '<c:pieChart><c:varyColors val="1"/>'}[kind]
    end = {"bar": "</c:barChart>", "line": "</c:lineChart>", "pie": "</c:pieChart>"}[kind]
    return (f'<?xml version="1.0" encoding="UTF-8"?><c:chartSpace {C_NS}><c:chart>'
            f'<c:title><c:tx><c:rich><a:p><a:r><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx></c:title>'
            f'<c:autoTitleDeleted val="0"/><c:plotArea>{body}<c:ser><c:idx val="0"/><c:order val="0"/>'
            f'<c:tx><c:v>Deals</c:v></c:tx>{labels}<c:cat><c:strLit><c:ptCount val="{len(values)}"/>{cats}</c:strLit></c:cat>'
            f'<c:val><c:numLit><c:formatCode>{fmt}</c:formatCode><c:ptCount val="{len(values)}"/>{pts}</c:numLit></c:val>'
            f'</c:ser>{extra}{end}<c:catAx><c:axId val="1"/><c:delete val="0"/></c:catAx>'
            '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:majorGridlines/><c:numFmt formatCode="#,##0" sourceLinked="0"/>'
            '</c:valAx></c:plotArea></c:chart></c:chartSpace>')


def chart_docx(tmp_path, xml: str, anchor: bool = False):
    graphic = ('<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData '
               'uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart '
               'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId9"/></a:graphicData></a:graphic>')
    if anchor:
        drawing = ('<wp:anchor behindDoc="0"><wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>'
                   '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
                   '<wp:extent cx="3810000" cy="2540000"/><wp:wrapTopAndBottom/>' + graphic + "</wp:anchor>")
    else:
        drawing = '<wp:inline><wp:extent cx="3810000" cy="2540000"/>' + graphic + "</wp:inline>"
    body = f"<w:p><w:r><w:drawing>{drawing}</w:drawing></w:r></w:p>" + para("after")
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
            'relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/chart" Target="charts/chart1.xml"/></Relationships>')
    return write_docx(tmp_path / "c.docx", body, extra={"word/_rels/document.xml.rels": rels, "word/charts/chart1.xml": xml})


def test_a_column_chart_is_drawn_with_its_title_values_and_labels(tmp_path):
    need("Calibri")
    path = chart_docx(tmp_path, chart_xml())
    pages, _engine = layout.layout(docx.read(path))
    shown = [t for _x, _y, t in texts(pages[0])]
    for word in ("VC deals", "28", "22", "19", "30", "2020", "2023", "0", "35"):
        assert word in shown, word
    bars = [op for op in pages[0]["ops"] if op[0] == "R" and op[5] == charts.ACCENTS[0]]
    heights = [round(op[4], 1) for op in bars]
    assert len(bars) == 4 and heights.index(max(heights)) == 3  # 30 is the tallest bar
    assert max(heights) / min(heights) == pytest.approx(30 / 19, rel=0.01)
    report = officeport.convert(path, tmp_path / "c.pdf")
    assert not any("chart" in name for name in report["unsupported"])


def test_a_floating_chart_is_drawn_too(tmp_path):
    need("Calibri")
    pages, _engine = layout.layout(docx.read(chart_docx(tmp_path, chart_xml(), anchor=True)))
    assert "VC deals" in [t for _x, _y, t in texts(pages[0])]


def test_a_line_chart_draws_its_line_and_leaves_out_deleted_labels(tmp_path):
    need("Calibri")
    labels = ('<c:dLbls><c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl><c:numFmt formatCode="#,##0" '
              'sourceLinked="0"/><c:showVal val="1"/></c:dLbls>')
    xml = chart_xml("line", labels=labels, values=(7015, 6965, 8942))
    pages, _engine = layout.layout(docx.read(chart_docx(tmp_path, xml)))
    shown = [t for _x, _y, t in texts(pages[0])]
    assert "7,015" in shown and "8,942" in shown and "6,965" not in shown
    lines = [op for op in pages[0]["ops"] if op[0] == "L" and op[5] == 2.25]
    assert len(lines) == 2


def test_a_pie_chart_draws_its_slices_in_proportion(tmp_path):
    need("Calibri")
    pages, _engine = layout.layout(docx.read(chart_docx(tmp_path, chart_xml("pie", values=(1, 1, 2)))))
    slices = [op for op in pages[0]["ops"] if op[0] == "P"]
    assert len(slices) == 3
    sizes = [len(op[3]) for op in slices]  # points along each slice's arc, two degrees apart
    assert sizes[2] == pytest.approx(sizes[0] * 2, rel=0.05)


def test_chart_numbers_follow_their_format():
    assert charts.number(8942, "#,##0") == "8,942"
    assert charts.number(0.256, "0.0%") == "25.6%"
    assert charts.number(3.0, "General") == "3"
    assert charts.number(1234.5, '"$"#,##0.00') == "$1,234.50"


def test_value_axis_steps_are_round_numbers():
    c = charts.Chart(series=[charts.Series(vals=[28, 22, 19, 30, 23, 32])])
    assert charts.scale(c) == (0.0, 35.0, 5.0)
    c = charts.Chart(series=[charts.Series(vals=[100.0])])
    assert charts.scale(c) == (0.0, 120.0, 20.0)


# --- preset shapes and colours --------------------------------------------------------------------------------------

def shape_docx(tmp_path, geometry: str = "ellipse") -> object:
    sp = ('<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr>'
          f'<a:prstGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="{geometry}"/>'
          '<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="FF0000"/></a:solidFill>'
          '</wps:spPr><wps:bodyPr/></wps:wsp>')
    drawing = ('<wp:anchor behindDoc="1"><wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH>'
               '<wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV>'
               '<wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><a:graphic xmlns:a="http://schemas.openxmlformats.org/'
               'drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
               + sp + "</a:graphicData></a:graphic></wp:anchor>")
    return write_docx(tmp_path / "s.docx", f"<w:p><w:r><w:drawing>{drawing}</w:drawing></w:r></w:p>")


def test_a_preset_shape_is_drawn_with_its_fill(tmp_path):
    pages, _engine = layout.layout(docx.read(shape_docx(tmp_path)))
    (shape,) = [op for op in pages[0]["ops"] if op[0] == "PATH"]
    assert shape[2] == "FF0000"
    xs = [v for seg in shape[1] for v in seg[1::2]]
    assert min(xs) == pytest.approx(100.0, abs=0.01) and max(xs) == pytest.approx(200.0, abs=0.01)


def test_every_preset_shape_is_drawn_and_nothing_is_counted(tmp_path):
    report = officeport.convert(shape_docx(tmp_path, "cloudCallout"))
    assert not report["unsupported"].get("floating shape or chart (not drawn)")


def test_text_after_a_fill_is_drawn_black(tmp_path):
    need("Arial")
    shaded = '<w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/>'
    path = write_docx(tmp_path / "f.docx", para("first") + para("shaded", shaded) + para("plain"))
    out = pdf.PdfOut(path)
    pages, _engine = layout.layout(docx.read(path))
    content = out.content(pages[0])[0].decode()
    # after the grey fill ("0.87 g ... re f") the plain text sets black again before it is drawn
    fill_at = content.index("re f")
    text_at = content.index("BT", fill_at)
    assert "0 g" in content[text_at:content.index("Tj", text_at)]


def test_text_after_a_stretched_run_and_a_fill_is_drawn_at_its_own_width(tmp_path):
    need("Arial")
    shaded = '<w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/>'
    path = write_docx(tmp_path / "w.docx", para("wide", rpr='<w:w w:val="200"/>') + para("plain", shaded))
    out = pdf.PdfOut(path)
    pages, _engine = layout.layout(docx.read(path))
    content = out.content(pages[0])[0].decode()
    # horizontal scale (Tz) outlives ET: the plain text after the fill must not be drawn at the wide run's 200 %
    last_tj = content.rindex("Tj")
    scales = [line for line in content[:last_tj].splitlines() if line.endswith(" Tz")]
    assert scales and scales[-1] == "100 Tz"


# --- floating tables ------------------------------------------------------------------------------------------------

def floating_table(anchor: str, x: int, y: int, rows: int = 1, height: int = 1440, width: int = 6000) -> str:
    # rows 72 pt tall (trHeight 1440) by default, 6,000 twips wide (300 pt)
    pos = f'<w:tblpPr w:vertAnchor="{anchor}" w:horzAnchor="page" w:tblpX="{x}" w:tblpY="{y}"/>'
    row = (f'<w:tr><w:trPr><w:trHeight w:val="{height}"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="' + str(width) + '" w:type="dxa"/>'
           '</w:tcPr>{}</w:tc></w:tr>')
    cells = [row.format(para("Header cell" if k == 0 else f"Row {k}")) for k in range(rows)]
    return ('<w:tbl><w:tblPr>' + pos + '<w:tblW w:w="' + str(width) + '" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="'
            + str(width) + '"/></w:tblGrid>' + "".join(cells) + '</w:tbl>')


def test_a_table_placed_against_the_page_sits_there_and_the_text_goes_below_it(tmp_path):
    need("Arial")
    body = floating_table("page", 720, 360, width=10000) + para("Body", '<w:spacing w:before="120" w:after="0"/>')
    page = pages_of(tmp_path, body)[0]
    found = {t: (x, y) for x, y, t in texts(page)}
    # the table at 36 pt from the page's left edge (its cell's text 5.4 pt in) and 18 pt from its top, above the
    # 72 pt top margin; the paragraph after it starts below its 72 pt row and keeps its 6 pt before
    assert found["Header cell"][0] == pytest.approx(36 + 5.4, abs=0.1)
    assert 18 < found["Header cell"][1] < 18 + 72
    assert 8 < found["Body"][1] - (18 + 72 + 6) < 15  # its baseline 11.3 pt below that (5.3 without the 6 pt)


def test_a_table_placed_against_its_paragraph_stays_in_the_flow_and_breaks_across_pages(tmp_path):
    need("Arial")
    body = para("Before") + floating_table("text", 720, 0, rows=60, height=400) + para("After")
    pages = pages_of(tmp_path, body)
    first = {t: (x, y) for x, y, t in texts(pages[0])}
    assert first["Before"][1] < first["Header cell"][1]
    # 60 rows of 20 pt do not fit on one page: the table goes on over the next
    assert len(pages) >= 2 and any(t.startswith("Row ") for _x, _y, t in texts(pages[1]))


# --- endnotes -------------------------------------------------------------------------------------------------------

def test_endnotes_are_numbered_in_the_text_and_follow_the_last_line(tmp_path):
    need("Arial")
    ref = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="{}"/></w:r>'
    body = (f'<w:p><w:r><w:t>First claim</w:t></w:r>{ref.format(2)}</w:p>'
            f'<w:p><w:r><w:t>Second claim</w:t></w:r>{ref.format(1)}</w:p>' + para("Last line of the text"))
    notes = ('<?xml version="1.0" encoding="UTF-8"?><w:endnotes ' + NS + '>'
             '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>'
             '<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> Note one.</w:t></w:r></w:p></w:endnote>'
             '<w:endnote w:id="2"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> Note two.</w:t></w:r></w:p></w:endnote>'
             '</w:endnotes>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
            'relationships"><Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/endnotes" Target="endnotes.xml"/></Relationships>')
    path = write_docx(tmp_path / "e.docx", body, extra={"word/_rels/document.xml.rels": rels, "word/endnotes.xml": notes})
    pages, _engine = layout.layout(docx.read(path))
    shown = texts(pages[0])
    words = [t for _x, _y, t in shown]
    assert "i" in words and "ii" in words  # Word numbers endnotes i, ii, iii unless the document says otherwise
    y = {key: next(y for _x, y, t in shown if key in t) for key in ("Last line", "Note two", "Note one")}
    # the note referred to first (id 2) comes first, both after the document's last line
    assert y["Last line"] < y["Note two"] < y["Note one"]
    assert "endnotes" not in officeport.convert(path)["unsupported"]
