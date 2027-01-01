"""How a chart looks beside Office's: its axes' titles, turned labels, marks, a second axis, a logarithmic one, lines among
columns, the places a file gives by hand, what is drawn over it, and that a written file keeps all of it. Also the lines of
a table, which take their width from the rows below them, and symbol fonts this computer has not got."""

from __future__ import annotations

import itertools
import xml.etree.ElementTree as ET

import pytest
import typeport
from deckmake import OD, deck
from fixtures import para, write_docx
from test_m16c import C_NS, chart_docx, texts

from officeport import chart as charts
from officeport import docx, layout, odp, odpwrite, odtwrite, pptx, pptxwrite

TXT = ('<c:txPr><a:bodyPr rot="{rot}"/><a:p><a:pPr><a:defRPr sz="{size}"/></a:pPr></a:p></c:txPr>')


def measure(string, style):
    """A made-up font: half as wide as high, so the sums can be done by hand."""
    size = style.size
    return len(string) * size / 2, size * 0.8, size * 0.2, lambda x, y: [("T", x, y, None, size, [], [string], style.color)]


def series(values, k: int = 0, name: str = "S", more: str = "", cats=None, code: str = "General", labels: str = "") -> str:
    cats = cats or [f"c{i}" for i in range(len(values))]
    named = "".join(f'<c:pt idx="{i}"><c:v>{c}</c:v></c:pt>' for i, c in enumerate(cats) if c is not None)
    points = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(values))
    return (f'<c:ser><c:idx val="{k}"/><c:order val="{k}"/><c:tx><c:v>{name}</c:v></c:tx>{more}{labels}<c:cat><c:strLit><c:ptCount '
            f'val="{len(cats)}"/>{named}</c:strLit></c:cat><c:val><c:numLit><c:formatCode>{code}</c:formatCode><c:ptCount '
            f'val="{len(values)}"/>{points}</c:numLit></c:val></c:ser>')


def titled(text: str, rot: int = 0) -> str:
    return (f'<c:title><c:tx><c:rich><a:bodyPr rot="{rot}"/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx></c:title>')


def space(groups: str, cat: str = "", val: str = "", more: str = "", after: str = "", scaling: str = "") -> ET.Element:
    return ET.fromstring(
        f'<c:chartSpace {C_NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea>{groups}'
        f'<c:catAx><c:axId val="1"/><c:delete val="0"/>{cat}<c:crossAx val="2"/></c:catAx>'
        f'<c:valAx><c:axId val="2"/><c:scaling>{scaling}</c:scaling><c:delete val="0"/><c:majorGridlines/>{val}<c:crossAx val="1"/></c:valAx>'
        f'{more}</c:plotArea>{after}</c:chart><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr></a:p></c:txPr></c:chartSpace>')


def group(kind: str, inside: str, axes=(1, 2)) -> str:
    start = {"bar": '<c:barDir val="col"/><c:grouping val="clustered"/>', "line": '<c:grouping val="standard"/>'}[kind]
    return f'<c:{kind}Chart>{start}{inside}' + "".join(f'<c:axId val="{a}"/>' for a in axes) + f'</c:{kind}Chart>'


SECOND = ('<c:valAx><c:axId val="4"/><c:scaling><c:max val="6"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="r"/>'
          + titled("Per million", -5400000) +
          '<c:numFmt formatCode="0.0" sourceLinked="0"/><c:crossAx val="3"/><c:crosses val="max"/><c:majorUnit val="2"/></c:valAx>'
          '<c:catAx><c:axId val="3"/><c:delete val="1"/><c:crossAx val="4"/></c:catAx>')


def mixed() -> ET.Element:
    """Columns on the left axis, a line on the right one."""
    return space(group("bar", series([10, 30, 20], 0, "Staff")) + group("line", series([1, 5, 3], 1, "Share"), (3, 4)),
                 cat=titled("Group"), val=titled("People", -5400000), more=SECOND)


def words(ops) -> dict:
    return {"".join(op[6]): op for op in ops if op[0] == "T"}


def spots(ops) -> dict:
    """Where each text stands on the page, whatever it was moved or turned with, and whether it is turned."""
    out, moves = {}, []
    for op in ops:
        if op[0] == "X+":
            moves.append(op[1:7])
        elif op[0] == "X-":
            moves.pop()
        elif op[0] == "T":
            x, y = op[1], op[2]
            for a, b, c, d, e, f in reversed(moves):
                x, y = a * x + c * y + e, b * x + d * y + f
            out["".join(op[6])] = (x, y, any(abs(m[1]) > 0.1 for m in moves))
    return out


# --- reading and drawing ----------------------------------------------------------------------------------------------

def test_both_axes_titles_are_drawn_beside_their_axes():
    ch = charts.read(mixed())
    assert (ch.cat_title.text, ch.cat_title.turn, ch.val_title.text, ch.val_title.turn) == ("Group", 0, "People", 90)
    ops = charts.draw(ch, 400, 300, measure)
    shown = spots(ops)
    assert {"Group", "People", "Per million"} <= set(shown)
    assert shown["Group"][1] > max(shown[c][1] for c in ("c0", "c1", "c2")) and not shown["Group"][2]  # under the categories
    assert shown["People"][2] and shown["People"][0] < shown["0"][0]  # turned, left of the figures
    assert shown["Per million"][2] and shown["Per million"][0] > shown["6.0"][0]
    middle = (shown["0"][1] + shown["35"][1]) / 2
    assert shown["People"][1] == pytest.approx(middle + len("People") * 9 / 4, abs=6)  # it climbs, centred on the axis


def test_a_second_axis_has_its_own_marks_and_measures_its_own_series():
    ch = charts.read(mixed())
    assert [(s.kind or ch.kind, s.second) for s in ch.series] == [("col", False), ("line", True)]
    assert (ch.second.low, ch.second.high, ch.second.unit, ch.second.fmt) == (0, 6, 2, "0.0")
    ops = charts.draw(ch, 400, 300, measure)
    shown = words(ops)
    assert {"0.0", "2.0", "4.0", "6.0"} <= set(shown)
    left, right = shown["0"][1], shown["6.0"][1]
    assert shown["6.0"][2] == pytest.approx(shown["35"][2])  # both axes end at the top
    assert left < 60 and right > 340
    bars = [op for op in ops if op[0] == "R"]
    assert len(bars) == 3
    foot = max(op[2] + op[4] for op in bars)
    top = shown["6.0"][2] - 10 * 0.3  # the middle of the figure is where its mark stands
    line = [op for op in ops if op[0] == "L" and op[5] == 2.25]
    assert len(line) == 2
    assert (foot - line[0][4]) / (foot - top) == pytest.approx(5 / 6, abs=0.01)  # five of the right axis' six


def test_category_labels_turned_by_the_file_climb_to_their_marks():
    root = space(group("line", series([1, 2, 3])), cat=TXT.format(rot=-2700000, size=900))
    ch = charts.read(root)
    assert ch.cat_turn == 45
    straight = charts.draw(charts.read(space(group("line", series([1, 2, 3])))), 300, 200, measure)
    turned = charts.draw(ch, 300, 200, measure)

    def axis(ops):
        return max(op[2] for op in ops if op[0] == "L" and op[2] == op[4])

    assert axis(turned) < axis(straight)  # they need more room below
    assert sum(op[0] in ("A+", "X+") for op in turned) == 3
    ends = []
    for k, op in enumerate(turned):
        if op[0] == "X+":
            ends.append(op[5] + op[1] * (turned[k + 1][1] + len("c0") * 9 / 2))
    marks = [op[1] for op in turned if op[0] == "PATH" or (op[0] == "L" and op[5] == 2.25)] + \
        [op[3] for op in turned if op[0] == "L" and op[5] == 2.25][-1:]
    assert ends == pytest.approx(marks, abs=4)  # each ends under its point


@pytest.mark.parametrize(("size", "top"), [(900, "£1,000,000"), (900, "£100")])
def test_a_logarithmic_axis_has_a_mark_every_power(size, top):
    high = 10 ** (len(top.replace(",", "")) - 2)
    root = space(group("line", series([high / 10, high / 2, 20])), val='<c:numFmt formatCode="&quot;£&quot;#,##0" sourceLinked="0"/>',
                 scaling=f'<c:logBase val="10"/><c:max val="{high}"/><c:min val="10"/>')
    ch = charts.read(root)
    assert ch.log == 10
    shown = words(charts.draw(ch, 400, 300, measure))
    marks = sorted((op[2], s) for s, op in shown.items() if s.startswith("£"))
    assert marks[0][1] == top and marks[-1][1] == "£10"
    gaps = [b[0] - a[0] for a, b in itertools.pairwise(marks)]
    assert max(gaps) - min(gaps) < 0.01  # a power of ten is the same way each time


@pytest.mark.parametrize(("values", "length", "size", "found"), [
    ((19, 32), 160, 9.0, (0, 35, 5)),
    ((1, 39), 166, 9.0, (0, 45, 5)),
    ((101, 517), 116, 11.0, (0, 600, 100)),
    ((5361, 10375), 116, 11.0, (0, 12000, 2000)),
    ((5, 73), 304, 14.0, (0, 80, 10)),
])
def test_the_value_axis_ends_and_steps_as_offices_does(values, length, size, found):
    """Lengths, sizes and values of charts Office drew."""
    ch = charts.Chart(series=[charts.Series(vals=[float(v) for v in values])], axis_style=charts.TextStyle(size))
    assert charts.scale(ch, length) == pytest.approx(found)


def test_marks_never_stand_closer_than_their_figures_are_high():
    ch = charts.Chart(series=[charts.Series(vals=[90.0])], axis_style=charts.TextStyle(11.0))
    assert charts.scale(ch, 120)[2] == 20 and charts.scale(ch, 150)[2] == 10  # ten steps of 12 points, or of 15


def test_an_axis_the_file_fixes_is_left_alone():
    ch = charts.Chart(series=[charts.Series(vals=[3.0])], low=2.0, high=9.0, unit=3.5)
    assert charts.scale(ch, 200) == (2.0, 9.0, 3.5)


def test_a_plot_area_placed_by_hand_stands_there():
    hand = ('<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.25"/>'
            '<c:y val="0.1"/><c:w val="0.5"/><c:h val="0.6"/></c:manualLayout></c:layout>')
    ch = charts.read(space(hand + group("bar", series([1, 2]))))
    assert ch.plot == (0.25, 0.1, 0.5, 0.6, True)
    grid = [op for op in charts.draw(ch, 400, 200, measure) if op[0] == "L" and op[2] == op[4]]
    assert {(op[1], op[3]) for op in grid} == {(100.0, 300.0)}
    assert min(op[2] for op in grid) == pytest.approx(20) and max(op[2] for op in grid) == pytest.approx(140)


@pytest.mark.parametrize("kind, grouping, at, turned", [
    ("bar", "stacked", "r", True), ("bar", "percentStacked", "l", True), ("area", "stacked", "r", True),
    ("bar", "stacked", "b", False), ("bar", "clustered", "r", False), ("line", "standard", "r", False), ("across", "stacked", "r", False)])
def test_a_legend_beside_stacked_columns_names_the_top_one_first(kind, grouping, at, turned):
    way = f'<c:barDir val="{"bar" if kind == "across" else "col"}"/>' if kind in ("bar", "across") else ""
    tag = "bar" if kind == "across" else kind
    inside = "".join(series([1, 2], k, n) for k, n in enumerate(("One", "Two", "Three")))
    plot = f'<c:{tag}Chart>{way}<c:grouping val="{grouping}"/>{inside}<c:axId val="1"/><c:axId val="2"/></c:{tag}Chart>'
    ops = charts.draw(charts.read(space(plot, after=f'<c:legend><c:legendPos val="{at}"/></c:legend>')), 400, 300, measure)
    names = [t for t in words(ops) if t in ("One", "Two", "Three")]
    assert names == (["Three", "Two", "One"] if turned else ["One", "Two", "Three"])


def test_a_legend_wider_than_the_chart_stands_in_columns():
    names = [f"A rather long name {k}" for k in range(4)]
    after = '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
    ch = charts.read(space(group("bar", "".join(series([1, 2], k, n) for k, n in enumerate(names))), after=after))
    shown = words(charts.draw(ch, 300, 300, measure))
    spots = [shown[n][1:3] for n in names]
    assert len({y for _x, y in spots}) > 1 and len({round(x, 1) for x, _y in spots}) < 4
    for n in names:
        assert 0 <= shown[n][1] and shown[n][1] + len(n) * 4.5 <= 300


def test_a_title_breaks_at_four_fifths_of_the_chart():
    ch = charts.Chart(series=[charts.Series(vals=[1.0, 2.0])], title="one two three four five six", title_style=charts.TextStyle(14.0))
    wide = len(ch.title) * 7
    assert ch.title in words(charts.draw(ch, wide / 0.8 + 1, 200, measure))
    assert ch.title not in words(charts.draw(ch, wide / 0.8 - 1, 200, measure))


def test_a_label_moved_by_hand_is_drawn_where_it_was_put():
    labels = ('<c:dLbls><c:dLbl><c:idx val="1"/><c:layout><c:manualLayout><c:x val="-0.1"/><c:y val="0.2"/></c:manualLayout></c:layout>'
              '<c:dLblPos val="t"/><c:showVal val="1"/></c:dLbl><c:dLblPos val="t"/><c:showVal val="1"/></c:dLbls>')
    plain = '<c:dLbls><c:dLblPos val="t"/><c:showVal val="1"/></c:dLbls>'
    moved, still = (words(charts.draw(charts.read(space(group("line", series([7, 8, 9], labels=x)))), 400, 300, measure)) for x in (labels, plain))
    assert "8" in moved
    spot = [op for op in charts.draw(charts.read(space(group("line", series([71, 82, 93], labels=labels)))), 400, 300, measure)
            if op[0] == "T" and op[6] == ["82"]]
    base = [op for op in charts.draw(charts.read(space(group("line", series([71, 82, 93], labels=plain)))), 400, 300, measure)
            if op[0] == "T" and op[6] == ["82"]]
    assert spot[0][1] - base[0][1] == pytest.approx(-40) and spot[0][2] - base[0][2] == pytest.approx(60)
    assert still["7"]


def test_the_lines_from_highest_to_lowest_join_each_categorys_ends():
    rule = '<c:hiLowLines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>'
    ch = charts.read(space(group("line", series([9, 8], 0) + series([1, 5], 1) + series([4, 6], 2) + rule)))
    assert ch.span == ("123456", 1.0)
    spans = [op for op in charts.draw(ch, 300, 200, measure) if op[0] == "L" and op[6] == "123456"]
    assert len(spans) == 2 and all(op[1] == op[3] for op in spans)
    heights = [abs(op[4] - op[2]) for op in spans]
    assert heights[0] / heights[1] == pytest.approx(8 / 3, rel=0.01)


# --- in files ---------------------------------------------------------------------------------------------------------

FRAME = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="c"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
         '<p:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="5080000" cy="3810000"/></p:xfrm><a:graphic><a:graphicData '
         'uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart '
         'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId7"/></a:graphicData></a:graphic></p:graphicFrame>')


def joined(first, last, inside: str = '<c:upDownBars/>', extra: str = "", cat: str = "") -> ET.Element:
    """Two lines, or three with `extra` between them, on an axis of 0 to 10, the plot area 40, 30 to 360, 270."""
    lines = series(first, 0, "Open") + extra + series(last, 2, "Close")
    root = space(group("line", lines + inside), cat=cat, scaling='<c:max val="10"/><c:min val="0"/>')
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    return root


C_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart"
HAND = (f'<c:layout {C_NS}><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>'
        '<c:x val="0.1"/><c:y val="0.1"/><c:w val="0.8"/><c:h val="0.8"/></c:manualLayout></c:layout>')


def boxes(ops) -> list:
    """(left, top, right, bottom, fill, outline, its width) of each closed outline."""
    return [(min(x for x, _y in op[3]), min(y for _x, y in op[3]), max(x for x, _y in op[3]), max(y for _x, y in op[3]), *op[4:])
            for op in ops if op[0] == "P" and len(op[3]) == 4]


def look(box, *where, fill, line="000000", width=0.75) -> None:
    assert box[:4] == pytest.approx(where) and box[4:] == (fill, line, width)


NONE = '<c:marker><c:symbol val="none"/></c:marker>'


def test_up_and_down_bars_join_the_first_and_the_last_line():
    middle = series([9, 9], 1, "High", more=NONE)
    ops = charts.draw(charts.read(joined([2, 7], [6, 3], extra=middle)), 400, 300, measure)
    # two categories of 160 each; 160 / (1 + 1.5) = 64 wide; a value of 1 is 24 high
    up, down = boxes(ops)
    look(up, 88, 126, 152, 222, fill="FFFFFF")
    look(down, 248, 102, 312, 198, fill="404040")
    order = [op[0] for op in ops if op[0] == "P" and len(op[3]) == 4 or op[0] == "L" and op[5] == 2.25]
    assert order[:2] == ["P", "P"] and set(order[2:]) == {"L"}  # behind the lines


def test_up_and_down_bars_take_their_width_and_looks_from_the_file():
    red = '<a:solidFill><a:srgbClr val="AA0000"/></a:solidFill>'
    inside = (f'<c:upDownBars><c:gapWidth val="300"/><c:upBars><c:spPr>{red}<a:ln w="25400"><a:solidFill><a:srgbClr val="00BB00"/>'
              '</a:solidFill></a:ln></c:spPr></c:upBars><c:downBars><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:downBars></c:upDownBars>')
    ch = charts.read(joined([2, 7], [6, 3], inside))
    assert ch.unsupported == [] and ch.updown.gap == 300
    up, down = boxes(charts.draw(ch, 400, 300, measure))
    look(up, 100, 126, 140, 222, fill="AA0000", line="00BB00", width=2.0)
    assert down[4:6] == (None, None)


def test_no_bar_without_both_ends_and_only_an_outline_without_height():
    ch = charts.read(joined([2, 5, 4], [6, 5]))
    up, flat = boxes(charts.draw(ch, 400, 300, measure))
    assert up[4] == "FFFFFF" and flat[4:6] == (None, "000000") and flat[1] == flat[3] == pytest.approx(150)
    assert not boxes(charts.draw(charts.read(space(group("line", series([1, 2]) + "<c:upDownBars/>"))), 300, 200, measure))  # one line


def test_up_and_down_bars_go_in_front_of_the_high_low_lines():
    ch = charts.read(joined([2, 7], [6, 3], '<c:hiLowLines/><c:upDownBars/>'))
    ops = charts.draw(ch, 400, 300, measure)
    high_low = max(k for k, op in enumerate(ops) if op[0] == "L" and op[6] == ch.span[0] and op[1] == op[3] and op[5] == ch.span[1])
    assert high_low < min(k for k, op in enumerate(ops) if op[0] == "P" and len(op[3]) == 4)


def test_up_and_down_bars_count_on_their_lines_axis_and_stand_over_the_columns():
    lines = series([1, 2], 1, "Open") + series([3, 1], 2, "Close") + "<c:upDownBars/>"
    root = space(group("bar", series([30, 30], 0)) + group("line", lines, (3, 4)), more=SECOND)
    ch = charts.read(root)
    assert ch.updown.second
    ops = charts.draw(ch, 400, 300, measure)
    up, down = boxes(ops)
    columns = [op for op in ops if op[0] == "R"]
    foot = columns[0][2] + columns[0][4]
    top = spots(ops)["6.0"][1] - 9 * 0.3
    assert (foot - up[3]) / (foot - top) == pytest.approx(1 / 6, abs=0.01) and (foot - up[1]) / (foot - top) == pytest.approx(3 / 6, abs=0.01)
    assert (foot - down[3]) / (foot - top) == pytest.approx(1 / 6, abs=0.01)
    assert max(k for k, op in enumerate(ops) if op[0] == "R") < min(k for k, op in enumerate(ops) if op[0] == "P" and len(op[3]) == 4)


def test_a_written_chart_keeps_its_up_and_down_bars():
    inside = ('<c:upDownBars><c:gapWidth val="80"/><c:upBars><c:spPr><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill>'
              '<a:ln w="25400"><a:solidFill><a:srgbClr val="00BB00"/></a:solidFill></a:ln></c:spPr></c:upBars>'
              '<c:downBars><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:downBars></c:upDownBars>')
    ch = charts.read(joined([2, 7], [6, 3], inside))
    written = pptxwrite.chart_space(ch, ["111111", "222222"])
    names = [el.tag.split("}")[1] for el in written.find(f".//{{{C_URI}}}lineChart")]
    assert names == ["grouping", "varyColors", "ser", "ser", "upDownBars", "marker", "axId", "axId"]
    out = charts.read(ET.fromstring(ET.tostring(written)))
    assert out.updown == ch.updown and out.unsupported == []


def test_a_written_chart_keeps_the_up_and_down_bars_of_its_second_axis():
    lines = series([1, 2], 1, "Open") + series([3, 1], 2, "Close") + "<c:upDownBars/>"
    ch = charts.read(space(group("bar", series([30, 30], 0)) + group("line", lines, (3, 4)), more=SECOND))
    assert chartml(ch).updown == ch.updown


def test_shapes_drawn_over_a_chart_are_drawn(tmp_path):
    over = (b'<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            b'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            b'xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"><cdr:relSizeAnchor><cdr:from><cdr:x>0.5</cdr:x>'
            b'<cdr:y>0.25</cdr:y></cdr:from><cdr:to><cdr:x>0.75</cdr:x><cdr:y>0.5</cdr:y></cdr:to><cdr:sp><cdr:nvSpPr><cdr:cNvPr id="2" '
            b'name="b"/><cdr:cNvSpPr/></cdr:nvSpPr><cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr '
            b'val="ABCDEF"/></a:solidFill></cdr:spPr><cdr:txBody><a:bodyPr/><a:p><a:r><a:t>Remark</a:t></a:r></a:p></cdr:txBody></cdr:sp>'
            b'</cdr:relSizeAnchor></c:userShapes>')
    root = space(group("bar", series([1, 2])))
    ET.SubElement(root, "{http://schemas.openxmlformats.org/drawingml/2006/chart}userShapes",
                  {"{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id": "rId1"})
    rels = (f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
            f'Type="{OD}/chartUserShapes" Target="../drawings/drawing1.xml"/></Relationships>').encode()
    src = deck(tmp_path / "a.pptx", [FRAME], parts={"ppt/charts/chart1.xml": ET.tostring(root), "ppt/drawings/drawing1.xml": over,
                                                  "ppt/charts/_rels/chart1.xml.rels": rels},
               slide_rels=[f'<Relationship Id="rId7" Type="{OD}/chart" Target="../charts/chart1.xml"/>'])
    pages, _painter = pptx.layout(src)
    ops = pages[0]["ops"]
    assert "Remark" in "".join("".join(op[6]) for op in ops if op[0] == "T")
    (where,) = [op for op in ops if "ABCDEF" in op]
    across, down = [p[1] for p in where[1] if len(p) > 1], [p[2] for p in where[1] if len(p) > 1]
    # half and a quarter into a chart at 100, 100 of 400 by 300
    assert (min(across), min(down), max(across), max(down)) == tuple(pytest.approx(v) for v in (300, 175, 400, 250))


def same(a: charts.Chart, b: charts.Chart) -> None:
    assert [(s.kind or a.kind, s.second, s.vals) for s in a.series] == [(s.kind or b.kind, s.second, s.vals) for s in b.series]
    for name in ("cat_title", "val_title"):
        x, y = getattr(a, name), getattr(b, name)
        assert (x.text, x.turn) == (y.text, y.turn)
    x, y = a.second, b.second
    assert (x.low, x.high, x.unit, x.fmt, x.shown, x.title.text, x.title.turn) == (y.low, y.high, y.unit, y.fmt, y.shown, y.title.text, y.title.turn)


def chartml(ch) -> charts.Chart:
    return charts.read(pptxwrite.chart_space(ch, ["111111", "222222"]))


def opendocument(ch) -> charts.Chart:
    root = ET.fromstring(ET.tostring(odpwrite.chart_document(ch, 400, 300, ["111111", "222222"])))

    class Deck:
        unsupported = charts.__dict__.setdefault("_none", __import__("collections").Counter())

    return odp.read_chart(root, Deck())[0]


@pytest.fixture(params=[chartml, opendocument], ids=["chartml", "opendocument"])
def again(request):
    return request.param


def test_a_written_chart_keeps_its_line_its_second_axis_and_its_titles(again):
    ch = charts.read(mixed())
    same(ch, again(ch))


def test_each_kind_in_a_written_chart_hangs_on_a_pair_of_axes_that_cross():
    root = pptxwrite.chart_space(charts.read(mixed()), ["111111", "222222"])
    c = charts.C
    cross = {ax.find(c + "axId").get("val"): ax.find(c + "crossAx").get("val") for ax in root.iter() if ax.tag in (c + "valAx", c + "catAx")}
    pairs = [[a.get("val") for a in g.findall(c + "axId")] for g in root.iter() if g.tag in (c + "barChart", c + "lineChart")]
    assert len(cross) == 4 and len(pairs) == 2 and pairs[0] != pairs[1]
    for a, b in pairs:
        assert cross[a] == b and cross[b] == a


def test_a_written_chart_keeps_its_logarithm_its_marks_and_its_format(again):
    ch = charts.read(space(group("line", series([1000, 50000])), val='<c:minorGridlines/><c:majorTickMark val="out"/><c:numFmt formatCode='
                           '"&quot;£&quot;#,##0" sourceLinked="0"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln></c:spPr>',
                           scaling='<c:logBase val="10"/><c:max val="100000"/><c:min val="10"/>'))
    out = again(ch)
    assert ch.val_line == "445566" and ch.fine and ch.val_ticks
    assert (out.log, out.low, out.high, out.val_line, out.fine, out.val_ticks) == (ch.log, ch.low, ch.high, ch.val_line, ch.fine, ch.val_ticks)
    assert charts.number(1234.0, out.val_fmt) == "£1,234"


def test_a_written_chart_keeps_where_its_plot_area_stands(again):
    ch = charts.read(space(group("bar", series([1, 2]))))
    assert again(ch).plot is None
    ch.plot = (0.2, 0.1, 0.5, 0.6, True)
    assert again(ch).plot == pytest.approx(ch.plot, abs=1e-4)


def test_a_written_chart_labels_only_the_points_that_were(again):
    labels = ('<c:dLbls><c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl><c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl><c:dLbl>'
              '<c:idx val="3"/><c:dLblPos val="b"/><c:showVal val="1"/></c:dLbl><c:numFmt formatCode="0.0%" sourceLinked="0"/>'
              '<c:dLblPos val="t"/><c:showVal val="1"/></c:dLbls>')
    ch = charts.read(space(group("line", series([0.11, 0.22, 0.33, 0.44], labels=labels))))
    out = again(ch)
    assert out.series[0].no_label == {"1", "2"} and out.series[0].label_pos == "t" and out.series[0].label_at["3"][0] == "b"
    shown = words(charts.draw(out, 400, 300, measure))
    assert "11.0%" in shown and "44.0%" in shown and "22.0%" not in shown and "33.0%" not in shown


def test_a_category_without_a_name_stays_without_one(again):
    cats = [None, "1998", None, "2000", None, "2002", None, "2004"]
    ch = charts.read(space(group("line", series(range(1, 9), cats=cats)), cat='<c:tickLblSkip val="1"/>'))
    out = again(ch)
    assert [c or None for c in out.series[0].cats] == cats
    shown = words(charts.draw(out, 170, 200, measure))  # too narrow for eight names, so every second would be left out
    assert {"1998", "2000", "2002", "2004"} <= set(shown) and "None" not in shown


def test_a_written_chart_keeps_its_markers(again):
    more = ('<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="diamond"/><c:size val="7"/><c:spPr><a:solidFill>'
            '<a:srgbClr val="E56A17"/></a:solidFill></c:spPr></c:marker>')
    ch = charts.read(space(group("line", series([1, 2], more=more))))
    s = again(ch).series[0]
    assert (s.marker, round(s.marker_size), s.width) == ("diamond", 7, 0)
    assert "E56A17" in (s.marker_color, s.line)


# --- a turned category axis, stock charts -----------------------------------------------------------------------------

TURNED = '<c:scaling><c:orientation val="maxMin"/></c:scaling>'


def test_lines_and_their_bars_follow_a_turned_category_axis():
    rule = '<c:hiLowLines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>'
    ch = charts.read(joined([2, 7], [6, 3], rule + "<c:upDownBars/>", cat=TURNED))
    ops = charts.draw(ch, 400, 300, measure)
    # two categories of 160 from 40 on, the first one now at the right (280); a value of 1 is 24 high, up from 270
    lines = [op[1:5] for op in ops if op[0] == "L" and op[5] == 2.25]
    assert lines == [pytest.approx((280, 222, 120, 102)), pytest.approx((280, 126, 120, 198))]
    spans = [op[1:5] for op in ops if op[0] == "L" and op[6] == "123456"]
    assert spans == [pytest.approx((280, 126, 280, 222)), pytest.approx((120, 102, 120, 198))]
    up, down = boxes(ops)
    look(up, 248, 126, 312, 222, fill="FFFFFF")
    look(down, 88, 102, 152, 198, fill="404040")


def test_an_area_follows_a_turned_category_axis():
    root = space(group("line", series([2, 7])).replace("lineChart", "areaChart"), cat=TURNED, scaling='<c:max val="10"/><c:min val="0"/>')
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    (area,) = [op for op in charts.draw(charts.read(root), 400, 300, measure) if op[0] == "P"]
    assert [v for point in area[3] for v in point] == pytest.approx([280, 222, 120, 102, 120, 270, 280, 270])


def volume_stock(volumes: int = 1) -> ET.Element:
    """Columns of what was traded on the left axis; open, high, low and close as a stock chart on the right one (0 to 6).
    The plot area is 40, 30 to 360, 270, so a value of 1 on the right is 40 high."""
    traded = "".join(series([30, 30], k, f"Volume {k}") for k in range(volumes))
    silent = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
    prices = "".join(series(values, volumes + k, name, more=silent) for k, (name, values) in enumerate(
        (("Open", [2, 4]), ("High", [5, 6]), ("Low", [1, 1]), ("Close", [4, 2]))))
    rule = '<c:hiLowLines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>'
    stock = f'<c:stockChart>{prices}{rule}<c:upDownBars/><c:axId val="3"/><c:axId val="4"/></c:stockChart>'
    root = space(group("bar", traded) + stock, more=SECOND, after='<c:legend><c:legendPos val="r"/></c:legend>')
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}legend").insert(1, ET.fromstring(AT_RIGHT))
    return root


AT_RIGHT = (f'<c:layout {C_NS}><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.92"/><c:y val="0.1"/>'
            '<c:w val="0.08"/><c:h val="0.8"/></c:manualLayout></c:layout>')


@pytest.mark.parametrize("volumes", [1, 2])
def test_a_stock_chart_over_volumes_has_its_lines_and_bars_on_its_own_axis(volumes):
    ch = charts.read(volume_stock(volumes))
    assert ch.span_second and ch.updown.second
    ops = charts.draw(ch, 400, 300, measure)
    spans = [k for k, op in enumerate(ops) if op[0] == "L" and op[6] == "123456"]
    assert [ops[k][1:5] for k in spans] == [pytest.approx((120, 70, 120, 230)), pytest.approx((280, 30, 280, 230))]
    up, down = boxes(ops)
    assert (up[1], up[3], down[1], down[3]) == pytest.approx((110, 190, 110, 190))
    columns = [k for k, op in enumerate(ops) if op[0] == "R" and op[4] > 20]
    first_bar = min(k for k, op in enumerate(ops) if op[0] == "P" and len(op[3]) == 4)
    assert len(columns) == 2 * volumes and max(columns) < min(spans) and max(spans) < first_bar  # in front of the columns


def test_high_low_lines_span_the_lines_and_not_the_columns_beside_them():
    rule = '<c:hiLowLines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>'
    root = space(group("bar", series([10, 10], 0)) + group("line", series([2, 3], 1) + series([4, 6], 2) + rule),
                 scaling='<c:max val="10"/><c:min val="0"/>')
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    ops = charts.draw(charts.read(root), 400, 300, measure)
    assert [op[1:5] for op in ops if op[0] == "L" and op[6] == "123456"] == [
        pytest.approx((120, 174, 120, 222)), pytest.approx((280, 126, 280, 198))]


def test_a_written_stock_chart_over_volumes_keeps_the_lines_of_its_second_axis():
    ch = charts.read(volume_stock())
    out = chartml(ch)
    assert (out.span, out.span_second, out.updown) == (ch.span, True, ch.updown)
    assert [s.marker for s in out.series if s.second] == ["none"] * 4


def test_a_stock_series_without_a_marker_of_its_own_gets_none():
    ch = charts.read(volume_stock())
    assert [s.marker for s in ch.series if s.second] == ["none"] * 4
    ops = charts.draw(ch, 400, 300, measure)
    assert sum(op[0] == "P" for op in ops) == 2  # the up and the down bar: no marker on the plot or in the legend
    assert {"Open", "High", "Low", "Close"} <= set(words(ops))
    assert not [op for op in ops if op[0] == "L" and op[5] == 2.25]  # and no line, on the plot or as a sample


def test_a_marker_a_stock_series_names_is_drawn_and_shown_in_the_legend():
    root = volume_stock()
    close = root.findall(f".//{{{C_URI}}}stockChart/{{{C_URI}}}ser")[3]
    close.append(ET.fromstring(f'<c:marker {C_NS}><c:symbol val="square"/></c:marker>'))
    ch = charts.read(root)
    assert [s.marker for s in ch.series if s.second] == ["none", "none", "none", "square"]
    assert sum(op[0] == "P" for op in charts.draw(ch, 400, 300, measure)) == 2 + 2 + 1  # bars, points, sample


def test_a_line_chart_still_marks_a_series_that_says_nothing():
    assert charts.read(space(group("line", series([1, 2])))).series[0].marker == "circle"


# --- where the axes cross -----------------------------------------------------------------------------------------------

TURN = '<c:orientation val="maxMin"/>'


def inked(rgb: str) -> str:
    return f'<c:spPr><a:ln><a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill></a:ln></c:spPr>'


def crossed(cat: str = "", val: str = "", turn_cat: bool = False, turn_val: bool = False, way: str = "col", values=(2, 6),
            hand: bool = True) -> ET.Element:
    """Columns or bars on an axis of 0 to 10, the plot area 40, 30 to 360, 270: two categories of 160 (bars: 120), 24 points
    a unit (bars: 32). The category axis' line is AAAA00, the value axis' 00AAAA. `cat`, `val`: what each axis says of itself."""
    root = space(group("bar", series(list(values))).replace('barDir val="col"', f'barDir val="{way}"'),
                 cat=f'<c:scaling>{TURN if turn_cat else ""}</c:scaling>{inked("AAAA00")}{cat}', val=inked("00AAAA") + val,
                 scaling=(TURN if turn_val else "") + '<c:max val="10"/><c:min val="0"/>')
    if hand:
        root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    return root


def stands(ops) -> tuple:
    """Where the category axis' line and the value axis' line are: ((x1, y1, x2, y2), ...)."""
    return tuple(next(op[1:5] for op in ops if op[0] == "L" and op[6] == rgb) for rgb in ("AAAA00", "00AAAA"))


def at_of(ops, word: str) -> tuple:
    return words(ops)[word][1:3]


def says(**kw) -> str:
    return "".join(f'<c:{k} val="{v}"/>' for k, v in kw.items())


@pytest.mark.parametrize(("turned", "crosses", "x"), [(False, "autoZero", 40), (False, "max", 360), (True, "autoZero", 360),
                                                      (True, "max", 40)])
def test_the_value_axis_of_columns_stands_at_the_category_its_crosses_names(turned, crosses, x):
    ops = charts.draw(charts.read(crossed(val=says(crosses=crosses), turn_cat=turned)), 400, 300, measure)
    flat, upright = stands(ops)
    assert upright == pytest.approx((x, 30, x, 270)) and flat == pytest.approx((40, 270, 360, 270))
    # its numbers stand outside the plot area, beside it
    assert at_of(ops, "10")[0] == pytest.approx(x - 7.7 - 9 if x == 40 else x + 7.7)
    assert at_of(ops, "c0")[0] == pytest.approx((280 if turned else 120) - 4.5)


def test_a_value_axis_can_cross_at_a_category_and_keep_its_numbers_at_an_end():
    ops = charts.draw(charts.read(crossed(val=says(crossesAt=2))), 400, 300, measure)
    assert stands(ops)[1] == pytest.approx((200, 30, 200, 270))
    assert at_of(ops, "10")[0] == pytest.approx(200 - 7.7 - 9)  # next to the axis, on the side of the first category
    # low and high are the ends of the category axis, whichever way it runs, wherever the value axis stands
    for turned, where, left in ((False, "low", True), (False, "high", False), (True, "low", False), (True, "high", True)):
        ops = charts.draw(charts.read(crossed(val=says(tickLblPos=where, crossesAt=2), turn_cat=turned)), 400, 300, measure)
        assert at_of(ops, "10")[0] == pytest.approx(40 - 7.7 - 9 if left else 360 + 7.7), (turned, where)
    assert "10" not in words(charts.draw(charts.read(crossed(val=says(tickLblPos="none"))), 400, 300, measure))


@pytest.mark.parametrize(("turned", "crosses", "y"), [(False, "autoZero", 270), (False, "max", 30), (True, "autoZero", 30),
                                                      (True, "max", 270)])
def test_the_category_axis_stands_at_the_value_its_crosses_names(turned, crosses, y):
    ops = charts.draw(charts.read(crossed(cat=says(crosses=crosses), turn_val=turned)), 400, 300, measure)
    flat, upright = stands(ops)
    assert flat == pytest.approx((40, y, 360, y)) and upright == pytest.approx((40, 30, 40, 270))
    assert at_of(ops, "c0")[1] == pytest.approx(y + 6 + 7.2 if y == 270 else y - 6 - 1.8)  # below it, or above the plot area
    assert at_of(ops, "0")[1] == pytest.approx((30 if turned else 270) + 2.7)  # zero at the top when the values run down
    bars = [op for op in ops if op[0] == "R"]
    ends = sorted((round(op[2], 6), round(op[2] + op[4], 6)) for op in bars)
    zero = 30 if turned else 270
    assert [e for e in ends if y in e] == ends and len(bars) == 2  # columns start on the category axis
    assert sorted(abs(e[0] + e[1] - 2 * y) for e in ends) == pytest.approx(sorted(abs(zero + (24 if turned else -24) * v - y) for v in (2, 6)))


def test_columns_grow_both_ways_from_a_category_axis_that_crosses_inside():
    ops = charts.draw(charts.read(crossed(cat=says(crossesAt=5))), 400, 300, measure)
    assert stands(ops)[0] == pytest.approx((40, 150, 360, 150))
    assert sorted((op[2], op[2] + op[4]) for op in ops if op[0] == "R") == [pytest.approx((126, 150)), pytest.approx((150, 222))]
    assert at_of(ops, "c0")[1] == pytest.approx(150 + 6 + 7.2)  # next to the axis, on the side of the lowest value
    low, high = (charts.draw(charts.read(crossed(cat=says(tickLblPos=w, crossesAt=5))), 400, 300, measure) for w in ("low", "high"))
    assert at_of(low, "c0")[1] == pytest.approx(270 + 6 + 7.2) and at_of(high, "c0")[1] == pytest.approx(30 - 6 - 1.8)
    assert stands(low)[0] == stands(high)[0] == pytest.approx((40, 150, 360, 150))


@pytest.mark.parametrize(("turned", "crosses", "y"), [(False, "autoZero", 270), (False, "max", 30), (True, "autoZero", 30),
                                                      (True, "max", 270)])
def test_the_value_axis_of_bars_stands_at_the_category_its_crosses_names(turned, crosses, y):
    ops = charts.draw(charts.read(crossed(val=says(crosses=crosses), turn_cat=turned, way="bar")), 400, 300, measure)
    flat, upright = stands(ops)
    assert upright == pytest.approx((40, y, 360, y)) and flat == pytest.approx((40, 30, 40, 270))
    assert at_of(ops, "10")[1] == pytest.approx(y + 4 + 7.2 if y == 270 else y - 4 - 1.8)


@pytest.mark.parametrize("turned", [False, True])
def test_the_category_axis_of_bars_crosses_over_when_the_values_run_the_other_way(turned):
    ops = charts.draw(charts.read(crossed(turn_val=turned, way="bar")), 400, 300, measure)
    x = 360 if turned else 40
    assert stands(ops)[0] == pytest.approx((x, 30, x, 270))
    assert at_of(ops, "c0")[0] == pytest.approx(x + 9.3 if turned else x - 9.3 - 9)
    wide = sorted((op[1], op[1] + op[3]) for op in ops if op[0] == "R")
    assert wide == sorted(wide) and all((b if turned else a) == pytest.approx(x) for a, b in wide)


@pytest.mark.parametrize("way", ["col", "bar"])
@pytest.mark.parametrize(("turn_cat", "turn_val"), [(True, False), (False, True), (True, True)])
def test_room_is_made_on_the_side_an_axis_moves_to(way, turn_cat, turn_val):
    ch = charts.read(crossed(turn_cat=turn_cat, turn_val=turn_val, way=way, hand=False))
    ops = charts.draw(ch, 400, 300, measure)
    shown = words(ops)
    bars = [(op[1], op[2], op[1] + op[3], op[2] + op[4]) for op in ops if op[0] == "R"]
    for word, op in shown.items():
        x1, y1, x2, y2 = op[1], op[2] - 7.2, op[1] + len(word) * 4.5, op[2] + 1.8
        assert 0 <= x1 and x2 <= 400 and 0 <= y1 and y2 <= 300, word
        assert not any(x1 < b[2] and x2 > b[0] and y1 < b[3] and y2 > b[1] for b in bars), word


def test_the_axes_titles_go_with_their_axes():
    root = crossed(cat=titled("Group"), val=titled("People", -5400000), turn_cat=True, turn_val=True, hand=False)
    shown = spots(charts.draw(charts.read(root), 400, 300, measure))
    assert shown["People"][0] > shown["10"][0]  # right of the figures, which are at the right
    assert shown["Group"][1] < shown["c0"][1] < shown["10"][1]  # above the names, which are at the top


@pytest.mark.parametrize(("own", "there"), [(None, "left"), (TURN, "left"), ("", "right")])
def test_a_second_axis_stands_where_it_crosses_its_own_category_axis(own, there):
    """`own`: what the second category axis says when it is shown; None: it is deleted, and goes the first one's way."""
    plain = charts.draw(charts.read(mixed()), 400, 300, measure)
    assert at_of(plain, "6.0")[0] > 340 and at_of(plain, "35")[0] < 60
    second = SECOND if own is None else SECOND.replace('<c:delete val="1"/>', f'<c:scaling>{own}</c:scaling><c:delete val="0"/>')
    root = space(group("bar", series([10, 30, 20], 0)) + group("line", series([1, 5, 3], 1), (3, 4)), cat=f'<c:scaling>{TURN}</c:scaling>',
                 more=second)
    ch = charts.read(root)
    assert ch.second.cross == "max" and ch.second.far_reverse == (None if own is None else own == TURN)
    ops = charts.draw(ch, 400, 300, measure)
    assert at_of(ops, "35")[0] > 340  # the first one, at the right with its first category
    assert at_of(ops, "6.0")[0] < 60 if there == "left" else at_of(ops, "6.0")[0] > 340


def test_the_axes_words_are_drawn_over_the_columns():
    ops = charts.draw(charts.read(crossed(cat=says(crossesAt=5), val=says(crossesAt=2))), 400, 300, measure)
    last_column = max(k for k, op in enumerate(ops) if op[0] == "R")
    assert all(k > last_column for k, op in enumerate(ops) if op[0] == "T" and "".join(op[6]) in ("c0", "c1", "0", "10"))


CROSSINGS = [{"turn_cat": True}, {"turn_cat": True, "val": says(crosses="max")}, {"turn_val": True}, {"cat": says(crossesAt=5)},
             {"val": says(crossesAt=2)}, {"cat": says(tickLblPos="high"), "val": says(tickLblPos="low"), "turn_val": True},
             {"cat": says(crosses="max", tickLblPos="none")}, {"val": says(tickLblPos="none", crosses="max")},
             {"turn_cat": True, "way": "bar"}, {"turn_val": True, "cat": says(crosses="max"), "way": "bar"}]


@pytest.mark.parametrize("how", CROSSINGS, ids=[str(k) for k in range(len(CROSSINGS))])
def test_a_written_chart_keeps_where_its_axes_cross(again, how):
    ch = charts.read(crossed(**how))
    out = again(ch)
    for name in ("cat_reverse", "val_reverse", "cat_cross", "val_cross", "cat_labels_at", "val_labels_at", "cat_axis", "val_axis"):
        assert getattr(out, name) == getattr(ch, name), name

    def seen(c):
        ops = charts.draw(c, 400, 300, measure)
        return stands(ops), sorted((w, round(op[1], 2), round(op[2], 2)) for w, op in words(ops).items())

    assert seen(out) == seen(ch)


@pytest.mark.parametrize("turned", [False, True])
def test_a_written_chart_keeps_the_side_of_its_second_axis(again, turned):
    ch = charts.read(mixed())
    ch.cat_reverse = turned
    out = again(ch)
    before, after = (charts.draw(c, 400, 300, measure) for c in (ch, out))
    assert [at_of(after, w)[0] > 200 for w in ("6.0", "35")] == [at_of(before, w)[0] > 200 for w in ("6.0", "35")]


# --- past the ends of an axis -------------------------------------------------------------------------------------------

def run(values, more: str = "", kind: str = "line", labels: str = "") -> list:
    """A line or area chart on an axis of 0 to 10, the plot area 40, 30 to 360, 270: 24 points a unit."""
    inside = group("line", series(list(values), more=more, labels=labels))
    root = space(inside.replace("lineChart", f"{kind}Chart"), scaling='<c:max val="10"/><c:min val="0"/>')
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    return charts.draw(charts.read(root), 400, 300, measure)


def drawn_lines(ops, width: float = 2.25) -> list:
    return [op[1:5] for op in ops if op[0] == "L" and op[5] == width]


def test_a_line_is_cut_where_it_leaves_the_plot_area_and_comes_back_where_it_returns():
    values = '<c:dLbls><c:dLblPos val="t"/><c:showVal val="1"/></c:dLbls>'
    ops = run([2, 14, 2], labels=values)
    # 8 of the 12 units up to 14 are inside: two thirds of the way from each neighbour
    x = [40 + 320 / 3 * (k + 0.5) for k in range(3)]
    assert drawn_lines(ops) == [pytest.approx((x[0], 222, x[0] + 320 / 3 * 2 / 3, 30)),
                                pytest.approx((x[2] - 320 / 3 * 2 / 3, 30, x[2], 222))]
    marks = [op for op in ops if op[0] == "P"]
    assert [op[1] for op in marks] == pytest.approx([x[0], x[2]])  # none for the point outside
    assert "14" not in words(ops) and "2" in words(ops)


def test_a_stretch_with_a_look_of_its_own_is_cut_at_the_edge_too():
    root = space(group("line", series([2, 14, 2])), scaling='<c:max val="10"/><c:min val="0"/>')
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    ch = charts.read(root)
    ch.series[0].points[2] = charts.Point(line=("00FF00", 3.0, ()))  # the stretch that comes back in
    x = [40 + 320 / 3 * (k + 0.5) for k in range(3)]
    ops = charts.draw(ch, 400, 300, measure)
    assert [op[1:5] for op in ops if op[0] == "L" and op[6] == "00FF00"] == [pytest.approx((x[2] - 320 / 3 * 2 / 3, 30, x[2], 222))]


def test_a_line_along_the_edge_of_the_plot_area_stays():
    assert drawn_lines(run([10, 10, 0])) == [pytest.approx((93.333333, 30, 200, 30)), pytest.approx((200, 30, 306.666667, 270))]


def test_an_area_is_cut_at_the_edge_and_not_bent_along_it():
    (area,) = [op for op in run([2, 14], kind="area") if op[0] == "P"]
    # categories at 120 and 280: 14 is reached two thirds of the way
    assert [v for p in area[3] for v in p] == pytest.approx([120, 222, 120 + 160 * 2 / 3, 30, 280, 30, 280, 270, 120, 270])


ERR = ('<c:errBars><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="2"/><c:spPr><a:ln w="9525">'
       '<a:solidFill><a:srgbClr val="EE0000"/></a:solidFill></a:ln></c:spPr></c:errBars>')


def red(ops) -> list:
    return [tuple(round(v, 4) for v in op[1:5]) for op in ops if op[0] == "L" and op[6] == "EE0000"]


def test_an_error_bar_cut_at_the_edge_has_no_cap_there():
    # 9 with 2 up and down on a line: up to 11, past the top at 10
    assert red(run([9], ERR)) == [(200, 54, 200, 30), (200, 54, 200, 102), (197.3, 102, 202.7, 102)]
    columns = charts.draw(charts.read(crossed(values=(9,))), 400, 300, measure)
    assert [op[2] for op in columns if op[0] == "R"] == pytest.approx([54])
    root = crossed(values=(9,))
    root.find(f".//{{{C_URI}}}ser").append(ET.fromstring(ERR.replace("<c:errBars>", f"<c:errBars {C_NS}>")))
    assert red(charts.draw(charts.read(root), 400, 300, measure)) == [(200, 54, 200, 30), (200, 54, 200, 102), (197.3, 102, 202.7, 102)]


def test_columns_still_end_at_the_edge():
    ops = charts.draw(charts.read(crossed(values=(14, 6))), 400, 300, measure)
    assert [(op[2], op[2] + op[4]) for op in ops if op[0] == "R"] == [pytest.approx((30, 270)), pytest.approx((126, 270))]


def test_up_and_down_bars_end_at_the_edge_and_are_left_out_beyond_it():
    ops = charts.draw(charts.read(joined([8, 14], [12, 13])), 400, 300, measure)
    (bar,) = boxes(ops)
    assert bar[:4] == pytest.approx((88, 30, 152, 78))


def test_a_line_on_the_second_axis_is_cut_at_that_ones_ends():
    root = space(group("bar", series([30, 30], 0)) + group("line", series([3, 12], 1), (3, 4)), more=SECOND)
    root.find(f"{{{C_URI}}}chart/{{{C_URI}}}plotArea").insert(0, ET.fromstring(HAND))
    # 40 points a unit on the right: from 150, a third of the way to 12 is 6
    assert drawn_lines(charts.draw(charts.read(root), 400, 300, measure)) == [pytest.approx((120, 150, 120 + 160 / 3, 30))]


# --- stock charts in OpenDocument ---------------------------------------------------------------------------------------

PRICES = {"Open": [20, 60], "High": [80, 70], "Low": [10, 20], "Close": [70, 30]}


def prices(names=("Open", "High", "Low", "Close"), candles: bool = True, volumes: int = 0, gap: int = 150,
           tag: str = "stockChart") -> ET.Element:
    """A stock chart of two days, with blue lines from the low to the high and green and red candles; or, with `tag`
    lineChart, lines that only look like one."""
    silent = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
    inside = "".join(series(PRICES[n], volumes + k, n, more=silent + NONE) for k, n in enumerate(names))
    inside += ('<c:hiLowLines><c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr>'
               '</c:hiLowLines>')
    if candles:
        inside += (f'<c:upDownBars><c:gapWidth val="{gap}"/><c:upBars><c:spPr><a:solidFill><a:srgbClr val="00B050"/></a:solidFill>'
                   '</c:spPr></c:upBars><c:downBars><c:spPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></c:spPr></c:downBars>'
                   '</c:upDownBars>')
    axes = (3, 4) if volumes else (1, 2)
    lines = f'<c:{tag}>{inside}' + "".join(f'<c:axId val="{a}"/>' for a in axes) + f'</c:{tag}>'
    traded = group("bar", "".join(series([500, 900], k, f"Volume {k}") for k in range(volumes))) if volumes else ""
    return space(traded + lines, more=SECOND if volumes else "")


def odf(ch) -> ET.Element:
    return ET.fromstring(ET.tostring(odpwrite.chart_document(ch, 400, 300, ["111111", "222222"])))


CHART_NS = "{urn:oasis:names:tc:opendocument:xmlns:chart:1.0}"
STYLE_NS = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"
TABLE_NS = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"


def chart_properties(root, el) -> dict:
    style = next(s for s in root.iter(f"{STYLE_NS}style") if s.get(f"{STYLE_NS}name") == el.get(f"{CHART_NS}style-name"))
    return {k.split("}")[1]: v for child in style if child.tag == f"{STYLE_NS}chart-properties" for k, v in child.attrib.items()}


def test_a_stock_chart_is_written_as_opendocuments_stock_chart():
    root = odf(charts.read(prices()))
    assert next(root.iter(f"{CHART_NS}chart")).get(f"{CHART_NS}class") == "chart:stock"
    plot = next(root.iter(f"{CHART_NS}plot-area"))
    names = [el.tag.split("}")[1] for el in plot if el.tag.split("}")[1] != "axis"]
    assert names == ["series"] * 4 + ["stock-gain-marker", "stock-loss-marker", "stock-range-line", "wall"]
    assert chart_properties(root, plot)["japanese-candle-stick"] == "true"
    heads = ["".join(c.itertext()) for c in next(root.iter(f"{TABLE_NS}table-header-rows")).iter(f"{TABLE_NS}table-cell")]
    assert heads[1:] == ["Open", "Low", "High", "Close"]  # the order such a chart has them in
    assert {s.get(f"{CHART_NS}class") for s in plot.findall(f"{CHART_NS}series")} == {"chart:stock"}
    without = odf(charts.read(prices(("High", "Low", "Close"), False)))
    plot = next(without.iter(f"{CHART_NS}plot-area"))
    assert chart_properties(without, plot)["japanese-candle-stick"] == "false"
    assert not plot.findall(f"{CHART_NS}stock-gain-marker") and plot.findall(f"{CHART_NS}stock-range-line")


def test_the_width_of_the_candles_stands_on_the_axis_too():
    root = odf(charts.read(prices(gap=40)))  # where LibreOffice keeps it
    upright = next(a for a in root.iter(f"{CHART_NS}axis") if a.get(f"{CHART_NS}dimension") == "y")
    assert chart_properties(root, upright)["gap-width"] == "40"


@pytest.mark.parametrize(("names", "candles", "volumes"), [(tuple(PRICES), True, 0), (("High", "Low", "Close"), False, 0),
                                                           (tuple(PRICES), True, 1), (("High", "Low", "Close"), False, 1)])
def test_a_written_stock_chart_comes_back(names, candles, volumes):
    ch = charts.read(prices(names, candles, volumes, gap=80))
    out = opendocument(ch)
    assert out.stock and out.kind == ch.kind
    assert [(s.name, s.kind or out.kind, s.second, s.vals) for s in out.series] == [
        (s.name, s.kind or ch.kind, s.second, s.vals) for s in ch.series]
    assert (out.span, out.span_second, out.updown) == (ch.span, ch.span_second, ch.updown)
    assert [s.marker for s in out.series[volumes:]] == ["none"] * (len(names) - 1) + ["none" if candles else "dot"]
    before, after = (charts.draw(c, 400, 300, measure) for c in (ch, out))
    for kind in ("R", "P"):  # the columns and the candles stand where they stood
        ours = [op for op in before if op[0] == kind and (kind == "R" or len(op[3]) == 4)]
        back = [op for op in after if op[0] == kind and (kind == "R" or len(op[3]) == 4 and op[4] != "0000FF")]
        assert [op[1:5] if kind == "R" else op[3] for op in back if kind == "R" or op[4] in ("00B050", "C00000")] == [
            op[1:5] if kind == "R" else op[3] for op in ours]
    assert [op[1:5] for op in after if op[0] == "L" and op[6] == "0000FF"] == [op[1:5] for op in before if op[0] == "L" and op[6] == "0000FF"]


def test_a_stock_chart_without_candles_marks_its_closing_values():
    out = opendocument(charts.read(prices(("High", "Low", "Close"), False)))
    close = out.series[-1]
    assert (close.name, close.marker, close.marker_color) == ("Close", "dot", "0000FF")
    ops = charts.draw(out, 400, 300, measure)
    assert sum(op[0] == "P" for op in ops) == 2  # one a day, and no legend to show a sample


def test_a_stock_chart_without_its_three_or_four_series_is_not_drawn():
    root = odf(charts.read(prices()))
    plot = next(root.iter(f"{CHART_NS}plot-area"))
    plot.remove(plot.findall(f"{CHART_NS}series")[0])  # three series, but candles ask for four

    class Deck:
        def __init__(self) -> None:
            self.unsupported = {"chart kinds not drawn (stock)": 0}

    deck_ = Deck()
    assert odp.read_chart(root, deck_) == (None, [])
    assert deck_.unsupported == {"chart kinds not drawn (stock)": 1}


def test_a_fill_that_names_only_its_colour_is_a_fill():
    root = odf(charts.read(prices()))
    for el in root.iter(f"{STYLE_NS}graphic-properties"):
        el.attrib.pop("{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}fill", None) if el.get(
            "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}fill") == "solid" else None

    class Deck:
        def __init__(self) -> None:
            self.unsupported: dict = {}

    out = odp.read_chart(root, Deck())[0]
    assert (out.updown.up[0], out.updown.down[0]) == ("00B050", "C00000")


NOT_STOCK = {"lines only": {"tag": "lineChart"}, "no candles for four": {"candles": False},
             "candles for three": {"names": ("High", "Low", "Close")}, "two volumes": {"volumes": 2}}


@pytest.mark.parametrize("how", NOT_STOCK.values(), ids=NOT_STOCK)
def test_what_is_no_stock_chart_stays_lines_and_is_counted(how):
    ch = charts.read(prices(**how))
    assert odpwrite.stock_order(ch) is None
    assert odpwrite.chart_left_out(ch) == "high-low lines and up/down bars of line charts"
    root = odf(ch)
    assert next(root.iter(f"{CHART_NS}chart")).get(f"{CHART_NS}class") != "chart:stock"
    assert not [el for el in root.iter() if el.tag.startswith(f"{CHART_NS}stock-")]


def test_a_plain_chart_is_not_counted():
    assert odpwrite.chart_left_out(charts.read(space(group("line", series([1, 2]))))) is None


@pytest.mark.parametrize(("tag", "counted"), [("lineChart", 1), ("stockChart", None)])
def test_both_opendocument_writers_count_the_bars_they_leave_out(tmp_path, tag, counted):
    xml = ET.tostring(prices(tag=tag))
    slides = deck(tmp_path / "a.pptx", [FRAME], parts={"ppt/charts/chart1.xml": xml},
                  slide_rels=[f'<Relationship Id="rId7" Type="{OD}/chart" Target="../charts/chart1.xml"/>'])
    for writer, source, target in ((odpwrite.write, slides, "a.odp"), (odtwrite.write, docx.read(chart_docx(tmp_path, xml.decode())), "c.odt")):
        report = writer(source, tmp_path / target)
        assert report["not_written"].get("high-low lines and up/down bars of line charts") == counted, target


# --- tables and symbols -----------------------------------------------------------------------------------------------

def table(first: str, second: str, last: str = "") -> str:
    def row(borders, word):
        return (f'<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders>{borders}</w:tcBorders></w:tcPr>'
                f'{para(word)}</w:tc></w:tr>')
    return ('<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>'
            + row(first, "one") + row(second, "two") + "</w:tbl>" + para("after"))


def test_the_line_under_a_row_takes_its_width_from_the_next_row(tmp_path):
    line = '<w:{} w:val="single" w:sz="{}" w:color="000000"/>'

    def ys(first, second):
        pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "t.docx", table(first, second))))
        return {t: y for _x, y, t in texts(pages[0])}

    none = ys("", "")
    under = ys(line.format("bottom", 24), '<w:top w:val="nil"/>')  # three points
    assert under["one"] == pytest.approx(none["one"])
    assert under["two"] - none["two"] == pytest.approx(3.0)
    closing = ys("", line.format("bottom", 24))
    assert closing["two"] == pytest.approx(none["two"])
    assert closing["after"] - none["after"] == pytest.approx(3.0)


def test_a_rows_colour_starts_below_the_line_above_it(tmp_path):
    line = '<w:bottom w:val="single" w:sz="24" w:color="000000"/>'
    body = table(line, "").replace("</w:tcPr>", '<w:shd w:val="clear" w:fill="ABCDEF"/></w:tcPr>')
    pages, _engine = layout.layout(docx.read(write_docx(tmp_path / "t.docx", body)))
    fills = [op for op in pages[0]["ops"] if op[0] == "R" and op[5] == "ABCDEF"]
    (rule,) = [op for op in pages[0]["ops"] if op[0] == "L" and op[2] == op[4]]
    assert len(fills) == 2
    assert fills[1][2] == pytest.approx(rule[2] + 1.5)  # half of the line's three points


def test_symbols_of_a_font_that_is_missing_are_drawn_as_unicodes_own(tmp_path, monkeypatch):
    real = typeport.find_font
    monkeypatch.setattr(typeport, "find_font", lambda name, *a, **k: None if name.lower().startswith("wingdings") else real(name, *a, **k))
    body = ('<w:p><w:r><w:rPr><w:rFonts w:ascii="{0}" w:hAnsi="{0}"/></w:rPr><w:sym w:font="{0}" w:char="F0{1}"/></w:r></w:p>')
    pages, _engine = layout.layout(docx.read(write_docx(
        tmp_path / "s.docx", body.format("Wingdings 2", "50") + body.format("Wingdings 3", "7D"))))
    assert [t for _x, _y, t in texts(pages[0])] == ["\u2713", "\u25b8"]
