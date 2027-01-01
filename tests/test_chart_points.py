"""Single points of a chart (c:dPt), pies and rings: colours, lines, slices pulled out, turned pies and what their labels say; read,
drawn, written as DrawingML and as OpenDocument, and read back."""

from __future__ import annotations

import math
from xml.etree import ElementTree as ET

import pytest
from test_xy_charts import Deck, chartml, opendocument

from officeport import chart as charts
from officeport import odp, odpwrite, piechart

NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
RED, INK = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>', '<a:solidFill><a:srgbClr val="112233"/></a:solidFill>'


def measure(text: str, style):
    """Letters half as wide as they are high."""
    w = len(text) * style.size / 2
    return w, style.size * 0.8, style.size * 0.2, lambda x, y: [("T", x, y, None, style.size, [], text, style.color, 0.0, 1.0)]


def words(ops) -> dict:
    return {op[6]: op for op in ops if op[0] == "T"}


def ser(vals, more: str = "", after: str = "", cats="abcdefgh", k: int = 0) -> str:
    points = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals) if v is not None)
    names = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(cats[:len(vals)]))
    return (f'<c:ser><c:idx val="{k}"/><c:order val="{k}"/><c:tx><c:v>S{k}</c:v></c:tx>{more}<c:cat><c:strLit><c:ptCount val="{len(vals)}"/>{names}</c:strLit></c:cat>'
            f'<c:val><c:numLit><c:ptCount val="{len(vals)}"/>{points}</c:numLit></c:val>{after}</c:ser>')


def dot(k: int, inside: str) -> str:
    return f'<c:dPt><c:idx val="{k}"/>{inside}</c:dPt>'


def paper(kind: str, inside: str, legend: str = "", axes: bool = True) -> ET.Element:
    lead = {"bar": '<c:barDir val="col"/><c:grouping val="clustered"/>', "line": '<c:grouping val="standard"/>'}.get(kind, "")
    ax = ('<c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="0"/><c:crossAx val="1"/></c:valAx>'
          if axes else "")
    ids = '<c:axId val="1"/><c:axId val="2"/>' if axes else ""
    return ET.fromstring(f'<c:chartSpace {NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:{kind}Chart>{lead}{inside}{ids}</c:{kind}Chart>{ax}</c:plotArea>'
                         f'{legend}</c:chart></c:chartSpace>')


def pie(inside: str, more: str = "", legend: str = "", kind: str = "pie") -> ET.Element:
    return paper(kind, f'<c:varyColors val="1"/>{inside}{more}', legend, axes=False)


def shown(root, w: float = 300, h: float = 200) -> list:
    return charts.draw(charts.read(root), w, h, measure)


LEGEND = '<c:legend><c:legendPos val="r"/></c:legend>'


# ---- columns, lines, bubbles

def test_a_point_with_a_colour_of_its_own_keeps_it():
    ops = shown(paper("bar", ser([1, 2, 3], dot(1, f"<c:spPr>{RED}</c:spPr>"))))
    assert [op[5] for op in ops if op[0] == "R"] == ["4472C4", "C00000", "4472C4"]


def test_a_line_round_columns_and_round_one_of_them():
    own = dot(2, f'<c:spPr><a:ln w="25400">{RED}</a:ln></c:spPr>') + dot(0, "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>")
    ops = shown(paper("bar", ser([1, 2, 3], f'<c:spPr>{INK}<a:ln w="12700">{INK}</a:ln></c:spPr>{own}')))
    boxes = [op for op in ops if op[0] == "P"]
    assert [(b[4], b[5], b[6]) for b in boxes] == [("112233", "112233", 1.0), ("112233", "C00000", 2.0)]
    assert [op[5] for op in ops if op[0] == "R"] == ["112233"]  # the first has none


def test_columns_that_are_not_filled_are_not_drawn_as_the_foot_of_a_waterfall():
    root = paper("bar", '<c:overlap val="100"/>' + ser([5, 6], "<c:spPr><a:noFill/></c:spPr>") + ser([1, 2], f"<c:spPr>{RED}</c:spPr>", k=1))
    root.find(f".//{charts.C}grouping").set("val", "stacked")
    ch = charts.read(root)
    bars = [op for op in charts.draw(ch, 300, 200, measure) if op[0] == "R"]
    assert [b[5] for b in bars] == ["C00000", "C00000"]
    again = chartml(ch)
    assert [s.color for s in again.series] == ["", "C00000"]


def test_a_gradient_is_drawn_in_its_middle_colour():
    run = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="4080FE"/></a:gs></a:gsLst></a:gradFill>'
    assert charts.read(paper("bar", ser([1], f"<c:spPr>{run}</c:spPr>"))).series[0].color == "20407F"


STRETCH = dot(2, f'<c:marker><c:symbol val="diamond"/><c:size val="12"/><c:spPr>{RED}</c:spPr></c:marker><c:spPr><a:ln w="50800">{RED}</a:ln></c:spPr>')


def test_a_stretch_of_a_line_and_a_marker_of_their_own():
    ops = shown(paper("line", ser([1, 2, 3, 2, 1], f'<c:spPr><a:ln w="12700">{INK}</a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="4"/></c:marker>{STRETCH}')))
    lines = [op for op in ops if op[0] == "L" and op[6] in ("112233", "C00000")]
    assert [(op[5], op[6]) for op in lines] == [(1.0, "112233"), (4.0, "C00000"), (1.0, "112233"), (1.0, "112233")]
    marks = [op for op in ops if op[0] == "P"]
    assert [m[4] for m in marks] == ["112233", "112233", "C00000", "112233", "112233"]
    assert len(marks[2][3]) == 4 and max(p[1] for p in marks[2][3]) == 6.0


def test_a_stretch_left_out_leaves_the_rest_whole():
    ch = charts.read(paper("line", ser([1, 2, None, 4, 5, 6], '<c:marker><c:symbol val="none"/></c:marker>' + dot(4, "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>"))))
    runs = charts.stretches([(k, 0) if v is not None else None for k, v in enumerate(ch.series[0].vals)], ch.series[0], "000000")
    assert [[p[0] for p in run] for run, _look in runs] == [[0, 1], [4, 5]]


def test_columns_coloured_by_point_name_their_points_in_the_legend():
    root = paper("bar", '<c:varyColors val="1"/>' + ser([1, 2], dot(1, f"<c:spPr>{RED}</c:spPr>")), LEGEND)
    said = words(shown(root))
    assert {"a", "b"} <= said.keys() and "S0" not in said
    keys = [op for op in shown(root) if op[0] == "R" and op[1] > 250]
    assert [k[5] for k in keys] == ["4472C4", "C00000"]


def test_a_label_can_name_its_category_and_series():
    says = '<c:dLbls><c:showVal val="1"/><c:showCatName val="1"/><c:showSerName val="1"/>{}</c:dLbls>'
    assert "S0, b, 2" in words(shown(paper("bar", ser([1, 2], says.format("")))))
    assert "S0 / b / 2" in words(shown(paper("line", ser([1, 2], says.format("<c:separator> / </c:separator>")))))


# ---- pies and rings

def slices(ops) -> list:
    return [op for op in ops if op[0] == "P"]


def middle(op) -> tuple:
    """The tip of a slice of a pie: the corner the others share."""
    return op[3][-1]


def test_a_pie_starts_where_the_file_turns_it_to_and_runs_with_the_clock():
    ops = slices(shown(pie(ser([1, 1, 2]), '<c:firstSliceAng val="90"/>')))
    (cx, cy), first = middle(ops[0]), ops[0][3]
    assert first[0][0] - cx > 80 and first[0][1] == pytest.approx(cy)  # three o'clock
    assert first[-2][0] == pytest.approx(cx) and first[-2][1] - cy > 80  # a quarter on: six


def test_slices_have_colours_and_lines_of_their_own():
    ops = slices(shown(pie(ser([1, 1, 2], dot(1, f'<c:spPr>{RED}<a:ln w="25400">{INK}</a:ln></c:spPr>') + dot(2, "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>")))))
    assert [(op[4], op[5], op[6]) for op in ops] == [("4472C4", None, 0.0), ("C00000", "112233", 2.0), ("A5A5A5", None, 0.0)]


def test_a_slice_is_pulled_out_by_shares_of_the_radius():
    ops = slices(shown(pie(ser([1, 1, 2], dot(0, '<c:explosion val="25"/>')))))
    tips = [middle(op) for op in ops]
    assert tips[1] == pytest.approx(tips[2])
    radius = math.dist(tips[1], ops[1][3][0])
    assert math.dist(tips[0], tips[1]) == pytest.approx(radius / 4)
    assert tips[0][0] > tips[1][0] and tips[0][1] < tips[1][1]  # to the upper right, where its middle points
    whole = slices(shown(pie(ser([1, 1, 2]))))
    assert radius == pytest.approx(math.dist(middle(whole[0]), whole[0][3][0]) / 1.25)  # and all of it stays inside
    every = slices(shown(pie(ser([1, 1, 2], '<c:explosion val="25"/>' + dot(0, '<c:explosion val="0"/>')))))
    assert math.dist(middle(every[1]), middle(every[0])) == pytest.approx(radius / 4)


def label(where: str = "", **said) -> str:
    place = f'<c:dLblPos val="{where}"/>' if where else ""
    return f"<c:dLbls>{place}" + "".join(f'<c:show{k} val="{v}"/>' for k, v in said.items()) + "</c:dLbls>"


def test_shares_names_and_values_at_the_slices():
    assert {"25%", "50%"} <= words(shown(pie(ser([1, 1, 2], label(Percent=1))))).keys()
    both = words(shown(pie(ser([1, 1, 2], label(CatName=1, Percent=1)))))
    assert both["c"][2] < both["50%"][2]  # the name above the share, when nothing is said to stand between them
    spaced = label(CatName=1, Percent=1).replace("</c:dLbls>", "<c:separator>; </c:separator></c:dLbls>")
    assert "c; 50%" in words(shown(pie(ser([1, 1, 2], spaced))))
    assert "c, 2, 50%" in words(shown(pie(ser([1, 1, 2], label(CatName=1, Val=1, Percent=1)))))
    fine = label(Percent=1).replace("<c:dLbls>", '<c:dLbls><c:numFmt formatCode="0.0%" sourceLinked="0"/>')
    assert "33.3%" in words(shown(pie(ser([1, 1, 1], fine))))


def test_labels_outside_stand_clear_of_the_pie_and_inside_the_chart():
    ops = shown(pie(ser([1, 2, 1, 2], label("outEnd", CatName=1, Percent=1))))
    (cx, cy), radius = middle(ops[0]), math.dist(middle(ops[0]), ops[0][3][0])
    for name in "abcd":
        op = words(ops)[name]
        assert math.hypot(op[1] + 2.5 - cx, op[2] + 2 - cy) > radius + 4
        assert 0 < op[1] < 295 and op[2] - 8 > 0
    inside = shown(pie(ser([1, 2, 1, 2], label("ctr", CatName=1))))
    r = math.dist(middle(inside[0]), inside[0][3][0])
    op = words(inside)["a"]
    assert math.hypot(op[1] + 2.5 - cx, op[2] - 3 - cy) == pytest.approx(r / 2, abs=1)
    assert r > radius  # no room is needed round it


def test_labels_turn_with_the_pie_and_stand_in_their_ring():
    ops = shown(pie(ser([1, 1, 1, 1], label("ctr", CatName=1)), '<c:firstSliceAng val="90"/>'))
    cx, cy = middle(slices(ops)[0])
    a = words(ops)["a"]
    assert a[1] + 2.5 > cx + 10 and a[2] - 3 > cy + 10  # from three o'clock to six: the lower right
    ops = shown(pie(ser([1, 1, 1, 1], label(CatName=1)) + ser([1, 1, 1, 1], label(Val=1), k=1), '<c:holeSize val="50"/>', kind="doughnut"))
    cx = middle(slices(shown(pie(ser([1, 1]))))[0])[0]
    far = max(p[0] for op in slices(ops) for p in op[3]) - cx
    first = [math.hypot(op[1] + 2.5 - cx, op[2] - 3 - 99.5) / far for op in ops if op[0] == "T" and op[6] in "abcd"]
    second = [math.hypot(op[1] + 2.5 - cx, op[2] - 3 - 99.5) / far for op in ops if op[0] == "T" and op[6] == "1"]
    assert len(first) == len(second) == 4 and all(0.5 < r < 0.75 for r in first) and all(0.75 < r < 1 for r in second)


def test_a_label_too_big_for_its_slice_goes_outside():
    ops = shown(pie(ser([99, 1], label(CatName=1, Percent=1))))
    (cx, cy), radius = middle(slices(ops)[1]), math.dist(middle(slices(ops)[1]), slices(ops)[1][3][0])
    big, small = words(ops)["99%"], words(ops)["1%"]
    assert math.hypot(big[1] + 7.5 - cx, big[2] - cy) < radius < math.hypot(small[1] + 5 - cx, small[2] - cy)


def test_a_label_moved_by_hand_has_a_line_back_to_its_slice():
    moved = ('<c:dLbls><c:dLbl><c:idx val="0"/><c:layout><c:manualLayout><c:x val="0.3"/><c:y val="0"/></c:manualLayout></c:layout></c:dLbl>'
             '<c:showVal val="1"/><c:showLeaderLines val="{}"/></c:dLbls>')
    ops = shown(pie(ser([1, 2], moved.format(1))))
    line = [op for op in ops if op[0] == "L"]
    assert len(line) == 1 and line[0][3] < words(ops)["1"][1] + 5.1
    assert not [op for op in shown(pie(ser([1, 2], moved.format(0)))) if op[0] == "L"]


def test_two_rings_share_the_room_the_first_one_inside():
    ops = slices(shown(pie(ser([1, 1]) + ser([3, 1], k=1), '<c:holeSize val="50"/>', kind="doughnut")))
    assert len(ops) == 4

    def reach(op) -> tuple:
        far = [math.hypot(p[0] - cx, p[1] - cy) / whole for p in op[3]]
        return round(min(far), 3), round(max(far), 3)
    alone = slices(shown(pie(ser([1, 1]))))
    (cx, cy), whole = middle(alone[0]), math.dist(middle(alone[0]), alone[0][3][0])
    assert [reach(op) for op in ops] == [(0.5, 0.75), (0.5, 0.75), (0.75, 1), (0.75, 1)]


def test_a_legend_shows_the_slices_own_colours():
    ops = shown(pie(ser([1, 1], dot(1, f"<c:spPr>{RED}</c:spPr>")), legend=LEGEND))
    assert [op[5] for op in ops if op[0] == "R"] == ["4472C4", "C00000"]


@pytest.mark.parametrize("vals", [[], [0, 0], [None, None], [float("inf"), 1], [-1, 1], [5]])
def test_a_pie_of_nothing_much_is_no_error(vals):
    s = charts.Series(vals=vals, cats=list("ab"), labels=True)
    ops = charts.draw(charts.Chart(kind="pie", series=[s]), 200, 100, measure)
    assert len(slices(ops)) == {1: 1, 2: 2}.get(len(vals), 0) * (sum(abs(v or 0) for v in vals) not in (0, float("inf")))


# ---- written and read back

@pytest.fixture(params=[chartml, opendocument], ids=["chartml", "opendocument"])
def again(request):
    return request.param


def look(ops) -> list:
    return [(op[4], op[5], round(op[6], 2), [(round(x, 1), round(y, 1)) for x, y in op[3][:3]]) for op in slices(ops)]


def test_a_written_pie_is_the_same_pie(again):
    own = dot(1, f'<c:explosion val="20"/><c:spPr>{RED}<a:ln w="25400">{INK}</a:ln></c:spPr>')
    ch = charts.read(pie(ser([1, 3, 2], own + label("outEnd", CatName=1, Percent=1)), '<c:firstSliceAng val="60"/>'))
    back = again(ch)
    assert (back.kind, back.turned, back.backwards) == ("pie", 60, False)
    assert back.series[0].says == ("x", "share") and back.series[0].label_pos == "outEnd"
    assert (back.series[0].points[1].fill, back.series[0].points[1].out) == ("C00000", 0.2)
    with charts.themed(("111111", "222222")):  # what the writers were given
        one, two = charts.draw(ch, 300, 200, measure), charts.draw(back, 300, 200, measure)
    assert look(one) == look(two)
    assert words(one).keys() == words(two).keys()


def test_a_written_column_keeps_its_own_colour_and_line(again):
    ch = charts.read(paper("bar", ser([1, 2, 3], f'<c:spPr>{INK}</c:spPr>{dot(1, f"<c:spPr>{RED}<a:ln w=chr(34)25400chr(34)>{INK}</a:ln></c:spPr>".replace("chr(34)", chr(34)))}'
                                      + label("outEnd", CatName=1, Val=1))))
    back = again(ch)
    assert back.series[0].points[1].fill == "C00000" and back.series[0].points[1].edge == ("112233", 2.0)
    assert 0 not in back.series[0].points or back.series[0].points[0].fill in (None, "112233")
    assert back.series[0].says == ("x", "y")


def test_a_written_line_keeps_its_stretch_and_marker():
    back = chartml(charts.read(paper("line", ser([1, 2, 3, 2], STRETCH))))
    own = back.series[0].points[2]
    assert (own.marker, own.marker_size, own.marker_color, own.line) == ("diamond", 12.0, "C00000", ("C00000", 4.0, ()))


def test_opendocuments_pies_run_against_the_clock_unless_turned_round():
    """As LibreOffice writes and reads them: the axis of values of a pie that runs with the clock is reversed."""
    ch = charts.read(pie(ser([1, 3, 2])))
    said = ET.tostring(odpwrite.chart_document(ch, 400, 300, []), encoding="unicode")
    assert 'reverse-direction="true"' in said and 'angle-offset="90"' in said
    ch.backwards = True
    assert 'reverse-direction="true"' not in ET.tostring(odpwrite.chart_document(ch, 400, 300, []), encoding="unicode")
    assert opendocument(ch).backwards


def test_the_first_ring_is_the_inner_one_when_the_file_says_so():
    """LibreOffice draws the first series outermost unless the axis of categories is said not to be reversed."""
    ch = charts.read(pie(ser([1, 1]) + ser([3, 1], k=1), kind="doughnut"))
    root = odpwrite.chart_document(ch, 400, 300, [])
    back = odp.read_chart(ET.fromstring(ET.tostring(root)), Deck(), None)[0]
    assert [s.name for s in back.series] == ["S0", "S1"] and back.hole == pytest.approx(100 / 3)
    said = ET.tostring(root, encoding="unicode").replace('chart:reverse-direction="false"', "")
    assert [s.name for s in odp.read_chart(ET.fromstring(said), Deck(), None)[0].series] == ["S1", "S0"]


def test_a_pie_against_the_clock_looks_the_same_in_a_file_that_has_none():
    ch = charts.read(pie(ser([1, 3, 2], dot(0, '<c:explosion val="30"/>') + label(CatName=1)), '<c:firstSliceAng val="30"/>'))
    ch.backwards = True
    ch.series[0].no_label = {"0"}
    turned = piechart.with_the_clock(ch, [])
    assert not turned.backwards and [s.cats for s in turned.series] == [["c", "b", "a"]]
    one, two = charts.draw(ch, 300, 200, measure), charts.draw(turned, 300, 200, measure)

    def places(ops) -> dict:
        return {op[4]: (round(sum(p[0] for p in op[3]) / len(op[3]), 3), round(sum(p[1] for p in op[3]) / len(op[3]), 3)) for op in slices(ops)}
    assert places(one) == places(two) and words(one).keys() == {"b", "c"}
    assert {k: (round(v[1], 3), round(v[2], 3)) for k, v in words(one).items()} == {k: (round(v[1], 3), round(v[2], 3)) for k, v in words(two).items()}


# ---- what a file leaves open

def test_texts_without_a_size_take_the_charts():
    title = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>T</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    root = paper("bar", ser([1, 2], label(Val=1)), LEGEND)
    root.find(charts.C + "chart").insert(0, ET.fromstring(title.replace("<c:title>", f"<c:title {NS}>")))
    ch = charts.read(root)
    assert (ch.title_style.size, ch.title_style.bold, ch.title_style.color) == (18.0, True, "000000")
    assert {ch.axis_style.size, ch.cat_style.size, ch.legend_style.size, ch.series[0].label_style.size} == {10.0}
    root.append(ET.fromstring(f'<c:txPr {NS}><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1100">{RED}</a:defRPr></a:pPr></a:p></c:txPr>'))
    ch = charts.read(root)
    assert ch.title_style.size == pytest.approx(13.2)  # as Office itself writes for a chart of 11 pt
    assert {(s.size, s.color) for s in (ch.axis_style, ch.cat_style, ch.legend_style, ch.series[0].label_style)} == {(11.0, "C00000")}
