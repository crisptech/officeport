"""Charts whose points have a place along both axes (scatter, bubble) or stand round a wheel (radar), smoothed lines,
trendlines and error bars: where everything is drawn, what the fits say, and that written files keep them. The plot area is
given by hand (40, 30 to 360, 270 of a chart of 400 by 300) so each place can be worked out on paper."""

from __future__ import annotations

import math
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from dataclasses import replace

import pytest
from deckmake import OD, deck
from test_chart_look import measure, series, spots, titled, words
from test_m16c import C_NS, chart_docx

import officeport
from officeport import chart as charts
from officeport import odp, odpwrite, pptxwrite, xychart
from officeport.xychart import ErrorBars, Trend

C = charts.C
BOX = (40, 30, 360, 270)
LAYOUT = ('<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>'
          '<c:x val="0.1"/><c:y val="0.1"/><c:w val="0.8"/><c:h val="0.8"/></c:manualLayout></c:layout>')


def nums(tag: str, values, code: str = "General") -> str:
    points = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(values) if v is not None)
    return f'<c:{tag}><c:numLit><c:formatCode>{code}</c:formatCode><c:ptCount val="{len(values)}"/>{points}</c:numLit></c:{tag}>'


def pen(rgb: str, width: int = 12700, dash: str = "") -> str:
    return (f'<a:ln w="{width}"><a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill>'
            + (f'<a:prstDash val="{dash}"/>' if dash else "") + "</a:ln>")


def ser(xs, ys, k: int = 0, name: str = "S", look: str = "", more: str = "", after: str = "") -> str:
    """`more` stands before the values, `after` behind them."""
    look = look or f"<c:spPr>{pen('112233')}</c:spPr>"
    return (f'<c:ser><c:idx val="{k}"/><c:order val="{k}"/><c:tx><c:v>{name}</c:v></c:tx>{look}{more}'
            + (nums("xVal", xs) if xs else "") + nums("yVal", ys) + after + "</c:ser>")


def axis(own: int, other: int, low=0, high=10, unit=5, more: str = "", cross: str = '<c:crosses val="autoZero"/>', scaling: str = "") -> str:
    ends = "".join(f'<c:{tag} val="{v}"/>' for tag, v in (("max", high), ("min", low)) if v is not None)
    return (f'<c:valAx><c:axId val="{own}"/><c:scaling>{scaling}{ends}</c:scaling><c:delete val="0"/>{more}'
            f'<c:spPr>{pen("0000AA" if own % 2 else "00AA00")}</c:spPr><c:crossAx val="{other}"/>{cross}'
            + (f'<c:majorUnit val="{unit}"/>' if unit else "") + "</c:valAx>")


def paper(kind: str, inside: str, axes: str = "", after: str = "", start: str = "", layout: str = LAYOUT) -> ET.Element:
    return ET.fromstring(
        f'<c:chartSpace {C_NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea>{layout}<c:{kind}Chart>{start}{inside}'
        f'<c:axId val="1"/><c:axId val="2"/></c:{kind}Chart>{axes or axis(1, 2) + axis(2, 1)}</c:plotArea>{after}</c:chart></c:chartSpace>')


def drawn(root) -> list:
    return charts.draw(root if isinstance(root, charts.Chart) else charts.read(root), 400, 300, measure)


def lines(ops, color: str) -> list:
    return [op[1:5] for op in ops if op[0] == "L" and op[6] == color]


def marks(ops) -> list:
    return [op[1:3] for op in ops if op[0] == "P"]


def near(*values):
    return pytest.approx(values, abs=1e-6)


# --- scatter ----------------------------------------------------------------------------------------------------------

def test_a_point_stands_where_both_its_values_say():
    ops = drawn(paper("scatter", ser([0, 5, 10], [10, 2.5, 0])))
    assert marks(ops) == [near(40, 30), near(200, 210), near(360, 270)]
    assert lines(ops, "112233") == [near(40, 30, 200, 210), near(200, 210, 360, 270)]


def test_a_missing_value_breaks_the_line():
    ops = drawn(paper("scatter", ser([0, 2, 4, 6, 8], [1, 2, None, 4, 5])))
    assert len(marks(ops)) == 4 and len(lines(ops, "112233")) == 2


@pytest.mark.parametrize("words_for_x", ["", '<c:xVal><c:strLit><c:ptCount val="3"/><c:pt idx="0"><c:v>one</c:v></c:pt><c:pt idx="1"><c:v>two</c:v></c:pt></c:strLit></c:xVal>'])
def test_points_without_numbers_along_the_axis_stand_at_one_two_three(words_for_x):
    ops = drawn(paper("scatter", ser(None, [0, 0, 0], more=words_for_x)))
    assert marks(ops) == [near(72, 270), near(104, 270), near(136, 270)]


@pytest.mark.parametrize("cross, x, y", [('<c:crosses val="autoZero"/>', 200, 150), ('<c:crosses val="min"/>', 40, 270), ('<c:crosses val="max"/>', 360, 30),
                                         ('<c:crossesAt val="-5"/>', 120, 210)])
def test_an_axis_crosses_the_other_where_it_says(cross, x, y):
    axes = axis(1, 2, -10, 10, cross=cross) + axis(2, 1, -10, 10, cross=cross)
    ops = drawn(paper("scatter", ser([1], [1]), axes))
    assert lines(ops, "0000AA")[0] == near(40, y, 360, y)
    assert lines(ops, "00AA00")[0] == near(x, 30, x, 270)


def test_only_one_axis_moves_when_only_one_says_so():
    ops = drawn(paper("scatter", ser([1], [1]), axis(1, 2, -10, 10, cross='<c:crosses val="min"/>') + axis(2, 1, -10, 10)))
    assert lines(ops, "0000AA")[0] == near(40, 270, 360, 270) and lines(ops, "00AA00")[0] == near(200, 30, 200, 270)


def test_a_reversed_axis_runs_the_other_way():
    turned = '<c:orientation val="maxMin"/>'
    ops = drawn(paper("scatter", ser([0, 10], [0, 5]), axis(1, 2, scaling=turned) + axis(2, 1, scaling=turned)))
    assert marks(ops) == [near(360, 30), near(40, 150)]


@pytest.mark.parametrize("where, outside", [("low", lambda x, y: (y > 270, x < 40)), ("high", lambda x, y: (y < 30, x > 360)), ("nextTo", lambda x, y: (150 < y < 175, 160 < x < 200))])
def test_numbers_stand_beside_their_axis_or_at_an_end(where, outside):
    said = f'<c:numFmt formatCode="{{}}" sourceLinked="0"/><c:tickLblPos val="{where}"/>'
    axes = (axis(1, 2, -10, 10, more=said.format('&quot;x&quot;0')) + axis(2, 1, -10, 10, more=said.format('&quot;y&quot;0')))
    ops = words(drawn(paper("scatter", ser([1], [1]), axes)))
    assert outside(*ops["x5"][1:3])[0] and outside(*ops["y5"][1:3])[1]


def test_an_axis_without_numbers_keeps_its_line():
    ops = drawn(paper("scatter", ser([1], [1]), axis(1, 2, more='<c:tickLblPos val="none"/>') + axis(2, 1, more='<c:tickLblPos val="none"/>')))
    assert not words(ops) and lines(ops, "0000AA") and lines(ops, "00AA00")


def test_a_logarithmic_axis_across_leaves_out_what_it_cannot_show():
    log = '<c:logBase val="10"/>'
    ops = drawn(paper("scatter", ser([1, 10, 100, 0, -5], [0, 5, 10, 5, 5]), axis(1, 2, 1, 100, None, scaling=log) + axis(2, 1)))
    assert marks(ops) == [near(40, 270), near(200, 150), near(360, 30)] and len(lines(ops, "112233")) == 2


def test_axes_find_round_numbers_of_their_own():
    chart = charts.read(paper("scatter", ser([12, 47], [130, 910]), axis(1, 2, None, None, None) + axis(2, 1, None, None, None), layout=""))
    said = words(drawn(chart))
    assert {"0", "50", "1000", "200"} <= set(said)


def test_room_is_left_for_the_numbers_and_titles():
    axes = axis(1, 2, more=titled("Across")) + axis(2, 1, more=titled("Up", -5400000))
    ops = drawn(paper("scatter", ser([0, 10], [0, 10]), axes, layout=""))
    (left, bottom), (right, top) = marks(ops)
    said = words(ops)
    assert left > 25 and bottom < 275 and right <= 400 and top > 0
    assert spots(ops)["Across"][1] > bottom + 15
    assert all(0 <= op[1] and op[1] + len("".join(op[6])) * op[4] / 2 <= 400 for word, op in said.items() if word not in ("Up", "Across"))


def test_room_is_left_for_the_numbers_alone():
    ops = drawn(paper("scatter", ser([0, 10], [0, 10]), axis(1, 2) + axis(2, 1, more='<c:numFmt formatCode="0.0000" sourceLinked="0"/>'), layout=""))
    assert words(ops)["10.0000"][1] >= 0 and marks(ops)[0][0] > 7 * 4.5


def test_a_label_taken_away_stays_away():
    gone = '<c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls>'
    said = words(drawn(paper("scatter", ser([3, 4], [7, 8], more=gone))))
    assert "8" in said and "7" not in said


def test_the_second_axis_counts_the_second_chart():
    root = paper("scatter", ser([0, 10], [0, 10]) + '<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:scatterChart>'
                 + ser([0, 10], [0, 50], 1, "Far", look=f"<c:spPr>{pen('AA0000')}</c:spPr>") + '<c:axId val="3"/><c:axId val="4"/>',
                 axis(1, 2) + axis(2, 1) + axis(3, 4) + axis(4, 3, 0, 100, 50, cross='<c:crosses val="max"/>'))
    root.find(f"{C}chart/{C}plotArea/{C}scatterChart[2]").remove(root.findall(f"{C}chart/{C}plotArea/{C}scatterChart[2]/{C}axId")[-1])
    root.find(f"{C}chart/{C}plotArea/{C}scatterChart[2]").remove(root.findall(f"{C}chart/{C}plotArea/{C}scatterChart[2]/{C}axId")[-1])
    chart = charts.read(root)
    assert [s.second for s in chart.series] == [False, True] and chart.second.high == 100
    ops = drawn(chart)
    assert lines(ops, "AA0000") == [near(40, 270, 360, 150)]
    assert words(ops)["100"][1] > 360


@pytest.mark.parametrize("shown, said", [("showVal", "7"), ("showCatName", "3"), ("showSerName", "S")])
def test_a_label_says_what_was_asked(shown, said):
    ops = words(drawn(paper("scatter", ser([3], [7], more=f'<c:dLbls><c:dLblPos val="t"/><c:{shown} val="1"/></c:dLbls>'))))
    assert ops[said][2] < 270 - 0.7 * 240  # above its point


def test_a_label_of_two_parts():
    ops = words(drawn(paper("scatter", ser([3], [7], more='<c:dLbls><c:showVal val="1"/><c:showCatName val="1"/><c:separator>; </c:separator></c:dLbls>'))))
    assert "3; 7" in ops


# --- smoothed lines ---------------------------------------------------------------------------------------------------

def test_a_smoothed_line_goes_through_every_point_and_stays_near():
    points = [(0, 0), (10, 40), (20, 0), (30, 0), (200, 5)]
    curve = xychart.smoothed(points)
    assert [min(math.dist(p, q) for q in curve) for p in points] == [pytest.approx(0, abs=1e-9)] * 5
    assert len(curve) == 4 * xychart.STEPS + 1
    assert all(-10 < y < 45 for _x, y in curve)
    xs = [x for x, _y in curve]
    assert xs == sorted(xs)  # it never runs back


def test_a_smoothed_line_bends_and_two_points_make_a_straight_one():
    curve = xychart.smoothed([(0, 0), (10, 10), (20, 0)])
    assert max(abs(y - (x if x < 10 else 20 - x)) for x, y in curve) > 0.5
    assert xychart.smoothed([(0, 0), (10, 10)]) == [(0, 0), (10, 10)]


@pytest.mark.parametrize("smooth", ["0", "1"])
def test_only_what_is_marked_smooth_is(smooth):
    ops = drawn(paper("scatter", ser([0, 5, 10], [0, 10, 0], after=f'<c:smooth val="{smooth}"/>')))
    assert len(lines(ops, "112233")) == (2 if smooth == "0" else 2 * xychart.STEPS)


def test_a_line_chart_can_be_smooth_too():
    one = series([0, 10, 0], more=f"<c:spPr>{pen('112233')}</c:spPr>").replace("</c:ser>", '<c:smooth val="1"/></c:ser>')
    root = paper("line", one, '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx>' + axis(2, 1))
    assert len(lines(drawn(root), "112233")) == 2 * xychart.STEPS


# --- bubbles ----------------------------------------------------------------------------------------------------------

def bubbles(sizes, start: str = "", end: str = "") -> list:
    """(where, how wide) of each bubble in drawing order."""
    xs = [2 * k + 1 for k in range(len(sizes))]
    look = '<c:spPr><a:solidFill><a:srgbClr val="5B9BD5"/></a:solidFill></c:spPr>'
    ops = drawn(paper("bubble", ser(xs, [5] * len(xs), look=look, after=nums("bubbleSize", sizes)) + end, start=start))
    return [(op[1], 2 * max(x for x, _y in op[3])) for op in ops if op[0] == "P"]


def test_a_bubbles_area_stands_for_its_size():
    found = bubbles([4, 16, 1])
    assert found == [near(136, 60), near(72, 30), near(200, 15)]  # a quarter of 240 across; the smaller ones on top


def test_a_bubbles_width_can_stand_for_it_instead():
    assert [w for _x, w in bubbles([4, 16, 1], end='<c:sizeRepresents val="w"/>')] == near(60, 15, 3.75)


def test_bubbles_are_scaled_and_negative_ones_left_out_unless_asked_for():
    assert [w for _x, w in bubbles([4, -16], end='<c:bubbleScale val="50"/>')] == [pytest.approx(15)]
    assert [w for _x, w in bubbles([4, -16], end='<c:showNegBubbles val="1"/>')] == [pytest.approx(60), pytest.approx(30)]


# --- radar ------------------------------------------------------------------------------------------------------------

def wheel(values, start: str = '<c:radarStyle val="marker"/>', turned: bool = False, look: str = "") -> list:
    one = series(values, more=look or f"<c:spPr>{pen('112233')}</c:spPr>")
    cat = f'<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="{"maxMin" if turned else "minMax"}"/></c:scaling><c:delete val="0"/><c:crossAx val="2"/></c:catAx>'
    return drawn(paper("radar", one, cat + axis(2, 1, more="<c:majorGridlines><c:spPr>" + pen("DDDDDD") + "</c:spPr></c:majorGridlines>"), start=start))


@pytest.mark.parametrize("turned", [False, True])
def test_a_radar_chart_runs_clockwise_from_the_top(turned):
    top, right, foot, left = marks(wheel([10, 10, 5, 10], turned=turned))
    if turned:
        right, left = left, right
    r = 150 - top[1]
    assert top[0] == pytest.approx(200) and 90 < r < 120
    assert right == near(200 + r, 150) and left == near(200 - r, 150) and foot == near(200, 150 + r / 2)


def test_a_radar_charts_line_closes_and_its_gridlines_have_a_side_for_each_category():
    ops = wheel([10, 10, 5, 10, 7])
    assert len(lines(ops, "112233")) == 5 and len(lines(ops, "DDDDDD")) == 2 * 5
    assert len(lines(ops, "00AA00")) == 5  # a spoke each


def test_a_radar_chart_with_a_gap_and_one_without_marks():
    assert len(lines(wheel([10, None, 5, 10, 7][:1] + [3, 5, 10, 7]), "112233")) == 5
    ops = wheel([1, 2, 3], start='<c:radarStyle val="standard"/>')
    assert not marks(ops) and len(lines(ops, "112233")) == 3


def test_a_filled_radar_chart_is_an_area():
    ops = wheel([10, 10, 5, 10], '<c:radarStyle val="filled"/>', look='<c:spPr><a:solidFill><a:srgbClr val="445566"/></a:solidFill></c:spPr>')
    (area,) = [op for op in ops if op[0] == "P"]
    assert area[4] == "445566" and len(area[3]) == 4 and not lines(ops, "445566")


def test_a_radar_charts_names_stand_round_it():
    said = words(wheel([10, 10, 10, 10]))
    assert said["c0"][2] < said["c1"][2] < said["c2"][2] and said["c3"][1] < 200 < said["c1"][1]


# --- trendlines -------------------------------------------------------------------------------------------------------

XS = [1.0, 2.0, 3.0, 5.0, 8.0]


@pytest.mark.parametrize("kind, order, of, says", [
    ("linear", 2, lambda x: 3 * x - 2, "y = 3x - 2"), ("linear", 2, lambda x: -x, "y = -x"),
    ("poly", 2, lambda x: 0.5 * x * x - x + 4, "y = 0.5x\u00b2 - x + 4"), ("poly", 3, lambda x: x ** 3 + 2, "y = x\u00b3 + 2"),
    ("log", 2, lambda x: 2 * math.log(x) + 1, "y = 2ln(x) + 1"), ("exp", 2, lambda x: 1.5 * math.exp(0.25 * x), "y = 1.5e^0.25x"),
    ("power", 2, lambda x: 4 * x ** 1.5, "y = 4x^1.5")])
def test_a_trendline_finds_the_curve_its_points_lie_on(kind, order, of, says):
    points, said = xychart.trend_points(Trend(kind, order, equation=True, fit=True), [(x, of(x)) for x in XS])
    assert said == [says, "R\u00b2 = 1"]
    assert all(y == pytest.approx(of(x), rel=1e-7, abs=1e-7) for x, y in points)
    assert (points[0][0], points[-1][0]) == (1, 8)


def test_a_trendlines_fit_between_scattered_points():
    data = list(zip([150, 155, 160, 165, 170, 175, 180, 185, 190], [52, 58, 59, 66, 68, 72, 79, 81, 90], strict=True))
    points, said = xychart.trend_points(Trend(equation=True, fit=True), data)  # LibreOffice: 0.89 x - 81.8556, 0.980142
    assert said == ["y = 0.89x - 81.856", "R\u00b2 = 0.9801"] and points[0][1] == pytest.approx(0.89 * 150 - 81.8555555556)
    data = list(zip(range(1, 8), [2, 3.5, 7, 14, 22, 31, 45], strict=True))  # LibreOffice: 1.09524 x2 - 1.65476 x + 2.5, 0.998784
    assert xychart.trend_points(Trend("poly", equation=True, fit=True), data)[1] == ["y = 1.0952x\u00b2 - 1.6548x + 2.5", "R\u00b2 = 0.9988"]


def test_years_do_not_wear_a_high_order_out():
    of = [(x, (x - 2010) ** 5 / 1000 + (x - 2010) ** 2) for x in range(2000, 2022)]
    points, said = xychart.trend_points(Trend("poly", 6, fit=True), of)
    assert said == ["R\u00b2 = 1"] and all(y == pytest.approx((x - 2010) ** 5 / 1000 + (x - 2010) ** 2, abs=1e-3) for x, y in points)


def test_a_trendline_through_a_given_start_and_beyond_its_points():
    points, _said = xychart.trend_points(Trend(intercept=1.0, forward=2, backward=0.5), [(1, 3), (2, 5), (4, 9)])
    assert points == [near(0.5, 2), near(6, 13)]
    points, _said = xychart.trend_points(Trend("exp", intercept=2.0), [(1, 2 * math.e), (3, 2 * math.e ** 3)])
    assert points[-1] == near(3, 2 * math.e ** 3)
    points, _said = xychart.trend_points(Trend(intercept=0.0), [(1, 1), (2, 4)])
    assert points[0] == near(1, 1.8)  # sum of xy over sum of xx


def test_a_moving_average():
    points, said = xychart.trend_points(Trend("movingAvg", period=3), [(k, v) for k, v in enumerate([3, 6, 9, 0, 3])])
    assert points == [(2, 6), (3, 5), (4, 4)] and said == []


@pytest.mark.parametrize("kind, data", [("linear", [(1, 1)]), ("linear", [(2, 1), (2, 5)]), ("poly", [(1, 1), (2, 2)]), ("log", [(-1, 1), (0, 2)]),
                                        ("exp", [(1, 0), (2, -3)]), ("linear", []), ("power", [(None, None), (1, 2)])])
def test_a_trendline_that_cannot_be_is_not_drawn(kind, data):
    assert xychart.trend_points(Trend(kind), data) == ([], [])


TREND = ('<c:trendline><c:spPr>' + pen("C00000", dash="sysDot") + '</c:spPr><c:trendlineType val="linear"/>{}<c:dispRSqr val="0"/><c:dispEq val="1"/></c:trendline>')


def test_a_trendline_is_drawn_named_and_said():
    root = paper("scatter", ser([0, 10], [0, 5], name="Speed", more=TREND.format("")), after='<c:legend><c:legendPos val="r"/></c:legend>')
    ops = drawn(root)
    red = lines(ops, "C00000")
    on = [seg for seg in red if seg[1] != seg[3]]  # the other ones are the legend's
    assert on[0][:2] == near(40, 270) and len(on) > 50  # dots
    assert sum(math.dist(s[:2], s[2:]) for s in on) == pytest.approx(math.dist((40, 270), (360, 150)) / 2, rel=0.02)
    assert {"Linear (Speed)", "y = 0.5x"} <= set(words(ops))


def test_a_trendline_over_columns_counts_them_from_one():
    more = TREND.format("").replace("C00000", "C00001").replace(' val="1"/></c:trendline>', ' val="1"/></c:trendline>')
    cat = '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx>'
    ops = drawn(paper("bar", series([2, 4, 6, 8], more=more), cat + axis(2, 1), start='<c:barDir val="col"/><c:grouping val="clustered"/>'))
    red = lines(ops, "C00001")
    assert red[0][:2] == near(80, 270 - 48) and red[-1][2] == pytest.approx(320, abs=1.5) and "y = 2x" in words(ops)


# --- error bars -------------------------------------------------------------------------------------------------------

@pytest.mark.parametrize("bars, wanted", [
    (ErrorBars(kind="fixedVal", value=2), [(2, 2, 2), None, (4, 2, 2), (9, 2, 2)]),
    (ErrorBars(kind="percentage", value=50), [(2, 1, 1), None, (4, 2, 2), (9, 4.5, 4.5)]),
    (ErrorBars(kind="cust", more=(1.0, 2.0, 3.0), less=(5.0,)), [(2, 1, 5), None, (4, 3, 5), (9, 0, 5)]),
    (ErrorBars(kind="fixedVal", value=2, minus=False), [(2, 2, 0), None, (4, 2, 0), (9, 2, 0)]),
    (ErrorBars(kind="fixedVal", value=2, plus=False), [(2, 0, 2), None, (4, 0, 2), (9, 0, 2)])])
def test_how_far_error_bars_reach(bars, wanted):
    assert xychart.reaches(bars, [2, None, 4, 9]) == wanted


def test_error_bars_from_the_spread():
    sd = math.sqrt(13)  # of 2, 4, 9: mean 5, squares 9 + 1 + 16 over 2
    assert xychart.reaches(ErrorBars(kind="stdErr"), [2, 4, 9])[1] == pytest.approx((4, sd / math.sqrt(3), sd / math.sqrt(3)))
    assert xychart.reaches(ErrorBars(kind="stdDev", value=2), [2, 4, 9])[1] == pytest.approx((5, 2 * sd, 2 * sd))


ERRORS = ('<c:errBars>{}<c:errBarType val="{}"/><c:errValType val="fixedVal"/><c:noEndCap val="{}"/><c:val val="1"/><c:spPr>' + pen("EE0000") + '</c:spPr></c:errBars>')


def test_error_bars_stand_on_their_points_with_and_without_caps():
    ops = drawn(paper("scatter", ser([5], [5], more=ERRORS.format('<c:errDir val="y"/>', "both", 0) + ERRORS.format('<c:errDir val="x"/>', "plus", 1))))
    up, cap, down, _cap, across = lines(ops, "EE0000")
    assert up == near(200, 150, 200, 126) and down == near(200, 150, 200, 174) and across == near(200, 150, 232, 150)
    assert cap[1] == cap[3] == pytest.approx(126) and cap[2] - cap[0] == pytest.approx(5.4)


def test_error_bars_stand_on_each_column_of_a_category():
    bars = ERRORS.format("", "both", 1)
    cat = '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx>'
    ops = drawn(paper("bar", series([5], 0, more=bars) + series([5], 1, more=bars), cat + axis(2, 1), start='<c:barDir val="col"/><c:grouping val="clustered"/>'))
    middles = sorted({round(op[0], 3) for op in lines(ops, "EE0000")})
    columns = sorted(round(op[1] + op[3] / 2, 3) for op in ops if op[0] == "R" and op[4] > 50)
    assert len(columns) == 2 and middles == pytest.approx(columns, abs=0.01)


def test_nothing_is_drawn_outside_the_plot_area():
    ops = drawn(paper("scatter", ser([5, 30], [5, 40], more=TREND.format('<c:forward val="50"/>') + ERRORS.format('<c:errDir val="y"/>', "both", 0).replace('"1"', '"99"'))))
    for color in ("112233", "C00000", "EE0000"):
        assert lines(ops, color)
        for x1, y1, x2, y2 in lines(ops, color):
            assert 39.9 <= min(x1, x2) and max(x1, x2) <= 360.1 and 29.9 <= min(y1, y2) and max(y1, y2) <= 270.1


# --- error bars and trendlines of bars and heaped columns ---------------------------------------------------------------

CAT = '<c:catAx><c:axId val="1"/><c:scaling>{}</c:scaling><c:delete val="0"/><c:crossAx val="2"/></c:catAx>'
RED = ERRORS.format("", "both", 1)
LINE = TREND.format("").replace('<a:prstDash val="sysDot"/>', "")  # unbroken, so its ends can be read


def bars(inside: str, way: str = "bar", grouping: str = "clustered", turned: bool = False, high: int = 10) -> list:
    """Columns or bars on an axis of 0 to `high`; two categories are 160 high (bars: 120) in the plot area 40, 30 to 360, 270."""
    scaling = '<c:orientation val="maxMin"/>' if turned else ""
    return drawn(paper("bar", inside, CAT.format(scaling) + axis(2, 1, 0, high, high),
                       start=f'<c:barDir val="{way}"/><c:grouping val="{grouping}"/>'))


def errors_along(ops) -> list:
    return [tuple(round(v, 6) for v in line) for line in lines(ops, "EE0000")]


@pytest.mark.parametrize("turned", [False, True])
def test_error_bars_of_bars_lie_level_at_each_bars_end(turned):
    ops = bars(series([5, 8], more=RED), turned=turned)
    first, second = (90, 210) if turned else (210, 90)  # the first category stands at the bottom
    assert errors_along(ops) == [(200, first, 232, first), (200, first, 168, first), (296, second, 328, second), (296, second, 264, second)]


def test_error_bars_of_bars_have_upright_caps():
    ops = bars(series([5], more=ERRORS.format("", "plus", 0)))
    assert errors_along(ops) == [(200, 150, 232, 150), (232, 147.3, 232, 152.7)]


def test_error_bars_stand_on_each_bar_of_a_category():
    ops = bars(series([5], 0, more=RED) + series([5], 1, more=RED))
    middles = sorted({line[1] for line in errors_along(ops)})
    assert middles == pytest.approx(sorted(op[2] + op[4] / 2 for op in ops if op[0] == "R"), abs=1e-5) and len(middles) == 2


@pytest.mark.parametrize("turned", [False, True])
def test_error_bars_of_a_stacked_column_stand_on_top_of_its_own_piece(turned):
    ops = bars(series([2, 3], 0) + series([3, 4], 1, more=RED), "col", "stacked", turned)
    first, second = (280, 120) if turned else (120, 280)
    # the pieces end at 5 and 7 of 10, each 1 up and down: 24 points a unit, up from 270
    assert errors_along(ops) == [(first, 150, first, 126), (first, 150, first, 174), (second, 102, second, 78), (second, 102, second, 126)]


def test_error_bars_of_the_lower_piece_and_of_a_stacked_bar():
    ops = bars(series([2], 0, more=ERRORS.format("", "plus", 1)) + series([3], 1, more=ERRORS.format("", "minus", 1)), grouping="stacked")
    assert errors_along(ops) == [(104, 150, 136, 150), (200, 150, 168, 150)]


def test_error_bars_go_below_a_piece_that_hangs_below_the_axis():
    inside = series([-2], 0) + series([-3], 1, more=ERRORS.format("", "plus", 1))
    ops = drawn(paper("bar", inside, CAT.format("") + axis(2, 1, -10, 10, 10), start='<c:barDir val="col"/><c:grouping val="stacked"/>'))
    assert errors_along(ops) == [(200, 210, 200, 198)]  # from -5 up to -4


def test_error_bars_of_a_full_stack_are_shares_too():
    ops = drawn(paper("bar", series([1], 0) + series([3], 1, more=RED), CAT.format("") + axis(2, 1, 0, 1, 1),
                      start='<c:barDir val="col"/><c:grouping val="percentStacked"/>'))
    assert errors_along(ops) == [(200, 30, 200, 30), (200, 30, 200, 90)]  # a quarter up and down from the top; above it: the edge


def test_the_spread_of_a_stacked_series_stands_round_its_mean():
    spread = ERRORS.format("", "both", 1).replace("fixedVal", "stdDev")
    ops = bars(series([4, 4], 0) + series([2, 4], 1, more=spread), "col", "stacked")
    down = 24 * math.sqrt(2)  # the values' own spread, round their mean of 3
    assert [v for line in errors_along(ops) for v in line] == pytest.approx(
        [v for x in (120, 280) for y in (198 - down, 198 + down) for v in (x, 198, x, y)], abs=1e-5)


def test_heaped_series_have_no_trendlines():
    ops = bars(series([2, 4], 0, more=LINE), "col", "stacked")
    assert not lines(ops, "C00000") and not {"Linear (S)", "y = 2x"} & set(words(ops))
    chart = charts.read(paper("bar", series([2, 4], more=LINE), CAT.format("") + axis(2, 1), start='<c:barDir val="bar"/><c:grouping val="stacked"/>'))
    drawn(chart)
    assert chart.unsupported == []


def test_a_legend_names_no_trendline_that_is_not_drawn():
    said = []
    for grouping in ("clustered", "stacked"):
        root = paper("bar", series([2, 4], more=LINE), CAT.format("") + axis(2, 1), '<c:legend><c:legendPos val="r"/></c:legend>',
                     start=f'<c:barDir val="col"/><c:grouping val="{grouping}"/>')
        said.append("Linear (S)" in words(drawn(root)))
    assert said == [True, False]


def test_error_bars_of_heaped_lines_are_still_counted_as_left_out():
    chart = charts.read(paper("line", series([2, 4], more=RED), CAT.format("") + axis(2, 1), start='<c:grouping val="stacked"/>'))
    assert not lines(drawn(chart), "EE0000") and chart.unsupported == ["error bars of heaped lines and areas"]


@pytest.mark.parametrize("turned", [False, True])
def test_a_trendline_of_bars_counts_the_categories_up_the_side(turned):
    ops = bars(series([2, 4, 6, 8], more=LINE), turned=turned)
    ys = (60, 240) if turned else (240, 60)  # four categories of 60
    red = lines(ops, "C00000")
    assert red[0][:2] == near(104, ys[0]) and red[-1][2:] == near(296, ys[1]) and "y = 2x" in words(ops)


def test_a_trendlines_words_stay_inside_the_plot_area():
    ops = bars(series([8, 1], more=LINE))
    assert min(op[1] for word, op in words(ops).items() if word.startswith("y =")) >= 40


@pytest.mark.parametrize("turned", [False, True])
def test_columns_of_a_turned_category_axis_take_their_lines_with_them(turned):
    ops = bars(series([2, 4, 6, 8], more=LINE + RED), "col", turned=turned)
    xs = (320, 80) if turned else (80, 320)
    red = lines(ops, "C00000")
    assert red[0][:2] == near(xs[0], 222) and red[-1][2:] == near(xs[1], 78)
    assert errors_along(ops)[0] == (xs[0], 222, xs[0], 198)


def test_stacked_columns_on_the_second_axis_count_on_it():
    far = ('<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>' + series([20], 1) + series([30], 2, more=RED)
           + '<c:axId val="3"/><c:axId val="4"/></c:barChart>')
    root = paper("bar", series([5], 0), CAT.format("") + axis(2, 1) + axis(4, 3, 0, 100, 50, cross='<c:crosses val="max"/>'),
                 start='<c:barDir val="col"/><c:grouping val="stacked"/>')
    root.find(f"{C}chart/{C}plotArea").insert(2, ET.fromstring(far.replace("<c:barChart>", f"<c:barChart {C_NS}>")))
    chart = charts.read(root)
    assert [s.second for s in chart.series] == [False, True, True]
    assert errors_along(drawn(chart)) == [(200, 150, 200, pytest.approx(147.6)), (200, 150, 200, pytest.approx(152.4))]


def test_error_bars_along_bars_whatever_way_the_file_names():
    named = ERRORS.format('<c:errDir val="x"/>', "both", 1)
    assert errors_along(bars(series([5], more=named))) == errors_along(bars(series([5], more=RED)))


def test_a_written_chart_of_bars_keeps_its_error_bars_and_trendline(again):
    ch = charts.read(paper("bar", series([2, 4, 6], more=LINE + ERRORS.format("", "both", 0)), CAT.format("") + axis(2, 1), start='<c:barDir val="bar"/><c:grouping val="clustered"/>'))
    out = again(ch)
    assert out.kind == "bar"
    assert [replace(t, width=1) for t in out.series[0].trends] == [replace(t, width=1) for t in ch.series[0].trends]
    assert [replace(e, width=1) for e in out.series[0].errors] == [replace(e, width=1) for e in ch.series[0].errors]


# --- a turned category axis, trendlines beyond the axis ---------------------------------------------------------------

def lined(values: list, more: str, high: int = 8, turned: bool = False, grouping: str = "standard") -> list:
    """A line chart on an axis of 0 to `high`, in the plot area 40, 30 to 360, 270."""
    scaling = '<c:orientation val="maxMin"/>' if turned else ""
    return drawn(paper("line", series(values, more=more), CAT.format(scaling) + axis(2, 1, 0, high, high),
                       start=f'<c:grouping val="{grouping}"/>'))


@pytest.mark.parametrize("turned", [False, True])
def test_trendlines_and_error_bars_of_a_line_follow_a_turned_category_axis(turned):
    ops = lined([2, 4, 6, 8], LINE + RED, 10, turned)
    xs = (320, 80) if turned else (80, 320)  # four categories of 80
    red = lines(ops, "C00000")
    assert red[0][:2] == near(xs[0], 222) and red[-1][2:] == near(xs[1], 78)
    assert errors_along(ops)[0] == (xs[0], 222, xs[0], 198)


@pytest.mark.parametrize("turned", [False, True])
def test_a_trendline_ends_where_it_leaves_the_axis(turned):
    ops = lined([2, 6, 10], LINE, 8, turned)
    # 30 points a unit; 8 is reached half way between the second and the third category (253 1/3, or as far from the right)
    end = 400 - (40 + 320 / 3 * 2) if turned else 40 + 320 / 3 * 2
    start = 40 + 320 * (5 / 6 if turned else 1 / 6)
    (red,) = lines(ops, "C00000")
    assert red == near(start, 210, end, 30)
    assert 30 <= words(ops)["y = 4x - 2"][2] <= 270


def test_a_trendline_comes_back_where_it_crosses_again():
    average = LINE.replace('"linear"', '"movingAvg"').replace("<c:dispRSqr", '<c:period val="2"/><c:dispRSqr')
    ops = lined([2, 2, 18, 2, 2], average)  # averages of 2, 10, 10, 2 at the last four of five categories of 64
    assert lines(ops, "C00000") == [near(136, 210, 184, 30), near(280, 30, 328, 210)]


def test_the_words_of_a_trendline_that_leaves_below_stay_in_the_plot_area():
    ops = drawn(paper("line", series([10, 6, 2], more=LINE), CAT.format("") + axis(2, 1, 4, 12, 8), start='<c:grouping val="standard"/>'))
    assert 30 <= words(ops)["y = -4x + 14"][2] <= 270


def test_a_trendline_of_bars_ends_where_it_leaves_the_axis():
    ops = bars(series([2, 6, 10], more=LINE), high=8)
    (red,) = lines(ops, "C00000")  # 40 points a unit from 40; the categories 80 high, the first at the bottom
    assert red == near(120, 230, 360, 110)


def test_a_trendline_on_the_second_axis_ends_where_it_leaves_that_one():
    far = ('<c:lineChart><c:grouping val="standard"/>' + series([2, 5, 8], 1, more=LINE) + '<c:axId val="3"/><c:axId val="4"/></c:lineChart>')
    root = paper("bar", series([50, 50, 50], 0), CAT.format("") + axis(2, 1, 0, 100, 50) + axis(4, 3, 0, 6, 6, cross='<c:crosses val="max"/>'),
                 start='<c:barDir val="col"/><c:grouping val="clustered"/>')
    root.find(f"{C}chart/{C}plotArea").insert(2, ET.fromstring(far.replace("<c:lineChart>", f"<c:lineChart {C_NS}>")))
    (red,) = lines(drawn(root), "C00000")  # 40 a unit; 6 is reached a third of the way from the second category to the third
    assert red == near(40 + 320 / 6, 190, 40 + 320 / 3 * (1.5 + 1 / 3), 30)


def test_a_trendline_below_zero_on_a_logarithmic_axis_stays_in_the_plot_area():
    more = LINE.replace("<c:dispRSqr", '<c:forward val="3"/><c:dispRSqr')
    ops = drawn(paper("line", series([100, 40, 1], more=more), CAT.format("") + axis(2, 1, 1, 1000, None, scaling='<c:logBase val="10"/>'),
                      start='<c:grouping val="standard"/>'))
    red = lines(ops, "C00000")
    assert red and all(30 - 1e-6 <= y <= 270 + 1e-6 for line in red for y in (line[1], line[3]))


# --- broken lines -----------------------------------------------------------------------------------------------------

def test_a_broken_line_keeps_its_pattern_round_a_corner():
    ops = xychart.stroke([(0, 0), (10, 0), (10, 10)], (-1, -1, 99, 99), 2.0, "000000", (3.0, 1.0))  # six on, two off
    assert [op[1:5] for op in ops] == [near(0, 0, 6, 0), near(8, 0, 10, 0), near(10, 0, 10, 4), near(10, 6, 10, 10)]


def test_what_a_line_has_inside_a_box():
    assert xychart.clipped((-10, 5), (30, 5), (0, 0, 20, 10)) == near(0, 5, 20, 5)
    assert xychart.clipped((-10, 15), (30, 15), (0, 0, 20, 10)) is None
    assert xychart.clipped((-10, 0), (0, 30), (0, 0, 20, 10)) is None
    assert xychart.clipped((5, 5), (5, 50), (0, 0, 20, 10)) == near(5, 5, 5, 10)


def test_a_dashed_line_chart():
    one = series([5, 5], more=f"<c:spPr>{pen('112233', dash='dash')}</c:spPr>")
    ops = drawn(paper("line", one, '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx>' + axis(2, 1)))
    assert sum(b - a for a, _y, b, _z in lines(ops, "112233")) == pytest.approx(160 * 4 / 7, rel=0.05)


# --- written files ----------------------------------------------------------------------------------------------------

def chartml(ch) -> charts.Chart:
    return charts.read(ET.fromstring(ET.tostring(pptxwrite.chart_space(ch, ["111111", "222222"]))))


class Deck:
    def __init__(self) -> None:
        self.unsupported: Counter = Counter()


def opendocument(ch) -> charts.Chart:
    looks = odpwrite.chart_styles(ch)
    return odp.read_chart(ET.fromstring(ET.tostring(odpwrite.chart_document(ch, 400, 300, ["111111", "222222"]))), Deck(),
                          ET.fromstring(ET.tostring(looks)) if looks is not None else None)[0]


@pytest.fixture(params=[chartml, opendocument], ids=["chartml", "opendocument"])
def again(request):
    return request.param


FULL = (ser([1, 2.5, 4, 8], [3, 1, 4, 1.5], 0, "One", f"<c:spPr>{pen('AA1100', 25400, 'lgDashDotDot')}</c:spPr>",
            '<c:marker><c:symbol val="x"/><c:size val="9"/></c:marker>'
            + TREND.replace('"linear"', '"poly"').format('<c:order val="3"/><c:forward val="2"/><c:backward val="0.5"/>').replace("<c:spPr>", "<c:name>Mine</c:name><c:spPr>", 1)
            + TREND.replace('"linear"', '"movingAvg"').format('<c:period val="3"/>') + TREND.format('<c:intercept val="1.25"/>')
            + ERRORS.format('<c:errDir val="x"/>', "minus", 0)
            + '<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="cust"/><c:noEndCap val="0"/>'
            + nums("plus", [1, 2, 3, 4]) + nums("minus", [4, 3, 2, 1]) + f"<c:spPr>{pen('00EE00')}</c:spPr></c:errBars>", '<c:smooth val="1"/>')
        + ser([9, 7, 5], [2, 4, 6], 1, "Two", "", '<c:marker><c:symbol val="none"/></c:marker>', '<c:smooth val="0"/>'))


def test_a_written_scatter_chart_keeps_everything(again):
    axes = (axis(1, 2, -2, 12, 2, titled("Metres") + '<c:numFmt formatCode="0.0" sourceLinked="0"/><c:tickLblPos val="low"/>', '<c:crossesAt val="1.5"/>')
            + axis(2, 1, 0, 8, 2, "<c:majorGridlines><c:spPr>" + pen("ABCDEF") + "</c:spPr></c:majorGridlines>" + titled("Force", -5400000), '<c:crosses val="max"/>',
                   '<c:orientation val="maxMin"/>'))
    ch = charts.read(paper("scatter", FULL, axes))
    assert ch.series[0].trends[2].intercept == 1.25 and ch.across.cross == 1.5 and ch.upward.reverse and len(ch.series[0].trends) == 3 and len(ch.series[0].errors) == 2
    out = again(ch)
    assert out.kind == "scatter"
    for a, b in zip(ch.series, out.series, strict=True):
        n = len(a.vals)
        assert (a.name, a.vals, a.xs, a.smooth, a.marker) == (b.name, b.vals[:n], b.xs[:n], b.smooth, b.marker) and set(b.xs[n:]) <= {None}
        assert (a.line, a.dash) == (b.line, b.dash) and a.width == pytest.approx(b.width, abs=0.01)
        assert [replace(t, width=1) for t in a.trends] == [replace(t, width=1) for t in b.trends]
        assert [replace(e, width=1) for e in a.errors] == [replace(e, width=1) for e in b.errors]
    for a, b in ((ch.across, out.across), (ch.upward, out.upward)):
        for key in ("low", "high", "unit", "log", "fmt", "shown", "line", "ticks", "grid", "reverse", "cross", "labels"):
            assert getattr(a, key) == getattr(b, key), key
        assert (a.title.text, a.title.turn) == (b.title.text, b.title.turn)


def test_a_written_bubble_chart_keeps_its_sizes(again):
    ch = charts.read(paper("bubble", ser([1, 2, 3], [40, 50, 60], after=nums("bubbleSize", [7, 8, 9]))))
    out = again(ch)
    assert (out.kind, out.series[0].xs, out.series[0].vals, out.series[0].sizes) == ("bubble", [1, 2, 3], [40, 50, 60], [7, 8, 9])


@pytest.mark.parametrize("style", ["filled", "marker", "standard"])
@pytest.mark.parametrize("turned", ["minMax", "maxMin"])
def test_a_written_radar_chart_keeps_its_way_round_and_its_kind(again, style, turned):
    cat = f'<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="{turned}"/></c:scaling><c:delete val="0"/><c:crossAx val="2"/></c:catAx>'
    ch = charts.read(paper("radar", series([1, 2, 3]), cat + axis(2, 1), start=f'<c:radarStyle val="{style}"/>'))
    out = again(ch)
    assert (out.kind, out.filled, out.cat_reverse, out.series[0].vals) == ("radar", style == "filled", turned == "maxMin", [1, 2, 3])
    assert (out.series[0].marker == "none") == (style == "standard") or style == "filled"


def test_a_written_second_axis_of_a_scatter_chart(again):
    ch = charts.read(paper("scatter", ser([0, 10], [0, 10]) + ser([0, 10], [0, 50], 1, "Far")))
    ch.series[1].second, ch.second = True, charts.SecondAxis(low=0, high=100, unit=50, line="123456")
    out = again(ch)
    assert [s.second for s in out.series] == [False, True] and (out.second.low, out.second.high, out.second.unit) == (0, 100, 50)


ORDER = {  # ECMA-376 Part 1, 21.2.2: the children in the order the schema asks for
    "ser": "idx order tx spPr invertIfNegative marker dPt dLbls trendline errBars cat val xVal yVal bubbleSize bubble3D smooth",
    "trendline": "name spPr trendlineType order period forward backward intercept dispRSqr dispEq trendlineLbl",
    "errBars": "errDir errBarType errValType noEndCap plus minus val spPr",
    "valAx": "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt crossBetween majorUnit",
    "scatterChart": "scatterStyle varyColors ser dLbls axId", "radarChart": "radarStyle varyColors ser dLbls axId",
    "bubbleChart": "varyColors ser dLbls bubble3D bubbleScale showNegBubbles sizeRepresents axId",
    "dLbls": "dLbl numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator"}


@pytest.mark.parametrize("kind, inside", [("scatter", FULL), ("bubble", ser([1], [2], after=nums("bubbleSize", [3]), more='<c:dLbls><c:showVal val="1"/><c:showSerName val="1"/></c:dLbls>')),
                                          ("radar", series([1, 2, 3]))])
def test_written_parts_stand_in_the_order_the_standard_asks_for(kind, inside):
    axes = "" if kind != "radar" else '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx>' + axis(2, 1)
    root = pptxwrite.chart_space(charts.read(paper(kind, inside, axes)), ["111111"])
    seen = 0
    for el in root.iter():
        order = ORDER.get(el.tag.removeprefix(C))
        if order is not None:
            places = [order.split().index(child.tag.removeprefix(C)) for child in el]
            assert places == sorted(places), el.tag
            seen += 1
    assert seen > 2


def test_an_opendocument_bubble_says_its_height_first_and_a_wheel_its_way_round():
    """As LibreOffice writes and reads them: the first domain upright, the second level; a radar chart counterclockwise unless reversed."""
    T, X = odp.TABLE, odp.CHART
    root = odpwrite.chart_document(charts.read(paper("bubble", ser([1], [40], after=nums("bubbleSize", [7])))), 400, 300, [])
    row = next(root.iter(T + "table-rows"))[0]
    first, second = (odp._column(d.get(T + "cell-range-address")) for d in root.iter(X + "domain"))
    assert (row[first].get(odp.OFFICE + "value"), row[second].get(odp.OFFICE + "value")) == ("40.0", "1.0")
    cat = '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:crossAx val="2"/></c:catAx>'
    root = odpwrite.chart_document(charts.read(paper("radar", series([1, 2, 3]), cat + axis(2, 1))), 400, 300, [])
    said = ET.tostring(root, encoding="unicode")
    assert 'reverse-direction="true"' in said and "major-origin" not in said


def test_a_slide_with_a_scatter_chart_keeps_its_dots(tmp_path):
    root = ET.tostring(paper("scatter", ser([0, 5, 10], [10, 2.5, 0], more=TREND.format(""))), encoding="unicode")
    frame = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="c"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
             '<p:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="2540000"/></p:xfrm><a:graphic><a:graphicData '
             f'uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart {C_NS} r:id="rId7"/></a:graphicData></a:graphic></p:graphicFrame>')
    source = deck(tmp_path / "d.pptx", [frame], parts={"ppt/charts/chart1.xml": root},
                  slide_rels=[f'<Relationship Id="rId7" Type="{OD}/chart" Target="../charts/chart1.xml"/>'])
    officeport.write_slides(source or tmp_path / "d.pptx", tmp_path / "d.odp")
    with zipfile.ZipFile(tmp_path / "d.odp") as z:
        assert b'name="sysDot"' in z.read("Object 1/styles.xml") and b"Object 1/styles.xml" in z.read("META-INF/manifest.xml")


def test_a_document_with_a_scatter_chart(tmp_path):
    root = ET.tostring(paper("scatter", ser([0, 5, 10], [10, 2.5, 0], name="Fall", more=TREND.format("")), after='<c:legend><c:legendPos val="r"/></c:legend>'), encoding="unicode")
    source = chart_docx(tmp_path, root)
    report = officeport.write_document(source, tmp_path / "o.odt")
    assert not any("chart" in what for what in report.get("unsupported", {}))
    with zipfile.ZipFile(tmp_path / "o.odt") as z:
        assert b'name="sysDot"' in z.read("Object 1/styles.xml")
        assert b"Object 1/styles.xml" in z.read("META-INF/manifest.xml")
    officeport.convert(tmp_path / "o.odt", tmp_path / "o.pdf")
    import pypdfium2
    pdf = pypdfium2.PdfDocument(tmp_path / "o.pdf")
    said = pdf[0].get_textpage().get_text_range()
    pdf.close()
    assert "Linear (Fall)" in said and "y = -x" in said
