"""Bars of one category: the first series stands next to where the category axis begins, as the categories themselves do."""

import pytest
from test_chart_look import measure, series, space, spots

from officeport import chart

LABELS = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
TURNED = '<c:scaling><c:orientation val="maxMin"/></c:scaling>'


def places(across: bool, turned: bool) -> dict:
    """Where the values of two categories (11 and 12, 21 and 22) stand along the category axis; the second digit is the series."""
    sers = series([11, 21], 0, "A", labels=LABELS) + series([12, 22], 1, "B", labels=LABELS)
    group = (f'<c:barChart><c:barDir val="{"bar" if across else "col"}"/><c:grouping val="clustered"/>{sers}<c:axId val="1"/><c:axId val="2"/></c:barChart>')
    at = spots(chart.draw(chart.read(space(group, cat=TURNED if turned else "")), 400, 300, measure))
    return {k: at[k][1 if across else 0] for k in ("11", "12", "21", "22")}


@pytest.mark.parametrize(("across", "turned", "order"), [
    (False, False, ["11", "12", "21", "22"]),  # columns: from the left
    (False, True, ["22", "21", "12", "11"]),
    (True, False, ["22", "21", "12", "11"]),  # bars: the axis begins at the foot (page heights grow downwards)
    (True, True, ["11", "12", "21", "22"]),
])
def test_series_and_categories_run_the_same_way(across, turned, order):
    at = places(across, turned)
    assert sorted(at, key=at.get) == order and len(set(at.values())) == 4
