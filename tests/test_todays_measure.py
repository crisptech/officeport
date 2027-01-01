"""Presentations LibreOffice saved from a .pptx: .ppt shapes that hold DrawingML's adjustments in 21,600ths, beside those that
hold the old ones. The numbers are what LibreOffice 25 writes for a shape of each kind."""

from __future__ import annotations

import re
import struct

import pytest
from pptmake import PptMake, fopt, sp

from officeport import guides, ppt
from officeport.pptx import A


def deck(tmp_path, *shapes: tuple, by_libreoffice: bool = True) -> list:
    """The preset and the adjustments of each shape (its type, its old adjustments, its box) of a deck."""
    m = PptMake()
    m.slide([sp(kind, box, props={0x0147 + k: v for k, v in enumerate(a)}) for kind, a, box in shapes])
    path = tmp_path / "d.ppt"
    build = m.build

    def built(damage=None) -> tuple:
        stream, current = build(damage)
        if by_libreoffice:  # its user has this name, 12 letters long
            current = current[:20] + struct.pack("<H", 12) + current[22:28] + b"Current User" + struct.pack("<I", 8)
        return stream, current
    m.build = built
    m.write(path)
    d = ppt.PptDeck(path)
    assert (d.todays is not None) == by_libreoffice
    return [(g.get("prst"), [int(re.fullmatch(r"val (-?\d+)", v.get("fmla")).group(1)) for v in g.iter(A + "gd")]) for g in d.xml(d.slides[0]).iter(A + "prstGeom")]


WIDE = (0, 0, 1152, 576)
SURE = (13, (10800, 10800), WIDE)  # an arrow that has a shaft only in today's measure
TALL = (0, 0, 576, 1152)
OLD = (13, (16200, 5400), WIDE)  # as LibreOffice's own right arrow


@pytest.mark.parametrize(("shape", "name", "values"), [
    (SURE, "rightArrow", [50000, 50000]), ((66, (10800, 10800), WIDE), "leftArrow", [50000, 50000]),
    ((67, (11880, 10800), WIDE), "downArrow", [55000, 50000]), ((68, (10800, 12960), WIDE), "upArrow", [50000, 60000]),
    ((69, (10800, 10800), WIDE), "leftRightArrow", [50000, 50000]), ((70, (10800, 5400), WIDE), "upDownArrow", [50000, 25000]),
    ((94, (10800, 10800), WIDE), "notchedRightArrow", [50000, 50000]), ((61, (-4499, 13500), WIDE), "wedgeRectCallout", [-20829, 62500]),
    ((63, (-4500, 13500), WIDE), "wedgeEllipseCallout", [-20833, 62500]), ((87, (1799, 10800), TALL), "leftBrace", [8329, 50000]),
    ((85, (1799,), TALL), "leftBracket", [8329]), ((17, (8434, 16050, 3600), WIDE), "wedgeRoundRectCallout", [39046, 74306, 16667])])
def test_a_shape_that_can_only_hold_todays_adjustments(tmp_path, shape, name, values):
    assert deck(tmp_path, shape) == [(name, values)]
    assert deck(tmp_path, OLD, OLD, shape)[2] == (name, values)  # whatever the others are


@pytest.mark.parametrize("shape", [OLD, (66, (5400, 5400), WIDE), (69, (4320, 5400), WIDE), (70, (5400, 4320), WIDE), (61, (1350, 25920), WIDE),
                                   (62, (1350, 25920), WIDE), (87, (1800, 10800), TALL), (85, (1800,), TALL), (55, (16200,), WIDE), (15, (16200,), WIDE)])
def test_a_shape_that_can_only_hold_the_old_ones(tmp_path, shape):
    old = deck(tmp_path, shape, by_libreoffice=False)
    assert deck(tmp_path, shape) == old == deck(tmp_path, SURE, SURE, shape)[2:]
    assert old != [(old[0][0], [round(v / 0.216) for v in shape[1]])]


def test_a_shape_that_could_be_either_goes_with_the_others(tmp_path):
    either = (13, (12960, 7200), WIDE)
    old, new = ("rightArrow", [33333, 80000]), ("rightArrow", [60000, 33333])
    assert deck(tmp_path, either) == [new]  # most files LibreOffice saves as .ppt were .pptx
    assert deck(tmp_path, OLD, either)[1] == old and deck(tmp_path, SURE, either)[1] == new
    assert deck(tmp_path, OLD, OLD, SURE, either)[3] == old and deck(tmp_path, OLD, SURE, SURE, either)[3] == new
    assert deck(tmp_path, SURE, either, by_libreoffice=False)[1] == old


def test_powerpoints_own_files_hold_the_old_ones(tmp_path):
    assert deck(tmp_path, SURE, by_libreoffice=False) == [("rightArrow", [0, 100000])]


def test_the_shapes_with_angles_keep_the_lower_half_of_each(tmp_path):
    def cut(v: int) -> int:  # as LibreOffice does: times 65,536 in 32 bits, then in 21,600ths
        v = v * 65536 % (1 << 32)
        return int((v - (1 << 32) if v >= 1 << 31 else v) * 0.216)
    ring = (cut(12500), cut(1142319), 4418859, 321940, 2700)
    assert ring[:2] == (176947200, 399291973)  # what a file holds
    assert deck(tmp_path, (99, ring, WIDE)) == [("circularArrow", [12500, 1142319, 20457681, 1490463, 12500])]
    (_name, values), = deck(tmp_path, (99, (cut(5310), cut(1130000), 2911859, 2271346, 1243), WIDE))
    assert values == [5310, 1130000, 13480829, 10515491, 5755]
    (_name, values), = deck(tmp_path, (99, (cut(4640), cut(1142319), 1769472, 321940, 2700), WIDE))
    assert values[0] == 4640 and values[2] == 8192000  # neither the lower half of an angle, though they look like one
    assert deck(tmp_path, (19, (cut(16200000), cut(5400000)), WIDE), (19, (cut(60000), cut(21540000)), WIDE)) == [
        ("arc", [16200000, 5400000]), ("arc", [60000, 21540000])]
    assert deck(tmp_path, (95, (cut(10800000), 0, 5400), WIDE)) == [("blockArc", [10800000, 0, 25000])]


def test_a_ring_of_libreoffices_own_keeps_the_old_reading(tmp_path):
    own = (95, (180 << 16, 5400), WIDE)
    assert deck(tmp_path, own) == deck(tmp_path, own, by_libreoffice=False)
    assert guides.in_todays_measure(95, [180 << 16, 5400]) is False


def test_adjustments_out_of_all_measure_and_none_are_no_error(tmp_path):
    for a in ((), (0x7FFFFFFF, -0x80000000), (0, 0), (None, 10800)):
        given = tuple(v for v in a if v is not None)
        for kind in (13, 17, 19, 87, 95, 99, 255):
            assert len(deck(tmp_path, (kind, given, WIDE))) == 1
    assert fopt({}) and guides.todays("rect", [1, 2]) is None and guides.todays("nothing", [1]) is None
