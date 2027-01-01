"""Shapes LibreOffice saved to .ppt as type 0xFFF with formulas for an outline. The bytes below are what LibreOffice
25 wrote for a pie (100 x 100 and 300 x 120 pt), a chord with changed adjustments and a frame."""

from __future__ import annotations

import base64
import struct

from pptmake import PptMake, sp

from officeport import ppt
from officeport.pptx import A

PIE_SQUARE_SEGMENTS = base64.b64decode(
    "BQAFAAIAAEABAAEAAWAAgA==")
PIE_SQUARE_FORMULAS = base64.b64decode(
    "QgBCAAgAAIAAAAAARwEAgP9/AABHAQZgAQRHAf9/BqAABAAAAQQAgAAAAABIAQCA/38AAEgBBmAFBEgB/38GoAQEAAAFBACgBwQAAAMEACAIBP"
    "9/AAAAIAkEAAAAAAbgCAQIBAoEAQDIDQEAAgABAAEA7bwALQFgDQQDBAEAASAOBAEA/38JYAwEDwQAAAEAyA0BAAIAAQABAO28AC0BYBIEAwQB"
    "AAEgEwQBAP9/CmARBBQEAAAIYBUEEAQAAApgDAQWBAAACGAVBBAEAAAJYBEEGAQAAAEAyA0BAAIAAGAaBBcEAAAAIBsEAAAAAAEAyA0BAAIAAG"
    "AdBBkEAAAAIB4EAAAAAAEAAQDtvAAtAWAgBAcEAQABICEEAQD/fwlgDAQiBAAAAQABAO28AC0BYCQEBwQBAAEgJQQBAP9/CmARBCYEAAAIYCcE"
    "IwQAAApgDAQoBAAACGAnBCMEAAAJYBEEKgQAAABgGgQpBAAAACAsBAAAAAAAYB0EKwQAAAAgLgQAAAAAAQABAO28AC0BIDAE/38BAAEgMQQBAP"
    "9/CmAMBDIEAAABAAEA7bwALQEgNAT/fwEAASA1BAEA/38JYBEENgQAAACgGgQAADMEAGAaBDMEAAAAIDkEAAAAAACgHQQAADcEAGAdBDcEAAAA"
    "IDwEAAAAAAAAyA0AAAAAAADIDQAAAAABIAMEAQD/fwEgCwQBAP9/")
PIE_WIDE_SEGMENTS = base64.b64decode(
    "BQAFAAIAAEABAAEAAWAAgA==")
PIE_WIDE_FORMULAS = base64.b64decode(
    "QgBCAAgAAIAAAAAARwEAgP9/AABHAQZgAQRHAf9/BqAABAAAAQQAgAAAAABIAQCA/38AAEgBBmAFBEgB/38GoAQEAAAFBACgBwQAAAMEACAIBP"
    "9/AAAAIAkEAAAAAAbgCAQIBAoEAQBXKQEAAgABAAEA7bwALQFgDQQDBAEAASAOBAEA/38JYAwEDwQAAAEAiRABAAIAAQABAO28AC0BYBIEAwQB"
    "AAEgEwQBAP9/CmARBBQEAAAIYBUEEAQAAApgDAQWBAAACGAVBBAEAAAJYBEEGAQAAAEAVykBAAIAAGAaBBcEAAAAIBsEAAAAAAEAiRABAAIAAG"
    "AdBBkEAAAAIB4EAAAAAAEAAQDtvAAtAWAgBAcEAQABICEEAQD/fwlgDAQiBAAAAQABAO28AC0BYCQEBwQBAAEgJQQBAP9/CmARBCYEAAAIYCcE"
    "IwQAAApgDAQoBAAACGAnBCMEAAAJYBEEKgQAAABgGgQpBAAAACAsBAAAAAAAYB0EKwQAAAAgLgQAAAAAAQABAO28AC0BIDAE/38BAAEgMQQBAP"
    "9/CmAMBDIEAAABAAEA7bwALQEgNAT/fwEAASA1BAEA/38JYBEENgQAAACgGgQAADMEAGAaBDMEAAAAIDkEAAAAAACgHQQAADcEAGAdBDcEAAAA"
    "IDwEAAAAAAAAVykAAAAAAACJEAAAAAABIAMEAQD/fwEgCwQBAP9/")
CHORD_CHANGED_SEGMENTS = base64.b64decode(
    "BAAEAAIAAEABAAFgAIA=")
CHORD_CHANGED_FORMULAS = base64.b64decode(
    "RwBHAAgAAIAAAAAARwEAgP9/AABHAQZgAQRHAf9/BqAABAAAAQQAgAAAAABIAQCA/38AAEgBBmAFBEgB/38GoAQEAAAFBACgBwQAAAMEACAIBP"
    "9/AAAAIAkEAAAAAAbgCAQIBAoEAQDIDQEAAgABAAEA7bwALQFgDQQDBAEAASAOBAEA/38JYAwEDwQAAAEAyA0BAAIAAQABAO28AC0BYBIEAwQB"
    "AAEgEwQBAP9/CmARBBQEAAAIYBUEEAQAAApgDAQWBAAACGAVBBAEAAAJYBEEGAQAAAEAAQDtvAAtAWAaBAcEAQABIBsEAQD/fwlgDAQcBAAAAQ"
    "ABAO28AC0BYB4EBwQBAAEgHwQBAP9/CmARBCAEAAAIYCEEHQQAAApgDAQiBAAACGAhBB0EAAAJYBEEJAQAAAEAyA0BAAIAAGAmBBcEAAAAICcE"
    "AAAAAAEAyA0BAAIAAGApBBkEAAAAICoEAAAAAABgJgQjBAAAACAsBAAAAAAAYCkEJQQAAAAgLgQAAAAAAGAoBC0EAAABIDAEAQACAABgKwQvBA"
    "AAASAyBAEAAgABIAsEAQACAABgAwQ0BAAAACA1BAAA/38BAAEA7bwALQEgNwT/fwEAASA4BAEA/38KYAwEOQQAAAEAAQDtvAAtASA7BP9/AQAB"
    "IDwEAQD/fwlgEQQ9BAAAAKAmBAAAOgQAYCYEOgQAAAAgQAQAAAAAAKApBAAAPgQAYCkEPgQAAAAgQwQAAAAAASADBAEA/38BIAsEAQD/fw==")
FRAME_SQUARE_SEGMENTS = base64.b64decode(
    "BwAHAAIAAEADAAFgAEADAAFgAIA=")
FRAME_SQUARE_FORMULAS = base64.b64decode(
    "DQANAAgAAIAAAAAARwEAgP9/AABHAQZgAQRHAf9/BqAABAAAAQQEAMgNyA0AAAFgBAQDBAEAASAFBAEA/38AgMgNAAAGBACAyA0AAAYEAQDIDQ"
    "EAAgABAMgNAQACAAAAyA0AAAAAAADIDQAAAAA=")


def deck(tmp_path, props: dict, by_libreoffice: bool = True, kind: int = 0xFFF) -> tuple:
    """(preset name or None, adjustments, what was reported) of one shape."""
    m = PptMake()
    m.slide([sp(kind, (0, 0, 576, 576), props=props)])
    path = tmp_path / "d.ppt"
    build = m.build

    def built(damage=None) -> tuple:
        stream, current = build(damage)
        if by_libreoffice:
            current = current[:20] + struct.pack("<H", 12) + current[22:28] + b"Current User" + struct.pack("<I", 8)
        return stream, current
    m.build = built
    m.write(path)
    d = ppt.PptDeck(path)
    root = d.xml(d.slides[0])
    geom = next((g for g in root.iter() if g.tag in (A + "prstGeom", A + "custGeom")), None)
    adj = [int(v.get("fmla").split()[1]) for v in geom.iter(A + "gd")] if geom.get("prst") else []
    return geom.get("prst"), adj, dict(d.unsupported)


def saved(segments: bytes, formulas: bytes, *adjust: int) -> dict:
    return {0x0146: segments, 0x0156: formulas, **{0x0147 + k: v for k, v in enumerate(adjust)}}


def test_a_pie_is_known_by_its_formulas_at_any_size(tmp_path):
    for segments, formulas in ((PIE_SQUARE_SEGMENTS, PIE_SQUARE_FORMULAS), (PIE_WIDE_SEGMENTS, PIE_WIDE_FORMULAS)):
        assert deck(tmp_path, saved(segments, formulas, 0, 16200000)) == ("pie", [0, 16200000], {})


def test_the_adjustments_saved_are_taken_as_they_are(tmp_path):
    props = saved(CHORD_CHANGED_SEGMENTS, CHORD_CHANGED_FORMULAS, 2431000, 14581000)
    assert deck(tmp_path, props) == ("chord", [2431000, 14581000], {})
    assert deck(tmp_path, saved(FRAME_SQUARE_SEGMENTS, FRAME_SQUARE_FORMULAS, 12500)) == ("frame", [12500], {})


def test_an_adjustment_that_is_missing_is_left_to_the_preset(tmp_path):
    assert deck(tmp_path, saved(PIE_SQUARE_SEGMENTS, PIE_SQUARE_FORMULAS)) == ("pie", [], {})


def test_a_negative_adjustment_keeps_its_sign(tmp_path):
    assert deck(tmp_path, saved(PIE_SQUARE_SEGMENTS, PIE_SQUARE_FORMULAS, -5400000, 0))[:2] == ("pie", [-5400000, 0])


def test_only_libreoffice_files_are_read_this_way(tmp_path):
    prst, _adj, _said = deck(tmp_path, saved(PIE_SQUARE_SEGMENTS, PIE_SQUARE_FORMULAS, 0, 16200000), by_libreoffice=False)
    assert prst != "pie"


def test_formulas_that_differ_are_not_taken_for_it(tmp_path):
    other = bytearray(PIE_SQUARE_FORMULAS)
    other[6] ^= 1  # the first formula's operation
    assert deck(tmp_path, saved(PIE_SQUARE_SEGMENTS, bytes(other), 0, 16200000))[0] != "pie"
    assert deck(tmp_path, saved(PIE_SQUARE_SEGMENTS[:-2], PIE_SQUARE_FORMULAS, 0, 16200000))[0] != "pie"


def test_another_shape_type_keeps_its_own(tmp_path):
    assert deck(tmp_path, saved(PIE_SQUARE_SEGMENTS, PIE_SQUARE_FORMULAS), kind=1)[0] == "rect"


def test_a_shape_that_says_nothing_of_what_it_was_is_named(tmp_path):
    said = {"shapes whose kind is not saved (drawn as rectangles)": 1}
    for by_libreoffice in (True, False):
        assert deck(tmp_path, {}, by_libreoffice) == ("rect", [], said)
    assert deck(tmp_path, {0x0147: 0, 0x0148: 16200000}) == ("rect", [], said)


def test_one_that_shows_nothing_is_not_named(tmp_path):
    unfilled, unlined = 0x00100000, 0x00080000  # the flag said to be used, and off ([MS-ODRAW] 2.3.7.43, 2.3.8.38)
    assert deck(tmp_path, {0x01BF: unfilled, 0x01FF: unlined}) == ("rect", [], {})
    said = {"shapes whose kind is not saved (drawn as rectangles)": 1}
    assert deck(tmp_path, {0x01BF: unfilled}) == ("rect", [], said) == deck(tmp_path, {0x01FF: unlined})


def test_a_rectangle_is_not_named(tmp_path):
    assert deck(tmp_path, {}, kind=1) == ("rect", [], {}) and deck(tmp_path, {}, kind=0) == ("rect", [], {})


def test_damaged_formulas_never_raise(tmp_path):
    for segments, formulas in ((b"", b""), (b"\x01", b"\x02\x00"), (PIE_SQUARE_SEGMENTS, PIE_SQUARE_FORMULAS[:21])):
        deck(tmp_path, saved(segments, formulas, 0))
