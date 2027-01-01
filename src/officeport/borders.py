"""Lines round paragraphs and table cells: Word's kinds of them (17.18.2 ST_Border), and how each is drawn.

A border is (kind, width in points, space in points, colour); the width is one line's, as Word gives it, so a double line is
three times as wide as it says."""

from __future__ import annotations

# What .rtf calls them
RTF = {"brdrs": "single", "brdrth": "thick", "brdrsh": "single", "brdrdb": "double", "brdrdot": "dotted", "brdrdash": "dashed",
       "brdrhair": "single", "brdrdashsm": "dashSmallGap", "brdrdashd": "dotDash", "brdrdashdd": "dotDotDash", "brdrtriple": "triple",
       "brdrtnthsg": "thinThickSmallGap", "brdrthtnsg": "thickThinSmallGap", "brdrtnthtnsg": "thinThickThinSmallGap",
       "brdrtnthmg": "thinThickMediumGap", "brdrthtnmg": "thickThinMediumGap", "brdrtnthtnmg": "thinThickThinMediumGap",
       "brdrtnthlg": "thinThickLargeGap", "brdrthtnlg": "thickThinLargeGap", "brdrtnthtnlg": "thinThickThinLargeGap",
       "brdrwavy": "wave", "brdrwavydb": "doubleWave", "brdrdashdotstr": "dashDotStroked", "brdremboss": "threeDEmboss",
       "brdrengrave": "threeDEngrave", "brdrinset": "inset", "brdroutset": "outset", "brdrframe": "single"}
# The kinds in a .doc's Brc ([MS-DOC] 2.9.17 BrcType)
DOC = {0: "none", 1: "single", 2: "thick", 3: "double", 5: "single", 6: "dotted", 7: "dashed", 8: "dotDash", 9: "dotDotDash",
       10: "triple", 11: "thinThickSmallGap", 12: "thickThinSmallGap", 13: "thinThickThinSmallGap", 14: "thinThickMediumGap",
       15: "thickThinMediumGap", 16: "thinThickThinMediumGap", 17: "thinThickLargeGap", 18: "thickThinLargeGap",
       19: "thinThickThinLargeGap", 20: "wave", 21: "doubleWave", 22: "dashSmallGap", 23: "dashDotStroked", 24: "threeDEmboss",
       25: "threeDEngrave", 26: "outset", 27: "inset", 255: "none"}
_DASH = {"dotted": (1, 1), "dashed": (4, 4), "dashSmallGap": (6, 2), "dotDash": (8, 3, 1, 3), "dotDotDash": (8, 3, 1, 3, 1, 3),
         "dashDotStroked": (8, 3, 1, 3)}
_THIN = 0.75


def bands(border: tuple) -> tuple:
    """Line, gap, line, ... from the outside in."""
    kind, w = border[0], border[1]
    if kind in ("double", "doubleWave"):
        return (w, w, w)
    if kind == "triple":
        return (w,) * 5
    if kind.startswith("th") and kind.endswith("Gap"):
        thin, gap, thick = {"S": (_THIN, _THIN, w), "M": (w / 2, w / 2, w)}.get(kind[-8:-7] if kind.endswith("SmallGap") else kind[-9:-8],
                                                                                 (_THIN, w, 2 * _THIN))
        if kind.startswith("thinThickThin"):
            return (thin, gap, thick, gap, thin)
        return (thin, gap, thick) if kind.startswith("thinThick") else (thick, gap, thin)
    return (w,)


def width(border: tuple) -> float:
    return sum(bands(border))


def draw(border: tuple, x1: float, y1: float, x2: float, y2: float, inward: float = 1.0) -> list:
    """The operations for a border whose middle runs from (x1, y1) to (x2, y2), level or upright. `inward`: 1 when the
    inside lies below it or to its right, else -1."""
    parts, color = bands(border), border[3]
    if len(parts) == 1 and border[0] not in _DASH:
        return [("L", x1, y1, x2, y2, border[1], color)]
    level, out = abs(y2 - y1) < abs(x2 - x1), []
    at = -sum(parts) / 2
    for k, part in enumerate(parts):
        if k % 2 == 0:
            off = (at + part / 2) * inward
            a, b = ((x1, y1 + off), (x2, y2 + off)) if level else ((x1 + off, y1), (x2 + off, y2))
            if border[0] in _DASH:
                out.append(("PATH", [("m", *a), ("l", *b)], None, color or "000000", part, tuple(v * part for v in _DASH[border[0]]),
                            1.0, 1.0, 0, 0))
            else:
                out.append(("L", *a, *b, part, color))
        at += part
    return out
