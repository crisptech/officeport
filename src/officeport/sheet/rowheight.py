"""The height a row takes for the wrapped text in it, as a spreadsheet application sizes such a row on screen and on
paper: the text broken into lines at spaces and between East Asian characters, in the cell's width less its
padding, each line as tall as its tallest font.

An OpenDocument file carries its row heights; LibreOffice sizes a row marked "optimal" again only when it is drawn
on screen, so a row written at the default height prints at that height. The constants were measured against
LibreOffice's own sizing of SpreadsheetML rows (16d-1: 242 of 270 wrapped rows within 0.6 pt)."""

from __future__ import annotations

import re

from .model import Font

LEADING = 1.0173  # a line is the font's ascent and descent times this (Calibri 11: 11.19 pt)
PADDING = 2.0  # points of cell padding on each side of the text
EXTRA = 1.5  # points a row adds to its lines
_TOKEN = re.compile(r" +|[⺀-鿿가-힯豈-﫿＀-￯]|[^ ⺀-鿿가-힯豈-﫿＀-￯]+")


class Measure:
    """Text widths and line heights from the installed fonts (typeport); None when no font can be opened."""

    def __init__(self):
        from ..fonts import FontBook
        self.book = FontBook()
        self._chars: dict[tuple, tuple[float, float]] = {}
        self._words: dict[tuple, tuple[float, float]] = {}

    def _char(self, key: tuple, face, ch: str) -> tuple[float, float]:
        got = self._chars.get((key, ch))
        if got is None:
            f = face if face.has(ch) else (self.book.fallback(ch, key[1], key[2]) or face)
            m = f.font.metrics
            got = self._chars[(key, ch)] = (f.char(ch)[1] / f.upm, (m.ascender - m.descender) / f.upm)
        return got

    def word(self, font: Font, word: str) -> tuple[float, float]:
        """(width, line height) of a piece of text at 1 pt."""
        key = (font.name, font.bold, font.italic)
        got = self._words.get((key, word))
        if got is None:
            face = self.book.face(font.name, font.bold, font.italic)
            w = h = 0.0
            for ch in word:
                cw, ch_h = self._char(key, face, ch)
                w += cw
                h = max(h, ch_h)
            got = (w, h)
            if len(self._words) < 200_000:
                self._words[(key, word)] = got
        return got

    def height(self, text: str, width: float, font: Font) -> float:
        """Points a row needs for this text wrapped in a column this wide (points)."""
        size = font.size
        avail = max(width - 2 * PADDING, 1.0)
        base = self.word(font, "x")[1]
        total = 0.0
        for para in text.split("\n"):
            line_w = text_w = 0.0
            line_h = base
            for tok in _TOKEN.findall(para):
                w, h = self.word(font, tok)
                w *= size
                if tok[0] == " ":
                    line_w += w
                    continue
                if text_w and line_w + w > avail:
                    total += line_h
                    line_w = text_w = w
                    line_h = max(base, h)
                else:
                    line_w += w
                    text_w = line_w
                    line_h = max(line_h, h)
            total += line_h
        return total * size * LEADING + EXTRA


_measure: Measure | None = None
_failed = False


def measure() -> Measure | None:
    """The shared measurer, or None when the fonts can't be used (the rows then keep the default height)."""
    global _measure, _failed
    if _measure is None and not _failed:
        try:
            _measure = Measure()
            _measure.word(Font(), "x")
        except Exception:  # noqa: BLE001 - no usable font: heights fall back to the default
            _measure, _failed = None, True
    return _measure
