"""Lists that count again in a written document.

A reader gives each numbered paragraph the label it shows, and beside it (`Counted`) how that label came about: the
list, the level formats and the counters at that point. `plan` replays the counting as Word, LibreOffice and this
package's readers do it, and says which list of the written file each paragraph belongs to, so that a paragraph added
there later renumbers what follows. Wherever a list would show anything but the source's label a new list starts at the
right number, and a label no list can give (a format that isn't written, a counter out of order) stays fixed text."""

from __future__ import annotations

import functools
import re
from dataclasses import dataclass, field

from . import counting
from .model import Paragraph, Table

# what every written format can say; a .docx and an .rtf also take those of `counting`
FORMATS = ("decimal", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman", "decimalZero", "none")
_MARK = re.compile(r"%([1-9])")


IN_WORDS = ("ordinal", "cardinalText", "ordinalText", "dollarText")  # as English writes them: 1st, One, First
_ONES = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"]
_TENS = ["twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"]
_ORDINAL = {"one": "first", "two": "second", "three": "third", "five": "fifth", "eight": "eighth", "nine": "ninth",
            "twelve": "twelfth"}


def _words(n: int) -> str:
    if n < 20:
        return _ONES[n]
    if n < 100:
        return _TENS[n // 10 - 2] + ("-" + _ONES[n % 10] if n % 10 else "")
    unit, name = (1000, "thousand") if n >= 1000 else (100, "hundred")
    return f"{_words(n // unit)} {name}" + (f" {_words(n % unit)}" if n % unit else "")


def in_words(n: int, fmt: str) -> str:
    """A counter in one of the formats `IN_WORDS`."""
    if not 0 <= n < 1000000:
        return str(n)
    if fmt == "ordinal":
        return f"{n}{'th' if n // 10 % 10 == 1 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"
    words = _words(n)
    if fmt == "dollarText":  # an amount with no cents, in small letters as ECMA-376 shows it
        return words + " and 00/100"
    if fmt == "ordinalText":
        head, last = re.fullmatch(r"(.*?)([a-z]+)", words).groups()
        words = head + _ORDINAL.get(last, last[:-1] + "ieth" if last.endswith("y") else last + "th")
    return words[0].upper() + words[1:]


# DrawingML's automatic numbers (20.1.10.61 ST_TextAutonumberScheme): the start of a scheme's name -> its number format
_SLIDE_FORMATS = {
    "alphaLc": "lowerLetter", "alphaUc": "upperLetter", "romanLc": "lowerRoman", "romanUc": "upperRoman",
    "arabicDb": "decimalFullWidth", "arabic1": "arabicAlpha", "arabic2": "arabicAbjad", "arabic": "decimal",
    "circleNumDb": "decimalEnclosedCircle", "circleNumWdWhite": "decimalEnclosedCircle", "circleNumWdBlack": "black circle",
    "ea1ChsP": "chineseCountingThousand", "ea1ChtP": "taiwaneseCountingThousand", "ea1Jpn": "japaneseCounting",
    "hebrew2": "hebrew2", "thaiAlpha": "thaiLetters", "thaiNum": "thaiNumbers", "hindiNum": "hindiNumbers",
    "hindiAlpha1": "hindiVowels", "hindiAlpha": "hindiConsonants",  # Word calls the consonants vowels and the other way round
}


def slide_number(scheme: str) -> tuple[str, str, str]:
    """(number format, text before, text after) of an automatic number scheme of slides."""
    fmt = next((f for name, f in _SLIDE_FORMATS.items() if scheme.startswith(name)), "decimal")
    if scheme.endswith("ParenBoth"):
        return fmt, "(", ")"
    after = {"ParenR": ")", "DbPeriod": "\uff0e", "Period": ".", "Minus": "-"}
    return fmt, "", next((a for end, a in after.items() if scheme.endswith(end)), "")


def slide_label(scheme: str, n: int) -> str:
    """An automatic number of slides as text."""
    fmt, before, after = slide_number(scheme)
    if fmt in ("black circle", "decimalEnclosedCircle"):  # there are ten circles, then plain digits
        text = chr((0x2775 if fmt == "black circle" else 0x245F) + n) if 0 < n < 11 else str(n)
    elif fmt in ("lowerLetter", "upperLetter"):  # z is followed by aa, ab, not by Word's aa, bb
        text = ""
        while n > 0:
            n, k = divmod(n - 1, 26)
            text = chr(97 + k) + text
        text = text if fmt == "lowerLetter" else text.upper()
    else:
        text = format_number(n, fmt)
    return before + text + after


def format_number(n: int, fmt: str) -> str:
    """A counter as text in a numbering format (17.18.59); plain digits for one that isn't known."""
    if fmt in ("lowerLetter", "upperLetter"):
        if n < 1:
            return ""
        s = chr(ord("a") + (n - 1) % 26) * ((n - 1) // 26 + 1)
        return s if fmt == "lowerLetter" else s.upper()
    if fmt in ("lowerRoman", "upperRoman"):
        if not 0 < n < 4000:
            return str(n)
        out = ""
        for value, digits in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"),
                              (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            while n >= value:
                out += digits
                n -= value
        return out if fmt == "lowerRoman" else out.upper()
    if fmt == "decimalZero":
        return f"{n:02d}"
    if fmt == "none":
        return ""
    if fmt == "decimal":
        return str(n)
    said = in_words(n, fmt) if fmt in IN_WORDS else counting.number(n, fmt)
    return str(n) if said is None else said


_SWITCHES = {"roman": "lowerRoman", "alphabetic": "lowerLetter", "arabic": "decimal", "arabicdash": "numberInDash",
             "ordinal": "ordinal", "cardtext": "cardinalText", "ordtext": "ordinalText", "hex": "hex",
             "circlenum": "decimalEnclosedCircle", "dbchar": "decimalFullWidth"}


def field_format(instr: str) -> str | None:
    """The number format a field asks for itself (PAGE \\* roman), else None: a page number then has its section's."""
    for word in re.findall(r"\\\*\s*([A-Za-z]+)", instr):
        fmt = _SWITCHES.get(word.lower())
        if fmt in ("lowerRoman", "lowerLetter") and word[0].isupper():
            fmt = "upper" + fmt[5:]
        if fmt:
            return fmt
    return None


def field_switch(fmt: str) -> str:
    """The words that ask a field for a number format (the other way round from `field_format`)."""
    upper = fmt.startswith("upper")
    for word, known in _SWITCHES.items():
        if fmt == known or upper and "lower" + fmt[5:] == known:
            return f" \\* {word.upper() if upper else word}"
    return ""


class NoteNumbers:
    """Numbers footnotes and endnotes as a document refers to them."""

    def __init__(self):
        self.last: dict = {}  # which notes -> (the section they were last counted in, the number)

    def next(self, kind: str, section: int, rule: tuple) -> str:
        """The next note's label. rule: (format, first number, where the count begins again); numbers that begin again on
        each page are the layout's to give, here they count through the section."""
        fmt, first, restart = rule
        last = self.last.get(kind)
        number = first if last is None or restart != "continuous" and last[0] != section else last[1] + 1
        self.last[kind] = (section, number)
        return format_number(number, fmt)


@dataclass(slots=True, frozen=True)
class Level:
    fmt: str
    text: str  # Word's lvlText: %1 to %9 stand for the counters
    start: int = 1
    legal: bool = False  # the counters of the levels above are shown as decimals


@dataclass(slots=True, frozen=True)
class Counted:
    key: object  # the list it counts in
    level: int  # from 0
    levels: dict  # level -> Level
    values: tuple  # the nine counters with this paragraph counted (None: not used yet)


@dataclass(slots=True)
class List:
    number: int  # from 1
    levels: dict  # level -> Level, with the starts this list needs
    looks: dict = field(default_factory=dict)  # level -> (what follows the label, its alignment, its properties)
    counters: list = field(default_factory=lambda: [None] * 9)


def shown(levels: dict, level: int, counters) -> str:
    """The label a level shows."""
    own = levels[level]

    def one(m):
        k = int(m[1]) - 1
        other = levels.get(k, own)
        value = counters[k] if counters[k] is not None else other.start
        return format_number(value, "decimal" if own.legal and k != level else other.fmt)
    return _MARK.sub(one, own.text)


@functools.lru_cache(maxsize=1024)
def _number_of(said: str, fmt: str) -> int | None:
    return next((v for v in range(1, 1000) if format_number(v, fmt) == said), None)


def counted_as(levels: dict, level: int, text: str) -> dict:
    """The counters a label shows, as level -> number ({} when it isn't this level's label)."""
    own = levels[level]
    marks = [int(m) - 1 for m in _MARK.findall(own.text)]
    fmts = ["decimal" if own.legal and k != level else levels.get(k, own).fmt for k in marks]
    if not all(fmt in FORMATS or fmt in counting.FORMATS for fmt in fmts):
        return {}
    pattern = "".join((f"([{'0-9' if fmts[k // 2].startswith('decimal') else 'A-Za-z'}]+)" if fmts[k // 2] in FORMATS else "(.+?)")
                      if k % 2 else re.escape(p) for k, p in enumerate(_MARK.split(own.text)))
    m = re.fullmatch(pattern, text)
    if m is None:
        return {}
    out: dict = {}
    for k, fmt, said in zip(marks, fmts, m.groups(), strict=True):
        if fmt in ("decimal", "decimalZero"):
            value = int(said) if len(said) < 9 else None
        else:
            value = _number_of(said, fmt)
        if value is None or out.setdefault(k, value) != value:
            return {}
    return out if shown(levels, level, [out.get(k) for k in range(9)]) == text else {}


def count(counters: list, level: int, start: int) -> None:
    """Count a paragraph at a level: the deeper ones begin again."""
    for deeper in range(level + 1, 9):
        counters[deeper] = None
    counters[level] = start if counters[level] is None else counters[level] + 1


def _above(own: Level, level: int) -> list:
    return [k for k in (int(m) - 1 for m in _MARK.findall(own.text)) if k < level]


def look(para: Paragraph) -> tuple:
    data = para.label.data
    suffix, jc = data if isinstance(data, tuple) and len(data) == 2 else ("tab", "left")
    return suffix, jc, para.label.rp


_NOT_LATIN = {"font_eastAsia", "font_cs", "szCs", "bCs", "iCs", "rtl", "hint", "liga", "rStyle", "lang"}


def _drawn(mine: tuple, text: str) -> tuple:
    """A label's look without what cannot be seen in it: "2.1" has no letter of an Arabic or a Chinese font."""
    suffix, jc, rp = mine
    if text.isascii():
        rp = {k: v for k, v in rp.items() if k not in _NOT_LATIN and not (k == "color" and v in (None, "auto"))}
    return suffix, jc, rp


def _paragraphs(blocks: list):
    """The paragraphs the text's lists count, in order. A text box counts for itself, and a cell that a merge covers
    isn't shown: their labels stay fixed."""
    for b in blocks:
        if isinstance(b, Paragraph):
            yield b
        elif isinstance(b, Table):
            for row in b.rows:
                for cell in row.cells:
                    if cell.vmerge != "continue":
                        yield from _paragraphs(cell.blocks)


def plan(blocks: list, can=None, one_look: bool = True, formats=FORMATS) -> dict:
    """id(paragraph) -> (List, level) for the paragraphs whose label a list gives. can(levels, level): whether the
    format can say this level; one_look: whether a level has one look throughout a list; formats: those it has names for."""
    now: dict = {}  # the source's list -> the list it is written as at this point
    out: dict = {}
    made = 0
    for para in _paragraphs(blocks):
        c = para.counted
        if c is None or para.label is None or not para.label.text:
            continue
        own = c.levels.get(c.level)
        if own is None or own.fmt not in formats or not _MARK.search(own.text) or any(
                c.levels[k].fmt not in formats for k in _above(own, c.level) if k in c.levels):
            continue
        if "%" in _MARK.sub("", own.text) or (can is not None and not can(c.levels, c.level)):
            continue
        mine = look(para)
        found = now.get(c.key)
        if found is not None and not _fits(found, c, para.label.text, mine, one_look):
            found = None
        if found is None:
            levels = dict(c.levels)
            for k in (*_above(own, c.level), c.level):
                if k in levels and c.values[k] is not None:
                    was = levels[k]
                    levels[k] = Level(was.fmt, was.text, c.values[k], was.legal)
            if min(v.start for v in levels.values()) < 0 or shown(levels, c.level, [None] * 9) != para.label.text:
                now.pop(c.key, None)
                continue
            made += 1
            found = now[c.key] = List(made, levels)
        _count(found, c.level)
        found.looks.setdefault(c.level, mine)
        out[id(para)] = (found, c.level)
    return out


def _next(found: List, level: int) -> list:
    counters = found.counters[:level + 1] + [None] * (8 - level)
    counters[level] = found.levels[level].start if counters[level] is None else counters[level] + 1
    return counters


def _count(found: List, level: int) -> None:
    found.counters = _next(found, level)


def _fits(found: List, c: Counted, text: str, mine: tuple, one_look: bool) -> bool:
    level = c.level
    if any(k not in found.levels or (v.fmt, v.text, v.legal) != (found.levels[k].fmt, found.levels[k].text,
                                                                found.levels[k].legal) for k, v in c.levels.items()):
        return False
    if one_look and level in found.looks and _drawn(found.looks[level], text) != _drawn(mine, text):
        return False
    # programs differ in what a level above that no paragraph has used yet stands at once a deeper one has shown it
    if found.counters[level] is None and any(v is not None for v in found.counters[level + 1:]):
        return False
    return shown(found.levels, level, _next(found, level)) == text
