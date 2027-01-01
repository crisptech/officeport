"""The fonts of a document: finding them among the installed fonts (through typeport), standing in
for the ones that are missing, and measuring text."""

from __future__ import annotations

import copy
import re

import typeport
from bookport.metafile.shape import displayed
from bookport.metafile.shape import shape as arabic_shape

# Families that documents name and that have an installed font of the same widths or the same
# design on Windows. Used only when the family itself is not installed.
STAND_INS = {
    "helvetica": "Arial",
    "liberation sans": "Arial",
    "arial unicode ms": "Arial",
    "times": "Times New Roman",
    "timesnewroman": "Times New Roman",
    "liberation serif": "Times New Roman",
    "courier": "Courier New",
    "liberation mono": "Courier New",
    "symbol": "Symbol",
    # the fonts of India, Thailand's neighbours and Burma that came with older versions of Windows
    **dict.fromkeys(("mangal", "kokila", "aparajita", "utsaah", "sanskrit text", "vrinda", "shonar bangla", "raavi", "shruti",
                     "kalinga", "latha", "vijaya", "gautami", "vani", "tunga", "kartika", "iskoola pota"),
                    "Nirmala UI"),
    **dict.fromkeys(("khmer ui", "daunpenh", "moolboran", "lao ui", "dokchampa", "leelawadee"), "Leelawadee UI"),
}
# Where to look for a character that the run's own font lacks.
_RTL = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufeff]")
FALLBACKS = ("Segoe UI Symbol", "SimSun", "Microsoft YaHei", "Malgun Gothic", "MS Gothic", "Arial", "Segoe UI",
             "Times New Roman", "Tahoma", "Cambria Math", "Nirmala UI", "Leelawadee UI", "Myanmar Text", "Ebrima",
             "Gadugi", "Javanese Text", "Mongolian Baiti", "Microsoft Himalaya", "Microsoft Tai Le", "Microsoft New Tai Lue",
             "Microsoft Yi Baiti", "Microsoft PhagsPa", "Segoe UI Historic", "Noto Sans", *(f"Noto Sans {name}" for name in (
                 "Devanagari", "Bengali", "Gurmukhi", "Gujarati", "Oriya", "Tamil", "Telugu", "Kannada", "Malayalam",
                 "Sinhala", "Thai", "Lao", "Khmer", "Myanmar", "Ethiopic", "Armenian", "Georgian", "Hebrew", "Arabic")))
LAST_RESORT = ("Times New Roman", "Arial", "Segoe UI", "DejaVu Sans", "Liberation Sans")
# Stand-ins by script, for a family that is not installed: an East Asian font for the East Asian
# characters of a run (KaiTi, SimHei, STXihei are often missing), never Courier New.
EAST_ASIAN_SERIF = ("SimSun", "NSimSun", "Microsoft YaHei", "MS Mincho", "Yu Mincho", "MS Gothic", "Malgun Gothic")
EAST_ASIAN_SANS = ("Microsoft YaHei", "DengXian", "SimHei", "Yu Gothic", "MS Gothic", "Malgun Gothic", "SimSun")
# The classic Chinese fonts of Windows, all drawn on the same grid: what they rise above the baseline and
# reach below it. Whatever stands in for a missing one takes its height, so that lines stay where they were.
_CHINESE = frozenset(("simsun", "nsimsun", "simhei", "kaiti", "fangsong", "kaiti_gb2312", "fangsong_gb2312",
                      "宋体", "新宋体", "黑体", "楷体", "仿宋", "楷体_gb2312", "仿宋_gb2312"))
_CHINESE_LINE = (220 / 256, 36 / 256)
COMPLEX_SCRIPT = ("Arial", "Times New Roman", "Segoe UI", "Tahoma")

# What the characters of the two symbol fonts mean, for the text layer of the PDF: documents
# address them as U+F020 to U+F0FF, which says nothing to a reader of the text. Symbol follows
# its published encoding; the Wingdings entries are the ones Word's own PDFs were seen to use.
_GREEK = dict(zip("ABGDEZHQIKLMNXOPRSTUFCYW", "ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ", strict=True))
_GREEK.update(zip("abgdezhqiklmnxoprstufcyw", "αβγδεζηθικλμνξοπρστυφχψω", strict=True))
SYMBOL_TEXT = {
    "symbol": {
        **{code: chr(code) for code in range(0x20, 0x7F) if not chr(code).isalpha()},
        **{ord(k): v for k, v in _GREEK.items()},
        0x22: "∀", 0x24: "∃", 0x27: "∋", 0x2A: "∗", 0x2D: "−", 0x40: "≅", 0x5C: "∴", 0x5E: "⊥", 0x7E: "∼",
        0xA3: "≤", 0xA5: "∞", 0xAB: "↔", 0xAC: "←", 0xAD: "↑", 0xAE: "→", 0xAF: "↓", 0xB0: "°", 0xB1: "±", 0xB3: "≥",
        0xB4: "×", 0xB5: "∝", 0xB6: "∂", 0xB7: "•", 0xB8: "÷", 0xB9: "≠", 0xBA: "≡", 0xBB: "≈", 0xBC: "…",
        0xD2: "®", 0xD3: "©", 0xD4: "™", 0xD6: "√", 0xD7: "⋅", 0xDE: "⇒", 0xE5: "∑", 0xF2: "∫",
    },
    "wingdings": {0x6C: "●", 0x6E: "◼", 0x6F: "□", 0x75: "◆", 0xA7: "▪", 0xA8: "◻", 0xD8: "➢", 0xFC: "✓"},
}
# What to draw for the symbol fonts that come with Office but not with Windows, when they are not installed: the
# characters documents use of them (bullets, arrows, marks), as any font with symbols has them.
SYMBOL_STAND_INS = {
    "wingdings 2": {0x4F: "✗", 0x50: "✓", 0x51: "☒", 0x52: "☑", 0x95: "•", 0x96: "•", 0x97: "●", 0x98: "●", 0x9E: "•", 0xA1: "■",
                    0xA2: "■", 0xA3: "□"},
    "wingdings 3": {0x70: "▲", 0x71: "▼", 0x72: "△", 0x73: "▽", 0x74: "◀", 0x75: "▶", 0x76: "◁", 0x77: "▷", 0x78: "◣", 0x79: "◢",
                    0x7A: "◤", 0x7B: "◥", 0x7C: "◂", 0x7D: "▸", 0x7E: "▴", 0x7F: "▾"},
}
SYMBOL_STAND_INS = {name: {**table, **{0xF000 + code: ch for code, ch in table.items()}} for name, table in SYMBOL_STAND_INS.items()}


class Shaped(tuple):
    """The glyphs of a text whose letters change shape, order and place with their neighbours (Hindi, Thai, Khmer), as the
    system's shaping engine gives them: a tuple of glyph ids with, for each, its `advances` and `shifts` ((right, up) from
    its place), both in font units, whether it starts a syllable (`starts`), and the text of its syllable (`words`, only
    where one starts); `widths` are the advances the glyphs have by themselves."""
    advances: tuple = ()
    shifts: tuple = ()
    starts: tuple = ()
    words: tuple = ()
    widths: tuple = ()

    @classmethod
    def of(cls, glyphs: tuple, advances: tuple, shifts: tuple, starts: tuple, words: tuple, widths: tuple) -> Shaped:
        made = cls(glyphs)
        made.advances, made.shifts, made.starts, made.words, made.widths = advances, shifts, starts, words, widths
        return made

    def __getitem__(self, at):
        got = super().__getitem__(at)
        return Shaped.of(got, self.advances[at], self.shifts[at], self.starts[at], self.words[at], self.widths[at]) if isinstance(at, slice) else got

    @property
    def text(self) -> str:
        return "".join(self.words)

    def cut(self, k: int) -> int:
        """The last place at or before `k` where a syllable starts, or the first after it when that is the start."""
        n = len(self)
        back = next((i for i in range(min(k, n - 1), 0, -1) if self.starts[i]), 0)
        return n if k >= n else back or next((i for i in range(max(k, 1), n) if self.starts[i]), n)


class Face:
    """One font face, with what the layout asks of it cached."""

    def __init__(self, font: typeport.Font, key: int, missing_bold: bool, missing_italic: bool):
        self.font = font
        self.key = key
        self.upm = font.units_per_em
        self.missing_bold = missing_bold
        self.missing_italic = missing_italic
        m = font.metrics
        # Line metrics as Windows reports them for a TrueType font: the OS/2 "win" ascent and
        # descent, and as external leading the part of hhea's line gap that they do not cover.
        if m.has_os2 and (m.win_ascent or m.win_descent):
            ascent, descent = m.win_ascent, m.win_descent
        else:
            ascent, descent = m.ascender, -m.descender
        gap = max(0, m.line_gap - ((ascent + descent) - (m.ascender - m.descender)))
        self.ascent = ascent / self.upm
        self.descent = descent / self.upm
        self.gap = gap / self.upm
        self.underline = (m.underline_position / self.upm, max(m.underline_thickness / self.upm, 0.02))
        self.strike = ((m.strikeout_position or m.x_height // 2 or self.upm // 4) / self.upm,
                       max((m.strikeout_size or m.underline_thickness) / self.upm, 0.02))
        self.embeddable = m.outlines == 1 and m.fs_type & 0x000F != 2
        self.used: dict[int, str] = {}  # glyph id -> text, for the PDF
        self.halves: dict[tuple[int, int], int] = {}  # (glyph, advance) -> a code of its own for half a ligature (pdf._halved)
        self.symbol: dict | None = None  # for a symbol font: character code (low byte) -> what it means
        self._chars: dict[str, tuple[int, int]] = {}
        self._words: dict[tuple[str, bool, bool], tuple[int, tuple, tuple, tuple]] = {}

    def _shaped(self, text: str) -> tuple[int, tuple, tuple, tuple] | None:
        got = self.font.shape_script(text)
        if got is None:
            return None
        glyphs, advances, xs, ys, clusters, widths = zip(*got, strict=True)
        starts = tuple(i == 0 or c != clusters[i - 1] for i, c in enumerate(clusters))
        ends = dict(zip(places := sorted(set(clusters)), [*places[1:], len(text)], strict=True))
        words = tuple(text[c:ends[c]] if first else "" for c, first in zip(clusters, starts, strict=True))
        # what each glyph alone stands for, for a reader that takes the text letter by letter: a letter's own glyph is that
        # letter, one made of several is their syllable
        own = {self.char(ch)[0]: ch for ch in text}
        once = {c: clusters.count(c) == 1 for c in places}
        chars = tuple(own.get(g) or (text[c:ends[c]] if once[c] else "") for g, c in zip(glyphs, clusters, strict=True))
        return sum(advances), Shaped.of(glyphs, advances, tuple(zip(xs, ys, strict=True)), starts, words, widths), advances, chars

    def set_east_asian(self) -> None:
        """Take the line height Word gives a font with East Asian characters: 1.3 times its ascent and descent, half of
        the rest above and half below, instead of the font's own line gap."""
        more = 0.15 * (self.ascent + self.descent)
        self.ascent += more
        self.descent += more
        self.gap = 0.0

    def has(self, ch: str) -> bool:
        return self.char(ch)[0] != 0

    def char(self, ch: str) -> tuple[int, int]:
        found = self._chars.get(ch)
        if found is None:
            glyphs, advances = self.font.advances(ch)
            found = self._chars[ch] = (glyphs[0], advances[0])
        return found

    def measure(self, text: str, kern: bool = False, ligatures: bool = False) -> tuple[int, tuple, tuple, tuple]:
        """(width in font units, glyph ids, advances, the text of each glyph) of a piece of text."""
        key = (text, kern, ligatures)
        found = self._words.get(key)
        if found is None and not text.isascii() and any(map(typeport.is_complex, text)):
            found = self._shaped(text)
            if found is not None:
                self._words[key] = found
        if found is None:
            if kern or ligatures:
                glyphs, advances, clusters = self.font.shape(text, kern=kern, ligatures=ligatures)
                ends = [*clusters[1:], len(text)]
                chars = tuple(text[a:b] for a, b in zip(clusters, ends, strict=True))
            else:
                glyphs, advances = self.font.advances(text)
                chars = tuple(text)
            found = (sum(advances), tuple(glyphs), tuple(advances), chars)
            if len(self._words) < 400_000:
                self._words[key] = found
        return found


class FontBook:
    def __init__(self, table: dict | None = None, word_lines: bool = False, fallbacks: tuple[str, ...] = ()):
        self.fallbacks = (*fallbacks, *FALLBACKS)  # where to look for what a face lacks, the first choices first
        self.word_lines = word_lines  # whether East Asian fonts get the line height Word gives them
        self.table = table or {}  # the document's font table: name -> {"alt": ..., "family": ...}
        self.faces: dict[tuple[str, bool, bool], Face] = {}
        self.by_file: dict[tuple[str, int], Face] = {}
        self.asked: dict[str, int] = {}
        self.missing: dict[str, str] = {}  # family asked for -> family used instead
        self.notes: dict[str, int] = {}
        self._fallback: dict[tuple[str, bool, bool], Face | None] = {}

    def _open(self, family: str, bold: bool, italic: bool) -> Face | None:
        found = typeport.find_font(family, bold, italic)
        if found is None:
            return None
        face = self.by_file.get((found.path, found.index))
        if face is None:
            try:
                font = typeport.Font(found.path, found.index)
            except typeport.TypeportError:
                return None
            face = Face(font, len(self.by_file) + 1, found.missing_bold, found.missing_italic)
            if self.word_lines and any(face.has(ch) for ch in "永あ가"):
                face.set_east_asian()
            self.by_file[(found.path, found.index)] = face
        if not face.embeddable:
            return None
        return face

    def face(self, family: str, bold: bool, italic: bool, script: str = "") -> Face:
        """The face for a family as a document names it; a stand-in when it is not installed.
        `script` says what the face is for: "eastAsia" or "cs" (complex scripts) pick the
        stand-in among fonts that have such characters."""
        key = (family + "\x00" + script if script else family, bold, italic)
        face = self.faces.get(key)
        if face is not None:
            return face
        self.asked[family] = self.asked.get(family, 0) + 1
        face = self._open(family, bold, italic) if family else None
        if face is None:
            lower = family.lower()
            choices = []
            if lower.endswith(" bold"):
                choices.append((family[:-5], True))
            info = self.table.get(family, {})
            if info.get("alt"):
                choices += [(alt.strip(), bold) for alt in info["alt"].split(",")]
            if lower in STAND_INS:
                choices.append((STAND_INS[lower], bold))
            if script == "eastAsia":
                sans = any(mark in lower for mark in ("hei", "gothic", "sans", "yuan", "dengxian"))
                choices += [(name, bold) for name in (EAST_ASIAN_SANS if sans else EAST_ASIAN_SERIF)]
            elif lower in _CHINESE:  # their Latin letters are half as wide as they are tall, like SimSun's
                choices += [(name, bold) for name in EAST_ASIAN_SERIF[:2]]
            elif script == "cs":
                serif = info.get("family") == "roman"  # as Simplified and Traditional Arabic are
                choices += [(name, bold) for name in ((*COMPLEX_SCRIPT[1::-1], *COMPLEX_SCRIPT[2:]) if serif else COMPLEX_SCRIPT)]
            choices.append(({"roman": "Times New Roman", "swiss": "Arial", "modern": "Courier New"}.get(
                info.get("family", ""), "Times New Roman"), bold))
            choices += [(name, bold) for name in LAST_RESORT]
            for name, want_bold in choices:
                face = self._open(name, want_bold, italic)
                if face is not None:
                    if family:
                        self.missing[family] = name
                    if self.word_lines and lower in _CHINESE:
                        face = copy.copy(face)  # the same font, with the same record of what was used of it
                        face.ascent, face.descent = _CHINESE_LINE
                        face.set_east_asian()
                    break
        if face is None:
            raise typeport.TypeportError("no usable font is installed")
        if family.lower() in SYMBOL_TEXT and family not in self.missing:
            face.symbol = SYMBOL_TEXT[family.lower()]
        if face.missing_bold and bold:
            self.notes["bold face missing (regular used)"] = self.notes.get("bold face missing (regular used)", 0) + 1
        if face.missing_italic and italic:
            self.notes["italic face missing (upright used)"] = self.notes.get("italic face missing (upright used)", 0) + 1
        self.faces[key] = face
        return face

    def runs(self, text: str, main: Face, bold: bool = False, italic: bool = False, rtl: bool = False) -> list:
        """One line of text in the face `main`, each character it lacks in a face that has it: [(face, [(what is drawn, what it
        says)])] from left to right. Arabic letters are joined and right-to-left text put in display order; `rtl` when the
        line as a whole reads that way."""
        if _RTL.search(text):
            joined, _advances, said = arabic_shape(text, [0.0] * len(text))
            drawn, order = displayed(joined, rtl or bool(_RTL.match(text.lstrip())))
            seq = [(drawn[i], drawn[i] if drawn[i] != joined[i] else said[i]) for i in order
                   if joined[i] not in "\u200c\u200d\u200e\u200f"]
        else:
            seq = [(ch, ch) for ch in text]
        parts: list = []  # [face, characters]
        for ch, said in seq:
            if parts and ch in "\u200c\u200d":  # keeps letters apart or joins them: part of the word
                face = parts[-1][0]
            else:
                face = main if ch in " \t" or main.has(ch) else self.fallback(ch, bold, italic) or main
            if not parts or face is not parts[-1][0]:
                parts.append((face, []))
            parts[-1][1].append((ch, said))
        return parts

    def line(self, text: str, main: Face, bold: bool = False, italic: bool = False, rtl: bool = False) -> list:
        """The `runs` of a line as glyphs: [(face, glyph ids, their text, width, advances)] from left to right, widths in the
        face's units, ready to draw."""
        out = []
        for face, items in self.runs(text, main, bold, italic, rtl):
            units, glyphs, advances, chars = face.measure("".join(c for c, _s in items))
            if len(glyphs) == len(items) and not isinstance(glyphs, Shaped):
                chars = tuple(s for _c, s in items)
            for g, ch in zip(glyphs, chars, strict=False):
                face.used.setdefault(g, ch)
            out.append((face, glyphs, chars, units, advances))
        return out

    def fallback(self, ch: str, bold: bool, italic: bool) -> Face | None:
        """A face that has the character, when the run's own face lacks it."""
        key = (ch, bold, italic)
        if key in self._fallback:
            return self._fallback[key]
        found = None
        for name in self.fallbacks:
            face = self.faces.get((name, bold, italic)) or self._open(name, bold, italic)
            if face is not None:
                self.faces.setdefault((name, bold, italic), face)
                if face.has(ch):
                    found = face
                    break
        self._fallback[key] = found
        return found
