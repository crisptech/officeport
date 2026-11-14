"""The fonts of a document: finding them among the installed fonts (through typeport), standing in
for the ones that are missing, and measuring text."""

from __future__ import annotations

import typeport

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
}
# Where to look for a character that the run's own font lacks.
FALLBACKS = ("Segoe UI Symbol", "SimSun", "Microsoft YaHei", "Malgun Gothic", "MS Gothic", "Arial", "Segoe UI",
             "Times New Roman", "Tahoma", "Cambria Math")
LAST_RESORT = ("Times New Roman", "Arial", "Segoe UI", "DejaVu Sans", "Liberation Sans")
# Stand-ins by script, for a family that is not installed: an East Asian font for the East Asian
# characters of a run (KaiTi, SimHei, STXihei are often missing), never Courier New.
EAST_ASIAN_SERIF = ("SimSun", "NSimSun", "Microsoft YaHei", "MS Mincho", "Yu Mincho", "MS Gothic", "Malgun Gothic")
EAST_ASIAN_SANS = ("Microsoft YaHei", "DengXian", "SimHei", "Yu Gothic", "MS Gothic", "Malgun Gothic", "SimSun")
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
        self.symbol: dict | None = None  # for a symbol font: character code (low byte) -> what it means
        self._chars: dict[str, tuple[int, int]] = {}
        self._words: dict[tuple[str, bool, bool], tuple[int, tuple, tuple, tuple]] = {}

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
    def __init__(self, table: dict | None = None):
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
            elif script == "cs":
                choices += [(name, bold) for name in COMPLEX_SCRIPT]
            choices.append(({"roman": "Times New Roman", "swiss": "Arial", "modern": "Courier New"}.get(
                info.get("family", ""), "Times New Roman"), bold))
            choices += [(name, bold) for name in LAST_RESORT]
            for name, want_bold in choices:
                face = self._open(name, want_bold, italic)
                if face is not None:
                    if family:
                        self.missing[family] = name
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

    def fallback(self, ch: str, bold: bool, italic: bool) -> Face | None:
        """A face that has the character, when the run's own face lacks it."""
        key = (ch, bold, italic)
        if key in self._fallback:
            return self._fallback[key]
        found = None
        for name in FALLBACKS:
            face = self.faces.get((name, bold, italic)) or self._open(name, bold, italic)
            if face is not None:
                self.faces.setdefault((name, bold, italic), face)
                if face.has(ch):
                    found = face
                    break
        self._fallback[key] = found
        return found
