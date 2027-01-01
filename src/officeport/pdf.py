"""Writing laid-out pages as a PDF with real text, through bookport's PDF writer.

Fonts are embedded as subsets (bookport's TrueType subsetter) as CID fonts with a ToUnicode map,
so the text can be searched and copied. Glyph ids are used as the codes; a CIDToGIDMap stream maps
them to the subset's own numbering.
"""

from __future__ import annotations

import hashlib
import itertools
import math
import re
import struct
import zlib
from pathlib import Path
from urllib.parse import quote

from bookport import limits, metafile
from bookport.errors import BookportError
from bookport.metafile.shape import LAM_ALEF
from bookport.pdf import images as pdf_images
from bookport.pdf import ttf
from bookport.pdf.objects import Name, Ref, Writer
from bookport.pdf.textlayer import to_unicode
from bookport.ps.device import Document

from .common import safe_link
from .fonts import Shaped
from .package import Package


def _num(v: float) -> str:
    s = f"{v:.2f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s if s not in ("-0", "") else "0"


def _rgb(color: str | None) -> str:
    if not color:
        return "0 g"
    try:
        r, g, b = int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)
    except ValueError:
        return "0 g"
    if r == g == b:
        return f"{_num(r / 255)} g"
    return f"{_num(r / 255)} {_num(g / 255)} {_num(b / 255)} rg"


def _stroke(color: str | None) -> str:
    return _rgb(color).replace(" rg", " RG").replace(" g", " G")


class _FormDoc(Document):
    """bookport's PDF device drawing one metafile into our writer: the page it makes is kept, not added to a tree."""

    def __init__(self, w: Writer):
        super().__init__()
        self.w = w
        self.page = None

    def add_page(self, content, size) -> None:
        self.page = (content, size)


_SCHEME = re.compile(r"[A-Za-z][A-Za-z0-9+.-]*:")
_ASCII = "".join(chr(c) for c in range(0x21, 0x7F))


def _apply(m: tuple, x: float, y: float) -> tuple:
    return m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]


def _mul(m: tuple, n: tuple) -> tuple:
    """PDF matrices [a b c d e f] (row vectors): first m, then n."""
    a, b, c, d, e, f = m
    p, q, r, s, t, u = n
    return (a * p + b * r, a * q + b * s, c * p + d * r, c * q + d * s, e * p + f * r + t, e * q + f * s + u)


_IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _shaped(x: float, y: float, size: float, glyphs: Shaped, spacing: float, scale: float, angle: float, face, spaces: int = 0) -> list[str]:
    """A word whose glyphs have places of their own, with what it says beside it (/ActualText). Glyphs of one height go in one
    text object. PDFium puts objects in order by where they start and says a word again when another came between, so one
    for a raised mark starts where the word does, with a space that takes no room. The `spaces` after the word are drawn with
    it: PDFium leaves out one of its own when the word's last glyph stands for more than one letter."""
    c, s = math.cos(math.radians(angle)), math.sin(math.radians(angle))
    out = [f"/Span <</ActualText <FEFF{(glyphs.text + ' ' * spaces).encode('utf-16-be').hex().upper()}>>> BDC"]
    unit = 1000 / face.upm
    space, room = face.char(" ")
    at = pen = up = 0.0  # where the next glyph belongs, where the reader's pen is (by the whole widths /W gives), the height it is at: thousandths of the size
    parts: list[str] = []
    for i, g in enumerate(glyphs):
        right, rise = (v * unit for v in glyphs.shifts[i])
        if i and rise == up:
            back = round(pen - (at + right), 3)
            if abs(back) >= 0.5:
                pen -= back
                parts.append(_num(back))
            parts.append(f"<{g:04X}>")
        else:
            if parts:
                out.append("[" + " ".join(parts) + "] TJ")
            up, pen = rise, at + right
            dx, dy = 0.0 if i else pen * size / 1000 * scale, up * size / 1000
            out.append(f"{c:.5g} {s:.5g} {-s:.5g} {c:.5g} {_num(x + c * dx - s * dy)} {_num(y + s * dx + c * dy)} Tm")
            parts = [f"<{g:04X}>"]
            if i:
                face.used.setdefault(space, " ")
                parts.insert(0, f"<{space:04X}> {_num(round(room * unit) + spacing * 1000 / size - pen)}")
        pen += round(glyphs.widths[i] * unit) + spacing * 1000 / size
        at += glyphs.advances[i] * unit
        if i + 1 == len(glyphs) or glyphs.starts[i + 1]:
            at += spacing * 1000 / size
    if spaces:
        face.used.setdefault(space, " ")
        parts.append("<" + f"{space:04X}" * spaces + ">")
    out += ["[" + " ".join(parts) + "] TJ", "EMC"]
    return out


def _halved(face, glyphs, chars) -> tuple:
    """Glyphs with each lam-alef as two codes of their own, past the font's glyphs: one draws it and takes the left half of its
    room, one draws nothing and takes the rest. Each then reads as one letter, alef and lam; readers put a glyph's two
    letters in different orders."""
    out: list[int] = []
    for g, ch in zip(glyphs, chars, strict=True):
        if len(ch) != 2 or ch[0] != "\u0644" or not face.has(" "):
            out.append(g)
            continue
        forms = (face.char(chr(LAM_ALEF[ch[1]] + k)) for k in (0, 1)) if ch[1] in LAM_ALEF else ()
        width, blank = next((advance for form, advance in forms if form == g), 0), face.char(" ")[0]
        if not width:
            out.append(g)
            continue
        for key, letter in (((g, width // 2), ch[1]), ((blank, width - width // 2), ch[0])):
            code = face.halves.setdefault(key, face.font.metrics.num_glyphs + len(face.halves))
            face.used[code] = letter
            out.append(code)
        face.used.setdefault(blank, " ")
    return tuple(out)


def _joined(ops: list, at: int) -> tuple[tuple, int]:
    """A word set by the shaping engine together with those that touch it, as Thai words do, as one operation, and the place of
    the last of them: a reader would see a space between two."""
    op = ops[at]
    while at + 1 < len(ops) and not op[8] and len(op) == 10:
        after = ops[at + 1]
        a, b = op[5], after[5] if after[0] == "T" else None
        if not isinstance(b, Shaped) or after[2:5] != op[2:5] or after[7:] != op[7:] \
                or abs(op[1] + sum(a.advances) * op[4] / op[3].upm * op[9] - after[1]) > 0.02:
            break
        both = Shaped.of((*a, *b), a.advances + b.advances, a.shifts + b.shifts, a.starts + b.starts, a.words + b.words, a.widths + b.widths)
        op = (*op[:5], both, op[6] + after[6], *op[7:])
        at += 1
    return op, at


def _metafile(w: Writer, data: bytes, notes: dict,
              effects: tuple = ()) -> tuple[Ref | None, tuple[float, float], tuple | None] | None:
    """A Windows metafile (EMF, EMF+ or WMF, or gzipped as .emz/.wmz) drawn in vector by bookport.metafile as a form
    XObject, with its frame in points; None when the data isn't a metafile. Text in it stays text (subset fonts).
    Colour effects (pptx.recolor) recolour its fills, lines and text in the drawing itself (_recolor_stream).

    A form whose text carries /ActualText (bookport's searchable metafile words) is not written here: PDFium (Chrome,
    Edge) reports such text in the form's own space, ignoring the cm that places the form, so it is written once per
    placement with that placement as its /Matrix. Its (content, resources) come back instead of a Ref."""
    if data[:2] == b"\x1f\x8b":
        try:
            data = limits.inflate(data, 16 + zlib.MAX_WBITS)
        except (zlib.error, OSError, EOFError):
            return None
    try:
        metafile.kind(data)
    except BookportError:
        return None
    doc = _FormDoc(w)
    got: list[str] = []
    with limits.reading():
        metafile.draw(data, doc, got)
        for f in doc.fonts:
            f.finish(doc)
    if doc.page is None:
        return None
    content, (fw, fh) = doc.page
    if fw <= 0 or fh <= 0:
        return None
    if got:
        key = "metafile records not drawn as they were"
        notes[key] = notes.get(key, 0) + len(got)
    body, resources = content.data(), content.resources()
    if effects:
        body = _recolor_stream(body, effects)
        if any(k in resources for k in ("XObject", "Shading", "Pattern")):
            key = "colour effects on pictures and gradients inside drawings (drawn as they are)"
            notes[key] = notes.get(key, 0) + 1
    if b"/ActualText" in body:
        return None, (fw, fh), (body, resources)
    ref = w.stream(body, {"Type": Name("XObject"), "Subtype": Name("Form"),
                          "BBox": [0, 0, round(fw, 3), round(fh, 3)], "Resources": resources})
    return ref, (fw, fh), None


def _lum_level(v: float, bright: float, contrast: float) -> float:
    """One channel (0-1) under a:lum (20.1.8.42). Contrast scales about the middle grey (1 + c when it lowers it,
    1 / (1 - c) when it raises it); brightness then adds b, scaled by (1 + scale) / 2 when contrast is lowered. The
    spec gives no formula: this one is fitted to PowerPoint's own PDF of a washed-out picture (bright 70 %, contrast
    -70 %; benchmarks tuning deck 017), where it puts the colours within about 4 levels of PowerPoint's."""
    scale = 1 + contrast if contrast <= 0 else 1 / max(1 - contrast, 0.01)
    shift = bright * (1 + min(scale, 1.0)) / 2
    return min(max((v - 0.5) * scale + 0.5 + shift, 0.0), 1.0)


def _effect_rgb(rgb: tuple, effects: tuple) -> tuple:
    """One colour (0-255 channels) under colour effects, the same maths as _recolored applies to each pixel."""
    r, g, b = rgb
    for effect in effects:
        kind = effect[0]
        if kind in ("gray", "bilevel", "duotone"):
            luma = (r * 299 + g * 587 + b * 114) // 1000  # Pillow's "L": ITU-R 601 weights, truncated
            if kind == "gray":
                r = g = b = luma
            elif kind == "bilevel":
                r = g = b = 255 if luma >= effect[1] * 255 else 0
            else:
                dark, light = ([int(c[i:i + 2], 16) for i in (0, 2, 4)] for c in effect[1:3])
                r, g, b = (round(d + (li - d) * luma / 255) for d, li in zip(dark, light, strict=True))
        elif kind == "lum":
            r, g, b = (round(_lum_level(v / 255, effect[1], effect[2]) * 255) for v in (r, g, b))
    return r, g, b


_LITERAL = re.compile(rb"\((?:\\.|[^\\)])*\)", re.DOTALL)
_COLOR_OP = re.compile(rb"(?<![\w.+\-])((?:[-+]?(?:\d+\.?\d*|\.\d+)\s+){0,3}[-+]?(?:\d+\.?\d*|\.\d+))\s+(rg|RG|g|G|k|K)"
                       rb"(?![\w*'\"])")


def _recolor_stream(body: bytes, effects: tuple) -> bytes:
    """A drawing's content stream with every device colour (rg/RG, g/G, k/K) put through the effects; CMYK comes out
    as RGB. Literal strings (text) are left as they are."""
    def one(m: re.Match) -> bytes:
        vals = [float(v) for v in m.group(1).split()]
        op = m.group(2)
        want = {b"rg": 3, b"RG": 3, b"g": 1, b"G": 1, b"k": 4, b"K": 4}[op]
        if len(vals) < want:
            return m.group(0)
        lead, vals = vals[:-want], vals[-want:]
        if want == 1:
            rgb = (vals[0],) * 3
        elif want == 4:
            c, mg, y, k = (min(max(v, 0.0), 1.0) for v in vals)
            rgb = ((1 - c) * (1 - k), (1 - mg) * (1 - k), (1 - y) * (1 - k))
        else:
            rgb = vals
        out = _effect_rgb(tuple(round(min(max(v, 0.0), 1.0) * 255) for v in rgb), effects)
        stroke = op in (b"RG", b"G", b"K")
        text = " ".join(f"{v / 255:.4f}".rstrip("0").rstrip(".") or "0" for v in out)
        prefix = "".join(f"{v:g} " for v in lead)
        return f"{prefix}{text} {'RG' if stroke else 'rg'}".encode()

    parts, last = [], 0
    for lit in _LITERAL.finditer(body):
        parts.append(_COLOR_OP.sub(one, body[last:lit.start()]))
        parts.append(lit.group(0))
        last = lit.end()
    parts.append(_COLOR_OP.sub(one, body[last:]))
    return b"".join(parts)


def _recolored(data: bytes, effects: tuple) -> bytes:
    """A picture with its colour effects (pptx.recolor) applied, as PNG: grayscale, black and white at a threshold,
    duotone (luminance from the dark to the light colour) and brightness/contrast; transparency kept."""
    import io

    from PIL import Image

    with Image.open(io.BytesIO(data)) as im:
        im.load()
        photo = im.format == "JPEG"
        img = im.convert("RGBA")
    rgb, alpha = img.convert("RGB"), img.getchannel("A")
    for effect in effects:
        kind = effect[0]
        if kind in ("gray", "bilevel", "duotone"):
            luma = rgb.convert("L")  # ITU-R 601 weights, as the gray colour transform
            if kind == "gray":
                rgb = luma.convert("RGB")
            elif kind == "bilevel":
                cut = effect[1] * 255
                rgb = luma.point(lambda v, cut=cut: 255 if v >= cut else 0).convert("RGB")
            else:
                dark, light = ([int(c[i:i + 2], 16) for i in (0, 2, 4)] for c in effect[1:3])
                bands = [luma.point(lambda v, d=d, li=li: round(d + (li - d) * v / 255)) for d, li in zip(dark, light)]
                rgb = Image.merge("RGB", bands)
        elif kind == "lum":
            table = [round(_lum_level(v / 255, effect[1], effect[2]) * 255) for v in range(256)]
            rgb = rgb.point(table * 3)
    out = io.BytesIO()
    if alpha.getextrema() != (255, 255):
        rgb.putalpha(alpha)
        rgb.save(out, "PNG")
    elif photo:
        rgb.save(out, "JPEG", quality=92)  # a photo stays a JPEG (a PNG of it is several times the size)
    else:
        rgb.save(out, "PNG")
    return out.getvalue()


class PdfOut:
    def __init__(self, source: str | Path | None = None, blobs: dict | None = None):
        self.w = Writer()
        self.fonts: dict[int, tuple[str, Ref, object]] = {}
        self.images: dict[str, tuple[str, Ref] | None] = {}
        self.source = source
        self.blobs = blobs or {}  # pictures held by the document model itself (RTF), by name
        self.pkg: Package | None = None
        self.notes: dict[str, int] = {}
        self.form_size: dict[str, tuple[float, float]] = {}  # metafiles drawn as form XObjects: their frame in points
        self.form_text: dict[str, tuple[bytes, dict]] = {}  # forms with ActualText, written once per placement
        self.placed: dict[tuple, tuple[str, Ref]] = {}  # (form name, /Matrix) -> that placement's form XObject
        self.gstates: dict[tuple, tuple[str, Ref]] = {}  # (fill opacity, stroke opacity) -> ExtGState
        self.shadings: list[tuple[str, Ref]] = []
        self._page_extra: dict = {}  # the current page's ExtGState and Shading resources
        self._links: list = []  # the current page's hyperlinks: (left, bottom, right, top, where it goes)
        self._places: list = []  # the current page's bookmarks: (name, x, y)

    def gstate(self, fill: float, stroke: float) -> str:
        key = (round(fill, 3), round(stroke, 3))
        found = self.gstates.get(key)
        if found is None:
            found = self.gstates[key] = (f"GS{len(self.gstates) + 1}",
                                         self.w.add({"Type": Name("ExtGState"), "ca": key[0], "CA": key[1]}))
        self._page_extra.setdefault("ExtGState", {})[found[0]] = found[1]
        return found[0]

    def shading(self, kind: str, coords: list, stops: list) -> str:
        """An axial or radial shading through colour stops [(position 0..1, "RRGGBB"), ...] (ISO 32000-1 8.7.4.5)."""
        def rgb(c):
            try:
                return [round(int(c[i:i + 2], 16) / 255, 4) for i in (0, 2, 4)]
            except (ValueError, TypeError):
                return [0, 0, 0]
        stops = sorted(stops) or [(0.0, "000000")]
        if len(stops) == 1:
            stops = [stops[0], (1.0, stops[0][1])]
        if stops[0][0] > 0:
            stops.insert(0, (0.0, stops[0][1]))
        if stops[-1][0] < 1:
            stops.append((1.0, stops[-1][1]))
        parts = [{"FunctionType": 2, "Domain": [0, 1], "C0": rgb(a[1]), "C1": rgb(b[1]), "N": 1}
                 for a, b in itertools.pairwise(stops)]
        bounds = [round(min(max(s[0], 0.0), 1.0), 4) for s in stops[1:-1]]
        fn = parts[0] if len(parts) == 1 else {"FunctionType": 3, "Domain": [0, 1], "Functions": parts, "Bounds": bounds,
                                               "Encode": [0, 1] * len(parts)}
        ref = self.w.add({"ShadingType": 2 if kind == "axial" else 3, "ColorSpace": Name("DeviceRGB"),
                          "Coords": [round(v, 3) for v in coords], "Function": fn, "Extend": [True, True]})
        name = f"Sh{len(self.shadings) + 1}"
        self.shadings.append((name, ref))
        self._page_extra.setdefault("Shading", {})[name] = ref
        return name

    @staticmethod
    def _path(segments: list, height: float) -> str:
        out = []
        for seg in segments:
            k = seg[0]
            if k == "z":
                out.append("h")
            elif k == "c":
                out.append(f"{_num(seg[1])} {_num(height - seg[2])} {_num(seg[3])} {_num(height - seg[4])} "
                           f"{_num(seg[5])} {_num(height - seg[6])} c")
            else:
                out.append(f"{_num(seg[1])} {_num(height - seg[2])} {k}")
        return " ".join(out)

    def font(self, face) -> str:
        found = self.fonts.get(face.key)
        if found is None:
            found = self.fonts[face.key] = (f"F{len(self.fonts) + 1}", self.w.reserve(), face)
        return found[0]

    def image(self, part: str | tuple | bytes | None) -> str | None:
        """The resource name of a picture part, embedded once; part may be (part name, colour effects) from
        pptx.recolor, drawn as a recoloured copy (a metafile recoloured in vector), or the picture's own bytes (one
        embedded in an SVG)."""
        key = part
        part, effects = part if isinstance(part, tuple) else (part, ())
        inline = isinstance(part, bytes)
        if part is None or (self.source is None and not inline and part not in self.blobs):
            return None
        if key not in self.images:
            self.images[key] = None
            made = form = None
            try:
                if inline:
                    data = part
                elif part in self.blobs:
                    data = self.blobs[part]
                else:
                    if self.pkg is None:
                        self.pkg = Package(self.source)
                    data = self.pkg.read(part)
                # Metafiles (EMF, EMF+, WMF, gzipped or not) are drawn in vector by bookport.metafile: sharp at any
                # zoom, their text kept as text, and the same on every system (Pillow draws EMF and placeable WMF
                # only on Windows, through GDI, and never the plain WMF in LibreOffice's RTF). Pillow takes the rest
                # and any metafile bookport can't draw.
                try:
                    form = _metafile(self.w, data, self.notes, effects)
                except Exception:  # noqa: BLE001 - a damaged metafile: Pillow may still read it
                    form = None
                if form is not None:
                    made = (form[0],)
                else:
                    try:
                        made = pdf_images.embed(self.w, _recolored(data, effects) if effects else data)
                    except Exception:  # noqa: BLE001 - not a picture Pillow reads either
                        made = None
            except Exception:  # noqa: BLE001 - a picture that cannot be read is drawn as a box
                made = form = None
            if made is not None:
                self.images[key] = (f"Im{len(self.images)}", made[0])
                if form is not None:
                    self.form_size[self.images[key][0]] = form[1]
                    if form[2] is not None:
                        self.form_text[self.images[key][0]] = form[2]
            else:
                self.notes["pictures in a format that is not drawn (shown as boxes)"] = \
                    self.notes.get("pictures in a format that is not drawn (shown as boxes)", 0) + 1
        found = self.images[key]
        return found[0] if found else None

    def content(self, page: dict) -> tuple[bytes, set, set]:
        height = page["height"]
        out: list[str] = []
        fonts: set = set()
        images: set = set()
        state = (None, None, "unset", 0.0, 1.0)  # font, size, colour, character spacing, horizontal scale
        in_text = False
        ctm = _IDENTITY  # what the open "X+" ops have concatenated, for forms placed by their own /Matrix
        saved: list[tuple] = []
        self._links, self._places = [], []
        ops = page["ops"]
        drawn = -1  # the last operation that was drawn with the one before it
        for at, op in enumerate(ops):
            if at <= drawn:
                continue
            kind = op[0]
            if kind == "U":  # ("U", x, y, width, height, where it goes): a hyperlink's place, kept beside the page's drawing
                _k, x, y, w, h, target = op
                xs, ys = zip(*(_apply(ctm, px, py) for px in (x, x + w) for py in (height - y, height - y - h)), strict=True)
                self._links.append((min(xs), min(ys), max(xs), max(ys), target))
                continue
            if kind == "N":  # ("N", x, y, name): a bookmark's place
                self._places.append((op[3], *_apply(ctm, op[1], height - op[2])))
                continue
            if kind == "T":
                _k, x, y, face, size, glyphs, _text, color, spacing, scale = op[:10]
                angle = op[10] if len(op) > 10 else 0.0  # degrees, counterclockwise (sheet cells)
                if not glyphs:
                    continue
                name = self.font(face)
                fonts.add(name)
                if not in_text:
                    out.append("BT")
                    in_text = True
                    # The font, character spacing and horizontal scale outlive ET (they belong to the graphics
                    # state, ISO 32000-1 9.3.1), so they are kept; a fill drawn since may have set the colour
                    state = (state[0], state[1], "unset", state[3], state[4])
                if state[0] != name or state[1] != size:
                    out.append(f"/{name} {_num(size)} Tf")
                if state[2] != color:
                    out.append(_rgb(color))
                if state[4] != scale:
                    out.append(f"{_num(scale * 100)} Tz")
                if state[3] != spacing or state[4] != scale:
                    out.append(f"{spacing / scale:.3f} Tc")  # PDF scales the spacing too
                state = (name, size, color, spacing, scale)
                if isinstance(glyphs, Shaped):
                    (_k, x, y, face, size, glyphs, _text, color, spacing, scale, *_rest), at = _joined(ops, at)
                    drawn = at
                    after = ops[at + 1] if at + 1 < len(ops) else ("",)
                    spaces = len(after[5]) if after[0] == "T" and after[2] == y and not angle and after[6] and set(after[6]) == {" "} \
                        and face.has(" ") else 0
                    drawn = at + 1 if spaces else at
                    out += _shaped(x, height - y, size, glyphs, spacing / scale, scale, angle, face, spaces)
                    continue
                if angle:
                    c, sn = math.cos(math.radians(angle)), math.sin(math.radians(angle))
                    out.append(f"{c:.5f} {sn:.5f} {-sn:.5f} {c:.5f} {_num(x)} {_num(height - y)} Tm")
                else:
                    out.append(f"1 0 0 1 {_num(x)} {_num(height - y)} Tm")
                if any(ch[:1] == "\u0644" and len(ch) == 2 for ch in _text):
                    glyphs = _halved(face, glyphs, _text)
                out.append("<" + "".join([f"{g:04X}" for g in glyphs]) + "> Tj")
                continue
            if in_text:
                out.append("ET")
                in_text = False
            if kind in ("Q+", "A+", "C+", "X+"):
                saved.append(ctm)
            if kind == "Q+":  # keep what follows inside a rectangle, until the matching "Q-"
                _k, x, y, w, h = op
                out.append(f"q {_num(x)} {_num(height - y - h)} {_num(w)} {_num(h)} re W n")
            elif kind == "A+":  # what follows is drawn at an opacity, until the matching "Q-"
                out.append(f"q /{self.gstate(op[1], op[1])} gs")
            elif kind == "C+":  # keep what follows inside an outline (path segments), until the matching "Q-"
                odd = "*" if len(op) > 2 and op[2] else ""  # a third element: the even-odd rule
                out.append(f"q {self._path(op[1], height)} W{odd} n")
            elif kind == "Q-" or kind == "X-":
                out.append("Q")
                state = (None, None, "unset", 0.0, 1.0)  # the font, spacing and scale come back as they were
                if saved:
                    ctm = saved.pop()
            elif kind == "X+":  # what follows is drawn through (x, y) -> (a x + c y + e, b x + d y + f), top-down
                _k, a, b, c, d, e, f = op
                m = (round(a, 5), round(-b, 5), round(-c, 5), round(d, 5),
                     round(c * height + e, 3), round(height - d * height - f, 3))
                out.append(f"q {m[0]:.5f} {m[1]:.5f} {m[2]:.5f} {m[3]:.5f} {m[4]:.3f} {m[5]:.3f} cm")
                ctm = _mul(m, ctm)
            elif kind == "PATH":  # ("PATH", segments, fill, line, width, dash, fill opacity, line opacity, cap, join)
                _k, segments, fill, line, width, dash, fa, la, cap, join = op
                if not segments or (fill is None and line is None):
                    continue
                pre = []
                if (fill is not None and fa < 1) or (line is not None and la < 1):
                    pre.append(f"q /{self.gstate(fa, la)} gs")
                if fill is not None:
                    pre.append(_rgb(fill))
                if line is not None:
                    pre.append(f"{_stroke(line)} {_num(width)} w {cap} J {join} j")
                    pre.append(("[" + " ".join(_num(v) for v in dash) + "] 0 d") if dash else "[] 0 d")
                paint = "B" if fill is not None and line is not None else "f" if fill is not None else "S"
                out.append(" ".join(pre) + " " + self._path(segments, height) + " " + paint
                           + (" Q" if pre and pre[0].startswith("q ") else ""))
                state = (state[0], state[1], "unset", state[3], state[4])
            elif kind == "SH":  # ("SH", clip segments, "axial" or "radial", coords top-down, stops, opacity)
                _k, segments, how, coords, stops, alpha = op
                if not segments:
                    continue
                if how == "axial":
                    flipped = [coords[0], height - coords[1], coords[2], height - coords[3]]
                else:
                    flipped = [coords[0], height - coords[1], coords[2], coords[3], height - coords[4], coords[5]]
                name = self.shading(how, flipped, stops)
                gs = f"/{self.gstate(alpha, alpha)} gs " if alpha < 1 else ""
                out.append(f"q {gs}{self._path(segments, height)} W n /{name} sh Q")
            elif kind == "R":
                _k, x, y, w, h, color = op
                out.append(f"{_rgb(color)} {_num(x)} {_num(height - y - h)} {_num(w)} {_num(h)} re f")
            elif kind == "L":
                _k, x1, y1, x2, y2, width, color = op
                out.append(f"{_stroke(color)} {_num(width)} w {_num(x1)} {_num(height - y1)} m {_num(x2)} {_num(height - y2)} l S")
            elif kind == "P":  # a closed outline (chart slices and areas, preset shapes): filled, stroked or both
                _k, x, y, points, fill, line, width = op
                if len(points) < 2 or (fill is None and line is None):
                    continue
                path = [f"{_num(x + px)} {_num(height - y - py)} {'m' if k == 0 else 'l'}" for k, (px, py) in enumerate(points)]
                paint = "b" if fill is not None and line is not None else "f" if fill is not None else "s"
                out.append(f"{_rgb(fill) if fill is not None else ''} {_stroke(line) + ' ' + _num(width) + ' w' if line else ''} "
                           f"{' '.join(path)} {paint}".strip())
            elif kind == "I":
                _k, x, y, w, h, part = op
                name = self.image(part)
                if name is not None and name in self.form_text:
                    flat = abs(ctm[0] * ctm[3] - ctm[1] * ctm[2]) < 1e-9  # a group squashed to nothing draws nothing
                    placed = None if flat else self._place(name, _mul((w / self.form_size[name][0], 0.0, 0.0, h / self.form_size[name][1],
                                                     x, height - y - h), ctm))
                    if placed is not None:
                        images.add(placed)
                        if ctm == _IDENTITY:
                            out.append(f"q /{placed} Do Q")
                        else:  # undo the groups' transform: the form's /Matrix holds all of it
                            a, b, c, d, e, f = ctm
                            det = a * d - b * c
                            out.append(f"q {d / det:.6f} {-b / det:.6f} {-c / det:.6f} {a / det:.6f} "
                                       f"{(c * f - d * e) / det:.4f} {(b * e - a * f) / det:.4f} cm /{placed} Do Q")
                elif name is not None:
                    images.add(name)
                    fw, fh = self.form_size.get(name, (1.0, 1.0))  # an image is a unit square, a form its frame
                    out.append(f"q {w / fw:.5f} 0 0 {h / fh:.5f} {_num(x)} {_num(height - y - h)} cm /{name} Do Q")
                else:
                    out.append(f"0.92 g {_num(x)} {_num(height - y - h)} {_num(w)} {_num(h)} re f "
                               f"0.6 G 0.5 w {_num(x)} {_num(height - y - h)} {_num(w)} {_num(h)} re S")
        if in_text:
            out.append("ET")
        return "\n".join(out).encode("ascii"), fonts, images

    def _place(self, name: str, matrix: tuple) -> str | None:
        """The form XObject drawing metafile ``name`` through ``matrix`` (its whole placement on the page), written
        once per distinct placement (a header's logo repeats the same one); None when the placement is flat."""
        if abs(matrix[0] * matrix[3] - matrix[1] * matrix[2]) < 1e-9:
            return None
        key = (name, tuple(round(v, 4) for v in matrix))
        found = self.placed.get(key)
        if found is None:
            body, resources = self.form_text[name]
            fw, fh = self.form_size[name]
            ref = self.w.stream(body, {"Type": Name("XObject"), "Subtype": Name("Form"),
                                       "BBox": [0, 0, round(fw, 3), round(fh, 3)], "Matrix": list(key[1]),
                                       "Resources": resources})
            found = self.placed[key] = (f"{name}p{len(self.placed)}", ref)
        return found[0]

    def embed_fonts(self) -> None:
        w = self.w
        for _name, ref, face in self.fonts.values():
            data = Path(face.font.path).read_bytes()
            f = ttf.load(data, face.font.index)
            gids = sorted(g for g in face.used if g < f.num_glyphs)
            sub, mapping = ttf.subset(f, gids)
            file_ref = w.stream(sub, {"Length1": len(sub)})
            scale = 1000.0 / f.units
            halves = {code: key for key, code in face.halves.items()}
            max_cid = max([*gids, *halves], default=0)
            cid_to_gid = bytearray(2 * (max_cid + 1))
            for old, new in mapping.items():
                if old <= max_cid:
                    cid_to_gid[2 * old:2 * old + 2] = struct.pack(">H", new)
            for code, (g, _advance) in halves.items():
                cid_to_gid[2 * code:2 * code + 2] = struct.pack(">H", mapping[g])
            widths: list = [v for code, (_g, advance) in sorted(halves.items()) for v in (code, [round(advance * scale)])]
            run_start, run = None, []
            for g in gids:
                adv = round(f.advance(g) * scale)
                if run_start is not None and g == run_start + len(run):
                    run.append(adv)
                else:
                    if run_start is not None:
                        widths += [run_start, run]
                    run_start, run = g, [adv]
            if run_start is not None:
                widths += [run_start, run]
            tag = "".join(chr(65 + (b % 26)) for b in hashlib.md5(f.name.encode() + bytes(str(gids), "ascii")).digest()[:6])
            base = f"{tag}+{f.name}"
            flags = 4 | (1 if f.fixed else 0) | (64 if f.italic_angle else 0) | (262144 if f.bold else 0)
            descriptor = w.add({
                "Type": Name("FontDescriptor"), "FontName": Name(base), "Flags": flags,
                "FontBBox": [int(v * scale) for v in f.bbox], "ItalicAngle": round(f.italic_angle, 2),
                "Ascent": int(f.ascent * scale), "Descent": int(f.descent * scale),
                "CapHeight": int((f.cap_height or f.ascent) * scale), "StemV": 120 if f.bold else 80, "FontFile2": file_ref})
            cid_font = w.add({
                "Type": Name("Font"), "Subtype": Name("CIDFontType2"), "BaseFont": Name(base),
                "CIDSystemInfo": {"Registry": "Adobe", "Ordering": "Identity", "Supplement": 0},
                "FontDescriptor": descriptor, "DW": int(f.advance(0) * scale), "W": widths,
                "CIDToGIDMap": w.stream(bytes(cid_to_gid))})
            unicode_map = w.stream(to_unicode({g: face.used[g] for g in [*gids, *sorted(halves)]}, 2))
            w.put(ref, {"Type": Name("Font"), "Subtype": Name("Type0"), "BaseFont": Name(base),
                        "Encoding": Name("Identity-H"), "DescendantFonts": [cid_font], "ToUnicode": unicode_map})

    @staticmethod
    def annotation(link: tuple, places: dict) -> dict | None:
        """A hyperlink as a link annotation: to a place in this document, to a web, mail or phone address, or to a file
        kept with the document (a relative address). None: to none of them, a file on the writer's PC for example."""
        *box, target = link
        out = {"Type": Name("Annot"), "Subtype": Name("Link"), "Rect": [round(v, 2) for v in box], "Border": [0, 0, 0]}
        if target.startswith("#"):
            place = places.get(target[1:])
            if place is None:
                return None
            out["Dest"] = [place[0], Name("XYZ"), round(place[1], 2), round(place[2], 2), 0]
            return out
        address = safe_link(target)
        if address is None:
            return None
        if not _SCHEME.match(address):
            address = address.replace("\\", "/")
            if address.startswith("//"):
                return None  # another computer's share
        out["A"] = {"S": Name("URI"), "URI": quote(address, safe=_ASCII)}
        return out

    def write(self, pages: list) -> bytes:
        w = self.w
        tree = w.reserve()
        kids = []
        links = []  # (the page's annotations, its hyperlinks)
        places: dict[str, tuple] = {}  # bookmark -> its page and place
        for page in pages:
            self._page_extra = {}
            data, fonts, images = self.content(page)
            resources: dict = dict(self._page_extra)
            if fonts:
                resources["Font"] = {name: ref for name, ref, _face in self.fonts.values() if name in fonts}
            if images:
                resources["XObject"] = {found[0]: found[1] for found in (*self.images.values(), *self.placed.values())
                                        if found and found[0] in images}
            entry = {"Type": Name("Page"), "Parent": tree, "MediaBox": [0, 0, round(page["width"], 2), round(page["height"], 2)],
                     "Resources": resources, "Contents": w.stream(data)}
            if self._links:
                entry["Annots"] = w.reserve()
                links.append((entry["Annots"], self._links))
            kids.append(w.add(entry))
            for name, x, y in self._places:
                places.setdefault(name, (kids[-1], x, y))
        for ref, found in links:
            w.put(ref, [w.add(a) for a in (self.annotation(link, places) for link in found) if a is not None])
        w.put(tree, {"Type": Name("Pages"), "Kids": kids, "Count": len(kids)})
        self.embed_fonts()
        if self.pkg is not None:
            self.pkg.close()
        root = w.add({"Type": Name("Catalog"), "Pages": tree})
        info = w.add({"Producer": "officeport"})
        return w.finish(root, info, compact=True)
