"""Writing laid-out pages as a PDF with real text, through bookport's PDF writer.

Fonts are embedded as subsets (bookport's TrueType subsetter) as CID fonts with a ToUnicode map,
so the text can be searched and copied. Glyph ids are used as the codes; a CIDToGIDMap stream maps
them to the subset's own numbering.
"""

from __future__ import annotations

import hashlib
import struct
from pathlib import Path

from bookport.pdf import images as pdf_images
from bookport.pdf import ttf
from bookport.pdf.objects import Name, Ref, Writer
from bookport.pdf.textlayer import to_unicode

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


class PdfOut:
    def __init__(self, source: str | Path | None = None):
        self.w = Writer()
        self.fonts: dict[int, tuple[str, Ref, object]] = {}
        self.images: dict[str, tuple[str, Ref] | None] = {}
        self.source = source
        self.pkg: Package | None = None
        self.notes: dict[str, int] = {}

    def font(self, face) -> str:
        found = self.fonts.get(face.key)
        if found is None:
            found = self.fonts[face.key] = (f"F{len(self.fonts) + 1}", self.w.reserve(), face)
        return found[0]

    def image(self, part: str | None) -> str | None:
        if part is None or self.source is None:
            return None
        if part not in self.images:
            self.images[part] = None
            try:
                if self.pkg is None:
                    self.pkg = Package(self.source)
                data = self.pkg.read(part)
                made = pdf_images.embed(self.w, data)
            except Exception:  # noqa: BLE001 - a picture that cannot be read is drawn as a box
                made = None
            if made is not None:
                self.images[part] = (f"Im{len(self.images)}", made[0])
            else:
                self.notes["pictures in a format that is not drawn (shown as boxes)"] = \
                    self.notes.get("pictures in a format that is not drawn (shown as boxes)", 0) + 1
        found = self.images[part]
        return found[0] if found else None

    def content(self, page: dict) -> tuple[bytes, set, set]:
        height = page["height"]
        out: list[str] = []
        fonts: set = set()
        images: set = set()
        state = (None, None, None, 0.0, 1.0)  # font, size, colour, character spacing, horizontal scale
        in_text = False
        for op in page["ops"]:
            kind = op[0]
            if kind == "T":
                _k, x, y, face, size, glyphs, _text, color, spacing, scale = op
                if not glyphs:
                    continue
                name = self.font(face)
                fonts.add(name)
                if not in_text:
                    out.append("BT")
                    in_text = True
                    state = (None, None, None, 0.0, 1.0)
                if state[0] != name or state[1] != size:
                    out.append(f"/{name} {_num(size)} Tf")
                if state[2] != color:
                    out.append(_rgb(color))
                if state[4] != scale:
                    out.append(f"{_num(scale * 100)} Tz")
                if state[3] != spacing or state[4] != scale:
                    out.append(f"{spacing / scale:.3f} Tc")  # PDF scales the spacing too
                state = (name, size, color, spacing, scale)
                out.append(f"1 0 0 1 {_num(x)} {_num(height - y)} Tm")
                out.append("<" + "".join([f"{g:04X}" for g in glyphs]) + "> Tj")
                continue
            if in_text:
                out.append("ET")
                in_text = False
            if kind == "R":
                _k, x, y, w, h, color = op
                out.append(f"{_rgb(color)} {_num(x)} {_num(height - y - h)} {_num(w)} {_num(h)} re f")
            elif kind == "L":
                _k, x1, y1, x2, y2, width, color = op
                out.append(f"{_stroke(color)} {_num(width)} w {_num(x1)} {_num(height - y1)} m {_num(x2)} {_num(height - y2)} l S")
            elif kind == "I":
                _k, x, y, w, h, part = op
                name = self.image(part)
                if name is not None:
                    images.add(name)
                    out.append(f"q {_num(w)} 0 0 {_num(h)} {_num(x)} {_num(height - y - h)} cm /{name} Do Q")
                else:
                    out.append(f"0.92 g {_num(x)} {_num(height - y - h)} {_num(w)} {_num(h)} re f "
                               f"0.6 G 0.5 w {_num(x)} {_num(height - y - h)} {_num(w)} {_num(h)} re S")
        if in_text:
            out.append("ET")
        return "\n".join(out).encode("ascii"), fonts, images

    def embed_fonts(self) -> None:
        w = self.w
        for _name, ref, face in self.fonts.values():
            data = Path(face.font.path).read_bytes()
            f = ttf.load(data, face.font.index)
            gids = sorted(g for g in face.used if g < f.num_glyphs)
            sub, mapping = ttf.subset(f, gids)
            file_ref = w.stream(sub, {"Length1": len(sub)})
            scale = 1000.0 / f.units
            max_cid = max(gids) if gids else 0
            cid_to_gid = bytearray(2 * (max_cid + 1))
            for old, new in mapping.items():
                if old <= max_cid:
                    cid_to_gid[2 * old:2 * old + 2] = struct.pack(">H", new)
            widths: list = []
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
            tag = "".join(chr(65 + (b % 26)) for b in hashlib.md5(f.name.encode() + bytes(str(gids), "ascii")).digest()[:6])  # noqa: S324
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
            unicode_map = w.stream(to_unicode({g: face.used[g] for g in gids}, 2))
            w.put(ref, {"Type": Name("Font"), "Subtype": Name("Type0"), "BaseFont": Name(base),
                        "Encoding": Name("Identity-H"), "DescendantFonts": [cid_font], "ToUnicode": unicode_map})

    def write(self, pages: list) -> bytes:
        w = self.w
        tree = w.reserve()
        kids = []
        for page in pages:
            data, fonts, images = self.content(page)
            resources: dict = {}
            if fonts:
                resources["Font"] = {name: ref for name, ref, _face in self.fonts.values() if name in fonts}
            if images:
                resources["XObject"] = {found[0]: found[1] for found in self.images.values() if found and found[0] in images}
            kids.append(w.add({"Type": Name("Page"), "Parent": tree, "MediaBox": [0, 0, round(page["width"], 2), round(page["height"], 2)],
                               "Resources": resources, "Contents": w.stream(data)}))
        w.put(tree, {"Type": Name("Pages"), "Kids": kids, "Count": len(kids)})
        self.embed_fonts()
        if self.pkg is not None:
            self.pkg.close()
        root = w.add({"Type": Name("Catalog"), "Pages": tree})
        info = w.add({"Producer": "deskport"})
        return w.finish(root, info, compact=True)
