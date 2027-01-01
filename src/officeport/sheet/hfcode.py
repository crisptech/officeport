"""Headers and footers: Excel's codes (ECMA-376 18.3.1.46: &L &C &R, fonts, fields) taken apart into runs and put together
from them, and the header and footer of an OpenDocument page style (ODF 1.3 16.10 to 16.13)."""

from __future__ import annotations

import re
from dataclasses import replace

from . import xmlio
from .model import Font, Page, Workbook

PICTURE = "Pictures in headers and footers left out"
_FIELD = frozenset("PNAFZDTG")  # page, pages, sheet, file, its folder, date, time, a picture
_TOGGLES = {"B": "bold", "I": "italic", "S": "strike"}


def parse(code: str, base: Font) -> dict:
    """The left, centre and right parts as runs (font, kind, text); kind: "" for text, else the field's letter."""
    plain = Font(name=base.name, size=base.size)
    parts: dict = {"L": [], "C": [], "R": []}
    into, font, buf, i = parts["C"], plain, "", 0
    while i < len(code):
        nxt = code[i + 1:i + 2] if code[i] == "&" else ""
        if not nxt or nxt == "&":
            buf += code[i]
            i += 2 if nxt else 1
            continue
        i += 2
        if buf:
            into.append((font, "", buf))
            buf = ""
        if nxt in parts:
            into, font = parts[nxt], plain
        elif nxt in _FIELD:
            into.append((font, nxt, ""))
        elif nxt in _TOGGLES:
            font = replace(font, **{_TOGGLES[nxt]: not getattr(font, _TOGGLES[nxt])})
        elif nxt in "UE":
            font = replace(font, underline=None if font.underline else "single")
        elif nxt == '"':
            end = code.find('"', i)
            end = len(code) if end < 0 else end
            name, _, style = code[i:end].partition(",")
            style = style.lower()
            font = replace(font, name=font.name if name in ("", "-") else name, bold="bold" in style,
                           italic="italic" in style or "oblique" in style)
            i = end + 1
        elif nxt == "K":
            if re.fullmatch(r"[0-9A-Fa-f]{6}", code[i:i + 6]):
                font = replace(font, color=code[i:i + 6].upper())
            i += 6
        elif nxt.isdigit():
            m = re.compile(r"\d{0,2}").match(code, i)
            size = int(nxt + m.group())
            i = m.end()
            if 1 <= size <= 409:
                font = replace(font, size=float(size))
    if buf:
        into.append((font, "", buf))
    return parts


def build(parts: dict, base: Font) -> str:
    """The code of such parts."""
    out = []
    plain = Font(name=base.name, size=base.size)
    for part in "LCR":
        now, said = plain, ""
        for font, kind, text in parts[part]:
            if font.size != now.size:
                said += f"&{min(max(round(font.size), 1), 409)}"
            if font.size != now.size or (font.name, font.bold, font.italic) != (now.name, now.bold, now.italic):
                # after a size always: a number in the text would be read as part of it
                style = ("Bold " * font.bold + "Italic" * font.italic).strip() or "Regular"
                said += f'&"{font.name.replace(chr(34), "")},{style}"'
            if bool(font.underline) != bool(now.underline):
                said += "&U"
            if font.strike != now.strike:
                said += "&S"
            if font.color != now.color:
                said += f"&K{font.color or '000000'}"
            now = font
            said += "&" + kind if kind else text.replace("&", "&&")
        if said:
            out.append(f"&{part}{said}")
    return "".join(out)


# ---- OpenDocument

_READ = {"page-number": "P", "page-count": "N", "sheet-name": "A", "file-name": "F", "date": "D", "time": "T", "title": "F"}
_WRITE = {"P": "<text:page-number>1</text:page-number>", "N": "<text:page-count>1</text:page-count>",
          "A": "<text:sheet-name>???</text:sheet-name>", "D": "<text:date/>", "T": "<text:time/>",
          "F": '<text:file-name text:display="name-and-extension"/>', "Z": '<text:file-name text:display="path"/>'}
_PARTS = {"region-left": "L", "region-center": "C", "region-right": "R"}
_NAMES = (("header", "header", "footer"), ("left", "even_header", "even_footer"), ("first", "first_header", "first_footer"))


def read(master, page: Page, base: Font, span_font, q) -> tuple[bool, bool]:
    """A master page's headers and footers into the page; (a header is shown, a footer is). span_font(name, font): the
    font of a span of that style in such text; q(prefix, tag): an element's or attribute's name."""
    page.hf_scale = False  # they stay their size when the sheet is scaled
    if master is None:
        return False, False
    shown = {}
    for which in ("header", "footer"):
        for more in ("", "-left", "-first"):
            el = master.find(q("style", which + more))
            if el is not None and el.get(q("style", "display")) != "false":
                shown[which + more] = _code(el, base, span_font, q)
    page.header, page.footer = shown.get("header", ""), shown.get("footer", "")
    for more, head, foot in (("-left", "even_header", "even_footer"), ("-first", "first_header", "first_footer")):
        if "header" + more in shown or "footer" + more in shown:  # the other one is as on every page
            setattr(page, head, shown.get("header" + more, page.header))
            setattr(page, foot, shown.get("footer" + more, page.footer))
    return "header" in shown, "footer" in shown


def _code(el, base: Font, span_font, q) -> str:
    parts: dict = {"L": [], "C": [], "R": []}
    regions = [(r, _PARTS[xmlio.local(r.tag)]) for r in el if xmlio.local(r.tag) in _PARTS]
    plain = Font(name=base.name, size=base.size)

    def inside(at, font: Font, into: list, depth: int = 0) -> None:
        if at.text:
            into.append((font, "", at.text))
        for x in at:
            tag = xmlio.local(x.tag)
            if tag in _READ:
                into.append((font, _READ[tag], ""))
            elif tag == "s":
                n = x.get(q("text", "c")) or "1"
                into.append((font, "", " " * (max(1, min(int(n), 100)) if n.isdigit() and len(n) < 6 else 1)))
            elif tag in ("tab", "line-break"):
                into.append((font, "", " " if tag == "tab" else "\n"))
            elif depth < 8:
                name = x.get(q("text", "style-name")) if tag == "span" else None
                inside(x, span_font(name, font) if name else font, into, depth + 1)
            if x.tail:
                into.append((font, "", x.tail))

    for region, part in regions or [(el, "C")]:
        for k, p in enumerate(p for p in region if xmlio.local(p.tag) == "p"):
            if k:
                parts[part].append((plain, "", "\n"))
            inside(p, plain, parts[part])
    return build(parts, base)


class Write:
    """The master pages of the sheets."""

    def __init__(self, wb: Workbook, text_props):
        self.wb, self.text_props = wb, text_props
        self.fonts: dict = {}  # a run's font -> its style's name

    def styles(self) -> str:
        return "".join(f'<style:style style:name="{name}" style:family="text">{self.text_props(font)}</style:style>'
                       for font, name in self.fonts.items())

    def _runs(self, runs: list, scale: float) -> str:
        paras = [""]
        for font, kind, text in runs:
            if kind == "G":
                self.wb.note(PICTURE)
                continue
            if scale != 1:
                font = replace(font, size=max(round(font.size * scale, 1), 1.0))
            name = self.fonts.setdefault(font, f"hf{len(self.fonts) + 1}")
            pieces = [_WRITE[kind]] if kind else [_said(x) for x in text.replace("\r", "").split("\n")]
            for k, piece in enumerate(pieces):
                if k:
                    paras.append("")
                if piece:
                    paras[-1] += f'<text:span text:style-name="{name}">{piece}</text:span>'
        return "".join(f"<text:p>{p}</text:p>" for p in paras)

    def master(self, i: int, page: Page) -> str:
        scale = _scale(page)
        out = {}
        for more, *names in _NAMES:
            for which, name in zip(("header", "footer"), names, strict=True):
                code = getattr(page, name)
                tag = f"style:{which}" + ("" if more == "header" else "-" + more)
                if code is None or more == "header" and not self.shown(page, which):
                    out[tag] = f'<{tag} style:display="false"/>'
                    continue
                parts = parse(code, self.wb.styles[0].font)
                out[tag] = f"<{tag}>" + "".join(f"<style:{region}>{self._runs(parts[part], scale)}</style:{region}>"
                                                for region, part in _PARTS.items()) + f"</{tag}>"
        order = [f"style:{which}{more}" for which in ("header", "footer") for more in ("", "-left", "-first")]
        return f'<style:master-page style:name="mp{i}" style:page-layout-name="pm{i}">{"".join(out[t] for t in order)}</style:master-page>'

    def height(self, page: Page, which: str) -> float:
        """About how high its text stands, in inches: the room it takes is centred in what is left otherwise."""
        base, best = self.wb.styles[0].font, 0.0
        for pre in ("", "even_", "first_"):
            for runs in parse(getattr(page, pre + which) or "", base).values():
                lines = [0.0]
                for font, _kind, text in runs:
                    lines[-1] = max(lines[-1], font.size)
                    lines += [font.size] * text.count("\n")
                best = max(best, sum(lines))
        return best * _scale(page) * 1.22 / 72

    @staticmethod
    def shown(page: Page, which: str) -> bool:
        return any(getattr(page, pre + which) for pre in ("", "even_", "first_"))


def _scale(page: Page) -> float:
    """Excel's shrink with the sheet unless told not to, OpenDocument's never do."""
    return page.scale / 100 if page.hf_scale and not page.fit else 1


def _said(text: str) -> str:
    text = xmlio.plain(text)
    return re.sub(r"(?<= ) +|^ +", lambda m: f'<text:s text:c="{len(m.group())}"/>', text).replace("\t", "<text:tab/>")
