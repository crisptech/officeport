"""Writes officeport's document model as an OpenDocument text (.odt, ODF 1.3), so a document read from Word or RTF
opens in LibreOffice or Word with the pages it had.

Every paragraph and run gets an automatic style holding its resolved properties (the model keeps them resolved), so
nothing depends on a style chain the other program would resolve its own way. Page setup, headers and footers go on
one master page per section; Word's header distance is the page margin and the rest of Word's top margin the
header's minimum height, so a tall header pushes the text down as Word's does. List labels are written as the text
they show. Sources: ODF 1.3 (OASIS), parts 1 (schema) and 2 (package).
"""

from __future__ import annotations

import io
import itertools
import re
import zipfile
from dataclasses import replace
from pathlib import Path
from xml.etree import ElementTree as ET

from . import borders, counting, drawn, shapes
from .common import sniff
from .model import (
    Cell,
    Document,
    Floating,
    Inline,
    Paragraph,
    Picture,
    Section,
    Table,
    heading_level,
    kept_link,
    spaced_styles,
    spaces,
)
from .numbering import Level, plan
from .odtdraw import Drawings

CHART_MIME = "application/vnd.oasis.opendocument.chart"
FORMULA_MIME = "application/vnd.oasis.opendocument.formula"
NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "config": "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
}
for _p, _u in NS.items():
    ET.register_namespace(_p, _u)


def q(name: str) -> str:
    prefix, local = name.split(":")
    return "{" + NS[prefix] + "}" + local


MIME = "application/vnd.oasis.opendocument.text"
_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_HIGHLIGHT = {"yellow": "FFFF00", "green": "00FF00", "cyan": "00FFFF", "magenta": "FF00FF", "blue": "0000FF",
              "red": "FF0000", "darkBlue": "000080", "darkCyan": "008080", "darkGreen": "008000",
              "darkMagenta": "800080", "darkRed": "800000", "darkYellow": "808000", "darkGray": "808080",
              "lightGray": "C0C0C0", "black": "000000", "white": "FFFFFF"}
# What isn't a line and its kind (the paired lines) is written as a double one
_BORDER_STYLE = {"single": "solid", "thick": "solid", "dotted": "dotted", "dashed": "dashed", "dashSmallGap": "dashed",
                 "dotDash": "dot-dash", "dotDotDash": "dot-dot-dash", "dashDotStroked": "dot-dash", "wave": "solid",
                 "threeDEmboss": "ridge", "threeDEngrave": "groove", "inset": "inset", "outset": "outset"}
_LEADER = {"dot": ".", "hyphen": "-", "underscore": "_", "middleDot": "·", "heavy": "_"}
_JC = {"left": "start", "right": "end", "center": "center", "both": "justify", "distribute": "justify",
       "start": "start", "end": "end"}


# The layout settings an OpenDocument text made from a Word document carries (config:config-item, as LibreOffice
# writes them for a document it imported from Word): Word's spacing, tab, numbering and object rules instead of
# Writer's own. TabsRelativeToIndent=false also tells officeport's reader that tab stops count from the margin.
WORD_LAYOUT = tuple((name, value) for name, value in (
    (n.split("=")[0], n.split("=")[1]) for n in ["AddParaTableSpacingAtStart=true", "UnbreakableNumberings=true", "AddVerticalFrameOffsets=true", "AddParaTableSpacing=false", "AlignTabStopPosition=true", "IsKernAsianPunctuation=false", "CharacterCompressionType=0", "DoNotJustifyLinesWithManualBreak=false", "DoNotMirrorRtlDrawObjs=true", "SmallCapsPercentage66=false", "DoNotCaptureDrawObjsOnPage=false", "UseFormerObjectPositioning=false", "AddFrameOffsets=false", "AddExternalLeading=true", "MsWordCompMinLineHeightByFly=false", "UseOldNumbering=false", "OutlineLevelYieldsNumbering=false", "DoNotResetParaAttrsForNumFont=false", "IgnoreFirstLineIndentInNumbering=false", "UseFormerLineSpacing=false", "AddParaSpacingToTableCells=true", "AddParaLineSpacingToTableCells=true", "UseFormerTextWrapping=false", "ConsiderTextWrapOnObjPos=true", "NoGapAfterNoteNumber=true", "TableRowKeep=true", "TabsRelativeToIndent=false", "IgnoreTabsAndBlanksForLineCalculation=true", "IgnoreHiddenCharsForLineCalculation=true", "TabAtLeftIndentForParagraphsInList=true", "ClipAsCharacterAnchoredWriterFlyFrames=false", "UnxForceZeroExtLeading=false", "UseOldPrinterMetrics=false", "MsWordCompTrailingBlanks=true", "MathBaselineAlignment=true", "InvertBorderSpacing=true", "CollapseEmptyCellPara=true", "TabOverflow=true", "ClippedPictures=true", "BackgroundParaOverDrawings=true", "TabOverMargin=false", "TabOverSpacing=true", "TreatSingleColumnBreakAsPageBreak=true", "SurroundTextWrapSmall=true", "ApplyParagraphMarkFormatToNumbering=true", "PropLineSpacingShrinksFirstLine=true", "SubtractFlysAnchoredAtFlys=false", "DisableOffPagePositioning=true", "ContinuousEndnotes=true", "HeaderSpacingBelowLastPara=true", "FrameAutowidthWithMorePara=true", "GutterAtTop=false", "FootnoteInColumnToPageEnd=true", "AutoFirstLineIndentDisregardLineSpace=true", "JustifyLinesWithShrinking=true", "NoNumberingShowFollowBy=true", "DropCapPunctuation=true", "UseVariableWidthNBSP=false", "ApplyTextAttrToEmptyLineAtEndOfParagraph=false", "ApplyParagraphMarkFormatToEmptyLineAtEndOfParagraph=true", "PaintHellOverHeaderFooter=true", "MinRowHeightInclBorder=true", "MsWordCompGridMetrics=true", "NoClippingWithWrapPolygon=true",
    "PrinterIndependentLayout=high-resolution"]))  # letters as wide as the font says, not as the printer rounds them


# What differs for a document that lays out as Word did before 2013 (compatibility modes 11 to 14; the same five in every
# file LibreOffice makes from such documents, and in none it makes from later ones): above all no line is justified by
# squeezing its spaces.
BEFORE_2013 = {"JustifyLinesWithShrinking": "false", "TabOverMargin": "true", "AddFrameOffsets": "true",
               "MsWordCompMinLineHeightByFly": "true", "DoNotCaptureDrawObjsOnPage": "true"}


def pt(value: float) -> str:
    return f"{value:.2f}".rstrip("0").rstrip(".") + "pt"


def hexcolor(value: str | None) -> str | None:
    if not value or len(value) != 6 or not all(c in "0123456789abcdefABCDEF" for c in value):
        return None
    return "#" + value.upper()


def border_value(b) -> str | None:
    if not b:
        return None
    style, width, _space, col = b
    if style in ("none", "nil", None) or not width:
        return "none"
    return f"{pt(borders.width(b))} {_BORDER_STYLE.get(style, 'double')} {hexcolor(col) or '#000000'}"


class Styles:
    """Automatic styles, made once per distinct set of properties, under one prefix (content.xml and styles.xml
    each have their own)."""

    def __init__(self, prefix: str):
        self.prefix = prefix
        self.made: dict = {}
        self.root = ET.Element(q("office:automatic-styles"))

    def get(self, family: str, props: dict, extra: dict | None = None) -> str:
        """props: {element name: {attribute: value}}; extra: attributes of style:style itself."""
        key = (family, tuple(sorted((k, tuple(sorted(v.items()))) for k, v in props.items())),
               tuple(sorted((extra or {}).items())))
        name = self.made.get(key)
        if name is None:
            name = f"{self.prefix}{family[0].upper()}{len(self.made) + 1}"
            self.made[key] = name
            el = ET.SubElement(self.root, q("style:style"), {q("style:name"): name, q("style:family"): family})
            for k, v in (extra or {}).items():
                el.set(q(k), v)
            for tag, attrs in props.items():
                child = ET.SubElement(el, q(tag))
                for k, v in attrs.items():
                    if k == "#tabs":
                        stops = ET.SubElement(child, q("style:tab-stops"))
                        for stop in v:
                            ET.SubElement(stops, q("style:tab-stop"), dict(stop))
                    elif k == "#columns":
                        child.append(v)
                    else:
                        child.set(q(k), v)
        return name


def text_props(rp: dict, fonts: set) -> dict:
    a: dict = {}
    for key, attr in (("font_ascii", "style:font-name"), ("font_eastAsia", "style:font-name-asian"),
                      ("font_cs", "style:font-name-complex")):
        face = rp.get(key) or (rp.get("font_hAnsi") if key == "font_ascii" else None)
        if face:
            a[attr] = face
            fonts.add(face)
    if rp.get("sz"):
        a["fo:font-size"] = a["style:font-size-asian"] = pt(rp["sz"])
    if rp.get("szCs"):
        a["style:font-size-complex"] = pt(rp["szCs"])
    if "b" in rp:
        a["fo:font-weight"] = a["style:font-weight-asian"] = "bold" if rp["b"] else "normal"
    if "bCs" in rp:
        a["style:font-weight-complex"] = "bold" if rp["bCs"] else "normal"
    if "i" in rp:
        a["fo:font-style"] = a["style:font-style-asian"] = "italic" if rp["i"] else "normal"
    if "iCs" in rp:
        a["style:font-style-complex"] = "italic" if rp["iCs"] else "normal"
    color = hexcolor(rp.get("color"))
    if color:
        a["fo:color"] = color
    if rp.get("u"):
        a.update({"style:text-underline-style": "solid", "style:text-underline-width": "auto",
                  "style:text-underline-color": "font-color"})
    if rp.get("strike") or rp.get("dstrike"):
        a["style:text-line-through-style"] = "solid"
        if rp.get("dstrike"):
            a["style:text-line-through-type"] = "double"
    if rp.get("vert") in ("superscript", "subscript"):
        a["style:text-position"] = ("super" if rp["vert"] == "superscript" else "sub") + " 58%"
    elif rp.get("position") and rp.get("sz"):
        a["style:text-position"] = f"{rp['position'] / rp['sz'] * 100:.0f}% 100%"
    if rp.get("caps"):
        a["fo:text-transform"] = "uppercase"
    if rp.get("smallCaps"):
        a["fo:font-variant"] = "small-caps"
    if rp.get("spacing"):
        a["fo:letter-spacing"] = pt(rp["spacing"])
    if rp.get("scale") and rp["scale"] != 100:
        a["style:text-scale"] = f"{int(rp['scale'])}%"
    if rp.get("vanish"):
        a["text:display"] = "none"
    if rp.get("kern") and (rp.get("sz") or 10.0) >= rp["kern"]:  # Word kerns text from that size up
        a["style:letter-kerning"] = "true"
    back = hexcolor(_HIGHLIGHT.get(rp.get("highlight") or "", "")) or hexcolor(rp.get("shd"))
    if back:
        a["fo:background-color"] = back
    return a


# What a run that doesn't set a property has in Word (and in officeport's layout): a span in ODF inherits its
# paragraph's text properties instead, which here are the paragraph mark's, so a span names these when the mark sets
# them and the run doesn't.
NEUTRAL = {
    "style:font-name": "Times New Roman", "style:font-name-asian": "Times New Roman",
    "style:font-name-complex": "Times New Roman", "fo:font-size": "10pt", "style:font-size-asian": "10pt",
    "style:font-size-complex": "10pt", "fo:font-weight": "normal", "style:font-weight-asian": "normal",
    "style:font-weight-complex": "normal", "fo:font-style": "normal", "style:font-style-asian": "normal",
    "style:font-style-complex": "normal", "fo:color": None, "style:text-underline-style": "none",
    "style:text-underline-width": None, "style:text-underline-color": None, "style:text-line-through-style": "none",
    "style:text-line-through-type": None, "style:text-position": "0% 100%", "fo:text-transform": "none",
    "fo:font-variant": "normal", "fo:letter-spacing": "normal", "style:text-scale": "100%", "text:display": "true",
    "style:letter-kerning": "false", "fo:background-color": "transparent",
}


def para_props(pp: dict, label: Inline | None, space: tuple) -> dict:
    a: dict = {}
    for key, attr in (("ind_left", "fo:margin-left"), ("ind_right", "fo:margin-right"), ("ind_first", "fo:text-indent")):
        a[attr] = pt(pp.get(key, 0.0) or 0.0)
    a["fo:margin-top"], a["fo:margin-bottom"] = pt(space[0]), pt(space[1])
    line, rule = pp.get("line"), pp.get("line_rule") or "auto"
    if line:
        if rule == "exact":
            a["fo:line-height"] = pt(line / 20)
        elif rule == "atLeast":
            a["style:line-height-at-least"] = pt(line / 20)
        else:
            a["fo:line-height"] = f"{line / 240 * 100:.0f}%"
    jc = _JC.get(pp.get("jc") or "left", "start")
    if pp.get("bidi") and jc in ("start", "end"):  # LibreOffice takes them for the page's left and right
        jc = "end" if jc == "start" else "start"
    a["fo:text-align"] = jc
    if pp.get("keepNext"):
        a["fo:keep-with-next"] = "always"
    if pp.get("keepLines"):
        a["fo:keep-together"] = "always"
    widows = "2" if pp.get("widowControl", True) else "0"
    a["fo:widows"] = a["fo:orphans"] = widows
    if pp.get("pageBreakBefore"):
        a["fo:break-before"] = "page"
    # room between East Asian text and Latin letters or digits: on unless the paragraph turns it off (Word 17.3.1.2)
    a["style:punctuation-wrap"] = "hanging" if pp.get("overflowPunct", True) else "simple"
    a["style:text-autospace"] = "ideograph-alpha" if pp.get("autoSpaceDE", True) or pp.get("autoSpaceDN", True) else "none"
    if pp.get("contextualSpacing"):
        a["style:contextual-spacing"] = "true"
    if "bidi" in pp:
        a["style:writing-mode"] = "rl-tb" if pp["bidi"] else "lr-tb"
    if pp.get("snapToGrid") is False:
        a["style:snap-to-layout-grid"] = "false"
    if pp.get("no_line_numbers"):
        a["text:number-lines"] = "false"
    shd = hexcolor(pp.get("shd"))
    if shd:
        a["fo:background-color"] = shd
    for edge, b in (pp.get("borders") or {}).items():
        if edge in ("top", "bottom", "left", "right"):
            value = border_value(b)
            if value:
                a["fo:border-" + edge] = value
                a["fo:padding-" + edge] = pt(b[2] or 0.0)
    stops = []
    # a stop cleared at its position (w:tab w:val="clear" over one a style brings) is not one
    cleared = {round(pos, 1) for pos, kind, _l in pp.get("tabs") or () if kind == "clear"}
    for pos, kind, leader in pp.get("tabs") or ():
        if kind in ("clear", "bar") or round(pos, 1) in cleared:
            continue
        stop = {q("style:position"): pt(pos)}
        if kind in ("right", "end"):
            stop[q("style:type")] = "right"
        elif kind == "center":
            stop[q("style:type")] = "center"
        elif kind == "decimal":
            stop[q("style:type")] = "char"
            stop[q("style:char")] = "."
        if leader in _LEADER:
            stop[q("style:leader-style")] = "dotted" if leader in ("dot", "middleDot") else "solid"
            stop[q("style:leader-text")] = _LEADER[leader]
        stops.append(stop)
    if label is not None and isinstance(label.data, tuple) and label.data[0] == "tab" and (pp.get("ind_first") or 0) < 0:
        at = pp.get("ind_left", 0.0) or 0.0
        if not any(abs(float(s[q("style:position")][:-2]) - at) < 0.5 for s in stops):
            stops.append({q("style:position"): pt(at)})
            stops.sort(key=lambda s: float(s[q("style:position")][:-2]))
    if stops:
        a["#tabs"] = tuple(tuple(s.items()) for s in stops)
    return a


LINK_STYLE = "Link"


_LEVEL = re.compile(r"([^%]*)(%[1-9](?:\.%[1-9])*)([^%]*)")  # what an OpenDocument level can say
_NUM_FORMAT = {"decimal": "1", "upperRoman": "I", "lowerRoman": "i", "upperLetter": "A", "lowerLetter": "a",
               **counting.ODF}


def sayable(levels: dict, level: int) -> bool:
    """Whether an OpenDocument list level can show this one: the counters of levels in a row down to its own, with
    dots between them, each in its own level's format, and text before and after."""
    own = levels[level]
    m = _LEVEL.fullmatch(own.text)
    if m is None or own.fmt not in _NUM_FORMAT:
        return False
    at = [int(x) - 1 for x in re.findall("%([1-9])", m[2])]
    if at != list(range(level - len(at) + 1, level + 1)):
        return False
    return all(k in levels and levels[k].fmt in _NUM_FORMAT and (not own.legal or k == level or levels[k].fmt == "decimal")
               for k in at)


class Writer:
    def __init__(self, doc: Document, source: str | Path | None):
        self.doc = doc
        self.source = source
        self.pkg = None
        self.fonts: set = set()
        self.pictures: dict = {}  # part -> (href, media type, bytes)
        self.links = 0
        self.headings: set = set()  # the levels used
        # the paragraphs whose label a list gives; a list goes on under any list style, so a level's look may change
        self.counting = plan(doc.blocks, sayable, one_look=False, formats=_NUM_FORMAT)
        self.list_ids: dict = {}  # a list's number -> the first text:list written of it
        self.spaced = spaced_styles(doc)  # the other styles named
        self.room = 468.0  # the width of the text where a table is being written
        self.notes = 0
        self.frames = 0
        self.setter = None  # what measures equations, once there is one
        self.content = Styles("P")
        self.master_styles = Styles("M")
        self.unsupported: dict = {}
        self.lines_on = self.lines_off = False  # whether the section being written has numbered lines, or leaves them out
        self.list_styles: dict = {}
        self.mark_text: dict = {}  # the text properties of the paragraph being written (its mark's)
        self.drawings = Drawings(self)
        self.pending: str | None = None  # a page or column break that ended the last paragraph: the next block's

    # --- pieces ------------------------------------------------------------------------------------

    def picture(self, part: str | None) -> str | None:
        if not part:
            return None
        if part not in self.pictures:
            data = None
            try:
                if part in self.doc.pictures:
                    data = self.doc.pictures[part]
                elif self.source is not None and zipfile.is_zipfile(self.source):
                    from .package import Package
                    if self.pkg is None:
                        self.pkg = Package(self.source)
                    data = self.pkg.read(part)
            except Exception:  # noqa: BLE001 - a picture that can't be read stays an empty frame
                data = None
            if data is None:
                self.pictures[part] = None
            else:
                ext, mime = sniff(data, part)
                self.pictures[part] = (f"Pictures/{len(self.pictures) + 1:04d}.{ext}", mime, data)
        found = self.pictures[part]
        return found[0] if found else None

    def note_count(self, what: str) -> None:
        self.unsupported[what] = self.unsupported.get(what, 0) + 1

    @staticmethod
    def put_text(parent, text: str) -> None:
        """Text with ODF's white space rules kept: runs of spaces as text:s."""
        text = _BAD_XML.sub("", text)
        for k, piece in enumerate(re.split(r"( {2,})", text)):
            if not piece:
                continue
            if k % 2 == 1:
                plain = 0 if Writer.at_start(parent) else 1  # a plain space there would be dropped
                Writer.append_text(parent, " " * plain)
                ET.SubElement(parent, q("text:s"), {q("text:c"): str(len(piece) - plain)})
            else:
                if piece.startswith(" ") and Writer.at_start(parent):
                    ET.SubElement(parent, q("text:s"))
                    piece = piece[1:]
                Writer.append_text(parent, piece)

    @staticmethod
    def at_start(parent) -> bool:
        """No plain text right before this point in the element: a space here would be dropped by an ODF reader
        (the start of an element, or right after a field, tab, note or frame), so it is written as text:s."""
        before = parent[-1].tail if len(parent) else parent.text
        return not before

    @staticmethod
    def append_text(parent, text: str) -> None:
        if len(parent):
            parent[-1].tail = (parent[-1].tail or "") + text
        else:
            parent.text = (parent.text or "") + text

    # --- blocks ------------------------------------------------------------------------------------

    def blocks(self, parent, blocks: list, styles: Styles, first_extra: dict | None = None,
               cell: bool = False, start: int = 0, end: int | None = None) -> None:
        """Writes some blocks, or those from `start` up to `end` (their spacing depends on the ones next to them)."""
        wrote = False
        for k, block in list(enumerate(blocks))[start:end]:
            extra = first_extra if not wrote else None
            if isinstance(block, Paragraph):
                self.paragraph(parent, block, styles, spaces(self.doc, blocks, k, cell), extra)
                wrote = True
            elif isinstance(block, Table):
                self.table(parent, block, styles, extra)
                wrote = True
            else:
                self.note_count("a block kind the ODT writer does not write")
        if not wrote:
            ET.SubElement(parent, q("text:p"))

    def paragraph(self, parent, para: Paragraph, styles: Styles, space: tuple, extra: dict | None = None) -> None:
        pp = para.pp
        if any(i.kind == "math" for i in para.items):
            from .maths import alone

            side = alone(para.items)
            pp = {**pp, "jc": side} if side else pp
        saved_mark = self.mark_text  # a paragraph inside this one (a note, a frame) gives it back
        pieces: list[list] = [[]]
        breaks: list[str | None] = [None]
        for item in para.items:
            if item.kind == "br" and item.data in ("page", "column"):
                pieces.append([])
                breaks.append(item.data)
            else:
                pieces[-1].append(item)
        if len(pieces) > 1 and not pieces[-1] and self.doc.compat >= 15:
            # A break at the end of a paragraph: the paragraph mark stays on its page (Word 2013 and later; before, it
            # stood as an empty line on the new one), the next block starts the new one.
            pieces.pop()
            trailing = breaks.pop()
        else:
            trailing = None
        # A break at the start of a paragraph: Word lets it hang at the foot of a full page, where an empty line of its own
        # would make one more page. Kept when it is all its page has, shows something or counts as a numbered line. The
        # paragraph's number stands with its text on the new page.
        led = int(len(pieces) > 1 and not pieces[0])
        first = int(led and not extra and not self.pending and not (self.lines_on and styles is self.content)
                    and not pp.get("borders") and not pp.get("shd"))
        for n, (items, brk) in enumerate(zip(pieces[first:], breaks[first:]), first):
            props = para_props(pp, para.label if n == led else None, space)
            if n == 0 and self.pending:
                props["fo:break-before"] = self.pending
                self.pending = None
            if n > 0:
                props.pop("fo:break-before", None)
                props["fo:break-before"] = brk
                props["fo:margin-top"] = "0pt"
                if n != led:
                    props["fo:text-indent"] = pt(pp.get("ind_first", 0.0) or 0.0) if para.label is None else "0pt"
            if self.lines_off and styles is self.content:  # a section of a numbered document that Word does not number
                props["text:number-lines"] = "false"
            if n + 1 < len(pieces):
                props["fo:margin-bottom"] = "0pt"
            self.mark_text = text_props(para.mark_rp, self.fonts)
            about = dict(extra or {}) if n == first else {}
            heading = heading_level(self.doc, para)
            if heading:
                self.headings.add(heading)
                about["style:parent-style-name"] = f"Heading_20_{heading}"
            elif pp.get("pStyle") in self.spaced:
                about["style:parent-style-name"] = f"Text_20_{self.spaced[pp['pStyle']][0]}"
            style = styles.get("paragraph", {"style:paragraph-properties": props,
                                             "style:text-properties": self.mark_text}, about)
            holder = parent
            if n == led and para.label is not None and para.label.text:
                holder = self.list_holder(parent, para, styles)
            if heading:
                p = ET.SubElement(holder, q("text:h"), {q("text:style-name"): style,
                                                        q("text:outline-level"): str(heading)})
            else:
                p = ET.SubElement(holder, q("text:p"), {q("text:style-name"): style})
            if n == first:
                for name in dict.fromkeys(para.anchors):
                    ET.SubElement(p, q("text:bookmark"), {q("text:name"): _BAD_XML.sub("", name)})
            for link, group in itertools.groupby(items, key=lambda item: kept_link(item.link)):
                self.inlines(self.link(p, link) if link else p, group, styles)
        if trailing:
            self.pending = trailing
        self.mark_text = saved_mark

    @staticmethod
    def list_level(el, said: Level, k: int):
        before, counters, after = _LEVEL.fullmatch(said.text).groups()
        lvl = ET.SubElement(el, q("text:list-level-style-number"), {
            q("text:level"): str(k + 1), q("style:num-format"): _NUM_FORMAT[said.fmt],
            q("text:start-value"): str(said.start)})
        if said.fmt.endswith("Letter"):  # aa, bb after z, as Word counts, not aa, ab
            lvl.set(q("style:num-letter-sync"), "true")
        if before:
            lvl.set(q("style:num-prefix"), _BAD_XML.sub("", before))
        if after:
            lvl.set(q("style:num-suffix"), _BAD_XML.sub("", after))
        if "." in counters:
            lvl.set(q("text:display-levels"), str(counters.count(".") + 1))
        return lvl

    def list_holder(self, parent, para: Paragraph, styles: Styles):
        """A list for one paragraph, nested to its level, whose list style shows the paragraph's label as Word
        numbered it: a bullet character as a bullet, any other label as the number's prefix with no number of its own
        (ODF style:num-format=""), so the label text, font and the tab after it come out as they were."""
        label = para.label
        counted = self.counting.get(id(para))
        level = (counted[1] if counted else min(max(int(para.pp.get("ilvl") or 0), 0), 9)) + 1
        suffix, jc = label.data if isinstance(label.data, tuple) and len(label.data) == 2 else ("tab", "left")
        rp = label.rp or para.mark_rp
        text = text_props(rp, self.fonts)
        at = para.pp.get("ind_left", 0.0) or 0.0
        key = ("list", counted[0].number) if counted else (label.text,)
        key = (*key, level, suffix, jc, tuple(sorted(text.items())), round(at, 2),
               round(para.pp.get("ind_first", 0.0) or 0.0, 2), styles.prefix)
        name = self.list_styles.get(key)
        if name is None:
            name = f"{styles.prefix}L{len(self.list_styles) + 1}"
            self.list_styles[key] = name
            el = ET.SubElement(styles.root, q("text:list-style"), {q("style:name"): name})
            if counted:
                lvl = None
                for k, said in sorted(counted[0].levels.items()):
                    if sayable(counted[0].levels, k):
                        made = self.list_level(el, said, k)
                        lvl = made if k == level - 1 else lvl
            elif len(label.text) == 1:
                lvl = ET.SubElement(el, q("text:list-level-style-bullet"), {q("text:level"): str(level),
                                                                           q("text:bullet-char"): label.text})
            else:
                lvl = ET.SubElement(el, q("text:list-level-style-number"), {
                    q("text:level"): str(level), q("style:num-format"): "",
                    q("style:num-prefix"): _BAD_XML.sub("", label.text)})
            props = ET.SubElement(lvl, q("style:list-level-properties"), {
                q("text:list-level-position-and-space-mode"): "label-alignment",
                q("fo:text-align"): {"right": "end", "center": "center"}.get(jc, "start")})
            ET.SubElement(props, q("style:list-level-label-alignment"), {
                q("text:label-followed-by"): {"tab": "listtab", "space": "space"}.get(suffix, "nothing"),
                q("text:list-tab-stop-position"): pt(at), q("fo:text-indent"): pt(para.pp.get("ind_first", 0.0) or 0.0),
                q("fo:margin-left"): pt(at)})
            if text:
                ET.SubElement(lvl, q("style:text-properties"), {q(k): v for k, v in text.items()})
        holder = ET.SubElement(parent, q("text:list"), {q("text:style-name"): name})
        if counted:
            first = self.list_ids.get(counted[0].number)
            if first is None:
                self.list_ids[counted[0].number] = f"list{counted[0].number}"
                holder.set("{http://www.w3.org/XML/1998/namespace}id", f"list{counted[0].number}")
            else:
                holder.set(q("text:continue-list"), first)
        item = ET.SubElement(holder, q("text:list-item"))
        for _ in range(level - 1):
            item = ET.SubElement(ET.SubElement(item, q("text:list")), q("text:list-item"))
        return item

    def span(self, parent, rp: dict | None, styles: Styles):
        props = text_props(rp or {}, self.fonts)
        for key in self.mark_text:
            if key not in props:
                if key == "fo:color":
                    props["style:use-window-font-color"] = "true"
                elif NEUTRAL.get(key):
                    props[key] = NEUTRAL[key]
        if not props:
            return parent
        name = styles.get("text", {"style:text-properties": props})
        return ET.SubElement(parent, q("text:span"), {q("text:style-name"): name})

    def link(self, p, address: str):
        """A hyperlink; its look stays that of its text (LibreOffice makes one without a style blue)."""
        if not address.startswith(("#", "/")) and not re.match(r"[A-Za-z][A-Za-z0-9+.-]*:", address):
            address = "../" + address.replace("\\", "/")  # beside the document, seen from inside the package
        self.links += 1
        return ET.SubElement(p, q("text:a"), {
            q("xlink:type"): "simple", q("xlink:href"): _BAD_XML.sub("", address), q("text:style-name"): LINK_STYLE,
            q("text:visited-style-name"): LINK_STYLE})

    def inlines(self, p, items, styles: Styles) -> None:
        current = None
        current_rp = None
        for item in items:
            if item.kind in ("t", "tab", "br", "page", "pages"):
                if current is None or item.rp is not current_rp and item.rp != current_rp:
                    current = self.span(p, item.rp, styles)
                    current_rp = item.rp
                if item.kind == "t":
                    self.put_text(current, item.text)
                elif item.kind == "tab":
                    ET.SubElement(current, q("text:tab"))
                elif item.kind == "br":
                    ET.SubElement(current, q("text:line-break"))
                elif item.kind == "page":
                    el = ET.SubElement(current, q("text:page-number"), {q("text:select-page"): "current"})
                    if item.data in _NUM_FORMAT:
                        el.set(q("style:num-format"), _NUM_FORMAT[item.data])
                    el.text = item.text or "1"
                else:
                    el = ET.SubElement(current, q("text:page-count"))
                    el.text = item.text or "1"
                continue
            current = None
            if item.kind == "fn":
                self.footnote(p, item, styles)
            elif item.kind == "math":
                self.equation(p, item, styles)
            elif item.kind == "img" and isinstance(item.data, Picture):
                self.inline_picture(p, item.data, styles)
            elif item.kind == "anchor" and isinstance(item.data, Floating):
                self.floating(p, item.data, styles)
            else:
                self.note_count(f"inline {item.kind} not written")

    def footnote(self, p, item: Inline, styles: Styles) -> None:
        self.notes += 1
        holder = self.span(p, item.rp, styles)
        note = ET.SubElement(holder, q("text:note"), {q("text:id"): f"ftn{self.notes}", q("text:note-class"): "footnote"})
        cite = ET.SubElement(note, q("text:note-citation"))
        cite.text = _BAD_XML.sub("", item.text)
        if item.data in self.doc.own_marks:
            cite.set(q("text:label"), cite.text)  # a mark of its own: not counted with the others
        body = ET.SubElement(note, q("text:note-body"))
        blocks = self.doc.footnotes.get(item.data) or []
        blocks = self.without_label(blocks, item.text)
        self.blocks(body, blocks, styles)

    @staticmethod
    def without_label(blocks: list, label: str) -> list:
        """A Word note's text starts with its own mark (w:footnoteRef); ODF puts the citation there itself."""
        if not blocks or not isinstance(blocks[0], Paragraph) or not label:
            return blocks
        first = blocks[0]
        items = list(first.items)
        for k, it in enumerate(items):
            if it.kind != "t" or not it.text:
                continue
            if it.text.startswith(label):
                rest = it.text[len(label):]
                items[k] = Inline("t", rest, it.rp, it.data, it.link)
                if not rest:
                    del items[k]
                return [Paragraph(first.pp, items, first.mark_rp, first.label, first.section, first.anchors), *blocks[1:]]
            break
        return blocks

    def equation(self, p, item: Inline, styles: Styles) -> None:
        """An equation: a formula document in the line, as high above the baseline as it reaches."""
        from . import maths

        if self.setter is None:
            from .fonts import FontBook

            self.setter = maths.setter(FontBook(self.doc.font_table))
        size = (item.rp or {}).get("sz") or 10.0
        box = self.setter.set(item.data, size)
        self.frames += 1
        folder = f"Object {len(self.drawings.objects) + 1}"
        self.drawings.objects[folder], self.drawings.formulas[folder] = maths.formula(item.data, size)
        look = styles.get("graphic", {"style:graphic-properties": {"style:vertical-pos": "from-top", "style:vertical-rel": "baseline", "fo:margin": "0pt", "fo:padding": "0pt",
                                                                   "fo:border": "none"}}, {"style:parent-style-name": "Formula"})
        frame = ET.SubElement(p, q("draw:frame"), {q(k): v for k, v in {
            "draw:style-name": look, "draw:name": f"Equation {self.frames}", "text:anchor-type": "as-char", "draw:z-index": "0", "svg:y": pt(-box.up),
            "svg:width": pt(max(box.width, 1.0)), "svg:height": pt(max(box.up + box.down, 1.0))}.items()})
        ET.SubElement(frame, q("draw:object"), {q("xlink:href"): "./" + folder, q("xlink:type"): "simple", q("xlink:show"): "embed", q("xlink:actuate"): "onLoad"})
        self.drawings.pictures[f"ObjectReplacements/{folder}"] = maths.svg(self.setter.set(item.data, size, (item.rp or {}).get("color")))
        ET.SubElement(frame, q("draw:image"), {q("xlink:href"): f"./ObjectReplacements/{folder}", q("xlink:type"): "simple", q("xlink:show"): "embed", q("xlink:actuate"): "onLoad"})
        ET.SubElement(frame, q("svg:desc")).text = item.text

    def inline_picture(self, p, pic: Picture, styles: Styles) -> None:
        self.frames += 1
        placed = {"style:wrap": "none", "style:vertical-pos": "top", "style:vertical-rel": "baseline"}
        attrs = {"draw:name": f"Picture {self.frames}", "text:anchor-type": "as-char", "draw:z-index": "0"}
        what, w, h, x, y = pic, pic.width, pic.height, 0.0, 0.0
        one = drawn.alone(pic)
        if one is not None:
            what, x, y = one
            w, h = what.width, what.height
        room = (x, y, pic.width - x - w, pic.height - y - h)
        if one is not None and what.turn:  # ODF gives a turned object the room of the box round it
            wide, tall = shapes.around(w, h, what.turn)
            room = tuple(v - (tall - h if k % 2 else wide - w) / 2 for k, v in enumerate(room))
        elif pic.kind == "group" and one is None and pic.chart and not any(m.turn for m in pic.chart):
            left, top = min(m.h_off for m in pic.chart), min(m.v_off for m in pic.chart)
            room = (left, top, pic.width - max(m.h_off + m.width for m in pic.chart), pic.height - max(m.v_off + m.height for m in pic.chart))
        if isinstance(pic.chart, shapes.Shape):
            room = pic.chart.pad
        for side, value in zip(("left", "top", "right", "bottom"), room, strict=True):
            if value > 0.01:
                placed["fo:margin-" + side] = pt(value)
        if not self.drawings.write(p, what, w, h, 0.0, 0.0, placed, attrs, styles):
            if pic.kind != "picture" or pic.part:
                self.note_count(f"{pic.kind} kept as an empty frame")
            self.empty_frame(p, pic.width, pic.height, placed, attrs, styles)

    def empty_frame(self, p, w: float, h: float, placed: dict, attrs: dict, styles: Styles, f: Floating | None = None) -> None:
        """A frame with nothing in it but an object's text, where the object itself can't be drawn."""
        style = styles.get("graphic", {"style:graphic-properties": {"fo:padding": "0pt", "fo:border": "none", **placed}},
                           {"style:parent-style-name": "Frame"})
        frame = ET.SubElement(p, q("draw:frame"), {
            q("draw:style-name"): style, **{q(k): v for k, v in attrs.items()}, q("svg:width"): pt(max(w, 0.1)), q("svg:height"): pt(max(h, 0.1))})
        box = ET.SubElement(frame, q("draw:text-box"))
        if f is not None and f.blocks:
            self.blocks(box, f.blocks, styles)

    def floating(self, p, f: Floating, styles: Styles) -> None:
        self.frames += 1
        h_rel = {"page": "page", "margin": "page-content", "leftMargin": "page-start-margin",
                 "rightMargin": "page-end-margin", "character": "char"}.get(f.h_rel, "paragraph")
        v_rel = {"page": "page", "margin": "page-content", "topMargin": "page", "line": "line",
                 "paragraph": "paragraph"}.get(f.v_rel, "paragraph")
        g = {"style:horizontal-rel": h_rel, "style:vertical-rel": v_rel}
        x = y = 0.0
        if f.h_align in ("left", "center", "right", "inside", "outside"):
            g["style:horizontal-pos"] = f.h_align
        else:
            g["style:horizontal-pos"], x = "from-left", f.h_off
        if f.v_align in ("top", "center", "bottom"):
            g["style:vertical-pos"] = {"center": "middle"}.get(f.v_align, f.v_align)
        else:
            g["style:vertical-pos"], y = "from-top", f.v_off
        if f.behind:
            g["style:wrap"], g["style:run-through"] = "run-through", "background"
        elif f.wrap == "none":
            g["style:wrap"], g["style:run-through"] = "run-through", "foreground"
        elif f.wrap == "topAndBottom":
            g["style:wrap"] = "none"
        else:
            g["style:wrap"] = {"left": "left", "right": "right", "largest": "biggest"}.get(f.sides, "parallel")
        g["fo:margin-top"], g["fo:margin-bottom"] = pt(f.dist[0]), pt(f.dist[1])
        g["fo:margin-left"], g["fo:margin-right"] = pt(f.apart[0]), pt(f.apart[1])
        attrs = {"draw:name": f"Frame {self.frames}", "text:anchor-type": "paragraph", "draw:z-index": str(self.frames)}
        if not self.drawings.write(p, f, f.width, f.height, x, y, g, attrs, styles):
            if f.kind not in ("textbox", "box", "table") and not f.blocks:
                self.note_count(f"floating {f.kind} kept as an empty frame")
            self.empty_frame(p, f.width, f.height, g, {**attrs, "svg:x": pt(x), "svg:y": pt(y)}, styles, f)

    def table(self, parent, t: Table, styles: Styles, extra: dict | None = None) -> None:
        grid = [max(w, 0.1) for w in t.grid] or [max(sum(c.width for c in r.cells), 1.0) for r in t.rows[:1]] or [72.0]
        total = sum(grid)
        props = {"style:width": pt(total)}
        if t.rtl:  # LibreOffice places it by the page's sides, not by the side its rows start at
            props["style:writing-mode"] = "rl-tb"
            start = 0.0 if t.align in ("center", "right") else t.indent - (0 if self.doc.compat >= 15 else t.margins.get("left", 5.4))
            if t.align == "center":
                props["table:align"] = "center"
            elif t.align == "right" or start:
                props["table:align"] = "left"
                props["fo:margin-left"] = pt(t.indent if t.align == "right" else self.room - start - total)
            else:
                props["table:align"] = "right"
        elif t.align in ("center", "right"):
            props["table:align"] = t.align
        else:
            x0 = t.indent if self.doc.compat >= 15 else t.indent - t.margins.get("left", 5.4)
            props["table:align"] = "left"
            props["fo:margin-left"] = pt(x0)
        if self.pending:
            props["fo:break-before"] = self.pending
            self.pending = None
        tstyle = styles.get("table", {"style:table-properties": props}, extra)
        tab = ET.SubElement(parent, q("table:table"), {q("table:style-name"): tstyle})
        for w in grid:
            cs = styles.get("table-column", {"style:table-column-properties": {"style:column-width": pt(w)}})
            ET.SubElement(tab, q("table:table-column"), {q("table:style-name"): cs})
        edges = [0.0]
        for w in grid:
            edges.append(edges[-1] + w)

        def column_at(x: float) -> int:
            return min(range(len(edges)), key=lambda k: abs(edges[k] - x))

        count = len(t.rows)
        header_holder = None
        for r, row in enumerate(t.rows):
            if row.header and r == len([x for x in t.rows[:r] if x.header]):
                if header_holder is None:
                    header_holder = ET.SubElement(tab, q("table:table-header-rows"))
                holder = header_holder
            else:
                holder = tab
            rprops = {}
            if row.height:
                rprops["style:row-height" if row.exact else "style:min-row-height"] = pt(row.height)
            if row.cant_split:
                rprops["fo:keep-together"] = "always"
            rs = styles.get("table-row", {"style:table-row-properties": rprops}) if rprops else None
            tr = ET.SubElement(holder, q("table:table-row"), {q("table:style-name"): rs} if rs else {})
            col = column_at(row.before) if row.before else 0
            if col > 0:
                cell = ET.SubElement(tr, q("table:table-cell"), {q("table:number-columns-spanned"): str(col)} if col > 1 else {})
                ET.SubElement(cell, q("text:p"))
                for _ in range(col - 1):
                    ET.SubElement(tr, q("table:covered-table-cell"))
            cx = row.before
            for c, cell in enumerate(row.cells):
                span = max(1, min(cell.span, len(grid) - col)) if col < len(grid) else 1
                if col >= len(grid):
                    break
                if cell.vmerge == "continue":
                    for _ in range(span):
                        ET.SubElement(tr, q("table:covered-table-cell"))
                    col += span
                    cx += cell.width
                    continue
                attrs = {q("table:style-name"): self.cell_style(t, r, c, row.cells, cell, count, styles)}
                if span > 1:
                    attrs[q("table:number-columns-spanned")] = str(span)
                if cell.vmerge == "restart":
                    down = self.merged_rows(t, r, cx)
                    if down > 1:
                        attrs[q("table:number-rows-spanned")] = str(down)
                el = ET.SubElement(tr, q("table:table-cell"), attrs)
                room, self.room = self.room, cell.width
                self.blocks(el, cell.blocks, styles, cell=True)
                self.room = room
                for _ in range(span - 1):
                    ET.SubElement(tr, q("table:covered-table-cell"))
                col += span
                cx += cell.width
            while col < len(grid):
                el = ET.SubElement(tr, q("table:table-cell"))
                ET.SubElement(el, q("text:p"))
                col += 1

    @staticmethod
    def merged_rows(t: Table, r: int, x: float) -> int:
        count = 1
        for row in t.rows[r + 1:]:
            cx = row.before
            found = False
            for cell in row.cells:
                if abs(cx - x) < 0.5 and cell.vmerge == "continue":
                    found = True
                    break
                cx += cell.width
            if not found:
                break
            count += 1
        return count

    def cell_style(self, t: Table, r: int, c: int, cells: list, cell: Cell, count: int, styles: Styles) -> str:
        props: dict = {}
        margins = {**t.margins, **cell.margins}
        for edge in ("top", "bottom", "left", "right"):
            outer = (edge == "top" and r == 0) or (edge == "bottom" and r == count - 1) \
                or (edge == "left" and c == 0) or (edge == "right" and c == len(cells) - 1)
            inherited = t.borders.get(edge if outer else ("insideH" if edge in ("top", "bottom") else "insideV"))
            value = border_value(cell.borders.get(edge, inherited)) or "none"
            props["fo:border-" + edge] = value
            props["fo:padding-" + edge] = pt(margins.get(edge, 5.4 if edge in ("left", "right") else 0.0))
        fill = hexcolor(cell.fill)
        if fill:
            props["fo:background-color"] = fill
        props["style:vertical-align"] = {"center": "middle", "bottom": "bottom"}.get(cell.valign, "top")
        if cell.turn == 90:
            props["style:writing-mode"] = "tb-rl"
        elif cell.turn:  # OpenDocument itself has no word for text that reads upwards
            props["loext:writing-mode"] = "bt-lr"
        return styles.get("table-cell", {"style:table-cell-properties": props})

    # --- sections and pages -----------------------------------------------------------------------

    def sections(self) -> list[tuple[list, Section]]:
        out, current = [], []
        for block in self.doc.blocks:
            current.append(block)
            if isinstance(block, Paragraph) and block.section is not None:
                out.append((current, block.section))
                current = []
        if current or not out:
            out.append((current, self.doc.final_section))
        return out

    def page_layout(self, styles_auto, s: Section, n: int) -> str:
        name = f"pm{n}"
        layout = ET.SubElement(styles_auto, q("style:page-layout"), {q("style:name"): name})
        has_header = any(s.headers.values())
        has_footer = any(s.footers.values())
        props = {q("fo:page-width"): pt(s.page_width), q("fo:page-height"): pt(s.page_height),
                 q("style:print-orientation"): "landscape" if s.page_width > s.page_height else "portrait",
                 q("fo:margin-top"): pt(s.header if has_header else s.top),
                 q("fo:margin-bottom"): pt(s.footer if has_footer else s.bottom),
                 q("fo:margin-left"): pt(s.left + s.gutter), q("fo:margin-right"): pt(s.right),
                 q("style:writing-mode"): "lr-tb"}
        if s.page_format in _NUM_FORMAT:
            props[q("style:num-format")] = _NUM_FORMAT[s.page_format]
        if s.grid_pitch:
            lines = max(1, int((s.page_height - s.top - s.bottom) // s.grid_pitch))
            props.update({q("style:layout-grid-mode"): "line", q("style:layout-grid-base-height"): pt(s.grid_pitch),
                          q("style:layout-grid-ruby-height"): "0pt", q("style:layout-grid-lines"): str(lines),
                          q("style:layout-grid-display"): "false", q("style:layout-grid-print"): "false"})
        el = ET.SubElement(layout, q("style:page-layout-properties"), props)
        if s.columns > 1:
            el.append(self.columns_el(s))
        for which, on, height in (("header-style", has_header, s.top - s.header),
                                  ("footer-style", has_footer, s.bottom - s.footer)):
            hf = ET.SubElement(layout, q("style:" + which))
            if on:
                ET.SubElement(hf, q("style:header-footer-properties"), {
                    q("fo:min-height"): pt(max(height, 0.0)), q("fo:margin-left"): "0pt", q("fo:margin-right"): "0pt",
                    q("fo:margin-bottom" if which == "header-style" else "fo:margin-top"): "0pt",
                    q("style:dynamic-spacing"): "true"})
        return name

    @staticmethod
    def columns_el(s: Section):
        cols = ET.Element(q("style:columns"), {q("fo:column-count"): str(s.columns), q("fo:column-gap"): pt(s.column_space)})
        if s.column_widths:
            for k, (w, after) in enumerate(s.column_widths):
                before = s.column_widths[k - 1][1] / 2 if k else 0.0
                ET.SubElement(cols, q("style:column"), {
                    q("style:rel-width"): f"{max(w + before + after / 2, 1.0) * 20:.0f}*",
                    q("fo:start-indent"): pt(before), q("fo:end-indent"): pt(after / 2 if k + 1 < s.columns else 0.0)})
        return cols

    def write(self, target: str | Path) -> dict:
        office = q
        content_root = ET.Element(office("office:document-content"), {office("office:version"): "1.3"})
        styles_root = ET.Element(office("office:document-styles"), {office("office:version"): "1.3"})
        body = ET.SubElement(ET.Element("x"), office("office:text"))
        styles_auto = self.master_styles.root
        masters = ET.Element(office("office:master-styles"))
        groups = self.sections()
        previous = last_master = None
        for n, (blocks, s) in enumerate(groups, 1):
            # A continuous section goes on in the same page (Word takes a new page setup from the next page on)
            new_page = previous is None or s.kind != "continuous"
            # A continuous section with a page setup of its own: Word lays the pages after this one out with it,
            # so the page style in use hands over to it at its next page (style:next-style-name).
            follows = not new_page and (s.page_width, s.page_height, s.top, s.bottom, s.left, s.right, s.header,
                                        s.footer) != (previous.page_width, previous.page_height, previous.top,
                                                      previous.bottom, previous.left, previous.right,
                                                      previous.header, previous.footer)
            extra = None
            if new_page or follows:
                layout = self.page_layout(styles_auto, s, n)
                master = ET.SubElement(masters, office("style:master-page"), {
                    office("style:name"): f"Page{n}", office("style:page-layout-name"): layout})
                if follows and last_master is not None:
                    last_master.set(office("style:next-style-name"), f"Page{n}")
                last_master = master
                self.room = s.page_width - s.left - s.right
                for kind, group in (("header", s.headers), ("footer", s.footers)):
                    if not any(group.values()):
                        continue
                    for which, tag in (("default", kind), ("even", kind + "-left"), ("first", kind + "-first")):
                        if which == "even" and not self.doc.even_and_odd:
                            continue
                        if which == "first" and not s.title_page:
                            continue
                        blocks_hf = group.get(which)
                        if blocks_hf is None:  # a title page or even pages with no header of their own: an empty one (Word shows none)
                            blocks_hf = []
                        el = ET.SubElement(master, office("style:" + tag))
                        self.blocks(el, blocks_hf, self.master_styles)
                extra = {"style:master-page-name": f"Page{n}"} if new_page else None
            self.room = (s.page_width - s.left - s.right - (s.columns - 1) * s.column_space) / max(s.columns, 1)
            holder = body
            if s.columns > 1 and not new_page:
                sec = self.content.get("section", {"style:section-properties": {"#columns": self.columns_el(s)}})
                holder = ET.SubElement(body, office("text:section"), {office("text:style-name"): sec,
                                                                      office("text:name"): f"Section{n}"})
            if n < len(groups) and groups[n][1].kind != "continuous" and len(blocks) > 1 and isinstance(blocks[-2], Paragraph):
                # An empty paragraph that only ends the section: Word leaves it at the foot of a full page, where an
                # OpenDocument one would start a page of its own.
                end = blocks[-1]
                if not end.items and end.label is None and not end.anchors:
                    blocks = blocks[:-1]
            self.lines_on = bool(s.line_numbers)
            self.lines_off = any(sec.line_numbers for _b, sec in groups) and not s.line_numbers
            first_extra = dict(extra or {})
            if new_page and s.page_start:
                first_extra["#page_start"] = str(s.page_start)
            self.blocks_first(holder, blocks, first_extra or None)
            previous = s
        if self.doc.endnotes:
            for blocks in self.doc.endnotes:
                self.blocks(body, blocks, self.content)

        self.fonts.add("Times New Roman")
        decls = ET.Element(office("office:font-face-decls"))
        for face in sorted(self.fonts):
            kind = (self.doc.font_table.get(face) or {}).get("family") or ""
            attrs = {office("style:name"): face, office("svg:font-family"): f"'{face}'" if " " in face else face}
            if kind in ("roman", "swiss", "modern", "decorative", "script"):
                attrs[office("style:font-family-generic")] = kind
            ET.SubElement(decls, office("style:font-face"), attrs)
        content_root.append(decls)
        content_root.append(self.content.root)
        b = ET.SubElement(content_root, office("office:body"))
        b.append(body)

        styles_root.append(ET.fromstring(ET.tostring(decls)))
        common = ET.SubElement(styles_root, office("office:styles"))
        # A line grid as Word has it: without this word LibreOffice sets lines on it as its "squared" pages do, rows of
        # tables included
        ET.SubElement(ET.SubElement(common, office("style:default-page-layout")), office("style:page-layout-properties"),
                      {office("style:layout-grid-standard-mode"): "true"})
        default = ET.SubElement(common, office("style:default-style"), {office("style:family"): "paragraph"})
        ET.SubElement(default, office("style:paragraph-properties"), {
            office("style:tab-stop-distance"): pt(self.doc.default_tab or 36.0), office("fo:hyphenation-ladder-count"): "no-limit",
            office("style:writing-mode"): "page"})
        ET.SubElement(default, office("style:text-properties"), {
            office("fo:font-size"): "10pt", office("style:font-name"): "Times New Roman", office("fo:hyphenate"): "false",
            office("style:letter-kerning"): "false",  # LibreOffice kerns text that says nothing of it
            office("style:font-size-asian"): "10pt", office("style:font-size-complex"): "10pt"})
        # Neighbouring cells share one line; unsaid, each of them draws its own.
        ET.SubElement(ET.SubElement(common, office("style:default-style"), {office("style:family"): "table"}),
                      office("style:table-properties"), {office("table:border-model"): "collapsing"})
        ET.SubElement(common, office("style:style"), {office("style:name"): "Standard", office("style:family"): "paragraph"})
        ET.SubElement(common, office("style:style"), {office("style:name"): "Frame", office("style:family"): "graphic"})
        for level in sorted(self.headings):  # a heading's look is in its own automatic style
            ET.SubElement(common, office("style:style"), {
                office("style:name"): f"Heading_20_{level}", office("style:display-name"): f"Heading {level}",
                office("style:family"): "paragraph", office("style:parent-style-name"): "Standard",
                office("style:default-outline-level"): str(level),
                office("style:list-style-name"): ""})  # or LibreOffice sets a tab after the number it doesn't have
        for number, name in self.spaced.values():
            ET.SubElement(common, office("style:style"), {
                office("style:name"): f"Text_20_{number}", office("style:display-name"): name,
                office("style:family"): "paragraph", office("style:parent-style-name"): "Standard"})
        common.extend(self.drawings.extra_els)  # gradients, dashes, arrowheads and picture fills
        if self.links:
            ET.SubElement(common, office("style:style"), {office("style:name"): LINK_STYLE, office("style:family"): "text"})
        numbered = next((sec.line_numbers for _b, sec in groups if sec.line_numbers), None)
        if numbered:  # Word's line numbers (w:lnNumType): ODF numbers lines for the whole document
            step, distance, restart = numbered
            ET.SubElement(common, office("text:linenumbering-configuration"), {
                office("text:number-lines"): "true", office("text:increment"): str(step), office("text:offset"): pt(distance),
                office("style:num-format"): "1", office("text:number-position"): "left",
                office("text:restart-on-page"): "true" if restart == "newPage" else "false"})
        first = groups[0][1]  # ODF numbers a document's footnotes in one way
        if (first.note_format, first.note_start, first.note_restart) != ("decimal", 1, "continuous"):
            ET.SubElement(common, office("text:notes-configuration"), {
                office("text:note-class"): "footnote", office("style:num-format"): _NUM_FORMAT.get(first.note_format, "1"),
                office("text:start-value"): str(max(first.note_start - 1, 0)),
                office("text:start-numbering-at"): {"eachPage": "page", "eachSect": "chapter"}.get(first.note_restart, "document"),
                office("text:footnotes-position"): "page"})
        styles_root.append(styles_auto)
        styles_root.append(masters)

        settings = ET.Element(office("office:document-settings"), {
            office("office:version"): "1.3",
            "xmlns:ooo": "http://openoffice.org/2004/office"})  # undeclared, LibreOffice passes over every setting below
        cs = ET.SubElement(settings, office("office:settings"))
        items = ET.SubElement(cs, office("config:config-item-set"), {office("config:name"): "ooo:configuration-settings"})
        for name, value in WORD_LAYOUT:
            if self.doc.compat < 15:
                value = BEFORE_2013.get(name, value)
            if name == "AddParaTableSpacing" and self.doc.add_spacing:
                value = "true"
            typ = "short" if value.isdigit() else "boolean" if value in ("true", "false") else "string"
            it = ET.SubElement(items, office("config:config-item"), {office("config:name"): name, office("config:type"): typ})
            it.text = value

        meta = ET.Element(office("office:document-meta"), {office("office:version"): "1.3"})
        m = ET.SubElement(meta, office("office:meta"))
        ET.SubElement(m, office("meta:generator")).text = "officeport"

        def xml(root) -> bytes:
            return b'<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="utf-8")

        manifest = ET.Element(office("manifest:manifest"), {office("manifest:version"): "1.3"})
        ET.SubElement(manifest, office("manifest:file-entry"), {office("manifest:full-path"): "/",
                                                                office("manifest:version"): "1.3",
                                                                office("manifest:media-type"): MIME})
        files = [("content.xml", xml(content_root)), ("styles.xml", xml(styles_root)),
                 ("settings.xml", xml(settings)), ("meta.xml", xml(meta))]
        for name, _data in files:
            ET.SubElement(manifest, office("manifest:file-entry"), {office("manifest:full-path"): name,
                                                                    office("manifest:media-type"): "text/xml"})
        for folder, data in self.drawings.objects.items():
            files.append((folder + "/content.xml", data))
            looks = self.drawings.looks.get(folder)
            if looks:
                files.append((folder + "/styles.xml", looks))
            said = self.drawings.formulas.get(folder)
            if said:
                files.append((folder + "/settings.xml", said))
            for name, kind in ((folder + "/", FORMULA_MIME if said else CHART_MIME), (folder + "/content.xml", "text/xml"), *([(folder + "/styles.xml", "text/xml")] if looks else []),
                               *([(folder + "/settings.xml", "text/xml")] if said else [])):
                ET.SubElement(manifest, office("manifest:file-entry"), {office("manifest:full-path"): name,
                                                                        office("manifest:media-type"): kind})
        for name, data in self.drawings.pictures.items():
            files.append((name, data))
            ET.SubElement(manifest, office("manifest:file-entry"), {office("manifest:full-path"): name, office("manifest:media-type"): "image/svg+xml"})
        for what, count in self.drawings.lost.items():
            self.unsupported[what] = self.unsupported.get(what, 0) + count
        for found in self.pictures.values():
            if found:
                ET.SubElement(manifest, office("manifest:file-entry"), {office("manifest:full-path"): found[0],
                                                                        office("manifest:media-type"): found[1]})
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr(zipfile.ZipInfo("mimetype"), MIME.encode("ascii"), compress_type=zipfile.ZIP_STORED)
            for name, data in files:
                z.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)
            for found in self.pictures.values():
                if found:
                    z.writestr(found[0], found[2], compress_type=zipfile.ZIP_STORED)
            z.writestr("META-INF/manifest.xml", xml(manifest), compress_type=zipfile.ZIP_DEFLATED)
        if self.pkg is not None:
            self.pkg.close()
        Path(target).write_bytes(buf.getvalue())
        return {"pictures": sum(1 for v in self.pictures.values() if v), "notes": self.notes,
                "not_written": dict(sorted(self.unsupported.items()))}

    def blocks_first(self, holder, blocks: list, first_extra: dict | None) -> None:
        """The section's blocks, the first carrying the master page (and a page number to start from)."""
        if not first_extra:
            self.blocks(holder, blocks, self.content)
            return
        page_start = first_extra.pop("#page_start", None)
        if not blocks or not isinstance(blocks[0], (Paragraph, Table)) or page_start and isinstance(blocks[0], Table):
            blocks = [Paragraph({}, [], {})] + list(blocks)
        first = blocks[0]
        if page_start and isinstance(first, Paragraph):
            above, below = spaces(self.doc, blocks, 0)
            first = replace(first, pp={**first.pp, "#page_number": page_start, "sp_before": above, "sp_after": below,
                                       "auto_before": False, "auto_after": False})
            blocks = [first, *blocks[1:]]
        self.blocks(holder, blocks, self.content, first_extra or None, end=1)
        if page_start and len(holder):
            last = holder[-1]
            style = last.get(q("text:style-name"))
            for st in self.content.root:
                if st.get(q("style:name")) == style:
                    props = st.find(q("style:paragraph-properties"))
                    if props is not None:
                        props.set(q("style:page-number"), page_start)
        if len(blocks) > 1:
            self.blocks(holder, blocks, self.content, start=1)


def write(doc: Document, target: str | Path, source: str | Path | None = None) -> dict:
    return Writer(doc, source).write(target)
