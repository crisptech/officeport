"""Writes officeport's document model as a Word document (.docx, ECMA-376 transitional), so a document read from
OpenDocument text or RTF opens in Word or LibreOffice with the pages it had.

Paragraphs and runs carry their resolved properties as direct formatting over a plain Normal style, so nothing
depends on a style chain the other program would resolve its own way. List labels become numbering levels whose
text is the label as it was shown (numFmt bullet: lvlText shown as it is). Sections, headers and footers, notes,
tables with spans and merges, pictures and text boxes are written as Word writes them. Sources: ECMA-376 Part 1
(WordprocessingML, DrawingML) and Part 2 (Open Packaging Conventions).
"""

from __future__ import annotations

import io
import itertools
import re
import zipfile
from pathlib import Path

from . import borders, counting, drawn, shapes, textframes
from .common import escape, quoteattr, sniff
from .docxdraw import WPG_URI, Drawings
from .model import (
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
    word_bookmark,
)
from .numbering import FORMATS, List, field_switch, plan

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NSDECL = (f'xmlns:w="{W_NS}" xmlns:r="{R_NS}" '
          'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
          'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
          f'xmlns:wpg="{WPG_URI}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
          'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="wps wpg"')
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
EXTERNAL = ' TargetMode="External"'
CT = "application/vnd.openxmlformats-officedocument.wordprocessingml."
_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_KINDS = {*borders.DOC.values(), "nil"}



def tw(value: float) -> int:
    return round(value * 20)


def emu(value: float) -> int:
    return round(max(value, 0.0) * 12700)


def text(value: str) -> str:
    return escape(_BAD_XML.sub("", value))


def attr(value) -> str:
    return quoteattr(_BAD_XML.sub("", str(value)))


def hexcolor(value: str | None) -> str | None:
    if not value or len(value) != 6 or not all(c in "0123456789abcdefABCDEF" for c in value):
        return None
    return value.upper()


def border(tag: str, b) -> str:
    if not b:
        return ""
    style, width, space, col = b
    if style in (None, "none", "nil", "hidden") or not width:
        return f'<w:{tag} w:val="nil"/>'
    val = style if style in _KINDS else "single"
    return (f'<w:{tag} w:val="{val}" w:sz="{max(2, min(96, round(width * 8)))}" w:space="{round(space or 0)}" '
            f'w:color="{hexcolor(col) or "auto"}"/>')


def rpr(rp: dict | None) -> str:
    rp = rp or {}
    out = []
    fonts = {}
    for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
        face = rp.get("font_" + slot) or (rp.get("font_ascii") if slot == "hAnsi" else None)
        if face:
            fonts[slot] = face
    if fonts or rp.get("hint"):
        out.append("<w:rFonts" + "".join(f" w:{k}={attr(v)}" for k, v in fonts.items()) +
                   (f' w:hint={attr(rp["hint"])}' if rp.get("hint") else "") + "/>")
    for key in ("b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike"):
        if key in rp and rp[key] is not None:
            out.append(f"<w:{key}/>" if rp[key] else f'<w:{key} w:val="0"/>')
    if rp.get("vanish"):
        out.append("<w:vanish/>")
    color = hexcolor(rp.get("color"))
    if color:
        out.append(f'<w:color w:val="{color}"/>')
    if rp.get("spacing"):
        out.append(f'<w:spacing w:val="{tw(rp["spacing"])}"/>')
    if rp.get("scale") and rp["scale"] != 100:
        out.append(f'<w:w w:val="{int(rp["scale"])}"/>')
    if rp.get("kern"):
        out.append(f'<w:kern w:val="{max(round(rp["kern"] * 2), 2)}"/>')
    position = rp.get("position")
    if position is None and rp.get("position_pct") and rp.get("sz"):
        position = rp["sz"] * rp["position_pct"] / 100
    if position:
        out.append(f'<w:position w:val="{round(position * 2)}"/>')
    if rp.get("sz"):
        out.append(f'<w:sz w:val="{round(rp["sz"] * 2)}"/>')
    if rp.get("szCs"):
        out.append(f'<w:szCs w:val="{round(rp["szCs"] * 2)}"/>')
    if rp.get("highlight"):
        out.append(f'<w:highlight w:val={attr(rp["highlight"])}/>')
    if "u" in rp and rp["u"] is not None:
        out.append('<w:u w:val="single"/>' if rp["u"] else '<w:u w:val="none"/>')
    if hexcolor(rp.get("shd")):
        out.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{hexcolor(rp["shd"])}"/>')
    if rp.get("vert") in ("superscript", "subscript", "baseline"):
        out.append(f'<w:vertAlign w:val="{rp["vert"]}"/>')
    if rp.get("rtl"):
        out.append("<w:rtl/>")
    return "<w:rPr>" + "".join(out) + "</w:rPr>" if out else ""


class Writer:
    def __init__(self, doc: Document, source: str | Path | None):
        self.doc = doc
        self.source = source
        self.pkg = None
        self.parts: dict[str, bytes] = {}
        self.doc_rels: list[tuple[str, str, str]] = []  # (id, type, target)
        self.media: dict = {}  # part -> (target, ext, bytes) or None
        self.notes: list[str] = []  # footnote bodies (w:footnote elements)
        self.headings: set = set()  # the levels used
        self.spaced = spaced_styles(doc)  # the other styles named
        self.numbering: dict = {}  # key -> numId
        self.counting = plan(doc.blocks, formats={*FORMATS, *counting.FORMATS})  # the paragraphs whose label a list gives
        self.abstracts: list[str] = []
        self.shapes = 0
        self.drawings = Drawings(self)
        self.bookmarks = 0
        self.unsupported: dict = {}
        self.part_rels: list | None = None  # the rels of the header, footer or notes part being written

    def note_count(self, what: str) -> None:
        self.unsupported[what] = self.unsupported.get(what, 0) + 1

    def rel(self, kind: str, target: str) -> str:
        rels = self.part_rels if self.part_rels is not None else self.doc_rels
        rid = f"rId{len(rels) + 10}"
        rels.append((rid, REL + kind, target))
        return rid

    def link_rel(self, address: str) -> str:
        rels = self.part_rels if self.part_rels is not None else self.doc_rels
        for rid, kind, target in rels:
            if target == address and kind == REL + "hyperlink":
                return rid
        return self.rel("hyperlink", address)

    def picture_rel(self, part: str | None) -> str | None:
        if not part:
            return None
        if part not in self.media:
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
                self.media[part] = None
            else:
                ext, _mime = sniff(data, part)
                self.media[part] = (f"media/image{len(self.media) + 1}.{ext}", ext, data)
        found = self.media[part]
        return self.rel("image", found[0]) if found else None

    # --- blocks ------------------------------------------------------------------------------------

    def blocks(self, blocks: list, sect: str = "") -> str:
        out = []
        for k, block in enumerate(blocks):
            last = k == len(blocks) - 1
            if isinstance(block, Paragraph):
                out.append(self.paragraph(block, sect if last else ""))
            elif isinstance(block, Table):
                out.append(self.table(block))
                if last and sect:
                    out.append(f"<w:p><w:pPr>{sect}</w:pPr></w:p>")
            else:
                self.note_count("a block kind the Word writer does not write")
        if not out or (blocks and isinstance(blocks[-1], Table) and not sect):
            out.append("<w:p/>")
        return "".join(out)

    def ppr(self, para: Paragraph, extra_break: str | None, sect: str, label: bool, frame: dict | None = None) -> str:
        pp = para.pp
        out = []
        heading = heading_level(self.doc, para)
        if heading:
            self.headings.add(heading)
            out.append(f'<w:pStyle w:val="Heading{heading}"/>')
        elif pp.get("pStyle") in self.spaced:
            out.append(f'<w:pStyle w:val="Text{self.spaced[pp["pStyle"]][0]}"/>')
        if pp.get("keepNext"):
            out.append("<w:keepNext/>")
        if pp.get("keepLines"):
            out.append("<w:keepLines/>")
        if pp.get("pageBreakBefore") or pp.get("break_before") == "page" or extra_break == "page":
            out.append("<w:pageBreakBefore/>")
        if frame:
            out.append("<w:framePr" + "".join(f" w:{k}={attr(v)}" for k, v in frame.items()) + "/>")
        out.append("<w:widowControl/>" if pp.get("widowControl", True) else '<w:widowControl w:val="0"/>')
        if label:
            counted = self.counting.get(id(para))
            num, level = (self.list_id(counted[0]), counted[1]) if counted else (self.num_id(para), self.level(para))
            out.append(f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr>')
        if pp.get("no_line_numbers"):
            out.append("<w:suppressLineNumbers/>")
        borders = pp.get("borders") or {}
        if any(borders.get(e) for e in ("top", "left", "bottom", "right")):
            out.append("<w:pBdr>" + "".join(border(e, borders.get(e)) for e in ("top", "left", "bottom", "right")) + "</w:pBdr>")
        if hexcolor(pp.get("shd")):
            out.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{hexcolor(pp["shd"])}"/>')
        stops = []
        for pos, kind, leader in pp.get("tabs") or ():
            if kind == "clear":
                continue
            val = {"decimal": "decimal", "right": "right", "end": "right", "center": "center", "bar": "bar",
                   "num": "num"}.get(kind, "left")
            ld = leader if leader in ("dot", "hyphen", "underscore", "middleDot", "heavy") else "none"
            stops.append(f'<w:tab w:val="{val}" w:leader="{ld}" w:pos="{tw(pos)}"/>')
        if stops:
            out.append("<w:tabs>" + "".join(stops) + "</w:tabs>")
        # on is Word's own default, but LibreOffice takes a paragraph that says nothing as off
        out.append("<w:overflowPunct/>" if pp.get("overflowPunct", True) else '<w:overflowPunct w:val="0"/>')
        if pp.get("autoSpaceDE") is False:
            out.append('<w:autoSpaceDE w:val="0"/>')
        if pp.get("autoSpaceDN") is False:
            out.append('<w:autoSpaceDN w:val="0"/>')
        if pp.get("bidi"):
            out.append("<w:bidi/>")
        if pp.get("snapToGrid") is False:
            out.append('<w:snapToGrid w:val="0"/>')
        sp = []
        if pp.get("auto_before"):
            sp.append('w:beforeAutospacing="1"')
        sp.append(f'w:before="{tw(pp.get("sp_before", 0.0) or 0.0)}"')
        if pp.get("auto_after"):
            sp.append('w:afterAutospacing="1"')
        sp.append(f'w:after="{tw(pp.get("sp_after", 0.0) or 0.0)}"')
        line, rule = pp.get("line"), pp.get("line_rule") or "auto"
        if line:
            sp.append(f'w:line="{int(line)}" w:lineRule="{rule if rule in ("exact", "atLeast") else "auto"}"')
        out.append("<w:spacing " + " ".join(sp) + "/>")
        first = pp.get("ind_first", 0.0) or 0.0
        ind = f'w:left="{tw(pp.get("ind_left", 0.0) or 0.0)}" w:right="{tw(pp.get("ind_right", 0.0) or 0.0)}" '
        ind += f'w:hanging="{tw(-first)}"' if first < 0 else f'w:firstLine="{tw(first)}"'
        out.append(f"<w:ind {ind}/>")
        if pp.get("contextualSpacing"):
            out.append("<w:contextualSpacing/>")
        jc = pp.get("jc")
        if jc in ("left", "right", "center", "both", "distribute"):  # the model keeps Word's own values
            out.append(f'<w:jc w:val="{jc}"/>')
        outline = pp.get("outline")
        if isinstance(outline, int) and 0 <= outline <= 8:
            out.append(f'<w:outlineLvl w:val="{outline}"/>')
        mark = rpr(para.mark_rp)
        if mark:
            out.append(mark)
        out.append(sect)
        return "<w:pPr>" + "".join(out) + "</w:pPr>"

    @staticmethod
    def level(para: Paragraph) -> int:
        try:
            return min(max(int(para.pp.get("ilvl") or 0), 0), 8)
        except (TypeError, ValueError):
            return 0

    def list_id(self, found: List) -> int:
        """The number of a list that counts."""
        num = self.numbering.get(found.number)
        if num is None:
            num = self.numbering[found.number] = len(self.numbering) + 1
            levels = []
            for k in range(9):
                lvl = found.levels.get(k)
                suffix, jc, rp = found.looks.get(k, ("tab", "left", None))
                fmt = lvl.fmt if lvl is not None and lvl.fmt in (*FORMATS, *counting.FORMATS, "bullet") else "decimal"
                levels.append(f'<w:lvl w:ilvl="{k}"><w:start w:val="{lvl.start if lvl else 1}"/><w:numFmt w:val="{fmt}"/>'
                              + ("<w:isLgl/>" if lvl is not None and lvl.legal else "")
                              + f'<w:suff w:val="{suffix if suffix in ("tab", "space", "nothing") else "tab"}"/>'
                              f'<w:lvlText w:val={attr(lvl.text if lvl else "")}/>'
                              f'<w:lvlJc w:val="{jc if jc in ("left", "center", "right") else "left"}"/>'
                              f'<w:pPr><w:ind w:left="{360 * (k + 1)}" w:hanging="360"/></w:pPr>{rpr(rp) if rp else ""}</w:lvl>')
            self.abstracts.append(f'<w:abstractNum w:abstractNumId="{num}"><w:multiLevelType w:val="multilevel"/>'
                                  + "".join(levels) + "</w:abstractNum>")
        return num

    def num_id(self, para: Paragraph) -> int:
        label = para.label
        level = self.level(para)
        suffix, jc = label.data if isinstance(label.data, tuple) and len(label.data) == 2 else ("tab", "left")
        key = (label.text, level, suffix, jc, rpr(label.rp), round(para.pp.get("ind_left", 0.0) or 0.0, 2),
               round(para.pp.get("ind_first", 0.0) or 0.0, 2))
        num = self.numbering.get(key)
        if num is None:
            num = len(self.numbering) + 1
            self.numbering[key] = num
            levels = []
            for k in range(9):
                lvl_text = label.text.replace("%", "") if k == level else ""
                ppr = ""
                if k == level:
                    first = para.pp.get("ind_first", 0.0) or 0.0
                    ind = f'w:left="{tw(para.pp.get("ind_left", 0.0) or 0.0)}" '
                    ind += f'w:hanging="{tw(-first)}"' if first < 0 else f'w:firstLine="{tw(first)}"'
                    ppr = f"<w:pPr><w:ind {ind}/></w:pPr>"
                # LibreOffice shows only the first character of a bullet: "(a)" is a number whose text is all fixed
                fmt = "decimal" if len(lvl_text) > 1 else "bullet"
                levels.append(f'<w:lvl w:ilvl="{k}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>'
                              f'<w:suff w:val="{suffix if suffix in ("tab", "space", "nothing") else "tab"}"/>'
                              f'<w:lvlText w:val={attr(lvl_text)}/><w:lvlJc w:val="{jc if jc in ("left", "center", "right") else "left"}"/>'
                              f'{ppr}{rpr(label.rp) if k == level else ""}</w:lvl>')
            self.abstracts.append(f'<w:abstractNum w:abstractNumId="{num}"><w:multiLevelType w:val="multilevel"/>'
                                  + "".join(levels) + "</w:abstractNum>")
        return num

    def paragraph(self, para: Paragraph, sect: str = "", frame: dict | None = None) -> str:
        frames, items = textframes.of(para)
        before = "".join(self.paragraph(b, "", textframes.framed(f)) for f in frames for b in f.blocks)
        label = para.label is not None and bool(para.label.text)
        marks = []
        for name in dict.fromkeys(word_bookmark(a) for a in para.anchors):
            self.bookmarks += 1
            marks.append(f'<w:bookmarkStart w:id="{self.bookmarks}" w:name={attr(name)}/><w:bookmarkEnd w:id="{self.bookmarks}"/>')
        return f"{before}<w:p>{self.ppr(para, None, sect, label, frame)}{''.join(marks)}{self.runs(items)}</w:p>"

    def runs(self, items: list) -> str:
        out = []
        for link, group in itertools.groupby(items, key=lambda item: kept_link(item.link)):
            inner = self.plain_runs(group)
            if link and link.startswith("#"):
                inner = f'<w:hyperlink w:anchor={attr(word_bookmark(link[1:]))} w:history="1">{inner}</w:hyperlink>'
            elif link:
                inner = f'<w:hyperlink r:id="{self.link_rel(link)}" w:history="1">{inner}</w:hyperlink>'
            out.append(inner)
        return "".join(out)

    def plain_runs(self, items) -> str:
        out = []
        for item in items:
            r = rpr(item.rp)
            if item.kind == "t":
                if item.text:
                    out.append(f'<w:r>{r}<w:t xml:space="preserve">{text(item.text)}</w:t></w:r>')
            elif item.kind == "tab":
                out.append(f"<w:r>{r}<w:tab/></w:r>")
            elif item.kind == "br":
                kind = item.data if item.data in ("page", "column") else None
                out.append(f'<w:r>{r}<w:br w:type="{kind}"/></w:r>' if kind else f"<w:r>{r}<w:br/></w:r>")
            elif item.kind in ("page", "pages"):
                instr = "PAGE" if item.kind == "page" else "NUMPAGES"
                if item.data:
                    instr += field_switch(item.data)
                out.append(f'<w:r>{r}<w:fldChar w:fldCharType="begin"/></w:r><w:r>{r}<w:instrText xml:space="preserve"> '
                           f'{instr} </w:instrText></w:r><w:r>{r}<w:fldChar w:fldCharType="separate"/></w:r>'
                           f'<w:r>{r}<w:t>{text(item.text or "1")}</w:t></w:r><w:r>{r}<w:fldChar w:fldCharType="end"/></w:r>')
            elif item.kind == "fn":
                out.append(self.footnote(item, r))
            elif item.kind == "math":
                from .maths import FONT, omml_xml

                inner = f"<m:oMath>{omml_xml(item.data.row, rpr({**(item.rp or {}), 'font_ascii': FONT, 'font_hAnsi': FONT}))}</m:oMath>"
                if item.data.display:
                    side = item.data.align
                    inner = f"<m:oMathPara>{f'<m:oMathParaPr><m:jc m:val={attr(side)}/></m:oMathParaPr>' if side else ''}{inner}</m:oMathPara>"
                out.append(inner)
            elif item.kind == "img" and isinstance(item.data, Picture):
                out.append(f"<w:r>{r}{self.inline_picture(item.data)}</w:r>")
            elif item.kind == "anchor" and isinstance(item.data, Floating):
                out.append(f"<w:r>{r}{self.floating(item.data)}</w:r>")
            else:
                self.note_count(f"inline {item.kind} not written")
        return "".join(out)

    def footnote(self, item: Inline, r: str) -> str:
        nid = len(self.notes) + 1
        blocks = list(self.doc.footnotes.get(item.data) or [])
        own = item.data in self.doc.own_marks
        if own:
            blocks, mark = blocks or [Paragraph({}, [], {})], ""  # the note's text has its mark in it
        elif blocks and isinstance(blocks[0], Paragraph):
            first = blocks[0]
            items = list(first.items)
            # the reader put the note's own mark at its start (ODF and RTF have no mark of their own there)
            if items and items[0].kind == "t" and item.text and items[0].text.startswith(item.text):
                rest = items[0].text[len(item.text):]
                mark_rp = items[0].rp
                items = ([Inline("t", rest, items[0].rp, None, items[0].link)] if rest else []) + items[1:]
            else:
                mark_rp = {**(first.mark_rp or {}), "vert": "superscript"}
            blocks[0] = Paragraph(first.pp, items, first.mark_rp, first.label, first.section, first.anchors)
            mark = f"<w:r>{rpr(mark_rp)}<w:footnoteRef/></w:r>"
        else:
            blocks = [Paragraph({}, [], {})]
            mark = "<w:r><w:footnoteRef/></w:r>"
        saved, self.part_rels = self.part_rels, self.note_rels
        try:
            inner = self.blocks(blocks)
        finally:
            self.part_rels = saved
        inner = inner.replace("</w:pPr>", "</w:pPr>" + mark, 1) if "</w:pPr>" in inner else inner
        self.notes.append(f'<w:footnote w:id="{nid}">{inner}</w:footnote>')
        if own:
            return (f'<w:r>{r}<w:footnoteReference w:customMarkFollows="1" w:id="{nid}"/>'
                    f'<w:t xml:space="preserve">{text(item.text)}</w:t></w:r>')
        return f'<w:r>{r}<w:footnoteReference w:id="{nid}"/></w:r>'

    def graphic_box(self, blocks: list, w: float, h: float, insets: tuple, valign: str) -> str:
        content = self.blocks(blocks) if blocks else "<w:p/>"
        left, top, right, bottom = insets
        anchor = {"center": "ctr", "bottom": "b"}.get(valign, "t")
        return (f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
                f'<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu(w)}" '
                f'cy="{emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/>'
                f'</a:ln></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>'
                f'<wps:bodyPr wrap="square" lIns="{emu(left)}" tIns="{emu(top)}" rIns="{emu(right)}" bIns="{emu(bottom)}" '
                f'anchor="{anchor}"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>')

    def inline_picture(self, pic: Picture) -> str:
        self.shapes += 1
        n = self.shapes
        w, h, what, pad = pic.width, pic.height, pic, (0.0, 0.0, 0.0, 0.0)
        shape = pic.chart if isinstance(pic.chart, shapes.Shape) else None
        art = self.drawings.word_art(pic, w, h)
        if art:
            return art
        # the room a drawing has round it is Word's effect extent, given for a shape as it is before it is flipped
        one = drawn.alone(pic)
        if one is not None:
            what, x, y = one
            pad = (x, y, w - x - what.width, h - y - what.height)
        elif shape is not None:
            pad = shape.pad
        w, h = w - pad[0] - pad[2], h - pad[1] - pad[3]
        graphic = self.drawings.graphic(what, w, h) if one is not None else self.drawings.graphic(pic, pic.width, pic.height, pad)
        if shape is not None and shape.flipped("flipH"):
            pad = (pad[2], pad[1], pad[0], pad[3])
        if shape is not None and shape.flipped("flipV"):
            pad = (pad[0], pad[3], pad[2], pad[1])
        if not graphic:
            if pic.kind != "picture" or pic.part:
                self.note_count(f"{pic.kind} kept as an empty frame")
            w, h, pad = max(pic.width, 0.1), max(pic.height, 0.1), (0.0, 0.0, 0.0, 0.0)
            graphic = self.graphic_box([], w, h, (0, 0, 0, 0), "top")
        room = "".join(f' {k}="{emu(v)}"' for k, v in zip("ltrb", pad, strict=True))
        return (f'<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{emu(w)}" cy="{emu(h)}"/>'
                f'<wp:effectExtent{room}/><wp:docPr id="{n}" name="Picture {n}"/><wp:cNvGraphicFramePr/>{graphic}'
                f'</wp:inline></w:drawing>')

    def floating(self, f: Floating) -> str:
        self.shapes += 1
        n = self.shapes
        w, h = (f.width, f.height) if f.kind == "line" else (f.width or 72.0, f.height or 14.0)
        art = self.drawings.word_art(f, w, h)
        if art:
            return art
        h_rel = {"page": "page", "margin": "margin", "column": "column", "character": "character",
                 "leftMargin": "leftMargin", "rightMargin": "rightMargin"}.get(f.h_rel, "column")
        v_rel = {"page": "page", "margin": "margin", "paragraph": "paragraph", "line": "line",
                 "topMargin": "topMargin", "bottomMargin": "bottomMargin"}.get(f.v_rel, "paragraph")
        hpos = (f"<wp:align>{f.h_align}</wp:align>" if f.h_align in ("left", "center", "right", "inside", "outside")
                else f"<wp:posOffset>{round(f.h_off * 12700)}</wp:posOffset>")
        vpos = (f"<wp:align>{f.v_align}</wp:align>" if f.v_align in ("top", "center", "bottom", "inside", "outside")
                else f"<wp:posOffset>{round(f.v_off * 12700)}</wp:posOffset>")
        if f.behind or f.wrap == "none":
            wrap = "<wp:wrapNone/>"
        elif f.wrap == "topAndBottom":
            wrap = "<wp:wrapTopAndBottom/>"
        else:
            wrap = f'<wp:wrapSquare wrapText="{f.sides if f.sides != "both" else "bothSides"}"/>'
        graphic = self.drawings.graphic(f, w, h)
        if not graphic:
            if f.kind not in ("textbox", "box", "table") and not f.blocks:
                self.note_count(f"floating {f.kind} kept as an empty frame")
            graphic = self.graphic_box(f.blocks, w, h, f.insets, f.valign)
        return (f'<w:drawing><wp:anchor distT="{emu(f.dist[0])}" distB="{emu(f.dist[1])}" distL="{emu(f.apart[0])}" distR="{emu(f.apart[1])}" '
                f'simplePos="0" relativeHeight="{n}" behindDoc="{1 if f.behind else 0}" locked="0" layoutInCell="1" '
                f'allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="{h_rel}">{hpos}</wp:positionH>'
                f'<wp:positionV relativeFrom="{v_rel}">{vpos}</wp:positionV><wp:extent cx="{emu(w)}" cy="{emu(h)}"/>'
                f'<wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}<wp:docPr id="{n}" name="Shape {n}"/>'
                f'<wp:cNvGraphicFramePr/>{graphic}</wp:anchor></w:drawing>')

    def table(self, t: Table) -> str:
        grid = [max(g, 0.1) for g in t.grid] or [max(sum(c.width for c in r.cells), 1.0) for r in t.rows[:1]] or [72.0]
        props = ["<w:bidiVisual/>"] if t.rtl else []
        props.append(f'<w:tblW w:w="{tw(sum(grid))}" w:type="dxa"/>')
        if t.align in ("center", "right"):
            props.append(f'<w:jc w:val="{t.align}"/>')
        if t.indent:
            props.append(f'<w:tblInd w:w="{tw(t.indent)}" w:type="dxa"/>')
        edges = ("top", "left", "bottom", "right", "insideH", "insideV")
        if any(t.borders.get(e) for e in edges):
            props.append("<w:tblBorders>" + "".join(border(e, t.borders.get(e)) for e in edges) + "</w:tblBorders>")
        props.append('<w:tblLayout w:type="fixed"/>')
        if t.margins:
            props.append("<w:tblCellMar>" + "".join(
                f'<w:{e} w:w="{tw(t.margins[e])}" w:type="dxa"/>' for e in ("top", "left", "bottom", "right") if e in t.margins)
                + "</w:tblCellMar>")
        out = ["<w:tbl><w:tblPr>" + "".join(props) + "</w:tblPr><w:tblGrid>" +
               "".join(f'<w:gridCol w:w="{tw(g)}"/>' for g in grid) + "</w:tblGrid>"]
        edges_x = [0.0]
        for g in grid:
            edges_x.append(edges_x[-1] + g)
        for row in t.rows:
            trpr = []
            if row.before:
                skip = min(range(len(edges_x)), key=lambda k: abs(edges_x[k] - row.before))
                if skip:
                    trpr.append(f'<w:gridBefore w:val="{skip}"/><w:wBefore w:w="{tw(row.before)}" w:type="dxa"/>')
            if row.cant_split:
                trpr.append("<w:cantSplit/>")
            if row.height:
                trpr.append(f'<w:trHeight w:val="{tw(row.height)}" w:hRule="{"exact" if row.exact else "atLeast"}"/>')
            if row.header:
                trpr.append("<w:tblHeader/>")
            out.append("<w:tr>" + ("<w:trPr>" + "".join(trpr) + "</w:trPr>" if trpr else ""))
            for cell in row.cells:
                tc = [f'<w:tcW w:w="{tw(cell.width)}" w:type="dxa"/>']
                if cell.span > 1:
                    tc.append(f'<w:gridSpan w:val="{cell.span}"/>')
                if cell.vmerge == "restart":
                    tc.append('<w:vMerge w:val="restart"/>')
                elif cell.vmerge == "continue":
                    tc.append("<w:vMerge/>")
                if any(cell.borders.get(e) for e in ("top", "left", "bottom", "right")):
                    tc.append("<w:tcBorders>" + "".join(border(e, cell.borders.get(e))
                                                        for e in ("top", "left", "bottom", "right")) + "</w:tcBorders>")
                if hexcolor(cell.fill):
                    tc.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{hexcolor(cell.fill)}"/>')
                if cell.margins:
                    tc.append("<w:tcMar>" + "".join(f'<w:{e} w:w="{tw(cell.margins[e])}" w:type="dxa"/>'
                                                    for e in ("top", "left", "bottom", "right") if e in cell.margins)
                              + "</w:tcMar>")
                if cell.turn:
                    tc.append(f'<w:textDirection w:val="{"btLr" if cell.turn == 270 else "tbRl"}"/>')
                if cell.valign in ("center", "bottom"):
                    tc.append(f'<w:vAlign w:val="{cell.valign}"/>')
                if cell.hide_mark:
                    tc.append("<w:hideMark/>")
                inner = self.blocks(cell.blocks) if cell.blocks else "<w:p/>"
                out.append("<w:tc><w:tcPr>" + "".join(tc) + "</w:tcPr>" + inner + "</w:tc>")
            out.append("</w:tr>")
        out.append("</w:tbl>")
        return "".join(out)

    # --- sections -----------------------------------------------------------------------------------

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

    def hf_part(self, kind: str, blocks: list) -> str:
        n = sum(1 for name in self.parts if name.startswith(f"word/{kind}")) + 1
        name = f"{kind}{n}.xml"
        rels: list = []
        saved, self.part_rels = self.part_rels, rels
        try:
            body = self.blocks(blocks)
        finally:
            self.part_rels = saved
        tag = "w:hdr" if kind == "header" else "w:ftr"
        self.parts[f"word/{name}"] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<{tag} {NSDECL}>{body}</{tag}>'.encode()
        if rels:
            self.parts[f"word/_rels/{name}.rels"] = self.rels_xml(rels).encode()
        return self.rel(kind, name)

    def sect_pr(self, s: Section) -> str:
        out = []
        for kind, group in (("header", s.headers), ("footer", s.footers)):
            for which in ("default", "even", "first"):
                blocks = group.get(which)
                if blocks is None:
                    if which == "default" and any(group.values()) or which == "first" and s.title_page and any(group.values()) or which == "even" and self.doc.even_and_odd and any(group.values()):
                        blocks = []
                    else:
                        continue
                rid = self.hf_part(kind, blocks)
                out.append(f'<w:{kind}Reference w:type="{which}" r:id="{rid}"/>')
        rule = ((f"<w:numFmt w:val={attr(s.note_format)}/>" if s.note_format != "decimal" else "")
                + (f'<w:numStart w:val="{s.note_start}"/>' if s.note_start != 1 else "")
                + (f'<w:numRestart w:val="{s.note_restart}"/>' if s.note_restart != "continuous" else ""))
        if rule:
            out.append(f"<w:footnotePr>{rule}</w:footnotePr>")
        if s.kind in ("continuous", "evenPage", "oddPage", "nextColumn"):
            out.append(f'<w:type w:val="{s.kind}"/>')
        orient = ' w:orient="landscape"' if s.page_width > s.page_height else ""
        out.append(f'<w:pgSz w:w="{tw(s.page_width)}" w:h="{tw(s.page_height)}"{orient}/>')
        out.append(f'<w:pgMar w:top="{tw(s.top)}" w:right="{tw(s.right)}" w:bottom="{tw(s.bottom)}" '
                   f'w:left="{tw(s.left - s.gutter)}" w:header="{tw(s.header)}" w:footer="{tw(s.footer)}" '
                   f'w:gutter="{tw(s.gutter)}"/>')
        if s.line_numbers:
            step, distance, restart = s.line_numbers
            out.append(f'<w:lnNumType w:countBy="{step}" w:distance="{tw(distance)}" w:restart="{restart}"/>')
        if s.page_start or s.page_format != "decimal":
            out.append("<w:pgNumType" + (f" w:fmt={attr(s.page_format)}" if s.page_format != "decimal" else "")
                       + (f' w:start="{s.page_start}"' if s.page_start else "") + "/>")
        if s.columns > 1:
            if s.column_widths:
                out.append(f'<w:cols w:num="{s.columns}" w:equalWidth="0">' + "".join(
                    f'<w:col w:w="{tw(w)}" w:space="{tw(after)}"/>' for w, after in s.column_widths) + "</w:cols>")
            else:
                out.append(f'<w:cols w:num="{s.columns}" w:space="{tw(s.column_space)}"/>')
        if s.title_page:
            out.append("<w:titlePg/>")
        if s.grid_pitch:
            out.append(f'<w:docGrid w:type="lines" w:linePitch="{tw(s.grid_pitch)}"/>')
        return "<w:sectPr>" + "".join(out) + "</w:sectPr>"

    @staticmethod
    def rels_xml(rels: list) -> str:
        items = "".join(
            f'<Relationship Id="{rid}" Type="{kind}" Target={attr(target)}{EXTERNAL if kind == REL + "hyperlink" else ""}/>'
            for rid, kind, target in rels)
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{items}</Relationships>')

    def write(self, target: str | Path) -> dict:
        self.note_rels: list = []
        groups = self.sections()
        body = []
        for k, (blocks, s) in enumerate(groups):
            last = k == len(groups) - 1
            sect = self.sect_pr(s)
            if last:
                body.append(self.blocks(blocks) if blocks else "<w:p/>")
                body.append(sect)
            else:
                body.append(self.blocks(blocks, sect))
        for blocks in self.doc.endnotes:  # endnotes at the document's end, as Word shows them
            body.insert(len(body) - 1, self.blocks(blocks))
        document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document {NSDECL}><w:body>'
                    + "".join(body) + "</w:body></w:document>")
        self.parts["word/document.xml"] = document.encode()
        self.doc_rels.insert(0, ("rId1", REL + "styles", "styles.xml"))
        self.doc_rels.insert(1, ("rId2", REL + "settings", "settings.xml"))
        styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles {NSDECL}><w:docDefaults>'
                  '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
                  'w:eastAsia="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>'
                  '</w:rPrDefault><w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:after="0" w:line="240" '
                  'w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
                  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
                  '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name '
                  'w:val="Default Paragraph Font"/></w:style><w:style w:type="table" w:default="1" '
                  'w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
                  '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" '
                  'w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
                  # a heading's look is written on the paragraph itself; the style makes it a heading for the navigation
                  # pane and a table of contents
                  + "".join(f'<w:style w:type="paragraph" w:styleId="Heading{k}"><w:name w:val="heading {k}"/><w:basedOn '
                            f'w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr>'
                            f'<w:outlineLvl w:val="{k - 1}"/></w:pPr></w:style>' for k in sorted(self.headings))
                  + "".join(f'<w:style w:type="paragraph" w:customStyle="1" w:styleId="Text{k}"><w:name w:val="{text(name)}"/>'
                            f'<w:basedOn w:val="Normal"/><w:qFormat/></w:style>' for k, name in self.spaced.values())
                  + '</w:styles>')
        self.parts["word/styles.xml"] = styles.encode()
        settings = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings {NSDECL}>'
                    + f'<w:defaultTabStop w:val="{tw(self.doc.default_tab or 36.0)}"/>'
                    + ("<w:evenAndOddHeaders/>" if self.doc.even_and_odd else "")
                    + "<w:compat>" + ("<w:adjustLineHeightInTable/>" if self.doc.grid_in_tables else "") + ("<w:doNotUseHTMLParagraphAutoSpacing/>" if self.doc.add_spacing else "")
                    + '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
                    + f'w:val="{max(min(int(self.doc.compat or 15), 15), 11)}"/></w:compat></w:settings>')
        self.parts["word/settings.xml"] = settings.encode()
        overrides = [("/word/document.xml", CT + "document.main+xml"), ("/word/styles.xml", CT + "styles+xml"),
                     ("/word/settings.xml", CT + "settings+xml")]
        if self.abstracts:
            self.parts["word/numbering.xml"] = (
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering {NSDECL}>' + "".join(self.abstracts)
                + "".join(f'<w:num w:numId="{n}"><w:abstractNumId w:val="{n}"/></w:num>' for n in self.numbering.values())
                + "</w:numbering>").encode()
            self.doc_rels.append(("rId3", REL + "numbering", "numbering.xml"))
            overrides.append(("/word/numbering.xml", CT + "numbering+xml"))
        for name in self.parts:
            if name.startswith("word/charts/"):
                overrides.append(("/" + name, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"))
        if self.notes:
            sep = ('<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
                   '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r>'
                   '</w:p></w:footnote>')
            self.parts["word/footnotes.xml"] = (
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes {NSDECL}>{sep}'
                + "".join(self.notes) + "</w:footnotes>").encode()
            self.doc_rels.append(("rId4", REL + "footnotes", "footnotes.xml"))
            overrides.append(("/word/footnotes.xml", CT + "footnotes+xml"))
            if self.note_rels:
                self.parts["word/_rels/footnotes.xml.rels"] = self.rels_xml(self.note_rels).encode()
        for name in list(self.parts):
            if name.startswith(("word/header", "word/footer")) and name.endswith(".xml"):
                kind = "header" if "header" in name else "footer"
                overrides.append(("/" + name, CT + kind + "+xml"))
        self.parts["word/_rels/document.xml.rels"] = self.rels_xml(self.doc_rels).encode()
        exts = {}
        for found in self.media.values():
            if found:
                self.parts["word/" + found[0]] = found[2]
                exts[found[1]] = sniff(found[2], None)[1]
        types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                 '<Default Extension="xml" ContentType="application/xml"/>'
                 + "".join(f'<Default Extension="{e}" ContentType="{m}"/>' for e, m in sorted(exts.items()) if e not in ("xml", "rels"))
                 + "".join(f'<Override PartName="{p}" ContentType="{c}"/>' for p, c in overrides) + "</Types>")
        root_rels = self.rels_xml([("rId1", REL + "officeDocument", "word/document.xml")])
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", types)
            z.writestr("_rels/.rels", root_rels)
            for name, data in self.parts.items():
                z.writestr(name, data)
        if self.pkg is not None:
            self.pkg.close()
        Path(target).write_bytes(buf.getvalue())
        return {"pictures": sum(1 for v in self.media.values() if v), "notes": len(self.notes),
                "not_written": dict(sorted(self.unsupported.items()))}


def write(doc: Document, target: str | Path, source: str | Path | None = None) -> dict:
    return Writer(doc, source).write(target)
