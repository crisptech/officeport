"""HTML written from officeport's document model: the document's structure as clean semantic markup, not its pages.

Headings (Word's Heading 1 to 6, and Title as h1), paragraphs, bold, italic, underline, strike-through, superscript and
subscript, bulleted and numbered lists (nested by level), tables with merged cells as colspan and rowspan, hyperlinks
and bookmarks, pictures embedded as data: URIs, footnotes and endnotes as linked lists at the end, line and page breaks.
Fonts, colours, sizes and page layout are left out. Word's and LibreOffice's emphasis, strong, source-text, teletype,
preformatted and quotation styles become em, strong, code, pre and blockquote.

Everything written is escaped; there are no scripts, no event handlers and nothing that is fetched when the page is
opened (links keep to web, mail, phone and relative addresses; pictures are data: URIs). Sources: ECMA-376 Part 1
(WordprocessingML) for what the model keeps of it; the HTML Living Standard for the markup.
"""

from __future__ import annotations

import base64
import re
import zipfile
from html import escape
from pathlib import Path

from .common import safe_link, sniff
from .model import Document, Floating, Inline, Paragraph, Picture, Table, heading_level, held

_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ud800-\udfff\ufffe\uffff]")
_IMAGES = {"image/png", "image/jpeg", "image/gif", "image/bmp", "image/tiff", "image/webp", "image/x-emf",
           "image/x-wmf"}

# styles that carry emphasis or code (LibreOffice's and Word's names), by lower-case name
_CHAR_STYLES = {"emphasis": "em", "strong": "strong", "strong emphasis": "strong", "source text": "code",
                "teletype": "code"}
_QUOTE_STYLES = ("block quotation", "quotations", "quote")
_PRE_STYLE = "preformatted text"

_PAGE = """<!doctype html>
<html><head><meta charset="utf-8"><title>{title}</title>
<style>body{{max-width:46em;margin:2em auto;padding:0 1em;font-family:system-ui,sans-serif;line-height:1.55}}
pre{{background:#f4f4f4;padding:.8em;overflow:auto}}table{{border-collapse:collapse}}td,th{{border:1px solid #ccc;padding:.3em .6em}}
img{{max-width:100%}}
</style>
</head><body>
{body}
</body></html>
"""


def text(value: str) -> str:
    return escape(_BAD.sub("", value), quote=False)


def attr(value: str) -> str:
    return escape(_BAD.sub("", value), quote=True)


class Writer:
    def __init__(self, doc: Document, source: str | Path | None):
        self.doc = doc
        self.source = source
        self.pkg = None
        self.names = {k: v.lower() for k, v in doc.style_names.items()}
        self.images: dict = {}  # part -> the picture's data: URI, or None when it can't be shown
        self.notes: list = []  # footnote ids, in the order they are referred to
        self.note_ids: dict = {}
        self.ends: list = []  # endnote ids, in the order they are referred to
        self.end_ids: dict = {}
        self.note_labels: dict = {}  # id -> the number a note's reference shows
        self.end_labels: dict = {}
        self.not_written: dict = {}

    def miss(self, what: str) -> None:
        self.not_written[what] = self.not_written.get(what, 0) + 1

    # --- pictures ----------------------------------------------------------------------------------

    def data_uri(self, part: str | None) -> str | None:
        if not part:
            return None
        if part not in self.images:
            data = None
            try:
                if part in self.doc.pictures:
                    data = self.doc.pictures[part]
                elif self.source is not None and zipfile.is_zipfile(self.source):
                    from .package import Package
                    if self.pkg is None:
                        self.pkg = Package(self.source)
                    data = self.pkg.read(part)
            except Exception:  # noqa: BLE001 - a picture that can't be read is left out
                data = None
            uri = None
            if data:
                mime = sniff(data, part)[1]
                if mime in _IMAGES:
                    uri = f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"
            self.images[part] = uri
        return self.images[part]

    def picture(self, pic: Picture, link: str | None = None) -> str:
        if pic.kind != "picture":
            self.miss(f"drawn {pic.kind}")
            return ""
        uri = self.data_uri(pic.part)
        if uri is None:
            self.miss("picture that cannot be shown")
            return ""
        return f'<img src="{uri}" alt="{attr(pic.alt)}" />'

    # --- paragraphs --------------------------------------------------------------------------------

    def style_name(self, para: Paragraph) -> str:
        sid = para.pp.get("pStyle")
        if not sid:
            return ""
        return self.names.get(sid, sid.lower())

    def heading_level(self, para: Paragraph) -> int:
        level = heading_level(self.doc, para)
        if level:
            return level if level <= 6 else 0
        return int(self.style_name(para) == "title")

    def runs(self, para: Paragraph) -> tuple[str, list]:
        """The paragraph's inline markup, and the blocks of objects anchored in it (text boxes, floating tables)."""
        base = para.style_rp if para.style_rp is not None else (para.mark_rp or {})
        extra: list = []
        units: list = []  # (link, tags, markup): the pieces in order, a picture having no tags
        for item in para.items:
            if item.kind in ("anchor", "img"):
                f = item.data
                if isinstance(f, (Floating, Picture)):
                    blocks, parts = held(f)
                    extra.extend(blocks)
                    if not blocks and not parts:
                        self.miss(f"floating {f.kind}" if item.kind == "anchor" else f"drawn {f.kind}")
                    for part in parts:
                        units.append((item.link, None, self.picture(Picture(f.width, f.height, part, alt=getattr(f, "alt", "")))))
            elif item.kind == "math":
                from .maths import mathml_xml

                units.append((item.link, None, mathml_xml(item.data)))
            elif item.kind not in ("page", "pages"):
                units.append((item.link, self.format(item.rp or {}, base, item.link), self.piece(item)))
        out: list = []
        k = 0
        while k < len(units):  # one link around everything that follows it with the same address
            end = k
            while end < len(units) and units[end][0] == units[k][0]:
                end += 1
            out.append(self.linked(self.formatted(units[k:end]), units[k][0]))
            k = end
        return "".join(out), extra

    @staticmethod
    def formatted(units: list) -> str:
        """Pieces with the same tags share one element."""
        out: list = []
        k = 0
        while k < len(units):
            tags = units[k][1]
            end = k + 1
            while tags is not None and end < len(units) and units[end][1] == tags:
                end += 1
            inner = "".join(u[2] for u in units[k:end])
            for tag in reversed(tags or ()):
                inner = f"<{tag}>{inner}</{tag}>" if inner else ""
            out.append(inner)
            k = end
        return "".join(out)

    def format(self, rp: dict, base: dict, link: str | None) -> tuple:
        """The tags a run needs, outermost first: what its properties add to what the paragraph's style gives."""
        tags = []
        style = self.names.get(rp.get("rStyle") or "", "")
        styled = _CHAR_STYLES.get(style)
        if rp.get("b") and not base.get("b") and styled != "strong":
            tags.append("strong")
        if rp.get("i") and not base.get("i") and styled != "em":
            tags.append("em")
        if rp.get("u") and not base.get("u") and not link and style != "hyperlink":
            tags.append("u")
        if (rp.get("strike") or rp.get("dstrike")) and not base.get("strike") and not base.get("dstrike"):
            tags.append("s")
        vert = rp.get("vert")
        if vert == "superscript":
            tags.append("sup")
        elif vert == "subscript":
            tags.append("sub")
        if styled:
            tags.append(styled)
        return tuple(tags)

    def linked(self, inner: str, link: str | None) -> str:
        href = safe_link(link)
        if not inner or href is None:
            return inner
        return f'<a href="{attr(href)}">{inner}</a>'

    def piece(self, item: Inline) -> str:
        if item.kind == "t":
            if isinstance(item.data, tuple) and item.data[0] == "endnote":
                return self.end_ref(item)
            return text(item.text)
        if item.kind == "tab":
            return "\t"
        if item.kind == "br":
            if item.data == "page":
                return '<br class="page-break" style="page-break-after:always" />'
            return "<br />"
        if item.kind == "fn":
            return self.note_ref(item)
        return ""

    def note_ref(self, item: Inline) -> str:
        nid = item.data
        if nid not in self.note_ids:
            self.notes.append(nid)
            self.note_ids[nid] = len(self.notes)
            self.note_labels[nid] = item.text
        n = self.note_ids[nid]
        return f'<sup><a href="#footnote-{n}" id="footnote-ref-{n}">[{n}]</a></sup>'

    def end_ref(self, item: Inline) -> str:
        nid = item.data[1]
        if nid not in self.end_ids:
            self.ends.append(nid)
            self.end_ids[nid] = len(self.ends)
            self.end_labels[nid] = item.text
        n = self.end_ids[nid]
        return f'<sup><a href="#endnote-{n}" id="endnote-ref-{n}">[{text(item.text)}]</a></sup>'

    @staticmethod
    def blank(inner: str) -> bool:
        """Nothing in it a reader would see: no text, no picture (line and page breaks and tabs do not count)."""
        return "<img" not in inner and not re.sub(r"<br[^>]*>|\s+", "", inner).strip()

    def anchors(self, para: Paragraph) -> str:
        return "".join(f'<a id="{attr(name)}"></a>' for name in para.anchors)

    # --- blocks ------------------------------------------------------------------------------------

    def blocks(self, blocks: list) -> str:
        out: list = []
        lists: list = []  # open lists: [level, tag]
        lbuf: list = []  # the markup of the lists being written, one block of the output when they are all closed
        mode = None  # "pre" or "quote": a run of paragraphs that share one element
        pre: list = []
        quote: list = []

        def close_lists() -> None:
            while lists:
                lbuf.append("</li></" + lists.pop()[1] + ">")
            if lbuf:
                out.append("".join(lbuf))
                lbuf.clear()

        def close_runs() -> None:
            nonlocal mode, pre, quote
            if mode == "pre":
                out.append("<pre>" + "\n".join(pre) + "</pre>")
            elif mode == "quote":
                out.append("<blockquote>" + "".join(quote) + "</blockquote>")
            mode, pre, quote = None, [], []

        for block in blocks:
            if isinstance(block, Table):
                close_lists()
                close_runs()
                out.append(self.table(block))
                continue
            if not isinstance(block, Paragraph):
                continue
            inner, extra = self.runs(block)
            inner = self.anchors(block) + inner
            style = self.style_name(block)
            dirattr = ' dir="rtl"' if block.pp.get("bidi") else ""
            level = self.heading_level(block)
            numbered = block.pp.get("num_id") not in (None, "0") and block.label is not None and not level
            if block.label is not None and block.label.text and not numbered and not level:
                inner = text(block.label.text) + " " + inner  # a label a reader gave without a list (ODF, RTF): kept as text
            if self.blank(inner) and not block.anchors:
                if any(i.kind == "br" and i.data == "page" for i in block.items):
                    close_lists()
                    close_runs()
                    out.append('<div class="page-break" style="page-break-after:always"></div>')
            elif numbered:
                close_runs()
                self.list_item(block, inner, dirattr, lists, lbuf)
            elif style == _PRE_STYLE:
                close_lists()
                if mode != "pre":
                    close_runs()
                    mode = "pre"
                pre.append(inner)
            elif style in _QUOTE_STYLES:
                close_lists()
                if mode != "quote":
                    close_runs()
                    mode = "quote"
                quote.append(f"<p{dirattr}>{inner}</p>")
            else:
                close_lists()
                close_runs()
                tag = f"h{level}" if level else "p"
                out.append(f"<{tag}{dirattr}>{inner}</{tag}>")
            if extra:
                close_lists()
                close_runs()
                out.append(self.blocks(extra))
        close_lists()
        close_runs()
        return "\n".join(o for o in out if o)

    def list_item(self, para: Paragraph, inner: str, dirattr: str, lists: list, out: list) -> None:
        level = min(max(int(para.pp.get("ilvl") or 0), 0), 8)
        tag = "ul" if para.pp.get("list_fmt") == "bullet" else "ol"
        while lists and lists[-1][0] > level:
            out.append("</li></" + lists.pop()[1] + ">")
        if lists and lists[-1][0] == level:
            if lists[-1][1] == tag:
                out.append("</li>")
            else:
                out.append("</li></" + lists.pop()[1] + ">")
        if not lists or lists[-1][0] < level:
            start = ""
            if tag == "ol" and para.pp.get("list_fmt") == "decimal" and para.label is not None:
                found = re.match(r"^\D*(\d+)", para.label.text or "")
                if found and 1 < int(found.group(1)) < 100000:
                    start = f' start="{int(found.group(1))}"'
            out.append(f"<{tag}{start}>")
            lists.append([level, tag])
        out.append(f"<li{dirattr}>{inner}")

    # --- tables ------------------------------------------------------------------------------------

    def table(self, table: Table) -> str:
        starts = []  # per row: [(x, cell)], x the column the cell starts in
        for row in table.rows:
            x = row.before
            cells = []
            for cell in row.cells:
                cells.append((round(x), cell))
                x += cell.width
            starts.append(cells)
        rowspan: dict = {}  # (row, x) -> the number of rows a vertically merged cell covers
        covered: set = set()  # (row, x) of the cells a merge from above covers
        open_at: dict = {}  # x -> (row, x) of the cell that began the merge in that column
        for r, cells in enumerate(starts):
            for x, cell in cells:
                if cell.vmerge == "continue" and x in open_at:
                    rowspan[open_at[x]] = rowspan.get(open_at[x], 1) + 1
                    covered.add((r, x))
                elif cell.vmerge == "restart":
                    open_at[x] = (r, x)
                else:
                    open_at.pop(x, None)
        head = 0
        for row in table.rows:
            if not row.header:
                break
            head += 1
        rows = []
        for r, cells in enumerate(starts):
            tag = "th" if r < head else "td"
            parts = []
            for x, cell in cells:
                if (r, x) in covered:
                    continue
                attrs = ""
                if cell.span > 1:
                    attrs += f' colspan="{cell.span}"'
                if rowspan.get((r, x), 1) > 1:
                    attrs += f' rowspan="{rowspan[(r, x)]}"'
                parts.append(f"<{tag}{attrs}>{self.blocks(cell.blocks)}</{tag}>")
            rows.append("<tr>" + "".join(parts) + "</tr>")
        start = '<table dir="rtl">' if table.rtl else "<table>"
        if not head:
            return f"{start}\n" + "\n".join(rows) + "\n</table>"
        out = f"{start}\n<thead>\n" + "\n".join(rows[:head]) + "\n</thead>\n"
        if len(rows) > head:
            out += "<tbody>\n" + "\n".join(rows[head:]) + "\n</tbody>\n"
        return out + "</table>"

    # --- notes -------------------------------------------------------------------------------------

    def note_list(self, kind: str, ids: list, labels: dict, get) -> str:
        items = []
        done = 0
        while done < len(ids):  # a note may refer to further notes, which join the list
            nid = ids[done]
            done += 1
            blocks = self.strip_mark(get(nid) or [], labels.get(nid, ""))
            inner = self.blocks(blocks)
            back = f' <a href="#{kind}-ref-{done}">&#8593;</a>'
            inner = inner[:-4] + back + "</p>" if inner.endswith("</p>") else inner + f"<p>{back.strip()}</p>"
            items.append(f'<li id="{kind}-{done}">{inner}</li>')
        return f'<ol class="{kind}s">\n' + "\n".join(items) + "\n</ol>" if items else ""

    @staticmethod
    def strip_mark(blocks: list, label: str) -> list:
        """A note's own number at its start is taken out: the list numbers the notes."""
        if not blocks or not isinstance(blocks[0], Paragraph) or not label:
            return blocks
        first = blocks[0]
        items = list(first.items)
        k = 0
        while k < len(items) and (items[k].kind == "tab" or items[k].kind == "t" and not items[k].text.strip()):
            k += 1  # a note may begin with a tab or a space before its number
        if k < len(items) and items[k].kind == "t" and items[k].text.startswith(label):
            rest = items[k].text[len(label):]
            if label.isdigit() and rest[:1].isdigit():
                return blocks  # a longer number, such as a year
            rest = rest[1:] if rest[:1] == " " else rest
            items = items[:k] + ([Inline("t", rest, items[k].rp, None, items[k].link)] if rest else []) + items[k + 1:]
        return [Paragraph(first.pp, items, first.mark_rp, first.label, first.section, first.anchors,
                          first.style_rp)] + list(blocks[1:])

    def body(self) -> str:
        parts = [self.blocks(self.doc.blocks)]
        # notes are listed once the body has said which it refers to; notes can refer to notes
        foot = self.note_list("footnote", self.notes, self.note_labels, lambda nid: self.doc.footnotes.get(nid))
        by_id = dict(zip(self.doc.endnote_ids, self.doc.endnotes))
        ends = self.note_list("endnote", self.ends, self.end_labels, lambda nid: by_id.get(nid))
        parts += [foot, ends]
        return "\n".join(p for p in parts if p)


def body(doc: Document, source: str | Path | None = None) -> tuple[str, dict]:
    """(the document's markup as a fragment for a page's body, what could not be written by name)."""
    w = Writer(doc, source)
    try:
        return w.body(), w.not_written
    finally:
        if w.pkg is not None:
            w.pkg.close()


def write(doc: Document, target: str | Path, source: str | Path | None = None) -> dict:
    fragment, not_written = body(doc, source)
    title = Path(source).stem if source else Path(target).stem
    Path(target).write_text(_PAGE.format(title=escape(title), body=fragment), encoding="utf-8", newline="\n")
    return {"bytes": len(fragment), "not_written": not_written}
