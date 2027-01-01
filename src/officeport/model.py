"""The document model the reader fills and the layout reads. Lengths are in points."""

from __future__ import annotations

import itertools
import re
from collections import Counter
from dataclasses import dataclass, field


@dataclass(slots=True)
class Inline:
    """A piece of a paragraph. kind: "t" text, "tab", "br" (data: "line", "page" or "column"),
    "img" (data: Picture), "fn" (a footnote mark; data: footnote id), "page" and "pages" (the
    page number and page count fields), "anchor" (data: Floating), "math" (data: maths.Maths; text:
    the equation on one line)."""

    kind: str
    text: str = ""
    rp: dict | None = None
    data: object = None
    link: str | None = None  # where a hyperlink around this piece goes: a URL, or "#name" for a bookmark


@dataclass(slots=True)
class Picture:
    width: float
    height: float
    part: str | None = None  # the picture's part in the package
    kind: str = "picture"  # "picture", "line" (a straight line shape), "chart", "shape", "group" or "box" (not drawn)
    chart: object = None  # what is drawn: chart.Chart, shapes.Shape (a picture's: cropped or with effects) or, for a
    # group, the list of its objects, each a Floating with its place from the group's top left as h_off and v_off
    alt: str = ""  # the picture's alternative text
    parts: list = field(default_factory=list)  # the parts of the other pictures a group of shapes holds (not laid out)


@dataclass(slots=True)
class Floating:
    """An object outside the flow of text, anchored in a paragraph (a picture, a text box, a shape,
    a text frame). `h_rel` and `v_rel` say what it is positioned against (page, margin, column,
    paragraph, line, ...), with an offset in points or an alignment. A width or height of 0 is
    taken from the text area or from the content."""

    width: float
    height: float
    kind: str = "box"  # "picture", "textbox", "table", "line", "chart", "shape", "group" or "box" (not drawn)
    h_rel: str = "column"
    h_off: float = 0.0
    h_align: str | None = None
    v_rel: str = "paragraph"
    v_off: float = 0.0
    v_align: str | None = None
    wrap: str = "none"  # "none", "square", "tight", "through", "topAndBottom"
    behind: bool = False
    dist: tuple = (0.0, 0.0)  # kept clear above and below when text avoids the object
    part: str | None = None
    blocks: list = field(default_factory=list)
    parts: list = field(default_factory=list)  # the parts of the other pictures a group of shapes holds (not laid out)
    more: list = field(default_factory=list)  # the blocks of the other text boxes of a group of shapes (not laid out)
    insets: tuple = (7.2, 3.6, 7.2, 3.6)  # left, top, right, bottom
    valign: str = "top"
    chart: object = None  # what is drawn, as a Picture's; for a text box its fill and outline
    turn: float = 0.0  # degrees clockwise the object is turned about its centre, its text with it
    text_turn: int = 0  # 90 or 270: the text runs down or up the box
    nowrap: bool = False  # its lines end only where the text says, past the box if they are longer
    frame: bool = False  # a text frame of the paragraphs' own (Word's framePr); with no width it is as wide as its text
    least: float = 0.0  # its smallest height, when it has none of its own
    apart: tuple = (0.0, 0.0)  # kept clear on its left and right when text goes beside it
    cap: int = 0  # a drop capital: how many lines of the text high it is (h_align "before": out in the margin)
    sides: str = "both"  # where text goes beside it: "both", "left", "right" or "largest" (the wider side)


def inside(what, depth: int = 0):
    """The objects of a group, and of the groups in it, in drawing order (`what`: a group's list; anything else: none)."""
    if isinstance(what, list) and depth < 16:
        for f in what:
            if f.kind == "group":
                yield from inside(f.chart, depth + 1)
            else:
                yield f


def held(what) -> tuple[list, list]:
    """The text and the pictures of an object (a Floating or a Picture), those of the objects in its group too:
    (blocks, parts). For what can't show it as it is drawn."""
    blocks, parts = [], []
    for f in (what, *inside(what.chart)):
        blocks += getattr(f, "blocks", [])
        if f.kind == "picture" and f.part:
            parts.append(f.part)
        parts += f.parts
        blocks += getattr(f, "more", [])
    return blocks, parts


def in_line(f: Floating, rp: dict | None) -> Inline:
    """A drawn object that stands in the line of text like a letter. Text in a box, and what is turned or moved from its
    place, need the object itself: they go in as a group of one."""
    whole = f.kind == "textbox" or f.turn or f.h_off or f.v_off
    return Inline("img", "￼", rp, Picture(f.width, f.height, None, "group", [f]) if whole else
                  Picture(f.width, f.height, f.part, f.kind, f.chart, "", f.parts))


@dataclass(slots=True)
class Paragraph:
    pp: dict
    items: list[Inline]
    mark_rp: dict
    label: Inline | None = None  # list number or bullet; data: what follows it ("tab", "space", "nothing")
    section: Section | None = None  # the section this paragraph ends
    anchors: list = field(default_factory=list)  # names of the bookmarks that start in this paragraph
    style_rp: dict | None = None  # the run properties the paragraph's style gives, before any direct formatting
    counted: object = None  # how the label was counted (numbering.Counted), when a list gave it
    in_list: object = None  # the list it stands in, whatever its level, bulleted or numbered


@dataclass(slots=True)
class Cell:
    blocks: list
    width: float
    span: int = 1
    vmerge: str | None = None  # "restart", "continue" or None
    borders: dict = field(default_factory=dict)
    fill: str | None = None
    valign: str = "top"
    margins: dict = field(default_factory=dict)
    turn: int = 0  # how far its text is turned clockwise: 90 (it reads downwards) or 270 (upwards)
    hide_mark: bool = False  # an empty last paragraph (the end of cell mark alone) takes no height


@dataclass(slots=True)
class Row:
    cells: list[Cell]
    height: float = 0.0
    exact: bool = False
    cant_split: bool = False
    header: bool = False
    before: float = 0.0  # width of the grid columns skipped before the first cell


@dataclass(slots=True)
class Table:
    rows: list[Row]
    grid: list[float]
    indent: float = 0.0
    align: str = "left"
    borders: dict = field(default_factory=dict)
    margins: dict = field(default_factory=dict)
    floating: dict | None = None  # tblpPr's attributes for a floating table
    rtl: bool = False  # the first cell of a row stands at the right; "left" (borders, margins, align) is the side it starts at


@dataclass(slots=True)
class Section:
    page_width: float = 612.0
    page_height: float = 792.0
    top: float = 72.0
    bottom: float = 72.0
    left: float = 72.0
    right: float = 72.0
    header: float = 36.0
    footer: float = 36.0
    gutter: float = 0.0
    columns: int = 1
    column_space: float = 36.0
    kind: str = "nextPage"
    title_page: bool = False
    headers: dict = field(default_factory=dict)  # "default", "first", "even" -> blocks
    footers: dict = field(default_factory=dict)
    page_start: int | None = None
    grid_pitch: float = 0.0  # line pitch when the section snaps lines to a grid, else 0
    line_numbers: tuple | None = None  # (count by, distance from the text, restart)
    column_widths: tuple = ()  # ((width, space after), ...) for columns of their own widths, else equal ones
    balance: bool = True  # columns that end at a continuous section break are made the same height
    page_format: str = "decimal"  # its page numbers' format, named as in a .docx (17.18.59)
    note_format: str = "decimal"  # its footnotes' numbers: their format, the first one, and where they begin again
    note_start: int = 1
    note_restart: str = "continuous"  # or "eachSect", "eachPage"


@dataclass(slots=True)
class Document:
    blocks: list = field(default_factory=list)
    final_section: Section = field(default_factory=Section)
    footnotes: dict = field(default_factory=dict)  # id -> blocks
    # what stands above the footnotes: (blocks, which of them draws the plain line, or None when text does it)
    footnote_separator: tuple | None = None
    endnotes: list = field(default_factory=list)  # the endnotes' blocks, in the order they are referred to
    endnote_ids: list = field(default_factory=list)  # the id each of the endnotes has (a .docx's), in the same order
    own_marks: set = field(default_factory=set)  # the ids of the footnotes that have a mark of their own instead of a number
    default_tab: float = 36.0
    even_and_odd: bool = False
    tight_header: bool = False  # the header's last line counts by its letters' height only (Word's suppressTopSpacing)
    compat: int = 15
    # The narrowest room beside a floating object that takes text: Word wants an inch (one of its PDFs leaves 34 pt empty),
    # LibreOffice uses 14 pt.
    least_beside: float = 72.0
    # Whether an object that stands wholly in the margin keeps its distance from the text: in LibreOffice, not in Word.
    margin_objects: bool = False
    grid_in_tables: bool = False  # whether lines in tables keep to the section's grid as well (Word's compatibility switch)
    line_number_rp: dict | None = None  # run properties of the line number style
    add_spacing: bool = False  # space after and space before add up (the Word 97 rule)
    # What the document needs that the reader or the layout does not do, by name.
    unsupported: Counter = field(default_factory=Counter)
    font_table: dict = field(default_factory=dict)  # name -> {"alt": other names, "family": roman, swiss, ...}
    pictures: dict = field(default_factory=dict)  # name -> bytes, for pictures that are not parts of a package (RTF)
    style_names: dict = field(default_factory=dict)  # style id -> the name the style has in Word (a .docx's styles)


def field_link(instr: str) -> str | None:
    """Where a field's instructions point: HYPERLINK "address" \\l "bookmark", or a cross-reference to a bookmark
    that is a link (REF, PAGEREF or NOTEREF with \\h)."""
    words = [a or b for a, b in re.findall(r'"([^"]*)"|([^\s"]+)', instr)]
    name = words[0].upper() if words else ""
    if name in ("REF", "PAGEREF", "NOTEREF"):
        return "#" + words[1] if len(words) > 2 and "\\h" in (w.lower() for w in words[2:]) else None
    if name != "HYPERLINK":
        return None
    address, anchor = None, None
    k = 1
    while k < len(words):
        if words[k].lower() == "\\l" and k + 1 < len(words):
            anchor = words[k + 1]
            k += 2
        elif re.fullmatch(r"\\[a-zA-Z]", words[k]):
            k += 2 if words[k].lower() in ("\\t", "\\m", "\\o") else 1
        else:
            address = address if address is not None else words[k]
            k += 1
    if address is None and anchor is None:
        return None
    return (address or "") + ("#" + anchor if anchor else "")


def kept_link(link: str | None) -> str | None:
    """A hyperlink as it is written into another document: any but those that run something."""
    if not link or re.match(r"(?:javascript|vbscript|data):", re.sub(r"[\x00-\x20]", "", link), re.IGNORECASE):
        return None
    return link


_HEADING = re.compile(r"heading\s*([1-9])$", re.IGNORECASE)


def heading_name(name: str) -> int | None:
    """The outline level (0 to 8) of a style called "heading 1" to "heading 9"."""
    found = _HEADING.match(name.strip())
    return int(found.group(1)) - 1 if found else None


def heading_level(doc: Document, para: Paragraph) -> int:
    """1 to 9 for a heading, 0 for any other paragraph. Word's heading styles say it by name; every other paragraph (a
    style based on a heading, as for an appendix; RTF, OpenDocument and .doc) by its outline level."""
    level = para.pp.get("outline")
    if level is None:
        level = heading_name(doc.style_names.get(para.pp.get("pStyle")) or "")
    return level + 1 if isinstance(level, int) and 0 <= level <= 8 else 0


_EITHER = re.compile("([·“”‘’—…]+)")  # marks that both Latin and East Asian fonts have, in different widths


def east_asian(ch: str) -> bool:
    c = ord(ch)
    return (0x2E80 <= c <= 0x9FFF or 0xAC00 <= c <= 0xD7AF or 0xF900 <= c <= 0xFAFF or 0xFE30 <= c <= 0xFE4F
            or 0xFF00 <= c <= 0xFFEF or c >= 0x20000)


def wide_marks(items: list) -> list:
    """The quotation marks, dashes and dots of a paragraph of East Asian text as wide as its letters. Word says so in its
    files; LibreOffice says it in neither .odt nor, next to digits or Latin letters, in .rtf (it was so in 50 of 52 places
    where the document those were made from says)."""
    texts = [i for i in items if i.kind == "t"]
    if not any(_EITHER.search(i.text) for i in texts):
        return items
    wide = sum(east_asian(ch) for i in texts for ch in i.text)
    if wide <= sum(ch.isalpha() and not east_asian(ch) for i in texts for ch in i.text):
        return items
    out = []
    for i in items:
        if i.kind != "t" or i.data is not None or i.rp.get("hint") == "eastAsia" or not _EITHER.search(i.text):
            out.append(i)
            continue
        there = {**i.rp, "hint": "eastAsia"}
        out += [Inline("t", part, there if _EITHER.match(part) else i.rp, None, i.link) for part in _EITHER.split(i.text) if part]
    return out


def spaces(doc: Document, blocks: list, k: int, cell: bool = False) -> tuple:
    """The space above and below paragraph k of some blocks (`cell`: the blocks of a table cell). "Automatic" space is 14 pt
    by the web's rules: none above a document's first paragraph and none at the top and bottom of a cell. In a file that
    says not to use those it is 5 pt. Between two paragraphs of one list there is none either way."""
    para = blocks[k]
    pp, web = para.pp, not doc.add_spacing
    above, below = pp.get("sp_before", 0.0) or 0.0, pp.get("sp_after", 0.0) or 0.0
    if not (pp.get("auto_before") or pp.get("auto_after")):
        return above, below
    room = 14.0 if web else 5.0

    def same(j: int) -> bool:
        return 0 <= j < len(blocks) and isinstance(blocks[j], Paragraph) and para.in_list is not None \
            and blocks[j].in_list == para.in_list

    if pp.get("auto_before"):
        above = 0.0 if same(k - 1) or web and k == 0 and (cell or para is doc.blocks[0]) else room
    if pp.get("auto_after"):
        below = 0.0 if same(k + 1) or web and cell and k == len(blocks) - 1 else room
    return above, below


def every_paragraph(blocks: list):
    """The paragraphs of some blocks: those of table cells, text boxes and groups too."""
    for b in blocks:
        if isinstance(b, Paragraph):
            yield b
            for item in b.items:
                if isinstance(item.data, (Floating, Picture)):
                    yield from every_paragraph(held(item.data)[0])
        elif isinstance(b, Table):
            for row in b.rows:
                for cell in row.cells:
                    yield from every_paragraph(cell.blocks)


def spaced_styles(doc: Document) -> dict:
    """The styles a written document has to name, as style id -> (a number from 1, the name). A paragraph's look is
    written on the paragraph itself, but "no space between paragraphs of the same style" needs the styles' names."""
    pages = [doc.final_section]
    blocks = [*doc.blocks, *(b for note in (*doc.footnotes.values(), *doc.endnotes) for b in note)]
    pages += [p.section for p in every_paragraph(doc.blocks) if p.section is not None]
    blocks += [b for s in pages for kinds in (s.headers, s.footers) for some in kinds.values() for b in some or ()]
    found = list(every_paragraph(blocks))
    close = {p.pp.get("pStyle") for p in found if p.pp.get("contextualSpacing")}
    out: dict = {}
    for p in found:
        sid = p.pp.get("pStyle")
        if sid is None or sid in out or (sid not in close and None not in close):
            continue
        name = doc.style_names.get(sid) or str(sid)
        if name.lower() not in ("normal", "standard") and heading_name(name) is None:
            out[sid] = (len(out) + 1, name if re.search("[^\\W\\d_]", name) else f"Text {name}")
    return out


def word_bookmark(name: str) -> str:
    """A bookmark's name as Word takes it: letters, digits and _, 40 at most, no digit first."""
    name = re.sub(r"\W", "_", name)[:40]
    return name if name[:1].isalpha() or name[:1] == "_" else "_" + name[:39]


def shared_columns(rows: list) -> tuple:
    """(left edge, column widths) of rows that each say where they start (row.before) and how wide their cells are, as
    Word's .doc and RTF do; sets how many columns each cell spans and leaves row.before counted from the left edge.
    Edges are counted in the files' own unit, a twentieth of a point; two that lie one unit apart are the same edge."""
    left = min(row.before for row in rows)
    ends = []
    for row in rows:
        row.before -= left
        x = row.before
        here = [round(x * 20)]
        for cell in row.cells:
            x += cell.width
            here.append(round(x * 20))
        ends.append(here)
    at: dict[int, int] = {}
    columns: list[int] = []
    for edge in sorted({e for here in ends for e in here}):
        if not columns or edge - columns[-1] > 1:
            columns.append(edge)
        at[edge] = len(columns) - 1
    for row, here in zip(rows, ends, strict=True):
        for cell, a, b in zip(row.cells, here, here[1:], strict=False):
            cell.span = max(at[b] - at[a], 1)
    return left, [(b - a) / 20 for a, b in itertools.pairwise(columns)] or [72.0]
