"""The document model the reader fills and the layout reads. Lengths are in points."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field


@dataclass(slots=True)
class Inline:
    """A piece of a paragraph. kind: "t" text, "tab", "br" (data: "line", "page" or "column"),
    "img" (data: Picture), "fn" (a footnote mark; data: footnote id), "page" and "pages" (the
    page number and page count fields)."""

    kind: str
    text: str = ""
    rp: dict | None = None
    data: object = None


@dataclass(slots=True)
class Picture:
    width: float
    height: float
    part: str | None = None  # the picture's part in the package
    kind: str = "picture"  # "picture", "line" (a straight line shape) or "box" (anything not drawn yet)


@dataclass(slots=True)
class Paragraph:
    pp: dict
    items: list[Inline]
    mark_rp: dict
    label: Inline | None = None  # list number or bullet; data: what follows it ("tab", "space", "nothing")
    section: Section | None = None  # the section this paragraph ends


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


@dataclass(slots=True)
class Document:
    blocks: list = field(default_factory=list)
    final_section: Section = field(default_factory=Section)
    footnotes: dict = field(default_factory=dict)  # id -> blocks
    default_tab: float = 36.0
    even_and_odd: bool = False
    compat: int = 15
    line_number_rp: dict | None = None  # run properties of the line number style
    add_spacing: bool = False  # space after and space before add up (the Word 97 rule)
    # What the document needs that the reader or the layout does not do, by name.
    unsupported: Counter = field(default_factory=Counter)
    font_table: dict = field(default_factory=dict)  # name -> {"alt": other names, "family": roman, swiss, ...}
