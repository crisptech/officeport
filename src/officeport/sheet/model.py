"""The workbook model the spreadsheet readers fill and the writers read.

Lengths are in points. Colours are "RRGGBB" (upper case) or None for automatic. Number formats are
Excel format codes ("General", "0.00", "yyyy-mm-dd"); OpenDocument data styles are translated to and
from them (numfmt.py). Formulas are kept as text in Excel's A1 grammar without the leading "="
(formula.py translates OpenDocument's), with the value the file held for them.
"""

from __future__ import annotations

import datetime as dt
from collections import Counter
from dataclasses import dataclass, field

MAX_ROWS = 1_048_576
MAX_COLS = 16_384
# cells with a value or a style in one workbook (about 150 bytes each in the model, so some 1.5 GB at most); a
# bigger workbook is refused, and goes to another program where there is one
MAX_CELLS = 10_000_000

# cell kinds: "n" number, "s" text, "b" true/false, "d" date or date and time (value: datetime), "t" time of day
# or duration (value: timedelta), "e" error ("#DIV/0!"), None: no value (a cell kept for its style)
KINDS = ("n", "s", "b", "d", "t", "e", None)
ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA")


@dataclass(frozen=True, slots=True)
class Font:
    name: str = "Calibri"
    size: float = 11.0
    bold: bool = False
    italic: bool = False
    underline: str | None = None  # "single", "double", "singleAccounting", "doubleAccounting"
    strike: bool = False
    color: str | None = None
    vert: str | None = None  # "superscript", "subscript"


# Text with mixed formatting inside a cell: Sheet.rich holds its runs, ((text, Font or None: the cell's own), ...) by (row,
# column), beside the plain str in Cell.value. The line for what can't keep them (a reader, a writer, the pages)
RICH = "Text with mixed formatting inside a cell kept with the cell's formatting"
MAX_RUNS = 1024  # of one string; a string with more is kept plain


@dataclass(frozen=True, slots=True)
class Fill:
    pattern: str = "solid"  # ECMA-376 ST_PatternType names; "solid" draws fg
    fg: str | None = None
    bg: str | None = None


@dataclass(frozen=True, slots=True)
class Side:
    style: str = "thin"  # ECMA-376 ST_BorderStyle names: thin, medium, thick, double, dashed, dotted, hair, ...
    color: str | None = None


@dataclass(frozen=True, slots=True)
class Border:
    left: Side | None = None
    right: Side | None = None
    top: Side | None = None
    bottom: Side | None = None
    diagonal: Side | None = None
    diagonal_up: bool = False
    diagonal_down: bool = False


@dataclass(frozen=True, slots=True)
class Align:
    horizontal: str | None = None  # general (None), left, center, right, fill, justify, centerContinuous, distributed
    vertical: str | None = None  # bottom (None), top, center, justify, distributed
    wrap: bool = False
    indent: int = 0
    rotation: int = 0  # 0-180 as in ECMA-376 (91-180: clockwise), 255 stacked
    shrink: bool = False


@dataclass(frozen=True, slots=True)
class Style:
    font: Font = Font()
    fill: Fill | None = None
    border: Border | None = None
    align: Align | None = None
    numfmt: str = "General"
    locked: bool = True
    hidden: bool = False


@dataclass(slots=True)
class Cell:
    value: object = None
    kind: str | None = None
    formula: str | None = None  # Excel A1 grammar, no leading "="
    style: int = 0  # index into Workbook.styles
    array: str | None = None  # the range of an array formula, on its top left cell ("A1:B3")


# SpreadsheetML's paperSize numbers -> (width, height) in points: Letter, Legal, A3, A4, A5
PAPER = {1: (612.0, 792.0), 5: (612.0, 1008.0), 8: (841.9, 1190.6), 9: (595.3, 841.9), 11: (419.5, 595.3)}


@dataclass(slots=True)
class Page:
    """How a sheet is printed. Margins in inches as SpreadsheetML has them."""
    paper: tuple | None = None  # (width, height) in points, portrait; None: the application's default
    landscape: bool = False
    # left, right, top, bottom, header, footer; when a file gives none, the ones spreadsheet applications take
    margins: tuple = (0.75, 0.75, 1.0, 1.0, 0.5, 0.5)
    scale: int = 100
    fit: tuple | None = None  # (pages wide, pages tall), 0: as many as needed
    grid: bool = False  # print the gridlines
    center: tuple = (False, False)  # horizontally, vertically
    header: str = ""  # Excel's header and footer codes ("&CPage &P"); kept, written to SpreadsheetML only
    footer: str = ""
    # read for printing (sheet/pages.py); the .xlsx writer keeps these too, the .ods writer the order, first page and breaks
    headings: bool = False  # print the row numbers and column letters
    over_then_down: bool = False  # page order
    first_page: int | None = None  # the first page's number, None: the next one (1 to start with)
    row_breaks: tuple = ()  # manual breaks: a new page starts at each of these rows (0-based)
    col_breaks: tuple = ()
    first_header: str | None = None  # a different first page / even pages, when the file says so
    first_footer: str | None = None
    even_header: str | None = None
    even_footer: str | None = None
    hf_scale: bool = True  # headers and footers scaled with the sheet
    hf_margins: bool = True  # their left and right parts aligned with the page margins
    black_and_white: bool = False
    draft: bool = False


@dataclass(slots=True)
class Words:
    """The text of a shape: paragraphs ([(text, Font)], "left", "center" or "right"), where they stand in it ("top", "center",
    "bottom"), the room kept at its left, top, right and foot in points, and whether lines end at its edge."""
    paragraphs: list
    down: str = "top"
    insets: tuple = (7.2, 3.6, 7.2, 3.6)
    wrap: bool = True
    turn: float = 0.0  # degrees with the clock the text is turned in the shape: 90 or 270, its insets as they then lie


@dataclass(slots=True)
class Drawing:
    """A picture or a chart over the cells. Anchor offsets in points from the cell's top left."""
    kind: str  # "picture", "chart", "shape"
    start: tuple  # (row, row offset, col, col offset)
    end: tuple | None = None  # the same for the bottom right corner (two-cell anchor)
    size: tuple | None = None  # (width, height) in points (one-cell or absolute anchor)
    part: str | None = None  # a picture's part in the package
    chart: object = None  # a chart.Chart
    link: str | None = None  # where a click on it goes, as in Sheet.links
    shares: bool = False  # the anchor's offsets are shares of their column's width and row's height (Excel 97-2003)
    inside: tuple | None = None  # (left, top, width, height): the share of the anchor a member of a group has
    turn: float = 0.0  # degrees with the clock, of a picture or a shape's text (a shape's element says its own)
    shape: object = None  # a shapes.Shape
    words: object = None  # Words: a text box' or shape's
    frame: bool = True  # a chart whose file says nothing of a frame is given one


@dataclass(frozen=True, slots=True)
class Dxf:
    """The differences a conditional format makes to a cell: only what it says."""
    font: tuple = ()  # (Font field, value) pairs; underline "none": off
    fill: Fill | None = None
    sides: tuple = ()  # (Border field, Side) pairs
    numfmt: str | None = None


@dataclass(slots=True)
class Rule:
    """A conditional formatting rule (cfRule, ECMA-376 18.3.1.10), read for printing only."""
    type: str
    priority: int = 0
    stop: bool = False
    dxf: Dxf | None = None
    operator: str = ""
    formulas: tuple = ()
    text: str = ""
    rank: int = 10
    percent: bool = False
    bottom: bool = False
    above: bool = True
    equal: bool = False
    std_dev: int = 0
    cfvo: tuple = ()  # (type, value) of each point of a color scale or data bar
    colors: tuple = ()
    min_length: int = 10
    max_length: int = 90
    show_value: bool = True
    # a data bar: what its Excel 2010 twin says (a bar without one fades and starts at the cell's edge)
    gradient: bool = True
    bar_border: str | None = None
    negative: str | None = None  # the colour of bars below zero, None: the bar's own
    negative_border: str | None = None
    axis: str | None = None  # "automatic", "middle", "none"; None: no twin
    axis_color: str | None = None
    # an icon set (colors is not used): its name, per point whether the value itself is enough (else it must be more),
    # turned round, and an icon of its own for each step as (set, number) or ("NoIcons", 0)
    icon_set: str = ""
    gte: tuple = ()
    reverse: bool = False
    custom: tuple = ()


@dataclass(slots=True)
class Note:
    """A cell's comment or note: its text, who wrote it, the runs of the text when some have fonts of their own
    (as Sheet.rich has them) and whether it is shown without being pointed at."""
    text: str
    author: str = ""
    runs: tuple | None = None
    shown: bool = False


@dataclass(slots=True)
class Validation:
    """What may be typed into some cells (dataValidation, ECMA-376 18.3.1.32); see validation.py."""
    ranges: tuple  # (first row, first col, last row, last col), 0-based, inclusive
    type: str = "none"  # SpreadsheetML's: none, whole, decimal, list, date, time, textLength, custom
    operator: str = "between"
    formula1: str = ""  # as Cell.formula; a list typed out is '"a,b"'
    formula2: str = ""
    allow_blank: bool = False
    dropdown: bool = True  # a list's cell has its button
    show_input: bool = False
    show_error: bool = False
    error_style: str = "stop"  # "warning", "information"
    prompt_title: str = ""
    prompt: str = ""
    error_title: str = ""
    error: str = ""


@dataclass(slots=True)
class FilterColumn:
    """One column's criteria in an autofilter, one kind of them: values ticked, one or two comparisons, or the top
    or bottom ones; see filters.py."""
    col: int  # counted from the filter's first column
    values: tuple = ()  # the texts shown
    blank: bool = False  # with the empty cells
    custom: tuple = ()  # (operator, value), SpreadsheetML's operators and wildcards
    both: bool = False  # the two comparisons must both hold
    top: tuple | None = None  # (top rather than bottom, per cent rather than a count, how many)
    button: bool = True


@dataclass(slots=True)
class Sort:
    ref: tuple  # (first row, first col, last row, last col) of what is sorted
    keys: tuple = ()  # (range, descending)
    case_sensitive: bool = False
    across: bool = False  # columns are sorted, not rows


@dataclass(slots=True)
class AutoFilter:
    ref: tuple  # (first row, first col, last row, last col), the header row first
    columns: list = field(default_factory=list)  # FilterColumn
    sort: Sort | None = None


@dataclass(frozen=True, slots=True)
class Protection:
    """A protected sheet; see protection.py."""
    allowed: frozenset  # what may still be done, by SpreadsheetML's attribute names
    password: tuple = ()  # SpreadsheetML's (attribute, value) of its hash
    keyed: bool = False  # it has a password, in this or another form


@dataclass(slots=True)
class Outline:
    """The groups of a sheet's rows or columns; see outline.py."""
    runs: list = field(default_factory=list)  # (first, last, level from 1), in order
    closed: set = field(default_factory=set)  # the row or column that stands for a closed group
    before: bool = False  # it stands before its group (above, to the left), not after


@dataclass(slots=True)
class Sheet:
    name: str
    state: str = "visible"  # "visible", "hidden", "veryHidden"
    rows: dict = field(default_factory=dict)  # row (0-based) -> {col (0-based) -> Cell}
    col_widths: dict = field(default_factory=dict)  # col -> width in points
    col_hidden: set = field(default_factory=set)
    col_styles: dict = field(default_factory=dict)  # col -> style index
    row_heights: dict = field(default_factory=dict)  # row -> height in points (set by hand)
    row_hidden: set = field(default_factory=set)
    rest_hidden: int | None = None  # the first of the rows hidden all the way to the sheet's end, which hold nothing
    merges: list = field(default_factory=list)  # (first row, first col, last row, last col), 0-based, inclusive
    freeze: tuple | None = None  # (rows, cols) frozen at the top and the left
    default_width: float | None = None  # points; None: the format's own default
    default_height: float | None = None
    usual_height: float | None = None  # what the file says a row of the base font takes, when nobody set it by hand
    show_grid: bool = True
    zoom: int = 100  # per cent the sheet is shown at (10 to 400)
    right_to_left: bool = False
    page: Page = field(default_factory=Page)
    drawings: list = field(default_factory=list)  # Drawing, read for printing only
    links: list = field(default_factory=list)  # hyperlinks: (r1, c1, r2, c2, where it goes); see links.py
    rich: dict = field(default_factory=dict)  # (row, col) -> the runs of a text cell (see RICH); plain cells have none
    notes: dict = field(default_factory=dict)  # (row, col) -> Note, the comments on cells; see notes.py
    validations: list = field(default_factory=list)  # Validation
    autofilter: AutoFilter | None = None
    sort: Sort | None = None  # a sort state of the sheet's own, beside the filter's
    protection: Protection | None = None
    # conditional formatting, read for printing only: (ranges, [Rule, ...]) by element
    conditions: list = field(default_factory=list)
    printed: bool = True  # False: not printed (.ods says so)
    tab_color: str | None = None
    row_outline: Outline = field(default_factory=Outline)
    col_outline: Outline = field(default_factory=Outline)
    extended_rules: list = field(default_factory=list)  # the types of Excel 2010 rules that have no plain twin

    def cell(self, row: int, col: int) -> Cell | None:
        r = self.rows.get(row)
        return r.get(col) if r else None

    def hides(self, row: int) -> bool:
        return row in self.row_hidden or self.rest_hidden is not None and row >= self.rest_hidden

    def hide_unlisted(self, listed: set) -> None:
        """Hide every row that a file whose rows are hidden by default doesn't name."""
        listed = listed | {r for r, cells in self.rows.items() if cells}
        last = max((r for r in listed if r not in self.row_hidden or self.rows.get(r)), default=-1)
        self.row_hidden = {r for r in range(last + 1) if r not in listed or r in self.row_hidden}
        self.rest_hidden = last + 1 if last + 1 < MAX_ROWS else None

    def set(self, row: int, col: int, cell: Cell) -> None:
        if not (0 <= row < MAX_ROWS and 0 <= col < MAX_COLS):
            raise ValueError("cell out of the sheet")
        r = self.rows.get(row)
        if r is None:
            r = self.rows[row] = {}
        r[col] = cell

    def extent(self) -> tuple[int, int]:
        """(rows, cols) holding a value or a style: one past the last of each, 0 when empty."""
        rows = cols = 0
        for r, cells in self.rows.items():
            if cells:
                rows = max(rows, r + 1)
                cols = max(cols, max(cells) + 1)
        for r1, c1, r2, c2 in self.merges:
            rows, cols = max(rows, r2 + 1), max(cols, c2 + 1)
        return rows, cols

    def sorted_rows(self):
        for r in sorted(self.rows):
            cells = self.rows[r]
            if cells:
                yield r, sorted(cells.items())


@dataclass(slots=True)
class Name:
    name: str
    formula: str  # Excel grammar without "=": "Sheet1!$A$1:$B$4", a constant, or an expression
    sheet: int | None = None  # index of the sheet it belongs to, None: the workbook
    hidden: bool = False


@dataclass(slots=True)
class Workbook:
    sheets: list = field(default_factory=list)
    styles: list = field(default_factory=lambda: [Style()])  # 0: the default
    names: list = field(default_factory=list)
    active: int = 0
    date1904: bool = False
    circles: tuple | None = None  # formulas may go in circles: (rounds, the change they stop at)
    as_shown: bool = False  # formulas use numbers as their formats show them
    locked: bool = False  # sheets can't be added, moved, renamed or shown (its password is not kept)
    # what the reader left out or changed, by line, with how often (shown to the person)
    lost: Counter = field(default_factory=Counter)
    theme: dict | None = None  # its colours by name (dk1, lt1, accent1 ...), and "minor": the font of its text
    pictures: dict = field(default_factory=dict)  # name -> bytes, of a file whose pictures are no parts of a package
    dxfs: list = field(default_factory=list)  # Dxf, what conditional formatting rules name by index
    # sheets that are only a chart, read for printing only: (the number of worksheets before it, Sheet with that one drawing)
    chart_sheets: list = field(default_factory=list)
    media: dict = field(default_factory=dict)  # part -> bytes, of the pictures a package's drawings show (for the writers)
    unprinted: int = 0  # drawings the reader left out as hidden or not to be printed (the writers name them)

    def note(self, line: str, count: int = 1) -> None:
        self.lost[line] += count


def split_runs(text: str, marks: list) -> tuple | None:
    """The runs of a string from the formatting runs of the binary formats, [(first character, Font or None)], characters
    counted in UTF-16 units. Marks out of order or past the end are left out; None when no font is left, or a mark
    splits a character."""
    raw = text.encode("utf-16-le", "surrogatepass")
    n = len(raw) // 2
    kept: list = []
    for at, font in marks[:MAX_RUNS]:
        if (kept[-1][0] if kept else -1) < at < n:
            kept.append((at, font))
    if not any(font is not None for _at, font in kept):
        return None
    if kept[0][0]:
        kept.insert(0, (0, None))
    ends = [at for at, _font in kept[1:]] + [n]
    runs = [(raw[2 * a:2 * b].decode("utf-16-le", "surrogatepass"), font) for (a, font), b in zip(kept, ends, strict=True)]
    return tuple(runs) if "".join(t for t, _f in runs) == text else None


class StyleTable:
    """Styles made unique as they are read: index(style) gives the workbook's index of an equal style."""

    def __init__(self, wb: Workbook):
        self.wb = wb
        self.index_of = {s: i for i, s in enumerate(wb.styles)}

    def index(self, style: Style) -> int:
        i = self.index_of.get(style)
        if i is None:
            i = self.index_of[style] = len(self.wb.styles)
            self.wb.styles.append(style)
        return i


def naive(*args: int) -> dt.datetime:
    """A date and time as a sheet holds it: with no time zone."""
    return dt.datetime(*args)  # noqa: DTZ001 - a spreadsheet's dates and times carry no time zone


EPOCH_1900 = naive(1899, 12, 30)
EPOCH_1904 = naive(1904, 1, 1)


def serial_to_datetime(x: float, date1904: bool = False) -> dt.datetime:
    """An Excel serial day number as a date (1900 system: day 60, the 29 February 1900 Excel counts, is
    taken as 28 February; days before 1 March 1900 are one day off from the serial, as in Excel)."""
    if date1904:
        base = EPOCH_1904
    else:
        base = EPOCH_1900 if x >= 60 else naive(1899, 12, 31)
    ms = round(x * 86_400_000)
    return base + dt.timedelta(milliseconds=ms)


def datetime_to_serial(d: dt.datetime | dt.date, date1904: bool = False) -> float:
    if not isinstance(d, dt.datetime):
        d = naive(d.year, d.month, d.day)
    if date1904:
        delta = d - EPOCH_1904
    else:
        delta = d - EPOCH_1900
        if delta.days < 61:  # before 1 March 1900
            delta = d - naive(1899, 12, 31)
    return delta.days + (delta.seconds * 1000 + delta.microseconds // 1000) / 86_400_000


def timedelta_to_days(t: dt.timedelta) -> float:
    return t.days + (t.seconds * 1000 + t.microseconds // 1000) / 86_400_000


def col_letter(c: int) -> str:
    s = ""
    c += 1
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def col_number(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def ref(row: int, col: int) -> str:
    return f"{col_letter(col)}{row + 1}"
