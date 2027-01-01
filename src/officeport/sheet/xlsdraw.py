"""Pictures, shapes, text boxes and charts over the cells of an Excel 97-2003 workbook: the pictures in the workbook's store
([MS-ODRAW] 2.2.20, 2.2.23), the shapes of each sheet with the cells they stand over ([MS-XLS] 2.5.193, OfficeArtClientAnchorSheet),
and the objects behind them (Obj, TxO and a chart's own records), which come in the order of the shapes that have one."""

from __future__ import annotations

import struct
from collections.abc import Callable

from .. import chart as charts
from .. import escher, ppt
from .model import MAX_COLS, MAX_ROWS, Drawing, Font, Words, Workbook
from .xlschart import Reader

CHART, DROPDOWN, NOTE = 5, 20, 25
CONTROLS = {7: "button", 11: "check box", 12: "option button", 13: "edit box", 14: "label", 16: "spinner", 17: "scroll bar", 18: "list", 19: "group box"}
MAX_SHAPES, MAX_DEPTH = 5000, 16
LEFT_OUT = "Pictures, charts and shapes in .xls workbooks that can't be read left out"


class Object:
    """What stands behind a shape: its kind, a chart's records, a text box' words."""

    __slots__ = ("across", "down", "ident", "kind", "recs", "runs", "text")

    def __init__(self, kind: int, ident: int = 0):
        self.ident = ident
        self.kind, self.recs, self.text, self.runs, self.across, self.down = kind, None, "", [], 1, 1


class Book:
    """The drawings of one workbook. `font(index)` gives a font of it, `color(index)` a colour, `code(index)` a number
    format, `area(tokens)` the (sheet, first row, last row, first column, last column) a formula names and `ref(tokens)`
    the same as a formula of today's files, "" for none."""

    def __init__(self, wb: Workbook, store: bytes, font: Callable, color: Callable, code: Callable, area: Callable, ref: Callable):
        self.wb, self.font, self.color, self.code, self.area, self.ref = wb, font, color, code, area, ref
        self.blips: list = []
        self.parts: dict = {}
        self.drawer = escher.Drawer(wb.lost, self.part)
        doc = ppt.Doc(store)
        for group in ppt.records(store, 0, len(store)):
            blips = doc.find(group, ppt.OA_BSTORE) if group.type == ppt.OA_DGG else None
            for k in doc.kids(blips) if blips is not None else []:
                at = k.a + 36 + store[k.a + 33] if k.type == ppt.OA_FBSE and k.b - k.a > 36 else k.a - 8
                self.blips.append(at if at + 8 <= k.b else None)
        self.store = store

    def part(self, k: int) -> str | None:
        """The name of the store's k-th picture among the workbook's, put there when it is first asked for."""
        if k not in self.parts:
            found = ppt.read_blip(self.store, self.blips[k - 1]) if 1 <= k <= len(self.blips) and self.blips[k - 1] is not None else None
            self.parts[k] = f"xls-picture-{k}.{found[0]}" if found else None
            if found:
                self.wb.pictures[self.parts[k]] = found[1]
        return self.parts[k]

    # --- a sheet

    def sheet(self, art: bytes, objects: list) -> list:
        """The drawings of a sheet, from the back to the front."""
        self.objects, self.next, self.left = objects, 0, MAX_SHAPES
        out: list = []
        doc = ppt.Doc(art)
        for top in ppt.records(art, 0, len(art)):
            for k in doc.kids(top) if top.type == ppt.OA_DG else []:
                if k.type == ppt.OA_SPGR:
                    self.members(doc, k, None, None, None, 0, out, True)
        return out

    def members(self, doc, group, anchor, units, room, depth: int, out: list, page: bool = False) -> None:
        """A group's shapes; `units` are its corners in its own measure and `room` the share of the anchor it has. The group of
        all shapes of a sheet (`page`) has no anchor of its own."""
        for n, k in enumerate(doc.kids(group)):
            if self.left <= 0 or depth > MAX_DEPTH:
                return
            if k.type == ppt.OA_SPGR:
                first = next((s for s in doc.kids(k) if s.type == ppt.OA_SP), None)
                if first is None:
                    continue
                about = self.about(doc, first)
                own, inside = (about["anchor"], (0.0, 0.0, 1.0, 1.0)) if page else (anchor, self.within(about["place"], units, room))
                self.members(doc, k, own, about["units"], inside, depth + 1, out)
            elif k.type == ppt.OA_SP:
                self.left -= 1
                about = self.about(doc, k)
                behind = None
                if about["object"]:
                    behind = self.objects[self.next] if self.next < len(self.objects) else None
                    self.next += 1
                if n == 0 or about["flags"] & 0x8:  # the group itself, or a shape that was deleted
                    continue
                own, inside = (about["anchor"], (0.0, 0.0, 1.0, 1.0)) if page else (anchor, self.within(about["place"], units, room))
                if own is not None:
                    made = self.drawing(about, behind, own, inside)
                    if made is not None:
                        out.append(made)

    @staticmethod
    def within(place, units, room) -> tuple:
        """The share of the anchor a member of a group has."""
        if place is None or units is None or units[2] == units[0] or units[3] == units[1]:
            return room
        x, y, w, h = room
        fx, fy = w / (units[2] - units[0]), h / (units[3] - units[1])
        left, right = sorted((place[0], place[2]))
        top, foot = sorted((place[1], place[3]))
        return x + (left - units[0]) * fx, y + (top - units[1]) * fy, (right - left) * fx, (foot - top) * fy

    @staticmethod
    def about(doc, sp) -> dict:
        out: dict = {"type": 0, "flags": 0, "props": {}, "anchor": None, "units": None, "place": None, "object": False}
        d = doc.data
        for k in doc.kids(sp):
            size = k.b - k.a
            if k.type == 0xF00A and size >= 8:
                out["type"], out["flags"] = k.inst, struct.unpack_from("<I", d, k.a + 4)[0]
            elif k.type == 0xF009 and size >= 16:
                out["units"] = struct.unpack_from("<4i", d, k.a)
            elif k.type == 0xF00F and size >= 16:
                out["place"] = struct.unpack_from("<4i", d, k.a)
            elif k.type == 0xF010 and size >= 18:
                _flags, c1, x1, r1, y1, c2, x2, r2, y2 = struct.unpack_from("<9H", d, k.a)
                if c1 <= c2 < MAX_COLS and r1 <= r2 < MAX_ROWS:  # in 1/1024 of a column's width and 1/256 of a row's height
                    out["anchor"] = ((r1, min(y1 / 256, 1.0), c1, min(x1 / 1024, 1.0)), (r2, min(y2 / 256, 1.0), c2, min(x2 / 1024, 1.0)))
            elif k.type == 0xF011:
                out["object"] = True
            elif k.type in (0xF00B, 0xF121, 0xF122):
                ppt.read_props(d, k, out["props"])
        return out

    def drawing(self, about: dict, behind: Object | None, anchor: tuple, inside: tuple) -> Drawing | None:
        props = about["props"]
        kind = behind.kind if behind is not None else 0
        if kind in (DROPDOWN, NOTE) or ppt.flag(props, 0x03BF, 0x2, False) or not ppt.flag(props, 0x03BF, 0x1, True):
            self.wb.unprinted += kind not in (DROPDOWN, NOTE)
            return None  # the button of a filter, a note, and what is hidden or not to be printed
        if kind in CONTROLS:
            self.wb.note("Form controls over cells left out")
            return None
        out = Drawing("shape", *anchor, shares=True, inside=None if inside == (0.0, 0.0, 1.0, 1.0) else inside)
        if kind == CHART:
            root = Reader(self.chart_font, self.color, self.code, self.fill, self.cells, self.ref).read(behind.recs or [])
            out.kind, out.chart = "chart", charts.read(root) if root is not None else None
            if out.chart is None:
                self.wb.note("Chart kinds not drawn yet left out")
                return None
            out.frame = False
            return out
        made = self.drawer.object(about["type"], about["flags"], props, 100.0, 100.0)
        if made.kind == "box":
            return None
        if made.kind == "picture" and made.chart is None:
            out.kind, out.part, out.turn = "picture", made.part, made.turn
            return out
        out.shape = made.chart
        if behind is not None and behind.text:
            out.words = self.words(behind, props)
        return out

    def fill(self, table: bytes):
        """What an art property table fills with, as DrawingML."""
        props: dict = {}
        for k in ppt.records(table, 0, len(table)):
            if k.type in (0xF00B, 0xF121, 0xF122):
                ppt.read_props(table, k, props)
        found = self.drawer.fill(props, self.drawer.rels, ppt.DEFAULT_SCHEME) if props else []
        return found[0] if found and found[0].tag.endswith("gradFill") else None

    def cells(self, tokens: bytes) -> list:
        """The values of the cells a chart's formula names: numbers, and the text of what is none."""
        from .shown import shown

        found = self.area(tokens)
        if found is None:
            return []
        sheet, r1, r2, c1, c2 = found
        out: list = []
        for cell in (sheet.cell(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)) if (r2 - r1 + 1) * (c2 - c1 + 1) <= charts.MAX_POINTS else ():
            if cell is None or cell.kind is None:
                out.append(None)
            elif cell.kind == "n":
                out.append(float(cell.value))
            else:
                out.append(shown(cell, self.wb.styles[cell.style].numfmt, self.wb.date1904)[0])
        return out

    def chart_font(self, index: int) -> tuple | None:
        font = self.font(index)
        return None if font is None else (font.name, font.size, font.bold, font.italic, font.color)

    def words(self, behind: Object, props: dict) -> Words:
        def inset(pid: int, usual: float) -> float:
            v = props.get(pid)
            return v / 12700 if isinstance(v, int) else usual
        starts = sorted({0, *(at for at, _font in behind.runs if at < len(behind.text))})
        looks = dict(reversed(behind.runs))
        paragraphs: list = [[]]
        font = self.font(looks.get(0, 0)) or Font()
        for at, stop in zip(starts, [*starts[1:], len(behind.text)], strict=True):
            font = self.font(looks[at]) or font if at in looks else font
            for k, line in enumerate(behind.text[at:stop].replace("\r", "").split("\n")):
                if k:
                    paragraphs.append([])
                if line:
                    paragraphs[-1].append((line, font))
        side = {2: "center", 3: "right"}.get(behind.across, "left")
        return Words([(runs, side) for runs in paragraphs], {2: "center", 3: "bottom"}.get(behind.down, "top"),
                     (inset(0x81, 7.2), inset(0x82, 3.6), inset(0x83, 7.2), inset(0x84, 3.6)), props.get(0x85) != 2)


def chart(book: Book, records: list) -> Drawing | None:
    """The chart of a chart sheet's records (type, data), as a drawing that has no place of its own."""
    root = Reader(book.chart_font, book.color, book.code, book.fill, book.cells, book.ref).read(records)
    made = charts.read(root) if root is not None else None
    return None if made is None else Drawing("chart", (), chart=made)


def text_object(behind: Object, d: bytes, following: list) -> None:
    """The words of a TxO record: how they stand, and in the records after it the characters and their fonts."""
    if len(d) < 14:
        return
    flags, count, runs = struct.unpack_from("<H", d)[0], struct.unpack_from("<H", d, 10)[0], struct.unpack_from("<H", d, 12)[0]
    behind.across, behind.down = flags >> 1 & 7, flags >> 4 & 7
    said, k = "", 0
    while k < len(following) and len(said) < count:
        part = following[k]
        said += part[1:].decode("utf-16-le" if part[:1] == b"\x01" else "latin-1", "replace")
        k += 1
    behind.text = said[:count]
    table = b"".join(following[k:])[:runs]
    behind.runs = [struct.unpack_from("<HH", table, at) for at in range(0, len(table) - 7, 8)][:-1]  # the last says where the text ends
