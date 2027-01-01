"""Comments (notes) on cells: read from SpreadsheetML's comments parts, threaded ones as plain text (ECMA-376 18.7,
[MS-XLSX] 2.3.16), from BIFF8's NoteSh records ([MS-XLS] 2.4.179) and OpenDocument's office:annotation; written to
SpreadsheetML with the VML drawing Excel shows them through, and to OpenDocument."""

from __future__ import annotations

import re
import struct

from ..errors import OfficeportError
from . import xmlio
from .model import MAX_COLS, MAX_ROWS, Note, Sheet, Workbook, col_letter

LEFT_OUT = "Comments left out"
THREADS = "Threaded comments kept as plain ones"
CONTROLS = "Form controls left out"
MAX_NOTES = 100_000  # of one workbook
MAX_TEXT = 32767  # characters a cell's comment holds in Excel

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_THREADED = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CT_COMMENTS = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing"


def add(wb: Workbook, sheet: Sheet, row: int, col: int, note: Note) -> None:
    if not (0 <= row < MAX_ROWS and 0 <= col < MAX_COLS):
        return
    if (row, col) not in sheet.notes and sum(len(s.notes) for s in wb.sheets) + len(sheet.notes) >= MAX_NOTES:
        wb.note(LEFT_OUT)
        return
    if len(note.text) > MAX_TEXT:
        note.text, note.runs = note.text[:MAX_TEXT], None
        wb.note("Comments longer than a cell holds cut short")
    sheet.notes[(row, col)] = note


# ---- SpreadsheetML

def read_xlsx(pkg, part: str, sheet: Sheet, wb: Workbook, runs_of, parse_ref) -> None:
    """The comments of the worksheet in `part`. runs_of(element, text) gives a comment's runs."""
    rels = pkg.rels(part)
    if not rels:
        return
    found = {}
    for typ, target in rels.values():
        kind = typ.rsplit("/", 1)[-1]
        if kind in ("comments", "threadedComment", "vmlDrawing") and pkg.has(target):
            found[kind] = target
    try:
        if "comments" in found:
            _legacy(pkg.xml(found["comments"]), sheet, wb, runs_of, parse_ref)
        if "threadedComment" in found:
            _threaded(pkg, found["threadedComment"], sheet, wb, parse_ref)
    except OfficeportError:
        wb.note(LEFT_OUT)
    if "vmlDrawing" in found:
        try:
            _vml(pkg.read(found["vmlDrawing"]), sheet, wb)
        except OfficeportError:
            wb.note(CONTROLS)


def _legacy(root, sheet: Sheet, wb: Workbook, runs_of, parse_ref) -> None:
    authors = [a.text or "" for a in root.iterfind(f"{{{_NS}}}authors/{{{_NS}}}author")]
    for c in root.iterfind(f"{{{_NS}}}commentList/{{{_NS}}}comment"):
        at = parse_ref(c.get("ref") or "")
        body = c.find(f"{{{_NS}}}text")
        if at is None or body is None:
            wb.note(LEFT_OUT)
            continue
        pieces = []
        for child in body:  # <t>, or <r><t>; not the phonetic runs
            tag = xmlio.local(child.tag)
            t = child if tag == "t" else child.find(f"{{{_NS}}}t") if tag == "r" else None
            if t is not None:
                pieces.append(t.text or "")
        text = xmlio.unescape_x("".join(pieces))
        try:
            who = authors[int(c.get("authorId") or 0)]
        except (ValueError, IndexError):
            who = ""
        add(wb, sheet, *at, Note(text, who, runs_of(body, text)))


def _threaded(pkg, part: str, sheet: Sheet, wb: Workbook, parse_ref) -> None:
    """Threads become one plain comment each; where the file also has the plain comment Excel writes beside a thread,
    that one stays. Either way the thread itself is lost, which is named."""
    people = {}
    for name in pkg.members:
        if name.startswith("xl/persons/") and name.endswith(".xml"):
            for p in pkg.xml(name).iter(f"{{{_THREADED}}}person"):
                people[p.get("id")] = p.get("displayName") or ""
    threads: dict = {}
    for c in pkg.xml(part).iter(f"{{{_THREADED}}}threadedComment"):
        at = parse_ref(c.get("ref") or "")
        if at is None:
            wb.note(LEFT_OUT)
            continue
        threads.setdefault(at, []).append((people.get(c.get("personId"), ""), c.findtext(f"{{{_THREADED}}}text") or ""))
    for at, said in threads.items():
        wb.note(THREADS)
        if at in sheet.notes:
            continue
        first, *replies = said
        text = "\n".join([first[1], *(f"{who}: {what}" if who else what for who, what in replies)])
        add(wb, sheet, *at, Note(text, first[0]))


def _vml(data: bytes, sheet: Sheet, wb: Workbook) -> None:
    """Which comments are shown, and whether the drawing holds anything besides comments (form controls)."""
    text = data.decode("utf-8", "replace")
    for piece in text.split("</x:ClientData>")[:-1]:
        start = piece.rfind("<x:ClientData")
        if start < 0:
            continue
        piece = piece[start:]
        kind = re.match(r"<x:ClientData\s+ObjectType\s*=\s*[\"'](\w+)", piece)
        if kind is None or kind.group(1) != "Note":
            wb.note(CONTROLS)
            continue
        row, col = re.search(r"<x:Row>\s*(\d{1,7})\s*</x:Row>", piece), re.search(r"<x:Column>\s*(\d{1,5})\s*</x:Column>", piece)
        if row and col and re.search(r"<x:Visible\s*(?:/>|>\s*(?:True)?\s*</x:Visible>)", piece):
            note = sheet.notes.get((int(row.group(1)), int(col.group(1))))
            if note is not None:
                note.shown = True


def xlsx_parts(sheet: Sheet, index: int, t_xml, rpr_xml) -> tuple[str, str]:
    """A sheet's comments part and its VML drawing (index: the sheet's number, from 1)."""
    authors: dict = {}
    listed, shapes = [], []
    for k, ((r, c), note) in enumerate(sorted(sheet.notes.items())):
        who = authors.setdefault(note.author, len(authors))
        if note.runs and "".join(t for t, _f in note.runs) == note.text:
            body = "".join(f"<r>{'' if f is None else rpr_xml(f)}{t_xml(t)}</r>" for t, f in note.runs)
        else:
            body = t_xml(note.text)
        listed.append(f'<comment ref="{col_letter(c)}{r + 1}" authorId="{who}"><text>{body}</text></comment>')
        left, top = min(c + 1, MAX_COLS - 3), min(max(r - 1, 0), MAX_ROWS - 5)
        shown = "visible" if note.shown else "hidden"
        shapes.append(
            f'<v:shape id="_x0000_s{index * 1024 + k + 1}" type="#_x0000_t202" style="position:absolute;'
            f'margin-left:0;margin-top:0;width:108pt;height:60pt;z-index:{k + 1};visibility:{shown}" '
            'fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/>'
            '<v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div>'
            '</v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>'
            f"<x:Anchor>{left}, 15, {top}, 2, {left + 2}, 15, {top + 4}, 2</x:Anchor><x:AutoFill>False</x:AutoFill>"
            f"<x:Row>{r}</x:Row><x:Column>{c}</x:Column>" + ("<x:Visible/>" if note.shown else "")
            + "</x:ClientData></v:shape>")
    comments = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="{_NS}"><authors>'
                + "".join(f"<author>{xmlio.text(a)}</author>" for a in authors)
                + f"</authors><commentList>{''.join(listed)}</commentList></comments>")
    vml = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
           'xmlns:x="urn:schemas-microsoft-com:office:excel">'
           f'<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{index}"/></o:shapelayout>'
           '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
           '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
           + "".join(shapes) + "</xml>")
    return comments, vml


def rels_xml(index: int) -> str:
    return (f'<Relationship Id="rIdVml" Type="{_REL}vmlDrawing" Target="../drawings/vmlDrawing{index}.vml"/>'
            f'<Relationship Id="rIdComments" Type="{_REL}comments" Target="../comments{index}.xml"/>')


# ---- Excel 97-2003

def note_record(d: bytes, ustr) -> tuple | None:
    """A NoteSh record: (row, column, shown, the id of the object holding its text, the author)."""
    if len(d) < 11:
        return None
    row, col, flags, ident = struct.unpack_from("<HHHH", d, 0)
    return row, col, bool(flags & 2), ident, ustr(d, 8)[0]


# ---- OpenDocument

def odf_xml(note: Note, paras: str) -> str:
    """An office:annotation; paras: its text as text:p elements."""
    shown = "true" if note.shown else "false"
    who = f"<dc:creator>{xmlio.plain(note.author)}</dc:creator>" if note.author else ""
    return f'<office:annotation office:display="{shown}">{who}{paras}</office:annotation>'
