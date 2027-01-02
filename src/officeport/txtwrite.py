"""Plain text written from the document model: a line a paragraph, a table's cells a tab apart in a row (a cell's
own paragraphs a line each), tabs as tabs, line breaks as lines, footnotes and endnotes after the body, with the
same mark in brackets where the text refers to them and before the note. UTF-8."""

from __future__ import annotations

from pathlib import Path

from .html import Writer
from .model import Document, Floating, Paragraph, Picture, Table, held


class _Marks(dict):
    """The number of each footnote, by its id, and the mark the document gives each note."""

    def __init__(self):
        super().__init__()
        self.foot: dict = {}
        self.end: dict = {}


def _para(p: Paragraph, numbers: _Marks) -> str:
    out = []
    if p.label is not None and p.label.text:
        out.append(p.label.text + ("\t" if p.label.data == "tab" else " " if p.label.data == "space" else ""))
    for it in p.items:
        if it.kind == "t" and isinstance(it.data, tuple) and it.data[0] == "endnote":
            numbers.end[it.data[1]] = it.text
            out.append(f"[{it.text}]")
        elif it.kind in ("t", "math"):
            out.append(it.text)
        elif it.kind == "fn":
            number = numbers.setdefault(it.data, len(numbers) + 1)
            numbers.foot.setdefault(it.data, it.text)
            out.append(f"[{number}]")
        elif it.kind == "tab":
            out.append("\t")
        elif it.kind == "br" and it.data == "line":
            out.append("\n")
        elif it.kind in ("anchor", "img") and isinstance(it.data, (Floating, Picture)):
            out.append(" ".join(_lines(held(it.data)[0], numbers)))
    return "".join(out)


def _lines(blocks: list, numbers: _Marks) -> list[str]:
    lines = []
    for block in blocks:
        if isinstance(block, Paragraph):
            lines.append(_para(block, numbers))
        elif isinstance(block, Table):
            for row in block.rows:
                cells = ["\n".join(_lines(c.blocks, numbers)) for c in row.cells if c.vmerge != "continue"]
                lines.append("\t".join(cells))
    return lines


def _note(blocks: list, mark: str, own: str, numbers: _Marks) -> list[str]:
    """A note's lines, its mark before them; the number the note itself begins with isn't written again."""
    lines = _lines(Writer.strip_mark(blocks, own), numbers)
    if lines and mark:
        lines[0] = f"[{mark}] {lines[0].lstrip()}"
    return lines


def text(doc: Document) -> str:
    numbers = _Marks()
    lines = _lines(doc.blocks, numbers)
    # Number by first reference, independently of the order of the note IDs.
    for nid in sorted(doc.footnotes, key=str):
        numbers.setdefault(nid, len(numbers) + 1)
    for nid, number in list(numbers.items()):
        lines += _note(doc.footnotes.get(nid, []), str(number), numbers.foot.get(nid, ""), numbers)
    for k, blocks in enumerate(doc.endnotes):
        mark = numbers.end.get(doc.endnote_ids[k], "") if k < len(doc.endnote_ids) else ""
        lines += _note(blocks, mark, mark, numbers)
    return "\n".join(lines) + "\n"


def write(doc: Document, target: str | Path, source: str | Path | None = None) -> dict:
    body = text(doc)
    Path(target).write_text(body, encoding="utf-8", newline="\n")
    return {"lines": body.count("\n"), "not_written": {}}
