"""Plain text written from the document model: a line a paragraph, a table's cells a tab apart in a row (a cell's
own paragraphs a line each), tabs as tabs, line breaks as lines, footnotes and endnotes after the body. UTF-8."""

from __future__ import annotations

from pathlib import Path

from .model import Document, Floating, Paragraph, Picture, Table, held


def _para(p: Paragraph) -> str:
    out = []
    if p.label is not None and p.label.text:
        out.append(p.label.text + ("\t" if p.label.data == "tab" else " " if p.label.data == "space" else ""))
    for it in p.items:
        if it.kind in ("t", "math"):
            out.append(it.text)
        elif it.kind == "tab":
            out.append("\t")
        elif it.kind == "br" and it.data == "line":
            out.append("\n")
        elif it.kind in ("anchor", "img") and isinstance(it.data, (Floating, Picture)):
            out.append(" ".join(_lines(held(it.data)[0])))
    return "".join(out)


def _lines(blocks: list) -> list[str]:
    lines = []
    for block in blocks:
        if isinstance(block, Paragraph):
            lines.append(_para(block))
        elif isinstance(block, Table):
            for row in block.rows:
                cells = ["\n".join(_lines(c.blocks)) for c in row.cells if c.vmerge != "continue"]
                lines.append("\t".join(cells))
    return lines


def text(doc: Document) -> str:
    lines = _lines(doc.blocks)
    notes = [b for _, b in sorted(doc.footnotes.items(), key=lambda kv: str(kv[0]))] + list(doc.endnotes)
    for blocks in notes:
        lines += _lines(blocks)
    return "\n".join(lines) + "\n"


def write(doc: Document, target: str | Path, source: str | Path | None = None) -> dict:
    body = text(doc)
    Path(target).write_text(body, encoding="utf-8", newline="\n")
    return {"lines": body.count("\n"), "not_written": {}}
