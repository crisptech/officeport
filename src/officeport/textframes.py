"""Text frames (Word's framePr, 17.3.1.11, and what .doc and .rtf have for it): paragraphs that stand out of the flow. The
readers leave a frame's properties on its paragraphs as "frame" (named as in a .docx, in twips); `gather` makes objects of
them: neighbours with the same frame share it, and it is anchored to the paragraph after them."""

from __future__ import annotations

from dataclasses import replace

from .model import Document, Floating, Inline, Paragraph, Table

ALIGN = ("left", "center", "right", "inside", "outside")
V_ALIGN = ("top", "center", "bottom", "inside", "outside")


def _pt(value) -> float:
    try:
        return max(min(int(value) / 20.0, 1584.0), -1584.0)
    except (TypeError, ValueError):
        return 0.0


def _int(value, usual: int) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return usual


def made(frame: dict) -> Floating:
    """The object a frame is, its text still to come."""
    v_rel = {"page": "page", "text": "paragraph"}.get(frame.get("vAnchor"), "margin")
    v_align = frame.get("yAlign") if v_rel != "paragraph" and frame.get("yAlign") in V_ALIGN else None
    height = max(_pt(frame.get("h")), 0.0)
    exact = frame.get("hRule") == "exact"
    cap = max(min(_int(frame.get("lines"), 1), 10), 1) if frame.get("dropCap") in ("drop", "margin") else 0
    if cap:  # beside the text of the paragraph after it, or out in its margin
        frame = {k: v for k, v in frame.items() if k not in ("hAnchor", "vAnchor", "x", "y", "xAlign", "yAlign")}
        v_rel, v_align, exact, height = "paragraph", None, False, 0.0
    gap, side = _pt(frame.get("vSpace")), _pt(frame.get("hSpace"))
    made = Floating(max(_pt(frame.get("w")), 0.0), height if exact else 0.0, "textbox",
                    {"page": "page", "margin": "margin"}.get(frame.get("hAnchor"), "column"),
                    _pt(frame.get("x")), frame.get("xAlign") if frame.get("xAlign") in ALIGN else None, v_rel, _pt(frame.get("y")), v_align,
                    wrap={"none": "none", "notBeside": "topAndBottom"}.get(frame.get("wrap"), "square"), dist=(gap, gap), apart=(side, side),
                    insets=(0.0, 0.0, 0.0, 0.0), frame=True, least=0.0 if exact else height, cap=cap)
    if frame.get("dropCap") == "margin":
        made.h_align = "before"
    return made


def drop(para: Paragraph, lines: int, length: int, distance: float) -> None:
    """Makes a drop capital of a paragraph's first letters (OpenDocument's style:drop-cap), as high as so many lines."""
    taken, rest, left = [], [], length
    for item in para.items:
        if left > 0 and item.kind == "t" and item.text:
            taken.append(replace(item, text=item.text[:left]))
            if len(item.text) > left:
                rest.append(replace(item, text=item.text[left:]))
            left -= len(item.text)
        elif left > 0 and item.kind != "anchor":
            break
        else:
            rest.append(item)
    if left > 0 or not taken or lines < 2:
        return
    line = para.pp.get("line", 240) / 240.0 if para.pp.get("line_rule", "auto") == "auto" else 1.0
    for item in taken:  # its top level with that of a capital of the first line (0.7 of the size), its foot with the last line's
        size = item.rp.get("sz", 12.0)
        item.rp = {**item.rp, "sz": round(size + (lines - 1) * 1.15 * size * line / 0.7, 1)}
    letter = Floating(0.0, 0.0, "textbox", "column", v_rel="paragraph", wrap="square", insets=(0.0, 0.0, 0.0, 0.0), frame=True, cap=lines,
                      apart=(0.0, distance), blocks=[Paragraph({}, taken, taken[0].rp)])
    para.items = [Inline("anchor", "", para.mark_rp, letter), *rest]


def framed(f: Floating) -> dict:
    """What `made` read, for a writer."""
    out = {"w": f.width, "h": f.height or f.least, "hRule": "exact" if f.height else None,
           "hSpace": f.apart[0], "vSpace": f.dist[0], "wrap": {"none": "none", "topAndBottom": "notBeside"}.get(f.wrap, "around"),
           "vAnchor": {"page": "page", "margin": "margin"}.get(f.v_rel, "text"),
           "hAnchor": {"page": "page", "margin": "margin"}.get(f.h_rel, "text"),
           "xAlign": f.h_align, "x": None if f.h_align else f.h_off, "yAlign": f.v_align, "y": None if f.v_align else f.v_off}
    if f.cap:
        out = {"dropCap": "margin" if f.h_align == "before" else "drop", "lines": str(f.cap), "hSpace": f.apart[1] or f.apart[0],
               "wrap": "around", "vAnchor": "text", "hAnchor": "text"}
    return {k: v if isinstance(v, str) else str(round(v * 20)) for k, v in out.items() if v}


def of(para: Paragraph) -> tuple[list, list]:
    """The text frames anchored in a paragraph that a writer can put before it as paragraphs, and its other items."""
    found = [i.data for i in para.items if i.kind == "anchor" and isinstance(i.data, Floating) and i.data.frame
             and i.data.chart is None and i.data.blocks and all(isinstance(b, Paragraph) for b in i.data.blocks)]
    return found, [i for i in para.items if not any(i.data is f for f in found)] if found else para.items


def gather(blocks: list) -> None:
    """Makes objects of the framed paragraphs in some blocks, those of cells too."""
    out: list = []
    frame = waiting = None

    def alone(section=None) -> None:
        nonlocal frame, waiting
        rp = waiting.blocks[0].mark_rp
        out.append(Paragraph({}, [Inline("anchor", "", rp, waiting)], rp, section=section))
        frame = waiting = None

    for block in blocks:
        if isinstance(block, Table):
            for row in block.rows:
                for cell in row.cells:
                    gather(cell.blocks)
        elif isinstance(block, Paragraph):
            own = block.pp.get("frame")
            if own is not None:
                if waiting is not None and own != frame:
                    alone()
                if waiting is None:
                    frame, waiting = own, made(own)
                block.pp = {k: v for k, v in block.pp.items() if k != "frame"}
                waiting.blocks.append(block)
                if block.section is not None:  # the frame ends its section
                    section, block.section = block.section, None
                    alone(section)
                continue
            if waiting is not None:
                block.items.insert(0, Inline("anchor", "", block.mark_rp, waiting))
                frame = waiting = None
        out.append(block)
    if waiting is not None:
        alone()
    blocks[:] = out


def gather_all(doc: Document) -> None:
    gather(doc.blocks)
    sections = [b.section for b in doc.blocks if isinstance(b, Paragraph) and b.section is not None]
    for section in (*sections, doc.final_section):
        for kinds in (section.headers, section.footers):
            for blocks in kinds.values():
                if blocks:
                    gather(blocks)
