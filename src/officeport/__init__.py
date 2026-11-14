"""officeport: Office documents laid out as pages.

Reads a Word document (.docx), lays it out with fixed pages and writes a PDF with real text.
Text is measured by typeport; the PDF is written through bookport's PDF writer.
"""

from __future__ import annotations

import os
import struct
from pathlib import Path

import typeport

from .errors import OfficeportError

__version__ = "0.0.1"
__all__ = ["OfficeportError", "__version__", "convert"]


def convert(source: str | Path, target: str | Path | None = None) -> dict:
    """Lays out a .docx file and writes it as a PDF (when a target is given).

    Returns a report: the page count, the fonts the document asks for and the ones that are not
    installed (with what stood in for them), and, by name, everything the document needs that is
    not done yet with how often it occurs. Nothing is dropped silently.
    """
    from . import docx, layout, pdf
    from .fonts import FontBook

    doc = docx.read(source)
    out = pdf.PdfOut(source)
    try:
        pages, engine = layout.layout(doc, FontBook(doc.font_table))
        data = out.write(pages) if target is not None else b""
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, typeport.TypeportError) as e:
        # Values in a damaged document that the layout cannot work with: an error for the
        # person, not a crash. OFFICEPORT_DEBUG=1 shows where it happened.
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The document cannot be laid out ({type(e).__name__})") from None
    if target is not None:
        Path(target).write_bytes(data)
    unsupported = dict(doc.unsupported)
    for name, count in {**engine.fonts.notes, **out.notes}.items():
        unsupported[name] = unsupported.get(name, 0) + count
    return {
        "pages": len(pages),
        "fonts_asked": sorted(engine.fonts.asked),
        "fonts_missing": dict(sorted(engine.fonts.missing.items())),
        "unsupported": {k: v for k, v in sorted(unsupported.items()) if v},
    }
