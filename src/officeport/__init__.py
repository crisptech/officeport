"""officeport: Office documents laid out as pages.

Reads a Word document (.docx, .docm, .dotx, and Word 97-2003 .doc, .dot), an OpenDocument text (.odt), an RTF
document, a Hangul document (.hwp HWP 5, .hwpx) or a WordPerfect 6+ document (.wpd, text and tables), lays it out with fixed
pages and writes a PDF with real text. Draws a PowerPoint presentation (.pptx, .pptm, .potx, .potm, .ppsx, .ppsm) or
an OpenDocument presentation or drawing (.odp, .otp, .odg, .otg) one slide or drawing page a page, and a Visio drawing
(.vsdx, .vsdm, .vstx, .vstm, .vssx, .vssm) one drawing page a page (convert_slides). Text is measured by typeport; the PDF is written through bookport's PDF writer.
Also rewrites a .docm or .dotx as a .docx, a .pptm, .potx or .ppsx as a .pptx and a .xlsm or .xltx as a .xlsx
(to_docx, to_pptx, to_xlsx: the same parts, the macro project left out), and writes a Word, OpenDocument or RTF
document as .docx, .odt, .rtf, .txt or .html from its document model (write_document), and an Excel 97-2003 workbook as .xlsx
(write_workbook).
"""

from __future__ import annotations

import os
import struct
from pathlib import Path

import typeport

from .errors import OfficeportError, keep_apart

__version__ = "0.1.0"
__all__ = ["SHEETS", "SLIDES", "VISIO", "WORD_KINDS", "OfficeportError", "__version__", "convert", "convert_slides",
           "convert_workbook", "read_document", "to_docx", "to_pptx", "to_xlsx", "write_document", "write_slides",
           "write_workbook"]

# document kinds laid out as pages
_WORDPERFECT = ("wpd", "wp5", "w51")  # one reader tells the versions apart by the header
WORD_KINDS = ("docx", "docm", "dotx", "odt", "ott", "rtf", "doc", "dot", "hwp", "hwpx", "wpd")


def to_docx(source: str | Path, target: str | Path) -> dict:
    """A .docm, .dotm or .dotx rewritten as a .docx: every part kept byte for byte, the macro project left out, the
    main part's content type a document's (officeport.repack). Returns what was left out and what changed."""
    from .repack import to_docx as rewrite
    return rewrite(source, target)


def read_document(source: str | Path, kind: str | None = None):
    """A Word document, OpenDocument text or RTF document read into officeport's document model (model.Document)."""
    kind = (kind or Path(source).suffix).lower().lstrip(".")
    if kind in ("odt", "ott"):
        from . import odt
        return odt.read(source)
    if kind == "rtf":
        from . import rtf
        return rtf.read(source)
    if kind in ("doc", "dot"):
        from . import doc
        return doc.read(source)
    if kind in ("hwp", "hwpx"):
        from . import hwp
        return hwp.read(source)
    if kind in _WORDPERFECT:
        from . import wpd
        return wpd.read(source)
    if kind not in ("docx", "docm", "dotx", "dotm"):
        raise OfficeportError(f"Not a Word, OpenDocument text or RTF document: .{kind}")
    from . import docx
    return docx.read(source)


def write_document(source: str | Path, target: str | Path, kind: str | None = None, into: str | None = None) -> dict:
    """A Word document, OpenDocument text or RTF document (or any of WORD_KINDS) written as another of those kinds (into: "odt",
    "docx", "rtf", plain text "txt" or "html"; taken
    from the target's name when not given), from the document model, so the pages look as the source's do.
    Returns what was written and, by name, what could not be written ("not_written") or was not read ("not_read")."""
    into = (into or Path(target).suffix).lower().lstrip(".")
    if into not in ("odt", "docx", "rtf", "txt", "html"):
        raise OfficeportError(f"officeport does not write .{into} documents")
    keep_apart(source, target)
    doc = read_document(source, kind)
    if into == "odt":
        from . import odtwrite as writer
    elif into == "docx":
        from . import docxwrite as writer
    elif into == "rtf":
        from . import rtfwrite as writer
    elif into == "html":
        from . import html as writer
    else:
        from . import txtwrite as writer
    report = writer.write(doc, target, source)
    report["not_read"] = {k: v for k, v in sorted(doc.unsupported.items()) if v}  # what the reader left out
    return report


def write_workbook(source: str | Path, target: str | Path, kind: str | None = None, into: str | None = None) -> dict:
    """A spreadsheet (Excel 97-2003 .xls and .xlt included) written as another kind (into: "xlsx", "ods", "csv" or
    "tsv"; taken from the target's name when not given), through officeport.sheet's workbook model: values, formats,
    styles, merges, names and page setup travel; what could not be written is named in "not_written"."""
    from . import sheet

    into = (into or Path(target).suffix).lower().lstrip(".")
    if into not in sheet.WRITES:
        raise OfficeportError(f"officeport does not write .{into} spreadsheets")
    keep_apart(source, target)
    wb = sheet.read(source, kind)
    sheet.write(wb, target, into)
    return {"sheets": len(wb.sheets), "not_written": dict(wb.lost)}


def to_pptx(source: str | Path, target: str | Path) -> dict:
    """A .pptm, .potx, .potm, .ppsx or .ppsm rewritten as a .pptx, as to_docx does for Word (officeport.repack)."""
    from .repack import to_pptx as rewrite
    return rewrite(source, target)


def to_xlsx(source: str | Path, target: str | Path) -> dict:
    """A .xlsm, .xltx or .xltm rewritten as a .xlsx, as to_docx does for Word (officeport.repack)."""
    from .repack import to_xlsx as rewrite
    return rewrite(source, target)

# presentation kinds drawn one slide a page (officeport.pptx; .odp, .otp, .odg and .otg read by officeport.odp, .ppt, .pps and
# .pot by officeport.ppt), and Visio drawings one page a page (officeport.vsdx)
VISIO = ("vsdx", "vsdm", "vstx", "vstm", "vssx", "vssm")
SLIDES = ("pptx", "pptm", "potx", "potm", "ppsx", "ppsm", "odp", "otp", "odg", "otg", "ppt", "pps", "pot", *VISIO)


def write_slides(source: str | Path, target: str | Path, kind: str | None = None, fmt: str | None = None) -> dict:
    """A presentation (any of SLIDES) written from the slide model the drawing uses: as an OpenDocument presentation
    (.odp, officeport.odpwrite: masters and layouts as master pages, shapes with their geometry, text with paragraph,
    text and list styles, pictures, tables, charts, backgrounds and notes), or, when the target ends in .pptx, as a
    PowerPoint presentation (officeport.pptxwrite: the model's PresentationML parts in a fresh package, masters,
    layouts and a theme, pictures, tables, charts and notes); fmt ("odp" or "pptx") says which when the target's
    name doesn't. Returns the slide, picture and chart counts and, by
    name, what could not be written ("not_written")."""
    from . import odpwrite, pptxwrite

    keep_apart(source, target)
    try:
        if (fmt or Path(target).suffix).lower().lstrip(".") == "pptx":
            return pptxwrite.write(source, target, kind)
        return odpwrite.write(source, target, kind)
    except OfficeportError:
        raise
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, typeport.TypeportError) as e:
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The presentation cannot be written ({type(e).__name__})") from None


def convert_slides(source: str | Path, target: str | Path | None = None, kind: str | None = None) -> dict:
    """Draws a PowerPoint or OpenDocument presentation as a PDF, one slide a page at the slide size (hidden slides
    left out), or a Visio drawing, one foreground page a page at its own size (background pages behind)."""
    from . import odp, pdf, pptx
    from .fonts import FontBook

    keep_apart(source, target)
    kind = (kind or Path(source).suffix).lower().lstrip(".")
    out = pdf.PdfOut(source)
    try:
        if kind in ("ppt", "pps", "pot"):
            from . import ppt as reader
        elif kind in VISIO:
            from . import vsdx as reader
        else:
            reader = odp if kind in ("odp", "otp", "odg", "otg") else pptx
        pages, painter = reader.layout(source, FontBook())
        if kind in ("ppt", "pps", "pot"):
            out.source, out.blobs = None, painter.deck.blobs  # pictures from the Pictures stream
        data = out.write(pages) if target is not None else b""
    except OfficeportError:
        raise
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, typeport.TypeportError) as e:
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The presentation cannot be drawn ({type(e).__name__})") from None
    if target is not None:
        Path(target).write_bytes(data)
    unsupported = dict(painter.unsupported)
    fonts = painter.engine.fonts
    for name, count in {**fonts.notes, **out.notes}.items():
        unsupported[name] = unsupported.get(name, 0) + count
    return {
        "pages": len(pages),
        "fonts_asked": sorted(fonts.asked),
        "fonts_missing": dict(sorted(fonts.missing.items())),
        "unsupported": {k: v for k, v in sorted(unsupported.items()) if v},
    }


# spreadsheet kinds laid out as pages (officeport.sheet reads them; officeport.sheet.pages prints them)
SHEETS = ("xlsx", "xlsm", "xltx", "xltm", "xlsb", "ods", "ots", "csv", "tsv", "dbf", "xls", "xlt")
_DRAWN = "Charts, pictures and shapes left out"  # the model's note for the writers: the pages draw what they read
_CONDITIONS = "Conditional formatting left out"  # likewise: the pages name the rules they don't draw
_CHART_SHEETS = "Chart sheets and dialog sheets left out"  # likewise: the pages draw the chart sheets they read


def convert_workbook(wb, target: str | Path | None, source: str | Path | None = None, kind: str = "xlsx",
                     name: str = "") -> dict:
    """Prints a workbook (officeport.sheet's model) as a PDF the way a spreadsheet application prints it.

    `source` is the file the workbook was read from (for its pictures), `kind` its kind (column widths are counted
    differently in Excel's files and in OpenDocument), `name` what &F in a header or footer shows."""
    from . import pdf
    from .fonts import FontBook
    from .sheet import pages as sheet_pages

    keep_apart(source, target)
    fonts = FontBook()
    out = pdf.PdfOut(source if kind in ("xlsx", "xlsm", "xltx", "xltm", "xlsb") else None, wb.pictures)
    try:
        pages, notes = sheet_pages.layout(wb, fonts, kind, name or (Path(source).name if source else ""))
        data = out.write(pages) if target is not None else b""
    except OfficeportError:
        raise
    except (ArithmeticError, LookupError, TypeError, ValueError, AttributeError, RecursionError, MemoryError,
            struct.error, typeport.TypeportError) as e:
        if os.environ.get("OFFICEPORT_DEBUG"):
            raise
        raise OfficeportError(f"The workbook cannot be laid out ({type(e).__name__})") from None
    if target is not None:
        Path(target).write_bytes(data)
    unsupported = {k: v for k, v in wb.lost.items() if k not in (_DRAWN, _CONDITIONS)}
    if wb.chart_sheets:  # the readers count them among what a workbook's writers leave out; these have their pages
        unsupported[_CHART_SHEETS] = unsupported.get(_CHART_SHEETS, 0) - sum(bool(s.drawings) for _k, s in wb.chart_sheets)
    from .sheet.kept import held
    for line, count in {**held(wb), **notes, **fonts.notes, **out.notes}.items():  # a page shows none of what is held
        unsupported[line] = unsupported.get(line, 0) + count
    return {
        "pages": len(pages),
        "fonts_asked": sorted(fonts.asked),
        "fonts_missing": dict(sorted(fonts.missing.items())),
        "unsupported": {k: v for k, v in sorted(unsupported.items()) if v},
    }


def convert(source: str | Path, target: str | Path | None = None, kind: str | None = None) -> dict:
    """Lays out a Word document (.docx, .docm, .dotx), an OpenDocument text (.odt, .ott), an RTF document (.rtf), a
    spreadsheet (SHEETS) or a presentation (SLIDES, through convert_slides) and writes it as a PDF (when a target is given). `kind` names the file's kind when its name
    doesn't.

    Returns a report: the page count, the fonts the document asks for and the ones that are not
    installed (with what stood in for them), and, by name, everything the document needs that is
    not done yet with how often it occurs. Nothing is dropped silently.
    """
    from . import docx, layout, pdf
    from .fonts import FontBook

    keep_apart(source, target)
    kind = (kind or Path(source).suffix).lower().lstrip(".")
    if kind in SHEETS:
        from . import sheet
        return convert_workbook(sheet.read(source, kind), target, source, kind)
    if kind in SLIDES:
        return convert_slides(source, target, kind)
    if kind in ("odt", "ott"):
        from . import odt
        doc = odt.read(source)
    elif kind == "rtf":
        from . import rtf
        doc = rtf.read(source)
    elif kind in ("doc", "dot"):
        from . import doc as word97
        doc = word97.read(source)
    elif kind in ("hwp", "hwpx"):
        from . import hwp
        doc = hwp.read(source)
    elif kind in _WORDPERFECT:
        from . import wpd
        doc = wpd.read(source)
    else:
        doc = docx.read(source)
    out = pdf.PdfOut(source if kind not in ("rtf", "doc", "dot", "hwp", "hwpx", *_WORDPERFECT) else None, doc.pictures)
    try:
        pages, engine = layout.layout(doc, FontBook(doc.font_table, word_lines=kind not in ("hwp", "hwpx")))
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
