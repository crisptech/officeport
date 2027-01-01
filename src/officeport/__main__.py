"""Command line: python -m officeport INPUT OUTPUT [--report]

Both names' extensions say what the files are: every kind officeport reads becomes a .pdf, a text document also a .docx,
.odt, .rtf, .txt or .html, a workbook also a .xlsx, .ods, .csv or .tsv, a presentation or drawing also a .odp or .pptx."""

from __future__ import annotations

import json
import sys
from pathlib import Path

from . import (
    SHEETS,
    SLIDES,
    OfficeportError,
    convert,
    to_docx,
    to_pptx,
    to_xlsx,
    write_document,
    write_slides,
    write_workbook,
)

USAGE = """usage: python -m officeport INPUT OUTPUT [--report]
  any input                -> .pdf
  a text document          -> .docx .odt .rtf .txt .html
  a workbook               -> .xlsx .ods .csv .tsv
  a presentation, drawing  -> .odp .pptx"""

# the same document without its macros, every other part kept, instead of written anew
_REPACK = {**dict.fromkeys(("docm", "dotx", "dotm"), ("docx", to_docx)),
           **dict.fromkeys(("pptm", "potx", "potm", "ppsx", "ppsm"), ("pptx", to_pptx)),
           **dict.fromkeys(("xlsm", "xltx", "xltm"), ("xlsx", to_xlsx))}


def _writer(source: str, target: str):
    """What turns `source` into what `target` is named."""
    of, into = (Path(name).suffix.lower().lstrip(".") for name in (source, target))
    if into == "pdf":
        return convert
    if of in _REPACK and _REPACK[of][0] == into:
        return _REPACK[of][1]
    if of in SLIDES:
        kinds, writer = ("odp", "pptx"), write_slides
    elif of in SHEETS:
        kinds, writer = ("xlsx", "ods", "csv", "tsv"), write_workbook
    else:
        kinds, writer = ("docx", "odt", "rtf", "txt", "html"), write_document
    if into not in kinds:
        raise OfficeportError(f"The output's name has to end in .pdf or {', '.join('.' + k for k in kinds)} for this input")
    return writer


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    names = [a for a in args if not a.startswith("-")]
    unknown = [a for a in args if a.startswith("-") and a != "--report"]
    if unknown or len(names) != 2:
        if unknown and unknown[0] not in ("-h", "--help"):
            print(f"officeport: unknown option {unknown[0]}", file=sys.stderr)
        print(USAGE, file=sys.stderr)
        return 2
    try:
        result = _writer(*names)(*names)
    except (OfficeportError, OSError) as e:
        print(f"officeport: {e}", file=sys.stderr)
        return 1
    if "--report" in args:
        print(json.dumps(result, indent=1, ensure_ascii=True))
    return 0


if __name__ == "__main__":
    sys.exit(main())
