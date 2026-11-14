"""Command line: python -m officeport in.docx out.pdf [--report]"""

from __future__ import annotations

import json
import sys

from . import OfficeportError, convert


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    report = "--report" in args
    args = [a for a in args if a != "--report"]
    if len(args) != 2:
        print("usage: python -m officeport in.docx out.pdf [--report]", file=sys.stderr)
        return 2
    try:
        result = convert(args[0], args[1])
    except OfficeportError as e:
        print(f"officeport: {e}", file=sys.stderr)
        return 1
    if report:
        print(json.dumps(result, indent=1, ensure_ascii=True))
    return 0


if __name__ == "__main__":
    sys.exit(main())
