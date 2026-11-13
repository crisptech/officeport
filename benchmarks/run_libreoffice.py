"""Convert every corpus document with LibreOffice, for scoring: work/m4/lo/<name>.pdf.

Usage: python benchmarks/run_libreoffice.py [--corpus <folder>] [--only <text in name>]
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # the scripts run with python -I

from common import DEFAULT_CORPUS, WORK, libreoffice_to_pdf, pairs  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    ap.add_argument("--only", default="")
    args = ap.parse_args()
    out = WORK / "lo"
    out.mkdir(parents=True, exist_ok=True)
    failed = 0
    for pair in pairs(args.corpus):
        if args.only not in pair["name"]:
            continue
        target = out / (pair["name"] + ".pdf")
        if target.exists():
            continue
        try:
            seconds = libreoffice_to_pdf(pair["docx"], target, timeout=300)
            print(f"{pair['name']}: {seconds:.1f} s", flush=True)
        except RuntimeError as e:
            failed += 1
            print(f"{pair['name']}: FAILED {e}", flush=True)
        time.sleep(0.5)
    print(f"done, {failed} failed", flush=True)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
