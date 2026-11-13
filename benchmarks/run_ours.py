"""Convert every corpus document with deskport, for scoring: work/m4/ours/<name>.pdf and .json.

Usage: python benchmarks/run_ours.py [--corpus <folder>] [--only <text in name>]

Each document is converted in this process (the speed benchmark, speed.py, starts a fresh process
per document instead). The .json beside each PDF is deskport's own report: fonts asked for and
missing, and what the document needs that is not done.
"""

from __future__ import annotations

import argparse
import json
import sys
import time
import traceback
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # the scripts run with python -I

from common import DEFAULT_CORPUS, WORK, pairs  # noqa: E402

import deskport  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    ap.add_argument("--only", default="")
    ap.add_argument("--trace", action="store_true")
    args = ap.parse_args()
    out = WORK / "ours"
    out.mkdir(parents=True, exist_ok=True)
    failed = 0
    for pair in pairs(args.corpus):
        if args.only not in pair["name"]:
            continue
        target = out / (pair["name"] + ".pdf")
        start = time.perf_counter()
        try:
            report = deskport.convert(pair["docx"], target)
        except Exception as e:  # noqa: BLE001 - a failure is a result to report
            failed += 1
            target.unlink(missing_ok=True)
            report = {"error": f"{type(e).__name__}: {e}"}
            if args.trace:
                traceback.print_exc()
        seconds = time.perf_counter() - start
        (out / (pair["name"] + ".json")).write_text(json.dumps(report, indent=1, ensure_ascii=False), encoding="utf-8")
        print(f"{pair['name'][:40]:40} {seconds:5.2f} s  pages {report.get('pages', '-')}/{pair['pages']}  "
              f"{report.get('error', '')}", flush=True)
    print(f"done, {failed} failed", flush=True)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
