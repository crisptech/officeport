"""Show where a candidate PDF and Word's PDF part ways: the lines of a page side by side.

Usage: python benchmarks/diff.py <text in name> [--page N] [--engine ours|lo] [--all]

For each line of Word's page: its left edge and baseline, and the same for the candidate's line
with the same text when there is one ("--" when there is none). Then the candidate's lines that
Word does not have. A working tool for finding out how Word lays things out.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # the scripts run with python -I

from common import DEFAULT_CORPUS, WORK, pairs  # noqa: E402
from scoring import extract  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("name")
    ap.add_argument("--page", type=int, default=1)
    ap.add_argument("--engine", default="ours")
    ap.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    ap.add_argument("--all", action="store_true", help="also list the lines that agree")
    ap.add_argument("--limit", type=int, default=60)
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    pair = next(p for p in pairs(args.corpus) if args.name in p["name"])
    ref = extract(pair["ref"], WORK / "cache")
    cand = extract(WORK / args.engine / (pair["name"] + ".pdf"))
    p = args.page - 1
    print(f"{pair['name']}: Word {len(ref.lines)} pages, {args.engine} {len(cand.lines)} pages; page {args.page}")
    theirs: dict = {}
    for ln in cand.lines[p] if p < len(cand.lines) else []:
        theirs.setdefault(ln.text, []).append(ln)
    shown = 0
    for ln in ref.lines[p]:
        same = theirs.get(ln.text)
        if same:
            other = same.pop(0)
            if args.all or abs(other.x - ln.x) > 0.5 or abs(other.y - ln.y) > 0.5:
                print(f"  = {ln.x:7.2f} {ln.y:7.2f} | {other.x - ln.x:+7.2f} {other.y - ln.y:+7.2f} | {ln.size:4.1f} {ln.text[:70]}")
                shown += 1
        else:
            print(f"  W {ln.x:7.2f} {ln.y:7.2f} |       --      -- | {ln.size:4.1f} {ln.text[:70]}")
            shown += 1
        if shown >= args.limit:
            break
    shown = 0
    for rest in theirs.values():
        for ln in rest:
            print(f"  C {ln.x:7.2f} {ln.y:7.2f} |                 | {ln.size:4.1f} {ln.text[:70]}")
            shown += 1
            if shown >= args.limit:
                return 0
    return 0


if __name__ == "__main__":
    sys.exit(main())
