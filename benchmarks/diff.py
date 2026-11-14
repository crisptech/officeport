"""Show where a candidate PDF and Word's PDF part ways.

Usage: python benchmarks/diff.py <text in name> [--page N] [--engine ours|lo] [--all]
       python benchmarks/diff.py --first [<text in name>] [--engine ours|lo]

Without --first: the lines of one page side by side. For each line of Word's page: its left edge
and baseline, and the same for the candidate's line with the same text when there is one ("--"
when there is none). Then the candidate's lines that Word does not have.

With --first: for each document the first page and line where the candidate departs from Word
(Word's line, the candidate's line that is nearest to it, and Word's line just before), and how
many pages are lost from there on. A page is lost when the candidate has fewer than half of
Word's lines of that page on the same page. Documents are ranked by pages lost. Running heads and
feet are not taken as a first difference.

A working tool for finding out how Word lays things out.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # the scripts run with python -I

from common import DEFAULT_CORPUS, WORK, pairs
from scoring import Line, _digits, extract, first_line, running

FOLDERS = {"ours": "ours", "lo": "lo", "libreoffice": "lo"}


def _common_prefix(a: str, b: str) -> int:
    n = 0
    for x, y in zip(a, b, strict=False):
        if x != y:
            break
        n += 1
    return n


def first_difference(ref, cand) -> dict:
    """Where the candidate first departs from the reference, and what is lost after it."""
    # Running heads and feet, with a number of any length counted as one mark ("Page 9 of 55" and
    # "Page 10 of 55" are the same foot).
    masked = [[Line(re.sub(r"\d+", "0", ln.text), ln.x, ln.y, ln.size) for ln in page] for page in ref.lines]
    repeated = running(masked)
    elsewhere: dict[str, list[int]] = {}
    for q, page in enumerate(cand.lines):
        for ln in page:
            elsewhere.setdefault(ln.text, []).append(q)
    first = None
    numbers = None  # the first line that differs in its numbers only (a page count, a list number)
    per_page = []
    for p, page in enumerate(ref.lines):
        theirs: dict = {}
        masked_theirs: dict = {}
        if p < len(cand.lines):
            for ln in cand.lines[p]:
                theirs.setdefault(ln.text, []).append(ln)
                masked_theirs.setdefault(re.sub(r"\d+", "0", ln.text), ln)
        matched = 0
        for k, ln in enumerate(page):
            same = theirs.get(ln.text)
            if same:
                same.pop(0)
                matched += 1
            elif first is None:
                key = re.sub(r"\d+", "0", ln.text)
                if any((_digits(key), round(ln.y / 4) + d) in repeated for d in (-1, 0, 1)):
                    continue
                if key in masked_theirs:
                    if numbers is None:
                        numbers = (p + 1, k + 1, ln.text, masked_theirs[key].text)
                    continue
                first = (p, k)
        per_page.append((len(page), matched))
    total = sum(t for t, _m in per_page)
    matched = sum(m for _t, m in per_page)
    # The first page that starts with another line than Word's: where the pages begin to drift.
    start = None
    rep_ref, rep_cand = running(ref.lines), running(cand.lines)
    for p in range(1, len(ref.lines)):
        ours = first_line(cand.lines[p], rep_cand) if p < len(cand.lines) else ""
        if first_line(ref.lines[p], rep_ref) != ours:
            start = (p + 1, first_line(ref.lines[p], rep_ref), ours)
            break
    out = {"ref_pages": len(ref.lines), "pages": len(cand.lines), "lines": total, "matched": matched, "first": None,
           "pages_lost": 0, "pages_after": 0, "numbers": numbers, "start": start}
    if first is None:
        return out
    p, k = first
    line = ref.lines[p][k]
    lost = [q for q in range(p, len(per_page)) if per_page[q][0] and per_page[q][1] * 2 < per_page[q][0]]
    out["pages_lost"] = len(lost)
    out["pages_after"] = len(per_page) - p
    near = None
    kind = "the text is nowhere in the candidate"
    if p < len(cand.lines) and cand.lines[p]:
        best = max(cand.lines[p], key=lambda c: _common_prefix(c.text, line.text))
        if _common_prefix(best.text, line.text) >= min(4, len(line.text)):
            near, kind = best, "the line breaks elsewhere"
        else:
            near = min(cand.lines[p], key=lambda c: abs(c.y - line.y))
    if line.text in elsewhere:
        kind = "the line is on page " + ", ".join(str(q + 1) for q in elsewhere[line.text][:3])
    out["first"] = {"page": p + 1, "line": k + 1, "word": line, "before": ref.lines[p][k - 1] if k else None,
                    "near": near, "kind": kind}
    return out


def report_first(args) -> int:
    rows = []
    for pair in pairs(args.corpus):
        if args.name and args.name not in pair["name"]:
            continue
        pdf = WORK / FOLDERS[args.engine] / (pair["name"] + ".pdf")
        if not pdf.exists():
            print(f"{pair['name']}: no PDF")
            continue
        ref = extract(pair["ref"], WORK / "cache")
        rows.append((pair["name"], first_difference(ref, extract(pdf))))
    rows.sort(key=lambda r: (-r[1]["pages_lost"], r[1]["matched"] - r[1]["lines"]))
    for name, d in rows:
        share = 100 * d["matched"] / d["lines"] if d["lines"] else 0.0
        head = f"{name[:34]:34} Word {d['ref_pages']:3} p, {args.engine} {d['pages']:3} p; lines {share:5.1f} %"
        f = d["first"]
        if f is None:
            print(head + ("; no difference" if d["numbers"] is None else "; numbers differ only"))
        else:
            print(head + f"; first difference page {f['page']} line {f['line']}; pages lost {d['pages_lost']} of "
                  f"{d['pages_after']}; lines lost {d['lines'] - d['matched']}")
        if args.brief:
            continue
        if d["numbers"] is not None:
            p, k, word, ours = d["numbers"]
            print(f"    numbers differ first on page {p} line {k}: Word {word[:50]} | {args.engine} {ours[:50]}")
        if d["start"] is not None:
            p, word, ours = d["start"]
            print(f"    page {p} is the first to start with another line: Word {word[:50]} | {args.engine} {ours[:50]}")
        if f is None:
            continue
        if f["before"] is not None:
            print(f"    before {f['before'].x:7.2f} {f['before'].y:7.2f} {f['before'].size:4.1f} {f['before'].text[:90]}")
        print(f"    Word   {f['word'].x:7.2f} {f['word'].y:7.2f} {f['word'].size:4.1f} {f['word'].text[:90]}")
        if f["near"] is not None:
            print(f"    {args.engine:6} {f['near'].x:7.2f} {f['near'].y:7.2f} {f['near'].size:4.1f} {f['near'].text[:90]}")
        print(f"    ({f['kind']})")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("name", nargs="?", default="")
    ap.add_argument("--page", type=int, default=1)
    ap.add_argument("--engine", default="ours")
    ap.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    ap.add_argument("--all", action="store_true", help="also list the lines that agree")
    ap.add_argument("--limit", type=int, default=60)
    ap.add_argument("--first", action="store_true", help="the first difference of each document, ranked by pages lost")
    ap.add_argument("--brief", action="store_true", help="with --first: one line per document")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if args.first:
        return report_first(args)
    pair = next(p for p in pairs(args.corpus) if args.name in p["name"])
    ref = extract(pair["ref"], WORK / "cache")
    cand = extract(WORK / FOLDERS.get(args.engine, args.engine) / (pair["name"] + ".pdf"))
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
