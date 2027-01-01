"""Score our PDFs and LibreOffice's against Word's, on one scale: benchmarks/results/m4-word.json.

Usage: python benchmarks/score.py [--corpus <folder>] [--controls-only] [--out <json>]

Reads work/m4/ours/<name>.pdf (from run_ours.py) and work/m4/lo/<name>.pdf (from run_libreoffice.py).
A PDF that is missing is reported as missing, never as a score. The controls run first: the scale
must call Word's PDF perfect against itself, call another document's PDF near zero, and move the
position numbers by 3 points for a copy shifted by 3 points.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # the scripts run with python -I

from common import DEFAULT_CORPUS, ROOT, WORK, pairs
from scoring import extract, score, shifted_copy

ENGINES = ("ours", "libreoffice")
FOLDERS = {"ours": "ours", "libreoffice": "lo"}
# (key, higher is better)
MEASURES = (("line_agreement", True), ("page_break_agreement", True), ("position_median", False), ("position_p95", False),
            ("picture_mean", True), ("picture_worst_quarter", True))


def controls(corpus: Path, cache: Path) -> list[dict]:
    by_name = {p["name"][:3]: p for p in pairs(corpus)}
    a, b = by_name["018"], by_name["012"]
    ref = extract(a["ref"], cache)
    out = []

    def check(name: str, got: dict, expect: dict) -> None:
        ok = True
        for key, (low, high) in expect.items():
            value = got.get(key)
            if isinstance(value, bool):
                value = float(value)
            ok = ok and value is not None and low <= value <= high
        out.append({"control": name, "expected": {k: list(v) for k, v in expect.items()},
                    "got": {k: got.get(k) for k in expect}, "pass": ok})

    check("Word's PDF against itself is perfect", score(ref, ref),
          {"page_count_equal": (1, 1), "line_agreement": (100, 100), "page_break_agreement": (100, 100),
           "position_median": (0, 0), "position_p95": (0, 0), "picture_mean": (1, 1), "picture_worst_quarter": (1, 1)})
    check("another document's PDF scores near zero", score(ref, extract(b["ref"], cache)),
          {"page_count_equal": (0, 0), "line_agreement": (0, 3), "page_break_agreement": (0, 0), "picture_mean": (0, 0.2),
           "picture_worst_quarter": (0, 0.1)})
    WORK.mkdir(parents=True, exist_ok=True)
    right = WORK / "control-shift-right.pdf"
    shifted_copy(a["ref"], right, 3, 0)
    check("a copy shifted 3 points right moves the left edge by 3", score(ref, extract(right)),
          {"line_agreement": (100, 100), "left_median": (2.99, 3.01), "left_p95": (2.99, 3.01), "baseline_median": (0, 0.01),
           "position_median": (2.99, 3.01), "picture_mean": (0, 0.9)})
    down = WORK / "control-shift-down.pdf"
    shifted_copy(a["ref"], down, 0, 3)
    check("a copy shifted 3 points down moves the baseline by 3", score(ref, extract(down)),
          {"line_agreement": (100, 100), "baseline_median": (2.99, 3.01), "baseline_p95": (2.99, 3.01),
           "left_median": (0, 0.01), "position_median": (2.99, 3.01), "picture_mean": (0, 0.9)})
    return out


def compare(documents: list[dict]) -> dict:
    """On each measure: in how many documents ours beats, ties or loses to LibreOffice."""
    out = {}
    for key, higher in (*MEASURES, ("page_count_equal", True)):
        wins = ties = losses = not_compared = 0
        for doc in documents:
            ours, lo = doc["engines"].get("ours"), doc["engines"].get("libreoffice")
            a = ours.get(key) if ours and "error" not in ours else None
            b = lo.get(key) if lo and "error" not in lo else None
            if a is None or b is None:
                not_compared += 1
                continue
            a, b = float(a), float(b)
            if a == b:
                ties += 1
            elif (a > b) == higher:
                wins += 1
            else:
                losses += 1
        out[key] = {"ours_better": wins, "tie": ties, "ours_worse": losses, "not_compared": not_compared}
    return out


def totals(documents: list[dict], engine: str) -> dict:
    rows = [d["engines"][engine] for d in documents if engine in d["engines"] and "error" not in d["engines"][engine]]
    if not rows:
        return {"documents": 0}
    lines = sum(r["ref_lines"] for r in rows)
    breaks = sum(r["page_breaks"] for r in rows)
    pages = sum(max(r["pages"], r["ref_pages"]) for r in rows)

    def mean(key: str) -> float | None:
        values = [r[key] for r in rows if r.get(key) is not None]
        return round(sum(values) / len(values), 3) if values else None

    return {
        "documents": len(rows),
        "page_count_equal": sum(r["page_count_equal"] for r in rows),
        "line_agreement": round(100 * sum(r["lines_matched"] for r in rows) / lines, 1) if lines else None,
        "page_break_agreement": round(100 * sum(r["page_breaks_same"] for r in rows) / breaks, 1) if breaks else None,
        "position_median_mean_of_documents": mean("position_median"),
        "position_p95_mean_of_documents": mean("position_p95"),
        "picture_mean_weighted_by_pages": round(
            sum(r["picture_mean"] * max(r["pages"], r["ref_pages"]) for r in rows) / pages, 3) if pages else None,
        "picture_worst_quarter_mean_of_documents": mean("picture_worst_quarter"),
    }


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    ap.add_argument("--out", type=Path, default=ROOT / "benchmarks" / "results" / "m4-word.json")
    ap.add_argument("--controls-only", action="store_true")
    # The controls test the scale, on two documents of the first set (018 and 012) that they were made for; a
    # held-out set scored with the same scale runs them there.
    ap.add_argument("--controls-corpus", type=Path, default=None)
    args = ap.parse_args()
    cache = WORK / "cache"
    ctl = controls(args.controls_corpus or args.corpus, cache)
    for c in ctl:
        print(("PASS " if c["pass"] else "FAIL ") + c["control"], c["got"])
    if not all(c["pass"] for c in ctl):
        print("the controls do not hold: no scores are written")
        return 1
    if args.controls_only:
        return 0
    documents = []
    for pair in pairs(args.corpus):
        ref = extract(pair["ref"], cache)
        doc = {"name": pair["name"], "pages": pair["pages"], "tags": pair["tags"], "doubts": pair["doubts"], "engines": {}}
        for engine in ENGINES:
            pdf = WORK / FOLDERS[engine] / (pair["name"] + ".pdf")
            if not pdf.exists():
                doc["engines"][engine] = {"error": "no PDF"}
                continue
            try:
                doc["engines"][engine] = score(ref, extract(pdf, cache if engine == "libreoffice" else None))
            except Exception as e:  # noqa: BLE001 - a PDF pdfium cannot read is a result, not a crash
                doc["engines"][engine] = {"error": f"unreadable PDF: {type(e).__name__}"}
        info = WORK / "ours" / (pair["name"] + ".json")
        if info.exists():
            doc["ours_report"] = json.loads(info.read_text(encoding="utf-8"))
        documents.append(doc)
        row = "  ".join(
            f"{e[:4]}: " + (f"pg {'=' if s['page_count_equal'] else 'x'} ln {s['line_agreement']} br "
                            f"{s['page_break_agreement']} pos {s['position_median']}/{s['position_p95']} pic "
                            f"{s['picture_mean']}/{s['picture_worst_quarter']}" if "error" not in s else s["error"])
            for e, s in doc["engines"].items())
        print(f"{pair['name'][:28]:28} {row}", flush=True)
    result = {
        "what": "Word documents laid out as pages, measured against the PDF Microsoft Word exported",
        "scale": "see benchmarks/scoring.py",
        "controls": ctl,
        "documents": documents,
        "totals": {e: totals(documents, e) for e in ENGINES},
        "ours_against_libreoffice": compare(documents),
    }
    extra = WORK / "extra.json"  # speed and sizes, from speed.py
    if extra.exists():
        result.update(json.loads(extra.read_text(encoding="utf-8")))
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(result, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
    print(json.dumps(result["totals"], indent=1))
    print(json.dumps(result["ours_against_libreoffice"], indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
