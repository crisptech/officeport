"""Wall time per document, deskport against LibreOffice, and the installed sizes.

Usage: python benchmarks/speed.py [--corpus <folder>] [--runs 3]

Each document is converted in a fresh process by each engine, the two taking turns file by file
(the same file can take twice as long from one minute to the next on a busy computer, so separate
passes would compare the minutes, not the engines). LibreOffice runs as Latheport runs it:
headless, with a private profile that already exists, its process start included. The medians go
to work/m4/extra.json, which score.py puts into the results file.
"""

from __future__ import annotations

import argparse
import json
import statistics
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # the scripts run with python -I

from common import DEFAULT_CORPUS, ROOT, WORK, libreoffice_to_pdf, pairs, soffice  # noqa: E402


def ours(docx: Path, out: Path) -> float:
    start = time.perf_counter()
    done = subprocess.run([sys.executable, "-I", "-m", "deskport", str(docx), str(out)], capture_output=True, check=False)
    elapsed = time.perf_counter() - start
    if done.returncode != 0 or not out.exists():
        raise RuntimeError(f"deskport failed with exit code {done.returncode}")
    return elapsed


def folder_size(folder: Path, suffixes: tuple | None = None) -> int:
    total = 0
    for path in folder.rglob("*"):
        if path.is_file() and "__pycache__" not in path.parts and (suffixes is None or path.suffix in suffixes):
            total += path.stat().st_size
    return total


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--corpus", type=Path, default=DEFAULT_CORPUS)
    ap.add_argument("--runs", type=int, default=3)
    args = ap.parse_args()
    scratch = WORK / "speed"
    scratch.mkdir(parents=True, exist_ok=True)
    rows = []
    failures = 0
    for pair in pairs(args.corpus):
        times: dict[str, list[float]] = {"ours": [], "libreoffice": []}
        for _ in range(args.runs):
            for engine, convert in (("ours", ours), ("libreoffice", libreoffice_to_pdf)):
                target = scratch / f"{engine}.pdf"
                target.unlink(missing_ok=True)
                try:
                    times[engine].append(convert(pair["docx"], target))
                except RuntimeError as e:
                    failures += 1
                    print(f"{pair['name']}: {engine} FAILED: {e}", flush=True)
                time.sleep(0.3)  # a pause between processes keeps the load moderate
        row = {"name": pair["name"], "pages": pair["pages"]}
        for engine, values in times.items():
            row[engine + "_seconds"] = round(statistics.median(values), 3) if len(values) == args.runs else None
        rows.append(row)
        print(f"{pair['name'][:40]:40} ours {row['ours_seconds']}  libreoffice {row['libreoffice_seconds']}", flush=True)
    both = [r for r in rows if r["ours_seconds"] is not None and r["libreoffice_seconds"] is not None]
    typeport = ROOT.parent / "typeport"
    library = typeport / "python" / "typeport"
    lo = soffice()
    sizes = {
        "deskport_python_bytes": folder_size(ROOT / "src" / "deskport", (".py",)),
        "typeport_python_and_library_bytes": folder_size(library, (".py", ".dll", ".so", ".dylib")),
        "libreoffice_install_bytes": folder_size(lo.parent.parent) if lo else None,
        "note": "deskport also needs bookport's PDF writer, which Latheport already ships, and the fonts of the system",
    }
    result = {"speed": {
        "method": f"fresh process per document, engines taking turns, {args.runs} runs each, medians, seconds",
        "documents": rows,
        "failures": failures,
        "median_of_documents": {
            "ours": round(statistics.median(r["ours_seconds"] for r in both), 3) if both else None,
            "libreoffice": round(statistics.median(r["libreoffice_seconds"] for r in both), 3) if both else None},
        "total": {"ours": round(sum(r["ours_seconds"] for r in both), 2),
                  "libreoffice": round(sum(r["libreoffice_seconds"] for r in both), 2)},
        "ours_faster_in": sum(r["ours_seconds"] < r["libreoffice_seconds"] for r in both),
        "compared": len(both)}, "sizes": sizes}
    (WORK / "extra.json").write_text(json.dumps(result, indent=1), encoding="utf-8")
    print(json.dumps({k: v for k, v in result["speed"].items() if k != "documents"}, indent=1))
    print(json.dumps(sizes, indent=1))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
