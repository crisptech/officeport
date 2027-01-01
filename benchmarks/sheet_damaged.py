"""Damaged spreadsheets through the page layout (M16 16d-2): mutated copies of workbooks are read, laid out on pages and
written as PDF in a child process capped at 2 GB (tests/memcap.py); each case must give pages or an OfficeportError,
never another exception (a crash), within 60 s (else a hang: the child, by its own PID, is stopped and the run goes
on with the next case).

    python benchmarks/sheet_damaged.py --seeds <folder of workbooks> --out <json> [--cases N]

Mutations: attribute values of the sheet, styles, drawing and page-setup parts set to extremes (0, -1, huge,
text, out-of-sheet references), number format codes garbled, a ZIP member cut short, bytes flipped in a binary or
text file, a file cut short."""

from __future__ import annotations

import argparse
import io
import json
import random
import re
import subprocess
import sys
import time
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
EXTREMES = ("0", "-1", "1", "99999999", "-99999999", "abc", "", "4294967296", "0.5", "1e9", "XFD1048577", "A0", "255",
            "400", "9", "1:1048576", "NaN", "inf")
_VALUE = re.compile(rb'((?:r|ref|s|t|min|max|width|ht|scale|fitToWidth|fitToHeight|paperSize|left|right|top|bottom|'
                    rb'header|footer|id|firstPageNumber|textRotation|indent|numFmtId|fontId|fillId|borderId|sz|val|'
                    rb'cx|cy|col|row|colOff|rowOff|rgb|theme|tint|localSheetId|formatCode|pageOrder|orientation|'
                    rb'number-columns-repeated|number-rows-repeated|number-columns-spanned|number-rows-spanned|'
                    rb'value|date-value|style-name)=")[^"]*"')
_TEXT = re.compile(rb">([^<]{1,40})<")


def mutate(data: bytes, kind: str, rng: random.Random) -> bytes:
    if kind in ("csv", "dbf"):
        b = bytearray(data)
        for _ in range(rng.randint(1, 12)):
            if b:
                b[rng.randrange(len(b))] = rng.randrange(256)
        if rng.random() < 0.2:
            b = b[:rng.randrange(1, len(b) + 1)]
        return bytes(b)
    try:
        zin = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        return data[:max(1, len(data) // 2)]
    names = zin.namelist()
    target = rng.choice([n for n in names if not n.endswith((".png", ".jpeg", ".jpg"))] or names)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            raw = zin.read(n)
            if n == target:
                how = rng.random()
                if how < 0.6 and _VALUE.search(raw):
                    hits = list(_VALUE.finditer(raw))
                    for m in rng.sample(hits, min(len(hits), rng.randint(1, 6))):
                        raw = raw.replace(m.group(0), m.group(1) + rng.choice(EXTREMES).encode() + b'"', 1)
                elif how < 0.75 and _TEXT.search(raw):
                    hits = list(_TEXT.finditer(raw))
                    for m in rng.sample(hits, min(len(hits), rng.randint(1, 4))):
                        raw = raw.replace(m.group(0), b">" + rng.choice([b"&P&N&&", b'"$"#,##0.0E+;;;@', b"[h]:mm:ss.000",
                                                                         b"99999999", b"-1", b"", b"&\"", b"# ??/??"]) + b"<", 1)
                elif how < 0.9:
                    b = bytearray(raw)
                    for _ in range(rng.randint(1, 8)):
                        if b:
                            b[rng.randrange(len(b))] = rng.randrange(256)
                    raw = bytes(b)
                else:
                    raw = raw[:rng.randrange(0, len(raw) + 1)]
            zout.writestr(n, raw)
    return out.getvalue()


def child(cases_file: str) -> None:
    sys.path.insert(0, str(HERE.parent / "tests"))
    import memcap
    memcap.cap(2048)
    import officeport
    from officeport import sheet
    cases = json.loads(Path(cases_file).read_text(encoding="utf-8"))
    for case in cases:
        start = time.perf_counter()
        status = "laid out"
        try:
            wb = sheet.read(case["path"], case["kind"])
            report = officeport.convert_workbook(wb, case["path"] + ".pdf", case["path"], case["kind"])
            status = f"laid out ({report['pages']} pages)"
        except officeport.OfficeportError as e:
            status = f"refused: {e}"[:120]
        except MemoryError:
            status = "refused: memory cap"
        except Exception as e:  # noqa: BLE001 - a crash is what this looks for
            status = f"CRASH {type(e).__name__}: {e}"[:200]
        Path(case["path"] + ".pdf").unlink(missing_ok=True)
        print(json.dumps({"id": case["id"], "status": status, "seconds": round(time.perf_counter() - start, 3)}), flush=True)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--seeds")
    ap.add_argument("--out")
    ap.add_argument("--work")
    ap.add_argument("--cases", type=int, default=600)
    ap.add_argument("--child")
    a = ap.parse_args()
    if a.child:
        child(a.child)
        return 0
    rng = random.Random(16_216)
    seeds = [p for p in sorted(Path(a.seeds).iterdir()) if p.suffix.lower() in
             (".xlsx", ".xlsm", ".xltx", ".xlsb", ".ods", ".csv", ".dbf") and p.stat().st_size < 400_000]
    work = Path(a.work)
    work.mkdir(parents=True, exist_ok=True)
    cases = []
    for i in range(a.cases):
        seed = seeds[i % len(seeds)]
        kind = seed.suffix.lower().lstrip(".")
        path = work / f"m{i:04d}.{kind}"
        path.write_bytes(mutate(seed.read_bytes(), kind, rng))
        cases.append({"id": i, "path": str(path), "kind": kind, "seed": seed.name})
    results: dict = {}
    todo = list(cases)
    while todo:
        (work / "cases.json").write_text(json.dumps(todo), encoding="utf-8")
        proc = subprocess.Popen([sys.executable, "-I", str(Path(__file__)), "--child", str(work / "cases.json")],
                                stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True)
        import threading
        last = [time.monotonic()]
        lines = []

        def reader(p=proc, lines=lines, last=last):
            for line in p.stdout:
                lines.append(line)
                last[0] = time.monotonic()

        t = threading.Thread(target=reader, daemon=True)
        t.start()
        while proc.poll() is None:
            if time.monotonic() - last[0] > 60:
                subprocess.run(["taskkill", "/PID", str(proc.pid), "/F"], capture_output=True, check=False)
                break
            time.sleep(0.2)
        proc.wait()
        t.join(5)
        done = set()
        for line in lines:
            r = json.loads(line)
            results[r["id"]] = r
            done.add(r["id"])
        rest = [c for c in todo if c["id"] not in done]
        if rest and len(rest) == len(todo) - len(done):
            first = rest[0]
            results[first["id"]] = {"id": first["id"], "status": f"HANG or the process died (exit {proc.returncode})",
                                    "seconds": None}
            rest = rest[1:]
        todo = rest
    rows = [dict(results[c["id"]], seed=c["seed"], kind=c["kind"]) for c in cases]
    summary = {"cases": len(rows),
               "laid_out": sum(r["status"].startswith("laid out") for r in rows),
               "refused": sum(r["status"].startswith("refused") for r in rows),
               "crashes": [r for r in rows if r["status"].startswith("CRASH")],
               "hangs_or_died": [r for r in rows if r["status"].startswith("HANG")],
               "slowest_seconds": max((r["seconds"] or 0) for r in rows)}
    Path(a.out).write_text(json.dumps({"summary": summary, "cases": rows}, indent=1), encoding="utf-8")
    print(json.dumps({k: (v if not isinstance(v, list) else len(v)) for k, v in summary.items()}, indent=1))
    for r in summary["crashes"][:20] + summary["hangs_or_died"][:10]:
        print(r)
    for c in cases:
        Path(c["path"]).unlink(missing_ok=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
