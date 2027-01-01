"""Damaged documents through write_document (M16 16c-3): mutated copies of Word documents are written as .odt and of
OpenDocument texts as .docx, in a child process capped at 2 GB (tests/memcap.py); each case must give a file or an
OfficeportError, never another exception (a crash), within 60 s (else a hang: the child, by its own PID, is stopped
and the run goes on with the next case).

    python benchmarks/word_kinds_damaged.py --seeds <folder searched for .docx and .odt> --work <scratch folder>
        --out <json> [--cases N] [--controls] [--into rtf]

--controls adds two cases the harness must catch: one that raises a TypeError inside the child (a crash) and one that
sleeps past the watchdog (a hang). The harness, the shrinking of pictures and the kinds of mutation are
slide_damaged.py's; here any attribute of the document, styles, numbering, notes and header parts may be set to an
extreme."""

from __future__ import annotations

import argparse
import io
import json
import random
import re
import subprocess
import sys
import threading
import time
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))  # the scripts run with python -I

from slide_damaged import _TEXT, EXTREMES, shrink

_ANY_VALUE = re.compile(rb'((?:\w+:)?[\w-]+=")[^"]*"')
INTO = {"docx": "odt", "odt": "docx"}


def mutate(data: bytes, rng: random.Random) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(data))
    names = zin.namelist()
    xml = [n for n in names if n.endswith((".xml", ".rels"))]
    main = [n for n in xml if n.startswith("word/") and not n.startswith("word/_rels") or n in ("content.xml", "styles.xml")]
    target = rng.choice(main if main and rng.random() < 0.8 else xml or names)
    how = rng.random()
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            raw = zin.read(n)
            if n == target:
                if how < 0.55 and _ANY_VALUE.search(raw):
                    hits = list(_ANY_VALUE.finditer(raw))
                    for m in rng.sample(hits, min(len(hits), rng.randint(1, 12))):
                        raw = raw.replace(m.group(0), m.group(1) + rng.choice(EXTREMES).encode() + b'"', 1)
                elif how < 0.65 and _TEXT.search(raw):
                    hits = list(_TEXT.finditer(raw))
                    for m in rng.sample(hits, min(len(hits), rng.randint(1, 4))):
                        raw = raw.replace(m.group(0), b">" + rng.choice([b"\xef\x80\xa0" * 50, b"99999999", b"-1", b"",
                                                                         b"&amp;&amp;", b"\t" * 200, b"\x01\x02"]) + b"<", 1)
                elif how < 0.8:
                    b = bytearray(raw)
                    for _ in range(rng.randint(1, 8)):
                        if b:
                            b[rng.randrange(len(b))] = rng.randrange(256)
                    raw = bytes(b)
                elif how < 0.9:
                    continue  # the part is missing
                else:
                    raw = raw[:rng.randrange(0, len(raw) + 1)]
            zout.writestr(n, raw)
    result = out.getvalue()
    if rng.random() < 0.03:
        result = result[:rng.randrange(1, len(result))]
    return result


def child(cases_file: str) -> None:
    sys.path.insert(0, str(HERE.parent / "tests"))
    import memcap
    memcap.cap(2048)
    import officeport
    cases = json.loads(Path(cases_file).read_text(encoding="utf-8"))
    for case in cases:
        start = time.perf_counter()
        target = case["path"] + "." + case["into"]
        try:
            if case.get("control") == "crash":
                raise TypeError("control: a crash the harness must catch")
            if case.get("control") == "hang":
                time.sleep(600)
            report = officeport.write_document(case["path"], target, into=case["into"])
            status = f"written ({report['notes']} notes, {report['pictures']} pictures)"
        except officeport.OfficeportError as e:
            status = f"refused: {e}"[:120]
        except MemoryError:
            status = "refused: memory cap"
        except Exception as e:  # noqa: BLE001 - a crash is what this looks for
            status = f"CRASH {type(e).__name__}: {e}"[:200]
        Path(target).unlink(missing_ok=True)
        print(json.dumps({"id": case["id"], "status": status, "seconds": round(time.perf_counter() - start, 3)}), flush=True)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--seeds")
    ap.add_argument("--out")
    ap.add_argument("--work")
    ap.add_argument("--cases", type=int, default=300)
    ap.add_argument("--child")
    ap.add_argument("--controls", action="store_true")
    ap.add_argument("--into", help="write every case as this kind (rtf: the RTF writer)")
    a = ap.parse_args()
    if a.child:
        child(a.child)
        return 0
    rng = random.Random(16_303)
    seeds = sorted(p for p in Path(a.seeds).rglob("*") if p.suffix in (".docx", ".odt"))
    shrunk = {p: shrink(p.read_bytes()) for p in seeds}
    work = Path(a.work)
    work.mkdir(parents=True, exist_ok=True)
    cases = []
    for i in range(a.cases):
        seed = seeds[i % len(seeds)]
        kind = seed.suffix[1:]
        path = work / f"m{i:04d}.{kind}"
        path.write_bytes(mutate(shrunk[seed], rng))
        cases.append({"id": i, "path": str(path), "seed": seed.parent.name + "/" + seed.name, "into": a.into or INTO[kind]})
    if a.controls:
        for k, what in enumerate(("crash", "hang")):
            cases.insert(5 + k * 5, {"id": a.cases + k, "path": cases[0]["path"], "seed": "control", "control": what,
                                     "into": cases[0]["into"]})
    results: dict = {}
    todo = list(cases)
    while todo:
        (work / "cases.json").write_text(json.dumps(todo), encoding="utf-8")
        proc = subprocess.Popen([sys.executable, "-I", str(Path(__file__)), "--child", str(work / "cases.json")],
                                stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True)
        last = [time.monotonic()]
        lines: list = []

        def reader(p=proc, lines=lines, last=last):
            for line in p.stdout:
                lines.append(line)
                last[0] = time.monotonic()

        t = threading.Thread(target=reader, daemon=True)
        t.start()
        while proc.poll() is None:
            if time.monotonic() - last[0] > 60:
                subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"], capture_output=True, check=False)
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
        if rest:
            first = rest[0]
            results[first["id"]] = {"id": first["id"], "status": f"HANG or the process died (exit {proc.returncode})",
                                    "seconds": None}
            rest = rest[1:]
        todo = rest
    rows = [dict(results[c["id"]], seed=c["seed"]) for c in cases]
    summary = {"cases": len(rows),
               "written": sum(r["status"].startswith("written") for r in rows),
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
