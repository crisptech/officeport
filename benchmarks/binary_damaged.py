"""Damaged old binary Office files through officeport.convert (M16 16f): mutated copies of .doc files are read and laid
out as PDFs in a child process capped at 2 GB (tests/memcap.py); each case must give a PDF or an OfficeportError, never
another exception (a crash), within 60 s (else a hang: the child, by its own PID, is stopped and the run goes on with
the next case). The harness is word_kinds_damaged.py's.

    python benchmarks/binary_damaged.py --seeds <folder searched for .doc> --work <scratch folder> --out <json>
        [--cases N] [--controls] [--kind doc|xls|ppt] [--into docx|xlsx|pptx]

--into writes each mutated file as that kind (write_document for .doc into docx, write_workbook for .xls into xlsx)
instead of laying it out as a PDF; the same two outcomes (written, or an OfficeportError) and the same limits apply.
--into pptx (M16 16o) writes a .ppt through officeport.write_slides as .pptx; a written package that fails
officeport.pptxwrite.check counts as a crash.

Mutations: random bytes anywhere; FIB offsets and counts set to extremes (for a .xls the BIFF8 records after the
first BOF, for a .ppt the records after the DocumentContainer, the UserEditAtom and the PersistDirectoryAtom); the compound file's own structures (a FAT
entry made a loop, pointed past the end or freed, a DIFAT entry past the end, a directory entry's size or start past
the end, a mini FAT entry looped); the file cut short. --controls adds a crash and a hang the harness must catch."""

from __future__ import annotations

import argparse
import json
import random
import struct
import subprocess
import sys
import threading
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
EXTREME32 = (0, 1, 0x7FFFFFFF, 0xFFFFFFFF, 0xFFFFFFFE, 0x80000000, 4095, 4096, 65535, 1 << 24)


def mutate(data: bytes, rng: random.Random) -> bytes:
    b = bytearray(data)
    ss = 1 << struct.unpack_from("<H", b, 30)[0] if len(b) >= 512 else 512
    count = max(1, len(b) // ss - 1)
    how = rng.random()
    if how < 0.25:  # random bytes anywhere
        for _ in range(rng.randint(1, 40)):
            b[rng.randrange(len(b))] = rng.randrange(256)
    elif how < 0.45:  # the FIB (WordDocument's first sector, by its signature) gets extreme offsets and counts
        at = bytes(b).find(b"\xec\xa5")
        bof = bytes(b).find(b"\x09\x08\x10\x00\x00\x06")  # a workbook's BIFF8 BOF: record lengths and fields after it
        doc = bytes(b).find(b"\x0f\x00\xe8\x03")  # a PowerPoint Document stream's DocumentContainer
        marks = [m for m in (doc, bytes(b).find(b"\x00\x00\xf5\x0f"), bytes(b).find(b"\x00\x00\x72\x17")) if m >= 0]
        if at < 0 and bof < 0 and doc >= 0:
            for _ in range(rng.randint(1, 10)):
                base = rng.choice(marks)
                off = base + rng.randrange(0, max(1, min(16384, len(b) - base - 4)))
                if off + 4 > len(b):
                    continue
                if rng.random() < 0.5:
                    struct.pack_into("<H", b, off, rng.choice((0, 1, 0x7FFF, 0xFFFF, 0x0F, 0xF00F, 0x0FA0)))
                else:
                    struct.pack_into("<I", b, off, rng.choice(EXTREME32))
        elif at < 0 and bof >= 0:
            for _ in range(rng.randint(1, 10)):
                off = bof + rng.randrange(0, min(8192, len(b) - bof - 4))
                if rng.random() < 0.5:
                    struct.pack_into("<H", b, off, rng.choice((0, 1, 0x7FFF, 0xFFFF, 8224, 255, 256)))
                else:
                    struct.pack_into("<I", b, off, rng.choice(EXTREME32))
        elif at >= 0:
            for _ in range(rng.randint(1, 10)):
                off = at + rng.choice([rng.randrange(0, 154, 2), 154 + 8 * rng.randrange(0, 93) + rng.choice((0, 4))])
                if off + 4 <= len(b):
                    struct.pack_into("<I", b, off, rng.choice(EXTREME32) if rng.random() < 0.7 else rng.randrange(1 << 32))
    elif how < 0.75:  # the compound file's structures
        n_fat = struct.unpack_from("<I", b, 44)[0]
        fat_sectors = [s for s in struct.unpack_from("<109I", b, 76) if s < count][:max(n_fat, 1)]
        what = rng.choice(("loop", "past", "free", "difat", "dirsize", "dirstart", "minifat"))
        if what in ("loop", "past", "free") and fat_sectors:
            fs = rng.choice(fat_sectors)
            k = rng.randrange(ss // 4)
            val = {"loop": (fs * (ss // 4) + k), "past": count + rng.randrange(1, 1 << 20), "free": 0xFFFFFFFF}[what]
            struct.pack_into("<I", b, (fs + 1) * ss + 4 * k, val & 0xFFFFFFFF)
        elif what == "difat":
            struct.pack_into("<I", b, 76 + 4 * rng.randrange(109), rng.choice((count + 5, 0xFFFFFFFA, 0)))
            if rng.random() < 0.5:
                struct.pack_into("<II", b, 68, rng.choice((count + 3, 0)), rng.choice((1, 1000)))
        elif what in ("dirsize", "dirstart"):
            d = struct.unpack_from("<I", b, 48)[0]
            if d < count:
                e = (d + 1) * ss + 128 * rng.randrange(ss // 128)
                if what == "dirsize":
                    struct.pack_into("<I", b, e + 120, rng.choice((len(b) * 4, 0xFFFFFFFF, 4095, 4097)))
                else:
                    struct.pack_into("<I", b, e + 116, rng.choice((count + 2, 0xFFFFFFFD, e // ss)))
        else:
            mf = struct.unpack_from("<I", b, 60)[0]
            if mf < count:
                k = rng.randrange(ss // 4)
                struct.pack_into("<I", b, (mf + 1) * ss + 4 * k, k)
    else:  # cut short
        b = b[:rng.randrange(1, len(b))]
    return bytes(b)


def child(cases_file: str) -> None:
    sys.path.insert(0, str(HERE.parent / "tests"))
    import memcap
    memcap.cap(2048)
    import officeport
    cases = json.loads(Path(cases_file).read_text(encoding="utf-8"))
    for case in cases:
        start = time.perf_counter()
        into = case.get("into")
        target = case["path"] + "." + (into or "pdf")
        try:
            if case.get("control") == "crash":
                raise TypeError("control: a crash the harness must catch")
            if case.get("control") == "hang":
                time.sleep(600)
            if into == "pptx":
                from officeport import pptxwrite
                report = officeport.write_slides(case["path"], target, fmt="pptx")
                bad = pptxwrite.check(target)
                status = f"CRASH the written package is broken: {bad[:3]}" if bad else f"written ({report['slides']} slides)"
            elif into == "xlsx":
                report = officeport.write_workbook(case["path"], target, into=into)
                status = f"written ({report['sheets']} sheets)"
            elif into:
                report = officeport.write_document(case["path"], target, into=into)
                status = f"written ({report.get('pictures', 0)} pictures)"
            else:
                report = officeport.convert(case["path"], target)
                status = f"written ({report['pages']} pages)"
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
    ap.add_argument("--kind", default="doc")
    ap.add_argument("--into", default="")
    ap.add_argument("--max-seed-kb", type=int, default=400)
    a = ap.parse_args()
    if a.child:
        child(a.child)
        return 0
    rng = random.Random(16_606)
    seeds = sorted(p for p in Path(a.seeds).rglob("*." + a.kind) if p.stat().st_size <= a.max_seed_kb * 1024)
    work = Path(a.work)
    work.mkdir(parents=True, exist_ok=True)
    cases = []
    for i in range(a.cases):
        seed = seeds[i % len(seeds)]
        path = work / f"m{i:04d}.{a.kind}"
        path.write_bytes(mutate(seed.read_bytes(), rng))
        cases.append({"id": i, "path": str(path), "seed": seed.parent.name, "into": a.into})
    if a.controls:
        for k, what in enumerate(("crash", "hang")):
            cases.insert(5 + k * 5, {"id": a.cases + k, "path": cases[0]["path"], "seed": "control", "control": what, "into": a.into})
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
    summary = {"cases": len(rows), "seeds": len(seeds),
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
