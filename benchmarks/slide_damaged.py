"""Damaged presentations through the slide reader (M16 16e): mutated copies of decks are read, drawn and written as PDF
in a child process capped at 2 GB (tests/memcap.py); each case must give pages or an OfficeportError, never another
exception (a crash), within 60 s (else a hang: the child, by its own PID, is stopped and the run goes on with the next
case).

    python benchmarks/slide_damaged.py --seeds <folder searched for .pptx> --work <scratch folder> --out <json>
        [--kind odp|odg]  (OpenDocument presentations or drawings: .odp / .odg seeds, ODF's attributes among the values mutated)
        [--kind vsdx]     (Visio drawings: .vsdx seeds, cell values, row kinds and indexes, style, master and page
                           references among the values mutated)
        [--write]         (M16 16i: through the .odp writer, officeport.write_slides, instead of the drawing; the .odp
                           written must be a ZIP whose XML parts all parse, or the case counts as a crash)
        [--write-pptx]    (M16 16o: through the .pptx writer; the .pptx written must pass officeport.pptxwrite.check,
                           or the case counts as a crash)
                                       [--cases N] [--controls]

--controls adds two cases the harness must catch: one that raises a TypeError inside the child (a crash) and one that
sleeps past the watchdog (a hang).

Raster pictures in the seeds are swapped for a 1 by 1 PNG first, so a case takes a second, not ten (SVG and metafile
pictures, which officeport draws itself, are kept). Mutations: attribute values of the slide, layout, master, theme,
chart, diagram and presentation parts set to extremes (0, -1, huge, text, negative sizes, unknown names), guide
formulas garbled, text replaced, a ZIP member cut short, bytes flipped, a whole part removed, a file cut short."""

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
PNG = bytes.fromhex("89504e470d0a1a0a0000000d4948445200000001000000010806000000"
                    "1f15c4890000000d49444154789c6360f8ffff3f0005fe02fea7d6a4ca0000000049454e44ae426082")
EXTREMES = ("0", "-1", "1", "99999999", "-99999999", "abc", "", "4294967296", "2147483648", "0.5", "1e9", "-2147483648",
            "NaN", "inf", "100000000", "ctr", "none", "rId999", "9", "-100000")
_VALUE = re.compile(rb'((?:x|y|cx|cy|sz|idx|val|rot|w|h|l|t|r|b|pos|ang|fmla|amt|lumMod|lumOff|numCol|spcCol|lIns|tIns|'
                    rb'rIns|bIns|fontScale|lnSpcReduction|marL|marR|indent|lvl|startAt|type|prst|id|r:id|r:embed|'
                    rb'gridSpan|rowSpan|hMerge|vMerge|wR|hR|stAng|swAng|anchor|vert|wrap|algn|typeface|char|'
                    rb'showMasterSp|show|uri|n|dx|dy|dist|dir|blurRad|kern|spc|baseline|cap)=")[^"]*"')
# ODF's own placing, sizing and referring attributes (an .odp's content.xml, styles.xml and chart objects)
_ODF_VALUE = re.compile(rb'((?:svg:x|svg:y|svg:width|svg:height|svg:x1|svg:y1|svg:x2|svg:y2|svg:viewBox|svg:d|svg:points|'
                        rb'draw:transform|draw:modifiers|draw:formula|draw:enhanced-path|drawooo:sub-view-size|'
                        rb'fo:font-size|fo:margin-left|fo:text-indent|fo:line-height|fo:clip|draw:opacity|draw:angle|'
                        rb'svg:stroke-width|text:c|table:number-columns-spanned|table:number-rows-spanned|'
                        rb'table:number-columns-repeated|style:column-width|style:row-height|fo:page-width|fo:page-height|'
                        rb'draw:fill-color|xlink:href|style:parent-style-name|draw:style-name|text:style-name|'
                        rb'presentation:style-name|office:value|text:min-label-width|text:space-before|svg:offset|'
                        rb'svg:stop-opacity|chart:class|chart:values-cell-range-address|draw:type|text:bullet-char)=")[^"]*"')
# a Visio part's cells (V='...'), formulas, row kinds and indexes, and its references to styles, masters and pages
_VSDX_VALUE = re.compile(rb"((?:V|F|IX|T|N|ID|Master|MasterShape|LineStyle|FillStyle|TextStyle|BackPage|Background|"
                         rb"Type|ForeignType|Del|r:id|Target)=')[^']*'")
_VSDX_EXTREMES = EXTREMES + ("Themed", "#zzzzzz", "#ffffff", "NURBS(1, 3, 0, 0, 1,1,0,1)", "NURBS(-1, 99, 0, 0)",
                             "POLYLINE(0, 0, 1)", "POLYLINE(1, 1, 1e308,1e308)", "ArcTo", "EllipticalArcTo", "NURBSTo",
                             "PolylineTo", "Ellipse", "RelCubBezTo", "SplineStart", "Group", "Foreign", "1e308", "-1e308",
                             "6.283185307", "Geometry", "Character", "Paragraph")
_TEXT = re.compile(rb">([^<]{1,40})<")
_RASTER = (".png", ".jpg", ".jpeg", ".gif", ".tif", ".tiff", ".bmp", ".jfif", ".webp")


def shrink(data: bytes) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in zin.namelist():
            low = n.lower()
            if low.endswith(_RASTER):
                zout.writestr(n, PNG)
            elif low.endswith((".mp4", ".m4a", ".wav", ".mp3", ".wmv", ".avi", ".mov", ".bin", ".xlsx", ".ttf", ".fntdata")):
                zout.writestr(n, b"")
            else:
                zout.writestr(n, zin.read(n))
    return out.getvalue()


def mutate(data: bytes, rng: random.Random) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(data))
    names = zin.namelist()
    xml = [n for n in names if n.endswith((".xml", ".rels"))]
    slides = [n for n in xml if "/slides/" in n or "/slideLayouts/" in n or "/slideMasters/" in n
              or n in ("content.xml", "styles.xml") or n.endswith("/content.xml")
              or n.startswith(("visio/pages/", "visio/masters/")) or n == "visio/document.xml"]
    target = rng.choice(slides if slides and rng.random() < 0.7 else xml or names)
    how = rng.random()
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            raw = zin.read(n)
            if n == target:
                visio = n.startswith("visio/")
                values = _VSDX_VALUE if visio else _ODF_VALUE if _ODF_VALUE.search(raw) else _VALUE
                if how < 0.55 and values.search(raw):
                    hits = list(values.finditer(raw))
                    quote = b"'" if visio else b'"'
                    for m in rng.sample(hits, min(len(hits), rng.randint(1, 8))):
                        raw = raw.replace(m.group(0), m.group(1) + rng.choice(_VSDX_EXTREMES if visio else EXTREMES)
                                          .encode().replace(b"'", b"") + quote, 1)
                elif how < 0.65 and _TEXT.search(raw):
                    hits = list(_TEXT.finditer(raw))
                    for m in rng.sample(hits, min(len(hits), rng.randint(1, 4))):
                        raw = raw.replace(m.group(0), b">" + rng.choice([b"*/ w 0 0", b"?: -1 0 1", b"\xef\x80\xa0" * 50,
                                                                         b"99999999", b"-1", b"", b"&amp;&amp;", b"\t" * 200]) + b"<", 1)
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


def _odp_problem(path: str) -> str | None:
    """What is wrong with a written .odp package, or None: a ZIP, mimetype first and stored, every XML part parsing."""
    from xml.etree import ElementTree as ET
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as e:
        return f"not a ZIP ({type(e).__name__})"
    first = z.infolist()[0] if z.infolist() else None
    if first is None or first.filename != "mimetype" or first.compress_type != zipfile.ZIP_STORED:
        return "mimetype not first and stored"
    for name in z.namelist():
        if name.endswith(".xml"):
            try:
                ET.fromstring(z.read(name))
            except ET.ParseError as e:
                return f"{name} does not parse ({e})"
    return None


def child(cases_file: str) -> None:
    sys.path.insert(0, str(HERE.parent / "tests"))
    import memcap
    memcap.cap(2048)
    import officeport
    cases = json.loads(Path(cases_file).read_text(encoding="utf-8"))
    for case in cases:
        start = time.perf_counter()
        try:
            if case.get("control") == "crash":
                raise TypeError("control: a crash the harness must catch")
            if case.get("control") == "hang":
                time.sleep(600)
            if case.get("write") == "pptx":
                from officeport import pptxwrite
                report = officeport.write_slides(case["path"], case["path"] + ".pptx", fmt="pptx")
                bad = pptxwrite.check(case["path"] + ".pptx")
                status = f"CRASH the written package is broken: {bad[:3]}" if bad else f"drawn ({report['slides']} slides written)"
            elif case.get("write"):
                report = officeport.write_slides(case["path"], case["path"] + ".odp")
                bad = _odp_problem(case["path"] + ".odp")
                status = f"CRASH the written package is broken: {bad}" if bad else f"drawn ({report['slides']} slides written)"
            else:
                report = officeport.convert_slides(case["path"], case["path"] + ".pdf")
                status = f"drawn ({report['pages']} pages)"
        except officeport.OfficeportError as e:
            status = f"refused: {e}"[:120]
        except MemoryError:
            status = "refused: memory cap"
        except Exception as e:  # noqa: BLE001 - a crash is what this looks for
            status = f"CRASH {type(e).__name__}: {e}"[:200]
        Path(case["path"] + ".pdf").unlink(missing_ok=True)
        Path(case["path"] + ".odp").unlink(missing_ok=True)
        Path(case["path"] + ".pptx").unlink(missing_ok=True)
        print(json.dumps({"id": case["id"], "status": status, "seconds": round(time.perf_counter() - start, 3)}), flush=True)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--seeds")
    ap.add_argument("--out")
    ap.add_argument("--work")
    ap.add_argument("--cases", type=int, default=500)
    ap.add_argument("--child")
    ap.add_argument("--controls", action="store_true")
    ap.add_argument("--kind", default="pptx")
    ap.add_argument("--write", action="store_true")
    ap.add_argument("--write-pptx", action="store_true")
    a = ap.parse_args()
    if a.child:
        child(a.child)
        return 0
    rng = random.Random(16_516)
    seeds = sorted(p for p in Path(a.seeds).rglob(f"*.{a.kind}"))
    shrunk = {p: shrink(p.read_bytes()) for p in seeds}
    work = Path(a.work)
    work.mkdir(parents=True, exist_ok=True)
    cases = []
    for i in range(a.cases):
        seed = seeds[i % len(seeds)]
        path = work / f"m{i:04d}.{a.kind}"
        path.write_bytes(mutate(shrunk[seed], rng))
        cases.append({"id": i, "path": str(path), "seed": seed.parent.name, "write": "pptx" if a.write_pptx else a.write})
    if a.controls:
        for k, what in enumerate(("crash", "hang")):
            cases.insert(5 + k * 5, {"id": a.cases + k, "path": cases[0]["path"], "seed": "control", "control": what})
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
               "drawn": sum(r["status"].startswith("drawn") for r in rows),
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
