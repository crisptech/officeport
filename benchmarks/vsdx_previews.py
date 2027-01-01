"""Visio drawings against Visio's own output: the PDF pairs and the saved previews (M16 16g, rebuilt in 16g-2).

PDF pairs (vsdx\\, vsdx-heldout\\: drawing.vsdx + ref.pdf saved by Visio) are scored with scoring.py's scale.
Previews (vsdx-thumb\\, vsdx-thumb-heldout\\): docProps/thumbnail.emf, which Visio writes on save, is one
bitmap of about 100 px drawn by bookport's EMF renderer at its own pixel size. Each engine's page 1 is
cropped to what it drew (Visio crops the preview to the drawn extent), drawn at the preview's size, and
compared four ways: SSIM over ink and over the whole picture (grey), the correlation of the two gradient
fields (edges), and the mean colour difference (0-255). Previews with no picture are left out.

Usage:
  python benchmarks/vsdx_previews.py pdf <set folder> [--out json]
  python benchmarks/vsdx_previews.py thumbs <set folder> [--out json] [--png folder]
  python benchmarks/vsdx_previews.py controls <set folder>
LibreOffice's PDFs are made once and kept in the cache (OFFICEPORT_LO_PROFILE names its profile).
"""

from __future__ import annotations

import argparse
import json
import os
import statistics
import struct
import sys
import zipfile
from pathlib import Path

import numpy as np
import pypdfium2 as pdfium
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))

import scoring
from common import libreoffice_to_pdf

CACHE = Path(os.environ.get("VSDX_BENCH_CACHE") or Path(__file__).resolve().parent.parent / "work" / "vsdx")
TIE = 0.005


def preview_size(emf: bytes) -> tuple[int, int] | None:
    """The pixel size of the preview's bitmap (EMR_BITBLT 76 or EMR_STRETCHDIBITS 81), None when it has none."""
    off = 0
    while off + 8 <= len(emf):
        kind, size = struct.unpack_from("<II", emf, off)
        if size < 8:
            break
        if kind == 76 and size >= 100:
            off_bmi, cb_bmi = struct.unpack_from("<II", emf, off + 84)
            if cb_bmi >= 12:
                w, h = struct.unpack_from("<ii", emf, off + off_bmi + 4)
                return abs(w), abs(h)
        if kind == 81 and size >= 80:
            off_bmi, cb_bmi = struct.unpack_from("<II", emf, off + 48)
            if cb_bmi >= 12:
                w, h = struct.unpack_from("<ii", emf, off + off_bmi + 4)
                return abs(w), abs(h)
        off += size
    return None


def visio_preview(drawing: Path) -> np.ndarray | None:
    """Visio's preview as RGB at its pixel size, drawn by bookport; None when the file has no bitmap preview."""
    from bookport import metafile

    with zipfile.ZipFile(drawing) as z:
        if "docProps/thumbnail.emf" not in z.namelist():
            return None
        emf = z.read("docProps/thumbnail.emf")
    size = preview_size(emf)
    if size is None:
        return None
    pdf = pdfium.PdfDocument(metafile.to_pdf(emf))
    page = pdf[0]
    pw, _ph = page.get_size()
    img = page.render(scale=size[0] / pw).to_pil().convert("RGB").resize(size, Image.LANCZOS)
    return np.asarray(img, dtype=np.float32)


def page_one(pdf_path: Path | None, size: tuple[int, int], whole_page: bool = False) -> np.ndarray:
    """An engine's page 1 cropped to what it drew, at the preview's size (white when it drew nothing)."""
    w, h = size
    blank = np.full((h, w, 3), 255.0, dtype=np.float32)
    if pdf_path is None or not pdf_path.exists():
        return blank
    pdf = pdfium.PdfDocument(str(pdf_path))
    if len(pdf) == 0:
        return blank
    page = pdf[0]
    pw, ph = page.get_size()
    scale = max(1.0, 8 * max(w / pw, h / ph))
    img = page.render(scale=min(scale, 6000 / max(pw, ph))).to_pil().convert("RGB")
    if not whole_page:
        grey = np.asarray(img.convert("L"))
        ys, xs = np.nonzero(grey < 250)
        if len(xs) == 0:
            return blank
        img = img.crop((int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1))
    return np.asarray(img.resize(size, Image.LANCZOS), dtype=np.float32)


def grey(a: np.ndarray) -> np.ndarray:
    return a[:, :, 0] * 0.299 + a[:, :, 1] * 0.587 + a[:, :, 2] * 0.114


def edges(a: np.ndarray, b: np.ndarray) -> float:
    """Correlation of the two gradient fields (x and y differences together); 1 when both are flat."""
    ga, gb = grey(a), grey(b)
    va = np.concatenate([np.diff(ga, axis=1).ravel(), np.diff(ga, axis=0).ravel()])
    vb = np.concatenate([np.diff(gb, axis=1).ravel(), np.diff(gb, axis=0).ravel()])
    na, nb = np.linalg.norm(va), np.linalg.norm(vb)
    if na == 0 and nb == 0:
        return 1.0
    if na == 0 or nb == 0:
        return 0.0
    return float(va @ vb / (na * nb))


def compare(ref: np.ndarray, cand: np.ndarray) -> dict:
    inked, whole = scoring.ssim(grey(ref), grey(cand))
    return {"ssim_inked": inked, "ssim_whole": whole, "edges": edges(ref, cand),
            "colour_mae": float(np.abs(ref - cand).mean())}


def ours_pdf(drawing: Path, target: Path) -> Path | None:
    import officeport

    try:
        officeport.convert_slides(drawing, target, "vsdx")
    except Exception as exc:  # noqa: BLE001 - a refused drawing scores as blank
        print(f"  ours refused {drawing.parent.name}: {exc}", flush=True)
        return None
    return target


def lo_pdf(drawing: Path, target: Path) -> Path | None:
    if target.exists():
        return target if target.stat().st_size else None
    try:
        libreoffice_to_pdf(drawing, target, timeout=180)
    except RuntimeError as exc:
        print(f"  LibreOffice failed {drawing.parent.name}: {exc}", flush=True)
        target.write_bytes(b"")
        return None
    return target


def manifest_groups(folder: Path) -> dict:
    m = folder / "manifest.json"
    if not m.exists():
        return {}
    return {Path(e["folder"]).name: e.get("group", Path(e["folder"]).name) for e in json.loads(m.read_text("utf-8"))}


def mean(values: list) -> float:
    return statistics.fmean(values) if values else float("nan")


def thumbs(folder: Path, out: Path | None, png: Path | None, whole_page: bool = False) -> dict:
    cache = CACHE / folder.name
    groups = manifest_groups(folder)
    files = {}
    for d in sorted(p for p in folder.iterdir() if (p / "drawing.vsdx").exists()):
        drawing = d / "drawing.vsdx"
        ref = visio_preview(drawing)
        if ref is None:
            print(f"  {d.name}: no picture, left out", flush=True)
            continue
        size = (ref.shape[1], ref.shape[0])
        (cache / d.name).mkdir(parents=True, exist_ok=True)
        ours = page_one(ours_pdf(drawing, cache / d.name / "ours.pdf"), size, whole_page)
        lo_path = lo_pdf(drawing, cache / d.name / "lo.pdf")
        lo = page_one(lo_path, size, whole_page)
        files[d.name] = {"group": groups.get(d.name, d.name), "size": size, "lo_drew": lo_path is not None,
                         "ours": compare(ref, ours), "lo": compare(ref, lo)}
        if png is not None:
            png.mkdir(parents=True, exist_ok=True)
            row = np.concatenate([ref, np.full((size[1], 4, 3), 128.0), ours, np.full((size[1], 4, 3), 128.0), lo], axis=1)
            im = Image.fromarray(row.clip(0, 255).astype(np.uint8))
            im.save(png / f"{d.name}-1x.png")
            im.resize((im.width * 4, im.height * 4), Image.NEAREST).save(png / f"{d.name}-4x.png")
    result = summarize(files)
    result["files"] = files
    if out is not None:
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(result, indent=1), "utf-8")
    return result


def summarize(files: dict) -> dict:
    keys = ("ssim_inked", "ssim_whole", "edges", "colour_mae")
    s = {"files_scored": len(files), "lo_drew": sum(f["lo_drew"] for f in files.values())}
    for eng in ("ours", "lo"):
        s[eng] = {k: round(mean([f[eng][k] for f in files.values()]), 3) for k in keys}
    bwt = [0, 0, 0]
    for f in files.values():
        d = f["ours"]["ssim_inked"] - f["lo"]["ssim_inked"]
        bwt[0 if d > TIE else 1 if d >= -TIE else 2] += 1
    s["files_ours_better_tie_worse"] = bwt
    by_group: dict = {}
    for f in files.values():
        by_group.setdefault(f["group"], []).append(f)
    gbwt = [0, 0, 0]
    for fs in by_group.values():
        d = mean([f["ours"]["ssim_inked"] for f in fs]) - mean([f["lo"]["ssim_inked"] for f in fs])
        gbwt[0 if d > TIE else 1 if d >= -TIE else 2] += 1
    s["groups"] = len(by_group)
    s["groups_ours_better_tie_worse"] = gbwt
    for eng in ("ours", "lo"):
        s[eng + "_by_group"] = {k: round(mean([mean([f[eng][k] for f in fs]) for fs in by_group.values()]), 3) for k in keys}
    return s


def pdf_pairs(folder: Path, out: Path | None) -> dict:
    cache = CACHE / folder.name
    res = {}
    for d in sorted(p for p in folder.iterdir() if (p / "ref.pdf").exists()):
        drawing = d / "drawing.vsdx"
        (cache / d.name).mkdir(parents=True, exist_ok=True)
        ref = scoring.extract(d / "ref.pdf")
        row = {}
        for eng, path in (("ours", ours_pdf(drawing, cache / d.name / "ours.pdf")),
                          ("lo", lo_pdf(drawing, cache / d.name / "lo.pdf"))):
            if path is None:
                row[eng] = None
                continue
            sc = scoring.score(ref, scoring.extract(path))
            row[eng] = {k: sc.get(k) for k in ("page_count_equal", "line_agreement", "position_median",
                                                "position_p95", "picture_mean")}
        res[d.name] = row
    if out is not None:
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(res, indent=1), "utf-8")
    return res


def controls(folder: Path) -> list:
    """Visio's preview against itself is perfect; against another drawing's preview it scores low."""
    previews = []
    for d in sorted(p for p in folder.iterdir() if (p / "drawing.vsdx").exists()):
        ref = visio_preview(d / "drawing.vsdx")
        if ref is not None:
            previews.append((d.name, ref))
        if len(previews) == 2:
            break
    (na, a), (nb, b) = previews
    self_ = compare(a, a)
    other = compare(a, np.asarray(Image.fromarray(b.astype(np.uint8)).resize((a.shape[1], a.shape[0])), dtype=np.float32))
    return [{"control": f"{na} against itself", "got": self_,
             "pass": self_["ssim_inked"] == 1 and self_["edges"] > 0.9999 and self_["colour_mae"] == 0},
            {"control": f"{na} against {nb}", "got": other, "pass": other["ssim_inked"] < 0.5 and other["edges"] < 0.5}]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("mode", choices=("pdf", "thumbs", "controls"))
    ap.add_argument("folder", type=Path)
    ap.add_argument("--out", type=Path)
    ap.add_argument("--png", type=Path)
    ap.add_argument("--whole-page", action="store_true")
    args = ap.parse_args()
    if args.mode == "pdf":
        print(json.dumps(pdf_pairs(args.folder, args.out), indent=1))
    elif args.mode == "thumbs":
        r = thumbs(args.folder, args.out, args.png, args.whole_page)
        print(json.dumps({k: v for k, v in r.items() if k != "files"}, indent=1))
    else:
        print(json.dumps(controls(args.folder), indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
