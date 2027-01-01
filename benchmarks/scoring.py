"""One scale for every engine: how close is a PDF to the PDF Microsoft Word made of the same document?

Both PDFs are read with pdfium (pypdfium2). Four measures:

- page count: equal or not;
- line agreement: the share of the reference's text lines that the candidate has as a line with the
  same text on the same page; and page-break agreement: the share of the reference's page breaks after
  which the candidate's page starts with the same line;
- position: for the lines that agree, the distance in points between the two left edges and between
  the two baselines (median and 95th percentile);
- picture similarity: both pages rendered in grey at the same resolution, a structural similarity
  score (SSIM) per page over the parts of the page where either has ink; mean and mean of the worst
  quarter of pages. A page that one of the two lacks scores 0.

A text line here is a run of characters on one baseline with no gap wider than two font sizes (so the
cells of a table row and the two sides of a tab are lines of their own). Text is compared without
spaces, after Unicode compatibility folding, and without bullet glyphs and private-use characters
(engines map symbol fonts to different code points).
"""

from __future__ import annotations

import ctypes
import math
import pickle
import statistics
import unicodedata
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c

RENDER_SCALE = 0.5  # 36 pixels per inch: a line of 10 point text is 5 pixels high
WINDOW = 7
GAP_EMS = 2.0
_BULLETS = set("•·●▪▫◦‣⁃■□∙�")


@dataclass
class Line:
    text: str
    x: float  # left edge: the origin of the leftmost glyph, points from the page's left
    y: float  # baseline, points from the page's top
    size: float


def fold(text: str) -> str:
    """Text as the scorer compares it."""
    out = []
    for ch in unicodedata.normalize("NFKC", text):
        if ch in _BULLETS or 0xE000 <= ord(ch) <= 0xF8FF:
            continue
        if unicodedata.category(ch)[0] in "ZC":
            continue
        out.append(ch)
    return "".join(out)


def _chars(page) -> list[tuple[float, float, float, float, float, str]]:
    """(baseline from top, origin x, left, right, font size, character) for each visible character."""
    height = page.get_height()
    tp = page.get_textpage()
    raw = tp.raw
    n = pdfium_c.FPDFText_CountChars(raw)
    matrix = pdfium_c.FS_MATRIX()
    x, y = ctypes.c_double(), ctypes.c_double()
    left, right, bottom, top = ctypes.c_double(), ctypes.c_double(), ctypes.c_double(), ctypes.c_double()
    out = []
    for i in range(n):
        code = pdfium_c.FPDFText_GetUnicode(raw, i)
        if code <= 0x20 or code >= 0x110000 or 0xD800 <= code <= 0xDFFF:
            continue
        if pdfium_c.FPDFText_IsGenerated(raw, i) == 1:
            continue
        if not pdfium_c.FPDFText_GetCharOrigin(raw, i, ctypes.byref(x), ctypes.byref(y)):
            continue
        if not pdfium_c.FPDFText_GetCharBox(raw, i, ctypes.byref(left), ctypes.byref(right), ctypes.byref(bottom),
                                            ctypes.byref(top)):
            continue
        size = pdfium_c.FPDFText_GetFontSize(raw, i)
        if pdfium_c.FPDFText_GetMatrix(raw, i, ctypes.byref(matrix)):  # macOS writes size 1 and scales by the matrix
            size *= math.hypot(matrix.c, matrix.d)
        box = top.value - bottom.value
        if not 1 <= size <= 200:
            size = max(box, 1.0)
        out.append((height - y.value, x.value, left.value, max(right.value, left.value), size, chr(code)))
    tp.close()
    return out


def lines_of_page(page) -> list[Line]:
    chars = _chars(page)
    chars.sort(key=lambda c: (c[0], c[1]))
    # 1. Characters on one baseline.
    groups: list[list] = []
    for c in chars:
        if groups and c[0] - groups[-1][0][0] <= 0.75:
            groups[-1].append(c)
        else:
            groups.append([c])
    # 2. Raised and lowered small text (footnote marks, exponents) joins the line it sits in.
    info = [(statistics.median(c[0] for c in g), statistics.median(c[4] for c in g), min(c[2] for c in g),
             max(c[3] for c in g)) for g in groups]
    target = list(range(len(groups)))
    for i, (y, size, x0, x1) in enumerate(info):
        best = None
        for j in (i - 1, i + 1):
            if not 0 <= j < len(groups):
                continue
            ny, nsize, nx0, nx1 = info[j]
            if size < 0.8 * nsize and abs(y - ny) < 0.5 * nsize and x0 >= nx0 - 2 * nsize and x1 <= nx1 + 2 * nsize \
                    and (best is None or abs(y - ny) < best[0]):
                best = (abs(y - ny), j)
        if best is not None:
            target[i] = best[1]
    merged: dict[int, list] = {}
    for i, g in enumerate(groups):
        j = target[i]
        if target[j] != j:  # the neighbour is itself small text: leave this group alone
            j = i
        merged.setdefault(j, []).extend(g)
    # 3. Split at wide gaps.
    out: list[Line] = []
    for j in sorted(merged):
        g = sorted(merged[j], key=lambda c: c[1])
        base = info[j][0]
        start = 0
        for k in range(1, len(g) + 1):
            if k == len(g) or g[k][2] - max(c[3] for c in g[start:k]) > GAP_EMS * max(g[k][4], g[k - 1][4]):
                part = g[start:k]
                text = fold("".join(c[5] for c in part))
                if text:
                    out.append(Line(text, part[0][1], base, statistics.median(c[4] for c in part)))
                start = k
    out.sort(key=lambda ln: (ln.y, ln.x))
    return out


def render(page, width: int | None = None, height: int | None = None) -> np.ndarray:
    """The page in grey at RENDER_SCALE, on a white canvas of the given size when one is given."""
    bitmap = page.render(scale=RENDER_SCALE, grayscale=True)
    a = np.asarray(bitmap.to_numpy(), dtype=np.float32)
    if a.ndim == 3:
        a = a[:, :, 0]
    if width is None:
        return a
    canvas = np.full((height, width), 255.0, dtype=np.float32)
    h, w = min(height, a.shape[0]), min(width, a.shape[1])
    canvas[:h, :w] = a[:h, :w]
    return canvas


def _box(a: np.ndarray, k: int) -> np.ndarray:
    """The mean over every k by k window."""
    c = np.cumsum(np.cumsum(np.pad(a.astype(np.float64), ((1, 0), (1, 0))), axis=0), axis=1)
    return (c[k:, k:] - c[:-k, k:] - c[k:, :-k] + c[:-k, :-k]) / (k * k)


def ssim(a: np.ndarray, b: np.ndarray) -> tuple[float, float]:
    """(SSIM over the windows where either picture has ink, SSIM over the whole picture), with
    the constants of the original definition (K1 0.01, K2 0.03, range 255) and 7 by 7 windows.
    Two pictures without ink score 1."""
    k = WINDOW
    c1, c2 = (0.01 * 255) ** 2, (0.03 * 255) ** 2
    ma, mb = _box(a, k), _box(b, k)
    va = _box(a * a, k) - ma * ma
    vb = _box(b * b, k) - mb * mb
    cov = _box(a * b, k) - ma * mb
    s = ((2 * ma * mb + c1) * (2 * cov + c2)) / ((ma * ma + mb * mb + c1) * (va + vb + c2))
    ink = np.minimum(ma, mb) < 252.0
    whole = float(s.mean())
    return (float(s[ink].mean()) if ink.any() else 1.0), whole


@dataclass
class Extract:
    """What the scorer needs from one PDF."""

    lines: list[list[Line]]  # per page
    sizes: list[tuple[float, float]]
    pictures: list[np.ndarray]


def extract(path: Path, cache: Path | None = None) -> Extract:
    """Reads a PDF; with a cache folder, the reading of an unchanged file is reused."""
    key = None
    if cache is not None:
        st = path.stat()
        key = cache / f"{path.parent.name}-{path.stem}-{st.st_size}-{st.st_mtime_ns}.pickle"
        if key.exists():
            with open(key, "rb") as f:
                return pickle.load(f)
    pdf = pdfium.PdfDocument(str(path))
    lines, sizes, pictures = [], [], []
    for page in pdf:
        sizes.append(page.get_size())
        lines.append(lines_of_page(page))
        pictures.append(render(page).astype(np.uint8))
        page.close()
    pdf.close()
    out = Extract(lines, sizes, pictures)
    if key is not None:
        cache.mkdir(parents=True, exist_ok=True)
        with open(key, "wb") as f:
            pickle.dump(out, f)
    return out


def _digits(text: str) -> str:
    return "".join("#" if c.isdigit() else c for c in text)


def running(lines: list[list[Line]]) -> set[tuple[str, int]]:
    """Lines that repeat from page to page at one height (running heads, feet, page numbers), as
    (text with digits masked, baseline rounded to 4 points)."""
    pages: dict[tuple[str, int], set[int]] = {}
    for p, page in enumerate(lines):
        for ln in page:
            pages.setdefault((_digits(ln.text), round(ln.y / 4)), set()).add(p)
    need = max(3, math.ceil(len(lines) / 2))
    return {key for key, seen in pages.items() if len(seen) >= need}


def first_line(page: list[Line], repeated: set[tuple[str, int]]) -> str:
    """The text of the first line of a page that is not a running head or foot."""
    for ln in page:
        key = _digits(ln.text)
        if any((key, round(ln.y / 4) + d) in repeated for d in (-1, 0, 1)):
            continue
        return ln.text
    return ""


def _percentile(values: list[float], q: float) -> float:
    if not values:
        return float("nan")
    s = sorted(values)
    pos = (len(s) - 1) * q
    lo = math.floor(pos)
    hi = min(lo + 1, len(s) - 1)
    return s[lo] + (s[hi] - s[lo]) * (pos - lo)


def score(ref: Extract, cand: Extract) -> dict:
    """The candidate measured against the reference."""
    n_ref, n_cand = len(ref.lines), len(cand.lines)
    total = matched = 0
    dx, dy, dist = [], [], []
    for p in range(n_ref):
        theirs: dict[str, list[Line]] = {}
        if p < n_cand:
            for ln in cand.lines[p]:
                theirs.setdefault(ln.text, []).append(ln)
        for ln in ref.lines[p]:
            total += 1
            same = theirs.get(ln.text)
            if same:
                other = same.pop(0)
                matched += 1
                dx.append(abs(other.x - ln.x))
                dy.append(abs(other.y - ln.y))
                dist.append(math.hypot(other.x - ln.x, other.y - ln.y))
    rep_ref, rep_cand = running(ref.lines), running(cand.lines)
    breaks = n_ref - 1
    same_breaks = 0
    for p in range(1, n_ref):
        if p < n_cand and first_line(ref.lines[p], rep_ref) == first_line(cand.lines[p], rep_cand):
            same_breaks += 1
    pages = []
    whole = []
    for p in range(max(n_ref, n_cand)):
        if p >= n_ref or p >= n_cand:
            pages.append(0.0)
            whole.append(0.0)
            continue
        a = ref.pictures[p].astype(np.float32)
        b = cand.pictures[p].astype(np.float32)
        if b.shape != a.shape:
            canvas = np.full(a.shape, 255.0, dtype=np.float32)
            h, w = min(a.shape[0], b.shape[0]), min(a.shape[1], b.shape[1])
            canvas[:h, :w] = b[:h, :w]
            b = canvas
        inked, everything = ssim(a, b)
        pages.append(inked)
        whole.append(everything)
    worst = sorted(pages)[:max(1, math.ceil(len(pages) / 4))]

    def r(v: float, places: int = 2) -> float | None:
        return None if math.isnan(v) else round(v, places)

    return {
        "pages": n_cand,
        "ref_pages": n_ref,
        "page_count_equal": n_cand == n_ref,
        "ref_lines": total,
        "lines_matched": matched,
        "line_agreement": r(100 * matched / total if total else float("nan"), 1),
        "page_breaks": breaks,
        "page_breaks_same": same_breaks,
        "page_break_agreement": r(100 * same_breaks / breaks, 1) if breaks else None,
        "left_median": r(_percentile(dx, 0.5)),
        "left_p95": r(_percentile(dx, 0.95)),
        "baseline_median": r(_percentile(dy, 0.5)),
        "baseline_p95": r(_percentile(dy, 0.95)),
        "position_median": r(_percentile(dist, 0.5)),
        "position_p95": r(_percentile(dist, 0.95)),
        "picture_mean": r(sum(pages) / len(pages), 3) if pages else None,
        "picture_worst_quarter": r(sum(worst) / len(worst), 3) if pages else None,
        "picture_whole_page_mean": r(sum(whole) / len(whole), 3) if whole else None,
    }


def shifted_copy(src: Path, dst: Path, right: float, down: float) -> None:
    """A copy of a PDF with every page's content moved, for the position control."""
    source = pdfium.PdfDocument(str(src))
    out = pdfium.PdfDocument.new()
    for i in range(len(source)):
        w, h = source[i].get_size()
        xobject = source.page_as_xobject(i, out)
        obj = xobject.as_pageobject()
        obj.set_matrix(pdfium.PdfMatrix().translate(right, -down))
        page = out.new_page(w, h)
        page.insert_obj(obj)
        page.gen_content()
        page.close()
    out.save(str(dst))
    out.close()
    source.close()
