"""What the benchmark scripts share: where the corpus is, and how LibreOffice is run.

The corpus is not part of the repository (third-party documents). Each pair is a folder with
`doc.docx` and `ref.pdf`, the PDF that Microsoft Word exported from the document, plus a
`manifest.json` beside the folders. The default place is the sibling project's scratch folder.
"""

from __future__ import annotations

import json
import os
import subprocess
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
# OFFICEPORT_BENCH_WORK puts outputs elsewhere (a held-out set scored apart from the first one);
# OFFICEPORT_LO_PROFILE names LibreOffice's profile (one that has started once, set light).
WORK = Path(os.environ.get("OFFICEPORT_BENCH_WORK") or ROOT / "work" / "m4")
# the documents with Word's PDFs are not in the repository: a folder named by OFFICEPORT_CORPUS, else one beside this checkout
DEFAULT_CORPUS = Path(os.environ.get("OFFICEPORT_CORPUS") or next(ROOT.parent.glob("*/work/office-corpus/word"), ROOT / "corpus"))
# OFFICEPORT_BENCH_DOC names the source file in each pair's folder (doc.odt, doc.rtf: the same documents in other kinds)
SOURCE = os.environ.get("OFFICEPORT_BENCH_DOC") or "doc.docx"


def pairs(corpus: Path) -> list[dict]:
    """The corpus pairs in order: name, short name, docx, ref, pages, tags, doubts. Entries marked "dropped" in the
    manifest (a reference PDF found unfit, with the reason) are left out."""
    manifest = json.loads((corpus / "manifest.json").read_text(encoding="utf-8"))
    out = []
    for item in manifest:
        if item.get("dropped"):
            continue
        name = item["folder"].split("/")[-1]
        folder = corpus / name
        out.append({
            "name": name,
            "short": name[:3] + " " + name[4:24],
            "docx": folder / SOURCE,
            "ref": folder / "ref.pdf",
            "pages": item["pdf_pages"],
            "tags": item["tags"],
            "doubts": item["doubts"],
        })
    return out


def soffice() -> Path | None:
    """LibreOffice's console launcher (it waits for the conversion), as Latheport runs it."""
    override = os.environ.get("OFFICEPORT_SOFFICE")
    places = [Path(override)] if override else []
    for var in ("ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(var)
        if base:
            places.append(Path(base) / "LibreOffice" / "program" / "soffice.com")
    for place in places:
        if place.is_file():
            return place
    return None


def _stop_tree(pid: int) -> None:
    """Stops the process we started and the processes it started (soffice.bin under soffice),
    by that exact process id."""
    subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True, check=False)


def libreoffice_to_pdf(docx: Path, out_pdf: Path, timeout: float = 600) -> float:
    """Converts with headless LibreOffice and a private profile, process start included.
    Returns the wall time in seconds; raises RuntimeError when no PDF comes out."""
    exe = soffice()
    if exe is None:
        raise RuntimeError("LibreOffice was not found")
    profile = Path(os.environ.get("OFFICEPORT_LO_PROFILE") or WORK / "lo-profile")
    profile.mkdir(parents=True, exist_ok=True)
    outdir = out_pdf.parent / "_lo"
    outdir.mkdir(parents=True, exist_ok=True)
    for old in outdir.glob("*.pdf"):
        old.unlink()
    cmd = [str(exe), "--headless", "--norestore", "--nolockcheck", "--nodefault",
           f"-env:UserInstallation={profile.as_uri()}", "--convert-to", "pdf", "--outdir", str(outdir), str(docx)]
    start = time.perf_counter()
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL)
    try:
        proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        _stop_tree(proc.pid)
        proc.communicate()
        raise RuntimeError(f"LibreOffice did not finish in {timeout:.0f} s") from None
    elapsed = time.perf_counter() - start
    produced = list(outdir.glob("*.pdf"))
    if not produced:
        raise RuntimeError("LibreOffice produced no PDF")
    produced[0].replace(out_pdf)
    return elapsed
