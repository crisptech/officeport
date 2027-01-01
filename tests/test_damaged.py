"""The damaged-input loop: mutated documents must give a OfficeportError or a result, never
another exception and never a hang.

The seeds are a document built in code and, when the corpus folder is beside the repository, three
small corpus documents (real files reach far more of the reader and the layout). A watchdog ends
the process when a single case runs for more than 60 seconds, so a hang fails the run loudly.
"""

from __future__ import annotations

import faulthandler
import io
import os
import random
import re
import time
import zipfile
from pathlib import Path

from fixtures import para, write_docx

import officeport
from officeport.errors import OfficeportError

ROOT = Path(__file__).resolve().parent.parent
CORPUS = Path(os.environ.get("OFFICEPORT_CORPUS") or next(ROOT.parent.glob("*/work/office-corpus/word"), ROOT / "corpus"))
CORPUS_SEEDS = ("013-defra-declaration-authorisation-english-only", "024-govuk-request-flexible-working-docx-form",
                "003-un-s-2025-100-en")
EXTREMES = ("0", "-1", "1", "99999999", "-99999999", "abc", "", "4294967296", "0.5", "1e9")
_VALUE = re.compile(rb'(w:(?:val|w|h|pos|left|right|top|bottom|line|before|after|hanging|firstLine|sz|space|cx|cy|ilvl|numId)=")[^"]*"')


def seed_document(tmp_path: Path) -> bytes:
    cell = '<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>{}</w:tc>'
    numbered = para("item", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    body = (para("Heading text", '<w:pStyle w:val="Child"/><w:keepNext/>') + numbered + numbered
            + para("word " * 80, '<w:jc w:val="both"/><w:spacing w:line="276" w:lineRule="auto"/>')
            + f'<w:tbl><w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid><w:tr>{cell.format(para("a b c"))}'
            + f'{cell.format(para("d"))}</w:tr></w:tbl>'
            + '<w:p><w:r><w:t>tab</w:t><w:tab/><w:t>bed</w:t><w:br w:type="page"/></w:r></w:p>' + para("end"))
    return write_docx(tmp_path / "seed.docx", body).read_bytes()


def mutate(data: bytes, rng: random.Random) -> bytes:
    """One damaged copy: bytes of the ZIP flipped, or a part's XML cut, scrambled or given extreme values."""
    choice = rng.randrange(5)
    if choice == 0:
        raw = bytearray(data)
        for _ in range(rng.randint(1, 12)):
            raw[rng.randrange(len(raw))] = rng.randrange(256)
        return bytes(raw)
    source = zipfile.ZipFile(io.BytesIO(data))
    names = [n for n in source.namelist() if n.endswith(".xml") and n.startswith("word/")]
    target = rng.choice(names)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name in source.namelist():
            part = source.read(name)
            if name == target:
                if choice == 1:
                    part = part[:rng.randrange(len(part) + 1)]
                elif choice == 2:
                    raw = bytearray(part)
                    for _ in range(rng.randint(1, 6)):
                        raw[rng.randrange(len(raw))] = rng.choice(b'<>/"= \x00w:')
                    part = bytes(raw)
                else:  # extreme attribute values: the XML stays well-formed, so the layout is reached
                    rate = rng.choice((0.02, 0.2, 1.0))
                    part = _VALUE.sub(lambda m, rate=rate: m.group(1) + rng.choice(EXTREMES).encode() + b'"'
                                      if rng.random() < rate else m.group(0), part)
            z.writestr(name, part)
    return out.getvalue()


def test_damaged_documents_never_crash_or_hang(tmp_path):
    seeds = [(seed_document(tmp_path), 1700)]
    used = 0
    for name in CORPUS_SEEDS:
        path = CORPUS / name / "doc.docx"
        if path.exists():
            seeds.append((path.read_bytes(), 150))
            used += 1
    rng = random.Random(20261112)
    cases = refused = converted = 0
    slowest = 0.0
    work = tmp_path / "case.docx"
    for data, count in seeds:
        for _ in range(count):
            work.write_bytes(mutate(data, rng))
            faulthandler.dump_traceback_later(60, exit=True)
            start = time.perf_counter()
            try:
                officeport.convert(work, tmp_path / "case.pdf")
                converted += 1
            except OfficeportError:
                refused += 1
            finally:
                faulthandler.cancel_dump_traceback_later()
            slowest = max(slowest, time.perf_counter() - start)
            cases += 1
    print(f"damaged documents: {cases} cases, {converted} converted, {refused} refused, slowest {slowest:.2f} s, "
          f"corpus seeds used: {used} of {len(CORPUS_SEEDS)}")
    assert cases >= 1700
    assert converted > 0 and refused > 0  # the loop must reach both outcomes to mean anything
    assert slowest < 30
