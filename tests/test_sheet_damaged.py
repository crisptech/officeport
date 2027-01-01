"""Damaged spreadsheets: mutated copies of an xlsx, xlsm, xlsb, ods, csv and dbf must give a workbook or an
OfficeportError, never another exception, and quickly. Each case is read and, when it reads, written to xlsx, ods
and csv. The cases run in a process of their own capped at 1 GB (memcap.py), so a file that asks for too much
memory meets the cap instead of the machine's limit; a watchdog ends that process when one case runs for more than
60 seconds, so a hang fails loudly."""

from __future__ import annotations

import faulthandler
import io
import json
import random
import re
import struct
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import pytest

from officeport import sheet
from officeport.errors import OfficeportError

openpyxl = pytest.importorskip("openpyxl")

EXTREMES = ("0", "-1", "1", "99999999", "-99999999", "abc", "", "4294967296", "0.5", "1e9", "XFD1048577", "A0",
            "ZZZZ1", "1:1048576")
_VALUE = re.compile(rb'((?:r|ref|s|t|count|min|max|width|ht|xSplit|ySplit|topLeftCell|sqref|numFmtId|fontId|fillId|'
                    rb'borderId|xfId|sheetId|localSheetId|number-columns-repeated|number-rows-repeated|'
                    rb'number-columns-spanned|number-rows-spanned|value|date-value|time-value|style-name)=")[^"]*"')


def _book():
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "Data"
    ws.append(["name", "amount", "day", "ok"])
    for i in range(30):
        ws.append([f"row {i}", i * 1.25, f"=B{i + 2}*2", i % 2 == 0])
    ws.merge_cells("F1:G3")
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 18
    ws["A1"].font = openpyxl.styles.Font(bold=True, color="FFFF0000")
    ws["B2"].number_format = "0.00"
    two = book.create_sheet("Two")
    two["A1"] = "=SUM(Data!B2:B31)"
    from openpyxl.workbook.defined_name import DefinedName
    book.defined_names["Amounts"] = DefinedName("Amounts", attr_text="Data!$B$2:$B$31")
    return book


def seeds(tmp_path) -> dict[str, bytes]:
    import xlsbmake
    book = _book()
    out = {}
    book.save(tmp_path / "s.xlsx")
    out["xlsx"] = (tmp_path / "s.xlsx").read_bytes()
    with zipfile.ZipFile(tmp_path / "s.xlsx") as zin, zipfile.ZipFile(tmp_path / "s.xlsm", "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("xl/vbaProject.bin", b"\xd0\xcf\x11\xe0" + b"\0" * 508)
    out["xlsm"] = (tmp_path / "s.xlsm").read_bytes()
    xlsbmake.write(book, tmp_path / "s.xlsb", {("Data", f"C{r}"): (r - 2) * 2.5 for r in range(2, 32)})
    out["xlsb"] = (tmp_path / "s.xlsb").read_bytes()
    sheet.write(sheet.read(tmp_path / "s.xlsx"), tmp_path / "s.ods")
    out["ods"] = (tmp_path / "s.ods").read_bytes()
    sheet.write(sheet.read(tmp_path / "s.xlsx"), tmp_path / "s.csv")
    out["csv"] = (tmp_path / "s.csv").read_bytes()
    fields = [("NAME", "C", 10, 0), ("QTY", "N", 8, 2), ("DAY", "D", 8, 0), ("OK", "L", 1, 0)]
    head = struct.pack("<BBBBIHH", 3, 124, 1, 1, 30, 32 + 32 * len(fields) + 1, 1 + 27) + b"\0" * 17 + b"\x57\0\0"
    for name, typ, flen, dec in fields:
        head += name.encode().ljust(11, b"\0") + typ.encode() + b"\0" * 4 + bytes([flen, dec]) + b"\0" * 14
    body = b"".join(b" " + f"row {i}".encode().ljust(10) + f"{i * 1.25:8.2f}".encode() + b"20240229" + b"TF"[i % 2:i % 2 + 1]
                    for i in range(30))
    out["dbf"] = head + b"\r" + body + b"\x1a"
    return out


def mutate(data: bytes, kind: str, rng: random.Random) -> bytes:
    """One damaged copy: bytes flipped, the file cut, or (for zip packages) a part's XML or records cut, scrambled
    or given extreme values."""
    choice = rng.randrange(5)
    if choice == 0 or kind in ("csv", "dbf"):
        raw = bytearray(data)
        if choice == 1:
            return bytes(raw[:rng.randrange(len(raw) + 1)])
        for _ in range(rng.randint(1, 12)):
            raw[rng.randrange(len(raw))] = rng.randrange(256)
        if kind == "dbf" and choice == 2:  # the header's counts and lengths
            struct.pack_into("<IHH", raw, 4, rng.choice((0, 1, 2**31, 2**32 - 1)), rng.randrange(65536),
                             rng.randrange(65536))
        return bytes(raw)
    source = zipfile.ZipFile(io.BytesIO(data))
    names = [n for n in source.namelist() if n.endswith((".xml", ".bin")) and not n.endswith("vbaProject.bin")]
    target = rng.choice(names)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name in source.namelist():
            part = source.read(name)
            if name == target and part:
                if choice == 1:
                    part = part[:rng.randrange(len(part) + 1)]
                elif choice == 2 or name.endswith(".bin"):
                    raw = bytearray(part)
                    for _ in range(rng.randint(1, 6)):
                        raw[rng.randrange(len(raw))] = (rng.choice(b'<>/"= \x00:') if name.endswith(".xml")
                                                        else rng.randrange(256))
                    part = bytes(raw)
                else:  # extreme attribute values: the XML stays well-formed, so the reader goes deep
                    rate = rng.choice((0.02, 0.2, 1.0))
                    part = _VALUE.sub(lambda m, rate=rate: m.group(1) + rng.choice(EXTREMES).encode() + b'"'
                                      if rng.random() < rate else m.group(0), part)
            z.writestr(name, part)
    return out.getvalue()


def run_cases(tmp_path: Path) -> dict:
    rng = random.Random(20261207)
    counts = {}
    slowest = 0.0
    for kind, data in seeds(tmp_path).items():
        read = refused = 0
        for _ in range(60):
            case = tmp_path / f"case.{kind}"
            case.write_bytes(mutate(data, kind, rng))
            faulthandler.dump_traceback_later(60, exit=True)
            start = time.perf_counter()
            try:
                wb = sheet.read(case)
                for out in ("xlsx", "ods", "csv"):
                    sheet.write(wb, tmp_path / f"out.{out}")
                read += 1
            except OfficeportError:
                refused += 1
            finally:
                faulthandler.cancel_dump_traceback_later()
            slowest = max(slowest, time.perf_counter() - start)
        counts[kind] = (read, refused)
    return {"counts": counts, "slowest": slowest}


def test_damaged_spreadsheets_never_crash_or_hang(tmp_path):
    here = Path(__file__).resolve().parent
    p = subprocess.run([sys.executable, str(Path(__file__).resolve()), str(tmp_path)], capture_output=True, text=True, check=False,
                       encoding="utf-8", errors="replace", cwd=str(here), timeout=900)
    line = next((x for x in p.stdout.splitlines() if x.startswith("RESULT ")), None)
    assert line, p.stderr[-3000:]
    r = json.loads(line[7:])
    counts, slowest = r["counts"], r["slowest"]
    print(f"damaged spreadsheets (read, refused): {counts}, slowest {slowest:.2f} s")
    assert all(a + b == 60 for a, b in counts.values())
    # every kind but csv must reach a refusal to mean anything (any text reads as a table: csv refuses only binary)
    assert all(b > 0 for kind, (a, b) in counts.items() if kind != "csv")
    assert sum(a for a, b in counts.values()) > 0
    assert slowest < 10


if __name__ == "__main__":
    import memcap
    memcap.cap(1024)
    print("RESULT " + json.dumps(run_cases(Path(sys.argv[1]))), flush=True)
