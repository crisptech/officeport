"""Controls for the .pptx writer's tests (M16 16o): each writer rule taken out of officeport/pptxwrite.py (and the two
pieces 16o added to officeport/odp.py: the notes kept as text, the shrink the painter chose) in turn;
tests/test_pptxwrite.py must fail every time. The files are put back byte for byte after each mutant and checked by
md5 at the end.

    python benchmarks/pptxwrite_mutants.py
"""

from __future__ import annotations

import hashlib
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
W = ROOT / "src" / "officeport" / "pptxwrite.py"
R = ROOT / "src" / "officeport" / "odp.py"
MUTANTS = [
    ("schema order", W, "            if order is None or len(el) < 2:\n                continue", "            if True:\n                continue"),
    ("out-of-place elements left out", W,
     '                    self.lost[f"elements out of place ({_local(c)} in {_local(el)})"] += 1\n                    continue\n',
     '                    self.lost[f"elements out of place ({_local(c)} in {_local(el)})"] += 1\n'),
    ("extension lists left out", W, 'if c.tag in (A + "extLst", P + "extLst") or _local(c) == "extLst":', "if False:"),
    ("other namespaces left out", W, "if ns not in (A[1:-1], P[1:-1], C[1:-1]):", "if False:"),
    ("private attributes out", W,
     'if key.startswith("{") and not key.startswith(R) or (not key.startswith("{") and key.startswith("odp")):',
     'if key.startswith("{") and not key.startswith(R):'),
    ("foreign attributes out", W,
     'if key.startswith("{") and not key.startswith(R) or (not key.startswith("{") and key.startswith("odp")):',
     'if not key.startswith("{") and key.startswith("odp"):'),
    ("whole numbers", W, "            fixed = _clamp_int(value, *rng)\n", "            fixed = value\n"),
    ("ranges", W, "return str(int(min(max(round(v), lo), hi)))", "return str(int(round(v)))"),
    ("non-visual properties made", W, "                    nv = ET.Element(nv_tag)\n                    el.insert(0, nv)\n",
     "                    continue\n"),
    ("shape ids unique", W, 'new = ids["_n"] = ids.get("_n", 1) + 1', "new = 9"),
    ("group transform in the slide's space", W,
     'vals = (x0, y0) if tag.endswith("Off") or tag == "off" else (x1 - x0, y1 - y0)', "vals = (0, 0)"),
    ("cell text body", W, 'if tag == A + "tc" and el.find(A + "txBody") is None:', "if False:"),
    ("two gradient stops", W, "                if len(stops) == 1:\n", "                if False:\n"),
    ("row height", W, '                el.set("h", "0")\n', "                pass\n"),
    ("connections follow ids", W, '                        c.set("id", str(new))\n', "                        pass\n"),
    ("connections to nothing go", W, "                    if new is None:\n                        parent.remove(c)\n",
     "                    if new is None:\n                        pass\n"),
    ("animations out", W, "            root.remove(timing)\n", "            pass\n"),
    ("pictures written once", W, "        found = self.media.get(part)\n", "        found = None\n"),
    ("a picture with no part goes", W, "                        pic.remove(child)\n", "                        pass\n"),
    ("web links kept", W, '                        out_rels[rid] = ("hyperlink", url, "External")\n                        continue\n',
     ""),
    ("tables kept", W, 'if uri == URI_TABLE and gd.find(A + "tbl") is not None:', "if False:"),
    ("theme colours", W, 'ET.SubElement(ET.SubElement(cs, A + name), A + "srgbClr", {"val": value})',
     "ET.SubElement(cs, A + name)"),
    ("three styles a list in the theme", W, "    for w in (6350, 12700, 19050):", "    for w in (6350,):"),
    ("notes slides", W, "        notes = self.notes_text(s)\n", "        notes = []\n"),
    ("shrink as font scale", W, '                        fit.set("fontScale", str(round(scale * 100000)))\n',
     "                        pass\n"),
    ("odp chart as a chart part", W, "            root = chart_space(found[0], found[1])\n", "            root = None\n"),
    ("chart values", W, '            el(pt, "v").text = repr(f)\n', '            el(pt, "v").text = "0"\n'),
    ("chart series colour", W, "            color_fill(ser, rgb)\n", "            pass\n"),
    ("chart axis text", W, "        tx_pr(cat, ch.cat_style)\n", ""),
    ("chart workbook left out", W, 'if c.tag in (C + "externalData", ', "if c.tag in ("),
    ("SVG extension kept", W, "            if found is not None:\n                svg = ET.Element(A + \"extLst\")",
     "            if False:\n                svg = ET.Element(A + \"extLst\")"),
    ("slide ids from 256", W, '{"id": str(256 + k)', '{"id": str(1 + k)'),
    ("layout ids from 2147483648", W, 'P + "sldLayoutId", {"id": str(2147483648 + self.ids)',
     'P + "sldLayoutId", {"id": str(self.ids)'),
    ("slide size", W, 'ET.SubElement(pres, P + "sldSz", {"cx": str(cx), "cy": str(cy)})',
     'ET.SubElement(pres, P + "sldSz", {"cx": "9144000", "cy": str(cy)})'),
    ("content type overrides", W, "                overrides.append((path, TYPES[kind]))\n", "                pass\n"),
    ("picture content types", W, "                defaults[ext] = kind\n", "                pass\n"),
    ("relative targets", W, "target if mode else posixpath.relpath(target, folder)", "target"),
    ("reader: notes kept as text", R, "                        self.notes[part] = paras[:5000]\n", "                        pass\n"),
    ("reader: the shrink chosen", R, "            self.shrunk[id(body)] = (scale, reduce)\n", "            pass\n"),
]


def md5(p: Path) -> str:
    return hashlib.md5(p.read_bytes()).hexdigest()


def main() -> int:
    before = {p: md5(p) for p in (W, R)}
    caught = 0
    for name, path, old, new in MUTANTS:
        raw = path.read_bytes()
        text = raw.decode("utf-8")
        crlf = "\r\n" in text
        body = text.replace("\r\n", "\n")
        if body.count(old) < 1:
            print(f"NOT FOUND  {name}")
            continue
        mutated = body.replace(old, new, 1)
        try:
            path.write_bytes((mutated.replace("\n", "\r\n") if crlf else mutated).encode("utf-8"))
            r = subprocess.run([sys.executable, "-m", "pytest", "-q", "-x", "-p", "no:cacheprovider",
                                str(ROOT / "tests" / "test_pptxwrite.py")], capture_output=True, text=True, cwd=ROOT, check=False)
        finally:
            path.write_bytes(raw)
        ok = r.returncode != 0
        caught += ok
        print(f"{'caught' if ok else 'MISSED'}  {name}", flush=True)
    after = {p: md5(p) for p in (W, R)}
    print(f"{caught} of {len(MUTANTS)} caught; files {'unchanged' if after == before else 'CHANGED'} (md5)")
    return 0 if caught == len(MUTANTS) and after == before else 1


if __name__ == "__main__":
    sys.exit(main())
