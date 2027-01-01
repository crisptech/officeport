"""Controls for the .odp writer's tests (M16 16i): each writer rule taken out of officeport/odpwrite.py (and the two
.odp reader rules 16i added to officeport/odp.py) in turn; tests/test_odpwrite.py must fail every time. The files are
put back byte for byte after each mutant and checked by md5 at the end.

    python benchmarks/odpwrite_mutants.py
"""

from __future__ import annotations

import hashlib
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
W = ROOT / "src" / "officeport" / "odpwrite.py"
R = ROOT / "src" / "officeport" / "odp.py"
MUTANTS = [
    ("mimetype stored", W, 'MIME.encode("ascii"), compress_type=zipfile.ZIP_STORED', 'MIME.encode("ascii"), compress_type=zipfile.ZIP_DEFLATED'),
    ("pictures in the manifest", W, "            else:\n                entry(name, mime)\n", "            else:\n                pass\n"),
    ("page size", W, '"fo:page-width": pt(w)', '"fo:page-width": pt(720)'),
    ("master shapes on the master page", W, '            self.tree(s.master_root, s.master_rels, el, "master")', "            pass"),
    ("master shapes hidden", W, 'dp["presentation:background-objects-visible"] = "false"', 'dp["presentation:background-objects-visible"] = "true"'),
    ("hidden slides", W, 'dp["presentation:visibility"] = "hidden"', 'dp["presentation:visibility"] = "visible"'),
    ("slide background", W, "dp: dict = self.background_props(((s.root, s.rels),), s) or {}", "dp: dict = {}"),
    ("flips in the path", W, "            return round(vw - v if fh else v)", "            return round(v)"),
    ("text area", W, '"draw:text-areas": f"{xs[0]} {ys[0]} {xs[1]} {ys[1]}"', '"draw:text-areas": f"0 0 {vw} {vh}"'),
    ("rotation", W, 'f"rotate({_num(-t, 6)})', 'f"rotate({_num(t, 6)})'),
    ("group mapping", W, "self.children(el, rels, g, where, inner, _mul(gm, m) if m else gm, depth + 1)",
     "self.children(el, rels, g, where, mapping, _mul(gm, m) if m else gm, depth + 1)"),
    ("straight lines", W, 'if name in ("line", "straightConnector1") and not has_text', 'if name in ("nothing",) and not has_text'),
    ("arrowheads", W, '            out[f"draw:marker-{key}"] = label\n', ""),
    ("dashes", W, '            out["draw:stroke"] = "dash"\n', ""),
    ("fill opacity", W, '            if fill[2] < 0.999:\n                out["draw:opacity"] = pct(fill[2])\n', ""),
    ("gradient angle", W, "angle = (90 - fill[2]) % 360", "angle = fill[2] % 360"),
    ("shadow", W, 'out["draw:shadow"] = "visible"', 'out["draw:shadow"] = "hidden"'),
    ("autofit font scale", W, "return max(math.floor(size * scale + 0.5) if scale < 1 else size, 1.0)", "return max(size, 1.0)"),
    ("line spacing reduction", W, 'pp["fo:line-height"] = pct(max(ln[1] - reduce, 0.1))', 'pp["fo:line-height"] = pct(max(ln[1], 0.1))'),
    ("font-independent line spacing", W, 'pp["style:font-independent-line-spacing"] = "true"', 'pp["style:font-independent-line-spacing"] = "false"'),
    ("no space before a box's first paragraph", W, "before = 0.0 if first else self.p.space(", "before = self.p.space("),
    ("paragraph alignment", W, 'pp["fo:text-align"] = {"ctr": "center"', 'pp["fo:text-align"] = {"ctr": "start"'),
    ("bold", W, 'bold = "bold" if rp.get("b") else "normal"', 'bold = "normal"'),
    ("text colour", W, 'out["fo:color"] = hexc(color)', 'out["fo:color"] = hexc("000000")'),
    ("underline", W, 'out["style:text-underline-style"] = "solid"', 'out["style:text-underline-style"] = "none"'),
    ("list levels nested", W, "            for _ in range(lvl):\n                sub = E(", "            for _ in range(0):\n                sub = E("),
    ("bullet character", W, '"text:bullet-char": (bullet[1] or "•")[0]', '"text:bullet-char": "•"'),
    ("bullet font", W, '                tp["style:font-name"] = self.font(font)\n', ""),
    ("bullet hanging indent", W, '"text:min-label-width": pt(label)', '"text:min-label-width": pt(0)'),
    ("number suffix", W, '"style:num-suffix": suffix or None', '"style:num-suffix": None'),
    ("placeholder class", W, '            cls = CLASSES.get(ph.get("type") or "obj")', "            cls = None"),
    ("empty placeholder", W, '                    frame.set(q("presentation:placeholder"), "true")\n', "                    pass\n"),
    ("pictures", W, "            if path:\n                images.append(path)\n", "            pass\n"),
    ("picture crop", W, '                g["fo:clip"] = clip\n', "                pass\n"),
    ("table column widths", W, '"style:column-width": pt(cw)', '"style:column-width": pt(1)'),
    ("table spans", W, '"table:number-columns-spanned": str(span) if span > 1 else None', '"table:number-columns-spanned": None'),
    ("table cell fill", W, '                self.fill_props(info["fill"], g)\n', ""),
    ("table borders", W, 'para[f"fo:border-{edge}"] = f"{pt(line.width)} solid {hexc(line.color)}"', 'para[f"fo:border-{edge}"] = "none"'),
    ("chart class", W, '"chart:class": CHART_CLASS.get(ch.kind, "chart:bar")', '"chart:class": "chart:line"'),
    ("chart values", W, '"office:value": repr(float(v))', '"office:value": "0"'),
    ("chart grouping", W, '        cp["chart:stacked"] = "true"\n', "        pass\n"),
    ("chart object in the manifest", W, '        self.files[folder + "/"] = (b"", CHART_MIME)\n', ""),
    ("notes", W, "        notes = self.notes(s)\n", "        notes = None\n"),
    ("white space", W, 're.split(r"(\\t| {2,}|^ | $|\\n)", text)', "[text]"),
    ("slide number field", W, '            if kind == "num":\n', "            if False:\n"),
    ("body insets", W, 'pt(bp.get("lIns", 7.2)), pt(bp.get("tIns", 3.6))', 'pt(7.2), pt(3.6)'),
    ("text anchor", W, '{"ctr": "middle", "b": "bottom"}.get(bp.get("anchor", "t"), "top")', '"top"'),
    ("no wrap", W, 'g["fo:wrap-option"] = "wrap" if wrap else "no-wrap"', 'g["fo:wrap-option"] = "wrap"'),
    ("vertical text", W, '            g["style:writing-mode"] = "tb-lr"\n', "            pass\n"),
    ("text columns", W, '            g["fo:column-count"] = str(cols)\n', "            pass\n"),
    ("right to left", W, '            pp["style:writing-mode"] = "rl-tb"\n', "            pass\n"),
    ("tab stops", W, '            pp["_tabs"] = tuple((pos, kind) for pos, kind, _l in props["tabs"])\n', "            pass\n"),
    ("tab distance", W, '            pp["style:tab-stop-distance"] = pt(props["defTab"])\n', "            pass\n"),
    ("odp and odg written from their own reader", W, "        return odp.OdpDeck, odp.OdpPainter", "        return pptx.Deck, pptx.Painter"),
    ("reader: numeric text areas as padding", R, '            g["fo:padding-" + side] = f"{max(pad + add, 0.0):.3f}pt"', "            pass"),
    ("reader: a chart object with no picture", R,
     '        if kind in ("object-ole", "plugin", "applet", "floating-frame") and not images:',
     '        if kind in ("object", "object-ole", "plugin", "applet", "floating-frame") and not images:'),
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
                                str(ROOT / "tests" / "test_odpwrite.py")], capture_output=True, text=True, cwd=ROOT, check=False)
        finally:
            path.write_bytes(raw)
        ok = r.returncode != 0
        caught += ok
        print(f"{'caught' if ok else 'MISSED'}  {name}")
    after = {p: md5(p) for p in (W, R)}
    print(f"{caught} of {len(MUTANTS)} caught; files {'unchanged' if after == before else 'CHANGED'} (md5)")
    return 0 if caught == len(MUTANTS) and after == before else 1


if __name__ == "__main__":
    sys.exit(main())
