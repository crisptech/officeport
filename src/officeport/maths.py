"""Equations: read from Office's maths (ECMA-376 Part 1, 22.1) and from MathML 3 (an OpenDocument formula), set with the measures
a maths font carries (the OpenType MATH table: https://learn.microsoft.com/typography/opentype/spec/math), and written as either.

An equation is a row, a list of `Node`s. A node's rows are its parts, in the order its kind names:

    run            its letters, in `text`; opts: sty (p, b, i, bi), scr (roman, script, fraktur, double-struck, sans-serif, monospace), nor
    frac           numerator, denominator; opts: type (bar, skw, lin, noBar)
    script         base, below, above (None: there is none); pre: the same, before the base
    rad            degree or None, body
    nary           below, above, body; opts: chr, limLoc (undOvr, subSup)
    delim          one row for each part; opts: beg, end, sep
    matrix, eqarr  rows of cells, each a row of nodes; for eqarr one cell a row, lined up at each "&"
    func           name, body
    lim            base, what stands below or above; opts: pos (low, upp)
    acc, bar, group  base; opts: chr, pos (top, bot)
    box, border, phant  base
"""

from __future__ import annotations

import itertools
import struct
import unicodedata
from collections import Counter
from dataclasses import dataclass, field, replace
from pathlib import Path
from xml.etree import ElementTree as ET

from .common import escape, quoteattr
from .model import Inline

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
ML = "{http://www.w3.org/1998/Math/MathML}"
MAX_DEPTH = 40
FONT = "Cambria Math"


@dataclass(slots=True)
class Node:
    kind: str
    parts: list = field(default_factory=list)
    text: str = ""
    opts: dict = field(default_factory=dict)


@dataclass(slots=True)
class Maths:
    """One equation as a paragraph holds it."""

    row: list
    display: bool = False  # on a line of its own, set larger and taller
    align: str = ""  # of one on a line of its own: left, right, center, centerGroup


def inline(row: list, rp: dict | None, display: bool = False, align: str = "") -> Inline:
    """The piece of a paragraph an equation is."""
    return Inline("math", linear(row), rp, Maths(row, display, align))


def of(el, rp: dict | None, side: str = "") -> list:
    """The pieces of a paragraph that an m:oMath is, or the equations of an m:oMathPara (each on a line of its own)."""
    whole = next(el.iter(M + "oMathPara"), None)
    if whole is not None:
        side = _val(whole, "oMathParaPr/jc", side).strip()
    out: list = []
    for one in el.iter(M + "oMath"):
        row = read_omml(one)
        if row:
            if out:
                out.append(Inline("br", "\n", rp, "line"))
            out.append(inline(row, rp, whole is not None, side if whole is not None else ""))
    return out


def settle(items: list) -> None:
    """An equation with text beside it is part of that line, whatever its document calls it."""
    if any(i.kind not in ("math", "br") and not (i.kind == "t" and not i.text.strip()) for i in items):
        for i in items:
            if i.kind == "math":
                i.data.display = False


def alone(items: list) -> str:
    """How a paragraph of nothing but equations on lines of their own stands: left, right or center; empty for any other."""
    if not any(i.kind == "math" for i in items) or any(not i.data.display if i.kind == "math" else i.kind != "br" and (i.kind != "t" or i.text.strip()) for i in items):
        return ""
    side = next(i.data.align for i in items if i.kind == "math")
    return side if side in ("left", "right") else "center"


# --- letters ----------------------------------------------------------------------------------------------------------

_LOOKS = {"BOLD": ("b", "roman"), "ITALIC": ("i", "roman"), "BOLD ITALIC": ("bi", "roman"), "SCRIPT": ("p", "script"), "BOLD SCRIPT": ("b", "script"),
          "FRAKTUR": ("p", "fraktur"), "BOLD FRAKTUR": ("b", "fraktur"), "DOUBLE-STRUCK": ("p", "double-struck"), "SANS-SERIF": ("p", "sans-serif"),
          "SANS-SERIF BOLD": ("b", "sans-serif"), "SANS-SERIF ITALIC": ("i", "sans-serif"), "SANS-SERIF BOLD ITALIC": ("bi", "sans-serif"),
          "MONOSPACE": ("p", "monospace")}
_HOLES = {("i", "roman", "h"): "\u210e", **{("p", "script", a): b for a, b in zip("BEFHILMRego", "\u212c\u2130\u2131\u210b\u2110\u2112\u2133\u211b\u212f\u210a\u2134", strict=True)},
          **{("p", "fraktur", a): b for a, b in zip("CHIRZ", "\u212d\u210c\u2111\u211c\u2128", strict=True)},
          **{("p", "double-struck", a): b for a, b in zip("CHNPQRZ", "\u2102\u210d\u2115\u2119\u211a\u211d\u2124", strict=True)}}


def _alphabets() -> dict:
    """(sty, scr, letter) -> the letter of Unicode's mathematical alphabets, from their names."""
    out = dict(_HOLES)
    for code in range(0x1D400, 0x1D800):
        ch = chr(code)
        name = unicodedata.name(ch, "").removeprefix("MATHEMATICAL ")
        look = max((k for k in _LOOKS if name.startswith(k + " ")), key=len, default=None)
        plain = unicodedata.decomposition(ch).removeprefix("<font> ")
        if look and plain and " " not in plain:
            out[(*_LOOKS[look], chr(int(plain, 16)))] = ch
    return out


_ALPHABET: dict = {}


def letter(ch: str, sty: str = "i", scr: str = "roman") -> str:
    """A letter as it is drawn in an equation: x is slanted unless its run says otherwise, digits and capital Greek signs are too
    when their run is bold."""
    if not _ALPHABET:
        _ALPHABET.update(_alphabets())
    if sty == "p" and scr == "roman":
        return ch
    for look in ((sty, scr), ({"i": "p", "bi": "b"}.get(sty, sty), scr)):
        if (*look, ch) in _ALPHABET:
            return _ALPHABET[(*look, ch)]
    return ch


def plain(text: str) -> str:
    """Letters of the mathematical alphabets as ordinary ones."""
    return "".join(unicodedata.normalize("NFKC", ch) if 0x1D400 <= ord(ch) < 0x1D800 or ch in "\u210e" else ch for ch in text)


# --- Office's maths ---------------------------------------------------------------------------------------------------

def _val(el, path: str, default: str = "", bare: str = "1") -> str:
    """A property's value; `default` when it is not there, `bare` when it is there and has none."""
    found = el.find("/".join(M + p for p in path.split("/")))
    return default if found is None else found.get(M + "val", found.get("val", bare))


def _on(el, path: str, default: bool = False) -> bool:
    return _val(el, path, "1" if default else "0") not in ("0", "off", "false")


def read_omml(el, lost: Counter | None = None, depth: int = 0) -> list:
    """The row of nodes in an m:oMath, m:e, m:num and so on."""
    out: list = []
    if depth > MAX_DEPTH:
        return out

    def row(parent, tag: str) -> list:
        found = parent.find(M + tag)
        return read_omml(found, lost, depth + 1) if found is not None else []

    for child in el:
        tag = child.tag[len(M):] if isinstance(child.tag, str) and child.tag.startswith(M) else ""
        if tag == "r":
            text = "".join(t.text or "" for t in child.iter(M + "t"))
            if text:
                pr = child.find(M + "rPr")
                opts = {"sty": _val(pr, "sty", "i"), "scr": _val(pr, "scr", "roman"), "nor": _on(pr, "nor")} if pr is not None else {}
                out.append(Node("run", [], text, {k: v for k, v in opts.items() if v and (k, v) not in (("sty", "i"), ("scr", "roman"))}))
        elif tag == "f":
            out.append(Node("frac", [row(child, "num"), row(child, "den")], opts={"type": _val(child, "fPr/type", "bar")}))
        elif tag in ("sSub", "sSup", "sSubSup", "sPre"):
            out.append(Node("pre" if tag == "sPre" else "script", [row(child, "e"), row(child, "sub") if tag != "sSup" else None, row(child, "sup") if tag != "sSub" else None]))
        elif tag == "rad":
            degree = row(child, "deg")
            out.append(Node("rad", [None if _on(child, "radPr/degHide") or not degree else degree, row(child, "e")]))
        elif tag == "nary":
            chr_ = _val(child, "naryPr/chr", "\u222b")
            loc = _val(child, "naryPr/limLoc") or ("subSup" if chr_ in INTEGRALS else "undOvr")
            out.append(Node("nary", [None if _on(child, "naryPr/subHide") else row(child, "sub") or None, None if _on(child, "naryPr/supHide") else row(child, "sup") or None, row(child, "e")],
                            opts={"chr": chr_, "limLoc": loc}))
        elif tag == "d":
            signs = (("beg", "("), ("end", ")"), ("sep", "|"))
            out.append(Node("delim", [read_omml(e, lost, depth + 1) for e in child.findall(M + "e")],
                            opts={k: _val(child, f"dPr/{k}Chr", usual, "") for k, usual in signs}))
        elif tag == "m":
            out.append(Node("matrix", [[read_omml(e, lost, depth + 1) for e in r.findall(M + "e")] for r in child.findall(M + "mr")]))
        elif tag == "eqArr":
            out.append(Node("eqarr", [[read_omml(e, lost, depth + 1)] for e in child.findall(M + "e")]))
        elif tag == "func":
            out.append(Node("func", [row(child, "fName"), row(child, "e")]))
        elif tag in ("limLow", "limUpp"):
            out.append(Node("lim", [row(child, "e"), row(child, "lim")], opts={"pos": "low" if tag == "limLow" else "upp"}))
        elif tag == "acc":
            out.append(Node("acc", [row(child, "e")], opts={"chr": _val(child, "accPr/chr", "\u0302")}))
        elif tag == "bar":
            out.append(Node("bar", [row(child, "e")], opts={"pos": _val(child, "barPr/pos", "bot")}))
        elif tag == "groupChr":
            out.append(Node("group", [row(child, "e")], opts={"chr": _val(child, "groupChrPr/chr", "\u23df"), "pos": _val(child, "groupChrPr/pos", "bot")}))
        elif tag == "borderBox":
            out.append(Node("border", [row(child, "e")]))
        elif tag == "phant":
            out.append(Node("phant", [row(child, "e")], opts={"show": "1" if _on(child, "phantPr/show", True) else ""}))
        elif tag == "box":
            out.append(Node("box", [row(child, "e")]))
        elif tag == "oMath" or (not tag and isinstance(child.tag, str)):  # content controls, insertions and the like
            if not (isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] in ("del", "moveFrom", "rPr", "ctrlPr", "pPr")):
                out += read_omml(child, lost, depth + 1)
    return out


def write_omml(row: list) -> list:
    """The elements of a row, for an m:oMath, m:e and so on."""
    def el(tag: str, *children, **attrs) -> ET.Element:
        out = ET.Element(M + tag, {M + k: v for k, v in attrs.items()})
        out.extend(children)
        return out

    def said(tag: str, **props) -> ET.Element:
        return el(tag, *(el(k, val=v) for k, v in props.items() if v is not None))

    def held(tag: str, inner: list | None) -> ET.Element:
        return el(tag, *write_omml(inner or []))

    out = []
    for n in row:
        o = n.opts
        if n.kind == "run":
            props = {"nor": "1"} if o.get("nor") else {k: o[k] for k in ("scr", "sty") if o.get(k)}
            t = ET.Element(M + "t", {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
            t.text = n.text
            out.append(el("r", *([said("rPr", **props)] if props else []), t))
        elif n.kind == "frac":
            out.append(el("f", said("fPr", type=o.get("type", "bar")), held("num", n.parts[0]), held("den", n.parts[1])))
        elif n.kind == "script":
            base, sub, sup = n.parts
            tag = "sSubSup" if sub is not None and sup is not None else "sSub" if sub is not None else "sSup"
            out.append(el(tag, held("e", base), *([held("sub", sub)] if sub is not None else []), *([held("sup", sup)] if sup is not None else [])))
        elif n.kind == "pre":
            out.append(el("sPre", held("sub", n.parts[1]), held("sup", n.parts[2]), held("e", n.parts[0])))
        elif n.kind == "rad":
            out.append(el("rad", *([said("radPr", degHide="1")] if n.parts[0] is None else []), held("deg", n.parts[0]), held("e", n.parts[1])))
        elif n.kind == "nary":
            out.append(el("nary", said("naryPr", chr=o["chr"], limLoc=o["limLoc"], subHide="1" if n.parts[0] is None else None, supHide="1" if n.parts[1] is None else None),
                          held("sub", n.parts[0]), held("sup", n.parts[1]), held("e", n.parts[2])))
        elif n.kind == "delim":
            out.append(el("d", said("dPr", begChr=o["beg"], sepChr=o.get("sep", "|"), endChr=o["end"]), *(held("e", p) for p in n.parts)))
        elif n.kind == "matrix":
            out.append(el("m", *(el("mr", *(held("e", c) for c in r)) for r in n.parts)))
        elif n.kind == "eqarr":
            out.append(el("eqArr", *(held("e", r[0]) for r in n.parts)))
        elif n.kind == "func":
            out.append(el("func", held("fName", n.parts[0]), held("e", n.parts[1])))
        elif n.kind == "lim":
            out.append(el("limLow" if o["pos"] == "low" else "limUpp", held("e", n.parts[0]), held("lim", n.parts[1])))
        elif n.kind == "acc":
            out.append(el("acc", said("accPr", chr=o["chr"]), held("e", n.parts[0])))
        elif n.kind == "bar":
            out.append(el("bar", said("barPr", pos=o["pos"]), held("e", n.parts[0])))
        elif n.kind == "group":
            out.append(el("groupChr", said("groupChrPr", chr=o["chr"], pos=o["pos"], vertJc="bot" if o["pos"] == "top" else "top"), held("e", n.parts[0])))
        elif n.kind == "phant":
            out.append(el("phant", *([] if o.get("show") else [said("phantPr", show="0")]), held("e", n.parts[0])))
        else:
            out.append(el("borderBox" if n.kind == "border" else "box", held("e", n.parts[0])))
    return out


# --- MathML -----------------------------------------------------------------------------------------------------------

INTEGRALS = "\u222b\u222c\u222d\u222e\u222f\u2230\u2231\u2232\u2233"
LARGE = "\u220f\u2210\u2211\u22c0\u22c1\u22c2\u22c3\u2a00\u2a01\u2a02\u2a04\u2a06" + INTEGRALS
OPENING, CLOSING = "([{\u27e8\u2308\u230a\u27e6\u2016|", ")]}\u27e9\u2309\u230b\u27e7\u2016|"
ACCENTS = {"^": "\u0302", "\u02c6": "\u0302", "~": "\u0303", "\u02dc": "\u0303", "\u00af": "\u0305", "\u203e": "\u0305", "\u02d9": "\u0307", "\u00a8": "\u0308", "\u02c7": "\u030c",
           "\u2192": "\u20d7", "\u00b4": "\u0301", "`": "\u0300", "\u02d8": "\u0306", "\u20d7": "\u20d7"}
SHOWN = {"\u0302": "^", "\u0303": "~", "\u0305": "\u00af", "\u0307": "\u02d9", "\u0308": "\u00a8", "\u030c": "\u02c7", "\u20d7": "\u2192", "\u0301": "\u00b4", "\u0300": "`", "\u0306": "\u02d8"}
VARIANT = {("p", "roman"): "normal", ("b", "roman"): "bold", ("i", "roman"): "italic", ("bi", "roman"): "bold-italic", ("p", "script"): "script", ("b", "script"): "bold-script",
           ("p", "fraktur"): "fraktur", ("b", "fraktur"): "bold-fraktur", ("p", "double-struck"): "double-struck", ("p", "sans-serif"): "sans-serif", ("b", "sans-serif"): "bold-sans-serif",
           ("i", "sans-serif"): "sans-serif-italic", ("bi", "sans-serif"): "sans-serif-bold-italic", ("p", "monospace"): "monospace"}
_NAMED = {v: k for k, v in VARIANT.items()}


def read_mathml(el, depth: int = 0) -> list:
    """The row of nodes in a MathML element's children."""
    if depth > MAX_DEPTH:
        return []
    out: list = []
    kids = [c for c in el if isinstance(c.tag, str)]
    k = 0
    while k < len(kids):
        nodes, group = _mathml(kids[k], depth + 1), k + 1 < len(kids) and kids[k + 1].tag.endswith("mrow")
        if k + 2 < len(kids) and (kids[k + 1].text or "").strip() == "\u2061":  # a name applied to what follows
            nodes = [Node("func", [_gathered(nodes), _gathered(_mathml(kids[k + 2], depth + 1))])]
            k += 2
        elif group and len(nodes) == 1 and nodes[0].kind == "nary" and not nodes[0].parts[2]:
            nodes[0].parts[2] = _gathered(_mathml(kids[k + 1], depth + 1))
            k += 1
        out += nodes
        k += 1
    return _gathered(out)


def _gathered(row: list) -> list:
    """Brackets written as signs of their own become what they enclose, and a large sign takes what follows it."""
    out: list = []
    stack: list = []  # (the opening sign, the row before it, whether the sign can close too)
    for n in row:
        fence = n.opts.get("fence") if n.kind == "run" else None
        if fence == "open" or (fence == "both" and not (stack and stack[-1][0] == n.text)):
            stack.append((n.text, out, fence == "both"))
            out = []
        elif fence:
            parts, sep = [out], "|"
            while fence == "close" and len(stack) > 1 and stack[-1][2]:  # a bar between two brackets parts what is in them
                sep, before, _both = stack.pop()
                parts.insert(0, before)
            begun, before, _both = stack.pop() if stack else ("", [], False)
            before.append(Node("delim", parts, opts={"beg": begun, "end": n.text, "sep": sep}))
            out = before
        else:
            out.append(n)
    while stack:  # never closed: it still grows with what follows, but a lone bar is an ordinary sign
        begun, before, both = stack.pop()
        out = [*before, Node("run", [], begun, {}), *out] if both else [*before, Node("delim", [_gathered(out)], opts={"beg": begun, "end": "", "sep": "|"})]
    done: list = []
    for n in out:
        n.opts.pop("fence", None)
    for k, n in enumerate(out):
        if n.kind == "nary" and n.parts[2] == [] and "open" not in n.opts:
            end = next((j for j in range(k + 1, len(out)) if out[j].kind == "run" and category(out[j].text) in ("rel",)), len(out))
            n.parts[2] = _gathered(out[k + 1:end])
            return [*done, n, *_gathered(out[end:])]
        done.append(n)
    return done


def _mathml(el, depth: int) -> list:
    tag = el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""
    kids = [c for c in el if isinstance(c.tag, str)]

    def part(k: int) -> list:
        if k >= len(kids) or depth > MAX_DEPTH:
            return []
        return _gathered(_mathml(kids[k], depth + 1))

    def missing(k: int) -> bool:
        return k >= len(kids) or kids[k].tag.rsplit("}", 1)[-1] in ("none", "mprescripts") or (kids[k].tag.endswith("mrow") and not len(kids[k]))

    def large(base: list) -> str | None:
        return base[0].opts["chr"] if len(base) == 1 and base[0].kind == "nary" else None

    if tag in ("mi", "mn", "mo", "mtext", "ms"):
        text = " ".join("".join(el.itertext()).split()) if tag != "mtext" else "".join(el.itertext())
        if not text:
            return []
        if tag == "mo":
            if text in LARGE and len(text) == 1:
                return [Node("nary", [None, None, []], opts={"chr": text, "limLoc": "subSup" if text in INTEGRALS else "undOvr"})]
            form = el.get("form") or ("prefix" if text in OPENING and text not in CLOSING else "postfix" if text in CLOSING and text not in OPENING else "")
            if len(text) == 1 and text in OPENING + CLOSING and el.get("fence") != "false":
                return [Node("run", [], text, {"fence": {"prefix": "open", "postfix": "close"}.get(form, "both")})]
            return [Node("run", [], text, {})] if text not in "\u2061\u2062\u2063" else []
        look = _NAMED.get(el.get("mathvariant") or ("italic" if tag == "mi" and len(text) == 1 else "normal"), ("p", "roman"))
        opts = {k: v for k, v in zip(("sty", "scr"), look, strict=True) if (k, v) not in (("sty", "i"), ("scr", "roman"))}
        if tag == "mn" and look == ("p", "roman"):
            opts = {}  # digits are upright anyway
        return [Node("run", [], text, {"nor": True} if tag in ("mtext", "ms") else opts)]
    if tag == "mspace":
        try:
            width = float((el.get("width") or "0").removesuffix("em"))
        except ValueError:
            width = 1 / 6
        return [Node("run", [], min(SPACES, key=lambda ch: abs(SPACES[ch] - width)), {})] if width > 0.02 else []
    if tag == "mfrac":
        kind = "skw" if el.get("bevelled") == "true" else "noBar" if (el.get("linethickness") or "").rstrip("%ptemx ") in ("0", "0.0") else "bar"
        return [Node("frac", [part(0), part(1)], opts={"type": kind})]
    if tag == "msqrt":
        return [Node("rad", [None, read_mathml(el, depth)])]
    if tag == "mroot":
        return [Node("rad", [part(1) or None, part(0)])]
    if tag in ("msub", "msup", "msubsup", "munder", "mover", "munderover"):
        base = part(0)
        low = part(1) if tag not in ("msup", "mover") and not missing(1) else None
        k = 1 if tag in ("msup", "mover") else 2
        up = part(k) if tag not in ("msub", "munder") and not missing(k) else None
        if large(base):
            return [Node("nary", [low, up, []], opts={"chr": large(base), "limLoc": "subSup" if tag.startswith("ms") else "undOvr"})]
        if tag.startswith("ms"):
            return [Node("script", [base, low, up])] if low is not None or up is not None else base
        for row, pos in ((low, "low"), (up, "upp")):
            if row is None:
                continue
            sign = row[0].text if len(row) == 1 and row[0].kind == "run" else ""
            if pos == "upp" and sign in ACCENTS and (el.get("accent") == "true" or sign not in ("\u00af", "\u203e")):
                base = [Node("acc", [base], opts={"chr": ACCENTS[sign]})]
            elif sign in ("\u00af", "\u203e", "_", "\u0332"):
                base = [Node("bar", [base], opts={"pos": "top" if pos == "upp" else "bot"})]
            elif sign and sign in GROUPS:
                base = [Node("group", [base], opts={"chr": sign, "pos": "top" if pos == "upp" else "bot"})]
            else:
                base = [Node("lim", [base, row], opts={"pos": pos})]
        return base
    if tag == "mmultiscripts":
        after, before = kids[1:], []
        for k, c in enumerate(kids):
            if c.tag.endswith("mprescripts"):
                after, before = kids[1:k], kids[k + 1:]
        base = part(0)

        def pair(two: list) -> list:
            return [None if c.tag.endswith("none") else _gathered(_mathml(c, depth + 1)) for c in (*two, *[ET.Element("none")] * 2)[:2]]
        if after:
            base = [Node("script", [base, *pair(after)])]
        return [Node("pre", [base, *(p or [] for p in pair(before))])] if before else base
    if tag == "mfenced":
        return [Node("delim", [part(k) for k in range(len(kids))] or [[]], opts={"beg": el.get("open", "("), "end": el.get("close", ")"), "sep": (el.get("separators", ",") or " ").strip()[:1] or ","})]
    if tag == "mtable":
        rows = [r for r in kids if r.tag.rsplit("}", 1)[-1] in ("mtr", "mlabeledtr")]
        cells = [[read_mathml(c, depth) for c in r if isinstance(c.tag, str)] for r in rows]
        if (el.get("columnspacing") or "").startswith("0"):  # lines of equations, lined up where their columns meet
            return [Node("eqarr", [[_gathered([n for k, c in enumerate(r) for n in ([Node("run", [], "&")] if k else []) + c])] for r in cells])]
        return [Node("matrix", cells)] if any(cells) else []
    if tag == "mphantom":
        return [Node("phant", [read_mathml(el, depth)], opts={"show": ""})]
    if tag == "menclose":
        kind = el.get("notation") or "longdiv"
        inner = read_mathml(el, depth)
        return [Node("border", [inner])] if "box" in kind else [Node("rad", [None, inner])] if "radical" in kind else inner
    if tag == "semantics":
        return _mathml(kids[0], depth + 1) if kids and depth < MAX_DEPTH else []
    if tag in ("annotation", "annotation-xml", "none", "mprescripts", "maligngroup", "malignmark"):
        return []
    if depth > MAX_DEPTH:
        return []
    if tag in ("mrow", "math"):
        inner = read_mathml(el, depth)
        return inner
    return read_mathml(el, depth)


SPACES = {" ": 0.25, "\u200a": 1 / 18, "\u2009": 1 / 6, "\u205f": 2 / 9, "\u2004": 1 / 3, "\u2002": 0.5, "\u2003": 1.0}  # and their widths, in ems
GROUPS = "\u23de\u23df\u23dc\u23dd\u23b4\u23b5\u2190\u2192\u2194\u21d0\u21d2\u21d4"


def write_mathml(row: list, display: bool = False) -> ET.Element:
    """A math element with a row in it."""
    root = ET.Element(ML + "math", {"display": "block"} if display else {})
    root.append(_mrow(row))
    return root


def _mrow(row: list | None, always: bool = False) -> ET.Element:
    kids = [k for n in row or [] for k in _to_mathml(n)]
    if len(kids) == 1 and not always:
        return kids[0]
    out = ET.Element(ML + "mrow")
    out.extend(kids)
    return out


def _to_mathml(n: Node) -> list:
    def el(tag: str, *children, **attrs) -> ET.Element:
        out = ET.Element(ML + tag, attrs)
        out.extend(children)
        return out

    def sign(text: str, **attrs) -> ET.Element:
        out = el("mo", **attrs)
        out.text = text
        return out

    o = n.opts
    if n.kind == "run":
        if o.get("nor"):
            out = el("mtext")
            out.text = n.text
            return [out]
        parts = []
        look = VARIANT.get((o.get("sty", "i"), o.get("scr", "roman")), "italic")
        for kind, text in _pieces(n.text.replace("&", "")):
            if kind == "space":
                parts += [el("mspace", width=f"{SPACES.get(ch, 0.25):.3g}em") for ch in text]
                continue
            tag = {"num": "mn", "word": "mi", "sign": "mo"}[kind]
            for piece in ([text] if kind == "num" or (kind == "word" and look == "normal") else text):
                one = el(tag)
                one.text = piece
                if tag != "mo" and look != ("italic" if tag == "mi" and len(piece) == 1 else "normal") and not (tag == "mn" and look == "italic"):
                    one.set("mathvariant", look)
                if tag == "mo" and piece in OPENING + CLOSING:
                    one.set("fence", "false")
                    one.set("stretchy", "false")
                parts.append(one)
        return parts
    if n.kind == "frac":
        kind = o.get("type", "bar")
        if kind == "lin":
            return [_mrow(n.parts[0]), sign("/"), _mrow(n.parts[1])]
        return [el("mfrac", _mrow(n.parts[0]), _mrow(n.parts[1]), **({"linethickness": "0"} if kind == "noBar" else {"bevelled": "true"} if kind == "skw" else {}))]
    if n.kind == "script":
        base, sub, sup = n.parts
        tag = "msubsup" if sub is not None and sup is not None else "msub" if sub is not None else "msup"
        return [el(tag, _mrow(base), *(_mrow(p) for p in (sub, sup) if p is not None))]
    if n.kind == "pre":
        return [el("mmultiscripts", _mrow(n.parts[0]), el("mprescripts"), *(_mrow(p) if p else el("none") for p in n.parts[1:]))]
    if n.kind == "rad":
        return [el("msqrt", _mrow(n.parts[1])) if n.parts[0] is None else el("mroot", _mrow(n.parts[1]), _mrow(n.parts[0]))]
    if n.kind == "nary":
        low, up, body = n.parts
        big = sign(o["chr"], stretchy="false") if o["chr"] in INTEGRALS else sign(o["chr"])
        limits = o["limLoc"] == "undOvr"
        have = [p for p in (low, up) if p is not None]
        if have:
            tag = ("munderover" if limits else "msubsup") if len(have) == 2 else ("munder" if limits else "msub") if low is not None else ("mover" if limits else "msup")
            big = el(tag, big, *(_mrow(p) for p in have))
        return [big, _mrow(body, True)]
    if n.kind == "delim":
        inner: list = []
        for k, p in enumerate(n.parts):
            inner += [sign(o.get("sep", "|"), stretchy="true")] * bool(k) + [_mrow(p)]
        return [el("mrow", *([sign(o["beg"], fence="true", stretchy="true", form="prefix")] if o["beg"] else []), *inner,
                   *([sign(o["end"], fence="true", stretchy="true", form="postfix")] if o["end"] else []))]
    if n.kind in ("matrix", "eqarr"):
        rows = n.parts if n.kind == "matrix" else [_aligned(r[0]) for r in n.parts]
        wide = max((len(r) for r in rows), default=0)
        attrs = {} if n.kind == "matrix" else {"columnalign": " ".join("right" if k % 2 == 0 and wide > 1 else "left" for k in range(max(wide, 1))), "columnspacing": "0em"}
        return [el("mtable", *(el("mtr", *(el("mtd", _mrow(c)) for c in r)) for r in rows), **attrs)]
    if n.kind == "func":
        return [_mrow(n.parts[0]), sign("\u2061"), _mrow(n.parts[1], True)]
    if n.kind == "lim":
        return [el("munder" if o["pos"] == "low" else "mover", _mrow(n.parts[0]), _mrow(n.parts[1]))]
    if n.kind == "acc":
        return [el("mover", _mrow(n.parts[0]), sign(SHOWN.get(o["chr"], o["chr"]), stretchy="false"), accent="true")]
    if n.kind == "bar":
        return [el("mover" if o["pos"] == "top" else "munder", _mrow(n.parts[0]), sign("\u00af" if o["pos"] == "top" else "_", stretchy="true"))]
    if n.kind == "group":
        return [el("mover" if o["pos"] == "top" else "munder", _mrow(n.parts[0]), sign(o["chr"], stretchy="true"))]
    if n.kind == "border":
        return [el("menclose", _mrow(n.parts[0]), notation="box")]
    if n.kind == "phant" and not o.get("show"):
        return [el("mphantom", _mrow(n.parts[0]))]
    return [_mrow(n.parts[0])]


def _pieces(text: str) -> list:
    """Numbers, words and signs: [(num, word or sign, its text)]."""
    out: list = []
    for k, ch in enumerate(text):
        kind = "num" if ch.isdigit() or (ch in ".," and 0 < k < len(text) - 1 and text[k - 1].isdigit() and text[k + 1].isdigit()) else "word" if ch.isalpha() else "sign"
        if ch.isspace():
            kind = "space"
        if out and out[-1][0] == kind != "sign":
            out[-1][1] += ch
        else:
            out.append([kind, ch])
    return [tuple(p) for p in out]


def _aligned(row: list) -> list:
    """A row of an array of equations parted at its "&"s."""
    out: list = [[]]
    for n in row:
        if n.kind != "run" or "&" not in n.text:
            out[-1].append(n)
            continue
        for k, text in enumerate(n.text.split("&")):
            if k:
                out.append([])
            if text:
                out[-1].append(replace(n, text=text))
    return out


def omml_xml(row: list, rpr: str = "") -> str:
    """The inside of an m:oMath, `rpr` (a w:rPr) in each of its runs."""
    def said(el) -> str:
        tag = "m:" + el.tag[len(M):]
        attrs = "".join(f" m:{k[len(M):]}={quoteattr(v)}" if k.startswith(M) else f' xml:space="{v}"' for k, v in el.attrib.items())
        inner = [said(c) for c in el]
        if tag == "m:r":
            inner.insert(len(inner) - 1, rpr)
        return f"<{tag}{attrs}>{''.join(inner)}{escape(el.text or '')}</{tag}>"
    return "".join(map(said, write_omml(row)))


_SCR, _STY = ("roman", "script", "fraktur", "double-struck", "sans-serif", "monospace"), ("p", "b", "i", "bi")
# the parts of Office's maths that are groups in RTF, each as its element's name with an "m" before it
RTF_PARTS = frozenset((
    "acc", "accPr", "baseJc", "bar", "barPr", "begChr", "borderBox", "borderBoxPr", "box", "boxPr", "brk", "chr", "count", "cGp", "cGpRule", "cSp",
    "ctrlPr", "d", "dPr", "deg", "degHide", "den", "diff", "e", "endChr", "eqArr", "eqArrPr", "f", "fName", "fPr", "func", "funcPr", "groupChr",
    "groupChrPr", "grow", "hideBot", "hideLeft", "hideRight", "hideTop", "jc", "lim", "limLoc", "limLow", "limLowPr", "limUpp", "limUppPr", "m", "mPr",
    "maxDist", "mc", "mcJc", "mcPr", "mcs", "mr", "nary", "naryPr", "noBreak", "num", "oMath", "oMathPara", "oMathParaPr", "objDist", "opEmu", "phant",
    "phantPr", "plcHide", "pos", "r", "rPr", "rSp", "rSpRule", "rad", "radPr", "sPre", "sPrePr", "sSub", "sSubPr", "sSubSup", "sSubSupPr", "sSup",
    "sSupPr", "sepChr", "show", "shp", "strikeBLTR", "strikeH", "strikeTLBR", "strikeV", "sub", "subHide", "sup", "supHide", "transp", "type", "vertJc",
    "zeroAsc", "zeroDesc", "zeroWid"))


def rtf_word(el, word: str, value: int | None):
    """What an RTF word says inside an equation: the element text belongs to from here on, or None when it is no word of maths."""
    name = word[1:]
    if word in ("mscr", "msty", "mnor"):
        pr = el.find(M + "rPr")
        if pr is None:
            pr = ET.SubElement(el, M + "rPr")
        some = {"mscr": _SCR, "msty": _STY}.get(word)
        ET.SubElement(pr, M + name, {M + "val": some[value] if some and value is not None and 0 <= value < len(some) else "0" if value == 0 else "1" if not some else some[0]})
        return el
    if word[0] == "m" and name in RTF_PARTS:
        return ET.SubElement(el, M + name)
    return None


def rtf_text(el, chars: str) -> None:
    if el.tag == M + "r":
        t = el.find(M + "t")
        if t is None:
            t = ET.SubElement(el, M + "t")
        t.text = (t.text or "") + chars
    elif len(el) == 0 and el.tag not in (M + "math", M + "ctrlPr", M + "oMath", M + "oMathPara"):
        el.set(M + "val", el.get(M + "val", "") + chars)


def omml_rtf(row: list, cp: str, esc) -> str:
    """The inside of an \\moMath, `cp` (character settings) before the text of each of its runs."""
    def said(el) -> str:
        name = el.tag[len(M):]
        value = el.get(M + "val")
        if name == "r":
            pr = el.find(M + "rPr")
            looks = "\\mscr0\\msty2"
            if pr is not None:
                looks = "\\mnor" if _on(pr, "nor") else f"\\mscr{_SCR.index(_val(pr, 'scr', 'roman'))}\\msty{_STY.index(_val(pr, 'sty', 'i'))}"
            return f"{{\\mr{looks} {{\\plain{cp}{esc(el.findtext(M + 't') or '')}}}}}"
        return f"{{\\m{name} {esc(value) if value is not None else ''}{''.join(map(said, el))}}}"
    return "".join(map(said, write_omml(row)))


def mathml_xml(maths: Maths) -> str:
    """A <math> for a web page."""
    def said(el) -> str:
        tag = el.tag[len(ML):]
        attrs = "".join(f" {k}={quoteattr(v)}" for k, v in el.attrib.items())
        return f"<{tag}{attrs}>{escape(el.text or '')}{''.join(map(said, el))}</{tag}>"
    return said(write_mathml(maths.row, maths.display)).replace("<math", '<math xmlns="http://www.w3.org/1998/Math/MathML"', 1)


def formula(maths: Maths, size: float) -> tuple[bytes, bytes]:
    """The content.xml and settings.xml of an OpenDocument formula."""
    head = b'<?xml version="1.0" encoding="UTF-8"?>\n'
    settings = ('<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" '
                'xmlns:ooo="http://openoffice.org/2004/office" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:configuration-settings">'
                f'<config:config-item config:name="BaseFontHeight" config:type="short">{round(size)}</config:config-item>'
                "</config:config-item-set></office:settings></office:document-settings>")
    return head + mathml_xml(replace(maths, display=True)).encode("utf-8"), head + settings.encode("utf-8")


def svg(box: Box, color: str | None = None) -> bytes:
    """An equation as a picture: every letter an outline, so that it looks the same whatever fonts there are."""
    fonts: dict = {}
    out = []

    def path(lines: list, x: float, y: float, size: float) -> str:
        said = []
        for line in lines:
            points = [(x + px * size, y - py * size, on) for px, py, on in line]
            full = [q for a, b in zip(points, points[1:] + points[:1], strict=True)
                    for q in ((a,) if a[2] or b[2] else (a, ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2, True)))]
            first = next((k for k, q in enumerate(full) if q[2]), 0)
            full = full[first:] + full[:first + 1]
            said.append(f"M{full[0][0]:.2f} {full[0][1]:.2f}")
            k = 1
            while k < len(full):
                if full[k][2] or k + 1 == len(full):
                    said.append(f"L{full[k][0]:.2f} {full[k][1]:.2f}")
                    k += 1
                else:
                    said.append(f"Q{full[k][0]:.2f} {full[k][1]:.2f} {full[k + 1][0]:.2f} {full[k + 1][1]:.2f}")
                    k += 2
            said.append("Z")
        return "".join(said)
    for op in box.ops:
        if op[0] == "L":
            out.append(f'<path d="M{op[1]:.2f} {op[2]:.2f}L{op[3]:.2f} {op[4]:.2f}" fill="none" stroke="#{op[6] or color or "000000"}" stroke-width="{op[5]:.2f}"/>')
        else:
            font = fonts.get(id(op[3])) or fonts.setdefault(id(op[3]), MathFont(op[3]))
            shape = "".join(path(font.outline(g), op[1], op[2], op[4]) for g in op[5])
            if shape:
                out.append(f'<path d="{shape}" fill="#{op[7] or color or "000000"}"/>')
    wide, tall = max(box.width, 1.0), max(box.up + box.down, 1.0)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{wide:.2f}pt" height="{tall:.2f}pt" viewBox="0 {-box.up:.2f} {wide:.2f} {tall:.2f}">'
            + "".join(out) + "</svg>").encode("ascii")


# --- on one line ------------------------------------------------------------------------------------------------------

def linear(row: list | None) -> str:
    """An equation in plain text, as Office types it: (a+b)/2, x^2, \u221a(x)."""
    def held(inner: list | None) -> str:
        text = linear(inner)
        return text if len(text) < 2 or text.isalnum() and (text.isdigit() or len(text) == 1) else f"({text})"

    out = ""
    for n in row or []:
        o, p = n.opts, n.parts
        if n.kind == "run":
            out += plain(n.text.replace("&", ""))
        elif n.kind == "frac":
            out += f"{held(p[0])}/{held(p[1])}"
        elif n.kind in ("script", "nary", "pre"):
            low, up = (p[1], p[2]) if n.kind != "nary" else (p[0], p[1])
            said = ("" if low is None or (n.kind == "pre" and not low) else "_" + held(low)) + ("" if up is None or (n.kind == "pre" and not up) else "^" + held(up))
            if n.kind == "nary":
                out += o["chr"] + said + (" " if said else "") + linear(p[2])
            else:
                base = linear(p[0]) if len(p[0]) == 1 else held(p[0])
                out += base + said if n.kind == "script" else said + base
        elif n.kind == "rad":
            out += ("\u221a" if p[0] is None else f"({linear(p[0])})\u221a") + held(p[1])
        elif n.kind == "delim":
            bare = len(p) == 1 and len(p[0]) == 1 and p[0][0].kind == "matrix"  # its own brackets are enough
            out += o["beg"] + (linear(p[0])[1:-1] if bare else o.get("sep", "|").join(map(linear, p))) + o["end"]
        elif n.kind in ("matrix", "eqarr"):
            out += ("[" if n.kind == "matrix" else "") + "; ".join(", ".join(map(linear, r)) for r in p) + ("]" if n.kind == "matrix" else "")
        elif n.kind == "func":
            out += linear(p[0]) + " " + linear(p[1])
        elif n.kind == "lim":
            out += linear(p[0]) + ("_" if o["pos"] == "low" else "^") + held(p[1])
        elif n.kind == "acc":
            text = linear(p[0])
            out += text + o["chr"] if len(text) == 1 else f"({text}){o['chr']}"
        elif n.kind != "phant" or o.get("show"):
            out += linear(p[0])
    return out


# --- the maths font ---------------------------------------------------------------------------------------------------

_CONSTANTS = (  # the MathConstants table in order, each with a value (thousandths of the em) for a font without one
    ("ScriptPercentScaleDown", 73), ("ScriptScriptPercentScaleDown", 60), ("DelimitedSubFormulaMinHeight", 1500), ("DisplayOperatorMinHeight", 1500),
    ("MathLeading", 150), ("AxisHeight", 250), ("AccentBaseHeight", 450), ("FlattenedAccentBaseHeight", 660), ("SubscriptShiftDown", 210), ("SubscriptTopMax", 370),
    ("SubscriptBaselineDropMin", 160), ("SuperscriptShiftUp", 360), ("SuperscriptShiftUpCramped", 290), ("SuperscriptBottomMin", 120), ("SuperscriptBaselineDropMax", 230),
    ("SubSuperscriptGapMin", 160), ("SuperscriptBottomMaxWithSubscript", 370), ("SpaceAfterScript", 40), ("UpperLimitGapMin", 110), ("UpperLimitBaselineRiseMin", 110),
    ("LowerLimitGapMin", 160), ("LowerLimitBaselineDropMin", 600), ("StackTopShiftUp", 450), ("StackTopDisplayStyleShiftUp", 580), ("StackBottomShiftDown", 480),
    ("StackBottomDisplayStyleShiftDown", 690), ("StackGapMin", 200), ("StackDisplayStyleGapMin", 460), ("StretchStackTopShiftUp", 780), ("StretchStackBottomShiftDown", 550),
    ("StretchStackGapAboveMin", 110), ("StretchStackGapBelowMin", 160), ("FractionNumeratorShiftUp", 450), ("FractionNumeratorDisplayStyleShiftUp", 580),
    ("FractionDenominatorShiftDown", 480), ("FractionDenominatorDisplayStyleShiftDown", 690), ("FractionNumeratorGapMin", 65), ("FractionNumDisplayStyleGapMin", 130),
    ("FractionRuleThickness", 65), ("FractionDenominatorGapMin", 65), ("FractionDenomDisplayStyleGapMin", 130), ("SkewedFractionHorizontalGap", 440),
    ("SkewedFractionVerticalGap", 60), ("OverbarVerticalGap", 170), ("OverbarRuleThickness", 65), ("OverbarExtraAscender", 65), ("UnderbarVerticalGap", 170),
    ("UnderbarRuleThickness", 65), ("UnderbarExtraDescender", 65), ("RadicalVerticalGap", 80), ("RadicalDisplayStyleVerticalGap", 160), ("RadicalRuleThickness", 65),
    ("RadicalExtraAscender", 65), ("RadicalKernBeforeDegree", 280), ("RadicalKernAfterDegree", -560), ("RadicalDegreeBottomRaisePercent", 60))


class MathFont:
    """What a font says about setting maths, in ems: its constants, taller and wider forms of its signs, and how glyphs stand."""

    def __init__(self, face):
        self.face = face
        self.upm = face.upm
        self.c = {name: value / (1 if "Percent" in name else 1000) for name, value in _CONSTANTS}
        self.italic: dict = {}
        self.accent: dict = {}
        self.tall: dict = {}
        self.wide: dict = {}
        self.overlap = 0.0
        self.small: dict = {}  # glyph -> its forms for scripts, and for the scripts of scripts
        self.corners: dict = {}  # glyph -> how close a script may come at its (top right, top left, bottom right, bottom left)
        self._boxes: dict = {}
        self._tables: dict = {}
        try:
            self.data = Path(face.font.path).read_bytes()
            self._open(face.font.index)
            if "MATH" in self._tables:
                self._read(self._table("MATH"))
            if "GSUB" in self._tables:
                self._read_small(self._table("GSUB"))
        except (OSError, struct.error, IndexError):
            self.data = b""

    def _open(self, index: int) -> None:
        d, at = self.data, 0
        if d[:4] == b"ttcf":
            at = struct.unpack_from(">I", d, 12 + 4 * index)[0]
        for k in range(struct.unpack_from(">H", d, at + 4)[0]):
            tag, _sum, off, size = struct.unpack_from(">4sIII", d, at + 12 + 16 * k)
            self._tables[tag.decode("latin-1")] = (off, size)
        self.long = struct.unpack_from(">h", d, self._tables["head"][0] + 50)[0] if "head" in self._tables else 0

    def _table(self, tag: str) -> bytes:
        off, size = self._tables[tag]
        return self.data[off:off + size]

    def _read(self, t: bytes) -> None:
        def u16(at: int) -> int:
            return struct.unpack_from(">H", t, at)[0]

        def s16(at: int) -> int:
            return struct.unpack_from(">h", t, at)[0]

        def covered(at: int) -> list:
            if u16(at) == 1:
                return [u16(at + 4 + 2 * k) for k in range(u16(at + 2))]
            return [g for k in range(u16(at + 2)) for g in range(u16(at + 4 + 6 * k), u16(at + 6 + 6 * k) + 1)]

        constants, info, variants = (u16(at) for at in (4, 6, 8))
        at = constants
        for name, _value in _CONSTANTS:
            if "Percent" in name:
                self.c[name] = float(s16(at))
                at += 2
            elif name in ("DelimitedSubFormulaMinHeight", "DisplayOperatorMinHeight"):
                self.c[name] = u16(at) / self.upm
                at += 2
            else:
                self.c[name] = s16(at) / self.upm
                at += 4  # a value and its device table
        for k, into in ((0, self.italic), (2, self.accent)):
            if info and u16(info + k):
                sub = info + u16(info + k)
                for i, g in enumerate(covered(sub + u16(sub))):
                    into[g] = s16(sub + 4 + 4 * i) / self.upm
        if info and u16(info + 6):
            sub = info + u16(info + 6)
            for i, g in enumerate(covered(sub + u16(sub))):
                four = []
                for k in range(4):
                    off = u16(sub + 4 + 8 * i + 2 * k)
                    many = u16(sub + off) if off else 0
                    four.append(([s16(sub + off + 2 + 4 * j) / self.upm for j in range(many)],
                                 [s16(sub + off + 2 + 4 * (many + j)) / self.upm for j in range(many + 1)]) if off else ([], [0.0]))
                self.corners[g] = four
        if not variants:
            return
        self.overlap = u16(variants) / self.upm
        tall, wide, n_tall, n_wide = (u16(variants + k) for k in (2, 4, 6, 8))
        for cover, count, start, into in ((tall, n_tall, 10, self.tall), (wide, n_wide, 10 + 2 * n_tall, self.wide)):
            for i, g in enumerate(covered(variants + cover)[:count] if cover else ()):
                sub = variants + u16(variants + start + 2 * i)
                forms = [(u16(sub + 4 + 4 * k), u16(sub + 6 + 4 * k) / self.upm) for k in range(u16(sub + 2))]
                parts = []
                if u16(sub):
                    made = sub + u16(sub)
                    for k in range(u16(made + 4)):
                        gid, first, last, full, flags = (u16(made + 6 + 10 * k + 2 * j) for j in range(5))
                        parts.append((gid, first / self.upm, last / self.upm, full / self.upm, bool(flags & 1)))
                into[g] = (forms, parts)

    def _read_small(self, t: bytes) -> None:
        """The forms of letters drawn for scripts (the feature 'ssty': single and alternate substitutions)."""
        def u16(at: int) -> int:
            return struct.unpack_from(">H", t, at)[0]

        def covered(at: int) -> list:
            if u16(at) == 1:
                return [u16(at + 4 + 2 * k) for k in range(u16(at + 2))]
            return [g for k in range(u16(at + 2)) for g in range(u16(at + 4 + 6 * k), u16(at + 6 + 6 * k) + 1)]

        features, lookups = u16(6), u16(8)
        wanted: list = []
        for k in range(u16(features)):
            if t[features + 2 + 6 * k:features + 6 + 6 * k] == b"ssty":
                at = features + u16(features + 6 + 6 * k)
                wanted += [n for n in (u16(at + 4 + 2 * j) for j in range(u16(at + 2))) if n not in wanted]
        for n in wanted:
            at = lookups + u16(lookups + 2 + 2 * n)
            for j in range(u16(at + 4)):
                sub, kind = at + u16(at + 6 + 2 * j), u16(at)
                if kind == 7:
                    kind, sub = u16(sub + 2), sub + struct.unpack_from(">I", t, sub + 4)[0]
                for i, g in enumerate(covered(sub + u16(sub + 2)) if kind in (1, 3) else ()):
                    if kind == 1:
                        forms = [(g + u16(sub + 4)) % 65536 if u16(sub) == 1 else u16(sub + 6 + 2 * i)]
                    else:
                        some = sub + u16(sub + 6 + 2 * i)
                        forms = [u16(some + 2 + 2 * m) for m in range(u16(some))]
                    if forms:
                        self.small.setdefault(g, forms)

    def box(self, gid: int) -> tuple:
        """(left, bottom, right, top) of a glyph, in ems."""
        found = self._boxes.get(gid)
        if found is None:
            found = (0.0, -0.2, self.advance(gid), 0.7)
            try:
                loca, glyf = self._tables["loca"][0], self._tables["glyf"][0]
                a, b = struct.unpack_from(">II", self.data, loca + 4 * gid) if self.long else (2 * v for v in struct.unpack_from(">HH", self.data, loca + 2 * gid))
                found = tuple(v / self.upm for v in struct.unpack_from(">4h", self.data, glyf + a + 2)) if b > a else (0.0, 0.0, 0.0, 0.0)
            except (KeyError, struct.error):
                pass
            self._boxes[gid] = found
        return found

    def outline(self, gid: int, depth: int = 0) -> list:
        """The closed lines of a glyph (the glyf table), each a list of (x, y, whether the point is on the line), in ems."""
        try:
            loca, glyf = self._tables["loca"][0], self._tables["glyf"][0]
            d = self.data
            a, b = struct.unpack_from(">II", d, loca + 4 * gid) if self.long else (2 * v for v in struct.unpack_from(">HH", d, loca + 2 * gid))
            if b <= a or depth > 5:
                return []
            at = glyf + a
            many = struct.unpack_from(">h", d, at)[0]
            at += 10
            if many < 0:
                return self._composite(at, depth)
            ends = struct.unpack_from(f">{many}H", d, at)
            at += 2 * many
            at += 2 + struct.unpack_from(">H", d, at)[0]  # past the hinting
            flags: list = []
            while len(flags) <= ends[-1]:
                flags.append(d[at])
                at += 1
                if flags[-1] & 8:
                    flags += [flags[-1]] * d[at]
                    at += 1
            axes = []
            for short, same in ((2, 16), (4, 32)):
                v, some = 0, []
                for f in flags[:ends[-1] + 1]:
                    if f & short:
                        v += d[at] if f & same else -d[at]
                        at += 1
                    elif not f & same:
                        v += struct.unpack_from(">h", d, at)[0]
                        at += 2
                    some.append(v / self.upm)
                axes.append(some)
            points = [(x, y, bool(f & 1)) for x, y, f in zip(*axes, flags, strict=False)]
            return [points[s:e + 1] for s, e in zip((0, *(e + 1 for e in ends)), ends, strict=False)]
        except (KeyError, struct.error, IndexError):
            return []

    def _composite(self, at: int, depth: int) -> list:
        d, out, flags = self.data, [], 32
        while flags & 32:
            flags, gid = struct.unpack_from(">HH", d, at)
            dx, dy = struct.unpack_from(">hh" if flags & 1 else ">bb", d, at + 4)
            at += 8 if flags & 1 else 6
            m = [1.0, 0.0, 0.0, 1.0]
            count = 1 if flags & 8 else 2 if flags & 64 else 4 if flags & 128 else 0
            v = [n / 16384 for n in struct.unpack_from(f">{count}h", d, at)]
            at += 2 * count
            m = [v[0], 0.0, 0.0, v[0]] if count == 1 else [v[0], 0.0, 0.0, v[1]] if count == 2 else v if count == 4 else m
            if not flags & 2:  # placed by matching points: rare, left where it is
                dx = dy = 0
            out += [[(x * m[0] + y * m[2] + dx / self.upm, x * m[1] + y * m[3] + dy / self.upm, on) for x, y, on in line] for line in self.outline(gid, depth + 1)]
        return out

    def corner(self, gid: int, which: int, height: float) -> float:
        """How much closer something may stand at a corner of a glyph (0 top right, 1 top left, 2 bottom right, 3 bottom left), at a
        height above its baseline."""
        heights, kerns = self.corners.get(gid, ([([], [0.0])] * 4))[which]
        return kerns[sum(h <= height for h in heights)]

    def advance(self, gid: int) -> float:
        try:
            many = struct.unpack_from(">H", self.data, self._tables["hhea"][0] + 34)[0]
            return struct.unpack_from(">H", self.data, self._tables["hmtx"][0] + 4 * min(gid, many - 1))[0] / self.upm
        except (KeyError, struct.error):
            return 0.5


# --- setting an equation ----------------------------------------------------------------------------------------------

FONTS = (FONT, "STIX Two Math", "Latin Modern Math", "XITS Math", "Asana Math", "DejaVu Math TeX Gyre")


def setter(fonts) -> Setter:
    """What sets equations with the maths font this computer has."""
    face = next((f for f in (fonts._open(name, False, False) for name in FONTS) if f is not None), None) or fonts.face(FONT, False, False)
    out = Setter(face, lambda ch: fonts.fallback(ch, False, False))
    out.words = fonts._open("Cambria", False, False) or fonts.face("Times New Roman", False, False)
    return out


@dataclass(slots=True)
class Box:
    """Something set: drawing operations from its left end on the baseline (down is more), its width, how far it reaches above and
    below, how far a slanted letter leans out at its end, and its class among its neighbours."""

    ops: list
    width: float = 0.0
    up: float = 0.0
    down: float = 0.0
    lean: float = 0.0
    sort: str = "ord"
    glyph: tuple | None = None  # (glyph, size) of a single letter

    def first(self) -> tuple | None:
        """The (glyph, size) it begins with."""
        op = self.ops[0] if self.ops else None
        return (op[5][0], op[4]) if op is not None and op[0] == "T" and op[1] == 0 and op[2] == 0 else None

    def at(self, x: float, y: float = 0.0) -> list:
        return [_shifted(op, x, y) for op in self.ops]


def _shifted(op: tuple, x: float, y: float) -> tuple:
    if op[0] == "L":
        return ("L", op[1] + x, op[2] + y, op[3] + x, op[4] + y, *op[5:])
    return (op[0], op[1] + x, op[2] + y, *op[3:])


_RELATIONS = set("=<>:\u2190\u2192\u2194\u21d0\u21d2\u21d4\u21a6\u2208\u2209\u220b\u221d\u2223\u2225\u223c\u2243\u2245\u2248\u2250\u2254\u2260\u2261\u2264\u2265\u226a\u226b\u227a\u227b"
                 "\u2282\u2283\u2286\u2287\u22a2\u22a5\u22a8\u27f6\u2272\u2273\u2262\u21cc\u22ef"[:-1])
_BINARY = set("+-\u2212\u00b1\u2213\u00d7\u00f7\u2217\u2218\u2219\u22c5\u2227\u2228\u2229\u222a\u2295\u2296\u2297\u2299\u2216\u22c6*\u2210")
_SPACES = {("ord", "op"): 3, ("ord", "bin"): 4, ("ord", "rel"): 5, ("ord", "inner"): 3, ("op", "ord"): 3, ("op", "op"): 3, ("op", "rel"): 5, ("op", "inner"): 3,
           ("bin", "ord"): 4, ("bin", "op"): 4, ("bin", "open"): 4, ("bin", "inner"): 4, ("rel", "ord"): 5, ("rel", "op"): 5, ("rel", "open"): 5, ("rel", "inner"): 5,
           ("close", "op"): 3, ("close", "bin"): 4, ("close", "rel"): 5, ("close", "inner"): 3, ("inner", "ord"): 3, ("inner", "op"): 3, ("inner", "bin"): 4, ("inner", "rel"): 5,
           ("inner", "open"): 3, ("inner", "punct"): 3, ("inner", "inner"): 3, **{("punct", b): 3 for b in ("ord", "op", "rel", "open", "close", "punct", "inner")}}
_ALWAYS = {("ord", "op"), ("op", "ord"), ("op", "op"), ("close", "op"), ("inner", "op")}  # also in what is set small


def category(ch: str) -> str:
    """What a sign is among its neighbours, which decides the space between them."""
    return ("rel" if ch in _RELATIONS else "bin" if ch in _BINARY else "punct" if ch in ",;" else "op" if ch in LARGE else
            "open" if ch in "([{\u27e8\u2308\u230a" else "close" if ch in ")]}\u27e9\u2309\u230b!" else "ord") if ch else "ord"


class Setter:
    """Sets equations with one maths font."""

    def __init__(self, face, other=None):
        self.f = MathFont(face)
        self.face = face
        self.other = other  # (letter) -> a face that has it, for what the maths font lacks
        self.words = face  # the face whose lines an equation's are at least as high as
        self.color = None

    def set(self, maths: Maths, size: float, color: str | None = None) -> Box:
        self.color = color
        return self.row(maths.row, size, 0 if maths.display else 1)

    def pieces(self, maths: Maths, size: float, color: str | None = None) -> list:
        """The boxes of an equation, parted where a line may end: before its relations and the signs between its terms."""
        self.color = color
        return self.boxes(maths.row, size, 0 if maths.display else 1, False, True)

    # styles: 0 on a line of its own, 1 in a line of text, 2 a script, 3 a script's script
    def scale(self, size: float, level: int, to: int) -> float:
        share = {0: 1.0, 1: 1.0, 2: self.f.c["ScriptPercentScaleDown"] / 100, 3: self.f.c["ScriptScriptPercentScaleDown"] / 100}
        return size / share[level] * share[to]

    def rule(self, x: float, y: float, width: float, thick: float) -> tuple:
        """A level bar whose middle stands `y` below the baseline."""
        return ("L", x, y, x + width, y, thick, self.color)

    def sign(self, gid: int, ch: str, size: float, sort: str = "ord") -> Box:
        _x0, y0, _x1, y1 = self.f.box(gid)
        width = self.f.advance(gid)
        return Box([("T", 0.0, 0.0, self.face, size, [gid], [ch], self.color, 0.0, 1.0)], width * size, max(y1, 0.0) * size, max(-y0, 0.0) * size,
                   self.f.italic.get(gid, 0.0) * size, sort, (gid, size))

    def letters(self, text: str, size: float, upright: bool = False) -> Box:
        """Ordinary words, or a letter the maths font lacks, in the font that has them."""
        ops, x, up, down = [], 0.0, 0.0, 0.0
        for ch in text:
            face = self.face if self.face.has(ch) else (self.other(ch) if self.other else None) or self.face
            gid, wide = face.char(ch)
            ops.append(("T", x, 0.0, face, size, [gid], [ch], self.color, 0.0, 1.0))
            box = self.f.box(gid) if face is self.face else (0, -face.descent * 0.9, 0, face.ascent * 0.75)
            x, up, down = x + wide / face.upm * size, max(up, box[3] * size), max(down, -box[1] * size)
        return Box(ops, x, up, down)

    def beside(self, boxes: list, size: float, level: int) -> Box:
        """Boxes on one line, with the room their classes ask for."""
        out = Box([])
        x = 0.0
        before = None
        for b, gap in zip(boxes, self.gaps(boxes, size, level), strict=True):
            if before is not None and before.lean and (b.sort != "ord" or b.glyph is None):
                x += before.lean
            x += gap
            out.ops += b.at(x)
            x += b.width
            out.up, out.down = max(out.up, b.up), max(out.down, b.down)
            before = b
        out.width = x
        out.lean = boxes[-1].lean if boxes else 0.0
        if len(boxes) == 1:
            out.sort, out.glyph = boxes[0].sort, boxes[0].glyph
        return out

    def gaps(self, boxes: list, size: float, level: int) -> list:
        """The room before each box."""
        sorts = [b.sort for b in boxes]
        for k, s in enumerate(sorts):  # a minus after nothing, or after another sign, belongs to what follows
            if s == "bin" and (k == 0 or sorts[k - 1] in ("bin", "op", "rel", "open", "punct") or k == len(sorts) - 1 or sorts[k + 1] in ("rel", "close", "punct")):
                sorts[k] = "ord"
        out = []
        for k, s in enumerate(sorts):
            pair = (sorts[k - 1], s) if k else None
            out.append(_SPACES.get(pair, 0) / 18 * size if pair and (level < 2 or pair in _ALWAYS) else 0.0)
        return out

    def row(self, row: list | None, size: float, level: int, cramped: bool = False) -> Box:
        return self.beside(self.boxes(row, size, level, cramped), size, level)

    def boxes(self, row: list | None, size: float, level: int, cramped: bool, parted: bool = False) -> list:
        out: list = []
        for n in row or []:
            if n.kind == "run":
                out += self.run(n, size, level)
            else:
                out.append(getattr(self, "set_" + n.kind)(n, size, level, cramped))
        if not parted:
            return out
        gaps = self.gaps(out, size, level)
        groups: list = [[]]
        for k, b in enumerate(out):
            if k and b.sort in ("rel", "bin") and gaps[k] > 0:
                groups.append([])
            groups[-1].append((b, gaps[k]))
        done = []
        for group in groups:
            whole, x, lean = Box([]), 0.0, 0.0
            for b, gap in group:
                x += gap + (lean if b.sort != "ord" or b.glyph is None else 0.0)
                whole.ops += b.at(x)
                x, lean = x + b.width, b.lean
                whole.up, whole.down = max(whole.up, b.up), max(whole.down, b.down)
            whole.width = x
            done.append(whole)
        return done

    def run(self, n: Node, size: float, level: int = 1) -> list:
        o = n.opts
        if o.get("nor"):
            return [self.letters(n.text, size)]
        out = []
        for ch in n.text:
            if ch in "&\u2061\u2062\u2063\u200b":
                continue
            if ch.isspace():
                wide = SPACES.get(ch, 0.25)
                out.append(Box([("T", 0.0, 0.0, self.face, size, [self.face.char(" ")[0]], [" "], self.color, 0.0, 1.0)], wide * size, sort="space"))
                continue
            shown = letter({"-": "\u2212", "'": "\u2032"}.get(ch, ch), o.get("sty", "i"), o.get("scr", "roman"))
            gid = self.face.char(shown)[0]
            if not gid:
                shown, gid = ch, self.face.char(ch)[0]
            if gid:
                forms = self.f.small.get(gid) if level > 1 else None
                out.append(self.sign(forms[min(level - 2, len(forms) - 1)] if forms else gid, shown, size, category(shown)))
            else:
                out.append(self.letters(ch, size))
        return out

    # --- signs that grow

    def grown(self, ch: str, size: float, wanted: float, across: bool = False) -> Box:
        """A sign at least `wanted` high (or wide): one of the font's larger forms, or one built of its pieces. It stands as
        the font has it; `box` tells how far up and down it goes."""
        gid = self.face.char(ch)[0] if ch else 0
        if not gid:
            return self.letters(ch, size)
        forms, parts = (self.f.wide if across else self.f.tall).get(gid, ([], []))
        for form, long in forms:
            if long * size >= wanted - 0.01:
                return self.sign(form, ch, size)
        if not parts:
            return self.sign(forms[-1][0] if forms else gid, ch, size)
        fixed = [p for p in parts if not p[4]]
        spare = [p for p in parts if p[4]]
        least = self.f.overlap
        times = 0

        def built(times: int) -> list:
            return [p for p in parts for _ in range(times if p[4] else 1)]

        def length(some: list, extra: float = 0.0) -> float:
            return sum(p[3] for p in some) - sum(max(least, min(a[2], b[1]) - extra) for a, b in itertools.pairwise(some))
        while spare and times < 400 and length(built(times), 9.0) * size < wanted:  # with the pieces as far apart as they go
            times += 1
        some = built(max(times, 0)) or fixed
        tight = [max(least, min(a[2], b[1])) for a, b in itertools.pairwise(some)]
        total = sum(p[3] for p in some)
        need = total - wanted / size
        full = sum(tight) or 1.0
        loose = least * len(tight)
        share = min(max((need - loose) / (full - loose), 0.0), 1.0) if full > loose else 0.0
        laps = [least + (t - least) * share for t in tight]
        out, at, up, down, wide = [], 0.0, 0.0, 0.0, 0.0
        for k, (g, _first, _last, long, _more) in enumerate(some):
            _x0, y0, _x1, y1 = self.f.box(g)
            said = ch if k == 0 else ""
            if across:
                out.append(("T", at * size, 0.0, self.face, size, [g], [said], self.color, 0.0, 1.0))
                up, down = max(up, y1), max(down, -y0)
            else:  # from the bottom up
                out.append(("T", 0.0, -(at - y0) * size, self.face, size, [g], [said], self.color, 0.0, 1.0))
                wide = max(wide, self.f.advance(g))
            at += long - (laps[k] if k < len(laps) else 0.0)
        return Box(out, at * size, up * size, down * size) if across else Box(out, wide * size, at * size, 0.0)

    def centred(self, box: Box, size: float) -> Box:
        """A sign with its middle on the axis, where fraction bars lie."""
        by = -(self.f.c["AxisHeight"] * size) + (box.up - box.down) / 2
        return Box(box.at(0.0, by), box.width, box.up - by, box.down + by, box.lean, box.sort)

    # --- each kind

    def set_frac(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        c, kind = self.f.c, n.opts.get("type", "bar")
        if kind == "lin":
            return replace(self.beside([self.row(n.parts[0], size, level), self.sign(self.face.char("/")[0], "/", size), self.row(n.parts[1], size, level)], size, 2), sort="inner")
        inner = max(level + 1, 1) if level < 3 else 3
        small = self.scale(size, level, inner)
        top, foot = self.row(n.parts[0], small, inner), self.row(n.parts[1], small, inner, True)
        if kind == "skw":
            slash = self.centred(self.grown("\u2044" if self.face.has("\u2044") else "/", size, 0.9 * (top.up + top.down + foot.up + foot.down)), size)
            raised, lowered = c["AxisHeight"] * size + top.down * 0.5, foot.up * 0.5 - c["AxisHeight"] * size * 0.2
            x = top.width
            ops = top.at(0, -raised) + slash.at(x) + foot.at(x + slash.width, lowered)
            return Box(ops, x + slash.width + foot.width, max(top.up + raised, slash.up), max(foot.down + lowered, slash.down), sort="inner")
        big = level == 0
        axis = c["AxisHeight"] * size
        if kind == "noBar":
            rise = c["StackTopDisplayStyleShiftUp" if big else "StackTopShiftUp"] * size
            drop = c["StackBottomDisplayStyleShiftDown" if big else "StackBottomShiftDown"] * size
            short = c["StackDisplayStyleGapMin" if big else "StackGapMin"] * size - (rise - top.down + drop - foot.up)
            rise, drop, thick = rise + max(short, 0) / 2, drop + max(short, 0) / 2, 0.0
        else:
            thick = c["FractionRuleThickness"] * size
            rise = c["FractionNumeratorDisplayStyleShiftUp" if big else "FractionNumeratorShiftUp"] * size
            drop = c["FractionDenominatorDisplayStyleShiftDown" if big else "FractionDenominatorShiftDown"] * size
            rise = max(rise, axis + thick / 2 + c["FractionNumDisplayStyleGapMin" if big else "FractionNumeratorGapMin"] * size + top.down)
            drop = max(drop, foot.up + c["FractionDenomDisplayStyleGapMin" if big else "FractionDenominatorGapMin"] * size + thick / 2 - axis)
        side = size / 18  # beside the bar
        wide = max(top.width, foot.width)
        ops = top.at(side + (wide - top.width) / 2, -rise) + foot.at(side + (wide - foot.width) / 2, drop)
        if thick:
            ops.append(self.rule(side, -axis, wide, thick))
        return Box(ops, wide + 2 * side, rise + top.up, drop + foot.down, sort="ord")

    def scripts(self, base: Box, sub: Box | None, sup: Box | None, size: float, cramped: bool, single: bool) -> tuple:
        """How far below and above the baseline a base's scripts stand."""
        c = self.f.c
        drop = rise = 0.0
        if sub is not None:
            drop = max(c["SubscriptShiftDown"] * size, sub.up - c["SubscriptTopMax"] * size, 0 if single else base.down + c["SubscriptBaselineDropMin"] * size)
        if sup is not None:
            rise = max(c["SuperscriptShiftUpCramped" if cramped else "SuperscriptShiftUp"] * size, sup.down + c["SuperscriptBottomMin"] * size,
                       0 if single else base.up - c["SuperscriptBaselineDropMax"] * size)
        if sub is not None and sup is not None:
            short = c["SubSuperscriptGapMin"] * size - (rise - sup.down + drop - sub.up)
            if short > 0:
                lift = min(max(c["SuperscriptBottomMaxWithSubscript"] * size - (rise - sup.down), 0.0), short)
                rise, drop = rise + lift, drop + short - lift
        return drop, rise

    def small(self, rows: tuple, size: float, level: int, cramped: bool) -> list:
        to = 2 if level < 2 else 3
        return [None if r is None else self.row(r, self.scale(size, level, to), to, cramped or k == 0) for k, r in enumerate(rows)]

    def set_script(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base = self.row(n.parts[0], size, level, cramped)
        sub, sup = self.small((n.parts[1], n.parts[2]), size, level, cramped)
        return self.scripted(base, sub, sup, size, cramped, base.glyph is not None)

    def scripted(self, base: Box, sub: Box | None, sup: Box | None, size: float, cramped: bool, single: bool) -> Box:
        drop, rise = self.scripts(base, sub, sup, size, cramped, single)
        ops, wide, up, down = list(base.ops), base.width, base.up, base.down

        def closer(script: Box, y: float, corners: tuple) -> float:
            """What the two letters' corners allow, at the script's near edge and at the base's own."""
            first = script.first()
            if base.glyph is None or first is None:
                return 0.0
            a, b = corners
            edge = y + (script.up if a == 2 else -script.down)
            own = -base.down if a == 2 else base.up
            return max(self.f.corner(base.glyph[0], a, h / size) * size + self.f.corner(first[0], b, (h - y) / first[1]) * first[1] for h in (edge, own))
        if sub is not None:
            x = base.width + closer(sub, -drop, (2, 1))
            ops += sub.at(x, drop)
            wide, up, down = max(wide, x + sub.width), max(up, sub.up - drop), max(down, sub.down + drop)
        if sup is not None:
            x = base.width + base.lean + closer(sup, rise, (0, 3))
            ops += sup.at(x, -rise)
            wide, up, down = max(wide, x + sup.width), max(up, sup.up + rise), max(down, sup.down - rise)
        return Box(ops, wide + self.f.c["SpaceAfterScript"] * size, up, down, sort=base.sort if base.sort in ("op", "rel", "bin") else "ord")

    def set_pre(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base = self.row(n.parts[0], size, level, cramped)
        sub, sup = self.small((n.parts[1] or None, n.parts[2] or None), size, level, cramped)
        drop, rise = self.scripts(base, sub, sup, size, cramped, base.glyph is not None)
        wide = max((b.width for b in (sub, sup) if b is not None), default=0.0)
        out = Box(base.at(wide), wide + base.width, base.up, base.down, base.lean)
        for b, y in ((sub, drop), (sup, -rise)):
            if b is not None:
                out.ops += b.at(wide - b.width, y)
                out.up, out.down = max(out.up, b.up - y), max(out.down, b.down + y)
        return out

    def set_rad(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        c = self.f.c
        body = self.row(n.parts[1], size, level, True)
        thick = c["RadicalRuleThickness"] * size
        gap = c["RadicalDisplayStyleVerticalGap" if level == 0 else "RadicalVerticalGap"] * size
        sign = self.grown("\u221a", size, body.up + body.down + gap + thick)
        high = sign.up + sign.down
        gap = max(gap, (gap + high - thick - body.up - body.down) / 2)
        top = body.up + gap + thick  # where the bar's upper edge lies
        x, ops, up = 0.0, [], top + c["RadicalExtraAscender"] * size
        if n.parts[0] is not None:
            degree = self.row(n.parts[0], self.scale(size, level, 3), 3, True)
            raised = c["RadicalDegreeBottomRaisePercent"] / 100 * high - (high - top)
            x = max(c["RadicalKernBeforeDegree"] * size, 0.0)
            ops += degree.at(x, -raised - degree.down)
            up = max(up, raised + degree.down + degree.up)
            x = max(x + degree.width + c["RadicalKernAfterDegree"] * size, 0.0)
        ops += sign.at(x, sign.up - top)
        x += sign.width
        ops += [self.rule(x, -top + thick / 2, body.width, thick), *body.at(x)]
        return Box(ops, x + body.width, up, max(body.down, high - top))

    def set_nary(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        c, ch = self.f.c, n.opts["chr"]
        sign = self.grown(ch, size, c["DisplayOperatorMinHeight"] * size if level == 0 else 0.0)
        sign = self.centred(sign, size)
        low, up = self.small((n.parts[0], n.parts[1]), size, level, cramped)
        if n.opts.get("limLoc") == "undOvr":
            box = self.limits(sign, low, up, size)
        else:
            drop, rise = self.scripts(sign, low, up, size, cramped, False)
            box = Box(list(sign.ops), sign.width, sign.up, sign.down)
            for b, x, y in ((low, sign.width - sign.lean, drop), (up, sign.width, -rise)):
                if b is not None:
                    box.ops += b.at(x, y)
                    box.width, box.up, box.down = max(box.width, x + b.width), max(box.up, b.up - y), max(box.down, b.down + y)
        box.sort = "op"
        body = self.row(n.parts[2], size, level, cramped)
        return replace(self.beside([box, replace(body, sort="ord")], size, level), sort="op")

    def limits(self, base: Box, low: Box | None, up: Box | None, size: float) -> Box:
        """What stands below and above a sign or a word."""
        c = self.f.c
        wide = max(b.width for b in (base, low, up) if b is not None)
        out = Box(base.at((wide - base.width) / 2), wide, base.up, base.down)
        if low is not None:
            y = base.down + max(c["LowerLimitGapMin"] * size + low.up, c["LowerLimitBaselineDropMin"] * size)
            out.ops += low.at((wide - low.width) / 2 - base.lean / 2, y)
            out.down = y + low.down
        if up is not None:
            y = base.up + max(c["UpperLimitGapMin"] * size + up.down, c["UpperLimitBaselineRiseMin"] * size)
            out.ops += up.at((wide - up.width) / 2 + base.lean / 2, -y)
            out.up = y + up.up
        return out

    def set_lim(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base = self.row(n.parts[0], size, level, cramped)
        (one,) = self.small((n.parts[1],), size, level, cramped)
        low = n.opts["pos"] == "low"
        return replace(self.limits(replace(base, lean=0.0), one if low else None, None if low else one, size), sort="op" if base.sort in ("ord", "op") else base.sort)

    def set_func(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        name = replace(self.row(n.parts[0], size, level, cramped), sort="op")
        body = self.boxes(n.parts[1], size, level, cramped)
        return replace(self.beside([name, *body], size, level), sort="op")

    def set_delim(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        axis = self.f.c["AxisHeight"] * size
        inner = [self.row(p, size, level, cramped) for p in n.parts]
        reach = 2 * max([max(b.up - axis, b.down + axis) for b in inner] or [0.0])
        wanted = max(reach * 0.901, reach - 0.5 * size)

        def side(ch: str, sort: str) -> list:
            if not ch:
                return []
            own = self.sign(self.face.char(ch)[0], ch, size) if self.face.has(ch) else self.letters(ch, size)
            if wanted > own.up + own.down:  # an ordinary one stands as in text
                own = self.centred(self.grown(ch, size, wanted), size)
            return [replace(own, sort=sort)]
        out = side(n.opts["beg"], "open")
        for k, b in enumerate(inner):
            out += (side(n.opts.get("sep", "|"), "ord") if k else []) + [replace(b, sort="ord")]
        out += side(n.opts["end"], "close")
        return replace(self.beside(out, size, level), sort="ord", lean=0.0)

    def table(self, rows: list, size: float, sides: str | None, gap: float) -> Box:
        """Rows of boxes in columns, with their middle on the axis; `sides`: how the columns stand, r and l in turns."""
        many = max((len(r) for r in rows), default=0)
        widths = [max((r[k].width for r in rows if k < len(r)), default=0.0) for k in range(many)]
        places, y, first = [], 0.0, 0.0  # each row's baseline below the first one's, and how far it reaches below that
        for k, r in enumerate(rows):
            up, down = max([b.up for b in r] + [0.7 * size]), max([b.down for b in r] + [0.25 * size])
            if k:
                y += max(places[-1][1] + up + 0.25 * size, 1.2 * size)
            places.append((y, down))
            first = up if not k else first
        total = first + places[-1][0] + places[-1][1] if places else 0.0
        shift = (total / 2 - self.f.c["AxisHeight"] * size) if places else 0.0  # the last line's foot below the baseline
        base = shift - (places[-1][0] + places[-1][1]) if places else 0.0
        ops = []
        for r, (y, _down) in zip(rows, places, strict=True):
            x = 0.0
            for k, b in enumerate(r):
                room = widths[k] - b.width
                ops += b.at(x + (room / 2 if sides is None else room if sides[k % len(sides)] == "r" else 0.0), base + y)
                x += widths[k] + gap
        return Box(ops, sum(widths) + gap * max(many - 1, 0), total - shift, shift)

    def set_matrix(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        to = max(level, 1)
        return self.table([[self.row(c, size, to, cramped) for c in r] for r in n.parts], size, None, size)

    def set_eqarr(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        rows = [_aligned(r[0]) for r in n.parts]
        several = max((len(r) for r in rows), default=1) > 1
        return self.table([[self.row(c, size, level, cramped) for c in r] for r in rows], size, "rl" if several else "l", 5 / 18 * size if several else 0.0)

    def set_acc(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base = self.row(n.parts[0], size, level, True)
        gid = self.face.char(n.opts["chr"])[0] if n.opts["chr"] else 0
        if not gid:
            return base
        mark = gid
        for form, long in self.f.wide.get(gid, ([], []))[0]:
            if long * size <= base.width + 0.01:
                mark = form
        x0, _y0, x1, y1 = self.f.box(mark)
        own = self.f.accent.get(mark, (x0 + x1) / 2) * size
        middle = self.f.accent.get(base.glyph[0], (base.width / size + base.lean / size) / 2) * size if base.glyph else base.width / 2
        lift = max(base.up - self.f.c["AccentBaseHeight"] * size, 0.0)
        ops = [*base.ops, ("T", middle - own, -lift, self.face, size, [mark], [n.opts["chr"]], self.color, 0.0, 1.0)]
        return Box(ops, base.width, max(base.up, lift + y1 * size), base.down, base.lean, base.sort)

    def set_bar(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base, c = self.row(n.parts[0], size, level, True), self.f.c
        if n.opts["pos"] == "top":
            thick = c["OverbarRuleThickness"] * size
            y = base.up + c["OverbarVerticalGap"] * size
            return Box([*base.ops, self.rule(0, -y - thick / 2, base.width, thick)], base.width, y + thick + c["OverbarExtraAscender"] * size, base.down)
        thick = c["UnderbarRuleThickness"] * size
        y = base.down + c["UnderbarVerticalGap"] * size
        return Box([*base.ops, self.rule(0, y + thick / 2, base.width, thick)], base.width, base.up, y + thick + c["UnderbarExtraDescender"] * size)

    def set_group(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base, c = self.row(n.parts[0], size, level, cramped), self.f.c
        sign = self.grown(n.opts["chr"], size, base.width, across=True)
        wide = max(base.width, sign.width)
        _x0, y0, _x1, y1 = self.f.box(sign.ops[0][5][0]) if sign.ops else (0, 0, 0, 0)
        ops = base.at((wide - base.width) / 2)
        if n.opts["pos"] == "top":
            by = base.up + c["StretchStackGapBelowMin"] * size * 0.5 + y0 * size  # its foot that far above the base
            return Box(ops + sign.at((wide - sign.width) / 2, -by + 2 * y0 * size if y0 < 0 else -(by - 2 * y0 * size)), wide, base.up + c["StretchStackGapBelowMin"] * size * 0.5 + (y1 - y0) * size, base.down)
        by = base.down + c["StretchStackGapAboveMin"] * size + y1 * size  # its head that far below it
        return Box(ops + sign.at((wide - sign.width) / 2, by), wide, base.up, by - y0 * size)

    def set_border(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base = self.row(n.parts[0], size, level, cramped)
        pad, thick = 0.2 * size, self.f.c["FractionRuleThickness"] * size
        wide, up, down = base.width + 2 * pad, base.up + pad, base.down + pad
        frame = [("L", 0, -up, wide, -up), ("L", 0, down, wide, down), ("L", 0, -up, 0, down), ("L", wide, -up, wide, down)]
        return Box(base.at(pad) + [(*f, thick, self.color) for f in frame], wide, up, down)

    def set_box(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        return self.row(n.parts[0], size, level, cramped)

    def set_phant(self, n: Node, size: float, level: int, cramped: bool) -> Box:
        base = self.row(n.parts[0], size, level, cramped)
        return base if n.opts.get("show") else replace(base, ops=[])
