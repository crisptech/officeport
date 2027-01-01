"""Equations: read from Office's maths, MathML and RTF, set with the maths font's own measures, and kept when written."""

from __future__ import annotations

import zipfile
from xml.etree import ElementTree as ET

import pytest

import officeport
from officeport import maths
from officeport.fonts import FontBook
from officeport.maths import Maths, Node

M_NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
FONTS = FontBook()
CAMBRIA = FONTS._open(maths.FONT, False, False) is not None
needs_cambria = pytest.mark.skipif(not CAMBRIA, reason="Cambria Math is not installed: the places are measured with it")


def r(text: str, **looks) -> str:
    pr = "".join(f'<m:{k} m:val="{v}"/>' for k, v in looks.items())
    return f"<m:r>{f'<m:rPr>{pr}</m:rPr>' if pr else ''}<m:t xml:space=\"preserve\">{text}</m:t></m:r>"


def el(tag: str, *parts: str, **props) -> str:
    """An element with its properties; each part is (or stands in) an element of its own."""
    pr = "".join(f'<m:{k} m:val="{v}"/>' for k, v in props.items())
    return f"<m:{tag}>{f'<m:{tag}Pr>{pr}</m:{tag}Pr>' if pr else ''}{''.join(parts)}</m:{tag}>"


def p(tag: str, inner: str = "") -> str:
    return f"<m:{tag}>{inner}</m:{tag}>"


def frac(a: str, b: str, kind: str = "bar") -> str:
    return el("f", p("num", a), p("den", b), type=kind)


def sup(a: str, b: str) -> str:
    return el("sSup", p("e", a), p("sup", b))


def delim(*inner: str, beg: str = "(", end: str = ")") -> str:
    return el("d", *(p("e", e) for e in inner), begChr=beg, endChr=end)


ROOT = el("rad", p("deg"), p("e", r("x+1")), degHide="1")
SUM = el("nary", p("sub", r("k=1")), p("sup", r("n")), p("e", sup(r("k"), r("2"))), chr="∑", limLoc="undOvr")
CASES = {
    "fraction": (r("y=") + frac(r("a+b"), r("2")), "y=(a+b)/2"),
    "power": (sup(r("x"), r("2")) + r("+1"), "x^2+1"),
    "both scripts": (el("sSubSup", p("e", r("x")), p("sub", r("i")), p("sup", r("2"))), "x_i^2"),
    "scripts before": (el("sPre", p("sub", r("6")), p("sup", r("14")), p("e", r("C", sty="p"))), "_6^14C"),
    "root": (ROOT, "√(x+1)"),
    "cube root": (el("rad", p("deg", r("3")), p("e", r("x"))), "(3)√x"),
    "sum": (SUM + r("=6"), "∑_(k=1)^n k^2=6"),
    "integral": (el("nary", p("sub", r("0")), p("sup", r("1")), p("e", r("x dx"))), "∫_0^1 x dx"),
    "brackets": (delim(frac(r("1"), r("n")), beg="[", end="]"), "[1/n]"),
    "one-sided": (delim(el("eqArr", p("e", r("&amp;a")), p("e", r("&amp;b"))), beg="{", end="") + r("+1"), "{a; b+1"),
    "bars": (delim(r("x"), beg="|", end="|") + r("+1"), "|x|+1"),
    "parted": (delim(r("a"), r("b")), "(a|b)"),
    "matrix": (delim(p("m", p("mr", p("e", r("a")) + p("e", r("b"))) + p("mr", p("e", r("c")) + p("e", r("d"))))), "(a, b; c, d)"),
    "function": (el("func", p("fName", r("sin", sty="p")), p("e", r("x"))) + r("+1"), "sin x+1"),
    "limit": (el("func", p("fName", el("limLow", p("e", r("lim", sty="p")), p("lim", r("x→0")))), p("e", r("x"))), "lim_(x→0) x"),
    "hat": (el("acc", p("e", r("x")), chr="\u0302"), "x\u0302"),
    "overbar": (el("bar", p("e", r("ab")), pos="top"), "ab"),
    "underbrace": (el("groupChr", p("e", r("a+b")), chr="⏟", pos="bot"), "a+b"),
    "stack": (delim(frac(r("n"), r("k"), "noBar")), "(n/k)"),
    "letters": (r("A", scr="double-struck", sty="p") + r("B", sty="b") + r("c", scr="fraktur", sty="p"), "ABc"),
    "words": (r("x") + r(" if so", nor="1"), "x if so"),
    "boxed": (el("borderBox", p("e", r("E"))), "E"),
}


def tree(inner: str) -> list:
    return maths.read_omml(ET.fromstring(f"<m:oMath {M_NS}>{inner}</m:oMath>"))


def shape(row: list | None):
    """A row to compare: neighbouring runs of one look joined, what is off left out."""
    if row is None:
        return None
    out: list = []
    for n in row:
        if not isinstance(n, Node):
            out.append(shape(n))
            continue
        opts = {k: v for k, v in n.opts.items() if v}
        if n.kind == "run" and out and out[-1][0] == "run" and out[-1][2] == opts:
            out[-1] = ("run", out[-1][1] + n.text, opts, [])
        else:
            out.append((n.kind, n.text, opts, [shape(part) for part in n.parts]))
    return out


@pytest.mark.parametrize("name", CASES)
def test_an_equation_reads_on_one_line(name):
    inner, said = CASES[name]
    assert maths.linear(tree(inner)) == said


@pytest.mark.parametrize("name", CASES)
def test_offices_maths_and_mathml_keep_an_equation(name):
    row = tree(CASES[name][0])
    assert shape(tree(maths.omml_xml(row))) == shape(row)
    back = maths.read_mathml(ET.fromstring(maths.mathml_xml(Maths(row, True))))
    assert maths.linear(back) == CASES[name][1]
    if name not in ("letters",):  # a letter's look comes back, a digit's or sign's own is not written
        assert shape(back) == shape(row)


def docx(path, *paragraphs: str, settings: str = ""):
    ct = "application/vnd.openxmlformats-officedocument.wordprocessingml"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   f'<Override PartName="/word/document.xml" ContentType="{ct}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{ct}.settings+xml"/></Types>')
        rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{}" Target="{}"/></Relationships>'
        z.writestr("_rels/.rels", rels.format(rel + "/officeDocument", "word/document.xml"))
        z.writestr("word/_rels/document.xml.rels", rels.format(rel + "/settings", "settings.xml"))
        z.writestr("word/settings.xml", f"<w:settings {W_NS} {M_NS}>{settings}</w:settings>")
        z.writestr("word/document.xml", f'<w:document {W_NS} {M_NS}><w:body>{"".join(paragraphs)}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
                   '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>')
    return path


def para(*parts: str) -> str:
    return "<w:p>" + "".join(x if x.startswith("<") else f'<w:r><w:t xml:space="preserve">{x}</w:t></w:r>' for x in parts) + "</w:p>"


def line(inner: str) -> str:
    return f"<m:oMath>{inner}</m:oMath>"


def own(inner: str, side: str = "") -> str:
    return f'<m:oMathPara>{f"""<m:oMathParaPr><m:jc m:val="{side}"/></m:oMathParaPr>""" if side else ""}{line(inner)}</m:oMathPara>'


def equations(doc) -> list:
    return [i for b in doc.blocks for i in b.items if i.kind == "math"]


@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
def test_a_written_document_keeps_every_equation(tmp_path, ext):
    source = docx(tmp_path / "a.docx", *(para(own(inner)) for inner, _said in CASES.values()), para("so ", line(CASES["power"][0]), " is said"), para(own(ROOT, "right")))
    first = equations(officeport.read_document(source))
    officeport.write_document(source, tmp_path / f"b.{ext}")
    again = equations(officeport.read_document(tmp_path / f"b.{ext}"))
    assert [i.text for i in again] == [i.text for i in first] == [*(said for _inner, said in CASES.values()), "x^2+1", "√(x+1)"]
    assert [i.data.display for i in again] == [i.data.display for i in first] == [True] * len(CASES) + [False, True]
    assert again[-1].data.align in ("right", "end")
    if ext != "odt":
        assert [shape(i.data.row) for i in again] == [shape(i.data.row) for i in first]


def test_web_pages_and_plain_text_hold_the_equation(tmp_path):
    source = docx(tmp_path / "a.docx", para("so ", line(frac(r("a"), r("b")))), para(own(CASES["power"][0])))
    officeport.write_document(source, tmp_path / "b.html")
    page = (tmp_path / "b.html").read_text(encoding="utf-8")
    assert 'so <math xmlns="http://www.w3.org/1998/Math/MathML"><mfrac><mi>a</mi><mi>b</mi></mfrac></math>' in page and page.count('display="block"') == 1
    officeport.write_document(source, tmp_path / "b.txt")
    assert (tmp_path / "b.txt").read_text(encoding="utf-8").split("\n")[:2] == ["so a/b", "x^2+1"]


def test_where_an_equation_stands(tmp_path):
    """On a line of its own it is set large unless there is text beside it; it stands in the middle unless it, or the document, says otherwise."""
    doc = officeport.read_document(docx(tmp_path / "a.docx", para(own(r("x"))), para("a ", own(r("x"))), para(own(r("x"), "right")), own(r("y"))))
    assert [(i.data.display, maths.alone(b.items)) for b in doc.blocks for i in b.items if i.kind == "math"] == [(True, "center"), (False, ""), (True, "right"), (True, "center")]
    said = '<m:mathPr><m:defJc m:val="left"/></m:mathPr>'
    doc = officeport.read_document(docx(tmp_path / "b.docx", para(own(r("x"))), para(own(r("x"), "center")), settings=said))
    assert [maths.alone(b.items) for b in doc.blocks if b.items] == ["left", "center"]


# --- how it is set ----------------------------------------------------------------------------------------------------

def put(inner: str, display: bool = True, size: float = 100.0):
    return maths.setter(FONTS).set(Maths(tree(inner), display), size)


def letters(box) -> dict:
    """Each letter -> (x, height above the baseline, size), the first of its kind."""
    out: dict = {}
    for op in box.ops:
        if op[0] == "T" and op[6][0]:
            out.setdefault(maths.plain(op[6][0]), (op[1], -op[2], op[4]))
    return out


def ink(op) -> tuple:
    """How far a letter or sign reaches above and below the baseline."""
    _x0, y0, _x1, y1 = maths.setter(FONTS).f.box(op[5][0])
    return y1 * op[4] - op[2], op[2] - y0 * op[4]


def signs(box, at: int = 0):
    """The parts of the sign that stands first (or, at -1, last): (its top, its foot, how many parts)."""
    ops = [op for op in box.ops if op[0] == "T"]
    x = sorted({round(op[1], 3) for op in ops})[at]
    parts = [ink(op) for op in ops if abs(op[1] - x) < 0.002]
    return max(p[0] for p in parts), max(p[1] for p in parts), len(parts)


def rules(box) -> list:
    return [op for op in box.ops if op[0] == "L"]


def test_a_fraction_stands_round_its_bar():
    box = put(frac(r("a"), r("bcd")))
    c = maths.setter(FONTS).f.c
    ((_l, x0, y0, x1, y1, thick, _color),) = rules(box)
    at = letters(box)
    assert y0 == y1 == pytest.approx(-100 * c["AxisHeight"]) and thick == pytest.approx(100 * c["FractionRuleThickness"])
    assert at["a"][1] > -y0 and at["b"][1] < 0  # one above the bar, one below the baseline
    assert x0 < at["b"][0] + 1 and x1 > at["d"][0]
    middle = at["a"][0] + 100 * maths.setter(FONTS).f.advance(maths.setter(FONTS).face.char("𝑎")[0]) / 2
    assert middle == pytest.approx((x0 + x1) / 2, abs=0.01)
    assert at["a"][2] == 100 and letters(put(frac(r("a"), r("b")), display=False))["a"][2] == pytest.approx(c["ScriptPercentScaleDown"])


def test_scripts_are_smaller_and_off_the_line():
    at = letters(put(el("sSubSup", p("e", r("x")), p("sub", r("i")), p("sup", r("2")))))
    c = maths.setter(FONTS).f.c
    assert at["x"][1] == 0 and at["i"][1] < -10 and at["2"][1] > 25
    assert at["i"][2] == at["2"][2] == pytest.approx(c["ScriptPercentScaleDown"])
    deep = letters(put(sup(r("x"), sup(r("y"), r("z")))))
    assert deep["z"][2] == pytest.approx(c["ScriptScriptPercentScaleDown"]) and deep["z"][1] > deep["y"][1] > 0


def test_brackets_and_roots_grow_with_what_they_hold():
    small, tall = put(delim(r("x"))), put(delim(frac(frac(r("a"), r("b")), frac(r("c"), r("d")))))
    assert tall.up + tall.down > 2 * (small.up + small.down)
    inner = put(frac(frac(r("a"), r("b")), frac(r("c"), r("d"))))
    for at in (0, -1):
        top, foot, _parts = signs(tall, at)
        assert top >= inner.up * 0.85 and foot >= inner.down * 0.85
    assert {op[2] for op in small.ops} == {0.0}  # round a letter they stand on the line, as in text
    root = put(el("rad", p("deg"), p("e", frac(r("a"), r("b"))), degHide="1"))
    bar = max(rules(root), key=lambda o: -o[2])
    held = put(frac(r("a"), r("b")))
    assert -bar[2] > held.up  # its bar is above the fraction
    top, foot, _parts = signs(root)
    assert top + foot > held.up + held.down and foot > held.down * 0.8  # and the sign as tall as both
    wide = put(el("groupChr", p("e", r("a+b+c+d+e+f")), chr="⏟", pos="bot"))
    alone = put(r("a+b+c+d+e+f"))
    assert wide.width == pytest.approx(alone.width, rel=0.02) and wide.down > alone.down + 15 and wide.up == alone.up
    over = put(el("groupChr", p("e", r("a+b+c+d+e+f")), chr="⏞", pos="top"))
    assert over.up > alone.up + 15 and over.down == alone.down


def test_limits_stand_under_a_sum_and_beside_an_integral():
    at = letters(put(SUM))
    assert at["n"][1] > 80 and at["k"][1] < -80 and at["k"][0] < 60  # above, below, not after it
    beside = letters(put(el("nary", p("sub", r("a")), p("sup", r("b")), p("e", r("x")), chr="∫", limLoc="subSup")))
    assert beside["a"][0] > 30 and beside["b"][0] > beside["a"][0] and beside["b"][1] > 0 > beside["a"][1]


def test_room_goes_by_what_a_sign_is():
    """5/18 em on both sides of a relation, 4/18 between terms, none after a sign that belongs to its number, none in scripts."""
    width = {t: put(r(t)).width for t in ("a", "b", "=", "+", "−", "a=b", "a+b", "−b", "a=−b")}
    lean = 100 * maths.setter(FONTS).f.italic.get(maths.setter(FONTS).face.char("𝑎")[0], 0)
    assert width["a=b"] - width["a"] - width["="] - width["b"] == pytest.approx(1000 / 18 + lean, abs=0.01)
    assert width["a+b"] - width["a"] - width["+"] - width["b"] == pytest.approx(800 / 18 + lean, abs=0.01)
    assert width["−b"] == pytest.approx(width["−"] + width["b"])
    assert width["a=−b"] - width["a"] - width["="] - width["−b"] == pytest.approx(1000 / 18 + lean, abs=0.01)
    at = letters(put(sup(r("x"), r("a=b"))))
    assert at["b"][0] - at["="][0] < 70


def test_lines_of_equations_meet_at_their_marks():
    box = put(el("eqArr", p("e", r("x&amp;=1")), p("e", r("xyz&amp;=2"))))
    signs = sorted((op[1], op[2]) for op in box.ops if op[0] == "T" and op[6] == ["="])
    assert signs[0][0] == signs[1][0] and signs[0][1] != signs[1][1]
    x = [op[1] for op in box.ops if op[0] == "T" and maths.plain(op[6][0]) == "x"]
    assert min(x) < 1 and max(x) > 60  # the short left side ends at the mark, it doesn't begin the line


@needs_cambria
def test_letters_stand_where_powerpoint_puts_them():
    """f(x₁, x₂) = w₁x₁ + w₂x₂ in PowerPoint's own PDF at 28 pt: the distance of each letter from the first, in ems."""
    theirs = [("x", 0.996), ("1", 1.498), (",", 1.961), ("=", 4.013), ("w", 5.039), ("+", 7.374)]
    x1, x2, w1, w2 = (el("sSub", p("e", r(a)), p("sub", r(b))) for a, b in ("x1", "x2", "w1", "w2"))
    at = letters(put(r("f") + delim(x1 + r(",") + x2) + r("=") + w1 + x1 + r("+") + w2 + x2, size=1.0))
    assert {ch: round(at[ch][0] - at["f"][0], 3) for ch, _x in theirs} == pytest.approx(dict(theirs), abs=0.01)
    assert at["1"][1:] == pytest.approx((-0.206, 0.73), abs=0.003)


def test_an_equations_outline_is_its_letters_shape():
    f = maths.setter(FONTS).f
    gid = maths.setter(FONTS).face.char("H")[0]
    x0, y0, x1, y1 = f.box(gid)
    xs, ys = zip(*((x, y) for part in f.outline(gid) for x, y, _on in part), strict=True)
    assert (min(xs), min(ys), max(xs), max(ys)) == pytest.approx((x0, y0, x1, y1), abs=0.002)
    accented, bare = f.outline(maths.setter(FONTS).face.char("é")[0]), f.outline(maths.setter(FONTS).face.char("e")[0])
    assert len(accented) > len(bare) > 0  # a letter made of others has all their parts
    pic = ET.fromstring(maths.svg(put(frac(r("a"), r("b"))), "102030"))
    assert [e.tag.rsplit("}")[-1] for e in pic] == ["path"] * 3 and {e.get("fill") for e in pic} == {"none", "#102030"}


def test_a_page_holds_the_equation_and_its_line_the_room(tmp_path):
    import pypdfium2 as pdfium

    source = docx(tmp_path / "a.docx", para("one"), para("two ", line(CASES["fraction"][0]), " three"), para("four"), para(own(frac(r("a"), r("b")))))
    report = officeport.convert(source, tmp_path / "a.pdf")
    assert not report["unsupported"]
    text = pdfium.PdfDocument(str(tmp_path / "a.pdf"))[0].get_textpage()
    got = "".join(maths.plain(c) for c in text.get_text_range())
    assert "=" in got and "y" in got and "three" in got
    plain = docx(tmp_path / "b.docx", para("one"), para("two three"), para("four"))
    officeport.convert(plain, tmp_path / "b.pdf")

    def foot(name: str, word: str) -> float:
        page = pdfium.PdfDocument(str(tmp_path / name))[0].get_textpage()
        return page.get_charbox(page.search(word).get_next()[0])[1]
    assert foot("a.pdf", "four") < foot("b.pdf", "four") - 2  # the line with the fraction is taller


def test_mathml_from_elsewhere_gives_a_sum_what_it_sums():
    ns = 'xmlns="http://www.w3.org/1998/Math/MathML"'
    one, *rest = maths.read_mathml(ET.fromstring(f"<math {ns}><munderover><mo>∑</mo><mi>a</mi><mi>b</mi></munderover><mrow><mi>x</mi><mo>+</mo><mi>y</mi></mrow><mo>+</mo><mi>z</mi></math>"))
    assert maths.linear(rest) == "+z"  # what follows the group is not summed
    assert one.kind == "nary" and maths.linear(one.parts[2]) == "x+y"


def test_where_it_stands_on_the_page_and_the_room_above_it(tmp_path):
    from officeport.layout import Layout

    over = el("groupChr", p("e", el("groupChr", p("e", r("a+b")), chr="⏞", pos="top")), chr="⏞", pos="top")
    doc = officeport.read_document(docx(tmp_path / "a.docx", para(own(r("x"))), para(own(r("x"), "right")), para("a ", line(over)), para("a ", line(r("a+b")))))
    engine = Layout(doc)
    (mid,), (right,), (tall,), (low,) = (engine.paragraph(b, 468.0) for b in doc.blocks)
    assert sum(mid.extent) / 2 == pytest.approx(234, abs=0.5) and right.extent[1] == pytest.approx(468, abs=0.5)
    assert tall.baseline > low.baseline + 2 and tall.height > low.height + 2
    officeport.write_document(tmp_path / "a.docx", tmp_path / "b.rtf")
    said = (tmp_path / "b.rtf").read_text(encoding="latin-1")
    assert said.count("\\qc") == 1 and said.count("\\qr") == 1


def test_a_long_equation_goes_on_in_the_next_line(tmp_path):
    from officeport.layout import Layout

    doc = officeport.read_document(docx(tmp_path / "a.docx", para("Long: ", line(r("a+b+c+d+e+f+g=") * 9 + r("h")))))
    frags = Layout(doc).paragraph(doc.blocks[0], 468.0)
    assert len(frags) == 3 and all(f.extent[1] <= 468.5 for f in frags) and frags[0].extent[1] > 420
    first = next(op for op in frags[1].ops if op[0] == "T")
    assert first[6][0] in "=+"  # a new line begins with the sign


@pytest.mark.parametrize("inner", ["", p("f"), p("rad"), p("nary"), p("d"), p("m"), p("eqArr"), p("acc"), p("groupChr"), p("sSubSup"), el("d", chr="x"), p("e") * 3,
                                   "<m:d><m:dPr><m:begChr/><m:endChr m:val=''/></m:dPr><m:e/></m:d>", p("f", p("num") * 2)])
def test_damaged_equations_do_no_harm(inner):
    row = tree(inner)
    maths.setter(FONTS).set(Maths(row, True), 10.0)
    maths.setter(FONTS).pieces(Maths(row), 10.0)
    maths.linear(maths.read_mathml(ET.fromstring(maths.mathml_xml(Maths(row, True)))))


def test_an_equation_nested_without_end_is_read_so_far_and_no_further():
    for depth in (30, 3000):
        row = tree("<m:borderBox><m:e>" * depth + r("x") + "</m:e></m:borderBox>" * depth)
        assert maths.linear(row) == ("x" if depth == 30 else "")
        maths.setter(FONTS).set(Maths(row, True), 10.0)


# --- on slides --------------------------------------------------------------------------------------------------------

A14 = 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"'
RPR = '<a:rPr lang="en-US" sz="2800"><a:solidFill><a:srgbClr val="102030"/></a:solidFill><a:latin typeface="Cambria Math"/><a:hlinkClick r:id="rId9"/></a:rPr>'


def shape_with(*paragraphs: str, bodypr: str = "", y: int = 100) -> str:
    """A shape as PowerPoint saves one with an equation: the picture of it is for programs that set none."""
    from deckmake import sp

    kinds = {"m": 'http://schemas.openxmlformats.org/officeDocument/2006/math', "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}
    real = sp("Maths", 100, y, 400, 60, "".join(paragraphs), bodypr=f'lIns="0" tIns="0" rIns="0" bIns="0" {bodypr}')
    return (f'<mc:AlternateContent xmlns:mc="{kinds["mc"]}" xmlns:m="{kinds["m"]}" {A14}><mc:Choice Requires="a14">{real}</mc:Choice>'
            f'<mc:Fallback>{sp("Picture", 100, y, 400, 60, "<a:p><a:r><a:t>stand-in</a:t></a:r></a:p>")}</mc:Fallback></mc:AlternateContent>')


def on_slide(inner: str, display: bool = True) -> str:
    inner = inner.replace("<m:t ", RPR + "<m:t ")
    return f"<a14:m>{own(inner) if display else line(inner)}</a14:m>"


def slide_letters(pdf, number: int = 0) -> tuple:
    import pypdfium2 as pdfium

    page = pdfium.PdfDocument(str(pdf))[number]
    text = page.get_textpage()
    return "".join(maths.plain(c) for c in text.get_text_range()), [text.get_charbox(k) for k in range(text.count_chars())]


@pytest.fixture
def slides(tmp_path):
    from deckmake import deck

    words = '<a:p><a:r><a:rPr sz="2800"/><a:t>so </a:t></a:r>' + on_slide(CASES["power"][0], False) + "</a:p>"
    after = '<a:p><a:r><a:rPr sz="2800"/><a:t>next</a:t></a:r></a:p>'
    return deck(tmp_path / "s.pptx", [
        shape_with(f"<a:p>{on_slide(CASES['fraction'][0])}</a:p>", after) + shape_with(words, after, y=300),
        shape_with(f"<a:p>{on_slide(r('x'))}</a:p>", bodypr='wrap="none"')])


def test_a_slide_shows_the_equation_and_not_its_stand_in(tmp_path, slides):
    report = officeport.convert(slides, tmp_path / "s.pdf")
    assert not report["unsupported"]
    said, boxes = slide_letters(tmp_path / "s.pdf")
    assert "stand-in" not in said and "y=" in said.replace(" ", "") and said.count("next") == 2
    under = [boxes[k][3] for k in range(len(said)) if said.startswith("next", k)]
    assert (540 - under[0]) - 100 > (540 - under[1]) - 300 + 8  # a fraction takes more of the shape than a power does
    lone, ((x0, _y0, x1, _y1), *_rest) = slide_letters(tmp_path / "s.pdf", 1)
    assert lone.strip() == "x" and (x0 + x1) / 2 == pytest.approx(300, abs=2)  # alone in its paragraph it stands in the middle


def test_beside_words_on_a_slide_an_equation_is_small_and_leaves_the_lines_where_they_were(tmp_path):
    from deckmake import deck

    def told(inner: str) -> str:
        return shape_with(f'<a:p><a:r><a:rPr sz="2800"/><a:t>so </a:t></a:r>{inner}</a:p>', '<a:p><a:r><a:rPr sz="2800"/><a:t>next</a:t></a:r></a:p>')
    plain = '<a:r><a:rPr sz="2800"><a:latin typeface="Cambria"/></a:rPr><a:t>x</a:t></a:r>'
    officeport.convert(deck(tmp_path / "s.pptx", [told(on_slide(r("x"), False)), told(plain).split("<mc:Fallback>")[0].split(">", 2)[2].replace("</mc:Choice>", ""), told(on_slide(frac(r("a"), r("b")))), told(on_slide(frac(r("a"), r("b")), False))]), tmp_path / "s.pdf")
    said = [slide_letters(tmp_path / "s.pdf", k) for k in range(4)]
    for k in (0, 1):  # an equation of a letter needs no more room than the letter
        assert said[k][0].split() == ["so", "x", "next"]
    assert [b[1] for b in said[0][1][:2] + said[0][1][-4:]] == pytest.approx([b[1] for b in said[1][1][:2] + said[1][1][-4:]], abs=0.1)
    assert said[2][1] == said[3][1]  # one on a line of its own by name, with words beside it, is set as the one among them


def test_a_line_that_is_only_an_equation_stands_as_a_line_of_words_does(tmp_path):
    from deckmake import deck, sp

    plain = '<a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="2800"><a:latin typeface="Cambria"/></a:rPr><a:t>x</a:t></a:r></a:p>'
    words = sp("Words", 100, 100, 400, 60, plain, bodypr='lIns="0" tIns="0" rIns="0" bIns="0"')
    officeport.convert(deck(tmp_path / "s.pptx", [shape_with(f"<a:p>{on_slide(r('x'))}</a:p>"), words]), tmp_path / "s.pdf")
    one, two = (slide_letters(tmp_path / "s.pdf", k)[1][0] for k in (0, 1))
    assert one[1] == pytest.approx(two[1], abs=0.8)


def test_a_written_slide_keeps_the_equation_and_its_text_for_others(tmp_path, slides):
    from officeport import pptxwrite

    officeport.write_slides(slides, tmp_path / "b.pptx")
    assert pptxwrite.check(tmp_path / "b.pptx") == []
    root = ET.fromstring(zipfile.ZipFile(tmp_path / "b.pptx").read("ppt/slides/slide1.xml"))
    mc = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    both = list(root.iter(mc + "AlternateContent"))
    assert len(both) == 2 and [b.find(mc + "Choice").get("Requires") for b in both] == ["a14", "a14"]
    assert ["".join(t.text for t in b.find(mc + "Fallback").iter(a + "t")) for b in both] == ["y=(a+b)/2next", "so x^2+1next"]
    rows = [shape(maths.read_omml(e)) for e in root.iter(maths.M + "oMath")]
    assert rows == [shape(tree(CASES["fraction"][0])), shape(tree(CASES["power"][0]))]
    looks = [e for e in root.iter(maths.M + "r") for e in e.findall(a + "rPr")]
    assert looks and {e.get("sz") for e in looks} == {"2800"} and not any(e.find(a + "hlinkClick") is not None for e in looks)
    officeport.convert(tmp_path / "b.pptx", tmp_path / "b.pdf")
    officeport.convert(slides, tmp_path / "s.pdf")
    before, after = slide_letters(tmp_path / "s.pdf"), slide_letters(tmp_path / "b.pdf")
    assert after[0] == before[0] and all(one == pytest.approx(two, abs=0.05) for one, two in zip(after[1], before[1], strict=True))
    report = officeport.write_slides(slides, tmp_path / "b.odp")
    assert report["not_written"] == {"equations (written as text)": 3}
    assert "x^2+1" in zipfile.ZipFile(tmp_path / "b.odp").read("content.xml").decode()
