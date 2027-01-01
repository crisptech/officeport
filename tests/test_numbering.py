"""Numbered lists that count again in the files officeport writes: the labels stay the source's, and a paragraph added
to a written list renumbers what follows."""

import re
import struct
import zipfile

import pytest
from docmake import DocMake, sprm
from fixtures import NS, write_docx
from test_m16c2 import write_odt
from test_m16f_doc import lists as doc_lists

import officeport
from officeport import numbering
from officeport.model import every_paragraph
from officeport.numbering import Counted, Level, counted_as, shown
from officeport.odtwrite import sayable

FORMATS = ("docx", "odt", "rtf")


def num(levels, nums='<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'):
    made = "".join(f'<w:lvl w:ilvl="{k}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/>{more}<w:lvlText w:val="{text}"/></w:lvl>'
                   for k, (fmt, text, start, more) in enumerate(levels))
    return f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0">{made}</w:abstractNum>{nums}</w:numbering>'


def item(text, level=0, n=1, mark=""):
    return (f'<w:p><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{n}"/></w:numPr>{mark}</w:pPr>'
            f"<w:r><w:t>{text}</w:t></w:r></w:p>")


OUTLINE = [("decimal", "%1.", 1, ""), ("lowerLetter", "(%2)", 1, ""), ("lowerRoman", "%1.%2.%3", 1, "")]


def make(tmp_path, body, levels=OUTLINE, **kw):
    return write_docx(tmp_path / "in.docx", body, extra={"word/numbering.xml": num(levels, **kw)})


def labels(path):
    return [p.label.text for p in every_paragraph(officeport.read_document(path).blocks) if p.label is not None and p.label.text]


def lists(doc_or_path):
    doc = officeport.read_document(doc_or_path)
    found = numbering.plan(doc.blocks)
    return [found[id(p)][0].number if id(p) in found else None for p in every_paragraph(doc.blocks) if p.label is not None]


def member(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode()


@pytest.mark.parametrize("ext", FORMATS)
def test_a_written_list_keeps_its_labels_and_stays_one_list(tmp_path, ext):
    body = "".join(item(t, k) for t, k in (("a", 0), ("b", 1), ("c", 1), ("d", 0), ("e", 1), ("f", 0)))
    source = make(tmp_path, body + "<w:p/>" + item("g"))
    officeport.write_document(source, tmp_path / f"o.{ext}")
    assert labels(tmp_path / f"o.{ext}") == labels(source) == ["1.", "(a)", "(b)", "2.", "(a)", "3.", "4."]
    assert lists(tmp_path / f"o.{ext}") == [1] * 7


@pytest.mark.parametrize("ext", FORMATS)
def test_a_paragraph_added_to_a_written_list_renumbers_what_follows(tmp_path, ext):
    officeport.write_document(make(tmp_path, "".join(item(t) for t in ("one", "two", "three"))), tmp_path / f"o.{ext}")
    if ext == "rtf":
        raw = (tmp_path / "o.rtf").read_text("ascii")
        at = [raw.rindex("{\\listtext", 0, raw.index(t)) for t in ("two", "three")]
        assert [m for m in re.findall(r"\\ls(\d+)\\ilvl0", raw)] == ["1"] * 3
        assert "2." in raw[at[0]:at[1]]  # an RTF reader that counts takes \ls; the shown label is beside it
        return
    name = {"docx": "word/document.xml", "odt": "content.xml"}[ext]
    text = member(tmp_path / f"o.{ext}", name)
    piece = re.search({"docx": r"<w:p>(?:(?!</w:p>).)*two.*?</w:p>", "odt": r"<text:list (?:(?!</text:list>).)*two.*?</text:list>"}[ext],
                      text, re.DOTALL)[0]
    with zipfile.ZipFile(tmp_path / f"o.{ext}") as a, zipfile.ZipFile(tmp_path / f"p.{ext}", "w") as b:
        for info in a.infolist():
            b.writestr(info, text.replace(piece, piece * 2) if info.filename == name else a.read(info))
    assert labels(tmp_path / f"o.{ext}") == ["1.", "2.", "3."]
    assert labels(tmp_path / f"p.{ext}") == ["1.", "2.", "3.", "4."]


@pytest.mark.parametrize("ext", FORMATS)
@pytest.mark.parametrize("levels, body, want, planned", [
    ([("upperRoman", "%1", 1, ""), ("decimal", "%1.%2", 1, "<w:isLgl/>")], [("a", 0), ("b", 1), ("c", 0), ("d", 1), ("e", 1)],
     ["I", "1.1", "II", "2.1", "2.2"], [1, 1, 1, 1, 1]),
    ([("lowerLetter", "%1)", 26, "")], [("a", 0), ("b", 0), ("c", 0)], ["z)", "aa)", "bb)"], [1, 1, 1]),
    ([("decimal", "%1", 3, ""), ("decimal", "%1.%2", 1, "")], [("a", 1), ("b", 1), ("c", 0), ("d", 1)], ["3.1", "3.2", "4", "4.1"],
     [1, 1, 2, 2]),
    ([("decimalZero", "%1", 9, "")], [("a", 0), ("b", 0)], ["09", "10"], [1, 1]),
    ([("decimal", "Part %1 of it", 1, "")], [("a", 0), ("b", 0)], ["Part 1 of it", "Part 2 of it"], [1, 1]),
    ([("decimal", "%1", 1, ""), ("decimal", "%2-%1", 1, "")], [("a", 0), ("b", 1), ("c", 1)], ["1", "1-1", "2-1"], [1, 1, 1]),
    ([("chineseCounting", "%1.", 1, ""), ("decimal", "%1.%2", 1, "")], [("a", 0), ("b", 0), ("c", 1)], None, [None] * 3),
    ([("decimal", "§", 1, "")], [("a", 0), ("b", 0)], ["§", "§"], [None, None]),
    ([("decimal", "%1.", 1, ""), ("bullet", "-", 1, "")], [("a", 0), ("b", 1), ("c", 0)], ["1.", "-", "2."], [1, None, 1]),
], ids=["legal", "aa bb", "a deep level first", "leading nought", "words around", "own order", "unknown format", "no counter",
        "a bullet between"])
def test_every_label_comes_through(tmp_path, ext, levels, body, want, planned):
    source = make(tmp_path, "".join(item(t, k) for t, k in body), levels)
    assert lists(source) == planned
    officeport.write_document(source, tmp_path / f"o.{ext}")
    assert labels(tmp_path / f"o.{ext}") == labels(source)
    assert want is None or labels(source) == want
    if ext != "odt":  # an OpenDocument level can say less
        assert lists(tmp_path / f"o.{ext}") == planned


def test_the_written_levels_say_what_they_count(tmp_path):
    levels = [("upperRoman", "%1", 1, ""), ("lowerLetter", "%1.%2", 4, "<w:isLgl/>"), ("lowerLetter", "%2.%3)", 1, "")]
    source = make(tmp_path, item("a", 1) + item("b", 0) + item("c", 0), levels)
    assert labels(source) == ["1.d", "II", "III"]
    officeport.write_document(source, tmp_path / "o.rtf")
    raw = (tmp_path / "o.rtf").read_text("ascii")
    assert re.search(r"\\levelnfc4\\levelnfcn4\\leveljc0\\leveljcn0\\levelfollow0\\levelstartat4\\levellegal1", raw)
    officeport.write_document(source, tmp_path / "o.docx")
    assert '<w:start w:val="4"/><w:numFmt w:val="lowerLetter"/><w:isLgl/>' in member(tmp_path / "o.docx", "word/numbering.xml")
    officeport.write_document(make(tmp_path, item("a") + item("b", 1) + item("c", 2), [("decimal", "%1", 5, ""), *levels[2:], levels[2]]),
                              tmp_path / "o.odt")
    content = member(tmp_path / "o.odt", "content.xml")
    assert re.search(r'text:level="1" style:num-format="1" text:start-value="5"', content)
    assert re.search(r'text:level="3" style:num-format="a" text:start-value="1" style:num-letter-sync="true" '
                     r'style:num-suffix="\)" text:display-levels="2"', content)


@pytest.mark.parametrize("ext", FORMATS)
def test_a_labels_own_look_is_its_levels(tmp_path, ext):
    red = '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>'
    source = make(tmp_path, item("a") + item("b"), [("decimal", "%1.", 1, red.join(("", "")))])
    text = member(source, "word/numbering.xml").replace('<w:lvlText w:val="%1."/>', f'<w:lvlText w:val="%1."/>{red}')
    source = write_docx(tmp_path / "in.docx", item("a") + item("b"), extra={"word/numbering.xml": text})
    officeport.write_document(source, tmp_path / f"o.{ext}")
    back = officeport.read_document(tmp_path / f"o.{ext}")
    assert [(p.label.rp.get("b"), p.label.rp.get("color"), bool(p.items[0].rp.get("b"))) for p in back.blocks[:2]] == [
        (True, "FF0000", False)] * 2


def test_a_level_another_list_changes_ends_the_list(tmp_path):
    nums = ('<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/>'
            '<w:lvlOverride w:ilvl="1"><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/>{}<w:lvlText w:val="(%2)"/>'
            "</w:lvl></w:lvlOverride></w:num>")
    body = item("a") + item("b", n=2) + item("c", 1, n=2)
    assert lists(make(tmp_path, body, nums=nums.format(""))) == [1, 1, 1]
    assert lists(make(tmp_path, body, nums=nums.format("<w:isLgl/>"))) == [1, 2, 2]


def test_a_start_a_list_says_for_a_level_not_used_yet_is_kept(tmp_path):
    nums = ('<w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="1"><w:startOverride w:val="5"/>'
            "</w:lvlOverride></w:num>")
    source = make(tmp_path, item("a") + item("b", 1), nums=nums)
    assert labels(source) == ["1.", "(e)"] and lists(source) == [1, 1]


ODT_LEVELS = ('<text:list-style style:name="L1"><text:list-level-style-number text:level="1" style:num-format=""/>'
              '<text:list-level-style-number text:level="2" style:num-format="1" text:display-levels="2" style:num-suffix="."/>'
              '<text:list-level-style-bullet text:level="3" text:bullet-char="-"/></text:list-style>')


def test_an_opendocument_list_counts_from_its_own_start(tmp_path):
    deep = "<text:list><text:list-item{}>{}</text:list-item></text:list>"
    body = '<text:list text:style-name="L1"><text:list-item>' + deep.format(' text:start-value="4"', "<text:p>a</text:p>") + (
        "</text:list-item><text:list-item><text:list><text:list-item><text:p>b</text:p>" + deep.format("", "<text:p>c</text:p>")
        + "</text:list-item><text:list-item><text:p>d</text:p></text:list-item></text:list></text:list-item></text:list>")
    path = write_odt(tmp_path / "a.odt", body, lists=ODT_LEVELS)
    # the level above has no number of its own, so none of it is shown
    assert labels(path) == ["4.", "5.", "-", "6."] and lists(path) == [1, 1, None, 1]
    officeport.write_document(path, tmp_path / "o.docx")
    assert labels(tmp_path / "o.docx") == ["4.", "5.", "-", "6."]


@pytest.mark.parametrize("nfc, want", [(1, ["I.", "II."]), (4, ["a.", "b."])])
def test_an_old_word_files_formats(tmp_path, nfc, want):
    d = DocMake()
    d.tables.update({k: v.replace(struct.pack("<iBB", 1, 0, 0), struct.pack("<iBB", 1, nfc, 0)) for k, v in doc_lists().items()})
    for name in ("one", "two"):
        d.para(name, sprm(0x260A, bytes([0])) + sprm(0x460B, struct.pack("<h", 1)))
    path = d.write(tmp_path / "a.doc")
    assert labels(path) == want and lists(path) == [1, 1]


def test_an_old_word_files_lists_count(tmp_path):
    d = DocMake()
    d.tables.update(doc_lists())
    for name in ("one", "two"):
        d.para(name, sprm(0x260A, bytes([0])) + sprm(0x460B, struct.pack("<h", 1)))
    path = d.write(tmp_path / "a.doc")
    assert labels(path) == ["1.", "2."] and lists(path) == [1, 1]
    level = officeport.read_document(path).blocks[1].counted
    assert level.values[:2] == (2, None) and level.levels[0] == Level("decimal", "%1.")


def test_a_new_list_starts_where_the_source_jumps(tmp_path):
    nums = ('<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/>'
            '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="7"/></w:lvlOverride></w:num>')
    source = make(tmp_path, item("a") + item("b") + item("c", n=2) + item("d", n=2) + item("e"), nums=nums)
    assert labels(source) == ["1.", "2.", "7.", "8.", "9."]
    for ext in FORMATS:
        officeport.write_document(source, tmp_path / f"o.{ext}")
        assert labels(tmp_path / f"o.{ext}") == ["1.", "2.", "7.", "8.", "9."]
        assert lists(tmp_path / f"o.{ext}")[:3] == [1, 1, 2]


@pytest.mark.parametrize("mark, want", [
    ('<w:rPr><w:color w:val="FF0000"/></w:rPr>', [1, 2, 3]),
    ('<w:rPr><w:szCs w:val="40"/><w:rFonts w:eastAsia="SimSun"/></w:rPr>', [1, 1, 1]),  # nothing of it shows in "2."
], ids=["a red number", "an Arabic size"])
def test_a_label_of_another_look_is_a_list_of_its_own_only_where_it_shows(tmp_path, mark, want):
    source = make(tmp_path, item("a") + item("b", mark=mark) + item("c"))
    officeport.write_document(source, tmp_path / "o.docx")
    raw = member(tmp_path / "o.docx", "word/document.xml")
    assert [int(x) for x in re.findall(r'<w:numId w:val="(\d+)"', raw)] == want
    assert labels(tmp_path / "o.docx") == ["1.", "2.", "3."]
    officeport.write_document(source, tmp_path / "o.odt")  # a list there goes on whatever its style
    content = member(tmp_path / "o.odt", "content.xml")
    assert content.count("text:continue-list=") == 2 and labels(tmp_path / "o.odt") == ["1.", "2.", "3."]


def test_a_text_boxs_and_a_hidden_cells_labels_are_not_counted_with_the_text(tmp_path):
    cell = '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:vMerge{}/></w:tcPr>{}</w:tc>'
    table = ("<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>" + cell.format(' w:val="restart"', item("b"))
             + "</w:tr><w:tr>" + cell.format("", item("c")) + "</w:tr></w:tbl>")
    source = make(tmp_path, item("a") + table + item("d"))
    doc = officeport.read_document(source)
    found = numbering.plan(doc.blocks)
    assert [id(p) in found for p in every_paragraph(doc.blocks)] == [True, True, False, True]


def test_a_label_of_several_characters_is_no_bullet(tmp_path):
    """LibreOffice shows only the first character of a bullet: "(a)" was "(" there."""
    source = make(tmp_path, item("a") + item("b"), [("decimal", "No. 5", 1, "")])
    officeport.write_document(source, tmp_path / "o.docx")
    assert re.findall(r'<w:numFmt w:val="(\w+)"/><w:suff w:val="tab"/><w:lvlText w:val="No. 5"/>',
                      member(tmp_path / "o.docx", "word/numbering.xml")) == ["decimal"]
    officeport.write_document(source, tmp_path / "o.rtf")
    assert "{\\listlevel\\levelnfc0\\levelnfcn0" in (tmp_path / "o.rtf").read_text("ascii")
    bullets = make(tmp_path, item("a"), [("bullet", "-", 1, "")])
    officeport.write_document(bullets, tmp_path / "b.docx")
    assert '<w:numFmt w:val="bullet"/><w:suff w:val="tab"/><w:lvlText w:val="-"/>' in member(tmp_path / "b.docx", "word/numbering.xml")


RTF = ("{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}}{\\*\\listtable{\\list\\listtemplateid1"
       "{\\listlevel\\levelnfc0\\levelstartat1{\\leveltext \\'02\\'00.;}{\\levelnumbers\\'01;}}"
       "{\\listlevel\\levelnfc4\\levelstartat1{\\leveltext \\'04\\'00.\\'01);}{\\levelnumbers\\'01\\'03;}}\\listid9}}"
       "{\\*\\listoverridetable{\\listoverride\\listid9\\listoverridecount0\\ls4}}%s}")


def test_an_rtfs_lists_count_from_the_labels_it_shows(tmp_path):
    line = "\\pard\\plain{\\listtext\\pard\\plain %s\\tab}\\ilvl%d\\ls4 x\\par "
    path = tmp_path / "in.rtf"
    path.write_text(RTF % "".join(line % at for at in ((" 1.", 0), ("1.a)", 1), (" 5.", 0), ("5.b)", 1), ("6.", 0), ("?", 0))), "ascii")
    # LibreOffice puts a space before the number, which no list shows; "?" is no label of this level and stays as it is
    assert labels(path) == ["1.", "1.a)", "5.", "5.b)", "6.", "?"]
    assert lists(path) == [1, 1, 2, 3, 4, None]
    officeport.write_document(path, tmp_path / "o.docx")
    assert labels(tmp_path / "o.docx") == ["1.", "1.a)", "5.", "5.b)", "6.", "?"]


@pytest.mark.parametrize("table", ["{\\*\\listtable{\\list{\\listlevel{\\leveltext", "{\\*\\listtable}}}}", "{\\*\\listtable{\\list\\listid9}}",
                                   "{\\*\\listtable{\\list{\\listlevel\\levelnfc999\\levelstartat-5{\\leveltext\\'99}}\\listid9}}"])
def test_a_broken_list_table_leaves_the_labels(tmp_path, table):
    path = tmp_path / "in.rtf"
    path.write_text("{\\rtf1\\ansi\\pard\\plain{\\listtext 3.\\tab}\\ls4 x\\par " + table + "{\\*\\listoverridetable{\\listoverride\\listid9\\ls4}}}", "ascii")
    try:
        assert labels(path) == ["3."]
    except officeport.OfficeportError:
        pass


def test_reading_a_label_back_into_counters():
    levels = {0: Level("decimal", "%1."), 1: Level("upperRoman", "%1.%2)"), 2: Level("lowerLetter", "%1%3"), 3: Level("decimal", "%1.%2", legal=True)}
    assert counted_as(levels, 0, "28.") == {0: 28}
    assert counted_as(levels, 1, "4.XIV)") == {0: 4, 1: 14}
    assert counted_as(levels, 2, "12ab") == {}  # Word counts aa, bb
    assert counted_as(levels, 2, "12bb") == {0: 12, 2: 28}
    assert counted_as({0: Level("decimalZero", "%1")}, 0, "9") == {} != counted_as({0: Level("decimalZero", "%1")}, 0, "09")
    assert counted_as(levels, 1, "4.XIIII)") == counted_as(levels, 0, "x.") == counted_as(levels, 0, "3") == {}
    assert shown(levels, 1, [4, 14] + [None] * 7) == "4.XIV)"


@pytest.mark.parametrize("levels, level, can", [
    ({0: Level("decimal", "%1.")}, 0, True),
    ({0: Level("decimal", "%1"), 1: Level("lowerLetter", "(%1.%2)")}, 1, True),
    ({0: Level("decimal", "%1"), 1: Level("lowerLetter", "%1-%2")}, 1, False),
    ({0: Level("decimal", "%1"), 1: Level("lowerLetter", "%2.%1")}, 1, False),
    ({0: Level("upperRoman", "%1"), 1: Level("decimal", "%1.%2", legal=True)}, 1, False),
    ({0: Level("decimalZero", "%1")}, 0, False),
    ({0: Level("decimal", "%1"), 1: Level("decimal", "Article %1")}, 1, False),
    ({1: Level("decimal", "%1.%2")}, 1, False),
])
def test_what_an_opendocument_level_can_say(levels, level, can):
    assert sayable(levels, level) is can


def test_a_heading_takes_its_level_from_its_style_and_an_override_its_start(tmp_path):
    raw = RTF.replace("{\\*\\listtable", "{\\stylesheet{\\s2\\outlinelevel1 heading 2;}{\\s3 heading 2;}}{\\*\\listtable").replace(
        "\\listoverridecount0", "\\listoverridecount2{\\lfolevel\\listoverridestartat\\levelstartat3}{\\lfolevel\\listoverridestartat\\levelstartat7}")
    line = "\\pard\\plain%s{\\listtext\\pard\\plain %s\\tab}\\ls4 x\\par "
    path = tmp_path / "in.rtf"
    path.write_text(raw % (line % ("", "3.") + line % ("\\s2", "3.g)") + line % ("\\s2", "3.h)")), "ascii")
    assert labels(path) == ["3.", "3.g)", "3.h)"] and lists(path) == [1, 1, 1]
    assert officeport.read_document(path).blocks[0].counted.levels[1].start == 7


def test_the_plan_never_shows_another_label(tmp_path):
    """Whatever counters a reader hands over, a planned list shows the source's label or the label stays text."""
    from officeport.model import Inline, Paragraph
    levels = {0: Level("decimal", "%1."), 1: Level("decimal", "%1.%2")}
    blocks = []
    for text, level, values in (("1.", 0, (1,)), ("7.", 0, (2,)), ("8.", 0, (8,)), ("8.3", 1, (8, 3)), ("9.4", 1, (8, 4)), ("8.5", 1, (8, 5))):
        p = Paragraph({}, [], {}, Inline("t", text, {}, ("tab", "left")))
        p.counted = Counted("L", level, levels, (*values, *[None] * (9 - len(values))))
        blocks.append(p)
    found = numbering.plan(blocks)
    assert [found[id(p)][0].number if id(p) in found else None for p in blocks] == [1, None, 2, 3, None, 4]
    percent = Paragraph({}, [], {}, Inline("t", "5% 1", {}, ("tab", "left")), counted=Counted(
        "M", 0, {0: Level("decimal", "5% %1")}, (1, *[None] * 8)))
    assert numbering.plan([percent]) == {}  # Word would take its % for a counter's


def styled(tmp_path, body: str, levels: list, language: str = "en-GB", own: str = ""):
    from fixtures import STYLES
    numbering = make(tmp_path, "", levels)
    styles = STYLES.replace("</w:styles>", f'<w:style w:type="paragraph" w:styleId="Label"><w:basedOn w:val="Normal"/><w:pPr>{own}</w:pPr>'
                                           f'<w:rPr><w:lang w:val="{language}"/></w:rPr></w:style></w:styles>')
    return write_docx(tmp_path / "s.docx", body, extra={
        "word/numbering.xml": member(numbering, "word/numbering.xml"), "word/styles.xml": styles})


@pytest.mark.parametrize(("fmt", "want"), [
    ("cardinalText", {1: "One", 12: "Twelve", 21: "Twenty-one", 40: "Forty", 342: "Three hundred forty-two"}),
    ("ordinalText", {1: "First", 3: "Third", 12: "Twelfth", 20: "Twentieth", 21: "Twenty-first", 100: "One hundredth"}),
    ("ordinal", {1: "1st", 2: "2nd", 3: "3rd", 11: "11th", 12: "12th", 21: "21st", 111: "111th", 122: "122nd"}),
    ("dollarText", {1: "one and 00/100", 21: "twenty-one and 00/100"})])
def test_numbers_in_words(tmp_path, fmt, want):
    """ "Appendix One": in English, for a paragraph whose style is in English; other languages keep the digits, and say so."""
    for number, text in want.items():
        levels = [(fmt, "Appendix %1", number, "")]
        line = item("a").replace("<w:pPr>", '<w:pPr><w:pStyle w:val="Label"/>')
        assert labels(styled(tmp_path, line, levels)) == [f"Appendix {text}"]
    german = officeport.read_document(styled(tmp_path, line, levels, "de-DE"))
    assert german.blocks[0].label.text == f"Appendix {number}"
    assert german.unsupported[f"numbering format {fmt}"] == 1
    officeport.write_document(styled(tmp_path, line, levels), tmp_path / "o.odt")
    assert labels(tmp_path / "o.odt") == [f"Appendix {text}"]


@pytest.mark.parametrize(("listed", "direct", "at"), [(True, "", 40), (False, "", 36), (True, '<w:tabs><w:tab w:val="clear" w:pos="800"/></w:tabs>', 36)],
                         ids=["the list has it", "the list has none", "cleared"])
def test_a_styles_stop_for_labels_needs_the_lists(tmp_path, listed, direct, at):
    """An old stop for list labels ("num") in a style counts only where the list's level has one too (67 of Word's lines)."""
    from officeport import layout
    stop = '<w:tabs><w:tab w:val="num" w:pos="800"/></w:tabs>'
    source = styled(tmp_path, "", [("decimal", "%1", 1, "")], own=stop)
    level = '<w:pPr>{}<w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>'.format(stop if listed else "")
    text = re.sub(r"(<w:lvlText [^>]*/>).*?</w:lvl>", lambda m: m[1] + level, member(source, "word/numbering.xml"), count=1, flags=re.DOTALL)
    line = item("text").replace("<w:pPr>", '<w:pPr><w:pStyle w:val="Label"/>').replace("</w:pPr>", direct + "</w:pPr>")
    source = write_docx(tmp_path / "t.docx", line, extra={
        "word/numbering.xml": text, "word/styles.xml": member(source, "word/styles.xml")})
    pages, _engine = layout.layout(officeport.read_document(source))
    assert next(op[1] for op in pages[0]["ops"] if op[0] == "T" and "".join(op[6]) == "text") == pytest.approx(72 + at)


def test_an_old_word_files_deep_level_begins_the_one_above(tmp_path):
    d = DocMake()
    d.tables.update(doc_lists())
    for name, level in (("a", 1), ("b", 0)):
        d.para(name, sprm(0x260A, bytes([level])) + sprm(0x460B, struct.pack("<h", 1)))
    assert labels(d.write(tmp_path / "a.doc")) == ["1.", "2."]
