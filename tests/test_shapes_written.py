"""Shapes, text boxes, groups, WordArt, pictures and charts written into .docx, .odt and .rtf: a Word file with one look in each
place of a grid, written in each format and drawn again, set against how the Word file itself is drawn."""

import io
import re
import zipfile

import numpy as np
import pypdfium2 as pdfium
import pytest
import typeport
from fixtures import para, write_docx
from pptmake import PptMake, sp
from test_m16c import chart_xml

import officeport
from officeport import emfwrite, odp, ppt, pptx, rtf

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
URI = "http://schemas.openxmlformats.org/drawingml/2006/"
WORD = "http://schemas.microsoft.com/office/word/2010/wordprocessing"
W, H = 75, 50


@pytest.fixture(autouse=True, scope="module")
def arial():
    if typeport.find_font("Arial") is None:
        pytest.skip("Arial is not installed")


def picture() -> bytes:
    from PIL import Image, ImageDraw

    im = Image.new("RGB", (60, 40), (250, 220, 60))
    draw = ImageDraw.Draw(im)
    draw.rectangle((0, 0, 24, 16), fill=(200, 30, 30))
    draw.rectangle((40, 24, 59, 39), fill=(30, 90, 200))
    out = io.BytesIO()
    im.save(out, "PNG")
    return out.getvalue()


def solid(rgb: str, alpha: int = 100000) -> str:
    return f'<a:solidFill><a:srgbClr val="{rgb}"><a:alpha val="{alpha}"/></a:srgbClr></a:solidFill>'


def line(rgb: str = "1F3864", w: float = 1.5, more: str = "", cap: str = "flat") -> str:
    return f'<a:ln w="{round(w * 12700)}" cap="{cap}">{solid(rgb)}{more}</a:ln>'


def preset(name: str, **values) -> str:
    guides = "".join(f'<a:gd name="{k}" fmla="val {v}"/>' for k, v in values.items())
    return f'<a:prstGeom prst="{name}"><a:avLst>{guides}</a:avLst></a:prstGeom>'


def gradient(way: str, *stops) -> str:
    return "<a:gradFill><a:gsLst>" + "".join(f'<a:gs pos="{p}"><a:srgbClr val="{c}"/></a:gs>' for p, c in stops) + f"</a:gsLst>{way}</a:gradFill>"


def placed(x: float, y: float, w: float, h: float, xfrm: str) -> str:
    return (f'<a:xfrm {xfrm}><a:off x="{round(x * 12700)}" y="{round(y * 12700)}"/><a:ext cx="{round(w * 12700)}" cy="{round(h * 12700)}"/>'
            "</a:xfrm>")


def shape(geometry: str, fill: str = "<a:noFill/>", ln: str = "<a:ln><a:noFill/></a:ln>", x=0, y=0, w=W, h=H, xfrm="", text="", body="",
          effects="") -> str:
    box = f"<wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx>" if text else ""
    return (f"<wps:wsp><wps:cNvSpPr/><wps:spPr>{placed(x, y, w, h, xfrm)}{geometry}{fill}{ln}{effects}</wps:spPr>{box}"
            f"<wps:bodyPr {body}/></wps:wsp>")


def photo(x=0, y=0, w=W, h=H, xfrm="", crop="", effects="", ln="") -> str:
    return (f'<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId20">'
            f"{effects}</a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{placed(x, y, w, h, xfrm)}"
            f'{preset("rect")}{ln}</pic:spPr></pic:pic>')


def group(*members, xfrm: str = "") -> str:
    return (f'<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm {xfrm}><a:off x="0" y="0"/><a:ext cx="{W * 12700}" cy="{H * 12700}"/>'
            f'<a:chOff x="0" y="0"/><a:chExt cx="{W * 12700}" cy="{H * 12700}"/></a:xfrm></wpg:grpSpPr>{"".join(members)}</wpg:wgp>')


OUTLINE = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100">'
           '<a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:cubicBezTo><a:pt x="0" y="0"/><a:pt x="60" y="0"/><a:pt x="60" y="60"/>'
           '</a:cubicBezTo><a:lnTo><a:pt x="60" y="100"/></a:lnTo><a:close/></a:path><a:path w="100" h="100" fill="none"><a:moveTo>'
           '<a:pt x="70" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="50"/></a:lnTo><a:lnTo><a:pt x="70" y="100"/></a:lnTo></a:path>'
           "</a:pathLst></a:custGeom>")
ROUND = '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>'
CELL = '<w:tc><w:tcPr><w:tcW w:w="600" w:type="dxa"/></w:tcPr>{}</w:tc>'
TABLE = ('<w:tbl><w:tblPr><w:tblW w:w="1200" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="8"/><w:bottom w:val="single" '
         'w:sz="8"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="600"/><w:gridCol w:w="600"/></w:tblGrid><w:tr>'
         + CELL.format(para("ab")) + CELL.format(para("cd")) + "</w:tr></w:tbl><w:p/>")
TURNED = 'rot="1800000"'
LOOKS = {
    "fill and line": shape(preset("rect"), solid("FF0000"), line("0000FF", 3)),
    "dashes": shape(preset("roundRect", adj=30000), ln=line("C00000", 2, '<a:prstDash val="sysDash"/>')),
    "gradient across": shape(preset("rect"), gradient('<a:lin ang="0"/>', (0, "FF0000"), (100000, "FFFF00"))),
    "gradient down": shape(preset("rect"), gradient('<a:lin ang="5400000"/>', (0, "FF0000"), (100000, "0000FF"))),
    "mirrored gradient": shape(preset("rect"), gradient('<a:lin ang="0"/>', (0, "0000FF"), (50000, "FFFFFF"), (100000, "0000FF"))),
    "gradient of four": shape(preset("rect"), gradient('<a:lin ang="0"/>', (0, "0000FF"), (20000, "FFFFFF"), (60000, "00FF00"), (100000, "FF0000"))),
    "gradient round": shape(preset("ellipse"), gradient(ROUND, (0, "FFFFFF"), (100000, "008000"))),
    "picture fill": shape(preset("ellipse"), '<a:blipFill><a:blip r:embed="rId20"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>', line()),
    "see-through": group(shape(preset("rect"), solid("000000"), y=20, h=10), shape(preset("ellipse"), solid("FF0000", 50000))),
    "arrowheads": shape(preset("line"), ln=line("000000", 2, '<a:headEnd type="oval" w="lg" len="lg"/><a:tailEnd type="triangle" w="lg" len="med"/>')),
    "flipped line": shape(preset("line"), ln=line("C00000", 3, '<a:prstDash val="lgDashDot"/>'), xfrm='flipV="1"'),
    "turned arrow": shape(preset("rightArrow", adj1=40000, adj2=60000), solid("4472C4"), line(), xfrm=TURNED),
    "flipped arrow": shape(preset("rightArrow"), solid("4472C4"), line(), xfrm='flipH="1"'),
    "on its side and flipped": shape(preset("bentUpArrow"), solid("4472C4"), line(), xfrm='rot="3600000" flipV="1"'),
    "turned with its text": shape(preset("rect"), solid("FFE699"), line(), xfrm='rot="5400000"', text=para("Turned")),
    "text in the middle": shape(preset("rect"), solid("DDEBF7"), line(), text=para("Centre", ppr='<w:jc w:val="center"/>'), body='anchor="ctr"'),
    "text in an ellipse": shape(preset("ellipse"), solid("E2EFDA"), line(), text=para("Oval"), body='anchor="ctr"'),
    "text in a triangle": shape(preset("triangle"), solid("FFF2CC"), line(), text=para("t"), body='lIns="0" tIns="0" rIns="0" bIns="0"'),
    "text down": shape(preset("rect"), ln=line(), text=para("Down"), body='vert="vert"'),
    "text up": shape(preset("rect"), ln=line(), text=para("Up"), body='vert="vert270"'),
    "one long line": shape(preset("rect"), ln=line(), w=40, text=para("One long line"), body='wrap="none"'),
    "shadow": shape(preset("rect"), solid("FFFFFF"), line(), effects='<a:effectLst><a:outerShdw blurRad="0" dist="63500" dir="2700000">'
                    '<a:srgbClr val="808080"/></a:outerShdw></a:effectLst>'),
    "cropped": photo(crop='<a:srcRect l="20000" t="10000" r="30000" b="25000"/>'),
    "grey": photo(effects="<a:grayscl/>"),
    "two colours": photo(effects='<a:duotone><a:srgbClr val="000080"/><a:srgbClr val="FFFFFF"/></a:duotone>'),
    "framed and flipped": photo(xfrm='flipH="1"', ln=line("FF0000", 3)),
    "turned picture": photo(xfrm=TURNED),
    "pale": photo(effects='<a:alphaModFix amt="40000"/>'),
    "washed out": photo(effects='<a:lum bright="70000" contrast="-70000"/>'),
    "own outline": shape(OUTLINE, solid("70AD47"), line()),
    "group": group(shape(preset("rect"), solid("FFC000"), w=35, h=25), shape(preset("ellipse"), ln=line(), x=30, y=15, w=45, h=35, text=para("i")),
                   shape(preset("line"), ln=line("FF0000", 2), y=50, w=30, h=0)),
    "turned group": group(shape(preset("rect"), solid("FFC000"), w=35, h=25), shape(preset("rightArrow"), solid("4472C4"), x=35, y=25, w=40, h=25),
                          xfrm=TURNED),
    "picture in a group": group(photo(w=40, h=30), shape(preset("rect"), ln=line(), x=40, y=30, w=35, h=20)),
    "chart": f'<c:chart xmlns:c="{URI}chart" r:id="rId21"/>',
    "WordArt": None,
    "level line": shape(preset("line"), ln=line("000000", 2), h=0),
    "upright line": shape(preset("line"), ln=line("000000", 2), w=0),
    "round dots": shape(preset("line"), ln=line("7030A0", 4, '<a:prstDash val="sysDot"/>', "rnd"), h=0),
    "shaded parts": shape(preset("can"), solid("4472C4"), line()),
    "table in a box": shape(preset("rect"), solid("F2F2F2"), line(), text=TABLE, body='lIns="45720" rIns="0"'),
}
NAMES = list(LOOKS)
WORD_ART = ('<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" type="#_x0000_t136" style="position:absolute;margin-left:{}pt;margin-top:'
            '{}pt;width:75pt;height:50pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" fillcolor="#C00000" '
            'stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Arial&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict>')


def kind(xml: str) -> str:
    return URI + {"c:": "chart", "pi": "picture"}[xml[1:3]] if xml[1] in "cp" else WORD + ("Group" if xml[1:4] == "wpg" else "Shape")


def corner(k: int) -> tuple:
    return 60 + k % 5 * 100, 40 + k // 5 * 90


def extent(xml: str) -> str:
    found = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', xml)
    return f'cx="{found[1]}" cy="{found[2]}"' if found else f'cx="{W * 12700}" cy="{H * 12700}"'


def drawing(xml: str, x: float, y: float) -> str:
    return (f'<w:drawing><wp:anchor behindDoc="0"><wp:positionH relativeFrom="page"><wp:posOffset>{x * 12700}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{y * 12700}</wp:posOffset></wp:positionV><wp:extent {extent(xml)}/><wp:wrapNone/>'
            f'<a:graphic><a:graphicData uri="{kind(xml)}">{xml}</a:graphicData></a:graphic></wp:anchor></w:drawing>')


def in_line(xml: str, room: int = 0) -> str:
    sides = " ".join(f'{side}="{room * 12700}"' for side in "ltrb")
    return (f'<w:drawing><wp:inline><wp:extent {extent(xml)}/><wp:effectExtent {sides}/><a:graphic><a:graphicData uri="{kind(xml)}">{xml}'
            "</a:graphicData></a:graphic></wp:inline></w:drawing>")


def document(path, *runs: str):
    """A Word file with a paragraph for each of some runs, and the picture and the chart they may name."""
    section = (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="0" w:footer="0"/></w:sectPr>')
    types = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    rels = "".join(f'<Relationship Id="{i}" Type="{types}{t}" Target="{target}"/>' for i, t, target in (
        ("rId1", "styles", "styles.xml"), ("rId2", "numbering", "numbering.xml"), ("rId3", "settings", "settings.xml"),
        ("rId20", "image", "media/p.png"), ("rId21", "chart", "charts/chart1.xml")))
    write_docx(path, "".join(f"<w:p>{run}</w:p>" for run in runs), section, {
        "word/_rels/document.xml.rels": f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>',
        "word/charts/chart1.xml": chart_xml(), "word/media/p.png": picture()})
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    names = (f'<w:document xmlns:a="{A}" xmlns:pic="{URI}picture" xmlns:wps="{WORD}Shape" xmlns:wpg="{WORD}Group" ')
    parts["word/document.xml"] = parts["word/document.xml"].replace(b"<w:document ", names.encode(), 1)
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def pages(path) -> list:
    out = path.with_name(path.stem + path.suffix[1:] + ".pdf")
    officeport.convert(path, out)
    pdf = pdfium.PdfDocument(out)
    return [np.asarray(page.render(scale=2).to_pil().convert("RGB"), float) for page in pdf]


@pytest.fixture(scope="module")
def written(tmp_path_factory):
    """How the page of looks is drawn, from the Word file and from each file written of it; and what was not written."""
    folder = tmp_path_factory.mktemp("looks")
    runs = [WORD_ART.format(*corner(k)) if xml is None else drawing(xml, *corner(k)) for k, xml in enumerate(LOOKS.values())]
    source = document(folder / "looks.docx", "".join(f"<w:r>{run}</w:r>" for run in runs))
    out, lost = {"source": pages(source)[0]}, {}
    for ext in ("docx", "odt", "rtf"):
        report = officeport.write_document(source, folder / f"out.{ext}")
        lost[ext] = report["not_written"]
        out[ext] = pages(folder / f"out.{ext}")[0]
    return out, lost


def cell(page, k: int):
    x, y = corner(k)
    return page[int((y - 18) * 2):int((y + 70) * 2), int((x - 12) * 2):int((x + 87) * 2)]


@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
@pytest.mark.parametrize("name", NAMES)
def test_a_look_is_drawn_the_same_from_the_written_file(written, name, ext):
    k = NAMES.index(name)
    want, got = cell(written[0]["source"], k), cell(written[0][ext], k)
    drawn = np.abs(want - 255).mean()
    assert drawn > 0.5  # there is something to see
    assert np.abs(want - got).mean() < min(0.6, drawn / 4)


def test_nothing_of_the_looks_is_reported_lost(written):
    assert written[1] == {"docx": {}, "odt": {}, "rtf": {}}


INLINE = [(LOOKS["own outline"], 2), (LOOKS["level line"], 0), (LOOKS["text down"], 2), (LOOKS["group"], 3), (LOOKS["chart"], 0),
          (LOOKS["turned arrow"], 16), (LOOKS["cropped"], 0), (LOOKS["turned picture"], 16)]


@pytest.mark.parametrize("ext", ["docx", "odt", "rtf"])
def test_objects_in_a_line_keep_their_look_and_their_room(tmp_path, ext):
    runs = [f'<w:r><w:t xml:space="preserve">a </w:t></w:r><w:r>{in_line(xml, room)}</w:r><w:r><w:t xml:space="preserve"> b</w:t></w:r>'
            for xml, room in INLINE]
    source = document(tmp_path / "in.docx", *runs)
    assert officeport.write_document(source, tmp_path / f"out.{ext}")["not_written"] == {}
    want, got = pages(source)[0], pages(tmp_path / f"out.{ext}")[0]
    assert np.abs(want - 255).mean() > 3
    assert np.abs(want - got).mean() < 0.1


def part(path, name: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode()


def one(tmp_path, name: str, ext: str):
    path = tmp_path / f"one.{ext}"
    officeport.write_document(document(tmp_path / "in.docx", f"<w:r>{drawing(LOOKS[name], 100, 100)}</w:r>"), path)
    return path


# --- what other programs need to see it ------------------------------------------------------------------------------------

def test_an_odt_frame_with_a_border_has_a_parent_style(tmp_path):
    # LibreOffice leaves out the border of a frame whose style has no parent
    path = one(tmp_path, "table in a box", "odt")
    assert re.search(r'<style:style style:name="Frame"[^>]*style:family="graphic"', part(path, "styles.xml"))
    assert re.search(r'style:parent-style-name="Frame"[^>]*><style:graphic-properties[^>]*fo:border="1.5pt solid', part(path, "content.xml"))


def test_an_odt_box_of_plain_text_is_a_shape_with_its_way_of_writing(tmp_path):
    xml = part(one(tmp_path, "text up", "odt"), "content.xml")
    assert "<draw:custom-shape" in xml and "<draw:text-box" not in xml
    assert 'style:writing-mode="tb-lr"' in xml and 'loext:writing-mode="bt-lr"' in xml


def test_an_odt_shapes_shaded_parts_and_dots(tmp_path):
    assert re.search(r'drawooo:enhanced-path="[^"]* [HIJK] ', part(one(tmp_path, "shaded parts", "odt"), "content.xml"))
    dots = part(one(tmp_path, "round dots", "odt"), "styles.xml") + part(tmp_path / "one.odt", "content.xml")
    # ODF adds a round end to a dash where DrawingML counts it in: next to no dash, and a gap one line longer
    assert re.search(r'draw:dots1-length="[01]%"[^>]*draw:distance="(199|200)%"', dots) and 'svg:stroke-linecap="round"' in dots


def test_an_rtf_gradient_and_outline_and_the_place_of_a_turned_shape(tmp_path):
    raw = one(tmp_path, "gradient across", "rtf").read_text("latin-1")
    assert r"{\sp{\sn fillType}{\sv 7}}" in raw and r"{\sp{\sn fillFocus}{\sv 100}}" in raw
    assert r"{\sp{\sn fillColor}{\sv 255}}" in raw and r"{\sp{\sn fillBackColor}{\sv 65535}}" in raw
    raw = one(tmp_path, "own outline", "rtf").read_text("latin-1")
    assert re.search(r"pSegmentInfo\}\{\\sv 2;\d+;16384;8193;1;24577;32768;16384;1;1;43520;32768\}", raw)
    raw = one(tmp_path, "on its side and flipped", "rtf").read_text("latin-1")
    # 75 by 50 at (100, 100), turned by 60 degrees: placed by a box 50 by 75 round the same middle
    assert re.search(r"\\shpleft2250\\shptop1750\\shpright3250\\shpbottom3250\b", raw)


def test_a_shape_in_a_line_of_an_rtf_stands_over_a_picture_that_keeps_its_room(tmp_path):
    source = document(tmp_path / "in.docx", f"<w:r>{in_line(LOOKS['flipped arrow'], 4)}</w:r>")
    officeport.write_document(source, tmp_path / "o.rtf")
    raw = (tmp_path / "o.rtf").read_text("latin-1")
    assert r"{\sp{\sn fPseudoInline}{\sv 1}}" in raw and r"\picwgoal1660\pichgoal1160" in raw  # 75 + 2 * 4 by 50 + 2 * 4
    items = rtf.read(tmp_path / "o.rtf").blocks[0].items
    assert [i.kind for i in items] == ["img"] and (items[0].data.width, items[0].data.height) == (83.0, 58.0)
    alone = raw.replace(re.search(r"\{\\pict.*?\}", raw, re.DOTALL)[0], "")  # without the picture it is still there, in its own room
    (tmp_path / "p.rtf").write_text(alone, "latin-1")
    items = rtf.read(tmp_path / "p.rtf").blocks[0].items
    assert [i.kind for i in items] == ["img"] and items[0].data.chart


# --- reading ------------------------------------------------------------------------------------------------------------------

@pytest.mark.parametrize(("focus", "expected"), [
    (1.0, [(0, "a"), (1, "b")]), (0.0, [(0, "b"), (1, "a")]), (0.5, [(0, "a"), (0.5, "b"), (1, "a")]),
    (-0.5, [(0, "b"), (0.5, "a"), (1, "b")]), (-1.0, [(0, "b"), (1, "a")])])
def test_a_gradients_focus_is_where_its_second_colour_stands(focus, expected):
    assert ppt.along([(0.0, "a"), (1.0, "b")], focus) == expected


def test_a_gradient_of_an_old_presentation_runs_from_its_first_colour(tmp_path):
    # as PowerPoint draws one of type 7 at 90 degrees with focus 100: the fill colour at the left
    props = {0x0180: 7, 0x0181: 0x0000FF, 0x0183: 0xFF0000, 0x018B: 90 << 16, 0x018C: 100, 0x01BF: 0x100010, 0x01FF: 0x80000}
    path = tmp_path / "a.ppt"
    deck = PptMake()
    deck.slide([sp(1, (0, 0, 5760, 4320), props)])
    deck.write(path)
    page = pages(path)[0]
    left, right = page[page.shape[0] // 2, 10], page[page.shape[0] // 2, -10]
    assert left[0] > 240 and left[2] < 15 and right[2] > 240 and right[0] < 15


def test_an_rtf_picture_is_cropped_and_a_shapes_last_paragraph_keeps_its_look(tmp_path):
    data = picture().hex()
    path = tmp_path / "a.rtf"
    path.write_text(r"{\rtf1\ansi{\pict\pngblip\picw60\pich40\picwgoal1200\pichgoal800\piccropl360\piccropr120\piccropb480 " + data + r"}\par"
                    r"{\shp{\*\shpinst\shpleft0\shptop0\shpright2000\shpbottom1000{\sp{\sn shapeType}{\sv 202}}{\shptxt \pard\qc middle}}}\par}")
    first, second = rtf.read(path).blocks[:2]
    shown = first.items[0].data
    assert (shown.width, shown.height) == (36.0, 16.0)
    assert pptx._crop(shown.chart.sp.find(f"{pptx.P}blipFill")) == pytest.approx((0.3, 0.0, 0.1, 0.6), abs=1e-4)
    assert second.items[0].data.blocks[0].pp["jc"] == "center"


def test_the_ways_of_writing_a_shapes_text():
    assert [odp.text_way({"style:writing-mode": v}) for v in ("tb-rl", "tb", "tb-lr", "bt-lr", "lr-tb")] == [90, 90, 270, 270, 0]
    assert odp.text_way({"style:writing-mode": "tb-rl", "loext:writing-mode": "bt-lr"}) == 270


def test_a_charts_metafile_is_whole_and_holds_its_text():
    from bookport import metafile

    from officeport import chart, fonts

    what = chart.Chart(kind="col", title="Sales", series=[chart.Series("A", ["x", "y"], [1.0, 2.0], "FF0000")])
    data = emfwrite.chart(what, 200.0, 100.0, fonts.FontBook())
    at, kinds = 0, []
    while at < len(data):
        kind_, size = (int.from_bytes(data[at + k:at + k + 4], "little") for k in (0, 4))
        assert size >= 8 and size % 4 == 0
        kinds.append(kind_)
        at += size
    assert at == len(data) == int.from_bytes(data[48:52], "little") and kinds[0] == 1 and kinds[-1] == 14
    assert len(kinds) == int.from_bytes(data[52:56], "little")
    notes: list = []
    pdf = pdfium.PdfDocument(metafile.to_pdf(data, notes=notes))
    assert notes == [] and [round(v) for v in pdf[0].get_size()] == [200, 100]
    assert "Sales" in pdf[0].get_textpage().get_text_bounded()
    assert (255, 0, 0) in pdf[0].render(scale=1).to_pil().convert("RGB").get_flattened_data()


def test_a_chart_written_into_a_word_file_keeps_its_labels_and_colours(tmp_path):
    xml = part(one(tmp_path, "chart", "docx"), "word/charts/chart1.xml")
    assert re.search(r'<c:dLbls>.*<c:showVal val="1"', xml, re.DOTALL)
    assert re.search(r'<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="868686"', xml)


def test_round_dots_stay_apart_and_a_dash_of_its_own_is_written(tmp_path):
    # dots of 4 pt, 4 pt apart: DrawingML counts the round ends in the dash
    source = document(tmp_path / "in.docx", f"<w:r>{drawing(LOOKS['round dots'], 100, 100)}</w:r>")
    row = pages(source)[0][200, 200:300, 1] < 250
    assert 5 <= np.count_nonzero(np.diff(row.astype(int)) == 1) <= 7 and 0.35 < row.mean() < 0.65
    own = shape(preset("line"), ln=line("000000", 4, '<a:custDash><a:ds d="500000" sp="150000"/></a:custDash>'), h=0)
    officeport.write_document(document(tmp_path / "in.docx", f"<w:r>{drawing(own, 100, 100)}</w:r>"), tmp_path / "o.docx")
    assert '<a:ds d="500000" sp="150000"/>' in part(tmp_path / "o.docx", "word/document.xml")


def test_a_shape_of_an_old_presentation_casts_its_shadow(tmp_path):
    props = {0x0181: 0x0000FF, 0x01BF: 0x100010, 0x01FF: 0x80000, 0x0201: 0xFF0000, 0x0205: 254000, 0x0206: 127000, 0x023F: 0x20002}
    path = tmp_path / "a.ppt"
    deck = PptMake()
    deck.slide([sp(1, (800, 800, 1600, 1600), props)])  # 100 pt square at (100, 100), its shadow 20 to the right and 10 down
    deck.write(path)
    page = pages(path)[0]
    assert [tuple(page[round(y * 2), round(x * 2)]) for x, y in ((150, 150), (210, 150), (150, 205), (210, 105), (105, 205))] == [
        (255, 0, 0), (0, 0, 255), (0, 0, 255), (255, 255, 255), (255, 255, 255)]


def test_a_plain_picture_in_a_line_takes_its_size_and_no_more(tmp_path):
    """Word's files name a "room" for every picture; its own PDFs give it only to pictures with a look of their own."""
    def below(xml: str) -> float:
        source = document(tmp_path / "in.docx", f"<w:r>{in_line(xml, 10)}</w:r>", "<w:r><w:t>below</w:t></w:r>")
        officeport.convert(source, tmp_path / "o.pdf")
        page = pdfium.PdfDocument(tmp_path / "o.pdf")[0].get_textpage()
        assert page.count_rects() == 1
        return page.get_rect(0)[1]

    plain, cropped = below(photo()), below(photo(crop='<a:srcRect l="20000" t="10000" r="30000" b="25000"/>'))
    assert plain - cropped == pytest.approx(20, abs=0.1)
