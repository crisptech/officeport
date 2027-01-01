"""Writing presentations as PowerPoint presentations (officeport.pptxwrite, M16 16o): one test per writer rule, on
decks built in code (deckmake for .pptx, test_odp's builder for .odp), and one per structural check, each check shown
failing on a package broken in that one way. benchmarks/pptxwrite_mutants.py takes each writer rule out in turn."""

from __future__ import annotations

import base64
import io
import posixpath
import re
import zipfile
from xml.etree import ElementTree as ET

import pytest
from deckmake import OD, deck, para, sp
from test_odp import box, chart_object, gstyle, page, write_odp

import officeport
from officeport import pptxwrite

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEklEQVR4nGP4z8DAwMDAxAAAAB8ABOHX2fQAAAAASUVORK5CYII=")
IMG = f'<Relationship Id="rId5" Type="{OD}/image" Target="../media/image1.png"/>'


def pic(rid: str = "rId5", sid: int = 9) -> str:
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>'
            f'<a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" '
            'y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '</p:pic>')


def write(tmp_path, *args, **kwargs):
    src = deck(tmp_path / "in.pptx", *args, **kwargs)
    return written(tmp_path, src)


def written(tmp_path, src):
    out = tmp_path / "out.pptx"
    report = officeport.write_slides(src, out)
    assert pptxwrite.check(out) == []
    return report, zipfile.ZipFile(out)


def xml(z, name):
    return ET.fromstring(z.read(name))


def slide(z, k=1):
    return xml(z, f"ppt/slides/slide{k}.xml")


def rels(z, name) -> dict:
    folder, base = name.rsplit("/", 1)
    root = xml(z, f"{folder}/_rels/{base}.rels")
    return {r.get("Id"): (r.get("Type").rsplit("/", 1)[-1], r.get("Target"), r.get("TargetMode"))
            for r in root}


def odp_deck(tmp_path, pages: str, **kw):
    return write_odp(tmp_path / "in.odp", pages, **kw)


# --- the package ---------------------------------------------------------------------------------------------------

def test_the_package_names_every_part_and_reaches_it(tmp_path):
    _r, z = write(tmp_path, [sp("t", 10, 10, 200, 50, para("Hello")), sp("u", 10, 80, 200, 50, para("Two"))])
    names = set(z.namelist())
    for part in ("[Content_Types].xml", "_rels/.rels", "docProps/core.xml", "docProps/app.xml", "ppt/presentation.xml",
                 "ppt/slides/slide1.xml", "ppt/slideLayouts/slideLayout1.xml", "ppt/slideMasters/slideMaster1.xml",
                 "ppt/theme/theme1.xml", "ppt/presProps.xml", "ppt/viewProps.xml", "ppt/tableStyles.xml"):
        assert part in names, part
    ct = z.read("[Content_Types].xml").decode()
    assert 'PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"' in ct
    assert 'PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"' in ct


def test_ids_slides_from_256_masters_and_layouts_from_2147483648(tmp_path):
    _r, z = write(tmp_path, [sp("a", 1, 1, 5, 5, para("x")), sp("b", 1, 1, 5, 5, para("y"))], size=(960, 540))
    pres = xml(z, "ppt/presentation.xml")
    assert [int(s.get("id")) for s in pres.iter(P + "sldId")] == [256, 257]
    big = [int(x.get("id")) for x in pres.iter(P + "sldMasterId")]
    big += [int(x.get("id")) for x in xml(z, "ppt/slideMasters/slideMaster1.xml").iter(P + "sldLayoutId")]
    assert all(v >= 2147483648 for v in big) and len(set(big)) == len(big) == 2
    assert pres.find(P + "sldSz").get("cx") == str(960 * 12700) and pres.find(P + "notesSz") is not None


def test_shape_ids_are_made_unique_per_slide(tmp_path):
    # deckmake gives every shape id 9
    _r, z = write(tmp_path, [sp("a", 1, 1, 5, 5, para("x")) + sp("b", 1, 1, 5, 5, para("y"))])
    ids = [c.get("id") for c in slide(z).iter(P + "cNvPr")]
    assert len(ids) == 3 and len(set(ids)) == 3 and ids[0] == "1"


def test_children_go_in_the_schemas_order(tmp_path):
    # ln before the fill, lstStyle before bodyPr: both put right
    shape = ('<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:ln w="12700"/>'
             '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
             '<a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm></p:spPr><p:txBody><a:lstStyle/>'
             '<a:bodyPr/><a:p><a:endParaRPr lang="en-US"/><a:r><a:t>Hi</a:t></a:r></a:p></p:txBody></p:sp>')
    _r, z = write(tmp_path, [shape])
    s = slide(z).find(f".//{P}sp")
    assert [c.tag.split("}")[1] for c in s.find(P + "spPr")] == ["xfrm", "prstGeom", "solidFill", "ln"]
    assert [c.tag.split("}")[1] for c in s.find(P + "txBody")] == ["bodyPr", "lstStyle", "p"]
    assert [c.tag.split("}")[1] for c in s.find(f"{P}txBody/{A}p")] == ["r", "endParaRPr"]


def test_markup_compatibility_takes_the_fallback_and_extensions_go(tmp_path):
    mc = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
          '<mc:Choice Requires="x">' + sp("choice", 1, 1, 5, 5, para("Choice text")) + '</mc:Choice><mc:Fallback>'
          + sp("fallback", 1, 1, 5, 5, para("Fallback text")) + '</mc:Fallback></mc:AlternateContent>')
    ext = sp("e", 1, 1, 5, 5, para("x"), sppr='<a:solidFill><a:srgbClr val="FF0000"><z:q xmlns:z="urn:z"/></a:srgbClr>'
             '</a:solidFill><a:extLst><a:ext uri="{X}"><q xmlns="urn:x"/></a:ext></a:extLst>')
    ext = ext.replace('<p:nvPr>', '<p:nvPr><p:custDataLst/>').replace('name="e"', 'name="e" xmlns:w="urn:w" w:own="1"')
    report, z = write(tmp_path, [mc + ext])
    text = z.read("ppt/slides/slide1.xml").decode()
    assert "Fallback text" in text and "Choice text" not in text and "AlternateContent" not in text
    assert "extLst" not in text and "urn:x" not in text and "urn:z" not in text and "urn:w" not in text
    assert "custDataLst" not in text and report["not_written"]["elements out of place (custDataLst in nvPr)"] == 1


def test_decimals_become_whole_numbers_in_range(tmp_path):
    shape = sp("s", 1, 1, 5, 5, para("x", rpr='sz="1800.6"'), sppr='<a:ln w="-5"/>').replace(
        f'cx="{5 * 12700}"', 'cx="-30.5"')
    _r, z = write(tmp_path, [shape])
    s = slide(z)
    assert s.find(f".//{A}rPr").get("sz") == "1801"
    assert s.find(f".//{A}ext").get("cx") == "0"
    assert s.find(f".//{A}ln").get("w") == "0"


def test_required_pieces_are_made(tmp_path):
    bare = ('<p:sp><p:spPr/><p:txBody><a:bodyPr/></p:txBody></p:sp>'
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="t"/><p:cNvGraphicFramePr/><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid>'
            '<a:gridCol/></a:tblGrid><a:tr><a:tc/></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
            '<p:sp><p:nvSpPr><p:cNvPr id="8" name="g"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:gradFill>'
            '<a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs></a:gsLst></a:gradFill></p:spPr></p:sp>')
    _r, z = write(tmp_path, [bare])
    s = slide(z)
    first = s.find(f".//{P}sp")
    assert first.find(f"{P}nvSpPr/{P}cNvPr") is not None and first.find(f"{P}txBody/{A}p") is not None
    tc = s.find(f".//{A}tc")
    assert tc.find(f"{A}txBody/{A}bodyPr") is not None and tc.find(f"{A}txBody/{A}p") is not None
    assert s.find(f".//{A}tr").get("h") == "0" and s.find(f".//{A}gridCol").get("w") == "0"
    assert [g.get("pos") for g in s.iter(A + "gs")] == ["0", "100000"]


def test_a_group_without_a_transform_gets_one_in_the_slides_space(tmp_path):
    grp = ('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
           + sp("a", 10, 20, 30, 40, para("x")) + sp("b", 50, 60, 10, 10, para("y")) + '</p:grpSp>')
    _r, z = write(tmp_path, [grp])
    xf = slide(z).find(f".//{P}grpSp/{P}grpSpPr/{A}xfrm")
    get = {c.tag.split("}")[1]: dict(c.attrib) for c in xf}
    assert get["off"] == get["chOff"] == {"x": str(10 * 12700), "y": str(20 * 12700)}
    assert get["ext"] == get["chExt"] == {"cx": str(50 * 12700), "cy": str(50 * 12700)}


def test_connections_follow_the_new_ids(tmp_path):
    cxn = ('<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="40" name="c"/><p:cNvCxnSpPr><a:stCxn id="30" idx="0"/>'
           '<a:endCxn id="99" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:prstGeom prst="line">'
           '<a:avLst/></a:prstGeom></p:spPr></p:cxnSp>')
    shape = sp("a", 1, 1, 5, 5, para("x")).replace('id="9"', 'id="30"')
    _r, z = write(tmp_path, [shape + cxn])
    s = slide(z)
    new = s.find(f".//{P}sp/{P}nvSpPr/{P}cNvPr").get("id")
    assert s.find(f".//{A}stCxn").get("id") == new
    assert s.find(f".//{A}endCxn") is None  # a shape that isn't there


def test_animations_go_and_are_counted(tmp_path):
    src = deck(tmp_path / "in.pptx", [sp("a", 1, 1, 5, 5, para("x"))])
    raw = zipfile.ZipFile(src)
    parts = {n: raw.read(n) for n in raw.namelist()}
    raw.close()
    parts["ppt/slides/slide1.xml"] = parts["ppt/slides/slide1.xml"].replace(
        b"</p:cSld>", b'</p:cSld><p:timing><p:tnLst><p:par><p:cTn id="1"/></p:par></p:tnLst></p:timing>')
    with zipfile.ZipFile(src, "w") as z:
        for n, d in parts.items():
            z.writestr(n, d)
    report, z = written(tmp_path, src)
    assert b"timing" not in z.read("ppt/slides/slide1.xml") and report["not_written"]["animations"] == 1


# --- pictures, links, tables, charts, notes ------------------------------------------------------------------------

def test_pictures_are_media_parts_written_once(tmp_path):
    # the same picture twice on a slide and once more on another
    report, z = write(tmp_path, [pic() + pic(sid=10), pic()], parts={"ppt/media/image1.png": PNG}, slide_rels=[IMG, IMG])
    media = [n for n in z.namelist() if n.startswith("ppt/media/")]
    assert media == ["ppt/media/image1.png"] and z.read(media[0]) == PNG and report["pictures"] == 1
    r = rels(z, "ppt/slides/slide1.xml")
    embeds = {b.get(R + "embed") for b in slide(z).iter(A + "blip")}
    assert all(r[e][:2] == ("image", "../media/image1.png") for e in embeds)
    assert '<Default Extension="png" ContentType="image/png"/>' in z.read("[Content_Types].xml").decode()


def test_a_picture_whose_part_is_missing_goes(tmp_path):
    report, z = write(tmp_path, [pic() + sp("a", 1, 1, 5, 5, para("x"))], slide_rels=[IMG])
    assert slide(z).find(f".//{P}pic") is None and report["not_written"]["pictures missing from the file"] == 1


def test_a_web_link_stays_an_external_relationship(tmp_path):
    body = '<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId7"/></a:rPr><a:t>x</a:t></a:r></a:p>'
    link = f'<Relationship Id="rId7" Type="{OD}/hyperlink" Target="https://example.org/a?b=1&amp;c=2" TargetMode="External"/>'
    _r, z = write(tmp_path, [sp("a", 1, 1, 50, 50, body)], slide_rels=[link])
    h = slide(z).find(f".//{A}hlinkClick")
    assert rels(z, "ppt/slides/slide1.xml")[h.get(R + "id")] == ("hyperlink", "https://example.org/a?b=1&c=2", "External")


def test_hidden_slides_and_shapes_stay_hidden(tmp_path):
    _r, z = write(tmp_path, [sp("a", 1, 1, 5, 5, para("x"), hidden=True)], slide_attrs=['show="0"'])
    s = slide(z)
    assert s.get("show") == "0" and s.find(f".//{P}cNvPr[@name='a']").get("hidden") == "1"


def test_a_table_stays_a_table(tmp_path):
    tbl = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="t"/><p:cNvGraphicFramePr/><p:nvPr/>'
           '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="254000"/></p:xfrm><a:graphic>'
           '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>'
           '<a:gridCol w="635000"/><a:gridCol w="635000"/></a:tblGrid><a:tr h="254000"><a:tc><a:txBody><a:bodyPr/>'
           '<a:p><a:r><a:t>A1</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>B1</a:t>'
           '</a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>')
    _r, z = write(tmp_path, [tbl])
    t = slide(z).find(f".//{A}tbl")
    assert [x.text for x in t.iter(A + "t")] == ["A1", "B1"] and len(t.findall(f"{A}tblGrid/{A}gridCol")) == 2


def test_an_odp_deck_gets_a_theme_master_layout_and_its_shapes(tmp_path):
    src = odp_deck(tmp_path, page(box("<text:p>Hello odp</text:p>")) + page(box("<text:p>Second</text:p>")))
    report, z = written(tmp_path, src)
    assert report["slides"] == 2
    theme = xml(z, "ppt/theme/theme1.xml")
    assert theme.find(f"{A}themeElements/{A}clrScheme/{A}accent1/{A}srgbClr") is not None
    assert len(theme.find(f"{A}themeElements/{A}fmtScheme/{A}fillStyleLst")) >= 3
    assert "".join(t.text for t in slide(z, 2).iter(A + "t")) == "Second"
    assert xml(z, "ppt/presentation.xml").find(P + "sldSz").get("cx") == str(round(25.4 / 2.54 * 72) * 12700)


def test_odp_notes_become_a_notes_slide(tmp_path):
    notes = ('<presentation:notes><draw:page-thumbnail presentation:class="page"/><draw:frame presentation:class="notes" '
             'svg:x="1cm" svg:y="1cm" svg:width="10cm" svg:height="10cm"><draw:text-box><text:p>Say this first</text:p>'
             '<text:p>then that</text:p></draw:text-box></draw:frame></presentation:notes>')
    src = odp_deck(tmp_path, page(box("<text:p>Slide</text:p>") + notes))
    _r, z = written(tmp_path, src)
    r = rels(z, "ppt/slides/slide1.xml")
    target = next(t for kind, t, _m in r.values() if kind == "notesSlide")
    n = xml(z, posixpath.normpath("ppt/slides/" + target))
    assert [("".join(t.text or "" for t in p.iter(A + "t"))) for p in n.iter(A + "p")] == ["Say this first", "then that"]
    assert xml(z, "ppt/presentation.xml").find(f"{P}notesMasterIdLst/{P}notesMasterId") is not None


def test_an_odps_shrink_is_kept_as_the_font_scale_officeport_chose(tmp_path):
    shrink = gstyle("gr1", 'style:shrink-to-fit="true" fo:padding-top="0pt" fo:padding-bottom="0pt"')
    text = "".join(f"<text:p>Line {k}</text:p>" for k in range(8))
    src = odp_deck(tmp_path, page(box(text, style="gr1", h="100pt")), auto=shrink)
    _r, z = written(tmp_path, src)
    fit = slide(z).find(f".//{A}normAutofit")
    assert fit is not None and 0 < int(fit.get("fontScale")) < 100000
    assert "odpShrink" not in z.read("ppt/slides/slide1.xml").decode()
    # drawn back, the text is as small as the .odp's
    a = officeport.convert(src, tmp_path / "a.pdf")
    b = officeport.convert(tmp_path / "out.pptx", tmp_path / "b.pdf")
    assert a["pages"] == b["pages"] == 1


def test_an_odp_chart_object_becomes_a_chart_part_with_its_values(tmp_path):
    frame = ('<draw:frame svg:x="0pt" svg:y="0pt" svg:width="400pt" svg:height="300pt"><draw:object xlink:href="./Object 1"/>'
             '<draw:image xlink:href="./ObjectReplacements/Object 1"/></draw:frame>')
    src = odp_deck(tmp_path, page(frame), pictures={"Object 1/content.xml": chart_object(),
                                                    "ObjectReplacements/Object 1": b"VCLMTF"})
    report, z = written(tmp_path, src)
    assert report["charts"] == 1
    ch = xml(z, "ppt/charts/chart1.xml")
    assert ch.find(f".//{C}barChart") is not None and len(ch.findall(f".//{C}ser")) == 2
    assert [v.text for v in ch.findall(f".//{C}ser/{C}cat//{C}v")][:2] == ["Qa", "Qb"]
    assert [float(v.text) for v in ch.findall(f".//{C}ser/{C}val//{C}v")] == [1.0, 2.0, 3.0, 2.0]
    assert ch.find(f".//{C}catAx/{C}txPr//{A}defRPr").get("sz") == "900"  # the axis text's size
    assert ch.find(f".//{C}ser/{C}spPr//{A}srgbClr").get("val") == "AA0000"  # the series' colour
    gf = slide(z).find(f".//{P}graphicFrame")
    assert rels(z, "ppt/slides/slide1.xml")[gf.find(f".//{C}chart").get(R + "id")][0] == "chart"


def test_a_pptx_chart_part_is_kept_without_its_workbook(tmp_path):
    chart = (b'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
             b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:plotArea>'
             b'<c:layout/></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>')
    frame = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="c"/><p:cNvGraphicFramePr/><p:nvPr/>'
             '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic>'
             '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart '
             'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId6"/></a:graphicData></a:graphic>'
             '</p:graphicFrame>')
    _r, z = write(tmp_path, [frame], parts={"ppt/charts/chart9.xml": chart},
                  slide_rels=[f'<Relationship Id="rId6" Type="{OD}/chart" Target="../charts/chart9.xml"/>'])
    assert b"externalData" not in z.read("ppt/charts/chart1.xml")


# --- the checker: each rule fails on a package broken that one way -------------------------------------------------

@pytest.fixture
def good(tmp_path):
    _r, z = write(tmp_path, [sp("a", 1, 1, 5, 5, para("x")) + pic()], parts={"ppt/media/image1.png": PNG},
                  slide_rels=[IMG])
    return {n: z.read(n) for n in z.namelist()}


def broken(parts: dict, name: str, old: bytes | None = None, new: bytes = b"", drop: bool = False, add=None) -> list:
    parts = dict(parts)
    if drop:
        parts.pop(name)
    elif old is not None:
        assert old in parts[name], old
        parts[name] = parts[name].replace(old, new, 1)
    if add:
        parts.update(add)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return pptxwrite.check(buf.getvalue())


def test_the_checker_passes_the_good_one(good):
    assert broken(good, "ppt/presProps.xml", b"", b"") == []


@pytest.mark.parametrize("name,old,new,expect", [
    ("[Content_Types].xml", b'<Default Extension="png" ContentType="image/png"/>', b"", "no content type"),
    ("[Content_Types].xml", b"</Types>", b'<Override PartName="/ppt/x.xml" ContentType="application/xml"/></Types>',
     "content type for a missing part"),
    ("ppt/slides/_rels/slide1.xml.rels", b'Target="../media/image1.png"', b'Target="../media/nothing.png"',
     "reaches a missing part"),
    ("ppt/presentation.xml", b'id="256"', b'id="255"', "slide id 255 out of range"),
    ("ppt/slides/slide1.xml", b'id="3"', b'id="2"', "shape id 2 used 2 times"),
    ("ppt/slides/slide1.xml", b'r:embed="rId', b'r:embed="xx', "is no relationship of the part"),
    ("ppt/slideMasters/slideMaster1.xml", b"<p:sldLayoutIdLst>", b"<p:sldLayoutIdLst><p:sldLayoutId id=\"5\"/>",
     "master or layout id 5 out of range"),
    ("[Content_Types].xml", b"presentationml.slide+xml", b"presentationml.slideLayout+xml",
     "content type is not the slide one"),
])
def test_the_checker_catches(good, name, old, new, expect):
    bad = broken(good, name, old, new)
    assert any(expect in b for b in bad), bad


def test_the_checker_catches_order_missing_pieces_and_unreached_parts(good):
    s = good["ppt/slides/slide1.xml"]
    assert any("sp without spPr" in b for b in broken(good, "ppt/slides/slide1.xml", s,
                                                         re.sub(rb"<p:spPr>.*?</p:spPr>", b"", s, count=1)))
    s = good["ppt/slides/slide1.xml"]
    i, j = s.index(b"<a:xfrm>"), s.index(b"</a:xfrm>") + len(b"</a:xfrm>")
    xf = s[i:j]
    moved = s[:i] + s[j:]
    moved = moved.replace(b"</p:spPr>", xf + b"</p:spPr>", 1)
    assert any("out of order" in b for b in broken(good, "ppt/slides/slide1.xml", s, moved))
    assert any("not reached" in b for b in broken(good, "x", add={"ppt/media/image9.png": PNG}))
    assert any("no slideLayout relationship" in b for b in broken(
        good, "ppt/slides/_rels/slide1.xml.rels", b"slideLayout\"", b"slideLayoutX\""))
    assert broken(good, "ppt/presentation.xml", drop=True)[0].startswith("content type for a missing part")


def test_an_svg_picture_keeps_its_svg_beside_the_bitmap(tmp_path):
    svg = b'<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><text x="1" y="9">Hi</text></svg>'
    blip = ('<a:blip r:embed="rId5"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip '
            'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId6"/></a:ext>'
            '<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><q xmlns="urn:x"/></a:ext></a:extLst></a:blip>')
    shape = pic().replace('<a:blip r:embed="rId5"/>', blip)
    _r, z = write(tmp_path, [shape], parts={"ppt/media/image1.png": PNG, "ppt/media/image2.svg": svg},
                  slide_rels=[IMG + f'<Relationship Id="rId6" Type="{OD}/image" Target="../media/image2.svg"/>'])
    b = slide(z).find(f".//{A}blip")
    exts = b.findall(f"{A}extLst/{A}ext")
    assert [e.get("uri") for e in exts] == ["{96DAC541-7B7A-43D3-8B79-37D633B846F1}"]
    svg_rid = exts[0][0].get(R + "embed")
    r = rels(z, "ppt/slides/slide1.xml")
    assert r[svg_rid][1].endswith(".svg") and r[b.get(R + "embed")][1].endswith(".png")
    assert '<Default Extension="svg" ContentType="image/svg+xml"/>' in z.read("[Content_Types].xml").decode()
