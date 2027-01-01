"""A workbook with drawings over its cells, written by hand for the tests: pictures (cropped, turned, mirrored), a
chart, a text box, shapes, a line, a group and a hidden object."""

import io
import struct
import zipfile
import zlib

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      f'xmlns:r="{R}" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"')


def png(w=40, h=20, rgb=(200, 30, 30)) -> bytes:
    """Left half the colour, right half blue, so that crops, turns and mirrors can be seen."""
    row = b"\0" + bytes(rgb) * (w // 2) + bytes((30, 60, 200)) * (w - w // 2)

    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(row * h)) + chunk(b"IEND", b""))


def mark(tag, col, row, co=0, ro=0):
    return f"<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{co}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{ro}</xdr:rowOff></xdr:{tag}>"


def two(start, end, made):
    return f"<xdr:twoCellAnchor>{mark('from', *start)}{mark('to', *end)}{made}<xdr:clientData/></xdr:twoCellAnchor>"


def pic(n, rid="rId1", rot=0, crop="", flip="", link="", hidden=""):
    hlink = f'<a:hlinkClick r:id="{link}"/>' if link else ""
    rect = f"<a:srcRect {crop}/>" if crop else ""
    turn = f' rot="{rot * 60000}"' if rot else ""
    return (f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{n}" name="p{n}"{hidden}>{hlink}</xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip r:embed="{rid}"/>{rect}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm{turn}{flip}><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>')


def shape(n, preset="rect", fill="00AA44", line="112233", text="", rot=0, xfrm="", size=(1270000, 635000), box=False):
    paint = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    turn = f' rot="{rot * 60000}"' if rot else ""
    body = (f'<xdr:txBody><a:bodyPr anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1400" b="1"><a:solidFill>'
            f'<a:srgbClr val="000080"/></a:solidFill></a:rPr><a:t>{text}</a:t></a:r></a:p></xdr:txBody>') if text else ""
    written = ' txBox="1"' if box else ""
    return (f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{n}" name="s{n}"/><xdr:cNvSpPr{written}/></xdr:nvSpPr>'
            f'<xdr:spPr><a:xfrm{turn}{xfrm}><a:off x="0" y="0"/><a:ext cx="{size[0]}" cy="{size[1]}"/></a:xfrm>'
            f'<a:prstGeom prst="{preset}"><a:avLst/></a:prstGeom>{paint}<a:ln w="19050"><a:solidFill><a:srgbClr val="{line}"/>'
            f'</a:solidFill></a:ln></xdr:spPr>{body}</xdr:sp>')


CHART = ('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
         'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r>'
         '<a:t>Sales by quarter</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/>'
         '<c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>North</c:v></c:tx><c:cat><c:strLit>'
         '<c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt>'
         '</c:strLit></c:cat><c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>4</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt>'
         '<c:pt idx="2"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx>'
         '<c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/>'
         '<c:majorGridlines/><c:crossAx val="1"/></c:valAx></c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart>'
         '</c:chartSpace>')


def frame(n, rid="rId2"):
    return (f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{n}" name="c{n}"/><xdr:cNvGraphicFramePr/>'
            '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData '
            f'uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{rid}"/></a:graphicData></a:graphic>'
            '</xdr:graphicFrame>')


def group(n, members):
    return (f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="{n}" name="g{n}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>'
            '<a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1000000"/>'
            f'</a:xfrm></xdr:grpSpPr>{members}</xdr:grpSp>')


def placed(member, x, y, w, h):
    """A group member moved to its place in the group."""
    return member.replace('<a:off x="0" y="0"/>', f'<a:off x="{x}" y="{y}"/>').replace('cx="1270000" cy="635000"', f'cx="{w}" cy="{h}"')


def anchors() -> str:
    return "".join([
        two((0, 1), (2, 5), pic(2, link="rId3")),
        two((3, 1), (5, 5), pic(3, crop='l="50000"')),
        two((6, 1), (8, 5), pic(4, rot=90)),
        two((9, 1), (11, 5), pic(5, flip=' flipH="1"')),
        two((0, 7), (6, 20), frame(6)),
        two((7, 7), (10, 10), shape(7, text="A text box", box=True, fill="FFF2CC")),
        two((7, 11), (10, 14), shape(8, preset="ellipse", rot=20)),
        two((7, 15), (10, 18), shape(9, preset="line", fill=None, line="CC0000", xfrm=' flipV="1"')),
        two((0, 22), (4, 28), group(10, placed(shape(11, fill="4472C4"), 0, 0, 900000, 1000000)
                                    + placed(pic(12), 1100000, 0, 900000, 500000))),
        f'<xdr:oneCellAnchor>{mark("from", 6, 22, 12700, 6350)}<xdr:ext cx="914400" cy="457200"/>{pic(13)}<xdr:clientData/></xdr:oneCellAnchor>',
        two((9, 22), (11, 25), pic(14, hidden=' hidden="1"')),
    ])


def rels(items) -> str:
    outside = ' TargetMode="External"'
    return ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="{i}" Type="{R}/{t}" Target="{g}"{outside if t == "hyperlink" else ""}/>'
                      for i, t, g in items) + "</Relationships>")


def build(path, drawing: str | None = None, image: bytes | None = None):
    main = "application/vnd.openxmlformats-officedocument"
    cells = "".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="L{r}"><v>{r * 2}</v></c></row>' for r in range(1, 31))
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
                   f'<Override PartName="/xl/workbook.xml" ContentType="{main}.spreadsheetml.sheet.main+xml"/>'
                   f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{main}.spreadsheetml.worksheet+xml"/>'
                   f'<Override PartName="/xl/drawings/drawing1.xml" ContentType="{main}.drawing+xml"/>'
                   f'<Override PartName="/xl/charts/chart1.xml" ContentType="{main}.drawingml.chart+xml"/></Types>')
        z.writestr("_rels/.rels", rels([("rId1", "officeDocument", "xl/workbook.xml")]))
        z.writestr("xl/workbook.xml", f'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{R}">'
                   '<sheets><sheet name="My sheet" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", rels([("rId1", "worksheet", "worksheets/sheet1.xml")]))
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{R}">'
                   f'<sheetData>{cells}</sheetData><drawing r:id="rId1"/></worksheet>')
        z.writestr("xl/worksheets/_rels/sheet1.xml.rels", rels([("rId1", "drawing", "../drawings/drawing1.xml")]))
        z.writestr("xl/drawings/drawing1.xml", f"<xdr:wsDr {NS}>{anchors() if drawing is None else drawing}</xdr:wsDr>")
        z.writestr("xl/drawings/_rels/drawing1.xml.rels", rels([("rId1", "image", "../media/image1.png"),
                                                               ("rId2", "chart", "../charts/chart1.xml"),
                                                               ("rId3", "hyperlink", "https://example.org/page")]))
        z.writestr("xl/media/image1.png", png() if image is None else image)
        z.writestr("xl/charts/chart1.xml", CHART)
    return path


def as_bytes(**kw) -> bytes:
    out = io.BytesIO()
    build(out, **kw)
    return out.getvalue()
