"""Small Visio drawings (.vsdx) built in code for the tests, from [MS-VSDX]'s parts: the document (colours, faces,
style sheets), the pages part with each page's sheet, page contents, masters, a theme and pictures."""

from __future__ import annotations

import zipfile

NS = ("xmlns='http://schemas.microsoft.com/office/visio/2012/main' "
      "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xml:space='preserve'")
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
OD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
VR = "http://schemas.microsoft.com/visio/2010/relationships"
# the "No Style" sheet every document has: what a shape gets when nothing else sets a cell
NO_STYLE = ("<StyleSheet ID='0' NameU='No Style' Name='No Style'>"
            "<Cell N='LineWeight' V='0.01041666666666667'/><Cell N='LineColor' V='0'/><Cell N='LinePattern' V='1'/>"
            "<Cell N='Rounding' V='0'/><Cell N='EndArrowSize' V='2'/><Cell N='BeginArrow' V='0'/><Cell N='EndArrow' V='0'/>"
            "<Cell N='LineCap' V='0'/><Cell N='BeginArrowSize' V='2'/><Cell N='LineColorTrans' V='0'/>"
            "<Cell N='FillForegnd' V='1'/><Cell N='FillBkgnd' V='0'/><Cell N='FillPattern' V='1'/>"
            "<Cell N='FillForegndTrans' V='0'/><Cell N='FillBkgndTrans' V='0'/>"
            "<Cell N='LeftMargin' V='0'/><Cell N='RightMargin' V='0'/><Cell N='TopMargin' V='0'/><Cell N='BottomMargin' V='0'/>"
            "<Cell N='VerticalAlign' V='1'/><Cell N='TextBkgnd' V='0'/>"
            "<Section N='Character'><Row IX='0'><Cell N='Font' V='Arial'/><Cell N='Color' V='0'/><Cell N='Style' V='0'/>"
            "<Cell N='Size' V='0.1666666666666667'/></Row></Section>"
            "<Section N='Paragraph'><Row IX='0'><Cell N='IndFirst' V='0'/><Cell N='IndLeft' V='0'/><Cell N='SpLine' V='-1.2'/>"
            "<Cell N='SpBefore' V='0'/><Cell N='SpAfter' V='0'/><Cell N='HorzAlign' V='1'/><Cell N='Bullet' V='0'/></Row></Section>"
            "</StyleSheet>")


def cells(**values) -> str:
    return "".join(f"<Cell N='{k}' V='{v}'/>" for k, v in values.items())


def rect_geometry(w: float, h: float, ix: int = 0, extra: str = "") -> str:
    return (f"<Section N='Geometry' IX='{ix}'>{extra}<Row T='MoveTo' IX='1'>{cells(X=0, Y=0)}</Row>"
            f"<Row T='LineTo' IX='2'>{cells(X=w, Y=0)}</Row><Row T='LineTo' IX='3'>{cells(X=w, Y=h)}</Row>"
            f"<Row T='LineTo' IX='4'>{cells(X=0, Y=h)}</Row><Row T='LineTo' IX='5'>{cells(X=0, Y=0)}</Row></Section>")


def shape(sid: int, x: float, y: float, w: float, h: float, body: str = "", attrs: str = "", geometry: bool = True,
          **more) -> str:
    """A shape with its pin at (x, y) (inches, y up), its local pin in the middle; `body` adds cells, sections, text."""
    c = cells(PinX=x, PinY=y, Width=w, Height=h, LocPinX=w / 2, LocPinY=h / 2, **more)
    return (f"<Shape ID='{sid}' Type='Shape' LineStyle='0' FillStyle='0' TextStyle='0' {attrs}>{c}"
            f"{rect_geometry(w, h) if geometry else ''}{body}</Shape>")


def page_sheet(w: float = 8.5, h: float = 11.0, extra: str = "") -> str:
    return f"<PageSheet LineStyle='0' FillStyle='0' TextStyle='0'>{cells(PageWidth=w, PageHeight=h)}{extra}</PageSheet>"


def write_vsdx(path, pages: list, styles: str = "", masters: dict | None = None, theme: str | None = None,
               media: dict | None = None, colors: str = "", settings: str = "", page_rels: dict | None = None):
    """pages: [(Page element attributes, PageSheet xml, shapes xml)]; masters: {ID: shapes xml}; media: {name: bytes};
    page_rels: {page number: [(rId, type, target)]} beside each page's master relationships."""
    masters = masters or {}
    media = media or {}
    page_rels = page_rels or {}
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml",
                   "<?xml version='1.0'?><Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>"
                   "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>"
                   "<Default Extension='xml' ContentType='application/xml'/><Default Extension='png' ContentType='image/png'/>"
                   "<Override PartName='/visio/document.xml' "
                   "ContentType='application/vnd.ms-visio.drawing.main+xml'/></Types>")
        z.writestr("_rels/.rels", f"<Relationships xmlns='{RELS}'><Relationship Id='rId1' "
                                  f"Type='{OD}/document' Target='visio/document.xml'/></Relationships>")
        doc_rels = [("rId1", f"{VR}/pages", "pages/pages.xml")]
        if masters:
            doc_rels.append(("rId2", f"{VR}/masters", "masters/masters.xml"))
        if theme is not None:
            doc_rels.append(("rId3", f"{OD}/theme", "theme/theme1.xml"))
            z.writestr("visio/theme/theme1.xml", theme)
        z.writestr("visio/_rels/document.xml.rels", f"<Relationships xmlns='{RELS}'>" + "".join(
            f"<Relationship Id='{i}' Type='{t}' Target='{g}'/>" for i, t, g in doc_rels) + "</Relationships>")
        z.writestr("visio/document.xml",
                   f"<VisioDocument {NS}><DocumentSettings DefaultTextStyle='0' DefaultLineStyle='0' DefaultFillStyle='0' "
                   f"{settings}/><Colors>{colors}</Colors><FaceNames><FaceName NameU='Arial'/></FaceNames>"
                   f"<StyleSheets>{NO_STYLE}{styles}</StyleSheets></VisioDocument>")
        if masters:
            z.writestr("visio/masters/masters.xml", f"<Masters {NS}>" + "".join(
                f"<Master ID='{mid}' NameU='M{mid}'><Rel r:id='rId{mid}'/></Master>" for mid in masters) + "</Masters>")
            z.writestr("visio/masters/_rels/masters.xml.rels", f"<Relationships xmlns='{RELS}'>" + "".join(
                f"<Relationship Id='rId{mid}' Type='{VR}/master' Target='master{mid}.xml'/>" for mid in masters)
                + "</Relationships>")
            for mid, body in masters.items():
                z.writestr(f"visio/masters/master{mid}.xml", f"<MasterContents {NS}><Shapes>{body}</Shapes></MasterContents>")
        z.writestr("visio/pages/pages.xml", f"<Pages {NS}>" + "".join(
            f"<Page {' '.join(f'{k}={v!r}' for k, v in attrs.items())}>{sheet}<Rel r:id='rId{n}'/></Page>"
            for n, (attrs, sheet, _shapes) in enumerate(pages, 1)) + "</Pages>")
        z.writestr("visio/pages/_rels/pages.xml.rels", f"<Relationships xmlns='{RELS}'>" + "".join(
            f"<Relationship Id='rId{n}' Type='{VR}/page' Target='page{n}.xml'/>" for n in range(1, len(pages) + 1))
            + "</Relationships>")
        for n, (_attrs, _sheet, shapes) in enumerate(pages, 1):
            z.writestr(f"visio/pages/page{n}.xml", f"<PageContents {NS}><Shapes>{shapes}</Shapes></PageContents>")
            rels = [(f"rIdM{mid}", f"{VR}/master", f"../masters/master{mid}.xml") for mid in masters]
            rels += page_rels.get(n, [])
            z.writestr(f"visio/pages/_rels/page{n}.xml.rels", f"<Relationships xmlns='{RELS}'>" + "".join(
                f"<Relationship Id='{i}' Type='{t}' Target='{g}'/>" for i, t, g in rels) + "</Relationships>")
        for name, data in media.items():
            z.writestr(f"visio/media/{name}", data)
    return path


def shadow(color: str = "#00ff00", dx: float = 0.1, dy: float = -0.1, kind: int = 1, **more) -> str:
    """The shadow effect set's cells ([MS-VSDX]): shown, its colour, its type (0 the page default) and offsets in inches."""
    return cells(ShdwPattern=1, ShdwForegnd=color, ShapeShdwType=kind, ShapeShdwOffsetX=dx, ShapeShdwOffsetY=dy, **more)
