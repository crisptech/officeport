"""The package rewrite (officeport.repack) for PowerPoint and Excel as for Word: a .pptm, .potx or .ppsx becomes a
.pptx and a .xlsm or .xltx a .xlsx, every part kept byte for byte but the macro project, the relationships to it and
its content types, and the main part's content type."""

from __future__ import annotations

import zipfile

import pytest

import officeport
from officeport import repack
from officeport.errors import OfficeportError

TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
VBA_REL = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
MAIN = {
    "pptm": "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
    "potx": "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
    "ppsx": "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
    "ppsm": "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml",
    "xlsm": "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    "xltx": "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    "xltm": "application/vnd.ms-excel.template.macroEnabled.main+xml",
}
SLIDE = (b'<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld>'
         b'</p:sld>')


def presentation(path, kind: str):
    """A small PowerPoint package of `kind`: a presentation part, one slide, and for a macro kind a vbaProject."""
    macro = kind.endswith("m")
    rels = (f'<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
            + (f'<Relationship Id="rId9" Type="{VBA_REL}" Target="vbaProject.bin"/>' if macro else "")
            + "</Relationships>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", f'<Types xmlns="{TYPES_NS}"><Default Extension="xml" ContentType="application/'
                   'xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+'
                   'xml"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
                   f'<Override PartName="/ppt/presentation.xml" ContentType="{MAIN[kind]}"/><Override PartName="/ppt/'
                   'slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+'
                   'xml"/></Types>')
        z.writestr("_rels/.rels", f'<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{DOC_REL}" '
                   'Target="ppt/presentation.xml"/></Relationships>')
        z.writestr("ppt/presentation.xml", '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/'
                   '2006/main"/>')
        z.writestr("ppt/_rels/presentation.xml.rels", rels)
        z.writestr("ppt/slides/slide1.xml", SLIDE)
        if macro:
            z.writestr("ppt/vbaProject.bin", b"no code")
    return path


def workbook(tmp_path, kind: str):
    """A real workbook with a chart (openpyxl), turned into `kind` by its main content type, plus a vbaProject."""
    openpyxl = pytest.importorskip("openpyxl")
    from openpyxl.chart import BarChart, Reference
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in (("a", 1), ("b", 3), ("c", 2)):
        ws.append(row)
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=3))
    ws.add_chart(chart, "D2")
    plain = tmp_path / "plain.xlsx"
    wb.save(plain)
    out = tmp_path / f"a.{kind}"
    macro = kind.endswith("m")
    with zipfile.ZipFile(plain) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info)
            if info.filename == "[Content_Types].xml":
                data = data.replace(b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                                    MAIN[kind].encode())
                data = data.replace(b"</Types>", b'<Default Extension="bin" ContentType="application/vnd.ms-office.'
                                    b'vbaProject"/></Types>')
            if info.filename == "xl/_rels/workbook.xml.rels" and macro:
                data = data.replace(b"</Relationships>", f'<Relationship Id="rId99" Type="{VBA_REL}" '
                                    'Target="vbaProject.bin"/></Relationships>'.encode())
            zout.writestr(info, data)
        if macro:
            zout.writestr("xl/vbaProject.bin", b"no code")
    return out


def _parts(path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


@pytest.mark.parametrize("kind", ["pptm", "potx", "ppsx", "ppsm"])
def test_powerpoint_kinds_become_a_pptx_part_for_part(tmp_path, kind):
    src = presentation(tmp_path / f"a.{kind}", kind)
    report = officeport.to_pptx(src, tmp_path / "out.pptx")
    before, after = _parts(src), _parts(tmp_path / "out.pptx")
    gone = {"ppt/vbaProject.bin"} if kind.endswith("m") else set()
    assert set(before) - set(after) == gone and set(report["removed"]) == gone and report["kind"] == kind
    for name, data in after.items():
        if name not in ("[Content_Types].xml", "ppt/_rels/presentation.xml.rels"):
            assert data == before[name], name
    types = after["[Content_Types].xml"].decode()
    assert "presentationml.presentation.main+xml" in types and MAIN[kind] not in types and "vbaProject" not in types
    assert b"vbaProject" not in after["ppt/_rels/presentation.xml.rels"]
    assert after["ppt/slides/slide1.xml"] == SLIDE


@pytest.mark.parametrize("kind", ["xlsm", "xltx", "xltm"])
def test_excel_kinds_become_a_xlsx_with_the_chart_kept(tmp_path, kind):
    src = workbook(tmp_path, kind)
    report = officeport.to_xlsx(src, tmp_path / "out.xlsx")
    before, after = _parts(src), _parts(tmp_path / "out.xlsx")
    gone = {"xl/vbaProject.bin"} if kind.endswith("m") else set()
    assert set(before) - set(after) == gone and set(report["removed"]) == gone and report["kind"] == kind
    charts = [n for n in after if n.startswith("xl/charts/")]
    assert charts and all(after[n] == before[n] for n in charts)  # the workbook model would leave the chart out
    types = after["[Content_Types].xml"].decode()
    assert "spreadsheetml.sheet.main+xml" in types and MAIN[kind] not in types and "vbaProject" not in types
    import openpyxl
    wb = openpyxl.load_workbook(tmp_path / "out.xlsx")
    assert [c.value for c in wb.active["B"]] == [1, 3, 2]


def test_a_family_refuses_another_familys_file(tmp_path):
    src = presentation(tmp_path / "a.pptm", "pptm")
    with pytest.raises(OfficeportError, match="Not a Word document"):
        repack.to_docx(src, tmp_path / "out.docx")
    with pytest.raises(OfficeportError, match="Not an Excel document"):
        repack.to_xlsx(src, tmp_path / "out.xlsx")
    (tmp_path / "b.pptm").write_bytes(b"PK\x03\x04 broken")
    with pytest.raises(OfficeportError, match="PowerPoint"):
        repack.to_pptx(tmp_path / "b.pptm", tmp_path / "out.pptx")
