"""Small PowerPoint packages for the slide tests: a theme, a master with text styles, one layout, slides given as their
shape trees, and any extra parts (pictures, charts, table styles, SVG)."""

from __future__ import annotations

import zipfile

TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
OD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
THEME = (f'<a:theme {NS} name="t"><a:themeElements><a:clrScheme name="c">'
         '<a:dk1><a:srgbClr val="111111"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
         '<a:dk2><a:srgbClr val="222222"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>'
         '<a:accent1><a:srgbClr val="C00000"/></a:accent1><a:accent2><a:srgbClr val="00B050"/></a:accent2>'
         '<a:accent3><a:srgbClr val="0070C0"/></a:accent3><a:accent4><a:srgbClr val="7030A0"/></a:accent4>'
         '<a:accent5><a:srgbClr val="FFC000"/></a:accent5><a:accent6><a:srgbClr val="00B0F0"/></a:accent6>'
         '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
         '<a:fontScheme name="f"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
         '<a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
         '<a:fmtScheme name="s"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '</a:fillStyleLst><a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
         '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
         '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
         '</a:themeElements></a:theme>')
BODY_STYLE = ('<p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'
              '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr sz="2800"><a:solidFill>'
              '<a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>'
              '<a:lvl2pPr marL="685800" indent="-228600"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'
              '<a:buFont typeface="Arial"/><a:buChar char="-"/><a:defRPr sz="2000"><a:solidFill>'
              '<a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl2pPr></p:bodyStyle>')
TITLE_STYLE = ('<p:titleStyle><a:lvl1pPr><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:buNone/><a:defRPr sz="4400">'
               '<a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr>'
               '</p:titleStyle>')


def sp(name: str, x: int, y: int, w: int, h: int, body: str = "", ph: str = "", geom: str = "rect", sppr: str = "",
       bodypr: str = "", lst: str = "", style: str = "", hidden: bool = False) -> str:
    """A p:sp; lengths in points (EMU in the file)."""
    xf = f'<a:xfrm><a:off x="{x * 12700}" y="{y * 12700}"/><a:ext cx="{w * 12700}" cy="{h * 12700}"/></a:xfrm>' if w else ""
    nv = f'<p:nvPr>{ph}</p:nvPr>'
    txt = f'<p:txBody><a:bodyPr {bodypr}/><a:lstStyle>{lst}</a:lstStyle>{body}</p:txBody>' if body else ""
    hide = ' hidden="1"' if hidden else ""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="9" name="{name}"{hide}/><p:cNvSpPr/>{nv}</p:nvSpPr>'
            f'<p:spPr>{xf}<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{sppr}</p:spPr>{style}{txt}</p:sp>')


def para(text: str, rpr: str = "", ppr: str = "") -> str:
    return f'<a:p>{ppr}<a:r><a:rPr lang="en-US" {rpr}/><a:t>{text}</a:t></a:r></a:p>'


def deck(path, slides: list, layout_tree: str = "", master_tree: str = "", parts: dict | None = None,
         slide_rels: list | None = None, size=(720, 540), slide_attrs: list | None = None, pres_rels: str = "", bg: str = ""):
    """Writes a .pptx. `slides` are shape-tree contents; `slide_rels` per slide extra relationship XML;
    `parts` name -> bytes; `pres_rels` extra relationships of the presentation part."""
    parts = parts or {}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", f'<Types xmlns="{TYPES}"><Default Extension="xml" ContentType="application/xml"/>'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="png" ContentType="image/png"/><Default Extension="svg" ContentType="image/svg+xml"/>'
                   '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-'
                   'officedocument.presentationml.presentation.main+xml"/></Types>')
        z.writestr("_rels/.rels", f'<Relationships xmlns="{RELS}"><Relationship Id="rId1" Type="{OD}/officeDocument" '
                   'Target="ppt/presentation.xml"/></Relationships>')
        ids = "".join(f'<p:sldId id="{256 + k}" r:id="rId{10 + k}"/>' for k in range(len(slides)))
        z.writestr("ppt/presentation.xml", f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" '
                   f'r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx="{size[0] * 12700}" '
                   f'cy="{size[1] * 12700}"/><p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill>'
                   '<a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>'
                   '</p:defaultTextStyle></p:presentation>')
        rels = "".join(f'<Relationship Id="rId{10 + k}" Type="{OD}/slide" Target="slides/slide{k + 1}.xml"/>'
                       for k in range(len(slides)))
        z.writestr("ppt/_rels/presentation.xml.rels", f'<Relationships xmlns="{RELS}"><Relationship Id="rId1" '
                   f'Type="{OD}/slideMaster" Target="slideMasters/slideMaster1.xml"/>{rels}{pres_rels}</Relationships>')
        z.writestr("ppt/theme/theme1.xml", THEME)
        z.writestr("ppt/slideMasters/slideMaster1.xml", f'<p:sldMaster {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" '
                   f'name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{master_tree}</p:spTree></p:cSld>'
                   '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
                   'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" '
                   f'folHlink="folHlink"/><p:txStyles>{TITLE_STYLE}{BODY_STYLE}<p:otherStyle/></p:txStyles></p:sldMaster>')
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", f'<Relationships xmlns="{RELS}"><Relationship Id="rId1" '
                   f'Type="{OD}/theme" Target="../theme/theme1.xml"/><Relationship Id="rId2" Type="{OD}/slideLayout" '
                   'Target="../slideLayouts/slideLayout1.xml"/></Relationships>')
        z.writestr("ppt/slideLayouts/slideLayout1.xml", f'<p:sldLayout {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" '
                   f'name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{layout_tree}</p:spTree></p:cSld>'
                   '</p:sldLayout>')
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", f'<Relationships xmlns="{RELS}"><Relationship Id="rId1" '
                   f'Type="{OD}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')
        for k, tree in enumerate(slides):
            attrs = (slide_attrs or [""] * len(slides))[k]
            z.writestr(f"ppt/slides/slide{k + 1}.xml", f'<p:sld {NS} {attrs}><p:cSld>{bg}<p:spTree><p:nvGrpSpPr><p:cNvPr '
                       f'id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{tree}</p:spTree></p:cSld>'
                       '</p:sld>')
            extra = (slide_rels or [""] * len(slides))[k]
            z.writestr(f"ppt/slides/_rels/slide{k + 1}.xml.rels", f'<Relationships xmlns="{RELS}"><Relationship Id="rId1" '
                       f'Type="{OD}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>{extra}</Relationships>')
        for name, data in parts.items():
            z.writestr(name, data)
    return path
