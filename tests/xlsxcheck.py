"""A strict look at a written .xlsx: what Excel "repairs" (a part without a content type, a relationship to nothing, a
doubled one, a worksheet's children out of CT_Worksheet's order) fails here."""

from __future__ import annotations

import posixpath
import re
import zipfile
from xml.etree import ElementTree as ET

CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
PR = "{http://schemas.openxmlformats.org/package/2006/relationships}"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# CT_Worksheet (ECMA-376 Part 1, 18.3.1.99): its children in this order
ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
         "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
         "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks",
         "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties",
         "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "picture",
         "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"]
REPEATED = {"conditionalFormatting"}
TYPES = {"worksheets/sheet": "spreadsheetml.worksheet+xml", "drawings/drawing": "drawing+xml",
         "charts/chart": "drawingml.chart+xml"}


def _rels_of(name: str) -> str:
    folder, base = posixpath.split(name)
    return posixpath.join(folder, "_rels", base + ".rels")


def check(path) -> list[str]:
    """What is wrong with the package, [] for nothing."""
    bad: list[str] = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if len(names) != len({n.lower() for n in names}):
            bad.append("a part is there twice")
        data = {n: z.read(n) for n in names}
    types = ET.fromstring(data["[Content_Types].xml"])
    defaults = [e.get("Extension").lower() for e in types.findall(CT + "Default")]
    overrides = [e.get("PartName") for e in types.findall(CT + "Override")]
    if len(defaults) != len(set(defaults)):
        bad.append("an extension has two content types")
    if len(overrides) != len(set(overrides)):
        bad.append("a part has two content types")
    bad += [f"a content type for no part: {p}" for p in overrides if p[1:] not in data]
    by_part = {e.get("PartName"): e.get("ContentType") for e in types.findall(CT + "Override")}
    reached = set()
    ids: dict[str, set] = {}
    for n in names:
        if n.endswith("/"):
            continue
        ext = n.rsplit(".", 1)[-1].lower()
        if "/" + n not in by_part and ext not in defaults:
            bad.append(f"no content type: {n}")
        for stem, wanted in TYPES.items():
            if re.fullmatch(rf"xl/{stem}\d+\.xml", n) and not by_part.get("/" + n, "").endswith(wanted):
                bad.append(f"the content type of {n} is not {wanted}")
        if n.endswith((".xml", ".rels", ".vml")):
            try:
                ET.fromstring(data[n])
            except ET.ParseError as e:
                bad.append(f"not well formed: {n} ({e})")
    for n in names:
        if not n.endswith(".rels"):
            continue
        owner = posixpath.join(posixpath.dirname(posixpath.dirname(n)), posixpath.basename(n)[:-5])
        if owner and owner not in data:
            bad.append(f"relationships of no part: {n}")
        root = ET.fromstring(data[n])
        got = [e.get("Id") for e in root.findall(PR + "Relationship")]
        if len(got) != len(set(got)):
            bad.append(f"an id twice in {n}")
        ids[n] = set(got)
        for e in root.findall(PR + "Relationship"):
            if e.get("TargetMode") == "External":
                continue
            t = e.get("Target")
            t = t[1:] if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(owner), t))
            if t not in data:
                bad.append(f"{n} points at nothing: {t}")
            reached.add(t)
    bad += [f"nothing points at {n}" for n in names
            if not n.endswith(".rels") and n != "[Content_Types].xml" and n not in reached]
    for n in names:
        if not n.endswith(".xml") or n == "[Content_Types].xml":
            continue
        root = ET.fromstring(data[n])
        used = {v for el in root.iter() for k, v in el.attrib.items() if k.startswith(R)}
        bad += [f"{n} names a relationship it has not: {v}" for v in sorted(used - ids.get(_rels_of(n), set()))]
    styles = ET.fromstring(data["xl/styles.xml"])
    dxfs = styles.find(MAIN + "dxfs")
    if int(dxfs.get("count")) != len(dxfs):
        bad.append("the count of dxfs is wrong")
    for n in names:
        if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n):
            continue
        root = ET.fromstring(data[n])
        tags = [c.tag.replace(MAIN, "") for c in root]
        at = [ORDER.index(t) if t in ORDER else -1 for t in tags]
        if -1 in at or at != sorted(at):
            bad.append(f"{n}: children out of order: {tags}")
        bad += [f"{n}: two of {t}" for t in set(tags) - REPEATED if tags.count(t) > 1]
        priorities = []
        for rule in root.iter(MAIN + "cfRule"):
            priorities.append(int(rule.get("priority")))
            if rule.get("dxfId") is not None and not 0 <= int(rule.get("dxfId")) < len(dxfs):
                bad.append(f"{n}: a dxfId past the end")
        if any(p < 1 for p in priorities):
            bad.append(f"{n}: a priority below 1")
    return bad
