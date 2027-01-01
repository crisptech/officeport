"""An Office file with macros, a template or a slide show rewritten as the plain document of its family: a Word file
(.docm, .dotm, .dotx) as a .docx, a PowerPoint file (.pptm, .potx, .potm, .ppsx, .ppsm) as a .pptx, an Excel file
(.xlsm, .xltx, .xltm) as a .xlsx.

The package is copied part by part (Open Packaging Conventions, ECMA-376 Part 2): every part keeps its bytes, but
for three things. The macro project and what belongs to it (the parts the main document reaches through the
vbaProject and keyMapCustomizations relationships of [MS-OFFMACRO2], and everything those parts reach) are left
out; the relationships to them and their content types go with them; and the main part's content type becomes the
plain document's (ECMA-376 Part 1, 11.3.10 for Word, 13.3.6 for PowerPoint, 12.3.23 for Excel). Nothing in the
document's own XML changes, so the pages, slides and sheets can't change.
"""

from __future__ import annotations

import posixpath
import re
import zipfile
import zlib
from pathlib import Path

from .errors import OfficeportError, keep_apart
from .package import MAX_MEMBERS, MAX_PART, MAX_TOTAL

DOCUMENT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
MAIN_TYPES = {
    DOCUMENT: "docx",
    "application/vnd.ms-word.document.macroEnabled.main+xml": "docm",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml": "dotx",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml": "dotm",
}
PRESENTATION = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
WORKBOOK = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
# into: (the family's name in messages, the plain document's main content type, the main types read and their kinds)
FAMILIES = {
    "docx": ("Word", DOCUMENT, MAIN_TYPES),
    "pptx": ("PowerPoint", PRESENTATION, {
        PRESENTATION: "pptx",
        "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml": "pptm",
        "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml": "potx",
        "application/vnd.ms-powerpoint.template.macroEnabled.main+xml": "potm",
        "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml": "ppsx",
        "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml": "ppsm",
    }),
    "xlsx": ("Excel", WORKBOOK, {
        WORKBOOK: "xlsx",
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml": "xlsm",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml": "xltx",
        "application/vnd.ms-excel.template.macroEnabled.main+xml": "xltm",
    }),
}
VBA_TYPE = "application/vnd.ms-office.vbaProject"
# relationships of the main part that lead to the macro project and to what is bound to it
MACRO_RELS = ("/vbaProject", "/keyMapCustomizations", "/attachedToolbars", "/wordVbaData")
_REL = re.compile(r"<(?:[\w.-]+:)?Relationship\b[^>]*?(?:/>|>\s*</(?:[\w.-]+:)?Relationship>)")
_OVERRIDE = re.compile(r"<(?:[\w.-]+:)?Override\b[^>]*?(?:/>|>\s*</(?:[\w.-]+:)?Override>)")
_DEFAULT = re.compile(r"<(?:[\w.-]+:)?Default\b[^>]*?(?:/>|>\s*</(?:[\w.-]+:)?Default>)")


def _attr(element: str, name: str) -> str | None:
    found = re.search(r"\b" + name + r"\s*=\s*(\"([^\"]*)\"|'([^']*)')", element)
    if found is None:
        return None
    return found.group(2) if found.group(2) is not None else found.group(3)


def _rels_name(part: str) -> str:
    folder, base = posixpath.split(part)
    return posixpath.join(folder, "_rels", base + ".rels")


def _target(part: str, element: str) -> str | None:
    if (_attr(element, "TargetMode") or "") == "External":
        return None
    target = _attr(element, "Target") or ""
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def to_docx(source: str | Path, target: str | Path) -> dict:
    """Writes `source` (.docm, .dotm, .dotx or .docx) as a .docx at `target`. Returns what was done: the kind read,
    the parts left out and the parts whose bytes changed. Raises OfficeportError for a file that is not a Word
    package or is damaged."""
    return rewrite(source, target, "docx")


def to_pptx(source: str | Path, target: str | Path) -> dict:
    """As to_docx, for PowerPoint: a .pptm, .potx, .potm, .ppsx, .ppsm or .pptx written as a .pptx."""
    return rewrite(source, target, "pptx")


def to_xlsx(source: str | Path, target: str | Path) -> dict:
    """As to_docx, for Excel: a .xlsm, .xltx, .xltm or .xlsx written as a .xlsx."""
    return rewrite(source, target, "xlsx")


def rewrite(source: str | Path, target: str | Path, into: str) -> dict:
    """`source` written as the plain document of its family at `target`; `into` is "docx", "pptx" or "xlsx"."""
    label, plain, main_types = FAMILIES[into]
    a = "an" if label[0] in "AEIOU" else "a"
    keep_apart(source, target)
    try:
        zin = zipfile.ZipFile(source)
    except (zipfile.BadZipFile, OSError, ValueError, NotImplementedError, EOFError) as e:
        raise OfficeportError(f"Not a readable {label} file ({type(e).__name__})") from None
    with zin:
        try:
            infos = zin.infolist()
        except (zipfile.BadZipFile, OSError, ValueError) as e:
            raise OfficeportError(f"Not a readable {label} file ({type(e).__name__})") from None
        if len(infos) > MAX_MEMBERS:
            raise OfficeportError("The document has too many parts")
        parts: dict[str, bytes] = {}
        order: list[zipfile.ZipInfo] = []
        total = 0
        for info in infos:
            if info.is_dir() or info.filename in parts:
                continue
            if info.file_size > MAX_PART:
                raise OfficeportError(f"The part {info.filename} is too large")
            try:
                with zin.open(info) as f:
                    data = f.read(MAX_PART + 1)
            except (zipfile.BadZipFile, zlib.error, OSError, ValueError, EOFError, NotImplementedError, RuntimeError,
                    OverflowError) as e:
                raise OfficeportError(f"The part {info.filename} cannot be unpacked ({type(e).__name__})") from None
            total += len(data)
            if len(data) > MAX_PART or total > MAX_TOTAL:
                raise OfficeportError("The document is too large")
            parts[info.filename] = data
            order.append(info)
    by_lower = {name.lower(): name for name in parts}

    def text(name: str) -> str:
        try:
            return parts[name].decode("utf-8-sig")
        except UnicodeDecodeError:
            raise OfficeportError(f"The part {name} is not UTF-8 XML") from None

    types_name = by_lower.get("[content_types].xml")
    if types_name is None or "_rels/.rels" not in by_lower:
        raise OfficeportError(f"Not {a} {label} document (no package parts)")
    main = None
    for element in _REL.findall(text(by_lower["_rels/.rels"])):
        if (_attr(element, "Type") or "").endswith("/officeDocument"):
            main = (_attr(element, "Target") or "").lstrip("/")
    if not main or main.lower() not in by_lower:
        raise OfficeportError(f"Not {a} {label} document (no main document part)")
    main = by_lower[main.lower()]
    types = text(types_name)
    kind = None
    for element in _OVERRIDE.findall(types):
        if (_attr(element, "PartName") or "").lstrip("/").lower() == main.lower():
            kind = main_types.get(_attr(element, "ContentType") or "")
    if kind is None:
        raise OfficeportError(f"Not {a} {label} document (the main part's content type)")

    # The macro project and what hangs from it: followed through the relationships, from the main part down.
    removed: set[str] = set()
    changed: list[str] = []
    rels_name = _rels_name(main)
    if rels_name.lower() in by_lower:
        rels_name = by_lower[rels_name.lower()]
        rels = text(rels_name)
        kept = rels
        todo = []
        for element in _REL.findall(rels):
            if (_attr(element, "Type") or "").endswith(MACRO_RELS):
                kept = kept.replace(element, "", 1)
                found = _target(main, element)
                if found:
                    todo.append(found)
        while todo:
            part = todo.pop()
            name = by_lower.get(part.lower())
            if name is None or name in removed or name == main:
                continue
            removed.add(name)
            inner = by_lower.get(_rels_name(name).lower())
            if inner is not None:
                removed.add(inner)
                for element in _REL.findall(text(inner)):
                    found = _target(name, element)
                    if found:
                        todo.append(found)
        if kept != rels:
            parts[rels_name] = kept.encode("utf-8")
            changed.append(rels_name)
    # A macro project that nothing points to goes as well: a part of the macro project's content type, or named as
    # one ([MS-OFFMACRO2] vbaProject.bin).
    vba_ext = {(_attr(e, "Extension") or "").lower() for e in _DEFAULT.findall(types)
               if (_attr(e, "ContentType") or "") == VBA_TYPE}
    overrides = {(_attr(e, "PartName") or "").lstrip("/").lower(): _attr(e, "ContentType") or ""
                 for e in _OVERRIDE.findall(types)}
    for name in parts:
        low = name.lower()
        own_type = overrides.get(low)
        if name != main and (own_type == VBA_TYPE or posixpath.basename(low) == "vbaproject.bin"
                             or own_type is None and posixpath.splitext(low)[1].lstrip(".") in vba_ext):
            removed.add(name)
            inner = by_lower.get(_rels_name(name).lower())
            if inner is not None:
                removed.add(inner)
    # Content types: the main part's becomes the plain document's; the left-out parts lose theirs.
    new_types = types
    for element in _OVERRIDE.findall(types):
        name = (_attr(element, "PartName") or "").lstrip("/").lower()
        if name == main.lower():
            old = _attr(element, "ContentType") or ""
            if old != plain:
                new_types = new_types.replace(element, element.replace(old, plain), 1)
        elif name in {r.lower() for r in removed}:
            new_types = new_types.replace(element, "", 1)
    left = [n for n in parts if n not in removed]
    for element in _DEFAULT.findall(types):
        ext = (_attr(element, "Extension") or "").lower()
        if (_attr(element, "ContentType") or "") == VBA_TYPE and not any(n.lower().endswith("." + ext) for n in left):
            new_types = new_types.replace(element, "", 1)
    if new_types != types:
        parts[types_name] = new_types.encode("utf-8")
        changed.append(types_name)
    out = Path(target)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in order:
            if info.filename in removed:
                continue
            copy = zipfile.ZipInfo(info.filename, info.date_time)
            copy.compress_type = zipfile.ZIP_DEFLATED
            copy.external_attr = info.external_attr
            zout.writestr(copy, parts[info.filename])
    return {"kind": kind, "removed": sorted(removed), "changed": sorted(changed)}
