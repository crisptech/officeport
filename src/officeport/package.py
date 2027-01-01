"""Reading the parts of an Office Open XML package (a ZIP file) with limits, for untrusted files."""

from __future__ import annotations

import posixpath
import zipfile
import zlib
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.parsers import expat

from .errors import OfficeportError

MAX_MEMBERS = 20_000
MAX_PART = 128 << 20  # one part, unpacked
MAX_TOTAL = 512 << 20  # all parts read from one package

REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


_DOCTYPES = tuple("<!DOCTYPE".encode(enc) for enc in ("utf-8", "utf-16-le", "utf-16-be"))


def parse_xml(data: bytes) -> ET.Element:
    """Parses a part. A document type declaration is refused, in any encoding XML allows here,
    so there are no entities to expand."""
    if any(mark in data for mark in _DOCTYPES):
        raise OfficeportError("The document's XML has a document type declaration")
    try:
        return ET.fromstring(data)
    except (ET.ParseError, expat.ExpatError, ValueError, RecursionError, LookupError) as e:
        raise OfficeportError(f"The document's XML cannot be read ({type(e).__name__})") from None


class Package:
    def __init__(self, path: str | Path):
        try:
            self.zip = zipfile.ZipFile(path)
        except (zipfile.BadZipFile, OSError, ValueError, NotImplementedError, EOFError) as e:
            raise OfficeportError(f"Not a readable Office document ({type(e).__name__})") from None
        try:
            infos = self.zip.infolist()
        except (zipfile.BadZipFile, OSError, ValueError) as e:
            raise OfficeportError(f"Not a readable Office document ({type(e).__name__})") from None
        if len(infos) > MAX_MEMBERS:
            raise OfficeportError("The document has too many parts")
        self.members = {}
        for info in infos:
            self.members.setdefault(info.filename.lstrip("/").lower(), info)
        self.read_total = 0

    def close(self) -> None:
        self.zip.close()

    def has(self, name: str) -> bool:
        return name.lstrip("/").lower() in self.members

    def read(self, name: str) -> bytes:
        info = self.members.get(name.lstrip("/").lower())
        if info is None:
            raise OfficeportError(f"The document lacks the part {name}")
        if info.file_size > MAX_PART:
            raise OfficeportError(f"The part {name} is too large")
        try:
            with self.zip.open(info) as f:
                data = f.read(MAX_PART + 1)
        except (zipfile.BadZipFile, zlib.error, OSError, ValueError, EOFError, NotImplementedError, RuntimeError,
                OverflowError) as e:
            raise OfficeportError(f"The part {name} cannot be unpacked ({type(e).__name__})") from None
        if len(data) > MAX_PART:
            raise OfficeportError(f"The part {name} is too large")
        self.read_total += len(data)
        if self.read_total > MAX_TOTAL:
            raise OfficeportError("The document is too large")
        return data

    def xml(self, name: str) -> ET.Element:
        return parse_xml(self.read(name))

    def rels(self, part: str) -> dict[str, tuple[str, str]]:
        """The relationships of a part: id -> (type, target part name). External targets are left out."""
        folder, base = posixpath.split(part)
        name = posixpath.join(folder, "_rels", base + ".rels")
        if not self.has(name):
            return {}
        out = {}
        for rel in self.xml(name).iter(REL_NS + "Relationship"):
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target") or ""
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
            out[rel.get("Id") or ""] = (rel.get("Type") or "", target)
        return out

    def hyperlinks(self, part: str) -> dict[str, str]:
        """The hyperlinks of a part: relationship id -> the address it points to (external targets only)."""
        folder, base = posixpath.split(part)
        name = posixpath.join(folder, "_rels", base + ".rels")
        if not self.has(name):
            return {}
        return {rel.get("Id") or "": rel.get("Target") or "" for rel in self.xml(name).iter(REL_NS + "Relationship")
                if rel.get("TargetMode") == "External" and (rel.get("Type") or "").endswith("/hyperlink")}
