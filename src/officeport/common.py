"""Small things several readers and writers share, in a module that imports nothing of the package: a program that makes
one PDF should not load every writer for them."""

from __future__ import annotations

import re
from pathlib import Path

_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ud800-\udfff\ufffe\uffff]")
_SCHEMES = ("http", "https", "mailto", "tel", "ftp", "ftps", "sms")


def escape(text: str) -> str:
    """Text for an XML element (as xml.sax.saxutils writes it, which loads the whole HTTP client to do so)."""
    return text.replace("&", "&amp;").replace(">", "&gt;").replace("<", "&lt;")


def quoteattr(text: str) -> str:
    """Text as an XML attribute's value, with its quotation marks."""
    text = escape(text).replace("\n", "&#10;").replace("\r", "&#13;").replace("\t", "&#9;")
    if '"' not in text:
        return f'"{text}"'
    return f"'{text}'" if "'" not in text else '"' + text.replace('"', "&quot;") + '"'


def safe_link(href: str | None) -> str | None:
    """A hyperlink's address if it stays on the web, mail, phone or this page (or is relative), else None."""
    if not href:
        return None
    href = _BAD.sub("", href).strip()
    probe = re.sub(r"[\x00-\x20]", "", href)
    if not probe:
        return None
    if probe.startswith(("#", "/", "?", ".")):
        return None if probe.startswith("//") else href
    scheme = re.match(r"^([A-Za-z][A-Za-z0-9+.-]*):", probe)
    if scheme:
        return href if scheme.group(1).lower() in _SCHEMES else None
    return href


def sniff(data: bytes, part: str | None) -> tuple[str, str]:
    """(extension, media type) of a picture's bytes."""
    head = data[:64]
    if head.startswith(b"\x89PNG"):
        return "png", "image/png"
    if head.startswith(b"\xff\xd8"):
        return "jpg", "image/jpeg"
    if head.startswith((b"GIF87a", b"GIF89a")):
        return "gif", "image/gif"
    if head.startswith(b"BM"):
        return "bmp", "image/bmp"
    if head.startswith((b"II*\x00", b"MM\x00*")):
        return "tif", "image/tiff"
    if len(data) > 44 and data[40:44] == b" EMF":
        return "emf", "image/x-emf"
    if head.startswith((b"\xd7\xcd\xc6\x9a", b"\x01\x00\x09\x00", b"\x02\x00\x09\x00")):
        return "wmf", "image/x-wmf"
    if b"<svg" in data[:512]:
        return "svg", "image/svg+xml"
    ext = (Path(part).suffix.lstrip(".").lower() if part else "") or "bin"
    return ext, "application/octet-stream"
