"""XML in and out for the spreadsheet parts: big parts are read as a stream (bounded memory), with the
same refusals as package.parse_xml (no document type declarations), and text is escaped for writing."""

from __future__ import annotations

import re
import zipfile
import zlib
from xml.etree import ElementTree as ET
from xml.parsers import expat

from ..errors import OfficeportError
from ..package import _DOCTYPES, MAX_PART

CHUNK = 1 << 20


def stream(zf: zipfile.ZipFile, info: zipfile.ZipInfo, events=("start", "end"), limit: int = MAX_PART * 4):
    """(event, element) pairs of a part read in chunks. The caller clears what it has used."""
    parser = ET.XMLPullParser(events=events)
    total = 0
    tail = b""
    try:
        with zf.open(info) as f:
            while True:
                data = f.read(CHUNK)
                if not data:
                    break
                total += len(data)
                if total > limit:
                    raise OfficeportError(f"The part {info.filename} is too large")
                probe = tail + data
                if any(mark in probe for mark in _DOCTYPES):
                    raise OfficeportError("The document's XML has a document type declaration")
                tail = data[-32:]
                parser.feed(data)
                yield from parser.read_events()
        parser.close()
        yield from parser.read_events()
    except (ET.ParseError, expat.ExpatError, ValueError, RecursionError, LookupError) as e:
        raise OfficeportError(f"The document's XML cannot be read ({type(e).__name__})") from None
    except (zipfile.BadZipFile, zlib.error, OSError, EOFError, NotImplementedError, RuntimeError, OverflowError) as e:
        raise OfficeportError(f"The part {info.filename} cannot be unpacked ({type(e).__name__})") from None


def local(tag: str) -> str:
    return tag.rpartition("}")[2]


_ILLEGAL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_ESCAPED_X = re.compile(r"_(x[0-9A-Fa-f]{4}_)")
_X_CODE = re.compile(r"_x([0-9A-Fa-f]{4})_")


def text(s: str) -> str:
    """Element text for SpreadsheetML: &, <, > escaped; characters XML can't hold as _xHHHH_ (ECMA-376
    ST_Xstring), and a literal "_xHHHH_" protected as _x005F_xHHHH_."""
    if "_x" in s:
        s = _ESCAPED_X.sub(r"_x005F_\1", s)
    if _ILLEGAL.search(s):
        s = _ILLEGAL.sub(lambda m: f"_x{ord(m.group()):04X}_", s)
    if "\r" in s:
        s = s.replace("\r", "_x000D_")
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def plain(s: str) -> str:
    """Element text for OpenDocument: characters XML can't hold are left out."""
    if _ILLEGAL.search(s):
        s = _ILLEGAL.sub("", s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def attr(s: str) -> str:
    s = _ILLEGAL.sub("", str(s))
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
            .replace("\n", "&#10;").replace("\r", "&#13;").replace("\t", "&#9;"))


def unescape_x(s: str) -> str:
    """ST_Xstring's _xHHHH_ back to characters."""
    if "_x" not in s:
        return s
    return _X_CODE.sub(lambda m: chr(int(m.group(1), 16)), s)
