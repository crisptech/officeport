"""Sheet protection and what it still allows: read from SpreadsheetML's sheetProtection (ECMA-376 18.3.1.85), BIFF8's
Protect records and its shared feature of enhanced protection ([MS-XLS] 2.4.203, 2.5.100) and OpenDocument's protected
tables; written to SpreadsheetML and OpenDocument. A password's hash goes from SpreadsheetML to SpreadsheetML only."""

from __future__ import annotations

import struct

from . import xmlio
from .model import Protection, Sheet, Workbook

LEFT_OUT = "Sheet protection left out"
PASSWORD = "Sheet protection passwords left out (the sheets are protected without one)"
UNSAID = "Sheet protection permissions OpenDocument cannot say left out (formatting, links, sorting, filtering, objects)"
# SpreadsheetML's attributes, in the order of [MS-XLS]'s bits. Each says the action is forbidden; these are forbidden
# when the attribute is missing:
ACTIONS = ("objects", "scenarios", "formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows",
           "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells", "sort", "autoFilter", "pivotTables",
           "selectUnlockedCells")
_OPEN = frozenset(("objects", "scenarios", "selectLockedCells", "selectUnlockedCells"))  # allowed unless said not to be
BOOK = "The password of a workbook's protection left out"
_PASSWORD = ("password", "algorithmName", "hashValue", "saltValue", "spinCount")
_ODF = {"selectLockedCells": "select-protected-cells", "selectUnlockedCells": "select-unprotected-cells",
        "insertColumns": "insert-columns", "insertRows": "insert-rows", "deleteColumns": "delete-columns",
        "deleteRows": "delete-rows"}


def _true(v) -> bool:
    return v not in ("0", "false", "False")


def read_xlsx(el, sheet: Sheet) -> None:
    a = el.attrib
    if "sheet" not in a or not _true(a["sheet"]):
        return  # not switched on: there is nothing to keep
    allowed = frozenset(k for k in ACTIONS if not (_true(a[k]) if k in a else k not in _OPEN))
    password = tuple((k, a[k]) for k in _PASSWORD if k in a)
    sheet.protection = Protection(allowed, password, bool(password))


def xlsx_xml(sheet: Sheet, wb: Workbook) -> str:
    p = sheet.protection
    if p.keyed and not p.password:
        wb.note(PASSWORD)
    attrs = "".join(f' {k}="{xmlio.attr(v)}"' for k, v in p.password)
    attrs += ' sheet="1"'
    for k in ACTIONS:
        forbidden = k not in p.allowed
        if forbidden != (k not in _OPEN):
            attrs += f' {k}="{int(forbidden)}"'
    return f"<sheetProtection{attrs}/>"


class Xls:
    """A sheet substream's records about protection."""

    def __init__(self):
        self.on = self.keyed = False
        self.objects = self.scenarios = False  # protected
        self.bits: int | None = None

    def record(self, typ: int, d: bytes) -> None:
        if typ == 0x0867:  # FeatHdr: the shared feature says which
            if len(d) >= 23 and struct.unpack_from("<H", d, 12)[0] == 2 and d[15:19] == b"\xff\xff\xff\xff":
                self.bits = struct.unpack_from("<I", d, 19)[0]
            return
        value = struct.unpack_from("<H", d)[0] if len(d) >= 2 else 0
        if typ == 0x0012:
            self.on = bool(value)
        elif typ == 0x0013:
            self.keyed = bool(value)
        elif typ == 0x0063:
            self.objects = bool(value)
        elif typ == 0x00DD:
            self.scenarios = bool(value)

    def apply(self, sheet: Sheet) -> None:
        if not self.on:
            return
        if self.bits is None:
            allowed = _OPEN - {k for k, shut in (("objects", self.objects), ("scenarios", self.scenarios)) if shut}
        else:
            allowed = frozenset(k for n, k in enumerate(ACTIONS) if self.bits >> n & 1)
        sheet.protection = Protection(allowed, keyed=self.keyed)


XLS_RECORDS = frozenset((0x0012, 0x0013, 0x0063, 0x00DD, 0x0867))


def read_odf(table, sheet: Sheet, child, q) -> None:
    """A table:table's protection; child: its table-protection element or None; q(tag): a table attribute's name."""
    if table.get(q("protected")) != "true":
        return
    # OpenDocument's application keeps a protected sheet's objects and scenarios as they are
    allowed = {"selectLockedCells", "selectUnlockedCells"}
    if child is not None:
        said = {k.rpartition("}")[2]: v for k, v in child.attrib.items()}
        allowed = {k for k, name in _ODF.items() if said.get(name) == "true"}
    sheet.protection = Protection(frozenset(allowed), keyed=bool(table.get(q("protection-key"))))


def odf_xml(sheet: Sheet, wb: Workbook) -> tuple[str, str]:
    """(the table's attributes, its first child) for a protected sheet."""
    p = sheet.protection
    if p.keyed:
        wb.note(PASSWORD)
    lost = p.allowed - set(_ODF) - {"objects", "scenarios"}
    if lost or ("objects" in p.allowed and sheet.drawings):
        wb.note(UNSAID)
    said = "".join(f' loext:{name}="true"' for k, name in _ODF.items() if k in p.allowed)
    return ' table:protected="true"', f"<loext:table-protection{said}/>"
