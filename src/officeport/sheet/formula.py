"""Formula text: Excel's A1 grammar (as SpreadsheetML stores it, without "=") split into tokens, moved
for shared formulas, and translated to and from OpenFormula (OpenDocument's "of:=" grammar)."""

from __future__ import annotations

import re

from . import ftab
from .model import MAX_COLS, MAX_ROWS, col_letter, col_number

_SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_¡-￿][\w.¡-￿]*)"
_CELL = r"\$?[A-Za-z]{1,3}\$?\d{1,7}"
_SPAN = rf"(?!{_CELL}:)[A-Za-z_¡-￿][\w.¡-￿]*:[A-Za-z_¡-￿][\w.¡-￿]*"  # Data:Third!A1, the cells of the sheets between
_RANGE = (rf"(?:{_CELL}(?::{_CELL})?|\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}}|\$?\d{{1,7}}:\$?\d{{1,7}})")
_TOKEN = re.compile(
    r'(?P<str>"(?:[^"]|"")*")'
    r"|(?P<err>#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|GETTING_DATA))"
    rf"|(?P<ref>(?:(?:{_SPAN}|{_SHEET})!)?{_RANGE})(?![\w(.¡-￿!])"
    r"|(?P<func>[A-Za-z_\\][\w.¡-￿]*(?=\())"
    r"|(?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)"
    rf"|(?P<name>(?:{_SHEET}!)?[A-Za-z_\\¡-￿][\w.?¡-￿]*|\[[^\]]*\])"
    r"|(?P<space>\s+)"
    r"|(?P<op><=|>=|<>|[-+*/^&=<>%,;(){}:!@#\[\]])"
    r"|(?P<other>.)", re.DOTALL)

_CELL_PARTS = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$")


def tokens(text: str) -> list[tuple[str, str]]:
    return [(m.lastgroup, m.group()) for m in _TOKEN.finditer(text)]


def split_ref(tok: str) -> tuple[str | None, str]:
    """'My sheet'!A1:B2 -> ("My sheet", "A1:B2")."""
    if "!" in tok:
        sheet, _, area = tok.rpartition("!")
        if sheet.startswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
        return sheet, area
    return None, tok


def quote_sheet(name: str) -> str:
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", name) and not re.fullmatch(r"[A-Za-z]{1,3}\d{1,7}", name) \
            and name.upper() not in ("TRUE", "FALSE"):
        return name
    return "'" + name.replace("'", "''") + "'"


def _shift_cell(cell: str, dr: int, dc: int) -> str:
    m = _CELL_PARTS.match(cell)
    if not m:
        return cell
    cabs, letters, rabs, digits = m.groups()
    col, row = col_number(letters), int(digits) - 1
    if not cabs:
        col = (col + dc) % MAX_COLS
    if not rabs:
        row = (row + dr) % MAX_ROWS
    return f"{cabs}{col_letter(col)}{rabs}{row + 1}"


def _shift_part(part: str, dr: int, dc: int) -> str:
    if _CELL_PARTS.match(part):
        return _shift_cell(part, dr, dc)
    if re.fullmatch(r"\$?[A-Za-z]{1,3}", part):
        if part.startswith("$"):
            return part
        return col_letter((col_number(part) + dc) % MAX_COLS)
    if re.fullmatch(r"\$?\d{1,7}", part):
        if part.startswith("$"):
            return part
        return str((int(part) - 1 + dr) % MAX_ROWS + 1)
    return part


def shift(text: str, dr: int, dc: int) -> str:
    """The formula as it reads dr rows down and dc columns right (relative references move)."""
    if not dr and not dc:
        return text
    out = []
    for kind, tok in tokens(text):
        if kind == "ref":
            _sheet, area = split_ref(tok)
            moved = ":".join(_shift_part(p, dr, dc) for p in area.split(":"))
            tok = (tok[: len(tok) - len(area)]) + moved
        out.append(tok)
    return "".join(out)


# ---- OpenFormula

# Functions by another name there. The plain FDIST and FINV of OpenFormula are the left tail (Excel's F.DIST), its CEILING
# and FLOOR go by other rules.
_TO_ODF = {"CHIDIST": "LEGACY.CHIDIST", "CHIINV": "LEGACY.CHIINV", "CHITEST": "LEGACY.CHITEST", "FDIST": "LEGACY.FDIST",
           "FINV": "LEGACY.FINV", "NORMSDIST": "LEGACY.NORMSDIST", "NORMSINV": "LEGACY.NORMSINV", "TDIST": "LEGACY.TDIST",
           "CEILING": "COM.MICROSOFT.CEILING", "FLOOR": "COM.MICROSOFT.FLOOR", "ISO.CEILING": "COM.MICROSOFT.ISO.CEILING",
           "NETWORKDAYS.INTL": "COM.MICROSOFT.NETWORKDAYS.INTL", "WORKDAY.INTL": "COM.MICROSOFT.WORKDAY.INTL",
           "F.DIST": "FDIST", "F.INV": "FINV", "SKEW.P": "SKEWP", "FORMULATEXT": "FORMULA", "BINOM.DIST.RANGE": "B"}
# newer in Excel than its file format's table (so written with a prefix there), of the same name in OpenFormula
_STANDARD = frozenset((
    "ACOT", "ACOTH", "ARABIC", "BASE", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "COMBINA", "COT",
    "COTH", "CSC", "CSCH", "DAYS", "DECIMAL", "GAMMA", "GAUSS", "IFNA", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH",
    "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOWEEKNUM", "MUNIT", "NUMBERVALUE", "PDURATION",
    "PERMUTATIONA", "PHI", "RRI", "SEC", "SECH", "SHEET", "SHEETS", "UNICHAR", "UNICODE", "XOR"))
_PLAIN_THERE = frozenset(("ISO.CEILING", "NETWORKDAYS.INTL", "WORKDAY.INTL"))  # newer, but written without one
_PREFIXES = ("_xlfn._xlws.", "_xlfn.", "_xlws.")


def _bare(name: str) -> str:
    return next((name[len(pre):] for pre in _PREFIXES if name.lower().startswith(pre)), name)


_NEWER = {_bare(name): name for name in ftab.FUTURE}  # STDEV.S -> _xlfn.STDEV.S


def _odf_function(name: str) -> str:
    bare = _bare(name)
    known = bare.upper()
    if known in _TO_ODF:
        return _TO_ODF[known]
    if known in _STANDARD or bare == name and known not in _NEWER:
        return bare
    return "COM.MICROSOFT." + bare


def _excel_function(name: str) -> str:
    """The other way: as SpreadsheetML has it."""
    known = name.upper()
    bare = _FROM_ODF.get(known) or known.removeprefix("COM.MICROSOFT.")
    if bare == known and known not in _STANDARD:
        return name
    if bare in ftab.BY_NAME or bare in _PLAIN_THERE:
        return bare
    return _NEWER.get(bare, "_xlfn." + bare)


_FROM_ODF = {odf: name for name, odf in _TO_ODF.items()} | {"CEILING": "CEILING.MATH", "FLOOR": "FLOOR.MATH"}


def _odf_sheet(name: str) -> str:
    return "$" + (name if re.fullmatch(r"[\w¡-￿]+", name) else "'" + name.replace("'", "''") + "'")


def _odf_ref(tok: str) -> str:
    sheet, area = split_ref(tok)
    parts = ["." + p for p in area.split(":")]
    if sheet is not None:
        first, _, last = sheet.partition(":")  # no sheet has a colon in its name: from one sheet to another
        parts[0] = _odf_sheet(first) + parts[0]
        if last:
            parts = [parts[0], _odf_sheet(last) + (parts[1] if len(parts) > 1 else "." + area)]
    return "[" + ":".join(parts) + "]"


def to_odf(text: str) -> str:
    """Excel A1 grammar -> OpenFormula ("of:=SUM([.A1:.B2])")."""
    out = []
    depth_brace = 0
    groups = [False]  # for each open parenthesis whether it is a function's: a comma elsewhere joins areas
    toks = tokens(text)
    for i, (kind, tok) in enumerate(toks):
        if kind == "ref":
            out.append(_odf_ref(tok))
        elif kind == "func":
            out.append(_odf_function(tok))
        elif kind == "name" and tok.upper() in ("TRUE", "FALSE"):
            nxt = next((t for k, t in toks[i + 1:] if k != "space"), "")
            out.append(tok.upper() + ("" if nxt == "(" else "()"))
        elif kind == "op" and tok == "{":
            depth_brace += 1
            out.append(tok)
        elif kind == "op" and tok == "}":
            depth_brace -= 1
            out.append(tok)
        elif kind == "name" and "!" in tok:  # a name of one sheet
            sheet, name = split_ref(tok)
            out.append("'" + sheet.replace("'", "''") + "'." + name)
        elif kind == "op" and tok == ",":
            out.append(";" if groups[-1] or depth_brace else "~")
        elif kind == "op" and tok == "(":
            groups.append(i > 0 and toks[i - 1][0] == "func")
            out.append(tok)
        elif kind == "op" and tok == ")":
            if len(groups) > 1:
                groups.pop()
            out.append(tok)
        elif kind == "space" and 0 < i < len(toks) - 1 and (toks[i - 1][0] in ("ref", "name") or toks[i - 1][1] == ")") \
                and (toks[i + 1][0] in ("ref", "name", "func") or toks[i + 1][1] == "("):
            out.append("!")  # what two areas share
        elif kind == "op" and tok == ";" and depth_brace:
            out.append("|")
        else:
            out.append(tok)
    return "of:=" + "".join(out)


_ODF_TOKEN = re.compile(
    r'(?P<str>"(?:[^"]|"")*"|#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A))'  # an error stands as it is, like a text
    r"|(?P<ref>\[(?:[^\]']|'(?:[^']|'')*')*\])"
    r"|(?P<func>[A-Za-z_][\w.]*(?=\s*\())"
    r"|(?P<local>\$?(?:'(?:[^']|'')+')\.(?=[A-Za-z_\\]))"
    r"|(?P<other>[^\"\[A-Za-z_'$#]+|.)", re.DOTALL)


_LOCAL_REF = re.compile(r"\.(\$?[A-Za-z]{1,3}\$?\d{1,7})(?::\.(\$?[A-Za-z]{1,3}\$?\d{1,7}))?$")


def _excel_ref(body: str) -> str:
    """'$Sheet1.$A$1:.$B$2' -> "Sheet1!$A$1:$B$2"."""
    m = _LOCAL_REF.match(body)
    if m:  # the usual case: a cell or a range on the formula's own sheet
        return m.group(1) if m.group(2) is None else m.group(1) + ":" + m.group(2)
    parts = []
    sheet = last = None
    for k, piece in enumerate(_split_colon(body)):
        piece = piece.strip()
        if piece.startswith(("$'", "'")) or (not piece.startswith(".") and "." in piece):
            s = piece.lstrip("$")
            if s.startswith("'"):
                end = 1
                while True:
                    end = s.index("'", end)
                    if end + 1 < len(s) and s[end + 1] == "'":
                        end += 2
                        continue
                    break
                name, rest = s[1:end].replace("''", "'"), s[end + 1:]
            else:
                name, _, rest = s.partition(".")
                rest = "." + rest
            if k == 0:
                sheet = name
            elif sheet is not None and name != sheet:
                last = name
            piece = rest
        parts.append(piece.lstrip("."))
    area = ":".join(parts)
    if area.upper().startswith("#REF!") or "#REF!" in area.upper():
        return "#REF!"
    if last is not None:  # from one sheet to another
        if parts[0] == parts[-1]:
            area = parts[0]
        both = quote_sheet(sheet) + quote_sheet(last)
        return (f"{sheet}:{last}" if "'" not in both else "'" + f"{sheet}:{last}".replace("'", "''") + "'") + "!" + area
    return (quote_sheet(sheet) + "!" if sheet is not None else "") + area


def _split_colon(body: str) -> list[str]:
    out, cur, quoted = [], [], False
    for ch in body:
        if ch == "'":
            quoted = not quoted
        if ch == ":" and not quoted:
            out.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
    out.append("".join(cur))
    return out


_PLAIN = str.maketrans({";": ",", "!": " ", "~": ","})


def from_odf(text: str) -> str | None:
    """OpenFormula -> Excel A1 grammar; None for a formula in another grammar."""
    if text.startswith("of:"):
        text = text[3:]
    elif re.match(r"^[a-z]+:", text):  # msoxl:, ooow: ...
        if text.startswith("msoxl:"):
            return text[6:].lstrip("=")
        return None
    text = text.lstrip("=")
    out = []
    depth_brace = 0
    drop_parens = False
    for m in _ODF_TOKEN.finditer(text):
        kind, tok = m.lastgroup, m.group()
        if kind == "ref":
            out.append(_excel_ref(tok[1:-1]) if "." in tok or "#" in tok else tok)  # [Col]: a table's column
        elif kind == "func":
            up = tok.upper()
            if up in ("TRUE", "FALSE"):
                tok, drop_parens = up, True
            else:
                tok = _excel_function(tok)
            out.append(tok)
        elif kind == "local":  # a name of one sheet
            out.append(quote_sheet(tok.lstrip("$")[1:-2].replace("''", "'")) + "!")
        elif kind == "str":
            out.append(tok)
        else:
            if drop_parens:
                drop_parens = False
                m2 = re.match(r"\s*\(\s*\)", tok)
                if m2:
                    tok = tok[m2.end():]
            if not depth_brace and "{" not in tok and "}" not in tok and "|" not in tok:
                out.append(tok.translate(_PLAIN))
                continue
            piece = []
            for ch in tok:
                if ch == "{":
                    depth_brace += 1
                elif ch == "}":
                    depth_brace -= 1
                if ch == ";":
                    ch = ","
                elif ch == "|" and depth_brace:
                    ch = ";"
                elif ch == "!":
                    ch = " "
                elif ch == "~":
                    ch = ","
                piece.append(ch)
            out.append("".join(piece))
    return "".join(out)
