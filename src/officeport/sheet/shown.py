"""A cell's value as a sheet shows it: Excel number format codes (ECMA-376 Part 1, 18.8.31 numFmts) applied to
numbers, dates, times, true/false, errors and text, and the General format fitted to its column.

    text, color = shown(cell, code, date1904)

Sections (positive;negative;zero;text), [Red] and other colours, [<100] conditions, quoted text, \\ escapes, _x
(a space as wide as x) and *x (the fill character, shown once), digits 0 # ?, the decimal point, thousands
separators and the commas that divide by a thousand, %, E+00, fractions (# ?/?), @, dates and times (y m d h s,
AM/PM, [h] [m] [s] elapsed, fractions of seconds) and [$sym-lcid] currency symbols."""

from __future__ import annotations

import datetime as dt
import math
import re

from .model import Cell, datetime_to_serial, timedelta_to_days

_COLORS = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "00FF00", "blue": "0000FF",
           "yellow": "FFFF00", "magenta": "FF00FF", "cyan": "00FFFF"}
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
          "November", "December"]
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
_COND = re.compile(r"\[(<=|>=|<>|<|>|=)(-?[\d.]+)\]")
_DATE_TOKENS = re.compile(r"\[h+\]|\[m+\]|\[s+\]|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM/PM|am/pm|A/P|a/p|\.0+",
                          re.IGNORECASE)
MAX_TEXT = 255


def sections(code: str) -> list[str]:
    out, cur, quoted, bracket, i = [], [], False, False, 0
    while i < len(code):
        ch = code[i]
        if ch == '"':
            quoted = not quoted
        elif not quoted and ch == "\\" and i + 1 < len(code):
            cur.append(code[i:i + 2])
            i += 2
            continue
        elif not quoted and ch == "[":
            bracket = True
        elif not quoted and ch == "]":
            bracket = False
        elif ch == ";" and not quoted and not bracket:
            out.append("".join(cur))
            cur = []
            i += 1
            continue
        cur.append(ch)
        i += 1
    out.append("".join(cur))
    return out[:4]


def _pick(code: str, x: float) -> tuple[str, bool]:
    """(the section for a number, whether its own sign is dropped: the negative section shows it itself)."""
    secs = sections(code)
    conds = [_COND.search(s) for s in secs]
    if any(conds[:2]):
        for k, s in enumerate(secs[:3]):
            m = conds[k] if k < len(conds) else None
            if m is None:
                return s, k == 1 and x < 0
            op, v = m.group(1), float(m.group(2))
            if {"<": x < v, ">": x > v, "=": x == v, "<=": x <= v, ">=": x >= v, "<>": x != v}[op]:
                return s, x < 0 and v <= 0 and op in ("<", "<=")
        return secs[-1], False
    n = len(secs)
    if n == 1 or (n >= 2 and x > 0) or (n == 2 and x == 0):
        return secs[0], False
    if x < 0:
        return secs[1], True
    return (secs[2] if n >= 3 else secs[0]), False


def _strip_brackets(s: str) -> tuple[str, str | None]:
    """The section without colours, conditions and locale tags (a currency symbol kept), and its colour."""
    color = None

    def sub(m):
        nonlocal color
        t = m.group(1)
        low = t.lower()
        if low in _COLORS:
            color = _COLORS[low]
            return ""
        if low.startswith("color"):
            return ""
        if t.startswith("$"):
            sym = t[1:].split("-")[0]
            return '"' + sym + '"' if sym else ""
        if re.fullmatch(r"(h+|m+|s+)", low):
            return m.group(0)
        return ""
    return re.sub(r"\[([^\]]*)\]", sub, s), color


def _literal(s: str) -> list[tuple[str, str]]:
    """Tokens: ("lit", text) for quoted text, escapes, _x and *x; ("code", chars) for the rest."""
    out: list[tuple[str, str]] = []
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == '"':
            j = s.find('"', i + 1)
            j = len(s) if j < 0 else j
            out.append(("lit", s[i + 1:j]))
            i = j + 1
        elif ch == "\\" and i + 1 < len(s):
            out.append(("lit", s[i + 1]))
            i += 2
        elif ch == "_" and i + 1 < len(s):
            out.append(("lit", " "))
            i += 2
        elif ch == "*" and i + 1 < len(s):
            i += 2  # a fill: repeated to the cell's width by Excel, left out here
        else:
            out.append(("code", ch))
            i += 1
    return out


def _round_half_up(x: float, places: int) -> float:
    q = 10 ** places
    try:
        return math.floor(abs(x) * q + 0.5 + 1e-9) / q * (1 if x >= 0 else -1)
    except OverflowError:
        return x


def _number(x: float, section: str) -> str:
    toks = _literal(section)
    code = "".join(t for k, t in toks if k == "code")
    if "@" in code and not any(c in code for c in "0#?"):
        return "".join(t if k == "lit" else ("" if t == "@" else t) for k, t in toks)
    percent = code.count("%")
    x = x * (100 ** percent)
    # fractions
    if "/" in code and any(c in code for c in "0#?"):
        return _fraction(x, toks)
    exp_at = None
    for k, (kind, t) in enumerate(toks):
        if kind == "code" and t in "Ee" and k + 1 < len(toks) and toks[k + 1][1] in "+-":
            exp_at = k
            break
    mant_toks = toks[:exp_at] if exp_at is not None else toks
    mcode = "".join(t for k, t in mant_toks if k == "code")
    # commas right after the last digit placeholder divide by a thousand each
    m = re.search(r"([0#?])(,+)(?=[^0#?]*$)", mcode)
    if m and exp_at is None:
        x /= 1000 ** len(m.group(2))
    point = mcode.find(".")
    int_part = mcode[:point] if point >= 0 else mcode
    dec_part = mcode[point + 1:] if point >= 0 else ""
    decimals = sum(1 for c in dec_part if c in "0#?")
    min_dec = sum(1 for c in dec_part if c == "0")
    grouped = "," in int_part.strip(",") and re.search(r"[0#?],+[0#?]", int_part) is not None
    int_digits = sum(1 for c in int_part if c in "0#?")
    min_int = len(re.sub(r"[^0]", "", int_part.lstrip("#?,")))
    exp_text = ""
    if exp_at is not None:
        ecode = "".join(t for k, t in toks[exp_at + 2:] if k == "code")
        edigits = max(1, sum(1 for c in ecode if c in "0#?"))
        step = int_digits if int_digits > 1 and "#" in int_part else 1
        e = 0 if x == 0 else math.floor(math.log10(abs(x)))
        if step > 1:
            e = (e // step) * step
        mant = _round_half_up(x / (10 ** e), decimals) if x else 0.0
        if step == 1 and abs(mant) >= 10:
            mant /= 10
            e += 1
        sign = "-" if e < 0 else ("+" if toks[exp_at + 1][1] == "+" else "")
        exp_text = toks[exp_at][1] + sign + str(abs(e)).rjust(edigits, "0")
        x = mant
        min_int = max(min_int, 1) if "0" in int_part else min_int
    v = _round_half_up(abs(x), decimals)
    whole = int(v)
    ds = f"{v - whole:.{decimals}f}"[2:] if decimals else ""
    while len(ds) > min_dec and ds.endswith("0"):
        ds = ds[:-1]
    ws = str(whole) if whole else ""
    ws = ws.rjust(min_int, "0")
    if grouped and ws:
        ws = f"{int(ws):,}"
        if len(ws.replace(",", "")) < min_int:
            ws = ws.rjust(min_int, "0")
    out = []
    used_int = False
    for kind, t in mant_toks:
        if kind == "lit":
            out.append(t)
        elif t in "0#?,":
            if (point < 0 or not used_dot(out)) and not used_int:
                out.append(ws)
                used_int = True
        elif t == ".":
            if not used_int:
                out.append(ws)
                used_int = True
            out.append("\x01." + ds)
        elif exp_at is not None and t in "Ee+-":
            continue
        else:
            out.append(t)
    if not used_int:
        out.insert(0, ws)
    return "".join(out).replace("\x01", "") + exp_text


def used_dot(out: list) -> bool:
    return any(p.startswith("\x01") for p in out)


def _fraction(x: float, toks) -> str:
    code = "".join(t for k, t in toks if k == "code")
    m = re.search(r"([#0?]*)\s*([#0?]+)/([#0?]+|\d+)", code)
    if not m:
        return str(x)
    neg = x < 0
    x = abs(x)
    whole = int(x) if m.group(1) else 0
    rest = x - whole
    den_code = m.group(3)
    if den_code.isdigit():
        den = int(den_code)
        num = round(rest * den)
    else:
        limit = 10 ** len(den_code) - 1
        best = (abs(rest), 0, 1)
        for d in range(1, limit + 1):
            n = round(rest * d)
            err = abs(rest - n / d)
            if err < best[0] - 1e-12:
                best = (err, n, d)
        _e, num, den = best
    if num == den and den:
        whole += 1
        num = 0
    width = len(den_code)
    if num == 0:
        text = (str(whole) if m.group(1) else "0") + " " * (width * 2 + 2 if m.group(1) else 0)
        text = text.rstrip() if not m.group(1) else str(whole) + " " + " " * (width * 2 + 1)
    else:
        head = f"{whole} " if m.group(1) and whole else ""
        if m.group(1) and not whole:
            head = " " * (len(m.group(1)) + 1)
        text = f"{head}{num}/{str(den).ljust(width)}"
    return ("-" if neg else "") + text.rstrip()


def _date(serial: float, section: str, date1904: bool) -> str:
    from .model import serial_to_datetime
    toks = _literal(section)
    code = "".join(t if k == "code" else "\x00" for k, t in toks)
    lits = [t for k, t in toks if k == "lit"]
    if serial < 0:
        return "#" * 8
    try:
        d = serial_to_datetime(serial, date1904)
    except (OverflowError, ValueError):
        return "#" * 8
    ampm = re.search(r"AM/PM|A/P", code, re.IGNORECASE) is not None
    frac_m = re.search(r"\.(0+)", code)
    places = len(frac_m.group(1)) if frac_m else 0
    total_s = serial * 86400
    rounded = round(total_s, places) if places else round(total_s)
    d_round = (serial_to_datetime(rounded / 86400, date1904) if not places else d)
    if not places:
        d = d_round
    pieces = []
    last_hour = False
    for m in re.finditer(_DATE_TOKENS.pattern + r"|\x00|.", code, re.IGNORECASE | re.DOTALL):
        t = m.group(0)
        low = t.lower()
        if t == "\x00":
            pieces.append(("lit", lits.pop(0) if lits else ""))
            continue
        if low.startswith("[h"):
            pieces.append(("v", str(int(rounded // 3600)).rjust(len(t) - 2, "0")))
            last_hour = True
        elif low.startswith("[m"):
            pieces.append(("v", str(int(rounded // 60)).rjust(len(t) - 2, "0")))
        elif low.startswith("[s"):
            pieces.append(("v", str(int(rounded)).rjust(len(t) - 2, "0")))
        elif low in ("yyyy", "yyy"):
            pieces.append(("v", f"{d.year:04d}"))
        elif low in ("yy", "y"):
            pieces.append(("v", f"{d.year % 100:02d}"))
        elif low in ("mmmmm",):
            pieces.append(("v", MONTHS[d.month - 1][0]))
        elif low == "mmmm":
            pieces.append(("v", MONTHS[d.month - 1]))
        elif low == "mmm":
            pieces.append(("v", MONTHS[d.month - 1][:3]))
        elif low in ("mm", "m"):
            pieces.append(("m", t))
        elif low == "dddd":
            pieces.append(("v", DAYS[d.weekday()]))
        elif low == "ddd":
            pieces.append(("v", DAYS[d.weekday()][:3]))
        elif low == "dd":
            pieces.append(("v", f"{d.day:02d}"))
        elif low == "d":
            pieces.append(("v", str(d.day)))
        elif low in ("hh", "h"):
            h = d.hour
            if ampm:
                h = h % 12 or 12
            pieces.append(("v", f"{h:02d}" if low == "hh" else str(h)))
            last_hour = True
        elif low in ("ss", "s"):
            pieces.append(("v", f"{d.second:02d}" if low == "ss" else str(d.second)))
            for k in range(len(pieces) - 2, -1, -1):  # m before s is minutes
                if pieces[k][0] == "m":
                    pieces[k] = ("min", pieces[k][1])
                    break
                if pieces[k][0] == "v":
                    break
        elif low in ("am/pm",):
            pieces.append(("v", "AM" if d.hour < 12 else "PM"))
        elif low == "a/p":
            pieces.append(("v", ("A" if d.hour < 12 else "P") if t[0].isupper() else ("a" if d.hour < 12 else "p")))
        elif low.startswith(".0"):
            frac = (total_s - math.floor(total_s))
            pieces.append(("v", "." + f"{frac:.{places}f}"[2:]))
        else:
            pieces.append(("lit", t))
            continue
        if pieces[-1][0] == "m" and last_hour:
            pieces[-1] = ("min", t)
        if pieces[-1][0] == "v" and low not in ("hh", "h") and not low.startswith("[h"):
            last_hour = last_hour and low in ("",)
    out = []
    for kind, t in pieces:
        if kind == "m":
            out.append(f"{d.month:02d}" if len(t) == 2 else str(d.month))
        elif kind == "min":
            out.append(f"{d.minute:02d}" if len(t) == 2 else str(d.minute))
        else:
            out.append(t)
    return "".join(out)


def general(x: float, width_chars: float | None = None) -> str:
    """A number in the General format: up to 11 characters, fewer when the column is narrower (decimals go first,
    then scientific notation); None width: no column limit but the 11 characters."""
    limit = 11 if width_chars is None else max(1, min(11, int(width_chars)))
    if x == 0:
        return "0"
    neg = x < 0
    ax = abs(x)

    def plain(places: int) -> str:
        s = f"{_round_half_up(ax, places):.{places}f}"
        if "." in s:
            s = s.rstrip("0").rstrip(".")
        return ("-" if neg else "") + s

    fixed = None
    if 1e-9 <= ax < 1e11:
        whole = len(str(int(ax))) if ax >= 1 else 1
        for places in range(max(0, limit - whole - 1 - neg), -1, -1):
            s = plain(places)
            if s in ("0", "-0"):
                break
            if len(s) <= limit:
                fixed = s
                break
    if fixed is not None and ax >= 1e-4:
        return fixed
    # scientific: 1.23457E+11
    for digits in range(5, -1, -1):
        e = math.floor(math.log10(ax))
        mant = _round_half_up(ax / 10 ** e, digits)
        if mant >= 10:
            mant /= 10
            e += 1
        ms = f"{mant:.{digits}f}".rstrip("0").rstrip(".") if digits else f"{mant:.0f}"
        s = ("-" if neg else "") + ms + "E" + ("-" if e < 0 else "+") + f"{abs(e):02d}"
        if len(s) <= limit:
            if fixed is not None and len(fixed.strip("-0.")) >= len(ms.replace(".", "")):
                return fixed
            return s
    return fixed if fixed is not None else "#" * max(1, limit)


def shown(cell: Cell, code: str, date1904: bool = False, width_chars: float | None = None) -> tuple[str, str | None]:
    """(text, colour or None) of a cell's value under a format code. A General number fits width_chars."""
    v, kind = cell.value, cell.kind
    if kind is None or v is None:
        return "", None
    if kind == "b":
        return ("TRUE" if v else "FALSE"), None
    if kind == "e":
        return str(v), None
    if kind == "s":
        text = str(v)
        secs = sections(code or "General")
        if len(secs) >= 4:
            sec, color = _strip_brackets(secs[3])
            return "".join(t if k == "lit" else (text if t == "@" else t) for k, t in _literal(sec)), color
        if "@" in (code or "") and len(secs) == 1:
            sec, color = _strip_brackets(secs[0])
            return "".join(t if k == "lit" else (text if t == "@" else t) for k, t in _literal(sec)), color
        return text, None
    if kind == "d":
        x = datetime_to_serial(v, date1904) if isinstance(v, (dt.datetime, dt.date)) else float(v)
    elif kind == "t":
        x = timedelta_to_days(v) if isinstance(v, dt.timedelta) else float(v)
    else:
        try:
            x = float(v)
        except (TypeError, ValueError):
            return str(v), None
    if not math.isfinite(x):
        return "#NUM!", None
    code = code or "General"
    if code.lower() == "general":
        return general(x, width_chars), None
    section, own_sign = _pick(code, x)
    section, color = _strip_brackets(section)
    if section.strip().lower() == "general":
        t = general(abs(x) if own_sign else x, width_chars)
        return t, color
    bare = "".join(t for k, t in _literal(section) if k == "code")
    if bare.strip() == "@":  # the text format: a number in it shows as General
        return general(x, width_chars), color
    from .numfmt import is_date, is_time
    if is_date(section) or is_time(section) or re.search(r"\[(h+|m+|s+)\]", section, re.IGNORECASE):
        return _date(x, section, date1904), color
    if not any(c in bare for c in "0#?"):
        lit = "".join(t for k, t in _literal(section) if k == "lit" or t not in "@")
        return (("-" if x < 0 and not own_sign else "") + lit), color
    text = _number(abs(x), section)
    negative = x < 0 and not own_sign and any(ch != "0" for ch in re.sub(r"[^0-9]", "", text))
    return (("-" if negative else "") + text), color
