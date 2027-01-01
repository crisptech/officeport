"""Number formats: Excel's built-in format ids, whether a format shows a date or a time, and Excel
format codes to and from OpenDocument data styles (number:number-style and its kin)."""

from __future__ import annotations

import re

from ..common import escape, quoteattr

# ECMA-376 Part 1, 18.8.30 numFmt: the formats every application knows by id
BUILTIN = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
    12: "# ?/?", 13: "# ??/??", 14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm", 37: "#,##0 ;(#,##0)",
    38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss",
    46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
}
BUILTIN_ID = {v: k for k, v in BUILTIN.items()}

_QUOTED = re.compile(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]')


def _bare(code: str) -> str:
    """The code without quoted text, escapes, padding, fills and [brackets] (but [h] [m] [s] kept as h m s)."""
    def keep(m):
        t = m.group()
        if t.startswith("[") and re.fullmatch(r"\[(h+|m+|s+)\]", t, re.IGNORECASE):
            return t[1:-1]
        return ""
    return _QUOTED.sub(keep, code)


def is_date(code: str) -> bool:
    """Whether the format shows a date (and maybe a time): a day, month or year part."""
    if not code or code == "General":
        return False
    bare = _bare(code.split(";")[0]).lower()
    return bool(re.search(r"[dy]", bare)) or (bool(re.search(r"m", bare)) and not re.search(r"[hs]", bare))


def is_time(code: str) -> bool:
    """A time of day or a duration with no date part."""
    if not code or code == "General":
        return False
    bare = _bare(code.split(";")[0]).lower()
    return bool(re.search(r"[hs]", bare)) and not re.search(r"[dy]", bare)


def is_duration(code: str) -> bool:
    return bool(re.search(r"\[(h+|m+|s+)\]", code.split(";")[0], re.IGNORECASE))


# ---- Excel code -> OpenDocument data style

NS_NUMBER = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"
LONG = ' number:style="long"'


def _split_sections(code: str) -> list[str]:
    out, cur, quoted, bracket, i = [], [], False, False, 0
    while i < len(code):
        ch = code[i]
        if ch == "\\" and i + 1 < len(code) and not quoted:
            cur.append(code[i:i + 2])
            i += 2
            continue
        if ch == '"':
            quoted = not quoted
        elif ch == "[" and not quoted:
            bracket = True
        elif ch == "]" and not quoted:
            bracket = False
        if ch == ";" and not quoted and not bracket:
            out.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
        i += 1
    out.append("".join(cur))
    return out


_COLORS = {"black": "#000000", "white": "#FFFFFF", "red": "#FF0000", "green": "#00FF00", "blue": "#0000FF",
           "yellow": "#FFFF00", "magenta": "#FF00FF", "cyan": "#00FFFF"}


def _lex(section: str):
    """A section as (kind, text) pieces: lit, digits (0#?.,), exp, pct, at, date parts, ampm, color, cur."""
    i, n = 0, len(section)
    while i < n:
        ch = section[i]
        if ch == '"':
            j = section.find('"', i + 1)
            j = n if j < 0 else j
            yield "lit", section[i + 1:j]
            i = j + 1
        elif ch == "\\" and i + 1 < n:
            yield "lit", section[i + 1]
            i += 2
        elif ch == "_" and i + 1 < n:
            yield "lit", " "
            i += 2
        elif ch == "*" and i + 1 < n:
            i += 2
        elif ch == "[":
            j = section.find("]", i)
            j = n if j < 0 else j
            body = section[i + 1:j]
            if body.lower() in _COLORS or re.fullmatch(r"color\d+", body, re.IGNORECASE):
                yield "color", body.lower()
            elif body.startswith("$"):
                sym = body[1:].split("-")[0]
                if sym:
                    yield "cur", sym
            elif re.fullmatch(r"h+|m+|s+", body, re.IGNORECASE):
                yield "elapsed", body.lower()
            i = j + 1
        elif ch in "0#?.,":
            j = i
            while j < n and section[j] in "0#?.,":
                j += 1
            if j < n and section[j] in "eE" and j + 1 < n and section[j + 1] in "+-":
                k = j + 2
                while k < n and section[k] in "0#":
                    k += 1
                yield "exp", section[i:k]
                i = k
            else:
                yield "digits", section[i:j]
                i = j
        elif ch == "%":
            yield "pct", "%"
            i += 1
        elif ch == "@":
            yield "at", "@"
            i += 1
        elif section[i:i + 5].upper() == "AM/PM" or section[i:i + 3].upper() == "A/P":
            yield "ampm", "AM/PM"
            i += 5 if section[i:i + 5].upper() == "AM/PM" else 3
        elif ch.lower() in "ymdhs":
            j = i
            while j < n and section[j].lower() == ch.lower():
                j += 1
            yield "dt", section[i:j].lower()
            i = j
        elif ch.lower() == "e" and section[i:i + 2].lower() == "e+" or ch in "$-+/():!^&'~{}<>=  ":
            yield "lit", ch
            i += 1
        else:
            yield "lit", ch
            i += 1


def _number_xml(digits: str, exp: str | None = None) -> str:
    int_part, _, dec = digits.partition(".")
    grouping = "," in int_part
    int_part = int_part.replace(",", "")
    decimals = len(dec.replace(",", ""))
    min_dec = len(dec.replace(",", "").rstrip("#?"))
    min_int = int_part.count("0")
    attrs = f' number:decimal-places="{decimals}" number:min-decimal-places="{min_dec}" number:min-integer-digits="{min_int}"'
    if grouping:
        attrs += ' number:grouping="true"'
    if exp is not None:
        e_digits = len(exp) - 2
        return f"<number:scientific-number{attrs} number:min-exponent-digits=\"{e_digits}\"/>"
    return f"<number:number{attrs}/>"


def _section_kind(pieces) -> str:
    kinds = {k for k, _ in pieces}
    if "dt" in kinds or "elapsed" in kinds:
        dts = "".join(t for k, t in pieces if k in ("dt", "elapsed"))
        return "date" if re.search(r"[dy]", dts) or ("m" in dts and not re.search(r"[hs]", dts)) else "time"
    if "at" in kinds:
        return "text"
    if "pct" in kinds:
        return "percentage"
    if "cur" in kinds or any(k == "lit" and t in "$€£¥" for k, t in pieces):
        return "currency"
    return "number"


def _section_xml(name: str, section: str, family_hint: str | None = None) -> tuple[str, str]:
    """(element name, xml) of one section as a data style called name."""
    pieces = list(_lex(section))
    kind = _section_kind(pieces)
    body = []
    color = None
    has_hour = any(k == "dt" and t[0] == "h" or k == "elapsed" and t[0] == "h" for k, t in pieces)
    lit = []

    def flush():
        if lit:
            body.append(f"<number:text>{escape(''.join(lit))}</number:text>")
            lit.clear()

    for idx, (k, t) in enumerate(pieces):
        if k == "lit":
            if kind == "currency" and t in "$€£¥":
                flush()
                body.append(f"<number:currency-symbol>{escape(t)}</number:currency-symbol>")
            else:
                lit.append(t)
        elif k == "color":
            color = _COLORS.get(t)
        elif k == "cur":
            flush()
            body.append(f"<number:currency-symbol>{escape(t)}</number:currency-symbol>")
        elif k == "digits":
            flush()
            body.append(_number_xml(t))
        elif k == "exp":
            flush()
            m = re.match(r"([0#?.,]*)[eE][+-]([0#]+)", t)
            body.append(_number_xml(m.group(1), "E+" + m.group(2)))
        elif k == "pct":
            lit.append("%")
        elif k == "at":
            flush()
            body.append("<number:text-content/>")
        elif k == "ampm":
            flush()
            body.append("<number:am-pm/>")
        elif k == "elapsed":
            flush()
            tag = {"h": "hours", "m": "minutes", "s": "seconds"}[t[0]]
            style = ' number:style="long"' if len(t) > 1 else ""
            body.append(f"<number:{tag}{style}/>")
        elif k == "dt":
            flush()
            c = t[0]
            long = len(t) > 1
            if c == "y":
                body.append(f'<number:year{LONG if len(t) > 2 else ""}/>')
            elif c == "d":
                if len(t) >= 4:
                    body.append('<number:day-of-week number:style="long"/>')
                elif len(t) == 3:
                    body.append("<number:day-of-week/>")
                else:
                    body.append(f'<number:day{LONG if long else ""}/>')
            elif c == "h":
                body.append(f'<number:hours{LONG if long else ""}/>')
            elif c == "s":
                dec = ""
                nxt = pieces[idx + 1] if idx + 1 < len(pieces) else None
                if nxt and nxt[0] == "digits" and nxt[1].startswith("."):
                    dec = f' number:decimal-places="{len(nxt[1]) - 1}"'
                    pieces[idx + 1] = ("skip", "")
                body.append(f'<number:seconds{LONG if long else ""}{dec}/>')
            elif c == "m":
                prev = next((p for p in reversed(pieces[:idx]) if p[0] in ("dt", "elapsed")), None)
                nxt = next((p for p in pieces[idx + 1:] if p[0] in ("dt", "elapsed")), None)
                minute = (prev and prev[1][0] == "h") or (nxt and nxt[1][0] == "s") or (has_hour and len(t) <= 2
                                                                                          and kind == "time")
                if minute and len(t) <= 2:
                    body.append(f'<number:minutes{LONG if long else ""}/>')
                elif len(t) >= 4:
                    body.append('<number:month number:style="long" number:textual="true"/>')
                elif len(t) == 3:
                    body.append('<number:month number:textual="true"/>')
                else:
                    body.append(f'<number:month{LONG if long else ""}/>')
        elif k == "skip":
            continue
    flush()
    if color:
        body.insert(0, f'<style:text-properties fo:color="{color}"/>')
    elem = {"number": "number-style", "percentage": "percentage-style", "currency": "currency-style",
            "date": "date-style", "time": "time-style", "text": "text-style"}[kind]
    extra = ' number:truncate-on-overflow="false"' if kind == "time" and any(k == "elapsed" for k, _ in pieces) else ""
    if kind in ("date", "time") and "<number:" not in "".join(b for b in body if "number:text" not in b):
        elem = "number-style"
    return elem, f'<number:{elem} style:name="{name}"{extra}>{"".join(body)}</number:{elem}>'


def to_ods(name: str, code: str) -> str:
    """The data style XML for an Excel format code: positive, negative and zero sections become styles of
    their own, joined by style:map conditions on the last one (OpenDocument 1.3, 16.29)."""
    sections = _split_sections(code)
    if len(sections) == 1 or all(not s for s in sections[1:]):
        return _section_xml(name, sections[0])[1]
    if len(sections) >= 4:
        sections = sections[:3]  # the text section: a text cell shows its text
    conds = [">0", "<0", "=0"] if len(sections) == 3 else [">=0", "<0"]
    xml = []
    maps = []
    main_elem = None
    for i, sec in enumerate(sections):
        m = re.match(r"\[([<>=]+)(-?[\d.]+)\]", sec)
        cond = None
        if m:
            cond = m.group(1) + m.group(2)
        if i < len(sections) - 1:
            sub = f"{name}P{i}"
            xml.append(_section_xml(sub, sec)[1])
            c = cond or conds[i]
            maps.append(f'<style:map style:condition={quoteattr("value()" + c)} style:apply-style-name="{sub}"/>')
        else:
            main_elem, last = _section_xml(name, sec)
            close = f"</number:{main_elem}>"
            last = last[: -len(close)] + "".join(maps) + close
            xml.append(last)
    return "".join(xml)


# ---- OpenDocument data style -> Excel code

def _digits(a: dict, key: str, default: int) -> int:
    """A count of digits from a data style: a value that isn't a number gives the default; at most 30, as Excel."""
    try:
        n = int(a.get(key) or default)
    except ValueError:
        n = default
    return max(0, min(n, 30))


def from_ods(styles: dict, name: str, depth: int = 0) -> str:
    """Excel's format code for a data style (styles: name -> ElementTree element of the data style)."""
    el = styles.get(name)
    if el is None or depth > 4:
        return "General"
    kind = el.tag.rpartition("}")[2]
    parts = []
    color = None
    for child in el:
        tag = child.tag.rpartition("}")[2]
        a = {k.rpartition("}")[2]: v for k, v in child.attrib.items()}
        long = a.get("style") == "long"
        if tag == "text-properties":
            c = (a.get("color") or "").upper()
            color = next((k for k, v in _COLORS.items() if v == c), None)
        elif tag in ("number", "scientific-number", "fraction"):
            dec = _digits(a, "decimal-places", 0)
            min_dec = _digits(a, "min-decimal-places", dec)
            mi = _digits(a, "min-integer-digits", 1)
            ip = "0" * max(mi, 0) or "#"
            if a.get("grouping") == "true":
                ip = ("#,##" + ip) if len(ip) < 4 else ip
                if "," not in ip:
                    ip = ip[:-3] + "," + ip[-3:]
            dp = ("." + "0" * min_dec + "#" * (dec - min_dec)) if dec else ""
            if tag == "scientific-number":
                parts.append(f"{ip}{dp}E+{'0' * _digits(a, 'min-exponent-digits', 2)}")
            elif tag == "fraction":
                parts.append(f"{ip} {'?' * _digits(a, 'min-numerator-digits', 1)}/"
                             f"{'?' * _digits(a, 'min-denominator-digits', 1)}")
            else:
                parts.append(ip + dp)
        elif tag == "text":
            t = "".join(child.itertext())
            if t == "%" and kind == "percentage-style":
                parts.append("%")
            elif t:
                parts.append(t if re.fullmatch(r"[\s\-/:.,()$€£¥]+", t) else '"' + t.replace('"', '') + '"')
        elif tag == "text-content":
            parts.append("@")
        elif tag == "currency-symbol":
            sym = "".join(child.itertext())
            parts.append(sym if sym in "$€£¥" else f'"{sym}"')
        elif tag == "year":
            parts.append("yyyy" if long else "yy")
        elif tag == "month":
            if a.get("textual") == "true":
                parts.append("mmmm" if long else "mmm")
            else:
                parts.append("mm" if long else "m")
        elif tag == "day":
            parts.append("dd" if long else "d")
        elif tag == "day-of-week":
            parts.append("dddd" if long else "ddd")
        elif tag == "hours":
            h = "hh" if long else "h"
            parts.append(f"[{h}]" if kind == "time-style" and el.get(f"{{{NS_NUMBER}}}truncate-on-overflow") == "false"
                         else h)
        elif tag == "minutes":
            parts.append("mm" if long else "m")
        elif tag == "seconds":
            s = "ss" if long else "s"
            dec = _digits(a, "decimal-places", 0)
            parts.append(s + ("." + "0" * dec if dec else ""))
        elif tag == "am-pm":
            parts.append("AM/PM")
        elif tag == "boolean":
            parts.append("General")
    code = "".join(parts) or "General"
    if color:
        code = f"[{color.capitalize()}]{code}"
    maps = [c for c in el if c.tag.rpartition("}")[2] == "map"]
    if maps:
        sections = []
        for m in maps:
            a = {k.rpartition("}")[2]: v for k, v in m.attrib.items()}
            sub = from_ods(styles, a.get("apply-style-name", ""), depth + 1)
            cond = (a.get("condition") or "").replace("value()", "")
            if cond in (">=0", ">0", "<0", "=0"):
                sections.append(sub)
            else:
                sections.append(f"[{cond}]{sub}")
        return ";".join(sections + [code])
    return code
