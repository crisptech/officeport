"""Counters in the number formats of Word that aren't Latin letters, Roman numerals or plain digits (ECMA-376 Part 1,
17.18.59 ST_NumberFormat): East Asian counting and digits, enclosed numbers, the letters of other scripts and number words of Hindi, Thai and
Vietnamese."""

from __future__ import annotations

_HAN = "〇一二三四五六七八九"
_LEGAL_CN = "零壹贰叁肆伍陆柒捌玖"
_LEGAL_TW = "零壹貳參肆伍陸柒捌玖"
_LEGAL_JP = "〇壱弐参四伍六七八九"
_HANGUL = "영일이삼사오육칠팔구"

# format -> (digits, units of ten, hundred, thousand and ten thousand, "one" is said before: from this unit on, between
# parts a skipped unit is said as this, the first number the format writes digit by digit)
_COUNTED = {
    "chineseCounting": ("○" + _HAN[1:], "十百千万", 9, "", 100),
    "taiwaneseCounting": ("○" + _HAN[1:], "十百千萬", 9, "", 100),
    "chineseCountingThousand": ("零" + _HAN[1:], "十百千万", 1, "零", 0),
    "taiwaneseCountingThousand": ("零" + _HAN[1:], "十百千萬", 1, "零", 0),
    "chineseLegalSimplified": (_LEGAL_CN, "拾佰仟萬", 0, "零", 0),
    "ideographLegalTraditional": (_LEGAL_TW, "拾佰仟萬", 0, "零", 0),
    "japaneseCounting": (_HAN, "十百千万", 3, "", 0),
    "japaneseLegal": (_LEGAL_JP, "拾百阡萬", 0, "", 0),
    "koreanCounting": (_HANGUL, "십백천만", 3, "", 0),
}
_NATIVE_TENS = ["", "열", "스물", "서른", "마흔", "쉰", "예순", "일흔", "여든", "아흔"]
_NATIVE_ONES = ["", "하나", "둘", "셋", "넷", "다섯", "여섯", "일곱", "여덟", "아홉"]

# Hindi has a word of its own for each number up to a hundred
_HINDI = (  # noqa: SIM905 - ten to a line reads better
    "एक दो तीन चार पाँच छः सात आठ नौ दस "
    "ग्यारह बारह तेरह चौदह पंद्रह सोलह सत्रह अठारह उन्नीस बीस "
    "इक्कीस बाईस तेईस चौबीस पच्चीस छब्बीस सत्ताईस अट्ठाईस उनतीस तीस "
    "इकतीस बत्तीस तैंतीस चौंतीस पैंतीस छत्तीस सैंतीस अड़तीस उनतालीस चालीस "
    "इकतालीस बयालीस तैंतालीस चौवालीस पैंतालीस छियालीस सैंतालीस अड़तालीस उनचास पचास "
    "इक्यावन बावन तिरपन चौवन पचपन छप्पन सत्तावन अट्ठावन उनसठ साठ "
    "इकसठ बासठ तिरसठ चौंसठ पैंसठ छियासठ सड़सठ अड़सठ उनहत्तर सत्तर "
    "इकहत्तर बहत्तर तिहत्तर चौहत्तर पचहत्तर छिहत्तर सतहत्तर अठहत्तर उनासी अस्सी "
    "इक्यासी बयासी तिरासी चौरासी पचासी छियासी सत्तासी अट्ठासी नवासी नब्बे "
    "इक्यानवे बानवे तिरानवे चौरानवे पचानवे छियानवे सत्तानवे अट्ठानवे निन्यानवे"
).split() + ["एक सौ"]
_VIETNAMESE = "không một hai ba bốn năm sáu bảy tám chín".split()  # noqa: SIM905

_DIGITS = {
    "ideographDigital": _HAN, "japaneseDigitalTenThousand": _HAN, "taiwaneseDigital": "○" + _HAN[1:],
    "koreanDigital": _HANGUL, "koreanDigital2": "零" + _HAN[1:], "decimalFullWidth": "０１２３４５６７８９",
    "decimalFullWidth2": "０１２３４５６７８９", "hindiNumbers": "०१२३४५६७८९", "thaiNumbers": "๐๑๒๓๔๕๖๗๘๙",
}

# format -> its characters; past the last one the list starts over (`_OVER`), or does so with the letter written twice,
# three times and so on (`_AGAIN`), or plain digits follow
_LETTERS = {
    "ideographTraditional": "甲乙丙丁戊己庚辛壬癸",
    "ideographZodiac": "子丑寅卯辰巳午未申酉戌亥",
    "ideographEnclosedCircle": "㊀㊁㊂㊃㊄㊅㊆㊇㊈㊉",
    "decimalEnclosedCircle": "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳",
    "decimalEnclosedCircleChinese": "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳",
    "decimalEnclosedParen": "⑴⑵⑶⑷⑸⑹⑺⑻⑼⑽⑾⑿⒀⒁⒂⒃⒄⒅⒆⒇",
    "decimalEnclosedFullstop": "⒈⒉⒊⒋⒌⒍⒎⒏⒐⒑⒒⒓⒔⒕⒖⒗⒘⒙⒚⒛",
    "aiueoFullWidth": "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン",
    "aiueo": "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ",
    "irohaFullWidth": "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン",
    "iroha": "ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽﾝ",
    "ganada": "가나다라마바사아자차카타파하",
    "chosung": "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ",
    "hebrew2": "אבגדהוזחטיכלמנסעפצקרשת",
    "arabicAlpha": "أبتثجحخدذرزسشصضطظعغفقكلمنهوي",
    "arabicAbjad": "أبجدهوزحطيكلمنسعفصقرشتثخذضظغ",
    "hindiVowels": "कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह",
    "hindiConsonants": (*"अआइईउऊऋऌऍऎएऐऑऒओऔ", "अं", "अः"),
    "thaiLetters": "กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ",
    "russianLower": "абвгдежзиклмнопрстуфхцчшщыэюя",
    "russianUpper": "АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЫЭЮЯ",
    "chicago": "*†‡§",
}
_OVER = {"aiueo", "aiueoFullWidth", "iroha", "irohaFullWidth", "ganada", "chosung"}
_AGAIN = {"arabicAlpha", "arabicAbjad", "hindiVowels", "hindiConsonants", "thaiLetters", "russianLower",
          "russianUpper", "chicago"}

# the formats' numbers in .doc and .rtf files (MS-OSHARED 2.2.1.3 MSONFC)
CODES = dict(enumerate((
    "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter", "ordinal", "cardinalText", "ordinalText", "hex",
    "chicago", "ideographDigital", "japaneseCounting", "aiueo", "iroha", "decimalFullWidth", "decimalHalfWidth",
    "japaneseLegal", "japaneseDigitalTenThousand", "decimalEnclosedCircle", "decimalFullWidth2", "aiueoFullWidth",
    "irohaFullWidth", "decimalZero", "bullet", "ganada", "chosung", "decimalEnclosedFullstop", "decimalEnclosedParen",
    "decimalEnclosedCircleChinese", "ideographEnclosedCircle", "ideographTraditional", "ideographZodiac",
    "ideographZodiacTraditional", "taiwaneseCounting", "ideographLegalTraditional", "taiwaneseCountingThousand",
    "taiwaneseDigital", "chineseCounting", "chineseLegalSimplified", "chineseCountingThousand", "decimal", "koreanDigital",
    "koreanCounting", "koreanLegal", "koreanDigital2", "hebrew1", "arabicAlpha", "hebrew2", "arabicAbjad", "hindiVowels",
    "hindiConsonants", "hindiNumbers", "hindiCounting", "thaiLetters", "thaiNumbers", "thaiCounting", "vietnameseCounting",
    "numberInDash", "russianLower", "russianUpper")))
CODES[255] = "none"
NUMBERS = {fmt: code for code, fmt in sorted(CODES.items(), reverse=True)}

# the control words of an .rtf file: after \ftn, \sftn, \aftn or \saftn for notes, and for page numbers
RTF_NOTES = {"nar": "decimal", "nalc": "lowerLetter", "nauc": "upperLetter", "nrlc": "lowerRoman", "nruc": "upperRoman",
             "nchi": "chicago", "nchosung": "chosung", "ncnum": "decimalEnclosedCircle", "nganada": "ganada"}
RTF_PAGES = {"pgndec": "decimal", "pgnucrm": "upperRoman", "pgnlcrm": "lowerRoman", "pgnucltr": "upperLetter",
             "pgnlcltr": "lowerLetter", "pgndecd": "decimalFullWidth", "pgncnum": "decimalEnclosedCircle",
             "pgnganada": "ganada", "pgnchosung": "chosung"}

# an OpenDocument file names such a format by its first numbers (as LibreOffice does), for those it counts as Word does
ODF = {
    "chineseCountingThousand": "一, 二, 三, ...", "chineseLegalSimplified": "壹, 贰, 叁, ...",
    "ideographLegalTraditional": "壹, 貳, 參, ...", "koreanDigital": "일, 이, 삼, ... (ko-x-digital)",
    "koreanCounting": "일, 이, 삼, ...", "koreanLegal": "하나, 둘, 셋, ...", "koreanDigital2": "一, 二, 三, ... (ko)",
    "decimalEnclosedCircle": "①, ②, ③, ...", "ideographTraditional": "甲, 乙, 丙, ...", "ideographZodiac": "子, 丑, 寅, ...",
    "aiueo": "ｱ, ｲ, ｳ, ...", "aiueoFullWidth": "ア, イ, ウ, ...", "iroha": "ｲ, ﾛ, ﾊ, ...", "irohaFullWidth": "イ, ロ, ハ, ...",
    "ganada": "가, 나, 다, ...", "chosung": "ㄱ, ㄴ, ㄷ, ...", "hebrew1": "א, י, ק, ...", "chicago": "*, †, ‡, §, **, ††, ...",
}

FORMATS = frozenset((*_COUNTED, *_DIGITS, *_LETTERS, "koreanLegal", "decimalHalfWidth", "hebrew1", "numberInDash", "hex",
                     "thaiCounting", "bahtText", "hindiCounting", "vietnameseCounting", "ideographZodiacTraditional"))


def _tens(n: int, digits: str, units: str, one: int, gap: str) -> str:
    """A number below ten thousand in words of ten."""
    out, skipped = "", False
    for place in (3, 2, 1, 0):
        d = n // 10 ** place % 10
        if not d:
            skipped = bool(out)
            continue
        if skipped and gap:
            out += gap
        skipped = False
        out += ("" if d == 1 and place and place <= one else digits[d]) + (units[place - 1] if place else "")
    return out


def _counted(n: int, fmt: str) -> str:
    digits, units, one, gap, by_digit = _COUNTED[fmt]
    if by_digit and n >= by_digit:
        return "".join(digits[int(c)] for c in str(n))
    if n == 0:
        return digits[0]
    high, low = divmod(n, 10000)
    # Chinese says "one" before ten too when anything larger stands before it
    inner = 0 if gap else one
    ten_thousands = "" if high == 1 and units[3] == "만" else _tens(high, digits, units, one if high < 20 else inner, gap)
    out = ten_thousands + units[3] if high else ""
    if high and low and low < 1000 and gap:
        out += gap
    return out + (_tens(low, digits, units, one if not high and (low < 20 or not gap) else inner, gap) if low else "")


def _hebrew(n: int) -> str:
    """Hebrew numerals: the letters' values added up; 15 and 16 are 9 + 6 and 9 + 7."""
    if not 0 < n < 1000:
        return str(n)
    out = ""
    for value, letter in ((400, "ת"), (300, "ש"), (200, "ר"), (100, "ק")):
        while n >= value:
            out += letter
            n -= value
    if n in (15, 16):
        return out + "ט" + "וז"[n - 15]
    return out + " יכלמנסעפצ"[n // 10].strip() + " אבגדהוזחט"[n % 10].strip()


def _thai(n: int) -> str:
    """Thai number words."""
    if n >= 1000000:
        return str(n)
    if n == 0:
        return "ศูนย์"
    digits = ["", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"]
    units = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"]
    out = ""
    for place in range(5, -1, -1):
        d = n // 10 ** place % 10
        if d:
            word = digits[d]
            if place == 1:
                word = {1: "", 2: "ยี่"}.get(d, word)
            elif place == 0 and d == 1 and n > 10:
                word = "เอ็ด"
            out += word + units[place]
    return out


def _baht(n: int) -> str:
    """An amount of whole baht in words."""
    return _thai(n) + "บาทถ้วน" if n < 1000000 else str(n)


def _hindi(n: int) -> str:
    """Hindi number words, from one to a hundred."""
    return _HINDI[n - 1] if 0 < n <= len(_HINDI) else str(n)


def _vietnamese_group(n: int, after: bool) -> list:
    """The words of a number below a thousand; `after`: thousands stand before it, so its hundreds are said even as none."""
    hundreds, rest = divmod(n, 100)
    out = [_VIETNAMESE[hundreds], "trăm"] if hundreds or after else []
    tens, ones = divmod(rest, 10)
    if not tens:
        if ones:
            out += (["linh"] if out else []) + [_VIETNAMESE[ones]]
        return out
    out += ["mười"] if tens == 1 else [_VIETNAMESE[tens], "mươi"]
    if ones:
        out.append("mốt" if ones == 1 and tens > 1 else "lăm" if ones == 5 else _VIETNAMESE[ones])
    return out


def _vietnamese(n: int) -> str:
    """Vietnamese number words."""
    if n >= 1000000:
        return str(n)
    if n == 0:
        return _VIETNAMESE[0]
    thousands, rest = divmod(n, 1000)
    out = _vietnamese_group(thousands, False) + ["nghìn"] if thousands else []
    return " ".join(out + (_vietnamese_group(rest, bool(thousands)) if rest else []))


def number(n: int, fmt: str) -> str | None:
    """A counter in one of `FORMATS`; None for a format that isn't known here."""
    if n < 0:
        return str(n)
    if fmt == "koreanLegal":
        return _NATIVE_TENS[n // 10] + _NATIVE_ONES[n % 10] if 0 < n < 100 else str(n)
    if fmt in _COUNTED:
        return _counted(n, fmt) if n < 100000000 else str(n)
    if fmt in _DIGITS:
        return "".join(_DIGITS[fmt][int(c)] for c in str(n))
    if fmt in _LETTERS:
        letters = _LETTERS[fmt]
        size = len(letters)
        if n > size and fmt == "hebrew2":  # the last letter goes before: תא, תב
            return letters[-1] * min((n - 1) // size, 100) + letters[(n - 1) % size]
        if n and fmt in _OVER:
            return letters[(n - 1) % size]
        if n and (n <= size or fmt in _AGAIN):
            return letters[(n - 1) % size] * min((n - 1) // size + 1, 100)
        return str(n)
    if fmt == "ideographZodiacTraditional":  # the sixty pairs of the old calendar
        return _LETTERS["ideographTraditional"][(n - 1) % 10] + _LETTERS["ideographZodiac"][(n - 1) % 12] if n else str(n)
    return {"decimalHalfWidth": str, "hebrew1": _hebrew, "numberInDash": "- {} -".format, "hex": "{:X}".format,
            "thaiCounting": _thai, "bahtText": _baht, "hindiCounting": _hindi,
            "vietnameseCounting": _vietnamese}.get(fmt, lambda _n: None)(n)
