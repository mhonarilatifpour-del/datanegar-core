"""DataNegar core: Persian-aware normalisation primitives.

Every function is pure (no I/O) so the same rules can later be ported 1:1 to PHP.
"""
import re
import datetime as _dt

FA_DIGITS = "۰۱۲۳۴۵۶۷۸۹"
AR_DIGITS = "٠١٢٣٤٥٦٧٨٩"
_TO_EN = {ord(c): str(i) for i, c in enumerate(FA_DIGITS)}
_TO_EN.update({ord(c): str(i) for i, c in enumerate(AR_DIGITS)})
_TO_FA = {ord(str(i)): FA_DIGITS[i] for i in range(10)}
_TO_FA.update({ord(c): FA_DIGITS[i] for i, c in enumerate(AR_DIGITS)})

ZWNJ = "\u200c"
# invisible characters that carry no meaning in data cells (ZWNJ is handled separately)
_INVISIBLE = dict.fromkeys(
    [0x200B, 0x200D, 0x200E, 0x200F, 0x202A, 0x202B, 0x202C, 0x202D, 0x202E, 0x2060, 0xFEFF, 0x0640],
    None,
)
_CONTROL = re.compile("[\x00-\x08\x0e-\x1f\x7f]")
_DIACRITICS = re.compile("[\u064B-\u065F\u0670]")
_SPACES = re.compile(r"[\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000\t\r\n\f\v]+")
_LETTER_MAP = str.maketrans({"ي": "ی", "ى": "ی", "ك": "ک", "ة": "ه", "ۃ": "ه", "ە": "ه"})

MISSING_TOKENS = {
    "", "-", "--", "—", "–", "n/a", "na", "nan", "null", "none", "nil", "#n/a",
    "نامشخص", "ندارد", "نا مشخص", "نامعلوم", "خالی", "بدون مقدار",
}

MONTHS_FA = {
    "فروردین": 1, "اردیبهشت": 2, "خرداد": 3, "تیر": 4, "مرداد": 5, "شهریور": 6,
    "مهر": 7, "آبان": 8, "آذر": 9, "دی": 10, "بهمن": 11, "اسفند": 12,
}


# ---------------------------------------------------------------- text steps
def to_en_digits(s: str) -> str:
    return s.translate(_TO_EN)


def to_fa_digits(s: str) -> str:
    return s.translate(_TO_FA)


def convert_digits(s: str, target: str = "en") -> str:
    return to_fa_digits(s) if target == "fa" else to_en_digits(s)


def clean_spaces(s: str) -> str:
    """Rule R02: invisible chars, tatweel, diacritics, odd spaces, stray ZWNJ, repeated spaces."""
    import unicodedata
    # only Arabic presentation forms are decomposed; NFKC on everything would silently turn m² into m2, ½ into 1⁄2
    s = "".join(unicodedata.normalize("NFKC", ch) if (0xFB50 <= ord(ch) <= 0xFDFF or 0xFE70 <= ord(ch) <= 0xFEFF) else ch
                for ch in s)
    s = s.translate(_INVISIBLE)
    s = _CONTROL.sub("", s)
    s = _DIACRITICS.sub("", s)
    s = _SPACES.sub(" ", s)
    s = re.sub(ZWNJ + "{2,}", ZWNJ, s)
    s = re.sub(ZWNJ + r"(?= )|(?<= )" + ZWNJ, "", s)  # ZWNJ next to a space
    s = re.sub(r"^" + ZWNJ + "+|" + ZWNJ + "+$", "", s)  # at the edges
    s = re.sub(r" {2,}", " ", s).strip()
    return s


def unify_letters(s: str) -> str:
    """Rule R03: Arabic ي ى ك ة -> Persian ی ی ک ه."""
    return s.translate(_LETTER_MAP)


MISSING_STRICT = {"", "-", "--", "—", "–", "n/a", "na", "nan", "null", "none", "nil", "#n/a"}


def is_missing(s: str, strict: bool = False) -> bool:
    """strict=True is used for free-text/id columns: semantic words such as «نامشخص» and «ندارد» are preserved as content."""
    return s.strip().casefold() in (MISSING_STRICT if strict else MISSING_TOKENS)


# ------------------------------------------------------------------- numbers
_UNIT_WORDS = re.compile(r"(تومان|تومن|درصد|IRT|toman)", re.I)
_RIAL_WORDS = re.compile(r"(ریال|IRR|rial|rls)", re.I)
_GROUPED = re.compile(r"^\d{1,3}(,\d{3})+(\.\d+)?$")
_PLAIN = re.compile(r"^\d+(\.\d+)?$")


def parse_number(raw: str, strip_units: bool = True):
    """Return (value_str | None, status, note).  status: ok | invalid | ambiguous (rial unit)."""
    s = to_en_digits(clean_spaces(raw))
    if _RIAL_WORDS.search(s):
        return None, "ambiguous", "واحد «ریال» است؛ تبدیل خودکار به تومان انجام نمی‌شود"
    if strip_units:
        s = _UNIT_WORDS.sub("", s).strip()
    s = s.replace("٫", ".").replace("٬", ",").replace("،", ",").replace(" ", "")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s.startswith("-") or s.startswith("−"):
        neg, s = True, s[1:]
    if re.fullmatch(r"\d+/\d+", s):
        # Slash can represent a fraction, date fragment, or locale-specific decimal.
        return None, "ambiguous", "جداکنندهٔ / مبهم است؛ قالب عددی را صریحاً مشخص کنید"
    if "," in s:
        if not _GROUPED.match(s):
            return None, "invalid", "جداکنندهٔ هزارگان نامعتبر است"
        s = s.replace(",", "")
    if not _PLAIN.match(s):
        return None, "invalid", "مقدار عددی معتبر نیست"
    if "." in s:
        ip, fp = s.split(".")
        fp = fp.rstrip("0")
        s = (ip.lstrip("0") or "0") + ("." + fp if fp else "")
    else:
        s = s.lstrip("0") or "0"
    return ("-" + s) if neg and s != "0" else s, "ok", ""


# --------------------------------------------------------------------- dates
def _div(a, b):
    return a // b


def jalali_to_gregorian(jy, jm, jd):
    jy += 1595
    days = -355668 + (365 * jy) + (_div(jy, 33) * 8) + _div((jy % 33) + 3, 4) + jd
    days += ((jm - 1) * 31) if jm < 7 else (((jm - 7) * 30) + 186)
    gy = 400 * _div(days, 146097)
    days %= 146097
    if days > 36524:
        days -= 1
        gy += 100 * _div(days, 36524)
        days %= 36524
        if days >= 365:
            days += 1
    gy += 4 * _div(days, 1461)
    days %= 1461
    if days > 365:
        gy += _div(days - 1, 365)
        days = (days - 1) % 365
    gd = days + 1
    leap = (gy % 4 == 0 and gy % 100 != 0) or gy % 400 == 0
    sal = [0, 31, 29 if leap else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    gm = 0
    while gm < 13 and gd > sal[gm]:
        gd -= sal[gm]
        gm += 1
    return gy, gm, gd


def gregorian_to_jalali(gy, gm, gd):
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = (355666 + (365 * gy) + _div(gy2 + 3, 4) - _div(gy2 + 99, 100)
            + _div(gy2 + 399, 400) + gd + g_d_m[gm - 1])
    jy = -1595 + 33 * _div(days, 12053)
    days %= 12053
    jy += 4 * _div(days, 1461)
    days %= 1461
    if days > 365:
        jy += _div(days - 1, 365)
        days = (days - 1) % 365
    if days < 186:
        jm, jd = 1 + _div(days, 31), 1 + days % 31
    else:
        jm, jd = 7 + _div(days - 186, 30), 1 + (days - 186) % 30
    return jy, jm, jd


def valid_jalali(y, m, d) -> bool:
    if not (1 <= m <= 12 and 1 <= d <= 31 and 1200 <= y <= 1600):
        return False
    try:
        gy, gm, gd = jalali_to_gregorian(y, m, d)
        return gregorian_to_jalali(gy, gm, gd) == (y, m, d)
    except Exception:
        return False


def valid_gregorian(y, m, d) -> bool:
    try:
        _dt.date(y, m, d)
        return True
    except ValueError:
        return False


_DATE_SEP = re.compile(r"^(\d{1,4})[/\-.\s](\d{1,2})[/\-.\s](\d{1,4})$")
_DATE_NAME = re.compile(r"^(\d{1,2})\s+(\S+)\s+(\d{4})$")
_COMPACT = re.compile(r"^(\d{4})(\d{2})(\d{2})$")


def parse_date(raw: str, year_last_order=None):
    """Parse a date typed in either calendar.

    Returns (kind, (y, m, d), status, note) where kind is 'jalali' | 'gregorian' | None.
    status: ok | invalid | ambiguous.  Never guesses an ambiguous day/month order.
    """
    s = to_en_digits(clean_spaces(raw))
    s = re.sub(r"[T\s]\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?\s*(AM|PM)?$", "", s, flags=re.I).strip()
    s = s.replace("ي", "ی")

    y = m = d = None
    note = ""
    mm = _DATE_NAME.match(s)
    if mm and mm.group(2) in MONTHS_FA:
        d, m, y = int(mm.group(1)), MONTHS_FA[mm.group(2)], int(mm.group(3))
    else:
        mm = _COMPACT.match(s)
        if mm:
            y, m, d = int(mm.group(1)), int(mm.group(2)), int(mm.group(3))
        else:
            mm = _DATE_SEP.match(s)
            if not mm:
                return None, None, "invalid", "قالب تاریخ شناسایی نشد"
            a, b, c = mm.group(1), mm.group(2), mm.group(3)
            if len(a) == 4:
                y, m, d = int(a), int(b), int(c)
            elif len(c) == 4:
                y = int(c)
                ia, ib = int(a), int(b)
                if 1200 <= y <= 1600:  # Jalali year-last is always day/month in Iranian usage
                    d, m = ia, ib
                    note = "ترتیب روز/ماه/سال فرض شد"
                elif ia > 12:
                    d, m = ia, ib
                elif ib > 12:
                    m, d = ia, ib
                elif year_last_order == "DMY":
                    d, m = ia, ib
                elif year_last_order == "MDY":
                    m, d = ia, ib
                else:
                    return None, None, "ambiguous", "ترتیب روز و ماه مشخص نیست (مثلاً ۰۳/۰۴/۲۰۲۴)"
            else:
                return None, None, "ambiguous", "سال دو رقمی یا قالب مبهم؛ تقویم و قرن مشخص نیست"

    if 1200 <= y <= 1600:
        if valid_jalali(y, m, d):
            return "jalali", (y, m, d), "ok", note
        return None, None, "invalid", "تاریخ شمسی وجود ندارد (روز یا ماه نامعتبر)"
    if 1800 <= y <= 2200:
        if valid_gregorian(y, m, d):
            return "gregorian", (y, m, d), "ok", note
        return None, None, "invalid", "تاریخ میلادی وجود ندارد (روز یا ماه نامعتبر)"
    return None, None, "invalid", "سال خارج از بازهٔ پشتیبانی‌شده است"


def format_date(kind, ymd, output="jalali"):
    """Convert between calendars and format: jalali -> yyyy/mm/dd, gregorian -> yyyy-mm-dd."""
    y, m, d = ymd
    if output == "jalali":
        if kind == "gregorian":
            y, m, d = gregorian_to_jalali(y, m, d)
        return f"{y:04d}/{m:02d}/{d:02d}"
    if kind == "jalali":
        y, m, d = jalali_to_gregorian(y, m, d)
    return f"{y:04d}-{m:02d}-{d:02d}"


# -------------------------------------------------------------------- phones
def _strict_digits(raw, allowed_punctuation):
    """Convert Persian/Arabic digits while rejecting letters and unknown symbols."""
    if not isinstance(raw, str):
        return None
    translated = to_en_digits(raw)
    digits = []
    for char in translated:
        if "0" <= char <= "9":
            digits.append(char)
        elif char.isspace() or char in allowed_punctuation:
            continue
        else:
            return None
    return "".join(digits) if digits else None


def parse_phone(raw: str):
    """Iranian mobile/landline.  Returns (value | None, status, note)."""
    d = _strict_digits(raw, allowed_punctuation={"+", "-", "(", ")", "."})
    if d is None:
        return None, "invalid", "شمارهٔ تلفن شامل نویسهٔ غیرمجاز است"
    note = ""
    if d.startswith("0098"):
        d, note = "0" + d[4:], "پیش‌شمارهٔ کشور به ۰ تبدیل شد"
    elif d.startswith("98") and len(d) == 12:
        d, note = "0" + d[2:], "پیش‌شمارهٔ کشور به ۰ تبدیل شد"
    elif len(d) == 10 and d.startswith("9"):
        d, note = "0" + d, "صفر ابتدایی اضافه شد"
    if re.fullmatch(r"09\\d{9}", d) or re.fullmatch(r"0[1-8]\\d{9}", d):
        return d, "ok", note
    return None, "invalid", "شمارهٔ تلفن ایرانی معتبر نیست"


def parse_national_id(raw: str):
    """Iranian national code with checksum.  Returns (value | None, status, note)."""
    d = _strict_digits(raw, allowed_punctuation={"-"})
    if d is None:
        return None, "invalid", "کد ملی شامل نویسهٔ غیرمجاز است"
    note = ""
    if 8 <= len(d) < 10:
        d, note = d.zfill(10), "صفرهای ابتدایی بازگردانده شد"
    if len(d) != 10 or len(set(d)) == 1:
        return None, "invalid", "کد ملی باید ۱۰ رقم معتبر باشد"
    s = sum(int(d[i]) * (10 - i) for i in range(9)) % 11
    c = int(d[9])
    if (s < 2 and c == s) or (s >= 2 and c == 11 - s):
        return d, "ok", note
    return None, "invalid", "رقم کنترل کد ملی درست نیست"
