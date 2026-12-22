"""DataNegar core engine (reference implementation).

Principles
  * The input is never modified.  Every change is logged (before -> after).
  * Values that cannot be fixed with certainty are kept as-is and flagged, never guessed.
  * Rows are removed only when the caller explicitly asks (remove_empty_rows / remove_duplicates);
    the removed rows are always returned in `Result.removed`.
"""
from __future__ import annotations

import csv
import io
import os
import re
import zipfile
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation

import pandas as pd

from lineage import RecordLineage

from persian import (
    clean_spaces, unify_letters, convert_digits, is_missing, parse_number, parse_date,
    format_date, gregorian_to_jalali, parse_phone, parse_national_id, to_en_digits, FA_DIGITS, AR_DIGITS,
)

# ----------------------------------------------------------------- catalogue
RULES = {
    "R01": ("حذف ردیف‌های کاملاً خالی", "ردیفی که همهٔ سلول‌هایش خالی است شناسایی می‌شود؛ حذف فقط با تأیید کاربر.", "کم", True),
    "R02": ("پاک‌سازی فاصله و نویسه‌های نامرئی", "فاصلهٔ اضافی، فاصلهٔ غیرشکسته، نیم‌فاصلهٔ زائد، کشیده، اعراب و نویسه‌های نامرئی.", "کم", False),
    "R03": ("یکسان‌سازی حروف عربی و فارسی", "ي ى ← ی ، ك ← ک ، ة ← ه", "کم", False),
    "R04": ("یکسان‌سازی ارقام", "ارقام فارسی و عربی به انگلیسی (یا برعکس، به انتخاب کاربر).", "کم", False),
    "R05": ("یکسان‌سازی اعداد", "جداکنندهٔ هزارگان/اعشار، پرانتز منفی و حذف واحد پول (تومان، ریال).", "متوسط", False),
    "R06": ("استانداردسازی تاریخ", "تشخیص شمسی/میلادی و تبدیل به یک قالب؛ تاریخ مبهم تغییر داده نمی‌شود.", "بالا", False),
    "R07": ("استانداردسازی شمارهٔ تلفن", "+98، 0098 و نبودن صفر ابتدایی به قالب ۰۹xxxxxxxxx.", "کم", False),
    "R08": ("اعتبارسنجی کد ملی", "رقم کنترل بررسی می‌شود و صفرهای ابتدایی ازدست‌رفته در Excel بازمی‌گردند.", "کم", False),
    "R09": ("استانداردسازی مقدار خالی", "نشانگرهای قراردادی مانند n/a و خط تیره به خالی تبدیل می‌شوند؛ واژه‌های معنادار در ستون متنی حفظ می‌شوند.", "متوسط", False),
    "R10": ("شناسایی ردیف تکراری", "ردیف‌ها پس از استانداردسازی مقایسه می‌شوند (نه مقدار خام).", "کم", False),
    "R11": ("حذف تکراری‌ها", "نخستین ردیف هر گروه می‌ماند؛ حذف فقط با تأیید کاربر.", "بالا", True),
    "R12": ("جایگزینی مقادیر (نگاشت نام‌ها)", "مثلاً Tehran و طهران ← تهران.", "متوسط", False),
    "R13": ("بررسی تطابق محاسباتی", "مثلاً مبلغ کل باید با تعداد × قیمت برابر باشد؛ فقط هشدار می‌دهد و مقدار را تغییر نمی‌دهد.", "کم", False),
    "R14": ("تفکیک و ترکیب ستون‌ها", "جدا کردن یا چسباندن ستون‌ها با جداکنندهٔ دلخواه.", "کم", False),
    "R15": ("تبدیل نوع ستون", "تبدیل متن به عدد/تاریخ با همان قواعد بالا.", "کم", False),
    "R16": ("قواعد سفارشی", "جایگزینی با عبارت باقاعده (regex) برای هر ستون.", "متوسط", False),
}

DEFAULT_LIMITS = {"max_file_mb": 25, "max_rows": 200_000, "max_cols": 200, "max_files": 10,
                  "max_sheets": 20, "max_zip_entries": 10_000,
                  "max_zip_ratio": 200, "max_cell_chars": 250_000}


EXCEL_ERRORS = {"#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "#SPILL!", "#CALC!"}
FORMULA_MARK = "#محاسبه‌نشده#"      # placed by the reader where an Excel formula has no cached result


class DataNegarError(Exception):
    def __init__(self, code: str, message_fa: str):
        super().__init__(message_fa)
        self.code = code
        self.message_fa = message_fa


# --------------------------------------------------------------------- specs
@dataclass
class ColumnSpec:
    name: str
    type: str = "text"          # text | number | date | phone | national_id | id
    required: bool = False
    replacements: dict | None = None   # canonical -> [variants]
    min: float | None = None           # number columns: values below are flagged "out_of_range"
    max: float | None = None
    date_min: str | None = None        # date columns, Jalali "yyyy/mm/dd"
    date_max: str | None = None


@dataclass
class Options:
    digits: str = "en"                  # en | fa
    date_output: str = "jalali"         # jalali | gregorian
    unify_letters: bool = True
    strip_units: bool = True
    gregorian_year_last: str | None = None   # DMY | MDY for 03/04/2024-style dates
    remove_empty_rows: bool = False
    remove_duplicates: bool = False
    duplicate_keys: list | None = None
    checks: list = field(default_factory=list)   # [(target, a, b)] meaning target == a * b
    check_tolerance: float = 0.5


# ------------------------------------------------------------------- reading
_HINTS = {
    "national_id": ("کد ملی", "کدملی", "شماره ملی", "national"),
    "phone": ("موبایل", "تلفن", "همراه", "phone", "mobile", "tel", "cell"),
    "date": ("تاریخ", "date"),
    "number": ("تعداد", "قیمت", "مبلغ", "مقدار", "جمع", "هزینه", "price", "qty", "amount", "total", "quantity"),
    "id": ("شماره سفارش", "شناسه", "سریال", "کد ", "id", "شماره فاکتور"),
}


def _human_size(n):
    return f"{n / 1024 / 1024:.1f}"


def sniff_kind(path: str) -> str:
    """Decide the real file type from its bytes (never from the extension alone)."""
    with open(path, "rb") as f:
        head = f.read(512)
    if not head:
        raise DataNegarError("EMPTY_FILE", "فایل خالی است (هیچ بایتی ندارد).")
    probe = head.decode("utf-8-sig", errors="ignore").lstrip().lower()
    if re.match(r"^(?:<!doctype\s+html\b|<html\b|<head\b|<body\b)", probe):
        raise DataNegarError("UNSUPPORTED", "محتوای HTML پشتیبانی نمی‌شود؛ فقط فایل معتبر CSV یا XLSX پذیرفته می‌شود.")
    if head[:2] == b"MZ" or head[:4] == b"\x7fELF" or head[:2] == b"#!" or head[:4] in (b"\xca\xfe\xba\xbe", b"\xcf\xfa\xed\xfe"):
        raise DataNegarError("EXECUTABLE", "این فایل اجرایی است و پذیرفته نمی‌شود.")
    if head[:4] == b"\xd0\xcf\x11\xe0":
        raise DataNegarError("LEGACY_XLS", "فرمت قدیمی XLS به‌دلایل امنیتی پشتیبانی نمی‌شود. لطفاً فایل را در Excel با «Save As → XLSX» ذخیره کنید.")
    if head[:4] == b"PK\x03\x04":
        return "xlsx"
    if head[:5] == b"%PDF-":
        raise DataNegarError("UNSUPPORTED", "فایل PDF پشتیبانی نمی‌شود؛ فقط XLSX و CSV.")
    return "csv"


def decode_bytes(data: bytes):
    """Detect common encodings: UTF-8 (BOM or not), UTF-16, Windows-1256, and repair UTF-8 read as Latin-1."""
    if data[:3] == b"\xef\xbb\xbf":
        return data[3:].decode("utf-8"), "utf-8-sig"
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return data.decode("utf-16"), "utf-16"
    if b"\x00" in data[:4096]:
        raise DataNegarError("BINARY", "محتوای فایل متنی نیست؛ احتمالاً خراب یا باینری است.")
    try:
        text, enc = data.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        text, enc = data.decode("cp1256", errors="replace"), "cp1256"
        if "\ufffd" in text:
            raise DataNegarError("ENCODING", "کدگذاری فایل قابل تشخیص نیست. لطفاً آن را با UTF-8 ذخیره کنید.")
        return text, enc
    non_ascii = [c for c in text if ord(c) > 127]
    if non_ascii and sum(c in "ØÙÚÛ" for c in non_ascii) / len(non_ascii) > 0.3:
        try:  # UTF-8 text that was decoded as Latin-1 and saved again
            return text.encode("latin-1").decode("utf-8"), "utf-8 (mojibake repaired)"
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return text, enc


def _cell_to_str(v) -> str:
    import datetime as dt
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time(0) else v.isoformat(sep=" ")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v)



def _csv_quote_issue(text: str, delimiter: str):
    """Return a conservative CSV quote diagnostic, or None when quoting is valid.

    Only an unterminated quoted field at EOF is eligible for the explicit
    lenient-mode repair. Other malformed quote placement is rejected.
    Line numbers are physical, 1-based source lines.
    """
    in_quotes = False
    after_quote = False
    field_start = True
    line = 1
    record_start = 1
    i = 0
    while i < len(text):
        ch = text[i]
        if in_quotes:
            if ch == '"':
                if i + 1 < len(text) and text[i + 1] == '"':
                    i += 2
                    continue
                in_quotes = False
                after_quote = True
            elif ch == "\n":
                line += 1
            elif ch == "\r":
                if i + 1 >= len(text) or text[i + 1] != "\n":
                    line += 1
        else:
            if after_quote:
                if ch == delimiter:
                    after_quote = False
                    field_start = True
                elif ch in "\r\n":
                    after_quote = False
                    field_start = True
                    if ch == "\n" or (ch == "\r" and (i + 1 >= len(text) or text[i + 1] != "\n")):
                        line += 1
                    record_start = line
                else:
                    return {"kind": "characters_after_quote", "line": line, "record_start": record_start}
            elif ch == '"':
                if not field_start:
                    return {"kind": "quote_in_unquoted_field", "line": line, "record_start": record_start}
                in_quotes = True
                field_start = False
            elif ch == delimiter:
                field_start = True
            elif ch in "\r\n":
                field_start = True
                if ch == "\n" or (ch == "\r" and (i + 1 >= len(text) or text[i + 1] != "\n")):
                    line += 1
                record_start = line
            else:
                field_start = False
        i += 1
    if in_quotes:
        return {"kind": "unterminated_quote", "line": line, "record_start": record_start}
    return None

def read_file(path: str, limits: dict | None = None, csv_mode: str = "strict") -> dict:
    """Return {sheet_name: grid(list of rows of str)}.  CSV gives a single sheet named after the file."""
    lim = {**DEFAULT_LIMITS, **(limits or {})}
    if not os.path.isfile(path):
        raise DataNegarError("NOT_FOUND", "فایل پیدا نشد.")
    size = os.path.getsize(path)
    if size > lim["max_file_mb"] * 1024 * 1024:
        raise DataNegarError("TOO_BIG", f"حجم فایل ({_human_size(size)} مگابایت) از سقف مجاز ({lim['max_file_mb']} مگابایت) بیشتر است.")
    kind = sniff_kind(path)
    grids = {}
    if kind == "xlsx":
        try:
            with zipfile.ZipFile(path) as zf:
                infos = zf.infolist()
                names = {i.filename for i in infos}
                if "xl/workbook.xml" not in names:
                    raise DataNegarError("CORRUPT", "فایل ZIP است اما ساختار Excel ندارد؛ احتمالاً خراب است.")
                if len(infos) > lim["max_zip_entries"]:
                    raise DataNegarError("TOO_BIG", "تعداد اجزای داخلی فایل فشرده بیش از حد مجاز است.")
                if any(n.lower().endswith("vbaproject.bin") for n in names):
                    raise DataNegarError("MACRO", "فایل حاوی ماکرو است و برای امنیت پذیرفته نمی‌شود. آن را بدون ماکرو (XLSX) ذخیره کنید.")
                if sum(i.file_size for i in infos) > 400 * 1024 * 1024:
                    raise DataNegarError("TOO_BIG", "حجم محتوای فشرده‌نشدهٔ فایل بیش از حد مجاز است.")
                for info in infos:
                    if info.file_size and (not info.compress_size or info.file_size / info.compress_size > lim["max_zip_ratio"]):
                        raise DataNegarError("TOO_BIG", "نسبت فشرده‌سازی فایل غیرعادی و بالقوه خطرناک است.")
                from xml.etree import ElementTree as ET
                with zf.open("xl/workbook.xml") as workbook_xml:
                    sheet_count = sum(
                        1 for _, elem in ET.iterparse(workbook_xml, events=("end",))
                        if elem.tag.rsplit("}", 1)[-1] == "sheet"
                    )
                if sheet_count > lim["max_sheets"]:
                    raise DataNegarError("TOO_MANY_SHEETS", f"تعداد برگه‌ها از سقف مجاز ({lim['max_sheets']}) بیشتر است.")
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True, data_only=True)
        except DataNegarError:
            raise
        except Exception:
            raise DataNegarError("CORRUPT", "فایل Excel خراب است و باز نشد.")
        nones = {}
        for ws in wb.worksheets:
            rows, nn = [], set()
            for i, r in enumerate(ws.iter_rows(values_only=True)):
                if len(r) > lim["max_cols"]:
                    wb.close()
                    raise DataNegarError("TOO_MANY_COLS", f"تعداد ستون‌ها از سقف مجاز ({lim['max_cols']}) بیشتر است.")
                rows.append([_cell_to_str(c) for c in r])
                nn.update((i, j) for j, c in enumerate(r) if c is None)
                if len(rows) > lim["max_rows"] + 20:
                    wb.close()
                    raise DataNegarError("TOO_MANY_ROWS", f"تعداد ردیف‌ها از سقف مجاز ({lim['max_rows']}) بیشتر است.")
            grids[ws.title] = rows
            nones[ws.title] = nn
        wb.close()
        # a formula with no cached value (file never opened in Excel) would otherwise read as an empty cell
        wbf = load_workbook(path, read_only=True, data_only=False)
        for ws in wbf.worksheets:
            g = grids.get(ws.title, [])
            for i, r in enumerate(ws.iter_rows(values_only=True)):
                for j, v in enumerate(r):
                    if isinstance(v, str) and v.startswith("=") and (i, j) in nones.get(ws.title, ()) and i < len(g):
                        g[i] += [""] * (j + 1 - len(g[i]))
                        g[i][j] = FORMULA_MARK
        wbf.close()
        for name, rows in grids.items():
            while rows and not any(c.strip() for c in rows[-1]):
                rows.pop()
    else:
        with open(path, "rb") as f:
            data = f.read()
        text, enc = decode_bytes(data)
        if not text.strip():
            raise DataNegarError("EMPTY_FILE", "فایل خالی است (فقط فاصله یا خط خالی دارد).")
        sample = "\n".join(text.splitlines()[:20])
        try:
            delim = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
        except csv.Error:
            delim = ","
        if csv_mode not in ("strict", "lenient"):
            raise DataNegarError("BAD_CSV_MODE", "حالت CSV باید strict یا lenient باشد.")
        csv_warnings = []
        issue = _csv_quote_issue(text, delim)
        parse_text = text
        if issue:
            detail = f"خط {issue['line']} (شروع رکورد: خط {issue['record_start']})"
            if csv_mode != "lenient" or issue["kind"] != "unterminated_quote":
                raise DataNegarError("CSV_PARSE", f"ساختار نقل‌قول CSV در {detail} نامعتبر است؛ فایل بدون تغییر پذیرفته نشد. در صورت نیاز به ترمیم محدود، --lenient-csv را امتحان کنید.")
            parse_text += '"'
            csv_warnings.append(
                f"ترمیم محدود CSV: یک گیومهٔ بسته‌نشده در پایان فایل در {detail} بسته شد. "
                "ممکن است چند خط در یک سلول ادغام شده باشند؛ خروجی را حتماً دستی بازبینی کنید.")
        previous_field_limit = csv.field_size_limit()
        reader = None
        try:
            csv.field_size_limit(lim["max_cell_chars"])
            reader = csv.reader(io.StringIO(parse_text, newline=""), delimiter=delim, strict=True)
            rows = []
            for row in reader:
                if len(row) > lim["max_cols"]:
                    raise DataNegarError("TOO_MANY_COLS", f"تعداد ستون‌ها از سقف مجاز ({lim['max_cols']}) بیشتر است.")
                rows.append(row)
                if len(rows) > lim["max_rows"] + 20:
                    raise DataNegarError("TOO_MANY_ROWS", f"تعداد ردیف‌ها از سقف مجاز ({lim['max_rows']}) بیشتر است.")
        except csv.Error as ex:
            line = getattr(reader, "line_num", 0)
            raise DataNegarError("CSV_PARSE", f"ساختار CSV در حدود خط {line} خراب است؛ فایل بدون تغییر پذیرفته نشد.") from ex
        finally:
            csv.field_size_limit(previous_field_limit)
        while rows and not any(c.strip() for c in rows[-1]):
            rows.pop()
        grids[os.path.splitext(os.path.basename(path))[0]] = rows
        grids["__encoding__"] = enc
    meta_enc = grids.pop("__encoding__", None)
    if not any(any(c.strip() for c in r) for g in grids.values() for r in g):
        raise DataNegarError("EMPTY_FILE", "فایل هیچ داده‌ای ندارد.")
    for g in grids.values():
        if g and max(len(r) for r in g) > lim["max_cols"]:
            raise DataNegarError("TOO_MANY_COLS", f"تعداد ستون‌ها از سقف مجاز ({lim['max_cols']}) بیشتر است.")
    read_file.last_encoding = meta_enc
    read_file.last_warnings = csv_warnings if kind == "csv" else []
    read_file.last_kind = kind
    return grids


def _looks_data(v: str) -> bool:
    v = v.strip()
    if not v:
        return False
    return parse_number(v)[1] == "ok" or parse_date(v)[2] in ("ok", "ambiguous")


def detect_header_row(grid) -> int:
    width = max((len(r) for r in grid), default=0)
    for i, row in enumerate(grid[:15]):
        filled = [c for c in row if c.strip()]
        if len(filled) >= max(2, 0.6 * width) and sum(_looks_data(c) for c in filled) <= 0.2 * len(filled) and i + 1 < len(grid):
            return i
    return 0


def table_from_grid(grid, header_row: int | None = None, strict_width: bool = False):
    """Build a DataFrame (all strings).  Index = 1-based source row number.

    df.attrs["ragged"] = {row_number: note} lists rows whose field count does not match the header
    (extra values always; missing values only with strict_width=True, which is right for CSV)."""
    if header_row is None:
        header_row = detect_header_row(grid)
    width = max(len(r) for r in grid)
    hdr = grid[header_row]
    hw = max((j + 1 for j, h in enumerate(hdr) if h.strip()), default=len(hdr))
    ragged = {}
    ragged_positions = {}
    for k, r in enumerate(grid[header_row + 1:]):
        rn = header_row + 2 + k
        position = k
        eff = max((j + 1 for j, v in enumerate(r) if v.strip()), default=0)
        note = None
        if eff > hw:
            note = f"ردیف {eff - hw} مقدار بیشتر از تعداد ستون‌های عنوان دارد؛ احتمال جابه‌جایی ستون‌ها"
        elif strict_width and eff and len(r) < hw:
            note = f"ردیف فقط {len(r)} مقدار دارد ولی {hw} ستون عنوان وجود دارد؛ احتمال جابه‌جایی ستون‌ها"
        if note:
            ragged[rn] = note  # Backward-compatible source-row metadata.
            ragged_positions[position] = {"source_row": rn, "note": note}
    rows = [r + [""] * (width - len(r)) for r in grid]
    names, seen = [], {}
    for j, h in enumerate(rows[header_row]):
        n = unify_letters(clean_spaces(h)) or f"ستون_{j + 1}"
        if n in seen:
            seen[n] += 1
            n = f"{n}_{seen[n]}"
        else:
            seen[n] = 1
        names.append(n)
    body = rows[header_row + 1:]
    df = pd.DataFrame(body, columns=names, dtype=str)
    df.index = range(header_row + 2, header_row + 2 + len(body))
    keep = [c for c in df.columns if not (c.startswith("ستون_") and not df[c].str.strip().any())]
    df = df[keep]
    df.attrs["ragged"] = ragged
    # Zero-based physical positions are the authoritative row identity.
    df.attrs["ragged_positions"] = ragged_positions
    return df, header_row


def infer_specs(df: pd.DataFrame) -> list:
    specs = []
    for col in df.columns:
        vals = [v for v in df[col].tolist() if v.strip() and not is_missing(v)][:300]
        def frac(fn):
            return sum(fn(v) for v in vals) / len(vals) if vals else 0.0
        is_num = lambda v: parse_number(v)[1] == "ok"
        is_date = lambda v: parse_date(v)[2] in ("ok", "ambiguous")
        is_phone = lambda v: parse_phone(v)[1] == "ok"
        is_nid = lambda v: parse_national_id(v)[1] == "ok"
        name = col.casefold()
        hint = next((t for t, words in _HINTS.items() if any(w in name for w in words)), None)
        typ = "text"
        if hint == "id":
            typ = "id"
        elif hint == "national_id" and frac(is_nid) >= 0.5:
            typ = "national_id"
        elif hint == "phone" and frac(is_phone) >= 0.5:
            typ = "phone"
        elif hint == "date" and frac(is_date) >= 0.5:
            typ = "date"
        elif hint == "number" and frac(is_num) >= 0.5:
            typ = "number"
        elif vals:
            if frac(is_date) >= 0.8 and not frac(is_num) >= 0.8:
                typ = "date"
            elif frac(is_phone) >= 0.8:
                typ = "phone"
            elif frac(is_num) >= 0.9:
                typ = "number"
        if typ == "number":
            norm = [to_en_digits(clean_spaces(v)).replace(",", "").replace("٬", "") for v in vals]
            if any(re.match(r"^0\d", v) for v in norm):
                typ = "id"            # values like 0012345 are identifiers: converting them to numbers would drop the zeros
        spec = ColumnSpec(col, typ)
        if typ == "number" and hint == "number":
            spec.min = 0
        if typ == "date":
            spec.date_min, spec.date_max = "1380/01/01", "1460/12/29"
        specs.append(spec)
    return specs


# ------------------------------------------------------------------ cleaning
@dataclass
class Cell:
    value: str
    status: str                 # ok | missing | invalid | ambiguous
    rules: list
    note: str = ""
    flag: str = ""              # specific flag name when status != ok (formula_uncached, excel_error, out_of_range)
    warn: str = ""              # warning on an otherwise ok cell (leading_zero_lost, formula_like)


_NON_ASCII_DIGITS = re.compile(f"[{FA_DIGITS}{AR_DIGITS}]")


def _norm_key(s: str) -> str:
    return unify_letters(clean_spaces(s)).casefold()


def _out_digits(v: str, opt: Options) -> str:
    return convert_digits(v, "fa") if opt.digits == "fa" else v


def _tup(txt: str):
    return tuple(int(x) for x in txt.split("/"))


def clean_cell(raw: str, spec: ColumnSpec, opt: Options) -> Cell:
    raw = "" if raw is None else str(raw)
    if not raw.strip():
        return Cell("", "missing", [])
    stripped = raw.strip()
    if stripped == FORMULA_MARK:
        return Cell(raw, "invalid", [], "فرمول در Excel محاسبه نشده است؛ فایل را یک بار در Excel باز و ذخیره کنید", flag="formula_uncached")
    if stripped.upper() in EXCEL_ERRORS:
        return Cell(raw, "invalid", [], f"سلول حاوی خطای Excel است ({stripped})", flag="excel_error")
    t = spec.type
    if is_missing(clean_spaces(raw), strict=t in ("text", "id")):
        return Cell("", "missing", ["R09"], "مقدار نشانگر خالی بود")
    rules = []
    digits_changed = bool(_NON_ASCII_DIGITS.search(raw)) if opt.digits == "en" else bool(re.search(r"[0-9٠-٩]", raw))

    if t in ("text", "id"):
        s1 = clean_spaces(raw)
        if s1 != raw:
            rules.append("R02")
        s2 = unify_letters(s1) if opt.unify_letters else s1
        if s2 != s1:
            rules.append("R03")
        s3 = convert_digits(s2, opt.digits)
        if s3 != s2:
            rules.append("R04")
        if spec.replacements:
            k = _norm_key(s3)
            for canon, variants in spec.replacements.items():
                if k == _norm_key(canon) or k in {_norm_key(v) for v in variants}:
                    if canon != s3:
                        s3 = canon
                        rules.append("R12")
                    break
        warn = ""
        if s3[:1] in ("=", "@") or (s3[:1] in ("+", "-") and len(s3) > 1 and parse_number(s3)[1] != "ok"):
            warn = "formula_like"      # would be executed as a formula by Excel; exports neutralise it
        return Cell(s3, "ok", rules, warn=warn, note="متن مثل فرمول Excel شروع می‌شود" if warn else "")

    if t == "number":
        val, st, note = parse_number(raw, opt.strip_units)
        if st != "ok":
            return Cell(raw, st, [], note)
        warn = ""
        norm = to_en_digits(clean_spaces(raw)).replace(",", "").replace("٬", "")
        if re.match(r"^[-(−]?0\d", norm):
            warn, note = "leading_zero_lost", "صفرهای ابتدایی حذف شد؛ اگر این ستون شناسه یا شمارهٔ حساب است، نوع آن را «شناسه» بگذارید"
        dv = _dec(val)
        out = _out_digits(val, opt)
        if out != raw.strip():
            rules.append("R05")
        if digits_changed and "R05" not in rules:
            rules.append("R04")
        if dv is not None and ((spec.min is not None and dv < Decimal(str(spec.min))) or
                               (spec.max is not None and dv > Decimal(str(spec.max)))):
            return Cell(out, "out_of_range", rules, f"مقدار {val} خارج از بازهٔ مجاز این ستون است", flag="out_of_range", warn=warn)
        return Cell(out, "ok", rules, note, warn=warn)

    if t == "date":
        kind, ymd, st, note = parse_date(raw, opt.gregorian_year_last)
        if st != "ok":
            return Cell(raw, st, [], note)
        val = _out_digits(format_date(kind, ymd, opt.date_output), opt)
        if val != raw.strip():
            rules.append("R06")
        jt = ymd if kind == "jalali" else gregorian_to_jalali(*ymd)
        if (spec.date_min and jt < _tup(spec.date_min)) or (spec.date_max and jt > _tup(spec.date_max)):
            return Cell(val, "out_of_range", rules, "تاریخ خارج از بازهٔ مجاز این ستون است (احتمالاً اشتباه تایپی)", flag="out_of_range")
        return Cell(val, "ok", rules, note)

    if t == "phone":
        val, st, note = parse_phone(raw)
        if st != "ok":
            return Cell(raw, "invalid", [], note)
        val = _out_digits(val, opt)
        if val != raw.strip():
            rules.append("R07")
        return Cell(val, "ok", rules, note)

    if t == "national_id":
        val, st, note = parse_national_id(raw)
        if st != "ok":
            return Cell(raw, "invalid", [], note)
        val = _out_digits(val, opt)
        if val != raw.strip():
            rules.append("R08")
        return Cell(val, "ok", rules, note)

    raise DataNegarError("BAD_SPEC", f"نوع ستون «{t}» ناشناخته است.")


def _dec(v):
    try:
        return Decimal(v)
    except (InvalidOperation, TypeError):
        return None


@dataclass
class Result:
    clean: pd.DataFrame
    changes: pd.DataFrame
    flags: pd.DataFrame
    duplicates: pd.DataFrame
    removed: pd.DataFrame
    quality_before: dict
    quality_after: dict
    rule_counts: dict
    specs: list
    options: Options
    source_rows: int = 0


def _quality(rows_total, rows_empty, ncols, cells_empty, cells_invalid, cells_typed,
             rows_dup, cells_incons, cells_nonmissing, rows_usable):
    """Build bounded quality metrics and fail loudly on inconsistent raw counters.

    Counters are intentionally validated before ratios are calculated; clamping
    must not conceal an upstream counting defect.
    """
    counters = {"rows_total": rows_total, "rows_empty": rows_empty, "ncols": ncols,
                "cells_empty": cells_empty, "cells_invalid": cells_invalid,
                "cells_typed": cells_typed, "rows_dup": rows_dup,
                "cells_incons": cells_incons, "cells_nonmissing": cells_nonmissing,
                "rows_usable": rows_usable}
    if any(not isinstance(v, int) or v < 0 for v in counters.values()):
        raise AssertionError(f"Quality counters must be non-negative integers: {counters}")
    if rows_empty > rows_total or rows_dup > rows_total - rows_empty or rows_usable > rows_total - rows_empty:
        raise AssertionError(f"Inconsistent row quality counters: {counters}")
    rows_nonempty = rows_total - rows_empty
    cells_total = rows_nonempty * ncols
    if cells_empty > cells_total or cells_invalid > cells_typed or cells_incons > cells_nonmissing:
        raise AssertionError(f"Inconsistent cell quality counters: {counters}; cells_total={cells_total}")
    def ratio(bad, total):
        if total <= 0:
            if bad != 0:
                raise AssertionError(f"Nonzero bad count with zero denominator: bad={bad}, total={total}")
            return 1.0
        value = 1.0 - bad / total
        if not 0.0 <= value <= 1.0:
            raise AssertionError(f"Quality ratio outside [0, 1]: {value}; bad={bad}, total={total}")
        return value
    C, V = ratio(cells_empty, cells_total), ratio(cells_invalid, cells_typed)
    U, K = ratio(rows_dup, rows_nonempty), ratio(cells_incons, cells_nonmissing)
    score = round(100 * (0.30*C + 0.30*V + 0.20*U + 0.20*K), 1)
    return {"rows_total": rows_total, "rows_empty": rows_empty, "rows_nonempty": rows_nonempty, "cols": ncols,
            "cells_total": cells_total, "cells_empty": cells_empty, "cells_typed": cells_typed,
            "cells_invalid": cells_invalid, "rows_duplicate": rows_dup, "cells_nonmissing": cells_nonmissing,
            "cells_inconsistent": cells_incons, "rows_usable": rows_usable,
            "completeness": C, "validity": V, "uniqueness": U, "consistency": K, "score": score}


def _measure_quality(frame, specs, opt, duplicate_keys=None, ragged_rows=None, cell_cache=None, ragged_positions=None):
    """Aggregate quality by physical row position. Cell classification is shared
    with processing through clean_cell (and may reuse its cache); this function
    independently aggregates counts, duplicate positions, row usability, and
    calculation checks. It is not an independent second implementation of
    cell-cleaning semantics.
    """
    cols = list(frame.columns)
    spec_by = {s.name: s for s in specs}
    for c in cols:
        spec_by.setdefault(c, ColumnSpec(c))
    raw = frame.fillna("").astype(str)
    rows = list(raw.itertuples(index=False, name=None))
    empty_mask = [not any(str(v).strip() for v in row) for row in rows]
    rows_empty = sum(empty_mask)
    cells_empty = cells_nonmissing = cells_typed = cells_invalid = cells_incons = 0
    bad_positions, required_positions = set(), set()

    for pos, row in enumerate(rows):
        if empty_mask[pos]:
            continue
        for col_pos, c in enumerate(cols):
            spec, value = spec_by[c], row[col_pos]
            cache_key = (c, value)
            cell = cell_cache.get(cache_key) if cell_cache is not None else None
            if cell is None:
                cell = clean_cell(value, spec, opt)
                if cell_cache is not None:
                    cell_cache[cache_key] = cell
            if cell.status == "missing":
                cells_empty += 1
                if spec.required:
                    required_positions.add(pos)
                continue
            cells_nonmissing += 1
            typed = spec.type in ("number", "date", "phone", "national_id") or cell.status in ("invalid", "ambiguous", "out_of_range")
            if typed:
                cells_typed += 1
            if cell.status in ("invalid", "ambiguous", "out_of_range"):
                if typed:
                    cells_invalid += 1
                bad_positions.add(pos)
            if cell.rules:
                cells_incons += 1

    # Position metadata is authoritative; legacy label metadata remains supported.
    if ragged_positions is not None:
        ragged_pos_set = set(ragged_positions)
    else:
        row_labels = list(raw.index)
        label_to_position = {}
        for pos, label in enumerate(row_labels):
            label_to_position.setdefault(label, pos)
        ragged_pos_set = {
            label_to_position[label] for label in set(ragged_rows or ())
            if label in label_to_position
        }
    for pos in ragged_pos_set:
        if 0 <= pos < len(empty_mask) and not empty_mask[pos]:
            cells_typed += 1
            cells_invalid += 1
            bad_positions.add(pos)

    col_positions = {c: i for i, c in enumerate(cols)}
    keys = [k for k in (duplicate_keys or cols) if k in col_positions]
    key_positions = [col_positions[k] for k in keys]
    seen, dup_positions = set(), set()
    for pos, row in enumerate(rows):
        if empty_mask[pos]:
            continue
        key = tuple(str(row[j]).strip() for j in key_positions)
        if any(key) and key in seen:
            dup_positions.add(pos)
        else:
            seen.add(key)

    check_positions = [(col_positions[t], col_positions[a], col_positions[b])
                       for t, a, b in opt.checks
                       if {t, a, b} <= set(col_positions)]
    for target_pos, a_pos, b_pos in check_positions:
        for pos, row in enumerate(rows):
            if empty_mask[pos]:
                continue
            tv, av, bv = (_dec(row[j]) for j in (target_pos, a_pos, b_pos))
            if tv is not None and av is not None and bv is not None and abs(tv - av * bv) > Decimal(str(opt.check_tolerance)):
                bad_positions.add(pos)

    rows_nonempty = len(raw) - rows_empty
    usable = rows_nonempty - len(bad_positions | required_positions | dup_positions)
    return _quality(len(raw), rows_empty, len(cols), cells_empty, cells_invalid, cells_typed,
                    len(dup_positions), cells_incons, cells_nonmissing, max(0, usable))


QUALITY_FORMULA_FA = "امتیاز = ۱۰۰ × (۰٫۳×کامل‌بودن + ۰٫۳×اعتبار + ۰٫۲×یکتایی + ۰٫۲×یکدستی)"


def process(df: pd.DataFrame, specs: list | None = None, opt: Options | None = None) -> Result:
    """Analyse + clean. Physical row positions are the internal row identity."""
    opt = opt or Options()
    specs = specs or infer_specs(df)
    spec_by = {s.name: s for s in specs}
    cols = list(df.columns)
    for c in cols:
        spec_by.setdefault(c, ColumnSpec(c))

    raw = df.fillna("").astype(str)
    idx = list(raw.index)
    raw_rows = list(raw.itertuples(index=False, name=None))
    empty_flags = [not any(str(v).strip() for v in row) for row in raw_rows]
    rows_empty = sum(empty_flags)
    duplicate_index_labels = len(set(idx)) != len(idx)

    changes, flags = [], []
    out = {c: [] for c in cols}
    status = {c: [] for c in cols}
    cells_empty = cells_nonmissing = cells_incons = cells_typed = 0
    cells_typed_bad = 0
    bad_positions, missing_required_positions = set(), set()
    cache = {}

    for ridx, (row_i, row_values) in enumerate(zip(idx, raw_rows)):
        is_empty_row = empty_flags[ridx]
        for col_pos, c in enumerate(cols):
            v = row_values[col_pos]
            if is_empty_row:
                out[c].append("")
                status[c].append("missing")
                continue
            spec = spec_by[c]
            ck = (c, v)
            cell = cache.get(ck)
            if cell is None:
                cell = cache[ck] = clean_cell(v, spec, opt)
            out[c].append(cell.value)
            status[c].append(cell.status)
            if cell.status == "missing":
                cells_empty += 1
                if "R09" in cell.rules:
                    changes.append((row_i, c, "R09", v, "", ridx))
                if spec.required:
                    flags.append((row_i, c, "required_missing", "", "ستون الزامی خالی است", ridx))
                    missing_required_positions.add(ridx)
                continue
            cells_nonmissing += 1
            if spec.type in ("number", "date", "phone", "national_id") or cell.status in ("invalid", "ambiguous", "out_of_range"):
                cells_typed += 1
            if cell.status in ("invalid", "ambiguous"):
                cells_typed_bad += 1
                bad_positions.add(ridx)
                flags.append((row_i, c, cell.flag or cell.status, v, cell.note, ridx))
                continue
            if cell.rules:
                cells_incons += 1
                changes.append((row_i, c, "+".join(cell.rules), v, cell.value, ridx))
            if cell.status == "out_of_range":
                cells_typed_bad += 1
                bad_positions.add(ridx)
                flags.append((row_i, c, "out_of_range", cell.value, cell.note, ridx))
            if cell.warn:
                flags.append((row_i, c, cell.warn, v, cell.note, ridx))

    clean = pd.DataFrame(out, index=idx)
    input_lineage = (getattr(df, "attrs", None) or {}).get("record_lineage")
    if input_lineage is not None and len(input_lineage) != len(df):
        raise DataNegarError("BAD_LINEAGE", "تعداد شناسه‌های منشأ با تعداد ردیف‌های ورودی برابر نیست.")
    if input_lineage is not None and any(not isinstance(item, RecordLineage) for item in input_lineage):
        raise DataNegarError("BAD_LINEAGE", "ساختار شناسهٔ منشأ ردیف‌ها معتبر نیست.")

    attrs = getattr(df, "attrs", None) or {}
    positional_ragged = attrs.get("ragged_positions")
    if positional_ragged is not None:
        for pos, metadata in positional_ragged.items():
            if 0 <= pos < len(idx) and not empty_flags[pos]:
                source_row = metadata.get("source_row", idx[pos])
                note = metadata.get("note", "")
                flags.append((source_row, cols[0], "ragged", "", note, pos))
                bad_positions.add(pos)
                cells_typed_bad += 1
                cells_typed += 1
    else:
        # Backward compatibility for frames carrying only label-keyed metadata.
        label_to_position = {}
        for pos, label in enumerate(idx):
            label_to_position.setdefault(label, pos)
        for rn, note in attrs.get("ragged", {}).items():
            pos = label_to_position.get(rn)
            if pos is not None and not empty_flags[pos]:
                flags.append((rn, cols[0], "ragged", "", note, pos))
                bad_positions.add(pos)
                cells_typed_bad += 1
                cells_typed += 1

    # R13 checks use row tuples, so repeated index labels cannot alias rows.
    col_positions = {c: i for i, c in enumerate(cols)}
    check_positions = [(col_positions[t], col_positions[a], col_positions[b])
                       for t, a, b in opt.checks
                       if {t, a, b} <= set(col_positions)]
    clean_rows = list(clean.itertuples(index=False, name=None))
    for target_pos, a_pos, b_pos in check_positions:
        for ridx, row_values in enumerate(clean_rows):
            if empty_flags[ridx]:
                continue
            tv, av, bv = (_dec(row_values[j]) for j in (target_pos, a_pos, b_pos))
            if tv is None or av is None or bv is None:
                continue
            if abs(tv - av * bv) > Decimal(str(opt.check_tolerance)):
                row_i = idx[ridx]
                flags.append((row_i, cols[target_pos], "check_failed", row_values[target_pos],
                              f"{cols[target_pos]} ({tv}) با {cols[a_pos]} × {cols[b_pos]} ({av * bv}) برابر نیست", ridx))
                bad_positions.add(ridx)

    # Duplicate identity and grouping are positional; public labels remain visible.
    keys = [k for k in (opt.duplicate_keys or cols) if k in cols]
    key_positions = [col_positions[k] for k in keys]
    dup_rows, seen, groups = [], {}, {}
    for ridx, row_values in enumerate(clean_rows):
        if empty_flags[ridx]:
            continue
        key = tuple(row_values[j] for j in key_positions)
        if not any(key):
            continue
        if key in seen:
            gid = groups.setdefault(key, len(groups) + 1)
            dup_rows.append((ridx, gid, seen[key]))
        else:
            seen[key] = ridx

    # Raw duplicate count is also positional, for parity with quality snapshots.
    raw_seen, raw_dups, raw_dup_positions = set(), 0, set()
    for ridx, row_values in enumerate(raw_rows):
        if empty_flags[ridx]:
            continue
        key = tuple(str(row_values[j]).strip() for j in key_positions)
        if key in raw_seen:
            raw_dups += 1
            raw_dup_positions.add(ridx)
        else:
            raw_seen.add(key)

    rows_nonempty = len(idx) - rows_empty
    dup_positions = {r[0] for r in dup_rows}
    rows_usable_after = sum(
        1 for ridx in range(len(idx))
        if not empty_flags[ridx] and ridx not in bad_positions
        and ridx not in missing_required_positions and ridx not in dup_positions
    )

    # Remove by physical position, never by duplicated index label.
    removed = []
    drop_positions = set()
    if opt.remove_empty_rows:
        for ridx, row_i in enumerate(idx):
            if empty_flags[ridx]:
                drop_positions.add(ridx)
                removed.append((row_i, "R01", "ردیف کاملاً خالی", "", ridx))
    if opt.remove_duplicates:
        for ridx, gid, first_pos in dup_rows:
            row_i = idx[ridx]
            first_label = idx[first_pos]
            drop_positions.add(ridx)
            removed.append((row_i, "R11", f"تکراریِ ردیف {first_label}", " | ".join(raw_rows[ridx]), ridx))

    keep_positions = [pos for pos in range(len(idx)) if pos not in drop_positions]
    final = clean.iloc[keep_positions].copy()
    # Preserve each surviving row's original physical position for unambiguous exports.
    final.attrs["source_positions"] = [pos + 1 for pos in keep_positions]
    final.attrs["duplicate_index_labels"] = duplicate_index_labels
    if input_lineage is not None:
        final.attrs["record_lineage"] = [input_lineage[pos] for pos in keep_positions]
    report_positions = duplicate_index_labels

    def report_frame(records, columns):
        if report_positions:
            # Human-facing row positions are 1-based; internal positions remain 0-based.
            visible_records = [tuple(r[:-1]) + (r[-1] + 1,) for r in records]
            return pd.DataFrame(visible_records, columns=columns + ["موقعیت ردیف"])
        return pd.DataFrame([r[:-1] for r in records], columns=columns)

    duplicate_records = [(idx[pos], gid, idx[first_pos], pos) for pos, gid, first_pos in dup_rows]
    duplicates = report_frame(duplicate_records, ["ردیف", "گروه", "تکرارِ ردیف"])
    removed_df = report_frame(removed, ["ردیف", "قاعده", "دلیل", "محتوای اصلی"])
    if input_lineage is not None:
        removed_df.attrs["record_lineage"] = [input_lineage[item[-1]] for item in removed]
    changes_df = report_frame(changes, ["ردیف", "ستون", "قاعده", "قبل", "بعد"])
    flags_df = report_frame(flags, ["ردیف", "ستون", "نوع", "مقدار", "توضیح"])
    if input_lineage is not None:
        changes_df.attrs["record_lineage_by_position"] = {
            pos + 1: input_lineage[pos] for pos in range(len(input_lineage))
        }
        flags_df.attrs["record_lineage_by_position"] = {
            pos + 1: input_lineage[pos] for pos in range(len(input_lineage))
        }

    attrs = getattr(df, "attrs", None) or {}
    ragged_rows = set(attrs.get("ragged", {}).keys())
    ragged_positions = attrs.get("ragged_positions")
    q_before = _measure_quality(
        raw, [spec_by[c] for c in cols], opt, keys, ragged_rows, cache,
        ragged_positions=ragged_positions,
    )
    for c in cols:
        for value in set(out[c]):
            cache_key = (c, value)
            if cache_key not in cache:
                cache[cache_key] = clean_cell(value, spec_by[c], opt)
    q_after = _measure_quality(final, [spec_by[c] for c in cols], opt, keys, cell_cache=cache)

    rule_counts = {}
    for _, _, rule, _, _, _ in changes:
        for r in rule.split("+"):
            rule_counts[r] = rule_counts.get(r, 0) + 1
    if rows_empty:
        rule_counts["R01"] = rows_empty if opt.remove_empty_rows else 0
    if dup_rows:
        rule_counts["R10"] = len(dup_rows)
        if opt.remove_duplicates:
            rule_counts["R11"] = len(dup_rows)

    return Result(final, changes_df, flags_df, duplicates, removed_df, q_before, q_after,
                  rule_counts, [spec_by[c] for c in cols], opt, source_rows=len(idx))


# --------------------------------------------------------------------- merge
def stack(frames: dict, mappings: dict | None = None, source_col: str = "منبع"):
    """Append tables vertically while retaining aligned record lineage when supplied."""
    parts, report, lineage_parts = [], {"rows_per_source": {}, "unmapped_columns": {}}, []
    lineage_presence = [
        (getattr(df, "attrs", None) or {}).get("record_lineage") is not None
        for df in frames.values()
    ]
    if any(lineage_presence) and not all(lineage_presence):
        raise DataNegarError("BAD_LINEAGE", "برای ترکیب منشأها، همهٔ ورودی‌های stack باید اطلاعات منشأ داشته باشند.")
    for name, df in frames.items():
        m = (mappings or {}).get(name, {})
        d = df.rename(columns=m).copy()
        d.insert(0, "ردیف_منبع", list(df.index))
        d.insert(0, source_col, name)
        parts.append(d)
        if all(lineage_presence):
            refs = df.attrs["record_lineage"]
            if len(refs) != len(df) or any(not isinstance(item, RecordLineage) for item in refs):
                raise DataNegarError("BAD_LINEAGE", f"اطلاعات منشأ ورودی «{name}» با ردیف‌های آن سازگار نیست.")
            lineage_parts.extend(refs)
        report["rows_per_source"][name] = len(df)
    out = pd.concat(parts, ignore_index=True, sort=False).fillna("")
    if all(lineage_presence) and frames:
        out.attrs["record_lineage"] = lineage_parts
    first = set(parts[0].columns)
    for name, p in zip(frames, parts):
        extra = sorted(set(p.columns) - first)
        if extra:
            report["unmapped_columns"][name] = extra
    report["rows_total"] = len(out)
    report["rows_sum_of_sources"] = sum(report["rows_per_source"].values())
    return out, report


@dataclass
class JoinResult:
    merged: pd.DataFrame
    unmatched_left: pd.DataFrame
    unmatched_right: pd.DataFrame
    counts: dict


def join(left, right, left_on, right_on=None, how="left", key_types=None, opt: Options | None = None,
         on_duplicate_keys: str = "error"):
    """Join two tables on one or more validated keys.

    A join silently multiplies rows when the lookup side has repeated keys.
    on_duplicate_keys decides whether to raise, keep the first duplicate, or
    allow multiplication.
    """
    opt = opt or Options()
    if how not in ("inner", "left", "right", "outer"):
        raise DataNegarError("BAD_JOIN", "نوع اتصال باید inner، left، right یا outer باشد.")
    if on_duplicate_keys not in ("error", "first", "allow"):
        raise DataNegarError("BAD_JOIN", "on_duplicate_keys باید error، first یا allow باشد.")
    if not isinstance(left, pd.DataFrame) or not isinstance(right, pd.DataFrame):
        raise DataNegarError("BAD_JOIN", "هر دو ورودی اتصال باید DataFrame باشند.")

    def normalize_key_columns(value, label):
        if isinstance(value, str):
            columns = [value]
        elif isinstance(value, (list, tuple)):
            columns = list(value)
        else:
            raise DataNegarError("BAD_JOIN", f"{label} باید نام یک ستون یا فهرستی از نام ستون‌ها باشد.")
        if not columns:
            raise DataNegarError("BAD_JOIN", f"{label} نمی‌تواند خالی باشد.")
        if any(not isinstance(c, str) or not c.strip() for c in columns):
            raise DataNegarError("BAD_JOIN", f"همه اعضای {label} باید نام ستون متنی و غیرخالی باشند.")
        if len(set(columns)) != len(columns):
            raise DataNegarError("BAD_JOIN", f"در {label} نام ستون تکراری وجود دارد.")
        return columns

    left_on = normalize_key_columns(left_on, "left_on")
    right_on = left_on.copy() if right_on is None else normalize_key_columns(right_on, "right_on")
    if len(left_on) != len(right_on):
        raise DataNegarError("BAD_JOIN", "تعداد کلیدهای left_on و right_on باید برابر باشد.")

    allowed_key_types = {"text", "number", "date", "phone", "national_id", "id"}
    if key_types is None:
        key_types = ["text"] * len(left_on)
    elif not isinstance(key_types, (list, tuple)):
        raise DataNegarError("BAD_JOIN", "key_types باید فهرستی از نوع کلیدها باشد.")
    else:
        key_types = list(key_types)
    if len(key_types) != len(left_on):
        raise DataNegarError("BAD_JOIN", "تعداد key_types باید دقیقاً با تعداد کلیدهای اتصال برابر باشد.")
    if any(not isinstance(t, str) or t not in allowed_key_types for t in key_types):
        raise DataNegarError("BAD_JOIN", "نوع کلید نامعتبر است؛ انواع مجاز: text، number، date، phone، national_id و id.")

    for df, columns, side in ((left, left_on, "چپ"), (right, right_on, "راست")):
        if not df.columns.is_unique:
            raise DataNegarError("BAD_JOIN", f"نام ستون‌ها در جدول {side} یکتا نیست؛ ابتدا ستون‌های هم‌نام را اصلاح کنید.")
        missing = [c for c in columns if c not in df.columns]
        if missing:
            raise DataNegarError("BAD_JOIN", f"ستون‌های کلید در جدول {side} پیدا نشدند: {', '.join(missing)}")

    # Internal helper names must not overwrite user-provided data columns.
    helper_names = {"__lid", "__rid", "_merge"} | {f"__k{i}" for i in range(len(left_on))}
    collisions = (set(left.columns) | set(right.columns)) & helper_names
    if collisions:
        raise DataNegarError("BAD_JOIN", "نام ستون با فیلدهای داخلی اتصال تداخل دارد: " + ", ".join(sorted(collisions)))

    def keys(df, cols, tag):
        k = pd.DataFrame(index=df.index)
        for i, (c, t) in enumerate(zip(cols, key_types)):
            vals = []
            for j, v in enumerate(df[c].tolist()):
                cell = clean_cell(v, ColumnSpec(c, t), opt)
                vals.append(cell.value.casefold() if cell.status == "ok" else f"\\ue000{tag}{j}")
            k[f"__k{i}"] = vals
        return k

    L, R = left.copy(), right.copy()
    L["__lid"], R["__rid"] = range(len(L)), range(len(R))
    kl, kr = keys(L, left_on, "L"), keys(R, right_on, "R")
    L = pd.concat([L, kl], axis=1)
    R = pd.concat([R, kr], axis=1)
    kcols = list(kl.columns)

    def dup_keys(d, other):
        dd = d[d.duplicated(subset=kcols, keep=False)]
        return set(dd[kcols].itertuples(index=False, name=None)) & set(other[kcols].itertuples(index=False, name=None))

    dl, dr = dup_keys(L, R), dup_keys(R, L)
    lookup = {"inner": ("R",), "left": ("R",), "right": ("L",), "outer": ("L", "R")}[how]
    risky = {"L": dl, "R": dr}
    side_fa = {"L": "چپ", "R": "راست"}
    for side in lookup:
        if risky[side]:
            if on_duplicate_keys == "error":
                raise DataNegarError(
                    "DUP_KEYS",
                    f"در جدول {side_fa[side]} {len(risky[side])} کلید تکراری وجود دارد؛ این اتصال ردیف‌ها را ناخواسته زیاد می‌کند. "
                    "ابتدا تکراری‌ها را حذف کنید یا گزینهٔ «نگه‌داشتن نخستین ردیف» را انتخاب کنید.")
            if on_duplicate_keys == "first":
                if side == "L":
                    L = L.drop_duplicates(subset=kcols, keep="first")
                else:
                    R = R.drop_duplicates(subset=kcols, keep="first")
    merged = L.merge(R, on=kcols, how="outer", indicator=True, suffixes=("", "_راست"))
    ul = merged[merged["_merge"] == "left_only"]
    ur = merged[merged["_merge"] == "right_only"]
    both = merged[merged["_merge"] == "both"]
    sel = {"inner": both, "left": pd.concat([both, ul]), "right": pd.concat([both, ur]),
           "outer": merged}[how].sort_values(["__lid", "__rid"], na_position="last")
    helper = kcols + ["__lid", "__rid", "_merge"]
    drop_c = lambda d: d.drop(columns=[c for c in helper if c in d.columns])
    counts = {
        "left_rows": len(left), "right_rows": len(right), "result_rows": len(sel),
        "matched_rows": int(both["__lid"].nunique()), "unmatched_left": len(ul), "unmatched_right": len(ur),
        "left_duplicate_keys": len(dl), "right_duplicate_keys": len(dr),
        "right_key_duplicates": int(R.duplicated(subset=kcols).sum()),
        "duplicate_policy": on_duplicate_keys,
    }
    ul_out = drop_c(ul).dropna(axis=1, how="all") if len(ul) else drop_c(ul)
    ur_out = drop_c(ur).dropna(axis=1, how="all") if len(ur) else drop_c(ur)
    merged_out = drop_c(sel)
    # For same-named join keys, coalesce the right-side key into the left
    # key on right-only rows so outer joins expose one complete key column.
    for left_key, right_key in zip(left_on, right_on):
        right_output_key = f"{right_key}_راست"
        if left_key == right_key and left_key in merged_out.columns and right_output_key in merged_out.columns:
            merged_out[left_key] = merged_out[left_key].combine_first(merged_out[right_output_key])
            merged_out = merged_out.drop(columns=[right_output_key])
    merged_out = merged_out.astype(object).where(pd.notna(merged_out), "").reset_index(drop=True)
    left_lineage = (getattr(left, "attrs", None) or {}).get("record_lineage")
    right_lineage = (getattr(right, "attrs", None) or {}).get("record_lineage")
    for label, frame, refs in (("چپ", left, left_lineage), ("راست", right, right_lineage)):
        if refs is not None and (
            len(refs) != len(frame) or any(item is not None and not isinstance(item, RecordLineage) for item in refs)
        ):
            raise DataNegarError("BAD_LINEAGE", f"اطلاعات منشأ جدول {label} با ردیف‌های آن سازگار نیست.")
    if left_lineage is not None or right_lineage is not None:
        left_refs = [left_lineage[int(i)] if left_lineage is not None and pd.notna(i) else None
                     for i in sel["__lid"].tolist()]
        right_refs = [right_lineage[int(i)] if right_lineage is not None and pd.notna(i) else None
                      for i in sel["__rid"].tolist()]
        merged_out.attrs["left_record_lineage"] = left_refs
        merged_out.attrs["right_record_lineage"] = right_refs
        merged_out.attrs["record_lineage"] = [
            RecordLineage.merge(*(item for item in (lref, rref) if item is not None))
            if lref is not None or rref is not None else None
            for lref, rref in zip(left_refs, right_refs)
        ]
        if left_lineage is not None:
            ul_out.attrs["record_lineage"] = [
                left_lineage[int(i)] for i in ul["__lid"].tolist()
            ]
        if right_lineage is not None:
            ur_out.attrs["record_lineage"] = [
                right_lineage[int(i)] for i in ur["__rid"].tolist()
            ]
    return JoinResult(merged_out, ul_out.reset_index(drop=True),
                      ur_out.reset_index(drop=True), counts)


# --------------------------------------------------------------- transforms
def split_column(df, col, sep, new_names, maxsplit=None):
    out = df.copy()
    parts = out[col].str.split(sep, n=len(new_names) - 1 if maxsplit is None else maxsplit, expand=True).reindex(columns=range(len(new_names))).fillna("")
    for i, n in enumerate(new_names):
        out[n] = parts[i].str.strip()
    return out


def combine_columns(df, cols, new_name, sep=" "):
    out = df.copy()
    out[new_name] = out[cols].apply(lambda r: sep.join(v for v in r if str(v).strip()), axis=1)
    return out


def regex_replace(df, col, pattern, repl):
    """R16: returns (new_df, change_log)."""
    out = df.copy()
    log = []
    rx = re.compile(pattern)
    for pos, (i, v) in enumerate(out[col].items()):
        nv = rx.sub(repl, v)
        if nv != v:
            log.append((i, col, "R16", v, nv, pos))
    out[col] = [rx.sub(repl, v) for v in out[col]]
    return out, pd.DataFrame(log, columns=["ردیف", "ستون", "قاعده", "قبل", "بعد", "_pos"])


def replace_values(df, col, mapping):
    """R12: mapping = {canonical: [variants]}.  Matching ignores case, spaces and Arabic/Persian letter variants."""
    out = df.copy()
    lookup = {}
    for canon, variants in mapping.items():
        for v in [canon, *variants]:
            lookup[_norm_key(v)] = canon
    log, new = [], []
    for pos, (i, v) in enumerate(out[col].items()):
        canon = lookup.get(_norm_key(v)) if v.strip() else None
        if canon is not None and canon != v:
            log.append((i, col, "R12", v, canon, pos))
            new.append(canon)
        else:
            new.append(v)
    out[col] = new
    return out, pd.DataFrame(log, columns=["ردیف", "ستون", "قاعده", "قبل", "بعد", "_pos"])


def convert_type(df, col, to, opt: Options | None = None):
    """R15: convert one column with the standard rules; invalid cells are kept and reported."""
    opt = opt or Options()
    out = df.copy()
    log, bad = [], []
    new = []
    for i, v in out[col].items():
        cell = clean_cell(v, ColumnSpec(col, to), opt)
        new.append(cell.value if cell.status in ("ok", "missing") else v)
        if cell.status in ("invalid", "ambiguous"):
            bad.append((i, col, cell.status, v, cell.note))
        elif cell.value != v:
            log.append((i, col, "R15", v, cell.value))
    out[col] = new
    return out, pd.DataFrame(log, columns=["ردیف", "ستون", "قاعده", "قبل", "بعد"]), \
        pd.DataFrame(bad, columns=["ردیف", "ستون", "نوع", "مقدار", "توضیح"])


# ------------------------------------------------------------ configuration (JSON)
def config_to_dict(specs, opt: Options) -> dict:
    from dataclasses import asdict
    o = asdict(opt)
    o["checks"] = [list(c) for c in opt.checks]
    return {"version": 1, "options": o, "columns": [asdict(s) for s in specs]}


def config_from_dict(d: dict):
    try:
        o = dict(d.get("options", {}))
        o["checks"] = [tuple(c) for c in o.get("checks", [])]
        opt = Options(**o)
        specs = [ColumnSpec(**c) for c in d.get("columns", [])]
    except TypeError as ex:
        raise DataNegarError("BAD_CONFIG", f"فایل تنظیمات معتبر نیست: {ex}")
    return specs, opt
