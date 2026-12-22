"""Output writers.  The original input is never touched; results go to new files."""
import json
import os
from decimal import Decimal, InvalidOperation

import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter

from engine import RULES, QUALITY_FORMULA_FA, Result, parse_number

FONT = "Arial"
FILL_CHANGED = PatternFill("solid", fgColor="DDEBF7")     # value was standardised
FILL_PROBLEM = PatternFill("solid", fgColor="F8CBAD")     # could not be fixed safely: needs a human
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")        # fixed or kept, but look at it
FILL_DUP = PatternFill("solid", fgColor="E7E6E6")         # duplicate row (kept because removal was not requested)
PROBLEM_FLAGS = {"invalid", "ambiguous", "check_failed", "out_of_range", "formula_uncached", "excel_error", "ragged",
                 "required_missing"}
MAX_COMMENTS = 5000
HEAD_FILL = PatternFill("solid", fgColor="0B2A4A")
HEAD_FONT = Font(name=FONT, bold=True, color="FFFFFF")
INPUT_FONT = Font(name=FONT, color="0000FF")
BASE_FONT = Font(name=FONT)
TEXT_TYPES = {"phone", "national_id", "id", "date", "text"}

FLAG_FA = {"invalid": "نامعتبر", "ambiguous": "مبهم", "check_failed": "عدم تطابق محاسباتی",
           "required_missing": "ستون الزامی خالی", "formula_uncached": "فرمول محاسبه‌نشده", "excel_error": "خطای Excel",
           "out_of_range": "خارج از بازه", "ragged": "تعداد مقادیر ردیف با عنوان نمی‌خواند",
           "leading_zero_lost": "هشدار: صفر ابتدایی حذف شد", "formula_like": "هشدار: متن شبیه فرمول (خنثی شد)"}


def _sheet(wb, title, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.sheet_view.rightToLeft = True
    return ws


def _write_df(ws, df, widths=None, text_cols=()):
    for j, c in enumerate(df.columns, 1):
        cell = ws.cell(1, j, c)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            if isinstance(v, str):
                v = ILLEGAL_CHARACTERS_RE.sub("", v)       # raw values of rejected cells may hold control characters
            cell = ws.cell(i, j, v)
            if isinstance(v, str) and v[:1] == "=":
                cell.data_type = "s"          # never let imported text become a live formula
            cell.font = BASE_FONT
            if df.columns[j - 1] in text_cols:
                cell.number_format = "@"
    ws.freeze_panes = "A2"
    for j, c in enumerate(df.columns, 1):
        sample = [len(str(c))] + [len(str(v)) for v in df.iloc[:200, j - 1]]
        ws.column_dimensions[get_column_letter(j)].width = min(max(sample) + 3, 45) if widths is None else widths.get(c, 16)


def _native(df, specs):
    """Export numbers without silently losing precision beyond Excel's 15-digit limit.

    Values with at most 15 significant decimal digits remain numeric. Larger
    values are written as text because Excel cannot preserve their full
    precision as numeric cells. Identifier-like columns are never converted.
    """
    out = df.copy()
    for s in specs:
        if s.type != "number" or s.name not in out.columns:
            continue

        converted = []
        for value in out[s.name]:
            try:
                number = value if isinstance(value, Decimal) else Decimal(str(value).strip())
            except (InvalidOperation, TypeError, ValueError):
                converted.append(value)
                continue

            if not number.is_finite():
                converted.append(value)
                continue

            # Trailing zeroes do not consume significant-digit precision.
            significant = len(number.normalize().as_tuple().digits) if number else 1
            if significant > 15:
                # A string cell is the only safe Excel representation here.
                converted.append(str(number))
            elif number == number.to_integral_value():
                converted.append(int(number))
            else:
                # openpyxl accepts Decimal as a numeric cell without an
                # intermediate binary-float conversion.
                converted.append(number)

        # Object dtype prevents pandas from coercing mixed int/Decimal/text
        # values back to float and reintroducing precision loss.
        out[s.name] = pd.Series(converted, index=out.index, dtype=object)
    return out


def _quality_sheet(wb, r: Result):
    ws = _sheet(wb, "گزارش کیفیت")
    ws["A1"] = "گزارش کیفیت داده"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    for j, h in enumerate(["شاخص", "قبل از پاک‌سازی", "بعد از پاک‌سازی", "توضیح"], 1):
        c = ws.cell(3, j, h)
        c.fill, c.font = HEAD_FILL, HEAD_FONT
    qb, qa = r.quality_before, r.quality_after
    inputs = [
        ("ردیف‌های کل", "rows_total", "همهٔ ردیف‌های زیر سطر عنوان"),
        ("ردیف‌های کاملاً خالی", "rows_empty", ""),
        ("ردیف‌های غیرخالی", "rows_nonempty", ""),
        ("تعداد ستون‌ها", "cols", ""),
        ("سلول‌های کل", "cells_total", ""),
        ("سلول‌های خالی", "cells_empty", "شامل نشانگرهای قراردادیِ دادهٔ مفقود"),
        ("سلول‌های دارای نوع (عدد، تاریخ، تلفن، کد ملی)", "cells_typed", "فقط سلول‌های پرشده"),
        ("سلول‌های نامعتبر یا مبهم", "cells_invalid", "شامل عدم تطابق محاسباتی"),
        ("ردیف‌های تکراری", "rows_duplicate", "پس از مقایسهٔ استانداردشده؛ «قبل» با مقدار خام"),
        ("سلول‌های پرشده", "cells_nonmissing", ""),
        ("سلول‌های ناهمگون (نیازمند اصلاح)", "cells_inconsistent", "قالب یا حروف یا ارقام غیراستاندارد"),
        ("ردیف‌های آمادهٔ استفاده", "rows_usable", "بدون مشکل، بدون تکرار و بدون نیاز به اصلاح"),
    ]
    row = 4
    for label, key, note in inputs:
        ws.cell(row, 1, label)
        ws.cell(row, 2, qb[key]).font = INPUT_FONT
        ws.cell(row, 3, qa[key]).font = INPUT_FONT
        ws.cell(row, 4, note)
        row += 1
    # The engine computes every metric. Store numeric values rather than formulas
    # so previews, mobile spreadsheet apps and data_only readers all see them.
    ratios = [
        ("کامل‌بودن", "completeness", "۱ − سلول‌های خالی ÷ سلول‌های کل"),
        ("اعتبار", "validity", "۱ − سلول‌های نامعتبر ÷ سلول‌های دارای نوع"),
        ("یکتایی", "uniqueness", "۱ − ردیف‌های تکراری ÷ ردیف‌های غیرخالی"),
        ("یکدستی", "consistency", "۱ − سلول‌های ناهمگون ÷ سلول‌های پرشده"),
    ]
    for rr, (label, key, note) in enumerate(ratios, 17):
        ws.cell(rr, 1, label)
        for col, q in (("B", qb), ("C", qa)):
            ws[f"{col}{rr}"] = q[key]
            ws[f"{col}{rr}"].number_format = "0.0%"
        ws.cell(rr, 4, note)
    ws.cell(21, 1, "امتیاز کیفیت (از ۱۰۰)").font = Font(name=FONT, bold=True)
    ws.cell(22, 1, "درصد ردیف‌های آمادهٔ استفاده")
    for col, q in (("B", qb), ("C", qa)):
        ws[f"{col}21"] = q["score"]
        ws[f"{col}21"].font = Font(name=FONT, bold=True)
        ws[f"{col}22"] = q["rows_usable"] / q["rows_nonempty"] if q["rows_nonempty"] else 0.0
        ws[f"{col}22"].number_format = "0.0%"
    ws.cell(24, 1, QUALITY_FORMULA_FA)
    ws.cell(25, 1, "همهٔ شاخص‌ها در موتور داده‌نگار محاسبه و به‌صورت مقدار عددی ذخیره شده‌اند؛ وابسته به محاسبهٔ مجدد Excel نیستند.")
    for rr in range(4, 23):
        for col in "ABCD":
            if ws[f"{col}{rr}"].font.name != FONT:
                ws[f"{col}{rr}"].font = BASE_FONT
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 60
    for rr in range(4, 23):
        for col in "ABCD":
            if ws[f"{col}{rr}"].font.name != FONT:
                ws[f"{col}{rr}"].font = BASE_FONT


def _highlight(wb, ws, r: Result, data) -> dict:
    """Colour the data sheet by outcome; hover comments explain every problem cell.  Values are never touched."""
    col_ix = {c: j for j, c in enumerate(data.columns, 1)}
    by_position = bool(r.clean.attrs.get("duplicate_index_labels"))
    if by_position:        # repeated row labels: the physical source position is the only reliable identity
        row_ix = {p: i for i, p in enumerate(r.clean.attrs.get("source_positions", []), 2)}
        key_of = lambda row: row[-1]
    else:
        row_ix = {rn: i for i, rn in enumerate(r.clean.index, 2)}
        key_of = lambda row: row[0]
    painted, counts, comments = {}, {"changed": 0, "problem": 0, "warn": 0, "dup": 0}, 0
    for row in r.changes.itertuples(index=False):
        k = (row_ix.get(key_of(row)), col_ix.get(row[1]))
        if None not in k:
            painted[k] = FILL_CHANGED
    for row in r.flags.itertuples(index=False):
        k = (row_ix.get(key_of(row)), col_ix.get(row[1]))
        if None in k:
            continue
        problem = row[2] in PROBLEM_FLAGS
        painted[k] = FILL_PROBLEM if problem else FILL_WARN
        if comments < MAX_COMMENTS:
            txt = f"{FLAG_FA.get(row[2], row[2])}\n{row[4]}" + (f"\nمقدار اصلی: {str(row[3])[:200]}" if row[3] else "")
            cm = Comment(ILLEGAL_CHARACTERS_RE.sub("", txt), "داده‌نگر")
            cm.width, cm.height = 260, 110
            ws.cell(*k).comment = cm
            comments += 1
    dup_keys = r.duplicates.iloc[:, -1] if by_position and len(r.duplicates) else r.duplicates["ردیف"]
    dups = {row_ix[d] for d in dup_keys if d in row_ix}
    for (i, j), fill in painted.items():
        ws.cell(i, j).fill = fill
    for i in dups:
        for j in range(1, len(data.columns) + 1):
            if (i, j) not in painted:
                ws.cell(i, j).fill = FILL_DUP
    for (i, j), fill in painted.items():
        counts["changed" if fill is FILL_CHANGED else "problem" if fill is FILL_PROBLEM else "warn"] += 1
    counts["dup"] = len(dups)
    lg = _sheet(wb, "راهنمای رنگ‌ها")
    rows = [("رنگ", "معنی", "تعداد"),
            ("", "مقدار استانداردسازی شد (قبل و بعد در برگهٔ «گزارش تغییرات»)", counts["changed"]),
            ("", "قابل‌اصلاح امن نبود؛ مقدار اصلی دست‌نخورده ماند و نیاز به بررسی دارد (اشاره‌گر را روی سلول ببرید)", counts["problem"]),
            ("", "هشدار: مقدار پذیرفته شد ولی بررسی کنید (مثلاً صفر ابتدایی یا متن شبیه فرمول)", counts["warn"]),
            ("", "ردیف تکراری که چون حذف درخواست نشده بود نگه داشته شد", counts["dup"])]
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row, 1):
            c = lg.cell(i, j, v)
            c.font = HEAD_FONT if i == 1 else BASE_FONT
            if i == 1:
                c.fill = HEAD_FILL
    for i, f in zip(range(2, 6), (FILL_CHANGED, FILL_PROBLEM, FILL_WARN, FILL_DUP)):
        lg.cell(i, 1).fill = f
    lg.column_dimensions["A"].width = 8
    lg.column_dimensions["B"].width = 95
    lg.column_dimensions["C"].width = 10
    return counts


def _lineage_rows(frame):
    """Return a normalized, export-only view of row provenance; never alter customer columns."""
    refs = (getattr(frame, "attrs", None) or {}).get("record_lineage")
    if refs is None:
        return None
    if len(refs) != len(frame):
        raise ValueError("record_lineage length does not match exported rows")
    rows = []
    for output_row, lineage in enumerate(refs, 1):
        if lineage is None:
            rows.append({
                "output_row": output_row, "record_id": "", "source_id": "",
                "file_name": "", "file_hash": "", "sheet_name": "",
                "source_row_number": "",
            })
            continue
        for source in lineage.source_refs:
            rows.append({
                "output_row": output_row,
                "record_id": lineage.record_id,
                "source_id": source.source_id,
                "file_name": source.file_name,
                "file_hash": source.file_hash,
                "sheet_name": source.sheet_name or "",
                "source_row_number": source.source_row_number,
            })
    return rows


def write_xlsx(r: Result, path: str, source_name: str = "", highlight: bool = True):
    wb = Workbook()
    ws = _sheet(wb, "داده تمیز", first=True)
    data = _native(r.clean, r.specs)
    data.insert(0, "ردیف اصلی", list(r.clean.index))
    if r.clean.attrs.get("duplicate_index_labels"):
        data.insert(1, "موقعیت ردیف", r.clean.attrs.get("source_positions", list(range(1, len(data) + 1))))
    text_cols = {s.name for s in r.specs if s.type in TEXT_TYPES}
    _write_df(ws, data, text_cols=text_cols)
    provenance = _lineage_rows(r.clean)
    if provenance is not None:
        ws_lineage = _sheet(wb, "منشأ ردیف‌ها")
        provenance_df = pd.DataFrame(provenance, columns=[
            "output_row", "record_id", "source_id", "file_name",
            "file_hash", "sheet_name", "source_row_number",
        ])
        provenance_df.columns = [
            "ردیف خروجی", "شناسه رکورد", "شناسه منبع", "نام فایل",
            "هش فایل", "نام Sheet", "شماره ردیف در منبع",
        ]
        _write_df(ws_lineage, provenance_df, text_cols={"شناسه رکورد", "شناسه منبع", "نام فایل", "هش فایل", "نام Sheet"})
    hl_counts = _highlight(wb, ws, r, data) if highlight else None
    _quality_sheet(wb, r)

    ws = _sheet(wb, "گزارش تغییرات")
    ch = r.changes.copy()
    ch["قاعده"] = ch["قاعده"].map(lambda x: " + ".join(f"{k} {RULES[k][0]}" for k in x.split("+")))
    _write_df(ws, ch if len(ch) else pd.DataFrame(columns=r.changes.columns), text_cols={"قبل", "بعد"})

    ws = _sheet(wb, "مشکلات و هشدارها")
    fl = r.flags.copy()
    fl["نوع"] = fl["نوع"].map(lambda x: FLAG_FA.get(x, x))
    _write_df(ws, fl if len(fl) else pd.DataFrame(columns=r.flags.columns), text_cols={"مقدار"})

    ws = _sheet(wb, "ردیف‌های تکراری")
    _write_df(ws, r.duplicates if len(r.duplicates) else pd.DataFrame(columns=r.duplicates.columns))

    if len(r.removed):
        ws = _sheet(wb, "ردیف‌های حذف‌شده")
        _write_df(ws, r.removed, text_cols={"محتوای اصلی"})

    ws = _sheet(wb, "قواعد اجراشده")
    rc = pd.DataFrame([(k, RULES[k][0], RULES[k][1], v) for k, v in sorted(r.rule_counts.items())],
                      columns=["کد", "قاعده", "شرح", "تعداد موارد"])
    _write_df(ws, rc, widths={"کد": 8, "قاعده": 36, "شرح": 70, "تعداد موارد": 14})
    if "راهنمای رنگ‌ها" in wb.sheetnames:       # keep the legend last so sheet order stays stable
        wb.move_sheet("راهنمای رنگ‌ها", offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("راهنمای رنگ‌ها"))
    wb.save(path)
    return path


def write_csv(r: Result, path: str):
    """UTF-8 with BOM so Excel shows Persian correctly."""
    out = r.clean.copy()
    provenance = _lineage_rows(r.clean)
    if provenance is not None:
        by_output_row = {}
        for item in provenance:
            by_output_row.setdefault(item["output_row"], []).append({
                key: value for key, value in item.items()
                if key != "output_row"
            })
        out["شناسه رکورد"] = [
            (refs[0]["record_id"] if refs else "") for refs in
            [by_output_row.get(i, []) for i in range(1, len(out) + 1)]
        ]
        out["منشأ ردیف (JSON)"] = [
            json.dumps(by_output_row.get(i, []), ensure_ascii=False, separators=(",", ":"))
            for i in range(1, len(out) + 1)
        ]
    if r.clean.attrs.get("duplicate_index_labels"):
        out.insert(0, "ردیف اصلی", list(r.clean.index))
        out.insert(1, "موقعیت ردیف", r.clean.attrs.get("source_positions", list(range(1, len(out) + 1))))
    # Neutralize spreadsheet formulas in every textual output cell, regardless of inferred column type.
    # Leading whitespace/control characters are ignored when detecting a formula prefix.
    numeric_columns = {s.name for s in r.specs if s.type == "number"}

    def safe_csv_value(value, column_name):
        if not isinstance(value, str):
            return value
        # A genuine negative number is data, not a formula. Keep it numeric-looking;
        # strings such as "-2+3" still fail numeric parsing and are neutralized.
        if column_name in numeric_columns and value.startswith("-") and parse_number(value)[1] == "ok":
            return value
        probe = value.lstrip(" \t\r\n\v\f\x00")
        if value[:1] in ("\t", "\r", "\n") or (probe and probe[0] in ("=", "+", "-", "@")):
            return "'" + value
        return value

    for column_name in out.columns:
        out[column_name] = out[column_name].map(lambda value: safe_csv_value(value, column_name))
    out.to_csv(path, index=False, encoding="utf-8-sig")
    return path


def summary_fa(r: Result, source_name: str = "") -> str:
    qb, qa = r.quality_before, r.quality_after
    f = lambda v: f"{v:,}"
    lines = [f"# گزارش خلاصهٔ پاک‌سازی {('— ' + source_name) if source_name else ''}", ""]
    lines += [
        f"- ردیف‌های خوانده‌شده: {f(r.source_rows)} (خالی: {qb['rows_empty']}) | ردیف‌های خروجی: {f(len(r.clean))}",
        f"- تغییرات اعمال‌شده: {f(len(r.changes))} سلول (هیچ مقدار نامطمئنی بازنویسی نشد)",
        f"- هشدار و مشکل: {f(len(r.flags))} مورد (در برگهٔ «مشکلات و هشدارها»)",
        f"- ردیف تکراری شناسایی‌شده: {f(len(r.duplicates))}"
        + (" — حذف شد (با تأیید کاربر)" if r.options.remove_duplicates else " — حذف نشد، فقط علامت‌گذاری شد"),
        f"- امتیاز کیفیت: {qb['score']} ← {qa['score']} از ۱۰۰",
        f"- ردیف‌های آمادهٔ استفاده: {qa['rows_usable']} از {qa['rows_nonempty']}",
        "", "## قواعد اجراشده"]
    for k, v in sorted(r.rule_counts.items()):
        lines.append(f"- {k} {RULES[k][0]}: {v}")
    lines += ["", QUALITY_FORMULA_FA]
    return "\n".join(lines)


def write_all(r: Result, out_dir: str, base: str, source_name: str = "", highlight: bool = True):
    os.makedirs(out_dir, exist_ok=True)
    paths = {
        "xlsx": write_xlsx(r, os.path.join(out_dir, f"{base}_clean.xlsx"), source_name, highlight),
        "csv": write_csv(r, os.path.join(out_dir, f"{base}_clean.csv")),
    }
    p = os.path.join(out_dir, f"{base}_summary.md")
    open(p, "w", encoding="utf-8").write(summary_fa(r, source_name))
    paths["summary"] = p
    return paths
