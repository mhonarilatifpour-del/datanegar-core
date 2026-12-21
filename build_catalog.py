"""Build rules_catalog.xlsx; every before/after example is produced by the real engine, not typed by hand."""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "engine"))
import engine as E
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

opt = E.Options()
def ex(raw, typ, **kw):
    c = E.clean_cell(raw, E.ColumnSpec("x", typ, **kw), opt)
    return raw, (c.value if c.value != "" else "(خالی)"), c.status

EXAMPLES = {
 "R02": [ex("  علی\u00a0 رضایی\u200c ", "text")],
 "R03": [ex("كيميا", "text")],
 "R04": [ex("کد ۱۲۳", "text"), ex("٣٤٥", "number")],
 "R05": [ex("۱٬۲۵۰٬۰۰۰ تومان", "number"), ex("12/5", "number"), ex("100 ریال", "number")],
 "R06": [ex("12 خرداد 1405", "date"), ex("2026-06-02", "date"), ex("03/04/2024", "date"), ex("1405/13/05", "date")],
 "R07": [ex("+98 912 345 6789", "phone"), ex("9123456789", "phone"), ex("0912345", "phone")],
 "R08": [ex("13542419", "national_id"), ex("1234567890", "national_id")],
 "R09": [ex("نامشخص", "text"), ex("-", "number")],
 "R12": [ex("Tehran", "text", replacements={"تهران": ["Tehran", "طهران"]})],
}
NOTES = {
 "R06": "قراردادها: سال ۱۲۰۰–۱۶۰۰ شمسی، ۱۸۰۰–۲۲۰۰ میلادی. سال‌آخر شمسی همیشه روز/ماه/سال فرض می‌شود و در یادداشت ثبت می‌شود. ترتیب روز و ماه در میلادیِ سال‌آخر فقط وقتی یکی بزرگ‌تر از ۱۲ باشد یا کاربر انتخاب کند تعیین می‌شود؛ وگرنه «مبهم» و بدون تغییر.",
 "R05": "«ریال» هرگز بی‌صدا به تومان تبدیل نمی‌شود (مبهم). عدد دارای «/» (مثل 12/5) مبهم است: ممکن است اعشار، کسر یا تاریخ باشد. اعداد بدون الگوی درست هزارگان (مثل 1,25) نامعتبرند.",
 "R08": "صفرهای ابتدایی که Excel حذف کرده فقط برای ۸ و ۹ رقم بازگردانده می‌شود و در گزارش ثبت می‌شود.",
 "R13": "نمونه: مبلغ کل ≠ تعداد × قیمت واحد ← فقط هشدار؛ مقدار تغییر نمی‌کند.",
}
IMPL = {"R01":"process(remove_empty_rows)","R02":"persian.clean_spaces","R03":"persian.unify_letters","R04":"persian.convert_digits",
 "R05":"persian.parse_number","R06":"persian.parse_date / format_date","R07":"persian.parse_phone","R08":"persian.parse_national_id",
 "R09":"persian.is_missing","R10":"process → duplicates","R11":"process(remove_duplicates)","R12":"ColumnSpec.replacements",
 "R13":"Options.checks","R14":"split_column / combine_columns","R15":"convert_type","R16":"regex_replace"}
ST = {"missing": "به خالی تبدیل و ثبت می‌شود", "ok": "اعمال می‌شود", "invalid": "نامعتبر؛ بدون تغییر + هشدار", "ambiguous": "مبهم؛ بدون تغییر + هشدار"}

wb = Workbook(); ws = wb.active; ws.title = "قواعد پاک‌سازی"; ws.sheet_view.rightToLeft = True
H = ["کد", "قاعده", "شرح", "ریسک", "نیاز به تأیید کاربر", "نمونه قبل", "نمونه بعد", "رفتار", "پیاده‌سازی", "نکته"]
for j, h in enumerate(H, 1):
    c = ws.cell(1, j, h); c.fill = PatternFill("solid", fgColor="0B2A4A"); c.font = Font(name="Arial", bold=True, color="FFFFFF")
r = 2
for code, (name, desc, risk, confirm) in E.RULES.items():
    rows = EXAMPLES.get(code) or [("", "", "")]
    for k, (a, b, st) in enumerate(rows):
        vals = [code, name, desc, risk, "بله" if confirm else "خیر", a, b, ST.get(st, "") if a else "", IMPL[code], NOTES.get(code, "") if k == 0 else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v); c.font = Font(name="Arial"); c.alignment = Alignment(wrap_text=True, vertical="top")
            if j in (6, 7): c.number_format = "@"
        r += 1
for col, w in zip("ABCDEFGHIJ", [7, 30, 50, 9, 12, 26, 20, 26, 28, 60]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"

w2 = wb.create_sheet("اصول محصول"); w2.sheet_view.rightToLeft = True
P = ["هیچ دادهٔ اصلی تغییر نمی‌کند؛ خروجی همیشه فایل جدید است.",
     "هر تغییر سلولی با «قبل / بعد / قاعده» ثبت می‌شود.",
     "مقدار نامطمئن حدس زده نمی‌شود: بدون تغییر می‌ماند و در «مشکلات و هشدارها» می‌آید.",
     "ردیف فقط با درخواست صریح حذف می‌شود و ردیف‌های حذف‌شده در برگهٔ جدا می‌مانند.",
     "تکراری‌ها پس از استانداردسازی مقایسه می‌شوند، نه روی مقدار خام (تکراریِ پنهان در قالب‌های متفاوت پیدا می‌شود).",
     "اجرای دوباره روی خروجی هیچ تغییری نمی‌دهد (idempotent) و تست می‌شود.",
     E.QUALITY_FORMULA_FA,
     "کامل‌بودن = ۱ − خالی÷کل | اعتبار = ۱ − نامعتبر÷دارای‌نوع | یکتایی = ۱ − تکراری÷غیرخالی | یکدستی = ۱ − ناهمگون÷پرشده"]
w2.cell(1, 1, "اصول و فرمول کیفیت").font = Font(name="Arial", bold=True, size=13)
for i, t in enumerate(P, 3):
    w2.cell(i, 1, t).font = Font(name="Arial")
w2.column_dimensions["A"].width = 120
out = os.environ.get("DN_OUT", "output"); os.makedirs(out, exist_ok=True)
wb.save(os.path.join(out, "rules_catalog.xlsx")); print("ok")
