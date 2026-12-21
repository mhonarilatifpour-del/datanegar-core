"""Generate realistic messy Persian/English Excel + CSV samples from a known ground truth.

Messy cells are produced by REVERSIBLE corruptions (digit styles, Arabic letters, date formats, phone formats,
price formats, whitespace) plus a fixed set of UNFIXABLE problems (invalid/ambiguous dates, invalid phones,
missing values, rial prices, duplicates, empty rows, total mismatches).  A manifest.json records exactly what
was injected, so the tests can compare the engine's output with the truth.
"""
import datetime as dt
import json
import os
import random
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "engine"))
import pandas as pd  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from persian import jalali_to_gregorian, MONTHS_FA, FA_DIGITS, AR_DIGITS  # noqa: E402

OUT = os.path.join(HERE, "data")
os.makedirs(OUT, exist_ok=True)
rnd = random.Random(1405)

FIRST = ["علی", "محمد", "زهرا", "فاطمه", "رضا", "مریم", "حسین", "سارا", "امیر", "نرگس", "کیمیا", "یاسمن", "مهدی", "ندا", "پویا"]
LAST = ["رضایی", "احمدی", "کریمی", "حسینی", "موسوی", "صادقی", "یزدانی", "کاظمی", "نوری", "قاسمی"]
CITIES = {"تهران": ["Tehran", "TEHRAN", "طهران"], "اصفهان": ["Isfahan", "Esfahan"], "شیراز": ["Shiraz"],
          "مشهد": ["Mashhad", "mashad"], "تبریز": ["Tabriz"]}
PRODUCTS = [("کفش ورزشی", 1_250_000), ("کیف چرم", 2_800_000), ("پیراهن مردانه", 890_000),
            ("شلوار جین", 1_150_000), ("کاپشن زمستانی", 3_400_000), ("روسری نخی", 420_000)]
COLS = ["شماره سفارش", "تاریخ سفارش", "نام مشتری", "موبایل", "شهر", "کالا", "تعداد", "قیمت واحد (تومان)", "مبلغ کل"]


def nid(prefix9: str) -> str:
    s = sum(int(prefix9[i]) * (10 - i) for i in range(9)) % 11
    return prefix9 + str(s if s < 2 else 11 - s)


# ----------------------------------------------------------------- customers
customers = []
used = set()
for i in range(25):
    while True:
        phone = "09" + "".join(rnd.choice("0123456789") for _ in range(9))
        if phone not in used:
            used.add(phone)
            break
    nine = ("00" if i < 3 else "") + "".join(rnd.choice("0123456789") for _ in range(9 if i >= 3 else 7))
    customers.append({"name": f"{rnd.choice(FIRST)} {rnd.choice(LAST)}", "phone": phone,
                      "nid": nid(nine), "city": rnd.choice(list(CITIES))})


# ------------------------------------------------------------- corruptions
def digits(s, style):
    if style == "fa":
        return s.translate({ord(str(i)): FA_DIGITS[i] for i in range(10)})
    if style == "ar":
        return s.translate({ord(str(i)): AR_DIGITS[i] for i in range(10)})
    return s


def dstyle():
    return rnd.choice(["en", "en", "fa", "ar"])


def arabic_letters(s):
    return s.replace("ی", "ي").replace("ک", "ك") if rnd.random() < 0.5 else s


def noise(s):
    r = rnd.random()
    if r < 0.15:
        return "  " + s + " "
    if r < 0.25:
        return s.replace(" ", "  ")
    if r < 0.33:
        return s.replace(" ", "\u00a0")
    if r < 0.40:
        return s + "\u200c"
    return s


def mess_date(jy, jm, jd, allow_real=False):
    gy, gm, gd = jalali_to_gregorian(jy, jm, jd)
    choices = ["slash", "dash", "dot", "name", "compact", "greg_iso", "dayfirst"]
    if allow_real:
        choices += ["real"] * 3
    k = rnd.choice(choices)
    if k == "real":
        return dt.datetime(gy, gm, gd)
    if k == "greg_iso":
        return digits(f"{gy:04d}-{gm:02d}-{gd:02d}", dstyle())
    name = [n for n, v in MONTHS_FA.items() if v == jm][0]
    txt = {"slash": f"{jy}/{jm:02d}/{jd:02d}", "dash": f"{jy}-{jm}-{jd}", "dot": f"{jy}.{jm:02d}.{jd:02d}",
           "name": f"{jd} {name} {jy}", "compact": f"{jy}{jm:02d}{jd:02d}",
           "dayfirst": f"{jd:02d}/{jm:02d}/{jy}"}[k]
    return digits(txt, dstyle())


def mess_number(n):
    k = rnd.choice(["plain", "comma", "fa_comma", "comma_toman", "fa_plain", "ar_comma"])
    return {"plain": str(n), "comma": f"{n:,}", "fa_comma": digits(f"{n:,}", "fa").replace(",", "٬"),
            "comma_toman": f"{n:,} تومان", "fa_plain": digits(str(n), "fa"),
            "ar_comma": digits(f"{n:,}", "ar").replace(",", "٬")}[k]


def mess_phone(p):
    a, b, c = p[1:4], p[4:7], p[7:]
    k = rnd.choice(["plain", "nozero", "plus98", "0098", "spaced", "dashed"])
    txt = {"plain": p, "nozero": p[1:], "plus98": f"+98 {a} {b} {c}", "0098": f"0098-{a}-{b}{c}",
           "spaced": f"0{a} {b} {c}", "dashed": f"0{a}-{b}-{c}"}[k]
    return digits(txt, dstyle())


# ------------------------------------------------------------ ground truth
truth = []
for i in range(60):
    c = rnd.choice(customers)
    prod, price = rnd.choice(PRODUCTS)
    qty = rnd.randint(1, 5)
    jm = rnd.randint(1, 9)
    jd = rnd.randint(1, 29)
    truth.append({
        "شماره سفارش": f"ORD-{1001 + i}", "تاریخ سفارش": f"1405/{jm:02d}/{jd:02d}", "_ymd": (1405, jm, jd),
        "نام مشتری": c["name"], "موبایل": c["phone"], "شهر": c["city"], "کالا": prod,
        "تعداد": str(qty), "قیمت واحد (تومان)": str(price), "مبلغ کل": str(qty * price),
    })

ids = rnd.sample(range(60), 19)
inv_date, amb_date, inv_phone = ids[0:2], ids[2:4], ids[4:6]
missing_city, missing_phone, missing_prod = ids[6], ids[7], ids[8]
mismatch, rial = ids[9:12], ids[12]
dup_exact, dup_sem = ids[13:16], ids[16:19]
for i in mismatch:
    truth[i]["مبلغ کل"] = str(int(truth[i]["مبلغ کل"]) + 10000)


def mess_row(t, allow_real=True):
    jy, jm, jd = t["_ymd"]
    row = {
        "شماره سفارش": t["شماره سفارش"],
        "تاریخ سفارش": mess_date(jy, jm, jd, allow_real),
        "نام مشتری": noise(arabic_letters(t["نام مشتری"])),
        "موبایل": mess_phone(t["موبایل"]),
        "شهر": noise(arabic_letters(rnd.choice([t["شهر"]] + CITIES[t["شهر"]]))),
        "کالا": noise(arabic_letters(t["کالا"])),
        "تعداد": digits(t["تعداد"], dstyle()),
        "قیمت واحد (تومان)": mess_number(int(t["قیمت واحد (تومان)"])),
        "مبلغ کل": mess_number(int(t["مبلغ کل"])),
    }
    if rnd.random() < 0.15:      # real Excel numbers
        row["تعداد"] = int(t["تعداد"])
        row["قیمت واحد (تومان)"] = float(t["قیمت واحد (تومان)"])
    if rnd.random() < 0.12 and row["موبایل"].strip():  # phone stored as a number: leading 0 lost
        row["موبایل"] = int(t["موبایل"][1:])
    return row


entries = []   # (sort_key, raw_row | None, truth_index | None, kind, problems)
for i, t in enumerate(truth):
    raw = mess_row(t)
    prob = {}
    if i in inv_date:
        raw["تاریخ سفارش"] = digits(["1405/13/05", "1405/08/31"][inv_date.index(i)], dstyle()); prob["تاریخ سفارش"] = "invalid"
    if i in amb_date:
        raw["تاریخ سفارش"] = ["05/06/24", "03/04/2024"][amb_date.index(i)]; prob["تاریخ سفارش"] = "ambiguous"
    if i in inv_phone:
        raw["موبایل"] = ["0912345", "abc"][inv_phone.index(i)]; prob["موبایل"] = "invalid"
    if i == missing_city:
        raw["شهر"] = "-"; prob["شهر"] = "missing"
    if i == missing_phone:
        raw["موبایل"] = ""; prob["موبایل"] = "missing"
    if i == missing_prod:
        raw["کالا"] = "نامشخص"; prob["کالا"] = "missing"
    if i == rial:
        raw["قیمت واحد (تومان)"] = f"{int(t['قیمت واحد (تومان)']) * 10:,} ریال"; prob["قیمت واحد (تومان)"] = "ambiguous"
    if i in mismatch:
        prob["مبلغ کل"] = "check_failed"
    entries.append((float(i), raw, i, "base", prob))
    if i in dup_exact:
        entries.append((i + 0.5 + rnd.random() * 10, dict(raw), i, "dup_exact", {}))
    if i in dup_sem:
        entries.append((i + 0.5 + rnd.random() * 10, mess_row(t), i, "dup_sem", {}))
for _ in range(4):
    entries.append((rnd.uniform(0, 60), None, None, "empty", {}))
entries.sort(key=lambda e: e[0])

# --------------------------------------------------------------- write xlsx
HEADER_ROW = 3
wb = Workbook()
ws = wb.active
ws.title = "سفارش‌ها"
ws.cell(1, 1, "گزارش فروش آذر ۱۴۰۵ — فروشگاه نمونه")
for j, h in enumerate(COLS, 1):
    ws.cell(HEADER_ROW, j, h)
manifest_rows = []
for k, (_, raw, ti, kind, prob) in enumerate(entries):
    r = HEADER_ROW + 1 + k
    if raw is not None:
        for j, h in enumerate(COLS, 1):
            ws.cell(r, j, raw[h])
    manifest_rows.append({"pos": k, "truth": None if ti is None else truth[ti]["شماره سفارش"], "kind": kind, "problems": prob})
ws2 = wb.create_sheet("یادداشت")
ws2.cell(1, 1, "این برگه داده‌ای ندارد؛ فقط توضیحات است.")
wb.save(os.path.join(OUT, "orders_messy.xlsx"))


# ---------------------------------------------------------------- write csv
def csv_value(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


rows_csv = [[csv_value(raw[h]) if raw is not None else "" for h in COLS] for _, raw, *_ in entries]


def to_csv_text(rows, delim=","):
    import csv, io
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=delim, lineterminator="\r\n")
    w.writerow(COLS)
    w.writerows(rows)
    return buf.getvalue()


text = to_csv_text(rows_csv)
open(os.path.join(OUT, "orders_messy_utf8bom.csv"), "wb").write(b"\xef\xbb\xbf" + text.encode("utf-8"))
# Windows-1256: no Persian yeh / Persian digits / ٬ -> what Iranian software really produced
cp = text.replace("ی", "ي").translate({ord(FA_DIGITS[i]): str(i) for i in range(10)})
cp = cp.translate({ord(AR_DIGITS[i]): str(i) for i in range(10)}).replace("٬", ",")
cp_sc = to_csv_text(rows_csv, ";").replace("ی", "ي").translate({ord(FA_DIGITS[i]): str(i) for i in range(10)})
cp_sc = cp_sc.translate({ord(AR_DIGITS[i]): str(i) for i in range(10)}).replace("٬", ",")
open(os.path.join(OUT, "orders_messy_cp1256_semicolon.csv"), "wb").write(cp_sc.encode("cp1256"))
open(os.path.join(OUT, "orders_messy_mojibake.csv"), "wb").write(text.encode("utf-8").decode("latin-1").encode("utf-8"))

# ------------------------------------------------------------ ground truth
pd.DataFrame([{k: v for k, v in t.items() if not k.startswith("_")} for t in truth]).to_csv(
    os.path.join(OUT, "orders_ground_truth.csv"), index=False, encoding="utf-8-sig")

# --------------------------------------------------------------- customers
wb = Workbook()
ws = wb.active
ws.title = "مشتریان"
CH = ["نام و نام خانوادگی", "شماره همراه", "کد ملی", "شهر محل سکونت", "سطح مشتری"]
for j, h in enumerate(CH, 1):
    ws.cell(1, j, h)
for i, c in enumerate(customers, 2):
    ws.cell(i, 1, noise(arabic_letters(c["name"])))
    ws.cell(i, 2, mess_phone(c["phone"]))
    ws.cell(i, 3, int(c["nid"]) if c["nid"].startswith("0") else digits(c["nid"], dstyle()))  # leading zeros lost
    ws.cell(i, 4, c["city"])
    ws.cell(i, 5, rnd.choice(["عادی", "ویژه"]))
ws.cell(27, 1, "کاربر نمونه معیوب"); ws.cell(27, 2, "09120000000"); ws.cell(27, 3, "1234567890"); ws.cell(27, 4, "تهران"); ws.cell(27, 5, "عادی")
wb.save(os.path.join(OUT, "customers_messy.xlsx"))

# ---------------------------------------------------------- branch (stack)
BH = ["شماره فاکتور", "تاریخ", "مشتری", "تلفن", "شهر", "نام کالا", "تعداد", "فی", "جمع"]
rows = []
for k in range(15):
    t = rnd.choice(truth)
    qty, price = int(t["تعداد"]), int(t["قیمت واحد (تومان)"])
    rows.append([f"BR2-{500 + k}", f"{t['_ymd'][0]}/{t['_ymd'][1]:02d}/{t['_ymd'][2]:02d}", t["نام مشتری"], t["موبایل"],
                 t["شهر"], t["کالا"], str(qty), str(price), str(qty * price)])
import csv as _csv
with open(os.path.join(OUT, "orders_branch2.csv"), "w", newline="", encoding="utf-8-sig") as f:
    w = _csv.writer(f)
    w.writerow(BH)
    w.writerows(rows)

# ------------------------------------------------------------- bad files
B = os.path.join(OUT, "bad")
os.makedirs(B, exist_ok=True)
open(os.path.join(B, "empty.csv"), "wb").write(b"")
open(os.path.join(B, "blank.csv"), "wb").write(b"\n  \n\n")
open(os.path.join(B, "corrupted.xlsx"), "wb").write(b"PK\x03\x04" + bytes(rnd.randrange(256) for _ in range(500)))
open(os.path.join(B, "fake.csv"), "wb").write(b"MZ\x90\x00" + bytes(rnd.randrange(256) for _ in range(300)))
open(os.path.join(B, "legacy.xls"), "wb").write(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 200)
open(os.path.join(B, "binary.csv"), "wb").write(b"a,b\x00\x01\x02\n1,2\n")
import zipfile
with zipfile.ZipFile(os.path.join(B, "macro.xlsx"), "w") as z:
    z.writestr("xl/workbook.xml", "<workbook/>")
    z.writestr("xl/vbaProject.bin", b"x")
wb = Workbook(); wb.save(os.path.join(B, "empty.xlsx"))

# --------------------------------------------------------------- manifest
manifest = {
    "header_row_excel": HEADER_ROW,
    "columns": COLS,
    "rows": manifest_rows,
    "expected": {
        "n_entries": len(entries), "empty_rows": 4, "duplicate_rows": 6,
        "invalid_cells": 4, "ambiguous_cells": 3, "check_failed": 3, "missing_cells": 2,
    },
    "customers": [{"phone": c["phone"], "nid": c["nid"], "name": c["name"]} for c in customers],
    "orders_truth_phone_by_id": {t["شماره سفارش"]: t["موبایل"] for t in truth},
    "unmatched_phone_orders": [truth[i]["شماره سفارش"] for i in inv_phone + [missing_phone]],
}
json.dump(manifest, open(os.path.join(OUT, "manifest.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("generated", len(entries), "entries ->", OUT)
