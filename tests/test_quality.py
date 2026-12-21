"""Quality battery: independent oracle (jdatetime), fuzzing, structured round-trip properties, scale."""
import datetime as dt
import os
import random
import sys
import tempfile
import time
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "engine"))

import jdatetime  # noqa: E402  (independent implementation, used only as an oracle)
import pandas as pd  # noqa: E402
import engine as E  # noqa: E402
import export as X  # noqa: E402
import persian as P  # noqa: E402

TYPES = ["text", "id", "number", "date", "phone", "national_id"]
OPTS = [E.Options(), E.Options(digits="fa", date_output="gregorian"), E.Options(gregorian_year_last="DMY", strip_units=False)]


def vmhwm_mb():
    for line in open("/proc/self/status"):
        if line.startswith("VmHWM"):
            return int(line.split()[1]) / 1024
    return 0.0


class TestCalendarAgainstOracle(unittest.TestCase):
    def test_gregorian_to_jalali_every_day_1990_2060(self):
        d, end, n = dt.date(1990, 1, 1), dt.date(2060, 12, 31), 0
        while d <= end:
            j = jdatetime.date.fromgregorian(date=d)
            self.assertEqual(P.gregorian_to_jalali(d.year, d.month, d.day), (j.year, j.month, j.day), d)
            d += dt.timedelta(days=1)
            n += 1
        self.assertGreater(n, 25000)

    def test_jalali_to_gregorian_and_validity_every_day_1370_1440(self):
        for y in range(1370, 1441):
            for m in range(1, 13):
                for day in range(1, 32):
                    try:
                        g = jdatetime.date(y, m, day).togregorian()
                        oracle_ok = True
                    except ValueError:
                        oracle_ok = False
                    self.assertEqual(P.valid_jalali(y, m, day), oracle_ok, (y, m, day))
                    if oracle_ok:
                        self.assertEqual(P.jalali_to_gregorian(y, m, day), (g.year, g.month, g.day), (y, m, day))

    def test_known_national_ids_and_error_detection_rate(self):
        for ok in ["0013542419", "1234567891", "0499370899", "0684159414"]:
            self.assertEqual(P.parse_national_id(ok)[1], "ok", ok)
        rnd = random.Random(7)
        detected = total = 0
        for _ in range(500):
            nine = "".join(rnd.choice("0123456789") for _ in range(9))
            s = sum(int(nine[i]) * (10 - i) for i in range(9)) % 11
            code = nine + str(s if s < 2 else 11 - s)
            if len(set(code)) == 1:
                continue
            self.assertEqual(P.parse_national_id(code)[1], "ok", code)
            i = rnd.randrange(10)
            mut = code[:i] + str((int(code[i]) + rnd.randint(1, 9)) % 10) + code[i + 1:]
            total += 1
            detected += P.parse_national_id(mut)[1] != "ok"
        self.assertGreater(detected / total, 0.85)      # a single wrong digit is caught in the vast majority of cases
        print(f"\n  national-id single-digit error detection: {detected}/{total} = {detected / total:.1%}")


class TestQualityCounterInvariants(unittest.TestCase):
    def test_inconsistent_raw_counters_raise_instead_of_being_clamped(self):
        with self.assertRaises(AssertionError):
            E._quality(2, 0, 2, 5, 0, 0, 0, 0, 0, 2)
        with self.assertRaises(AssertionError):
            E._quality(2, 0, 2, 0, 2, 1, 0, 0, 0, 2)

    def test_valid_metrics_remain_bounded(self):
        q = E._quality(3, 1, 2, 1, 1, 3, 1, 1, 4, 1)
        for key in ("completeness", "validity", "uniqueness", "consistency"):
            self.assertGreaterEqual(q[key], 0.0)
            self.assertLessEqual(q[key], 1.0)


class TestFuzz(unittest.TestCase):
    ALPHABET = list("0123456789۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩ ./-,:+()=@#%$_*abcXYZeE") + list("ابپتثجچحخدذرزژسشصضطظعغفقکگلمنوهیيكةىآئؤء") + [
        "\u200c", "\u200b", "\u200e", "\u200f", "\u202e", "\u00a0", "\t", "\n", "\x00", "\x07", "٬", "٫", "،", "😀", "ﷲ", "²", "½", "ـ", "َ", "ّ"]
    WORDS = ["تومان", "ریال", "نامشخص", "n/a", "-", "Tehran", "تهران", "خرداد", "1405", "+98", "0098", "09", "ORD-"]

    def rand_str(self, rnd):
        parts = []
        for _ in range(rnd.randint(0, 6)):
            parts.append(rnd.choice(self.WORDS) if rnd.random() < 0.25 else "".join(rnd.choice(self.ALPHABET) for _ in range(rnd.randint(1, 8))))
        return rnd.choice(["", " "]) .join(parts)

    def test_never_crashes_and_keeps_invariants(self):
        rnd = random.Random(2026)
        counts = {"ok": 0, "missing": 0, "invalid": 0, "ambiguous": 0, "out_of_range": 0}
        for i in range(25000):
            raw = self.rand_str(rnd)
            typ = TYPES[i % len(TYPES)]
            opt = OPTS[i % len(OPTS)]
            spec = E.ColumnSpec("x", typ, min=0 if typ == "number" and i % 2 else None,
                                replacements={"تهران": ["Tehran"]} if typ == "text" else None)
            c = E.clean_cell(raw, spec, opt)
            counts[c.status] += 1
            self.assertIn(c.status, counts, (raw, typ))
            if c.status in ("invalid", "ambiguous"):
                self.assertEqual(c.value, raw, (raw, typ))                 # never rewrite what we could not understand
            if c.status == "missing":
                self.assertEqual(c.value, "")
            if c.status in ("ok", "out_of_range"):
                self.assertFalse(any(ord(ch) < 32 and ch not in "\n\r\t" for ch in c.value), (raw, typ))
                again = E.clean_cell(c.value, spec, opt)
                self.assertEqual(again.value, c.value, f"not idempotent: {raw!r} [{typ}] -> {c.value!r} -> {again.value!r}")
                self.assertEqual(again.rules, [], (raw, typ, c.value, again.rules))
        print("\n  fuzz outcome mix:", counts)
        self.assertGreater(counts["ok"], 1000)

    def test_process_on_garbage_frame_and_export(self):
        rnd = random.Random(5)
        rows = [[self.rand_str(rnd) for _ in range(6)] for _ in range(400)]
        df = pd.DataFrame(rows, columns=list("abcdef"), dtype=str)
        df.index = range(2, 402)
        specs = [E.ColumnSpec(c, t) for c, t in zip("abcdef", TYPES)]
        r = E.process(df, specs, E.Options(remove_empty_rows=True, remove_duplicates=True))
        d = tempfile.mkdtemp()
        X.write_all(r, d, "garbage")
        for q in (r.quality_before, r.quality_after):
            for k in ("completeness", "validity", "uniqueness", "consistency"):
                self.assertTrue(0.0 <= q[k] <= 1.0, (k, q[k]))
            self.assertTrue(0.0 <= q["score"] <= 100.0)
        again = E.process(r.clean, specs, E.Options())
        self.assertEqual(len(again.changes), 0, again.changes.head())


class TestQualityCache(unittest.TestCase):
    def test_cached_quality_matches_uncached_measurement(self):
        df = pd.DataFrame([
            ["1405/01/01", "1,200 تومان", "تهران"],
            ["1405/01/01", "1200", " طهران "],
            ["date?", "نامشخص", ""],
            ["1405/02/03", "0", "اصفهان"],
        ], columns=["تاریخ", "مبلغ", "شهر"], dtype=str)
        df.index = range(2, 6)
        df.attrs["ragged"] = {5: "نمونه ردیف نامنظم"}
        specs = [
            E.ColumnSpec("تاریخ", "date"),
            E.ColumnSpec("مبلغ", "number", required=True),
            E.ColumnSpec("شهر", "text", replacements={"تهران": ["طهران"]}),
        ]
        opt = E.Options(checks=[("مبلغ", "مبلغ", "مبلغ")])
        uncached = E._measure_quality(df, specs, opt, ragged_rows={5})
        cache = {}
        for spec in specs:
            for value in df[spec.name].fillna("").astype(str).unique():
                cache[(spec.name, value)] = E.clean_cell(value, spec, opt)
        cached = E._measure_quality(df, specs, opt, ragged_rows={5}, cell_cache=cache)
        self.assertEqual(cached, uncached)


class TestStructuredRoundTrips(unittest.TestCase):
    def test_dates_all_formats_all_digit_styles(self):
        rnd = random.Random(11)
        fa = {ord(str(i)): "۰۱۲۳۴۵۶۷۸۹"[i] for i in range(10)}
        ar = {ord(str(i)): "٠١٢٣٤٥٦٧٨٩"[i] for i in range(10)}
        names = {v: k for k, v in P.MONTHS_FA.items()}
        for _ in range(6000):
            y, m = rnd.randint(1380, 1450), rnd.randint(1, 12)
            d = rnd.randint(1, 31 if m <= 6 else 30 if m < 12 else 29)
            g = jdatetime.date(y, m, d).togregorian()
            fmt = rnd.choice(["{y}/{m:02d}/{d:02d}", "{y}-{m}-{d}", "{y}.{m:02d}.{d:02d}", "{d:02d}/{m:02d}/{y}", "{d} {n} {y}",
                              "{y}{m:02d}{d:02d}", "G{gy}-{gm:02d}-{gd:02d}", "{y}/{m:02d}/{d:02d} 14:30:05"])
            txt = fmt.format(y=y, m=m, d=d, n=names[m], gy=g.year, gm=g.month, gd=g.day).lstrip("G")
            txt = txt.translate(rnd.choice([{}, fa, ar]))
            kind, ymd, st, _ = P.parse_date(txt)
            self.assertEqual(st, "ok", txt)
            out_j = P.format_date(kind, ymd, "jalali")
            out_g = P.format_date(kind, ymd, "gregorian")
            self.assertEqual(out_j, f"{y:04d}/{m:02d}/{d:02d}", txt)               # day and month never swapped
            self.assertEqual(out_g, f"{g.year:04d}-{g.month:02d}-{g.day:02d}", txt)

    def test_phones_numbers_ids(self):
        rnd = random.Random(12)
        for _ in range(3000):
            p = "09" + "".join(rnd.choice("0123456789") for _ in range(9))
            a, b, c = p[1:4], p[4:7], p[7:]
            txt = rnd.choice([p, p[1:], f"+98 {a} {b} {c}", f"0098-{a}-{b}{c}", f"0{a} {b} {c}", f"({p[:4]}) {p[4:]}", f"98{p[1:]}"])
            txt = txt.translate({ord(str(i)): rnd.choice(["۰۱۲۳۴۵۶۷۸۹", "٠١٢٣٤٥٦٧٨٩", "0123456789"])[i] for i in range(10)})
            self.assertEqual(P.parse_phone(txt)[0], p, txt)
        for _ in range(3000):
            n = rnd.randint(0, 10 ** rnd.randint(1, 11))
            base = f"{n:,}"
            txt = rnd.choice([str(n), base, base + " تومان", base.replace(",", "٬"), f"{n} تومان"])
            txt = txt.translate({ord(str(i)): rnd.choice(["۰۱۲۳۴۵۶۷۸۹", "0123456789"])[i] for i in range(10)})
            self.assertEqual(P.parse_number(txt)[:2], (str(n), "ok"), txt)
        for _ in range(2000):
            f = rnd.randint(0, 99999) / 100
            self.assertEqual(P.parse_number(f"{f:.2f}")[0], f"{f:.2f}".rstrip("0").rstrip(".") if f % 1 else str(int(f)), f)


class TestScale(unittest.TestCase):
    def test_100k_rows_end_to_end(self):
        rnd = random.Random(99)
        n = 100_000
        fa = {ord(str(i)): "۰۱۲۳۴۵۶۷۸۹"[i] for i in range(10)}
        rows = []
        for i in range(n):
            y, m, d = 1405, rnd.randint(1, 12), rnd.randint(1, 28)
            price = rnd.randint(10, 9000) * 1000
            ph = "09" + "".join(rnd.choice("0123456789") for _ in range(9))
            rows.append([f"ORD-{i}", f"{y}/{m:02d}/{d:02d}".translate(fa if i % 3 == 0 else {}), f"نام {i % 5000} كاربر ",
                         ph[1:] if i % 4 == 0 else ph, str(rnd.randint(1, 5)), f"{price:,} تومان" if i % 2 else str(price)])
        df = pd.DataFrame(rows, columns=["شماره سفارش", "تاریخ", "نام", "موبایل", "تعداد", "قیمت"], dtype=str)
        df.index = range(2, n + 2)
        d = tempfile.mkdtemp()
        from openpyxl import Workbook
        t = time.time()
        wb = Workbook(write_only=True)
        ws = wb.create_sheet("s")
        ws.append(list(df.columns))
        for r in rows:
            ws.append(r)
        wb.save(d + "/big.xlsx")
        t_make = time.time() - t
        t = time.time()
        grid = list(E.read_file(d + "/big.xlsx", {"max_rows": 200_000}).values())[0]
        t_read = time.time() - t
        t = time.time()
        table, _ = E.table_from_grid(grid)
        specs = E.infer_specs(table)
        res = E.process(table, specs, E.Options(remove_duplicates=True))
        t_proc = time.time() - t
        t = time.time()
        X.write_csv(res, d + "/o.csv")
        t_csv = time.time() - t
        peak = vmhwm_mb()
        print(f"\n  100k rows: read {t_read:.1f}s | process {t_proc:.1f}s | csv {t_csv:.1f}s | peak memory {peak:.0f} MB "
              f"| cells changed {len(res.changes):,}")
        self.assertEqual(len(res.clean), n)
        self.assertEqual(res.clean.iloc[0]["موبایل"][0], "0")
        self.assertLess(t_read + t_proc + t_csv, 240)
        self.assertLess(peak, 3000)

    def test_row_limit_enforced_at_scale(self):
        d = tempfile.mkdtemp()
        with open(d + "/m.csv", "w", encoding="utf-8") as f:
            f.write("a,b\n")
            for i in range(5000):
                f.write(f"{i},x\n")
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(d + "/m.csv", {"max_rows": 1000})
        self.assertEqual(cm.exception.code, "TOO_MANY_ROWS")


if __name__ == "__main__":
    unittest.main(verbosity=2)
