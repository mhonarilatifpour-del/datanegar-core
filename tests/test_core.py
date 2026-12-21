import datetime as dt
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "engine"))
DATA = os.path.join(HERE, "..", "samples", "data")

import pandas as pd  # noqa: E402
import persian as P  # noqa: E402
import engine as E  # noqa: E402

MAN = json.load(open(os.path.join(DATA, "manifest.json"), encoding="utf-8"))
TRUTH = pd.read_csv(os.path.join(DATA, "orders_ground_truth.csv"), dtype=str).set_index("شماره سفارش")
SPECS_REPL = {"تهران": ["Tehran", "طهران"], "اصفهان": ["Isfahan", "Esfahan"], "شیراز": ["Shiraz"],
              "مشهد": ["Mashhad", "mashad"], "تبریز": ["Tabriz"]}


def load(name, sheet=None):
    grids = E.read_file(os.path.join(DATA, name))
    grid = grids[sheet] if sheet else list(grids.values())[0]
    return E.table_from_grid(grid)


def specs_for(df):
    specs = E.infer_specs(df)
    for s in specs:
        if s.name == "شهر":
            s.replacements = SPECS_REPL
    return specs


OPT = E.Options(checks=[("مبلغ کل", "تعداد", "قیمت واحد (تومان)")])


class TestCalendar(unittest.TestCase):
    def test_anchors(self):
        self.assertEqual(P.jalali_to_gregorian(1403, 1, 1), (2024, 3, 20))
        self.assertEqual(P.jalali_to_gregorian(1404, 1, 1), (2025, 3, 21))
        self.assertEqual(P.jalali_to_gregorian(1405, 1, 1), (2026, 3, 21))
        self.assertEqual(P.jalali_to_gregorian(1403, 12, 30), (2025, 3, 20))   # leap year
        self.assertEqual(P.jalali_to_gregorian(1399, 12, 30), (2021, 3, 20))   # leap year
        self.assertEqual(P.gregorian_to_jalali(2026, 6, 2), (1405, 3, 12))

    def test_roundtrip_every_day(self):
        d = dt.date(2001, 3, 21)
        end = dt.date(2071, 3, 21)
        while d < end:
            j = P.gregorian_to_jalali(d.year, d.month, d.day)
            self.assertTrue(P.valid_jalali(*j), j)
            self.assertEqual(P.jalali_to_gregorian(*j), (d.year, d.month, d.day))
            d += dt.timedelta(days=1)

    def test_invalid_and_ambiguous(self):
        self.assertEqual(P.parse_date("1405/13/05")[2], "invalid")
        self.assertEqual(P.parse_date("1405/08/31")[2], "invalid")          # Aban has 30 days
        self.assertEqual(P.parse_date("1404/12/30")[2], "invalid")          # 1404 is not leap
        self.assertEqual(P.parse_date("1403/12/30")[2], "ok")
        self.assertEqual(P.parse_date("03/04/2024")[2], "ambiguous")
        self.assertEqual(P.parse_date("05/06/24")[2], "ambiguous")
        self.assertEqual(P.parse_date("25/04/2024")[:3], ("gregorian", (2024, 4, 25), "ok"))
        self.assertEqual(P.parse_date("03/04/2024", "DMY")[1], (2024, 4, 3))   # only when the user chose
        self.assertEqual(P.parse_date("۱۲ خرداد ۱۴۰۵")[1], (1405, 3, 12))
        self.assertEqual(P.parse_date("2026-06-02 00:00:00")[1], (2026, 6, 2))

    def test_no_day_month_swap(self):
        # 1405/03/04 must stay 3rd month 4th day in both output calendars
        kind, ymd, st, _ = P.parse_date("۱۴۰۵/۰۳/۰۴")
        self.assertEqual(P.format_date(kind, ymd, "jalali"), "1405/03/04")
        self.assertEqual(P.format_date(kind, ymd, "gregorian"), "2026-05-25")


class TestPrimitives(unittest.TestCase):
    def test_text(self):
        self.assertEqual(P.unify_letters(P.clean_spaces("  علي\u00a0 كريمي\u200c ")), "علی کریمی")
        self.assertEqual(P.clean_spaces("ك\u0640ـتاب"), "كتاب")
        self.assertEqual(P.clean_spaces("می\u200c خواهم"), "می خواهم")

    def test_numbers(self):
        for raw, exp in [("۱٬۲۵۰٬۰۰۰ تومان", "1250000"), ("1,250,000", "1250000"), ("٣٤٥", "345"),
                         ("12.5", "12.5"), ("(500)", "-500"), ("007", "7"), ("۱۲٫۵۰", "12.5")]:
            self.assertEqual(P.parse_number(raw)[:2], (exp, "ok"), raw)
        self.assertEqual(P.parse_number("1,25")[1], "invalid")
        self.assertEqual(P.parse_number("12abc")[1], "invalid")
        self.assertEqual(P.parse_number("100 ریال")[1], "ambiguous")
        self.assertEqual(P.parse_number("1/2")[1], "ambiguous")
        self.assertEqual(P.parse_number("12/5")[1], "ambiguous")

    def test_phone(self):
        for raw in ["09123456789", "9123456789", "+98 912 345 6789", "0098-912-3456789", "۰۹۱۲ ۳۴۵ ۶۷۸۹"]:
            self.assertEqual(P.parse_phone(raw)[0], "09123456789", raw)
        self.assertEqual(P.parse_phone("0912345")[1], "invalid")
        self.assertEqual(P.parse_phone("02188776655")[0], "02188776655")

    def test_national_id(self):
        self.assertEqual(P.parse_national_id("0013542419")[1], "ok")       # known valid code
        self.assertEqual(P.parse_national_id("13542419")[0], "0013542419")  # leading zeros restored
        self.assertEqual(P.parse_national_id("1234567890")[1], "invalid")
        self.assertEqual(P.parse_national_id("1111111111")[1], "invalid")


class TestReader(unittest.TestCase):
    def test_all_sources_give_same_table(self):
        base, _ = load("orders_messy.xlsx", "سفارش‌ها")
        self.assertEqual(list(base.index)[0], MAN["header_row_excel"] + 1)      # real Excel row numbers
        res = {}
        for name in ["orders_messy_utf8bom.csv", "orders_messy_cp1256_semicolon.csv", "orders_messy_mojibake.csv"]:
            df, _ = load(name)
            r = E.process(df, specs_for(df), OPT)
            c = r.clean.copy()
            for f in r.flags.itertuples():
                if f.نوع in ("invalid", "ambiguous"):
                    c.at[f.ردیف, f.ستون] = "<raw kept>"     # raw text legitimately differs between encodings
            res[name] = c.reset_index(drop=True)
        rr = E.process(base, specs_for(base), OPT)
        rx = rr.clean.copy()
        for f in rr.flags.itertuples():
            if f.نوع in ("invalid", "ambiguous"):
                rx.at[f.ردیف, f.ستون] = "<raw kept>"
        rx = rx.reset_index(drop=True)
        a = res["orders_messy_utf8bom.csv"]
        for name, df in res.items():
            pd.testing.assert_frame_equal(df, a, obj=name)
        # xlsx and csv only differ by sheet-level Excel typing; compare after cleaning
        pd.testing.assert_frame_equal(rx, a)

    def test_encodings_detected(self):
        for name, enc in [("orders_messy_utf8bom.csv", "utf-8-sig"), ("orders_messy_cp1256_semicolon.csv", "cp1256"),
                          ("orders_messy_mojibake.csv", "mojibake")]:
            E.read_file(os.path.join(DATA, name))
            self.assertIn(enc, E.read_file.last_encoding, name)

    def test_header_detected_below_title(self):
        grid = E.read_file(os.path.join(DATA, "orders_messy.xlsx"))["سفارش‌ها"]
        self.assertEqual(E.detect_header_row(grid), MAN["header_row_excel"] - 1)

    def test_types_inferred(self):
        df, _ = load("orders_messy.xlsx", "سفارش‌ها")
        got = {s.name: s.type for s in E.infer_specs(df)}
        self.assertEqual(got, {"شماره سفارش": "id", "تاریخ سفارش": "date", "نام مشتری": "text", "موبایل": "phone",
                               "شهر": "text", "کالا": "text", "تعداد": "number", "قیمت واحد (تومان)": "number",
                               "مبلغ کل": "number"})

    def test_bad_files(self):
        cases = {"empty.csv": "EMPTY_FILE", "blank.csv": "EMPTY_FILE", "corrupted.xlsx": "CORRUPT", "fake.csv": "EXECUTABLE",
                 "legacy.xls": "LEGACY_XLS", "binary.csv": "BINARY", "macro.xlsx": "MACRO", "empty.xlsx": "EMPTY_FILE"}
        for name, code in cases.items():
            with self.assertRaises(E.DataNegarError, msg=name) as cm:
                E.read_file(os.path.join(DATA, "bad", name))
            self.assertEqual(cm.exception.code, code, name)
            self.assertTrue(cm.exception.message_fa)

    def test_limits(self):
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(os.path.join(DATA, "orders_messy.xlsx"), {"max_rows": 10})
        self.assertEqual(cm.exception.code, "TOO_MANY_ROWS")
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(os.path.join(DATA, "orders_messy.xlsx"), {"max_file_mb": 0})
        self.assertEqual(cm.exception.code, "TOO_BIG")


class TestPipeline(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df, _ = load("orders_messy.xlsx", "سفارش‌ها")
        cls.snapshot = cls.df.copy()
        cls.res = E.process(cls.df, specs_for(cls.df), OPT)
        cls.rows = MAN["rows"][: len(cls.df)]       # trailing empty rows are trimmed by the reader

    def test_input_untouched_and_nothing_removed_by_default(self):
        pd.testing.assert_frame_equal(self.df, self.snapshot)
        self.assertEqual(len(self.res.clean), len(self.df))
        self.assertEqual(len(self.res.removed), 0)

    def test_every_cell_equals_ground_truth(self):
        checked = 0
        for (row_no, out), m in zip(self.res.clean.iterrows(), self.rows):
            if m["kind"] == "empty":
                self.assertTrue(all(v == "" for v in out), row_no)
                continue
            t = TRUTH.loc[m["truth"]]
            for col in MAN["columns"]:
                if col == "شماره سفارش":
                    self.assertEqual(out[col], m["truth"])
                    continue
                if col in m["problems"] and m["problems"][col] != "check_failed":
                    continue                           # unfixable: must be kept raw + flagged, checked below
                self.assertEqual(out[col], t[col], f"row {row_no} col {col}")
                checked += 1
        self.assertGreater(checked, 450)

    def test_unfixable_cells_are_flagged_and_kept(self):
        flagged = {(r.ردیف, r.ستون): r.نوع for r in self.res.flags.itertuples()}
        for (row_no, out), m in zip(self.res.clean.iterrows(), self.rows):
            for col, kind in m["problems"].items():
                if kind in ("invalid", "ambiguous", "check_failed"):
                    self.assertEqual(flagged.get((row_no, col)), kind, f"{row_no}/{col}")
                if kind in ("invalid", "ambiguous"):
                    self.assertEqual(out[col], str(self.df.at[row_no, col]), f"raw value must be kept {row_no}/{col}")
                if kind == "missing":
                    # Semantic placeholders in free-text columns (e.g. «نامشخص») are preserved.
                    raw_value = str(self.df.at[row_no, col])
                    if raw_value == "نامشخص" and E.infer_specs(self.df)[self.df.columns.get_loc(col)].type == "text":
                        self.assertEqual(out[col], raw_value)
                    else:
                        self.assertEqual(out[col], "")

    def test_expected_counts(self):
        exp = MAN["expected"]
        kinds = self.res.flags["نوع"].value_counts().to_dict()
        n_empty = sum(1 for m in self.rows if m["kind"] == "empty")
        self.assertEqual(self.res.quality_before["rows_empty"], n_empty)
        self.assertEqual(kinds.get("invalid", 0), exp["invalid_cells"])
        self.assertEqual(kinds.get("ambiguous", 0), exp["ambiguous_cells"])
        self.assertEqual(kinds.get("check_failed", 0), exp["check_failed"])
        self.assertEqual(self.res.quality_after["cells_empty"], exp["missing_cells"])
        self.assertEqual(len(self.res.duplicates), exp["duplicate_rows"])
        # duplicates hidden by formatting are only visible AFTER standardisation
        self.assertLess(self.res.quality_before["rows_duplicate"], len(self.res.duplicates))
        self.assertGreaterEqual(self.res.quality_before["rows_duplicate"], exp["duplicate_rows"] // 2)

    def test_idempotent(self):
        again = E.process(self.res.clean, specs_for(self.res.clean), OPT)
        self.assertEqual(len(again.changes), 0, again.changes.head())
        pd.testing.assert_frame_equal(again.clean, self.res.clean)

    def test_removal_only_on_request_and_logged(self):
        r2 = E.process(self.df, specs_for(self.df),
                       E.Options(checks=OPT.checks, remove_empty_rows=True, remove_duplicates=True))
        n_empty = self.res.quality_before["rows_empty"]
        self.assertEqual(len(r2.clean), len(self.df) - n_empty - 6)
        self.assertEqual(len(r2.removed), n_empty + 6)
        self.assertEqual(set(r2.removed["قاعده"]), {"R01", "R11"})
        self.assertEqual(r2.clean["شماره سفارش"].nunique(), 60)
        self.assertEqual(r2.quality_after["rows_duplicate"], 0)

    def test_totals_preserved(self):
        truth_sum = sum(int(TRUTH.loc[m["truth"], "مبلغ کل"]) for m in self.rows if m["kind"] == "base")
        got = sum(int(v) for (rn, v), m in zip(self.res.clean["مبلغ کل"].items(), self.rows) if m["kind"] == "base")
        self.assertEqual(got, truth_sum)

    def test_quality_score_is_the_documented_formula(self):
        for q in (self.res.quality_before, self.res.quality_after):
            calc = round(100 * (0.3 * q["completeness"] + 0.3 * q["validity"] + 0.2 * q["uniqueness"] + 0.2 * q["consistency"]), 1)
            self.assertEqual(q["score"], calc)
        self.assertGreater(self.res.quality_after["score"], self.res.quality_before["score"])
        self.assertEqual(self.res.quality_after["consistency"], 1.0)

    def test_digit_target_fa(self):
        r = E.process(self.df, specs_for(self.df), E.Options(digits="fa", date_output="gregorian"))
        first = r.clean.iloc[0]
        self.assertRegex(first["تعداد"], r"^[۰-۹]+$")
        self.assertRegex(first["تاریخ سفارش"], r"^\d{4}-\d{2}-\d{2}$|^\d")


class TestMerge(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        df, _ = load("orders_messy.xlsx", "سفارش‌ها")
        r = E.process(df, specs_for(df), E.Options(checks=OPT.checks, remove_empty_rows=True, remove_duplicates=True))
        cls.orders = r.clean
        cdf, _ = load("customers_messy.xlsx")
        cls.cust_res = E.process(cdf, E.infer_specs(cdf))
        cls.cust = cls.cust_res.clean

    def test_customer_cleaning(self):
        self.assertEqual({s.name: s.type for s in E.infer_specs(self.cust)}["کد ملی"], "national_id")
        nids = set(self.cust["کد ملی"])
        for c in MAN["customers"]:
            self.assertIn(c["nid"], nids)                      # incl. 3 with leading zeros lost in Excel
        bad = self.cust_res.flags
        self.assertEqual(len(bad[(bad["نوع"] == "invalid") & (bad["ستون"] == "کد ملی")]), 1)

    def test_left_join_counts(self):
        jr = E.join(self.orders, self.cust, "موبایل", "شماره همراه", "left", ["phone"])
        c = jr.counts
        self.assertEqual(c["left_rows"], 60)
        self.assertEqual(c["result_rows"], 60)                 # customer phones are unique -> no row multiplication
        self.assertEqual(c["unmatched_left"], len(MAN["unmatched_phone_orders"]))
        used = {p for p in MAN["orders_truth_phone_by_id"].values()}
        self.assertEqual(c["unmatched_right"], len({x["phone"] for x in MAN["customers"]} - used) + 1)  # +1 = faulty-nid customer
        self.assertEqual(c["right_key_duplicates"], 0)

    def test_join_types(self):
        kw = dict(left=self.orders, right=self.cust, left_on="موبایل", right_on="شماره همراه", key_types=["phone"])
        n = {h: E.join(how=h, on_duplicate_keys="allow", **kw).counts for h in ("inner", "left", "right", "outer")}
        self.assertEqual(n["inner"]["result_rows"], 60 - 3)
        self.assertEqual(n["left"]["result_rows"], 60)
        self.assertEqual(n["right"]["result_rows"], 57 + n["right"]["unmatched_right"])
        self.assertEqual(n["outer"]["result_rows"], 60 + n["outer"]["unmatched_right"])
        un = E.join(how="left", **kw).unmatched_left
        self.assertEqual(set(un["شماره سفارش"]), set(MAN["unmatched_phone_orders"]))

    def test_stack_with_mapping(self):
        bdf, _ = load("orders_branch2.csv")
        mapping = {"شماره فاکتور": "شماره سفارش", "تاریخ": "تاریخ سفارش", "مشتری": "نام مشتری", "تلفن": "موبایل",
                   "نام کالا": "کالا", "فی": "قیمت واحد (تومان)", "جمع": "مبلغ کل"}
        out, rep = E.stack({"شعبه ۱": self.orders, "شعبه ۲": bdf}, {"شعبه ۲": mapping})
        self.assertEqual(rep["rows_total"], 60 + 15)
        self.assertEqual(rep["rows_total"], rep["rows_sum_of_sources"])
        self.assertEqual(out["منبع"].value_counts().to_dict(), {"شعبه ۱": 60, "شعبه ۲": 15})
        self.assertEqual(rep["unmapped_columns"], {})

    def test_bad_join_type(self):
        with self.assertRaises(E.DataNegarError):
            E.join(self.orders, self.cust, "موبایل", "شماره همراه", "cross")


class TestTransforms(unittest.TestCase):
    def test_split_combine_regex_convert(self):
        df = pd.DataFrame({"نام": ["علی رضایی", "مریم احمدی کریمی"], "ک": ["۱۲", "x"]})
        s = E.split_column(df, "نام", " ", ["نام کوچک", "فامیل"], maxsplit=1)
        self.assertEqual(s["فامیل"].tolist(), ["رضایی", "احمدی کریمی"])
        c = E.combine_columns(s, ["فامیل", "نام کوچک"], "کامل", "، ")
        self.assertEqual(c["کامل"][0], "رضایی، علی")
        r, log = E.regex_replace(df, "نام", r"\s+", "_")
        self.assertEqual(r["نام"][0], "علی_رضایی")
        self.assertEqual(len(log), 2)
        out, log2, bad = E.convert_type(df, "ک", "number")
        self.assertEqual(out["ک"].tolist(), ["12", "x"])
        self.assertEqual(len(bad), 1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
