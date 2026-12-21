import copy
import hashlib
import json
import os
import random
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "engine"))
DATA = os.path.join(ROOT, "samples", "data")
MAN = json.load(open(os.path.join(DATA, "manifest.json"), encoding="utf-8"))

import pandas as pd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
import engine as E  # noqa: E402
import export as X  # noqa: E402
import pipeline as PL  # noqa: E402
import suggest as SG  # noqa: E402

CHECKS = [("مبلغ کل", "تعداد", "قیمت واحد (تومان)")]


def load(name):
    grids = E.read_file(os.path.join(DATA, name))
    kind = E.read_file.last_kind
    g = grids.get("سفارش‌ها") or list(grids.values())[0]
    return E.table_from_grid(g, strict_width=kind == "csv")[0]


def orders_pipeline(df):
    specs = E.infer_specs(df)
    opt = E.Options(checks=CHECKS)
    pre = [{"op": "split_column", "column": "نام مشتری", "sep": " ", "new_names": ["نام", "نام خانوادگی"], "maxsplit": 1}]
    post = [{"op": "replace_values", "column": "شهر",
             "mapping": {"تهران": ["Tehran", "طهران"], "اصفهان": ["Isfahan", "Esfahan"], "شیراز": ["Shiraz"],
                         "مشهد": ["Mashhad", "mashad"], "تبریز": ["Tabriz"]}}]
    return PL.make_pipeline(specs + [E.ColumnSpec("نام"), E.ColumnSpec("نام خانوادگی")], opt, pre, post, expects=list(df.columns))


class TestPipeline(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df = load("orders_messy.xlsx")
        cls.pipe = orders_pipeline(cls.df)

    def test_runs_steps_in_order_and_logs_each(self):
        run = PL.run_pipeline(self.df, self.pipe)
        self.assertEqual([s["op"] for s in run.step_log], ["split_column", "clean", "replace_values"])
        self.assertEqual(run.step_log[0]["rows_in"], run.step_log[-1]["rows_out"])
        out = run.result.clean
        self.assertIn("نام خانوادگی", out.columns)
        self.assertTrue(set(out["شهر"]) <= {"تهران", "اصفهان", "شیراز", "مشهد", "تبریز", ""})
        self.assertGreater(run.result.rule_counts.get("R12", 0), 0)
        # row numbers survive every step, so the report can always point back to the source row
        self.assertEqual(list(out.index), list(self.df.index))

    def test_json_roundtrip_and_replay_on_next_files(self):
        blob = json.dumps(self.pipe, ensure_ascii=False)
        pipe2 = json.loads(blob)
        a = PL.run_pipeline(self.df, self.pipe).result
        b = PL.run_pipeline(self.df, pipe2).result
        pd.testing.assert_frame_equal(a.clean, b.clean)
        # "next quarter": same layout, different container/encoding -> same cleaning outcome
        csv_df = load("orders_messy_utf8bom.csv")
        c = PL.run_pipeline(csv_df, pipe2).result
        self.assertEqual(len(a.clean), len(c.clean))
        for col in ("شماره سفارش", "نام", "نام خانوادگی", "شهر", "کالا", "تعداد", "مبلغ کل"):
            self.assertEqual(a.clean[col].tolist(), c.clean[col].tolist(), col)
        self.assertEqual(a.quality_after["cells_invalid"], c.quality_after["cells_invalid"])

    def test_changed_layout_is_refused_with_hints_and_column_map_fixes_it(self):
        bdf = load("orders_branch2.csv")
        with self.assertRaises(E.DataNegarError) as cm:
            PL.run_pipeline(bdf, self.pipe)
        self.assertEqual(cm.exception.code, "PIPELINE_COLUMNS")
        self.assertIn("تاریخ سفارش", cm.exception.message_fa)
        self.assertIn("شبیه‌ترین", cm.exception.message_fa)
        mapping = {"شماره فاکتور": "شماره سفارش", "تاریخ": "تاریخ سفارش", "مشتری": "نام مشتری", "تلفن": "موبایل",
                   "نام کالا": "کالا", "فی": "قیمت واحد (تومان)", "جمع": "مبلغ کل"}
        run = PL.run_pipeline(bdf, self.pipe, mapping)
        self.assertEqual(len(run.result.clean), 15)
        self.assertEqual(run.result.clean["تاریخ سفارش"].str.match(r"^1405/\d\d/\d\d$").sum(), 15)

    def test_new_column_is_reported_not_ignored(self):
        df = self.df.copy()
        df["توضیحات"] = "x"
        df.attrs.update(self.df.attrs)
        run = PL.run_pipeline(df, self.pipe)
        self.assertTrue(any("توضیحات" in w for w in run.warnings))

    def test_bad_pipelines(self):
        for bad in [{}, {"version": 1, "steps": []}, {"version": 2, "steps": [{"op": "nope"}]},
                    {"version": 2, "steps": [{"op": "regex_replace"}]}]:
            with self.assertRaises(E.DataNegarError) as cm:
                PL.run_pipeline(self.df, bad)
            self.assertEqual(cm.exception.code, "BAD_PIPELINE")
        two = copy.deepcopy(self.pipe)
        two["steps"].append(copy.deepcopy(next(s for s in two["steps"] if s["op"] == "clean")))
        with self.assertRaises(E.DataNegarError):
            PL.run_pipeline(self.df, two)

    def test_preview_is_small_and_pure(self):
        snap = self.df.copy()
        pv = PL.preview(self.df, self.pipe, 12)
        self.assertEqual((len(pv["before"]), len(pv["after"])), (12, 12))
        self.assertIn("12 ردیف", pv["note"])
        pd.testing.assert_frame_equal(self.df, snap)

    def test_regex_step_logged(self):
        pipe = copy.deepcopy(self.pipe)
        pipe["steps"].insert(0, {"op": "regex_replace", "column": "کالا", "pattern": "کفش", "replacement": "پاپوش"})
        run = PL.run_pipeline(self.df, pipe)
        self.assertGreater((run.transform_changes["قاعده"] == "R16").sum(), 0)
        self.assertIn("R16", run.result.rule_counts)


class TestHighlights(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        df = load("orders_messy.xlsx")
        run = PL.run_pipeline(df, orders_pipeline(df))
        cls.res = run.result
        cls.d = tempfile.mkdtemp()
        X.write_xlsx(cls.res, cls.d + "/h.xlsx")
        X.write_xlsx(cls.res, cls.d + "/n.xlsx", highlight=False)
        cls.wb = load_workbook(cls.d + "/h.xlsx")
        cls.ws = cls.wb["داده تمیز"]

    def pos(self, row_no, col):
        i = list(self.res.clean.index).index(row_no) + 2
        j = ["ردیف اصلی", *self.res.clean.columns].index(col) + 1
        return self.ws.cell(i, j)

    def color(self, c):
        return c.fill.fgColor.rgb[-6:] if c.fill and c.fill.fill_type == "solid" else None

    def test_every_problem_cell_is_red_with_explanatory_comment(self):
        probs = self.res.flags[self.res.flags["نوع"].isin(X.PROBLEM_FLAGS)]
        self.assertGreaterEqual(len(probs), 10)
        for f in probs.itertuples():
            c = self.pos(f.ردیف, f.ستون)
            self.assertEqual(self.color(c), "F8CBAD", f)
            self.assertIsNotNone(c.comment, f)
            self.assertIn(f.توضیح[:12], c.comment.text)

    def test_changed_cells_are_blue_and_dups_grey(self):
        blue = 0
        probs = {(f.ردیف, f.ستون) for f in self.res.flags.itertuples()}
        for ch in self.res.changes.itertuples():
            if (ch.ردیف, ch.ستون) in probs or ch.ردیف not in self.res.clean.index:
                continue
            self.assertEqual(self.color(self.pos(ch.ردیف, ch.ستون)), "DDEBF7", ch)
            blue += 1
        self.assertGreater(blue, 300)
        self.assertGreater(len(self.res.duplicates), 0)
        for rn in self.res.duplicates["ردیف"]:
            greys = [self.color(self.pos(rn, c)) for c in self.res.clean.columns]
            self.assertIn("E7E6E6", greys, rn)

    def test_values_identical_with_and_without_highlight(self):
        a = load_workbook(self.d + "/h.xlsx")["داده تمیز"]
        b = load_workbook(self.d + "/n.xlsx")["داده تمیز"]
        self.assertEqual([[c.value for c in r] for r in a.iter_rows()], [[c.value for c in r] for r in b.iter_rows()])
        self.assertEqual(len([n for n in load_workbook(self.d + "/n.xlsx").sheetnames if "رنگ" in n]), 0)

    def test_legend_sheet_last_and_counts_match(self):
        self.assertEqual(self.wb.sheetnames[-1], "راهنمای رنگ‌ها")
        lg = self.wb["راهنمای رنگ‌ها"]
        probs = {(f.ردیف, f.ستون) for f in self.res.flags.itertuples() if f.نوع in X.PROBLEM_FLAGS}
        self.assertEqual(lg["C3"].value, len(probs))
        self.assertEqual(lg["C5"].value, len(self.res.duplicates))

    def test_removed_duplicates_leave_no_grey(self):
        df = load("orders_messy.xlsx")
        pipe = orders_pipeline(df)
        next(s for s in pipe["steps"] if s["op"] == "clean")["options"]["remove_duplicates"] = True
        run = PL.run_pipeline(df, pipe)
        X.write_xlsx(run.result, self.d + "/r.xlsx")
        ws = load_workbook(self.d + "/r.xlsx")["داده تمیز"]
        self.assertFalse(any(c.fill.fill_type == "solid" and c.fill.fgColor.rgb[-6:] == "E7E6E6" for r in ws.iter_rows() for c in r))


class TestSuggest(unittest.TestCase):
    def counts(self, col="شهر"):
        df = load("orders_messy.xlsx")
        cnt = {}
        for v in df[col]:
            c = E.clean_cell(v, E.ColumnSpec(col, "text"), E.Options())
            if c.status == "ok":
                cnt[c.value] = cnt.get(c.value, 0) + 1
        return cnt

    def test_real_sample_cities_collapse_to_five(self):
        groups = SG.suggest_groups(self.counts(), SG.CITY_ALIASES)
        self.assertEqual({g["canonical"] for g in groups}, {"تهران", "اصفهان", "شیراز", "مشهد", "تبریز"})
        mapping = SG.replacements_from_groups(groups)
        df = load("orders_messy.xlsx")
        specs = E.infer_specs(df)
        for s in specs:
            if s.name == "شهر":
                s.replacements = mapping
        out = E.process(df, specs, E.Options()).clean["شهر"]
        self.assertTrue(set(out) <= {"تهران", "اصفهان", "شیراز", "مشهد", "تبریز", ""})

    def test_dangerous_merges_are_not_suggested(self):
        c = {"پیراهن مردانه": 5, "پیراهن زنانه": 5, "شعبه ۱": 3, "شعبه ۲": 3, "شعبه ۱۰": 2, "علی": 4, "عالی": 4, "کفش ورزشی": 3, "کفش ورزشی ": 1}
        groups = SG.suggest_groups(c)
        merged = [{m["value"] for m in g["members"]} for g in groups]
        self.assertEqual(merged, [{"کفش ورزشی", "کفش ورزشی "}])            # only the harmless spacing variant

    def test_typos_are_grouped_with_confidence(self):
        g = SG.suggest_groups({"پیراهن مردانه": 8, "پیراهن مردنه": 2, "اصفاهان": 1, "اصفهان": 9}, SG.CITY_ALIASES)
        by = {x["canonical"]: x for x in g}
        self.assertEqual({m["value"] for m in by["اصفهان"]["members"]}, {"اصفهان", "اصفاهان"})
        self.assertEqual(by["پیراهن مردانه"]["canonical"], "پیراهن مردانه")          # most frequent member wins
        self.assertLess(by["پیراهن مردانه"]["confidence"], 1.0)

    def test_nothing_applies_without_acceptance(self):
        groups = SG.suggest_groups(self.counts(), SG.CITY_ALIASES)
        self.assertEqual(SG.replacements_from_groups(groups, accept=set()), {})
        one = SG.replacements_from_groups(groups, accept={groups[0]["id"]})
        self.assertEqual(list(one), [groups[0]["canonical"]])

    def test_limits_and_fuzz(self):
        with self.assertRaises(ValueError):
            SG.suggest_groups({f"v{i}": 1 for i in range(6000)})
        rnd = random.Random(3)
        alphabet = "ابپتجدرسشکگلمنویيك ۱۲۳12 -ZzTt"
        for _ in range(60):
            vals = {"".join(rnd.choice(alphabet) for _ in range(rnd.randint(1, 14))): rnd.randint(1, 9) for _ in range(rnd.randint(0, 80))}
            groups = SG.suggest_groups(vals, SG.CITY_ALIASES)
            seen = set()
            for g in groups:
                vs = {m["value"] for m in g["members"]}
                self.assertFalse(vs & seen)                      # a value never appears in two groups
                seen |= vs
                self.assertTrue(set(vs) <= set(vals))
                self.assertTrue(g["canonical"] in vs or g["canonical"] in SG.CITY_ALIASES)


class TestCLI3(unittest.TestCase):
    def run_cli(self, *args):
        p = subprocess.run([sys.executable, os.path.join(ROOT, "datanegar_cli.py"), *args], capture_output=True, text=True, timeout=300)
        return p.returncode, json.loads(p.stdout)

    def test_suggest_preview_pipeline_replay_rename(self):
        src = os.path.join(DATA, "orders_messy.xlsx")
        code, out = self.run_cli("suggest", src, "--column", "شهر")
        self.assertEqual(code, 0)
        self.assertEqual(len(out["groups"]), 5)
        self.assertEqual(sum(m["count"] for g in out["groups"] for m in g["members"]), 66 - 1)   # 66 non-empty rows (60 + 6 duplicates), 1 city cell is "-"
        code, out = self.run_cli("suggest", src, "--column", "نیست")
        self.assertEqual((code, out["code"]), (2, "NO_COLUMN"))
        code, pv = self.run_cli("preview", src, "--rows", "5")
        self.assertEqual((code, len(pv["before"]), len(pv["after"])), (0, 5, 5))
        d = tempfile.mkdtemp()
        h0 = hashlib.sha256(open(src, "rb").read()).hexdigest()
        code, c1 = self.run_cli("clean", src, "--out", d, "--remove-empty", "--remove-duplicates")
        self.assertEqual(code, 0)
        self.assertTrue(os.path.exists(c1["files"]["pipeline"]))
        # replay the saved pipeline on the csv version of the same report (next quarter's export)
        csv_src = os.path.join(DATA, "orders_messy_utf8bom.csv")
        code, c2 = self.run_cli("clean", csv_src, "--out", tempfile.mkdtemp(), "--pipeline", c1["files"]["pipeline"])
        self.assertEqual(code, 0)
        self.assertEqual(c2["rows_out"], c1["rows_out"])
        self.assertEqual(c2["cells_changed"] > 0, True)
        code, bad = self.run_cli("clean", os.path.join(DATA, "orders_branch2.csv"), "--out", d, "--pipeline", c1["files"]["pipeline"])
        self.assertEqual((code, bad["code"]), (2, "PIPELINE_COLUMNS"))
        code, ok = self.run_cli("clean", os.path.join(DATA, "orders_branch2.csv"), "--out", d, "--pipeline", c1["files"]["pipeline"],
                                "--rename", "شماره فاکتور=شماره سفارش", "--rename", "تاریخ=تاریخ سفارش", "--rename", "مشتری=نام مشتری",
                                "--rename", "تلفن=موبایل", "--rename", "نام کالا=کالا", "--rename", "فی=قیمت واحد (تومان)",
                                "--rename", "جمع=مبلغ کل", "--no-highlight")
        self.assertEqual((code, ok["rows_out"]), (0, 15), ok)
        wb = load_workbook(ok["files"]["xlsx"])
        self.assertNotIn("راهنمای رنگ‌ها", wb.sheetnames)
        self.assertEqual(hashlib.sha256(open(src, "rb").read()).hexdigest(), h0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
