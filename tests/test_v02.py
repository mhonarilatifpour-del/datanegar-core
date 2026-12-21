import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "engine"))
DATA = os.path.join(ROOT, "samples", "data")

import pandas as pd  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402
import engine as E  # noqa: E402
import export as X  # noqa: E402
import persian as P  # noqa: E402

O = E.Options()


def frame(cols, rows):
    df = pd.DataFrame(rows, columns=cols, dtype=str)
    df.index = range(2, 2 + len(rows))
    return df


def cell(v, typ, **kw):
    return E.clean_cell(v, E.ColumnSpec("x", typ, **kw), O)


class TestCriticalFixes(unittest.TestCase):
    # --- 1 formula injection
    def test_formula_injection_xlsx_and_csv(self):
        df = frame(["نام", "مبلغ"], [['=HYPERLINK("http://evil","x")', "-5"], ["+cmd|' /C calc'!A0", "10"],
                                      ["@SUM(1)", "-7"], ["عادی", "3"]])
        specs = [E.ColumnSpec("نام", "text"), E.ColumnSpec("مبلغ", "number")]
        r = E.process(df, specs, O)
        self.assertEqual(set(r.flags[r.flags["نوع"] == "formula_like"]["ردیف"]), {2, 3, 4})
        d = tempfile.mkdtemp()
        X.write_xlsx(r, d + "/o.xlsx")
        with zipfile.ZipFile(d + "/o.xlsx") as z:
            sheets = sorted(n for n in z.namelist() if n.startswith("xl/worksheets/sheet"))
            for n in sheets:
                has_f = b"<f>" in z.read(n)
                # No formulas are written to the output workbook; metrics are stored as values.
                self.assertFalse(has_f, n)
        wb_values = load_workbook(d + "/o.xlsx", data_only=True)
        qws = wb_values["گزارش کیفیت"]
        self.assertIsInstance(qws["B17"].value, (int, float))
        self.assertIsInstance(qws["C21"].value, (int, float))
        self.assertIsInstance(qws["C22"].value, (int, float))
        wb_formulas = load_workbook(d + "/o.xlsx", data_only=False)
        self.assertFalse(any(cell.data_type == "f"
                             for sheet in wb_formulas.worksheets for row in sheet.iter_rows() for cell in row))
        ws = wb_formulas["داده تمیز"]
        self.assertEqual(ws["B2"].data_type, "s")
        X.write_csv(r, d + "/o.csv")
        import csv as _csv
        with open(d + "/o.csv", encoding="utf-8-sig", newline="") as f:
            rows = list(_csv.reader(f))
        self.assertTrue(rows[1][0].startswith("'=HYPERLINK"))
        self.assertEqual(rows[1][1], "-5")                             # real negative numbers are NOT prefixed
        self.assertEqual([r[0][:1] for r in rows[2:4]], ["'", "'"])
        self.assertEqual(rows[4][0], "عادی")

    # --- 2 leading zeros
    def test_leading_zeros_never_lost_silently(self):
        df = frame(["شماره حساب"], [["0012345"], ["0098765"], ["0045123"], ["0011111"]])
        spec = E.infer_specs(df)[0]
        self.assertEqual(spec.type, "id")
        self.assertEqual(E.process(df, [spec], O).clean["شماره حساب"].tolist(), ["0012345", "0098765", "0045123", "0011111"])
        forced = E.process(df, [E.ColumnSpec("شماره حساب", "number")], O)       # user insists on number type
        self.assertEqual(set(forced.flags["نوع"]), {"leading_zero_lost"})
        self.assertEqual(forced.clean["شماره حساب"][2], "12345")                # converted, but loudly reported
        self.assertEqual(E.process(frame(["تعداد"], [["0"], ["5"], ["10"]]), None, O).clean["تعداد"].tolist(), ["0", "5", "10"])
        self.assertEqual(cell("0.5", "number").warn, "")                         # 0.5 is not a lost zero

    # --- 3 formulas
    def test_uncached_formula_is_flagged_not_blank(self):
        d = tempfile.mkdtemp()
        wb = Workbook(); ws = wb.active
        ws.append(["الف", "ب", "جمع"]); ws.append([1, 2, "=A2+B2"]); ws.append([3, 4, "=A3+B3"])
        wb.save(d + "/f.xlsx")
        grid = list(E.read_file(d + "/f.xlsx").values())[0]
        self.assertEqual(grid[1][2], E.FORMULA_MARK)
        df, _ = E.table_from_grid(grid)
        r = E.process(df, [E.ColumnSpec("الف", "number"), E.ColumnSpec("ب", "number"), E.ColumnSpec("جمع", "number")], O)
        self.assertEqual(r.flags["نوع"].tolist(), ["formula_uncached", "formula_uncached"])
        self.assertEqual(r.clean["جمع"].tolist(), [E.FORMULA_MARK] * 2)         # kept visible, never blank
        self.assertLessEqual(r.quality_after["validity"], 1.0)
        self.assertGreaterEqual(r.quality_after["validity"], 0.0)

    def test_cached_formula_values_are_read(self):
        recalc = "/mnt/skills/public/xlsx/scripts/recalc.py"
        if not os.path.exists(recalc):
            self.skipTest("recalc.py (LibreOffice) not available")
        d = tempfile.mkdtemp()
        wb = Workbook(); ws = wb.active
        ws.append(["الف", "ب", "جمع"]); ws.append([1, 2, "=A2+B2"]); ws.append([3, 0, "=A3/B3"])
        wb.save(d + "/f.xlsx")
        subprocess.run([sys.executable, recalc, d + "/f.xlsx", "60"], capture_output=True, timeout=120)
        grid = list(E.read_file(d + "/f.xlsx").values())[0]
        self.assertEqual(grid[1][2], "3")
        self.assertEqual(grid[2][2], "#DIV/0!")
        df, _ = E.table_from_grid(grid)
        r = E.process(df, [E.ColumnSpec("الف", "number"), E.ColumnSpec("ب", "number"), E.ColumnSpec("جمع", "number")], O)
        self.assertEqual(r.flags["نوع"].tolist(), ["excel_error"])

    # --- 4 join multiplication
    def test_join_duplicate_keys_policy(self):
        L = frame(["k", "x"], [["1", "a"], ["2", "b"], ["3", "c"]])
        R = frame(["k", "y"], [["1", "p"], ["1", "q"], ["1", "r"], ["2", "s"]])
        with self.assertRaises(E.DataNegarError) as cm:
            E.join(L, R, "k", how="left")
        self.assertEqual(cm.exception.code, "DUP_KEYS")
        self.assertIn("کلید تکراری", cm.exception.message_fa)
        allow = E.join(L, R, "k", how="left", on_duplicate_keys="allow")
        self.assertEqual(allow.counts["result_rows"], 5)                         # 3 + 2 extra rows, and it says so
        self.assertEqual(allow.counts["right_duplicate_keys"], 1)
        first = E.join(L, R, "k", how="left", on_duplicate_keys="first")
        self.assertEqual(first.counts["result_rows"], 3)
        self.assertEqual(first.merged["y"].tolist(), ["p", "s", ""])
        # many-to-one (orders -> customers) is the normal case and must not raise
        self.assertEqual(E.join(R, L, "k", how="left").counts["result_rows"], 4)
        # right join multiplies on the LEFT lookup side
        with self.assertRaises(E.DataNegarError):
            E.join(R, L, "k", how="right")


class TestMediumFixes(unittest.TestCase):
    def test_ragged_csv_rows(self):
        d = tempfile.mkdtemp()
        open(d + "/r.csv", "w", encoding="utf-8").write("a,b,c\n1,2,3\n4,5\n6,7,8,9\n10,11,12,\n")
        df, _ = E.table_from_grid(list(E.read_file(d + "/r.csv").values())[0], strict_width=True)
        self.assertEqual(sorted(df.attrs["ragged"]), [3, 4])                     # trailing empty field in row 5 is legit
        r = E.process(df, None, O)
        self.assertEqual(set(r.flags[r.flags["نوع"] == "ragged"]["ردیف"]), {3, 4})

    def test_text_not_mangled(self):
        self.assertEqual(cell("5 m² و ½ لیتر ㎏", "text").value, "5 m² و ½ لیتر ㎏")
        self.assertEqual(P.clean_spaces("ﻻ"), "لا")                              # presentation forms are still fixed
        self.assertEqual(cell("ندارد", "text").value, "ندارد")                   # real content in a notes column
        self.assertEqual(cell("ندارد", "number").status, "missing")
        self.assertEqual(cell("نامشخص", "text").value, "نامشخص")
        self.assertEqual(cell("نامشخص", "text").status, "ok")
        self.assertEqual(cell("نامشخص", "number").status, "missing")

    def test_ranges(self):
        df = frame(["تعداد", "تاریخ"], [["-3", "1405/01/01"], ["4", "1350/01/01"], ["2", "1470/01/01"], ["1", "1405/02/02"]])
        specs = E.infer_specs(frame(["تعداد", "تاریخ"], [["1", "1405/01/01"]] * 3))
        r = E.process(df, specs, O)
        got = {(f.ردیف, f.ستون) for f in r.flags.itertuples() if f.نوع == "out_of_range"}
        self.assertEqual(got, {(2, "تعداد"), (3, "تاریخ"), (4, "تاریخ")})
        self.assertEqual(r.clean["تعداد"][2], "-3")                              # value kept, only flagged

    def test_config_roundtrip_reproduces_result(self):
        df, _ = E.table_from_grid(list(E.read_file(os.path.join(DATA, "orders_messy.xlsx")).values())[0])
        specs = E.infer_specs(df)
        specs[4].replacements = {"تهران": ["Tehran"]}
        opt = E.Options(digits="fa", checks=[("مبلغ کل", "تعداد", "قیمت واحد (تومان)")], remove_duplicates=True)
        blob = json.dumps(E.config_to_dict(specs, opt), ensure_ascii=False)
        specs2, opt2 = E.config_from_dict(json.loads(blob))
        self.assertEqual(specs, specs2)
        self.assertEqual(opt, opt2)
        pd.testing.assert_frame_equal(E.process(df, specs, opt).clean, E.process(df, specs2, opt2).clean)
        with self.assertRaises(E.DataNegarError):
            E.config_from_dict({"options": {"no_such_option": 1}})


class TestHostileFiles(unittest.TestCase):
    def test_zip_bomb_rejected_before_parsing(self):
        d = tempfile.mkdtemp()
        with zipfile.ZipFile(d + "/bomb.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
            with z.open("xl/big.bin", "w", force_zip64=True) as f:
                chunk = b"\0" * (1 << 20)
                for _ in range(420):
                    f.write(chunk)
        self.assertLess(os.path.getsize(d + "/bomb.xlsx"), 5 * 1024 * 1024)
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(d + "/bomb.xlsx")
        self.assertEqual(cm.exception.code, "TOO_BIG")

    def test_csv_giant_cell_and_unclosed_quote(self):
        d = tempfile.mkdtemp()
        open(d + "/g.csv", "w", encoding="utf-8").write("a,b\n" + "x" * 300000 + ",1\n")
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(d + "/g.csv")
        self.assertEqual(cm.exception.code, "CSV_PARSE")
        open(d + "/q.csv", "w", encoding="utf-8").write('a,b\n"abc,1\n2,3\n')
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(d + "/q.csv")
        self.assertEqual(cm.exception.code, "CSV_PARSE")

    def test_not_found_and_directory(self):
        with self.assertRaises(E.DataNegarError):
            E.read_file("/nonexistent/file.csv")
        with self.assertRaises(E.DataNegarError):
            E.read_file(tempfile.mkdtemp())

    def test_html_and_pdf_and_zip_disguised(self):
        d = tempfile.mkdtemp()
        open(d + "/x.xlsx", "wb").write(b"%PDF-1.4 fake")
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(d + "/x.xlsx")
        self.assertEqual(cm.exception.code, "UNSUPPORTED")
        with zipfile.ZipFile(d + "/y.xlsx", "w") as z:
            z.writestr("hello.txt", "hi")                                          # a zip that is not an Excel file
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(d + "/y.xlsx")
        self.assertEqual(cm.exception.code, "CORRUPT")


class TestEdgeShapes(unittest.TestCase):
    def run_grid(self, grid, **kw):
        df, _ = E.table_from_grid(grid, **kw)
        return df, E.process(df, None, O)

    def test_header_only(self):
        df, r = self.run_grid([["الف", "ب"]])
        self.assertEqual(len(r.clean), 0)
        self.assertEqual(r.quality_after["score"], 100.0)

    def test_single_column_and_all_missing_column(self):
        df, r = self.run_grid([["الف"], ["۱"], ["۲"]])
        self.assertEqual(r.clean["الف"].tolist(), ["1", "2"])
        df, r = self.run_grid([["الف", "ب"], ["1", ""], ["2", "-"], ["3", "نامشخص"]])
        self.assertEqual(r.quality_after["cells_empty"], 2)

    def test_duplicate_and_blank_headers_and_wide(self):
        df, _ = E.table_from_grid([["x", "x", "", "x"], ["1", "2", "3", "4"], ["5", "6", "7", "8"]])
        self.assertEqual(list(df.columns), ["x", "x_2", "ستون_3", "x_3"])
        wide = [[f"c{i}" for i in range(190)], [str(i) for i in range(190)], [str(i + 1) for i in range(190)]]
        self.assertEqual(E.process(E.table_from_grid(wide)[0], None, O).clean.shape, (2, 190))

    def test_weird_unicode_never_crashes(self):
        junk = ["😀", "\u202eevil\u202c", "a\x00b", "\ufeff\u200b", "ٱلسلام", "𝟙𝟚𝟛", "①②③", "１２３", "\x07\x08", "ﷲ"]
        df = frame(["a", "b", "c", "d"], [junk[i:i + 4] if i + 4 <= len(junk) else (junk[i:] + junk)[:4] for i in range(8)])
        specs = [E.ColumnSpec("a", "text"), E.ColumnSpec("b", "number"), E.ColumnSpec("c", "date"), E.ColumnSpec("d", "phone")]
        r = E.process(df, specs, O)
        self.assertEqual(len(r.clean), 8)
        X.write_xlsx(r, tempfile.mkdtemp() + "/w.xlsx")       # control characters must not corrupt the workbook

    def test_empty_frame_with_remove(self):
        r = E.process(frame(["a"], [["", ], ["  "]]), None, E.Options(remove_empty_rows=True))
        self.assertEqual(len(r.clean), 0)
        self.assertEqual(len(r.removed), 2)


class TestCLI(unittest.TestCase):
    def run_cli(self, *args):
        p = subprocess.run([sys.executable, os.path.join(ROOT, "datanegar_cli.py"), *args], capture_output=True, text=True, timeout=300)
        return p.returncode, json.loads(p.stdout), p.stderr

    def test_inspect_clean_gate_and_errors(self):
        src = os.path.join(DATA, "orders_messy.xlsx")
        h0 = hashlib.sha256(open(src, "rb").read()).hexdigest()
        code, out, err = self.run_cli("inspect", src)
        self.assertEqual((code, out["ok"], out["sheets"][0]["header_row"]), (0, True, 3))
        d = tempfile.mkdtemp()
        code, out, err = self.run_cli("clean", src, "--out", d, "--remove-empty", "--remove-duplicates")
        self.assertEqual(code, 0, err)
        self.assertGreater(out["quality_after"]["score"], out["quality_before"]["score"])
        for k in ("xlsx", "csv", "summary", "config"):
            self.assertTrue(os.path.exists(out["files"][k]), k)
        log = json.load(open(os.path.join(d, "orders_messy_run_log.json"), encoding="utf-8"))
        self.assertEqual(log["input_sha256"], h0)
        self.assertEqual(hashlib.sha256(open(src, "rb").read()).hexdigest(), h0)   # input untouched
        # re-running with the saved config reproduces the same numbers (repeatable operations)
        d2 = tempfile.mkdtemp()
        code, out2, _ = self.run_cli("clean", src, "--out", d2, "--config", out["files"]["config"])
        self.assertEqual((code, out2["rows_out"], out2["quality_after"]["score"]), (0, out["rows_out"], out["quality_after"]["score"]))
        code, out3, _ = self.run_cli("clean", src, "--out", tempfile.mkdtemp(), "--min-score", "99.99")
        self.assertEqual((code, out3["code"]), (3, "QUALITY_GATE"))
        code, bad, _ = self.run_cli("clean", os.path.join(DATA, "bad", "fake.csv"), "--out", d)
        self.assertEqual((code, bad["code"]), (2, "EXECUTABLE"))
        code, bad, _ = self.run_cli("clean", src, "--out", d, "--sheet", "نیست")
        self.assertEqual((code, bad["code"]), (2, "NO_SHEET"))


if __name__ == "__main__":
    unittest.main(verbosity=2)


class TestQualityRegressions(unittest.TestCase):
    def test_quality_rejects_inconsistent_counters_instead_of_clamping(self):
        with self.assertRaises(AssertionError):
            E._quality(1, 0, 1, 0, 5, 3, 0, 0, 1, 0)
        q = E._quality(1, 0, 1, 0, 1, 1, 0, 0, 1, 0)
        for key in ("completeness", "validity", "uniqueness", "consistency"):
            self.assertGreaterEqual(q[key], 0.0)
            self.assertLessEqual(q[key], 1.0)
        self.assertGreaterEqual(q["score"], 0.0)
        self.assertLessEqual(q["score"], 100.0)

    def test_r13_check_failure_does_not_corrupt_cell_validity(self):
        frame = pd.DataFrame({"جمع": [100], "تعداد": [2], "قیمت": [20]})
        specs = [E.ColumnSpec("جمع", "number"), E.ColumnSpec("تعداد", "number"), E.ColumnSpec("قیمت", "number")]
        result = E.process(frame, specs, E.Options(checks=[("جمع", "تعداد", "قیمت")]))
        self.assertEqual(result.quality_after["cells_invalid"], 0)
        self.assertEqual(result.quality_after["validity"], 1.0)
        self.assertEqual(len(result.flags[result.flags["نوع"] == "check_failed"]), 1)

    def test_quality_after_is_independent_of_removed_rows(self):
        frame = pd.DataFrame({"شناسه": ["1", "1", "2"], "مبلغ": ["10", "10", "20"]})
        specs = [E.ColumnSpec("شناسه", "id"), E.ColumnSpec("مبلغ", "number")]
        result = E.process(frame, specs, E.Options(remove_duplicates=True))
        self.assertEqual(result.quality_after["rows_total"], 2)
        self.assertEqual(result.quality_after["rows_duplicate"], 0)
        self.assertEqual(result.quality_after["validity"], 1.0)
