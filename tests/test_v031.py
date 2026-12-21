"""v0.3.1: interplay of the merged ChatGPT fixes (positional row identity) with pipelines, highlights and the CLI."""
import json
import os
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "engine"))
DATA = os.path.join(ROOT, "samples", "data")

import pandas as pd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
import engine as E  # noqa: E402
import export as X  # noqa: E402
import pipeline as PL  # noqa: E402

RED, BLUE, GREY = "F8CBAD", "DDEBF7", "E7E6E6"


def color(cell):
    return cell.fill.fgColor.rgb[-6:] if cell.fill and cell.fill.fill_type == "solid" else None


def dup_label_frame():
    # every row carries the SAME label (e.g. a frame built by concatenating tables): labels cannot identify rows
    rows = [["1405/01/05", "Tehran", "10"],        # 1  city variant -> changed
            ["1405/13/09", "تهران", "20"],           # 2  invalid date -> problem
            ["1405/02/02", "تهران", "30"],           # 3  fine
            ["1405/02/02", "تهران", "30"],           # 4  exact duplicate of 3
            ["", "", ""],                            # 5  empty row
            ["1405/03/03", "Esfahan", "40"]]         # 6  city variant -> changed
    df = pd.DataFrame(rows, columns=["تاریخ", "شهر", "مبلغ"], dtype=str)
    df.index = [7] * len(rows)
    return df


def pipe_for(df, remove=False):
    specs = [E.ColumnSpec("تاریخ", "date"), E.ColumnSpec("شهر", "text"), E.ColumnSpec("مبلغ", "number")]
    post = [{"op": "replace_values", "column": "شهر", "mapping": {"تهران": ["Tehran"], "اصفهان": ["Esfahan"]}}]
    return PL.make_pipeline(specs, E.Options(remove_empty_rows=remove, remove_duplicates=remove), post=post, expects=list(df.columns))


class TestDuplicateLabelsEndToEnd(unittest.TestCase):
    def test_highlights_land_on_the_right_physical_rows(self):
        df = dup_label_frame()
        run = PL.run_pipeline(df, pipe_for(df))
        d = tempfile.mkdtemp()
        X.write_xlsx(run.result, d + "/h.xlsx")
        ws = load_workbook(d + "/h.xlsx")["داده تمیز"]
        headers = [c.value for c in ws[1]]
        self.assertEqual(headers[:3], ["ردیف اصلی", "موقعیت ردیف", "تاریخ"])
        col = {h: j + 1 for j, h in enumerate(headers)}
        excel_row = lambda position: position + 1            # header is row 1, nothing was removed
        self.assertEqual(color(ws.cell(excel_row(2), col["تاریخ"])), RED)                # invalid date, position 2
        self.assertEqual(color(ws.cell(excel_row(1), col["شهر"])), BLUE)                 # Tehran -> تهران, position 1
        self.assertEqual(color(ws.cell(excel_row(6), col["شهر"])), BLUE)                 # Esfahan -> اصفهان, position 6
        self.assertEqual(color(ws.cell(excel_row(4), col["مبلغ"])), GREY)                # duplicate, position 4
        self.assertIsNone(color(ws.cell(excel_row(3), col["مبلغ"])))                     # the original is NOT grey
        self.assertEqual([ws.cell(i, col["موقعیت ردیف"]).value for i in range(2, 8)], [1, 2, 3, 4, 5, 6])

    def test_transform_logs_map_through_removed_rows(self):
        df = dup_label_frame()
        run = PL.run_pipeline(df, pipe_for(df, remove=True))
        out = run.result.clean
        self.assertEqual(len(out), 4)                                        # empty row and the duplicate are gone
        self.assertEqual(list(out.attrs["source_positions"]), [1, 2, 3, 6])
        ch = run.result.changes
        r12 = ch[ch["قاعده"] == "R12"]
        self.assertEqual(sorted(r12["موقعیت ردیف"]), [1, 6])                    # physical positions, not labels or local indexes
        self.assertEqual(out["شهر"].tolist(), ["تهران", "تهران", "تهران", "اصفهان"])
        d = tempfile.mkdtemp()
        X.write_xlsx(run.result, d + "/r.xlsx")
        ws = load_workbook(d + "/r.xlsx")["داده تمیز"]
        col = {c.value: j + 1 for j, c in enumerate(ws[1])}
        self.assertEqual(color(ws.cell(5, col["شهر"])), BLUE)               # position 6 is now the 4th data row -> Excel row 5
        self.assertEqual(color(ws.cell(3, col["تاریخ"])), RED)              # position 2 -> Excel row 3
        self.assertEqual(len(run.result.removed), 2)
        self.assertEqual(sorted(run.result.removed["موقعیت ردیف"]), [4, 5])

    def test_unique_labels_keep_old_report_shape(self):
        df = dup_label_frame()
        df.index = range(2, 8)
        run = PL.run_pipeline(df, pipe_for(df))
        self.assertNotIn("موقعیت ردیف", run.result.changes.columns)
        self.assertEqual(list(run.result.changes.columns), ["ردیف", "ستون", "قاعده", "قبل", "بعد"])


class TestLenientCsv(unittest.TestCase):
    def write(self, text):
        d = tempfile.mkdtemp()
        p = d + "/t.csv"
        open(p, "w", encoding="utf-8").write(text)
        return p

    def test_strict_reports_line_and_lenient_reads_with_warning(self):
        p = self.write('a,b\n1,2\n3,4\n"5,6\n7,8\n')
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(p)
        self.assertEqual(cm.exception.code, "CSV_PARSE")
        self.assertIn("خط", cm.exception.message_fa)
        self.assertIn("--lenient-csv", cm.exception.message_fa)
        g = list(E.read_file(p, csv_mode="lenient").values())[0]
        self.assertGreaterEqual(len(g), 3)
        self.assertTrue(E.read_file.last_warnings)                          # odd number of quotes is called out
        q = self.write('a,b\n"abc"def,5\n6,7\n')
        with self.assertRaises(E.DataNegarError) as malformed:
            E.read_file(q, csv_mode="lenient")
        self.assertEqual(malformed.exception.code, "CSV_PARSE")
        q2 = self.write('a,b\n"unfinished,5\n6,7')
        repaired = E.read_file(q2, csv_mode="lenient")
        self.assertEqual(len(list(repaired.values())[0]), 2)  # remainder is one quoted field/record
        self.assertEqual(len(E.read_file.last_warnings), 1)
        self.assertIn("خط 3", E.read_file.last_warnings[0])
        ok = self.write("a,b\n1,2\n")
        E.read_file(ok, csv_mode="lenient")
        self.assertEqual(E.read_file.last_warnings, [])                     # clean files produce no noise

    def test_invalid_csv_mode_is_rejected(self):
        p = self.write("a,b\n1,2\n")
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(p, csv_mode="anything")
        self.assertEqual(cm.exception.code, "BAD_CSV_MODE")

    def test_cli_flag(self):
        p = self.write('a,b\n1,2\n"3,4\n5,6\n')
        run = lambda *a: subprocess.run([sys.executable, os.path.join(ROOT, "datanegar_cli.py"), *a], capture_output=True, text=True)
        r = run("inspect", p)
        self.assertEqual((r.returncode, json.loads(r.stdout)["code"]), (2, "CSV_PARSE"))
        r = run("inspect", p, "--lenient-csv")
        out = json.loads(r.stdout)
        self.assertEqual((r.returncode, out["ok"]), (0, True))
        self.assertTrue(out["read_warnings"])


class TestRegressionsFromReview(unittest.TestCase):
    def test_slash_numbers_are_ambiguous_not_guessed(self):
        c = E.clean_cell("12/5", E.ColumnSpec("x", "number"), E.Options())
        self.assertEqual((c.status, c.value), ("ambiguous", "12/5"))

    def test_csv_formula_injection_with_leading_whitespace(self):
        df = pd.DataFrame({"نام": [" =1+1", "\t=cmd", "ok"], "مبلغ": ["-5", "-2+3", "7"]}, dtype=str)
        df.index = [2, 3, 4]
        r = E.process(df, [E.ColumnSpec("نام"), E.ColumnSpec("مبلغ", "number")], E.Options())
        d = tempfile.mkdtemp()
        X.write_csv(r, d + "/o.csv")
        import csv
        rows = list(csv.reader(open(d + "/o.csv", encoding="utf-8-sig", newline="")))
        self.assertTrue(rows[1][0].startswith("'"))
        self.assertTrue(rows[2][0].startswith("'"))
        self.assertEqual(rows[1][1], "-5")


if __name__ == "__main__":
    unittest.main(verbosity=2)
