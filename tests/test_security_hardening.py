"""Security regression tests for untrusted spreadsheet and CSV inputs/exports."""
import csv
from decimal import Decimal
import os
import sys
import tempfile
import unittest
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "engine"))

import pandas as pd
from openpyxl import Workbook, load_workbook
import engine as E
import export as X
import persian as P


class TestInputHardening(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def test_html_disguised_as_csv_is_rejected(self):
        path = os.path.join(self.tmp, "fake.csv")
        with open(path, "w", encoding="utf-8") as f:
            f.write("<!doctype html><html><body>not a spreadsheet</body></html>")
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(path)
        self.assertIn(cm.exception.code, {"UNSUPPORTED", "INVALID_FORMAT"})

    def test_unclosed_csv_quote_is_rejected(self):
        path = os.path.join(self.tmp, "broken.csv")
        with open(path, "w", encoding="utf-8") as f:
            f.write('a,b\n"unclosed,1\n2,3\n')
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(path)
        self.assertEqual(cm.exception.code, "CSV_PARSE")

    def test_xlsx_sheet_count_limit_is_enforced(self):
        path = os.path.join(self.tmp, "many.xlsx")
        wb = Workbook()
        wb.active.title = "s0"
        for i in range(1, 4):
            wb.create_sheet(f"s{i}")
        wb.save(path)
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(path, limits={"max_sheets": 2})
        self.assertEqual(cm.exception.code, "TOO_MANY_SHEETS")

    def test_xlsx_column_limit_is_enforced_during_read(self):
        path = os.path.join(self.tmp, "wide.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.append(["a", "b", "c", "d"])
        ws.append([1, 2, 3, 4])
        wb.save(path)
        with self.assertRaises(E.DataNegarError) as cm:
            E.read_file(path, limits={"max_cols": 3})
        self.assertEqual(cm.exception.code, "TOO_MANY_COLS")


class TestExportFormulaInjection(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def test_csv_neutralizes_formula_like_values_in_every_column_type(self):
        values = ["=1+1", "+SUM(1,1)", "-2+3", "@SUM(1,1)", "\t=1+1", "  =1+1"]
        df = pd.DataFrame({"free_text": values, "numeric": values}, dtype=str)
        specs = [E.ColumnSpec("free_text", "text"), E.ColumnSpec("numeric", "number")]
        result = E.process(df, specs, E.Options())
        path = os.path.join(self.tmp, "out.csv")
        X.write_csv(result, path)
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
        for row in rows[1:]:
            for value in row:
                self.assertTrue(value.startswith("'"), repr(value))

    def test_xlsx_does_not_store_formula_like_input_as_formula(self):
        values = ["=1+1", "+SUM(1,1)", "-2+3", "@SUM(1,1)", "\t=1+1", "  =1+1"]
        df = pd.DataFrame({"payload": values}, dtype=str)
        result = E.process(df, [E.ColumnSpec("payload", "text")], E.Options())
        path = os.path.join(self.tmp, "out.xlsx")
        X.write_xlsx(result, path)
        ws = load_workbook(path, data_only=False)["داده تمیز"]
        for row in range(2, len(values) + 2):
            self.assertNotEqual(ws.cell(row, 2).data_type, "f")


class TestExcelNumericPrecision(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def test_large_numbers_are_preserved_as_exact_text_and_safe_numbers_stay_numeric(self):
        values = [
            "9007199254740993",
            "-9007199254740993",
            "0.12345678901234",
            "123456789012345",
            "0",
            "",
        ]
        identifiers = ["00123", "00007", "00000", "00042", "00000", "00001"]
        df = pd.DataFrame({"amount": values, "account_id": identifiers}, dtype=str)
        result = E.process(
            df,
            [E.ColumnSpec("amount", "number"), E.ColumnSpec("account_id", "id")],
            E.Options(),
        )
        path = os.path.join(self.tmp, "precision.xlsx")
        X.write_xlsx(result, path)

        ws = load_workbook(path, data_only=False)["داده تمیز"]
        # Column A is the original row label; B and C are the source columns.
        self.assertEqual(ws["B2"].value, "9007199254740993")
        self.assertEqual(ws["B2"].data_type, "s")
        self.assertEqual(ws["B3"].value, "-9007199254740993")
        self.assertEqual(ws["B3"].data_type, "s")

        self.assertEqual(ws["B4"].data_type, "n")
        self.assertEqual(Decimal(str(ws["B4"].value)), Decimal("0.12345678901234"))
        self.assertEqual(ws["B5"].data_type, "n")
        self.assertEqual(int(ws["B5"].value), 123456789012345)
        self.assertEqual(ws["B6"].value, 0)
        self.assertEqual(ws["B6"].data_type, "n")
        self.assertIsNone(ws["B7"].value)

        for row, expected in enumerate(identifiers, 2):
            self.assertEqual(ws.cell(row, 3).value, expected)
            self.assertEqual(ws.cell(row, 3).data_type, "s")
            self.assertEqual(ws.cell(row, 3).number_format, "@")


class TestJoinValidation(unittest.TestCase):
    def assert_bad_join(self, *args, **kwargs):
        with self.assertRaises(E.DataNegarError) as cm:
            E.join(*args, **kwargs)
        self.assertEqual(cm.exception.code, "BAD_JOIN")
        self.assertTrue(cm.exception.message_fa)

    def test_valid_multi_key_join_matches_all_keys_and_reports_unmatched_rows(self):
        left = pd.DataFrame({
            "customer_id": ["01", "02"],
            "order_date": ["1405/01/01", "1405/01/02"],
            "amount": ["100", "200"],
        })
        right = pd.DataFrame({
            "cid": ["01", "03"],
            "date": ["1405/01/01", "1405/01/03"],
            "name": ["A", "C"],
        })
        result = E.join(
            left, right, ["customer_id", "order_date"], ["cid", "date"],
            how="left", key_types=["id", "date"],
        )
        self.assertEqual(result.counts["matched_rows"], 1)
        self.assertEqual(result.counts["unmatched_left"], 1)
        self.assertEqual(result.counts["unmatched_right"], 1)
        self.assertEqual(result.counts["result_rows"], 2)
        self.assertEqual(result.merged.loc[0, "name"], "A")

    def test_right_key_count_must_match_left_key_count(self):
        left = pd.DataFrame({"a": ["1"], "b": ["2"]})
        right = pd.DataFrame({"x": ["1"]})
        self.assert_bad_join(left, right, ["a", "b"], ["x"], key_types=["text", "text"])

    def test_key_types_must_have_exactly_one_type_per_key(self):
        left = pd.DataFrame({"a": ["1"], "b": ["2"]})
        right = pd.DataFrame({"x": ["1"], "y": ["2"]})
        for types in (["text"], ["text", "text", "text"]):
            self.assert_bad_join(left, right, ["a", "b"], ["x", "y"], key_types=types)

    def test_missing_left_or_right_key_column_is_rejected(self):
        left = pd.DataFrame({"a": ["1"]})
        right = pd.DataFrame({"x": ["1"]})
        self.assert_bad_join(left, right, "missing", "x")
        self.assert_bad_join(left, right, "a", "missing")

    def test_empty_duplicate_and_malformed_key_lists_are_rejected(self):
        df = pd.DataFrame({"a": ["1"], "b": ["2"]})
        self.assert_bad_join(df, df, [], [])
        self.assert_bad_join(df, df, ["a", "a"], ["a", "b"])
        self.assert_bad_join(df, df, ["a", None], ["a", "b"])
        self.assert_bad_join(df, df, ["a"], ["a"], key_types="text")

    def test_unsupported_key_type_is_rejected_before_cleaning(self):
        df = pd.DataFrame({"a": ["1"]})
        self.assert_bad_join(df, df, "a", key_types=["currency"])

    def test_duplicate_dataframe_columns_are_rejected(self):
        left = pd.DataFrame([["1", "2"]], columns=["a", "a"])
        right = pd.DataFrame({"x": ["1"]})
        self.assert_bad_join(left, right, "a", "x")

    def test_internal_helper_column_collisions_are_rejected(self):
        left = pd.DataFrame({"a": ["1"], "__lid": [10]})
        right = pd.DataFrame({"x": ["1"]})
        self.assert_bad_join(left, right, "a", "x")

    def test_multi_key_duplicate_policy_is_preserved(self):
        left = pd.DataFrame({"a": ["1"], "b": ["2"], "lv": ["left"]})
        right = pd.DataFrame({"x": ["1", "1"], "y": ["2", "2"], "rv": ["first", "second"]})
        with self.assertRaises(E.DataNegarError) as cm:
            E.join(left, right, ["a", "b"], ["x", "y"], key_types=["text", "text"])
        self.assertEqual(cm.exception.code, "DUP_KEYS")

        first = E.join(
            left, right, ["a", "b"], ["x", "y"],
            key_types=["text", "text"], on_duplicate_keys="first",
        )
        allowed = E.join(
            left, right, ["a", "b"], ["x", "y"],
            key_types=["text", "text"], on_duplicate_keys="allow",
        )
        self.assertEqual(first.counts["result_rows"], 1)
        self.assertEqual(allowed.counts["result_rows"], 2)
        self.assertEqual(first.counts["duplicate_policy"], "first")
        self.assertEqual(allowed.counts["duplicate_policy"], "allow")


class TestStrictPersianIdentifiers(unittest.TestCase):
    def test_phone_rejects_letters_and_unsupported_symbols(self):
        for raw in (
            "abc09123456789xyz",
            "0912abc3456789",
            "0912/345/6789",
            "0912_345_6789",
            None,
        ):
            self.assertEqual(P.parse_phone(raw)[1], "invalid", repr(raw))

    def test_phone_accepts_digits_and_documented_separators(self):
        valid = {
            "۰۹۱۲ ۳۴۵ ۶۷۸۹": "09123456789",
            "٠٩١٢-٣٤٥-٦٧٨٩": "09123456789",
            "+98 (912) 345-6789": "09123456789",
            "0098-912-345-6789": "09123456789",
            "(021) 8877.6655": "02188776655",
        }
        for raw, expected in valid.items():
            self.assertEqual(P.parse_phone(raw)[0], expected, raw)

    def test_national_id_rejects_letters_and_unsupported_symbols(self):
        for raw in (
            "abc0013542419",
            "0013542419xyz",
            "00135/42419",
            "00135.42419",
            "+0013542419",
            None,
        ):
            self.assertEqual(P.parse_national_id(raw)[1], "invalid", repr(raw))

    def test_national_id_accepts_fa_arabic_digits_and_hyphen(self):
        self.assertEqual(P.parse_national_id("۰۰۱-۳۵۴-۲۴۱۹")[0], "0013542419")
        self.assertEqual(P.parse_national_id("٠٠١-٣٥٤-٢٤١٩")[0], "0013542419")

    def test_national_id_leading_zero_restoration_and_checksum_remain(self):
        value, status, note = P.parse_national_id("13542419")
        self.assertEqual((value, status), ("0013542419", "ok"))
        self.assertTrue(note)
        self.assertEqual(P.parse_national_id("1234567890")[1], "invalid")


if __name__ == "__main__":
    unittest.main(verbosity=2)
