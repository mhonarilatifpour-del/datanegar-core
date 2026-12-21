"""Regression tests for row identity when DataFrame index labels are duplicated."""
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "engine"))

import pandas as pd
import engine as E
import export as X


class TestDuplicateIndexIdentity(unittest.TestCase):
    def test_duplicate_removal_drops_only_the_duplicate_position(self):
        df = pd.DataFrame(
            [["A", "10"], ["A", "10"], ["B", "20"]],
            columns=["code", "amount"], dtype=str,
        )
        df.index = [7, 7, 8]
        specs = [E.ColumnSpec("code", "text"), E.ColumnSpec("amount", "number")]

        result = E.process(df, specs, E.Options(remove_duplicates=True))

        self.assertEqual(len(result.clean), 2)
        self.assertEqual(result.clean["code"].tolist(), ["A", "B"])
        self.assertEqual(result.clean.index.tolist(), [7, 8])
        self.assertEqual(len(result.duplicates), 1)
        self.assertEqual(len(result.removed), 1)
        self.assertEqual(result.duplicates.iloc[0]["موقعیت ردیف"], 2)
        self.assertEqual(result.removed.iloc[0]["موقعیت ردیف"], 2)

    def test_empty_row_removal_drops_only_the_empty_position(self):
        df = pd.DataFrame(
            [["keep"], [""], ["also keep"]],
            columns=["value"], dtype=str,
        )
        df.index = [4, 4, 5]
        specs = [E.ColumnSpec("value", "text")]

        result = E.process(df, specs, E.Options(remove_empty_rows=True))

        self.assertEqual(result.clean["value"].tolist(), ["keep", "also keep"])
        self.assertEqual(result.clean.index.tolist(), [4, 5])
        self.assertEqual(len(result.removed), 1)

    def test_calculation_check_uses_each_physical_row(self):
        df = pd.DataFrame(
            [["2", "3", "6"], ["2", "3", "99"]],
            columns=["qty", "price", "total"], dtype=str,
        )
        df.index = [9, 9]
        specs = [
            E.ColumnSpec("qty", "number"),
            E.ColumnSpec("price", "number"),
            E.ColumnSpec("total", "number"),
        ]

        result = E.process(df, specs, E.Options(checks=[("total", "qty", "price")]))

        failed = result.flags[result.flags["نوع"] == "check_failed"]
        self.assertEqual(len(failed), 1)
        self.assertEqual(failed.iloc[0]["مقدار"], "99")
        self.assertEqual(failed.iloc[0]["موقعیت ردیف"], 2)

    def test_ragged_metadata_targets_physical_position_with_duplicate_index(self):
        grid = [
            ["code", "amount"],
            ["A", "10"],
            ["B"],             # source row 3 is ragged (missing second field)
            ["C", "30"],
        ]
        df, _ = E.table_from_grid(grid, strict_width=True)
        df.index = [7, 7, 8]
        specs = [E.ColumnSpec("code", "text"), E.ColumnSpec("amount", "text")]

        self.assertEqual(df.attrs["ragged_positions"], {
            1: {
                "source_row": 3,
                "note": "ردیف فقط 1 مقدار دارد ولی 2 ستون عنوان وجود دارد؛ احتمال جابه‌جایی ستون‌ها",
            }
        })
        result = E.process(df, specs, E.Options())
        ragged = result.flags[result.flags["نوع"] == "ragged"]

        self.assertEqual(len(ragged), 1)
        self.assertEqual(ragged.iloc[0]["ردیف"], 3)  # Original file row number.
        self.assertEqual(ragged.iloc[0]["موقعیت ردیف"], 2)  # Physical position, 1-based.
        self.assertEqual(result.quality_before["cells_invalid"], 1)

    def test_legacy_label_keyed_ragged_metadata_remains_supported(self):
        df = pd.DataFrame([["first"], ["second"]], columns=["value"], dtype=str)
        df.index = [7, 7]
        df.attrs["ragged"] = {7: "legacy ragged marker"}
        result = E.process(df, [E.ColumnSpec("value", "text")], E.Options())

        ragged = result.flags[result.flags["نوع"] == "ragged"]
        self.assertEqual(len(ragged), 1)
        self.assertEqual(ragged.iloc[0]["موقعیت ردیف"], 1)
        self.assertEqual(ragged.iloc[0]["توضیح"], "legacy ragged marker")

    def test_duplicate_index_exports_include_original_label_and_physical_position(self):
        import csv
        import tempfile

        df = pd.DataFrame([["A", "10"], ["A", "10"], ["B", "20"]],
                          columns=["code", "amount"], dtype=str)
        df.index = [7, 7, 8]
        specs = [E.ColumnSpec("code", "text"), E.ColumnSpec("amount", "number")]
        result = E.process(df, specs, E.Options(remove_duplicates=True))
        out_dir = tempfile.mkdtemp()
        csv_path = os.path.join(out_dir, "clean.csv")
        xlsx_path = os.path.join(out_dir, "clean.xlsx")

        X.write_csv(result, csv_path)
        with open(csv_path, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows[0][:2], ["ردیف اصلی", "موقعیت ردیف"])
        self.assertEqual([row[:2] for row in rows[1:]], [["7", "1"], ["8", "3"]])

        X.write_xlsx(result, xlsx_path)
        from openpyxl import load_workbook
        ws = load_workbook(xlsx_path, data_only=True)["داده تمیز"]
        self.assertEqual([ws.cell(1, c).value for c in (1, 2)], ["ردیف اصلی", "موقعیت ردیف"])
        self.assertEqual([[ws.cell(r, c).value for c in (1, 2)] for r in (2, 3)], [[7, 1], [8, 3]])

    def test_input_and_original_duplicate_index_are_preserved(self):
        df = pd.DataFrame([["x"], ["y"]], columns=["value"], dtype=str)
        df.index = [3, 3]
        before = df.copy(deep=True)

        result = E.process(df, [E.ColumnSpec("value", "text")])

        pd.testing.assert_frame_equal(df, before)
        self.assertEqual(result.clean.index.tolist(), [3, 3])


if __name__ == "__main__":
    unittest.main(verbosity=2)
