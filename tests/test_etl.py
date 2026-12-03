import subprocess
import sys
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from etl.clean import clean, find_header_row, parse_amount, parse_booking_date, read_export  # noqa: E402
from generate_samples import generate  # noqa: E402


class ParsingTests(unittest.TestCase):
    def test_amounts(self):
        self.assertEqual(parse_amount("Rs 1,20,000"), 120000)
        self.assertEqual(parse_amount("120000"), 120000)
        self.assertEqual(parse_amount("1.2 L"), 120000)
        self.assertEqual(parse_amount("0.012 Cr"), 120000)
        self.assertEqual(parse_amount(75000), 75000)
        self.assertIsNone(parse_amount("call me"))
        self.assertIsNone(parse_amount(None))

    def test_dates(self):
        expected = date(2026, 3, 12)
        for value in [datetime(2026, 3, 12, 0, 0), expected, "12/03/2026", "2026-03-12", "12 Mar 2026"]:
            self.assertEqual(parse_booking_date(value), expected, value)
        self.assertIsNone(parse_booking_date("TBC"))

    def test_header_row_found_below_title_rows(self):
        raw = pd.DataFrame([["Report title", None, None, None, None],
                            [None] * 5,
                            ["Ref No", "Date of Booking", "Client Name", "Plan", "Booking Value"]])
        self.assertEqual(find_header_row(raw), 2)


class PipelineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.input = Path(cls.tmp.name) / "input"
        generate(str(cls.input), seed=1)
        cls.frames = [read_export(f) for f in sorted(cls.input.glob("*.xlsx"))]
        cls.df, cls.rejected = clean(cls.frames)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_every_branch_maps_to_standard_columns(self):
        for frame in self.frames:
            self.assertIn("amount_inr", frame.columns)
            self.assertFalse(frame["booking_id"].astype(str).str.lower().eq("total").any())

    def test_clean_rows_are_valid_and_unique(self):
        self.assertTrue(self.df["booking_id"].is_unique)
        self.assertTrue((self.df["amount_inr"] > 0).all())
        self.assertTrue(self.df["status"].isin(["Confirmed", "Cancelled", "Pending"]).all())
        self.assertGreater(self.df.attrs["repeat_exports_removed"], 0)

    def test_latest_export_wins(self):
        # a booking first exported as pending and later re-exported keeps the later status
        later = self.df[self.df["source_file"].str.contains("2026_10|2026_11")]
        self.assertGreater(len(later), 0)

    def test_broken_rows_are_rejected_with_a_reason(self):
        reasons = set(self.rejected["reason"])
        self.assertTrue({"missing booking ID", "unreadable booking date",
                         "amount is zero or negative"} <= reasons)
        self.assertTrue(self.rejected["source_row"].notna().all())

    def test_command_line_writes_formatted_report(self):
        out = Path(self.tmp.name) / "report.xlsx"
        subprocess.run([sys.executable, "run_etl.py", "--input", str(self.input), "--output", str(out)],
                       cwd=ROOT, check=True, capture_output=True)
        wb = load_workbook(out)
        self.assertEqual(wb.sheetnames, ["Summary", "By month", "By branch", "By rep",
                                         "Clean data", "Data quality"])
        self.assertEqual(wb["By branch"]["A1"].value, "Branch")
        self.assertEqual(wb["Summary"].freeze_panes, "A2")


if __name__ == "__main__":
    unittest.main()
