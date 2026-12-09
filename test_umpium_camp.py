import contextlib
import io
import tempfile
import unittest
from pathlib import Path

import pandas as pd

from Umpium_Camp import combine_sheets


class DuplicateHandlingTests(unittest.TestCase):
    def test_duplicates_require_matching_hn_vaccine_and_date(self):
        first_sheet = pd.DataFrame(
            [
                {"hn": "1", "vaccine": "BCG", "vaccine_date": "2569-07-02", "birth_date": "2569-01-01", "sex": "Male"},
                {"hn": "1", "vaccine": "BCG", "vaccine_date": "2026-07-02 12:00:00", "birth_date": "2569-01-01", "sex": "Male"},
                {"hn": "1", "vaccine": "BCG", "vaccine_date": "2026-10-01", "birth_date": "2569-01-01", "sex": "Male"},
                {"hn": "2", "vaccine": "BCG", "vaccine_date": "2026-07-02", "birth_date": "2569-01-01", "sex": "Female"},
                {"hn": "1", "vaccine": "IPV1", "vaccine_date": "2026-07-02", "birth_date": "2569-01-01", "sex": "Male"},
                {"hn": "1", "vaccine": "BCG", "vaccine_date": None, "birth_date": "2569-01-01", "sex": "Male"},
                {"hn": "1", "vaccine": "BCG", "vaccine_date": None, "birth_date": "2569-01-01", "sex": "Male"},
            ]
        )
        second_sheet = pd.DataFrame(
            [{"hn": "1", "vaccine": "bcg", "visit_date": "2026-10-01", "birth_date": "2569-01-01", "sex": "Male"}]
        )

        with tempfile.TemporaryDirectory() as directory:
            input_path = Path(directory) / "input.xlsx"
            output_path = Path(directory) / "output.xlsx"
            with pd.ExcelWriter(input_path) as writer:
                first_sheet.to_excel(writer, sheet_name="first", index=False)
                second_sheet.to_excel(writer, sheet_name="second", index=False)

            logs = io.StringIO()
            with contextlib.redirect_stdout(logs):
                combine_sheets(input_path, output_path)

            combined = pd.read_excel(output_path, sheet_name="Combined")
            summary = pd.read_excel(output_path, sheet_name="Summary").set_index("period")

        self.assertEqual(len(combined), 6)
        self.assertEqual(combined["vaccine_date"].isna().sum(), 2)
        self.assertEqual(summary.loc["Q3_2026", "BCG_U1"], 2)
        self.assertEqual(summary.loc["Q4_2026", "BCG_U1"], 1)
        self.assertIn("2 duplicate row(s)", logs.getvalue())
        self.assertIn("2 row(s) with missing or invalid vaccine_date", logs.getvalue())


if __name__ == "__main__":
    unittest.main()
