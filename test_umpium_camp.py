import contextlib
import io
import tempfile
import unittest
from pathlib import Path

import pandas as pd

from Umpium_Camp import combine_sheets, create_unpivot_sheet, map_vaccine_group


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


class VaccineReportTests(unittest.TestCase):
    def test_vaccine_labels_and_td_classification(self):
        examples = {
            "DTP-HB+Hib  3": "Penta3",
            "DTP-HB+Hib 1": "Penta1",
            "DTP-HB-Hib 2": "Penta2",
            "MMR1 (9 months)": "MMR1",
            "MMR2 (18 months)": "MMR2",
            "BCG (newborn)": "BCG",
            "OPV3 (6 months)": "OPV3",
            "HBV2 (2 months)": "Penta2",
            "LAJE1 : Lived attenuated": "JE",
            "dT3 (booster)": "TdAny",
            "dTANC 1": "TdAny",
            "TT1": "Td1",
            "DTP4 (booster)": None,
            "DTPOPV1": None,
            "OPV30": None,
            "IPV1": "IPV",
            "IPV2": "IPV2",
        }
        for vaccine, expected in examples.items():
            with self.subTest(vaccine=vaccine):
                self.assertEqual(map_vaccine_group(vaccine), expected)

    def test_reports_include_annotated_vaccines_without_visit_dates(self):
        rows = [
            ("1", "Male", "2026-03-01", "2026-07-01", "DTP-HB+Hib 3"),
            ("1", "Male", "2026-03-01", "2026-10-01", "DTP-HB+Hib 3"),
            ("2", "Female", "2025-09-01", "2026-07-01", "MMR1 (9 months)"),
            ("3", "Female", "2025-03-01", "2026-10-01", "MMR2 (18 months)"),
            ("1", "Male", "2026-03-01", "2026-07-01", "OPV3 (6 months)"),
            ("4", "Female", "2026-07-01", "2026-07-01", "BCG (newborn)"),
            ("3", "Female", "2025-03-01", "2026-10-01", "LAJE1 : Lived attenuated"),
            ("5", "Female", "2024-01-01", "2026-07-01", "DTP4 (booster)"),
            ("6", "Male", "2018-01-01", "2026-07-01", "BCG (newborn)"),
            ("8", "Male", "2026-03-01", "2026-10-01", "IPV2"),
            ("9", "Male", "2026-03-01", "2026-10-01", "IPV1"),
            ("10", "Female", "2024-01-01", "2026-10-01", "IPV2"),
            ("11", "Female", "2018-01-01", "2026-10-01", "IPV2"),
        ]
        data = pd.DataFrame(rows, columns=["hn", "sex", "birth_date", "vaccine_date", "vaccine"])
        data["child_name"] = "Child"
        data["mother_name"] = "Mother"
        existing = pd.DataFrame([{
            "hn": "7", "child_name": "Child", "mother_name": "Mother", "sex": "Male",
            "birth_date": "2026-01-01", "visit_date": "2026-02-01",
            "vaccine_date": "2026-02-01", "vaccine": "BCG",
        }])

        with tempfile.TemporaryDirectory() as directory:
            input_path = Path(directory) / "input.xlsx"
            output_path = Path(directory) / "output.xlsx"
            with pd.ExcelWriter(input_path) as writer:
                existing.to_excel(writer, sheet_name="with_visit", index=False)
                data.to_excel(writer, sheet_name="without_visit", index=False)
            with contextlib.redirect_stdout(io.StringIO()):
                combine_sheets(input_path, output_path)
            summary = pd.read_excel(output_path, sheet_name="Summary").set_index("period")
            indicator = pd.read_excel(output_path, sheet_name="Indicator").set_index("indicator")
            cumulative = pd.read_excel(output_path, sheet_name="alod_cummu_indicator")
            unpivot = pd.read_excel(output_path, sheet_name="Unpivot")

        self.assertEqual(summary.loc["Q3_2026", "Penta3_U1"], 1)
        self.assertEqual(summary.loc["Q4_2026", "Penta3_U1"], 1)
        self.assertEqual(summary.loc["Q3_2026", "MMR1_U1"], 1)
        self.assertEqual(summary.loc["Q4_2026", "MMR2_U5"], 1)
        self.assertEqual(summary.loc["Q3_2026", "OPV3_U1"], 1)
        self.assertEqual(summary.loc["Q3_2026", "BCG_U1"], 1)
        self.assertEqual(summary.loc["Q4_2026", "JE_U5"], 1)
        self.assertEqual(summary.loc["Q4_2026", "IPV_U1"], 1)
        self.assertEqual(summary.loc["Q4_2026", "IPV2_U1"], 1)
        self.assertEqual(summary.loc["Q4_2026", "IPV2_U5"], 1)
        self.assertEqual(summary.loc["Q4_2026", "IPV2_>5"], 1)
        self.assertEqual(summary.loc["Q3_2026", "Td At least one dose"], 0)
        self.assertEqual(indicator.loc["Penta3 under 1-yr-old", "Q3 U1 Male"], 1)
        self.assertEqual(indicator.loc["Penta3 under 1-yr-old", "Q4 U1 Male"], 1)
        self.assertEqual(indicator.loc["Td ALOD", "Q3 Total"], 0)
        self.assertEqual(indicator.loc["At least one dose under 5-yr-old", "Q4 Total"], 3)
        self.assertIn("Year", indicator.columns)
        self.assertNotIn("Period", indicator.columns)
        self.assertIn("Year", cumulative.columns)
        self.assertNotIn("Period", cumulative.columns)
        self.assertEqual(cumulative.loc[0, "S2 Total"], 5)
        self.assertEqual(unpivot["DTP-HB+Hib 3"].notna().sum(), 1)
        self.assertEqual(unpivot["DTP-HB+Hib 3"].dropna().iloc[0], pd.Timestamp("2026-07-01"))
        self.assertEqual(unpivot["BCG (newborn)"].notna().sum(), 1)


class UnpivotTests(unittest.TestCase):
    def test_one_row_per_hn_keeps_earliest_dose_and_latest_details(self):
        frame = pd.DataFrame([
            {"child_name": "Old", "hn": " A1 ", "sex": "F", "mother_name": "Mother",
             "vaccine": "BCG", "vaccine_date": "2026-07-01", "age_at_dose": 2},
            {"child_name": "New", "hn": "a1", "sex": "", "mother_name": "New mother",
             "vaccine": "BCG", "vaccine_date": "2026-10-01", "age_at_dose": 5},
            {"child_name": "", "hn": "A1", "sex": "", "mother_name": "",
             "vaccine": "IPV1", "vaccine_date": "2026-11-01", "age_at_dose": 6},
            {"child_name": "Newest", "hn": "A1", "sex": "", "mother_name": "",
             "vaccine": None, "vaccine_date": "2026-12-01", "age_at_dose": 7},
            {"child_name": "Other", "hn": "B2", "sex": "M", "mother_name": "Mother",
             "vaccine": "BCG", "vaccine_date": "2026-08-01", "age_at_dose": 3},
            {"child_name": "Unknown", "hn": None, "sex": "F", "mother_name": "Mother",
             "vaccine": "BCG", "vaccine_date": "2026-08-01", "age_at_dose": 3},
            {"child_name": "Unknown", "hn": None, "sex": "F", "mother_name": "Mother",
             "vaccine": "IPV1", "vaccine_date": "2026-09-01", "age_at_dose": 4},
        ])
        frame["vaccine_date"] = pd.to_datetime(frame["vaccine_date"])
        logs = io.StringIO()
        with contextlib.redirect_stdout(logs):
            unpivot = create_unpivot_sheet(frame)

        self.assertEqual(len(unpivot), 4)
        self.assertNotIn("visit_number", unpivot.columns)
        patient = unpivot.loc[unpivot["hn"] == "A1"].iloc[0]
        self.assertEqual(patient["child_name"], "Newest")
        self.assertEqual(patient["mother_name"], "New mother")
        self.assertEqual(patient["sex"], "F")
        self.assertEqual(patient["BCG"], pd.Timestamp("2026-07-01"))
        self.assertEqual(patient["BCG_age"], 2)
        self.assertEqual(patient["IPV1"], pd.Timestamp("2026-11-01"))
        self.assertEqual(unpivot["hn"].isna().sum(), 2)
        self.assertIn("Conflicting Unpivot details for 1 HN(s)", logs.getvalue())
        self.assertIn("2 Unpivot row(s) have no HN", logs.getvalue())


if __name__ == "__main__":
    unittest.main()
