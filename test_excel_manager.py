import datetime
import tempfile
import unittest
import pytest
from pathlib import Path

from openpyxl import Workbook

from config import Config
from excel_manager import ExcelManager

pytestmark = pytest.mark.integration


class TestExcelManagerReports(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.mock_excel_path_dir = Path(self.temp_dir.name)

        # Create the template file that ExcelManager expects
        mock_template_path = self.mock_excel_path_dir / Config.EXCEL_TEMPLATE_NAME
        wb_template = Workbook()
        wb_template.create_sheet(Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME)
        wb_template.save(mock_template_path)

        self.excel_manager = ExcelManager(
            base_path=self.mock_excel_path_dir, active_filename=Config.EXCEL_TEMPLATE_NAME
        )

        wb = Workbook()
        # Ensure we have a valid active sheet and rename it
        if wb.active is not None:
            wb.active.title = "Týden 1"
            sheet1 = wb.active
        else:
            sheet1 = wb.create_sheet("Týden 1")

        sheet1["A8"], sheet1["A9"], sheet1["A10"] = "Pepa Novák", "Jana Modrá", "Karel Bílý"
        sheet1["B6"], sheet1["D6"], sheet1["F6"], sheet1["H6"], sheet1["J6"] = (
            datetime.date(2023, 1, 2),
            datetime.date(2023, 1, 3),
            datetime.date(2023, 1, 4),
            datetime.date(2023, 1, 5),
            datetime.date(2023, 1, 6),
        )
        sheet1["B8"], sheet1["D8"], sheet1["F8"], sheet1["H8"] = 8, 7.5, 0, 6
        sheet1["B9"], sheet1["D9"], sheet1["H9"], sheet1["J9"] = 7, 8, 0, 7.5
        sheet1["B10"] = 5

        sheet2 = wb.create_sheet("Týden 2")
        sheet2["A8"], sheet2["A9"] = "Pepa Novák", "Jana Modrá"
        sheet2["B6"], sheet2["D6"] = datetime.date(2023, 1, 9), datetime.date(2023, 1, 10)
        sheet2["B8"], sheet2["D8"], sheet2["B9"] = 8.5, 8, 6.5

        sheet3 = wb.create_sheet("Týden 5")
        sheet3["A8"], sheet3["A9"] = "Pepa Novák", "Karel Bílý"
        sheet3["B6"], sheet3["D6"] = datetime.date(2023, 2, 6), datetime.date(2023, 2, 7)
        sheet3["B8"], sheet3["B9"], sheet3["D9"] = 7, 8, 4

        sheet4 = wb.create_sheet("Týden 6")
        sheet4["A8"] = "Pepa Novák"
        sheet4["B6"], sheet4["D6"] = "neplatne-datum", datetime.date(2023, 1, 17)
        sheet4["B8"], sheet4["D8"] = 5, 5

        sheet_span = wb.create_sheet("Týden Span")
        sheet_span["A8"] = "Test Span User"
        sheet_span["B6"], sheet_span["D6"], sheet_span["F6"] = (
            datetime.date(2023, 1, 30),
            datetime.date(2023, 1, 31),
            datetime.date(2023, 2, 1),
        )
        sheet_span["B8"], sheet_span["D8"], sheet_span["F8"] = 8, 7, 6

        wb.save(self.mock_excel_path_dir / Config.EXCEL_TEMPLATE_NAME)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_invalid_input_parameters(self):
        with self.assertRaises(ValueError):
            self.excel_manager.generate_monthly_report(month=0, year=2023)
        with self.assertRaises(ValueError):
            self.excel_manager.generate_monthly_report(month=1, year=1999)

    def test_january_report(self):
        report = self.excel_manager.generate_monthly_report(month=1, year=2023)
        self.assertEqual(report.get("Pepa Novák", {}).get("total_hours"), 43.0)
        self.assertEqual(report.get("Pepa Novák", {}).get("free_days"), 1)
        self.assertEqual(report.get("Jana Modrá", {}).get("total_hours"), 29.0)
        self.assertEqual(report.get("Jana Modrá", {}).get("free_days"), 1)
        self.assertEqual(report.get("Karel Bílý", {}).get("total_hours"), 5.0)
        self.assertEqual(report.get("Test Span User", {}).get("total_hours"), 15.0)

    def test_february_report(self):
        report = self.excel_manager.generate_monthly_report(month=2, year=2023)
        self.assertEqual(report.get("Pepa Novák", {}).get("total_hours"), 7.0)
        self.assertEqual(report.get("Karel Bílý", {}).get("total_hours"), 12.0)
        self.assertEqual(report.get("Test Span User", {}).get("total_hours"), 6.0)

    def test_employee_filtering(self):
        report = self.excel_manager.generate_monthly_report(month=1, year=2023, employees=["Pepa Novák", "Jana Modrá"])
        self.assertIn("Pepa Novák", report)
        self.assertIn("Jana Modrá", report)
        self.assertNotIn("Karel Bílý", report)

    def test_no_data_for_month(self):
        report = self.excel_manager.generate_monthly_report(month=3, year=2023)
        self.assertEqual(len(report), 0)


if __name__ == "__main__":
    unittest.main()
