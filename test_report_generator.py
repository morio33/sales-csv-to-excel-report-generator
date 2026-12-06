import unittest
import os
import csv
import tempfile
from decimal import Decimal
from openpyxl import load_workbook

from report_generator import (
    clean_data,
    compute_summary,
    flag_suspicious,
    preflight_checks,
    to_money,
    write_excel
)


class TestReportGenerator(unittest.TestCase):

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()

        self.test_csv = os.path.join(
            self.temp_dir.name,
            "test_mock_data.csv"
        )

        with open(self.test_csv, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)

            writer.writerow(["Date", "Product", "Quantity", "Price"])
            writer.writerow(["2026-10-01", "Laptop", "2", "100.00"])
            writer.writerow(["2026-10-02", "Mouse", "5", "20.00"])
            writer.writerow(["", "Monitor", "1", "300.00"])
            writer.writerow(["2026-10-03", "Keyboard", "-1", "50.00"])
            writer.writerow(["2026-10-01", "Laptop", "2", "100.00"])

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_to_money(self):
        self.assertEqual(
            to_money(Decimal("10.555")),
            Decimal("10.56")
        )

        self.assertEqual(
            to_money(Decimal("10.00")),
            Decimal("10.00")
        )

    def test_preflight_missing_file(self):
        missing_file = os.path.join(
            self.temp_dir.name,
            "does_not_exist.csv"
        )

        self.assertFalse(preflight_checks(missing_file))

    def test_clean_data(self):
        cleaned, reasons, rejected = clean_data(self.test_csv)

        self.assertEqual(len(cleaned), 4)
        self.assertEqual(reasons["missing_date"], 1)
        self.assertEqual(len(rejected), 1)

        self.assertEqual(
            cleaned[0]["Price"],
            Decimal("100.00")
        )

    def test_invalid_date_is_rejected(self):
        csv_path = os.path.join(
            self.temp_dir.name,
            "invalid_date.csv"
        )

        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["Date", "Product", "Quantity", "Price"])
            writer.writerow(["2026-10-01", "Laptop", "2", "100.00"])
            writer.writerow(["2026-02-30", "Mouse", "1", "20.00"])
            writer.writerow(["2026-2-3", "Keyboard", "1", "50.00"])

        cleaned, reasons, rejected = clean_data(csv_path)

        self.assertEqual(len(cleaned), 1)
        self.assertEqual(reasons["invalid_date"], 2)
        self.assertEqual(len(rejected), 2)
        self.assertEqual(rejected[0]["raw"]["Date"], "2026-02-30")
        self.assertEqual(rejected[1]["raw"]["Date"], "2026-2-3")

    def test_compute_summary(self):
        mock_cleaned = [
            {
                "Date": "2026-10-01",
                "Product": "Laptop",
                "Quantity": 2,
                "Price": Decimal("100.00")
            },
            {
                "Date": "2026-10-02",
                "Product": "Mouse",
                "Quantity": 1,
                "Price": Decimal("20.00")
            }
        ]

        summary = compute_summary(mock_cleaned)

        self.assertEqual(
            summary["total_revenue"],
            Decimal("220.00")
        )

        self.assertEqual(summary["top_product"], "Laptop")

        self.assertEqual(
            summary["by_product"]["Laptop"],
            Decimal("200.00")
        )

    def test_flag_suspicious(self):
        mock_cleaned = [
            {
                "Date": "2026-10-01",
                "Product": "Laptop",
                "Quantity": -1,
                "Price": Decimal("100.00")
            }
        ]

        flags = flag_suspicious(mock_cleaned)

        self.assertEqual(len(flags), 1)
        self.assertEqual(flags[0]["flag"], "negative_quantity")

    def test_duplicate_detection(self):
        mock_cleaned = [
            {
                "Date": "2026-10-01",
                "Product": "Laptop",
                "Quantity": 2,
                "Price": Decimal("100.00")
            },
            {
                "Date": "2026-10-01",
                "Product": "Laptop",
                "Quantity": 2,
                "Price": Decimal("100.00")
            }
        ]

        flags = flag_suspicious(mock_cleaned)

        duplicate_flags = [
            flag for flag in flags
            if flag["flag"] == "possible_duplicate"
        ]

        self.assertEqual(len(duplicate_flags), 1)

    def test_utf8_bom_encoding(self):
        csv_path = os.path.join(
            self.temp_dir.name,
            "utf8_bom.csv"
        )

        with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["Date", "Product", "Quantity", "Price"])
            writer.writerow(["2026-12-01", "Café", "2", "15.50"])

        self.assertTrue(preflight_checks(csv_path))

        cleaned, reasons, rejected = clean_data(csv_path)

        self.assertEqual(len(cleaned), 1)
        self.assertEqual(cleaned[0]["Product"], "Café")

    def test_windows1252_encoding(self):
        csv_path = os.path.join(
            self.temp_dir.name,
            "windows1252.csv"
        )

        with open(csv_path, "w", newline="", encoding="cp1252") as f:
            writer = csv.writer(f)
            writer.writerow(["Date", "Product", "Quantity", "Price"])
            writer.writerow(["2026-12-01", "Café", "2", "15.50"])

        self.assertTrue(
            preflight_checks(csv_path, encoding="cp1252")
        )

        cleaned, reasons, rejected = clean_data(
            csv_path,
            encoding="cp1252"
        )

        self.assertEqual(len(cleaned), 1)
        self.assertEqual(cleaned[0]["Product"], "Café")

    def test_semicolon_delimiter(self):
        csv_path = os.path.join(
            self.temp_dir.name,
            "semicolon.csv"
        )

        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["Date", "Product", "Quantity", "Price"])
            writer.writerow(["2026-12-01", "Laptop", "2", "100.00"])

        self.assertTrue(
            preflight_checks(csv_path, delimiter=";")
        )

        cleaned, reasons, rejected = clean_data(
            csv_path,
            delimiter=";"
        )

        self.assertEqual(len(cleaned), 1)
        self.assertEqual(cleaned[0]["Product"], "Laptop")

    def test_invalid_utf8_returns_none(self):
        csv_path = os.path.join(
            self.temp_dir.name,
            "invalid_utf8.csv"
        )

        with open(csv_path, "wb") as f:
            f.write(b"Date,Product,Quantity,Price\n")
            f.write(b"2026-12-01,Caf\xe9,2,15.50\n")

        result = clean_data(csv_path, encoding="utf-8")

        self.assertIsNone(result)

    def test_preflight_rejects_invalid_utf8_header(self):
        csv_path = os.path.join(
            self.temp_dir.name,
            "invalid_header.csv"
        )

        with open(csv_path, "wb") as f:
            f.write(b"Date,Product,Quantity,Price\xe9\n")

        self.assertFalse(
            preflight_checks(csv_path, encoding="utf-8")
        )

    def test_report_generated_when_all_records_rejected(self):
        csv_path = os.path.join(
            self.temp_dir.name,
            "all_rejected.csv"
        )

        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["Date", "Product", "Quantity", "Price"])
            writer.writerow(["", "Laptop", "2", "100.00"])
            writer.writerow(["2026-12-01", "Mouse", "abc", "20.00"])

        cleaned, reasons, rejected = clean_data(csv_path)

        summary = compute_summary(cleaned)
        flags = flag_suspicious(cleaned)

        output_dir = os.path.join(self.temp_dir.name, "reports")

        write_excel(
            cleaned,
            summary,
            reasons,
            rejected,
            flags,
            csv_path,
            output_dir
        )

        report_path = os.path.join(
            output_dir,
            "all_rejected_report.xlsx"
        )

        self.assertTrue(os.path.exists(report_path))

        wb = load_workbook(report_path)

        self.assertEqual(
            wb.sheetnames,
            ["Summary", "Details", "Audit", "Rejected Records", "Flags"]
        )

        self.assertEqual(wb["Details"].max_row, 1)
        self.assertEqual(wb["Audit"]["B2"].value, 2)
        self.assertEqual(wb["Audit"]["B3"].value, 0)
        self.assertEqual(wb["Audit"]["B4"].value, 2)
        self.assertEqual(wb["Rejected Records"].max_row, 3)
        self.assertEqual(wb["Flags"]["B3"].value, 0)
        self.assertEqual(
            wb["Flags"]["B4"].value,
            "No transactions were flagged for review by the current checks."
        )

        # Verify worksheet navigation settings
        self.assertEqual(wb["Details"].freeze_panes, "A2")
        self.assertEqual(wb["Details"].auto_filter.ref, "A1:E1")

        self.assertEqual(wb["Rejected Records"].freeze_panes, "A2")
        self.assertEqual(wb["Rejected Records"].auto_filter.ref, "A1:G3")

        self.assertEqual(wb["Flags"].freeze_panes, "A7")
        self.assertEqual(wb["Flags"].auto_filter.ref, "A6:G6")

        wb.close()

    def test_excel_date_quantity_and_currency_formatting(self):
        cleaned, reasons, rejected = clean_data(self.test_csv)
        summary = compute_summary(cleaned)
        flags = flag_suspicious(cleaned)

        output_dir = os.path.join(self.temp_dir.name, "format_reports")

        write_excel(
            cleaned,
            summary,
            reasons,
            rejected,
            flags,
            self.test_csv,
            output_dir
        )

        report_path = os.path.join(
            output_dir,
            "test_mock_data_report.xlsx"
        )

        wb = load_workbook(report_path)

        # Check date formatting in Details
        date_cell = wb["Details"]["A2"]
        self.assertTrue(date_cell.is_date)
        self.assertEqual(date_cell.value.strftime("%d-%b-%Y"), "01-Oct-2026")
        self.assertEqual(date_cell.number_format, "dd-mmm-yyyy")

        # Check quantity formatting in Details
        self.assertEqual(
            wb["Details"]["C2"].number_format,
            '#,##0;[Red]-#,##0'
        )

        # Check currency formatting
        self.assertEqual(
            wb["Summary"]["B4"].number_format,
            '"$"#,##0.00;[Red]-"$"#,##0.00'
        )

        self.assertEqual(
            wb["Details"]["D2"].number_format,
            '"$"#,##0.00;[Red]-"$"#,##0.00'
        )

        # Check date and quantity formatting in Flags
        flag_date = wb["Flags"]["C7"]
        self.assertTrue(flag_date.is_date)
        self.assertEqual(flag_date.number_format, "dd-mmm-yyyy")
        self.assertEqual(
            wb["Flags"]["E7"].number_format,
            '#,##0;[Red]-#,##0'
        )

        # Check rejected raw quantity remains text
        self.assertEqual(
            wb["Rejected Records"]["E2"].value,
            "1"
        )

        wb.close()

if __name__ == "__main__":
    unittest.main()
