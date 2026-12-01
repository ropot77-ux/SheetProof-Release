import csv
import hashlib
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

import checker


class CheckerTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def test_original_customers_workbook_is_not_misclassified(self):
        original = Path(__file__).resolve().parents[1] / "samples" / "customers.xlsx"
        before = hashlib.sha256(original.read_bytes()).digest()
        source = self.root / "customers.xlsx"
        source.write_bytes(original.read_bytes())
        self.assertFalse(checker._is_sheetproof_report(source))
        result = checker.inspect_file(source)
        try:
            self.assertEqual(result["total_rows"], 5)
            self.assertTrue(result["report"].exists())
            self.assertTrue(any(issue[1] == "Invalid email" for issue in result["issues"]))
            self.assertEqual(hashlib.sha256(original.read_bytes()).digest(), before)
        finally:
            result["report"].unlink(missing_ok=True)

    def test_existing_sample_reports_are_recognized(self):
        samples = Path(__file__).resolve().parents[1] / "samples"
        report_files = [path for path in samples.glob("*.xlsx")
                        if path.name != "customers.xlsx" and not path.name.startswith("~$")]
        self.assertGreaterEqual(len(report_files), 5)
        for path in report_files:
            with self.subTest(report=path.name):
                self.assertTrue(checker._is_sheetproof_report(path))

    def test_existing_report_is_rejected_without_modification(self):
        source = self.root / "source.csv"
        source.write_text("Name,Email\nAda,ada@example.com\n", encoding="utf-8")
        report = checker.inspect_file(source)["report"]
        before = report.read_bytes()
        with self.assertRaisesRegex(ValueError, "تقرير سابق"):
            checker.inspect_file(report)
        self.assertEqual(report.read_bytes(), before)

    def test_existing_report_destination_is_never_overwritten(self):
        source = self.root / "people.csv"
        source.write_text("Name\nAda\n", encoding="utf-8")
        first = checker.inspect_file(source)["report"]
        first_bytes = first.read_bytes()
        second = checker.inspect_file(source)["report"]
        self.assertNotEqual(first, second)
        self.assertEqual(first.read_bytes(), first_bytes)
        self.assertEqual(second.name, "people_csv_report_2.xlsx")

    def test_semicolon_utf8_bom_blanks_duplicates_and_emails(self):
        source = self.root / "arabic.csv"
        source.write_text(
            "Name;Email;Note\nليلى;Layla@Example.com;ok\nليلى;layla@example.com;ok\nعمر;bad-email;\n",
            encoding="utf-8-sig",
        )
        result = checker.inspect_file(source)
        kinds = [issue[1] for issue in result["issues"]]
        self.assertEqual(result["total_rows"], 3)
        self.assertIn("Duplicate row", kinds)
        self.assertIn("Duplicate email", kinds)
        self.assertIn("Invalid email", kinds)
        self.assertIn("Missing value", kinds)

    def test_cp1256_and_pipe_delimiter(self):
        source = self.root / "arabic_cp1256.csv"
        source.write_bytes("الاسم|Email\nسارة|sara@example.com\n".encode("cp1256"))
        rows = checker.read_csv(source)
        self.assertEqual(rows[1][0], "سارة")
        self.assertEqual(len(rows[0]), 2)

    def test_empty_and_malformed_csv_errors(self):
        empty = self.root / "empty.csv"
        empty.write_bytes(b"")
        with self.assertRaisesRegex(ValueError, "عناوين"):
            checker.inspect_file(empty)
        malformed = self.root / "broken.csv"
        malformed.write_text('Name,Note\nAda,"unfinished\n', encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "CSV"):
            checker.inspect_file(malformed)

    def test_excel_all_sheets_selection_and_report_details(self):
        source = self.root / "multi.xlsx"
        book = Workbook()
        first = book.active
        first.title = "Customers"
        first.append(["Name", "Email"])
        first.append(["Nora", "bad"])
        second = book.create_sheet("Archive")
        second.append(["Code", "Value"])
        second.append(["A", "1"])
        book.save(source)
        book.close()

        result = checker.inspect_file(source, sheet_names=["Customers"])
        self.assertEqual([item["name"] for item in result["sheets"]], ["Customers"])
        self.assertTrue(all(issue[0] == "Customers" for issue in result["issues"]))
        report = load_workbook(result["report"], data_only=True)
        try:
            self.assertEqual(report.sheetnames, ["Inspection Report", "Summary"])
            self.assertEqual(report["Inspection Report"][1][0].value, "Sheet")
            self.assertEqual(report["Inspection Report"][2][1].value, "Invalid email")
        finally:
            report.close()

        all_result = checker.inspect_file(source, sheet_names=["Customers", "Archive"])
        self.assertEqual(len(all_result["sheets"]), 2)
        repeated = checker.inspect_file(source, sheet_names=["Customers", "Customers"])
        self.assertEqual([item["name"] for item in repeated["sheets"]], ["Customers"])
        with self.assertRaisesRegex(ValueError, "أوراق غير موجودة"):
            checker.inspect_file(source, sheet_names=["Missing"])

    def test_header_and_unexpected_column_findings(self):
        total, issues = checker._build_issues(
            [["Name", "Name", None], ["A", "A", "x", "extra"]], "Sheet1"
        )
        kinds = [issue[1] for issue in issues]
        self.assertEqual(total, 1)
        self.assertIn("Duplicate header", kinds)
        self.assertIn("Missing header", kinds)
        self.assertIn("Unexpected column", kinds)

    def test_report_escapes_formula_like_user_values_and_sheet_names(self):
        source = self.root / "formula.csv"
        source.write_text("Email\n=1+2\n", encoding="utf-8")
        result = checker.inspect_file(source)
        report = load_workbook(result["report"], read_only=True, data_only=False)
        try:
            value_cell = report["Inspection Report"][2][5]
            self.assertEqual(value_cell.value, "'=1+2")
            self.assertEqual(value_cell.data_type, "s")
        finally:
            report.close()

    def test_unsupported_missing_and_excel_lock_files(self):
        with self.assertRaisesRegex(ValueError, "لم يتم العثور"):
            checker.inspect_file(self.root / "missing.csv")
        unsupported = self.root / "data.txt"
        unsupported.write_text("data", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "غير مدعوم"):
            checker.inspect_file(unsupported)
        lock_file = self.root / "~$book.xlsx"
        lock_file.write_text("", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "مؤقت"):
            checker.inspect_file(lock_file)

    def test_csv_module_round_trip(self):
        source = self.root / "quoted.csv"
        with source.open("w", encoding="utf-8", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(["Name", "Email"])
            writer.writerow(["Doe, Jane", "jane@example.com"])
        self.assertEqual(checker.read_csv(source)[1][0], "Doe, Jane")


if __name__ == "__main__":
    unittest.main()
