import queue
import re
import subprocess
import sys
import tempfile
import threading
import unittest
import urllib.request
from pathlib import Path
from unittest.mock import patch

import main
from openpyxl import Workbook, load_workbook


class MainEntryTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.main_script = Path(__file__).resolve().parents[1] / "main.py"

    def tearDown(self):
        self.temp.cleanup()

    def test_default_launch_starts_gui_server(self):
        with patch.object(main, "run_app") as run_app:
            self.assertEqual(main.main([]), 0)
        run_app.assert_called_once_with(port=0, data_dir=None, open_browser=True)

    def test_main_py_process_scans_csv_and_writes_report(self):
        source = self.root / "customers.csv"
        source.write_text("Name,Email\nAda,ada@example.com\n", encoding="utf-8")
        completed = subprocess.run(
            [sys.executable, str(self.main_script), "--file", str(source)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=False,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertIn("اكتمل فحص customers.csv", completed.stdout)
        self.assertIn("عدد المشكلات: 0", completed.stdout)
        self.assertTrue((self.root / "customers_csv_report.xlsx").is_file())

    def test_main_py_process_scans_all_excel_sheets(self):
        source = self.root / "multi.xlsx"
        workbook = Workbook()
        first = workbook.active
        first.title = "First"
        first.append(["Email"])
        first.append(["wrong"])
        second = workbook.create_sheet("Second")
        second.append(["Name"])
        second.append(["Grace"])
        workbook.save(source)
        workbook.close()
        completed = subprocess.run(
            [sys.executable, str(self.main_script), "--file", str(source)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=False,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertIn("عدد الأوراق: 2", completed.stdout)
        report = load_workbook(self.root / "multi_xlsx_report.xlsx", read_only=True, data_only=True)
        try:
            self.assertEqual(report["Summary"]["A8"].value, "First")
            self.assertEqual(report["Summary"]["A9"].value, "Second")
            self.assertEqual(report["Summary"]["B4"].value, 1)
        finally:
            report.close()

    def test_application_imports_without_tkinter(self):
        code = "import sys, main, desktop_app; assert 'tkinter' not in sys.modules"
        completed = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=False)
        self.assertEqual(completed.returncode, 0, completed.stderr)

    def test_main_py_gui_server_launches_serves_ui_and_shuts_down_cleanly(self):
        process = subprocess.Popen(
            [sys.executable, str(self.main_script), "--no-browser", "--port", "0",
             "--data-dir", str(self.root / "appdata")],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
            encoding="utf-8", errors="replace",
        )
        first_line: queue.Queue[str] = queue.Queue()

        def read_startup_line():
            assert process.stdout is not None
            first_line.put(process.stdout.readline())

        reader = threading.Thread(target=read_startup_line, daemon=True)
        reader.start()
        try:
            startup = first_line.get(timeout=10)
            match = re.search(r"http://127\.0\.0\.1:\d+/", startup)
            self.assertIsNotNone(match, f"unexpected startup output: {startup!r}")
            base = match.group(0).rstrip("/")
            with urllib.request.urlopen(base + "/", timeout=3) as response:
                page = response.read().decode("utf-8")
                self.assertEqual(response.status, 200)
            token_match = re.search(r'name="sheetproof-token" content="([^"]+)"', page)
            self.assertIsNotNone(token_match)
            request = urllib.request.Request(
                base + "/api/shutdown", data=b"{}", method="POST",
                headers={"X-SheetProof-Token": token_match.group(1), "Content-Type": "application/json"},
            )
            with urllib.request.urlopen(request, timeout=3) as response:
                self.assertEqual(response.status, 200)
            self.assertEqual(process.wait(timeout=8), 0)
        finally:
            if process.poll() is None:
                process.terminate()
                process.wait(timeout=5)
            if process.stdout:
                process.stdout.close()
            if process.stderr:
                process.stderr.close()

    def test_main_py_reports_source_errors_without_crashing(self):
        missing = self.root / "missing.csv"
        completed = subprocess.run(
            [sys.executable, str(self.main_script), "--file", str(missing)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=False,
        )
        self.assertEqual(completed.returncode, 1)
        self.assertIn("لم يتم العثور على الملف", completed.stderr)


if __name__ == "__main__":
    unittest.main()
