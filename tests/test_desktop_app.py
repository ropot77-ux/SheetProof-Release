import io
import json
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from unittest.mock import patch

import desktop_app
from openpyxl import Workbook, load_workbook


PROJECT_ROOT = Path(__file__).resolve().parents[1]


class DesktopAppTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.token = "unit-test-token"
        self.server = desktop_app.create_server(
            port=0, data_dir=self.root / "appdata", ui_dir=PROJECT_ROOT / "ui", token=self.token
        )
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.base = f"http://127.0.0.1:{self.server.server_address[1]}"

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=2)
        self.temp.cleanup()

    def request(self, path, data=None, headers=None, method=None):
        request = urllib.request.Request(self.base + path, data=data, headers=headers or {}, method=method)
        try:
            with urllib.request.urlopen(request, timeout=5) as response:
                return response.status, response.headers, response.read()
        except urllib.error.HTTPError as error:
            error.read()
            error.close()
            raise

    def api_headers(self, extra=None, **keywords):
        return {"X-SheetProof-Token": self.token, **(extra or {}), **keywords}

    def upload(self, name, contents):
        status, _, body = self.request(
            "/api/upload", data=contents,
            headers=self.api_headers({"X-File-Name": urllib.parse.quote(name, safe=""),
                                      "Content-Type": "application/octet-stream"}),
            method="POST",
        )
        self.assertEqual(status, 201)
        return json.loads(body)

    def start_job(self, uploaded, sheets=None):
        status, _, body = self.request(
            "/api/inspect", data=json.dumps({"upload_id": uploaded["id"], "sheets": sheets}).encode("utf-8"),
            headers=self.api_headers({"Content-Type": "application/json"}), method="POST",
        )
        self.assertEqual(status, 202)
        job_id = json.loads(body)["job_id"]
        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            _, _, job_body = self.request(f"/api/jobs/{job_id}", headers=self.api_headers())
            job = json.loads(job_body)
            if job["status"] != "processing":
                return job_id, job
            time.sleep(0.02)
        self.fail("inspection worker did not finish within 5 seconds")

    def xlsx_bytes(self):
        stream = io.BytesIO()
        workbook = Workbook()
        workbook.active.title = "Customers"
        workbook.active.append(["Name", "Email"])
        workbook.active.append(["Ada", "invalid"])
        archive = workbook.create_sheet("Archive")
        archive.append(["Code"])
        archive.append(["A"])
        workbook.save(stream)
        workbook.close()
        return stream.getvalue()

    def test_ui_root_assets_token_and_accessible_elements(self):
        _, headers, page = self.request("/")
        html = page.decode("utf-8")
        self.assertIn(f'content="{self.token}"', html)
        self.assertIn("dir=\"rtl\"", html)
        self.assertIn("/app.css", html)
        self.assertIn("/app.js", html)
        self.assertIn("dropZone", html)
        self.assertIn("inspectButton", html)
        self.assertIn("themeButton", html)
        self.assertIn("issuesBody", html)
        self.assertIn("Content-Security-Policy", headers)
        status, css_headers, css = self.request("/app.css")
        self.assertEqual(status, 200)
        self.assertIn("text/css", css_headers["Content-Type"])
        self.assertIn(b"@media", css)
        status, js_headers, js = self.request("/app.js")
        self.assertEqual(status, 200)
        self.assertIn("text/javascript", js_headers["Content-Type"])
        self.assertIn(b"XMLHttpRequest", js)
        self.assertIn(b"dragover", js)
        self.assertIn(b"setLanguage", js)
        self.assertIn(b"setTheme", js)
        self.assertIn(b"sheetproof-theme", js)
        self.assertIn(b"data-theme=\"dark\"", css)
        self.assertIn(b"linear-gradient", css)

    def test_api_rejects_missing_or_wrong_token(self):
        for headers in ({}, {"X-SheetProof-Token": "wrong"}):
            with self.assertRaises(urllib.error.HTTPError) as error:
                self.request("/api/jobs/nope", headers=headers)
            self.assertEqual(error.exception.code, 403)

    def test_api_rejects_cross_origin_posts(self):
        headers = self.api_headers({"Content-Type": "application/json", "Origin": "https://example.com"})
        with self.assertRaises(urllib.error.HTTPError) as error:
            self.request("/api/inspect", data=b"{}", headers=headers, method="POST")
        self.assertEqual(error.exception.code, 403)

    def test_csv_upload_background_inspection_and_report_download(self):
        uploaded = self.upload("clients.csv", "Name,Email\nAda,ada@example.com\nBob,bad-email\n".encode("utf-8"))
        self.assertEqual(uploaded["name"], "clients.csv")
        self.assertEqual(uploaded["sheets"], [])
        job_id, job = self.start_job(uploaded)
        self.assertEqual(job["status"], "complete")
        self.assertEqual(job["total_rows"], 2)
        self.assertEqual(job["total_issues"], 1)
        self.assertEqual(job["issues"][0]["type"], "Invalid email")
        report_path = self.server.state.report_path(job_id)
        self.assertTrue(report_path.is_file())
        _, headers, report_bytes = self.request(f"/api/reports/{job_id}", headers=self.api_headers())
        self.assertIn("attachment", headers["Content-Disposition"])
        workbook = load_workbook(io.BytesIO(report_bytes), read_only=True, data_only=True)
        try:
            self.assertEqual(workbook["Summary"]["B4"].value, 1)
        finally:
            workbook.close()
        self.assertEqual(list(self.server.state.work_dir.iterdir()), [])

    def test_repeated_inspect_request_reuses_the_active_job(self):
        uploaded = self.upload("once.csv", b"Name\nAda\n")
        entered = threading.Event()
        release = threading.Event()
        original_inspect = desktop_app.inspect_file
        calls = []

        def blocked_inspect(path, sheet_names=None):
            calls.append((path, sheet_names))
            entered.set()
            self.assertTrue(release.wait(timeout=5))
            return original_inspect(path, sheet_names=sheet_names)

        payload = json.dumps({"upload_id": uploaded["id"], "sheets": None}).encode("utf-8")
        headers = self.api_headers({"Content-Type": "application/json"})
        try:
            with patch.object(desktop_app, "inspect_file", side_effect=blocked_inspect):
                first_status, _, first_body = self.request("/api/inspect", payload, headers, "POST")
                self.assertEqual(first_status, 202)
                first_job = json.loads(first_body)["job_id"]
                self.assertTrue(entered.wait(timeout=3))

                second_status, _, second_body = self.request("/api/inspect", payload, headers, "POST")
                self.assertEqual(second_status, 202)
                second_job = json.loads(second_body)["job_id"]
                self.assertEqual(second_job, first_job)
                self.assertEqual(len(calls), 1)

                release.set()
                deadline = time.monotonic() + 5
                while time.monotonic() < deadline:
                    job = self.server.state.job_snapshot(first_job)
                    if job["status"] != "processing":
                        break
                    time.sleep(0.02)
                self.assertEqual(job["status"], "complete")
                self.assertEqual(len(calls), 1)

                retry_status, _, retry_body = self.request("/api/inspect", payload, headers, "POST")
                self.assertEqual(retry_status, 202)
                self.assertEqual(json.loads(retry_body)["job_id"], first_job)
                self.assertEqual(len(calls), 1)
        finally:
            release.set()

    def test_multimegabyte_csv_inspection_keeps_server_responsive(self):
        contents = ("Name,Description\n" + "".join(
            f"Row {index},{'x' * 80}\n" for index in range(65000)
        )).encode("utf-8")
        self.assertGreater(len(contents), 5 * 1024 * 1024)
        uploaded = self.upload("large.csv", contents)
        status, _, body = self.request(
            "/api/inspect", data=json.dumps({"upload_id": uploaded["id"], "sheets": None}).encode(),
            headers=self.api_headers({"Content-Type": "application/json"}), method="POST",
        )
        self.assertEqual(status, 202)
        job_id = json.loads(body)["job_id"]
        # A responsive HTTP server is evidence that the scan is not on its request thread.
        self.assertEqual(self.request("/")[0], 200)
        deadline = time.monotonic() + 20
        while time.monotonic() < deadline:
            _, _, job_body = self.request(f"/api/jobs/{job_id}", headers=self.api_headers())
            job = json.loads(job_body)
            if job["status"] != "processing":
                break
            time.sleep(0.05)
        self.assertEqual(job["status"], "complete", job)
        self.assertEqual(job["total_rows"], 65000)
        self.assertEqual(job["total_issues"], 0)
        self.assertTrue(self.server.state.report_path(job_id).is_file())

    def test_excel_sheet_selection_and_unselected_sheet(self):
        uploaded = self.upload("multi.xlsx", self.xlsx_bytes())
        self.assertEqual(uploaded["sheets"], ["Customers", "Archive"])
        job_id, job = self.start_job(uploaded, ["Archive"])
        self.assertEqual(job["status"], "complete")
        self.assertEqual(job["sheets"], [{"name": "Archive", "total_rows": 1, "total_issues": 0}])
        self.assertEqual(job["total_issues"], 0)
        report = load_workbook(self.server.state.report_path(job_id), read_only=True, data_only=True)
        try:
            self.assertEqual(report["Summary"]["A8"].value, "Archive")
        finally:
            report.close()

    def test_invalid_extension_empty_upload_and_bad_selection(self):
        with self.assertRaises(urllib.error.HTTPError) as error:
            self.request("/api/upload", data=b"abc", headers=self.api_headers({"X-File-Name": "bad.txt"}), method="POST")
        self.assertEqual(error.exception.code, 400)
        with self.assertRaises(urllib.error.HTTPError) as error:
            self.request("/api/upload", data=b"", headers=self.api_headers({"X-File-Name": "empty.csv"}), method="POST")
        self.assertEqual(error.exception.code, 400)
        uploaded = self.upload("multi.xlsx", self.xlsx_bytes())
        with self.assertRaises(urllib.error.HTTPError) as error:
            self.request("/api/inspect", data=json.dumps({"upload_id": uploaded["id"], "sheets": []}).encode(),
                         headers=self.api_headers({"Content-Type": "application/json"}), method="POST")
        self.assertEqual(error.exception.code, 400)

    def test_corrupt_xlsx_is_rejected_as_a_clear_client_error(self):
        with self.assertRaises(urllib.error.HTTPError) as error:
            self.request(
                "/api/upload", data=b"not an xlsx archive",
                headers=self.api_headers({"X-File-Name": "broken.xlsx"}), method="POST",
            )
        self.assertEqual(error.exception.code, 400)
        self.assertEqual(list(self.server.state.work_dir.iterdir()), [])

    def test_delete_staged_upload_removes_only_app_owned_copy(self):
        uploaded = self.upload("discard.csv", b"Name\nAda\n")
        source = self.server.state.uploads[uploaded["id"]]["path"]
        self.assertTrue(source.is_file())
        status, _, body = self.request(
            f"/api/uploads/{uploaded['id']}", headers=self.api_headers(), method="DELETE"
        )
        self.assertEqual(status, 200)
        self.assertTrue(json.loads(body)["ok"])
        self.assertFalse(source.exists())
        self.assertEqual(self.server.state.uploads, {})

    def test_closing_state_removes_unstarted_uploads_and_waits_for_workers(self):
        uploaded = self.upload("pending.csv", b"Name\nAda\n")
        directory = self.server.state.uploads[uploaded["id"]]["directory"]
        self.server.state.close()
        self.assertFalse(directory.exists())
        self.assertTrue(self.server.state.closing)
        with self.assertRaisesRegex(ValueError, "إغلاق"):
            self.server.state.start_inspection(uploaded["id"], None)

    def test_close_waits_for_active_inspection_to_finish(self):
        uploaded = self.upload("slow.csv", b"Name\nAda\n")
        upload_record = self.server.state.uploads[uploaded["id"]]
        generated_report = upload_record["directory"] / "slow_report.xlsx"
        entered = threading.Event()
        release = threading.Event()

        def slow_inspection(_path, sheet_names=None):
            entered.set()
            if not release.wait(timeout=3):
                raise RuntimeError("test release timed out")
            generated_report.write_bytes(b"completed report")
            return {"report": generated_report, "total_rows": 1, "total_issues": 0,
                    "issues": [], "sheets": [{"name": "CSV", "total_rows": 1, "total_issues": 0}]}

        with patch.object(desktop_app, "inspect_file", side_effect=slow_inspection):
            self.server.state.start_inspection(uploaded["id"], None)
            self.assertTrue(entered.wait(timeout=2))
            closer = threading.Thread(target=self.server.state.close)
            closer.start()
            time.sleep(0.05)
            self.assertTrue(closer.is_alive(), "close returned before the worker completed")
            release.set()
            closer.join(timeout=3)
        self.assertFalse(closer.is_alive())
        self.assertEqual(list(self.server.state.work_dir.iterdir()), [])
        self.assertEqual(len(list(self.server.state.reports_dir.glob("*.xlsx"))), 1)

    def test_shutdown_during_an_active_upload_waits_and_rejects_partial_file(self):
        entered = threading.Event()
        release = threading.Event()
        upload_results = []

        def slow_sheet_names(_path):
            entered.set()
            if not release.wait(timeout=4):
                raise RuntimeError("test release timed out")
            return ["Customers"]

        def send_upload():
            try:
                status, _, _ = self.request(
                    "/api/upload", data=self.xlsx_bytes(),
                    headers=self.api_headers({"X-File-Name": "during-close.xlsx"}), method="POST",
                )
                upload_results.append(status)
            except urllib.error.HTTPError as error:
                upload_results.append(error.code)

        with patch.object(desktop_app, "get_excel_sheet_names", side_effect=slow_sheet_names):
            upload_thread = threading.Thread(target=send_upload)
            upload_thread.start()
            self.assertTrue(entered.wait(timeout=3))
            status, _, body = self.request(
                "/api/shutdown", data=b"{}", headers=self.api_headers({"Content-Type": "application/json"}), method="POST"
            )
            self.assertEqual(status, 200)
            self.assertEqual(json.loads(body)["status"], "closing")
            release.set()
            upload_thread.join(timeout=3)
        self.assertFalse(upload_thread.is_alive())
        self.assertEqual(upload_results, [400])
        self.thread.join(timeout=3)
        self.assertFalse(self.thread.is_alive())
        self.assertEqual(list(self.server.state.work_dir.iterdir()), [])

    def test_job_response_caps_issue_preview_and_keeps_total(self):
        uploaded = self.upload("many.csv", b"Name\nAda\n")
        upload_record = self.server.state.uploads[uploaded["id"]]
        generated_report = upload_record["directory"] / "many_report.xlsx"
        generated_report.write_bytes(b"test report placeholder")
        issue = ["CSV", "Missing value", 2, "Name", "This cell is empty", ""]
        result = {
            "report": generated_report,
            "total_rows": 6000,
            "total_issues": desktop_app.MAX_UI_ISSUES + 3,
            "issues": [issue] * (desktop_app.MAX_UI_ISSUES + 3),
            "sheets": [{"name": "CSV", "total_rows": 6000, "total_issues": desktop_app.MAX_UI_ISSUES + 3}],
        }
        with patch.object(desktop_app, "inspect_file", return_value=result):
            job_id, job = self.start_job(uploaded)
        self.assertEqual(job["status"], "complete")
        self.assertEqual(job["total_issues"], desktop_app.MAX_UI_ISSUES + 3)
        self.assertEqual(len(job["issues"]), desktop_app.MAX_UI_ISSUES)
        self.assertTrue(self.server.state.report_path(job_id).is_file())

    def test_gui_report_never_overwrites_existing_report(self):
        existing = self.server.state.reports_dir / "keep_csv_report.xlsx"
        existing.write_bytes(b"keep this existing report")
        uploaded = self.upload("keep.csv", b"Name\nAda\n")
        _job_id, job = self.start_job(uploaded)
        self.assertEqual(job["status"], "complete")
        self.assertEqual(job["report_name"], "keep_csv_report_2.xlsx")
        self.assertEqual(existing.read_bytes(), b"keep this existing report")

    def test_upload_size_limit_and_filename_safety(self):
        state = desktop_app.SheetProofState(self.root / "small", max_upload_bytes=4)
        with self.assertRaisesRegex(ValueError, "حجم الملف"):
            state.store_upload("data.csv", b"12345")
        uploaded = self.upload("../local.csv", b"Name\nAda\n")
        self.assertEqual(uploaded["name"], "local.csv")

    def test_open_report_uses_platform_handler(self):
        uploaded = self.upload("open.csv", b"Name\nAda\n")
        job_id, job = self.start_job(uploaded)
        self.assertEqual(job["status"], "complete")
        with patch.object(desktop_app.os, "startfile", create=True) as startfile:
            status, _, body = self.request(
                "/api/open-report", data=json.dumps({"job_id": job_id}).encode(),
                headers=self.api_headers({"Content-Type": "application/json"}), method="POST",
            )
        self.assertEqual(status, 200)
        self.assertTrue(json.loads(body)["ok"])
        startfile.assert_called_once_with(str(self.server.state.report_path(job_id)))

    def test_server_binds_to_loopback_only(self):
        with self.assertRaisesRegex(ValueError, "الجهاز المحلي"):
            desktop_app.create_server(host="0.0.0.0", data_dir=self.root / "bad")

    def test_quit_endpoint_stops_local_server(self):
        status, _, body = self.request(
            "/api/shutdown", data=b"{}",
            headers=self.api_headers({"Content-Type": "application/json"}), method="POST",
        )
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(body), {"ok": True, "status": "closing"})
        self.assertTrue(self.server.state.closing)
        self.thread.join(timeout=2)
        self.assertFalse(self.thread.is_alive())

    def test_shutdown_failure_returns_an_error_and_keeps_server_running(self):
        with patch.object(self.server.state, "begin_shutdown", side_effect=OSError("test close failure")):
            request = urllib.request.Request(
                self.base + "/api/shutdown", data=b"{}", method="POST",
                headers=self.api_headers({"Content-Type": "application/json"}),
            )
            with self.assertRaises(urllib.error.HTTPError) as error:
                urllib.request.urlopen(request, timeout=5)
        response_error = error.exception
        self.assertEqual(response_error.code, 500)
        try:
            payload = json.loads(response_error.read().decode("utf-8"))
        finally:
            response_error.close()
        self.assertIn("تعذر بدء إغلاق", payload["error"])
        self.assertFalse(self.server.state.closing)
        self.assertEqual(self.request("/")[0], 200)


if __name__ == "__main__":
    unittest.main()
