"""Local web desktop UI for SheetProof, built only on the Python standard library."""

from __future__ import annotations

import html
import io
import json
import os
import secrets
import shutil
import threading
import urllib.parse
import uuid
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

from checker import get_excel_sheet_names, inspect_file

MAX_UPLOAD_BYTES = 200 * 1024 * 1024
MAX_UI_ISSUES = 5000
ISSUE_FIELDS = ("sheet", "type", "row", "column", "description", "value")
UI_DIR = Path(__file__).resolve().parent / "ui"


def _default_data_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    return (Path(base) if base else Path.home() / "AppData" / "Local") / "SheetProof"


def _safe_filename(name: str) -> str:
    name = name.replace("\\", "/").split("/")[-1].strip().strip(".")
    if not name or name in {".", ".."}:
        raise ValueError("اسم الملف غير صالح.")
    suffix = Path(name).suffix.casefold()
    if suffix not in {".csv", ".xlsx"}:
        raise ValueError("اختر ملفاً بامتداد CSV أو XLSX.")
    if name.startswith("~$"):
        raise ValueError("هذا ملف قفل مؤقت أنشأه Excel، وليس ملف البيانات.")
    return name


class SheetProofState:
    """Own uploaded work files and background inspection jobs."""

    def __init__(self, data_dir: str | Path | None = None, max_upload_bytes: int = MAX_UPLOAD_BYTES):
        self.data_dir = Path(data_dir) if data_dir else _default_data_dir()
        self.work_dir = self.data_dir / "work"
        self.reports_dir = self.data_dir / "reports"
        self.work_dir.mkdir(parents=True, exist_ok=True)
        self.reports_dir.mkdir(parents=True, exist_ok=True)
        self.max_upload_bytes = max_upload_bytes
        self.lock = threading.RLock()
        self.uploads: dict[str, dict[str, Any]] = {}
        self.jobs: dict[str, dict[str, Any]] = {}
        self.workers: set[threading.Thread] = set()
        self.closing = False

    def store_upload(self, name: str, body: bytes) -> dict[str, Any]:
        return self.store_upload_stream(name, len(body), io.BytesIO(body))

    def store_upload_stream(self, name: str, length: int, stream) -> dict[str, Any]:
        safe_name = _safe_filename(name)
        if length <= 0:
            raise ValueError("الملف فارغ.")
        if length > self.max_upload_bytes:
            raise ValueError(f"حجم الملف يتجاوز الحد ({self.max_upload_bytes // (1024 * 1024)} ميغابايت).")
        with self.lock:
            if self.closing:
                raise ValueError("يجري إغلاق SheetProof. لم يعد يقبل ملفات جديدة.")
        upload_id = uuid.uuid4().hex
        directory = self.work_dir / upload_id
        directory.mkdir(parents=True)
        source = directory / safe_name
        try:
            remaining = length
            with source.open("wb") as output:
                while remaining:
                    chunk = stream.read(min(1024 * 1024, remaining))
                    if not chunk:
                        raise ValueError("انقطع رفع الملف قبل اكتماله.")
                    output.write(chunk)
                    remaining -= len(chunk)
            sheets = get_excel_sheet_names(source) if source.suffix.casefold() == ".xlsx" else []
        except Exception as error:
            shutil.rmtree(directory, ignore_errors=True)
            if isinstance(error, ValueError):
                raise
            raise ValueError(f"تعذرت قراءة الملف المرفوع: {error}") from error

        record = {
            "id": upload_id,
            "name": safe_name,
            "size": length,
            "path": source,
            "sheets": sheets,
            "directory": directory,
            "started": False,
        }
        with self.lock:
            if self.closing:
                shutil.rmtree(directory, ignore_errors=True)
                raise ValueError("يجري إغلاق SheetProof. لم يعد يقبل ملفات جديدة.")
            self.uploads[upload_id] = record
        return {"id": upload_id, "name": safe_name, "size": length, "sheets": sheets}

    def start_inspection(self, upload_id: str, selected_sheets: list[str] | None) -> str:
        with self.lock:
            if self.closing:
                raise ValueError("يجري إغلاق SheetProof. أعد تشغيل البرنامج لبدء فحص جديد.")
            upload = self.uploads.get(upload_id)
            if upload is None:
                # The client may have lost the response after the worker finished.
                # Return that upload's existing job instead of creating a duplicate.
                existing_job = next(
                    (job for job in self.jobs.values() if job.get("upload_id") == upload_id),
                    None,
                )
                if existing_job is not None:
                    return existing_job["id"]
                raise ValueError("انتهت صلاحية الملف. اختره مرة أخرى.")
            if upload["started"]:
                # Repeated /api/inspect requests for one staged upload are idempotent.
                # This covers a lost HTTP response without starting another worker.
                existing_job_id = upload.get("job_id")
                if existing_job_id in self.jobs:
                    return existing_job_id
                raise ValueError("بدأ فحص هذا الملف بالفعل.")
            if upload["sheets"]:
                if selected_sheets is None:
                    selected_sheets = list(upload["sheets"])
                unknown = [name for name in selected_sheets if name not in upload["sheets"]]
                if unknown:
                    raise ValueError(f"أوراق غير موجودة في الملف: {', '.join(unknown)}")
                if not selected_sheets:
                    raise ValueError("اختر ورقة واحدة على الأقل للفحص.")
            else:
                selected_sheets = None

            upload["started"] = True
            job_id = uuid.uuid4().hex
            upload["job_id"] = job_id
            self.jobs[job_id] = {
                "id": job_id,
                "status": "processing",
                "phase": "inspection",
                "upload_id": upload_id,
                "name": upload["name"],
            }
            worker = threading.Thread(
                target=self._run_inspection,
                args=(job_id, upload, selected_sheets),
                name=f"SheetProof-{job_id[:8]}",
                daemon=True,
            )
            self.workers.add(worker)
            worker.start()
            return job_id

    def discard_upload(self, upload_id: str) -> bool:
        """Remove a staged upload that has not entered inspection."""
        with self.lock:
            upload = self.uploads.get(upload_id)
            if upload is None or upload["started"]:
                return False
            self.uploads.pop(upload_id, None)
        shutil.rmtree(upload["directory"], ignore_errors=True)
        return True

    def begin_shutdown(self) -> None:
        """Reject new work and remove staged uploads before acknowledging shutdown."""
        with self.lock:
            if self.closing:
                return
            self.closing = True
            pending = [upload for upload in self.uploads.values() if not upload["started"]]
            for upload in pending:
                self.uploads.pop(upload["id"], None)
        for upload in pending:
            shutil.rmtree(upload["directory"], ignore_errors=True)

    def close(self) -> None:
        """Wait for active inspections and remove app-owned staged work files."""
        self.begin_shutdown()
        with self.lock:
            workers = list(self.workers)
        for worker in workers:
            if worker is not threading.current_thread():
                worker.join()
        # A previous forced stop may have left UUID-named staging directories.
        for directory in self.work_dir.iterdir():
            if directory.is_dir():
                shutil.rmtree(directory, ignore_errors=True)

    def _report_destination(self, source_name: str) -> Path:
        source = Path(source_name)
        base = self.reports_dir / f"{source.stem}_{source.suffix[1:].casefold()}_report.xlsx"
        candidate = base
        index = 2
        while candidate.exists():
            candidate = base.with_name(f"{base.stem}_{index}{base.suffix}")
            index += 1
        return candidate

    def _run_inspection(self, job_id: str, upload: dict[str, Any], selected_sheets: list[str] | None) -> None:
        try:
            result = inspect_file(upload["path"], sheet_names=selected_sheets)
            with self.lock:
                destination = self._report_destination(upload["name"])
                shutil.move(str(result["report"]), destination)
            serializable_issues = [
                dict(zip(ISSUE_FIELDS, issue)) for issue in result["issues"][:MAX_UI_ISSUES]
            ]
            with self.lock:
                job = self.jobs[job_id]
                job.update({
                    "status": "complete",
                    "phase": "complete",
                    "source": upload["name"],
                    "total_rows": result["total_rows"],
                    "total_issues": result["total_issues"],
                    "sheets": result["sheets"],
                    "issues": serializable_issues,
                    "report_name": destination.name,
                    "report_path": destination,
                })
        except Exception as error:
            with self.lock:
                self.jobs[job_id].update({"status": "error", "phase": "error", "error": str(error)})
        finally:
            shutil.rmtree(upload["directory"], ignore_errors=True)
            with self.lock:
                self.uploads.pop(upload["id"], None)
                self.workers.discard(threading.current_thread())

    def job_snapshot(self, job_id: str) -> dict[str, Any] | None:
        with self.lock:
            job = self.jobs.get(job_id)
            if job is None:
                return None
            return {key: value for key, value in job.items() if key not in {"report_path", "upload_id", "created"}}

    def report_path(self, job_id: str) -> Path | None:
        with self.lock:
            job = self.jobs.get(job_id)
            if not job or job.get("status") != "complete":
                return None
            return job.get("report_path")


class SheetProofHTTPServer(ThreadingHTTPServer):
    # Let server_close wait for active request handlers before staging files are cleaned.
    daemon_threads = False
    allow_reuse_address = True

    def __init__(self, address, handler, state: SheetProofState, token: str):
        super().__init__(address, handler)
        self.state = state
        self.token = token


def make_handler(ui_dir: Path = UI_DIR):
    class Handler(BaseHTTPRequestHandler):
        server_version = "SheetProofLocal/1.0"

        def log_message(self, fmt, *args):
            # Keep the terminal quiet; user-facing status is shown in the UI.
            return

        def _send_bytes(self, status: int, payload: bytes, content_type: str, extra_headers: dict[str, str] | None = None):
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(payload)))
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("Cache-Control", "no-store")
            for name, value in (extra_headers or {}).items():
                self.send_header(name, value)
            self.end_headers()
            try:
                self.wfile.write(payload)
            except (BrokenPipeError, ConnectionResetError):
                pass

        def _send_json(self, status: int, data: dict[str, Any]):
            payload = json.dumps(data, ensure_ascii=False).encode("utf-8")
            self._send_bytes(status, payload, "application/json; charset=utf-8")

        def _authorized(self) -> bool:
            import hmac

            supplied = self.headers.get("X-SheetProof-Token", "")
            if not hmac.compare_digest(supplied, self.server.token):
                self._send_json(403, {"error": "طلب غير مصرح به."})
                return False
            origin = self.headers.get("Origin")
            expected = f"http://{self.server.server_address[0]}:{self.server.server_address[1]}"
            if origin and origin != expected:
                self._send_json(403, {"error": "مصدر الطلب غير مسموح."})
                return False
            return True

        def _json_body(self) -> dict[str, Any]:
            length_text = self.headers.get("Content-Length", "0")
            try:
                length = int(length_text)
            except ValueError as error:
                raise ValueError("طول الطلب غير صالح.") from error
            if length < 0 or length > 1024 * 1024:
                raise ValueError("حجم الطلب غير صالح.")
            try:
                value = json.loads(self.rfile.read(length).decode("utf-8"))
            except (UnicodeError, json.JSONDecodeError) as error:
                raise ValueError("تعذر قراءة بيانات الطلب.") from error
            if not isinstance(value, dict):
                raise ValueError("صيغة الطلب غير صحيحة.")
            return value

        def do_GET(self):
            if self.server.state.closing:
                self._send_json(503, {"error": "يجري إغلاق SheetProof."})
                return
            parsed = urllib.parse.urlsplit(self.path)
            route = parsed.path
            if route == "/":
                try:
                    page = (ui_dir / "index.html").read_text(encoding="utf-8")
                except OSError:
                    self._send_json(500, {"error": "ملفات واجهة SheetProof غير موجودة."})
                    return
                token_tag = f'<meta name="sheetproof-token" content="{html.escape(self.server.token, quote=True)}">'
                page = page.replace("<!-- SHEETPROOF_TOKEN -->", token_tag)
                self._send_bytes(200, page.encode("utf-8"), "text/html; charset=utf-8", {
                    "Content-Security-Policy": "default-src 'self'; script-src 'self'; style-src 'self'; connect-src 'self'; img-src 'self' data:; frame-ancestors 'none'",
                    "Referrer-Policy": "no-referrer",
                    "X-Frame-Options": "DENY",
                })
                return
            if route in {"/app.css", "/app.js"} or route.startswith("/assets/"):
                asset_name = route.rsplit("/", 1)[-1]
                suffix = Path(asset_name).suffix.casefold()
                if (route.startswith("/assets/") and Path(asset_name).name != asset_name) or suffix not in {".css", ".js"}:
                    self._send_json(404, {"error": "ملف واجهة غير موجود."})
                    return
                content_type = "text/css; charset=utf-8" if suffix == ".css" else "text/javascript; charset=utf-8"
                try:
                    content = (ui_dir / (f"app{suffix}" if route in {"/app.css", "/app.js"} else asset_name)).read_bytes()
                except OSError:
                    self._send_json(404, {"error": "ملف واجهة غير موجود."})
                    return
                self._send_bytes(200, content, content_type)
                return
            if route.startswith("/api/jobs/"):
                if not self._authorized():
                    return
                job_id = route.rsplit("/", 1)[-1]
                snapshot = self.server.state.job_snapshot(job_id)
                if snapshot is None:
                    self._send_json(404, {"error": "نتيجة الفحص غير موجودة."})
                else:
                    self._send_json(200, snapshot)
                return
            if route.startswith("/api/reports/"):
                if not self._authorized():
                    return
                job_id = route.rsplit("/", 1)[-1]
                path = self.server.state.report_path(job_id)
                if path is None or not path.is_file():
                    self._send_json(404, {"error": "التقرير غير جاهز أو غير موجود."})
                    return
                name = urllib.parse.quote(path.name)
                try:
                    self.send_response(200)
                    self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    self.send_header("Content-Length", str(path.stat().st_size))
                    self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{name}")
                    self.send_header("X-Content-Type-Options", "nosniff")
                    self.send_header("Cache-Control", "no-store")
                    self.end_headers()
                    with path.open("rb") as report:
                        shutil.copyfileobj(report, self.wfile, length=1024 * 1024)
                except OSError:
                    if not self.wfile.closed:
                        self.close_connection = True
                return
            self._send_json(404, {"error": "المسار غير موجود."})

        def do_POST(self):
            if not self._authorized():
                return
            if self.server.state.closing:
                self._send_json(503, {"error": "يجري إغلاق SheetProof."})
                return
            route = urllib.parse.urlsplit(self.path).path
            if route == "/api/upload":
                self._handle_upload()
            elif route == "/api/inspect":
                self._handle_inspect()
            elif route == "/api/open-report":
                self._handle_open_report()
            elif route == "/api/shutdown":
                try:
                    self.server.state.begin_shutdown()
                except Exception as error:
                    self._send_json(500, {"error": f"تعذر بدء إغلاق SheetProof: {error}"})
                    return
                self._send_json(200, {"ok": True, "status": "closing"})
                try:
                    self.wfile.flush()
                except OSError:
                    pass
                # Give the client time to receive the complete confirmation before stopping.
                timer = threading.Timer(0.35, self.server.shutdown)
                timer.name = "SheetProof-shutdown"
                timer.start()
            else:
                self._send_json(404, {"error": "المسار غير موجود."})

        def do_DELETE(self):
            if not self._authorized():
                return
            if self.server.state.closing:
                self._send_json(503, {"error": "يجري إغلاق SheetProof."})
                return
            route = urllib.parse.urlsplit(self.path).path
            if route.startswith("/api/uploads/"):
                upload_id = route.rsplit("/", 1)[-1]
                if not upload_id or not self.server.state.discard_upload(upload_id):
                    self._send_json(404, {"error": "الملف المؤقت غير موجود أو بدأ فحصه بالفعل."})
                    return
                self._send_json(200, {"ok": True})
                return
            self._send_json(404, {"error": "المسار غير موجود."})

        def _handle_upload(self):
            try:
                length = int(self.headers.get("Content-Length", "0"))
                if length <= 0:
                    raise ValueError("الملف فارغ.")
                if length > self.server.state.max_upload_bytes:
                    raise ValueError("حجم الملف يتجاوز الحد المسموح.")
                encoded_name = self.headers.get("X-File-Name", "")
                name = urllib.parse.unquote(encoded_name, encoding="utf-8", errors="strict")
                file_record = self.server.state.store_upload_stream(name, length, self.rfile)
            except (ValueError, UnicodeError) as error:
                self._send_json(400, {"error": str(error)})
                return
            except OSError as error:
                self._send_json(500, {"error": f"تعذر حفظ الملف المؤقت: {error}"})
                return
            self._send_json(201, file_record)

        def _handle_inspect(self):
            try:
                payload = self._json_body()
                upload_id = payload.get("upload_id")
                sheets = payload.get("sheets")
                if not isinstance(upload_id, str):
                    raise ValueError("معرّف الملف غير صالح.")
                if sheets is not None and (not isinstance(sheets, list) or not all(isinstance(item, str) for item in sheets)):
                    raise ValueError("قائمة الأوراق غير صالحة.")
                job_id = self.server.state.start_inspection(upload_id, sheets)
            except ValueError as error:
                self._send_json(400, {"error": str(error)})
                return
            self._send_json(202, {"job_id": job_id, "status": "processing"})

        def _handle_open_report(self):
            try:
                payload = self._json_body()
                job_id = payload.get("job_id")
                path = self.server.state.report_path(job_id) if isinstance(job_id, str) else None
                if path is None or not path.is_file():
                    raise ValueError("التقرير غير جاهز أو غير موجود.")
                opener = getattr(os, "startfile", None)
                if opener is None:
                    raise ValueError("فتح التقرير في Excel متاح على Windows فقط؛ استخدم زر التنزيل.")
                opener(str(path))
            except (OSError, ValueError) as error:
                self._send_json(400, {"error": str(error)})
                return
            self._send_json(200, {"ok": True})

    return Handler


def create_server(
    host: str = "127.0.0.1",
    port: int = 0,
    data_dir: str | Path | None = None,
    ui_dir: str | Path = UI_DIR,
    token: str | None = None,
) -> SheetProofHTTPServer:
    if host not in {"127.0.0.1", "localhost"}:
        raise ValueError("لأسباب أمنية، يجب أن يستمع SheetProof على الجهاز المحلي فقط.")
    state = SheetProofState(data_dir=data_dir)
    return SheetProofHTTPServer((host, port), make_handler(Path(ui_dir)), state, token or secrets.token_urlsafe(32))


def run_app(port: int = 0, data_dir: str | Path | None = None, open_browser: bool = True) -> None:
    server = create_server(port=port, data_dir=data_dir)
    host, bound_port = server.server_address
    url = f"http://{host}:{bound_port}/"
    print(f"SheetProof جاهز: {url}", flush=True)
    if open_browser:
        try:
            if not webbrowser.open(url, new=1, autoraise=True):
                print("تعذر فتح المتصفح تلقائياً؛ افتح الرابط أعلاه.", flush=True)
        except Exception as error:
            print(f"تعذر فتح المتصفح تلقائياً: {error}\nافتح الرابط أعلاه.", flush=True)
    try:
        server.serve_forever(poll_interval=0.25)
    except KeyboardInterrupt:
        print("\nتم إيقاف SheetProof.", flush=True)
    finally:
        server.server_close()
        server.state.close()
