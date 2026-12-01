import os
import shutil
import subprocess
import tempfile
import threading
import unittest
import base64
import io
from pathlib import Path
from unittest.mock import patch

import desktop_app
from openpyxl import Workbook


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def find_edge() -> str | None:
    found = shutil.which("msedge.exe")
    if found:
        return found
    candidates = [
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files")) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
    ]
    return str(next((path for path in candidates if path.is_file()), "")) or None


@unittest.skipUnless(find_edge(), "Microsoft Edge is not installed")
class BrowserUiIntegrationTests(unittest.TestCase):
    def test_edge_executes_language_drag_upload_and_inspection_flow(self):
        with tempfile.TemporaryDirectory(prefix="SheetProofBrowserTest ") as folder:
            root = Path(folder)
            workbook_stream = io.BytesIO()
            workbook = Workbook()
            workbook.active.title = "Data"
            workbook.active.append(["Name"])
            workbook.active.append(["Ada"])
            archive = workbook.create_sheet("Archive")
            archive.append(["Code"])
            archive.append(["A"])
            workbook.save(workbook_stream)
            workbook.close()
            retry_xlsx_b64 = base64.b64encode(workbook_stream.getvalue()).decode("ascii")
            ui_dir = root / "ui"
            shutil.copytree(PROJECT_ROOT / "ui", ui_dir)
            index = ui_dir / "index.html"
            page = index.read_text(encoding="utf-8")
            page = page.replace('<script src="/app.js" defer></script>',
                                '<script src="/app.js" defer></script><script src="/assets/ui_test.js" defer></script>')
            index.write_text(page, encoding="utf-8")
            (ui_dir / "ui_test.js").write_text(r"""
(() => {
  const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const waitFor = async (predicate, label) => {
    const end = Date.now() + 12000;
    while (Date.now() < end) {
      if (predicate()) return;
      await pause(80);
    }
    throw new Error(`Timeout waiting for ${label}`);
  };
  (async () => {
    try {
      await waitFor(() => document.querySelector("#activityList li:not(.activity-empty)"), "app startup");
      const themeButton = document.querySelector("#themeButton");
      if (document.documentElement.dataset.theme !== "light") throw new Error("light theme is not the default");
      const lightBackground = getComputedStyle(document.body).backgroundImage;
      themeButton.click();
      if (document.documentElement.dataset.theme !== "dark" || localStorage.getItem("sheetproof-theme") !== "dark") throw new Error("dark theme toggle or persistence failed");
      if (getComputedStyle(document.body).backgroundImage === lightBackground) throw new Error("dark theme styles were not applied");
      themeButton.click();
      if (document.documentElement.dataset.theme !== "light" || localStorage.getItem("sheetproof-theme") !== "light") throw new Error("light theme toggle or persistence failed");
      if (getComputedStyle(document.body).backgroundImage !== lightBackground) throw new Error("light theme styles were not restored");
      document.querySelector("#languageButton").click();
      if (document.documentElement.lang !== "en" || document.documentElement.dir !== "ltr") throw new Error("English LTR switch failed");
      if (themeButton.querySelector("#themeLabel").textContent !== "Dark mode") throw new Error("theme label did not follow English language");
      document.querySelector("#languageButton").click();
      if (document.documentElement.lang !== "ar" || document.documentElement.dir !== "rtl") throw new Error("Arabic RTL switch failed");

      const file = new File(["Name,Email\nAda,ada@example.com\nBob,bad-email\n"], "browser-check.csv", {type:"text/csv"});
      const transfer = new DataTransfer();
      transfer.items.add(file);
      document.querySelector("#dropZone").dispatchEvent(new DragEvent("drop", {bubbles:true,cancelable:true,dataTransfer:transfer}));
      await waitFor(() => document.querySelector("#fileReady").textContent === "جاهز", "file upload");
      document.querySelector("#inspectButton").click();
      await waitFor(() => !document.querySelector("#reportActions").classList.contains("hidden"), "inspection completion");
      if (document.querySelector("#rowCount").textContent !== "2") throw new Error("row summary mismatch");
      if (document.querySelector("#issueCount").textContent !== "1") throw new Error("issue summary mismatch");
      if (!document.querySelector("#issuesBody").textContent.includes("بريد غير صالح")) throw new Error("issue table translation missing");

      const retryBinary = atob("__RETRY_XLSX_BASE64__");
      const retryBytes = Uint8Array.from(retryBinary, (character) => character.charCodeAt(0));
      const retryFile = new File([retryBytes], "retry.xlsx", {type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
      const retryTransfer = new DataTransfer();
      retryTransfer.items.add(retryFile);
      document.querySelector("#dropZone").dispatchEvent(new DragEvent("drop", {bubbles:true,cancelable:true,dataTransfer:retryTransfer}));
      const retryButton = document.querySelector("#retryButton");
      await waitFor(() => document.querySelector("#fileName").textContent === "retry.xlsx" && !document.querySelector("#inspectButton").disabled, "retry workbook upload");
      const archiveCheck = Array.from(document.querySelectorAll("#sheetList input")).find((input) => input.value === "Archive");
      if (!archiveCheck) throw new Error("expected workbook sheet selector");
      archiveCheck.checked = false;
      document.querySelector("#inspectButton").click();
      await waitFor(() => !retryButton.classList.contains("hidden"), "inspection retry control");
      retryButton.click();
      retryButton.click();
      await waitFor(() => !document.querySelector("#reportActions").classList.contains("hidden"), "retry inspection success");
      if (!retryButton.classList.contains("hidden")) throw new Error("retry control remained visible after success");
      if (document.querySelector("#fileName").textContent !== "retry.xlsx") throw new Error("retry did not retain the chosen file");
      if (document.querySelector("#sheetCount").textContent !== "1") throw new Error("retry did not retain the selected worksheet");

      const originalOpen = XMLHttpRequest.prototype.open;
      const originalSend = XMLHttpRequest.prototype.send;
      let uploadAttemptCount = 0;
      XMLHttpRequest.prototype.open = function(method, url, ...args) {
        this._sheetproofUrl = url;
        return originalOpen.call(this, method, url, ...args);
      };
      XMLHttpRequest.prototype.send = function(body) {
        if (this._sheetproofUrl === "/api/upload") {
          uploadAttemptCount += 1;
          if (uploadAttemptCount === 1) {
            window.setTimeout(() => this.dispatchEvent(new ProgressEvent("error")), 0);
            return;
          }
        }
        return originalSend.call(this, body);
      };
      const uploadRetryFile = new File(["Name\nAda\n"], "upload-retry.csv", {type:"text/csv"});
      const uploadRetryTransfer = new DataTransfer();
      uploadRetryTransfer.items.add(uploadRetryFile);
      document.querySelector("#dropZone").dispatchEvent(new DragEvent("drop", {bubbles:true,cancelable:true,dataTransfer:uploadRetryTransfer}));
      await waitFor(() => !retryButton.classList.contains("hidden"), "upload retry control");
      retryButton.click();
      retryButton.click();
      await waitFor(() => !document.querySelector("#reportActions").classList.contains("hidden"), "upload retry inspection success");
      if (!retryButton.classList.contains("hidden")) throw new Error("retry control remained visible after upload retry success");
      if (document.querySelector("#fileName").textContent !== "upload-retry.csv") throw new Error("upload retry did not retain the chosen file");
      if (uploadAttemptCount !== 2) throw new Error(`unexpected upload attempts: ${uploadAttemptCount}`);
      document.body.dataset.retryUploadAttempts = String(uploadAttemptCount);
      XMLHttpRequest.prototype.open = originalOpen;
      XMLHttpRequest.prototype.send = originalSend;

      const beforeClose = new Event("beforeunload", {cancelable:true});
      window.dispatchEvent(beforeClose);
      if (!beforeClose.defaultPrevented) throw new Error("browser close confirmation hook missing");
      const realFetch = window.fetch.bind(window);
      let pageHideSent = false;
      window.fetch = (url, options) => {
        if (url === "/api/shutdown" && options?.keepalive) {
          pageHideSent = true;
          return Promise.resolve(new Response('{"ok":true,"status":"closing"}', {status:200, headers:{"Content-Type":"application/json"}}));
        }
        return realFetch(url, options);
      };
      window.dispatchEvent(new Event("pagehide"));
      window.fetch = realFetch;
      if (!pageHideSent) throw new Error("browser-close shutdown request missing");
      window.confirm = () => true;
      document.querySelector("#exitButton").click();
      await waitFor(() => document.querySelector("#toastRegion").textContent.includes("جارٍ إغلاق"), "close button confirmation");
      let shutdownObserved = false;
      const shutdownDeadline = Date.now() + 3000;
      while (Date.now() < shutdownDeadline) {
        try {
          const response = await fetch("/", {cache:"no-store"});
          if (response.status === 503) { shutdownObserved = true; break; }
        } catch (_) { /* server may already have stopped after acknowledging shutdown */ }
        await pause(70);
      }
      if (!shutdownObserved) throw new Error("browser-close shutdown was not acknowledged");

      document.body.dataset.sheetproofUiTest = "passed";
    } catch (error) {
      document.body.dataset.sheetproofUiTest = "failed";
      document.body.dataset.sheetproofUiError = String(error);
    }
  })();
})();
""".replace("__RETRY_XLSX_BASE64__", retry_xlsx_b64), encoding="utf-8")

            server = desktop_app.create_server(port=0, data_dir=root / "appdata", ui_dir=ui_dir)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            try:
                profile = root / "edge-profile"
                command = [
                    find_edge(), "--headless", "--disable-gpu", "--no-sandbox",
                    "--disable-software-rasterizer", "--disable-background-networking",
                    f"--user-data-dir={profile}", "--virtual-time-budget=18000", "--dump-dom",
                    f"http://127.0.0.1:{server.server_address[1]}/",
                ]
                original_inspect = desktop_app.inspect_file
                retry_inspections = []

                def fail_first_retry_inspection(path, sheet_names=None):
                    if Path(path).name == "retry.xlsx":
                        retry_inspections.append(list(sheet_names or []))
                        if len(retry_inspections) == 1:
                            raise ValueError("Temporary inspection failure for retry test")
                    return original_inspect(path, sheet_names=sheet_names)

                with patch.object(desktop_app, "inspect_file", side_effect=fail_first_retry_inspection):
                    result = subprocess.run(command, capture_output=True, text=True, timeout=30, check=False)
                self.assertEqual(result.returncode, 0, result.stderr[-2000:])
                self.assertIn('data-sheetproof-ui-test="passed"', result.stdout, result.stdout[-3000:])
                self.assertIn('data-retry-upload-attempts="2"', result.stdout)
                self.assertEqual(retry_inspections, [["Data"], ["Data"]])
                self.assertIn("data-sheetproof-ui-test", result.stdout)
                self.assertEqual(len(list(server.state.reports_dir.glob("*.xlsx"))), 3)
                self.assertTrue(server.state.closing)
                thread.join(timeout=2)
                self.assertFalse(thread.is_alive())
            finally:
                server.shutdown()
                server.server_close()
                thread.join(timeout=2)


if __name__ == "__main__":
    unittest.main()
