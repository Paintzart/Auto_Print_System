"""Standalone factory check. Run next to run_auto.bat with Illustrator idle."""
import datetime
import http.client
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time


ROOT = Path(__file__).resolve().parent
REPORT_DIR = ROOT / "בדיקת בוקר"
REPORT: Path


def create_report():
    REPORT_DIR.mkdir(exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    number = 1
    while True:
        suffix = "" if number == 1 else f"_{number}"
        path = REPORT_DIR / f"morning-check_{stamp}{suffix}.txt"
        try:
            path.touch(exist_ok=False)
            return path
        except FileExistsError:
            number += 1


def log(message):
    line = f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    print(line, flush=True)
    with REPORT.open("a", encoding="utf-8") as report:
        print(line, file=report)


def check_local_server(port):
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=3)
    try:
        # Empty input is rejected before the server looks up any order.
        conn.request("POST", "/download", b"{}", {"Content-Type": "application/json"})
        response = conn.getresponse()
        expected = response.status == 400 and b"orderId" in response.read(1024)
        log(f"Server {port}: " + ("OK" if expected else f"unexpected HTTP {response.status}"))
    except (OSError, http.client.HTTPException) as exc:
        log(f"Server {port}: {type(exc).__name__}")
    finally:
        conn.close()


def check_folder(label, folder):
    try:
        with tempfile.NamedTemporaryFile(dir=folder, prefix="auto-print-check-") as probe:
            probe.write(b"test")
            probe.flush()
        log(f"{label}: write OK")
    except OSError as exc:
        log(f"{label}: {type(exc).__name__} (errno={exc.errno})")


# Use the production PDF options on a new document. Do not import presets,
# use activeDocument, or close any document we did not create.
PROBE = r"""
(function (path, usePreset, toggleAlerts) {
    if (app.documents.length) return "STOP: close open documents first";
    var doc = null, oldLevel, restore = false, error = "", cleanup = "";
    var stage = "create document", preset = "";
    try {
        doc = app.documents.add(DocumentColorSpace.CMYK, 100, 100);
        doc.pathItems.rectangle(75, 25, 50, 50);
        if (toggleAlerts) {
            stage = "read alert setting";
            oldLevel = app.userInteractionLevel;
            stage = "set alert setting";
            app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
            restore = true;
        }
        stage = "PDF options";
        var options = new PDFSaveOptions();
        if (usePreset) {
            stage = "read presets";
            var list = app.PDFPresetsList;
            for (var i = 0; i < list.length; i++) {
                if (list[i] === "[Press Quality]") { preset = list[i]; break; }
                if (list[i] === "Auto Print System Press Quality") preset = list[i];
            }
            if (!preset) throw new Error("no installed Press Quality preset");
            stage = "apply preset";
            options.pDFPreset = preset;
        }
        options.preserveEditability = true;
        options.viewAfterSaving = false;
        stage = "saveAs";
        doc.saveAs(new File(path), options);
    } catch (e) {
        error = stage + ": " + String(e);
    } finally {
        if (restore) {
            try { app.userInteractionLevel = oldLevel; }
            catch (e1) { cleanup += " | restore alerts: " + String(e1); }
        }
        if (doc) {
            try { doc.close(SaveOptions.DONOTSAVECHANGES); }
            catch (e2) { cleanup += " | close probe: " + String(e2); }
        }
    }
    return (cleanup ? "STOP" : error ? "FAIL" : "OK") + " " +
        (preset || (usePreset ? "preset unavailable" : "default")) + " " + error + cleanup;
})(PROBE_ARGUMENTS);
"""


def probe_pdf(app, label, use_preset, toggle_alerts):
    import fitz

    log(f"Testing {label}")
    started = time.monotonic()
    with tempfile.TemporaryDirectory(prefix="auto-print-check-", ignore_cleanup_errors=True) as folder:
        pdf = Path(folder) / "check.pdf"
        args = json.dumps([pdf.as_posix(), use_preset, toggle_alerts])[1:-1]
        result = str(app.DoJavaScript(PROBE.replace("PROBE_ARGUMENTS", args)))
        result = result.replace(pdf.as_posix(), "<test PDF>").replace(str(pdf), "<test PDF>")
        log(f"{label}: {result.strip()} ({time.monotonic() - started:.1f}s)")
        valid = False
        if pdf.is_file():
            try:
                with fitz.open(pdf) as document:
                    valid = document.is_pdf and not document.is_repaired and document.page_count == 1
            except Exception as exc:
                log(f"PDF validation: {type(exc).__name__}")
        log(f"{label} PDF: " + ("valid" if valid else "missing or invalid"))
        if result.startswith("STOP"):
            raise RuntimeError("Check Illustrator before retrying. No further tests.")
        return result.startswith("OK ") and valid


def check_illustrator():
    import pythoncom
    import win32com.client

    log("Connecting to running Illustrator")
    try:
        app = win32com.client.GetActiveObject("Illustrator.Application")
    except pythoncom.com_error as exc:
        log(f"Cannot connect ({exc.hresult}). Open Illustrator under the same Windows user and retry.")
        return 1
    log(f"Illustrator {app.Version}")
    if probe_pdf(app, "Press Quality", True, True):
        log("PASS: temporary Press Quality PDF saved and verified")
        return 0
    if probe_pdf(app, "Press Quality without changing alerts", True, False):
        log("First check failed, second passed. Repeat to rule out a transient failure.")
    else:
        probe_pdf(app, "Default PDF without changing alerts", False, False)
    return 1


def main():
    os.chdir(ROOT)
    log("--- Morning check ---")
    for port in (3000, 5001):
        check_local_server(port)
    check_folder("TEMP", tempfile.gettempdir())
    try:
        config = json.loads(Path("config.json").read_text(encoding="utf-8-sig"))
        for key in ("save_folder_path", "print_folder_path"):
            if config.get(key):
                check_folder(key, config[key])
            else:
                log(f"{key}: not configured")
    except (OSError, ValueError, AttributeError, TypeError) as exc:
        log(f"Config check: {type(exc).__name__}")

    # A stalled COM call must not freeze the report. Only the probe process
    # is stopped on timeout. Illustrator itself is never terminated.
    try:
        # Keep the Illustrator results in the same report even across midnight.
        worker = subprocess.run(
            [sys.executable, "-X", "utf8", "-u", __file__, "--pdf", REPORT.name], timeout=90
        )
        return worker.returncode
    except subprocess.TimeoutExpired:
        log("TIMEOUT: check Illustrator for dialogs and wait for the probe to finish before continuing.")
        return 1
    finally:
        log(f"Report: {REPORT.relative_to(ROOT)}")


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--pdf":
        REPORT = REPORT_DIR / Path(sys.argv[2]).name
        try:
            sys.exit(check_illustrator())
        except Exception as error:
            log(f"Illustrator check stopped: {type(error).__name__}: {error}")
            sys.exit(1)
    REPORT = create_report()
    sys.exit(main())
