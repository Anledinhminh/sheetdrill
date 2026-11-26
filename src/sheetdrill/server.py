"""
Local HTTP JSON API server and desktop app-mode launcher for SheetDrill.

Security properties:
- Binds strictly to 127.0.0.1 (loopback interface only).
- Restricts file-open endpoints strictly to paths inside the local reports directory.
- Makes zero outbound network calls and collects zero telemetry.
"""

from __future__ import annotations

import json
import logging
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional

from sheetdrill import APP_NAME, __version__
from sheetdrill.catalog import DOMAINS, EXAMS
from sheetdrill.excel_controller import (
    ExcelController,
    center_window,
    dock_window_bottom,
    find_window_by_title,
    set_window_icon,
)
from sheetdrill.generator import generate_all
from sheetdrill.grader import (
    compute_exam_summary,
    export_html_report,
    grade_project,
    grade_single_task,
    save_history,
)

logger = logging.getLogger(__name__)

WEB_DIR = Path(__file__).resolve().parent / "web"
UI_FILE = WEB_DIR / "index.html"
STATIC_ASSETS = {
    "/favicon.svg": (WEB_DIR / "favicon.svg", "image/svg+xml"),
    "/icon.png": (WEB_DIR / "icon.png", "image/png"),
    "/favicon.ico": (WEB_DIR / "favicon.ico", "image/x-icon"),
}
WINDOW_TITLE_MARKER = "SheetDrill"
MAX_BODY_BYTES = 1_048_576  # 1 MB safety cap


def find_browser_exe() -> Optional[str]:
    """Locate Microsoft Edge or Google Chrome on Windows for frameless --app mode."""
    if sys.platform != "win32":
        return None
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


def pick_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _open_path_in_os(path: Path) -> None:
    if sys.platform == "win32":
        os.startfile(str(path))  # type: ignore[attr-defined]
    else:
        webbrowser.open(path.as_uri())


def _get_regional_separators() -> tuple[str, str]:
    """Return (list_separator, decimal_separator) for the current OS user locale."""
    if sys.platform != "win32":
        return ",", "."
    try:
        import ctypes

        kernel32 = ctypes.windll.kernel32
        locale_user_default = 0x0400

        def _read_locale(lctype: int, default: str) -> str:
            buf = ctypes.create_unicode_buffer(16)
            n = kernel32.GetLocaleInfoW(locale_user_default, lctype, buf, 16)
            return buf.value if n > 0 and buf.value else default

        return _read_locale(0x000C, ","), _read_locale(0x000E, ".")
    except Exception:
        return ",", "."


def _infer_task_focus(task: dict) -> tuple[Optional[str], Optional[str]]:
    """Infer the primary visible worksheet and starting cell for a task."""
    for check in task.get("checks", []):
        ctype = check.get("type", "")
        if ctype == "chartsheet_exists":
            continue
        if ctype == "sheet_state" and check.get("state") == "visible":
            continue
        sheet_name = check.get("sheet")
        if not sheet_name:
            continue
        cell_ref: Optional[str] = None
        if check.get("cell"):
            cell_ref = str(check["cell"])
        elif check.get("cells"):
            cell_ref = str(check["cells"][0])
        elif check.get("total_cell"):
            cell_ref = str(check["total_cell"])
        elif check.get("range"):
            cell_ref = str(check["range"]).split(":")[0]
        elif check.get("location"):
            cell_ref = str(check["location"]).split(":")[0]
        elif check.get("merge_range"):
            cell_ref = str(check["merge_range"]).split(":")[0]
        return str(sheet_name), cell_ref
    return None, None


class TrainerBackend:
    """Stateful local backend managing templates, workspaces, Excel COM, and grading."""

    def __init__(self, project_root: Path) -> None:
        self.project_root = Path(project_root).resolve()
        self.template_dir = self.project_root / "assets" / "templates"
        self.workspace_dir = self.project_root / "workspace"
        self.reports_dir = self.project_root / "reports"
        self.excel = ExcelController()
        self.lock = threading.Lock()
        self.app_hwnd: Optional[int] = None

        if (
            not (self.template_dir / "exam1" / "P1_Adventure_Tours.xlsx").exists()
            or not (self.template_dir / "exam3" / "P1_Retail_Ops.xlsx").exists()
            or not (self.template_dir / "exam4" / "P1_Warehouse_Ops.xlsx").exists()
        ):
            logger.info("Starter templates missing; generating clean-room workbooks...")
            generate_all(self.template_dir)

    def _get_hwnd(self) -> Optional[int]:
        hwnd = find_window_by_title(WINDOW_TITLE_MARKER)
        if hwnd:
            self.app_hwnd = hwnd
        return self.app_hwnd

    def _exam_by_id(self, exam_id: str) -> dict:
        for ex in EXAMS:
            if ex["id"] == exam_id:
                return ex
        raise KeyError(f"Unknown exam_id: {exam_id}")

    def _exam_ws_dir(self, exam_id: str) -> Path:
        # Validate exam_id against catalog to prevent path traversal
        self._exam_by_id(exam_id)
        return self.workspace_dir / exam_id

    def _proj_path(self, exam_id: str, rel_file: str) -> Path:
        return self._exam_ws_dir(exam_id) / Path(rel_file).name

    def _load_history(self) -> List[dict]:
        hist = self.reports_dir / "history.json"
        if not hist.exists():
            return []
        try:
            return json.loads(hist.read_text(encoding="utf-8"))
        except Exception:
            return []

    def _best_scores(self) -> Dict[str, dict]:
        history = self._load_history()
        out: Dict[str, dict] = {}
        for ex in EXAMS:
            matches = [h for h in history if h.get("exam_id") == ex["id"]]
            if matches:
                out[ex["id"]] = max(
                    matches,
                    key=lambda h: (h.get("scaled_score", 0), h.get("timestamp", "")),
                )
        return out

    def ensure_workspace(self, exam: dict, force_reset: bool = False) -> None:
        wdir = self._exam_ws_dir(exam["id"])
        if force_reset and wdir.exists():
            for proj in exam["projects"]:
                self.excel.close_workbook(
                    self._proj_path(exam["id"], proj["workbook"]), save_changes=False
                )
            shutil.rmtree(wdir, ignore_errors=True)
        wdir.mkdir(parents=True, exist_ok=True)
        for proj in exam["projects"]:
            for rel in [proj["workbook"]] + list(proj.get("extra_files", [])):
                src = self.template_dir / rel
                dst = wdir / Path(rel).name
                if force_reset or not dst.exists():
                    shutil.copy2(src, dst)

    def _domain_summary(self, history: List[dict]) -> Dict[str, Dict[str, int]]:
        """Aggregate domain mastery from the latest graded run per exam that includes domain_stats."""
        latest_per_exam: Dict[str, dict] = {}
        for entry in history:
            eid = entry.get("exam_id")
            if eid and isinstance(entry.get("domain_stats"), dict):
                prev = latest_per_exam.get(eid)
                if prev is None or entry.get("timestamp", "") >= prev.get("timestamp", ""):
                    latest_per_exam[eid] = entry
        agg: Dict[str, Dict[str, int]] = {code: {"passed": 0, "total": 0} for code in DOMAINS}
        for entry in latest_per_exam.values():
            ds = entry.get("domain_stats", {})
            for code in DOMAINS:
                st = ds.get(code)
                if isinstance(st, dict):
                    agg[code]["passed"] += int(st.get("passed", 0))
                    agg[code]["total"] += int(st.get("total", 0))
        return agg

    def get_catalog(self) -> dict:
        active_ws = [
            ex["id"] for ex in EXAMS if (self.workspace_dir / ex["id"]).exists()
        ]
        history = self._load_history()
        best_scores = self._best_scores()
        list_sep, dec_sep = _get_regional_separators()
        return {
            "app_name": APP_NAME,
            "version": __version__,
            "base_dir": str(self.project_root),
            "domains": DOMAINS,
            "exams": EXAMS,
            "best_scores": best_scores,
            "history_count": len(history),
            "passed_exam_count": sum(1 for v in best_scores.values() if v.get("passed_exam")),
            "active_workspaces": active_ws,
            "domain_summary": self._domain_summary(history),
            "list_separator": list_sep,
            "decimal_separator": dec_sep,
        }

    def dock_both(self, dock_height: int = 275, topmost: bool = False) -> None:
        hwnd = self._get_hwnd()
        actual_h = (
            dock_window_bottom(hwnd, height_px=dock_height, topmost=topmost)
            if hwnd
            else dock_height
        )
        self.excel.dock_excel_above(actual_h)

    def center_app(self) -> None:
        hwnd = self._get_hwnd()
        if hwnd:
            center_window(hwnd, width=1060, height=720)

    def start_exam(self, exam_id: str, dock_height: int, topmost: bool) -> dict:
        with self.lock:
            exam = self._exam_by_id(exam_id)
            self.ensure_workspace(exam, force_reset=False)
            proj = exam["projects"][0]
            wb_path = self._proj_path(exam_id, proj["workbook"])
            hwnd = self._get_hwnd()
            actual_h = (
                dock_window_bottom(hwnd, height_px=dock_height, topmost=topmost)
                if hwnd
                else dock_height
            )
            self.excel.open_workbook(wb_path, dock_height_px=actual_h)
            return {"ok": True}

    def switch_project(
        self, exam_id: str, old_idx: int, new_idx: int, dock_height: int, topmost: bool
    ) -> dict:
        with self.lock:
            exam = self._exam_by_id(exam_id)
            old_proj = exam["projects"][old_idx]
            old_path = self._proj_path(exam_id, old_proj["workbook"])
            self.excel.save_workbook(old_path)
            self.excel.close_workbook(old_path, save_changes=True)

            new_proj = exam["projects"][new_idx]
            new_path = self._proj_path(exam_id, new_proj["workbook"])
            hwnd = self._get_hwnd()
            actual_h = (
                dock_window_bottom(hwnd, height_px=dock_height, topmost=topmost)
                if hwnd
                else dock_height
            )
            self.excel.open_workbook(new_path, dock_height_px=actual_h)
            return {"ok": True}

    def restart_project(
        self, exam_id: str, proj_idx: int, dock_height: int, topmost: bool
    ) -> dict:
        with self.lock:
            exam = self._exam_by_id(exam_id)
            proj = exam["projects"][proj_idx]
            wb_path = self._proj_path(exam_id, proj["workbook"])
            self.excel.close_workbook(wb_path, save_changes=False)
            for rel in [proj["workbook"]] + list(proj.get("extra_files", [])):
                shutil.copy2(
                    self.template_dir / rel, self._exam_ws_dir(exam_id) / Path(rel).name
                )
            hwnd = self._get_hwnd()
            actual_h = (
                dock_window_bottom(hwnd, height_px=dock_height, topmost=topmost)
                if hwnd
                else dock_height
            )
            self.excel.open_workbook(wb_path, dock_height_px=actual_h)
            return {"ok": True}

    def grade_single_project(self, exam_id: str, proj_idx: int) -> dict:
        with self.lock:
            exam = self._exam_by_id(exam_id)
            proj = exam["projects"][proj_idx]
            wb_path = self._proj_path(exam_id, proj["workbook"])
            tmp = None
            try:
                tmp = self.excel.snapshot_for_grading(wb_path)
                res = grade_project(proj, tmp)
                return {"ok": True, "result": res}
            finally:
                if tmp and tmp.exists():
                    try:
                        tmp.unlink()
                    except Exception:
                        pass

    def grade_single_task(self, exam_id: str, proj_idx: int, task_idx: int) -> dict:
        with self.lock:
            exam = self._exam_by_id(exam_id)
            proj = exam["projects"][proj_idx]
            if task_idx < 0 or task_idx >= len(proj["tasks"]):
                raise IndexError(f"Task index out of range: {task_idx}")
            wb_path = self._proj_path(exam_id, proj["workbook"])
            tmp = None
            try:
                tmp = self.excel.snapshot_for_grading(wb_path)
                res = grade_single_task(proj, task_idx, tmp)
                return {"ok": True, "task_idx": task_idx, "result": res}
            finally:
                if tmp and tmp.exists():
                    try:
                        tmp.unlink()
                    except Exception:
                        pass

    def focus_task(self, exam_id: str, proj_idx: int, task_idx: int) -> dict:
        with self.lock:
            exam = self._exam_by_id(exam_id)
            proj = exam["projects"][proj_idx]
            if task_idx < 0 or task_idx >= len(proj["tasks"]):
                raise IndexError(f"Task index out of range: {task_idx}")
            sheet_name, cell_ref = _infer_task_focus(proj["tasks"][task_idx])
            if not sheet_name:
                return {"ok": True, "focused": False, "sheet": None, "cell": None}
            wb_path = self._proj_path(exam_id, proj["workbook"])
            focused = self.excel.focus_sheet(wb_path, sheet_name, cell_ref)
            return {"ok": True, "focused": focused, "sheet": sheet_name, "cell": cell_ref}

    def finish_exam(self, exam_id: str, mode: str, elapsed_sec: int) -> dict:
        with self.lock:
            exam = self._exam_by_id(exam_id)
            project_results = []
            tmp_files: List[Path] = []
            try:
                for proj in exam["projects"]:
                    wb_path = self._proj_path(exam_id, proj["workbook"])
                    tmp = self.excel.snapshot_for_grading(wb_path)
                    tmp_files.append(tmp)
                    project_results.append(grade_project(proj, tmp))
            finally:
                for tf in tmp_files:
                    try:
                        tf.unlink()
                    except Exception:
                        pass

            summary = compute_exam_summary(exam, project_results, elapsed_sec, mode)
            html_path = export_html_report(summary, self.reports_dir)
            save_history(summary, self.reports_dir, html_path)
            return {"ok": True, "summary": summary, "html_path": str(html_path)}

    def open_report_file(self, requested_path: str) -> None:
        """Safely open an exported HTML report only if it resides strictly inside reports_dir."""
        target = Path(requested_path).resolve()
        reports_root = self.reports_dir.resolve()
        if not target.is_relative_to(reports_root) or target.suffix.lower() != ".html":
            raise PermissionError("Access denied: path must be an HTML file inside reports/.")
        if not target.exists():
            raise FileNotFoundError(f"Report not found: {target.name}")
        webbrowser.open(target.as_uri())


def make_handler(backend: TrainerBackend):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, fmt: str, *args: Any) -> None:
            logger.debug("HTTP %s - " + fmt, self.address_string(), *args)

        def _send_json(self, payload: dict, status: int = 200) -> None:
            data = json.dumps(payload).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)

        def _read_json(self) -> dict:
            length = int(self.headers.get("Content-Length", "0") or 0)
            if length <= 0:
                return {}
            if length > MAX_BODY_BYTES:
                raise ValueError("Request payload exceeds size limit.")
            raw = self.rfile.read(length)
            return json.loads(raw.decode("utf-8"))

        def do_GET(self) -> None:
            if self.path in ("/", "/index.html"):
                html_bytes = UI_FILE.read_bytes()
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(html_bytes)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(html_bytes)
            elif self.path in STATIC_ASSETS:
                asset_path, mime = STATIC_ASSETS[self.path]
                if asset_path.exists():
                    data = asset_path.read_bytes()
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", mime)
                    self.send_header("Content-Length", str(len(data)))
                    self.send_header("Cache-Control", "public, max-age=3600")
                    self.end_headers()
                    self.wfile.write(data)
                else:
                    self.send_error(HTTPStatus.NOT_FOUND)
            elif self.path == "/api/health":
                self._send_json({"ok": True, "app": APP_NAME, "version": __version__})
            elif self.path == "/api/catalog":
                self._send_json(backend.get_catalog())
            else:
                self.send_error(HTTPStatus.NOT_FOUND)

        def do_POST(self) -> None:
            try:
                body = self._read_json()
                if self.path == "/api/start_exam":
                    self._send_json(
                        backend.start_exam(
                            body["exam_id"],
                            int(body.get("dock_height", 275)),
                            bool(body.get("topmost", False)),
                        )
                    )
                elif self.path == "/api/switch_project":
                    self._send_json(
                        backend.switch_project(
                            body["exam_id"],
                            int(body["old_idx"]),
                            int(body["new_idx"]),
                            int(body.get("dock_height", 275)),
                            bool(body.get("topmost", False)),
                        )
                    )
                elif self.path == "/api/restart_project":
                    self._send_json(
                        backend.restart_project(
                            body["exam_id"],
                            int(body["project_idx"]),
                            int(body.get("dock_height", 275)),
                            bool(body.get("topmost", False)),
                        )
                    )
                elif self.path == "/api/reset_exam":
                    ex = backend._exam_by_id(body["exam_id"])
                    backend.ensure_workspace(ex, force_reset=True)
                    self._send_json({"ok": True})
                elif self.path == "/api/grade_project":
                    self._send_json(
                        backend.grade_single_project(body["exam_id"], int(body["project_idx"]))
                    )
                elif self.path == "/api/grade_task":
                    self._send_json(
                        backend.grade_single_task(
                            body["exam_id"],
                            int(body["project_idx"]),
                            int(body["task_idx"]),
                        )
                    )
                elif self.path == "/api/focus_task":
                    self._send_json(
                        backend.focus_task(
                            body["exam_id"],
                            int(body["project_idx"]),
                            int(body["task_idx"]),
                        )
                    )
                elif self.path == "/api/finish_exam":
                    self._send_json(
                        backend.finish_exam(
                            body["exam_id"],
                            str(body.get("mode", "training")),
                            int(body.get("elapsed_sec", 0)),
                        )
                    )
                elif self.path == "/api/dock_layout":
                    backend.dock_both(
                        int(body.get("dock_height", 275)),
                        bool(body.get("topmost", False)),
                    )
                    self._send_json({"ok": True})
                elif self.path == "/api/center_window":
                    backend.center_app()
                    self._send_json({"ok": True})
                elif self.path == "/api/save_current":
                    ex = backend._exam_by_id(body["exam_id"])
                    proj = ex["projects"][int(body["project_idx"])]
                    backend.excel.save_workbook(
                        backend._proj_path(body["exam_id"], proj["workbook"])
                    )
                    self._send_json({"ok": True})
                elif self.path == "/api/open_project_folder":
                    folder = backend._exam_ws_dir(body["exam_id"])
                    folder.mkdir(parents=True, exist_ok=True)
                    _open_path_in_os(folder)
                    self._send_json({"ok": True})
                elif self.path == "/api/open_reports":
                    backend.reports_dir.mkdir(parents=True, exist_ok=True)
                    _open_path_in_os(backend.reports_dir)
                    self._send_json({"ok": True})
                elif self.path == "/api/open_file":
                    backend.open_report_file(str(body.get("path", "")))
                    self._send_json({"ok": True})
                else:
                    self.send_error(HTTPStatus.NOT_FOUND)
            except PermissionError as exc:
                self._send_json({"ok": False, "error": str(exc)}, status=403)
            except (KeyError, IndexError, ValueError) as exc:
                self._send_json({"ok": False, "error": str(exc)}, status=400)
            except Exception as exc:
                logger.exception("API error on %s", self.path)
                self._send_json({"ok": False, "error": str(exc)}, status=500)

    return Handler


def run_app(
    project_root: Path,
    port: int = 0,
    launch_browser: bool = True,
) -> None:
    backend = TrainerBackend(project_root)
    actual_port = port if port > 0 else pick_free_port()
    server = ThreadingHTTPServer(("127.0.0.1", actual_port), make_handler(backend))
    srv_thread = threading.Thread(target=server.serve_forever, daemon=True)
    srv_thread.start()

    url = f"http://127.0.0.1:{actual_port}/"
    logger.info("%s %s listening on %s", APP_NAME, __version__, url)

    if not launch_browser:
        print(f"{APP_NAME} {__version__} running at {url} (Ctrl+C to stop)")
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            server.shutdown()
        return

    browser = find_browser_exe()
    if browser:
        profile_dir = Path(tempfile.gettempdir()) / f"sheetdrill_profile_{os.getpid()}"
        profile_dir.mkdir(parents=True, exist_ok=True)
        proc = subprocess.Popen(
            [
                browser,
                f"--app={url}",
                f"--user-data-dir={profile_dir}",
                "--window-size=1060,720",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-features=TranslateUI",
            ]
        )
        for _ in range(40):
            hwnd = find_window_by_title(WINDOW_TITLE_MARKER)
            if hwnd:
                backend.app_hwnd = hwnd
                set_window_icon(hwnd, WEB_DIR / "favicon.ico")
                center_window(hwnd, width=1080, height=740)
                break
            time.sleep(0.1)

        try:
            proc.wait()
        finally:
            server.shutdown()
            shutil.rmtree(profile_dir, ignore_errors=True)
    else:
        webbrowser.open(url)
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            server.shutdown()
