"""
Windows Microsoft Excel COM controller & DPI-aware Win32 window docking helpers.
Gracefully degrades on non-Windows platforms so cross-platform CI tests can import safely.
"""

from __future__ import annotations

import logging
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path
from typing import Optional, Tuple

logger = logging.getLogger(__name__)

IS_WINDOWS = sys.platform == "win32"

if IS_WINDOWS:
    import ctypes
    import ctypes.wintypes

    try:
        import pythoncom
        import win32com.client
    except ImportError:  # pragma: no cover
        pythoncom = None
        win32com = None

    # Enable Per-Monitor DPI Awareness so GetWorkArea and SetWindowPos use physical pixels
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
else:  # pragma: no cover
    ctypes = None
    pythoncom = None
    win32com = None


# Win32 constants
SPI_GETWORKAREA = 0x0030
SW_RESTORE = 9
HWND_TOPMOST = -1
HWND_NOTOPMOST = -2
HWND_TOP = 0
SWP_NOMOVE = 0x0002
SWP_NOSIZE = 0x0001
SWP_NOZORDER = 0x0004
SWP_SHOWWINDOW = 0x0040


def get_work_area() -> Tuple[int, int, int, int]:
    """Return desktop work area (left, top, right, bottom) in physical pixels, excluding taskbar."""
    if not IS_WINDOWS:
        return 0, 0, 1920, 1040
    rect = ctypes.wintypes.RECT()
    ok = ctypes.windll.user32.SystemParametersInfoW(
        SPI_GETWORKAREA, 0, ctypes.byref(rect), 0
    )
    if ok:
        return rect.left, rect.top, rect.right, rect.bottom
    w = ctypes.windll.user32.GetSystemMetrics(0)
    h = ctypes.windll.user32.GetSystemMetrics(1)
    return 0, 0, w, h - 48


def find_window_by_title(title_substring: str) -> Optional[int]:
    """Find the first visible top-level window whose title contains title_substring."""
    if not IS_WINDOWS:
        return None
    user32 = ctypes.windll.user32
    found: list[int] = []
    needle = title_substring.lower()

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.wintypes.HWND, ctypes.wintypes.LPARAM)
    def enum_cb(hwnd, _lparam):
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return True
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        if needle in buf.value.lower():
            found.append(int(hwnd))
            return False
        return True

    user32.EnumWindows(enum_cb, 0)
    return found[0] if found else None


def center_window(hwnd: int, width: int = 1060, height: int = 720) -> None:
    """Restore and center a window cleanly inside the Windows work area."""
    if not IS_WINDOWS or not hwnd:
        return
    user32 = ctypes.windll.user32
    left, top, right, bottom = get_work_area()
    avail_w = right - left
    avail_h = bottom - top
    w = min(max(width, int(avail_w * 0.62)), avail_w - 60)
    h = min(max(height, int(avail_h * 0.72)), avail_h - 60)
    x = left + (avail_w - w) // 2
    y = top + (avail_h - h) // 2
    user32.ShowWindow(hwnd, SW_RESTORE)
    user32.SetWindowPos(hwnd, HWND_NOTOPMOST, x, y, w, h, SWP_SHOWWINDOW)


def dock_window_bottom(hwnd: int, height_px: int = 275, topmost: bool = False) -> int:
    """
    Un-maximize and dock a window cleanly along the bottom edge of the work area.
    Returns the actual clamped pixel height (<= 42% of available screen height).
    """
    if not IS_WINDOWS or not hwnd:
        return height_px
    user32 = ctypes.windll.user32
    left, top, right, bottom = get_work_area()
    avail_w = right - left
    avail_h = bottom - top
    actual_h = max(210, min(height_px, int(avail_h * 0.42)))
    y = bottom - actual_h
    z = HWND_TOPMOST if topmost else HWND_NOTOPMOST
    user32.ShowWindow(hwnd, SW_RESTORE)
    user32.SetWindowPos(hwnd, z, left, y, avail_w, actual_h, SWP_SHOWWINDOW)
    return actual_h


def set_window_topmost(hwnd: int, topmost: bool) -> None:
    if not IS_WINDOWS or not hwnd:
        return
    user32 = ctypes.windll.user32
    z = HWND_TOPMOST if topmost else HWND_NOTOPMOST
    user32.SetWindowPos(hwnd, z, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW)


def set_window_icon(hwnd: int, ico_path: Path) -> None:
    """Apply a custom .ico file to a Windows top-level window's titlebar and taskbar icon."""
    if not IS_WINDOWS or not hwnd or not ico_path.exists():
        return
    try:
        user32 = ctypes.windll.user32
        IMAGE_ICON = 1
        LR_LOADFROMFILE = 0x0010
        WM_SETICON = 0x0080
        ICON_SMALL = 0
        ICON_BIG = 1
        hicon_small = user32.LoadImageW(None, str(ico_path), IMAGE_ICON, 16, 16, LR_LOADFROMFILE)
        hicon_big = user32.LoadImageW(None, str(ico_path), IMAGE_ICON, 48, 48, LR_LOADFROMFILE)
        if hicon_small:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_SMALL, hicon_small)
        if hicon_big:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_BIG, hicon_big)
    except Exception as exc:
        logger.debug("Could not apply custom Win32 icon: %s", exc)


class ExcelController:
    """Manages an interactive Microsoft Excel desktop instance via COM on Windows."""

    def __init__(self) -> None:
        self._app = None

    def _ensure_app(self):
        if not IS_WINDOWS or win32com is None:
            raise RuntimeError(
                "Microsoft Excel COM automation requires Windows with pywin32 installed."
            )
        try:
            pythoncom.CoInitialize()
        except Exception:
            pass

        if self._app is not None:
            try:
                _ = self._app.Visible
                return self._app
            except Exception:
                self._app = None

        try:
            self._app = win32com.client.GetActiveObject("Excel.Application")
            self._app.Visible = True
            return self._app
        except Exception:
            pass

        self._app = win32com.client.DispatchEx("Excel.Application")
        self._app.Visible = True
        self._app.DisplayAlerts = True
        return self._app

    @staticmethod
    def _is_com_rejected(exc: Exception) -> bool:
        msg = str(exc).lower()
        return "-2147418111" in msg or "call was rejected by callee" in msg

    def _find_open_workbook(self, path: Path):
        app = self._ensure_app()
        target = os.path.normcase(os.path.abspath(str(path)))
        try:
            for wb in app.Workbooks:
                try:
                    full = os.path.normcase(os.path.abspath(str(wb.FullName)))
                    if full == target:
                        return wb
                except Exception as exc:
                    if self._is_com_rejected(exc):
                        raise
                    continue
        except Exception as exc:
            if self._is_com_rejected(exc):
                raise
        return None

    def open_workbook(self, path: Path, dock_height_px: int = 275) -> None:
        """Open workbook in Microsoft Excel and dock Excel cleanly above the simulator bar."""
        app = self._ensure_app()
        abs_path = os.path.abspath(str(path))
        wb = self._find_open_workbook(path)
        if wb is None:
            wb = app.Workbooks.Open(abs_path)
        else:
            try:
                wb.Activate()
            except Exception:
                pass
        app.Visible = True
        self.dock_excel_above(dock_height_px)

    def dock_excel_above(self, dock_height_px: int = 275) -> None:
        """Un-maximize and snap Excel cleanly into the upper region above the exam bar."""
        if not IS_WINDOWS:
            return
        try:
            app = self._ensure_app()
            hwnd = int(app.Hwnd)
            left, top, right, bottom = get_work_area()
            width = max(800, right - left)
            avail_h = bottom - top
            bar_h = max(210, min(dock_height_px, int(avail_h * 0.42)))
            height = max(360, avail_h - bar_h)

            user32 = ctypes.windll.user32
            user32.ShowWindow(hwnd, SW_RESTORE)
            user32.SetWindowPos(
                hwnd,
                HWND_TOP,
                left,
                top,
                width,
                height,
                SWP_NOZORDER | SWP_SHOWWINDOW,
            )
            try:
                user32.SetForegroundWindow(hwnd)
            except Exception:
                pass
        except Exception as exc:
            logger.debug("Could not dock Excel window: %s", exc)

    def save_workbook(self, path: Path, raise_on_busy: bool = False) -> bool:
        """Force Excel to recalculate and save the specified workbook if open."""
        if not IS_WINDOWS or win32com is None:
            return False
        for attempt in range(3):
            try:
                wb = self._find_open_workbook(path)
                if wb is None:
                    return False
                app = self._ensure_app()
                try:
                    app.CalculateFull()
                except Exception as exc:
                    if self._is_com_rejected(exc):
                        raise
                prev_alerts = app.DisplayAlerts
                try:
                    app.DisplayAlerts = False
                    wb.Save()
                finally:
                    app.DisplayAlerts = prev_alerts
                time.sleep(0.15)
                return True
            except Exception as exc:
                if self._is_com_rejected(exc):
                    if attempt < 2:
                        time.sleep(0.2)
                        continue
                    if raise_on_busy:
                        raise RuntimeError(
                            "Microsoft Excel is in Cell Edit Mode or has an open dialog. "
                            "Press Enter or Esc in Excel, then click Grade Project again."
                        ) from exc
                logger.debug("Save workbook skipped for %s: %s", path.name, exc)
                return False
        return False

    def close_workbook(self, path: Path, save_changes: bool = False) -> bool:
        """Close a specific workbook in Excel if currently open."""
        if not IS_WINDOWS or win32com is None:
            return False
        try:
            wb = self._find_open_workbook(path)
            if wb is None:
                return False
            app = self._ensure_app()
            prev_alerts = app.DisplayAlerts
            try:
                app.DisplayAlerts = False
                wb.Close(SaveChanges=save_changes)
            finally:
                app.DisplayAlerts = prev_alerts
            time.sleep(0.15)
            return True
        except Exception as exc:
            logger.debug("Close workbook skipped for %s: %s", path.name, exc)
            return False

    def focus_sheet(self, path: Path, sheet_name: str, cell: Optional[str] = None) -> bool:
        """Activate a visible worksheet (and optional cell) inside an open Excel workbook."""
        if not IS_WINDOWS or win32com is None:
            return False
        try:
            wb = self._find_open_workbook(path)
            if wb is None:
                return False
            target_ws = None
            target_lower = sheet_name.lower()
            for ws in wb.Sheets:
                if str(ws.Name).lower() == target_lower:
                    target_ws = ws
                    break
            if target_ws is None:
                return False
            # Do not activate hidden/veryHidden sheets (e.g. unhide tasks)
            if int(target_ws.Visible) != -1:
                return False
            target_ws.Activate()
            if cell:
                try:
                    target_ws.Range(cell).Select()
                except Exception:
                    pass
            return True
        except Exception as exc:
            if self._is_com_rejected(exc):
                return False
            logger.debug("Focus sheet skipped for %s!%s: %s", path.name, sheet_name, exc)
            return False

    def snapshot_for_grading(self, path: Path) -> Path:
        """Save open workbook and copy to a temp file for lock-free openpyxl/XML grading."""
        self.save_workbook(path, raise_on_busy=True)
        tmp_dir = Path(tempfile.gettempdir()) / "sheetdrill_grader_tmp"
        tmp_dir.mkdir(parents=True, exist_ok=True)
        tmp_file = tmp_dir / f"eval_{path.stem}_{int(time.time() * 1000)}.xlsx"
        shutil.copy2(path, tmp_file)
        return tmp_file
