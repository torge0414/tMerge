import base64
import ctypes
import json
import os
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path
from typing import Any

import webview

from svn_service import SvnService
from updater import AppUpdater


def get_prefs_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "tMerge" / "prefs.json"
    return Path.home() / ".tmerge_prefs.json"


def get_legacy_prefs_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "SheetMerge" / "prefs.json"
    return Path.home() / ".sheetmerge_prefs.json"


def get_base_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent.parent


def apply_windows_titlebar_theme(window: webview.Window, theme: str = "dark") -> None:
    """Seamlessly tint the native Windows 10/11 titlebar to match the Obsidian/Light studio topbar."""
    if sys.platform != "win32":
        return
    try:
        hwnd = None
        native = getattr(window, "native", None)
        if native is not None and hasattr(native, "Handle"):
            hwnd = int(native.Handle.ToInt64())
        if not hwnd:
            hwnd = ctypes.windll.user32.FindWindowW(None, window.title)
        if not hwnd:
            return

        dwmapi = ctypes.windll.dwmapi
        is_dark = 1 if theme == "dark" else 0
        # DWMWA_USE_IMMERSIVE_DARK_MODE (Windows 10 20H1+ / Windows 11)
        dark_val = ctypes.c_int(is_dark)
        dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(dark_val), ctypes.sizeof(dark_val))
        # Fallback attribute 19 for older Win10 builds
        dwmapi.DwmSetWindowAttribute(hwnd, 19, ctypes.byref(dark_val), ctypes.sizeof(dark_val))

        # Windows 11 DWMWA_CAPTION_COLOR (35) & DWMWA_TEXT_COLOR (36) in COLORREF (0x00BBGGRR)
        if theme == "dark":
            caption_color = ctypes.c_int(0x00070707)  # Pure deep black match
            text_color = ctypes.c_int(0x00FAFAFA)
        else:
            caption_color = ctypes.c_int(0x00FFFFFF)  # Pure white match
            text_color = ctypes.c_int(0x00111111)

        dwmapi.DwmSetWindowAttribute(
            hwnd, 35, ctypes.byref(caption_color), ctypes.sizeof(caption_color)
        )
        dwmapi.DwmSetWindowAttribute(
            hwnd, 36, ctypes.byref(text_color), ctypes.sizeof(text_color)
        )
    except Exception:
        pass


class DesktopApi:
    def __init__(self) -> None:
        self._window: webview.Window | None = None
        self._default_dir: str = str(Path.home() / "Desktop")
        if not os.path.isdir(self._default_dir):
            self._default_dir = str(Path.home())
        self._prefs_path: Path = get_prefs_path()
        self._prefs: dict[str, str] = self._load_prefs()
        self._svn = SvnService()
        self._updater = AppUpdater()
        self._updater.precheck_async()

    def _load_prefs(self) -> dict[str, str]:
        for path in (self._prefs_path, get_legacy_prefs_path()):
            try:
                if path.is_file():
                    data = json.loads(path.read_text(encoding="utf-8"))
                    if isinstance(data, dict):
                        return {str(k): str(v) for k, v in data.items() if isinstance(v, str)}
            except Exception:
                pass
        return {}

    def _save_prefs(self) -> None:
        try:
            self._prefs_path.parent.mkdir(parents=True, exist_ok=True)
            self._prefs_path.write_text(
                json.dumps(self._prefs, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except Exception:
            pass

    def _get_slot_dir(self, slot: str) -> str:
        key = f"last_dir_{slot}"
        saved = self._prefs.get(key)
        if saved and os.path.isdir(saved):
            return os.path.normpath(saved)
        return self._default_dir

    def _get_save_dir(self) -> str:
        for key in ("last_save_dir", "last_dir_B", "last_dir_A"):
            saved = self._prefs.get(key)
            if saved and os.path.isdir(saved):
                return os.path.normpath(saved)
        return self._default_dir

    def _remember_dir(self, key: str, folder: str) -> None:
        if folder and os.path.isdir(folder):
            self._prefs[key] = os.path.normpath(folder)
            self._save_prefs()

    def attach_window(self, window: webview.Window) -> None:
        self._window = window

    def pick_excel_file(self, _title: str = "选择 Excel 文件", slot: str = "A") -> dict[str, Any]:
        if self._window is None:
            return {"canceled": True}
        try:
            slot_key = "B" if str(slot).upper() == "B" else "A"
            initial_dir = self._get_slot_dir(slot_key)
            file_types = (
                "Excel 表格 (*.xlsx;*.xls;*.csv)",
                "所有文件 (*.*)",
            )
            result = self._window.create_file_dialog(
                webview.FileDialog.OPEN,
                directory=initial_dir,
                allow_multiple=False,
                file_types=file_types,
            )
            if not result:
                return {"canceled": True}

            file_path = result[0] if isinstance(result, (list, tuple)) else str(result)
            if not file_path or not os.path.isfile(file_path):
                return {"canceled": True}

            self._remember_dir(f"last_dir_{slot_key}", os.path.dirname(file_path))
            with open(file_path, "rb") as f:
                raw = f.read()

            return {
                "canceled": False,
                "name": os.path.basename(file_path),
                "path": file_path,
                "size": len(raw),
                "base64": base64.b64encode(raw).decode("ascii"),
            }
        except Exception as exc:
            return {"canceled": False, "error": f"读取文件失败：{exc}"}

    def save_excel_file(self, default_name: str, base64_data: str) -> dict[str, Any]:
        if self._window is None:
            return {"canceled": True}
        try:
            file_types = ("Excel 工作簿 (*.xlsx)",)
            result = self._window.create_file_dialog(
                webview.FileDialog.SAVE,
                directory=self._get_save_dir(),
                save_filename=default_name,
                file_types=file_types,
            )
            if not result:
                return {"canceled": True}

            save_path = result[0] if isinstance(result, (list, tuple)) else str(result)
            if not save_path:
                return {"canceled": True}

            if not save_path.lower().endswith(".xlsx"):
                save_path += ".xlsx"

            self._remember_dir("last_save_dir", os.path.dirname(save_path))
            raw = base64.b64decode(base64_data)
            with open(save_path, "wb") as f:
                f.write(raw)

            return {"canceled": False, "path": save_path}
        except Exception as exc:
            return {"canceled": False, "error": str(exc)}

    def open_path(self, file_path: str) -> dict[str, bool]:
        try:
            if file_path and os.path.exists(file_path):
                os.startfile(file_path)  # type: ignore[attr-defined]
                return {"ok": True}
        except Exception:
            pass
        return {"ok": False}

    def reveal_in_explorer(self, file_path: str) -> dict[str, bool]:
        try:
            if file_path and os.path.exists(file_path):
                subprocess.Popen(["explorer", "/select,", os.path.normpath(file_path)])
                return {"ok": True}
        except Exception:
            pass
        return {"ok": False}

    def set_window_theme(self, theme: str) -> dict[str, bool]:
        if self._window is not None:
            apply_windows_titlebar_theme(self._window, theme)
            return {"ok": True}
        return {"ok": False}

    def svn_get_file_history(self, file_path: str, limit: int = 100) -> dict[str, Any]:
        return self._svn.get_file_history(file_path, limit=limit)

    def svn_cat_revision(self, file_path: str, revision: int | str) -> dict[str, Any]:
        return self._svn.cat_revision(file_path, revision)

    def svn_prefetch_revisions(
        self, file_path: str, revisions: list[int | str]
    ) -> dict[str, Any]:
        return self._svn.prefetch_revisions(file_path, revisions)

    def check_for_update(self) -> dict[str, Any] | None:
        return self._updater.check_for_update()

    def start_update(self) -> dict[str, Any]:
        def exit_for_update() -> None:
            threading.Timer(0.4, os._exit, args=(0,)).start()
            try:
                if self._window is not None:
                    self._window.destroy()
            except Exception:
                os._exit(0)

        return self._updater.start_update(on_ready_to_exit=exit_for_update)

    def get_update_status(self) -> dict[str, Any]:
        return self._updater.get_status()

    def open_url(self, url: str) -> dict[str, bool]:
        try:
            if url and (url.startswith("https://") or url.startswith("http://")):
                webbrowser.open(url)
                return {"ok": True}
        except Exception:
            pass
        return {"ok": False}


def main() -> None:
    # Enable crisp per-monitor HiDPI rendering on Windows
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            pass

    base_dir = get_base_dir()
    html_file = base_dir / "dist" / "index.html"
    icon_file = base_dir / "desktop" / "tmerge.ico"

    if not html_file.exists():
        raise FileNotFoundError(f"Missing frontend bundle: {html_file}")

    api = DesktopApi()
    window = webview.create_window(
        title="tMerge",
        url=str(html_file),
        js_api=api,
        width=1360,
        height=860,
        min_size=(960, 620),
        background_color="#0B0C0E",
        text_select=True,
    )
    api.attach_window(window)

    def on_shown() -> None:
        apply_windows_titlebar_theme(window, "dark")

    window.events.shown += on_shown

    icon_arg = str(icon_file) if icon_file.exists() else None
    webview.start(gui="edgechromium", http_server=True, icon=icon_arg, debug=False)


if __name__ == "__main__":
    main()
