import base64
import json
from http.client import HTTPException
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Callable

APP_VERSION = "0.2.4"
GITHUB_REPO = "torge0414/tMerge"
LATEST_RELEASE_API = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
EXPECTED_ASSET_NAME = "tMerge.exe"


def parse_version(tag: str) -> tuple[int, ...]:
    cleaned = tag.strip().lstrip("vV")
    # Drop pre-release/build suffix for numeric comparison (e.g. 0.2.1-beta -> 0.2.1)
    core = re.split(r"[-+]", cleaned, maxsplit=1)[0]
    parts = [int(p) for p in re.findall(r"\d+", core)]
    return tuple(parts) if parts else (0,)


def is_newer_version(remote_tag: str, current_version: str = APP_VERSION) -> bool:
    r = parse_version(remote_tag)
    c = parse_version(current_version)
    length = max(len(r), len(c))
    r_pad = r + (0,) * (length - len(r))
    c_pad = c + (0,) * (length - len(c))
    return r_pad > c_pad


def _clean_pyinstaller_env() -> dict[str, str]:
    """Strip PyInstaller bootstrap env vars so the relaunched exe unpacks its own fresh bundle."""
    env = os.environ.copy()
    for key in list(env.keys()):
        if key.startswith(("_PYI_", "_MEIPASS")):
            env.pop(key, None)
    return env


def _build_windows_replace_script(
    target_exe: str,
    staged_exe: str,
    child_pid: int,
    parent_pid: int | None,
) -> str:
    def ps_quote(s: str) -> str:
        return "'" + s.replace("'", "''") + "'"

    target_dir = os.path.dirname(target_exe)
    pids = [child_pid]
    if parent_pid and parent_pid != child_pid:
        pids.append(parent_pid)
    pids_literal = ",".join(str(p) for p in pids)

    return "\n".join(
        [
            "$ErrorActionPreference = 'SilentlyContinue'",
            f"$target = {ps_quote(target_exe)}",
            f"$staged = {ps_quote(staged_exe)}",
            f"$workdir = {ps_quote(target_dir)}",
            f"foreach ($p in @({pids_literal})) {{",
            "  try { Wait-Process -Id $p -Timeout 15 -ErrorAction SilentlyContinue } catch {}",
            "}",
            "$replaced = $false",
            "for ($i = 0; $i -lt 40; $i++) {",
            "  try {",
            "    if (Test-Path -LiteralPath $staged) {",
            "      Move-Item -LiteralPath $staged -Destination $target -Force -ErrorAction Stop",
            "      $replaced = $true",
            "      break",
            "    }",
            "  } catch {",
            "    Start-Sleep -Milliseconds 250",
            "  }",
            "}",
            "if (-not $replaced -and (Test-Path -LiteralPath $staged)) {",
            "  try {",
            "    Copy-Item -LiteralPath $staged -Destination $target -Force -ErrorAction Stop",
            "    Remove-Item -LiteralPath $staged -Force -ErrorAction SilentlyContinue",
            "    $replaced = $true",
            "  } catch {}",
            "}",
            "if ($replaced) {",
            "  Start-Process -FilePath $target -WorkingDirectory $workdir",
            "}",
        ]
    )


def _get_bootloader_parent_pid() -> int | None:
    """For PyInstaller --onefile, find parent PID if it is also the same tMerge.exe image."""
    if sys.platform != "win32" or not getattr(sys, "frozen", False):
        return None
    try:
        ppid = os.getppid()
        if not ppid or ppid == os.getpid():
            return None
        # Only wait on parent if it is the same executable (PyInstaller bootloader)
        exe_name = os.path.basename(sys.executable).lower()
        out = subprocess.check_output(
            ["tasklist", "/FI", f"PID eq {ppid}", "/FO", "CSV", "/NH"],
            creationflags=subprocess.CREATE_NO_WINDOW,  # type: ignore[attr-defined]
            timeout=5,
        )
        text = out.decode("utf-8", errors="ignore").lower()
        if exe_name in text:
            return ppid
    except Exception:
        pass
    return None


class AppUpdater:
    def __init__(
        self,
        current_version: str = APP_VERSION,
        api_url: str = LATEST_RELEASE_API,
    ) -> None:
        self._current_version = current_version
        self._api_url = api_url
        self._lock = threading.Lock()
        self._check_lock = threading.Lock()
        self._expires_at = 0.0
        self._latest: dict[str, Any] | None = None
        self._state: dict[str, Any] = {
            "status": "idle",  # idle | downloading | installing | done_dev | error
            "downloaded": 0,
            "total": 0,
            "percent": 0,
            "version": "",
            "error": "",
            "devPath": "",
        }
        self._downloading = False

    def precheck_async(self) -> None:
        threading.Thread(
            target=self.check_for_update,
            daemon=True,
            name="tmerge-update-precheck",
        ).start()

    def check_for_update(self) -> dict[str, Any] | None:
        # Share the startup request with WebView. Do not cache failed requests.
        with self._check_lock:
            if self._latest is not None and time.monotonic() < self._expires_at:
                return dict(self._latest)
            try:
                info = self._fetch_release()
            except (OSError, HTTPException, ValueError, TypeError, OverflowError):
                return None
            if info is not None:
                with self._lock:
                    self._latest = info
                    self._expires_at = time.monotonic() + 60
            return info

    def _fetch_release(self) -> dict[str, Any] | None:
        req = urllib.request.Request(
            self._api_url,
            headers={
                "Accept": "application/vnd.github+json",
                "User-Agent": f"tMerge/{self._current_version}",
            },
        )
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.load(resp)
        if not isinstance(data, dict) or not data.get("tag_name"):
            return None
        tag = str(data["tag_name"]).strip()
        if data.get("draft") or data.get("prerelease") or not is_newer_version(tag, self._current_version):
            return {"hasUpdate": False, "currentVersion": self._current_version}

        for asset in data.get("assets") or []:
            if not isinstance(asset, dict) or str(asset.get("name")).lower() != EXPECTED_ASSET_NAME.lower():
                continue
            if not asset.get("browser_download_url") or asset.get("state", "uploaded") != "uploaded":
                continue
            return {
                "hasUpdate": True,
                "currentVersion": self._current_version,
                "latestVersion": tag,
                "downloadUrl": asset["browser_download_url"],
                "assetSize": int(asset.get("size") or 0),
                "releaseUrl": str(data.get("html_url") or f"https://github.com/{GITHUB_REPO}/releases"),
                "notes": str(data.get("body") or ""),
            }
        # GitHub may publish the tag before the executable finishes uploading.
        return None

    def get_status(self) -> dict[str, Any]:
        with self._lock:
            return dict(self._state)

    def start_update(self, on_ready_to_exit: Callable[[], None] | None = None) -> dict[str, Any]:
        with self._lock:
            if self._downloading:
                return {"ok": True, "alreadyRunning": True}
            latest = dict(self._latest) if self._latest else None

        if not latest or not latest.get("downloadUrl"):
            latest = self.check_for_update()
            if latest is None:
                return {"ok": False, "error": "暂时无法获取更新，请稍后重试"}
            if not latest.get("hasUpdate"):
                return {"ok": False, "error": "当前已是最新版本"}

        with self._lock:
            self._downloading = True
            self._state = {
                "status": "downloading",
                "downloaded": 0,
                "total": int(latest.get("assetSize") or 0),
                "percent": 0,
                "version": str(latest.get("latestVersion") or ""),
                "error": "",
                "devPath": "",
            }

        thread = threading.Thread(
            target=self._download_and_apply,
            args=(latest, on_ready_to_exit),
            daemon=True,
            name="tmerge-updater",
        )
        thread.start()
        return {"ok": True}

    def _set_error(self, message: str) -> None:
        with self._lock:
            self._downloading = False
            self._state["status"] = "error"
            self._state["error"] = message

    def _choose_staging_path(self, version: str) -> Path:
        safe_ver = re.sub(r"[^A-Za-z0-9._-]", "_", version) or "latest"
        if getattr(sys, "frozen", False):
            target_dir = Path(sys.executable).resolve().parent
            candidate = target_dir / f"tMerge.{safe_ver}.download.tmp"
            try:
                candidate.write_bytes(b"")
                candidate.unlink(missing_ok=True)
                return candidate
            except Exception:
                pass
        temp_dir = Path(tempfile.gettempdir()) / "tMerge-update"
        temp_dir.mkdir(parents=True, exist_ok=True)
        return temp_dir / f"tMerge-{safe_ver}.exe"

    def _download_and_apply(
        self,
        latest: dict[str, Any],
        on_ready_to_exit: Callable[[], None] | None,
    ) -> None:
        url = str(latest["downloadUrl"])
        version = str(latest.get("latestVersion") or "")
        expected_size = int(latest.get("assetSize") or 0)
        staged = self._choose_staging_path(version)

        req = urllib.request.Request(
            url,
            headers={
                "User-Agent": f"tMerge/{self._current_version}",
                "Accept": "application/octet-stream",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                header_len = resp.headers.get("Content-Length")
                total = int(header_len) if header_len and header_len.isdigit() else expected_size
                with self._lock:
                    self._state["total"] = total

                downloaded = 0
                first_chunk = b""
                with open(staged, "wb") as out:
                    while True:
                        chunk = resp.read(65536)
                        if not chunk:
                            break
                        if not first_chunk:
                            first_chunk = chunk[:2]
                        out.write(chunk)
                        downloaded += len(chunk)
                        pct = (
                            min(99, int(downloaded * 100 / total))
                            if total > 0
                            else 0
                        )
                        with self._lock:
                            self._state["downloaded"] = downloaded
                            self._state["total"] = total
                            self._state["percent"] = pct

            # Validate downloaded executable before replacing anything
            if len(first_chunk) < 2 or first_chunk != b"MZ":
                staged.unlink(missing_ok=True)
                self._set_error("下载的文件不是有效的 Windows 可执行程序")
                return
            if total > 0 and downloaded != total:
                staged.unlink(missing_ok=True)
                self._set_error("下载不完整，请重试")
                return
            if downloaded < 1024 * 1024:
                staged.unlink(missing_ok=True)
                self._set_error("下载文件体积异常，已取消更新")
                return
        except Exception as exc:
            try:
                staged.unlink(missing_ok=True)
            except Exception:
                pass
            self._set_error(f"下载失败：{exc}")
            return

        with self._lock:
            self._state["percent"] = 100
            self._state["downloaded"] = max(self._state["downloaded"], self._state["total"])

        if not getattr(sys, "frozen", False) or sys.platform != "win32":
            with self._lock:
                self._downloading = False
                self._state["status"] = "done_dev"
                self._state["devPath"] = str(staged)
            return

        with self._lock:
            self._state["status"] = "installing"

        try:
            target_exe = os.path.abspath(sys.executable)
            script = _build_windows_replace_script(
                target_exe=target_exe,
                staged_exe=str(staged),
                child_pid=os.getpid(),
                parent_pid=_get_bootloader_parent_pid(),
            )
            encoded = base64.b64encode(script.encode("utf-16le")).decode("ascii")
            flags = (
                subprocess.CREATE_NO_WINDOW  # type: ignore[attr-defined]
                | subprocess.DETACHED_PROCESS  # type: ignore[attr-defined]
                | subprocess.CREATE_NEW_PROCESS_GROUP  # type: ignore[attr-defined]
            )
            subprocess.Popen(
                [
                    "powershell.exe",
                    "-NoProfile",
                    "-NonInteractive",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-WindowStyle",
                    "Hidden",
                    "-EncodedCommand",
                    encoded,
                ],
                close_fds=True,
                creationflags=flags,
                env=_clean_pyinstaller_env(),
            )
        except Exception as exc:
            self._set_error(f"启动更新程序失败：{exc}")
            return

        if on_ready_to_exit:
            threading.Timer(0.25, on_ready_to_exit).start()
