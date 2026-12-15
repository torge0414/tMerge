import base64
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import xml.etree.ElementTree as ET
from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any


def find_svn_executable() -> str | None:
    found = shutil.which("svn")
    if found:
        return found
    if sys.platform == "win32":
        candidates = [
            r"C:\Program Files\TortoiseSVN\bin\svn.exe",
            r"C:\Program Files (x86)\TortoiseSVN\bin\svn.exe",
            os.path.join(os.environ.get("ProgramFiles", ""), "Subversion", "bin", "svn.exe"),
            os.path.join(os.environ.get("ProgramFiles(x86)", ""), "Subversion", "bin", "svn.exe"),
        ]
        for path in candidates:
            if path and os.path.isfile(path):
                return path
    return None


def _get_disk_cache_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or tempfile.gettempdir()
    return Path(base) / "tMerge" / "svn-cache"


def _run_svn(svn_exe: str, args: list[str], timeout: int = 30) -> subprocess.CompletedProcess[bytes]:
    kwargs: dict[str, Any] = {
        "stdout": subprocess.PIPE,
        "stderr": subprocess.PIPE,
        "timeout": timeout,
    }
    if sys.platform == "win32":
        kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW  # type: ignore[attr-defined]
    return subprocess.run([svn_exe, "--non-interactive", *args], **kwargs)


def _decode_err(raw: bytes) -> str:
    for enc in ("utf-8", "gb18030", "latin-1"):
        try:
            return raw.decode(enc).strip()
        except Exception:
            continue
    return ""


class SvnService:
    """Thread-safe SVN wrapper with parallel prefetch + memory & persistent disk revision cache."""

    MAX_MEM_ENTRIES = 180
    MAX_DISK_FILES = 500
    MAX_DISK_BYTES = 256 * 1024 * 1024  # 256 MB

    def __init__(self, cache_dir: Path | None = None) -> None:
        self._svn_exe: str | None = find_svn_executable()
        self._cache_dir: Path = cache_dir or _get_disk_cache_dir()
        self._cache_lock = threading.Lock()
        self._cat_cache: OrderedDict[tuple[str, str], bytes] = OrderedDict()
        self._inflight_locks: dict[tuple[str, str], threading.Lock] = {}
        # Maps normalized local path -> (repo_uuid, file_url) for immutable disk cache keys
        self._file_identity: dict[str, tuple[str, str]] = {}
        self._prefetch_pool = ThreadPoolExecutor(max_workers=6, thread_name_prefix="svn-prefetch")
        self._disk_writes_since_prune = 0

    def _get_svn(self) -> str | None:
        if not self._svn_exe or not os.path.isfile(self._svn_exe):
            self._svn_exe = find_svn_executable()
        return self._svn_exe

    def _get_entry_lock(self, key: tuple[str, str]) -> threading.Lock:
        with self._cache_lock:
            lock = self._inflight_locks.get(key)
            if lock is None:
                lock = threading.Lock()
                self._inflight_locks[key] = lock
            return lock

    def _disk_path_for(self, norm_path: str, rev_str: str) -> Path | None:
        if rev_str == "BASE":
            return None
        with self._cache_lock:
            ident = self._file_identity.get(norm_path.lower())
        if not ident or not ident[0] or not ident[1]:
            return None
        digest = hashlib.sha256(f"{ident[0]}\0{ident[1]}\0{rev_str}".encode("utf-8")).hexdigest()
        return self._cache_dir / f"{digest}.bin"

    def _read_disk_cache(self, path: Path | None) -> bytes | None:
        if path is None:
            return None
        try:
            if path.is_file():
                data = path.read_bytes()
                try:
                    os.utime(path, None)
                except Exception:
                    pass
                return data
        except Exception:
            pass
        return None

    def _write_disk_cache(self, path: Path | None, data: bytes) -> None:
        if path is None:
            return
        try:
            self._cache_dir.mkdir(parents=True, exist_ok=True)
            tmp_path = path.with_suffix(f".{threading.get_ident()}.tmp")
            tmp_path.write_bytes(data)
            os.replace(tmp_path, path)
            self._disk_writes_since_prune += 1
            if self._disk_writes_since_prune >= 25:
                self._disk_writes_since_prune = 0
                self._prune_disk_cache()
        except Exception:
            pass

    def _prune_disk_cache(self) -> None:
        try:
            if not self._cache_dir.is_dir():
                return
            entries: list[tuple[float, int, Path]] = []
            total_bytes = 0
            for item in self._cache_dir.iterdir():
                if not item.is_file() or not item.name.endswith(".bin"):
                    continue
                try:
                    st = item.stat()
                    entries.append((st.st_mtime, st.st_size, item))
                    total_bytes += st.st_size
                except Exception:
                    continue
            if len(entries) <= self.MAX_DISK_FILES and total_bytes <= self.MAX_DISK_BYTES:
                return
            entries.sort(key=lambda x: x[0])  # oldest first
            count = len(entries)
            for _, size, item in entries:
                if count <= self.MAX_DISK_FILES and total_bytes <= self.MAX_DISK_BYTES:
                    break
                try:
                    item.unlink(missing_ok=True)
                    count -= 1
                    total_bytes -= size
                except Exception:
                    continue
        except Exception:
            pass

    def get_file_history(self, file_path: str, limit: int = 100) -> dict[str, Any]:
        svn_exe = self._get_svn()
        if not svn_exe or not file_path or not os.path.isfile(file_path):
            return {"available": False}

        norm_path = os.path.normpath(os.path.abspath(file_path))
        with self._cache_lock:
            self._cat_cache.pop((norm_path.lower(), "BASE"), None)
        peg_target = f"{norm_path}@"
        safe_limit = max(1, min(int(limit or 100), 200))

        # Run svn info + svn status in parallel (both are local working-copy reads)
        def run_info() -> subprocess.CompletedProcess[bytes] | None:
            try:
                return _run_svn(svn_exe, ["info", "--xml", peg_target], timeout=15)
            except Exception:
                return None

        def run_status() -> subprocess.CompletedProcess[bytes] | None:
            try:
                return _run_svn(svn_exe, ["status", "--xml", peg_target], timeout=15)
            except Exception:
                return None

        fut_info = self._prefetch_pool.submit(run_info)
        fut_status = self._prefetch_pool.submit(run_status)
        info_proc = fut_info.result()
        st_proc = fut_status.result()

        if info_proc is None or info_proc.returncode != 0:
            return {"available": False}

        try:
            info_root = ET.fromstring(info_proc.stdout)
            entry = info_root.find("entry")
            if entry is None:
                return {"available": False}
            working_rev = int(entry.attrib.get("revision", "0") or "0")
            commit_el = entry.find("commit")
            last_changed_rev = (
                int(commit_el.attrib.get("revision", "0") or "0")
                if commit_el is not None
                else None
            )
            schedule = (entry.findtext("wc-info/schedule") or "normal").strip().lower()
            repo_uuid = (entry.findtext("repository/uuid") or "").strip()
            file_url = (entry.findtext("url") or "").strip()
            if repo_uuid and file_url:
                with self._cache_lock:
                    self._file_identity[norm_path.lower()] = (repo_uuid, file_url)
        except Exception:
            return {"available": False}

        locally_modified = schedule in ("add", "replace", "delete")
        try:
            if st_proc is not None and st_proc.returncode == 0:
                st_root = ET.fromstring(st_proc.stdout)
                wc_st = st_root.find(".//wc-status")
                if wc_st is not None:
                    item = (wc_st.attrib.get("item") or "").strip().lower()
                    if item in ("unversioned", "ignored"):
                        return {"available": False}
                    if item in ("modified", "added", "replaced", "merged", "conflicted"):
                        locally_modified = True
        except Exception:
            pass

        revisions: list[dict[str, Any]] = []
        log_error: str | None = None

        if schedule != "add" and last_changed_rev is not None:
            try:
                log_proc = _run_svn(
                    svn_exe,
                    ["log", "--xml", "-l", str(safe_limit), "-r", "BASE:1", peg_target],
                    timeout=30,
                )
                if log_proc.returncode == 0:
                    log_root = ET.fromstring(log_proc.stdout)
                    for log_entry in log_root.findall("logentry"):
                        rev_raw = log_entry.attrib.get("revision")
                        if not rev_raw:
                            continue
                        revisions.append(
                            {
                                "revision": int(rev_raw),
                                "author": (log_entry.findtext("author") or "").strip(),
                                "date": (log_entry.findtext("date") or "").strip(),
                                "message": (log_entry.findtext("msg") or "").strip(),
                            }
                        )
                else:
                    log_error = _decode_err(log_proc.stderr) or "svn log 执行失败"
            except subprocess.TimeoutExpired:
                log_error = "svn log 超时"
            except Exception as exc:
                log_error = str(exc)

        return {
            "available": True,
            "filePath": norm_path,
            "baseRevision": working_rev,
            "lastChangedRevision": last_changed_rev,
            "locallyModified": locally_modified,
            "limit": safe_limit,
            "revisions": revisions,
            "logError": log_error,
        }

    def _fetch_revision_bytes(self, norm_path: str, rev_str: str) -> tuple[bytes | None, bool, str]:
        """Returns (bytes_or_none, not_found, error_msg). Thread-safe with memory + disk cache."""
        svn_exe = self._get_svn()
        if not svn_exe or not os.path.isfile(norm_path):
            return None, False, "SVN 不可用或文件不存在"

        cache_key = (norm_path.lower(), rev_str)

        with self._cache_lock:
            cached = self._cat_cache.get(cache_key)
            if cached is not None:
                self._cat_cache.move_to_end(cache_key)
                return cached, False, ""

        entry_lock = self._get_entry_lock(cache_key)
        with entry_lock:
            with self._cache_lock:
                cached = self._cat_cache.get(cache_key)
                if cached is not None:
                    self._cat_cache.move_to_end(cache_key)
                    return cached, False, ""

            disk_path = self._disk_path_for(norm_path, rev_str)
            disk_data = self._read_disk_cache(disk_path)
            if disk_data is not None:
                with self._cache_lock:
                    self._cat_cache[cache_key] = disk_data
                    self._cat_cache.move_to_end(cache_key)
                    while len(self._cat_cache) > self.MAX_MEM_ENTRIES:
                        self._cat_cache.popitem(last=False)
                return disk_data, False, ""

            peg_target = f"{norm_path}@BASE"
            try:
                proc = _run_svn(svn_exe, ["cat", "-r", rev_str, peg_target], timeout=30)
            except subprocess.TimeoutExpired:
                return None, False, f"拉取 r{rev_str} 超时"
            except Exception as exc:
                return None, False, str(exc)

            if proc.returncode != 0:
                err_msg = _decode_err(proc.stderr)
                not_found = any(
                    code in err_msg for code in ("E160013", "E195012", "E200009", "not found")
                )
                return None, not_found, err_msg or f"svn cat -r {rev_str} 失败"

            data = proc.stdout
            with self._cache_lock:
                self._cat_cache[cache_key] = data
                self._cat_cache.move_to_end(cache_key)
                while len(self._cat_cache) > self.MAX_MEM_ENTRIES:
                    self._cat_cache.popitem(last=False)
            self._write_disk_cache(disk_path, data)
            return data, False, ""

    def cat_revision(self, file_path: str, revision: int | str) -> dict[str, Any]:
        if not file_path or not os.path.isfile(file_path):
            return {"ok": False, "error": "文件不存在"}
        norm_path = os.path.normpath(os.path.abspath(file_path))
        rev_str = "BASE" if str(revision).upper() == "BASE" else str(int(revision))
        data, not_found, err = self._fetch_revision_bytes(norm_path, rev_str)
        if data is None:
            return {"ok": False, "notFound": not_found, "error": err}
        return {"ok": True, "base64": base64.b64encode(data).decode("ascii")}

    def prefetch_revisions(self, file_path: str, revisions: list[int | str]) -> dict[str, Any]:
        """Fire-and-forget parallel warm-up of selected revisions into memory & disk cache."""
        if not file_path or not os.path.isfile(file_path) or not revisions:
            return {"ok": False, "scheduled": 0}
        norm_path = os.path.normpath(os.path.abspath(file_path))
        seen: set[str] = set()
        scheduled = 0
        for rev in revisions[:16]:
            try:
                rev_str = "BASE" if str(rev).upper() == "BASE" else str(int(rev))
            except Exception:
                continue
            if rev_str in seen:
                continue
            seen.add(rev_str)
            self._prefetch_pool.submit(self._fetch_revision_bytes, norm_path, rev_str)
            scheduled += 1
        return {"ok": True, "scheduled": scheduled}
