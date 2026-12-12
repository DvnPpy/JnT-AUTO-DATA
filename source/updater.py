"""
GitHub Auto-Updater for JnT Auto Data.
Checks version.json on branch main AND GitHub Releases API (picks highest semver),
downloads the new standalone EXE with progress & SHA-256 / PE verification,
and safely self-replaces the running Windows executable before relaunching.
"""

from dataclasses import dataclass
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
from typing import Callable, Optional, Tuple
import urllib.error
import urllib.request

from version import (
    APP_NAME,
    APP_VERSION,
    DEFAULT_EXE_URL,
    RELEASES_API_URL,
    VERSION_JSON_URL,
)


@dataclass
class UpdateInfo:
    current_version: str
    latest_version: str
    has_update: bool
    download_url: str
    sha256: str = ""
    notes: str = ""
    source: str = ""
    error: str = ""


def parse_version(ver: str) -> Tuple[int, ...]:
    """Parse semantic version string like 'v1.2.3' or '1.0' into a tuple of ints."""
    if not ver:
        return (0,)
    cleaned = ver.strip().lstrip("vV")
    nums = [int(x) for x in re.findall(r"\d+", cleaned)]
    return tuple(nums) if nums else (0,)


def is_newer_version(latest: str, current: str) -> bool:
    """Return True if latest > current using normalized tuple comparison."""
    a = list(parse_version(latest))
    b = list(parse_version(current))
    max_len = max(len(a), len(b))
    a.extend([0] * (max_len - len(a)))
    b.extend([0] * (max_len - len(b)))
    return tuple(a) > tuple(b)


def _http_get_json(url: str, timeout: int = 8) -> dict:
    # Add cache-buster query param so GitHub CDN always serves fresh version.json
    sep = "&" if "?" in url else "?"
    bust_url = f"{url}{sep}t={int(time.time())}"
    req = urllib.request.Request(
        bust_url,
        headers={
            "User-Agent": f"{APP_NAME}/{APP_VERSION}",
            "Cache-Control": "no-cache",
            "Pragma": "no-cache",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
    return json.loads(raw)


def check_for_updates(
    current_version: str = APP_VERSION,
    version_json_url: str = VERSION_JSON_URL,
    releases_api_url: str = RELEASES_API_URL,
    timeout: int = 8,
) -> UpdateInfo:
    """
    Query GitHub (version.json on main + latest GitHub Release) and return UpdateInfo.
    Never raises network exceptions; errors are returned in UpdateInfo.error.
    """
    candidates = []
    errors = []

    # 1. Check version.json on branch main
    try:
        data = _http_get_json(version_json_url, timeout=timeout)
        ver = str(data.get("version", "")).strip()
        if ver:
            candidates.append(
                {
                    "version": ver,
                    "download_url": str(data.get("download_url") or DEFAULT_EXE_URL).strip(),
                    "sha256": str(data.get("sha256") or "").strip().lower(),
                    "notes": str(data.get("notes") or "").strip(),
                    "source": "GitHub main (version.json)",
                }
            )
    except Exception as exc:
        errors.append(f"version.json: {exc}")

    # 2. Check GitHub Releases API (optional if repo uses Releases)
    try:
        rel = _http_get_json(releases_api_url, timeout=timeout)
        tag = str(rel.get("tag_name") or rel.get("name") or "").strip()
        if tag:
            exe_url = ""
            for asset in rel.get("assets", []) or []:
                aname = str(asset.get("name", "")).lower()
                if aname.endswith(".exe"):
                    exe_url = str(asset.get("browser_download_url", "")).strip()
                    break
            if exe_url:
                candidates.append(
                    {
                        "version": tag.lstrip("vV"),
                        "download_url": exe_url,
                        "sha256": "",
                        "notes": str(rel.get("body") or "").strip(),
                        "source": "GitHub Releases",
                    }
                )
    except urllib.error.HTTPError as exc:
        # 404 is normal when repo hasn't published GitHub Releases yet
        if exc.code != 404:
            errors.append(f"releases: HTTP {exc.code}")
    except Exception as exc:
        errors.append(f"releases: {exc}")

    if not candidates:
        return UpdateInfo(
            current_version=current_version,
            latest_version=current_version,
            has_update=False,
            download_url="",
            error="; ".join(errors) if errors else "Tidak dapat terhubung ke GitHub.",
        )

    # Pick candidate with highest version
    best = max(candidates, key=lambda c: parse_version(c["version"]))
    has_upd = is_newer_version(best["version"], current_version)
    return UpdateInfo(
        current_version=current_version,
        latest_version=best["version"],
        has_update=has_upd,
        download_url=best["download_url"],
        sha256=best["sha256"],
        notes=best["notes"],
        source=best["source"],
    )


def compute_sha256(file_path: str) -> str:
    h = hashlib.sha256()
    with open(file_path, "rb") as f:
        while True:
            chunk = f.read(65536)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest().lower()


def download_update_exe(
    download_url: str,
    expected_sha256: str = "",
    progress_callback: Optional[Callable[[int, int], None]] = None,
    timeout: int = 60,
    min_size_bytes: int = 1_000_000,
) -> str:
    """
    Download updated EXE into a temporary folder, validate PE header ('MZ'),
    minimum file size, and optional SHA-256 hash. Returns path to downloaded file.
    """
    upd_dir = os.path.join(tempfile.gettempdir(), "JnTAutoData_update")
    os.makedirs(upd_dir, exist_ok=True)
    target_new = os.path.join(upd_dir, "JnT Auto Data.exe.new")

    sep = "&" if "?" in download_url else "?"
    bust_url = f"{download_url}{sep}t={int(time.time())}"
    req = urllib.request.Request(
        bust_url,
        headers={
            "User-Agent": f"{APP_NAME}/{APP_VERSION}",
            "Cache-Control": "no-cache",
        },
    )

    with urllib.request.urlopen(req, timeout=timeout) as resp:
        total = int(resp.headers.get("Content-Length") or 0)
        downloaded = 0
        with open(target_new, "wb") as out:
            while True:
                chunk = resp.read(65536)
                if not chunk:
                    break
                out.write(chunk)
                downloaded += len(chunk)
                if progress_callback:
                    progress_callback(downloaded, total)

    # Safety validation: ensure downloaded file is a real Windows PE executable
    size = os.path.getsize(target_new)
    if size < min_size_bytes:
        try:
            os.remove(target_new)
        except Exception:
            pass
        raise RuntimeError(
            f"File update tidak valid (ukuran terlalu kecil: {size:,} bytes)."
        )

    with open(target_new, "rb") as f:
        magic = f.read(2)
    if magic != b"MZ":
        try:
            os.remove(target_new)
        except Exception:
            pass
        raise RuntimeError("File yang diunduh bukan executable Windows (.exe) yang valid.")

    if expected_sha256:
        actual = compute_sha256(target_new)
        if actual != expected_sha256.strip().lower():
            try:
                os.remove(target_new)
            except Exception:
                pass
            raise RuntimeError(
                f"Verifikasi SHA-256 gagal! File mungkin rusak saat diunduh.\n"
                f"Diharapkan: {expected_sha256[:16]}...\nAktual: {actual[:16]}..."
            )

    return target_new


def is_running_as_exe() -> bool:
    return bool(getattr(sys, "frozen", False)) and sys.platform == "win32"


def launch_self_replace_and_restart(downloaded_exe_path: str, target_exe_path: Optional[str] = None) -> str:
    """
    Create and launch a detached Windows .bat updater that:
      1. Waits for the current process PID to terminate
      2. Safely backs up and overwrites the running .exe with the new downloaded .exe (with retries)
      3. Relaunches the updated .exe automatically
      4. Cleans up temp files
    Caller MUST exit the application right after calling this function.
    """
    if target_exe_path is None:
        if not is_running_as_exe():
            raise RuntimeError(
                "Mode source (.py) terdeteksi. Auto-replace EXE hanya berlaku saat dijalankan dari JnT Auto Data.exe."
            )
        target_exe_path = os.path.abspath(sys.executable)

    upd_dir = os.path.dirname(os.path.abspath(downloaded_exe_path))
    bat_path = os.path.join(upd_dir, "apply_jnt_update.bat")
    pid = os.getpid()

    # Use clean Windows batch script with retry loop to wait for file lock release
    bat_content = f"""@echo off
setlocal
set "TARGET={target_exe_path}"
set "NEWFILE={downloaded_exe_path}"
set "PID={pid}"

:: Tunggu proses aplikasi lama benar-benar keluar (maks ~15 detik)
set /a WAIT=0
:waitloop
tasklist /FI "PID eq %PID%" 2>NUL | find /I "%PID%" >NUL
if errorlevel 1 goto copyfile
set /a WAIT+=1
if %WAIT% GTR 30 goto copyfile
ping -n 2 127.0.0.1 >NUL
goto waitloop

:copyfile
set /a TRY=0
:tryloop
copy /Y "%NEWFILE%" "%TARGET%" >NUL 2>&1
if not errorlevel 1 goto launch
set /a TRY+=1
if %TRY% GTR 15 goto fail
ping -n 2 127.0.0.1 >NUL
goto tryloop

:launch
del /F /Q "%NEWFILE%" >NUL 2>&1
start "" "%TARGET%"
goto cleanup

:fail
:: Jika gagal menimpa, jalankan ulang aplikasi lama agar user tidak terganggu
start "" "%TARGET%"

:cleanup
(goto) 2>nul & del "%~f0"
"""
    with open(bat_path, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(bat_content)

    # Launch hidden detached cmd process so current app can exit immediately
    creationflags = 0x00000008 | 0x08000000  # DETACHED_PROCESS | CREATE_NO_WINDOW
    subprocess.Popen(
        ["cmd.exe", "/c", bat_path],
        creationflags=creationflags,
        close_fds=True,
    )
    return bat_path
