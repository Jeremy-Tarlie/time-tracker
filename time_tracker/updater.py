"""Auto-update via GitHub Releases (binaires frozen uniquement)."""

from __future__ import annotations

import json
import os
import platform
import re
import shlex
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
from collections.abc import Callable, Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import PureWindowsPath
from typing import Literal, NoReturn, cast
from urllib.parse import urlparse
from urllib.response import addinfourl

from time_tracker.constants import (
    APP_VERSION,
    GITHUB_API_LATEST,
    GITHUB_REPO,
    UPDATE_ASSET_LINUX,
    UPDATE_ASSET_MACOS_ARM64,
    UPDATE_ASSET_WINDOWS,
    UPDATE_CHECK_TIMEOUT_S,
    UPDATE_DOWNLOAD_TIMEOUT_S,
    UPDATE_MAX_DOWNLOAD_BYTES,
)
from time_tracker.logging_setup import get_logger
from time_tracker.paths import get_running_exe, is_frozen

DownloadProgressCallback = Callable[[int, int | None], None]
ApplyDecision = Literal["apply_now", "ask_user"]
UpdateCheckStatus = Literal["available", "up_to_date", "error", "unsupported"]

_VERSION_RE = re.compile(r"^v?(\d+(?:\.\d+)*)$", re.IGNORECASE)
# GitHub redirige les assets vers objects.* (ancien) ou release-assets.* (actuel).
_ALLOWED_DOWNLOAD_HOSTS = frozenset(
    {
        "github.com",
        "objects.githubusercontent.com",
        "release-assets.githubusercontent.com",
    }
)
_RELEASE_DOWNLOAD_PREFIX = f"/{GITHUB_REPO}/releases/download/"


@dataclass(frozen=True)
class ReleaseAsset:
    name: str
    download_url: str


@dataclass(frozen=True)
class ReleaseInfo:
    tag: str
    assets: tuple[ReleaseAsset, ...]


@dataclass(frozen=True)
class UpdateAvailability:
    current_version: str
    remote_version: str
    download_url: str
    asset_name: str


@dataclass(frozen=True)
class UpdateCheckResult:
    status: UpdateCheckStatus
    availability: UpdateAvailability | None = None


class _NoRedirectHandler(urllib.request.HTTPRedirectHandler):
    def redirect_request(
        self,
        req: urllib.request.Request,
        fp: object,
        code: int,
        msg: str,
        headers: object,
        newurl: str,
    ) -> urllib.request.Request | None:
        return None


def parse_version(raw: str) -> tuple[int, ...]:
    text = raw.strip()
    match = _VERSION_RE.fullmatch(text)
    if match is None:
        raise ValueError(f"Version invalide: {raw!r}")
    return tuple(int(part) for part in match.group(1).split("."))


def is_newer(remote: str, current: str) -> bool:
    remote_parts = parse_version(remote)
    current_parts = parse_version(current)
    length = max(len(remote_parts), len(current_parts))
    remote_padded = remote_parts + (0,) * (length - len(remote_parts))
    current_padded = current_parts + (0,) * (length - len(current_parts))
    return remote_padded > current_padded


def asset_name_for_platform(system: str, machine: str) -> str | None:
    sys_name = system.lower()
    mach = machine.lower()
    if sys_name == "windows" or sys_name.startswith("win"):
        return UPDATE_ASSET_WINDOWS
    if sys_name == "linux":
        return UPDATE_ASSET_LINUX
    if sys_name == "darwin":
        if mach in {"arm64", "aarch64"}:
            return UPDATE_ASSET_MACOS_ARM64
        return None
    return None


def decide_apply_prompt(*, tracking: bool, writing: bool) -> ApplyDecision:
    if tracking or writing:
        return "ask_user"
    return "apply_now"


def _user_agent() -> str:
    return f"TimeTracker/{APP_VERSION}"


def _is_allowed_download_url(url: str) -> bool:
    parsed = urlparse(url)
    if parsed.scheme != "https":
        return False
    host = (parsed.hostname or "").lower()
    if host not in _ALLOWED_DOWNLOAD_HOSTS:
        return False
    if host == "github.com":
        path = parsed.path or ""
        if not path.startswith(_RELEASE_DOWNLOAD_PREFIX):
            return False
        remainder = path[len(_RELEASE_DOWNLOAD_PREFIX) :]
        if "/" not in remainder:
            return False
        _tag, asset = remainder.split("/", 1)
        if not _tag or "/" in asset or not asset:
            return False
    return True


@contextmanager
def _open_no_redirect(
    request: urllib.request.Request,
    *,
    timeout_s: float,
) -> Iterator[addinfourl]:
    opener = urllib.request.build_opener(_NoRedirectHandler)
    response = cast(addinfourl, opener.open(request, timeout=timeout_s))
    try:
        yield response
    finally:
        response.close()


def fetch_latest_release(
    *,
    timeout_s: float = UPDATE_CHECK_TIMEOUT_S,
) -> ReleaseInfo | None:
    logger = get_logger()
    request = urllib.request.Request(
        GITHUB_API_LATEST,
        headers={
            "User-Agent": _user_agent(),
            "Accept": "application/vnd.github+json",
        },
        method="GET",
    )
    try:
        with _open_no_redirect(request, timeout_s=timeout_s) as response:
            status = getattr(response, "status", None) or response.getcode()
            if status != 200:
                logger.warning("update.check_failed reason=http_status status=%s", status)
                return None
            final_url = getattr(response, "geturl", lambda: GITHUB_API_LATEST)()
            parsed = urlparse(str(final_url))
            if parsed.scheme != "https" or (parsed.hostname or "").lower() != "api.github.com":
                logger.warning("update.check_failed reason=disallowed_final_url")
                return None
            payload = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if 300 <= exc.code < 400:
            logger.warning("update.check_failed reason=redirect_disallowed status=%s", exc.code)
        else:
            logger.warning("update.check_failed reason=http_status status=%s", exc.code)
        return None
    except (urllib.error.URLError, TimeoutError, OSError, ValueError, json.JSONDecodeError) as exc:
        logger.warning("update.check_failed reason=%s", type(exc).__name__)
        return None

    if not isinstance(payload, dict):
        logger.warning("update.check_failed reason=invalid_payload")
        return None
    tag = payload.get("tag_name")
    if not isinstance(tag, str) or not tag.strip():
        logger.warning("update.check_failed reason=missing_tag")
        return None

    raw_assets = payload.get("assets")
    if not isinstance(raw_assets, list):
        logger.warning("update.check_failed reason=missing_assets")
        return None

    assets: list[ReleaseAsset] = []
    for item in raw_assets:
        if not isinstance(item, dict):
            continue
        name = item.get("name")
        url = item.get("browser_download_url")
        if isinstance(name, str) and isinstance(url, str) and name and url:
            assets.append(ReleaseAsset(name=name, download_url=url))

    return ReleaseInfo(tag=tag.strip(), assets=tuple(assets))


def check_for_update(
    *,
    current_version: str = APP_VERSION,
    system: str | None = None,
    machine: str | None = None,
    timeout_s: float = UPDATE_CHECK_TIMEOUT_S,
) -> UpdateCheckResult:
    logger = get_logger()
    release = fetch_latest_release(timeout_s=timeout_s)
    if release is None:
        return UpdateCheckResult(status="error")

    try:
        if not is_newer(release.tag, current_version):
            return UpdateCheckResult(status="up_to_date")
    except ValueError:
        logger.warning("update.check_failed reason=invalid_remote_version")
        return UpdateCheckResult(status="error")

    wanted = asset_name_for_platform(
        system if system is not None else platform.system(),
        machine if machine is not None else platform.machine(),
    )
    if wanted is None:
        logger.info("update.skip reason=unsupported_platform")
        return UpdateCheckResult(status="unsupported")

    for asset in release.assets:
        if asset.name == wanted:
            if not _is_allowed_download_url(asset.download_url):
                logger.warning("update.check_failed reason=disallowed_url")
                return UpdateCheckResult(status="error")
            return UpdateCheckResult(
                status="available",
                availability=UpdateAvailability(
                    current_version=current_version,
                    remote_version=release.tag.lstrip("vV"),
                    download_url=asset.download_url,
                    asset_name=asset.name,
                ),
            )

    logger.warning("update.check_failed reason=asset_missing asset=%s", wanted)
    return UpdateCheckResult(status="error")


def format_byte_size(num_bytes: int) -> str:
    """Taille lisible (fr) : o / Ko / Mo."""
    value = max(0, num_bytes)
    if value < 1024:
        return f"{value} o"
    if value < 1024 * 1024:
        return f"{value / 1024:.1f} Ko".replace(".", ",")
    return f"{value / (1024 * 1024):.1f} Mo".replace(".", ",")


def format_download_progress_label(bytes_read: int, total: int | None) -> str:
    if total is not None and total > 0:
        pct = min(100, int((100 * bytes_read) / total))
        return f"{format_byte_size(bytes_read)} / {format_byte_size(total)} · {pct} %"
    return f"{format_byte_size(bytes_read)} téléchargés"


def download_to(
    url: str,
    dest_path: str,
    *,
    timeout_s: float = UPDATE_DOWNLOAD_TIMEOUT_S,
    max_bytes: int = UPDATE_MAX_DOWNLOAD_BYTES,
    max_redirects: int = 5,
    on_progress: DownloadProgressCallback | None = None,
) -> bool:
    logger = get_logger()
    if max_redirects < 0:
        logger.warning("update.download_failed reason=too_many_redirects")
        return False
    if not _is_allowed_download_url(url):
        logger.warning("update.download_failed reason=disallowed_url")
        return False

    parent = os.path.dirname(dest_path)
    if parent:
        os.makedirs(parent, exist_ok=True)

    request = urllib.request.Request(
        url,
        headers={"User-Agent": _user_agent()},
        method="GET",
    )
    tmp_path: str | None = None
    try:
        with _open_no_redirect(request, timeout_s=timeout_s) as response:
            status = getattr(response, "status", None) or response.getcode()
            if status != 200:
                logger.warning("update.download_failed reason=http_status status=%s", status)
                return False
            final_url = str(getattr(response, "geturl", lambda: url)())
            if not _is_allowed_download_url(final_url):
                logger.warning("update.download_failed reason=redirect_disallowed")
                return False
            content_length = (
                response.headers.get("Content-Length") if hasattr(response, "headers") else None
            )
            total: int | None = None
            if content_length is not None:
                try:
                    total = int(content_length)
                    if total > max_bytes:
                        logger.warning("update.download_failed reason=too_large")
                        return False
                except ValueError:
                    total = None
            fd, tmp_path = tempfile.mkstemp(
                prefix="timetracker-update-",
                suffix=".partial",
                dir=parent or None,
            )
            size = 0
            if on_progress is not None:
                on_progress(0, total)
            with os.fdopen(fd, "wb") as out:
                while True:
                    chunk = response.read(1024 * 256)
                    if not chunk:
                        break
                    size += len(chunk)
                    if size > max_bytes:
                        logger.warning("update.download_failed reason=too_large")
                        return False
                    out.write(chunk)
                    if on_progress is not None:
                        on_progress(size, total)
            if size <= 0:
                logger.warning("update.download_failed reason=empty_file")
                return False
        os.replace(tmp_path, dest_path)
        tmp_path = None
        logger.info("update.downloaded bytes=%s", size)
        return True
    except urllib.error.HTTPError as exc:
        if 300 <= exc.code < 400:
            location = exc.headers.get("Location", "") if exc.headers else ""
            if location and _is_allowed_download_url(location):
                return download_to(
                    location,
                    dest_path,
                    timeout_s=timeout_s,
                    max_bytes=max_bytes,
                    max_redirects=max_redirects - 1,
                    on_progress=on_progress,
                )
            logger.warning("update.download_failed reason=redirect_disallowed status=%s", exc.code)
        else:
            logger.warning("update.download_failed reason=http_status status=%s", exc.code)
        return False
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        logger.warning("update.download_failed reason=%s", type(exc).__name__)
        return False
    finally:
        if tmp_path is not None and os.path.isfile(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError as exc:
                logger.warning("update.cleanup_failed reason=%s", type(exc).__name__)


def new_binary_path(exe_path: str | None = None) -> str:
    path = exe_path if exe_path is not None else get_running_exe()
    return f"{path}.new"


def update_failure_marker_path(exe_path: str | None = None) -> str:
    path = exe_path if exe_path is not None else get_running_exe()
    return f"{path}.update.failed"


def update_helper_log_path(exe_path: str | None = None) -> str:
    path = exe_path if exe_path is not None else get_running_exe()
    return f"{path}.update-helper.log"


def has_update_failure_marker(exe_path: str | None = None) -> bool:
    return os.path.isfile(update_failure_marker_path(exe_path))


def clear_update_failure_marker(exe_path: str | None = None) -> None:
    marker = update_failure_marker_path(exe_path)
    if not os.path.isfile(marker):
        return
    try:
        os.remove(marker)
    except OSError as exc:
        get_logger().warning("update.clear_failure_marker_failed reason=%s", type(exc).__name__)


def portable_relaunch_args() -> list[str]:
    return ["--portable"] if "--portable" in sys.argv else []


def _batch_quote(path: str) -> str:
    cleaned = path.replace('"', "").replace("%", "").replace("^", "")
    cleaned = cleaned.replace("&", "").replace("|", "").replace("<", "").replace(">", "")
    cleaned = cleaned.replace("(", "").replace(")", "")
    return f'"{cleaned}"'


def windows_exe_process_name(exe_path: str) -> str:
    """Nom de process Windows (sans ``.exe``), même si généré sous Linux/CI."""
    return PureWindowsPath(exe_path).stem


def build_windows_helper_script(
    *,
    pid: int,
    exe_path: str,
    new_path: str,
    relaunch_args: list[str],
) -> str:
    """Remplace l'exe puis relance toujours (même en cas d'échec).

    N'utilise pas ``timeout`` ni ``find`` : sous CREATE_NO_WINDOW, ``timeout``
    échoue et ``tasklist|find`` peut ouvrir une fenêtre console visible.

    Après remplacement : purge des dossiers PyInstaller ``_MEI*`` orphelins,
    délai long (Defender / temp), puis jusqu'à 3 tentatives de ``start``.
    """
    exe_q = _batch_quote(exe_path)
    new_q = _batch_quote(new_path)
    old_q = _batch_quote(f"{exe_path}.old.{pid}")
    log_q = _batch_quote(update_helper_log_path(exe_path))
    failed_q = _batch_quote(update_failure_marker_path(exe_path))
    safe_args = [a for a in relaunch_args if a == "--portable"]
    args = " ".join(f'"{a}"' for a in safe_args)
    launch = f"{exe_q} {args}".rstrip()
    process_name = windows_exe_process_name(exe_path)
    # Attente PID sans console : PowerShell Hidden (pas de timeout/find).
    wait_ps = (
        "powershell -NoProfile -WindowStyle Hidden -Command "
        f'"while (Get-Process -Id {pid} -ErrorAction SilentlyContinue) '
        '{ Start-Sleep -Seconds 1 }"'
    )
    # Purge _MEI orphelins : relance trop tôt → « Failed to load Python DLL ».
    purge_mei_ps = (
        "powershell -NoProfile -WindowStyle Hidden -Command "
        "\"Get-ChildItem -LiteralPath $env:TEMP -Directory -Filter '_MEI*' "
        "-ErrorAction SilentlyContinue | "
        "ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force "
        '-ErrorAction SilentlyContinue }"'
    )
    check_running_ps = (
        "powershell -NoProfile -WindowStyle Hidden -Command "
        f"\"if (Get-Process -Name '{process_name}' -ErrorAction SilentlyContinue) "
        '{ exit 0 }; exit 1"'
    )
    return (
        "@echo off\r\n"
        "setlocal EnableExtensions\r\n"
        f"echo wait pid={pid}> {log_q}\r\n"
        f"{wait_ps}\r\n"
        # ~5 s : laisser l'ancien process libérer handles / _MEI.
        "ping -n 6 127.0.0.1 >NUL\r\n"
        f"echo replacing>> {log_q}\r\n"
        "set RETRY=0\r\n"
        ":retry_move_old\r\n"
        "set /a RETRY+=1\r\n"
        f"move /Y {exe_q} {old_q} >NUL 2>&1\r\n"
        "if not errorlevel 1 goto moved_old\r\n"
        "if %RETRY% GEQ 5 (\r\n"
        f"  echo fail_move_old>> {log_q}\r\n"
        f"  echo failed> {failed_q}\r\n"
        "  goto relaunch\r\n"
        ")\r\n"
        "ping -n 2 127.0.0.1 >NUL\r\n"
        "goto retry_move_old\r\n"
        ":moved_old\r\n"
        "set RETRY=0\r\n"
        ":retry_move_new\r\n"
        "set /a RETRY+=1\r\n"
        f"move /Y {new_q} {exe_q} >NUL 2>&1\r\n"
        "if not errorlevel 1 goto success\r\n"
        "if %RETRY% GEQ 5 (\r\n"
        f"  echo fail_move_new>> {log_q}\r\n"
        f"  move /Y {old_q} {exe_q} >NUL 2>&1\r\n"
        f"  echo failed> {failed_q}\r\n"
        "  goto relaunch\r\n"
        ")\r\n"
        "ping -n 2 127.0.0.1 >NUL\r\n"
        "goto retry_move_new\r\n"
        ":success\r\n"
        f"echo success>> {log_q}\r\n"
        f"if exist {failed_q} del /F /Q {failed_q} >NUL 2>&1\r\n"
        f"if exist {old_q} del /F /Q {old_q} >NUL 2>&1\r\n"
        ":relaunch\r\n"
        f"echo purge_mei>> {log_q}\r\n"
        f"{purge_mei_ps}\r\n"
        # ~10 s : Defender scan + temp stable avant extraction onefile.
        "ping -n 11 127.0.0.1 >NUL\r\n"
        "set LAUNCH=0\r\n"
        ":try_launch\r\n"
        "set /a LAUNCH+=1\r\n"
        f"echo relaunch_try=%LAUNCH%>> {log_q}\r\n"
        f'start "" {launch}\r\n'
        "ping -n 5 127.0.0.1 >NUL\r\n"
        f"{check_running_ps}\r\n"
        "if not errorlevel 1 goto launched_ok\r\n"
        "if %LAUNCH% GEQ 3 (\r\n"
        f"  echo relaunch_give_up>> {log_q}\r\n"
        "  goto launched_ok\r\n"
        ")\r\n"
        "ping -n 6 127.0.0.1 >NUL\r\n"
        f"{purge_mei_ps}\r\n"
        "goto try_launch\r\n"
        ":launched_ok\r\n"
        f"echo relaunch_done>> {log_q}\r\n"
        'del /F /Q "%~f0" >NUL 2>&1\r\n'
    )


def build_posix_helper_script(
    *,
    pid: int,
    exe_path: str,
    new_path: str,
    relaunch_args: list[str],
) -> str:
    """Remplace le binaire puis relance toujours (même en cas d'échec)."""
    exe_q = shlex.quote(exe_path)
    new_q = shlex.quote(new_path)
    old_q = shlex.quote(f"{exe_path}.old.{pid}")
    log_q = shlex.quote(update_helper_log_path(exe_path))
    failed_q = shlex.quote(update_failure_marker_path(exe_path))
    safe_args = [a for a in relaunch_args if a == "--portable"]
    args_joined = " ".join(shlex.quote(a) for a in safe_args)
    launch = f"{exe_q} {args_joined}".rstrip()
    return (
        "#!/bin/sh\n"
        f'echo "wait pid={pid}" > {log_q}\n'
        f"while kill -0 {pid} 2>/dev/null; do sleep 1; done\n"
        "sleep 5\n"
        f"echo replacing >> {log_q}\n"
        "ok=0\n"
        "i=0\n"
        'while [ "$i" -lt 5 ]; do\n'
        "  i=$((i + 1))\n"
        f"  if mv {exe_q} {old_q} 2>/dev/null; then\n"
        "    break\n"
        "  fi\n"
        "  sleep 1\n"
        "done\n"
        f"if [ ! -e {old_q} ]; then\n"
        f"  echo fail_move_old >> {log_q}\n"
        f"  echo failed > {failed_q}\n"
        "else\n"
        "  i=0\n"
        '  while [ "$i" -lt 5 ]; do\n'
        "    i=$((i + 1))\n"
        f"    if mv {new_q} {exe_q} 2>/dev/null; then\n"
        "      ok=1\n"
        "      break\n"
        "    fi\n"
        "    sleep 1\n"
        "  done\n"
        '  if [ "$ok" -ne 1 ]; then\n'
        f"    echo fail_move_new >> {log_q}\n"
        f"    mv {old_q} {exe_q} 2>/dev/null || true\n"
        f"    echo failed > {failed_q}\n"
        "  else\n"
        f"    echo success >> {log_q}\n"
        f"    rm -f {failed_q}\n"
        f"    rm -f {old_q}\n"
        f"    chmod +x {exe_q} 2>/dev/null || true\n"
        "  fi\n"
        "fi\n"
        "sleep 8\n"
        "attempt=0\n"
        'while [ "$attempt" -lt 3 ]; do\n'
        "  attempt=$((attempt + 1))\n"
        f'  echo "relaunch_try=$attempt" >> {log_q}\n'
        f"  {launch} >/dev/null 2>&1 &\n"
        "  bg_pid=$!\n"
        "  sleep 3\n"
        '  if kill -0 "$bg_pid" 2>/dev/null; then\n'
        "    break\n"
        "  fi\n"
        "  sleep 4\n"
        "done\n"
        f"echo relaunch_done >> {log_q}\n"
        'rm -f -- "$0"\n'
    )


def _spawn_helper(script_path: str) -> None:
    if sys.platform == "win32":
        creationflags = 0
        if hasattr(subprocess, "DETACHED_PROCESS"):
            creationflags |= int(subprocess.DETACHED_PROCESS)
        if hasattr(subprocess, "CREATE_NO_WINDOW"):
            creationflags |= int(subprocess.CREATE_NO_WINDOW)
        subprocess.Popen(
            ["cmd.exe", "/c", script_path],
            close_fds=True,
            creationflags=creationflags,
        )
        return

    os.chmod(script_path, 0o755)
    subprocess.Popen(
        ["/bin/sh", script_path],
        close_fds=True,
        start_new_session=True,
    )


def prepare_and_relaunch(new_path: str, *, exe_path: str | None = None) -> NoReturn:
    """Écrit le helper, le lance, puis quitte. Lève OSError si le spawn échoue."""
    logger = get_logger()
    target = exe_path if exe_path is not None else get_running_exe()
    if not os.path.isfile(new_path):
        logger.warning("update.apply_failed reason=missing_new_binary")
        raise FileNotFoundError(new_path)

    clear_update_failure_marker(target)
    relaunch_args = portable_relaunch_args()
    pid = os.getpid()
    if sys.platform == "win32":
        script_path = f"{target}.update.cmd"
        content = build_windows_helper_script(
            pid=pid,
            exe_path=target,
            new_path=new_path,
            relaunch_args=relaunch_args,
        )
        with open(script_path, "w", encoding="utf-8", newline="") as handle:
            handle.write(content)
    else:
        script_path = f"{target}.update.sh"
        content = build_posix_helper_script(
            pid=pid,
            exe_path=target,
            new_path=new_path,
            relaunch_args=relaunch_args,
        )
        with open(script_path, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(content)

    logger.info("update.applying")
    # Le lock est libéré à la mort du process (atexit) ; le helper attend le PID.
    try:
        _spawn_helper(script_path)
    except OSError as exc:
        logger.warning("update.apply_failed reason=spawn_failed")
        raise OSError("Impossible de démarrer le helper de mise à jour.") from exc
    sys.exit(0)


def download_update(
    availability: UpdateAvailability,
    *,
    on_progress: DownloadProgressCallback | None = None,
) -> str | None:
    """Télécharge le binaire. Retourne le chemin `.new` ou None."""
    dest = new_binary_path()
    if not download_to(availability.download_url, dest, on_progress=on_progress):
        return None
    return dest


def apply_update(
    availability: UpdateAvailability,
    *,
    on_progress: DownloadProgressCallback | None = None,
) -> NoReturn:
    """Télécharge puis applique. À appeler depuis le thread principal."""
    dest = download_update(availability, on_progress=on_progress)
    if dest is None:
        raise RuntimeError("Téléchargement de la mise à jour impossible.")
    prepare_and_relaunch(dest)


def _remove_stale_new_binary(exe_path: str | None = None) -> None:
    path = new_binary_path(exe_path)
    if not os.path.isfile(path):
        return
    try:
        os.remove(path)
        get_logger().info("update.stale_new_removed")
    except OSError as exc:
        get_logger().warning("update.stale_new_remove_failed reason=%s", type(exc).__name__)


def cleanup_orphan_partials(exe_path: str | None = None) -> None:
    """Supprime les ``timetracker-update-*.partial`` orphelins à côté de l'exe."""
    target = exe_path if exe_path is not None else get_running_exe()
    parent = os.path.dirname(target)
    if not parent or not os.path.isdir(parent):
        return
    logger = get_logger()
    try:
        names = os.listdir(parent)
    except OSError as exc:
        logger.warning("update.partial_list_failed reason=%s", type(exc).__name__)
        return
    for name in names:
        if not (name.startswith("timetracker-update-") and name.endswith(".partial")):
            continue
        path = os.path.join(parent, name)
        try:
            os.remove(path)
            logger.info("update.orphan_partial_removed")
        except OSError as exc:
            logger.warning("update.orphan_partial_remove_failed reason=%s", type(exc).__name__)


def try_startup_auto_update(*, current_version: str = APP_VERSION) -> None:
    """Au démarrage frozen : applique silencieusement si une version plus récente existe.

    Si un échec de remplacement précédent a laissé un marqueur, n'applique pas
    automatiquement (évite la boucle téléchargement → quit → pas d'UI) : l'app
    s'ouvre et le bouton de mise à jour reste disponible.

    Un fichier ``.new`` orphelin (téléchargement d'une tentative précédente) n'est
    jamais appliqué tel quel : on le purge si on est à jour, sinon on retélécharge.
    """
    if not is_frozen():
        return
    logger = get_logger()
    try:
        cleanup_orphan_partials()
        if has_update_failure_marker():
            logger.warning("update.startup_skipped reason=recent_failure")
            return

        result = check_for_update(current_version=current_version)
        if result.status != "available" or result.availability is None:
            _remove_stale_new_binary()
            return
        logger.info(
            "update.startup_found remote=%s current=%s",
            result.availability.remote_version,
            result.availability.current_version,
        )
        # Import tardif : UI Tk uniquement sur ce chemin.
        from time_tracker.update_progress import download_update_with_progress_dialog

        dest = download_update_with_progress_dialog(result.availability)
        if dest is None:
            logger.warning("update.startup_failed reason=download_failed")
            return
        prepare_and_relaunch(dest)
    except SystemExit:
        raise
    except Exception as exc:
        logger.warning("update.startup_failed reason=%s", type(exc).__name__)
