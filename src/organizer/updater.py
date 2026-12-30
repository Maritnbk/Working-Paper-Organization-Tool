"""应用检查更新：GitHub Releases 查询、版本比较与本地检查状态。

本模块只依赖标准库，不导入 tkinter，便于在无界面环境和单元测试中使用。
"""

from __future__ import annotations

import json
import hashlib
import http.client
import os
import random
import re
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

REPO = "Maritnbk/Working-Paper-Organization-Tool"
RELEASES_API_URL = f"https://api.github.com/repos/{REPO}/releases/latest"
RELEASES_PAGE_URL = f"https://github.com/{REPO}/releases/latest"
# 国内直连 GitHub 下载可能不通，Release 附件与校验文件的 GitHub 下载地址
# 统一加上加速前缀；通过该前缀访问时会自动跟随 GitHub 的重定向。
DOWNLOAD_PROXY_PREFIX = "https://gh-proxy.org/"
_GITHUB_DOWNLOAD_HOSTS = frozenset(
    {
        "github.com",
        "www.github.com",
        "objects.githubusercontent.com",
        "release-assets.githubusercontent.com",
        "raw.githubusercontent.com",
        "gist.githubusercontent.com",
        "codeload.github.com",
    }
)

REQUEST_TIMEOUT = 8.0
MAX_RESPONSE_BYTES = 1024 * 1024
AUTO_CHECK_INTERVAL = 24 * 60 * 60
DOWNLOAD_TIMEOUT = 30.0
DOWNLOAD_CHUNK_SIZE = 64 * 1024
MAX_CHECKSUM_BYTES = 256 * 1024
DOWNLOAD_MAX_THREADS = 32
DOWNLOAD_MIN_PART_SIZE = 256 * 1024
DOWNLOAD_PROGRESS_INTERVAL = 0.1
DOWNLOAD_MAX_RETRIES = 4
DOWNLOAD_RETRY_DELAY = 0.5
DOWNLOAD_RETRY_MAX_DELAY = 5.0
_RETRYABLE_HTTP_CODES = frozenset({408, 425, 429, 500, 502, 503, 504})
_RETRYABLE_NETWORK_ERRORS = (
    urllib.error.URLError,
    TimeoutError,
    ConnectionError,
    http.client.HTTPException,
    ssl.SSLError,
)

STATE_DIR_NAME = "WorkingPaperTool"
STATE_FILE_NAME = "update_state.json"
UPDATE_DIR_NAME = "WorkingPaperTool"
UPDATE_SUBDIR = "updates"

# PyInstaller onefile 会把这些变量传给子进程；若更新脚本继承它们，
# 新 exe 会误用旧进程的 _MEI 临时目录，旧进程退出清理后导致
# “Failed to load Python DLL”。启动更新脚本前必须清除。
_PYINSTALLER_ENV_VARS = (
    "_MEIPASS",
    "_MEIPASS2",
    "_PYI_APPLICATION_HOME_DIR",
    "_PYI_ARCHIVE_FILE",
    "_PYI_PARENT_PROCESS_LEVEL",
    "_PYI_SPLASH_IPC",
)

_VERSION_RE = re.compile(r"^v?(\d+)\.(\d+)\.(\d+)(?:[-+].*)?$")
_SHA256_RE = re.compile(r"^[0-9a-f]{64}$")


class UpdateCheckError(Exception):
    """检查更新失败；异常消息可直接展示给用户。"""


class UpdateDownloadError(Exception):
    """下载更新失败；异常消息可直接展示给用户。"""


class UpdateDownloadCancelled(Exception):
    """用户取消了更新下载。"""


class UpdateInstallError(Exception):
    """无法启动自替换安装程序；异常消息可直接展示给用户。"""


@dataclass(frozen=True)
class ReleaseAsset:
    name: str
    download_url: str
    size: int = 0
    sha256: str = ""


@dataclass(frozen=True)
class DownloadResult:
    path: Path
    size: int
    sha256: str
    checksum_verified: bool = False


@dataclass(frozen=True)
class UpdateCheckResult:
    status: str  # "update_available" | "up_to_date" | "error"
    current_version: str
    latest_version: str | None = None
    release_url: str = RELEASES_PAGE_URL
    release_notes: str = ""
    download_url: str = ""
    published_at: str = ""
    error: str | None = None
    asset_name: str = ""
    asset_size: int = 0
    asset_sha256: str = ""
    checksums_url: str = ""


def parse_version(text: str) -> tuple[int, int, int] | None:
    """解析 v1.2.3 / 1.2.3，忽略 -beta / +build 后缀；非法返回 None。"""
    if not isinstance(text, str):
        return None
    match = _VERSION_RE.match(text.strip())
    if match is None:
        return None
    return (int(match.group(1)), int(match.group(2)), int(match.group(3)))


def format_version(version: tuple[int, int, int]) -> str:
    return f"{version[0]}.{version[1]}.{version[2]}"


def is_newer(latest: str, current: str) -> bool:
    """latest 是否比 current 新；任一方无法解析时返回 False。"""
    latest_parsed = parse_version(latest)
    current_parsed = parse_version(current)
    if latest_parsed is None or current_parsed is None:
        return False
    return latest_parsed > current_parsed


def proxied_download_url(url: str) -> str:
    """为 GitHub 文件下载地址加上加速前缀；其他地址原样返回。"""
    if not isinstance(url, str):
        return ""
    text = url.strip()
    if not text:
        return ""
    if text.lower().startswith(DOWNLOAD_PROXY_PREFIX):
        return text
    try:
        parts = urllib.parse.urlsplit(text)
    except ValueError:
        return text
    if parts.scheme.lower() not in ("http", "https"):
        return text
    if (parts.hostname or "").lower() not in _GITHUB_DOWNLOAD_HOSTS:
        return text
    return DOWNLOAD_PROXY_PREFIX + text


def _error_result(current_version: str, message: str) -> UpdateCheckResult:
    return UpdateCheckResult(
        status="error",
        current_version=current_version,
        error=message,
    )


def fetch_latest_release(
    timeout: float = REQUEST_TIMEOUT,
    opener=None,
    user_agent: str = "WorkingPaperTool",
) -> dict:
    """请求 GitHub Releases API，返回最新 Release 的 JSON 字典。"""
    request = urllib.request.Request(
        RELEASES_API_URL,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": user_agent,
        },
    )
    open_url = opener or urllib.request.urlopen
    try:
        with open_url(request, timeout=timeout) as response:
            raw = response.read(MAX_RESPONSE_BYTES + 1)
    except urllib.error.HTTPError as exc:
        if exc.code in (403, 429):
            raise UpdateCheckError("GitHub 请求过于频繁，请稍后再试。") from exc
        if exc.code == 404:
            raise UpdateCheckError("未找到可用的发布版本。") from exc
        raise UpdateCheckError(f"GitHub 返回错误（HTTP {exc.code}）。") from exc
    except ssl.SSLError as exc:
        raise UpdateCheckError("HTTPS 证书校验失败，请检查系统时间或网络代理。") from exc
    except urllib.error.URLError as exc:
        if isinstance(exc.reason, TimeoutError):
            raise UpdateCheckError("检查更新超时，请稍后重试。") from exc
        raise UpdateCheckError("网络连接失败，请检查网络或稍后重试。") from exc
    except TimeoutError as exc:
        raise UpdateCheckError("检查更新超时，请稍后重试。") from exc
    except OSError as exc:
        raise UpdateCheckError("网络连接失败，请检查网络或稍后重试。") from exc

    if len(raw) > MAX_RESPONSE_BYTES:
        raise UpdateCheckError("更新信息过大，无法解析。")
    try:
        data = json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise UpdateCheckError("更新信息解析失败。") from exc
    if not isinstance(data, dict):
        raise UpdateCheckError("更新信息格式异常。")
    return data


def _normalize_sha256(value: object) -> str:
    """从 GitHub digest（sha256:...）或裸 SHA256 字符串中提取规范摘要。"""
    if not isinstance(value, str):
        return ""
    text = value.strip().lower()
    if text.startswith("sha256:"):
        text = text[len("sha256:") :]
    return text if _SHA256_RE.match(text) else ""


def select_release_asset(release: dict, latest_version: str) -> ReleaseAsset | None:
    """优先选择与版本匹配的 Windows exe 附件，否则选择第一个 exe。"""
    assets = release.get("assets")
    if not isinstance(assets, list):
        assets = []
    expected = f"Working-Paper-Organization-Tool-v{latest_version}.exe".lower()
    first_exe: ReleaseAsset | None = None
    for asset in assets:
        if not isinstance(asset, dict):
            continue
        name = str(asset.get("name") or "")
        url = str(asset.get("browser_download_url") or "")
        if not url:
            continue
        size_value = asset.get("size")
        size = (
            size_value
            if isinstance(size_value, int)
            and not isinstance(size_value, bool)
            and size_value >= 0
            else 0
        )
        sha256 = _normalize_sha256(asset.get("digest")) or _normalize_sha256(
            asset.get("sha256")
        )
        item = ReleaseAsset(
            name=name,
            download_url=proxied_download_url(url),
            size=size,
            sha256=sha256,
        )
        if name.lower() == expected:
            return item
        if first_exe is None and name.lower().endswith(".exe"):
            first_exe = item
    return first_exe


def select_checksums_url(release: dict) -> str:
    """查找 Release 中的 SHA256SUMS.txt 附件下载地址。"""
    assets = release.get("assets")
    if not isinstance(assets, list):
        return ""
    for asset in assets:
        if not isinstance(asset, dict):
            continue
        name = str(asset.get("name") or "").strip().lower()
        if name in ("sha256sums.txt", "sha256sums"):
            url = str(asset.get("browser_download_url") or "")
            if url:
                return proxied_download_url(url)
    return ""


def select_download_url(release: dict, latest_version: str) -> str:
    """优先选择与版本匹配的 Windows exe 附件，否则回退 Release 页面。"""
    asset = select_release_asset(release, latest_version)
    if asset is not None:
        return asset.download_url
    return str(release.get("html_url") or RELEASES_PAGE_URL)


def build_result(current_version: str, release: dict) -> UpdateCheckResult:
    """由 Release JSON 构造检查结果（纯函数）。"""
    current_parsed = parse_version(current_version)
    if current_parsed is None:
        return _error_result(current_version, f"无法解析当前版本号：{current_version}。")

    tag = str(release.get("tag_name") or "").strip()
    latest_parsed = parse_version(tag)
    if latest_parsed is None:
        return _error_result(current_version, f"无法解析最新版本号：{tag or '未知'}。")

    latest_version = format_version(latest_parsed)
    status = "update_available" if latest_parsed > current_parsed else "up_to_date"
    body = release.get("body")
    release_notes = body if isinstance(body, str) else ""
    published_at = release.get("published_at")
    asset = select_release_asset(release, latest_version)
    return UpdateCheckResult(
        status=status,
        current_version=current_version,
        latest_version=latest_version,
        release_url=str(release.get("html_url") or RELEASES_PAGE_URL),
        release_notes=release_notes,
        download_url=(
            asset.download_url
            if asset is not None
            else str(release.get("html_url") or RELEASES_PAGE_URL)
        ),
        published_at=published_at if isinstance(published_at, str) else "",
        asset_name=asset.name if asset is not None else "",
        asset_size=asset.size if asset is not None else 0,
        asset_sha256=asset.sha256 if asset is not None else "",
        checksums_url=select_checksums_url(release),
    )


def check_for_update(
    current_version: str,
    timeout: float = REQUEST_TIMEOUT,
    opener=None,
) -> UpdateCheckResult:
    """检查更新入口；任何失败都转成 status="error" 的结果，不向调用方抛异常。"""
    try:
        release = fetch_latest_release(
            timeout=timeout,
            opener=opener,
            user_agent=f"WorkingPaperTool/{current_version}",
        )
    except UpdateCheckError as exc:
        return _error_result(current_version, str(exc))
    except Exception:
        return _error_result(current_version, "检查更新时发生未知错误。")
    return build_result(current_version, release)


def updates_dir() -> Path:
    """更新文件临时目录：%TEMP%\\WorkingPaperTool\\updates（其他平台为系统临时目录）。"""
    return Path(tempfile.gettempdir()) / UPDATE_DIR_NAME / UPDATE_SUBDIR


def parse_checksums(text: str) -> dict[str, str]:
    """解析 SHA256SUMS 文本，返回“文件名（小写） -> SHA256”映射。"""
    checksums: dict[str, str] = {}
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        parts = line.split(None, 1)
        if len(parts) != 2:
            continue
        digest, filename = parts
        digest = digest.lower()
        if not _SHA256_RE.match(digest):
            continue
        filename = filename.strip()
        if filename.startswith("*"):
            filename = filename[1:].strip()
        filename = filename.replace("\\", "/").rsplit("/", 1)[-1].lower()
        if filename:
            checksums[filename] = digest
    return checksums


def fetch_checksum_file(
    url: str,
    timeout: float = REQUEST_TIMEOUT,
    opener=None,
    user_agent: str = "WorkingPaperTool",
) -> str:
    """下载 SHA256SUMS.txt 内容；失败时抛出 UpdateDownloadError。"""
    url = proxied_download_url(url)
    try:
        request = urllib.request.Request(url, headers={"User-Agent": user_agent})
    except ValueError as exc:
        raise UpdateDownloadError("校验文件下载地址无效。") from exc
    open_url = opener or urllib.request.urlopen
    try:
        with open_url(request, timeout=timeout) as response:
            raw = response.read(MAX_CHECKSUM_BYTES + 1)
    except urllib.error.HTTPError as exc:
        raise UpdateDownloadError(
            f"无法获取校验文件（HTTP {exc.code}）。"
        ) from exc
    except ssl.SSLError as exc:
        raise UpdateDownloadError(
            "HTTPS 证书校验失败，请检查系统时间或网络代理。"
        ) from exc
    except urllib.error.URLError as exc:
        if isinstance(exc.reason, TimeoutError):
            raise UpdateDownloadError("获取校验文件超时，请稍后重试。") from exc
        raise UpdateDownloadError("无法获取校验文件，请检查网络后重试。") from exc
    except TimeoutError as exc:
        raise UpdateDownloadError("获取校验文件超时，请稍后重试。") from exc
    except OSError as exc:
        raise UpdateDownloadError("无法获取校验文件，请检查网络后重试。") from exc
    if len(raw) > MAX_CHECKSUM_BYTES:
        raise UpdateDownloadError("校验文件过大，无法解析。")
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        raise UpdateDownloadError("校验文件格式异常。") from exc


def _notify_progress(
    callback: Callable[[int, int], None] | None,
    downloaded: int,
    total: int,
) -> None:
    if callback is None:
        return
    try:
        callback(downloaded, total)
    except Exception:
        pass


def _remove_quietly(path: Path) -> None:
    try:
        path.unlink()
    except OSError:
        pass


class _RangeNotSupported(Exception):
    """服务器未按 Range 返回 206，需要回退到单线程整文件下载。"""


_CONTENT_RANGE_RE = re.compile(
    r"^\s*bytes\s+(\d+)-(\d+)/(\d+|\*)\s*$",
    re.IGNORECASE,
)


def _resolve_download_threads(total: int, threads: int | None) -> int:
    """把线程数限制在 1..DOWNLOAD_MAX_THREADS，并按分片大小下限收敛。"""
    value = DOWNLOAD_MAX_THREADS if threads is None else threads
    if isinstance(value, bool) or not isinstance(value, int):
        value = DOWNLOAD_MAX_THREADS
    value = max(1, min(DOWNLOAD_MAX_THREADS, value))
    if total > 0:
        value = min(value, max(1, total // DOWNLOAD_MIN_PART_SIZE))
    return value


def _split_ranges(total: int, parts: int) -> list[tuple[int, int]]:
    """把 total 字节均分为 parts 个闭区间 [(start, end), ...]。"""
    if parts <= 1 or total <= 0:
        return [(0, max(0, total - 1))]
    base, extra = divmod(total, parts)
    ranges: list[tuple[int, int]] = []
    start = 0
    for index in range(parts):
        size = base + (1 if index < extra else 0)
        ranges.append((start, start + size - 1))
        start += size
    return ranges


def _file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        while True:
            chunk = handle.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


class _DownloadProgress:
    """线程安全的进度汇总；并行下载时限制回调频率。"""

    def __init__(
        self,
        callback: Callable[[int, int], None] | None,
        total: int,
    ) -> None:
        self._callback = callback
        self._total = total
        self._downloaded = 0
        self._lock = threading.Lock()
        self._last_notify = time.monotonic()

    def add(self, amount: int) -> None:
        with self._lock:
            self._downloaded += amount
            now = time.monotonic()
            if now - self._last_notify < DOWNLOAD_PROGRESS_INTERVAL:
                return
            self._last_notify = now
            _notify_progress(self._callback, self._downloaded, self._total)

    def flush(self) -> None:
        with self._lock:
            _notify_progress(self._callback, self._downloaded, self._total)


def _check_range_response(
    response: object,
    start: int,
    end: int,
    total: int,
) -> None:
    """校验分片响应确实是请求的 206 区间；否则抛 _RangeNotSupported。"""
    status = getattr(response, "status", None)
    if status is None:
        getcode = getattr(response, "getcode", None)
        if callable(getcode):
            status = getcode()
    if status != 206:
        raise _RangeNotSupported(f"HTTP {status}")
    headers = getattr(response, "headers", None)
    if headers is None:
        return
    value = headers.get("Content-Range")
    if not value:
        return
    match = _CONTENT_RANGE_RE.match(str(value))
    if match is None:
        raise _RangeNotSupported("Content-Range 格式异常")
    if int(match.group(1)) != start or int(match.group(2)) != end:
        raise _RangeNotSupported("Content-Range 与请求分片不一致")
    total_text = match.group(3)
    if total_text != "*" and int(total_text) != total:
        raise _RangeNotSupported("Content-Range 总大小与预期不一致")


def _is_timeout_error(exc: BaseException) -> bool:
    if isinstance(exc, TimeoutError):
        return True
    if isinstance(exc, urllib.error.URLError):
        return isinstance(exc.reason, TimeoutError)
    return False


def _wait_before_retry(
    attempt: int,
    cancel_event: threading.Event | None,
    abort: threading.Event,
) -> None:
    """分片重试前的指数退避加随机抖动；期间仍响应取消和整体失败。"""
    base_delay = min(
        DOWNLOAD_RETRY_DELAY * (2 ** (attempt - 1)),
        DOWNLOAD_RETRY_MAX_DELAY,
    )
    # 抖动取基数的 50%~100%，避免多个分片在同一时刻重试。
    delay = random.uniform(base_delay * 0.5, base_delay)
    deadline = time.monotonic() + delay
    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return
        if cancel_event is not None and cancel_event.is_set():
            raise UpdateDownloadCancelled("已取消下载。")
        if abort.is_set():
            return
        time.sleep(min(0.1, remaining))


def _download_parallel(
    url: str,
    part_path: Path,
    total: int,
    threads: int,
    *,
    timeout: float,
    opener,
    user_agent: str,
    progress_callback: Callable[[int, int], None] | None,
    cancel_event: threading.Event | None,
) -> tuple[int, int, str]:
    """按 Range 分片并行下载到预分配文件；返回 (已下载, 总大小, SHA256)。"""
    ranges = _split_ranges(total, threads)
    _notify_progress(progress_callback, 0, total)
    with part_path.open("wb") as handle:
        handle.truncate(total)
    open_url = opener or urllib.request.urlopen
    abort = threading.Event()
    errors: list[BaseException] = []
    errors_lock = threading.Lock()
    progress = _DownloadProgress(progress_callback, total)

    def worker(start: int, end: int) -> None:
        try:
            with part_path.open("r+b") as handle:
                handle.seek(start)
                current = start
                attempts = 0
                while current <= end:
                    if cancel_event is not None and cancel_event.is_set():
                        raise UpdateDownloadCancelled("已取消下载。")
                    if abort.is_set():
                        return
                    request = urllib.request.Request(
                        url,
                        headers={
                            "User-Agent": user_agent,
                            "Range": f"bytes={current}-{end}",
                        },
                    )
                    try:
                        with open_url(request, timeout=timeout) as response:
                            _check_range_response(
                                response, current, end, total
                            )
                            while current <= end:
                                if (
                                    cancel_event is not None
                                    and cancel_event.is_set()
                                ):
                                    raise UpdateDownloadCancelled(
                                        "已取消下载。"
                                    )
                                if abort.is_set():
                                    return
                                chunk = response.read(
                                    min(
                                        DOWNLOAD_CHUNK_SIZE,
                                        end - current + 1,
                                    )
                                )
                                if not chunk:
                                    raise http.client.IncompleteRead(
                                        b"", end - current + 1
                                    )
                                handle.write(chunk)
                                current += len(chunk)
                                progress.add(len(chunk))
                                attempts = 0
                            handle.flush()
                    except _RangeNotSupported:
                        raise
                    except UpdateDownloadCancelled:
                        raise
                    except urllib.error.HTTPError as exc:
                        if exc.code not in _RETRYABLE_HTTP_CODES:
                            raise
                        exc.close()
                        attempts += 1
                        if attempts > DOWNLOAD_MAX_RETRIES:
                            raise UpdateDownloadError(
                                f"分片下载失败（HTTP {exc.code}），已自动重试 "
                                f"{DOWNLOAD_MAX_RETRIES} 次仍失败，"
                                "请稍后重试。"
                            ) from exc
                        _wait_before_retry(attempts, cancel_event, abort)
                    except _RETRYABLE_NETWORK_ERRORS as exc:
                        attempts += 1
                        if attempts > DOWNLOAD_MAX_RETRIES:
                            if _is_timeout_error(exc):
                                raise UpdateDownloadError(
                                    "分片下载超时，已自动重试 "
                                    f"{DOWNLOAD_MAX_RETRIES} 次仍失败，"
                                    "请稍后重试。"
                                ) from exc
                            raise UpdateDownloadError(
                                "分片下载失败，已自动重试 "
                                f"{DOWNLOAD_MAX_RETRIES} 次仍失败，"
                                "请检查网络后重试。"
                            ) from exc
                        _wait_before_retry(attempts, cancel_event, abort)
                        handle.seek(current)
        except BaseException as exc:  # noqa: BLE001 - 汇总到主线程统一处理
            with errors_lock:
                if not errors:
                    errors.append(exc)
            abort.set()

    workers = [
        threading.Thread(
            target=worker,
            args=(start, end),
            daemon=True,
            name=f"wpo-download-{index}",
        )
        for index, (start, end) in enumerate(ranges)
    ]
    for item in workers:
        item.start()
    for item in workers:
        item.join()
    if errors:
        raise errors[0]
    progress.flush()
    with part_path.open("r+b") as handle:
        handle.flush()
        os.fsync(handle.fileno())
    return total, total, _file_sha256(part_path)


def _download_single(
    url: str,
    part_path: Path,
    total: int,
    asset_size: int,
    *,
    timeout: float,
    opener,
    user_agent: str,
    progress_callback: Callable[[int, int], None] | None,
    cancel_event: threading.Event | None,
) -> tuple[int, int, str]:
    """单线程整文件下载；返回 (已下载, 总大小, SHA256)。"""
    try:
        request = urllib.request.Request(
            url,
            headers={"User-Agent": user_agent},
        )
    except ValueError as exc:
        raise UpdateDownloadError("下载地址无效。") from exc
    open_url = opener or urllib.request.urlopen
    downloaded = 0
    digest = hashlib.sha256()
    with open_url(request, timeout=timeout) as response:
        headers = getattr(response, "headers", None)
        if total <= 0 and headers is not None:
            try:
                header_size = int(headers.get("Content-Length", ""))
            except (TypeError, ValueError):
                header_size = 0
            if header_size > 0:
                total = header_size
        _notify_progress(progress_callback, 0, total)
        with part_path.open("wb") as handle:
            while True:
                if cancel_event is not None and cancel_event.is_set():
                    raise UpdateDownloadCancelled("已取消下载。")
                chunk = response.read(DOWNLOAD_CHUNK_SIZE)
                if not chunk:
                    break
                handle.write(chunk)
                downloaded += len(chunk)
                digest.update(chunk)
                if asset_size > 0 and downloaded > asset_size:
                    raise UpdateDownloadError("下载文件大小超出预期，已取消。")
                _notify_progress(progress_callback, downloaded, total)
            handle.flush()
            os.fsync(handle.fileno())
    if cancel_event is not None and cancel_event.is_set():
        raise UpdateDownloadCancelled("已取消下载。")
    return downloaded, total, digest.hexdigest()


def download_update(
    asset: ReleaseAsset,
    *,
    dest_dir: Path | None = None,
    dest_path: Path | None = None,
    checksums_url: str = "",
    progress_callback: Callable[[int, int], None] | None = None,
    cancel_event: threading.Event | None = None,
    timeout: float = DOWNLOAD_TIMEOUT,
    opener=None,
    user_agent: str = "WorkingPaperTool",
    threads: int | None = None,
) -> DownloadResult:
    """下载 Windows exe 更新包，校验大小与 SHA256，支持进度回调和取消。

    已知文件大小时默认按最多 DOWNLOAD_MAX_THREADS 个连接做 Range 分片下载；
    服务器不支持 Range 时自动回退到单线程整文件下载。
    """
    filename = Path(asset.name).name
    if not filename or filename != asset.name or not filename.lower().endswith(".exe"):
        raise UpdateDownloadError("更新文件名称无效。")
    download_url = proxied_download_url(asset.download_url)
    if not download_url:
        raise UpdateDownloadError("没有可用的下载地址。")

    if dest_path is None:
        base = Path(dest_dir) if dest_dir is not None else updates_dir()
        dest_path = base / filename
    else:
        dest_path = Path(dest_path)
        if dest_path.is_dir():
            dest_path = dest_path / filename
    if not dest_path.name:
        raise UpdateDownloadError("更新文件保存路径无效。")
    if cancel_event is not None and cancel_event.is_set():
        raise UpdateDownloadCancelled("已取消下载。")

    expected_sha = _normalize_sha256(asset.sha256)
    if checksums_url:
        checksum_text = fetch_checksum_file(
            checksums_url,
            timeout=REQUEST_TIMEOUT,
            opener=opener,
            user_agent=user_agent,
        )
        checksum = parse_checksums(checksum_text).get(filename.lower())
        if not checksum:
            raise UpdateDownloadError("校验文件未包含该更新文件，已取消下载。")
        if expected_sha and checksum != expected_sha:
            raise UpdateDownloadError("校验信息不一致，已取消下载。")
        expected_sha = checksum

    part_path = dest_path.with_name(dest_path.name + ".part")
    total = asset.size if asset.size > 0 else 0
    thread_count = _resolve_download_threads(total, threads)
    try:
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        if total > 0 and thread_count > 1:
            try:
                downloaded, total, actual_sha = _download_parallel(
                    download_url,
                    part_path,
                    total,
                    thread_count,
                    timeout=timeout,
                    opener=opener,
                    user_agent=user_agent,
                    progress_callback=progress_callback,
                    cancel_event=cancel_event,
                )
            except _RangeNotSupported:
                _remove_quietly(part_path)
                downloaded, total, actual_sha = _download_single(
                    download_url,
                    part_path,
                    total,
                    asset.size,
                    timeout=timeout,
                    opener=opener,
                    user_agent=user_agent,
                    progress_callback=progress_callback,
                    cancel_event=cancel_event,
                )
        else:
            downloaded, total, actual_sha = _download_single(
                download_url,
                part_path,
                total,
                asset.size,
                timeout=timeout,
                opener=opener,
                user_agent=user_agent,
                progress_callback=progress_callback,
                cancel_event=cancel_event,
            )
        if asset.size > 0 and downloaded != asset.size:
            raise UpdateDownloadError("下载文件大小不匹配，请重试。")
        if total > 0 and downloaded != total:
            raise UpdateDownloadError("下载文件大小不匹配，请重试。")
        if expected_sha and actual_sha != expected_sha:
            raise UpdateDownloadError(
                "下载文件校验失败，文件可能已损坏或被篡改，已删除。"
            )
        os.replace(part_path, dest_path)
    except UpdateDownloadCancelled:
        _remove_quietly(part_path)
        raise
    except UpdateDownloadError:
        _remove_quietly(part_path)
        raise
    except urllib.error.HTTPError as exc:
        _remove_quietly(part_path)
        if exc.code in (403, 429):
            raise UpdateDownloadError("下载请求过于频繁，请稍后再试。") from exc
        if exc.code == 404:
            raise UpdateDownloadError("更新文件不存在，可能已被移除。") from exc
        raise UpdateDownloadError(
            f"下载失败：GitHub 返回错误（HTTP {exc.code}）。"
        ) from exc
    except ssl.SSLError as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError(
            "HTTPS 证书校验失败，请检查系统时间或网络代理。"
        ) from exc
    except urllib.error.URLError as exc:
        _remove_quietly(part_path)
        if isinstance(exc.reason, TimeoutError):
            raise UpdateDownloadError("下载超时，请稍后重试。") from exc
        raise UpdateDownloadError("下载失败，请检查网络或稍后重试。") from exc
    except TimeoutError as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError("下载超时，请稍后重试。") from exc
    except OSError as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError(
            "无法保存更新文件，请检查磁盘空间或目录权限。"
        ) from exc
    except Exception as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError("下载更新时发生未知错误。") from exc
    return DownloadResult(
        path=dest_path,
        size=downloaded,
        sha256=actual_sha,
        checksum_verified=bool(expected_sha),
    )


def state_path() -> Path:
    """本地状态文件路径：Windows 用 %APPDATA%，其他环境用用户目录。"""
    appdata = os.environ.get("APPDATA")
    if appdata:
        base = Path(appdata) / STATE_DIR_NAME
    else:
        base = Path.home() / ".working_paper_tool"
    return base / STATE_FILE_NAME


def load_state() -> dict[str, object]:
    """读取本地检查状态；文件缺失或损坏时返回空字典。"""
    try:
        data = json.loads(state_path().read_text(encoding="utf-8"))
    except (OSError, ValueError, UnicodeDecodeError):
        return {}
    if not isinstance(data, dict):
        return {}
    state: dict[str, object] = {}
    last_checked = data.get("last_checked_at")
    if isinstance(last_checked, (int, float)) and not isinstance(last_checked, bool):
        state["last_checked_at"] = float(last_checked)
    skipped = data.get("skipped_version")
    if isinstance(skipped, str) and skipped.strip():
        state["skipped_version"] = skipped.strip()
    return state


def save_state(state: dict[str, object]) -> bool:
    """原子写入本地状态；失败时返回 False，不抛异常。"""
    path = state_path()
    tmp = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp.write_text(
            json.dumps(state, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(tmp, path)
        return True
    except OSError:
        try:
            tmp.unlink()
        except OSError:
            pass
        return False


def should_auto_check(
    state: dict[str, object],
    now: float | None = None,
    interval: float = AUTO_CHECK_INTERVAL,
) -> bool:
    """距上次成功检查是否已达到自动检查间隔。"""
    last_checked = state.get("last_checked_at")
    if not isinstance(last_checked, (int, float)) or isinstance(last_checked, bool):
        return True
    current = time.time() if now is None else now
    elapsed = current - float(last_checked)
    return not (0 <= elapsed < interval)


def is_version_skipped(state: dict[str, object], version: str) -> bool:
    """用户是否选择了跳过该版本。"""
    skipped = state.get("skipped_version")
    if not isinstance(skipped, str) or not skipped.strip():
        return False
    skipped_parsed = parse_version(skipped)
    version_parsed = parse_version(version)
    if skipped_parsed is not None and version_parsed is not None:
        return skipped_parsed == version_parsed
    return skipped.strip().lstrip("vV") == version.strip().lstrip("vV")


def mark_checked(
    state: dict[str, object],
    checked_at: float | None = None,
    skipped_version: str | None = None,
) -> dict[str, object]:
    """返回更新后的状态副本：记录检查时间，可选记录跳过的版本。"""
    updated = dict(state)
    updated["last_checked_at"] = time.time() if checked_at is None else checked_at
    if skipped_version:
        updated["skipped_version"] = skipped_version
    return updated


def is_self_update_supported() -> bool:
    """仅 Windows 下的 PyInstaller 打包版本支持应用内自替换。"""
    return os.name == "nt" and bool(getattr(sys, "frozen", False))


def can_write_install_dir(target: Path | None = None) -> bool:
    """检查当前 exe 所在目录是否可写（避免在 Program Files 下强行提权）。"""
    target_path = Path(target) if target is not None else Path(sys.executable)
    parent = target_path.parent
    if not parent.is_dir():
        return False
    try:
        with tempfile.NamedTemporaryFile(
            prefix=".wpt_write_", dir=parent, delete=True
        ):
            return True
    except OSError:
        return False


def build_update_script() -> str:
    """生成自替换批处理脚本。

    脚本只包含 ASCII 字符，路径通过环境变量传入，避免中文或空格路径在
    不同系统代码页下被错误解析；所有路径引用都使用双引号。
    """
    lines = [
        "@echo off",
        "setlocal EnableExtensions DisableDelayedExpansion",
        'set "WPT_PID=%WPT_UPDATE_PID%"',
        'set "WPT_TARGET=%WPT_UPDATE_TARGET%"',
        'set "WPT_SOURCE=%WPT_UPDATE_SOURCE%"',
        'set "WPT_LIST=%~dp0wait_%WPT_PID%.txt"',
        "if not defined WPT_PID goto :failed",
        "if not defined WPT_TARGET goto :failed",
        "if not defined WPT_SOURCE goto :failed",
        ":wait",
        'tasklist /FI "PID eq %WPT_PID%" /NH > "%WPT_LIST%" 2>nul',
        'findstr /C:"%WPT_PID%" "%WPT_LIST%" >nul',
        "if not errorlevel 1 (",
        "    ping -n 2 127.0.0.1 >nul",
        "    goto :wait",
        ")",
        'del "%WPT_LIST%" >nul 2>&1',
        "set /a WPT_ATTEMPTS=0",
        ":replace",
        'copy /Y "%WPT_SOURCE%" "%WPT_TARGET%" >nul 2>&1',
        "if not errorlevel 1 goto :launch",
        "set /a WPT_ATTEMPTS=WPT_ATTEMPTS+1",
        "if %WPT_ATTEMPTS% GEQ 30 goto :failed",
        "ping -n 2 127.0.0.1 >nul",
        "goto :replace",
        ":launch",
        'start "" "%WPT_TARGET%"',
        'del "%~f0" >nul 2>&1',
        "exit /b 0",
        ":failed",
        'if defined WPT_LIST del "%WPT_LIST%" >nul 2>&1',
        'if defined WPT_TARGET start "" "%WPT_TARGET%"',
        'del "%~f0" >nul 2>&1',
        "exit /b 1",
    ]
    return "\n".join(lines) + "\n"


def launch_update_installer(
    source: Path,
    *,
    target: Path | None = None,
    pid: int | None = None,
    script_dir: Path | None = None,
    popen=None,
) -> Path:
    """生成并启动独立的更新脚本；调用方随后应退出当前应用。"""
    if os.name != "nt":
        raise UpdateInstallError("应用内安装仅支持 Windows。")

    source_path = Path(source)
    if not source_path.is_file():
        raise UpdateInstallError("更新文件不存在，请重新下载。")
    target_path = Path(target) if target is not None else Path(sys.executable)
    if not target_path.is_file():
        raise UpdateInstallError("无法找到当前程序文件。")
    source_path = source_path.resolve()
    target_path = target_path.resolve()

    directory = Path(script_dir) if script_dir is not None else updates_dir()
    script_path = directory / (
        f"apply_update_{pid if pid is not None else os.getpid()}.cmd"
    )
    try:
        directory.mkdir(parents=True, exist_ok=True)
        script_path.write_text(build_update_script(), encoding="ascii")
    except OSError as exc:
        raise UpdateInstallError("无法创建更新脚本，请检查临时目录权限。") from exc

    env = os.environ.copy()
    for name in _PYINSTALLER_ENV_VARS:
        env.pop(name, None)
    env.update(
        {
            "WPT_UPDATE_PID": str(pid if pid is not None else os.getpid()),
            "WPT_UPDATE_TARGET": str(target_path),
            "WPT_UPDATE_SOURCE": str(source_path),
        }
    )
    creationflags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(
        subprocess, "CREATE_NEW_PROCESS_GROUP", 0
    )
    command = [
        os.environ.get("COMSPEC") or "cmd.exe",
        "/d",
        "/c",
        str(script_path),
    ]
    try:
        (popen or subprocess.Popen)(
            command,
            env=env,
            cwd=str(directory),
            creationflags=creationflags,
            close_fds=True,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception as exc:
        _remove_quietly(script_path)
        raise UpdateInstallError(f"无法启动更新程序：{exc}") from exc
    return script_path
