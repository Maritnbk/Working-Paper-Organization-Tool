"""应用检查更新：GitHub Releases 查询、版本比较与本地检查状态。

本模块只依赖标准库，不导入 tkinter，便于在无界面环境和单元测试中使用。
"""

from __future__ import annotations

import json
import os
import re
import ssl
import time
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path

REPO = "Maritnbk/Working-Paper-Organization-Tool"
RELEASES_API_URL = f"https://api.github.com/repos/{REPO}/releases/latest"
RELEASES_PAGE_URL = f"https://github.com/{REPO}/releases/latest"

REQUEST_TIMEOUT = 8.0
MAX_RESPONSE_BYTES = 1024 * 1024
AUTO_CHECK_INTERVAL = 24 * 60 * 60

STATE_DIR_NAME = "WorkingPaperTool"
STATE_FILE_NAME = "update_state.json"

_VERSION_RE = re.compile(r"^v?(\d+)\.(\d+)\.(\d+)(?:[-+].*)?$")


class UpdateCheckError(Exception):
    """检查更新失败；异常消息可直接展示给用户。"""


@dataclass(frozen=True)
class ReleaseAsset:
    name: str
    download_url: str
    size: int = 0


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


def select_download_url(release: dict, latest_version: str) -> str:
    """优先选择与版本匹配的 Windows exe 附件，否则回退 Release 页面。"""
    assets = release.get("assets")
    if not isinstance(assets, list):
        assets = []
    expected = f"Working-Paper-Organization-Tool-v{latest_version}.exe".lower()
    first_exe = ""
    for asset in assets:
        if not isinstance(asset, dict):
            continue
        name = str(asset.get("name") or "")
        url = str(asset.get("browser_download_url") or "")
        if not url:
            continue
        if name.lower() == expected:
            return url
        if not first_exe and name.lower().endswith(".exe"):
            first_exe = url
    if first_exe:
        return first_exe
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
    return UpdateCheckResult(
        status=status,
        current_version=current_version,
        latest_version=latest_version,
        release_url=str(release.get("html_url") or RELEASES_PAGE_URL),
        release_notes=release_notes,
        download_url=select_download_url(release, latest_version),
        published_at=published_at if isinstance(published_at, str) else "",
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
