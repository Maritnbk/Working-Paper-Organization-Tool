"""检查更新逻辑测试（不访问网络）。"""

from __future__ import annotations

import json
import hashlib
import os
import tempfile
import threading
import unittest
import urllib.error
from pathlib import Path
from unittest.mock import patch

from organizer import updater
from organizer.updater import (
    DOWNLOAD_CHUNK_SIZE,
    MAX_RESPONSE_BYTES,
    MAX_CHECKSUM_BYTES,
    ReleaseAsset,
    UpdateDownloadCancelled,
    UpdateDownloadError,
    UpdateInstallError,
    UpdateCheckError,
    build_update_script,
    build_result,
    can_write_install_dir,
    check_for_update,
    download_update,
    fetch_checksum_file,
    fetch_latest_release,
    is_newer,
    is_self_update_supported,
    is_version_skipped,
    launch_update_installer,
    load_state,
    mark_checked,
    parse_checksums,
    parse_version,
    proxied_download_url,
    save_state,
    select_release_asset,
    select_download_url,
    select_checksums_url,
    should_auto_check,
)
from organizer.version import APP_VERSION

_PATH_IMPL = type(Path("."))


class _FakeResponse:
    def __init__(self, body: bytes) -> None:
        self._body = body

    def __enter__(self) -> "_FakeResponse":
        return self

    def __exit__(self, *args: object) -> bool:
        return False

    def read(self, size: int = -1) -> bytes:
        if size < 0:
            return self._body
        return self._body[:size]


class _FakeOpener:
    def __init__(self, body: bytes | None = None, exc: Exception | None = None) -> None:
        self.body = body
        self.exc = exc
        self.calls: list[tuple[object, float | None]] = []

    def __call__(self, request: object, timeout: float | None = None) -> _FakeResponse:
        self.calls.append((request, timeout))
        if self.exc is not None:
            raise self.exc
        return _FakeResponse(self.body or b"{}")


class _StreamResponse:
    headers: dict[str, str] = {}

    def __init__(self, body: bytes) -> None:
        self._body = body
        self._pos = 0

    def __enter__(self) -> "_StreamResponse":
        return self

    def __exit__(self, *args: object) -> bool:
        return False

    def read(self, size: int = -1) -> bytes:
        if size < 0:
            size = len(self._body) - self._pos
        chunk = self._body[self._pos : self._pos + size]
        self._pos += len(chunk)
        return chunk


class _UrlOpener:
    def __init__(self, responses: dict[str, bytes]) -> None:
        self.responses = responses
        self.calls: list[str] = []

    def __call__(self, request: object, timeout: float | None = None) -> _StreamResponse:
        self.calls.append(request.full_url)  # type: ignore[attr-defined]
        return _StreamResponse(self.responses[request.full_url])  # type: ignore[attr-defined]


class _RangeResponse:
    def __init__(
        self,
        body: bytes,
        headers: dict[str, str],
        status: int,
    ) -> None:
        self._body = body
        self._pos = 0
        self.headers = headers
        self.status = status

    def __enter__(self) -> "_RangeResponse":
        return self

    def __exit__(self, *args: object) -> bool:
        return False

    def read(self, size: int = -1) -> bytes:
        if size < 0:
            size = len(self._body) - self._pos
        chunk = self._body[self._pos : self._pos + size]
        self._pos += len(chunk)
        return chunk


class _RangeOpener:
    """支持 Range 的假 opener；support_ranges=False 时模拟忽略 Range。"""

    def __init__(self, body: bytes, *, support_ranges: bool = True) -> None:
        self.body = body
        self.support_ranges = support_ranges
        self.calls: list[str | None] = []
        self._lock = threading.Lock()

    def __call__(
        self, request: object, timeout: float | None = None
    ) -> _RangeResponse:
        range_value = request.headers.get("Range")  # type: ignore[attr-defined]
        with self._lock:
            self.calls.append(range_value)
        if range_value and self.support_ranges:
            start_text, end_text = range_value[len("bytes=") :].split("-")
            start, end = int(start_text), int(end_text)
            chunk = self.body[start : end + 1]
            return _RangeResponse(
                chunk,
                {
                    "Content-Range": f"bytes {start}-{end}/{len(self.body)}",
                    "Content-Length": str(len(chunk)),
                },
                206,
            )
        return _RangeResponse(
            self.body,
            {"Content-Length": str(len(self.body))},
            200,
        )


class _FlakyRangeResponse(_RangeResponse):
    def __init__(
        self,
        body: bytes,
        headers: dict[str, str],
        status: int,
        fail_after: int,
    ) -> None:
        super().__init__(body, headers, status)
        self._fail_after = fail_after
        self._delivered = 0

    def read(self, size: int = -1) -> bytes:
        if self._fail_after is not None:
            if self._delivered >= self._fail_after:
                self._fail_after = None
                raise TimeoutError("simulated read timeout")
            limit = self._fail_after - self._delivered
            if size < 0 or size > limit:
                size = limit
        chunk = super().read(size)
        self._delivered += len(chunk)
        return chunk


class _FlakyRangeOpener(_RangeOpener):
    """可模拟连接超时或读取中途超时的 Range opener。"""

    def __init__(
        self,
        body: bytes,
        *,
        fail_open_calls: int = 0,
        fail_read_after: int | None = None,
    ) -> None:
        super().__init__(body)
        self.fail_open_calls = fail_open_calls
        self.fail_read_after = fail_read_after
        self.attempts = 0
        self._read_failed = False
        self._counter = 0
        self._counter_lock = threading.Lock()

    def __call__(
        self, request: object, timeout: float | None = None
    ) -> _RangeResponse:
        with self._counter_lock:
            self.attempts += 1
            index = self._counter
            self._counter += 1
        if index < self.fail_open_calls:
            raise TimeoutError("simulated open timeout")
        response = super().__call__(request, timeout)
        if self.fail_read_after is not None:
            with self._counter_lock:
                if not self._read_failed:
                    self._read_failed = True
                    return _FlakyRangeResponse(
                        response._body,
                        response.headers,
                        response.status,
                        self.fail_read_after,
                    )
        return response


def _release_payload(**overrides: object) -> dict:
    payload: dict = {
        "tag_name": "v1.1.0",
        "html_url": "https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.1.0",
        "body": "修复问题\n新增功能",
        "published_at": "2026-12-29T00:00:00Z",
        "assets": [
            {
                "name": "Working-Paper-Organization-Tool-v1.1.0.exe",
                "browser_download_url": "https://example.com/v1.1.0.exe",
                "size": 123,
            }
        ],
    }
    payload.update(overrides)
    return payload


class VersionTests(unittest.TestCase):
    def test_parse_version(self):
        self.assertEqual(parse_version("1.2.3"), (1, 2, 3))
        self.assertEqual(parse_version("v1.2.3"), (1, 2, 3))
        self.assertEqual(parse_version("v1.2.3-beta.1"), (1, 2, 3))
        self.assertEqual(parse_version("1.2.3+build.5"), (1, 2, 3))
        self.assertIsNone(parse_version("1.2"))
        self.assertIsNone(parse_version(""))
        self.assertIsNone(parse_version("vabc"))
        self.assertIsNone(parse_version(None))  # type: ignore[arg-type]

    def test_is_newer(self):
        self.assertTrue(is_newer("1.0.1", "1.0.0"))
        self.assertTrue(is_newer("v1.10.0", "1.9.9"))
        self.assertFalse(is_newer("1.0.0", "1.0.0"))
        self.assertFalse(is_newer("0.9.0", "1.0.0"))
        self.assertFalse(is_newer("bad", "1.0.0"))
        self.assertFalse(is_newer("1.0.1", "bad"))

    def test_app_version_is_valid(self):
        self.assertIsNotNone(parse_version(APP_VERSION))

    def test_cli_version_uses_shared_constant(self):
        from organizer.cli import build_parser

        action = next(
            a for a in build_parser()._actions if "--version" in a.option_strings
        )
        self.assertEqual(action.version, APP_VERSION)


class ResultTests(unittest.TestCase):
    def test_build_result_update_available(self):
        result = build_result("1.0.0", _release_payload())
        self.assertEqual(result.status, "update_available")
        self.assertEqual(result.current_version, "1.0.0")
        self.assertEqual(result.latest_version, "1.1.0")
        self.assertEqual(result.download_url, "https://example.com/v1.1.0.exe")
        self.assertIn("修复问题", result.release_notes)
        self.assertEqual(result.published_at, "2026-12-29T00:00:00Z")
        self.assertIsNone(result.error)

    def test_build_result_up_to_date(self):
        result = build_result("1.1.0", _release_payload())
        self.assertEqual(result.status, "up_to_date")
        self.assertEqual(result.latest_version, "1.1.0")

    def test_build_result_invalid_tag(self):
        result = build_result("1.0.0", _release_payload(tag_name="nightly"))
        self.assertEqual(result.status, "error")
        self.assertIn("无法解析最新版本号", result.error or "")

    def test_build_result_invalid_current(self):
        result = build_result("bad", _release_payload())
        self.assertEqual(result.status, "error")
        self.assertIn("无法解析当前版本号", result.error or "")

    def test_build_result_missing_fields(self):
        result = build_result("1.0.0", {"tag_name": "v1.2.0"})
        self.assertEqual(result.status, "update_available")
        self.assertEqual(result.release_notes, "")
        self.assertEqual(result.published_at, "")
        self.assertEqual(result.download_url, updater.RELEASES_PAGE_URL)
        self.assertEqual(result.release_url, updater.RELEASES_PAGE_URL)

    def test_select_download_url_prefers_matching_exe(self):
        release = _release_payload(
            assets=[
                {"name": "other.exe", "browser_download_url": "https://example.com/other.exe"},
                {
                    "name": "working-paper-organization-tool-v1.1.0.exe",
                    "browser_download_url": "https://example.com/match.exe",
                },
            ]
        )
        self.assertEqual(
            select_download_url(release, "1.1.0"), "https://example.com/match.exe"
        )

    def test_select_download_url_falls_back_to_first_exe(self):
        release = _release_payload(
            assets=[
                {"name": "notes.txt", "browser_download_url": "https://example.com/notes.txt"},
                {"name": "something.exe", "browser_download_url": "https://example.com/a.exe"},
                {"name": "another.exe", "browser_download_url": "https://example.com/b.exe"},
            ]
        )
        self.assertEqual(select_download_url(release, "1.1.0"), "https://example.com/a.exe")

    def test_select_download_url_falls_back_to_html_url(self):
        release = _release_payload(assets=[])
        self.assertEqual(
            select_download_url(release, "1.1.0"), release["html_url"]
        )


class FetchTests(unittest.TestCase):
    def test_fetch_success_sets_headers(self):
        opener = _FakeOpener(json.dumps(_release_payload()).encode("utf-8"))
        data = fetch_latest_release(timeout=3.0, opener=opener, user_agent="Test/1.0")
        self.assertEqual(data["tag_name"], "v1.1.0")
        request, timeout = opener.calls[0]
        self.assertEqual(timeout, 3.0)
        self.assertEqual(request.get_header("User-agent"), "Test/1.0")
        self.assertEqual(
            request.get_header("Accept"), "application/vnd.github+json"
        )

    def test_check_for_update_success(self):
        opener = _FakeOpener(json.dumps(_release_payload()).encode("utf-8"))
        result = check_for_update("1.0.0", opener=opener)
        self.assertEqual(result.status, "update_available")
        self.assertEqual(result.latest_version, "1.1.0")

    def test_http_error_messages(self):
        cases = {
            403: "请求过于频繁",
            429: "请求过于频繁",
            404: "未找到可用的发布版本",
            500: "HTTP 500",
        }
        for code, expected in cases.items():
            with self.subTest(code=code):
                exc = urllib.error.HTTPError(
                    updater.RELEASES_API_URL, code, "error", {}, None
                )
                try:
                    result = check_for_update("1.0.0", opener=_FakeOpener(exc=exc))
                finally:
                    exc.close()
                self.assertEqual(result.status, "error")
                self.assertIn(expected, result.error or "")

    def test_network_errors(self):
        result = check_for_update(
            "1.0.0", opener=_FakeOpener(exc=urllib.error.URLError("offline"))
        )
        self.assertEqual(result.status, "error")
        self.assertIn("网络连接失败", result.error or "")

        timeout = urllib.error.URLError(TimeoutError("timed out"))
        result = check_for_update("1.0.0", opener=_FakeOpener(exc=timeout))
        self.assertEqual(result.status, "error")
        self.assertIn("超时", result.error or "")

        result = check_for_update(
            "1.0.0", opener=_FakeOpener(exc=TimeoutError("timed out"))
        )
        self.assertEqual(result.status, "error")
        self.assertIn("超时", result.error or "")

    def test_invalid_json(self):
        result = check_for_update("1.0.0", opener=_FakeOpener(b"not json"))
        self.assertEqual(result.status, "error")
        self.assertIn("解析失败", result.error or "")

    def test_non_dict_json(self):
        result = check_for_update("1.0.0", opener=_FakeOpener(b"[]"))
        self.assertEqual(result.status, "error")
        self.assertIn("格式异常", result.error or "")

    def test_oversized_response(self):
        opener = _FakeOpener(b"x" * (MAX_RESPONSE_BYTES + 1))
        with self.assertRaises(UpdateCheckError):
            fetch_latest_release(opener=opener)


class DownloadTests(unittest.TestCase):
    def test_split_ranges_and_thread_limits(self):
        self.assertEqual(updater.DOWNLOAD_MAX_THREADS, 32)
        self.assertEqual(
            updater._split_ranges(10, 3),
            [(0, 3), (4, 6), (7, 9)],
        )
        self.assertEqual(updater._split_ranges(10, 1), [(0, 9)])
        self.assertEqual(
            updater._resolve_download_threads(0, 99),
            updater.DOWNLOAD_MAX_THREADS,
        )
        self.assertEqual(updater._resolve_download_threads(1024, 99), 1)
        self.assertEqual(
            updater._resolve_download_threads(1024 * 1024, 99), 4
        )
        max_threads = updater.DOWNLOAD_MAX_THREADS
        self.assertEqual(
            updater._resolve_download_threads(1024 * 1024 * 1024, 99),
            max_threads,
        )
        self.assertEqual(
            updater._resolve_download_threads(1024 * 1024 * 1024, None), 32
        )

    def test_retry_delay_uses_random_jitter(self):
        with (
            patch.object(updater, "DOWNLOAD_RETRY_DELAY", 1.0),
            patch.object(updater, "DOWNLOAD_RETRY_MAX_DELAY", 5.0),
            patch.object(
                updater.random, "uniform", return_value=0.0
            ) as jitter,
        ):
            updater._wait_before_retry(3, None, threading.Event())
        jitter.assert_called_once_with(2.0, 4.0)

    def test_download_update_parallel_ranges(self):
        body = bytes(range(256)) * 4096  # 1 MiB
        digest = hashlib.sha256(body).hexdigest()
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
            sha256=digest,
        )
        progress: list[tuple[int, int]] = []
        with tempfile.TemporaryDirectory() as td:
            opener = _RangeOpener(body)
            result = download_update(
                asset,
                dest_dir=Path(td),
                opener=opener,
                threads=4,
                progress_callback=lambda d, t: progress.append((d, t)),
            )
            self.assertEqual(len(opener.calls), 4)
            self.assertTrue(
                all(call and call.startswith("bytes=") for call in opener.calls)
            )
            self.assertEqual(result.path.read_bytes(), body)
            self.assertEqual(result.sha256, digest)
            self.assertEqual(progress[0], (0, len(body)))
            self.assertEqual(progress[-1], (len(body), len(body)))
            self.assertFalse(result.path.with_name("app.exe.part").exists())

    def test_download_update_retries_timed_out_range_open(self):
        body = bytes(range(256)) * 4096  # 1 MiB
        digest = hashlib.sha256(body).hexdigest()
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
            sha256=digest,
        )
        with tempfile.TemporaryDirectory() as td:
            opener = _FlakyRangeOpener(body, fail_open_calls=1)
            with patch.object(updater, "DOWNLOAD_RETRY_DELAY", 0.0):
                result = download_update(
                    asset,
                    dest_dir=Path(td),
                    opener=opener,
                    threads=4,
                )
            self.assertGreater(opener.attempts, 4)
            self.assertEqual(result.path.read_bytes(), body)
            self.assertEqual(result.sha256, digest)
            self.assertFalse(result.path.with_name("app.exe.part").exists())

    def test_download_update_resumes_range_after_midstream_timeout(self):
        body = bytes(range(256)) * 4096  # 1 MiB
        digest = hashlib.sha256(body).hexdigest()
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
            sha256=digest,
        )
        fail_after = 100_000
        with tempfile.TemporaryDirectory() as td:
            opener = _FlakyRangeOpener(body, fail_read_after=fail_after)
            with patch.object(updater, "DOWNLOAD_RETRY_DELAY", 0.0):
                result = download_update(
                    asset,
                    dest_dir=Path(td),
                    opener=opener,
                    threads=4,
                )
            self.assertGreater(opener.attempts, 4)
            first = opener.calls[0]
            self.assertIsNotNone(first)
            start_text, end_text = first[len("bytes=") :].split("-")
            retry_range = (
                f"bytes={int(start_text) + fail_after}-{end_text}"
            )
            self.assertIn(retry_range, opener.calls)
            self.assertEqual(result.path.read_bytes(), body)
            self.assertEqual(result.sha256, digest)
            self.assertFalse(result.path.with_name("app.exe.part").exists())

    def test_download_update_fails_after_range_retries_exhausted(self):
        body = bytes(range(256)) * 4096  # 1 MiB
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
        )
        with tempfile.TemporaryDirectory() as td:
            opener = _FlakyRangeOpener(body, fail_open_calls=1_000_000)
            with patch.object(updater, "DOWNLOAD_RETRY_DELAY", 0.0):
                with self.assertRaises(UpdateDownloadError) as ctx:
                    download_update(
                        asset,
                        dest_dir=Path(td),
                        opener=opener,
                        threads=4,
                    )
            self.assertIn("自动重试", str(ctx.exception))
            self.assertGreaterEqual(
                opener.attempts, updater.DOWNLOAD_MAX_RETRIES + 1
            )
            self.assertFalse((Path(td) / "app.exe").exists())
            self.assertFalse((Path(td) / "app.exe.part").exists())

    def test_download_update_falls_back_without_range_support(self):
        body = bytes(range(256)) * 4096  # 1 MiB
        digest = hashlib.sha256(body).hexdigest()
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
            sha256=digest,
        )
        progress: list[tuple[int, int]] = []
        with tempfile.TemporaryDirectory() as td:
            opener = _RangeOpener(body, support_ranges=False)
            result = download_update(
                asset,
                dest_dir=Path(td),
                opener=opener,
                threads=4,
                progress_callback=lambda d, t: progress.append((d, t)),
            )
            self.assertTrue(any(call is None for call in opener.calls))
            self.assertGreaterEqual(sum(1 for call in opener.calls if call), 1)
            self.assertEqual(result.path.read_bytes(), body)
            self.assertEqual(result.sha256, digest)
            self.assertEqual(progress[0], (0, len(body)))
            self.assertEqual(progress[-1], (len(body), len(body)))
            self.assertFalse(result.path.with_name("app.exe.part").exists())

    def test_download_update_respects_preset_cancel_in_parallel(self):
        body = bytes(range(256)) * 4096  # 1 MiB
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
        )
        event = threading.Event()
        event.set()
        with tempfile.TemporaryDirectory() as td:
            opener = _RangeOpener(body)
            with self.assertRaises(UpdateDownloadCancelled):
                download_update(
                    asset,
                    dest_dir=Path(td),
                    opener=opener,
                    threads=4,
                    cancel_event=event,
                )
            self.assertFalse((Path(td) / "app.exe").exists())
            self.assertFalse((Path(td) / "app.exe.part").exists())

    def test_proxied_download_url_prefixes_github_asset(self):
        original = (
            "https://github.com/Maritnbk/Working-Paper-Organization-Tool/"
            "releases/download/v1.1.0/Working-Paper-Organization-Tool-v1.1.0.exe"
        )
        self.assertEqual(
            proxied_download_url(original),
            f"https://gh-proxy.org/{original}",
        )

    def test_proxied_download_url_leaves_other_urls_unchanged(self):
        for url in (
            "https://example.com/v1.1.0.exe",
            "https://api.github.com/repos/Maritnbk/Working-Paper-Organization-Tool/releases/latest",
            "",
        ):
            with self.subTest(url=url):
                self.assertEqual(proxied_download_url(url), url)

    def test_proxied_download_url_is_idempotent(self):
        prefixed = (
            "https://gh-proxy.org/https://github.com/Maritnbk/"
            "Working-Paper-Organization-Tool/releases/download/v1.1.0/app.exe"
        )
        self.assertEqual(proxied_download_url(prefixed), prefixed)

    def test_build_result_prefixes_github_asset_and_checksums(self):
        base = (
            "https://github.com/Maritnbk/Working-Paper-Organization-Tool/"
            "releases/download/v1.1.0/"
        )
        release = _release_payload(
            assets=[
                {
                    "name": "Working-Paper-Organization-Tool-v1.1.0.exe",
                    "browser_download_url": base + "Working-Paper-Organization-Tool-v1.1.0.exe",
                    "size": 42,
                },
                {
                    "name": "SHA256SUMS.txt",
                    "browser_download_url": base + "SHA256SUMS.txt",
                },
            ]
        )
        result = build_result("1.0.0", release)
        self.assertEqual(
            result.download_url,
            f"https://gh-proxy.org/{base}Working-Paper-Organization-Tool-v1.1.0.exe",
        )
        self.assertEqual(
            result.checksums_url,
            f"https://gh-proxy.org/{base}SHA256SUMS.txt",
        )
        self.assertEqual(result.release_url, release["html_url"])

    def test_download_update_uses_proxied_github_url(self):
        body = b"exe-content" * 4
        digest = hashlib.sha256(body).hexdigest()
        raw_url = (
            "https://github.com/Maritnbk/Working-Paper-Organization-Tool/"
            "releases/download/v1.1.0/app.exe"
        )
        proxied_url = f"https://gh-proxy.org/{raw_url}"
        asset = ReleaseAsset(
            name="app.exe",
            download_url=raw_url,
            size=len(body),
            sha256=digest,
        )
        with tempfile.TemporaryDirectory() as td:
            opener = _UrlOpener({proxied_url: body})
            result = download_update(asset, dest_dir=Path(td), opener=opener)
            self.assertEqual(opener.calls, [proxied_url])
            self.assertEqual(result.sha256, digest)

    def test_download_update_fetches_checksums_via_proxy(self):
        body = b"x" * 10
        digest = hashlib.sha256(body).hexdigest()
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
        )
        raw_checksums_url = (
            "https://github.com/Maritnbk/Working-Paper-Organization-Tool/"
            "releases/download/v1.1.0/SHA256SUMS.txt"
        )
        proxied_checksums_url = f"https://gh-proxy.org/{raw_checksums_url}"
        with tempfile.TemporaryDirectory() as td:
            opener = _UrlOpener(
                {
                    proxied_checksums_url: f"{digest}  app.exe\n".encode("utf-8"),
                    "https://example.com/app.exe": body,
                }
            )
            result = download_update(
                asset,
                dest_dir=Path(td),
                checksums_url=raw_checksums_url,
                opener=opener,
            )
            self.assertEqual(opener.calls[0], proxied_checksums_url)
            self.assertTrue(result.checksum_verified)
            self.assertEqual(result.sha256, digest)

    def test_select_release_asset_and_checksums(self):
        digest = "a" * 64
        release = _release_payload(
            assets=[
                {
                    "name": "Working-Paper-Organization-Tool-v1.1.0.exe",
                    "browser_download_url": "https://example.com/app.exe",
                    "size": 42,
                    "digest": f"sha256:{digest}",
                },
                {
                    "name": "SHA256SUMS.txt",
                    "browser_download_url": "https://example.com/SHA256SUMS.txt",
                },
            ]
        )
        asset = select_release_asset(release, "1.1.0")
        self.assertIsNotNone(asset)
        self.assertEqual(asset.name, "Working-Paper-Organization-Tool-v1.1.0.exe")
        self.assertEqual(asset.size, 42)
        self.assertEqual(asset.sha256, digest)
        self.assertEqual(
            select_checksums_url(release), "https://example.com/SHA256SUMS.txt"
        )
        result = build_result("1.0.0", release)
        self.assertEqual(result.asset_name, asset.name)
        self.assertEqual(result.asset_size, 42)
        self.assertEqual(result.asset_sha256, digest)
        self.assertEqual(
            result.checksums_url, "https://example.com/SHA256SUMS.txt"
        )

    def test_parse_checksums(self):
        digest = "b" * 64
        other = "c" * 64
        parsed = parse_checksums(
            "\n".join(
                [
                    f"{digest}  Working-Paper-Organization-Tool-v1.1.0.exe",
                    f"{other} *dir/other.EXE",
                    "bad-line",
                    "z" * 64 + "  ignored.exe",
                ]
            )
        )
        self.assertEqual(
            parsed["working-paper-organization-tool-v1.1.0.exe"], digest
        )
        self.assertEqual(parsed["other.exe"], other)
        self.assertNotIn("ignored.exe", parsed)

    def test_download_update_success(self):
        body = b"exe-content" * 100
        digest = hashlib.sha256(body).hexdigest()
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
            sha256=digest,
        )
        progress: list[tuple[int, int]] = []
        with tempfile.TemporaryDirectory() as td:
            opener = _UrlOpener({"https://example.com/app.exe": body})
            result = download_update(
                asset,
                dest_dir=Path(td),
                opener=opener,
                progress_callback=lambda d, t: progress.append((d, t)),
            )
            self.assertEqual(result.path, Path(td) / "app.exe")
            self.assertTrue(result.path.is_file())
            self.assertEqual(result.path.read_bytes(), body)
            self.assertEqual(result.size, len(body))
            self.assertEqual(result.sha256, digest)
            self.assertTrue(result.checksum_verified)
            self.assertFalse(result.path.with_name("app.exe.part").exists())
            self.assertEqual(progress[0], (0, len(body)))
            self.assertEqual(progress[-1], (len(body), len(body)))

    def test_download_update_uses_checksum_file(self):
        body = b"x" * 10
        digest = hashlib.sha256(body).hexdigest()
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
        )
        with tempfile.TemporaryDirectory() as td:
            opener = _UrlOpener(
                {
                    "https://example.com/SHA256SUMS.txt": (
                        f"{digest}  app.exe\n"
                    ).encode("utf-8"),
                    "https://example.com/app.exe": body,
                }
            )
            result = download_update(
                asset,
                dest_dir=Path(td),
                checksums_url="https://example.com/SHA256SUMS.txt",
                opener=opener,
            )
            self.assertTrue(result.checksum_verified)
            self.assertEqual(result.sha256, digest)

    def test_download_update_rejects_bad_checksum_and_cleans_part(self):
        body = b"x" * 10
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
            sha256="0" * 64,
        )
        with tempfile.TemporaryDirectory() as td:
            opener = _UrlOpener({"https://example.com/app.exe": body})
            with self.assertRaises(UpdateDownloadError):
                download_update(asset, dest_dir=Path(td), opener=opener)
            self.assertFalse((Path(td) / "app.exe").exists())
            self.assertFalse((Path(td) / "app.exe.part").exists())

    def test_download_update_rejects_size_mismatch(self):
        body = b"x" * 10
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=11,
        )
        with tempfile.TemporaryDirectory() as td:
            opener = _UrlOpener({"https://example.com/app.exe": body})
            with self.assertRaises(UpdateDownloadError):
                download_update(asset, dest_dir=Path(td), opener=opener)
            self.assertFalse((Path(td) / "app.exe").exists())

    def test_download_update_cancel(self):
        body = b"x" * (DOWNLOAD_CHUNK_SIZE * 3)
        asset = ReleaseAsset(
            name="app.exe",
            download_url="https://example.com/app.exe",
            size=len(body),
        )
        event = threading.Event()

        def progress(downloaded: int, total: int) -> None:
            if downloaded:
                event.set()

        with tempfile.TemporaryDirectory() as td:
            opener = _UrlOpener({"https://example.com/app.exe": body})
            with self.assertRaises(UpdateDownloadCancelled):
                download_update(
                    asset,
                    dest_dir=Path(td),
                    opener=opener,
                    progress_callback=progress,
                    cancel_event=event,
                )
            self.assertFalse((Path(td) / "app.exe").exists())
            self.assertFalse((Path(td) / "app.exe.part").exists())

    def test_download_update_rejects_non_exe(self):
        asset = ReleaseAsset(
            name="app.zip",
            download_url="https://example.com/app.zip",
            size=10,
        )
        with tempfile.TemporaryDirectory() as td:
            with self.assertRaises(UpdateDownloadError):
                download_update(asset, dest_dir=Path(td))

    def test_fetch_checksum_file_rejects_oversized(self):
        opener = _FakeOpener(b"x" * (MAX_CHECKSUM_BYTES + 1))
        with self.assertRaises(UpdateDownloadError):
            fetch_checksum_file(
                "https://example.com/SHA256SUMS.txt", opener=opener
            )


class InstallTests(unittest.TestCase):
    def test_build_update_script_is_ascii_and_quoted(self):
        script = build_update_script()
        script.encode("ascii")
        self.assertIn('copy /Y "%WPT_SOURCE%" "%WPT_TARGET%"', script)
        self.assertIn('tasklist /FI "PID eq %WPT_PID%"', script)
        self.assertIn('findstr /C:"%WPT_PID%" "%WPT_LIST%"', script)
        self.assertIn('start "" "%WPT_TARGET%"', script)
        self.assertIn('del "%~f0"', script)

    def test_launch_update_installer(self):
        calls: list[tuple[object, dict]] = []

        def fake_popen(command, **kwargs):
            calls.append((command, kwargs))
            return object()

        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "new.exe"
            target = Path(td) / "current.exe"
            source.write_bytes(b"new")
            target.write_bytes(b"old")
            with patch.dict(
                os.environ,
                {
                    "_MEIPASS": "C:/temp/_MEIold",
                    "_MEIPASS2": "C:/temp/_MEIold",
                    "_PYI_APPLICATION_HOME_DIR": "C:/temp/_MEIold",
                    "_PYI_ARCHIVE_FILE": "C:/temp/app.exe",
                    "_PYI_PARENT_PROCESS_LEVEL": "1",
                    "_PYI_SPLASH_IPC": "123",
                },
            ), patch.object(updater, "Path", _PATH_IMPL), patch.object(
                updater.os, "name", "nt"
            ):
                script = launch_update_installer(
                    source,
                    target=target,
                    pid=123,
                    script_dir=Path(td),
                    popen=fake_popen,
                )
            self.assertEqual(script, Path(td) / "apply_update_123.cmd")
            self.assertTrue(script.is_file())
            script.read_text(encoding="ascii")
            self.assertEqual(len(calls), 1)
            command, kwargs = calls[0]
            self.assertEqual(command[-1], str(script))
            self.assertEqual(kwargs["env"]["WPT_UPDATE_PID"], "123")
            self.assertEqual(kwargs["env"]["WPT_UPDATE_TARGET"], str(target))
            self.assertEqual(kwargs["env"]["WPT_UPDATE_SOURCE"], str(source))
            self.assertEqual(kwargs["cwd"], str(Path(td)))
            for name in updater._PYINSTALLER_ENV_VARS:
                self.assertNotIn(name, kwargs["env"])
            self.assertEqual(kwargs["stdin"], updater.subprocess.DEVNULL)

    def test_launch_update_installer_requires_windows(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "new.exe"
            source.write_bytes(b"new")
            with patch.object(updater.os, "name", "posix"):
                with self.assertRaises(UpdateInstallError):
                    launch_update_installer(
                        source,
                        target=source,
                        script_dir=Path(td),
                        popen=lambda *a, **k: None,
                    )

    def test_can_write_install_dir(self):
        with tempfile.TemporaryDirectory() as td:
            target = Path(td) / "app.exe"
            target.write_bytes(b"x")
            self.assertTrue(can_write_install_dir(target))
            self.assertFalse(
                can_write_install_dir(Path(td) / "missing" / "app.exe")
            )

    def test_is_self_update_supported(self):
        with patch.object(updater.os, "name", "posix"):
            self.assertFalse(is_self_update_supported())
        with patch.object(updater.os, "name", "nt"):
            with patch.object(updater.sys, "frozen", True, create=True):
                self.assertTrue(is_self_update_supported())


class StateTests(unittest.TestCase):
    def test_load_save_round_trip(self):
        with tempfile.TemporaryDirectory() as td:
            with patch.dict(os.environ, {"APPDATA": td}):
                state = mark_checked({}, checked_at=100.0, skipped_version="1.1.0")
                self.assertTrue(save_state(state))
                loaded = load_state()
                self.assertEqual(loaded["last_checked_at"], 100.0)
                self.assertEqual(loaded["skipped_version"], "1.1.0")

    def test_load_missing_or_corrupt(self):
        with tempfile.TemporaryDirectory() as td:
            with patch.dict(os.environ, {"APPDATA": td}):
                self.assertEqual(load_state(), {})
                path = updater.state_path()
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_text("not json", encoding="utf-8")
                self.assertEqual(load_state(), {})
                path.write_text("[]", encoding="utf-8")
                self.assertEqual(load_state(), {})
                path.write_text(
                    json.dumps({"last_checked_at": "x", "skipped_version": 1}),
                    encoding="utf-8",
                )
                self.assertEqual(load_state(), {})

    def test_should_auto_check(self):
        self.assertTrue(should_auto_check({}))
        self.assertTrue(should_auto_check({"last_checked_at": "bad"}))
        self.assertFalse(
            should_auto_check({"last_checked_at": 1000.0}, now=1000.0 + 10)
        )
        self.assertTrue(
            should_auto_check({"last_checked_at": 1000.0}, now=1000.0 + 86400)
        )
        self.assertTrue(
            should_auto_check({"last_checked_at": 2000.0}, now=1000.0)
        )

    def test_is_version_skipped(self):
        self.assertTrue(is_version_skipped({"skipped_version": "1.1.0"}, "v1.1.0"))
        self.assertFalse(is_version_skipped({"skipped_version": "1.1.0"}, "1.1.1"))
        self.assertFalse(is_version_skipped({}, "1.1.0"))
        self.assertTrue(is_version_skipped({"skipped_version": "nightly"}, "nightly"))

    def test_mark_checked_preserves_skipped_version(self):
        updated = mark_checked(
            {"skipped_version": "1.1.0"}, checked_at=123.0
        )
        self.assertEqual(updated["last_checked_at"], 123.0)
        self.assertEqual(updated["skipped_version"], "1.1.0")


if __name__ == "__main__":
    unittest.main()
