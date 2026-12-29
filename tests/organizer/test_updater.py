"""检查更新逻辑测试（不访问网络）。"""

from __future__ import annotations

import json
import os
import tempfile
import unittest
import urllib.error
from pathlib import Path
from unittest.mock import patch

from organizer import updater
from organizer.updater import (
    MAX_RESPONSE_BYTES,
    UpdateCheckError,
    build_result,
    check_for_update,
    fetch_latest_release,
    is_newer,
    is_version_skipped,
    load_state,
    mark_checked,
    parse_version,
    save_state,
    select_download_url,
    should_auto_check,
)
from organizer.version import APP_VERSION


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
