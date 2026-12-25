"""sync_upstream.py 的离线单元测试。"""

from __future__ import annotations

import io
import json
import os
import socket
import ssl
import tempfile
import unittest
import urllib.error
from pathlib import Path
from unittest import mock

import sync_upstream


class _FakeResponse:
    def __init__(self, payload: bytes) -> None:
        self._payload = payload

    def read(self) -> bytes:
        return self._payload

    def __enter__(self) -> _FakeResponse:
        return self

    def __exit__(self, exc_type, exc, tb) -> bool:
        return False


class SyncUpstreamTest(unittest.TestCase):
    def test_get_base_url_default_and_override(self) -> None:
        with mock.patch.dict(os.environ, {}, clear=True):
            self.assertEqual(sync_upstream.get_base_url(), "https://yyslsxzs.cn/")
        with mock.patch.dict(os.environ, {"UPSTREAM_BASE_URL": "   "}, clear=True):
            self.assertEqual(sync_upstream.get_base_url(), "https://yyslsxzs.cn/")
        with mock.patch.dict(
            os.environ,
            {"UPSTREAM_BASE_URL": "  https://mirror.example.com///  "},
            clear=True,
        ):
            self.assertEqual(sync_upstream.get_base_url(), "https://mirror.example.com/")

    def test_fetch_retries_transient_errors_and_succeeds(self) -> None:
        http_502 = urllib.error.HTTPError(
            "https://example.com/file.xlsx", 502, "Bad Gateway", {}, io.BytesIO(b"")
        )
        side_effects = [
            socket.timeout("timed out"),
            urllib.error.URLError("temp fail"),
            http_502,
            _FakeResponse(b"<html>anti-bot</html>"),
            _FakeResponse(b"PK\x03\x04ok"),
        ]
        with mock.patch("urllib.request.urlopen", side_effect=side_effects) as m_open, mock.patch(
            "time.sleep"
        ) as m_sleep:
            blob = sync_upstream.fetch(
                "https://example.com/file.xlsx",
                want_zip=True,
                attempts=5,
                backoff_base=3,
            )
        self.assertEqual(blob, b"PK\x03\x04ok")
        self.assertEqual(m_open.call_count, 5)
        self.assertEqual(
            [c.args[0] for c in m_sleep.call_args_list],
            [3, 6, 9, 12],
        )

    def test_fetch_exhausted_does_not_sleep_after_last_attempt(self) -> None:
        with mock.patch(
            "urllib.request.urlopen",
            side_effect=TimeoutError("timed out"),
        ) as m_open, mock.patch("time.sleep") as m_sleep:
            with self.assertRaises(sync_upstream.SyncError) as ctx:
                sync_upstream.fetch(
                    "https://example.com/api/home",
                    attempts=3,
                    backoff_base=5,
                )
        self.assertEqual(ctx.exception.category, "network")
        self.assertEqual(m_open.call_count, 3)
        self.assertEqual([c.args[0] for c in m_sleep.call_args_list], [5, 10])

    def test_fetch_tls_cert_error_fails_fast(self) -> None:
        direct_err = ssl.SSLCertVerificationError("hostname mismatch")
        wrapped_err = urllib.error.URLError(direct_err)
        for err in (direct_err, wrapped_err):
            with self.subTest(err=type(err).__name__):
                with mock.patch("urllib.request.urlopen", side_effect=err) as m_open, mock.patch(
                    "time.sleep"
                ) as m_sleep:
                    with self.assertRaises(sync_upstream.SyncError) as ctx:
                        sync_upstream.fetch("https://example.com/api/home", attempts=3)
                self.assertEqual(ctx.exception.category, "tls")
                self.assertEqual(m_open.call_count, 1)
                self.assertEqual(m_sleep.call_count, 0)

    def test_fetch_http_404_fails_fast(self) -> None:
        http_404 = urllib.error.HTTPError(
            "https://example.com/api/home", 404, "Not Found", {}, io.BytesIO(b"")
        )
        with mock.patch("urllib.request.urlopen", side_effect=http_404) as m_open, mock.patch(
            "time.sleep"
        ) as m_sleep:
            with self.assertRaises(sync_upstream.SyncError) as ctx:
                sync_upstream.fetch("https://example.com/api/home", attempts=3)
        self.assertEqual(ctx.exception.category, "http")
        self.assertEqual(m_open.call_count, 1)
        self.assertEqual(m_sleep.call_count, 0)

    def test_fetch_listing_schema_errors(self) -> None:
        cases = [
            b"not-json",
            json.dumps({"files": []}).encode("utf-8"),
            json.dumps(["unexpected"]).encode("utf-8"),
        ]
        for payload in cases:
            with self.subTest(payload=payload):
                with mock.patch.object(sync_upstream, "fetch", return_value=payload):
                    with self.assertRaises(sync_upstream.SyncError) as ctx:
                        sync_upstream.fetch_listing("https://example.com/")
                self.assertEqual(ctx.exception.category, "schema")

    def test_main_sync_error_writes_outputs_and_summary(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "github_output"
            summary_path = Path(tmpdir) / "github_summary"
            err = sync_upstream.SyncError("network", "line1\nline2\r\nline3")
            env = {
                "GITHUB_OUTPUT": str(out_path),
                "GITHUB_STEP_SUMMARY": str(summary_path),
                "UPSTREAM_BASE_URL": "https://mirror.example.com",
            }
            with mock.patch.dict(os.environ, env, clear=False), mock.patch.object(
                sync_upstream, "fetch_listing", side_effect=err
            ), mock.patch("sys.argv", ["sync_upstream.py"]):
                with self.assertRaises(SystemExit) as ctx:
                    sync_upstream.main()

            self.assertEqual(ctx.exception.code, 1)
            output_text = out_path.read_text(encoding="utf-8")
            self.assertIn("changed=false\n", output_text)
            self.assertIn("error_category=network\n", output_text)
            self.assertIn("error_message=line1 line2  line3\n", output_text)

            summary_text = summary_path.read_text(encoding="utf-8")
            self.assertIn("上游同步失败", summary_text)
            self.assertIn("`https://mirror.example.com/`", summary_text)
            self.assertIn("`network`", summary_text)


if __name__ == "__main__":
    unittest.main()
