"""上游同步:抓 yyslsxzs.cn 文件清单,比对版本,变化时下载 xlsx。

数据源是 /api/home JSON 接口(几 KB,自带每个文件的版本号/更新时间/
大小),无变化时只有这一次请求,对上游站零打扰。
2026-10 起站点改为 SPA,原首页内嵌 window.__INITIAL_DATA__ 已下线。

用法:
  python sync_upstream.py [--force] [--check-only]

行为:
  - 与 data/upstream-manifest.json 比对(无 manifest 视为有变化)
  - 无变化:打印后退出 0
  - 有变化(或 --force):下载全部 xlsx 到 upstream/(文件名保留
    原始版本号),校验 zip 魔数,然后写新 manifest
  - --check-only:只比对不下载
  - 在 GitHub Actions 内(存在 GITHUB_OUTPUT)额外写 changed=true/false,
    失败时附带 error_category / error_message;存在 GITHUB_STEP_SUMMARY 时
    输出简明摘要。
  - 可通过环境变量 UPSTREAM_BASE_URL 覆盖默认上游域名。

manifest 的持久化策略:本脚本直接写文件,但 CI 只在验收全绿后才
commit —— 验证失败时改动随 workspace 丢弃,下次调度会重试。
"""

from __future__ import annotations

import json
import os
import socket
import ssl
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).parents[1]
MANIFEST = ROOT / "data" / "upstream-manifest.json"
UPSTREAM = ROOT / "upstream"
# 社区站原域名 h9dh.cn / www.h9dh.cn。2026-10-25 起这两台主机名
# 仍解析到同一 IP,但 TLS 证书 SAN 只有 yyslsxzs.cn 与 www.yyslsxzs.cn
# (CN=yyslsxzs.cn)。继续请求旧域名会在拉清单时 CERTIFICATE_VERIFY_FAILED,
# sync 作业失败,deploy 被跳过。清单与下载都走证书覆盖的域名。
DEFAULT_BASE = "https://yyslsxzs.cn/"
UA = "TemperSync/1.0 (open-source calculator pipeline; contact via repo issues)"

# 比对用的稳定字段;id/category 等站点内部值不参与比对
FIELDS = ("name", "version", "size", "updatedAt", "url")


class SyncError(RuntimeError):
    """带错误分类的同步异常,供 CI 区分网络抖动、证书异常与站点改版。"""

    def __init__(self, category: str, message: str) -> None:
        super().__init__(message)
        self.category = category


def get_base_url() -> str:
    raw = os.environ.get("UPSTREAM_BASE_URL", "").strip()
    base = raw or DEFAULT_BASE
    return base.rstrip("/") + "/"


BASE = get_base_url()


def _classify_error(err: Exception) -> tuple[str, bool]:
    """返回 (category, retryable)。确定性错误(证书、4xx)直接快速失败。"""
    if isinstance(err, ssl.SSLCertVerificationError) or (
        isinstance(err, urllib.error.URLError)
        and isinstance(err.reason, ssl.SSLCertVerificationError)
    ):
        return ("tls", False)
    if isinstance(err, urllib.error.HTTPError):
        retryable = 500 <= err.code < 600 or err.code == 429
        return ("http", retryable)
    if isinstance(
        err,
        (
            urllib.error.URLError,
            TimeoutError,
            socket.timeout,
            ConnectionError,
            ssl.SSLError,
            OSError,
        ),
    ):
        return ("network", True)
    return ("network", False)


def fetch(
    url: str,
    timeout: int = 20,
    want_zip: bool = False,
    attempts: int = 3,
    backoff_base: int = 5,
) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    last_err: Exception | None = None
    last_category = "network"
    for attempt in range(attempts):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                blob = resp.read()
                if want_zip and blob[:2] != b"PK":
                    # 上游偶发对 CI 出口 IP 弹反爬页(HTTP 200 + HTML),
                    # 与网络异常一样按可重试处理
                    raise IOError(f"返回的不是 xlsx(前 2 字节 {blob[:2]!r})")
                return blob
        except Exception as e:  # noqa: BLE001 - 分类后决定重试或抛出
            last_err = e
            last_category, retryable = _classify_error(e)
            if not retryable or attempt >= attempts - 1:
                break
            delay = backoff_base * (attempt + 1)
            print(
                f"请求失败(第 {attempt + 1}/{attempts} 次, {last_category}): "
                f"{url}: {e}; {delay}s 后重试",
                file=sys.stderr,
            )
            time.sleep(delay)
    raise SyncError(last_category, f"下载失败 {url}: {last_err}") from last_err


def fetch_listing(base: str | None = None) -> list[dict]:
    root_url = base or get_base_url()
    blob = fetch(root_url + "api/home", timeout=20, attempts=3, backoff_base=5)
    try:
        data = json.loads(blob.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as e:
        raise SyncError("schema", f"/api/home 返回的不是 JSON,站点结构变了: {e}") from e
    if not isinstance(data, dict):
        raise SyncError("schema", "/api/home 返回的顶层 JSON 不是对象,站点结构变了")
    files = [
        {
            "name": f.get("name"),
            "version": f.get("version"),
            "size": f.get("size_bytes"),
            "updatedAt": f.get("updated_at"),
            "url": f.get("download_url"),
        }
        for f in data.get("files", [])
        if f.get("kind") == "file"
        and f.get("extension") == "xlsx"
        and f.get("visible")
        and not f.get("external_url")
        and not f.get("deleted_at")
    ]
    if not files:
        raise SyncError("schema", "清单里没有 xlsx 条目,站点结构变了")
    return sorted(files, key=lambda f: f["name"])


def load_manifest() -> list[dict] | None:
    if not MANIFEST.exists():
        return None
    return json.loads(MANIFEST.read_text(encoding="utf-8")).get("files")


def emit_outputs(**values: str) -> None:
    out = os.environ.get("GITHUB_OUTPUT")
    if not out:
        return
    with open(out, "a", encoding="utf-8") as f:
        for key, value in values.items():
            clean = str(value).replace("\r", " ").replace("\n", " ").strip()
            f.write(f"{key}={clean}\n")


def emit_output(changed: bool) -> None:
    emit_outputs(changed="true" if changed else "false")


def append_summary(markdown: str) -> None:
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if not summary:
        return
    with open(summary, "a", encoding="utf-8") as f:
        f.write(markdown.rstrip() + "\n\n")


def download_all(files: list[dict], base: str | None = None) -> None:
    root_url = base or get_base_url()
    UPSTREAM.mkdir(exist_ok=True)
    for i, f in enumerate(files):
        # 旧站点 url 不带前导斜杠,新接口带;必须归一化,
        # 双斜杠会被上游 WAF 拦成 HTML 反爬页
        url = root_url.rstrip("/") + "/" + f["url"].lstrip("/")
        dest = UPSTREAM / f["name"]
        blob = fetch(url, timeout=90, want_zip=True, attempts=4, backoff_base=10)
        if i > 0:
            time.sleep(1)  # 连续下载间隔,降低触发上游反爬的概率
        dest.write_bytes(blob)
        print(f"  下载 {f['name']} ({len(blob) / 1024:.0f} KB)")


def main() -> None:
    force = "--force" in sys.argv
    check_only = "--check-only" in sys.argv
    base = get_base_url()

    try:
        remote = fetch_listing(base)
        local = load_manifest()
        changed = force or local is None or remote != local

        if not changed:
            print(f"无变化({len(remote)} 个文件,与 manifest 一致)")
            append_summary(f"### 上游同步\n\n- 源站: `{base}`\n- 状态: 无变化（{len(remote)} 个文件与 manifest 一致）")
            emit_output(False)
            return

        diff = []
        old_by_name = {f["name"]: f for f in (local or [])}
        for f in remote:
            prev = old_by_name.get(f["name"])
            if prev is None:
                diff.append(f"新增 {f['name']}")
            elif prev != f:
                diff.append(f"更新 {f['name']} (v{prev.get('version')} -> v{f.get('version')})")
        for name in old_by_name.keys() - {f["name"] for f in remote}:
            diff.append(f"移除 {name}")
        print("检测到上游变化:" + ("(--force 全量刷新)" if force and not diff else ""))
        for line in diff:
            print(f"  {line}")

        summary_lines = [
            "### 上游同步",
            "",
            f"- 源站: `{base}`",
            f"- 状态: {'检测到变化（仅检查）' if check_only else '已下载并更新 manifest'}",
        ]
        if diff:
            summary_lines.extend(f"- {line}" for line in diff)
        elif force:
            summary_lines.append("- `--force` 全量刷新")

        if check_only:
            append_summary("\n".join(summary_lines))
            emit_output(True)
            return

        download_all(remote, base)
        MANIFEST.write_text(
            json.dumps(
                {
                    "_meta": {
                        "source": base,
                        "syncedAt": datetime.now(timezone.utc).isoformat(timespec="seconds"),
                    },
                    "files": remote,
                },
                ensure_ascii=False,
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )
        print(f"manifest 已更新: {MANIFEST.relative_to(ROOT)}")
        append_summary("\n".join(summary_lines))
        emit_output(True)
    except SyncError as e:
        message = str(e)
        emit_outputs(
            changed="false",
            error_category=e.category,
            error_message=message[:300],
        )
        append_summary(
            "\n".join(
                [
                    "### 上游同步失败",
                    "",
                    f"- 源站: `{base}`",
                    f"- 错误类别: `{e.category}`",
                    f"- 详情: {message}",
                ]
            )
        )
        print(f"同步失败 [{e.category}]: {message}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
