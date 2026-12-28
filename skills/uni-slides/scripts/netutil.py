"""Lightweight (stdlib-only) network helpers shared by uni-slides scripts.

* Optional GitHub mirror: set ``UNI_SLIDES_GH_PROXY`` to a prefix-style mirror
  (e.g. ``https://<your-mirror>/``) and every github.com / raw.githubusercontent.com /
  codeload.github.com download or clone is routed as ``<prefix><original-url>``.
  The original URL is still tried as a fallback when the mirror fails.
* Progress logging to **stderr** (stdout stays machine-readable JSON). Silence with
  ``UNI_SLIDES_QUIET=1``.
* Stall detection for curl / git so a dead connection aborts after ~25 s instead of
  silently waiting for the full timeout (curl: <1 KB/s for 30 s; git: 40 s).
"""

from __future__ import annotations

import os
import sys
import time
from contextlib import contextmanager
from typing import Iterator

GH_PREFIXES = (
    "https://github.com/",
    "https://raw.githubusercontent.com/",
    "https://codeload.github.com/",
    "https://objects.githubusercontent.com/",
)

# Abort a transfer that stays below 1 KB/s for 30 s (git: 40 s) or cannot connect within 15 s.
CURL_STALL_ARGS = ["--connect-timeout", "15", "--speed-limit", "1024", "--speed-time", "30"]
GIT_STALL_ARGS = ["-c", "http.lowSpeedLimit=1024", "-c", "http.lowSpeedTime=40"]


# URLs / repos that failed during this process (surfaced as `network_errors` in discovery JSON).
FAILED_FETCHES: list[str] = []


def record_failure(what: str) -> None:
    if what not in FAILED_FETCHES:
        FAILED_FETCHES.append(what)


def clear_failures() -> None:
    FAILED_FETCHES.clear()


def gh_proxy_prefix() -> str:
    p = os.environ.get("UNI_SLIDES_GH_PROXY", "").strip()
    if p and not p.endswith("/"):
        p += "/"
    return p


def is_github_url(url: str) -> bool:
    return url.startswith(GH_PREFIXES)


def candidate_urls(url: str) -> list[str]:
    """Mirror-first list of URLs to try for a download/clone (original URL always last)."""
    prefix = gh_proxy_prefix()
    if prefix and is_github_url(url):
        return [prefix + url, url]
    return [url]


def github_repo_url(repo: str) -> str:
    return f"https://github.com/{repo}.git"


def short_url(url: str, limit: int = 90) -> str:
    return url if len(url) <= limit else url[: limit - 25] + "…" + url[-22:]


def log(msg: str) -> None:
    if os.environ.get("UNI_SLIDES_QUIET") == "1":
        return
    print(f"[uni-slides] {msg}", file=sys.stderr, flush=True)


@contextmanager
def step(desc: str) -> Iterator[dict]:
    """Log `desc …` then `desc ✓ (12.3s)` / `desc ✗ (12.3s)`; set state['ok'] inside the block."""
    state: dict = {"ok": False}
    t0 = time.monotonic()
    log(f"{desc} …")
    try:
        yield state
    finally:
        dt = time.monotonic() - t0
        log(f"{desc} {'✓' if state.get('ok') else '✗'} ({dt:.1f}s)")


FAILURE_HINT = (
    "下载 GitHub 资源失败或过慢：可设置环境变量 UNI_SLIDES_GH_PROXY=<前缀式 GitHub 镜像> 后重试，"
    "或让用户手动下载模板文件后通过 --template <path.pptx> --save-org 导入。"
)

NON_GH_FAILURE_HINT = (
    "下载上游模板失败或过慢（可能是目标站点限速或网络波动）：请检查网络连接后重试，"
    "或手动下载模板文件后通过 --template <path.pptx> --save-org 导入。"
)


def failure_hint_for(failures: list[str]) -> str:
    """Return a GitHub-mirror hint only when a GitHub URL/clone failed; otherwise a general network hint."""
    if any(is_github_url(item) or item.startswith("git clone ") for item in failures):
        return FAILURE_HINT
    return NON_GH_FAILURE_HINT
