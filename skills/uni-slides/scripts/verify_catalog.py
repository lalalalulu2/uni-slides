#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Validate templates/catalog.json schema integrity and optionally check upstream link health."""

from __future__ import annotations

import argparse
import concurrent.futures
import json
import os
import re
import ssl
import subprocess
import sys
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from common import TEMPLATES_DIR

CATALOG_PATH = TEMPLATES_DIR / "catalog.json"
GIT_ENV = {**os.environ, "GIT_TERMINAL_PROMPT": "0"}



ALLOWED_TIERS = {"985", "211", "ucas", "hk_mo", "double_first_class", "featured", "overseas", "research_institute", "workplace_preset"}

def _check_raw_url(repo: str, branch: str, raw_file: str) -> tuple[bool, str]:
    """Verify exact branch & file existence on official github.com via blobless git tree check."""
    enc = "/".join(urllib.parse.quote(seg) for seg in raw_file.split("/"))
    url = f"https://github.com/{repo}/blob/{branch}/{enc}"
    with tempfile.TemporaryDirectory(prefix="unislides_chk_") as td:
        p = subprocess.run(
            [
                "git", "clone", "--depth", "1", "--filter=blob:none", "--no-checkout",
                "--branch", branch, f"https://github.com/{repo}.git", td,
            ],
            capture_output=True,
            text=True,
            timeout=25,
            env=GIT_ENV,
        )
        if p.returncode != 0:
            return False, url
        ls = subprocess.run(
            ["git", "-C", td, "-c", "core.quotePath=false", "ls-tree", "-r", "--name-only", "HEAD", "--", raw_file],
            capture_output=True,
            text=True,
            timeout=10,
            env=GIT_ENV,
        )
        found = any(line.strip() == raw_file for line in ls.stdout.splitlines())
        return (ls.returncode == 0 and found), url


def _check_repo_files_batch(repo: str, branch: str, files: list[tuple[str, str]]) -> list[dict[str, str]]:
    """Verify one or more files in a single GitHub (repo, branch) via ONE blobless clone."""
    failures: list[dict[str, str]] = []
    with tempfile.TemporaryDirectory(prefix="unislides_chk_") as td:
        p = subprocess.run(
            [
                "git", "clone", "--depth", "1", "--filter=blob:none", "--no-checkout",
                "--branch", branch, f"https://github.com/{repo}.git", td,
            ],
            capture_output=True,
            text=True,
            timeout=30,
            env=GIT_ENV,
        )
        if p.returncode != 0:
            for uid, raw_file in files:
                enc = "/".join(urllib.parse.quote(seg) for seg in raw_file.split("/"))
                failures.append({"school": uid, "format": "pptx", "url": f"https://github.com/{repo}/blob/{branch}/{enc}"})
            return failures
        ls = subprocess.run(
            ["git", "-C", td, "-c", "core.quotePath=false", "ls-tree", "-r", "--name-only", "HEAD"],
            capture_output=True,
            text=True,
            timeout=15,
            env=GIT_ENV,
        )
        present = {line.strip() for line in ls.stdout.splitlines() if line.strip()}
        for uid, raw_file in files:
            if ls.returncode != 0 or raw_file not in present:
                enc = "/".join(urllib.parse.quote(seg) for seg in raw_file.split("/"))
                failures.append({"school": uid, "format": "pptx", "url": f"https://github.com/{repo}/blob/{branch}/{enc}"})
    return failures


def _check_direct_url(url: str, referer: str | None = None, archive: str | None = None) -> tuple[bool, str]:
    """Verify a direct HTTP/HTTPS download URL returns valid PK (zip/pptx) or Rar! (rar) bytes."""
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    ctx.options |= getattr(ssl, "OP_IGNORE_UNEXPECTED_EOF", 0)
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)", "Range": "bytes=0-127"}
    if referer:
        headers["Referer"] = referer
    expected_magic = b"Rar!" if archive == "rar" else b"PK"
    for attempt in range(2):
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=20, context=ctx) as resp:
                chunk = resp.read(64)
                if chunk.startswith(expected_magic):
                    return True, url
        except Exception:
            if attempt == 0:
                headers.pop("Range", None)
                continue
    return False, url


def _check_git_repo(repo: str) -> tuple[bool, str]:
    url = f"https://github.com/{repo}.git"
    p = subprocess.run(
        ["git", "ls-remote", "--exit-code", url, "HEAD"],
        capture_output=True,
        text=True,
        timeout=15,
        env=GIT_ENV,
    )
    return p.returncode == 0, url


def verify_catalog(
    catalog_path: Path = CATALOG_PATH,
    check_remote: bool = False,
    workers: int = 8,
    soft_cn_edu: bool = False,
) -> dict[str, Any]:
    data = json.loads(catalog_path.read_text(encoding="utf-8"))
    unis = data.get("universities", [])
    errors: list[str] = []
    remote_failures: list[dict[str, str]] = []
    edu_cn_warnings: list[dict[str, str]] = []
    remote_tasks: list[tuple[str, str, tuple[str, ...]]] = []
    github_pptx_groups: dict[tuple[str, str], list[tuple[str, str]]] = {}
    seen_ids: set[str] = set()
    counts = {
        "total": len(unis),
        "tier_985": 0,
        "tier_211": 0,
        "tier_hk_mo": 0,
        "tier_double_first_class": 0,
        "tier_featured": 0,
        "tier_ucas": 0,
        "tier_overseas": 0,
        "tier_research_institute": 0,
        "tier_workplace_preset": 0,
        "universities": 0,
        "pptx_universities": 0,
        "workplace_pptx_templates": 0,
        "pptx": 0,
        "pptx_intranet_only": 0,
        "marp": 0,
        "beamer": 0,
        "beamer_collection": 0,
    }

    for idx, u in enumerate(unis):
        uid = u.get("id", "")
        if not uid or not re.fullmatch(r"[a-z0-9\-]+", uid):
            errors.append(f"Entry #{idx}: invalid id '{uid}'")
        elif uid in seen_ids:
            errors.append(f"Duplicate university id '{uid}'")
        seen_ids.add(uid)

        tier = u.get("tier")
        if tier == "985":
            counts["tier_985"] += 1
        elif tier == "211":
            counts["tier_211"] += 1
        elif tier == "hk_mo":
            counts["tier_hk_mo"] += 1
        elif tier == "double_first_class":
            counts["tier_double_first_class"] += 1
        elif tier == "featured":
            counts["tier_featured"] += 1
        elif tier == "ucas":
            counts["tier_ucas"] += 1
        elif tier == "overseas":
            counts["tier_overseas"] += 1
        elif tier == "research_institute":
            counts["tier_research_institute"] += 1
        elif tier == "workplace_preset":
            counts["tier_workplace_preset"] += 1
            src_wp = u.get("sources") or {}
            counts["workplace_pptx_templates"] += (1 if "pptx" in src_wp else 0) + len(src_wp.get("pptx_variants") or [])

        if tier not in ALLOWED_TIERS:
            errors.append(f"'{uid}': unknown tier '{tier}' (allowed: {', '.join(sorted(ALLOWED_TIERS))})")
        is_university = tier != "workplace_preset"
        if is_university:
            counts["universities"] += 1
            if "pptx" in (u.get("sources") or {}):
                counts["pptx_universities"] += 1

        if not u.get("name_zh"):
            errors.append(f"'{uid}': missing name_zh")
        if not u.get("aliases"):
            errors.append(f"'{uid}': missing aliases")
        pc = u.get("primary_color", "")
        if not re.fullmatch(r"#[0-9A-Fa-f]{6}", pc):
            errors.append(f"'{uid}': invalid primary_color '{pc}'")

        sources = u.get("sources") or {}
        pptx_avail = u.get("pptx_availability", "public" if "pptx" in sources else "intranet_only")
        if pptx_avail not in ("public", "intranet_only"):
            errors.append(f"'{uid}': invalid pptx_availability '{pptx_avail}'")
        if not sources and pptx_avail != "intranet_only":
            errors.append(f"'{uid}': empty sources without pptx_availability='intranet_only'")
        if "pptx" not in sources and pptx_avail == "intranet_only":
            counts["pptx_intranet_only"] += 1

        if "pptx" in sources:
            counts["pptx"] += 1
            spec = sources["pptx"]
            has_repo_spec = bool(spec.get("repo") and spec.get("raw_file"))
            has_url_spec = bool(spec.get("url"))
            if not (has_repo_spec or has_url_spec):
                errors.append(f"'{uid}': pptx source must specify (repo and raw_file) or url")
            elif check_remote:
                if has_repo_spec:
                    github_pptx_groups.setdefault((spec["repo"], spec.get("branch", "main")), []).append((uid, spec["raw_file"]))
                else:
                    remote_tasks.append((uid, "pptx_url", (spec["url"], spec.get("referer") or "", spec.get("archive") or "")))

        if "pptx_variants" in sources:
            v_list = sources["pptx_variants"]
            if not isinstance(v_list, list):
                errors.append(f"'{uid}': pptx_variants must be a list")
            else:
                seen_vids: set[str] = set()
                for vi, vspec in enumerate(v_list):
                    vid = vspec.get("id", "")
                    if not vid or not re.fullmatch(r"[a-z0-9_\-]+", vid):
                        errors.append(f"'{uid}': pptx_variants[{vi}] invalid id '{vid}'")
                    elif vid in seen_vids:
                        errors.append(f"'{uid}': duplicate pptx_variants id '{vid}'")
                    seen_vids.add(vid)
                    if not vspec.get("label"):
                        errors.append(f"'{uid}': pptx_variants[{vi}] ('{vid}') missing label")
                    v_has_repo = bool(vspec.get("repo") and vspec.get("raw_file"))
                    v_has_url = bool(vspec.get("url"))
                    if not (v_has_repo or v_has_url):
                        errors.append(f"'{uid}': pptx_variants[{vi}] ('{vid}') must specify (repo and raw_file) or url")
                    elif check_remote:
                        v_uid = f"{uid}:{vid}"
                        if v_has_repo:
                            github_pptx_groups.setdefault((vspec["repo"], vspec.get("branch", "main")), []).append((v_uid, vspec["raw_file"]))
                        else:
                            remote_tasks.append((v_uid, "pptx_url", (vspec["url"], vspec.get("referer") or "", vspec.get("archive") or "")))

        if "marp" in sources:
            counts["marp"] += 1
            spec = sources["marp"]
            if not spec.get("repo"):
                errors.append(f"'{uid}': marp source missing repo")
            elif check_remote:
                remote_tasks.append((uid, "marp", (spec["repo"],)))

        if "beamer" in sources:
            counts["beamer"] += 1
            spec = sources["beamer"]
            if not spec.get("repo") or not spec.get("main_sty"):
                errors.append(f"'{uid}': beamer source must specify repo and main_sty")
            elif check_remote:
                remote_tasks.append((uid, "beamer", (spec["repo"],)))

        if "beamer_collection_code" in sources:
            counts["beamer_collection"] += 1

    if check_remote and (remote_tasks or github_pptx_groups):
        def _run_check(task: tuple[str, str, tuple[str, ...]]) -> list[dict[str, str]]:
            uid, fmt, params = task
            try:
                if fmt == "pptx_batch":
                    return _check_repo_files_batch(params[0], params[1], github_pptx_groups[(params[0], params[1])])
                if fmt == "pptx_url":
                    ok, url = _check_direct_url(params[0], params[1] or None, params[2] or None)
                else:
                    ok, url = _check_git_repo(params[0])
            except Exception as exc:
                return [{"school": uid, "format": fmt, "url": f"{params[0]} ({exc})"}]
            return [] if ok else [{"school": uid, "format": fmt, "url": url}]

        all_tasks = list(remote_tasks) + [
            (repo, "pptx_batch", (repo, br)) for (repo, br) in github_pptx_groups
        ]
        with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
            for fails in ex.map(_run_check, all_tasks):
                for fail in fails:
                    if soft_cn_edu and fail["format"] == "pptx_url" and ".edu.cn" in fail["url"]:
                        edu_cn_warnings.append(fail)
                    else:
                        remote_failures.append(fail)

    ok = len(errors) == 0 and len(remote_failures) == 0
    return {
        "ok": ok,
        "catalog_path": str(catalog_path),
        "coverage": counts,
        "errors": errors,
        "remote_failures": remote_failures,
        "edu_cn_warnings": edu_cn_warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate uni-slides catalog.json and optionally check upstream URLs.")
    parser.add_argument("--catalog", type=Path, default=CATALOG_PATH)
    parser.add_argument("--check-remote", action="store_true", help="Verify remote GitHub repos and raw .pptx URLs")
    parser.add_argument("--workers", type=int, default=8, help="Concurrent workers for --check-remote")
    parser.add_argument(
        "--soft-cn-edu",
        action="store_true",
        help="Treat .edu.cn direct URL timeouts from overseas CI runners as warnings instead of hard failures",
    )
    args = parser.parse_args()

    res = verify_catalog(args.catalog, check_remote=args.check_remote, workers=args.workers, soft_cn_edu=args.soft_cn_edu)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
