#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Fetch and wire real upstream open-source university PPTX, Marp (HTML), and LaTeX Beamer templates."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import urllib.parse
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from netutil import CURL_STALL_ARGS, FAILURE_HINT, GIT_STALL_ARGS, candidate_urls, github_repo_url, log, short_url, step  # noqa: E402
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from common import get_cache_unis_dir

UPSTREAM_SPECS: dict[str, dict[str, Any]] = {
    "thu": {
        "sources": [
            {
                "repo": "atomiechen/THU-PPT-Theme",
                "cache_name": "THU-PPT-Theme",
                "copy": [
                    ("v3顶边白底16-9.pptx", "upstream/pptx/template.pptx"),
                ],
            },
            {
                "repo": "chenyang1999/Marp_theme_for_THUslides",
                "cache_name": "Marp_theme_for_THUslides",
                "copy": [
                    ("fm.png", "upstream/marp/fm.png"),
                    ("bg.png", "upstream/marp/bg.png"),
                ],
            },
            {
                "repo": "tuna/THU-Beamer-Theme",
                "cache_name": "THU-Beamer-Theme",
                "copy": [
                    ("Tsinghua.sty", "upstream/beamer/Tsinghua.sty"),
                    ("pic/Tsinghua_University_Logo.eps", "upstream/beamer/pic/Tsinghua_University_Logo.eps"),
                ],
            },
            {
                "repo": "FreeU-group/thu_template",
                "cache_name": "thu_template",
                "copy": [
                    ("pic/Tsinghua_University_Logo-eps-converted-to.pdf", "upstream/beamer/pic/Tsinghua_University_Logo.pdf"),
                ],
                "convert_pdf_to_png": [
                    ("pic/Tsinghua_University_Logo-eps-converted-to.pdf", "upstream/assets/logo.png"),
                ],
            },
        ],
    },
    "pku": {
        "sources": [
            {
                "repo": "PKUMichael/pku-academic-ppt",
                "branch": "main",
                "raw_files": [
                    ("assets/pku-red-academic-reference.pptx", "upstream/pptx/template.pptx"),
                ],
            },
            {
                "repo": "duhaode520/marp-theme-PKU",
                "cache_name": "marp-theme-PKU",
                "copy": [
                    ("themes/PKUSimple.css", "upstream/marp/themes/PKUSimple.css"),
                    ("themes/PKUMag.css", "upstream/marp/themes/PKUMag.css"),
                    ("images/PKUSimple_title_bg.png", "upstream/marp/images/PKUSimple_title_bg.png"),
                    ("images/PKUSimple_chapter_bg.png", "upstream/marp/images/PKUSimple_chapter_bg.png"),
                    ("images/PKUSimple_content_bg.png", "upstream/marp/images/PKUSimple_content_bg.png"),
                    ("images/PKUlogo_long.png", "upstream/marp/images/PKUlogo_long.png"),
                    ("images/PKUlogo_square.png", "upstream/marp/images/PKUlogo_square.png"),
                ],
            },
            {
                "repo": "inFaaa/PKU-Beamer-Theme",
                "cache_name": "PKU-Beamer-Theme",
                "copy": [
                    ("PekingU.sty", "upstream/beamer/PekingU.sty"),
                    ("pic/PKU_logo.png", "upstream/beamer/pic/PKU_logo.png"),
                    ("pic/PKU_logo.png", "upstream/assets/logo.png"),
                ],
            },
        ],
    },
    "zju": {
        "sources": [
            {
                "repo": "zhxry/ZJU_Slide",
                "branch": "main",
                "raw_files": [
                    ("ZJU template.pptx", "upstream/pptx/template.pptx"),
                ],
            },
            {
                "repo": "zhaoluting/marp-themes",
                "cache_name": "marp-themes",
                "copy": [
                    ("themes/zju.css", "upstream/marp/themes/zju.css"),
                    ("images/zju", "upstream/marp/images/zju"),
                ],
            },
            {
                "repo": "qychen2001/ZJU-Beamer-Template",
                "cache_name": "ZJU-Beamer-Template",
                "copy": [
                    ("zju_beamer.sty", "upstream/beamer/zju_beamer.sty"),
                    ("figures/background.png", "upstream/beamer/figures/background.png"),
                    ("figures/logo.pdf", "upstream/beamer/figures/logo.pdf"),
                    ("figures/char.pdf", "upstream/beamer/figures/char.pdf"),
                    ("figures/background.png", "upstream/assets/watermark.png"),
                ],
                "convert_pdf_to_png": [
                    ("figures/logo.pdf", "upstream/assets/logo_white.png"),
                    ("figures/char.pdf", "upstream/assets/wordmark_white.png"),
                ],
            },
        ],
    },
    "fdu": {
        "sources": [
            {
                "direct_files": [
                    (
                        "https://github.com/lalalalulu2/uni-slides/releases/download/template-assets/fdu_blue_defense.pptx",
                        "upstream/pptx/template.pptx",
                    ),
                ],
            },
            {
                "repo": "openFudan/Marp-Theme-FDU",
                "cache_name": "Marp-Theme-FDU",
                "copy": [
                    ("themes/FDUBlue.css", "upstream/marp/themes/FDUBlue.css"),
                    ("images/bg.png", "upstream/marp/images/bg.png"),
                    ("images/bg3.jpg", "upstream/marp/images/bg3.jpg"),
                    ("images/bg4.jpg", "upstream/marp/images/bg4.jpg"),
                    ("images/bgd.png", "upstream/marp/images/bgd.png"),
                    ("images/logo1.png", "upstream/marp/images/logo1.png"),
                    ("images/logo2.png", "upstream/marp/images/logo2.png"),
                ],
            },
            {
                "repo": "chenyadong1101/Fudan-beamer",
                "cache_name": "Fudan-beamer",
                "copy": [
                    ("fudan_beamer.sty", "upstream/beamer/fudan_beamer.sty"),
                    ("figures/fudan_bg.png", "upstream/beamer/figures/fudan_bg.png"),
                    ("figures/fudan_seal_white.png", "upstream/beamer/figures/fudan_seal_white.png"),
                    ("figures/fudan_seal_blue.png", "upstream/beamer/figures/fudan_seal_blue.png"),
                    ("figures/fudan_bg.png", "upstream/assets/watermark.png"),
                    ("figures/fudan_seal_blue.png", "upstream/assets/logo.png"),
                    ("figures/fudan_seal_white.png", "upstream/assets/logo_white.png"),
                ],
            },
        ],
    },
    "sjtu": {
        "sources": [
            {
                "repo": "ACTAshui/sjtu-ppt-template-skill",
                "branch": "main",
                "raw_files": [
                    ("assets/templates/sjtu-civilization-office/7.诗意校园-徐臻/3.诗意校园-2023赤霞银珠（极速版）.pptx", "upstream/pptx/template.pptx"),
                ],
            },
            {
                "repo": "LeiGuo0812/Marp_SJTU_theme",
                "cache_name": "Marp_SJTU_theme",
                "copy": [
                    ("themes/SJTU.css", "upstream/marp/themes/SJTU.css"),
                    ("images/SJTU_logo.png", "upstream/marp/images/SJTU_logo.png"),
                    ("images/Title2.png", "upstream/marp/images/Title2.png"),
                ],
            },
            {
                "repo": "sjtug/SJTUBeamer",
                "cache_name": "SJTUBeamer",
                "copy": [
                    ("beamerthemesjtubeamer.sty", "upstream/beamer/beamerthemesjtubeamer.sty"),
                    ("beamercolorthemesjtubeamer.sty", "upstream/beamer/beamercolorthemesjtubeamer.sty"),
                    ("beamerfontthemesjtubeamer.sty", "upstream/beamer/beamerfontthemesjtubeamer.sty"),
                    ("beamerinnerthemesjtubeamer.sty", "upstream/beamer/beamerinnerthemesjtubeamer.sty"),
                    ("beamerouterthemesjtubeamer.sty", "upstream/beamer/beamerouterthemesjtubeamer.sty"),
                    ("sjtucover.sty", "upstream/beamer/sjtucover.sty"),
                    ("sjtuvi.sty", "upstream/beamer/sjtuvi.sty"),
                    ("vi", "upstream/beamer/vi"),
                    ("vi/sjtu-vi-sjtugate.png", "upstream/assets/cover_gate.png"),
                    ("vi/sjtu-vi-sjtubg.png", "upstream/assets/watermark.png"),
                ],
                "convert_pdf_to_png": [
                    ("vi/sjtu-vi-sjtubadge.pdf", "upstream/assets/logo.png"),
                    ("vi/sjtu-vi-zhlogo.pdf", "upstream/assets/wordmark.png"),
                    ("figures/sjtu-logo-white.pdf", "upstream/assets/logo_white.png"),
                ],
            },
        ],
    },
    "ustc": {
        "sources": [
            {
                "repo": "zsc58/ustc-ppt-template",
                "cache_name": "ustc-ppt-template",
                "copy": [
                    ("template/模板_USTC蓝色学术_v1.pptx", "upstream/pptx/template.pptx"),
                    ("assets/bg_cover.jpg", "upstream/marp/images/bg_cover.jpg"),
                    ("assets/emblem_blue.png", "upstream/marp/images/emblem_blue.png"),
                    ("assets/wordmark_blue.png", "upstream/marp/images/wordmark_blue.png"),
                    ("assets/wordmark_white.png", "upstream/marp/images/wordmark_white.png"),
                    ("assets/emblem_blue.png", "upstream/assets/logo.png"),
                    ("assets/emblem_white.png", "upstream/assets/logo_white.png"),
                    ("assets/wordmark_blue.png", "upstream/assets/wordmark.png"),
                    ("assets/wordmark_white.png", "upstream/assets/wordmark_white.png"),
                ],
            },
            {
                "repo": "ustctug/ustcbeamer",
                "cache_name": "ustcbeamer",
                "copy": [
                    ("ustcbeamer.sty", "upstream/beamer/ustcbeamer.sty"),
                    ("ustctheme.tex", "upstream/beamer/ustctheme.tex"),
                    ("theme", "upstream/beamer/theme"),
                    ("figures/ustc_logo.pdf", "upstream/beamer/figures/ustc_logo.pdf"),
                ],
            },
        ],
    },
}


def _convert_pdf_to_png(pdf_src: Path, png_dest: Path) -> bool:
    png_dest.parent.mkdir(parents=True, exist_ok=True)
    sips = shutil.which("sips")
    if sips:
        res = subprocess.run([sips, "-s", "format", "png", str(pdf_src), "--out", str(png_dest)], capture_output=True)
        if res.returncode == 0 and png_dest.exists():
            return True
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = png_dest.with_suffix("")
        res = subprocess.run([pdftoppm, "-png", "-r", "300", "-singlefile", str(pdf_src), str(prefix)], capture_output=True)
        if res.returncode == 0 and png_dest.exists():
            return True
    return False


def _ensure_repo(repo: str, cache_name: str, cache_dir: Path | None, tmp_root: Path) -> Path | None:
    if cache_dir:
        cand = cache_dir / cache_name
        if cand.exists():
            return cand
    dest = tmp_root / cache_name
    if not dest.exists():
        proc = None
        with step(f"git clone {repo}") as st:
            for url in candidate_urls(github_repo_url(repo)):
                shutil.rmtree(dest, ignore_errors=True)
                try:
                    proc = subprocess.run(
                        ["git", *GIT_STALL_ARGS, "clone", "--depth", "1", url, str(dest)],
                        capture_output=True,
                        text=True,
                        timeout=180,
                        env={**os.environ, "GIT_TERMINAL_PROMPT": "0"},
                    )
                except subprocess.TimeoutExpired:
                    proc = None
                    continue
                if proc.returncode == 0:
                    st["ok"] = True
                    break
        if proc is None or proc.returncode != 0:
            print(f"[warn] Failed to clone {repo}: {(proc.stderr.strip() if proc else 'timeout')}\n[hint] {FAILURE_HINT}", file=sys.stderr)
            return None
    return dest


def _download_direct_url_file(url: str, dest: Path) -> bool:
    """Download a direct HTTP/HTTPS binary asset (e.g. GitHub Release template asset)."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    return _curl_with_mirror(url, dest, max_time=120)


def _curl_with_mirror(url: str, dest: Path, max_time: int) -> bool:
    """curl a URL mirror-first (UNI_SLIDES_GH_PROXY) with stall detection and stderr progress."""
    with step(f"下载 {short_url(url)}") as st:
        for cand in candidate_urls(url):
            try:
                proc = subprocess.run(
                    ["curl", "-fsSL", "--max-time", str(max_time), *CURL_STALL_ARGS, "--retry", "2", "--retry-delay", "1",
                     "--retry-all-errors", cand, "-o", str(dest)],
                    capture_output=True,
                    text=True,
                    timeout=max_time * 3 + 15,
                )
                if proc.returncode == 0 and dest.exists() and dest.stat().st_size > 256:
                    st["ok"] = True
                    log(f"  已下载 {dest.stat().st_size / 1024:.0f} KB")
                    return True
            except subprocess.TimeoutExpired:
                continue
    print(f"[hint] {FAILURE_HINT}", file=sys.stderr)
    return False


def _download_raw_github_file(repo: str, branch: str, rel_path: str, dest: Path) -> bool:
    """Download a single file from official GitHub (raw URL first, then blobless partial git checkout)."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    enc_path = "/".join(urllib.parse.quote(seg) for seg in rel_path.split("/"))
    url = f"https://raw.githubusercontent.com/{repo}/{branch}/{enc_path}"
    if _curl_with_mirror(url, dest, max_time=40):
        return True

    env = {**os.environ, "GIT_TERMINAL_PROMPT": "0"}
    with tempfile.TemporaryDirectory(prefix="unislides_raw_") as td:
        p = None
        for clone_url in candidate_urls(github_repo_url(repo)):
            try:
                p = subprocess.run(
                    ["git", *GIT_STALL_ARGS, "clone", "--depth", "1", "--filter=blob:none", "--no-checkout", "--branch", branch, clone_url, td],
                    capture_output=True,
                    text=True,
                    timeout=60,
                    env=env,
                )
            except subprocess.TimeoutExpired:
                p = None
            if p is not None and p.returncode == 0:
                break
        if p is None or p.returncode != 0:
            return False
        co = subprocess.run(
            ["git", "-C", td, "checkout", "HEAD", "--", rel_path],
            capture_output=True,
            text=True,
            timeout=90,
            env=env,
        )
        src = Path(td) / rel_path
        if co.returncode == 0 and src.exists() and src.stat().st_size > 256:
            shutil.copy2(src, dest)
            return True
    return False


def fetch_school(school_id: str, cache_dir: Path | None = None) -> dict[str, Any]:
    spec = UPSTREAM_SPECS.get(school_id)
    if not spec:
        raise ValueError(f"No upstream template spec registered for '{school_id}'. Available: {', '.join(UPSTREAM_SPECS)}")

    uni_dir = get_cache_unis_dir() / school_id
    uni_dir.mkdir(parents=True, exist_ok=True)
    copied: list[str] = []
    converted: list[str] = []
    missing: list[str] = []

    with tempfile.TemporaryDirectory(prefix="unislides_fetch_") as tmp:
        tmp_root = Path(tmp)
        for src_cfg in spec["sources"]:
            # Direct HTTPS URL download path (e.g. GitHub Release template assets)
            if src_cfg.get("direct_files"):
                for url, rel_dst in src_cfg["direct_files"]:
                    dp = uni_dir / rel_dst
                    marker = dp.with_suffix(dp.suffix + ".source")
                    already_same = dp.exists() and dp.stat().st_size > 256 and marker.exists() and marker.read_text(encoding="utf-8").strip() == url
                    if already_same:
                        copied.append(rel_dst)
                    elif _download_direct_url_file(url, dp):
                        marker.write_text(url + "\n", encoding="utf-8")
                        copied.append(rel_dst)
                    else:
                        missing.append(url)
                continue

            # Fast single-file raw download path (avoids cloning 500MB binary PPTX repos)
            if src_cfg.get("raw_files"):
                branch = src_cfg.get("branch", "main")
                for rel_src, rel_dst in src_cfg["raw_files"]:
                    dp = uni_dir / rel_dst
                    if dp.exists() and dp.stat().st_size > 256:
                        copied.append(rel_dst)
                    elif _download_raw_github_file(src_cfg["repo"], branch, rel_src, dp):
                        copied.append(rel_dst)
                    else:
                        missing.append(f"{src_cfg['repo']}:{rel_src}")
                continue

            repo_dir = _ensure_repo(src_cfg["repo"], src_cfg["cache_name"], cache_dir, tmp_root)
            if not repo_dir:
                missing.append(src_cfg["repo"])
                continue

            for rel_src, rel_dst in src_cfg.get("copy", []):
                sp = repo_dir / rel_src
                dp = uni_dir / rel_dst
                if not sp.exists():
                    missing.append(f"{src_cfg['repo']}:{rel_src}")
                    continue
                dp.parent.mkdir(parents=True, exist_ok=True)
                if sp.is_dir():
                    if dp.exists():
                        shutil.rmtree(dp)
                    shutil.copytree(sp, dp)
                else:
                    shutil.copy2(sp, dp)
                copied.append(rel_dst)

            for rel_pdf, rel_png in src_cfg.get("convert_pdf_to_png", []):
                sp = repo_dir / rel_pdf
                dp = uni_dir / rel_png
                if sp.exists() and _convert_pdf_to_png(sp, dp):
                    converted.append(rel_png)
                else:
                    missing.append(f"convert:{rel_pdf}")

    return {"school": school_id, "copied": copied, "converted": converted, "missing": missing}


def main() -> int:
    parser = argparse.ArgumentParser(description="Sync real upstream university PPTX, Marp, and Beamer templates.")
    parser.add_argument("--school", help="Single school id (thu, pku, zju, fdu, sjtu, ustc)")
    parser.add_argument("--all", action="store_true", help="Sync all built-in universities")
    parser.add_argument("--from-cache", type=Path, help="Optional local cache dir containing already-cloned upstream repos")
    args = parser.parse_args()

    targets = list(UPSTREAM_SPECS.keys()) if args.all else ([args.school] if args.school else [])
    if not targets:
        parser.error("Specify --school <id> or --all.")

    results = [fetch_school(s, cache_dir=args.from_cache) for s in targets]
    print(json.dumps(results, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
