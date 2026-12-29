#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-pptx>=1.0.2",
#   "jsonschema>=4.23.0",
#   "Pillow>=10.4.0",
#   "matplotlib>=3.9.0",
#   "Jinja2>=3.1.4",
#   "lxml>=5.2.0",
# ]
# ///
"""Automatic university template discovery & on-demand fetcher for uni-slides.

Enables the zero-friction workflow:
  User gives ONLY `<university name>` + `<format: html | pptx | latex>` ->
  1. Checks local `~/.cache/uni-slides/universities/<id>/` cache.
  2. Checks curated `templates/catalog.json` (24 major universities + 39-school Beamer collection).
  3. Searches GitHub on-the-fly for verified real `.pptx`, Marp `.css`, or Beamer `.sty` templates.
  4. Downloads, inspects (auto-detecting master_layouts vs clone_slides / Marp @theme / Beamer .sty),
     writes `theme.json`, registers into `~/.cache/uni-slides/registry.json`, and returns exact provenance.
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import ssl
import subprocess
import sys
import tempfile
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from common import (
    TEMPLATES_DIR,
    derive_palette_from_primary,
    get_cache_registry_path,
    get_cache_unis_dir,
    load_registry,
    resolve_university_dir,
    safe_slug,
)
from inspect_beamer_template import inspect_beamer_template
from inspect_pptx_template import inspect_pptx_template
from netutil import CURL_STALL_ARGS, FAILED_FETCHES, FAILURE_HINT, GIT_STALL_ARGS, candidate_urls, clear_failures, failure_hint_for, github_repo_url, log, record_failure, short_url, step

CATALOG_PATH = TEMPLATES_DIR / "catalog.json"
GIT_ENV = {**os.environ, "GIT_TERMINAL_PROMPT": "0"}


def _load_catalog() -> list[dict[str, Any]]:
    if not CATALOG_PATH.exists():
        return []
    return json.loads(CATALOG_PATH.read_text(encoding="utf-8")).get("universities", [])


def find_catalog_entry(query: str) -> dict[str, Any] | None:
    q = query.strip().lower()
    for entry in _load_catalog():
        candidates = [
            entry.get("id", ""),
            entry.get("name_zh", ""),
            entry.get("name_en", ""),
            entry.get("short_name", ""),
            *entry.get("aliases", []),
        ]
        if any(q == str(c).strip().lower() for c in candidates if c):
            return entry
    # Substring fallback for longer inputs like "北京航空航天大学计算机学院"
    for entry in _load_catalog():
        zh = entry.get("name_zh", "")
        if zh and zh in query:
            return entry
    return None


def find_catalog_entry_with_variant(query: str) -> tuple[dict[str, Any] | None, str | None]:
    """Resolve a university/org query to (catalog_entry, implicit_variant_id).
    Supports direct workplace preset style names like '极简白', '瑞士红白', '深蓝工程', '墨绿雅致',
    '暖纸编辑', '深色发布', or '商务蓝' without requiring '--org workplace --variant ...'."""
    hit = find_catalog_entry(query)
    if hit is not None:
        return hit, None
    q = query.strip().lower()
    if not q:
        return None, None
    for entry in _load_catalog():
        if entry.get("tier") != "workplace_preset" and entry.get("org_type") != "workplace":
            continue
        sources = entry.get("sources") or {}
        default_spec = sources.get("pptx")
        if isinstance(default_spec, dict):
            def_cands = [
                default_spec.get("variant_id") or "",
                default_spec.get("label") or "",
                *(default_spec.get("aliases") or []),
            ]
            if any(q == str(c).strip().lower() for c in def_cands if c):
                return entry, None
        for vspec in sources.get("pptx_variants") or []:
            v_cands = [
                vspec.get("id") or "",
                vspec.get("label") or "",
                *(vspec.get("aliases") or []),
            ]
            if any(q == str(c).strip().lower() for c in v_cands if c):
                return entry, vspec.get("id")
    return None, None


def _curl_download(url: str, dest: Path, timeout: int = 30, referer: str | None = None) -> bool:
    """Download `url` to `dest` (mirror-first for GitHub URLs, progress logged to stderr)."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    with step(f"下载 {short_url(url)}") as st:
        for cand in candidate_urls(url):
            if _curl_download_once(cand, dest, timeout=timeout, referer=referer):
                st["ok"] = True
                log(f"  已下载 {dest.stat().st_size / 1024:.0f} KB")
                return True
    record_failure(url)
    return False


def _curl_download_once(url: str, dest: Path, timeout: int = 30, referer: str | None = None) -> bool:
    cmd = ["curl", "-fsSL", "--max-time", str(timeout), *CURL_STALL_ARGS, "--retry", "2", "--retry-delay", "1", "--retry-all-errors"]
    if referer:
        cmd += ["-e", referer]
    cmd += [url, "-o", str(dest)]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout * 3 + 15)
        if proc.returncode == 0 and dest.exists() and dest.stat().st_size > 256:
            return True
        if proc.returncode == 28:
            log(f"  curl 超时/传输停滞 ({short_url(url)})")
    except subprocess.TimeoutExpired:
        log(f"  curl 超时 ({short_url(url)})")

    # Fallback: Python OpenSSL urllib (handles Chinese .edu.cn TLS ciphers where macOS LibreSSL curl resets)
    try:
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        ctx.options |= getattr(ssl, "OP_IGNORE_UNEXPECTED_EOF", 0)
        headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)"}
        if referer:
            headers["Referer"] = referer
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=min(timeout, 30), context=ctx) as resp:
            data = resp.read(150_000_000)
        if len(data) > 256:
            dest.write_bytes(data)
            return True
    except Exception:
        pass
    return False


def _git_clone(args: list[str], repo: str, dest: str, timeout: int) -> subprocess.CompletedProcess:
    """Run `git clone <args> <repo-url> <dest>` mirror-first with stall detection and progress logging."""
    last: subprocess.CompletedProcess | None = None
    with step(f"git clone {repo}") as st:
        for url in candidate_urls(github_repo_url(repo)):
            shutil.rmtree(dest, ignore_errors=True)
            Path(dest).mkdir(parents=True, exist_ok=True)
            try:
                last = subprocess.run(
                    ["git", *GIT_STALL_ARGS, "clone", *args, url, dest],
                    capture_output=True,
                    text=True,
                    timeout=timeout,
                    env=GIT_ENV,
                )
            except subprocess.TimeoutExpired:
                log(f"  git clone 超时 ({timeout}s)")
                last = subprocess.CompletedProcess(args=[], returncode=124, stdout="", stderr="timeout")
                continue
            if last.returncode == 0:
                st["ok"] = True
                return last
    record_failure(f"git clone {repo}")
    return last or subprocess.CompletedProcess(args=[], returncode=1, stdout="", stderr="")


def _git_checkout_single_file(repo: str, branch: str, rel_path: str, dest: Path, timeout: int = 90) -> bool:
    """Fetch a single file from official github.com via blobless partial clone (no full repo download)."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="unislides_raw_") as td:
        base_args = ["--depth", "1", "--filter=blob:none", "--no-checkout"]
        p = _git_clone(base_args + (["--branch", branch] if branch else []), repo, td, timeout=60)
        if p.returncode != 0 and branch:
            # Retry default HEAD branch if specified branch didn't match
            p = _git_clone(base_args, repo, td, timeout=60)
        if p.returncode != 0:
            return False
        co = subprocess.run(
            ["git", "-C", td, "checkout", "HEAD", "--", rel_path],
            capture_output=True,
            text=True,
            timeout=timeout,
            env=GIT_ENV,
        )
        src = Path(td) / rel_path
        if co.returncode == 0 and src.exists() and src.stat().st_size > 256:
            shutil.copy2(src, dest)
            return True
    return False


def _download_raw_github(repo: str, branch: str, rel_path: str, dest: Path) -> bool:
    enc = "/".join(urllib.parse.quote(seg) for seg in rel_path.split("/"))
    for br in dict.fromkeys([branch, "main", "master"]):
        if not br:
            continue
        url = f"https://raw.githubusercontent.com/{repo}/{br}/{enc}"
        if _curl_download(url, dest, timeout=20):
            return True
    return _git_checkout_single_file(repo, branch, rel_path, dest)


def _clone_shallow(repo: str, dest: Path, timeout: int = 45) -> bool:
    proc = _git_clone(["--depth", "1"], repo, str(dest), timeout=timeout)
    if proc.returncode == 0 and dest.exists():
        return True
    # Fallback: official GitHub zipball via Python OpenSSL (handles macOS LibreSSL git TLS resets)
    shutil.rmtree(dest, ignore_errors=True)
    for br in ("main", "master"):
        zip_url = f"https://codeload.github.com/{repo}/zip/refs/heads/{br}"
        with tempfile.TemporaryDirectory(prefix="unislides_ghzip_") as td:
            zp = Path(td) / "repo.zip"
            if not _curl_download(zip_url, zp, timeout=timeout):
                continue
            try:
                with zipfile.ZipFile(zp, "r") as zf:
                    zf.extractall(td)
                roots = [p for p in Path(td).iterdir() if p.is_dir()]
                if roots:
                    shutil.copytree(roots[0], dest)
                    return True
            except Exception:
                continue
    return False


def _list_repo_files_blobless(repo: str, timeout: int = 18) -> list[str]:
    with tempfile.TemporaryDirectory(prefix="unislides_ls_") as td:
        dest = Path(td) / "repo"
        p = _git_clone(["--depth", "1", "--filter=blob:none", "--no-checkout"], repo, str(dest), timeout=timeout)
        if p.returncode != 0:
            return []
        ls = subprocess.run(
            ["git", "-C", str(dest), "-c", "core.quotePath=false", "ls-tree", "-r", "--name-only", "HEAD"],
            capture_output=True,
            text=True,
            timeout=10,
            env=GIT_ENV,
        )
        return ls.stdout.splitlines() if ls.returncode == 0 else []


def _search_github_repos(query: str, per_page: int = 5) -> list[dict[str, Any]]:
    url = f"https://api.github.com/search/repositories?per_page={per_page}&sort=stars&q={urllib.parse.quote(query)}"
    proc = subprocess.run(
        ["curl", "-fsSL", "--retry", "2", "--retry-delay", "1", "-H", "User-Agent: uni-slides", url],
        capture_output=True,
        text=True,
        timeout=15,
    )
    if proc.returncode != 0:
        return []
    try:
        return json.loads(proc.stdout).get("items", [])
    except Exception:
        return []


def _extract_marp_theme_name(css_path: Path) -> str | None:
    text = css_path.read_text(encoding="utf-8", errors="ignore")
    m = re.search(r"/\*\s*@theme\s+([A-Za-z0-9_\-]+)\s*\*/", text)
    return m.group(1) if m else None


def _register_university(entry: dict[str, Any]) -> None:
    """Register dynamically fetched school inside user cache registry (~/.cache/uni-slides/registry.json),
    keeping the Skill directory itself 100% read-only."""
    cache_reg_path = get_cache_registry_path()
    cache_reg_path.parent.mkdir(parents=True, exist_ok=True)
    if cache_reg_path.exists():
        reg = json.loads(cache_reg_path.read_text(encoding="utf-8"))
    else:
        reg = {"schema_version": "1.0", "universities": []}
    unis = reg.get("universities", [])
    existing_ids = {u["id"] for u in unis}
    if entry["id"] in existing_ids:
        return
    unis.append({
        "id": entry["id"],
        "name_zh": entry["name_zh"],
        "name_en": entry.get("name_en", entry["name_zh"]),
        "short_name": entry.get("short_name", entry["id"].upper()[:6]),
        "aliases": list(dict.fromkeys([entry["id"], entry["name_zh"], *entry.get("aliases", [])])),
        "path": f"universities/{entry['id']}",
    })
    reg["universities"] = unis
    cache_reg_path.write_text(json.dumps(reg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _load_or_init_theme(uni_dir: Path, meta: dict[str, Any]) -> dict[str, Any]:
    theme_path = uni_dir / "theme.json"
    if theme_path.exists():
        return json.loads(theme_path.read_text(encoding="utf-8"))
    primary = meta.get("primary_color") or "#1B365D"
    palette = derive_palette_from_primary(primary)
    sid = meta["id"]
    zh = meta["name_zh"]
    en = meta.get("name_en", zh)
    short = meta.get("short_name", sid.upper()[:6])
    return {
        "id": sid,
        "name_zh": zh,
        "name_en": en,
        "short_name": short,
        "archetype": "academic-clean",
        "aliases": list(dict.fromkeys([sid, zh, en, short, *meta.get("aliases", [])])),
        "motto": "",
        "colors": palette,
        "typography": {
            "heading_zh": "PingFang SC, Microsoft YaHei, Noto Sans CJK SC, sans-serif",
            "body_zh": "PingFang SC, Microsoft YaHei, Noto Sans CJK SC, sans-serif",
            "heading_en": "Helvetica Neue, Arial, sans-serif",
            "body_en": "Helvetica Neue, Arial, sans-serif",
            "mono": "Menlo, Consolas, monospace",
            "pptx_heading_font": "Microsoft YaHei",
            "pptx_body_font": "Microsoft YaHei",
        },
        "branding": {
            "logo_path": None,
            "logo_monogram": short,
            "footer_template": "{school_zh} · {venue}",
        },
        "pptx": {
            "template_path": None,
            "template_kind": "master_layouts",
            "aspect_ratio": "16:9",
            "layout_map": {},
        },
        "marp": {
            "mode": "generic",
            "upstream_dir": None,
            "css_file": None,
            "theme_name": "default",
        },
        "latex": {
            "upstream_mode": "generic",
            "upstream_dir": None,
            "theme_sty": None,
            "use_ctex": True,
            "community_repo_hint": "",
        },
        "official_resources": {
            "vi_portal_note": f"Auto-installed from real upstream open-source template for {zh}.",
        },
    }


def _normalize_potx_to_pptx(src: Path, dst: Path) -> None:
    """Convert .potx (PowerPoint Template) to standard .pptx so python-pptx opens it cleanly.
    If src is already a standard .pptx, copies directly."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src, "r") as zin:
        ct_xml = zin.read("[Content_Types].xml").decode("utf-8", errors="ignore")
        if "presentationml.template.main+xml" not in ct_xml:
            if src.resolve() != dst.resolve():
                shutil.copy2(src, dst)
            return
        new_ct = ct_xml.replace(
            "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        ).encode("utf-8")
        with zipfile.ZipFile(dst, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "[Content_Types].xml":
                    zout.writestr(item, new_ct)
                else:
                    zout.writestr(item, zin.read(item.filename))


def _decode_zip_name(raw_name: str) -> str:
    try:
        raw_bytes = raw_name.encode("cp437")
    except Exception:
        return raw_name
    for enc in ("utf-8", "gb18030", "gbk"):
        try:
            return raw_bytes.decode(enc)
        except Exception:
            continue
    return raw_name


class _RangeHTTPFile(io.RawIOBase):
    """Seekable HTTP 206 Range reader so zipfile can extract one .pptx from a huge remote ZIP."""

    def __init__(self, url: str, referer: str | None = None, timeout: int = 30) -> None:
        self.url = url
        self.referer = referer
        self.timeout = timeout
        self.pos = 0
        self.ctx = ssl.create_default_context()
        self.ctx.check_hostname = False
        self.ctx.verify_mode = ssl.CERT_NONE
        self.ctx.options |= getattr(ssl, "OP_IGNORE_UNEXPECTED_EOF", 0)
        self.size = self._probe_size()

    def _headers(self, extra: dict[str, str] | None = None) -> dict[str, str]:
        h = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)"}
        if self.referer:
            h["Referer"] = self.referer
        if extra:
            h.update(extra)
        return h

    def _probe_size(self) -> int:
        req = urllib.request.Request(self.url, headers=self._headers({"Range": "bytes=0-0"}))
        with urllib.request.urlopen(req, timeout=self.timeout, context=self.ctx) as resp:
            if getattr(resp, "status", 200) != 206:
                raise RuntimeError("HTTP 206 Range not supported")
            cr = resp.headers.get("Content-Range", "")
            return int(cr.split("/")[-1])

    def readable(self) -> bool:
        return True

    def seekable(self) -> bool:
        return True

    def tell(self) -> int:
        return self.pos

    def seek(self, offset: int, whence: int = io.SEEK_SET) -> int:
        if whence == io.SEEK_SET:
            self.pos = offset
        elif whence == io.SEEK_CUR:
            self.pos += offset
        elif whence == io.SEEK_END:
            self.pos = self.size + offset
        return self.pos

    def read(self, n: int = -1) -> bytes:
        if self.pos >= self.size:
            return b""
        end = self.size - 1 if (n is None or n < 0) else min(self.pos + n - 1, self.size - 1)
        req = urllib.request.Request(self.url, headers=self._headers({"Range": f"bytes={self.pos}-{end}"}))
        with urllib.request.urlopen(req, timeout=max(self.timeout, 90), context=self.ctx) as resp:
            data = resp.read()
        self.pos += len(data)
        return data


def _choose_zip_pptx_member(zf: zipfile.ZipFile, member_hint: str | None = None) -> zipfile.ZipInfo | None:
    cands = []
    for info in zf.infolist():
        if info.is_dir() or info.file_size < 10_000:
            continue
        dec = _decode_zip_name(info.filename)
        base = Path(dec).name
        if base.startswith(("~$", ".")) or "__MACOSX" in dec:
            continue
        if member_hint and (info.filename == member_hint or dec == member_hint or dec.endswith(member_hint)):
            return info
        if dec.lower().endswith((".pptx", ".potx")):
            score = 0
            if any(k in dec.lower() for k in ("16-9", "16:9", "16_9", "宽屏")):
                score += 4
            if any(k in dec.lower() for k in ("模板", "模版", "template", "学术", "答辩")):
                score += 3
            if "4-3" in dec.lower() or "4:3" in dec.lower():
                score -= 3
            cands.append((score, info.file_size, info))
    if cands:
        cands.sort(key=lambda x: (x[0], -abs(x[1] - 2_000_000)), reverse=True)
        return cands[0][2]
    return None


def _extract_pptx_from_zip(zip_path: Path, out_pptx: Path, member_hint: str | None = None) -> bool:
    """Extract a .pptx or .potx template from a ZIP archive and normalize to .pptx."""
    try:
        with zipfile.ZipFile(zip_path, "r") as zf:
            chosen = _choose_zip_pptx_member(zf, member_hint=member_hint)
            if chosen is None:
                return False
            out_pptx.parent.mkdir(parents=True, exist_ok=True)
            raw_tmp = out_pptx.parent / ("_extracted" + Path(chosen.filename).suffix.lower())
            raw_tmp.write_bytes(zf.read(chosen.filename))
            _normalize_potx_to_pptx(raw_tmp, out_pptx)
            raw_tmp.unlink(missing_ok=True)
            return out_pptx.exists() and out_pptx.stat().st_size > 10_000
    except Exception:
        return False


def _extract_pptx_from_remote_zip(
    url: str, out_pptx: Path, member_hint: str | None = None, referer: str | None = None
) -> bool:
    """Extract only the target .pptx/.potx from a remote ZIP via HTTP 206 Range requests."""
    try:
        rf = _RangeHTTPFile(url, referer=referer, timeout=30)
        with zipfile.ZipFile(rf, "r") as zf:
            chosen = _choose_zip_pptx_member(zf, member_hint=member_hint)
            if chosen is None:
                return False
            out_pptx.parent.mkdir(parents=True, exist_ok=True)
            raw_tmp = out_pptx.parent / ("_extracted" + Path(chosen.filename).suffix.lower())
            raw_tmp.write_bytes(zf.read(chosen.filename))
            _normalize_potx_to_pptx(raw_tmp, out_pptx)
            raw_tmp.unlink(missing_ok=True)
            return out_pptx.exists() and out_pptx.stat().st_size > 10_000
    except Exception:
        return False


def _extract_pptx_from_rar(rar_path: Path, out_pptx: Path, member_hint: str | None = None) -> bool:
    """Extract a .pptx or .potx from a .rar archive using system bsdtar/tar, unar, or 7z."""
    tar_bin = shutil.which("bsdtar")
    if not tar_bin:
        cand = shutil.which("tar")
        if cand:
            ver = subprocess.run([cand, "--version"], capture_output=True, text=True, timeout=5)
            if "bsdtar" in (ver.stdout + ver.stderr).lower() or "libarchive" in (ver.stdout + ver.stderr).lower():
                tar_bin = cand
    unar_bin = shutil.which("unar")
    sevenz_bin = shutil.which("7z")
    if not (tar_bin or unar_bin or sevenz_bin):
        return False

    with tempfile.TemporaryDirectory(prefix="unislides_rar_") as td:
        td_p = Path(td)
        if tar_bin:
            cmd = [tar_bin, "-xf", str(rar_path), "-C", str(td_p)]
            if member_hint:
                cmd.append(member_hint)
            subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        elif unar_bin:
            subprocess.run([unar_bin, "-f", "-o", str(td_p), str(rar_path)], capture_output=True, text=True, timeout=60)
        elif sevenz_bin:
            cmd = [sevenz_bin, "x", "-y", f"-o{td_p}", str(rar_path)]
            if member_hint:
                cmd.append(member_hint)
            subprocess.run(cmd, capture_output=True, text=True, timeout=60)

        cands = [
            p for p in td_p.rglob("*")
            if p.is_file() and p.suffix.lower() in (".pptx", ".potx")
            and not p.name.startswith(("~$", ".")) and p.stat().st_size > 10_000
        ]
        if not cands:
            return False
        chosen = cands[0]
        if member_hint:
            for c in cands:
                if c.as_posix().endswith(member_hint) or c.name == Path(member_hint).name:
                    chosen = c
                    break
        try:
            with zipfile.ZipFile(chosen, "r") as zf:
                if "ppt/presentation.xml" not in zf.namelist():
                    return False
            _normalize_potx_to_pptx(chosen, out_pptx)
            return out_pptx.exists() and out_pptx.stat().st_size > 10_000
        except Exception:
            return False


def _download_range_prefix(url: str, dest: Path, max_bytes: int, referer: str | None = None, timeout: int = 45) -> bool:
    """Download only the first max_bytes via HTTP 206 Range (for streaming RAR first-member extraction)."""
    try:
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        ctx.options |= getattr(ssl, "OP_IGNORE_UNEXPECTED_EOF", 0)
        headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)", "Range": f"bytes=0-{max_bytes - 1}"}
        if referer:
            headers["Referer"] = referer
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
            data = resp.read(max_bytes)
        if len(data) > 1024:
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(data)
            return True
    except Exception:
        pass
    return False


def _fetch_catalog_pptx(spec: dict[str, Any], out_pptx: Path) -> bool:
    """Fetch a catalog PPTX source from GitHub raw/partial-clone OR direct HTTP/HTTPS URL (.pptx/.potx/.zip/.rar)."""
    with tempfile.TemporaryDirectory(prefix="unislides_dl_") as td:
        td_p = Path(td)
        if spec.get("url"):
            url = spec["url"]
            ext = Path(urllib.parse.urlparse(url).path).suffix.lower()
            if ext not in (".pptx", ".potx", ".zip", ".rar"):
                arch = spec.get("archive")
                ext = f".{arch}" if arch in ("zip", "rar") else ".pptx"
            if ext == ".zip":
                if _extract_pptx_from_remote_zip(
                    url, out_pptx, member_hint=spec.get("zip_member"), referer=spec.get("referer")
                ):
                    return True
            raw_dl = td_p / f"download{ext}"
            if ext == ".rar" and spec.get("rar_prefix_mb"):
                if _download_range_prefix(
                    url, raw_dl, int(spec["rar_prefix_mb"]) * 1_000_000, referer=spec.get("referer")
                ):
                    if _extract_pptx_from_rar(raw_dl, out_pptx, member_hint=spec.get("rar_member") or spec.get("zip_member")):
                        return True
            if not _curl_download(url, raw_dl, timeout=120, referer=spec.get("referer")):
                return False
        elif spec.get("repo") and spec.get("raw_file"):
            ext = Path(spec["raw_file"]).suffix.lower() or ".pptx"
            raw_dl = td_p / f"download{ext}"
            if not _download_raw_github(spec["repo"], spec.get("branch", "main"), spec["raw_file"], raw_dl):
                return False
        else:
            return False

        if raw_dl.suffix.lower() == ".zip":
            return _extract_pptx_from_zip(raw_dl, out_pptx, member_hint=spec.get("zip_member"))
        if raw_dl.suffix.lower() == ".rar":
            return _extract_pptx_from_rar(raw_dl, out_pptx, member_hint=spec.get("rar_member") or spec.get("zip_member"))
        try:
            _normalize_potx_to_pptx(raw_dl, out_pptx)
            return out_pptx.exists() and out_pptx.stat().st_size > 10_000
        except Exception:
            return False


def _pptx_source_key(spec: dict[str, Any] | None) -> str | None:
    if not spec:
        return None
    if spec.get("url"):
        return f"url:{spec['url']}"
    if spec.get("repo") and spec.get("raw_file"):
        return f"gh:{spec['repo']}@{spec.get('branch', 'main')}:{spec['raw_file']}"
    return None


def _list_catalog_pptx_variants(
    cat_entry: dict[str, Any] | None,
    theme: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    sources = (cat_entry or {}).get("sources") or {}
    out: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    default_spec = sources.get("pptx")
    if isinstance(default_spec, dict):
        did = default_spec.get("variant_id") or "default"
        seen_ids.add(did)
        out.append({
            "id": did,
            "label": default_spec.get("label") or "默认模板",
            "default": True,
            "aliases": default_spec.get("aliases") or [],
        })
    elif theme and (theme.get("pptx") or {}).get("template_path"):
        seen_ids.add("default")
        out.append({
            "id": "default",
            "label": (theme.get("pptx") or {}).get("label") or "默认模板",
            "default": True,
            "aliases": [],
        })
    for v in sources.get("pptx_variants") or []:
        if isinstance(v, dict) and v.get("id") and v["id"] not in seen_ids:
            seen_ids.add(v["id"])
            out.append({
                "id": v["id"],
                "label": v.get("label") or v["id"],
                "default": False,
                "aliases": v.get("aliases") or [],
            })
    for vid, vcfg in ((theme or {}).get("pptx_variants") or {}).items():
        if isinstance(vcfg, dict) and vid not in seen_ids:
            seen_ids.add(vid)
            out.append({
                "id": vid,
                "label": vcfg.get("label") or vid,
                "default": False,
                "aliases": vcfg.get("aliases") or [],
                "local": True,
            })
    return out


def _normalize_user_variant_id(variant_query: str) -> str:
    """Turn a user-supplied variant name (ASCII or Chinese, e.g. '年终总结' or 'weekly') into a safe directory slug."""
    raw = variant_query.strip()
    ascii_slug = re.sub(r"[^a-z0-9_\-]+", "_", raw.lower()).strip("_")
    if ascii_slug and len(ascii_slug) >= 2:
        return ascii_slug[:32]
    import hashlib
    return "v_" + hashlib.sha1(raw.encode("utf-8")).hexdigest()[:8]


def _resolve_pptx_variant(
    cat_entry: dict[str, Any] | None,
    variant_query: str | None,
    theme: dict[str, Any] | None = None,
) -> tuple[str | None, dict[str, Any] | None]:
    """Resolve optional --variant against a university/org's default pptx, catalog pptx_variants,
    AND locally cached theme['pptx_variants'] (for workplace/user-saved multi-style templates).
    Returns (resolved_variant_id_or_None_for_default, catalog_pptx_spec_or_None)."""
    sources = (cat_entry or {}).get("sources") or {}
    default_spec = sources.get("pptx")
    variants = sources.get("pptx_variants") or []
    local_variants = (theme or {}).get("pptx_variants") or {}
    if not variant_query or not variant_query.strip():
        return None, default_spec

    q = variant_query.strip().lower()
    # 1. Exact match against default variant metadata
    if isinstance(default_spec, dict):
        def_cands = [
            "default",
            default_spec.get("variant_id") or "",
            default_spec.get("label") or "",
            *(default_spec.get("aliases") or []),
        ]
        if any(q == str(c).strip().lower() for c in def_cands if c):
            return None, default_spec
    elif q == "default":
        return None, None

    # 2. Exact match against catalog pptx_variants
    for v in variants:
        cands = [v.get("id") or "", v.get("label") or "", *(v.get("aliases") or [])]
        if any(q == str(c).strip().lower() for c in cands if c):
            return v["id"], v

    # 3. Exact match against locally cached user/org pptx_variants
    for vid, vcfg in local_variants.items():
        if not isinstance(vcfg, dict):
            continue
        cands = [vid, vcfg.get("label") or "", *(vcfg.get("aliases") or [])]
        if any(q == str(c).strip().lower() for c in cands if c):
            return vid, None

    # 4. Substring match (catalog first, then local user/org variants, then default)
    for v in variants:
        cands = [v.get("id") or "", v.get("label") or "", *(v.get("aliases") or [])]
        if any((c and (q in str(c).lower() or str(c).lower() in q)) for c in cands):
            return v["id"], v
    for vid, vcfg in local_variants.items():
        if not isinstance(vcfg, dict):
            continue
        cands = [vid, vcfg.get("label") or "", *(vcfg.get("aliases") or [])]
        if any((c and (q in str(c).lower() or str(c).lower() in q)) for c in cands):
            return vid, None
    if isinstance(default_spec, dict):
        def_cands = [
            default_spec.get("variant_id") or "",
            default_spec.get("label") or "",
            *(default_spec.get("aliases") or []),
        ]
        if any((c and (q in str(c).lower() or str(c).lower() in q)) for c in def_cands):
            return None, default_spec

    avail = ", ".join(f"{x['id']}({x['label']})" for x in _list_catalog_pptx_variants(cat_entry, theme))
    org_lbl = (cat_entry or {}).get("name_zh") or (theme or {}).get("name_zh") or (cat_entry or {}).get("id") or "this organization"
    raise ValueError(f"Unknown PPTX variant '{variant_query}' for {org_lbl}. Available: {avail or 'default'}")


def _install_pptx_into_uni(
    pptx_src: Path,
    uni_dir: Path,
    theme: dict[str, Any],
    source_repo: str,
    variant_id: str | None = None,
    source_key: str | None = None,
    variant_label: str | None = None,
    variant_aliases: list[str] | None = None,
    variant_colors: dict[str, str] | None = None,
) -> dict[str, Any]:
    if variant_id:
        rel_path = f"upstream/pptx/variants/{variant_id}/template.pptx"
    else:
        rel_path = "upstream/pptx/template.pptx"
    dst = uni_dir / rel_path
    dst.parent.mkdir(parents=True, exist_ok=True)
    _normalize_potx_to_pptx(pptx_src, dst)
    inspected = inspect_pptx_template(dst, out_dir=None, school_id=theme["id"], name_zh=theme["name_zh"])
    rep = inspected["report"]
    upstream_url = source_repo if source_repo.startswith(("http://", "https://", "user_supplied:")) else f"https://github.com/{source_repo}"
    pptx_meta: dict[str, Any] = {
        "template_path": rel_path,
        "template_kind": rep["template_kind"],
        "aspect_ratio": rep["aspect_ratio"],
        "layout_map": rep["layout_map"],
        "prototype_slides": rep.get("prototype_slides", {}),
    }
    if source_key:
        pptx_meta["catalog_source_id"] = source_key
    if variant_label:
        pptx_meta["label"] = variant_label
    if variant_aliases:
        pptx_meta["aliases"] = list(dict.fromkeys(variant_aliases))
    if variant_colors and variant_colors.get("primary"):
        pptx_meta["colors"] = derive_palette_from_primary(variant_colors["primary"], variant_colors.get("accent"))
    elif variant_id and inspected.get("theme", {}).get("colors"):
        pptx_meta["colors"] = inspected["theme"]["colors"]
    if variant_id:
        pptx_meta["upstream_pptx"] = upstream_url
        theme.setdefault("pptx_variants", {})[variant_id] = pptx_meta
    else:
        theme["pptx"] = pptx_meta
        theme.setdefault("official_resources", {})["upstream_pptx"] = upstream_url
        if variant_colors and variant_colors.get("primary"):
            theme["colors"] = derive_palette_from_primary(variant_colors["primary"], variant_colors.get("accent"))
    if rep.get("dominant_shape_colors") and theme.get("colors", {}).get("primary") == "#1B365D":
        theme["colors"] = inspected["theme"]["colors"]
    return rep


def _extract_pptx_visual_assets(pptx_path: Path, out_dir: Path) -> tuple[str | None, str | None]:
    """Extract real university logo/wordmark and cover background photo from a real .pptx template."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.oxml.ns import qn

    WEB_EXTS = {"png", "jpg", "jpeg", "gif", "webp", "svg"}
    out_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(pptx_path))
    slide_w = max(int(prs.slide_width), 1)
    slide_h = max(int(prs.slide_height), 1)

    logo_cands: list[tuple[float, bytes, str]] = []
    bg_cands: list[tuple[float, bytes, str]] = []

    def _scan_shapes(shapes: Any, bonus: float, allow_bg: bool) -> None:
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                try:
                    _scan_shapes(sh.shapes, bonus * 0.9, allow_bg=False)
                except Exception:
                    pass
                continue
            if sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
                continue
            try:
                img = sh.image
                ext = img.ext.lower()
                if ext not in WEB_EXTS:
                    continue
                wr = sh.width / slide_w
                hr = sh.height / slide_h
                tr = sh.top / slide_h
                if allow_bg and wr >= 0.55 and hr >= 0.42:
                    bg_cands.append((bonus + wr * hr * 4.0, img.blob, ext))
                    continue
                if wr > 0.65 and hr > 0.65:
                    continue
                if wr < 0.02 or hr < 0.02:
                    continue
                aspect = sh.width / max(sh.height, 1)
                if not (0.45 <= aspect <= 7.5):
                    continue
                score = bonus
                if tr < 0.34:
                    score += 3.5
                elif tr > 0.74:
                    score += 1.5
                if ext in ("png", "svg"):
                    score += 2.0
                if 1.2 <= aspect <= 5.5:
                    score += 1.0
                logo_cands.append((score, img.blob, ext))
            except Exception:
                continue

    def _scan_bg_xml(part_holder: Any, bonus: float) -> None:
        try:
            cSld = part_holder._element.cSld
            bg = cSld.find(qn("p:bg"))
            if bg is None:
                return
            blip = bg.find(f".//{qn('a:blip')}")
            if blip is None:
                return
            rid = blip.get(qn("r:embed"))
            if not rid or rid not in part_holder.part.rels:
                return
            img_part = part_holder.part.rels[rid].target_part
            ext = Path(str(img_part.partname)).suffix.lstrip(".").lower()
            if ext in WEB_EXTS:
                bg_cands.append((bonus + 5.0, img_part.blob, ext))
        except Exception:
            pass

    for master in prs.slide_masters:
        _scan_bg_xml(master, bonus=2.0)
        _scan_shapes(master.shapes, bonus=4.5, allow_bg=False)
        for l_idx, layout in enumerate(master.slide_layouts):
            if l_idx == 0:
                _scan_bg_xml(layout, bonus=4.0)
            _scan_shapes(layout.shapes, bonus=3.0 if l_idx == 0 else 2.2, allow_bg=(l_idx == 0))

    slides = list(prs.slides)
    if slides:
        _scan_bg_xml(slides[0], bonus=5.0)
        _scan_shapes(slides[0].shapes, bonus=2.8, allow_bg=True)
        for sl in slides[1:3]:
            _scan_shapes(sl.shapes, bonus=1.8, allow_bg=False)

    logo_name: str | None = None
    if logo_cands:
        logo_cands.sort(key=lambda x: x[0], reverse=True)
        _, blob, ext = logo_cands[0]
        logo_name = f"logo.{ext}"
        (out_dir / logo_name).write_bytes(blob)

    bg_name: str | None = None
    if bg_cands:
        bg_cands.sort(key=lambda x: x[0], reverse=True)
        _, blob, ext = bg_cands[0]
        bg_name = f"cover_bg.{ext}"
        (out_dir / bg_name).write_bytes(blob)

    return logo_name, bg_name


def _derive_marp_from_real_pptx(pptx_path: Path, uni_dir: Path, theme: dict[str, Any]) -> dict[str, Any]:
    """Derive an authentic Marp HTML theme directly from a university's real .pptx assets
    (real extracted school logo/wordmark, real cover background photo, and real primary color)."""
    marp_dst = uni_dir / "upstream" / "marp_from_pptx"
    if marp_dst.exists():
        shutil.rmtree(marp_dst)
    marp_dst.mkdir(parents=True, exist_ok=True)

    logo_name, bg_name = _extract_pptx_visual_assets(pptx_path, marp_dst)
    sid = re.sub(r"[^a-zA-Z0-9_]", "_", theme.get("id", "uni"))
    theme_name = f"uni_{sid}"
    colors = theme.get("colors") or {}
    primary = colors.get("primary") or "#1B365D"
    primary_dark = colors.get("primary_dark") or primary
    surface = colors.get("surface") or "#F5F7FA"

    header_logo_css = (
        f"background-image: url('{logo_name}'); background-position: right center; "
        f"background-repeat: no-repeat; background-size: auto 38px; padding-right: 180px;"
        if logo_name
        else ""
    )
    cover_bg_css = (
        f"background-image: linear-gradient(rgba(255,255,255,0.84), rgba(255,255,255,0.88)), url('{bg_name}'); "
        f"background-size: cover; background-position: center;"
        if bg_name
        else f"background: linear-gradient(180deg, {primary} 0, {primary} 12px, #ffffff 12px, #ffffff 100%);"
    )

    css = f"""/* @theme {theme_name} */
@import 'default';

section {{
  background-color: #ffffff;
  color: #1f2328;
  font-family: "PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif;
  font-size: 24px;
  line-height: 1.5;
  padding: 92px 64px 58px 64px;
}}
section header {{
  left: 56px;
  right: 56px;
  top: 18px;
  height: 54px;
  line-height: 54px;
  {header_logo_css}
  color: {primary};
  font-size: 30px;
  font-weight: 700;
  border-bottom: 2.5px solid {primary};
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}}
section h1, section h2, section h3 {{
  color: {primary};
}}
section strong {{
  color: {primary_dark};
}}
section table th {{
  background-color: {primary};
  color: #ffffff;
}}
section footer {{
  color: #59636e;
  font-size: 16px;
  left: 56px;
  bottom: 20px;
}}
section::after {{
  color: {primary};
  font-size: 16px;
  font-weight: 600;
  right: 56px;
  bottom: 20px;
}}
section.pptx-cover {{
  padding: 56px 84px;
  display: flex;
  flex-direction: column;
  justify-content: center;
  text-align: center;
  {cover_bg_css}
}}
section.pptx-cover header {{
  display: none;
}}
section.pptx-cover .uni-logo {{
  max-height: 76px;
  max-width: 340px;
  object-fit: contain;
  margin: 0 auto 24px auto;
  display: block;
}}
section.pptx-cover h1 {{
  font-size: 42px;
  line-height: 1.28;
  color: {primary};
  margin: 0 0 14px 0;
}}
section.pptx-cover h2 {{
  font-size: 24px;
  color: #2b3a4a;
  font-weight: 500;
  margin: 0 0 22px 0;
}}
section.pptx-cover p {{
  font-size: 20px;
  color: #333333;
  margin: 0;
}}
section.pptx-section {{
  background-color: {surface};
  border-left: 14px solid {primary};
  display: flex;
  flex-direction: column;
  justify-content: center;
  padding: 64px 84px;
}}
section.pptx-section header {{
  display: none;
}}
section.pptx-section h1 {{
  font-size: 44px;
  color: {primary};
  margin: 0 0 14px 0;
}}
section.pptx-section p {{
  font-size: 24px;
  color: #444d56;
}}
"""
    (marp_dst / "theme.css").write_text(css, encoding="utf-8")
    theme["marp"] = {
        "mode": "pptx_derived_marp",
        "upstream_dir": "upstream/marp_from_pptx",
        "css_file": "theme.css",
        "theme_name": theme_name,
        "logo_file": logo_name,
        "cover_bg_file": bg_name,
    }
    return {
        "mode": "pptx_derived_marp",
        "css_file": "theme.css",
        "theme_name": theme_name,
        "logo_extracted": bool(logo_name),
        "cover_bg_extracted": bool(bg_name),
    }


def _install_marp_repo_into_uni(repo: str, css_hint: str | None, uni_dir: Path, theme: dict[str, Any]) -> dict[str, Any] | None:
    marp_dst = uni_dir / "upstream" / "marp"
    with tempfile.TemporaryDirectory(prefix="unislides_marp_fetch_") as td:
        cloned = Path(td) / "repo"
        if not _clone_shallow(repo, cloned):
            return None
        # Find CSS file with /* @theme ... */
        css_cand: Path | None = None
        if css_hint and (cloned / css_hint).exists():
            css_cand = cloned / css_hint
        else:
            for p in sorted(cloned.rglob("*.css")):
                if _extract_marp_theme_name(p):
                    css_cand = p
                    break
        if not css_cand:
            return None
        theme_name = _extract_marp_theme_name(css_cand) or css_cand.stem
        if marp_dst.exists():
            shutil.rmtree(marp_dst)
        shutil.copytree(cloned, marp_dst, ignore=shutil.ignore_patterns(".git", "*.pdf", "*.pptx", "*.mp4"))
        rel_css = str(css_cand.relative_to(cloned))
        theme["marp"] = {
            "mode": "custom_marp",
            "upstream_dir": "upstream/marp",
            "css_file": rel_css,
            "theme_name": theme_name,
        }
        theme.setdefault("official_resources", {})["upstream_marp"] = f"https://github.com/{repo} ({rel_css})"
        return {"repo": repo, "css_file": rel_css, "theme_name": theme_name}


def _install_beamer_repo_into_uni(repo: str, sty_hint: str | None, uni_dir: Path, theme: dict[str, Any]) -> dict[str, Any] | None:
    beamer_dst = uni_dir / "upstream" / "beamer"
    with tempfile.TemporaryDirectory(prefix="unislides_beamer_fetch_") as td:
        cloned = Path(td) / "repo"
        if not _clone_shallow(repo, cloned):
            return None
        sty_cand: Path | None = None
        if sty_hint and (cloned / sty_hint).exists():
            sty_cand = cloned / sty_hint
        else:
            stys = sorted(cloned.rglob("*.sty"))
            # Prefer beamertheme*.sty, then root-level *.sty
            for p in stys:
                if p.name.lower().startswith("beamertheme"):
                    sty_cand = p
                    break
            if not sty_cand and stys:
                sty_cand = stys[0]
        if not sty_cand:
            return None
        if beamer_dst.exists():
            shutil.rmtree(beamer_dst)
        # Copy the directory containing the .sty (or whole repo root if sty is in a subfolder like themes/)
        shutil.copytree(cloned, beamer_dst, ignore=shutil.ignore_patterns(".git", "*.pdf"))
        # Re-copy any vector logo PDFs (exclude main.pdf / slides.pdf)
        for pdf in cloned.rglob("*.pdf"):
            if pdf.name.lower() not in ("main.pdf", "slides.pdf", "demo.pdf", "example.pdf"):
                target_pdf = beamer_dst / pdf.relative_to(cloned)
                target_pdf.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(pdf, target_pdf)

        rel_sty = str(sty_cand.relative_to(cloned))
        # Inspect colors from real .sty
        try:
            b_insp = inspect_beamer_template(beamer_dst / rel_sty)
            if b_insp["report"].get("detected_colors") and theme.get("colors", {}).get("primary") == "#1B365D":
                theme["colors"] = b_insp["theme"]["colors"]
        except Exception:
            pass

        theme["latex"] = {
            "upstream_mode": "auto_beamer",
            "upstream_dir": "upstream/beamer",
            "theme_sty": f"upstream/beamer/{rel_sty}",
            "use_ctex": True,
            "community_repo_hint": f"https://github.com/{repo}",
        }
        theme.setdefault("official_resources", {})["upstream_beamer"] = f"https://github.com/{repo} ({rel_sty})"
        return {"repo": repo, "main_sty": rel_sty}


def _install_from_beamer_collection(code: str, uni_dir: Path, theme: dict[str, Any]) -> dict[str, Any] | None:
    """Fetch a school's real color/logo Beamer pack from Anthony827624/University_Beamer_Collection."""
    repo = "Anthony827624/University_Beamer_Collection"
    beamer_dst = uni_dir / "upstream" / "beamer"
    with tempfile.TemporaryDirectory(prefix="unislides_ubc_") as td:
        cloned = Path(td) / "repo"
        if not _clone_shallow(repo, cloned):
            return None
        res_dir = cloned / "resource" / code
        if not res_dir.is_dir():
            return None
        if beamer_dst.exists():
            shutil.rmtree(beamer_dst)
        shutil.copytree(res_dir, beamer_dst)
        # Check for colors.sty and any school logo image
        sty_file = beamer_dst / "colors.sty"
        for img in sorted(beamer_dst.glob("*")):
            if img.suffix.lower() in (".png", ".jpg", ".jpeg") and not theme["branding"].get("logo_path"):
                logo_dst = uni_dir / "upstream" / "assets" / f"logo{img.suffix.lower()}"
                logo_dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(img, logo_dst)
                theme["branding"]["logo_path"] = f"upstream/assets/{logo_dst.name}"
                break
        if sty_file.exists():
            try:
                b_insp = inspect_beamer_template(sty_file)
                if b_insp["report"].get("detected_colors"):
                    theme["colors"] = b_insp["theme"]["colors"]
            except Exception:
                pass
        theme.setdefault("official_resources", {})["upstream_beamer_collection"] = f"https://github.com/{repo}/tree/main/resource/{code}"
        return {"repo": repo, "collection_code": code}


def _has_local_format(
    search_dirs: list[Path],
    theme: dict[str, Any],
    fmt: str,
    variant_id: str | None = None,
    expected_source_key: str | None = None,
    check_staleness: bool = False,
) -> bool:
    for d in search_dirs:
        if not d.exists():
            continue
        if fmt == "pptx":
            if variant_id:
                v_cfg = (theme.get("pptx_variants") or {}).get(variant_id) or {}
                rel = v_cfg.get("template_path")
                if rel and (d / rel).exists():
                    if check_staleness and expected_source_key and v_cfg.get("catalog_source_id") != expected_source_key:
                        return False
                    return True
            else:
                pptx_cfg = theme.get("pptx") or {}
                rel = pptx_cfg.get("template_path")
                if rel and (d / rel).exists():
                    if check_staleness and expected_source_key:
                        upstream = str((theme.get("official_resources") or {}).get("upstream_pptx", ""))
                        if upstream.startswith("user_supplied:"):
                            return True
                        cached_key = pptx_cfg.get("catalog_source_id")
                        if cached_key and cached_key != expected_source_key:
                            return False
                        if not cached_key and expected_source_key.startswith("url:"):
                            # Refresh old pre-variant cache if default migrated to a direct URL asset
                            marker = (d / rel).with_suffix((d / rel).suffix + ".source")
                            if not (marker.exists() and marker.read_text(encoding="utf-8").strip() == expected_source_key[4:]):
                                return False
                    return True
        elif fmt == "html":
            marp = theme.get("marp") or {}
            if marp.get("mode") and marp.get("mode") != "generic":
                ud = marp.get("upstream_dir")
                if ud and (d / ud).is_dir():
                    return True
        elif fmt == "latex":
            ltx = theme.get("latex") or {}
            if ltx.get("upstream_mode") and ltx.get("upstream_mode") != "generic":
                ud = ltx.get("upstream_dir")
                if ud and (d / ud).is_dir():
                    return True
    return False


def _discover_github_for_format(school_query: str, fmt: str, uni_dir: Path, theme: dict[str, Any], auto_fetch: bool) -> dict[str, Any]:
    """Search GitHub dynamically for a real `.pptx`, Marp `.css`, or Beamer `.sty` template."""
    q_map = {
        "pptx": f"{school_query} PPT template",
        "html": f"{school_query} marp theme",
        "latex": f"{school_query} beamer theme",
    }
    repos = _search_github_repos(q_map[fmt], per_page=5)
    candidates: list[dict[str, Any]] = []

    for r in repos:
        full_name = r["full_name"]
        branch = r.get("default_branch", "main")
        files = _list_repo_files_blobless(full_name)
        if fmt == "pptx":
            hits = [f for f in files if f.lower().endswith(".pptx") and not Path(f).name.startswith("~$")]
            if hits:
                candidates.append({"repo": full_name, "branch": branch, "stars": r.get("stargazers_count", 0), "file": hits[0]})
        elif fmt == "html":
            hits = [f for f in files if f.lower().endswith(".css") and any(k in f.lower() for k in ("theme", "marp", theme["id"]))]
            if hits:
                candidates.append({"repo": full_name, "branch": branch, "stars": r.get("stargazers_count", 0), "file": hits[0]})
        elif fmt == "latex":
            hits = [f for f in files if f.lower().endswith(".sty")]
            if hits:
                candidates.append({"repo": full_name, "branch": branch, "stars": r.get("stargazers_count", 0), "file": hits[0]})

    if not candidates:
        return {"ready": False, "source": "not_found", "candidates": []}

    top = candidates[0]
    if not auto_fetch:
        return {"ready": False, "source": "github_candidate", "candidates": candidates}

    if fmt == "pptx":
        with tempfile.TemporaryDirectory(prefix="unislides_dl_") as td:
            tmp_pptx = Path(td) / "template.pptx"
            if _download_raw_github(top["repo"], top["branch"], top["file"], tmp_pptx):
                _install_pptx_into_uni(tmp_pptx, uni_dir, theme, top["repo"])
                return {"ready": True, "source": "github_discovered", "repo": top["repo"], "file": top["file"]}
    elif fmt == "html":
        res = _install_marp_repo_into_uni(top["repo"], top["file"], uni_dir, theme)
        if res:
            return {"ready": True, "source": "github_discovered", **res}
    elif fmt == "latex":
        res = _install_beamer_repo_into_uni(top["repo"], top["file"], uni_dir, theme)
        if res:
            return {"ready": True, "source": "github_discovered", **res}

    return {"ready": False, "source": "download_failed", "candidates": candidates}


_WORKPLACE_ORG_RE = re.compile(
    r"(?:公司|集团|科技|有限|股份|研究院|研究所|实验室|中心|部门|团队|事业部|银行|证券|保险|基金|医院|诊所|律所|事务所|工作室|工作室|政府|街道|社区|协会|工会|总局|分局|委员会|[省市区县].{0,8}[局委厅办处]|"
    r"\b(?:inc\.?|corp\.?|ltd\.?|llc|co\.?|group|tech|studio|dept\.?|department|team|division|ministry|bureau|enterprise|bank|hospital)\b)",
    re.IGNORECASE,
)


def _looks_like_workplace_org(name: str) -> bool:
    """Heuristically identify companies, departments, institutes, and government agencies
    whose PPTX templates are private/internal rather than public university GitHub repos."""
    s = name.strip()
    if not s:
        return False
    if re.search(r"(?:大学|学院|高校|school|university|college|polytechnic)", s, re.IGNORECASE):
        return False
    return bool(_WORKPLACE_ORG_RE.search(s))


def save_user_template(
    school_query: str,
    pptx_template: Path | None = None,
    beamer_template: Path | None = None,
    school_name: str | None = None,
    variant: str | None = None,
) -> dict[str, Any]:
    """Persistently cache a user-supplied university or workplace/organization template
    (.pptx or Beamer .sty) under ~/.cache/uni-slides/universities/<id>/ so future runs only
    need the school/org name (and optional --variant when storing multiple templates per org)."""
    cat_entry = find_catalog_entry(school_query)
    if cat_entry is not None:
        school_id = cat_entry["id"]
        seed_entry = dict(cat_entry)
        if school_name:
            seed_entry["name_zh"] = school_name
    else:
        local_dir: Path | None = None
        try:
            local_dir = resolve_university_dir(school_query)
        except ValueError:
            local_dir = None
        if local_dir is not None:
            school_id = local_dir.name
            seed_entry = json.loads((local_dir / "theme.json").read_text(encoding="utf-8"))
        else:
            slug = safe_slug(school_query).lower()
            if not slug or slug == "deck":
                import hashlib
                prefix = "org_" if _looks_like_workplace_org(school_query) else "uni_"
                slug = prefix + hashlib.sha1(school_query.encode("utf-8")).hexdigest()[:8]
            school_id = slug
            seed_entry = {
                "id": school_id,
                "name_zh": school_name or school_query,
                "aliases": list(dict.fromkeys([school_query, school_name or school_query])),
            }

    uni_dir = get_cache_unis_dir() / school_id
    uni_dir.mkdir(parents=True, exist_ok=True)
    theme = _load_or_init_theme(uni_dir, seed_entry)
    if _looks_like_workplace_org(school_name or school_query):
        theme["org_type"] = "workplace"
    if school_name:
        theme["name_zh"] = school_name
        if school_name not in theme.get("aliases", []):
            theme.setdefault("aliases", []).append(school_name)

    saved_formats: dict[str, Any] = {}
    saved_variant_id: str | None = None
    if pptx_template:
        pptx_p = pptx_template.expanduser().resolve()
        if variant and variant.strip():
            # Reuse existing matching local variant id if updating the same named style
            existing_vid = None
            vq = variant.strip().lower()
            for vid, vcfg in (theme.get("pptx_variants") or {}).items():
                if isinstance(vcfg, dict):
                    cands = [vid, vcfg.get("label") or "", *(vcfg.get("aliases") or [])]
                    if any(vq == str(c).strip().lower() for c in cands if c):
                        existing_vid = vid
                        break
            saved_variant_id = existing_vid or _normalize_user_variant_id(variant)
            rep = _install_pptx_into_uni(
                pptx_p,
                uni_dir,
                theme,
                f"user_supplied:{pptx_p.name}",
                variant_id=saved_variant_id,
                variant_label=variant.strip(),
                variant_aliases=[variant.strip(), saved_variant_id],
            )
            dst_tpl = uni_dir / "upstream" / "pptx" / "variants" / saved_variant_id / "template.pptx"
            # If this org has NO default template yet, also populate default slot so bare --org works immediately!
            default_dst = uni_dir / "upstream" / "pptx" / "template.pptx"
            if not default_dst.exists():
                _install_pptx_into_uni(
                    pptx_p,
                    uni_dir,
                    theme,
                    f"user_supplied:{pptx_p.name}",
                    variant_id=None,
                    variant_label=variant.strip(),
                )
            saved_formats["pptx"] = {
                "saved": True,
                "variant": saved_variant_id,
                "variant_label": variant.strip(),
                "template_path": str(dst_tpl),
                "template_kind": rep["template_kind"],
            }
            marp_src = dst_tpl
        else:
            rep = _install_pptx_into_uni(pptx_p, uni_dir, theme, f"user_supplied:{pptx_p.name}")
            marp_src = uni_dir / "upstream" / "pptx" / "template.pptx"
            saved_formats["pptx"] = {
                "saved": True,
                "variant": "default",
                "template_path": str(marp_src),
                "template_kind": rep["template_kind"],
            }
        # Also derive authentic Marp HTML theme from the user's real .pptx if no Marp CSS exists yet
        if theme.get("marp", {}).get("mode", "generic") in ("generic", "pptx_derived_marp"):
            marp_res = _derive_marp_from_real_pptx(marp_src, uni_dir, theme)
            saved_formats["html_derived"] = marp_res

    if beamer_template:
        sty_p = beamer_template.expanduser().resolve()
        beamer_dst = uni_dir / "upstream" / "beamer"
        beamer_dst.mkdir(parents=True, exist_ok=True)
        shutil.copy2(sty_p, beamer_dst / sty_p.name)
        b_insp = inspect_beamer_template(sty_p)
        if b_insp["report"].get("detected_colors"):
            theme["colors"] = b_insp["theme"]["colors"]
        theme["latex"] = {
            "upstream_mode": "auto_beamer",
            "upstream_dir": "upstream/beamer",
            "theme_sty": f"upstream/beamer/{sty_p.name}",
            "use_ctex": True,
            "community_repo_hint": f"user_supplied:{sty_p.name}",
        }
        saved_formats["latex"] = {
            "saved": True,
            "theme_sty": str(beamer_dst / sty_p.name),
        }

    (uni_dir / "theme.json").write_text(json.dumps(theme, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    _register_university(theme)
    return {
        "saved": True,
        "school_id": school_id,
        "org_id": school_id,
        "name_zh": theme["name_zh"],
        "selected_variant": saved_variant_id,
        "available_pptx_variants": _list_catalog_pptx_variants(cat_entry, theme),
        "uni_dir": str(uni_dir),
        "formats": saved_formats,
    }


def _make_intranet_prompt(name_zh: str, fmt: str, available_formats: list[str], is_workplace: bool = False) -> str:
    alt_hint = ""
    if available_formats:
        alt_hint = f"（目前已有可直接使用的公开格式：{', '.join(available_formats)}）"
    if is_workplace:
        return (
            f"尚未缓存「{name_zh}」的单位模板（企业/部门/机构模板通常为内部专有）。"
            f"请直接把 {name_zh} 的官方 .pptx 模板发给我一次，我将原位套用并永久缓存到本机"
            f"（支持同一单位按用途保存多套模板，如周报版/年终总结版/方案版）；"
            f"若暂时手头没有单位模板，也可直接使用内置的 7 套真人设计师商务模板（城市蓝天际线 / 现代玻璃幕墙 / 黑金天际线 / 深蓝商务流线 / 青灰几何商务 / 金融蓝金 / 经典红灰商务，如 `--org workplace --variant 经典红灰`）。"
        )
    if fmt == "pptx":
        return (
            f"未找到 {name_zh} 公开可下载的官方 .pptx 模板（很多高校仅在校内网提供，企业/单位模板亦为内部专有）。"
            f"请直接发送一份 {name_zh} 的 .pptx 模板给我，我将原位套用并自动缓存到本机，以后只需报名称即可直接复用！{alt_hint}"
        )
    return (
        f"未找到 {name_zh} 公开可下载的 {fmt} 真实模板。"
        f"你可以直接发送本单位/本校的模板文件给我，或切换到已有真实模板的格式。{alt_hint}"
    )


def ensure_school_templates(
    school_query: str,
    formats: list[str],
    auto_fetch: bool = True,
    search_github: bool = True,
    variant: str | None = None,
) -> dict[str, Any]:
    """Resolve a university or workplace organization by name/alias and ensure real templates
    are cached locally under `~/.cache/uni-slides/universities/<id>/`."""
    clear_failures()
    # 1. Resolve catalog entry first (exact ID/alias or built-in workplace style preset)
    #    so e.g. 'swufe' never collides with cached 'swu' and '极简白' resolves to workplace:minimal_cn
    cat_entry, implicit_variant = find_catalog_entry_with_variant(school_query)
    effective_variant_arg = variant if (variant is not None and variant.strip()) else implicit_variant
    is_workplace = (
        (cat_entry is not None and (cat_entry.get("tier") == "workplace_preset" or cat_entry.get("org_type") == "workplace"))
        or (cat_entry is None and _looks_like_workplace_org(school_query))
    )
    local_dir: Path | None = None
    try:
        local_dir = resolve_university_dir(cat_entry["id"] if cat_entry is not None else school_query)
    except ValueError:
        local_dir = None

    if local_dir is not None and (local_dir / "theme.json").exists():
        school_id = local_dir.name
        cache_uni_dir = get_cache_unis_dir() / school_id
        # Merge cached theme.json over bundled theme.json if cache already holds discovered metadata
        theme = json.loads((local_dir / "theme.json").read_text(encoding="utf-8"))
        if (cache_uni_dir / "theme.json").exists() and (cache_uni_dir / "theme.json").resolve() != (local_dir / "theme.json").resolve():
            cached_t = json.loads((cache_uni_dir / "theme.json").read_text(encoding="utf-8"))
            for k in ("pptx", "pptx_variants", "marp", "latex", "branding", "official_resources"):
                if cached_t.get(k):
                    theme.setdefault(k, {}).update({ik: iv for ik, iv in cached_t[k].items() if iv is not None})
        search_dirs = [cache_uni_dir, local_dir]
    elif cat_entry is not None:
        school_id = cat_entry["id"]
        cache_uni_dir = get_cache_unis_dir() / school_id
        theme = _load_or_init_theme(cache_uni_dir, cat_entry)
        search_dirs = [cache_uni_dir]
    else:
        slug = safe_slug(school_query).lower()
        if not slug or slug == "deck":
            import hashlib
            prefix = "org_" if is_workplace else "uni_"
            slug = prefix + hashlib.sha1(school_query.encode("utf-8")).hexdigest()[:8]
        school_id = slug
        cache_uni_dir = get_cache_unis_dir() / school_id
        theme = _load_or_init_theme(cache_uni_dir, {"id": school_id, "name_zh": school_query, "aliases": [school_query]})
        search_dirs = [cache_uni_dir]

    if is_workplace or theme.get("org_type") == "workplace":
        is_workplace = True
        theme["org_type"] = "workplace"
    selected_variant_id, selected_pptx_spec = _resolve_pptx_variant(cat_entry, effective_variant_arg, theme=theme)
    expected_pptx_key = _pptx_source_key(selected_pptx_spec)

    uni_dir = cache_uni_dir
    fmt_reports: dict[str, dict[str, Any]] = {}
    changed = False

    for fmt in formats:
        if _has_local_format(
            search_dirs,
            theme,
            fmt,
            variant_id=selected_variant_id if fmt == "pptx" else None,
            expected_source_key=expected_pptx_key if fmt == "pptx" else None,
            check_staleness=auto_fetch,
        ):
            fmt_reports[fmt] = {"ready": True, "source": "local_cache", **({"variant": selected_variant_id or "default"} if fmt == "pptx" else {})}
            continue

        if not auto_fetch:
            fmt_reports[fmt] = {"ready": False, "source": "missing_offline"}
            continue

        # Try curated catalog first
        sources = (cat_entry or {}).get("sources") or {}
        fetched = False

        if fmt == "pptx" and selected_pptx_spec is not None:
            spec = selected_pptx_spec
            with tempfile.TemporaryDirectory(prefix="unislides_cat_pptx_") as td:
                tmp_p = Path(td) / "template.pptx"
                if _fetch_catalog_pptx(spec, tmp_p):
                    uni_dir.mkdir(parents=True, exist_ok=True)
                    src_label = spec.get("repo") or spec.get("url", "")
                    spec_colors = (
                        {"primary": spec["primary_color"], **({"accent": spec["accent_color"]} if spec.get("accent_color") else {})}
                        if spec.get("primary_color")
                        else None
                    )
                    rep = _install_pptx_into_uni(
                        tmp_p,
                        uni_dir,
                        theme,
                        src_label,
                        variant_id=selected_variant_id,
                        source_key=expected_pptx_key,
                        variant_colors=spec_colors,
                    )
                    fmt_reports[fmt] = {
                        "ready": True,
                        "source": "catalog_variant" if selected_variant_id else "catalog",
                        "variant": selected_variant_id or spec.get("variant_id") or "default",
                        "label": spec.get("label"),
                        "repo": spec.get("repo"),
                        "url": spec.get("url"),
                        "file": spec.get("raw_file") or spec.get("zip_member"),
                        "template_kind": rep["template_kind"],
                    }
                    fetched = True
                    changed = True

        elif fmt == "html" and "marp" in sources:
            spec = sources["marp"]
            uni_dir.mkdir(parents=True, exist_ok=True)
            res = _install_marp_repo_into_uni(spec["repo"], spec.get("css_file"), uni_dir, theme)
            if res:
                fmt_reports[fmt] = {"ready": True, "source": "catalog", **res}
                fetched = True
                changed = True

        elif fmt == "html" and ("pptx" in sources or _has_local_format(search_dirs, theme, "pptx", variant_id=selected_variant_id)):
            # Derive authentic Marp HTML theme directly from the selected real .pptx visual assets
            real_pptx: Path | None = None
            for d in search_dirs:
                if selected_variant_id:
                    vcand = d / "upstream" / "pptx" / "variants" / selected_variant_id / "template.pptx"
                    if vcand.exists():
                        real_pptx = vcand
                        break
                cand = d / "upstream" / "pptx" / "template.pptx"
                if cand.exists():
                    real_pptx = cand
                    break
            if real_pptx is None and selected_pptx_spec is not None:
                spec = selected_pptx_spec
                with tempfile.TemporaryDirectory(prefix="unislides_cat_pptx_") as td:
                    tmp_p = Path(td) / "template.pptx"
                    if _fetch_catalog_pptx(spec, tmp_p):
                        uni_dir.mkdir(parents=True, exist_ok=True)
                        src_label = spec.get("repo") or spec.get("url", "")
                        spec_colors = (
                            {"primary": spec["primary_color"], **({"accent": spec["accent_color"]} if spec.get("accent_color") else {})}
                            if spec.get("primary_color")
                            else None
                        )
                        _install_pptx_into_uni(
                            tmp_p,
                            uni_dir,
                            theme,
                            src_label,
                            variant_id=selected_variant_id,
                            source_key=expected_pptx_key,
                            variant_colors=spec_colors,
                        )
                        real_pptx = (
                            uni_dir / "upstream" / "pptx" / "variants" / selected_variant_id / "template.pptx"
                            if selected_variant_id
                            else uni_dir / "upstream" / "pptx" / "template.pptx"
                        )
            if real_pptx is not None and real_pptx.exists():
                uni_dir.mkdir(parents=True, exist_ok=True)
                res = _derive_marp_from_real_pptx(real_pptx, uni_dir, theme)
                fmt_reports[fmt] = {"ready": True, "source": "derived_from_real_pptx", **res}
                fetched = True
                changed = True

        elif fmt == "latex" and ("beamer" in sources or "beamer_collection_code" in sources):
            uni_dir.mkdir(parents=True, exist_ok=True)
            if "beamer" in sources:
                spec = sources["beamer"]
                res = _install_beamer_repo_into_uni(spec["repo"], spec.get("main_sty"), uni_dir, theme)
                if res:
                    fmt_reports[fmt] = {"ready": True, "source": "catalog", **res}
                    fetched = True
                    changed = True
            elif "beamer_collection_code" in sources:
                res = _install_from_beamer_collection(sources["beamer_collection_code"], uni_dir, theme)
                if res:
                    fmt_reports[fmt] = {"ready": True, "source": "catalog_collection", **res}
                    fetched = True
                    changed = True

        # Fallback: live GitHub search for unlisted schools or missing format
        avail_fmts = [
            "pptx" if k == "pptx" else ("html" if k == "marp" else "latex")
            for k in ("pptx", "marp", "beamer", "beamer_collection_code")
            if k in sources
        ]
        avail_fmts = list(dict.fromkeys(avail_fmts))
        is_known_intranet_pptx = fmt == "pptx" and (cat_entry or {}).get("pptx_availability") == "intranet_only"

        if not fetched and is_workplace:
            fmt_reports[fmt] = {
                "ready": False,
                "source": "private_org",
                "requires_user_template": True,
                "available_catalog_formats": avail_fmts,
                "user_prompt": _make_intranet_prompt(theme["name_zh"], fmt, avail_fmts, is_workplace=True),
            }
        elif not fetched and is_known_intranet_pptx:
            fmt_reports[fmt] = {
                "ready": False,
                "source": "intranet_only",
                "requires_user_template": True,
                "available_catalog_formats": avail_fmts,
                "user_prompt": _make_intranet_prompt(theme["name_zh"], fmt, avail_fmts),
            }
        elif not fetched and search_github and school_id != "generic-academic":
            uni_dir.mkdir(parents=True, exist_ok=True)
            res = _discover_github_for_format(cat_entry["name_zh"] if cat_entry else school_query, fmt, uni_dir, theme, auto_fetch=True)
            if not res.get("ready"):
                res["requires_user_template"] = True
                res["available_catalog_formats"] = avail_fmts
                res["user_prompt"] = _make_intranet_prompt(theme["name_zh"], fmt, avail_fmts)
            fmt_reports[fmt] = res
            if res.get("ready"):
                changed = True
        elif not fetched:
            fmt_reports[fmt] = {
                "ready": False,
                "source": "not_in_catalog",
                "requires_user_template": True,
                "available_catalog_formats": avail_fmts,
                "user_prompt": _make_intranet_prompt(theme["name_zh"], fmt, avail_fmts),
            }

    if changed or (cat_entry is not None and not (uni_dir / "theme.json").exists()):
        uni_dir.mkdir(parents=True, exist_ok=True)
        (uni_dir / "theme.json").write_text(json.dumps(theme, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        _register_university(theme)

    all_ready = bool(fmt_reports) and all(v.get("ready") for v in fmt_reports.values())
    effective_network_errors = [] if all_ready else list(FAILED_FETCHES)

    return {
        "school_query": school_query,
        "school_id": school_id,
        "org_id": school_id,
        "org_type": "workplace" if is_workplace else "university",
        "name_zh": theme["name_zh"],
        "tier": (cat_entry or {}).get("tier"),
        "uni_dir": str(uni_dir),
        "selected_variant": selected_variant_id,
        "available_pptx_variants": _list_catalog_pptx_variants(cat_entry, theme),
        "formats": fmt_reports,
        "any_real_template_ready": any(v.get("ready") for v in fmt_reports.values()),
        "requires_user_template": any(v.get("requires_user_template") for v in fmt_reports.values()),
        # Non-empty only when at least one requested format failed after downloads failed
        # (transient fallback retries that still succeeded must not trigger false network_hint).
        "network_errors": effective_network_errors,
        **({"network_hint": failure_hint_for(effective_network_errors)} if effective_network_errors else {}),
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Discover and auto-fetch real university or cached workplace PPTX / Marp (HTML) / Beamer (LaTeX) templates."
    )
    parser.add_argument("--school", "--org", dest="school", help="University or workplace/organization name, short code, or alias (e.g. 复旦, 武汉大学, 星辰科技)")
    parser.add_argument("--format", dest="formats", default="html,pptx,latex", help="Comma-separated formats: html,pptx,latex")
    parser.add_argument("--variant", default=None, help="Optional PPTX template style variant id/alias (e.g. campus_photo)")
    parser.add_argument("--auto-fetch", action="store_true", help="Automatically download and register discovered templates")
    parser.add_argument("--no-github-search", action="store_true", help="Only check local cache and catalog.json")
    parser.add_argument("--list-catalog", action="store_true", help="List all universities in catalog.json")
    args = parser.parse_args()

    if args.list_catalog:
        for u in _load_catalog():
            fmts = list((u.get("sources") or {}).keys())
            tier = u.get("tier", "")
            print(f"  - {u['id']:10s} | {tier:4s} | {u['name_zh']:14s} | sources: {', '.join(fmts) or 'intranet_pptx'}")
        return 0

    if not args.school:
        parser.error("--school is required unless --list-catalog is specified.")

    fmts = [f.strip().lower() for f in args.formats.split(",") if f.strip()]
    res = ensure_school_templates(
        school_query=args.school,
        formats=fmts,
        auto_fetch=args.auto_fetch,
        search_github=not args.no_github_search,
        variant=args.variant,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["any_real_template_ready"] else 1


if __name__ == "__main__":
    sys.exit(main())
