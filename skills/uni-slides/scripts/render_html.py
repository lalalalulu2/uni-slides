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
"""Render a validated Slide IR JSON to standalone HTML by directly using real university Marp themes.

Zero AI-invented HTML/CSS layouts:
- Converts Slide IR into clean, standard Markdown (`<deck>.md`) using each university's
  exact native Marp theme syntax (`PKUSimple`, `zju`, `FDUBlue`, `SJTU`, `THUslides`, `USTC`).
- Compiles directly via official `@marp-team/marp-cli` into a self-contained HTML presentation
  with native MathJax SVG rendering, native Marp presenter notes, and zero external network dependencies.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from common import (
    SKILL_ROOT,
    default_closing_texts,
    file_to_data_uri,
    format_footer,
    get_cache_root,
    load_theme,
    meta_org_unit,
    normalize_bullet,
    render_chart_png,
    resolve_slide_image,
)

REPO_ROOT = SKILL_ROOT.parent.parent


def _find_marp_bin() -> list[str]:
    bin_names = ("marp.cmd", "marp") if sys.platform == "win32" else ("marp",)
    search_roots = (
        SKILL_ROOT / "node_modules" / ".bin",
        REPO_ROOT / "node_modules" / ".bin",
        get_cache_root() / "marp-cli" / "node_modules" / ".bin",
        get_cache_root() / "node_modules" / ".bin",
    )
    for root in search_roots:
        for bn in bin_names:
            cand = root / bn
            if cand.exists():
                return [str(cand)]

    global_bin = shutil.which("marp")
    if global_bin:
        return [global_bin]

    # Lazily install @marp-team/marp-cli once into ~/.cache/uni-slides/marp-cli so standalone
    # Skill copies compile HTML in <1s on subsequent runs without touching the user's workspace.
    npm = shutil.which("npm")
    if npm:
        cache_prefix = get_cache_root() / "marp-cli"
        cache_prefix.mkdir(parents=True, exist_ok=True)
        try:
            proc = subprocess.run(
                [
                    npm,
                    "install",
                    "--prefix",
                    str(cache_prefix),
                    "--prefer-offline",
                    "--no-audit",
                    "--no-fund",
                    "--fetch-timeout=15000",
                    "--fetch-retries=2",
                    "@marp-team/marp-cli",
                ],
                capture_output=True,
                text=True,
                timeout=90,
            )
            if proc.returncode == 0:
                for bn in bin_names:
                    cand = cache_prefix / "node_modules" / ".bin" / bn
                    if cand.exists():
                        return [str(cand)]
        except subprocess.TimeoutExpired:
            pass

    npx = shutil.which("npx")
    if npx:
        return [npx, "-y", "--prefer-offline", "@marp-team/marp-cli"]
    raise RuntimeError(
        "Marp CLI not found. Install Node.js (with `npm`/`npx`), or run `npm install -g @marp-team/marp-cli`."
    )


def _inline_css_local_urls(css_path: Path, marp_root: Path) -> str:
    """Resolve local relative url(...) inside an upstream Marp CSS theme into Base64 data URIs
    and strip blocking remote @import/@font-face URLs so standalone HTML opens instantly offline."""
    css_text = css_path.read_text(encoding="utf-8", errors="ignore")

    # Strip remote @import lines (Google Fonts v2 URLs contain ';' inside quotes, so match by full line/url)
    css_text = re.sub(
        r"""^[ \t]*@import\s+(?:url\([^)]*(?:https?:)?//[^)]*\)|["'](?:https?:)?//[^"']+["'])\s*;?[ \t]*$""",
        "/* remote font/style import stripped for offline self-contained HTML */",
        css_text,
        flags=re.MULTILINE,
    )
    # Strip remote @font-face blocks pointing to // or http(s)://
    css_text = re.sub(
        r"@font-face\s*\{[^}]*(?:https?:)?//[^}]*\}",
        "/* remote font-face stripped for offline self-contained HTML */",
        css_text,
        flags=re.DOTALL,
    )

    def repl(match: re.Match[str]) -> str:
        raw_url = match.group(2).strip()
        if raw_url.startswith(("http://", "https://", "//", "data:")):
            return match.group(0)
        candidates = [
            (css_path.parent / raw_url).resolve(),
            (marp_root / raw_url.lstrip("./")).resolve(),
            (marp_root / "images" / Path(raw_url).name).resolve(),
        ]
        stripped = re.sub(r"^(\.\./)+", "", raw_url)
        candidates.append((marp_root / stripped).resolve())
        for cand in candidates:
            if cand.exists() and cand.is_file():
                uri = file_to_data_uri(cand)
                return f'url("{uri}")'
        return match.group(0)

    return re.sub(r'url\((["\']?)([^)"\']+)\1\)', repl, css_text)


def _build_synthetic_theme_css(mode: str, theme: dict[str, Any], marp_dir: Path | None) -> str | None:
    """Build a minimal CSS theme for upstream Marp packs that ship background/logo images
    without a standalone @theme .css file (THUslides & USTC), embedding images ONCE in CSS."""
    if mode == "thu_marp" and marp_dir:
        bg_p = marp_dir / "bg.png"
        fm_p = marp_dir / "fm.png"
        bg_uri = file_to_data_uri(bg_p) if bg_p.exists() else ""
        fm_uri = file_to_data_uri(fm_p) if fm_p.exists() else ""
        return f"""/* @theme THUslides */
@import 'gaia';

section {{
  background-color: #ffffff;
  {f"background-image: url('{bg_uri}'); background-size: cover;" if bg_uri else ""}
  color: #1f1f1f;
  font-family: "PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif;
  font-size: 24px;
  padding: 54px 68px 64px 68px;
}}
section h1 {{
  font-size: 36px;
  color: #660874;
  margin-top: 8px;
  margin-bottom: 18px;
}}
section h2, section h3 {{ color: #660874; }}
section footer {{ color: #555555; font-size: 16px; left: 68px; bottom: 26px; }}
section::after {{ color: #660874; font-size: 16px; right: 56px; bottom: 26px; }}
section.thu-cover {{
  {f"background-image: url('{fm_uri}'); background-size: cover;" if fm_uri else ""}
  display: flex;
  flex-direction: column;
  justify-content: center;
  padding: 0;
}}
section.thu-cover .cover-band {{
  background: rgba(255, 255, 255, 0.92);
  padding: 36px 72px;
  text-align: center;
}}
section.thu-cover h1 {{ font-size: 42px; color: #660874; margin: 0 0 12px 0; }}
section.thu-cover h2 {{ font-size: 24px; color: #333333; font-weight: 500; margin: 0 0 18px 0; }}
section.thu-cover p {{ font-size: 20px; color: #444444; margin: 0; }}
"""

    if mode == "ustc_marp" and marp_dir:
        wm_p = marp_dir / "images" / "wordmark_blue.png"
        bg_p = marp_dir / "images" / "bg_cover.jpg"
        wm_uri = file_to_data_uri(wm_p) if wm_p.exists() else ""
        bg_uri = file_to_data_uri(bg_p) if bg_p.exists() else ""
        return f"""/* @theme USTC */
@import 'default';

section {{
  background-color: #ffffff;
  color: #1f2328;
  font-family: "PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif;
  font-size: 24px;
  padding: 90px 64px 56px 64px;
}}
section header {{
  left: 56px;
  right: 56px;
  top: 20px;
  height: 52px;
  line-height: 52px;
  {f"background-image: url('{wm_uri}'); background-position: right center; background-repeat: no-repeat; background-size: auto 38px;" if wm_uri else ""}
  color: #004098;
  font-size: 32px;
  font-weight: 700;
  border-bottom: 2px solid #004098;
}}
section h1, section h2, section h3 {{ color: #004098; }}
section footer {{ color: #59636e; font-size: 16px; }}
section::after {{ color: #004098; font-size: 16px; }}
section.ustc-cover {{
  padding: 0;
  display: flex;
  flex-direction: column;
  justify-content: center;
  text-align: center;
  {f"background-image: linear-gradient(rgba(255,255,255,0.82), rgba(255,255,255,0.82)), url('{bg_uri}'); background-size: cover; background-position: center;" if bg_uri else ""}
}}
section.ustc-cover header {{ display: none; }}
section.ustc-cover .ustc-logo {{ height: 64px; margin: 0 auto 24px auto; display: block; }}
section.ustc-cover h1 {{ font-size: 42px; color: #004098; margin: 0 72px 14px 72px; }}
section.ustc-cover h2 {{ font-size: 24px; color: #2b3a4a; font-weight: 500; margin: 0 72px 22px 72px; }}
section.ustc-cover p {{ font-size: 20px; color: #333333; }}
"""
    return None


def _embed_img_md(img_path: Path, alt: str = "", size_directive: str = "h:380") -> str:
    uri = file_to_data_uri(img_path)
    prefix = f"{size_directive} " if size_directive else ""
    return f"![{prefix}{alt}]({uri})"


def _resolve_media_path(
    block: dict[str, Any],
    ir_dir: Path,
    theme: dict[str, Any],
    cache_dir: Path,
    hint: str,
) -> Path | None:
    if block.get("chart"):
        return render_chart_png(block["chart"], theme, cache_dir, name_hint=hint)
    return resolve_slide_image(block.get("image") or block.get("path"), ir_dir)


def _bullets_to_md(bullets: list[Any]) -> list[str]:
    lines: list[str] = []
    for raw in bullets:
        b = normalize_bullet(raw)
        if b["label"]:
            lines.append(f"- **{b['label']}**：{b['text']}")
        else:
            lines.append(f"- {b['text']}")
        for sub in b["sub"]:
            lines.append(f"  - {sub}")
    return lines


def _md_inline_to_html(text: str) -> str:
    s = str(text or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
    return s


def _slide_body_to_md(
    slide: dict[str, Any],
    idx: int,
    theme: dict[str, Any],
    ir_dir: Path,
    cache_dir: Path,
) -> list[str]:
    """Emit clean, idiomatic Markdown body (no AI cards or invented chrome)."""
    layout = slide.get("layout", "content")
    lines: list[str] = []

    if layout == "content":
        if slide.get("lead"):
            lines.append(f"**{slide['lead']}**")
            lines.append("")
        lines.extend(_bullets_to_md(slide.get("bullets", [])))
        if slide.get("callout"):
            co = slide["callout"]
            t = f"**{co['title']}**：" if co.get("title") else ""
            lines.append("")
            lines.append(f"> {t}{co.get('text', '')}")

    elif layout == "two_column":
        left = slide.get("left") or {}
        right = slide.get("right") or {}

        def render_col(blk: dict[str, Any], side: str) -> str:
            parts: list[str] = []
            if blk.get("title"):
                parts.append(f"<h3>{_md_inline_to_html(blk['title'])}</h3>")
            if blk.get("text"):
                parts.append(f"<p>{_md_inline_to_html(blk['text'])}</p>")
            if blk.get("bullets"):
                lis = "".join(f"<li>{_md_inline_to_html(normalize_bullet(x)['text'])}</li>" for x in blk["bullets"])
                parts.append(f"<ul>{lis}</ul>")
            if blk.get("code"):
                code_esc = blk["code"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                parts.append(f"<pre><code>{code_esc}</code></pre>")
            mp = _resolve_media_path(blk, ir_dir, theme, cache_dir, f"s{idx+1}_{side}")
            if mp:
                parts.append(f'<img src="{file_to_data_uri(mp)}" style="max-width:100%;max-height:340px;object-fit:contain;" />')
            if blk.get("caption"):
                parts.append(f'<p style="font-size:0.7em;opacity:0.75;">{_md_inline_to_html(blk["caption"])}</p>')
            return "".join(parts)

        lines.append('<div style="display:grid;grid-template-columns:1fr 1fr;gap:28px;align-items:start;font-size:0.86em;">')
        lines.append(f"<div>{render_col(left, 'left')}</div>")
        lines.append(f"<div>{render_col(right, 'right')}</div>")
        lines.append("</div>")
        if slide.get("callout"):
            co = slide["callout"]
            lines.append("")
            lines.append(f"> **{co.get('title', '注')}**：{co.get('text', '')}")

    elif layout == "cards":
        for i, c in enumerate(slide.get("cards", []), start=1):
            metric = f"（{c['metric']}）" if c.get("metric") else ""
            lines.append(f"### {i}. {c.get('title', '')}{metric}")
            if c.get("text"):
                lines.append(c["text"])
            if c.get("bullets"):
                lines.extend(_bullets_to_md(c["bullets"]))
            lines.append("")
        if slide.get("callout"):
            co = slide["callout"]
            lines.append(f"> **{co.get('title', '小结')}**：{co.get('text', '')}")

    elif layout == "table":
        tbl = slide.get("table") or {}
        headers = tbl.get("headers", [])
        rows = tbl.get("rows", [])
        hi = tbl.get("highlight_row")
        if tbl.get("caption"):
            lines.append(f"*{tbl['caption']}*")
            lines.append("")
        if headers:
            lines.append("| " + " | ".join(headers) + " |")
            lines.append("| " + " | ".join([":---"] + [":---:"] * (len(headers) - 1)) + " |")
            for r_i, row in enumerate(rows):
                if hi is not None and r_i == hi:
                    cells = [f"**{v}**" for v in row]
                else:
                    cells = list(row)
                lines.append("| " + " | ".join(cells) + " |")
        if slide.get("callout"):
            co = slide["callout"]
            lines.append("")
            lines.append(f"> **{co.get('title', '结论')}**：{co.get('text', '')}")

    elif layout == "figure":
        fig = slide.get("figure") or {}
        mp = _resolve_media_path(fig, ir_dir, theme, cache_dir, f"s{idx+1}_fig")
        takeaways = fig.get("takeaways", [])
        if mp and takeaways:
            lis = "".join(f"<li>{normalize_bullet(t)['text']}</li>" for t in takeaways)
            cap = f'<p style="font-size:0.72em;opacity:0.75;text-align:center;">{fig["caption"]}</p>' if fig.get("caption") else ""
            lines.append('<div style="display:grid;grid-template-columns:1.5fr 1fr;gap:24px;align-items:center;">')
            lines.append(f'<div><img src="{file_to_data_uri(mp)}" style="max-width:100%;max-height:420px;object-fit:contain;" />{cap}</div>')
            lines.append(f"<div><h4>分析要点</h4><ul>{lis}</ul></div>")
            lines.append("</div>")
        elif mp:
            lines.append(_embed_img_md(mp, alt=fig.get("caption", ""), size_directive="h:420"))
            if fig.get("caption"):
                lines.append("")
                lines.append(f"*{fig['caption']}*")

    elif layout == "formula":
        fm = slide.get("formula") or {}
        if fm.get("description"):
            lines.append(fm["description"])
            lines.append("")
        lines.append("$$")
        lines.append(fm.get("latex", ""))
        lines.append("$$")
        lines.append("")
        for sym in fm.get("symbols", []):
            lines.append(f"- ${sym.get('symbol', '')}$：{sym.get('meaning', '')}")
        if fm.get("note"):
            lines.append("")
            lines.append(f"> **说明**：{fm['note']}")

    elif layout == "timeline":
        for i, st in enumerate(slide.get("timeline", []), start=1):
            detail = f" — {st['detail']}" if st.get("detail") else ""
            lines.append(f"{i}. **{st.get('period', '')} · {st.get('title', '')}**{detail}")

    elif layout == "references":
        for i, ref in enumerate(slide.get("references", []), start=1):
            cleaned = re.sub(r"^\s*\[\d+\]\s*", "", str(ref))
            lines.append(f"{i}. {cleaned}")

    return lines


def _speaker_notes_comment(slide: dict[str, Any]) -> str:
    parts: list[str] = []
    note_txt = slide.get("speaker_notes") or slide.get("notes")
    if note_txt:
        parts.append(note_txt)
    for i, qa in enumerate(slide.get("qa_predictions", []), start=1):
        parts.append(f"Q{i}: {qa.get('q', '')}\nA{i}: {qa.get('a', '')}")
    if not parts:
        return ""
    body = "\n\n".join(parts).replace("-->", "->")
    return f"\n<!--\n{body}\n-->"


def _build_marp_markdown(
    ir_data: dict[str, Any],
    theme: dict[str, Any],
    marp_dir: Path | None,
    ir_dir: Path,
    cache_dir: Path,
) -> tuple[str, Path | None, str | None, str]:
    """Generate native Markdown matching the target university's real Marp theme.

    Returns (markdown_text, css_src_path, synthetic_css_text, effective_theme_name).
    """
    meta = ir_data.get("meta", {})
    slides = ir_data.get("slides", [])
    marp_cfg = theme.get("marp") or {}
    mode = marp_cfg.get("mode", "generic")
    theme_name = marp_cfg.get("theme_name", "default")
    css_rel = marp_cfg.get("css_file")
    css_src = (marp_dir / css_rel) if (marp_dir and css_rel and (marp_dir / css_rel).exists()) else None
    synthetic_css = _build_synthetic_theme_css(mode, theme, marp_dir) if css_src is None else None
    if synthetic_css and mode == "thu_marp":
        theme_name = "THUslides"
    elif synthetic_css and mode == "ustc_marp":
        theme_name = "USTC"

    aspect = meta.get("aspect_ratio") or theme.get("pptx", {}).get("aspect_ratio", "16:9")
    title = meta.get("title", "")
    subtitle = meta.get("subtitle", "")
    author = meta.get("author", "")
    advisor = meta.get("advisor", "")
    affiliation = meta.get("affiliation", "")
    date = meta.get("date", "")
    school_zh = theme.get("name_zh", "")
    footer = format_footer(theme, meta)

    author_line = f"{author}（指导教师：{advisor}）" if advisor else author
    inst_line = " · ".join(p for p in [school_zh, affiliation] if p)

    # Frontmatter (no trailing extra --- separator!)
    fm_lines = [
        "---",
        "marp: true",
        f"theme: {theme_name}",
        f"size: {aspect}",
        "math: mathjax",
        "paginate: true",
    ]
    if mode in ("thu_marp", "ustc_marp", "pptx_derived_marp", "generic"):
        fm_lines.append(f"footer: '{footer}'")
    if mode == "generic":
        fm_lines.append("style: |")
        fm_lines.append(f"  section h1, section h2, section h3 {{ color: {theme['colors']['primary']}; }}")
    fm_lines.append("---")

    slide_chunks: list[str] = []

    for idx, slide in enumerate(slides):
        layout = slide.get("layout", "content")
        s_title = slide.get("title") or title
        s_sub = slide.get("subtitle") or ""
        notes = _speaker_notes_comment(slide)
        part: list[str] = []

        # -------- COVER --------
        if layout == "cover":
            if mode == "pku_simple":
                part.append("<!--\n_class: title\n_paginate: false\n-->")
                if len(s_title) > 18:
                    part.append("<style scoped>h1 { font-size: 46px; line-height: 1.3; }</style>")
                part.append(f"# {s_title}")
                if s_sub or subtitle:
                    part.append(f"## {s_sub or subtitle}")
                part.append(f"### {author_line}")
                part.append(f"#### {inst_line}　{date}")

            elif mode == "zju_marp":
                part.append("<!--\n_class: homePage\n_paginate: false\n-->")
                if len(s_title) > 15:
                    part.append(
                        "<style scoped>"
                        "section.homePage h1 { font-size: 44px; line-height: 1.45; padding: 26px 56px; margin-top: 24px; } "
                        "section.homePage h2 { font-size: 32px; margin-top: 24px; color: #003f88; text-shadow: 0 1px 10px rgba(255,255,255,0.95); } "
                        "section.homePage p { color: #1b2a4a; font-size: 22px; text-shadow: 0 1px 8px rgba(255,255,255,0.95); }"
                        "</style>"
                    )
                if marp_dir and (marp_dir / "images" / "zju" / "logo_blue.png").exists():
                    logo_uri = file_to_data_uri(marp_dir / "images" / "zju" / "logo_blue.png")
                    part.append(f"![w:300px]({logo_uri})")
                part.append(f"# {s_title}")
                if s_sub or subtitle:
                    part.append(f"## {s_sub or subtitle}")
                part.append(f"**{author_line}　|　{date}**")

            elif mode == "fdu_blue":
                part.append("<!-- _paginate: false -->")
                # Exact FDUBlue-Clean.md cover: bg3.jpg campus photo top + white bottom strip with Fudan logo on right
                if marp_dir and (marp_dir / "images" / "bg3.jpg").exists():
                    part.append(f"![bg vertical w:1300px]({file_to_data_uri(marp_dir / 'images' / 'bg3.jpg')})")
                sub_html = f'<div style="font-size:20px;color:#333;margin-top:6px;">{s_sub or subtitle}</div>' if (s_sub or subtitle) else ""
                part.append(
                    '<div style="position:absolute;left:54px;bottom:34px;max-width:740px;text-align:left;">'
                    f'<div style="font-size:32px;font-weight:700;line-height:1.3;color:#003b7a;">{s_title}</div>'
                    f"{sub_html}"
                    f'<div style="font-size:17px;color:#444;margin-top:10px;font-weight:600;">{author_line}　{date}</div>'
                    "</div>"
                )

            elif mode == "sjtu_marp":
                part.append("<!-- _paginate: false -->")
                part.append("<!-- _header: '&nbsp;' -->")
                part.append(
                    "<style scoped>"
                    "section { justify-content: center; padding-top: 90px; } "
                    "h1 { margin-top: 0; font-size: 44px; line-height: 1.3; color: #2161b1; } "
                    "h2 { font-size: 26px; color: #333333; margin-top: 14px; font-weight: 500; } "
                    "p { font-size: 20px; color: #444444; margin-top: 22px; }"
                    "</style>"
                )
                if marp_dir and (marp_dir / "images" / "Title2.png").exists():
                    part.append(f"![bg bottom contain opacity:0.20]({file_to_data_uri(marp_dir / 'images' / 'Title2.png')})")
                part.append(f"# {s_title}")
                if s_sub or subtitle:
                    part.append(f"## {s_sub or subtitle}")
                part.append(f"{author_line}　|　{inst_line}　|　{date}")

            elif mode == "thu_marp":
                part.append("<!--\n_class: thu-cover\n_paginate: false\n_footer: ''\n-->")
                sub_html = f"<h2>{s_sub or subtitle}</h2>" if (s_sub or subtitle) else ""
                part.append(
                    f'<div class="cover-band">'
                    f"<h1>{s_title}</h1>"
                    f"{sub_html}"
                    f"<p>{author_line}　|　{inst_line}　|　{date}</p>"
                    f"</div>"
                )

            elif mode == "ustc_marp":
                part.append("<!--\n_class: ustc-cover\n_paginate: false\n_footer: ''\n-->")
                if marp_dir and (marp_dir / "images" / "wordmark_blue.png").exists():
                    part.append(f'<img class="ustc-logo" src="{file_to_data_uri(marp_dir / "images" / "wordmark_blue.png")}" />')
                    part.append("")
                part.append(f"# {s_title}")
                if s_sub or subtitle:
                    part.append(f"## {s_sub or subtitle}")
                part.append("")
                part.append(f"{author_line}　|　{inst_line}　|　{date}")

            elif mode == "pptx_derived_marp":
                part.append("<!--\n_class: pptx-cover\n_paginate: false\n_footer: ''\n-->")
                logo_file = marp_cfg.get("logo_file")
                if marp_dir and logo_file and (marp_dir / logo_file).exists():
                    part.append(f'<img class="uni-logo" src="{file_to_data_uri(marp_dir / logo_file)}" />')
                    part.append("")
                part.append(f"# {s_title}")
                if s_sub or subtitle:
                    part.append(f"## {s_sub or subtitle}")
                part.append("")
                part.append(f"{author_line}　|　{inst_line}　|　{date}")

            else:
                part.append("<!-- _paginate: false -->")
                part.append(f"# {s_title}")
                if s_sub or subtitle:
                    part.append(f"## {s_sub or subtitle}")
                part.append(f"\n{author_line}　|　{inst_line}　|　{date}")

        # -------- TOC --------
        elif layout == "toc":
            items = slide.get("toc_items", [])
            if mode == "pku_simple":
                part.append("<!--\n_class: content\n_paginate: false\n-->")
                part.append("# 目录")
                part.append("## Content")
                for i, it in enumerate(items, start=1):
                    num = it.get("index") or f"{i:02d}"
                    part.append(f"### **{num}** {it.get('title', '')}")
            elif mode == "zju_marp":
                part.append("<!--\n_class: contents\n_paginate: false\n-->")
                part.append("## 目录")
                for i, it in enumerate(items, start=1):
                    num = it.get("index") or f"{i:02d}"
                    part.append(f"- **{num}** {it.get('title', '')}")
            elif mode == "fdu_blue":
                part.append("<!-- _paginate: false -->")
                part.append(
                    "<style scoped>"
                    "section { text-align: center; } "
                    "h1 { color: rgb(60, 112, 198); margin-top: 10px; margin-bottom: 28px; font-size: 52px; text-align: center; } "
                    "h6 { text-align: left; padding-left: 32px; font-size: 26px; }"
                    "</style>"
                )
                if marp_dir and (marp_dir / "images" / "bg4.jpg").exists():
                    part.append(f"![bg left:48%]({file_to_data_uri(marp_dir / 'images' / 'bg4.jpg')})")
                part.append("# 目 录")
                for i, it in enumerate(items, start=1):
                    part.append(f"###### {i}　{it.get('title', '')}")
            elif mode in ("sjtu_marp", "ustc_marp", "pptx_derived_marp"):
                part.append(f"<!-- _header: {s_title} -->")
                for i, it in enumerate(items, start=1):
                    desc = f" — {it['desc']}" if it.get("desc") else ""
                    part.append(f"{i}. **{it.get('title', '')}**{desc}")
            else:
                part.append(f"# {s_title}")
                for i, it in enumerate(items, start=1):
                    desc = f" — {it['desc']}" if it.get("desc") else ""
                    part.append(f"{i}. **{it.get('title', '')}**{desc}")

        # -------- SECTION --------
        elif layout == "section":
            if mode == "pku_simple":
                part.append("<!-- _class: chapter -->")
                part.append(f"# {s_title}")
            elif mode == "zju_marp":
                part.append(f"<!--\n_header: {s_title}\n_class: contentPage\n-->")
                part.append(f"## {s_title}")
                if s_sub:
                    part.append(f"\n{s_sub}")
            elif mode == "pptx_derived_marp":
                part.append("<!--\n_class: pptx-section\n_paginate: false\n-->")
                part.append(f"# {s_title}")
                if s_sub:
                    part.append(f"\n{s_sub}")
            elif mode in ("fdu_blue", "sjtu_marp", "ustc_marp"):
                part.append(f"<!-- _header: {s_title} -->")
                part.append(f"## {s_title}")
                if s_sub:
                    part.append(f"\n{s_sub}")
            else:
                part.append(f"# {s_title}")
                if s_sub:
                    part.append(f"\n{s_sub}")

        # -------- CLOSING --------
        elif layout == "closing":
            contact = slide.get("contact") or {}
            def_c_title, def_c_sub = default_closing_texts(meta)
            c_title = slide.get("title") or def_c_title
            c_sub = slide.get("subtitle") or contact.get("thanks_text") or def_c_sub
            c_line = "　|　".join(p for p in [author, meta_org_unit(meta), contact.get("email", ""), contact.get("github", "")] if p)
            if mode == "zju_marp":
                part.append("<!--\n_class: thanksPage\n_paginate: false\n-->")
                part.append(f"## {c_title}")
                part.append(f"{c_sub}　·　{c_line}")
            elif mode == "pku_simple":
                part.append("<!--\n_class: title\n_paginate: false\n-->")
                part.append(f"# {c_title}")
                part.append(f"## {c_sub}")
                part.append(f"### {c_line}")
            elif mode == "thu_marp":
                part.append("<!--\n_class: thu-cover\n_paginate: false\n_footer: ''\n-->")
                part.append(f'<div class="cover-band"><h1>{c_title}</h1><h2>{c_sub}</h2><p>{c_line}</p></div>')
            elif mode == "ustc_marp":
                part.append("<!--\n_class: ustc-cover\n_paginate: false\n_footer: ''\n-->")
                if marp_dir and (marp_dir / "images" / "wordmark_blue.png").exists():
                    part.append(f'<img class="ustc-logo" src="{file_to_data_uri(marp_dir / "images" / "wordmark_blue.png")}" />')
                    part.append("")
                part.append(f"# {c_title}")
                part.append(f"## {c_sub}")
                part.append("")
                part.append(c_line)
            elif mode == "pptx_derived_marp":
                part.append("<!--\n_class: pptx-cover\n_paginate: false\n_footer: ''\n-->")
                logo_file = marp_cfg.get("logo_file")
                if marp_dir and logo_file and (marp_dir / logo_file).exists():
                    part.append(f'<img class="uni-logo" src="{file_to_data_uri(marp_dir / logo_file)}" />')
                    part.append("")
                part.append(f"# {c_title}")
                part.append(f"## {c_sub}")
                if c_line:
                    part.append("")
                    part.append(c_line)
            else:
                part.append("<!-- _paginate: false -->")
                if mode in ("fdu_blue", "sjtu_marp"):
                    part.append("<!-- _header: ' ' -->")
                    part.append("<style scoped>section { text-align: center; justify-content: center; } h1 { text-align: center; margin-top: 0; } h3 { text-align: center; }</style>")
                part.append(f"# {c_title}")
                part.append(f"### {c_sub}")
                if c_line:
                    part.append(f"\n{c_line}")

        # -------- STANDARD CONTENT SLIDES --------
        else:
            if mode in ("pku_simple", "fdu_blue", "sjtu_marp", "ustc_marp", "pptx_derived_marp"):
                part.append(f"<!-- _header: {s_title} -->")
                if mode == "pku_simple":
                    part.append(f"<!-- _footer: {footer} -->")
                if mode == "fdu_blue":
                    part.append("<style scoped>section { padding-top: 96px; justify-content: flex-start; } header { font-size: 36px; }</style>")
                elif mode == "sjtu_marp":
                    part.append("<style scoped>section { padding-top: 86px; } header { font-size: 32px; }</style>")
            elif mode == "zju_marp":
                part.append(f"<!--\n_header: {s_title}\n_class: contentPage\n-->")
            elif mode == "custom_marp":
                # Dynamically discovered university Marp CSS: emit standard Marp header + heading safely
                part.append(f"<!-- _header: {s_title} -->")
            else:
                part.append(f"# {s_title}")
            part.append("")
            part.extend(_slide_body_to_md(slide, idx, theme, ir_dir, cache_dir))

        slide_chunks.append("\n".join(part) + notes)

    md_text = "\n".join(fm_lines) + "\n\n" + "\n\n---\n\n".join(slide_chunks) + "\n"
    return md_text, css_src, synthetic_css, theme_name


def render_html(
    ir_data: dict[str, Any],
    theme: dict[str, Any],
    out_path: Path,
    ir_dir: Path,
) -> dict[str, Any]:
    out_path = out_path.expanduser().resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    md_out = out_path.with_suffix(".md")
    cache_dir = out_path.parent / "_marp_charts_cache"

    tmeta = theme.get("_meta", {})
    marp_dir_str = tmeta.get("resolved_upstream_marp_dir")
    marp_dir = Path(marp_dir_str) if marp_dir_str and Path(marp_dir_str).is_dir() else None

    md_text, css_src, synthetic_css, effective_theme = _build_marp_markdown(ir_data, theme, marp_dir, ir_dir, cache_dir)
    md_out.write_text(md_text, encoding="utf-8")

    marp_cmd = _find_marp_bin()
    with tempfile.TemporaryDirectory(prefix="unislides_marp_") as tmp:
        tmp_dir = Path(tmp)
        cmd = [*marp_cmd, "--html", "--allow-local-files", str(md_out), "-o", str(out_path)]
        if css_src and marp_dir:
            inlined_css = _inline_css_local_urls(css_src, marp_dir)
            tmp_css = tmp_dir / css_src.name
            tmp_css.write_text(inlined_css, encoding="utf-8")
            cmd.extend(["--theme", str(tmp_css)])
        elif synthetic_css:
            tmp_css = tmp_dir / f"{effective_theme}.css"
            tmp_css.write_text(synthetic_css, encoding="utf-8")
            cmd.extend(["--theme", str(tmp_css)])

        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        if proc.returncode != 0:
            raise RuntimeError(f"Marp compilation failed:\n{proc.stderr}\n{proc.stdout}")

    # Strip any remote font @import injected by Marp built-in base themes (gaia/uncover)
    # so the standalone HTML opens instantaneously completely offline.
    html_text = out_path.read_text(encoding="utf-8")
    html_clean = re.sub(
        r"""@import\s+(?:url\([^)]*(?:https?:)?//[^)]*\)|["'](?:https?:)?//[^"']+["'])\s*;""",
        "",
        html_text,
    )
    if html_clean != html_text:
        out_path.write_text(html_clean, encoding="utf-8")

    if cache_dir.exists():
        for f in cache_dir.glob("*"):
            f.unlink(missing_ok=True)
        try:
            cache_dir.rmdir()
        except OSError:
            pass

    return {
        "format": "html",
        "engine": "marp-cli",
        "marp_theme": effective_theme,
        "source_css": str(css_src) if css_src else None,
        "markdown_path": str(md_out),
        "output_path": str(out_path),
        "slide_count": len(ir_data.get("slides", [])),
        "size_bytes": out_path.stat().st_size,
        "self_contained": True,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Render Slide IR JSON to standalone HTML using real university Marp themes.")
    parser.add_argument("--ir", type=Path, required=True)
    parser.add_argument("--school", default="generic-academic")
    parser.add_argument("--theme-json", type=Path)
    parser.add_argument("--logo")
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()

    ir_data = json.loads(args.ir.read_text(encoding="utf-8"))
    theme = load_theme(school=args.school, theme_json_path=args.theme_json, logo_override=args.logo)
    res = render_html(ir_data, theme, args.out, ir_dir=args.ir.parent)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
