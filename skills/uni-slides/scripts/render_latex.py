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
"""Render a validated Slide IR JSON into an authentic XeLaTeX Beamer project + Overleaf zip bundle.

Directly bundles and loads real upstream open-source university Beamer themes when available:
- thu_tuna       : tuna/THU-Beamer-Theme (Tsinghua.sty + Tsinghua_University_Logo)
- pku_infaaa     : inFaaa/PKU-Beamer-Theme (PekingU.sty + PKU_logo.png)
- zju_qychen     : qychen2001/ZJU-Beamer-Template (zju_beamer.sty + background.png + logo.pdf)
- fdu_chenyadong : chenyadong1101/Fudan-beamer (fudan_beamer.sty + fudan_bg.png + fudan_seal_*)
- sjtu_sjtug     : sjtug/SJTUBeamer (beamerthemesjtubeamer.sty + sjtuvi.sty + vi/*)
- ustc_ustctug   : ustctug/ustcbeamer (ustcbeamer.sty + ustctheme.tex + theme/* + ustc_logo.pdf)
- byot_sty       : Any user-provided university .sty file
- generic        : Clean minimalist academic Beamer fallback
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from jinja2 import Template

from common import (
    TEMPLATES_DIR,
    default_closing_texts,
    meta_org_unit,
    load_theme,
    normalize_bullet,
    render_chart_png,
    resolve_slide_image,
)

LATEX_SPECIALS = {
    "\\": r"\textbackslash{}",
    "&": r"\&",
    "%": r"\%",
    "$": r"\$",
    "#": r"\#",
    "_": r"\_",
    "{": r"\{",
    "}": r"\}",
    "~": r"\textasciitilde{}",
    "^": r"\textasciicircum{}",
}

UNICODE_MATH_MAP = {
    "×": r"$\times$",
    "²": r"$^2$",
    "³": r"$^3$",
    "±": r"$\pm$",
    "≥": r"$\ge$",
    "≤": r"$\le$",
    "→": r"$\rightarrow$",
    "≈": r"$\approx$",
    "≠": r"$\neq$",
}


def _escape_plain(text: str) -> str:
    return "".join(UNICODE_MATH_MAP.get(ch, LATEX_SPECIALS.get(ch, ch)) for ch in text)


def tex_escape(text: str | None, allow_inline_math: bool = True) -> str:
    """Escape LaTeX special characters while preserving $...$ inline math and basic markdown."""
    s = str(text or "")
    if not allow_inline_math:
        return _escape_plain(s)

    tokens = re.split(r"(\$[^$\n]+\$)", s)
    out: list[str] = []
    for tok in tokens:
        if len(tok) >= 2 and tok.startswith("$") and tok.endswith("$"):
            out.append(tok)
        else:
            segments = re.split(r"(\*\*[^*]+\*\*|`[^`]+`)", tok)
            for seg in segments:
                if seg.startswith("**") and seg.endswith("**") and len(seg) > 4:
                    out.append(r"\textbf{" + _escape_plain(seg[2:-2]) + "}")
                elif seg.startswith("`") and seg.endswith("`") and len(seg) > 2:
                    out.append(r"\texttt{" + _escape_plain(seg[1:-1]) + "}")
                else:
                    out.append(_escape_plain(seg))
    return "".join(out)


def _copy_tree_contents(src_dir: Path, dst_dir: Path) -> None:
    for item in src_dir.iterdir():
        target = dst_dir / item.name
        if item.is_dir():
            shutil.copytree(item, target, dirs_exist_ok=True)
        else:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(item, target)


def _copy_or_render_media(
    block: dict[str, Any],
    ir_dir: Path,
    theme: dict[str, Any],
    figures_dir: Path,
    hint: str,
) -> str | None:
    figures_dir.mkdir(parents=True, exist_ok=True)
    if block.get("chart"):
        png = render_chart_png(block["chart"], theme, figures_dir, name_hint=hint)
        return f"figures/{png.name}"
    src = resolve_slide_image(block.get("image") or block.get("path"), ir_dir)
    if src and src.exists():
        dest = figures_dir / f"{hint}_{src.name}"
        shutil.copy2(src, dest)
        return f"figures/{dest.name}"
    return None


def _render_bullets_tex(bullets: list[Any], compact: bool = False) -> str:
    if not bullets:
        return ""
    size_cmd = r"\footnotesize" if compact else r"\small"
    lines = [r"\begin{itemize}", f"  {size_cmd}"]
    for raw in bullets:
        b = normalize_bullet(raw)
        prefix = f"\\textbf{{{tex_escape(b['label'])}：}}" if b["label"] else ""
        lines.append(f"  \\item {prefix}{tex_escape(b['text'])}")
        if b["sub"]:
            lines.append(r"  \begin{itemize}")
            for sub in b["sub"]:
                lines.append(f"    \\item {tex_escape(sub)}")
            lines.append(r"  \end{itemize}")
    lines.append(r"\end{itemize}")
    return "\n".join(lines)


def _render_column_tex(
    block: dict[str, Any],
    ir_dir: Path,
    theme: dict[str, Any],
    figures_dir: Path,
    hint: str,
) -> str:
    parts: list[str] = []
    if block.get("title"):
        parts.append(f"\\textbf{{\\structure{{{tex_escape(block['title'])}}}}}\\\\[4pt]")
    if block.get("text"):
        parts.append(f"{{\\small {tex_escape(block['text'])}}}\\\\[4pt]")
    if block.get("bullets"):
        parts.append(_render_bullets_tex(block["bullets"], compact=True))
    if block.get("latex"):
        parts.append(f"\\[\n  {block['latex']}\n\\]")
    if block.get("code"):
        code_lines = [tex_escape(line, allow_inline_math=False) for line in block["code"].splitlines()]
        body = "\\\\\n".join(code_lines)
        parts.append(
            "\\begin{block}{核心代码}\n"
            f"{{\\ttfamily\\scriptsize {body}}}\n"
            "\\end{block}"
        )
    fig_rel = _copy_or_render_media(block, ir_dir, theme, figures_dir, hint)
    if fig_rel:
        parts.append(
            "\\begin{center}\n"
            f"  \\includegraphics[width=0.95\\linewidth,height=0.52\\textheight,keepaspectratio]{{{fig_rel}}}\n"
            "\\end{center}"
        )
    if block.get("caption"):
        parts.append(f"\\begin{{center}}{{\\scriptsize\\color{{gray}} {tex_escape(block['caption'])}}}\\end{{center}}")
    return "\n".join(parts)


def _render_academic_note_tex(title: str, text: str) -> str:
    return (
        f"\\begin{{block}}{{{tex_escape(title)}}}\n"
        f"  {{\\footnotesize {tex_escape(text)}}}\n"
        "\\end{block}\n"
    )


def _render_frame_tex(
    slide: dict[str, Any],
    idx: int,
    meta: dict[str, Any],
    theme: dict[str, Any],
    upstream_mode: str,
    ir_dir: Path,
    figures_dir: Path,
    seen_sections: set[str],
) -> str:
    layout = slide.get("layout", "content")
    title = slide.get("title", "")
    subtitle = slide.get("subtitle", "")

    notes_comment = ""
    note_txt = slide.get("speaker_notes") or slide.get("notes")
    if note_txt:
        commented = "\n".join(f"% NOTE: {line}" for line in note_txt.splitlines())
        notes_comment = f"{commented}\n"

    # Emit \section{...} automatically when entering a new section so real Beamer top nav bars light up!
    sec_prefix = ""
    sec_name = (slide.get("section") or "").strip()
    if layout not in ("cover", "toc", "section", "closing") and sec_name and sec_name not in seen_sections:
        seen_sections.add(sec_name)
        sec_prefix = f"\\section{{{tex_escape(sec_name)}}}\n"

    # 1. Cover
    if layout == "cover":
        if upstream_mode == "ustc_ustctug":
            return f"{notes_comment}\\maketitleframe\n"
        if upstream_mode == "thu_tuna":
            return (
                f"{notes_comment}"
                "\\begin{frame}[plain]\n"
                "  \\titlepage\n"
                "  \\begin{center}\n"
                "    \\includegraphics[width=0.16\\linewidth]{pic/Tsinghua_University_Logo.pdf}\n"
                "  \\end{center}\n"
                "\\end{frame}\n"
            )
        if upstream_mode == "pku_infaaa":
            return (
                f"{notes_comment}"
                "\\begin{frame}\n"
                "  \\titlepage\n"
                "  \\begin{center}\n"
                "    \\includegraphics[width=0.15\\linewidth]{pic/PKU_logo.png}\n"
                "  \\end{center}\n"
                "\\end{frame}\n"
            )
        if upstream_mode == "sjtu_sjtug":
            return (
                f"{notes_comment}"
                "\\begin{frame}[plain]\n"
                "  \\maketitle\n"
                "\\end{frame}\n"
            )
        return (
            f"{notes_comment}"
            "\\begin{frame}\n"
            "  \\titlepage\n"
            "\\end{frame}\n"
        )

    # 2. TOC
    if layout == "toc":
        ft = tex_escape(title or "目录")
        items = slide.get("toc_items", [])
        if upstream_mode in ("thu_tuna", "pku_infaaa", "zju_qychen", "fdu_chenyadong", "sjtu_sjtug", "ustc_ustctug") and not any(it.get("desc") for it in items):
            return (
                f"{notes_comment}"
                f"\\begin{{frame}}{{{ft}}}\n"
                "  \\tableofcontents\n"
                "\\end{frame}\n"
            )
        lines = [r"\begin{enumerate}"]
        for i, item in enumerate(items, start=1):
            it_title = tex_escape(item.get("title", ""))
            it_desc = tex_escape(item.get("desc", ""))
            desc_tex = f"\\\\[2pt]{{\\footnotesize\\color{{gray}} {it_desc}}}" if it_desc else ""
            lines.append(f"  \\item \\textbf{{\\structure{{{it_title}}}}}{desc_tex}\\vspace{{4pt}}")
        lines.append(r"\end{enumerate}")
        return f"{notes_comment}\\begin{{frame}}{{{ft}}}\n" + "\n".join(lines) + "\n\\end{frame}\n"

    # 3. Section divider
    if layout == "section":
        sec_title = tex_escape(title)
        seen_sections.add(title.strip())
        # PKU/THU/FDU .sty files have \AtBeginSection auto-frames; emit clean \section{} to avoid duplicate section pages!
        if upstream_mode in ("thu_tuna", "pku_infaaa", "fdu_chenyadong"):
            return f"{notes_comment}\\section{{{sec_title}}}\n"
        sec_sub = tex_escape(subtitle)
        sub_line = f"\\\\[8pt]{{\\normalsize\\color{{gray}} {sec_sub}}}" if sec_sub else ""
        return (
            f"\\section{{{sec_title}}}\n"
            f"{notes_comment}"
            "\\begin{frame}[plain,noframenumbering]\n"
            "  \\vfill\\centering\n"
            f"  {{\\LARGE\\bfseries\\structure{{{sec_title}}}}}{sub_line}\n"
            "  \\vfill\n"
            "\\end{frame}\n"
        )

    # 4. Closing
    if layout == "closing":
        contact = slide.get("contact") or {}
        def_c_title, def_c_sub = default_closing_texts(meta)
        c_title = tex_escape(title or def_c_title)
        c_sub = tex_escape(subtitle or contact.get("thanks_text") or def_c_sub)
        contacts = [
            f"Email: {tex_escape(contact['email'])}" if contact.get("email") else "",
            f"GitHub: {tex_escape(contact['github'])}" if contact.get("github") else "",
            f"Web: {tex_escape(contact['homepage'])}" if contact.get("homepage") else "",
        ]
        contact_line = " \\quad|\\quad ".join(c for c in contacts if c)
        author_line = tex_escape(" · ".join(p for p in [meta.get("author", ""), meta_org_unit(meta)] if p))

        qa_comments = []
        for q_i, q in enumerate(slide.get("qa_predictions", []), start=1):
            qa_comments.append(f"% Q{q_i}: {q.get('q', '')}")
            qa_comments.append(f"% A{q_i}: {q.get('a', '')}")
        qa_block = ("\n".join(qa_comments) + "\n") if qa_comments else ""

        if upstream_mode == "sjtu_sjtug":
            return (
                f"{notes_comment}{qa_block}"
                "\\begin{frame}[plain]\n"
                f"  \\makebottom\n"
                "\\end{frame}\n"
            )

        return (
            f"{notes_comment}{qa_block}"
            "\\begin{frame}[plain,noframenumbering]\n"
            "  \\vfill\\centering\n"
            f"  {{\\Huge\\bfseries\\structure{{{c_title}}}}}\\\\[12pt]\n"
            f"  {{\\large\\color{{gray}} {c_sub}}}\\\\[16pt]\n"
            + (f"  {{\\normalsize {author_line}}}\\\\[6pt]\n" if author_line else "")
            + (f"  {{\\footnotesize\\color{{gray}} {contact_line}}}\n" if contact_line else "")
            + "  \\vfill\n"
            + "\\end{frame}\n"
        )

    # Standard framed slides
    ft = tex_escape(title)
    fst = f"\\framesubtitle{{{tex_escape(subtitle)}}}\n" if subtitle else ""
    body_lines: list[str] = []

    if layout == "content":
        if slide.get("lead"):
            body_lines.append(f"{{\\normalsize\\bfseries {tex_escape(slide['lead'])}}}\\\\[6pt]")
        body_lines.append(_render_bullets_tex(slide.get("bullets", [])))
        if slide.get("callout"):
            co = slide["callout"]
            body_lines.append(_render_academic_note_tex(co.get("title", "要点"), co.get("text", "")))

    elif layout == "two_column":
        left_tex = _render_column_tex(slide.get("left") or {}, ir_dir, theme, figures_dir, f"s{idx+1}_left")
        right_tex = _render_column_tex(slide.get("right") or {}, ir_dir, theme, figures_dir, f"s{idx+1}_right")
        body_lines.append(
            "\\begin{columns}[T,onlytextwidth]\n"
            "  \\begin{column}{0.48\\textwidth}\n"
            f"{left_tex}\n"
            "  \\end{column}\n"
            "  \\begin{column}{0.48\\textwidth}\n"
            f"{right_tex}\n"
            "  \\end{column}\n"
            "\\end{columns}"
        )
        if slide.get("callout"):
            co = slide["callout"]
            body_lines.append(_render_academic_note_tex(co.get("title", "注"), co.get("text", "")))

    elif layout == "cards":
        cards = slide.get("cards", [])
        n = max(1, min(len(cards), 4))
        col_w = round(0.94 / n, 2)
        body_lines.append(r"\begin{columns}[T,onlytextwidth]")
        for i, c in enumerate(cards[:4], start=1):
            c_title = tex_escape(c.get("title", ""))
            metric = f"{{\\large\\bfseries\\structure{{{tex_escape(c['metric'])}}}}}\\\\[4pt]\n" if c.get("metric") else ""
            c_text = f"{{\\footnotesize {tex_escape(c['text'])}}}\n" if c.get("text") else ""
            c_bl = (_render_bullets_tex(c["bullets"], compact=True) + "\n") if c.get("bullets") else ""
            body_lines.append(
                f"  \\begin{{column}}{{{col_w}\\textwidth}}\n"
                f"    \\begin{{block}}{{{c_title}}}\n"
                f"      {metric}{c_text}{c_bl}"
                "    \\end{block}\n"
                "  \\end{column}"
            )
        body_lines.append(r"\end{columns}")
        if slide.get("callout"):
            co = slide["callout"]
            body_lines.append(_render_academic_note_tex(co.get("title", "小结"), co.get("text", "")))

    elif layout == "table":
        tbl = slide.get("table") or {}
        headers = tbl.get("headers", [])
        rows = tbl.get("rows", [])
        hi = tbl.get("highlight_row")
        col_spec = "l" + "c" * max(0, len(headers) - 1)
        head_row = " & ".join(f"\\textbf{{{tex_escape(h)}}}" for h in headers) + r" \\"
        data_rows = []
        for r_i, row in enumerate(rows):
            if hi is not None and r_i == hi:
                cells = [f"\\textbf{{\\structure{{{tex_escape(v)}}}}}" for v in row]
            else:
                cells = [tex_escape(v) for v in row]
            data_rows.append(" & ".join(cells) + r" \\")
        cap_top = f"  {{\\scriptsize\\color{{gray}} {tex_escape(tbl['caption'])}}}\\\\[4pt]\n" if tbl.get("caption") else ""
        body_lines.append(
            "\\begin{table}\n"
            "  \\centering\\footnotesize\n"
            f"{cap_top}"
            f"  \\begin{{tabular}}{{{col_spec}}}\n"
            "    \\toprule\n"
            f"    {head_row}\n"
            "    \\midrule\n"
            + "\n".join(f"    {r}" for r in data_rows)
            + "\n    \\bottomrule\n"
            "  \\end{tabular}\n"
            "\\end{table}"
        )
        if slide.get("callout"):
            co = slide["callout"]
            body_lines.append(_render_academic_note_tex(co.get("title", "结论"), co.get("text", "")))

    elif layout == "figure":
        fig = slide.get("figure") or {}
        fig_rel = _copy_or_render_media(fig, ir_dir, theme, figures_dir, f"s{idx+1}_fig")
        takeaways = fig.get("takeaways", [])
        cap_tex = f"\\\\[4pt]{{\\scriptsize\\color{{gray}} {tex_escape(fig['caption'])}}}" if fig.get("caption") else ""
        if takeaways and fig_rel:
            body_lines.append(
                "\\begin{columns}[c,onlytextwidth]\n"
                "  \\begin{column}{0.60\\textwidth}\n"
                "    \\centering\n"
                f"    \\includegraphics[width=\\linewidth,height=0.62\\textheight,keepaspectratio]{{{fig_rel}}}{cap_tex}\n"
                "  \\end{column}\n"
                "  \\begin{column}{0.37\\textwidth}\n"
                "    \\begin{block}{分析要点}\n"
                f"      {_render_bullets_tex(takeaways, compact=True)}\n"
                "    \\end{block}\n"
                "  \\end{column}\n"
                "\\end{columns}"
            )
        elif fig_rel:
            body_lines.append(
                "\\begin{center}\n"
                f"  \\includegraphics[width=0.86\\linewidth,height=0.66\\textheight,keepaspectratio]{{{fig_rel}}}{cap_tex}\n"
                "\\end{center}"
            )

    elif layout == "formula":
        fm = slide.get("formula") or {}
        if fm.get("description"):
            body_lines.append(f"{{\\small\\bfseries {tex_escape(fm['description'])}}}\\\\[4pt]")
        body_lines.append(
            "\\begin{block}{}\n"
            f"  \\[\n    {fm.get('latex', '')}\n  \\]\n"
            "\\end{block}\n"
        )
        symbols = fm.get("symbols", [])
        if symbols:
            body_lines.append(r"\vspace{4pt}\begin{itemize}\footnotesize")
            for sym in symbols:
                body_lines.append(f"  \\item ${sym.get('symbol', '')}$：{tex_escape(sym.get('meaning', ''))}")
            body_lines.append(r"\end{itemize}")
        if fm.get("note"):
            body_lines.append(_render_academic_note_tex("说明", fm["note"]))

    elif layout == "timeline":
        steps = slide.get("timeline", [])
        n = max(1, min(len(steps), 5))
        col_w = round(0.95 / n, 2)
        body_lines.append(r"\begin{columns}[T,onlytextwidth]")
        for i, st in enumerate(steps[:5], start=1):
            period = tex_escape(st.get("period", ""))
            st_title = tex_escape(st.get("title", ""))
            detail = f"{{\\scriptsize {tex_escape(st['detail'])}}}\n" if st.get("detail") else ""
            body_lines.append(
                f"  \\begin{{column}}{{{col_w}\\textwidth}}\n"
                f"    \\begin{{block}}{{{period}}}\n"
                f"      \\textbf{{\\footnotesize {st_title}}}\\\\[3pt]\n"
                f"      {detail}"
                "    \\end{block}\n"
                "  \\end{column}"
            )
        body_lines.append(r"\end{columns}")

    elif layout == "references":
        refs = slide.get("references", [])
        body_lines.append(r"\begin{enumerate}\scriptsize")
        for r_idx, r in enumerate(refs, start=1):
            cleaned = re.sub(r"^\s*\[\d+\]\s*", "", str(r))
            body_lines.append(f"  \\item[{{[{r_idx}]}}] {tex_escape(cleaned)}")
        body_lines.append(r"\end{enumerate}")

    body_str = "\n".join(body_lines)
    return (
        f"{sec_prefix}{notes_comment}"
        f"\\begin{{frame}}{{{ft}}}\n"
        f"{fst}"
        f"{body_str}\n"
        "\\end{frame}\n"
    )


def _static_latex_lint(tex_path: Path, project_dir: Path) -> dict[str, Any]:
    src = tex_path.read_text(encoding="utf-8")
    errors: list[str] = []
    warnings: list[str] = []

    stack: list[str] = []
    for m in re.finditer(r"\\(begin|end)\{([^}]+)\}", src):
        kind, env = m.group(1), m.group(2)
        if kind == "begin":
            stack.append(env)
        else:
            if not stack or stack[-1] != env:
                errors.append(f"Mismatched \\end{{{env}}} (stack top: {stack[-1] if stack else 'empty'})")
            else:
                stack.pop()
    if stack:
        errors.append(f"Unclosed environments: {stack}")

    for m in re.finditer(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]+)\}", src):
        rel = m.group(1).strip()
        if not (project_dir / rel).exists() and not (project_dir / "figures" / rel).exists():
            errors.append(f"Missing graphic referenced by \\includegraphics: {rel}")

    return {"ok": len(errors) == 0, "errors": errors, "warnings": warnings}


def _try_compile_latex(project_dir: Path) -> dict[str, Any]:
    xelatex = shutil.which("xelatex")
    tectonic = shutil.which("tectonic")
    if xelatex:
        cmd = [xelatex, "-interaction=nonstopmode", "-halt-on-error", "main.tex"]
        proc = subprocess.run(cmd, cwd=project_dir, capture_output=True, text=True, timeout=120)
        if proc.returncode == 0:
            proc = subprocess.run(cmd, cwd=project_dir, capture_output=True, text=True, timeout=120)
        log_path = project_dir / "main.log"
        log_text = log_path.read_text(encoding="utf-8", errors="ignore") if log_path.exists() else proc.stdout
        overfulls = re.findall(r"Overfull \\[hv]box.*", log_text)
        pdf_path = project_dir / "main.pdf"
        return {
            "compiled": proc.returncode == 0 and pdf_path.exists(),
            "compiler": "xelatex",
            "pdf_path": str(pdf_path) if pdf_path.exists() else None,
            "overfull_warnings": overfulls[:20],
            "returncode": proc.returncode,
        }
    if tectonic:
        proc = subprocess.run([tectonic, "main.tex"], cwd=project_dir, capture_output=True, text=True, timeout=120)
        pdf_path = project_dir / "main.pdf"
        return {
            "compiled": proc.returncode == 0 and pdf_path.exists(),
            "compiler": "tectonic",
            "pdf_path": str(pdf_path) if pdf_path.exists() else None,
            "overfull_warnings": [],
            "returncode": proc.returncode,
        }
    return {
        "compiled": False,
        "compiler": None,
        "pdf_path": None,
        "overfull_warnings": [],
        "note": "No local XeLaTeX/Tectonic compiler detected. Upload overleaf_bundle.zip to Overleaf and select Compiler = XeLaTeX.",
    }


def _build_preamble(
    upstream_mode: str,
    theme: dict[str, Any],
    meta: dict[str, Any],
    aspect_opt: str,
    use_ctex: bool,
    custom_sty_cmd: str | None,
) -> str:
    short_title = meta.get("title", "")[:24] + ("..." if len(meta.get("title", "")) > 24 else "")
    title_tex = tex_escape(meta.get("title", ""))
    subtitle_line = f"\\subtitle{{{tex_escape(meta['subtitle'])}}}" if meta.get("subtitle") else ""
    author_str = meta.get("author", "")
    author_full = (
        f"{tex_escape(author_str)} \\quad (指导教师：{tex_escape(meta['advisor'])})"
        if meta.get("advisor")
        else tex_escape(author_str)
    )
    inst_str = tex_escape(" · ".join(p for p in [theme.get("name_zh", ""), meta.get("affiliation", "")] if p))
    date_str = tex_escape(meta.get("date") or meta.get("venue", ""))

    if upstream_mode == "thu_tuna":
        header = (
            f"\\documentclass[aspectratio={aspect_opt}]{{beamer}}\n"
            "\\usepackage[UTF8]{ctex}\n"
            "\\usepackage{amsmath,amssymb,booktabs,graphicx,hyperref}\n"
            "\\usepackage{Tsinghua}\n"
        )
    elif upstream_mode == "pku_infaaa":
        header = (
            f"\\documentclass[aspectratio={aspect_opt}]{{beamer}}\n"
            "\\usepackage[UTF8]{ctex}\n"
            "\\usepackage{amsmath,amssymb,booktabs,graphicx,hyperref}\n"
            "\\usepackage{PekingU}\n"
        )
    elif upstream_mode == "zju_qychen":
        header = (
            "\\PassOptionsToPackage{quiet}{fontspec}\n"
            "\\PassOptionsToPackage{dvipsnames}{xcolor}\n"
            f"\\documentclass[10pt,aspectratio={aspect_opt}]{{beamer}}\n"
            "\\usepackage{zju_beamer}\n"
            "\\usepackage{booktabs}\n"
            "\\graphicspath{{./figures/}}\n"
            "\\zjusectioncolor{blue}\n"
        )
    elif upstream_mode == "fdu_chenyadong":
        header = (
            "\\PassOptionsToPackage{dvipsnames}{xcolor}\n"
            f"\\documentclass[10pt,aspectratio={aspect_opt},t]{{beamer}}\n"
            "\\usepackage{fudan_beamer}\n"
            "\\graphicspath{{figures/}}\n"
        )
    elif upstream_mode == "sjtu_sjtug":
        header = (
            f"\\documentclass[xcolor=table,dvipsnames,svgnames,aspectratio={aspect_opt}]{{ctexbeamer}}\n"
            "\\usepackage{amsmath,amssymb,booktabs,graphicx,hyperref}\n"
            "\\usetheme[maxplus,red,light]{sjtubeamer}\n"
            "\\graphicspath{{figures/}{vi/}}\n"
        )
    elif upstream_mode == "ustc_ustctug":
        header = (
            f"\\documentclass[aspectratio={aspect_opt}]{{ctexbeamer}}\n"
            "\\usepackage{amsmath,amssymb,booktabs,graphicx,hyperref}\n"
            "\\usepackage[bluetheme]{ustcbeamer}\n"
            "\\input{ustctheme.tex}\n"
        )
    elif custom_sty_cmd:
        ctex_line = "\\usepackage[UTF8]{ctex}\n" if use_ctex else ""
        header = (
            f"\\documentclass[aspectratio={aspect_opt},11pt]{{beamer}}\n"
            f"{ctex_line}"
            "\\usepackage{amsmath,amssymb,booktabs,graphicx,hyperref}\n"
            f"{custom_sty_cmd}\n"
        )
    else:
        ctex_line = "\\usepackage[UTF8]{ctex}\n" if use_ctex else ""
        header = (
            f"\\documentclass[aspectratio={aspect_opt},11pt]{{beamer}}\n"
            f"{ctex_line}"
            "\\usetheme{unislides}\n"
        )

    return (
        f"% !TeX program = xelatex\n"
        f"% Generated by uni-slides using upstream mode: {upstream_mode}\n"
        f"{header}\n"
        f"\\title[{tex_escape(short_title)}]{{{title_tex}}}\n"
        + (f"{subtitle_line}\n" if subtitle_line else "")
        + f"\\author[{tex_escape(author_str)}]{{{author_full}}}\n"
        + f"\\institute{{{inst_str}}}\n"
        + f"\\date{{{date_str}}}\n"
    )


def render_latex(
    ir_data: dict[str, Any],
    theme: dict[str, Any],
    out_dir: Path,
    ir_dir: Path,
) -> dict[str, Any]:
    out_dir = out_dir.expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    figures_dir = out_dir / "figures"
    figures_dir.mkdir(parents=True, exist_ok=True)

    meta = ir_data.get("meta", {})
    slides = ir_data.get("slides", [])
    language = meta.get("language", "zh-CN")
    use_ctex = language.startswith("zh") or bool(theme.get("latex", {}).get("use_ctex", True))
    aspect = meta.get("aspect_ratio") or theme.get("pptx", {}).get("aspect_ratio", "16:9")
    aspect_opt = "43" if aspect == "4:3" else "169"

    tmeta = theme.get("_meta", {})
    upstream_beamer_dir = tmeta.get("resolved_upstream_beamer_dir")
    custom_sty_str = tmeta.get("resolved_latex_sty")
    declared_mode = theme.get("latex", {}).get("upstream_mode", "generic")

    upstream_mode = "generic"
    custom_sty_cmd: str | None = None

    if upstream_beamer_dir and Path(upstream_beamer_dir).is_dir() and declared_mode == "auto_beamer":
        # Dynamically discovered/catalog university Beamer theme: copy entire repo tree + load detected .sty!
        _copy_tree_contents(Path(upstream_beamer_dir), out_dir)
        upstream_mode = "auto_beamer"
        sty_path = Path(custom_sty_str) if custom_sty_str and Path(custom_sty_str).exists() else None
        if sty_path is None:
            sty_rel = theme.get("latex", {}).get("theme_sty", "")
            cand = (Path(upstream_beamer_dir).parent.parent / sty_rel) if sty_rel else None
            if cand and cand.exists():
                sty_path = cand
        if sty_path and sty_path.exists():
            # Ensure .sty is reachable at project root if nested inside themes/ or assets/template/
            if sty_path.parent != Path(upstream_beamer_dir):
                for sibling_sty in sty_path.parent.glob("*.sty"):
                    shutil.copy2(sibling_sty, out_dir / sibling_sty.name)
            sty_stem = sty_path.stem
            if sty_stem.lower().startswith("beamertheme"):
                custom_sty_cmd = f"\\usetheme{{{sty_stem[len('beamertheme'):]}}}"
            elif sty_stem.lower().startswith("beamercolortheme"):
                custom_sty_cmd = f"\\usetheme{{Madrid}}\n\\usecolortheme{{{sty_stem[len('beamercolortheme'):]}}}"
            else:
                custom_sty_cmd = f"\\usepackage{{{sty_stem}}}"
        else:
            upstream_mode = "generic"
    elif upstream_beamer_dir and Path(upstream_beamer_dir).is_dir() and declared_mode != "generic":
        # Copy the real upstream university Beamer theme + assets directly!
        _copy_tree_contents(Path(upstream_beamer_dir), out_dir)
        upstream_mode = declared_mode
    elif custom_sty_str and Path(custom_sty_str).exists():
        src_sty = Path(custom_sty_str)
        dest_sty = out_dir / src_sty.name
        if src_sty != dest_sty:
            shutil.copy2(src_sty, dest_sty)
        upstream_mode = "byot_sty"
        sty_stem = src_sty.stem
        if sty_stem.lower().startswith("beamertheme"):
            custom_sty_cmd = f"\\usetheme{{{sty_stem[len('beamertheme'):]}}}"
        elif sty_stem.lower().startswith("beamercolortheme"):
            custom_sty_cmd = f"\\usetheme{{Madrid}}\n\\usecolortheme{{{sty_stem[len('beamercolortheme'):]}}}"
        else:
            custom_sty_cmd = f"\\usepackage{{{sty_stem}}}"
    else:
        # Generic clean fallback theme
        sty_tpl = Template(
            (TEMPLATES_DIR / "_base" / "beamerthemeunislides.sty.j2").read_text(encoding="utf-8"),
            variable_start_string="<<",
            variable_end_string=">>",
            block_start_string="<%",
            block_end_string="%>",
            comment_start_string="<#",
            comment_end_string="#>",
        )
        logo_rel = ""
        resolved_logo = tmeta.get("resolved_logo")
        if resolved_logo and Path(resolved_logo).exists() and Path(resolved_logo).suffix.lower() in (".png", ".jpg", ".jpeg", ".pdf"):
            dest_logo = figures_dir / f"university_logo{Path(resolved_logo).suffix.lower()}"
            shutil.copy2(resolved_logo, dest_logo)
            logo_rel = f"figures/{dest_logo.name}"
        sty_content = sty_tpl.render(
            theme=theme,
            colors=theme["colors"],
            has_logo_image=bool(logo_rel),
            logo_filename=logo_rel,
            monogram=tex_escape(theme.get("branding", {}).get("logo_monogram") or theme.get("short_name", "UNI")[:4]),
            school_short_tex=tex_escape(theme.get("name_zh") or theme.get("short_name", "")),
        )
        (out_dir / "beamerthemeunislides.sty").write_text(sty_content, encoding="utf-8")

    # Render frames
    seen_sections: set[str] = set()
    frames_tex = [
        _render_frame_tex(slide, idx, meta, theme, upstream_mode, ir_dir, figures_dir, seen_sections)
        for idx, slide in enumerate(slides)
    ]

    preamble = _build_preamble(upstream_mode, theme, meta, aspect_opt, use_ctex, custom_sty_cmd)
    frames_joined = "\n".join(frames_tex)
    main_tex = f"{preamble}\n\\begin{{document}}\n\n{frames_joined}\n\\end{{document}}\n"

    main_tex_path = out_dir / "main.tex"
    main_tex_path.write_text(main_tex, encoding="utf-8")

    (out_dir / "latexmkrc").write_text(
        "$pdf_mode = 5;\n$xelatex = 'xelatex -interaction=nonstopmode -synctex=1 %O %S';\n",
        encoding="utf-8",
    )

    zip_path = out_dir / "overleaf_bundle.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_p in sorted(out_dir.rglob("*")):
            if (
                file_p.is_file()
                and file_p.name not in ("overleaf_bundle.zip", "main.pdf")
                and file_p.suffix not in (".aux", ".log", ".nav", ".out", ".snm", ".toc")
            ):
                zf.write(file_p, file_p.relative_to(out_dir))

    lint_res = _static_latex_lint(main_tex_path, out_dir)
    compile_res = _try_compile_latex(out_dir)

    return {
        "format": "latex",
        "mode": upstream_mode,
        "project_dir": str(out_dir),
        "main_tex": str(main_tex_path),
        "overleaf_bundle": str(zip_path),
        "slide_count": len(slides),
        "lint": lint_res,
        "compile": compile_res,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Render Slide IR JSON to an authentic university XeLaTeX Beamer bundle.")
    parser.add_argument("--ir", type=Path, required=True)
    parser.add_argument("--school", default="generic-academic")
    parser.add_argument("--theme-json", type=Path)
    parser.add_argument("--beamer-template", help="Optional university Beamer .sty template (BYOT)")
    parser.add_argument("--logo")
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()

    ir_data = json.loads(args.ir.read_text(encoding="utf-8"))
    theme = load_theme(
        school=args.school,
        theme_json_path=args.theme_json,
        logo_override=args.logo,
        latex_sty_override=args.beamer_template,
    )
    res = render_latex(ir_data, theme, args.out, ir_dir=args.ir.parent)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["lint"]["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
