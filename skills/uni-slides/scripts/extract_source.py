#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "pymupdf>=1.24.0",
#   "python-docx>=1.1.0",
#   "Pillow>=10.4.0",
# ]
# ///
"""Extract structured academic content (sections, tables, LaTeX formulas, real figures,
and references) from a local PDF paper/thesis, Word (.docx) report, or Markdown (.md)
draft so an AI agent can map the user's real research artifacts directly into a
uni-slides Slide IR JSON without fabricating numbers or figures.

Usage:
    uv run extract_source.py paper.pdf --out ./extracted_assets
    uv run extract_source.py thesis.docx --out ./extracted_assets --draft-ir ./draft.ir.json
    uv run extract_source.py report.md --out ./extracted_assets
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import re
import sys
from pathlib import Path
from typing import Any

from PIL import Image


HEADING_LINE_RE = re.compile(
    r"^(?:"
    r"第\s*[一二三四五六七八九十百0-9]+\s*[章节部分][\s：:、.]*.{1,60}"
    r"|[一二三四五六七八九十]+、\s*.{2,55}"
    r"|\d+(?:\.\d+){0,2}\s+[^\d\s].{1,70}"
    r"|(?:Abstract|Introduction|Related Work|Background|Method(?:ology)?|Experiments?|Evaluation|Results?|Discussion|Conclusion(?:s)?|References|Executive Summary|Overview|Key Metrics|Progress|Architecture|Risks?|Next Steps|Roadmap|Action Items|摘要|引言|绪论|相关工作|研究背景|方法|实验|结果与分析|结论|总结|参考文献|致谢|背景与目标|项目概述|核心进展|关键成果|业务数据|数据复盘|架构设计|解决方案|问题与风险|风险与应对|下阶段计划|下一步计划|行动项|资源诉求)\s*$"
    r")",
    re.IGNORECASE,
)

WORKPLACE_SCENARIOS = frozenset({"work_report", "project_review", "product_pitch", "training"})
SCENARIO_SUBTITLES = {
    "thesis_defense": "学位论文答辩",
    "proposal": "开题报告",
    "course_report": "课程项目汇报",
    "seminar": "学术研讨汇报",
    "competition": "竞赛项目路演",
    "work_report": "工作汇报与阶段总结",
    "project_review": "项目复盘与评审",
    "product_pitch": "产品与解决方案宣讲",
    "training": "专题分享与内部培训",
    "general": "主题汇报",
}

CAPTION_FIG_RE = re.compile(r"^\s*(?:图|Fig(?:ure)?\.?)\s*[0-9A-Za-z.\-]+[\s:：.].{2,120}", re.IGNORECASE)
CAPTION_TBL_RE = re.compile(r"^\s*(?:表|Tab(?:le)?\.?)\s*[0-9A-Za-z.\-]+[\s:：.].{2,120}", re.IGNORECASE)
REF_LINE_RE = re.compile(r"^\s*\[(\d{1,3})\]\s+(.{12,260})")


def _save_valid_figure(blob: bytes, out_dir: Path, stem: str, seen_hashes: set[str]) -> dict[str, Any] | None:
    """Validate and save an extracted raster figure as PNG; skip tiny icons/banners and duplicates."""
    digest = hashlib.sha1(blob).hexdigest()[:12]
    if digest in seen_hashes:
        return None
    try:
        with Image.open(io.BytesIO(blob)) as im:
            w, h = im.size
            if w < 180 or h < 120:
                return None
            aspect = w / max(h, 1)
            if aspect < 0.25 or aspect > 4.5:
                return None
            out_dir.mkdir(parents=True, exist_ok=True)
            out_path = out_dir / f"{stem}_{digest[:6]}.png"
            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGB")
            im.save(out_path, format="PNG")
            seen_hashes.add(digest)
            return {"path": str(out_path.resolve()), "width": w, "height": h}
    except Exception:
        return None


def _extract_formulas_from_text(text: str) -> list[dict[str, str]]:
    formulas: list[dict[str, str]] = []
    seen: set[str] = set()
    # Block math $$...$$ or \begin{equation}...\end{equation}
    for m in re.finditer(r"\$\$([^$]{4,400})\$\$|\\begin\{(?:equation|align)\*?\}(.+?)\\end\{(?:equation|align)\*?\}", text, re.DOTALL):
        expr = (m.group(1) or m.group(2) or "").strip()
        expr = re.sub(r"\s+", " ", expr)
        if expr and expr not in seen and len(formulas) < 12:
            seen.add(expr)
            formulas.append({"id": f"eq_{len(formulas) + 1}", "latex": expr})
    return formulas


def _extract_references_from_text(text: str) -> list[str]:
    refs: list[str] = []
    for line in text.splitlines():
        m = REF_LINE_RE.match(line.strip())
        if m and len(refs) < 15:
            refs.append(f"[{m.group(1)}] {m.group(2).strip()}")
    return refs


def _clean_table_rows(raw_rows: list[list[Any]]) -> dict[str, Any] | None:
    cleaned = [
        [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
        for row in raw_rows
        if row and any(str(c or "").strip() for c in row)
    ]
    if len(cleaned) < 2 or len(cleaned[0]) < 2:
        return None
    n_cols = len(cleaned[0])
    headers = cleaned[0]
    rows = [(r + [""] * n_cols)[:n_cols] for r in cleaned[1:9]]  # cap at 8 data rows for slide readability
    return {"headers": headers, "rows": rows}


def extract_pdf(pdf_path: Path, fig_dir: Path, max_pages: int = 60) -> dict[str, Any]:
    import pymupdf

    doc = pymupdf.open(str(pdf_path))
    n_pages = len(doc)
    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    figures: list[dict[str, Any]] = []
    seen_hashes: set[str] = set()
    all_text_parts: list[str] = []
    title_guess = ""

    cur_heading = "Overview"
    cur_buf: list[str] = []
    cur_page = 1

    def flush_section() -> None:
        nonlocal cur_buf
        body = "\n".join(cur_buf).strip()
        if body or cur_heading != "Overview":
            sections.append({
                "heading": cur_heading,
                "page": cur_page,
                "char_count": len(body),
                "excerpt": body[:1600],
            })
        cur_buf = []

    for p_idx in range(min(n_pages, max_pages)):
        page = doc[p_idx]
        text = page.get_text("text") or ""
        all_text_parts.append(text)
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

        if p_idx == 0 and lines:
            # First substantive non-header line on page 1 is usually the paper/thesis title
            for ln in lines[:8]:
                if 6 <= len(ln) <= 120 and not re.match(r"^(?:arXiv|DOI|http|第\d+页|\d+$)", ln, re.I):
                    title_guess = ln
                    break

        fig_captions = [ln for ln in lines if CAPTION_FIG_RE.match(ln)]
        tbl_captions = [ln for ln in lines if CAPTION_TBL_RE.match(ln)]

        for ln in lines:
            if len(ln) <= 72 and HEADING_LINE_RE.match(ln) and not CAPTION_FIG_RE.match(ln) and not CAPTION_TBL_RE.match(ln):
                flush_section()
                cur_heading = ln
                cur_page = p_idx + 1
            else:
                cur_buf.append(ln)

        # Extract embedded raster figures
        try:
            for img_i, img_info in enumerate(page.get_images(full=True)):
                if len(figures) >= 16:
                    break
                xref = img_info[0]
                base_img = doc.extract_image(xref)
                blob = base_img.get("image")
                if not blob:
                    continue
                saved = _save_valid_figure(blob, fig_dir, f"p{p_idx + 1}_fig{img_i + 1}", seen_hashes)
                if saved:
                    saved["id"] = f"fig_{len(figures) + 1}"
                    saved["page"] = p_idx + 1
                    saved["caption_hint"] = fig_captions[min(img_i, len(fig_captions) - 1)] if fig_captions else ""
                    figures.append(saved)
        except Exception:
            pass

        # Extract structured tables via PyMuPDF find_tables
        try:
            tf = page.find_tables()
            for t_i, tbl in enumerate(tf.tables):
                if len(tables) >= 10:
                    break
                parsed = _clean_table_rows(tbl.extract())
                if parsed:
                    parsed["id"] = f"tbl_{len(tables) + 1}"
                    parsed["page"] = p_idx + 1
                    parsed["caption_hint"] = tbl_captions[min(t_i, len(tbl_captions) - 1)] if tbl_captions else ""
                    tables.append(parsed)
        except Exception:
            pass

    flush_section()
    doc.close()
    full_text = "\n".join(all_text_parts)
    return {
        "source_path": str(pdf_path.resolve()),
        "source_type": "pdf",
        "title_guess": title_guess or pdf_path.stem,
        "page_count": n_pages,
        "char_count": len(full_text),
        "sections": sections[:24],
        "tables": tables,
        "figures": figures,
        "formulas": _extract_formulas_from_text(full_text),
        "references": _extract_references_from_text(full_text),
    }


def extract_docx(docx_path: Path, fig_dir: Path) -> dict[str, Any]:
    import docx

    d = docx.Document(str(docx_path))
    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    figures: list[dict[str, Any]] = []
    seen_hashes: set[str] = set()
    all_lines: list[str] = []
    title_guess = ""

    cur_heading = "Overview"
    cur_buf: list[str] = []

    def flush_section() -> None:
        nonlocal cur_buf
        body = "\n".join(cur_buf).strip()
        if body or cur_heading != "Overview":
            sections.append({
                "heading": cur_heading,
                "char_count": len(body),
                "excerpt": body[:1600],
            })
        cur_buf = []

    fig_captions: list[str] = []
    tbl_captions: list[str] = []

    for p in d.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        all_lines.append(txt)
        style_name = (p.style.name if p.style else "").lower()
        if not title_guess and ("title" in style_name or "标题" in style_name or len(all_lines) <= 3):
            if 4 <= len(txt) <= 120:
                title_guess = txt
        if CAPTION_FIG_RE.match(txt):
            fig_captions.append(txt)
        if CAPTION_TBL_RE.match(txt):
            tbl_captions.append(txt)

        is_heading = ("heading" in style_name or "标题" in style_name) and "title" not in style_name
        if not is_heading and len(txt) <= 70 and HEADING_LINE_RE.match(txt) and not CAPTION_FIG_RE.match(txt):
            is_heading = True
        if is_heading:
            flush_section()
            cur_heading = txt
        else:
            cur_buf.append(txt)

    flush_section()

    # Extract tables
    for t_i, tbl in enumerate(d.tables):
        if len(tables) >= 10:
            break
        raw = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
        parsed = _clean_table_rows(raw)
        if parsed:
            parsed["id"] = f"tbl_{len(tables) + 1}"
            parsed["caption_hint"] = tbl_captions[min(t_i, len(tbl_captions) - 1)] if tbl_captions else ""
            tables.append(parsed)

    # Extract embedded media images from docx package
    for r_i, rel in enumerate(d.part.rels.values()):
        if len(figures) >= 16:
            break
        if "image" in str(rel.reltype):
            try:
                blob = rel.target_part.blob
                saved = _save_valid_figure(blob, fig_dir, f"docx_fig{r_i + 1}", seen_hashes)
                if saved:
                    saved["id"] = f"fig_{len(figures) + 1}"
                    saved["caption_hint"] = fig_captions[min(len(figures), len(fig_captions) - 1)] if fig_captions else ""
                    figures.append(saved)
            except Exception:
                pass

    full_text = "\n".join(all_lines)
    return {
        "source_path": str(docx_path.resolve()),
        "source_type": "docx",
        "title_guess": title_guess or docx_path.stem,
        "page_count": None,
        "char_count": len(full_text),
        "sections": sections[:24],
        "tables": tables,
        "figures": figures,
        "formulas": _extract_formulas_from_text(full_text),
        "references": _extract_references_from_text(full_text),
    }


def extract_markdown(md_path: Path, fig_dir: Path) -> dict[str, Any]:
    raw = md_path.read_text(encoding="utf-8", errors="ignore")
    md_dir = md_path.parent
    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    figures: list[dict[str, Any]] = []
    seen_hashes: set[str] = set()
    title_guess = ""

    cur_heading = "Overview"
    cur_buf: list[str] = []

    def flush_section() -> None:
        nonlocal cur_buf
        body = "\n".join(cur_buf).strip()
        if body or cur_heading != "Overview":
            sections.append({
                "heading": cur_heading,
                "char_count": len(body),
                "excerpt": body[:1600],
            })
        cur_buf = []

    lines = raw.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i]
        m_h = re.match(r"^(#{1,4})\s+(.+?)\s*#*$", ln.strip())
        if m_h:
            lvl = len(m_h.group(1))
            htxt = m_h.group(2).strip()
            if lvl == 1 and not title_guess:
                title_guess = htxt
            else:
                flush_section()
                cur_heading = htxt
            i += 1
            continue

        # Markdown pipe table detection
        if "|" in ln and i + 1 < len(lines) and re.match(r"^\s*\|?[\s:\-|]+\|[\s:\-|]*$", lines[i + 1]):
            tbl_lines = [ln]
            j = i + 2
            while j < len(lines) and "|" in lines[j] and lines[j].strip():
                tbl_lines.append(lines[j])
                j += 1
            raw_rows = [
                [c.strip() for c in row.strip().strip("|").split("|")]
                for row in tbl_lines
            ]
            parsed = _clean_table_rows(raw_rows)
            if parsed and len(tables) < 10:
                parsed["id"] = f"tbl_{len(tables) + 1}"
                parsed["caption_hint"] = cur_heading
                tables.append(parsed)
            i = j
            continue

        # Markdown image references ![alt](path)
        for m_img in re.finditer(r"!\[([^\]]*)\]\(([^)]+)\)", ln):
            alt, img_ref = m_img.group(1).strip(), m_img.group(2).strip().split()[0]
            if img_ref.startswith(("http://", "https://")):
                continue
            cand = (md_dir / img_ref).expanduser().resolve()
            if cand.exists() and cand.is_file() and len(figures) < 16:
                saved = _save_valid_figure(cand.read_bytes(), fig_dir, f"md_fig{len(figures) + 1}", seen_hashes)
                if saved:
                    saved["id"] = f"fig_{len(figures) + 1}"
                    saved["caption_hint"] = alt or cur_heading
                    figures.append(saved)

        cur_buf.append(ln)
        i += 1

    flush_section()
    return {
        "source_path": str(md_path.resolve()),
        "source_type": "markdown",
        "title_guess": title_guess or md_path.stem,
        "page_count": None,
        "char_count": len(raw),
        "sections": sections[:24],
        "tables": tables,
        "figures": figures,
        "formulas": _extract_formulas_from_text(raw),
        "references": _extract_references_from_text(raw),
    }


def build_draft_ir(manifest: dict[str, Any], scenario: str = "thesis_defense") -> dict[str, Any]:
    """Generate a valid starter Slide IR JSON pre-populated with extracted sections,
    real figures, real tables, formulas, and references for the agent to refine."""
    is_workplace = scenario in WORKPLACE_SCENARIOS or scenario == "general"
    title = manifest.get("title_guess") or ("工作汇报" if is_workplace else "学术研究汇报")
    sections = [s for s in manifest.get("sections", []) if s.get("heading") and s["heading"].lower() not in ("overview", "参考文献", "references", "致谢")]
    if not sections:
        sections = [{"heading": "核心内容概述" if is_workplace else "研究概述", "excerpt": ""}]

    toc_sections = sections[:4]
    slides: list[dict[str, Any]] = [
        {
            "layout": "cover",
            "title": title,
            "subtitle": SCENARIO_SUBTITLES.get(scenario, "演示汇报"),
        },
        {
            "layout": "toc",
            "title": "目录",
            "toc_items": [
                {"index": f"{i + 1:02d}", "title": sec["heading"][:28], "desc": ""}
                for i, sec in enumerate(toc_sections)
            ],
        },
    ]

    for i, sec in enumerate(toc_sections):
        raw_lines = [ln.strip("•-* \t") for ln in sec.get("excerpt", "").splitlines() if len(ln.strip()) >= 8]
        bullets = [ln[:90] for ln in raw_lines[:4]] or [f"核心要点：{sec['heading']}"]
        slides.append({
            "layout": "content",
            "section": sec["heading"][:24],
            "title": sec["heading"][:36],
            "bullets": bullets,
        })

    if manifest.get("formulas"):
        fm = manifest["formulas"][0]
        slides.append({
            "layout": "formula",
            "title": "核心数学建模与优化目标",
            "formula": {
                "description": "原文核心公式",
                "latex": fm["latex"],
                "symbols": [],
            },
        })

    if manifest.get("figures"):
        fig = manifest["figures"][0]
        slides.append({
            "layout": "figure",
            "title": (fig.get("caption_hint") or ("关键数据与架构图" if is_workplace else "核心实验结果图"))[:38],
            "figure": {
                "path": fig["path"],
                "caption": fig.get("caption_hint") or "",
                "takeaways": ["结合原文图表补充关键指标与业务结论" if is_workplace else "结合原文实验图补充定量对比要点"],
            },
        })

    if manifest.get("tables"):
        tbl = manifest["tables"][0]
        slides.append({
            "layout": "table",
            "title": (tbl.get("caption_hint") or ("核心指标对比表" if is_workplace else "主要定量实验结果"))[:38],
            "table": {
                "caption": tbl.get("caption_hint") or "",
                "headers": tbl["headers"],
                "rows": tbl["rows"],
            },
        })

    if manifest.get("references"):
        slides.append({
            "layout": "references",
            "title": "参考资料" if is_workplace else "主要参考文献",
            "references": manifest["references"][:8],
        })

    slides.append({
        "layout": "closing",
        "title": "感谢聆听" if is_workplace else "感谢各位老师聆听",
        "subtitle": "欢迎交流与指正" if is_workplace else "敬请批评指正",
    })

    return {
        "schema_version": "1.0",
        "meta": {
            "title": title,
            "subtitle": "基于原文自动抽取的演示文稿草案",
            "author": "待填写",
            "affiliation": "",
            "date": "",
            "scenario": scenario,
            "aspect_ratio": "16:9",
        },
        "slides": slides,
    }


def extract_source(
    input_path: Path | str,
    out_dir: Path | str,
    draft_ir_path: Path | str | None = None,
    scenario: str = "thesis_defense",
) -> dict[str, Any]:
    src = Path(input_path).expanduser().resolve()
    if not src.exists():
        raise FileNotFoundError(f"Source document not found: {src}")
    out = Path(out_dir).expanduser().resolve()
    out.mkdir(parents=True, exist_ok=True)
    fig_dir = out / "figures"

    ext = src.suffix.lower()
    if ext == ".pdf":
        manifest = extract_pdf(src, fig_dir)
    elif ext == ".docx":
        manifest = extract_docx(src, fig_dir)
    elif ext in (".md", ".markdown", ".txt"):
        manifest = extract_markdown(src, fig_dir)
    else:
        raise ValueError(f"Unsupported source format '{ext}'; expected .pdf, .docx, or .md")

    manifest_path = out / "source_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    manifest["manifest_path"] = str(manifest_path)

    if draft_ir_path:
        draft_p = Path(draft_ir_path).expanduser().resolve()
        draft_p.parent.mkdir(parents=True, exist_ok=True)
        draft = build_draft_ir(manifest, scenario=scenario)
        draft_p.write_text(json.dumps(draft, ensure_ascii=False, indent=2), encoding="utf-8")
        manifest["draft_ir_path"] = str(draft_p)

    return manifest


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract sections, tables, formulas, and figures from PDF/DOCX/Markdown into uni-slides Slide IR assets.")
    parser.add_argument("input_file", help="Path to local .pdf, .docx, or .md file")
    parser.add_argument("--out", "-o", required=True, help="Output directory for source_manifest.json and extracted figures/")
    parser.add_argument("--draft-ir", default=None, help="Optional path to emit a starter validated Slide IR JSON")
    parser.add_argument(
        "--scenario",
        default="thesis_defense",
        choices=[
            "thesis_defense", "proposal", "course_report", "seminar", "competition",
            "work_report", "project_review", "product_pitch", "training", "general",
        ],
    )
    args = parser.parse_args()

    manifest = extract_source(args.input_file, args.out, draft_ir_path=args.draft_ir, scenario=args.scenario)
    summary = {
        "ok": True,
        "source_type": manifest["source_type"],
        "title_guess": manifest["title_guess"],
        "sections_count": len(manifest["sections"]),
        "tables_count": len(manifest["tables"]),
        "figures_count": len(manifest["figures"]),
        "formulas_count": len(manifest["formulas"]),
        "references_count": len(manifest["references"]),
        "manifest_path": manifest["manifest_path"],
        "draft_ir_path": manifest.get("draft_ir_path"),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
