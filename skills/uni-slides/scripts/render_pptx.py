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
"""Render a validated Slide IR JSON into a native editable PowerPoint (.pptx) deck
by directly reusing real university templates with zero over-modification.

Three direct template reuse modes (zero AI-drawn chrome or SaaS card clichés):
1. `master_layouts`: Loads a real master-layout-driven university `.pptx`
   (e.g. THU-PPT-Theme `v3顶边白底16-9.pptx`, SJTU `诗意校园-2023赤霞银珠.pptx`,
   or any BYOT master `.pptx`), maps slides directly to real Slide Layouts, and
   fills native placeholders WITHOUT overriding template fonts, colors, or bullets.
2. `clone_slides`: Loads a real prototype-slide-driven university `.pptx`
   (e.g. USTC `模板_USTC蓝色学术_v1.pptx`, PKU `pku-red-academic-reference.pptx`,
   ZJU `ZJU template.pptx`, FDU `复旦大学PPT模板4.pptx`, or any BYOT slide-based
   template), performs full OOXML slide cloning preserving 100% of original visual
   chrome and run formatting, and replaces content in-place before removing uncloned
   prototype slides.
3. `template_backgrounds`: Clean fallback only when a user has no `.pptx` template yet
   (e.g. `generic-academic` or a school with only Marp/logo assets).
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import sys
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from common import (
    format_footer,
    hex_to_rgb,
    load_theme,
    normalize_bullet,
    render_chart_png,
    resolve_slide_image,
)

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _rgb(hex_color: str) -> RGBColor:
    r, g, b = hex_to_rgb(hex_color)
    return RGBColor(r, g, b)


def _clean_md_inline(text: str | None) -> str:
    s = str(text or "")
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    return s


def _pretty_math_unicode(expr: str | None) -> str:
    """Convert common LaTeX math symbol notation into clean Unicode for PPTX text boxes."""
    s = str(expr or "").strip().strip("$")
    s = re.sub(r"\\(?:mathcal|mathbf|mathrm|mathbb|text)\{([^{}]+)\}", r"\1", s)
    repls = {
        r"\alpha": "α", r"\beta": "β", r"\gamma": "γ", r"\delta": "δ",
        r"\epsilon": "ε", r"\varepsilon": "ε", r"\theta": "θ", r"\lambda": "λ",
        r"\mu": "μ", r"\pi": "π", r"\rho": "ρ", r"\sigma": "σ", r"\tau": "τ",
        r"\phi": "φ", r"\omega": "ω", r"\Delta": "Δ", r"\Sigma": "Σ", r"\Omega": "Ω",
        r"\times": "×", r"\cdot": "·", r"\le": "≤", r"\ge": "≥", r"\approx": "≈",
        r"\neq": "≠", r"\to": "→", r"\rightarrow": "→", r"\infty": "∞",
    }
    for k, v in repls.items():
        s = s.replace(k, v)
    s = re.sub(r"_\{([^{}]+)\}", r"_\1", s)
    s = re.sub(r"\^\{([^{}]+)\}", r"^\1", s)
    return s.replace("\\", "")


def _collect_sections(slides: list[dict[str, Any]]) -> list[str]:
    seen: list[str] = []
    for s in slides:
        if s.get("layout") == "toc":
            for it in s.get("toc_items", []):
                t = (it.get("title") or "").strip()
                if t and t not in seen:
                    seen.append(t)
    if seen:
        return seen[:5]
    for s in slides:
        if s.get("layout") in ("cover", "closing"):
            continue
        sec = (s.get("section") or (s.get("title") if s.get("layout") == "section" else "") or "").strip()
        if sec and sec not in seen:
            seen.append(sec)
    return seen[:5]


def _render_formula_png(latex: str, cache_dir: Path) -> Path | None:
    """Render a LaTeX math expression into a crisp transparent PNG via matplotlib mathtext."""
    try:
        import matplotlib

        matplotlib.use("Agg")
        import matplotlib.pyplot as plt

        cache_dir.mkdir(parents=True, exist_ok=True)
        digest = hashlib.sha1(latex.encode("utf-8")).hexdigest()[:8]
        out_path = cache_dir / f"formula_{digest}.png"

        fig = plt.figure(figsize=(8.0, 1.3), dpi=280)
        fig.patch.set_alpha(0.0)
        ax = fig.add_axes([0, 0, 1, 1])
        ax.axis("off")
        ax.text(0.5, 0.5, f"${latex}$", ha="center", va="center", fontsize=21, color="#1A1A1A")
        fig.savefig(out_path, dpi=280, transparent=True, bbox_inches="tight", pad_inches=0.10)
        plt.close(fig)
        return out_path
    except Exception:
        return None


def _remove_shape(shape: Any) -> None:
    sp = shape._element
    parent = sp.getparent()
    if parent is not None:
        parent.remove(sp)


def _remove_unused_placeholders(slide: Any, used_indices: set[int]) -> None:
    for ph in list(slide.placeholders):
        idx = ph.placeholder_format.idx
        if idx in used_indices:
            continue
        pht = str(ph.placeholder_format.type)
        if any(k in pht for k in ("FOOTER", "DATE", "SLIDE_NUMBER")):
            continue
        _remove_shape(ph)


def _clear_existing_slides(prs: Presentation, count: int | None = None) -> None:
    """Delete the first `count` slides (or all slides if count is None) cleanly."""
    sld_id_lst = prs.slides._sldIdLst
    targets = list(sld_id_lst)[:count] if count is not None else list(sld_id_lst)
    for sld_id in targets:
        r_id = sld_id.rId
        prs.part.drop_rel(r_id)
        sld_id_lst.remove(sld_id)


def _add_picture_fit(slide: Any, img_path: Path, left: float, top: float, max_w: float, max_h: float) -> Any:
    from PIL import Image

    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / max(iw, 1), max_h / max(ih, 1))
    w = iw * ratio
    h = ih * ratio
    x = left + (max_w - w) / 2.0
    y = top + (max_h - h) / 2.0
    return slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def _set_text_style(run: Any, font_name: str, size_pt: float, color_hex: str, bold: bool = False) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color_hex)


def _add_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_name: str,
    size_pt: float,
    color_hex: str,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = _clean_md_inline(text)
    _set_text_style(run, font_name, size_pt, color_hex, bold=bold)
    return tb


def _set_cell_borders(cell: Any, top: tuple[str, int] | None = None, bottom: tuple[str, int] | None = None) -> None:
    """Apply clean academic three-line table borders (no vertical lines)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)

    def _make_ln(tag: str, spec: tuple[str, int] | None) -> None:
        ln = etree.SubElement(tcPr, qn(tag))
        if spec is None:
            etree.SubElement(ln, qn("a:noFill"))
        else:
            hex_c, w_emu = spec
            ln.set("w", str(w_emu))
            solid = etree.SubElement(ln, qn("a:solidFill"))
            srgb = etree.SubElement(solid, qn("a:srgbClr"))
            srgb.set("val", hex_c.lstrip("#").upper())

    _make_ln("a:lnL", None)
    _make_ln("a:lnR", None)
    _make_ln("a:lnT", top)
    _make_ln("a:lnB", bottom)


def _add_native_table(
    slide: Any,
    tbl_spec: dict[str, Any],
    box: tuple[float, float, float, float],
    theme: dict[str, Any],
    header_fill_hex: str | None = None,
    alt_fill_hex: str | None = None,
) -> Any:
    x, y, w, h = box
    headers = tbl_spec.get("headers", [])
    rows = tbl_spec.get("rows", [])
    hi = tbl_spec.get("highlight_row")
    n_rows = 1 + len(rows)
    n_cols = max(1, len(headers))
    colors = theme["colors"]
    head_font = theme["typography"]["pptx_heading_font"]
    body_font = theme["typography"]["pptx_body_font"]

    tbl_h = min(h, 0.50 * n_rows)
    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(tbl_h))
    table = table_shape.table
    thick = ("#1A1A1A", 20000)
    thin = ("#1A1A1A", 10000)

    for c_i, h_text in enumerate(headers):
        cell = table.cell(0, c_i)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        if header_fill_hex:
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(header_fill_hex)
            _set_cell_borders(cell, top=None, bottom=None)
            fg = "#FFFFFF"
        else:
            cell.fill.background()
            _set_cell_borders(cell, top=thick, bottom=thin)
            fg = "#1A1A1A"
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = _clean_md_inline(h_text)
        _set_text_style(r, head_font, 13.0, fg, bold=True)

    for r_i, row_vals in enumerate(rows):
        is_hi = hi is not None and r_i == hi
        is_last = r_i == len(rows) - 1
        for c_i, val in enumerate(row_vals):
            cell = table.cell(r_i + 1, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if is_hi:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb("#EDF3FA" if header_fill_hex else "#F3F4F6")
            elif alt_fill_hex and (r_i % 2 == 1):
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(alt_fill_hex)
            else:
                cell.fill.background()
            _set_cell_borders(cell, top=None, bottom=(None if header_fill_hex else (thick if is_last else None)))
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = _clean_md_inline(val)
            _set_text_style(r, body_font, 12.5, colors["primary"] if is_hi else "#222222", bold=is_hi)

    return table_shape


def _fill_native_placeholder(
    tf: Any,
    items: list[Any],
    lead: str | None = None,
    callout: dict[str, Any] | None = None,
) -> None:
    """Populate a real template placeholder WITHOUT overriding font/size/color/bullets,
    so PowerPoint inherits 100% of the school master template's authentic typography."""
    tf.clear()
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass
    first = True

    def next_p(level: int = 0) -> Any:
        nonlocal first
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.level = level
        return p

    if lead:
        p = next_p(0)
        r = p.add_run()
        r.text = _clean_md_inline(lead)
        r.font.bold = True

    for raw in items:
        b = normalize_bullet(raw)
        p = next_p(0)
        if b["label"]:
            rl = p.add_run()
            rl.text = f"{_clean_md_inline(b['label'])}："
            rl.font.bold = True
        rt = p.add_run()
        rt.text = _clean_md_inline(b["text"])
        for sub in b["sub"]:
            sp = next_p(1)
            rs = sp.add_run()
            rs.text = _clean_md_inline(sub)

    if callout:
        p = next_p(0)
        if callout.get("title"):
            rl = p.add_run()
            rl.text = f"{_clean_md_inline(callout['title'])}："
            rl.font.bold = True
        rt = p.add_run()
        rt.text = _clean_md_inline(callout.get("text", ""))


def _fill_plain_bullets(
    tf: Any,
    bullets: list[Any],
    theme: dict[str, Any],
    base_size: float = 15.0,
    sub_size: float = 12.5,
) -> None:
    """Plain native bullet text inside a clean textbox (no fake cards or drawn shapes)."""
    tf.clear()
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass
    colors = theme["colors"]
    body_font = theme["typography"]["pptx_body_font"]
    first = True

    for raw in bullets:
        b = normalize_bullet(raw)
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.level = 0
        p.space_after = Pt(7)
        p.line_spacing = 1.22

        r_dot = p.add_run()
        r_dot.text = "•  "
        _set_text_style(r_dot, body_font, base_size, colors["primary"], bold=True)

        if b["label"]:
            r_lbl = p.add_run()
            r_lbl.text = f"{_clean_md_inline(b['label'])}："
            _set_text_style(r_lbl, body_font, base_size, "#111111", bold=True)

        r_txt = p.add_run()
        r_txt.text = _clean_md_inline(b["text"])
        _set_text_style(r_txt, body_font, base_size, "#1F1F1F", bold=False)

        for sub in b["sub"]:
            sp = tf.add_paragraph()
            sp.level = 1
            sp.space_after = Pt(4)
            sp.line_spacing = 1.18
            r_st = sp.add_run()
            r_st.text = f"    –  {_clean_md_inline(sub)}"
            _set_text_style(r_st, body_font, sub_size, "#4A4A4A", bold=False)


def _populate_plain_body(
    slide: Any,
    slide_ir: dict[str, Any],
    idx: int,
    theme: dict[str, Any],
    ir_dir: Path,
    cache_dir: Path,
    box: tuple[float, float, float, float],
    table_header_fill: str | None = None,
    table_alt_fill: str | None = None,
) -> None:
    """Populate clean, unboxed plain academic content inside safe bounding box (x, y, w, h).
    Zero hand-drawn decorative rectangles, cards, pills, or timeline dots."""
    x, y, w, h = box
    layout = slide_ir.get("layout", "content")
    colors = theme["colors"]
    head_font = theme["typography"]["pptx_heading_font"]
    body_font = theme["typography"]["pptx_body_font"]

    if layout == "toc":
        items = slide_ir.get("toc_items", [])
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        for i, item in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(12)
            num = item.get("index") or f"{i + 1:02d}"
            rn = p.add_run()
            rn.text = f"{num}   "
            _set_text_style(rn, head_font, 17.5, colors["primary"], bold=True)
            rt = p.add_run()
            rt.text = _clean_md_inline(item.get("title", ""))
            _set_text_style(rt, head_font, 17.5, "#1A1A1A", bold=True)
            if item.get("desc"):
                sp = tf.add_paragraph()
                sp.space_after = Pt(8)
                rd = sp.add_run()
                rd.text = f"       {_clean_md_inline(item['desc'])}"
                _set_text_style(rd, body_font, 12.5, "#595959")

    elif layout == "content":
        cur_y = y
        if slide_ir.get("lead"):
            _add_textbox(slide, x, cur_y, w, 0.45, slide_ir["lead"], body_font, 15.0, "#1A1A1A", bold=True)
            cur_y += 0.50
        note_h = 0.54 if slide_ir.get("callout") else 0.0
        bl_h = max(1.2, (y + h) - cur_y - note_h - 0.08)
        tb = slide.shapes.add_textbox(Inches(x), Inches(cur_y), Inches(w), Inches(bl_h))
        _fill_plain_bullets(tb.text_frame, slide_ir.get("bullets", []), theme)
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _add_textbox(
                slide,
                x,
                y + h - note_h,
                w,
                note_h,
                f"{co.get('title', '要点')}：{co.get('text', '')}",
                body_font,
                12.5,
                colors["primary"],
            )

    elif layout == "two_column":
        gap = 0.44
        cw = (w - gap) / 2.0
        note_h = 0.50 if slide_ir.get("callout") else 0.0
        ch = h - note_h - (0.08 if note_h else 0.0)
        for col_i, side_key in enumerate(("left", "right")):
            blk = slide_ir.get(side_key) or {}
            cx = x + col_i * (cw + gap)
            cy = y
            if blk.get("title"):
                _add_textbox(slide, cx, cy, cw, 0.36, blk["title"], head_font, 15.5, colors["primary"], bold=True)
                cy += 0.42
            if blk.get("text"):
                _add_textbox(slide, cx, cy, cw, 0.62, blk["text"], body_font, 13.5, "#222222")
                cy += 0.65
            if blk.get("bullets"):
                tb = slide.shapes.add_textbox(Inches(cx), Inches(cy), Inches(cw), Inches(max(1.0, (y + ch) - cy)))
                _fill_plain_bullets(tb.text_frame, blk["bullets"], theme, base_size=13.5, sub_size=11.5)
            elif blk.get("code"):
                _add_textbox(slide, cx, cy, cw, max(1.0, (y + ch) - cy - 0.30), blk["code"], "Consolas", 11.0, "#1F2328")
                if blk.get("caption"):
                    _add_textbox(slide, cx, y + ch - 0.30, cw, 0.28, blk["caption"], body_font, 10.5, "#595959", align=PP_ALIGN.CENTER)
            elif blk.get("chart") or blk.get("image"):
                img_p = (
                    render_chart_png(blk["chart"], theme, cache_dir, f"s{idx+1}_{side_key}")
                    if blk.get("chart")
                    else resolve_slide_image(blk.get("image"), ir_dir)
                )
                if img_p:
                    cap_h = 0.28 if blk.get("caption") else 0.0
                    _add_picture_fit(slide, img_p, cx, cy, cw, max(1.0, (y + ch) - cy - cap_h - 0.08))
                    if blk.get("caption"):
                        _add_textbox(slide, cx, y + ch - 0.28, cw, 0.26, blk["caption"], body_font, 10.5, "#595959", align=PP_ALIGN.CENTER)
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _add_textbox(slide, x, y + h - note_h, w, note_h, f"{co.get('title', '注')}：{co.get('text', '')}", body_font, 12.5, colors["primary"])

    elif layout == "cards":
        cards = slide_ir.get("cards", [])
        n = max(1, min(len(cards), 4))
        gap = 0.34
        cw = (w - gap * (n - 1)) / n
        note_h = 0.50 if slide_ir.get("callout") else 0.0
        ch = h - note_h - (0.08 if note_h else 0.0)
        for i, c in enumerate(cards[:4]):
            cx = x + i * (cw + gap)
            cy = y
            num_txt = c.get("badge") or f"{i + 1:02d}"
            _add_textbox(slide, cx, cy, cw, 0.38, f"{num_txt}  {c.get('title', '')}", head_font, 15.0, colors["primary"], bold=True)
            cy += 0.42
            if c.get("metric"):
                _add_textbox(slide, cx, cy, cw, 0.38, c["metric"], head_font, 17.0, "#1A1A1A", bold=True)
                cy += 0.40
            if c.get("text"):
                _add_textbox(slide, cx, cy, cw, max(0.8, (y + ch) - cy), c["text"], body_font, 13.0, "#333333")
            elif c.get("bullets"):
                tb = slide.shapes.add_textbox(Inches(cx), Inches(cy), Inches(cw), Inches(max(0.8, (y + ch) - cy)))
                _fill_plain_bullets(tb.text_frame, c["bullets"], theme, base_size=12.5, sub_size=11.0)
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _add_textbox(slide, x, y + h - note_h, w, note_h, f"{co.get('title', '小结')}：{co.get('text', '')}", body_font, 12.5, colors["primary"])

    elif layout == "table":
        tbl_spec = slide_ir.get("table") or {}
        note_h = 0.50 if slide_ir.get("callout") else 0.0
        cur_y = y
        if tbl_spec.get("caption"):
            _add_textbox(slide, x, cur_y, w, 0.32, tbl_spec["caption"], body_font, 11.5, "#4A4A4A", align=PP_ALIGN.CENTER)
            cur_y += 0.36
        _add_native_table(
            slide,
            tbl_spec,
            (x, cur_y, w, max(1.5, (y + h) - cur_y - note_h - 0.12)),
            theme,
            header_fill_hex=table_header_fill,
            alt_fill_hex=table_alt_fill,
        )
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _add_textbox(slide, x, y + h - note_h, w, note_h, f"{co.get('title', '结论')}：{co.get('text', '')}", body_font, 12.5, colors["primary"])

    elif layout == "figure":
        fig = slide_ir.get("figure") or {}
        img_p = (
            render_chart_png(fig["chart"], theme, cache_dir, f"s{idx+1}_fig")
            if fig.get("chart")
            else resolve_slide_image(fig.get("path"), ir_dir)
        )
        takeaways = fig.get("takeaways", [])
        if takeaways:
            fig_w = w * 0.60
            side_x = x + fig_w + 0.32
            side_w = w - fig_w - 0.32
            if img_p:
                _add_picture_fit(slide, img_p, x, y, fig_w, h - 0.36)
            if fig.get("caption"):
                _add_textbox(slide, x, y + h - 0.32, fig_w, 0.30, fig["caption"], body_font, 10.5, "#595959", align=PP_ALIGN.CENTER)
            _add_textbox(slide, side_x, y + 0.04, side_w, 0.34, "分析要点", head_font, 15.0, colors["primary"], bold=True)
            tb = slide.shapes.add_textbox(Inches(side_x), Inches(y + 0.44), Inches(side_w), Inches(h - 0.54))
            _fill_plain_bullets(tb.text_frame, takeaways, theme, base_size=13.5, sub_size=11.5)
        else:
            if img_p:
                _add_picture_fit(slide, img_p, x, y, w, h - 0.36)
            if fig.get("caption"):
                _add_textbox(slide, x, y + h - 0.32, w, 0.30, fig["caption"], body_font, 11.0, "#595959", align=PP_ALIGN.CENTER)

    elif layout == "formula":
        fm = slide_ir.get("formula") or {}
        cur_y = y
        if fm.get("description"):
            _add_textbox(slide, x, cur_y, w, 0.36, fm["description"], body_font, 14.0, "#1A1A1A", bold=True)
            cur_y += 0.42
        eq_h = 1.20
        formula_png = _render_formula_png(fm.get("latex", ""), cache_dir)
        if formula_png and formula_png.exists():
            _add_picture_fit(slide, formula_png, x + 0.20, cur_y, w - 0.40, eq_h)
        else:
            _add_textbox(slide, x + 0.20, cur_y, w - 0.40, eq_h, fm.get("latex", ""), "Consolas", 14.0, "#1A1A1A", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        cur_y += eq_h + 0.18

        symbols = fm.get("symbols", [])
        if symbols:
            sym_bullets = [{"label": _pretty_math_unicode(s.get("symbol", "")), "text": s.get("meaning", "")} for s in symbols]
            tb = slide.shapes.add_textbox(Inches(x), Inches(cur_y), Inches(w), Inches(max(1.0, (y + h) - cur_y - 0.52)))
            _fill_plain_bullets(tb.text_frame, sym_bullets, theme, base_size=13.0, sub_size=11.5)
        if fm.get("note"):
            _add_textbox(slide, x, y + h - 0.48, w, 0.46, f"说明：{fm['note']}", body_font, 12.0, "#4A4A4A")

    elif layout == "timeline":
        steps = slide_ir.get("timeline", [])
        bullets = [
            {"label": f"{st.get('period', '')} · {st.get('title', '')}".strip(" ·"), "text": st.get("detail", "")}
            for st in steps
        ]
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        _fill_plain_bullets(tb.text_frame, bullets, theme, base_size=14.5, sub_size=12.5)

    elif layout == "references":
        refs = slide_ir.get("references", [])
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        for i, ref in enumerate(refs):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(6)
            p.line_spacing = 1.18
            cleaned = re.sub(r"^\s*\[\d+\]\s*", "", str(ref))
            r = p.add_run()
            r.text = f"[{i + 1}]  {_clean_md_inline(cleaned)}"
            _set_text_style(r, body_font, 12.5, "#222222")


def _add_speaker_notes(slide: Any, slide_ir: dict[str, Any]) -> None:
    lines: list[str] = []
    note_txt = slide_ir.get("speaker_notes") or slide_ir.get("notes")
    if note_txt:
        lines.append(note_txt)
    if slide_ir.get("formula") and slide_ir["formula"].get("latex"):
        lines.append(f"\n[LaTeX Formula]\n{slide_ir['formula']['latex']}")
    qa = slide_ir.get("qa_predictions", [])
    if qa:
        lines.append("\n[Defense Q&A Predictions]")
        for i, item in enumerate(qa, start=1):
            lines.append(f"Q{i}: {item.get('q', '')}\nA{i}: {item.get('a', '')}")
    if lines:
        tf = slide.notes_slide.notes_text_frame
        if tf is not None:
            tf.text = "\n".join(lines).strip()


# ---------------------------------------------------------------------------
# Mode 1: Real Master-Layout-Driven .pptx Reuse (THU / SJTU / BYOT)
# ---------------------------------------------------------------------------

def _split_title_and_body_placeholders(slide: Any) -> tuple[Any | None, list[Any]]:
    """Identify the slide's title placeholder (including custom templates that use a top BODY
    placeholder for the header title, e.g. SJTU `标题和内容`) and return (title_ph, body_phs)."""
    content_phs: list[Any] = []
    explicit_title = None
    for ph in slide.placeholders:
        pht = str(ph.placeholder_format.type)
        if any(k in pht for k in ("DATE", "FOOTER", "SLIDE_NUMBER")):
            continue
        if "TITLE" in pht and "SUBTITLE" not in pht and explicit_title is None:
            explicit_title = ph
        else:
            content_phs.append(ph)

    content_phs.sort(key=lambda p: (p.top, p.left))

    if explicit_title is not None:
        return explicit_title, content_phs

    # Custom master layouts (e.g. SJTU L[5]/L[6]) put header title in a top BODY placeholder (top < 1.15 in)
    if content_phs and (content_phs[0].top / 914400.0) < 1.15 and (content_phs[0].height / 914400.0) < 1.35:
        return content_phs[0], content_phs[1:]

    return None, content_phs


def _render_slide_master_layout(
    prs: Presentation,
    slide_ir: dict[str, Any],
    idx: int,
    meta: dict[str, Any],
    theme: dict[str, Any],
    ir_dir: Path,
    cache_dir: Path,
    orig_cover_slide: Any | None = None,
) -> Any:
    layout_map = theme.get("pptx", {}).get("layout_map") or {}
    n_layouts = len(prs.slide_layouts)

    def pick(role: str) -> Any:
        li = layout_map.get(role)
        if li is not None and 0 <= li < n_layouts:
            return prs.slide_layouts[li]
        return prs.slide_layouts[min(1, n_layouts - 1)]

    role = slide_ir.get("layout", "content")
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0

    # 1. Cover & Closing
    if role in ("cover", "closing"):
        if role == "cover" and orig_cover_slide is not None:
            # Preserve slide-level logos/decorations authored directly on Slide 1 (e.g. SJTU white logo & motto)
            slide = _clone_slide(prs, orig_cover_slide)
        else:
            use_role = "closing" if (role == "closing" and "closing" in layout_map) else "cover"
            slide = prs.slides.add_slide(pick(use_role))
        title_ph, bodies = _split_title_and_body_placeholders(slide)
        used: set[int] = set()

        if role == "cover":
            if title_ph is None and not bodies and orig_cover_slide is not None:
                # Cloned cover authored with free textboxes rather than SlideLayout placeholders (e.g. MUC/AHU/SNNU)
                _fill_cloned_cover(slide, slide_ir, meta, 1)
                return slide
            title_txt = slide_ir.get("title") or meta.get("title", "")
            author_line = meta.get("author", "") + (f"（指导教师：{meta['advisor']}）" if meta.get("advisor") else "")
            meta_line = " · ".join(p for p in [meta.get("affiliation", ""), meta.get("date", "")] if p)
            sub_line = slide_ir.get("subtitle") or meta.get("subtitle", "")
            if title_ph is not None:
                if orig_cover_slide is not None:
                    box_w_pt = (title_ph.width / 914400.0) * 72.0
                    _replace_text_preserve_style(title_ph, title_txt, fit_width_pt=box_w_pt * 1.6)
                else:
                    title_ph.text = title_txt
                used.add(title_ph.placeholder_format.idx)
            if len(bodies) >= 2:
                # Two-slot cover (e.g. SJTU 1_封面: BODY 11 = presenter, BODY 12 = date/venue)
                p0_txt = f"{sub_line}  ·  {meta.get('author', '')}" if sub_line else author_line
                p1_txt = meta_line or meta.get("date", "")
                if orig_cover_slide is not None:
                    _replace_text_preserve_style(bodies[0], p0_txt, fit_width_pt=(bodies[0].width / 914400.0) * 72.0)
                    _replace_text_preserve_style(bodies[1], p1_txt, fit_width_pt=(bodies[1].width / 914400.0) * 72.0)
                else:
                    bodies[0].text = p0_txt
                    bodies[1].text = p1_txt
                used.add(bodies[0].placeholder_format.idx)
                used.add(bodies[1].placeholder_format.idx)
            elif len(bodies) == 1:
                bodies[0].text = "\n".join(p for p in [sub_line, author_line, meta_line] if p)
                used.add(bodies[0].placeholder_format.idx)
        else:
            contact = slide_ir.get("contact") or {}
            c_title = slide_ir.get("title") or "感谢各位老师聆听"
            c_sub = slide_ir.get("subtitle") or contact.get("thanks_text") or "敬请批评指正"
            c_meta = "  |  ".join(p for p in [meta.get("author", ""), contact.get("email", ""), contact.get("github", "")] if p)
            if title_ph is not None:
                title_ph.text = c_title
                used.add(title_ph.placeholder_format.idx)
                if bodies:
                    bodies[0].text = "\n".join(p for p in [c_sub, c_meta] if p)
                    used.add(bodies[0].placeholder_format.idx)
            elif bodies:
                # Single-placeholder dedicated closing layout (e.g. SJTU L[10] 封底)
                bodies[0].text = "\n".join(p for p in [c_title, c_sub] if p)
                used.add(bodies[0].placeholder_format.idx)

        _remove_unused_placeholders(slide, used)
        return slide

    # 2. TOC
    if role == "toc" and "toc" in layout_map:
        slide = prs.slides.add_slide(pick("toc"))
        title_ph, bodies = _split_title_and_body_placeholders(slide)
        used = set()
        if title_ph is not None:
            title_ph.text = slide_ir.get("title") or "目录"
            used.add(title_ph.placeholder_format.idx)
        if bodies:
            toc_items = [
                {"label": it.get("index", ""), "text": it.get("title", ""), "sub": [it["desc"]] if it.get("desc") else []}
                for it in slide_ir.get("toc_items", [])
            ]
            _fill_native_placeholder(bodies[0].text_frame, toc_items)
            used.add(bodies[0].placeholder_format.idx)
        _remove_unused_placeholders(slide, used)
        return slide

    # 3. Section divider
    if role == "section":
        slide = prs.slides.add_slide(pick("section"))
        title_ph, bodies = _split_title_and_body_placeholders(slide)
        used = set()
        if title_ph is not None:
            title_ph.text = slide_ir.get("title", "")
            used.add(title_ph.placeholder_format.idx)
        if bodies and slide_ir.get("subtitle"):
            bodies[0].text = slide_ir["subtitle"]
            used.add(bodies[0].placeholder_format.idx)
        _remove_unused_placeholders(slide, used)
        return slide

    # 4. Content / Cards / Timeline / References -> native content placeholder
    if role in ("content", "cards", "timeline", "references"):
        slide = prs.slides.add_slide(pick("content"))
        title_ph, bodies = _split_title_and_body_placeholders(slide)
        used = set()
        if title_ph is not None:
            title_ph.text = slide_ir.get("title", "")
            used.add(title_ph.placeholder_format.idx)
        if bodies:
            body_ph = bodies[0]
            if role == "content":
                _fill_native_placeholder(
                    body_ph.text_frame,
                    slide_ir.get("bullets", []),
                    lead=slide_ir.get("lead"),
                    callout=slide_ir.get("callout"),
                )
            elif role == "cards":
                items = []
                for i, c in enumerate(slide_ir.get("cards", []), start=1):
                    metric = f"（{c['metric']}）" if c.get("metric") else ""
                    subs = []
                    if c.get("text"):
                        subs.append(c["text"])
                    for b in c.get("bullets", []):
                        subs.append(normalize_bullet(b)["text"])
                    items.append({"label": f"{i:02d} {c.get('title', '')}", "text": metric or (subs.pop(0) if subs else ""), "sub": subs})
                _fill_native_placeholder(body_ph.text_frame, items, callout=slide_ir.get("callout"))
            elif role == "timeline":
                items = [
                    {"label": f"{st.get('period', '')} · {st.get('title', '')}".strip(" ·"), "text": st.get("detail", "")}
                    for st in slide_ir.get("timeline", [])
                ]
                _fill_native_placeholder(body_ph.text_frame, items)
            elif role == "references":
                items = [re.sub(r"^\s*\[\d+\]\s*", "", str(r)) for r in slide_ir.get("references", [])]
                _fill_native_placeholder(body_ph.text_frame, [f"[{i}] {t}" for i, t in enumerate(items, start=1)])
            used.add(body_ph.placeholder_format.idx)
        _remove_unused_placeholders(slide, used)
        return slide

    # 5. Two-column -> native `比较` or `两栏内容` when layout actually has >=2 body/object slots
    if role == "two_column":
        left_blk = slide_ir.get("left") or {}
        right_blk = slide_ir.get("right") or {}
        use_comparison = "comparison" in layout_map and bool(left_blk.get("title") or right_blk.get("title"))
        cand_layout = pick("comparison" if use_comparison else "two_column")
        cand_objects = [p for p in cand_layout.placeholders if "OBJECT" in str(p.placeholder_format.type)]
        cand_bodies = [p for p in cand_layout.placeholders if "BODY" in str(p.placeholder_format.type)]
        if len(cand_objects) >= 2 or (not use_comparison and len(cand_objects) + len(cand_bodies) >= 2):
            slide = prs.slides.add_slide(cand_layout)
            title_ph, rest = _split_title_and_body_placeholders(slide)
            used = set()
            if title_ph is not None:
                title_ph.text = slide_ir.get("title", "")
                used.add(title_ph.placeholder_format.idx)
            bodies_h = sorted([p for p in rest if "BODY" in str(p.placeholder_format.type)], key=lambda p: p.left)
            objects = sorted([p for p in rest if "OBJECT" in str(p.placeholder_format.type)], key=lambda p: p.left)
            col_slots = objects if len(objects) >= 2 else sorted(rest, key=lambda p: p.left)
            if len(col_slots) >= 2:
                has_comp_headers = use_comparison and len(objects) >= 2 and len(bodies_h) >= 2
                for col_i, blk in enumerate((left_blk, right_blk)):
                    if has_comp_headers:
                        bodies_h[col_i].text = blk.get("title", "")
                        used.add(bodies_h[col_i].placeholder_format.idx)
                    obj_ph = col_slots[col_i]
                    if blk.get("chart") or blk.get("image"):
                        img_p = (
                            render_chart_png(blk["chart"], theme, cache_dir, f"s{idx+1}_col{col_i}")
                            if blk.get("chart")
                            else resolve_slide_image(blk.get("image"), ir_dir)
                        )
                        if img_p:
                            _add_picture_fit(
                                slide,
                                img_p,
                                obj_ph.left / 914400.0,
                                obj_ph.top / 914400.0,
                                obj_ph.width / 914400.0,
                                obj_ph.height / 914400.0,
                            )
                            _remove_shape(obj_ph)
                            continue
                    items: list[Any] = []
                    if not has_comp_headers and blk.get("title"):
                        items.append({"label": blk["title"], "text": ""})
                    if blk.get("text"):
                        items.append(blk["text"])
                    items.extend(blk.get("bullets", []))
                    if blk.get("code"):
                        items.append(blk["code"])
                    _fill_native_placeholder(obj_ph.text_frame, items)
                    used.add(obj_ph.placeholder_format.idx)
                _remove_unused_placeholders(slide, used)
                return slide
            # Safety net: never leave an orphan half-built slide if placeholder types didn't split cleanly
            _populate_plain_body(slide, slide_ir, idx, theme, ir_dir, cache_dir, (0.64, 1.38, w_in - 1.28, h_in - 2.08))
            _remove_unused_placeholders(slide, used)
            return slide

    # 6. Figure -> native `两栏内容` when layout has 2 body/object slots
    if role == "figure":
        fig = slide_ir.get("figure") or {}
        takeaways = fig.get("takeaways", [])
        img_p = (
            render_chart_png(fig["chart"], theme, cache_dir, f"s{idx+1}_fig")
            if fig.get("chart")
            else resolve_slide_image(fig.get("path"), ir_dir)
        )
        if takeaways and "two_column" in layout_map:
            cand_layout = pick("two_column")
            cand_slots = [p for p in cand_layout.placeholders if any(k in str(p.placeholder_format.type) for k in ("BODY", "OBJECT", "PICTURE"))]
            if len(cand_slots) >= 2:
                slide = prs.slides.add_slide(cand_layout)
                title_ph, rest = _split_title_and_body_placeholders(slide)
                used = set()
                if title_ph is not None:
                    title_ph.text = slide_ir.get("title", "")
                    used.add(title_ph.placeholder_format.idx)
                rest.sort(key=lambda p: p.left)
                if len(rest) >= 2:
                    left_ph, right_ph = rest[0], rest[1]
                    if img_p:
                        _add_picture_fit(
                            slide,
                            img_p,
                            left_ph.left / 914400.0,
                            left_ph.top / 914400.0,
                            left_ph.width / 914400.0,
                            left_ph.height / 914400.0,
                        )
                        _remove_shape(left_ph)
                    _fill_native_placeholder(right_ph.text_frame, takeaways, lead="分析要点")
                    used.add(right_ph.placeholder_format.idx)
                    _remove_unused_placeholders(slide, used)
                    return slide
                _populate_plain_body(slide, slide_ir, idx, theme, ir_dir, cache_dir, (0.64, 1.38, w_in - 1.28, h_in - 2.08))
                _remove_unused_placeholders(slide, used)
                return slide

    # 7. Table / Formula / Two-column-on-single-canvas / Fallback -> native title_only or content layout bounds
    target_role = "title_only" if "title_only" in layout_map else "content"
    slide = prs.slides.add_slide(pick(target_role))
    title_ph, bodies = _split_title_and_body_placeholders(slide)
    used = set()
    body_box = (0.64, 1.38, w_in - 1.28, h_in - 2.08)
    if title_ph is not None:
        title_ph.text = slide_ir.get("title", "")
        used.add(title_ph.placeholder_format.idx)
        t_bottom = (title_ph.top + title_ph.height) / 914400.0
        body_box = (0.64, max(1.30, t_bottom + 0.32), w_in - 1.28, max(3.6, h_in - max(1.30, t_bottom + 0.32) - 0.72))
    if bodies:
        b0 = bodies[0]
        body_box = (
            b0.left / 914400.0,
            max(1.30, b0.top / 914400.0),
            b0.width / 914400.0,
            min(h_in - 1.95, b0.height / 914400.0),
        )
        for b in bodies:
            _remove_shape(b)
    _remove_unused_placeholders(slide, used)
    _populate_plain_body(slide, slide_ir, idx, theme, ir_dir, cache_dir, body_box)
    return slide


# ---------------------------------------------------------------------------
# Mode 2: Generalized Prototype-Slide OOXML Cloning
# Works on USTC, PKU, ZJU, FDU, AND any dynamically discovered university .pptx
# ---------------------------------------------------------------------------

def _clone_slide(prs: Presentation, src_slide: Any) -> Any:
    """Deep-clone a slide within the same Presentation preserving 100% of XML shapes,
    groups, images, tables, backgrounds, and run formatting."""
    dst_slide = prs.slides.add_slide(src_slide.slide_layout)

    dst_sp_tree = dst_slide.shapes._spTree
    for child in list(dst_sp_tree):
        tag = child.tag.split("}")[-1]
        if tag not in ("nvGrpSpPr", "grpSpPr"):
            dst_sp_tree.remove(child)

    rid_map: dict[str, str] = {}
    for rel in src_slide.part.rels.values():
        if any(skip in rel.reltype for skip in ("slideLayout", "notesSlide", "comments")):
            continue
        if rel.is_external:
            new_rid = dst_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            new_rid = dst_slide.part.relate_to(rel.target_part, rel.reltype)
        rid_map[rel.rId] = new_rid

    def _remap_rids(elem: etree._Element) -> None:
        for node in elem.iter():
            for attr_name in list(node.attrib.keys()):
                if attr_name.startswith(f"{{{R_NS}}}"):
                    val = node.attrib[attr_name]
                    if val in rid_map:
                        node.attrib[attr_name] = rid_map[val]

    src_bg = src_slide._element.cSld.find(qn("p:bg"))
    if src_bg is not None:
        old_bg = dst_slide._element.cSld.find(qn("p:bg"))
        if old_bg is not None:
            dst_slide._element.cSld.remove(old_bg)
        new_bg = copy.deepcopy(src_bg)
        _remap_rids(new_bg)
        dst_slide._element.cSld.insert(0, new_bg)

    for child in src_slide.shapes._spTree:
        tag = child.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue
        new_el = copy.deepcopy(child)
        _remap_rids(new_el)
        dst_sp_tree.append(new_el)

    return dst_slide


def _iter_all_shapes(shapes: Any) -> list[Any]:
    out: list[Any] = []
    for sh in shapes:
        out.append(sh)
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                out.extend(_iter_all_shapes(sh.shapes))
            except Exception:
                pass
    return out


def _get_shape_font_sz(shape: Any) -> int:
    if not shape.has_text_frame:
        return 0
    for rPr in shape.text_frame._txBody.iter(qn("a:rPr")):
        if "sz" in rPr.attrib:
            try:
                return int(rPr.attrib["sz"])
            except ValueError:
                pass
    return 1800


def _replace_text_preserve_style(
    shape: Any,
    lines: str | list[str],
    fit_width_pt: float | None = None,
) -> None:
    """Replace a shape's text while keeping the template's exact <a:pPr> and <a:rPr> XML."""
    if not shape.has_text_frame:
        return
    txBody = shape.text_frame._txBody
    existing_ps = txBody.findall(qn("a:p"))
    if not existing_ps:
        shape.text_frame.text = lines if isinstance(lines, str) else "\n".join(lines)
        return

    def _extract_style(p_el: etree._Element) -> tuple[etree._Element | None, etree._Element | None]:
        pPr = p_el.find(qn("a:pPr"))
        rPr = None
        for r in p_el.findall(qn("a:r")):
            cand = r.find(qn("a:rPr"))
            if cand is not None:
                rPr = cand
                break
        if rPr is None:
            endPr = p_el.find(qn("a:endParaRPr"))
            if endPr is not None:
                rPr = etree.Element(qn("a:rPr"), attrib=dict(endPr.attrib))
                for child in endPr:
                    rPr.append(copy.deepcopy(child))
        return (copy.deepcopy(pPr) if pPr is not None else None, copy.deepcopy(rPr) if rPr is not None else None)

    style0 = _extract_style(existing_ps[0])
    style1 = _extract_style(existing_ps[1]) if len(existing_ps) > 1 else style0

    for p_el in existing_ps:
        txBody.remove(p_el)

    line_list = lines.splitlines() if isinstance(lines, str) else list(lines)
    if not line_list:
        line_list = [""]

    for i, line in enumerate(line_list):
        clean_line = _clean_md_inline(line)
        pPr_tpl, rPr_tpl = style0 if i == 0 else style1
        p_el = etree.SubElement(txBody, qn("a:p"))
        if pPr_tpl is not None:
            p_el.append(copy.deepcopy(pPr_tpl))
        r_el = etree.SubElement(p_el, qn("a:r"))
        if rPr_tpl is not None:
            rPr_copy = copy.deepcopy(rPr_tpl)
            if i == 0 and fit_width_pt and "sz" in rPr_copy.attrib:
                try:
                    orig_sz = int(rPr_copy.attrib["sz"])
                    ems = sum(1.05 if ord(ch) > 127 else 0.62 for ch in clean_line)
                    if ems > 1 and orig_sz >= 2400:
                        needed_pt = ems * (orig_sz / 100.0)
                        if needed_pt > fit_width_pt * 0.90:
                            scaled = int((fit_width_pt * 0.88 / ems) * 100)
                            rPr_copy.attrib["sz"] = str(max(2000, min(orig_sz, scaled)))
                except ValueError:
                    pass
            r_el.append(rPr_copy)
        t_el = etree.SubElement(r_el, qn("a:t"))
        t_el.text = clean_line


def _is_vertical_brand_label(sh: Any) -> bool:
    """Detect vertical sidebar school labels like PKU's narrow 'Peking University' box."""
    w = sh.width / 914400.0
    h = sh.height / 914400.0
    return w < 0.95 and h > 2.4


def _is_slide_number_shape(sh: Any) -> bool:
    txt = sh.text_frame.text.strip() if sh.has_text_frame else ""
    if "编号" in sh.name or "Slide Number" in sh.name:
        return True
    if re.fullmatch(r"\d+\s*/\s*\d+", txt):
        return True
    if re.fullmatch(r"\d{1,2}", txt) and (sh.top / 914400.0) > 6.2:
        return True
    return False


def _update_cloned_nav_and_page(slide: Any, page_idx: int, total: int, sections: list[str], sec_counter: int) -> None:
    nav_labels = ("导航一", "导航二", "导航三", "导航四", "导航五")
    for sh in _iter_all_shapes(slide.shapes):
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if txt in nav_labels:
            nav_i = nav_labels.index(txt)
            label = sections[nav_i] if nav_i < len(sections) else ""
            if len(label) > 7:
                label = label[:7]
            _replace_text_preserve_style(sh, label)
        elif sh.name == "TextBox 59" or re.fullmatch(r"\d+\s*/\s*\d+", txt):
            _replace_text_preserve_style(sh, f"{page_idx + 1} / {total}")
        elif _is_slide_number_shape(sh):
            _replace_text_preserve_style(sh, str(page_idx + 1))
        elif re.fullmatch(r"0[1-9]", txt) and (sh.top / 914400.0) < 1.1 and (sh.left / 914400.0) < 2.2:
            _replace_text_preserve_style(sh, f"{max(1, sec_counter):02d}")


def _fill_cloned_cover(slide: Any, slide_ir: dict[str, Any], meta: dict[str, Any], total: int) -> None:
    title = slide_ir.get("title") or meta.get("title", "")
    subtitle = slide_ir.get("subtitle") or meta.get("subtitle", "")
    author = meta.get("author", "")
    advisor = meta.get("advisor", "")
    affiliation = meta.get("affiliation", "")
    date = meta.get("date", "")

    candidates: list[Any] = []
    title_done = False
    sub_done = False
    author_done = False
    advisor_done = False
    date_done = False

    for sh in _iter_all_shapes(slide.shapes):
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if not txt:
            continue
        if _is_vertical_brand_label(sh) or "designed by" in txt.lower():
            continue
        if _is_slide_number_shape(sh):
            _replace_text_preserve_style(sh, "1")
            continue

        box_w_pt = (sh.width / 914400.0) * 72.0

        # Multi-line combined info box (e.g. PKU cover: 汇报人 + 院系 + 导师 + 日期)
        if "汇报人" in txt and ("院系" in txt or "导师" in txt or "\n" in txt):
            lines = [f"汇报人：{author}"]
            if affiliation:
                lines.append(f"院系：{affiliation}")
            if advisor:
                lines.append(f"导师：{advisor}")
            if date:
                lines.append("")
                lines.append(date)
            _replace_text_preserve_style(sh, lines)
            author_done = advisor_done = date_done = True
            continue

        if "主标题" in txt or sh.name == "文本框 11" or txt.strip().lower() in ("title", "presentation title", "click to add title"):
            _replace_text_preserve_style(sh, title, fit_width_pt=box_w_pt)
            title_done = True
            continue
        if "副标题" in txt or txt.strip().lower() in ("subtitle", "sub-title", "click to add subtitle") or (sh.name == "文本框 3" and "副标题" in txt):
            sub_str = f"{subtitle}  ·  指导教师：{advisor}" if (advisor and subtitle and not advisor_done) else subtitle
            _replace_text_preserve_style(sh, sub_str, fit_width_pt=box_w_pt)
            sub_done = True
            continue
        if "汇报人" in txt:
            # If the template has no separate advisor/date box (e.g. FDU Slide 1), include date concisely
            _replace_text_preserve_style(sh, f"汇报人：{author}" if author else "")
            author_done = True
            continue
        if not title_done and (
            (re.fullmatch(r"[xX×_—\-·\s]{4,}", txt) and _get_shape_font_sz(sh) >= 2600)
            or (
                re.search(r"xxx", txt, re.IGNORECASE)
                and (_get_shape_font_sz(sh) >= 2600 or re.search(r"设计|研究|实现|题目|标题|论文|汇报|报告|模板", txt))
                and not re.search(r"汇报人|答辩人|姓名|导师|指导教师|学号|学院|班级|专业", txt)
            )
        ):
            if (sh.width / 914400.0) < 9.5 and len(title) > 12:
                target_w = Inches(10.8)
                delta = target_w - sh.width
                sh.left = max(Inches(0.6), int(sh.left - delta / 2))
                sh.width = target_w
                box_w_pt = 10.8 * 72.0
            _replace_text_preserve_style(sh, title, fit_width_pt=box_w_pt)
            title_done = True
            continue
        if re.search(r"xxx|姓名|作者|学号|your\s+name", txt, re.IGNORECASE):
            if not author_done:
                info = "  ·  ".join(p for p in [author, affiliation, date] if p)
                _replace_text_preserve_style(sh, info, fit_width_pt=box_w_pt)
                author_done = date_done = True
            elif not advisor_done:
                _replace_text_preserve_style(sh, f"指导教师：{advisor}" if advisor else (affiliation if affiliation else ""), fit_width_pt=box_w_pt)
                advisor_done = True
            elif not date_done:
                _replace_text_preserve_style(sh, date, fit_width_pt=box_w_pt)
                date_done = True
            else:
                _replace_text_preserve_style(sh, "")
            continue
        if "指导教师" in txt or "导师" in txt:
            _replace_text_preserve_style(sh, f"指导教师：{advisor}" if advisor else affiliation)
            advisor_done = True
            continue
        if ("年" in txt and "月" in txt) or "时间" in txt or re.search(r"202[0-9xX]", txt):
            _replace_text_preserve_style(sh, f"时间：{date}" if "时间" in txt else date)
            date_done = True
            continue

        candidates.append(sh)

    # Generic fallback for remaining cover title / subtitle boxes (PKU, ZJU, FDU, or any BYOT school!)
    candidates.sort(key=lambda s: (-_get_shape_font_sz(s), s.top))
    for sh in candidates:
        box_w_pt = (sh.width / 914400.0) * 72.0
        if not title_done:
            # Widen if a template title box was narrower than 11 in on a 13.33 in slide
            if (sh.width / 914400.0) < 10.8 and len(title) > 14:
                target_w = Inches(11.2)
                delta = target_w - sh.width
                sh.left = max(Inches(0.6), int(sh.left - delta / 2))
                sh.width = target_w
                box_w_pt = 11.2 * 72.0
            _replace_text_preserve_style(sh, title, fit_width_pt=box_w_pt)
            title_done = True
        elif not sub_done:
            _replace_text_preserve_style(sh, subtitle, fit_width_pt=box_w_pt)
            sub_done = True


def _fill_cloned_toc(slide: Any, slide_ir: dict[str, Any]) -> None:
    items = slide_ir.get("toc_items", [])
    all_shapes = _iter_all_shapes(slide.shapes)
    all_text = " ".join(s.text_frame.text for s in all_shapes if s.has_text_frame)

    # Case A: USTC-style PART 1..5 + 章节一..五
    if "章节一" in all_text or "PART 1" in all_text:
        slot_markers = ("章节一", "章节二", "章节三", "章节四", "章节五")
        part_markers = ("PART 1", "PART 2", "PART 3", "PART 4", "PART 5")
        for sh in list(slide.shapes):
            joined = " ".join(s.text_frame.text.strip() for s in _iter_all_shapes([sh]) if s.has_text_frame)
            matched_slot = None
            for si, (sm, pm) in enumerate(zip(slot_markers, part_markers)):
                if sm in joined or pm in joined:
                    matched_slot = si
                    break
            if matched_slot is not None and matched_slot >= len(items):
                _remove_shape(sh)
                continue
            for sub in _iter_all_shapes([sh]):
                if not sub.has_text_frame:
                    continue
                t = sub.text_frame.text.strip()
                for si, sm in enumerate(slot_markers):
                    if sm in t and si < len(items):
                        _replace_text_preserve_style(sub, items[si].get("title", ""))
        return

    # Case B: Generic TOC slide (e.g. ZJU Slide 2, FDU Slide 2, or any BYOT university TOC!)
    desc_boxes: list[Any] = []
    item_boxes: list[Any] = []
    for sh in all_shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if not t:
            continue
        compact = re.sub(r"\s+", "", t).lower()
        if compact in ("目录", "contents", "outline", "content") or re.fullmatch(r"0?[1-9]", compact):
            continue
        if _is_slide_number_shape(sh) or _is_vertical_brand_label(sh):
            continue
        if any(k in t for k in ("点击此处添加", "单击此处添加", "click to add", "在此输入")):
            desc_boxes.append(sh)
        else:
            item_boxes.append(sh)

    # Sort by visual Y position (using parent top if nested inside a group)
    item_boxes.sort(key=lambda s: (s.top, s.left))
    desc_boxes.sort(key=lambda s: (s.top, s.left))

    # For grouped items like ZJU where each group has top at different slide Y but child top is identical,
    # iterate top-level shapes sorted by top to get true visual ordering!
    ordered_items: list[Any] = []
    for top_sh in sorted(slide.shapes, key=lambda s: (s.top, s.left)):
        for sub in _iter_all_shapes([top_sh]):
            if sub in item_boxes and sub not in ordered_items:
                ordered_items.append(sub)

    for i, sh in enumerate(ordered_items):
        if i < len(items):
            _replace_text_preserve_style(sh, items[i].get("title", ""))
        else:
            _replace_text_preserve_style(sh, "")

    for i, sh in enumerate(desc_boxes):
        if i < len(items):
            _replace_text_preserve_style(sh, items[i].get("desc", ""))
        else:
            _replace_text_preserve_style(sh, "")


def _fill_cloned_section(slide: Any, slide_ir: dict[str, Any], sec_counter: int) -> None:
    title = slide_ir.get("title", "")
    for sh in _iter_all_shapes(slide.shapes):
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if not txt or _is_vertical_brand_label(sh) or _is_slide_number_shape(sh):
            continue
        if txt.upper().startswith("PART"):
            _replace_text_preserve_style(sh, f"PART {sec_counter}")
        elif re.fullmatch(r"0?[1-9]", txt):
            _replace_text_preserve_style(sh, f"{sec_counter:02d}")
        else:
            # Widen narrow section title boxes (e.g. FDU Slide 3 `w=2.76 in`) cleanly centered
            if (sh.width / 914400.0) < 6.0 and len(title) > 6:
                target_w = Inches(8.8)
                delta = target_w - sh.width
                sh.left = max(Inches(1.2), int(sh.left - delta / 2))
                sh.width = target_w
            _replace_text_preserve_style(sh, title, fit_width_pt=(sh.width / 914400.0) * 72.0)


def _fill_cloned_closing(slide: Any, slide_ir: dict[str, Any], meta: dict[str, Any], total: int) -> None:
    contact = slide_ir.get("contact") or {}
    c_title = slide_ir.get("title") or "感谢各位老师聆听"
    c_sub = slide_ir.get("subtitle") or contact.get("thanks_text") or "敬请批评指正"
    author = meta.get("author", "")
    advisor = meta.get("advisor", "")
    date = meta.get("date", "")
    c_right = "  |  ".join(p for p in [contact.get("email", ""), date] if p) or date

    all_t = [s for s in _iter_all_shapes(slide.shapes) if s.has_text_frame and s.text_frame.text.strip()]
    has_separate_sub = any("指正" in s.text_frame.text and "感谢" not in s.text_frame.text for s in all_t)
    title_done = False
    remaining: list[Any] = []

    for sh in all_t:
        txt = sh.text_frame.text.strip()
        if _is_vertical_brand_label(sh) or "designed by" in txt.lower():
            continue
        if _is_slide_number_shape(sh):
            _replace_text_preserve_style(sh, str(total))
            continue
        if "感谢" in txt or "谢谢" in txt or "指正" in txt or "thank" in txt.lower() or sh.name in ("文本框 11", "标题 1"):
            if "指正" in txt and "感谢" not in txt and has_separate_sub:
                _replace_text_preserve_style(sh, c_sub)
            elif has_separate_sub:
                _replace_text_preserve_style(sh, c_title, fit_width_pt=(sh.width / 914400.0) * 72.0)
                title_done = True
            else:
                _replace_text_preserve_style(sh, [c_title, c_sub])
                title_done = True
        elif "汇报人" in txt:
            _replace_text_preserve_style(sh, f"汇报人：{author}" if author else "")
        elif re.search(r"xxx|姓名|作者|学号|your\s+name", txt, re.IGNORECASE):
            info = "  ·  ".join(p for p in [author, c_right] if p)
            _replace_text_preserve_style(sh, info)
        elif "指导教师" in txt or "导师" in txt:
            _replace_text_preserve_style(sh, f"指导教师：{advisor}" if advisor else c_right)
        elif "时间" in txt or ("年" in txt and "月" in txt):
            _replace_text_preserve_style(sh, f"时间：{date}" if "时间" in txt else c_right)
        elif len(txt) > 1:
            remaining.append(sh)

    # Fallback for generic closing slides reusing cover-like layouts (e.g. Tongji S5)
    if not title_done and remaining:
        remaining.sort(key=lambda s: (-_get_shape_font_sz(s), s.top))
        top_box = remaining[0]
        _replace_text_preserve_style(top_box, [c_title, c_sub], fit_width_pt=(top_box.width / 914400.0) * 72.0)


def _prepare_cloned_content_chrome(
    slide: Any,
    title: str,
    idx: int,
    total: int,
    sec_counter: int,
    sections: list[str],
    theme: dict[str, Any],
    w_in: float,
    h_in: float,
) -> tuple[float, float, float, float]:
    """Strip sample content from ANY cloned university content prototype slide while keeping
    100% of its real chrome (background, header bar, nav tabs, left sidebar, logos, footer),
    populate the slide title in-place, and return the safe body bounding box (x, y, w, h)."""
    nav_markers = ("导航一", "导航二", "导航三", "导航四", "导航五")
    has_ustc_nav = any(
        sh.shape_type == MSO_SHAPE_TYPE.GROUP
        and (sh.top / 914400.0) < 1.6
        and (sh.height / 914400.0) < 1.6
        and any(
            s.has_text_frame and s.text_frame.text.strip() in nav_markers
            for s in _iter_all_shapes([sh])
        )
        for sh in slide.shapes
    )
    _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)

    left_sidebar_right = 0.0
    top_right_logo_left = w_in - 0.65
    top_decor_bottom = 0.0
    bottom_decor_top = h_in - 0.85
    title_shape = None

    for sh in list(slide.shapes):
        l_in = sh.left / 914400.0
        t_in = sh.top / 914400.0
        sw_in = sh.width / 914400.0
        sh_in = sh.height / 914400.0
        txt = sh.text_frame.text.strip() if sh.has_text_frame else ""

        # Track left vertical sidebar chrome (e.g. FDU Slide 4 left blue-gray bar)
        if l_in < 0.25 and 0.6 < sw_in < 2.4 and sh_in > 5.5:
            left_sidebar_right = max(left_sidebar_right, l_in + sw_in)
            continue

        # Always preserve full-slide background photos
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sw_in > 10.0 and sh_in > 5.8:
            continue

        # Always preserve USTC header nav / bottom wave groups (strictly in top/bottom chrome zones),
        # header logos, bottom watermarks/bars, and slide numbers
        if _is_slide_number_shape(sh):
            continue
        if sh.name == "组合 5" and has_ustc_nav and t_in < 1.6 and sh_in < 1.6:
            continue
        if sh.name == "组合 4" and t_in > 5.5 and sh_in < 1.8:
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and (t_in < 1.0 or t_in > 5.5):
            if t_in < 1.0 and l_in > w_in * 0.55:
                top_right_logo_left = min(top_right_logo_left, l_in)
            if t_in < 1.0 and sh_in < 2.2:
                top_decor_bottom = max(top_decor_bottom, t_in + sh_in)
            elif t_in > 5.5 and sw_in < 8.0:
                bottom_decor_top = min(bottom_decor_top, t_in)
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and not txt and (t_in < 1.1 or t_in > 6.4 or (sw_in > 10.0 and sh_in > 4.5)):
            # Preserve header bars, bottom accent bars, and empty border frames (e.g. ZJU 矩形 9)
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP and t_in < 1.0 and sh_in < 1.1:
            # Preserve top header bar groups (e.g. ZJU 组合 5, SCAU 组合 41),
            # but capture/clear any embedded template title placeholders inside the group!
            grp_texts = [
                sub for sub in _iter_all_shapes([sh])[1:]
                if sub.has_text_frame and sub.text_frame.text.strip()
            ]
            ph_subs = [
                sub for sub in grp_texts
                if any(m in sub.text_frame.text.lower() for m in ("请输入", "单击此处", "点击添加", "please enter", "add title", "your title", "标题"))
            ]
            if ph_subs:
                ph_subs.sort(key=lambda s: (-_get_shape_font_sz(s), s.top or 0))
                if title_shape is None:
                    title_shape = ph_subs[0]
                    for extra_sub in ph_subs[1:]:
                        _replace_text_preserve_style(extra_sub, "")
                else:
                    for extra_sub in ph_subs:
                        _replace_text_preserve_style(extra_sub, "")
            continue
        if re.fullmatch(r"0?[1-9]", txt) and t_in < 1.1 and l_in < 2.2:
            # Preserve section number badge (e.g. FDU `01`)
            continue

        # Detect header title textbox (top <= 1.20 in, not page number or 2-digit badge)
        if sh.has_text_frame and t_in <= 1.15 and sh_in <= 0.85 and title_shape is None:
            title_shape = sh
            continue

        # Everything else in mid-canvas (sample tables, SmartArt, sample textboxes/cards/groups) -> remove!
        _remove_shape(sh)

    body_left = max(0.65, left_sidebar_right + 0.35)
    body_right_margin = 0.65

    if title_shape is not None:
        # Clamp or widen header title box so it never touches top-right school logos (e.g. PKU logo)
        # and never wraps tightly in tiny placeholder boxes (e.g. ZJU `请输入标题` 2.24 in).
        tl = title_shape.left / 914400.0
        max_tw = max(4.0, top_right_logo_left - tl - 0.25)
        cur_tw = title_shape.width / 914400.0
        if cur_tw > max_tw or cur_tw < min(7.5, max_tw):
            title_shape.width = Inches(max_tw)
        _replace_text_preserve_style(title_shape, title, fit_width_pt=(title_shape.width / 914400.0) * 72.0)
        title_bottom = (title_shape.top + title_shape.height) / 914400.0
        body_top = max(1.22, title_bottom + 0.25)
    else:
        # Template content chrome has no title textbox (e.g. FDU Slide 4) -> add crisp title in header zone
        _add_textbox(
            slide,
            body_left,
            0.34,
            max(4.0, top_right_logo_left - body_left - 0.30),
            0.62,
            title,
            theme["typography"]["pptx_heading_font"],
            23.0,
            theme["colors"]["primary"],
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
        )
        body_top = 1.25

    if has_ustc_nav:
        body_top = max(body_top, 1.68)
    if top_decor_bottom > 0.0:
        body_top = max(body_top, top_decor_bottom + 0.12)

    body_bottom = min(h_in - (1.00 if has_ustc_nav else 0.90), bottom_decor_top - 0.10)
    return (body_left, body_top, w_in - body_left - body_right_margin, max(3.6, body_bottom - body_top))


def _render_slide_cloned(
    prs: Presentation,
    orig_slides: list[Any],
    proto_map: dict[str, int],
    slide_ir: dict[str, Any],
    idx: int,
    total: int,
    sec_counter: int,
    sections: list[str],
    meta: dict[str, Any],
    theme: dict[str, Any],
    ir_dir: Path,
    cache_dir: Path,
) -> Any:
    role = slide_ir.get("layout", "content")
    title = slide_ir.get("title") or meta.get("title", "")
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0

    def get_proto(key: str, fallback: int = 0) -> Any:
        p_idx = proto_map.get(key, fallback)
        if 0 <= p_idx < len(orig_slides):
            return orig_slides[p_idx]
        return orig_slides[min(fallback, len(orig_slides) - 1)]

    # 1. Cover
    if role == "cover":
        slide = _clone_slide(prs, get_proto("cover", 0))
        _fill_cloned_cover(slide, slide_ir, meta, total)
        return slide

    # 2. TOC (use real TOC prototype if present and distinct from content slide)
    if role == "toc" and "toc" in proto_map and proto_map["toc"] != proto_map.get("content"):
        slide = _clone_slide(prs, get_proto("toc", 1))
        _fill_cloned_toc(slide, slide_ir)
        return slide

    # 3. Section divider (use real section prototype if present)
    if role == "section" and "section" in proto_map:
        slide = _clone_slide(prs, get_proto("section", 2))
        _fill_cloned_section(slide, slide_ir, max(1, sec_counter))
        return slide

    # 4. Closing
    if role == "closing":
        slide = _clone_slide(prs, get_proto("closing", len(orig_slides) - 1))
        _fill_cloned_closing(slide, slide_ir, meta, total)
        return slide

    # 5. Specialized USTC-style prototypes (when template explicitly defines dedicated figure/cards/timeline/table slides)
    if role == "figure" and "figure" in proto_map and (slide_ir.get("figure") or {}).get("takeaways"):
        fig = slide_ir["figure"]
        slide = _clone_slide(prs, get_proto("figure", 4))
        _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
        for sh in slide.shapes:
            if sh.name == "TextBox 39" or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
                _replace_text_preserve_style(sh, title)
        img_p = (
            render_chart_png(fig["chart"], theme, cache_dir, f"s{idx+1}_fig")
            if fig.get("chart")
            else resolve_slide_image(fig.get("path"), ir_dir)
        )
        lines = ["分析要点"] + [f"• {normalize_bullet(t)['text']}" for t in fig.get("takeaways", [])]
        for sh in list(slide.shapes):
            if sh.has_text_frame and (sh.name == "左栏文本" or "要点小标题" in sh.text_frame.text):
                _replace_text_preserve_style(sh, lines)
            elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE and (sh.name == "右侧配图" or (sh.left / 914400.0 > 5.0 and sh.width / 914400.0 < 8.0)):
                box = (sh.left / 914400.0, sh.top / 914400.0, sh.width / 914400.0, sh.height / 914400.0)
                _remove_shape(sh)
                if img_p:
                    _add_picture_fit(slide, img_p, *box)
        return slide

    if role == "cards" and "cards" in proto_map and 2 <= len(slide_ir.get("cards", [])) <= 3:
        cards = slide_ir["cards"]
        slide = _clone_slide(prs, get_proto("cards", 5))
        _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
        for sh in slide.shapes:
            if sh.name == "TextBox 39" or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
                _replace_text_preserve_style(sh, title)
        for c_i in range(3):
            if c_i < len(cards):
                c = cards[c_i]
                metric = f"（{c['metric']}）" if c.get("metric") else ""
                c_lines = [f"{c.get('title', '')}{metric}"]
                if c.get("text"):
                    c_lines.append(f"• {c['text']}")
                for b in c.get("bullets", []):
                    c_lines.append(f"• {normalize_bullet(b)['text']}")
                for sh in slide.shapes:
                    if sh.name == f"卡片文本{c_i}":
                        _replace_text_preserve_style(sh, c_lines)
            else:
                for sh in list(slide.shapes):
                    if sh.name in (f"卡片文本{c_i}", "卡片9121", "强调条9122"):
                        _remove_shape(sh)
        co = slide_ir.get("callout")
        for sh in list(slide.shapes):
            if sh.name == "结论条文本":
                if co:
                    _replace_text_preserve_style(sh, f"{co.get('title', '小结')}：{co.get('text', '')}")
                else:
                    _remove_shape(sh)
            elif sh.name == "深蓝条9131" and not co:
                _remove_shape(sh)
        return slide

    if role == "timeline" and "timeline" in proto_map and 2 <= len(slide_ir.get("timeline", [])) <= 4:
        steps = slide_ir["timeline"]
        slide = _clone_slide(prs, get_proto("timeline", 7))
        _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
        for sh in slide.shapes:
            if sh.name == "TextBox 39" or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
                _replace_text_preserve_style(sh, title)
        for st_i in range(4):
            if st_i < len(steps):
                st = steps[st_i]
                for sh in slide.shapes:
                    if sh.name == f"阶段标题{st_i}":
                        _replace_text_preserve_style(sh, st.get("title", ""))
                    elif sh.name == f"阶段说明{st_i}":
                        detail = " · ".join(p for p in [st.get("period", ""), st.get("detail", "")] if p)
                        _replace_text_preserve_style(sh, detail)
            else:
                for sh in list(slide.shapes):
                    if sh.name in (f"节点{st_i}", f"阶段标题{st_i}", f"阶段说明{st_i}"):
                        _remove_shape(sh)
        return slide

    if role == "table" and "table" in proto_map:
        tbl_proto = get_proto("table", 9)
        is_dedicated_table_proto = any(
            sh.name in ("表注", "TextBox 39") or (sh.has_text_frame and "表注示例" in sh.text_frame.text)
            for sh in tbl_proto.shapes
        )
        if is_dedicated_table_proto:
            slide = _clone_slide(prs, tbl_proto)
            _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
            for sh in slide.shapes:
                if sh.name == "TextBox 39" or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
                    _replace_text_preserve_style(sh, title)
            tbl_spec = slide_ir.get("table") or {}
            tbl_box = (0.95, 1.72, 11.43, 3.50)
            for sh in list(slide.shapes):
                if sh.has_table:
                    tbl_box = (sh.left / 914400.0, sh.top / 914400.0, sh.width / 914400.0, sh.height / 914400.0)
                    _remove_shape(sh)
                elif sh.name == "表注" or (sh.has_text_frame and "表注示例" in sh.text_frame.text):
                    cap_parts = [tbl_spec.get("caption", "")]
                    if slide_ir.get("callout"):
                        co = slide_ir["callout"]
                        cap_parts.append(f"{co.get('title', '结论')}：{co.get('text', '')}")
                    cap_txt = "  |  ".join(p for p in cap_parts if p)
                    if cap_txt:
                        _replace_text_preserve_style(sh, cap_txt)
                    else:
                        _remove_shape(sh)
            _add_native_table(
                slide,
                tbl_spec,
                tbl_box,
                theme,
                header_fill_hex=theme["colors"]["primary"],
                alt_fill_hex="#EEF4FB",
            )
            return slide

    # 6. Universal Content Chrome Slide (works on USTC, PKU, ZJU, FDU, AND any BYOT slide template!)
    slide = _clone_slide(prs, get_proto("content", min(1, len(orig_slides) - 1)))
    header_title = f"PART {max(1, sec_counter):02d}" if role == "section" else title
    safe_box = _prepare_cloned_content_chrome(slide, header_title, idx, total, sec_counter, sections, theme, w_in, h_in)
    if role == "section":
        # Template had no separate section prototype (e.g. PKU 4-slide template) -> centered section display
        sx, sy, sw, sh_h = safe_box
        _add_textbox(slide, sx, sy + sh_h * 0.28, sw, 0.95, title, theme["typography"]["pptx_heading_font"], 32.0, theme["colors"]["primary"], bold=True)
        if slide_ir.get("subtitle"):
            _add_textbox(slide, sx, sy + sh_h * 0.50, sw, 0.65, slide_ir["subtitle"], theme["typography"]["pptx_body_font"], 16.5, "#4A4A4A")
        return slide

    _populate_plain_body(slide, slide_ir, idx, theme, ir_dir, cache_dir, safe_box)
    return slide


# ---------------------------------------------------------------------------
# Mode 3: Clean Fallback (only when no .pptx template exists, e.g. generic-academic)
# ---------------------------------------------------------------------------

def _render_slide_fallback(
    prs: Presentation,
    blank_layout: Any,
    slide_ir: dict[str, Any],
    idx: int,
    total: int,
    meta: dict[str, Any],
    theme: dict[str, Any],
    ir_dir: Path,
    cache_dir: Path,
) -> Any:
    slide = prs.slides.add_slide(blank_layout)
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    role = slide_ir.get("layout", "content")
    colors = theme["colors"]
    head_font = theme["typography"]["pptx_heading_font"]
    body_font = theme["typography"]["pptx_body_font"]
    title = slide_ir.get("title") or meta.get("title", "")
    subtitle = slide_ir.get("subtitle") or ""
    author = meta.get("author", "")
    advisor = meta.get("advisor", "")
    affiliation = meta.get("affiliation", "")
    date = meta.get("date", "")
    author_line = f"{author}（指导教师：{advisor}）" if advisor else author
    inst_line = " · ".join(p for p in [theme.get("name_zh", ""), affiliation] if p)

    if role == "cover":
        logo = theme.get("_meta", {}).get("resolved_logo")
        if logo and Path(logo).exists():
            _add_picture_fit(slide, Path(logo), 0.75, 0.50, 0.80, 0.80)
        _add_textbox(slide, 0.80, 2.25, w_in - 1.60, 1.40, title, head_font, 32, colors["primary"], bold=True)
        if subtitle or meta.get("subtitle"):
            _add_textbox(slide, 0.80, 3.75, w_in - 1.60, 0.60, subtitle or meta.get("subtitle", ""), body_font, 18, "#444444")
        _add_textbox(slide, 0.80, 4.70, w_in - 1.60, 0.80, f"{author_line}\n{inst_line}  |  {date}", body_font, 14.5, "#333333")
        return slide

    if role == "section":
        _add_textbox(slide, 0.90, 2.85, w_in - 1.80, 1.05, title, head_font, 34, colors["primary"], bold=True)
        if subtitle:
            _add_textbox(slide, 0.90, 4.05, w_in - 1.80, 0.65, subtitle, body_font, 16.5, "#595959")
        return slide

    if role == "closing":
        contact = slide_ir.get("contact") or {}
        c_title = slide_ir.get("title") or "感谢各位老师聆听"
        c_sub = slide_ir.get("subtitle") or contact.get("thanks_text") or "敬请批评指正"
        c_line = "  |  ".join(p for p in [author, contact.get("email", ""), contact.get("github", "")] if p)
        _add_textbox(slide, 1.0, 2.65, w_in - 2.0, 0.95, c_title, head_font, 36, colors["primary"], bold=True, align=PP_ALIGN.CENTER)
        _add_textbox(slide, 1.0, 3.72, w_in - 2.0, 0.55, c_sub, body_font, 17, "#444444", align=PP_ALIGN.CENTER)
        if c_line:
            _add_textbox(slide, 1.0, 4.55, w_in - 2.0, 0.45, c_line, body_font, 13.5, "#595959", align=PP_ALIGN.CENTER)
        return slide

    logo = theme.get("_meta", {}).get("resolved_logo")
    if logo and Path(logo).exists():
        _add_picture_fit(slide, Path(logo), w_in - 2.20, 0.24, 1.60, 0.56)
    _add_textbox(slide, 0.65, 0.30, w_in - 3.00, 0.60, title, head_font, 23, colors["primary"], bold=True)
    _add_textbox(slide, 0.65, h_in - 0.42, 7.00, 0.30, format_footer(theme, meta), body_font, 10.0, "#666666")
    _add_textbox(slide, w_in - 1.40, h_in - 0.42, 0.80, 0.30, f"{idx + 1}/{total}", body_font, 10.0, "#666666", align=PP_ALIGN.RIGHT)
    _populate_plain_body(slide, slide_ir, idx, theme, ir_dir, cache_dir, (0.68, 1.24, w_in - 1.36, h_in - 1.86))
    return slide


def audit_pptx(pptx_path: Path, expected_slides: int) -> dict[str, Any]:
    prs = Presentation(str(pptx_path))
    leftovers: list[str] = []
    text_shapes = 0
    tables = 0
    pictures = 0
    notes_count = 0

    placeholder_markers = (
        "click to add",
        "单击此处添加",
        "点击此处添加",
        "请输入标题",
        "【演示主标题】",
        "【副标题：",
        "【内容页标题",
        "【本章标题】",
        "【两栏图文页",
        "【三要点卡片页",
        "【流程页",
        "【表格页",
        "章节一 标题",
        "章节二 标题",
        "章节三 标题",
        "章节四 标题",
        "章节五 标题",
        "汇报人：（姓名）",
        "汇报人：qs",
        "沾沾喜气",
        "嘻嘻九八",
        "全球湖泊氧化亚氮",
        "表注示例：",
    )
    for s_idx, slide in enumerate(prs.slides, start=1):
        for sh in _iter_all_shapes(slide.shapes):
            if sh.has_table:
                tables += 1
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pictures += 1
            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if txt:
                    text_shapes += 1
                low = txt.lower()
                for m in placeholder_markers:
                    if m in low or m in txt:
                        leftovers.append(f"Slide {s_idx}: leftover template text '{txt[:45]}'")
                        break
        if (
            slide.has_notes_slide
            and slide.notes_slide.notes_text_frame is not None
            and slide.notes_slide.notes_text_frame.text.strip()
        ):
            notes_count += 1

    return {
        "slide_count": len(prs.slides),
        "expected_slides": expected_slides,
        "slide_count_match": len(prs.slides) == expected_slides,
        "editable_text_shapes": text_shapes,
        "native_tables": tables,
        "embedded_pictures": pictures,
        "slides_with_notes": notes_count,
        "placeholder_leftovers": leftovers,
        "ok": len(prs.slides) == expected_slides and len(leftovers) == 0,
    }


def render_pptx(
    ir_data: dict[str, Any],
    theme: dict[str, Any],
    out_path: Path,
    ir_dir: Path,
) -> dict[str, Any]:
    out_path = out_path.expanduser().resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    cache_dir = out_path.parent / "_pptx_assets_cache"

    meta = ir_data.get("meta", {})
    slides_ir = ir_data.get("slides", [])
    sections = _collect_sections(slides_ir)
    total = len(slides_ir)

    tpl_path_str = theme.get("_meta", {}).get("resolved_pptx_template")
    has_tpl = bool(tpl_path_str and Path(tpl_path_str).exists())
    pptx_cfg = theme.get("pptx") or {}
    tpl_kind = pptx_cfg.get("template_kind", "master_layouts")

    if has_tpl and tpl_kind == "clone_slides":
        mode = "clone_slides"
        prs = Presentation(tpl_path_str)
        orig_slides = list(prs.slides)
        orig_count = len(orig_slides)
        proto_map = pptx_cfg.get("prototype_slides") or {}
        sec_counter = 0
        for idx, slide_ir in enumerate(slides_ir):
            if slide_ir.get("layout") == "section":
                sec_counter += 1
            slide = _render_slide_cloned(
                prs,
                orig_slides,
                proto_map,
                slide_ir,
                idx,
                total,
                sec_counter,
                sections,
                meta,
                theme,
                ir_dir,
                cache_dir,
            )
            _add_speaker_notes(slide, slide_ir)
        _clear_existing_slides(prs, count=orig_count)

    elif has_tpl:
        mode = "master_layouts"
        prs = Presentation(tpl_path_str)
        orig_slides = list(prs.slides)
        orig_count = len(orig_slides)
        # If sample Slide 1 carries extra non-placeholder visual shapes (e.g. SJTU white logo & motto),
        # keep it available to clone for the Cover before clearing original sample slides.
        orig_cover = None
        if orig_slides:
            extra_vis = sum(
                1
                for sh in orig_slides[0].shapes
                if not sh.is_placeholder
                and sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.AUTO_SHAPE)
            )
            if extra_vis >= 2:
                orig_cover = orig_slides[0]
        for idx, slide_ir in enumerate(slides_ir):
            slide = _render_slide_master_layout(
                prs,
                slide_ir,
                idx,
                meta,
                theme,
                ir_dir,
                cache_dir,
                orig_cover_slide=orig_cover if slide_ir.get("layout") == "cover" else None,
            )
            _add_speaker_notes(slide, slide_ir)
        _clear_existing_slides(prs, count=orig_count)

    else:
        mode = "template_backgrounds"
        prs = Presentation()
        aspect = meta.get("aspect_ratio") or pptx_cfg.get("aspect_ratio", "16:9")
        w_in, h_in = (10.0, 7.5) if aspect == "4:3" else (13.333, 7.5)
        prs.slide_width = Inches(w_in)
        prs.slide_height = Inches(h_in)
        blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
        for idx, slide_ir in enumerate(slides_ir):
            slide = _render_slide_fallback(prs, blank_layout, slide_ir, idx, total, meta, theme, ir_dir, cache_dir)
            _add_speaker_notes(slide, slide_ir)

    prs.save(str(out_path))

    if cache_dir.exists():
        for f in cache_dir.glob("*"):
            f.unlink(missing_ok=True)
        try:
            cache_dir.rmdir()
        except OSError:
            pass

    audit = audit_pptx(out_path, expected_slides=total)
    return {
        "format": "pptx",
        "mode": mode,
        "source_template": tpl_path_str if has_tpl else None,
        "output_path": str(out_path),
        "size_bytes": out_path.stat().st_size,
        "audit": audit,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Render Slide IR JSON to native editable PowerPoint (.pptx).")
    parser.add_argument("--ir", type=Path, required=True)
    parser.add_argument("--school", default="generic-academic")
    parser.add_argument("--theme-json", type=Path)
    parser.add_argument("--template", help="Optional university .pptx template (BYOT)")
    parser.add_argument("--logo")
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()

    ir_data = json.loads(args.ir.read_text(encoding="utf-8"))
    theme = load_theme(
        school=args.school,
        theme_json_path=args.theme_json,
        logo_override=args.logo,
        pptx_template_override=args.template,
    )
    res = render_pptx(ir_data, theme, args.out, ir_dir=args.ir.parent)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["audit"]["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
