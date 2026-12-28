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
import math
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
    default_closing_texts,
    format_footer,
    hex_to_rgb,
    load_theme,
    meta_org_unit,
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


_LATEX_CMD_UNICODE: dict[str, str] = {
    # Greek
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ", "sigma": "σ",
    "tau": "τ", "upsilon": "υ", "phi": "φ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    # Operators & relations
    "times": "×", "cdot": "·", "div": "÷", "pm": "±", "mp": "∓", "le": "≤", "leq": "≤",
    "ge": "≥", "geq": "≥", "approx": "≈", "neq": "≠", "ne": "≠", "equiv": "≡", "sim": "∼",
    "propto": "∝", "to": "→", "rightarrow": "→", "leftarrow": "←", "Rightarrow": "⇒",
    "infty": "∞", "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "cup": "∪",
    "cap": "∩", "forall": "∀", "exists": "∃", "partial": "∂", "nabla": "∇", "sum": "∑",
    "prod": "∏", "int": "∫", "ell": "ℓ", "cdots": "⋯", "ldots": "…", "dots": "…",
    "mid": "|", "lVert": "‖", "rVert": "‖", "langle": "⟨", "rangle": "⟩",
    "log": "log", "ln": "ln", "exp": "exp", "max": "max", "min": "min", "arg": "arg",
    "sin": "sin", "cos": "cos", "tan": "tan", "lim": "lim",
    # Spacing / sizing commands that should vanish
    "left": "", "right": "", "big": "", "Big": "", "bigl": "", "bigr": "",
    "quad": " ", "qquad": "  ", "displaystyle": "", "limits": "",
}
_LATEX_ACCENTS: dict[str, str] = {"hat": "\u0302", "bar": "\u0304", "tilde": "\u0303", "vec": "\u20d7", "dot": "\u0307"}
# Pandoc-style inline math: opening `$` must be followed by non-space, closing `$` preceded by
# non-space and NOT followed by a digit, so currency such as "预算 $5 和 $10" is left untouched.
_INLINE_MATH_RE = re.compile(r"(?<![\\$])\$(?=\S)([^$\n]*?\S)(?<!\\)\$(?!\d)")
_UNICODE_SUB = str.maketrans("0123456789+-=()aehijklmnoprstuvxβγρφχ", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓᵦᵧᵨᵩᵪ")
_UNICODE_SUP = str.maketrans("0123456789+-=()abcdefghijklmnoprstuvwxyzABDEGHIJKLMNOPRTUVW", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ᵃᵇᶜᵈᵉᶠᵍʰⁱʲᵏˡᵐⁿᵒᵖʳˢᵗᵘᵛʷˣʸᶻᴬᴮᴰᴱᴳᴴᴵᴶᴷᴸᴹᴺᴼᴾᴿᵀᵁⱽᵂ")


def _read_tex_group(s: str, i: int) -> tuple[str, int]:
    """Read a `{...}` group or a single token starting at s[i]; return (content, next_index)."""
    if i >= len(s):
        return "", i
    if s[i] == "{":
        depth, j = 1, i + 1
        while j < len(s) and depth:
            if s[j] == "{":
                depth += 1
            elif s[j] == "}":
                depth -= 1
            j += 1
        return s[i + 1 : j - 1], j
    if s[i] == "\\":
        m = re.match(r"\\[A-Za-z]+|\\.", s[i:])
        tok = m.group(0) if m else s[i]
        return tok, i + len(tok)
    return s[i], i + 1


def _latex_flat_unicode(expr: str) -> str:
    """Convert a LaTeX math fragment (without sub/superscript structure) into plain Unicode."""
    s = str(expr or "")
    s = re.sub(r"\\(?:mathcal|mathbf|mathrm|mathbb|mathit|mathsf|boldsymbol|bm|text|textrm|textbf|operatorname)\s*\{([^{}]*)\}", r"\1", s)
    s = re.sub(
        r"\\frac\s*\{([^{}]*)\}\s*\{([^{}]*)\}",
        lambda m: "/".join(t if len(t.strip()) <= 1 or re.fullmatch(r"\\?[A-Za-z0-9]+", t.strip()) else f"({t})" for t in (m.group(1), m.group(2))),
        s,
    )
    s = re.sub(r"\\sqrt\s*\{([^{}]*)\}", r"√(\1)", s)
    for name, mark in _LATEX_ACCENTS.items():
        s = re.sub(r"\\" + name + r"\s*\{([^{}])\}", lambda m, mk=mark: m.group(1) + mk, s)
        s = re.sub(r"\\" + name + r"\s+([A-Za-z])", lambda m, mk=mark: m.group(1) + mk, s)
    s = s.replace(r"\|", "‖").replace(r"\{", "{").replace(r"\}", "}").replace(r"\,", " ").replace(r"\;", " ").replace(r"\!", "")
    s = re.sub(r"\\([A-Za-z]+)", lambda m: _LATEX_CMD_UNICODE.get(m.group(1), m.group(1)), s)
    return s.replace("\\", "")


def _latex_math_segments(expr: str | None) -> list[tuple[str, int]]:
    """Split a LaTeX math expression into Unicode text segments tagged with a baseline:
    0 = normal, -1 = subscript, +1 = superscript (rendered as native PPTX sub/superscript runs)."""
    s = str(expr or "").strip()
    if s.startswith("$") and s.endswith("$") and len(s) >= 2:
        s = s[1:-1]
    segs: list[tuple[str, int]] = []
    buf = ""
    i = 0
    while i < len(s):
        ch = s[i]
        if ch in "_^":
            if buf:
                segs.append((_latex_flat_unicode(buf), 0))
                buf = ""
            grp, i = _read_tex_group(s, i + 1)
            # Nested scripts inside a script are flattened (rare on slides, keeps output legible).
            inner = _latex_flat_unicode(grp.replace("_", "").replace("^", ""))
            segs.append((inner.replace("{", "").replace("}", ""), -1 if ch == "_" else 1))
            continue
        buf += ch
        i += 1
    if buf:
        segs.append((_latex_flat_unicode(buf), 0))
    out: list[tuple[str, int]] = []
    for txt, bl in segs:
        if bl == 0:
            txt = txt.replace("{", "").replace("}", "")
        if not txt:
            continue
        if out and out[-1][1] == bl:
            out[-1] = (out[-1][0] + txt, bl)
        else:
            out.append((txt, bl))
    return out


def _pretty_math_unicode(expr: str | None) -> str:
    """Flatten a LaTeX math expression into one Unicode string (for contexts without rich runs):
    sub/superscripts use Unicode script characters when every character has one, else `_x` / `^x`."""
    out = []
    for t, bl in _latex_math_segments(expr):
        if bl == 0:
            out.append(t)
            continue
        table = _UNICODE_SUB if bl < 0 else _UNICODE_SUP
        conv = t.translate(table)
        if all(c != o or c.isspace() for c, o in zip(conv, t)):
            out.append(conv)
        else:
            out.append(("_" if bl < 0 else "^") + (t if len(t) == 1 else "{" + t + "}"))
    return "".join(out)


def _text_has_inline_math(text: str | None) -> bool:
    return bool(text) and bool(_INLINE_MATH_RE.search(str(text)))


def _inline_math_segments(text: str) -> list[tuple[str, int]]:
    """Split free text containing `$...$` spans into (text, baseline) segments."""
    out: list[tuple[str, int]] = []
    pos = 0
    for m in _INLINE_MATH_RE.finditer(text):
        if m.start() > pos:
            out.append((text[pos : m.start()].replace(r"\$", "$"), 0))
        out.extend(_latex_math_segments(m.group(1)))
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:].replace(r"\$", "$"), 0))
    merged: list[tuple[str, int]] = []
    for t, bl in out:
        if merged and merged[-1][1] == bl:
            merged[-1] = (merged[-1][0] + t, bl)
        elif t:
            merged.append((t, bl))
    return merged


def _render_inline_math_in_slide(slide: Any) -> int:
    """Post-process every text run on a slide: turn `$...$` inline LaTeX into Unicode text with native
    PowerPoint subscript/superscript runs (copying the original run formatting). Returns runs rewritten."""
    import copy

    rewritten = 0

    def _frames() -> list[Any]:
        frames: list[Any] = []
        for sh in _iter_all_shapes(slide.shapes):
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                frames.append(sh.text_frame)
            if getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        frames.append(cell.text_frame)
        return frames

    for tf in _frames():
        for para in tf.paragraphs:
            for run in list(para.runs):
                txt = run.text or ""
                if "$" not in txt:
                    continue
                if not _text_has_inline_math(txt):
                    if r"\$" in txt:
                        run.text = txt.replace(r"\$", "$")
                        rewritten += 1
                    continue
                segs = _inline_math_segments(txt)
                if not segs:
                    continue
                base_r = run._r
                anchor = base_r
                run.text = segs[0][0]
                if segs[0][1]:
                    base_r.get_or_add_rPr().set("baseline", "-25000" if segs[0][1] < 0 else "30000")
                for seg_text, bl in segs[1:]:
                    new_r = copy.deepcopy(base_r)
                    rpr = new_r.get_or_add_rPr()
                    if bl:
                        rpr.set("baseline", "-25000" if bl < 0 else "30000")
                    elif "baseline" in rpr.attrib:
                        del rpr.attrib["baseline"]
                    t_el = new_r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}t")
                    if t_el is not None:
                        t_el.text = seg_text
                    anchor.addnext(new_r)
                    anchor = new_r
                rewritten += 1
    return rewritten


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


_SECTION_PREFIX_RE = re.compile(r"^\s*(?:第?[一二三四五六七八九十\d]+[、.．章部分]\s*|PART\s*\d+\s*[:：.]?\s*|\d+\s*[.、]\s*)", re.IGNORECASE)


def _norm_section_key(text: str | None) -> str:
    return _SECTION_PREFIX_RE.sub("", str(text or "")).strip()


def _match_toc_index(key: str | None, sections: list[str]) -> int | None:
    k = _norm_section_key(key)
    if not k:
        return None
    norm = [_norm_section_key(s) for s in sections]
    for i, s in enumerate(norm):
        if k == s:
            return i
    for i, s in enumerate(norm):
        if s and (k in s or s in k):
            return i
    return None


def _section_numbers(slides: list[dict[str, Any]], sections: list[str]) -> list[int]:
    """Compute the chapter number shown in each slide's section badge.

    Uses each slide's own `section` field (matched against TOC titles when possible), so the badge
    advances with the content even when the IR has fewer explicit `section` divider slides than
    TOC chapters. Back-matter slides (references / closing) keep the last chapter number."""
    nums: list[int] = []
    counter = 0
    current: str | None = None
    for s in slides:
        layout = s.get("layout")
        sec = (s.get("section") or "").strip()
        if layout in ("cover", "toc", "references", "closing"):
            nums.append(max(counter, 1))
            continue
        key = sec or (s.get("title") if layout == "section" else "")
        if layout == "section" or (sec and sec != current):
            idx = _match_toc_index(key, sections)
            if idx is None and layout == "section":
                idx = _match_toc_index(s.get("title"), sections)
            counter = idx + 1 if idx is not None else counter + 1
            current = sec or key
        nums.append(max(counter, 1))
    return nums


# How faithfully each PPTX render mode reuses the real template (surfaced in build_report.json).
_PPTX_MODE_FIDELITY = {
    "clone_slides": "native",  # real template slides cloned; text/pictures replaced in place
    "master_layouts": "native",  # real template masters/layouts; native placeholders filled
    "template_backgrounds": "derived",  # NO usable .pptx: layout drawn by uni-slides on extracted colors/backgrounds
}


# ---------------------------------------------------------------------------------------------
# Template-specific shape hints for the `clone_slides` engine.
#
# Several upstream templates need to be recognised by the exact names of their shapes (e.g. the
# USTC header nav group is called "组合 5").  These names used to be hard-coded inline; they are
# now collected here as defaults and can be extended/overridden per template via
# `theme.json -> pptx.clone_hints` (same keys, list values), without touching renderer code.
# ---------------------------------------------------------------------------------------------
_CLONE_HINT_DEFAULTS: dict[str, tuple[str, ...]] = {
    # Placeholder texts of header navigation tabs that get replaced by TOC chapter names.
    "nav_placeholder_texts": ("导航一", "导航二", "导航三", "导航四", "导航五"),
    # Shapes that hold a "page / total" counter.
    "page_counter_shape_names": ("TextBox 59",),
    # Cover-slide shapes that hold the main title.
    "cover_title_shape_names": ("文本框 11",),
    # Cover-slide shapes that hold the subtitle (only when their text says 副标题).
    "cover_subtitle_shape_names": ("文本框 3",),
    # Closing-slide shapes that hold the thank-you title.
    "closing_title_shape_names": ("文本框 11", "标题 1"),
    # Header navigation group kept as chrome when nav tabs are detected.
    "header_nav_group_names": ("组合 5",),
    # Bottom decoration group kept as chrome.
    "footer_decor_group_names": ("组合 4",),
    # Sample "hint" / caption text boxes on prototype content slides that must be cleared.
    "sample_hint_shape_names": ("TextBox 39",),
    "table_caption_shape_names": ("表注", "TextBox 39"),
}
_ACTIVE_CLONE_HINTS: dict[str, tuple[str, ...]] = dict(_CLONE_HINT_DEFAULTS)


def _set_active_clone_hints(theme: dict[str, Any] | None) -> None:
    """Merge `theme.json -> pptx.clone_hints` over the defaults for the current render."""
    global _ACTIVE_CLONE_HINTS
    merged = dict(_CLONE_HINT_DEFAULTS)
    overrides = ((theme or {}).get("pptx") or {}).get("clone_hints") or {}
    for k, v in overrides.items():
        if isinstance(v, (list, tuple)):
            merged[k] = tuple(str(x) for x in v)
    _ACTIVE_CLONE_HINTS = merged


def _hint(key: str) -> tuple[str, ...]:
    return _ACTIVE_CLONE_HINTS.get(key, _CLONE_HINT_DEFAULTS.get(key, ()))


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


def _safe_shape_type(shape: Any) -> Any:
    """Safely read shape.shape_type without crashing on exotic WPS/Office shapes (e.g. Ink/3D)."""
    try:
        return shape.shape_type
    except Exception:
        return None


def _is_off_canvas(bx: float, by: float, bw: float, bh: float, w_in: float, h_in: float, name: str = "") -> bool:
    """Detect template helper/animation shapes parked outside the visible slide canvas
    (e.g. NKU/JLU `HSVmode:HSV` at y=-0.73, NEFU draft boxes at y=8.34)."""
    if name.startswith("HSVmode"):
        return True
    if (by + bh) < 0.05 or by > (h_in - 0.05):
        return True
    if (bx + bw) < 0.05 or bx > (w_in - 0.05):
        return True
    return False


def _all_slide_layouts(prs: Presentation) -> list[Any]:
    """Return all SlideLayouts across ALL slide masters in flat index order."""
    return [lay for master in prs.slide_masters for lay in master.slide_layouts]


def _iter_shapes_with_boxes(
    shapes: Any,
    parent_xf: tuple[float, float, float, float, float, float] | None = None,
) -> list[tuple[Any, tuple[float, float, float, float], float, float]]:
    """Yield (shape, (left_in, top_in, width_in, height_in), scale_x, scale_y) in TRUE
    slide-space inches, resolving nested GROUP <p:grpSpPr><a:xfrm> coordinate transforms."""
    out: list[tuple[Any, tuple[float, float, float, float], float, float]] = []
    for sh in shapes:
        lx = float(sh.left or 0)
        ly = float(sh.top or 0)
        lw = float(sh.width or 0)
        lh = float(sh.height or 0)
        if parent_xf is not None:
            ox, oy, sx, sy, chx, chy = parent_xf
            gx = ox + (lx - chx) * sx
            gy = oy + (ly - chy) * sy
            gw = lw * sx
            gh = lh * sy
            cur_sx, cur_sy = sx, sy
        else:
            gx, gy, gw, gh = lx, ly, lw, lh
            cur_sx, cur_sy = 1.0, 1.0
        out.append((sh, (gx / 914400.0, gy / 914400.0, gw / 914400.0, gh / 914400.0), cur_sx, cur_sy))
        if _safe_shape_type(sh) == MSO_SHAPE_TYPE.GROUP:
            try:
                xfrm = sh._element.find(f".//{qn('p:grpSpPr')}/{qn('a:xfrm')}")
                chx = chy = chw = chh = 0.0
                if xfrm is not None:
                    chOff = xfrm.find(qn("a:chOff"))
                    chExt = xfrm.find(qn("a:chExt"))
                    if chOff is not None:
                        chx = float(chOff.attrib.get("x", 0))
                        chy = float(chOff.attrib.get("y", 0))
                    if chExt is not None:
                        chw = float(chExt.attrib.get("cx", 0))
                        chh = float(chExt.attrib.get("cy", 0))
                nsx = (gw / chw) if chw > 0 else cur_sx
                nsy = (gh / chh) if chh > 0 else cur_sy
                out.extend(_iter_shapes_with_boxes(sh.shapes, (gx, gy, nsx, nsy, chx, chy)))
            except Exception:
                pass
    return out


def _text_ems(text: str) -> float:
    return sum(1.06 if ord(ch) > 127 else 0.58 for ch in text)


def _fit_font_size_for_box(
    lines: list[str],
    orig_pt: float,
    box_w_pt: float | None = None,
    box_h_pt: float | None = None,
    min_pt: float = 10.0,
    line_factor: float = 1.28,
    max_lines: int | None = None,
) -> float:
    """Compute the largest font size <= orig_pt that fits cleanly inside (box_w_pt, box_h_pt)."""
    clean_lines = [_clean_md_inline(ln) for ln in lines if ln is not None]
    if not clean_lines or all(not ln.strip() for ln in clean_lines):
        return orig_pt
    line_ems = [_text_ems(ln) for ln in clean_lines]
    sz = orig_pt

    if box_w_pt and box_w_pt > 20.0:
        if box_h_pt is None or box_h_pt <= 10.0:
            # Single-line horizontal fit
            max_em = max(line_ems)
            if max_em > 0.5 and max_em * sz > box_w_pt * 0.92:
                sz = min(sz, (box_w_pt * 0.90) / max_em)
        else:
            # Multi-line width + height fit
            usable_w = max(box_w_pt * 0.90, 12.0)
            usable_h = max(box_h_pt * 0.90, 12.0)
            for _ in range(40):
                n_lines = sum(max(1, math.ceil((em * sz) / usable_w)) if em > 0 else 1 for em in line_ems)
                est_h = n_lines * sz * line_factor
                too_tall = est_h > usable_h
                too_many = max_lines is not None and n_lines > max_lines
                if not too_tall and not too_many:
                    break
                if sz <= min_pt:
                    break
                sz = max(min_pt, sz * 0.93)

    return max(min_pt, min(orig_pt, sz))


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


def _slide_has_dark_background(slide: Any) -> bool:
    """Detect whether a slide sits on a dark background (solid fill OR full-slide dark image,
    lum < 115) so text/tables/charts never render dark-on-dark (e.g. UCAS dark blue slides,
    LibreOffice Blueprint/Aurora/Forest masters, or dark-theme corporate templates)."""
    try:
        sw = float(slide.part.package.presentation_part.presentation.slide_width or 1)
        sh_tot = float(slide.part.package.presentation_part.presentation.slide_height or 1)
    except Exception:
        sw, sh_tot = 12192000.0, 6858000.0

    def _img_blob_is_dark(blob: bytes) -> bool:
        try:
            import io
            from PIL import Image
            with Image.open(io.BytesIO(blob)) as im:
                gray = im.convert("L").resize((16, 16))
                px = gray.tobytes()
                return (sum(px) / max(len(px), 1)) < 115
        except Exception:
            return False

    try:
        # 1. Check slide/layout/master full-canvas solid shapes or pictures
        for container in (slide.shapes, slide.slide_layout.shapes, slide.slide_layout.slide_master.shapes):
            for sh in container:
                if getattr(sh, "is_placeholder", False):
                    continue
                if ((sh.width or 0) / sw) < 0.72 or ((sh.height or 0) / sh_tot) < 0.72:
                    continue
                stype = _safe_shape_type(sh)
                if stype == MSO_SHAPE_TYPE.AUTO_SHAPE:
                    if sh.fill and sh.fill.type == 1 and sh.fill.fore_color.rgb is not None:
                        r, g, b = sh.fill.fore_color.rgb
                        if (0.299 * r + 0.587 * g + 0.114 * b) < 115:
                            return True
                elif stype == MSO_SHAPE_TYPE.PICTURE:
                    if _img_blob_is_dark(sh.image.blob):
                        return True
        # 2. Check <p:bg> solid color OR blipFill background image on slide -> layout -> master
        for part_obj, elem in (
            (slide.part, slide._element),
            (slide.slide_layout.part, slide.slide_layout._element),
            (slide.slide_layout.slide_master.part, slide.slide_layout.slide_master._element),
        ):
            bg = elem.cSld.find(qn("p:bg"))
            if bg is None:
                continue
            srgb = bg.find(f".//{qn('a:srgbClr')}")
            if srgb is not None and srgb.attrib.get("val"):
                hx = srgb.attrib["val"]
                r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
                if (0.299 * r + 0.587 * g + 0.114 * b) < 115:
                    return True
                # Explicit light solid background on a more specific level (e.g. Forest Content cream over master) overrides master!
                return False
            blip = bg.find(f".//{qn('a:blip')}")
            if blip is not None:
                rid = blip.attrib.get(f"{{{R_NS}}}embed")
                if rid and rid in part_obj.rels:
                    rel = part_obj.rels[rid]
                    if not rel.is_external and hasattr(rel.target_part, "blob"):
                        return _img_blob_is_dark(rel.target_part.blob)
    except Exception:
        pass
    return False


def _add_native_table(
    slide: Any,
    tbl_spec: dict[str, Any],
    box: tuple[float, float, float, float],
    theme: dict[str, Any],
    header_fill_hex: str | None = None,
    alt_fill_hex: str | None = None,
    scale: float = 1.0,
    dark_bg: bool = False,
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

    # Scale font sizes for canvas size AND auto-shrink if cell wrapping would exceed `h`
    hdr_pt = max(9.5, 15.5 * scale)
    body_pt = max(9.0, 14.5 * scale)
    col_w_pt = max(36.0, (w / n_cols) * 72.0 - 10.0)

    def _est_table_h_in(h_pt: float, b_pt: float) -> float:
        pad_in = 0.10 * scale
        hdr_lines = max((max(1, math.ceil((_text_ems(_clean_md_inline(c)) * h_pt) / col_w_pt)) for c in headers), default=1)
        tot = max(0.38 * scale, (hdr_lines * h_pt * 1.25) / 72.0 + pad_in)
        for rv in rows:
            rl = max((max(1, math.ceil((_text_ems(_clean_md_inline(c)) * b_pt) / col_w_pt)) for c in rv), default=1)
            tot += max(0.34 * scale, (rl * b_pt * 1.25) / 72.0 + pad_in)
        return tot

    while _est_table_h_in(hdr_pt, body_pt) > h * 0.95 and body_pt > 9.0:
        hdr_pt = max(9.5, hdr_pt * 0.92)
        body_pt = max(9.0, body_pt * 0.92)

    tbl_h = min(h, max(_est_table_h_in(hdr_pt, body_pt), 0.50 * scale * n_rows))
    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(tbl_h))
    table = table_shape.table
    per_row_h = Inches(tbl_h / max(n_rows, 1))
    for row in table.rows:
        row.height = per_row_h

    line_hex = "#E2E8F0" if dark_bg else "#1A1A1A"
    thick = (line_hex, 20000)
    thin = (line_hex, 10000)
    cell_vpad = Inches(max(0.02, 0.04 * scale))
    cell_hpad = Inches(max(0.04, 0.07 * scale))

    for c_i, h_text in enumerate(headers):
        cell = table.cell(0, c_i)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_top = cell_vpad
        cell.margin_bottom = cell_vpad
        cell.margin_left = cell_hpad
        cell.margin_right = cell_hpad
        if header_fill_hex:
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(header_fill_hex)
            _set_cell_borders(cell, top=None, bottom=None)
            fg = "#FFFFFF"
        else:
            cell.fill.background()
            _set_cell_borders(cell, top=thick, bottom=thin)
            fg = "#FFFFFF" if dark_bg else "#1A1A1A"
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = _clean_md_inline(h_text)
        _set_text_style(r, head_font, hdr_pt, fg, bold=True)

    for r_i, row_vals in enumerate(rows):
        is_hi = hi is not None and r_i == hi
        is_last = r_i == len(rows) - 1
        for c_i, val in enumerate(row_vals):
            cell = table.cell(r_i + 1, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_top = cell_vpad
            cell.margin_bottom = cell_vpad
            cell.margin_left = cell_hpad
            cell.margin_right = cell_hpad
            if is_hi:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb("#1E3A5F" if dark_bg else ("#EDF3FA" if header_fill_hex else "#F3F4F6"))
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
            txt_c = ("#FFFFFF" if is_hi else "#E2E8F0") if dark_bg else (colors["primary"] if is_hi else "#222222")
            _set_text_style(r, body_font, body_pt, txt_c, bold=is_hi)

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
    base_size: float = 18.5,
    sub_size: float = 15.0,
    box_w_in: float | None = None,
    box_h_in: float | None = None,
    scale: float = 1.0,
    dark_bg: bool = False,
) -> None:
    """Plain native bullet text inside a clean textbox with dynamic height-fit auto-shrink."""
    tf.clear()
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass
    colors = theme["colors"]
    body_font = theme["typography"]["pptx_body_font"]
    norm_bullets = [normalize_bullet(raw) for raw in bullets]

    eff_base = max(9.5, base_size * scale)
    eff_sub = max(8.5, sub_size * scale)
    sp_main = max(4.0, 9.5 * scale)
    sp_sub = max(2.5, 5.5 * scale)

    # Dynamic height-fit check so dense bullets never overflow out of box_h_in
    if box_w_in and box_h_in and box_w_in > 0.5 and box_h_in > 0.4 and norm_bullets:
        usable_w_pt = max(36.0, box_w_in * 72.0 - 12.0)
        usable_h_pt = max(24.0, box_h_in * 72.0 * 0.94)

        def _est_bullets_pt(bs: float, ss: float, sm: float, ssub: float) -> float:
            tot = 0.0
            for b in norm_bullets:
                full = "•  " + (f"{_clean_md_inline(b['label'])}：" if b["label"] else "") + _clean_md_inline(b["text"])
                nl = max(1, math.ceil((_text_ems(full) * bs) / usable_w_pt))
                tot += nl * bs * 1.26 + sm
                for sub in b["sub"]:
                    sfull = f"    –  {_clean_md_inline(sub)}"
                    snl = max(1, math.ceil((_text_ems(sfull) * ss) / usable_w_pt))
                    tot += snl * ss * 1.22 + ssub
            return tot

        while _est_bullets_pt(eff_base, eff_sub, sp_main, sp_sub) > usable_h_pt and eff_base > 8.5:
            eff_base = max(8.5, eff_base * 0.92)
            eff_sub = max(7.5, eff_sub * 0.92)
            sp_main = max(2.0, sp_main * 0.88)
            sp_sub = max(1.5, sp_sub * 0.88)

    first = True
    for b in norm_bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.level = 0
        p.space_after = Pt(sp_main)
        p.line_spacing = 1.22

        r_dot = p.add_run()
        r_dot.text = "•  "
        _set_text_style(r_dot, body_font, eff_base, "#93C5FD" if dark_bg else colors["primary"], bold=True)

        if b["label"]:
            r_lbl = p.add_run()
            r_lbl.text = f"{_clean_md_inline(b['label'])}："
            _set_text_style(r_lbl, body_font, eff_base, "#FFFFFF" if dark_bg else "#111111", bold=True)

        r_txt = p.add_run()
        r_txt.text = _clean_md_inline(b["text"])
        _set_text_style(r_txt, body_font, eff_base, "#F1F5F9" if dark_bg else "#1F1F1F", bold=False)

        for sub in b["sub"]:
            sp = tf.add_paragraph()
            sp.level = 1
            sp.space_after = Pt(sp_sub)
            sp.line_spacing = 1.18
            r_st = sp.add_run()
            r_st.text = f"    –  {_clean_md_inline(sub)}"
            _set_text_style(r_st, body_font, eff_sub, "#CBD5E1" if dark_bg else "#4A4A4A", bold=False)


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
    scale: float = 1.0,
) -> None:
    """Populate clean, unboxed plain academic content inside safe bounding box (x, y, w, h).
    Proportionally scales fonts & spacing for non-standard canvases (e.g. 10x5.62, 6.31x3.55, 28.33x15.94),
    switches to high-contrast light colors on dark backgrounds, and auto-shrinks overflowing text."""
    x, y, w, h = box
    sc = max(0.45, min(2.25, scale))
    dark_bg = _slide_has_dark_background(slide)
    layout = slide_ir.get("layout", "content")
    colors = theme["colors"]
    pri_fg = "#93C5FD" if dark_bg else colors["primary"]
    ink_fg = "#F8FAFC" if dark_bg else "#1A1A1A"
    body_fg = "#E2E8F0" if dark_bg else "#222222"
    muted_fg = "#CBD5E1" if dark_bg else "#595959"
    head_font = theme["typography"]["pptx_heading_font"]
    body_font = theme["typography"]["pptx_body_font"]

    def _fit_tb(bx: float, by: float, bw: float, bh: float, text: str, font: str, base_pt: float, color: str, bold: bool = False, align: PP_ALIGN = PP_ALIGN.LEFT, valign: MSO_ANCHOR = MSO_ANCHOR.TOP, min_pt: float = 8.0) -> Any:
        eff_c = color
        if dark_bg:
            if color == colors["primary"]:
                eff_c = pri_fg
            elif color in ("#1A1A1A", "#1F2328", "#222222", "#333333"):
                eff_c = ink_fg
            elif color in ("#4A4A4A", "#595959"):
                eff_c = muted_fg
        sz = _fit_font_size_for_box(text.splitlines() or [""], max(min_pt, base_pt * sc), bw * 72.0, bh * 72.0, min_pt=min_pt)
        return _add_textbox(slide, bx, by, bw, bh, text, font, sz, eff_c, bold=bold, align=align, valign=valign)

    if layout == "toc":
        items = slide_ir.get("toc_items", [])
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        title_pt = max(11.0, 20.5 * sc)
        desc_pt = max(9.5, 14.5 * sc)
        sp_title = max(4.0, 14.0 * sc)
        sp_desc = max(3.0, 10.0 * sc)
        # Shrink if TOC items exceed box height
        if items and h > 0.5:
            usable_w = max(40.0, w * 72.0 - 12.0)
            usable_h = h * 72.0 * 0.94
            while title_pt > 11.0:
                est = 0.0
                for it in items:
                    est += max(1, math.ceil((_text_ems("00   " + _clean_md_inline(it.get("title", ""))) * title_pt) / usable_w)) * title_pt * 1.3 + sp_title
                    if it.get("desc"):
                        est += max(1, math.ceil((_text_ems("       " + _clean_md_inline(it["desc"])) * desc_pt) / usable_w)) * desc_pt * 1.25 + sp_desc
                if est <= usable_h:
                    break
                title_pt = max(11.0, title_pt * 0.92)
                desc_pt = max(9.5, desc_pt * 0.92)
                sp_title = max(3.0, sp_title * 0.88)
                sp_desc = max(2.0, sp_desc * 0.88)
        for i, item in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(sp_title)
            num = item.get("index") or f"{i + 1:02d}"
            rn = p.add_run()
            rn.text = f"{num}   "
            _set_text_style(rn, head_font, title_pt, pri_fg, bold=True)
            rt = p.add_run()
            rt.text = _clean_md_inline(item.get("title", ""))
            _set_text_style(rt, head_font, title_pt, ink_fg, bold=True)
            if item.get("desc"):
                sp = tf.add_paragraph()
                sp.space_after = Pt(sp_desc)
                rd = sp.add_run()
                rd.text = f"       {_clean_md_inline(item['desc'])}"
                _set_text_style(rd, body_font, desc_pt, muted_fg)

    elif layout == "content":
        cur_y = y
        if slide_ir.get("lead"):
            lead_h = 0.50 * sc
            _fit_tb(x, cur_y, w, lead_h, slide_ir["lead"], body_font, 18.0, "#1A1A1A", bold=True)
            cur_y += lead_h + 0.08 * sc
        note_h = (0.56 * sc) if slide_ir.get("callout") else 0.0
        bl_h = max(0.8 * sc, (y + h) - cur_y - note_h - 0.08 * sc)
        tb = slide.shapes.add_textbox(Inches(x), Inches(cur_y), Inches(w), Inches(bl_h))
        _fill_plain_bullets(tb.text_frame, slide_ir.get("bullets", []), theme, base_size=18.5, sub_size=15.0, box_w_in=w, box_h_in=bl_h, scale=sc, dark_bg=dark_bg)
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _fit_tb(
                x,
                y + h - note_h,
                w,
                note_h,
                f"{co.get('title', '要点')}：{co.get('text', '')}",
                body_font,
                14.5,
                colors["primary"],
            )

    elif layout == "two_column":
        gap = 0.42 * sc
        cw = (w - gap) / 2.0
        note_h = (0.54 * sc) if slide_ir.get("callout") else 0.0
        ch = h - note_h - (0.08 * sc if note_h else 0.0)
        for col_i, side_key in enumerate(("left", "right")):
            blk = slide_ir.get(side_key) or {}
            cx = x + col_i * (cw + gap)
            cy = y
            if blk.get("title"):
                th = 0.42 * sc
                _fit_tb(cx, cy, cw, th, blk["title"], head_font, 18.5, colors["primary"], bold=True)
                cy += th + 0.08 * sc
            if blk.get("text"):
                txh = 0.66 * sc
                _fit_tb(cx, cy, cw, txh, blk["text"], body_font, 16.0, "#222222")
                cy += txh + 0.06 * sc
            rem_h = max(0.7 * sc, (y + ch) - cy)
            if blk.get("bullets"):
                tb = slide.shapes.add_textbox(Inches(cx), Inches(cy), Inches(cw), Inches(rem_h))
                _fill_plain_bullets(tb.text_frame, blk["bullets"], theme, base_size=16.0, sub_size=13.5, box_w_in=cw, box_h_in=rem_h, scale=sc, dark_bg=dark_bg)
            elif blk.get("code"):
                cap_h = (0.32 * sc) if blk.get("caption") else 0.0
                code_h = max(0.7 * sc, rem_h - cap_h - 0.04 * sc)
                _fit_tb(cx, cy, cw, code_h, blk["code"], "Consolas", 13.0, "#1F2328", min_pt=8.0)
                if blk.get("caption"):
                    _fit_tb(cx, y + ch - cap_h, cw, cap_h, blk["caption"], body_font, 12.5, "#595959", align=PP_ALIGN.CENTER, min_pt=8.5)
            elif blk.get("chart") or blk.get("image"):
                img_p = (
                    render_chart_png(blk["chart"], theme, cache_dir, f"s{idx+1}_{side_key}", dark_bg=dark_bg)
                    if blk.get("chart")
                    else resolve_slide_image(blk.get("image"), ir_dir)
                )
                if img_p:
                    cap_h = (0.32 * sc) if blk.get("caption") else 0.0
                    _add_picture_fit(slide, img_p, cx, cy, cw, max(0.7 * sc, rem_h - cap_h - 0.06 * sc))
                    if blk.get("caption"):
                        _fit_tb(cx, y + ch - cap_h, cw, cap_h, blk["caption"], body_font, 12.5, "#595959", align=PP_ALIGN.CENTER, min_pt=8.5)
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _fit_tb(x, y + h - note_h, w, note_h, f"{co.get('title', '注')}：{co.get('text', '')}", body_font, 14.5, colors["primary"])

    elif layout == "cards":
        cards = slide_ir.get("cards", [])
        n = max(1, min(len(cards), 4))
        gap = 0.34 * sc
        cw = (w - gap * (n - 1)) / n
        note_h = (0.54 * sc) if slide_ir.get("callout") else 0.0
        ch = h - note_h - (0.08 * sc if note_h else 0.0)
        for i, c in enumerate(cards[:4]):
            cx = x + i * (cw + gap)
            cy = y
            num_txt = c.get("badge") or f"{i + 1:02d}"
            th = 0.44 * sc
            _fit_tb(cx, cy, cw, th, f"{num_txt}  {c.get('title', '')}", head_font, 18.0, colors["primary"], bold=True)
            cy += th + 0.08 * sc
            if c.get("metric"):
                mh = 0.46 * sc
                _fit_tb(cx, cy, cw, mh, c["metric"], head_font, 22.0, "#1A1A1A", bold=True)
                cy += mh + 0.06 * sc
            rem_h = max(0.6 * sc, (y + ch) - cy)
            if c.get("text"):
                _fit_tb(cx, cy, cw, rem_h, c["text"], body_font, 15.5, "#333333")
            elif c.get("bullets"):
                tb = slide.shapes.add_textbox(Inches(cx), Inches(cy), Inches(cw), Inches(rem_h))
                _fill_plain_bullets(tb.text_frame, c["bullets"], theme, base_size=15.0, sub_size=13.0, box_w_in=cw, box_h_in=rem_h, scale=sc, dark_bg=dark_bg)
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _fit_tb(x, y + h - note_h, w, note_h, f"{co.get('title', '小结')}：{co.get('text', '')}", body_font, 14.5, colors["primary"])

    elif layout == "table":
        tbl_spec = slide_ir.get("table") or {}
        note_h = (0.54 * sc) if slide_ir.get("callout") else 0.0
        cur_y = y
        if tbl_spec.get("caption"):
            caph = 0.34 * sc
            _fit_tb(x, cur_y, w, caph, tbl_spec["caption"], body_font, 13.5, "#4A4A4A", align=PP_ALIGN.CENTER)
            cur_y += caph + 0.06 * sc
        avail_tbl_h = max(1.0 * sc, (y + h) - cur_y - note_h - (0.10 * sc if note_h else 0.04 * sc))
        _add_native_table(
            slide,
            tbl_spec,
            (x, cur_y, w, avail_tbl_h),
            theme,
            header_fill_hex=table_header_fill,
            alt_fill_hex=table_alt_fill,
            scale=sc,
            dark_bg=dark_bg,
        )
        if slide_ir.get("callout"):
            co = slide_ir["callout"]
            _fit_tb(x, y + h - note_h, w, note_h, f"{co.get('title', '结论')}：{co.get('text', '')}", body_font, 14.5, colors["primary"])

    elif layout == "figure":
        fig = slide_ir.get("figure") or {}
        img_p = (
            render_chart_png(fig["chart"], theme, cache_dir, f"s{idx+1}_fig", dark_bg=dark_bg)
            if fig.get("chart")
            else resolve_slide_image(fig.get("path"), ir_dir)
        )
        takeaways = fig.get("takeaways", [])
        cap_h = (0.34 * sc) if fig.get("caption") else 0.0
        if takeaways:
            fig_w = w * 0.58
            side_x = x + fig_w + 0.30 * sc
            side_w = w - fig_w - 0.30 * sc
            if img_p:
                _add_picture_fit(slide, img_p, x, y, fig_w, max(0.8 * sc, h - cap_h - 0.06 * sc))
            if fig.get("caption"):
                _fit_tb(x, y + h - cap_h, fig_w, cap_h, fig["caption"], body_font, 12.5, "#595959", align=PP_ALIGN.CENTER, min_pt=8.5)
            hdr_h = 0.40 * sc
            _fit_tb(side_x, y + 0.04 * sc, side_w, hdr_h, "分析要点", head_font, 18.0, colors["primary"], bold=True)
            bl_y = y + hdr_h + 0.12 * sc
            bl_h = max(0.8 * sc, (y + h) - bl_y)
            tb = slide.shapes.add_textbox(Inches(side_x), Inches(bl_y), Inches(side_w), Inches(bl_h))
            _fill_plain_bullets(tb.text_frame, takeaways, theme, base_size=16.0, sub_size=13.5, box_w_in=side_w, box_h_in=bl_h, scale=sc, dark_bg=dark_bg)
        else:
            if img_p:
                _add_picture_fit(slide, img_p, x, y, w, max(0.8 * sc, h - cap_h - 0.06 * sc))
            if fig.get("caption"):
                _fit_tb(x, y + h - cap_h, w, cap_h, fig["caption"], body_font, 13.0, "#595959", align=PP_ALIGN.CENTER, min_pt=8.5)

    elif layout == "formula":
        fm = slide_ir.get("formula") or {}
        cur_y = y
        note_h = (min(0.50 * sc, h * 0.16)) if fm.get("note") else 0.0
        if fm.get("description"):
            dh = min(0.42 * sc, h * 0.14)
            _fit_tb(x, cur_y, w, dh, fm["description"], body_font, 16.5, "#1A1A1A", bold=True)
            cur_y += dh + 0.06 * sc
        avail_after_desc = max(0.8 * sc, (y + h) - cur_y - note_h)
        eq_h = min(1.25 * sc, max(0.55 * sc, avail_after_desc * 0.34))
        formula_png = _render_formula_png(fm.get("latex", ""), cache_dir)
        if formula_png and formula_png.exists():
            _add_picture_fit(slide, formula_png, x + 0.20 * sc, cur_y, w - 0.40 * sc, eq_h)
        else:
            _fit_tb(x + 0.20 * sc, cur_y, w - 0.40 * sc, eq_h, fm.get("latex", ""), "Consolas", 16.0, "#1A1A1A", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        cur_y += eq_h + 0.12 * sc

        symbols = fm.get("symbols", [])
        if symbols:
            # Wrap symbols as inline math so the post-render pass emits native sub/superscript runs.
            sym_bullets = [
                {"label": f"${str(s.get('symbol', '')).strip().strip('$')}$", "text": s.get("meaning", "")} for s in symbols
            ]
            # Strictly cap sym_h so it NEVER overlaps the bottom note!
            sym_h = max(0.40 * sc, (y + h) - cur_y - note_h - (0.06 * sc if note_h else 0.0))
            tb = slide.shapes.add_textbox(Inches(x), Inches(cur_y), Inches(w), Inches(sym_h))
            _fill_plain_bullets(tb.text_frame, sym_bullets, theme, base_size=15.5, sub_size=13.5, box_w_in=w, box_h_in=sym_h, scale=sc, dark_bg=dark_bg)
        if fm.get("note"):
            _fit_tb(x, y + h - note_h, w, note_h, f"说明：{fm['note']}", body_font, 14.0, "#4A4A4A")

    elif layout == "timeline":
        steps = slide_ir.get("timeline", [])
        bullets = [
            {"label": f"{st.get('period', '')} · {st.get('title', '')}".strip(" ·"), "text": st.get("detail", "")}
            for st in steps
        ]
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        _fill_plain_bullets(tb.text_frame, bullets, theme, base_size=17.5, sub_size=14.5, box_w_in=w, box_h_in=h, scale=sc, dark_bg=dark_bg)

    elif layout == "references":
        refs = slide_ir.get("references", [])
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        ref_lines = []
        for i, r in enumerate(refs):
            cleaned_ref = re.sub(r"^\s*\[\d+\]\s*", "", str(r))
            ref_lines.append(f"[{i + 1}]  {_clean_md_inline(cleaned_ref)}")
        ref_pt = _fit_font_size_for_box(ref_lines, max(9.5, 14.0 * sc), w * 72.0, h * 72.0, min_pt=8.5, line_factor=1.35)
        sp_ref = max(3.0, 8.0 * sc * (ref_pt / max(14.0 * sc, 1.0)))
        for i, line in enumerate(ref_lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(sp_ref)
            p.line_spacing = 1.22
            r = p.add_run()
            r.text = line
            _set_text_style(r, body_font, ref_pt, ink_fg if dark_bg else "#222222")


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

def _split_title_and_body_placeholders(
    slide: Any,
    w_in: float = 13.333,
    h_in: float = 7.5,
) -> tuple[Any | None, list[Any]]:
    """Identify the slide's title placeholder (including custom templates that use a top BODY
    placeholder for the header title, e.g. SJTU `标题和内容`) and return (title_ph, body_phs).
    Deprioritizes tiny decorative badge placeholders (e.g. HDU `01` corner badge) behind main content boxes."""
    sx = w_in / 13.333
    sy = h_in / 7.5
    content_phs: list[Any] = []
    explicit_title = None
    non_text_ph_types = (
        "DATE", "FOOTER", "SLIDE_NUMBER", "HEADER",
        "PICTURE", "MEDIA_CLIP", "CHART", "TABLE", "ORG_CHART", "BITMAP", "SLIDE_IMAGE",
    )
    for ph in slide.placeholders:
        pht = str(ph.placeholder_format.type)
        if any(k in pht for k in non_text_ph_types) or not ph.has_text_frame:
            continue
        if "TITLE" in pht and "SUBTITLE" not in pht and explicit_title is None:
            explicit_title = ph
        else:
            content_phs.append(ph)

    def _is_tiny_badge(p: Any) -> bool:
        pw = (p.width or 0) / 914400.0
        phh = (p.height or 0) / 914400.0
        return pw > 0 and phh > 0 and pw < 1.6 * sx and phh < 1.2 * sy

    content_phs.sort(key=lambda p: (1 if _is_tiny_badge(p) else 0, p.top or 0, p.left or 0))

    if explicit_title is not None:
        return explicit_title, content_phs

    # Custom master layouts (e.g. SJTU L[5]/L[6]) put header title in a top BODY placeholder (top < 1.15 in)
    if content_phs and ((content_phs[0].top or 0) / 914400.0) < 1.15 * sy and ((content_phs[0].height or 0) / 914400.0) < 1.35 * sy:
        return content_phs[0], content_phs[1:]

    return None, content_phs


def _clean_cloned_cover_non_placeholders(
    slide: Any,
    meta: dict[str, Any],
    w_in: float,
    h_in: float,
    has_body_author: bool,
) -> None:
    """Clean or update non-placeholder personal author/date textboxes left on a cloned sample cover
    (e.g. HKU `MIAO Ziliang / Aug 13, 2023` or HKUST-GZ `Created by: Name & Title / Date: xx.xx.xxx`)
    while preserving authentic university emblems, names, and mottos."""
    author = meta.get("author", "")
    advisor = meta.get("advisor", "")
    affiliation = meta_org_unit(meta)
    date = meta.get("date", "")
    brand_kw = (
        "university", "college", "institute", "school of", "academy",
        "大学", "学院", "研究院", "实验室", "校训", "自强", "明德", "求是", "博学", "厚德", "笃行", "饮水思源",
    )
    month_pat = r"\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+20\d{2}\b"
    personal_pat = re.compile(
        r"created\s+by|name\s*&\s*title|your\s+name|presenter|date\s*:|xx\.xx|xxx|汇报人|答辩人|主讲人|演讲人|述职人|分享人|指导教师|导师|所属部门|汇报部门|"
        + month_pat
        + r"|\b20[12]\d[.\-/年]\d{1,2}",
        re.IGNORECASE,
    )
    for sh in _iter_all_shapes(slide.shapes):
        if getattr(sh, "is_placeholder", False) or not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if not txt or _is_vertical_brand_label(sh) or _is_slide_number_shape(sh):
            continue
        low = txt.lower()
        if any(k in low or k in txt for k in brand_kw):
            continue
        t_in = (sh.top or 0) / 914400.0
        sw_in = (sh.width or 0) / 914400.0
        sh_in = (sh.height or 0) / 914400.0
        is_personal = bool(personal_pat.search(txt))
        is_bottom_author_box = (t_in > h_in * 0.70 and len(txt) <= 60 and len(txt.splitlines()) <= 3)
        if not (is_personal or is_bottom_author_box):
            continue
        if "created by" in low or "汇报人" in txt or "name & title" in low or not has_body_author:
            lines = []
            if author:
                lines.append(f"{author}（指导教师：{advisor}）" if advisor else author)
            if affiliation and not has_body_author:
                lines.append(affiliation)
            if date:
                lines.append(date)
            _replace_text_preserve_style(
                sh,
                lines if lines else "",
                fit_width_pt=sw_in * 72.0,
                fit_height_pt=sh_in * 72.0,
                min_sz_pt=9.5,
            )
        else:
            # Author/date already displayed inside cover placeholders (e.g. HKU Slide 0) -> remove template creator's personal sign-off
            _replace_text_preserve_style(sh, "")


def _render_slide_master_layout(
    prs: Presentation,
    slide_ir: dict[str, Any],
    idx: int,
    meta: dict[str, Any],
    theme: dict[str, Any],
    ir_dir: Path,
    cache_dir: Path,
    orig_cover_slide: Any | None = None,
    resolved_layout_map: dict[str, int] | None = None,
) -> Any:
    layout_map = resolved_layout_map if resolved_layout_map is not None else (theme.get("pptx", {}).get("layout_map") or {})
    all_layouts = _all_slide_layouts(prs)
    n_layouts = len(all_layouts)

    def pick(role: str) -> Any:
        li = layout_map.get(role)
        if li is not None and 0 <= li < n_layouts:
            return all_layouts[li]
        return all_layouts[min(1, n_layouts - 1)]

    role = slide_ir.get("layout", "content")
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    sx = w_in / 13.333
    sy = h_in / 7.5
    scale = max(0.45, min(2.25, min(sx, sy)))

    def _set_ph_text_fit(ph: Any, lines_or_str: str | list[str], default_pt: float = 20.0, min_pt: float = 10.5, force_color: str | None = None) -> None:
        text_lines = lines_or_str.splitlines() if isinstance(lines_or_str, str) else list(lines_or_str)
        text_str = "\n".join(text_lines)
        ph.text = text_str
        pw_pt = ((ph.width or 0) / 914400.0) * 72.0
        ph_pt = ((ph.height or 0) / 914400.0) * 72.0
        try:
            ph.text_frame.word_wrap = True
            ph.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        except Exception:
            pass
        fitted = None
        if pw_pt > 20.0 and ph_pt > 12.0:
            f_val = _fit_font_size_for_box(text_lines, default_pt, pw_pt, ph_pt, min_pt=min_pt)
            if f_val < default_pt - 0.5:
                fitted = f_val
        if fitted is not None or force_color:
            for p in ph.text_frame.paragraphs:
                for r in p.runs:
                    if fitted is not None:
                        r.font.size = Pt(fitted)
                    if force_color:
                        r.font.color.rgb = _rgb(force_color)

    def _disable_ph_bullets(ph: Any) -> None:
        """Turn off inherited body bullets (<a:buNone/>) on cover/closing metadata boxes."""
        try:
            for p in ph.text_frame.paragraphs:
                pPr = p._p.get_or_add_pPr()
                for tag in ("a:buChar", "a:buAutoNum", "a:buBlip"):
                    old = pPr.find(qn(tag))
                    if old is not None:
                        pPr.remove(old)
                if pPr.find(qn("a:buNone")) is None:
                    etree.SubElement(pPr, qn("a:buNone"))
                pPr.attrib["marL"] = "0"
                pPr.attrib["indent"] = "0"
        except Exception:
            pass

    def _separate_overlapping_ph(title_ph: Any, body_ph: Any, slide_obj: Any | None = None) -> None:
        """If a template's secondary cover/section placeholder overlaps the TITLE box
        (common in LibreOffice-exported .otp -> .pptx templates), move body_ph cleanly below title_ph
        (and below any thin horizontal accent rule immediately beneath the title)."""
        if title_ph is None or body_ph is None:
            return
        tl, tt = (title_ph.left or 0) / 914400.0, (title_ph.top or 0) / 914400.0
        tw, th = (title_ph.width or 0) / 914400.0, (title_ph.height or 0) / 914400.0
        bl, bt = (body_ph.left or 0) / 914400.0, (body_ph.top or 0) / 914400.0
        bw, bh = (body_ph.width or 0) / 914400.0, (body_ph.height or 0) / 914400.0
        x_ov = min(tl + tw, bl + bw) - max(tl, bl)
        y_ov = min(tt + th, bt + bh) - max(tt, bt)
        if x_ov > 0.1 * sx and y_ov > 0.1 * sy:
            anchor_bot = tt + th
            if slide_obj is not None:
                try:
                    for cont in (slide_obj.shapes, slide_obj.slide_layout.shapes):
                        for lsh in cont:
                            if getattr(lsh, "is_placeholder", False):
                                continue
                            lt = (lsh.top or 0) / 914400.0
                            lh = (lsh.height or 0) / 914400.0
                            lw = (lsh.width or 0) / 914400.0
                            if lh < 0.15 * sy and lw > 2.5 * sx and (tt + th - 0.15 * sy) <= lt <= (tt + th + 0.55 * sy):
                                anchor_bot = max(anchor_bot, lt + lh)
                except Exception:
                    pass
            new_t = min(h_in - 1.15 * sy, anchor_bot + 0.20 * sy)
            new_h = max(0.85 * sy, h_in - new_t - 0.35 * sy)
            try:
                body_ph.left = Inches(tl)
                body_ph.width = Inches(max(2.5 * sx, tw))
                body_ph.top = Inches(new_t)
                body_ph.height = Inches(new_h)
            except Exception:
                pass

    def _clamp_title_ph_in_slide(tph: Any) -> None:
        """Clamp master Title placeholders authored past slide edges (e.g. SHZU Title 1 at x=9.3,
        or PresentationGO closing Title at y=-0.22)."""
        if tph is None:
            return
        tl = (tph.left or 0) / 914400.0
        tt = (tph.top or 0) / 914400.0
        tw = (tph.width or 0) / 914400.0
        if tt < 0.15 * sy:
            try:
                tph.top = Inches(0.22 * sy)
            except Exception:
                pass
        if tl + tw > w_in - 0.15 * sx:
            if tl > w_in * 0.55:
                # Shift left so title has readable room inside slide (e.g. SHZU Title 1 at x=9.30!)
                new_w = min(tw, w_in * 0.55)
                new_l = max(0.5 * sx, w_in - 0.45 * sx - new_w)
                try:
                    tph.left = Inches(new_l)
                    tph.width = Inches(new_w)
                except Exception:
                    pass
            else:
                try:
                    tph.width = Inches(max(2.0 * sx, w_in - 0.35 * sx - tl))
                except Exception:
                    pass

    # 1. Cover & Closing
    if role in ("cover", "closing"):
        if role == "cover" and orig_cover_slide is not None:
            # Preserve slide-level logos/decorations authored directly on Slide 1 (e.g. SJTU white logo & motto)
            slide = _clone_slide(prs, orig_cover_slide)
        else:
            use_role = "closing" if (role == "closing" and "closing" in layout_map) else "cover"
            slide = prs.slides.add_slide(pick(use_role))
        title_ph, bodies = _split_title_and_body_placeholders(slide, w_in, h_in)
        used: set[int] = set()
        dark_cover = _slide_has_dark_background(slide)
        cover_sub_fg = "#E2E8F0" if dark_cover else None

        if role == "cover":
            if title_ph is None and not bodies and orig_cover_slide is not None:
                # Cloned cover authored with free textboxes rather than SlideLayout placeholders (e.g. MUC/AHU/SNNU)
                _fill_cloned_cover(slide, slide_ir, meta, 1, w_in=w_in, h_in=h_in)
                return slide
            title_txt = slide_ir.get("title") or meta.get("title", "")
            author_line = meta.get("author", "") + (f"（指导教师：{meta['advisor']}）" if meta.get("advisor") else "")
            meta_line = " · ".join(p for p in [meta_org_unit(meta), meta.get("date", "")] if p)
            sub_line = slide_ir.get("subtitle") or meta.get("subtitle", "")
            if title_ph is not None:
                box_w_pt = ((title_ph.width or 0) / 914400.0) * 72.0
                box_h_pt = ((title_ph.height or 0) / 914400.0) * 72.0
                if orig_cover_slide is not None:
                    _replace_text_preserve_style(
                        title_ph,
                        title_txt,
                        fit_width_pt=box_w_pt,
                        fit_height_pt=box_h_pt,
                        min_sz_pt=max(16.0, 22.0 * scale),
                    )
                else:
                    _set_ph_text_fit(title_ph, title_txt, default_pt=max(26.0, 40.0 * scale), min_pt=max(16.0, 20.0 * scale))
                used.add(title_ph.placeholder_format.idx)
            has_body_author = False
            if title_ph is None and not bodies:
                # Master cover layout had zero text placeholders (e.g. BIT/WHUT/CUGB/SNNU/SWPU) -> clean synthesized cover text!
                head_font = theme["typography"]["pptx_heading_font"]
                body_font = theme["typography"]["pptx_body_font"]
                pri = "#FFFFFF" if dark_cover else theme["colors"]["primary"]
                t_sz = _fit_font_size_for_box([title_txt], max(20.0, 32.0 * scale), (w_in - 1.6 * sx) * 72.0, 1.5 * sy * 72.0, min_pt=16.0)
                _add_textbox(slide, 0.8 * sx, 2.2 * sy, w_in - 1.6 * sx, 1.5 * sy, title_txt, head_font, t_sz, pri, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
                info_lines = "\n".join(p for p in [sub_line, author_line, meta_line] if p)
                if info_lines:
                    _add_textbox(slide, 1.0 * sx, 4.1 * sy, w_in - 2.0 * sx, 1.4 * sy, info_lines, body_font, max(11.0, 15.0 * scale), "#E2E8F0" if dark_cover else "#333333", align=PP_ALIGN.CENTER)
                has_body_author = True
            elif title_ph is None and bodies:
                # Cover layout only has BODY placeholders -> put title in bodies[0], metadata in bodies[1] (or appended)
                _set_ph_text_fit(bodies[0], title_txt, default_pt=max(22.0, 34.0 * scale), min_pt=max(15.0, 18.0 * scale))
                used.add(bodies[0].placeholder_format.idx)
                if len(bodies) >= 2:
                    _set_ph_text_fit(bodies[1], [p for p in [sub_line, author_line, meta_line] if p], default_pt=max(13.0, 18.0 * scale), min_pt=max(10.0, 11.5 * scale), force_color=cover_sub_fg)
                    used.add(bodies[1].placeholder_format.idx)
                has_body_author = True
            elif len(bodies) >= 2:
                # Two-slot cover (e.g. SJTU 1_封面 / UM 标题: BODY 0 = subtitle/author, BODY 1 = affiliation/date)
                p0_txt = f"{sub_line}  ·  {meta.get('author', '')}" if sub_line else author_line
                p1_txt = meta_line or meta.get("date", "")
                if orig_cover_slide is not None:
                    _replace_text_preserve_style(
                        bodies[0],
                        p0_txt,
                        fit_width_pt=((bodies[0].width or 0) / 914400.0) * 72.0,
                        fit_height_pt=((bodies[0].height or 0) / 914400.0) * 72.0,
                        min_sz_pt=max(10.0, 12.0 * scale),
                    )
                    _replace_text_preserve_style(
                        bodies[1],
                        p1_txt,
                        fit_width_pt=((bodies[1].width or 0) / 914400.0) * 72.0,
                        fit_height_pt=((bodies[1].height or 0) / 914400.0) * 72.0,
                        min_sz_pt=max(10.0, 12.0 * scale),
                    )
                else:
                    _separate_overlapping_ph(title_ph, bodies[0], slide)
                    _set_ph_text_fit(bodies[0], p0_txt, default_pt=max(14.0, 20.0 * scale), min_pt=max(10.0, 11.5 * scale), force_color=cover_sub_fg)
                    _set_ph_text_fit(bodies[1], p1_txt, default_pt=max(13.0, 18.0 * scale), min_pt=max(10.0, 11.0 * scale), force_color=cover_sub_fg)
                    _disable_ph_bullets(bodies[0])
                    _disable_ph_bullets(bodies[1])
                used.add(bodies[0].placeholder_format.idx)
                used.add(bodies[1].placeholder_format.idx)
                has_body_author = True
            elif len(bodies) == 1:
                body_lines = [p for p in [sub_line, author_line, meta_line] if p]
                _separate_overlapping_ph(title_ph, bodies[0], slide)
                if orig_cover_slide is not None:
                    _replace_text_preserve_style(
                        bodies[0],
                        body_lines,
                        fit_width_pt=((bodies[0].width or 0) / 914400.0) * 72.0,
                        fit_height_pt=((bodies[0].height or 0) / 914400.0) * 72.0,
                        min_sz_pt=max(10.0, 11.5 * scale),
                    )
                else:
                    _set_ph_text_fit(bodies[0], body_lines, default_pt=max(13.0, 16.5 * scale), min_pt=max(10.0, 11.5 * scale), force_color=cover_sub_fg)
                    _disable_ph_bullets(bodies[0])
                used.add(bodies[0].placeholder_format.idx)
                has_body_author = True
            if orig_cover_slide is not None:
                _clean_cloned_cover_non_placeholders(slide, meta, w_in, h_in, has_body_author)
        else:
            contact = slide_ir.get("contact") or {}
            def_c_title, def_c_sub = default_closing_texts(meta)
            c_title = slide_ir.get("title") or def_c_title
            c_sub = slide_ir.get("subtitle") or contact.get("thanks_text") or def_c_sub
            c_meta = "  |  ".join(p for p in [meta.get("author", ""), meta_org_unit(meta), contact.get("email", ""), contact.get("github", "")] if p)
            if title_ph is not None:
                _clamp_title_ph_in_slide(title_ph)
                _set_ph_text_fit(title_ph, c_title, default_pt=max(24.0, 38.0 * scale), min_pt=max(16.0, 20.0 * scale))
                used.add(title_ph.placeholder_format.idx)
                if len(bodies) >= 2:
                    _separate_overlapping_ph(title_ph, bodies[0], slide)
                    _set_ph_text_fit(bodies[0], c_sub, default_pt=max(14.0, 20.0 * scale), min_pt=max(10.0, 11.5 * scale), force_color=cover_sub_fg)
                    _set_ph_text_fit(bodies[1], c_meta, default_pt=max(12.0, 16.0 * scale), min_pt=max(9.5, 10.5 * scale), force_color=cover_sub_fg)
                    _disable_ph_bullets(bodies[0])
                    _disable_ph_bullets(bodies[1])
                    used.add(bodies[0].placeholder_format.idx)
                    used.add(bodies[1].placeholder_format.idx)
                elif bodies:
                    _separate_overlapping_ph(title_ph, bodies[0], slide)
                    _set_ph_text_fit(bodies[0], [p for p in [c_sub, c_meta] if p], default_pt=max(13.0, 16.5 * scale), min_pt=max(9.5, 11.0 * scale), force_color=cover_sub_fg)
                    _disable_ph_bullets(bodies[0])
                    used.add(bodies[0].placeholder_format.idx)
            elif bodies:
                # Single-placeholder dedicated closing layout (e.g. SJTU L[10] 封底)
                _set_ph_text_fit(bodies[0], [p for p in [c_title, c_sub] if p], default_pt=max(18.0, 26.0 * scale), min_pt=max(12.0, 14.0 * scale), force_color=cover_sub_fg)
                used.add(bodies[0].placeholder_format.idx)
            else:
                # Closing layout has zero text placeholders (e.g. SEU/XMU/BUCT/CUGB/NJMU blank closing layout)
                head_font = theme["typography"]["pptx_heading_font"]
                body_font = theme["typography"]["pptx_body_font"]
                pri = "#FFFFFF" if dark_cover else theme["colors"]["primary"]
                _add_textbox(slide, 1.0 * sx, 2.5 * sy, w_in - 2.0 * sx, 1.0 * sy, c_title, head_font, max(22.0, 34.0 * scale), pri, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
                _add_textbox(slide, 1.0 * sx, 3.65 * sy, w_in - 2.0 * sx, 0.55 * sy, c_sub, body_font, max(12.0, 17.0 * scale), "#E2E8F0" if dark_cover else "#444444", align=PP_ALIGN.CENTER)
                if c_meta:
                    _add_textbox(slide, 1.0 * sx, 4.45 * sy, w_in - 2.0 * sx, 0.45 * sy, c_meta, body_font, max(10.5, 13.5 * scale), "#CBD5E1" if dark_cover else "#595959", align=PP_ALIGN.CENTER)

        _remove_unused_placeholders(slide, used)
        return slide

    def _layout_chrome_margins(sl: Any) -> tuple[float, float, float]:
        """Return (banner_bottom, left_sidebar_right, top_right_logo_left) from slide_layout & slide_master."""
        bb = 0.0
        left_sb = 0.0
        right_logo = w_in - 0.65 * sx
        try:
            for container in (sl.slide_layout.shapes, sl.slide_layout.slide_master.shapes):
                for lsh in container:
                    if getattr(lsh, "is_placeholder", False):
                        continue
                    ll = (lsh.left or 0) / 914400.0
                    lt = (lsh.top or 0) / 914400.0
                    lw = (lsh.width or 0) / 914400.0
                    lh = (lsh.height or 0) / 914400.0
                    if lw > w_in * 0.78 and lh > h_in * 0.65:
                        continue
                    # Top full/wide header banner OR top-band decorative text label (e.g. SWPU layout `目录`/`CONTENTS`)
                    if lt < 0.45 * sy and 0.35 * sy < lh < 2.2 * sy and lw > w_in * 0.45:
                        bb = max(bb, lt + lh)
                    elif lsh.has_text_frame and lsh.text_frame.text.strip() and lt < 1.0 * sy and lh < 1.2 * sy and ll < w_in * 0.65:
                        bb = max(bb, lt + lh)
                    # Left vertical decorative panel (e.g. SJTU `1_目录-1` left panel 0..3.56 in)
                    if ll < 0.25 * sx and 0.6 * sx < lw < 4.5 * sx and lh > 4.8 * sy:
                        left_sb = max(left_sb, ll + lw)
                    # Top-right localized logo (e.g. NEU `图片 8` at x=12.09)
                    if lt < 1.2 * sy and lh < 1.5 * sy and ll > w_in * 0.60 and lw < w_in * 0.38:
                        right_logo = min(right_logo, ll)
        except Exception:
            pass
        return bb, left_sb, right_logo

    # 2. TOC
    if role == "toc" and "toc" in layout_map:
        slide = prs.slides.add_slide(pick("toc"))
        title_ph, bodies = _split_title_and_body_placeholders(slide, w_in, h_in)
        used = set()
        if title_ph is not None:
            _clamp_title_ph_in_slide(title_ph)
            title_ph.text = slide_ir.get("title") or "目录"
            used.add(title_ph.placeholder_format.idx)
        toc_raw = slide_ir.get("toc_items", [])
        if len(bodies) >= 3:
            slot_bodies = sorted(bodies, key=lambda p: (p.top or 0, p.left or 0))
            for i, it in enumerate(toc_raw[: len(slot_bodies)]):
                slot_bodies[i].text = _clean_md_inline(it.get("title", ""))
                used.add(slot_bodies[i].placeholder_format.idx)
        elif bodies:
            toc_items = [
                {"label": it.get("index", ""), "text": it.get("title", ""), "sub": [it["desc"]] if it.get("desc") else []}
                for it in toc_raw
            ]
            _fill_native_placeholder(bodies[0].text_frame, toc_items)
            used.add(bodies[0].placeholder_format.idx)
        else:
            # TOC layout has NO body placeholder (e.g. SJTU `1_目录-1`, NEU `目录`, BJUT, BUPT, BFSU, FZU):
            banner_bot, left_sb, right_logo = _layout_chrome_margins(slide)
            t_bot = ((title_ph.top or 0) + (title_ph.height or 0)) / 914400.0 if title_ph is not None else 0.0
            left_x = max(0.85 * sx, left_sb + 0.45 * sx)
            top_y = max(1.30 * sy, banner_bot + 0.22 * sy, t_bot + 0.22 * sy)
            if title_ph is None:
                t_w = max(3.5 * sx, right_logo - left_x - 0.25 * sx)
                _add_textbox(slide, left_x, max(0.42 * sy, top_y - 0.72 * sy), t_w, 0.56 * sy, slide_ir.get("title") or "目录", theme["typography"]["pptx_heading_font"], max(16.0, 24.0 * scale), theme["colors"]["primary"], bold=True)
            _populate_plain_body(
                slide,
                slide_ir,
                idx,
                theme,
                ir_dir,
                cache_dir,
                (left_x, top_y, max(3.5 * sx, w_in - left_x - 0.75 * sx), max(1.8 * sy, h_in - top_y - 0.75 * sy)),
                scale=scale,
            )
        _remove_unused_placeholders(slide, used)
        return slide

    # 3. Section divider
    if role == "section":
        slide = prs.slides.add_slide(pick("section"))
        title_ph, bodies = _split_title_and_body_placeholders(slide, w_in, h_in)
        used = set()
        sec_title = slide_ir.get("title", "")
        sec_sub = slide_ir.get("subtitle", "")
        sec_dark = _slide_has_dark_background(slide)
        if title_ph is not None:
            _clamp_title_ph_in_slide(title_ph)
            _set_ph_text_fit(title_ph, sec_title, default_pt=max(22.0, 34.0 * scale), min_pt=max(16.0, 18.0 * scale))
            used.add(title_ph.placeholder_format.idx)
            if bodies and sec_sub:
                _separate_overlapping_ph(title_ph, bodies[0], slide)
                _set_ph_text_fit(bodies[0], sec_sub, default_pt=max(13.0, 18.0 * scale), min_pt=max(10.5, 11.5 * scale), force_color="#E2E8F0" if sec_dark else None)
                _disable_ph_bullets(bodies[0])
                used.add(bodies[0].placeholder_format.idx)
        elif bodies:
            _set_ph_text_fit(bodies[0], [p for p in [sec_title, sec_sub] if p], default_pt=max(20.0, 30.0 * scale), min_pt=max(14.0, 16.0 * scale), force_color="#F8FAFC" if sec_dark else None)
            used.add(bodies[0].placeholder_format.idx)
        else:
            _add_textbox(slide, 0.9 * sx, 2.7 * sy, w_in - 1.8 * sx, 1.1 * sy, sec_title, theme["typography"]["pptx_heading_font"], max(20.0, 32.0 * scale), "#FFFFFF" if sec_dark else theme["colors"]["primary"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
            if sec_sub:
                _add_textbox(slide, 0.9 * sx, 3.95 * sy, w_in - 1.8 * sx, 0.65 * sy, sec_sub, theme["typography"]["pptx_body_font"], max(12.0, 16.5 * scale), "#E2E8F0" if sec_dark else "#555555", align=PP_ALIGN.CENTER)
        _remove_unused_placeholders(slide, used)
        return slide

    # 4. Content / Cards / Timeline / References -> native content placeholder (with plain-body fallback if layout lacks a body slot!)
    if role in ("content", "cards", "timeline", "references"):
        slide = prs.slides.add_slide(pick("content"))
        title_ph, bodies = _split_title_and_body_placeholders(slide, w_in, h_in)
        used = set()
        if title_ph is not None:
            _clamp_title_ph_in_slide(title_ph)
            _set_ph_text_fit(
                title_ph,
                slide_ir.get("title", ""),
                default_pt=max(16.0, 26.0 * scale),
                min_pt=max(12.0, 15.0 * scale),
            )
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
        # Layout had NO usable body placeholder (e.g. MUC/NEU/BJFU/CUC/HAINANU): populate clean body instead of blank slide!
        banner_bot, left_sb, right_logo = _layout_chrome_margins(slide)
        left_x = max(0.64 * sx, left_sb + 0.35 * sx)
        t_bot = ((title_ph.top or 0) + (title_ph.height or 0)) / 914400.0 if title_ph is not None else 0.0
        if title_ph is None:
            t_y = max(0.32 * sy, banner_bot + 0.12 * sy) if banner_bot > 0 else 0.32 * sy
            t_w = max(3.5 * sx, right_logo - left_x - 0.25 * sx)
            t_sz = _fit_font_size_for_box([slide_ir.get("title", "")], max(15.0, 23.0 * scale), t_w * 72.0, 0.60 * sy * 72.0, min_pt=12.0, max_lines=1)
            _add_textbox(slide, left_x, t_y, t_w, 0.60 * sy, slide_ir.get("title", ""), theme["typography"]["pptx_heading_font"], t_sz, theme["colors"]["primary"], bold=True)
            t_bot = t_y + 0.60 * sy
        top_y = max(1.18 * sy, banner_bot + 0.16 * sy, t_bot + 0.18 * sy)
        _remove_unused_placeholders(slide, used)
        _populate_plain_body(
            slide,
            slide_ir,
            idx,
            theme,
            ir_dir,
            cache_dir,
            (left_x, top_y, max(3.5 * sx, w_in - left_x - 0.64 * sx), max(1.5 * sy, h_in - top_y - 0.68 * sy)),
            scale=scale,
        )
        return slide

    def _is_real_col_slot(p: Any) -> bool:
        pw = (p.width or 0) / 914400.0
        phh = (p.height or 0) / 914400.0
        # Reject tiny decorative corner badges (e.g. HDU `01` badge 0.8x0.6 in) as column/figure slots!
        if pw > 0 and phh > 0 and (pw < 2.2 * sx or phh < 1.8 * sy):
            return False
        return True

    # 5. Two-column -> native `比较` or `两栏内容` when layout actually has >=2 real body/object column slots
    if role == "two_column":
        left_blk = slide_ir.get("left") or {}
        right_blk = slide_ir.get("right") or {}
        use_comparison = "comparison" in layout_map and bool(left_blk.get("title") or right_blk.get("title"))
        cand_layout = pick("comparison" if use_comparison else "two_column")
        cand_objects = [p for p in cand_layout.placeholders if "OBJECT" in str(p.placeholder_format.type) and _is_real_col_slot(p)]
        cand_bodies = [p for p in cand_layout.placeholders if "BODY" in str(p.placeholder_format.type) and _is_real_col_slot(p)]
        if len(cand_objects) >= 2 or (not use_comparison and len(cand_objects) + len(cand_bodies) >= 2):
            slide = prs.slides.add_slide(cand_layout)
            title_ph, rest = _split_title_and_body_placeholders(slide, w_in, h_in)
            used = set()
            if title_ph is not None:
                title_ph.text = slide_ir.get("title", "")
                used.add(title_ph.placeholder_format.idx)
            real_rest = [p for p in rest if _is_real_col_slot(p)]
            bodies_h = sorted([p for p in rest if "BODY" in str(p.placeholder_format.type)], key=lambda p: p.left or 0)
            objects = sorted([p for p in real_rest if "OBJECT" in str(p.placeholder_format.type)], key=lambda p: p.left or 0)
            col_slots = objects if len(objects) >= 2 else sorted(real_rest, key=lambda p: p.left or 0)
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
                                (obj_ph.left or 0) / 914400.0,
                                (obj_ph.top or 0) / 914400.0,
                                (obj_ph.width or 0) / 914400.0,
                                (obj_ph.height or 0) / 914400.0,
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
            _populate_plain_body(
                slide,
                slide_ir,
                idx,
                theme,
                ir_dir,
                cache_dir,
                (0.64 * sx, 1.38 * sy, w_in - 1.28 * sx, max(1.5 * sy, h_in - 2.08 * sy)),
                scale=scale,
            )
            _remove_unused_placeholders(slide, used)
            return slide

    # 6. Figure -> native `两栏内容` when layout has >=2 real body/object/picture column slots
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
            cand_slots = [
                p for p in cand_layout.placeholders
                if any(k in str(p.placeholder_format.type) for k in ("BODY", "OBJECT", "PICTURE")) and _is_real_col_slot(p)
            ]
            if len(cand_slots) >= 2:
                slide = prs.slides.add_slide(cand_layout)
                title_ph, rest = _split_title_and_body_placeholders(slide, w_in, h_in)
                used = set()
                if title_ph is not None:
                    title_ph.text = slide_ir.get("title", "")
                    used.add(title_ph.placeholder_format.idx)
                real_rest = sorted([p for p in rest if _is_real_col_slot(p)], key=lambda p: p.left or 0)
                if len(real_rest) >= 2:
                    left_ph, right_ph = real_rest[0], real_rest[1]
                    if img_p:
                        _add_picture_fit(
                            slide,
                            img_p,
                            (left_ph.left or 0) / 914400.0,
                            (left_ph.top or 0) / 914400.0,
                            (left_ph.width or 0) / 914400.0,
                            (left_ph.height or 0) / 914400.0,
                        )
                        _remove_shape(left_ph)
                    _fill_native_placeholder(right_ph.text_frame, takeaways, lead="分析要点")
                    used.add(right_ph.placeholder_format.idx)
                    _remove_unused_placeholders(slide, used)
                    return slide
                _populate_plain_body(
                    slide,
                    slide_ir,
                    idx,
                    theme,
                    ir_dir,
                    cache_dir,
                    (0.64 * sx, 1.38 * sy, w_in - 1.28 * sx, max(1.5 * sy, h_in - 2.08 * sy)),
                    scale=scale,
                )
                _remove_unused_placeholders(slide, used)
                return slide

    # 7. Table / Formula / Two-column-on-single-canvas / Fallback -> native title_only or content layout bounds
    target_role = "title_only" if "title_only" in layout_map else "content"
    slide = prs.slides.add_slide(pick(target_role))
    title_ph, bodies = _split_title_and_body_placeholders(slide, w_in, h_in)
    used = set()
    bottom_guard = 0.68 * sy
    banner_bottom, left_sb, _ = _layout_chrome_margins(slide)
    min_top_y = max(1.12 * sy, banner_bottom + 0.16 * sy)
    left_x = max(0.64 * sx, left_sb + 0.35 * sx)
    body_box = (left_x, max(1.32 * sy, min_top_y), w_in - left_x - 0.64 * sx, max(1.5 * sy, h_in - max(1.32 * sy, min_top_y) - bottom_guard))
    t_bottom = 0.0
    if title_ph is not None:
        _clamp_title_ph_in_slide(title_ph)
        # Shrink long titles on Step 7 slides (e.g. NBU 10x5.62 Slide 8) so wrapped titles never graze body content!
        _set_ph_text_fit(
            title_ph,
            slide_ir.get("title", ""),
            default_pt=max(16.0, 26.0 * scale),
            min_pt=max(12.0, 15.0 * scale),
        )
        used.add(title_ph.placeholder_format.idx)
        t_left = (title_ph.left or 0) / 914400.0
        t_right = t_left + (title_ph.width or 0) / 914400.0
        if 0.45 * sx <= t_left <= 3.0 * sx:
            left_x = max(left_x, t_left)
        right_edge = w_in - 0.64 * sx
        if (left_x + 5.5 * sx) <= t_right <= (w_in - 0.45 * sx):
            right_edge = min(right_edge, max(t_right, w_in * 0.72))
        t_bottom = ((title_ph.top or 0) + (title_ph.height or 0)) / 914400.0
        # If title is long and still likely wraps onto 2 lines inside a narrow 1-line placeholder, add small vertical buffer
        extra_wrap_pad = 0.22 * sy if len(slide_ir.get("title", "")) > 18 and ((title_ph.height or 0) / 914400.0) < 0.85 * sy else 0.0
        top_y = max(min_top_y, t_bottom + 0.18 * sy + extra_wrap_pad)
        avail_h = max(1.4 * sy, h_in - top_y - bottom_guard)
        body_box = (left_x, top_y, max(3.5 * sx, right_edge - left_x), avail_h)
    elif slide_ir.get("title"):
        # Master layout lacks a Title placeholder on Step 7 (e.g. CUC/SNNU/HAINANU/SWPU) -> synthesize clean header title!
        _, _, right_logo = _layout_chrome_margins(slide)
        t_y = max(0.32 * sy, banner_bottom + 0.12 * sy) if banner_bottom > 0 else 0.32 * sy
        t_w = max(3.5 * sx, right_logo - left_x - 0.25 * sx)
        t_sz = _fit_font_size_for_box([slide_ir["title"]], max(15.0, 23.0 * scale), t_w * 72.0, None, min_pt=max(13.0, 17.0 * scale), max_lines=1)
        _add_textbox(slide, left_x, t_y, t_w, 0.58 * sy, slide_ir["title"], theme["typography"]["pptx_heading_font"], t_sz, theme["colors"]["primary"], bold=True)
        t_bottom = t_y + 0.58 * sy
        top_y = max(min_top_y, t_bottom + 0.16 * sy)
        avail_h = max(1.4 * sy, h_in - top_y - bottom_guard)
        body_box = (left_x, top_y, w_in - left_x - 0.64 * sx, avail_h)
    if bodies:
        b0 = bodies[0]
        b_left = max(0.35 * sx, left_sb + 0.25 * sx, (b0.left or 0) / 914400.0)
        b_top = max(min_top_y, t_bottom + 0.18 * sy + (0.22 * sy if title_ph is not None and len(slide_ir.get("title", "")) > 18 and ((title_ph.height or 0) / 914400.0) < 0.85 * sy else 0.0), (b0.top or 0) / 914400.0)
        b_w = min(w_in - b_left - 0.35 * sx, (b0.width or 0) / 914400.0)
        b_h = min((b0.height or 0) / 914400.0, max(1.4 * sy, h_in - b_top - bottom_guard))
        if b_w > 2.2 * sx and b_h > 1.4 * sy:
            body_box = (b_left, b_top, b_w, b_h)
        for b in bodies:
            _remove_shape(b)
    _remove_unused_placeholders(slide, used)
    _populate_plain_body(slide, slide_ir, idx, theme, ir_dir, cache_dir, body_box, scale=scale)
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
        if _safe_shape_type(sh) == MSO_SHAPE_TYPE.GROUP:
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


def _set_shape_uniform_font_pt(shape: Any, target_pt: float) -> None:
    """Apply an exact uniform font size (in pt) to every text run inside a shape."""
    if not shape.has_text_frame or target_pt <= 0:
        return
    sz_str = str(int(round(target_pt * 100)))
    txBody = shape.text_frame._txBody
    for p_el in txBody.findall(qn("a:p")):
        for r_el in p_el.findall(qn("a:r")):
            rPr = r_el.find(qn("a:rPr"))
            if rPr is None:
                rPr = etree.Element(qn("a:rPr"))
                r_el.insert(0, rPr)
            rPr.attrib["sz"] = sz_str


def _unify_row_font_sizes(row_entries: list[tuple[Any, float, float, float | None, float]], y_tol: float) -> None:
    """Group sibling single-line pills/meta boxes sitting on the same horizontal row with similar
    original template font sizes and unify their fitted size to the row minimum."""
    valid = [(sh, by, bh, pt, orig_pt) for sh, by, bh, pt, orig_pt in row_entries if pt is not None and pt > 0]
    if len(valid) < 2:
        return
    groups: list[list[tuple[Any, float, float, float, float]]] = []
    for item in sorted(valid, key=lambda x: x[1]):
        placed = False
        for g in groups:
            o_ratio = max(item[4], g[0][4]) / max(min(item[4], g[0][4]), 1.0)
            if abs(item[1] - g[0][1]) <= y_tol and abs(item[2] - g[0][2]) <= max(0.20, y_tol) and o_ratio <= 1.35:
                g.append(item)
                placed = True
                break
        if not placed:
            groups.append([item])
    for g in groups:
        if len(g) >= 2:
            uni_pt = min(x[3] for x in g)
            for sh, _, _, pt, _ in g:
                if pt > uni_pt + 0.2:
                    _set_shape_uniform_font_pt(sh, uni_pt)


def _replace_text_preserve_style(
    shape: Any,
    lines: str | list[str],
    fit_width_pt: float | None = None,
    fit_height_pt: float | None = None,
    min_sz_pt: float = 11.0,
    max_lines: int | None = None,
    max_sz_pt: float | None = None,
) -> float | None:
    """Replace a shape's text while keeping the template's exact <a:pPr> and <a:rPr> XML,
    auto-shrinking font size cleanly if text would overflow fit_width_pt or fit_height_pt.
    Returns the effective first-line font size in pt (when known)."""
    if not shape.has_text_frame:
        return None
    txBody = shape.text_frame._txBody
    existing_ps = txBody.findall(qn("a:p"))
    if not existing_ps:
        shape.text_frame.text = lines if isinstance(lines, str) else "\n".join(lines)
        return None

    # Ensure word wrap is enabled so long strings never run horizontally off-slide
    bodyPr = txBody.find(qn("a:bodyPr"))
    if bodyPr is not None and fit_width_pt is not None:
        bodyPr.set("wrap", "square")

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

    clean_lines = [_clean_md_inline(ln) for ln in line_list]

    # Compute uniform fitted font size across all lines if bounding dimensions or max_sz_pt were provided
    fitted_sz_0: int | None = None
    fitted_sz_1: int | None = None
    r0 = style0[1]
    r1 = style1[1]
    orig0_pt = (int(r0.attrib["sz"]) / 100.0) if (r0 is not None and "sz" in r0.attrib) else None
    effective_pt: float | None = orig0_pt

    if (fit_width_pt and fit_width_pt > 20.0) or max_sz_pt is not None:
        # When placeholders inherit font size from slide_layout/slide_master (no explicit `sz` on <a:rPr>,
        # e.g. HKU Slide 0 `标题 1` or HKUST-GZ `Title 1`), infer inherited size so height-fit STILL runs!
        if orig0_pt is None:
            try:
                if getattr(shape, "is_placeholder", False):
                    pht = str(shape.placeholder_format.type)
                    if "CENTER_TITLE" in pht:
                        orig0_pt = 48.0
                    elif "TITLE" in pht and "SUBTITLE" not in pht:
                        orig0_pt = 30.0
                    else:
                        orig0_pt = 18.0
                else:
                    orig0_pt = 18.0
            except Exception:
                orig0_pt = 20.0
        orig1_pt = (int(r1.attrib["sz"]) / 100.0) if (r1 is not None and "sz" in r1.attrib) else orig0_pt
        if orig0_pt is not None:
            start_pt = min(orig0_pt, max_sz_pt) if max_sz_pt is not None else orig0_pt
            if fit_width_pt and fit_width_pt > 20.0:
                new0_pt = _fit_font_size_for_box(
                    clean_lines,
                    start_pt,
                    box_w_pt=fit_width_pt,
                    box_h_pt=fit_height_pt,
                    min_pt=min(min_sz_pt, start_pt),
                    max_lines=max_lines,
                )
            else:
                new0_pt = start_pt
            effective_pt = new0_pt
            if new0_pt < orig0_pt - 0.3 or (max_sz_pt is not None and orig0_pt > max_sz_pt + 0.3):
                fitted_sz_0 = int(round(new0_pt * 100))
                if orig1_pt is not None:
                    ratio = new0_pt / max(orig0_pt, 1.0)
                    fitted_sz_1 = int(round(max(min(min_sz_pt, orig1_pt), orig1_pt * ratio) * 100))

    for i, clean_line in enumerate(clean_lines):
        pPr_tpl, rPr_tpl = style0 if i == 0 else style1
        p_el = etree.SubElement(txBody, qn("a:p"))
        if pPr_tpl is not None:
            p_el.append(copy.deepcopy(pPr_tpl))
        r_el = etree.SubElement(p_el, qn("a:r"))
        target_sz = fitted_sz_0 if i == 0 else fitted_sz_1
        if rPr_tpl is not None:
            rPr_copy = copy.deepcopy(rPr_tpl)
            if target_sz is not None:
                rPr_copy.attrib["sz"] = str(target_sz)
            r_el.append(rPr_copy)
        elif target_sz is not None:
            rPr_new = etree.Element(qn("a:rPr"), attrib={"sz": str(target_sz)})
            r_el.append(rPr_new)
        t_el = etree.SubElement(r_el, qn("a:t"))
        t_el.text = clean_line
    return effective_pt


def _is_decorative_text_shape(sh: Any, sw_in: float, sh_in: float, txt: str, w_in: float, h_in: float) -> bool:
    """Detect giant decorative geometric shapes or punctuation dividers that must never be
    treated as editable TOC/Section content slots (e.g. CQU `Parallelogram 9` with stray `'v'`
    or `TextBox 8` with `'——————————'`)."""
    compact = re.sub(r"\s+", "", txt)
    if not compact:
        return True
    if re.fullmatch(r"[\-—–_=~·•.。|/\\*+]+", compact):
        return True
    sy = h_in / 7.5
    sx = w_in / 13.333
    if _safe_shape_type(sh) == MSO_SHAPE_TYPE.AUTO_SHAPE:
        if sh_in > 3.0 * sy or (sw_in > 6.0 * sx and sh_in > 2.5 * sy):
            return True
    if len(compact) == 1 and compact.isascii() and compact.isalpha():
        return True
    return False


def _is_vertical_brand_label(sh: Any) -> bool:
    """Detect vertical sidebar school labels like PKU/FDU's narrow vertical university tab."""
    w = (sh.width or 0) / 914400.0
    h = (sh.height or 0) / 914400.0
    if w < 0.95 and h > 2.4:
        return True
    if w < 0.45 and h > 1.25:
        txt = sh.text_frame.text.strip().lower() if sh.has_text_frame else ""
        if any(k in txt for k in ("university", "college", "institute", "大学", "学院")):
            return True
    return False


def _is_brand_logo_caption(txt: str, by: float, bh: float, h_in: float) -> bool:
    """Protect small university-name captions embedded inside top/bottom header logo groups
    (e.g. 'FUDAN UNIVERSITY' under the calligraphy wordmark) from being overwritten as subtitles."""
    sy = h_in / 7.5
    t = txt.strip()
    low = t.lower()
    if len(t) > 48:
        return False
    in_header_or_footer = (by < 1.55 * sy) or (by > h_in - 1.15 * sy)
    if not in_header_or_footer or bh > 0.55 * sy:
        return False
    if re.search(r"\b(university|institute\s+of|college\s+of)\b", low) and not any(
        k in low for k in ("title", "subtitle", "template", "report", "defense", "thesis", "name", "department")
    ):
        return True
    return False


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
    nav_labels = _hint("nav_placeholder_texts")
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
        elif sh.name in _hint("page_counter_shape_names") or re.fullmatch(r"\d+\s*/\s*\d+", txt):
            _replace_text_preserve_style(sh, f"{page_idx + 1} / {total}")
        elif _is_slide_number_shape(sh):
            _replace_text_preserve_style(sh, str(page_idx + 1))
        elif re.fullmatch(r"0[1-9]", txt) and (sh.top / 914400.0) < 1.1 and (sh.left / 914400.0) < 2.2:
            _replace_text_preserve_style(sh, f"{max(1, sec_counter):02d}")


def _fill_cloned_cover(
    slide: Any,
    slide_ir: dict[str, Any],
    meta: dict[str, Any],
    total: int,
    w_in: float = 13.333,
    h_in: float = 7.5,
) -> None:
    title = slide_ir.get("title") or meta.get("title", "")
    subtitle = slide_ir.get("subtitle") or meta.get("subtitle", "")
    author = meta.get("author", "")
    advisor = meta.get("advisor", "")
    department = meta.get("department", "")
    organization = meta.get("organization", "")
    affiliation = meta_org_unit(meta)
    date = meta.get("date", "")
    version = meta.get("version", "")
    confidentiality = meta.get("confidentiality", "")
    sx = w_in / 13.333
    sy = h_in / 7.5
    scale = max(0.45, min(2.25, min(sx, sy)))

    candidates: list[tuple[Any, tuple[float, float, float, float], float]] = []
    title_done = False
    title_final_pt: float | None = None
    sub_done = False
    sub_shapes: list[tuple[Any, float | None]] = []
    meta_row_shapes: list[tuple[Any, float, float, float | None, float]] = []
    author_done = False
    advisor_done = False
    dept_done = False
    date_done = False

    # Detect if a large right-side visual photo/shape occupies the right half (e.g. HUST Slide 1),
    # so widening a left-half cover title box never crosses over into the right-side photo!
    right_half_wall = w_in - 0.45 * sx
    for sh, (bx, by, bw, bh), _, _ in _iter_shapes_with_boxes(slide.shapes):
        if _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE and bx > w_in * 0.42 and bw > w_in * 0.28 and bh > h_in * 0.45:
            right_half_wall = min(right_half_wall, bx - 0.20 * sx)

    def _safe_widen_cover_box(sh: Any, bx: float, bw: float, target_w_in: float, cur_sx: float = 1.0) -> float:
        if abs(cur_sx - 1.0) > 0.02:
            return bw
        max_right = right_half_wall if (bx + bw) <= (right_half_wall + 0.35 * sx) else (w_in - 0.45 * sx)
        avail_span = max(bw, max_right - 0.45 * sx)
        tw = min(target_w_in, avail_span)
        if bw < tw:
            delta = tw - bw
            new_l = max(0.45 * sx, min(bx - delta / 2.0, max_right - tw))
            sh.left = Inches(new_l)
            sh.width = Inches(tw)
            return tw
        return bw

    def _clamp_box_in_slide(sh: Any, bx: float, bw: float, cur_sx: float = 1.0) -> float:
        """Clamp overly-wide template textboxes (e.g. Xidian 22.79 in, FZU 7.64 in at x=6.81) inside slide width."""
        if cur_sx < 0.05 or bx >= w_in - 0.5 * sx:
            return bw
        max_w = max(1.2 * sx, (w_in - 0.35 * sx) - max(bx, 0.35 * sx))
        if (bx + bw) > (w_in - 0.20 * sx) and bw > max_w:
            try:
                sh.width = int(round((max_w * 914400.0) / cur_sx))
                return max_w
            except Exception:
                pass
        return bw

    sample_junk_pat = re.compile(
        r"lorem\s+ipsum|输入文本|请输入文本|商业计划书|参考左侧|"
        r"\[演示主题或项目名称\]|\[一句话说明[^\]]*\]|\[项目或来源[^\]]*\]|\[联系方式[^\]]*\]|"
        r"简约高级\s*·\s*通用演示模板",
        re.IGNORECASE,
    )

    for sh, (bx, by, bw, bh), cur_sx, _ in _iter_shapes_with_boxes(slide.shapes):
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if not txt:
            continue
        if _is_off_canvas(bx, by, bw, bh, w_in, h_in, sh.name):
            continue
        if _is_vertical_brand_label(sh) or _is_brand_logo_caption(txt, by, bh, h_in) or "designed by" in txt.lower():
            continue
        if _is_slide_number_shape(sh):
            _replace_text_preserve_style(sh, "1")
            continue

        bw = _clamp_box_in_slide(sh, bx, bw, cur_sx)
        box_w_pt = bw * 72.0
        box_h_pt = bh * 72.0

        if sample_junk_pat.search(txt):
            _replace_text_preserve_style(sh, "")
            continue

        # Multi-line combined info box (academic OR corporate: 汇报人/主讲人 + 院系/部门/单位/导师/日期)
        presenter_kw = ("汇报人", "主讲人", "演讲人", "答辩人", "分享人", "述职人", "报告人")
        matched_pres = next((k for k in presenter_kw if k in txt), None)
        if matched_pres and (any(k in txt for k in ("院系", "学院", "部门", "团队", "单位", "公司", "导师", "指导教师", "日期", "日    期", "时间")) or "\n" in txt):
            lines = [f"{matched_pres}：{author}"] if author else []
            if affiliation and any(k in txt for k in ("部门", "团队", "项目组", "事业部", "科室")):
                d_lbl = next((k for k in ("所属部门", "汇报部门", "部门", "团队", "项目组", "事业部", "科室") if k in txt), "部门")
                lines.append(f"{d_lbl}：{department or affiliation}")
                dept_done = True
            elif organization and any(k in txt for k in ("单位", "公司", "机构")):
                o_lbl = next((k for k in ("单位", "公司", "机构") if k in txt), "单位")
                lines.append(f"{o_lbl}：{organization}")
                dept_done = True
            elif affiliation and ("院系" in txt or "学院" in txt):
                lines.append(f"院系：{affiliation}")
            if advisor and ("导师" in txt or "指导教师" in txt or "指导老师" in txt):
                lines.append(f"导师：{advisor}")
                advisor_done = True
            if date:
                lines.append(f"日期：{date}" if ("日期" in txt or "日    期" in txt) else (f"时间：{date}" if "时间" in txt else date))
            _replace_text_preserve_style(sh, lines, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.5)
            author_done = date_done = True
            continue

        if not title_done and (
            "主标题" in txt
            or "作品名称" in txt
            or "论文题目" in txt
            or "演示稿主题" in txt
            or "通用模板" in txt
            or "汇报模板" in txt
            or "工作总结" in txt
            or "工作汇报" in txt
            or "年终总结" in txt
            or "述职报告" in txt
            or "项目汇报" in txt
            or "方案汇报" in txt
            or "点击输入标题" in txt
            or "请输入标题" in txt
            or "请在此位置添加" in txt
            or "主题明确，重点突出" in txt
            or (sh.name in _hint("cover_title_shape_names") and not re.search(r"names|department|20\d\d|date|author", txt, re.IGNORECASE))
            or txt.strip().lower() in ("title", "presentation title", "click to add title")
            or txt.strip().lower().startswith("presentation title")
        ):
            title_final_pt = _replace_text_preserve_style(
                sh, title, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=16.0 * scale, max_sz_pt=42.0 * scale
            )
            title_done = True
            continue
        if re.search(r"xxx学院|xxx专业|xxx公司|xxx部门|输入您的公司名称|general\s+reporting|ppt\s+defense\s+template", txt, re.IGNORECASE):
            val = organization if ("公司" in txt and organization) else (department if ("部门" in txt and department) else (subtitle if not sub_done else ""))
            sp = _replace_text_preserve_style(sh, val, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.5 * scale, max_sz_pt=24.0 * scale)
            if val == subtitle and not sub_done:
                sub_shapes.append((sh, sp))
                sub_done = True
            continue
        if not sub_done and (
            "副标题" in txt
            or "用清楚的层级，组织内容与证据" in txt
            or txt.strip().lower() in ("subtitle", "sub-title", "click to add subtitle")
            or "course, event" in txt.lower()
            or (sh.name in _hint("cover_subtitle_shape_names") and "副标题" in txt)
        ):
            sub_str = f"{subtitle}  ·  指导教师：{advisor}" if (advisor and subtitle and not advisor_done) else subtitle
            sp = _replace_text_preserve_style(sh, sub_str, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=11.0 * scale, max_sz_pt=24.0 * scale)
            sub_shapes.append((sh, sp))
            sub_done = True
            continue
        if matched_pres:
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            used_pt = _replace_text_preserve_style(
                sh,
                f"{matched_pres}：{author}" if author else "",
                fit_width_pt=box_w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=box_h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                meta_row_shapes.append((sh, by, bh, used_pt, orig_sz))
            author_done = True
            continue
        if "姓名" in txt and ("团队" in txt or "部门" in txt or "日期" in txt):
            info = "  ·  ".join(p for p in [author, affiliation, date] if p)
            _replace_text_preserve_style(sh, info, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.5)
            author_done = dept_done = date_done = True
            continue
        # Workplace department / team / organization / version / confidentiality cover fields
        dept_kw = ("所属部门", "汇报部门", "部门", "团队", "项目组", "事业部", "科室", "单位", "公司", "机构")
        matched_dept = next((k for k in dept_kw if k in txt and len(txt) < 36 and not any(t in txt for t in ("标题", "主题", "总结", "汇报", "报告", "模板"))), None)
        if matched_dept:
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            dept_val = (organization if matched_dept in ("单位", "公司", "机构") else department) or affiliation or organization
            used_pt = _replace_text_preserve_style(
                sh,
                f"{matched_dept}：{dept_val}" if dept_val else "",
                fit_width_pt=box_w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=box_h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                meta_row_shapes.append((sh, by, bh, used_pt, orig_sz))
            dept_done = True
            continue
        if any(k in txt for k in ("版本号", "版本")) and len(txt) < 24:
            v_lbl = "版本号" if "版本号" in txt else "版本"
            _replace_text_preserve_style(sh, f"{v_lbl}：{version}" if version else (date if date else ""), fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=9.5)
            continue
        if any(k in txt for k in ("密级", "保密级别")) and len(txt) < 24:
            c_lbl = "保密级别" if "保密级别" in txt else "密级"
            _replace_text_preserve_style(sh, f"{c_lbl}：{confidentiality}" if confidentiality else "", fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=9.5)
            continue
        # English multi-line presenter/date/department cover boxes (e.g. CUHK `Names\nOctober 30, 2024\nDepartment...`, PolyU `Name   Student ID`)
        if re.search(r"\bnames\b|\bstudent\s*id\b|\bpresenter\b", txt, re.IGNORECASE):
            if "\n" in txt or "department" in txt.lower() or re.search(r"20\d\d", txt):
                lines = [p for p in [author + (f"（指导教师：{advisor}）" if advisor else ""), affiliation, date] if p]
                _replace_text_preserve_style(sh, lines, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.5)
                author_done = date_done = True
                if advisor:
                    advisor_done = True
            else:
                info = "  ·  ".join(p for p in [author, affiliation] if p)
                _replace_text_preserve_style(sh, info, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.5)
                author_done = True
            continue
        if txt.strip().lower() in ("date", "date:", "yyyy-mm-dd"):
            _replace_text_preserve_style(sh, date, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.5)
            date_done = True
            continue
        # Check 指导教师/指导老师/导师 BEFORE generic `xxx` catch-all so `指导教师：xxx` / `指导老师：xxx` maps cleanly!
        if any(k in txt for k in ("指导教师", "指导老师", "导师")):
            adv_lbl = "指导老师" if "指导老师" in txt else ("指导教师" if "指导教师" in txt else "导师")
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            used_pt = _replace_text_preserve_style(
                sh,
                f"{adv_lbl}：{advisor}" if advisor else affiliation,
                fit_width_pt=box_w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=box_h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                meta_row_shapes.append((sh, by, bh, used_pt, orig_sz))
            advisor_done = True
            continue
        if (("年" in txt and "月" in txt) or "时间" in txt or "日期" in txt or re.search(r"202[0-9xX]", txt)) and len(txt) < 30 and not any(k in txt for k in ("主题", "标题", "论文", "设计", "研究")):
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            used_pt = _replace_text_preserve_style(
                sh,
                f"时间：{date}" if "时间" in txt else (f"日期：{date}" if "日期" in txt else date),
                fit_width_pt=box_w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=box_h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                meta_row_shapes.append((sh, by, bh, used_pt, orig_sz))
            date_done = True
            continue
        if not title_done and (
            (re.fullmatch(r"[xX×_—\-·\s]{4,}", txt) and _get_shape_font_sz(sh) >= 2600)
            or (
                re.search(r"xxx", txt, re.IGNORECASE)
                and (_get_shape_font_sz(sh) >= 2600 or re.search(r"设计|研究|实现|题目|标题|论文|汇报|报告|模板", txt))
                and not re.search(r"汇报人|答辩人|姓名|导师|指导教师|学号|学院|班级|专业", txt)
            )
        ):
            if bw < 9.5 * sx and len(title) > 12:
                bw = _safe_widen_cover_box(sh, bx, bw, 10.8 * sx, cur_sx)
                box_w_pt = bw * 72.0
            _replace_text_preserve_style(sh, title, fit_width_pt=box_w_pt, fit_height_pt=max(box_h_pt, 1.3 * sy * 72.0), min_sz_pt=16.0)
            title_done = True
            continue
        if re.search(r"xxx|姓名|作者|学号|your\s+name", txt, re.IGNORECASE):
            if not author_done:
                info = "  ·  ".join(p for p in [author, affiliation, date] if p)
                _replace_text_preserve_style(sh, info, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.0)
                author_done = date_done = True
            elif not advisor_done:
                _replace_text_preserve_style(sh, f"指导教师：{advisor}" if advisor else (affiliation if affiliation else ""), fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.0)
                advisor_done = True
            elif not date_done:
                _replace_text_preserve_style(sh, date, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=10.0)
                date_done = True
            else:
                _replace_text_preserve_style(sh, "")
            continue

        candidates.append((sh, (bx, by, bw, bh), cur_sx))

    # Generic fallback for remaining cover title / subtitle boxes (PKU, ZJU, FDU, CQU, or any BYOT school!)
    candidates.sort(key=lambda item: (-_get_shape_font_sz(item[0]), item[1][1]))
    for sh, (bx, by, bw, bh), cur_sx in candidates:
        box_w_pt = bw * 72.0
        box_h_pt = bh * 72.0
        if not title_done:
            if bw < 10.8 * sx and len(title) > 14:
                bw = _safe_widen_cover_box(sh, bx, bw, 11.2 * sx, cur_sx)
                box_w_pt = bw * 72.0
            title_final_pt = _replace_text_preserve_style(
                sh, title, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=16.0 * scale, max_sz_pt=42.0 * scale
            )
            title_done = True
        elif not sub_done:
            sp = _replace_text_preserve_style(sh, subtitle, fit_width_pt=box_w_pt, fit_height_pt=box_h_pt, min_sz_pt=11.0 * scale, max_sz_pt=24.0 * scale)
            sub_shapes.append((sh, sp))
            sub_done = True

    # Enforce clear cover title > subtitle typographic hierarchy (never allow subtitle >= title, e.g. USTC/ZJU)
    if title_final_pt is not None and title_final_pt > 14.0:
        sub_cap = max(12.0 * scale, title_final_pt * 0.78)
        for sub_sh, sub_pt in sub_shapes:
            if sub_pt is not None and sub_pt > sub_cap + 0.3:
                _set_shape_uniform_font_pt(sub_sh, sub_cap)

    # Unify sibling pills/meta tags sitting on the same horizontal row (e.g. FDU 3 pills, ZJU presenter/advisor)
    _unify_row_font_sizes(meta_row_shapes, y_tol=0.22 * sy)

    # Safety net: if cloned cover slide had ZERO text boxes (e.g. XJTU/HFUT background-image-only Slide 0),
    # synthesize crisp centered cover title + author/date so Slide 1 is NEVER empty!
    if not title_done:
        scale = max(0.45, min(2.25, min(sx, sy)))
        t_sz = _fit_font_size_for_box([title], max(20.0, 32.0 * scale), (w_in - 1.6 * sx) * 72.0, 1.5 * sy * 72.0, min_pt=16.0)
        _add_textbox(slide, 0.8 * sx, 2.2 * sy, w_in - 1.6 * sx, 1.5 * sy, title, "Microsoft YaHei", t_sz, "#1A1A1A", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        author_line = author + (f"（指导教师：{advisor}）" if advisor else "")
        meta_line = " · ".join(p for p in [affiliation, date] if p)
        info_lines = "\n".join(p for p in [subtitle, author_line, meta_line] if p)
        if info_lines:
            _add_textbox(slide, 1.0 * sx, 4.1 * sy, w_in - 2.0 * sx, 1.4 * sy, info_lines, "Microsoft YaHei", max(11.0, 15.0 * scale), "#333333", align=PP_ALIGN.CENTER)


def _fill_cloned_toc(
    slide: Any,
    slide_ir: dict[str, Any],
    w_in: float = 13.333,
    h_in: float = 7.5,
) -> bool:
    """Populate a cloned TOC prototype slide in-place with collision-aware box sizing.
    Returns True if >= min(3, len(items)) TOC slots were filled, else False so caller can
    fall back cleanly to a content chrome slide rather than dropping TOC items."""
    items = slide_ir.get("toc_items", [])
    all_entries = _iter_shapes_with_boxes(slide.shapes)
    all_text = " ".join(sh.text_frame.text for sh, _, _, _ in all_entries if sh.has_text_frame)
    sx = w_in / 13.333
    sy = h_in / 7.5

    # Case A: USTC-style PART 1..5 + 章节一..五
    if "章节一" in all_text or "PART 1" in all_text:
        slot_markers = ("章节一", "章节二", "章节三", "章节四", "章节五")
        part_markers = ("PART 1", "PART 2", "PART 3", "PART 4", "PART 5")
        filled = 0
        ustc_toc_shapes: list[tuple[Any, float | None]] = []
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
            for sub, (_, _, sbw, sbh), _, _ in _iter_shapes_with_boxes([sh]):
                if not sub.has_text_frame:
                    continue
                t = sub.text_frame.text.strip()
                for si, sm in enumerate(slot_markers):
                    if sm in t and si < len(items):
                        pt = _replace_text_preserve_style(
                            sub,
                            items[si].get("title", ""),
                            fit_width_pt=sbw * 72.0,
                            fit_height_pt=sbh * 72.0,
                            min_sz_pt=12.0,
                        )
                        ustc_toc_shapes.append((sub, pt))
                        filled += 1
        pts = [pt for _, pt in ustc_toc_shapes if pt is not None and pt > 0]
        if len(pts) >= 2:
            uni_pt = min(pts)
            for sub, pt in ustc_toc_shapes:
                if pt is not None and pt > uni_pt + 0.2:
                    _set_shape_uniform_font_pt(sub, uni_pt)
        return filled >= min(3, len(items))

    # Case B: Generic TOC slide (e.g. ZJU, FDU, WHU, CQU, or any BYOT university TOC!)
    desc_entries: list[tuple[Any, tuple[float, float, float, float], float, float]] = []
    item_entries: list[tuple[Any, tuple[float, float, float, float], float, float]] = []
    # Track ALL visible text/badge boxes on the slide as collision obstacles!
    obstacle_boxes: list[tuple[Any, tuple[float, float, float, float]]] = []

    for sh, (bx, by, bw, bh), cur_sx, cur_sy in all_entries:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if not t:
            continue
        if _is_off_canvas(bx, by, bw, bh, w_in, h_in, sh.name):
            continue
        compact = re.sub(r"\s+", "", t).lower()
        if not _is_decorative_text_shape(sh, bw, bh, t, w_in, h_in):
            obstacle_boxes.append((sh, (bx, by, bw, bh)))
        if compact in ("目录", "contents", "outline", "content", "context") or re.fullmatch(r"0?[1-9]", compact):
            continue
        if _is_slide_number_shape(sh) or _is_vertical_brand_label(sh) or _is_brand_logo_caption(t, by, bh, h_in):
            continue
        if _is_decorative_text_shape(sh, bw, bh, t, w_in, h_in):
            if _safe_shape_type(sh) == MSO_SHAPE_TYPE.AUTO_SHAPE and len(compact) == 1 and compact.isalpha():
                _replace_text_preserve_style(sh, "")
            continue
        if any(k in t for k in ("点击此处添加", "单击此处添加", "click to add", "在此输入", "输入文本", "lorem ipsum", "这里是正文", "此处添加", "请在此输入", "输入相关内容")):
            desc_entries.append((sh, (bx, by, bw, bh), cur_sx, cur_sy))
        else:
            item_entries.append((sh, (bx, by, bw, bh), cur_sx, cur_sy))

    # Separate bilingual duplicate subtitle labels (e.g. CQU Slide 1: 4 CJK titles + 4 English sub-labels)
    cjk_entries = [e for e in item_entries if re.search(r"[\u4e00-\u9fff]", e[0].text_frame.text)]
    ascii_entries = [e for e in item_entries if e not in cjk_entries]
    if len(cjk_entries) >= 3 and len(ascii_entries) >= 3:
        item_entries = cjk_entries
        if not desc_entries:
            desc_entries = ascii_entries

    if len(item_entries) < min(3, len(items)):
        return False

    # Sort by TRUE slide-space Y then X!
    item_entries.sort(key=lambda e: (round(e[1][1], 2), round(e[1][0], 2)))
    desc_entries.sort(key=lambda e: (round(e[1][1], 2), round(e[1][0], 2)))

    row_gaps = [
        item_entries[i + 1][1][1] - item_entries[i][1][1]
        for i in range(len(item_entries) - 1)
        if item_entries[i + 1][1][1] - item_entries[i][1][1] > 0.35 * sy
    ]
    typical_row_gap = min(row_gaps) if row_gaps else 1.2 * sy

    def _collision_safe_widen(sh: Any, bx: float, by: float, bw: float, bh: float, cur_sx: float, want_w: float) -> float:
        """Expand a narrow TOC box ONLY into verified obstacle-free space (rightward or leftward),
        never overlapping number badges ('01'..'04'), sibling TOC items, or slide edges."""
        # Never mutate coordinates inside scaled/rotated/flipped GROUP coordinate systems (e.g. CSU/GDUT!)
        if cur_sx < 0.05 or (abs(cur_sx - 1.0) > 0.02 and (bx < 0.5 * sx or bx + bw > w_in - 0.5 * sx)):
            return bw
        # First clamp overly-wide boxes that already extend past the right edge of the slide
        if (bx + bw) > (w_in - 0.25 * sx):
            clamped_w = max(1.0 * sx, (w_in - 0.35 * sx) - bx)
            if clamped_w < bw:
                try:
                    sh.width = int(round((clamped_w * 914400.0) / cur_sx))
                    bw = clamped_w
                except Exception:
                    pass
            return bw
        if bw >= want_w:
            return bw
        my_yc = by + bh / 2.0
        left_wall = 0.45 * sx
        right_wall = w_in - 0.45 * sx
        for osh, (ox, oy, ow, oh) in obstacle_boxes:
            if osh is sh:
                continue
            # Check vertical overlap on the same row band (generous tolerance catches staggered circles like YNU 02/04!)
            if abs((oy + oh / 2.0) - my_yc) < max(bh, oh, 0.85 * sy) * 0.95:
                if (ox + ow) <= bx + 0.12 * sx:
                    left_wall = max(left_wall, ox + ow + 0.16 * sx)
                elif ox >= (bx + bw) - 0.12 * sx:
                    right_wall = min(right_wall, ox - 0.16 * sx)
                else:
                    return bw
        free_left = max(0.0, bx - left_wall)
        free_right = max(0.0, right_wall - (bx + bw))
        need = want_w - bw
        # Check paragraph alignment to prefer natural expansion direction
        is_right_aligned = False
        try:
            al = sh.text_frame.paragraphs[0].alignment
            is_right_aligned = (al == PP_ALIGN.RIGHT)
        except Exception:
            pass
        if is_right_aligned and free_left >= 0.30 * sx:
            add_l = min(need, free_left)
            new_bx = bx - add_l
            new_bw = bw + add_l
            try:
                sh.left = int(round((sh.left or 0) - (add_l * 914400.0) / cur_sx))
                sh.width = int(round((sh.width or 0) + (add_l * 914400.0) / cur_sx))
                obstacle_boxes.append((sh, (new_bx, by, new_bw, bh)))
                return new_bw
            except Exception:
                return bw
        elif free_right >= 0.30 * sx and (free_right >= free_left or not is_right_aligned):
            add_r = min(need, free_right)
            new_bw = bw + add_r
            try:
                sh.width = int(round((sh.width or 0) + (add_r * 914400.0) / cur_sx))
                obstacle_boxes.append((sh, (bx, by, new_bw, bh)))
                return new_bw
            except Exception:
                return bw
        elif free_left >= 0.35 * sx:
            add_l = min(need, free_left)
            new_bx = bx - add_l
            new_bw = bw + add_l
            try:
                sh.left = int(round((sh.left or 0) - (add_l * 914400.0) / cur_sx))
                sh.width = int(round((sh.width or 0) + (add_l * 914400.0) / cur_sx))
                obstacle_boxes.append((sh, (new_bx, by, new_bw, bh)))
                return new_bw
            except Exception:
                return bw
        return bw

    filled_title_shapes: list[tuple[Any, float | None]] = []
    for i, (sh, (bx, by, bw, bh), cur_sx, cur_sy) in enumerate(item_entries):
        if i < len(items):
            title_txt = items[i].get("title", "")
            eff_w = _collision_safe_widen(sh, bx, by, bw, bh, cur_sx, want_w=3.4 * sx) if len(title_txt) > 5 else bw
            # If a matching subtitle box sits slightly inside this title box's bottom padding (e.g. NWAFU/USTB/SWJTU),
            # trim height cleanly to avoid vertical box overlap!
            eff_h = bh
            if i < len(desc_entries):
                _, (dbx, dby, dbw, _), _, _ = desc_entries[i]
                if abs(dbx - bx) < 1.2 * sx and by < dby < (by + bh) and (dby - by) >= 0.24 * sy:
                    eff_h = dby - by - 0.02 * sy
                    if cur_sy > 0.05:
                        try:
                            sh.height = int(round((eff_h * 914400.0) / cur_sy))
                        except Exception:
                            pass
            max_h_in = min(eff_h if eff_h > 0.25 * sy else typical_row_gap * 0.72, typical_row_gap * 0.72)
            t_pt = _replace_text_preserve_style(
                sh,
                title_txt,
                fit_width_pt=eff_w * 72.0,
                fit_height_pt=max_h_in * 72.0,
                min_sz_pt=10.5,
                max_lines=2 if max_h_in >= 0.72 * sy else 1,
            )
            filled_title_shapes.append((sh, t_pt))
        else:
            _replace_text_preserve_style(sh, "")

    # Unify all TOC title font sizes on the slide (prevents e.g. ZJU item 1 at 33pt vs item 2 at 23pt)
    t_pts = [pt for _, pt in filled_title_shapes if pt is not None and pt > 0]
    if len(t_pts) >= 2:
        uni_t_pt = min(t_pts)
        for sh, pt in filled_title_shapes:
            if pt is not None and pt > uni_t_pt + 0.2:
                _set_shape_uniform_font_pt(sh, uni_t_pt)

    filled_desc_shapes: list[tuple[Any, float | None]] = []
    for i, (sh, (bx, by, bw, bh), cur_sx, _) in enumerate(desc_entries):
        if i < len(items) and items[i].get("desc"):
            eff_w = _collision_safe_widen(sh, bx, by, bw, bh, cur_sx, want_w=3.4 * sx)
            d_pt = _replace_text_preserve_style(
                sh,
                items[i].get("desc", ""),
                fit_width_pt=eff_w * 72.0,
                fit_height_pt=max(0.28 * sy, bh) * 72.0,
                min_sz_pt=9.5,
                max_lines=1,
            )
            filled_desc_shapes.append((sh, d_pt))
        else:
            _replace_text_preserve_style(sh, "")

    d_pts = [pt for _, pt in filled_desc_shapes if pt is not None and pt > 0]
    if len(d_pts) >= 2:
        uni_d_pt = min(d_pts)
        for sh, pt in filled_desc_shapes:
            if pt is not None and pt > uni_d_pt + 0.2:
                _set_shape_uniform_font_pt(sh, uni_d_pt)
    return True


def _fill_cloned_section(
    slide: Any,
    slide_ir: dict[str, Any],
    sec_counter: int,
    w_in: float = 13.333,
    h_in: float = 7.5,
) -> None:
    title = slide_ir.get("title", "")
    sx = w_in / 13.333
    sy = h_in / 7.5
    title_candidates: list[tuple[Any, tuple[float, float, float, float]]] = []

    for sh, (bx, by, bw, bh), _, _ in _iter_shapes_with_boxes(slide.shapes):
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if not txt or _is_off_canvas(bx, by, bw, bh, w_in, h_in, sh.name) or _is_vertical_brand_label(sh) or _is_brand_logo_caption(txt, by, bh, h_in) or _is_slide_number_shape(sh):
            continue
        compact = re.sub(r"\s+", "", txt)
        if _is_decorative_text_shape(sh, bw, bh, txt, w_in, h_in):
            if _safe_shape_type(sh) == MSO_SHAPE_TYPE.AUTO_SHAPE and len(compact) == 1 and compact.isalpha():
                _replace_text_preserve_style(sh, "")
            continue
        if txt.upper().startswith("PART"):
            _replace_text_preserve_style(sh, f"PART {sec_counter}")
        elif re.fullmatch(r"0?[1-9]", compact):
            _replace_text_preserve_style(sh, f"{sec_counter:02d}")
        else:
            title_candidates.append((sh, (bx, by, bw, bh)))

    if not title_candidates:
        # Cloned section prototype had ZERO textboxes (e.g. BUPT Slide 5 art-only divider) -> add clean centered title!
        scale = max(0.45, min(2.25, min(sx, sy)))
        _add_textbox(slide, 0.9 * sx, 2.7 * sy, w_in - 1.8 * sx, 1.1 * sy, title, "Microsoft YaHei", max(20.0, 32.0 * scale), "#1A1A1A", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        if slide_ir.get("subtitle"):
            _add_textbox(slide, 0.9 * sx, 3.95 * sy, w_in - 1.8 * sx, 0.65 * sy, slide_ir["subtitle"], "Microsoft YaHei", max(12.0, 16.5 * scale), "#555555", align=PP_ALIGN.CENTER)
        return
    title_candidates.sort(key=lambda item: (-_get_shape_font_sz(item[0]), item[1][1]))
    sh, (bx, by, bw, bh) = title_candidates[0]
    center_x = bx + bw / 2.0
    is_centered = abs(center_x - w_in / 2.0) < 2.2 * sx

    new_l, new_w, new_h = bx, bw, bh
    # Clamp overly-wide section title boxes inside the slide canvas (e.g. FDU Slide 3: left=4.97, width=9.06)
    if (bx + bw) > (w_in - 0.25 * sx) and bx < (w_in - 1.5 * sx):
        new_w = max(2.0 * sx, (w_in - 0.35 * sx) - bx)
        try:
            sh.width = Inches(new_w)
            bw = new_w
        except Exception:
            pass
    is_ribbon_title = bh < 0.85 * sy and bx > w_in * 0.55
    if bw < 6.0 * sx and len(title) > 5:
        if is_centered:
            new_w = min(8.8 * sx, w_in - 1.2 * sx)
            new_l = max(0.6 * sx, min(center_x - new_w / 2.0, w_in - 0.6 * sx - new_w))
        elif is_ribbon_title:
            new_l = max(w_in * 0.62, bx - 1.3 * sx)
            new_w = max(bw, (w_in - 0.45 * sx) - new_l)
        elif bx > w_in * 0.55:
            new_l = max(bx - 0.35 * sx, w_in * 0.68)
            new_w = max(bw, (w_in - 0.35 * sx) - new_l)
            new_h = max(bh, 1.45 * sy)
        else:
            new_w = min(max(bw, 6.2 * sx), (w_in - 0.45 * sx) - bx)
            new_h = max(bh, 1.25 * sy)
        try:
            sh.left = Inches(new_l)
            sh.width = Inches(new_w)
            if new_h > bh:
                sh.height = Inches(new_h)
        except Exception:
            pass
    _replace_text_preserve_style(
        sh,
        title,
        fit_width_pt=new_w * 72.0,
        fit_height_pt=(bh if is_ribbon_title else max(new_h, 0.85 * sy)) * 72.0,
        min_sz_pt=14.0 if is_ribbon_title else 16.0,
        max_lines=1 if is_ribbon_title else 2,
    )
    if len(title_candidates) > 1:
        sub_txt = slide_ir.get("subtitle", "")
        sub_sh, (sbx, sby, sbw, sbh) = title_candidates[1]
        # Avoid colliding with expanded primary title (e.g. HUST Slide 3): if overlapping vertically, skip subtitle or clear!
        if abs((sby + sbh / 2.0) - (by + new_h / 2.0)) < (sbh + new_h) * 0.48 and abs((sbx + sbw / 2.0) - (new_l + new_w / 2.0)) < (sbw + new_w) * 0.48:
            _replace_text_preserve_style(sub_sh, "")
        else:
            _replace_text_preserve_style(sub_sh, sub_txt, fit_width_pt=sbw * 72.0, fit_height_pt=sbh * 72.0, min_sz_pt=11.0)
        for extra_sh, _ in title_candidates[2:]:
            _replace_text_preserve_style(extra_sh, "")


def _fill_cloned_closing(
    slide: Any,
    slide_ir: dict[str, Any],
    meta: dict[str, Any],
    total: int,
    w_in: float = 13.333,
    h_in: float = 7.5,
    theme: dict[str, Any] | None = None,
) -> None:
    contact = slide_ir.get("contact") or {}
    def_c_title, def_c_sub = default_closing_texts(meta)
    c_title = slide_ir.get("title") or def_c_title
    c_sub = slide_ir.get("subtitle") or contact.get("thanks_text") or def_c_sub
    author = meta.get("author", "")
    advisor = meta.get("advisor", "")
    department = meta.get("department", "")
    organization = meta.get("organization", "")
    affiliation = meta_org_unit(meta)
    date = meta.get("date", "")
    c_right = "  |  ".join(p for p in [contact.get("email", ""), date] if p) or date
    sx = w_in / 13.333
    sy = h_in / 7.5
    scale = max(0.45, min(2.25, min(sx, sy)))

    all_t = [
        (sh, box)
        for sh, box, _, _ in _iter_shapes_with_boxes(slide.shapes)
        if sh.has_text_frame and sh.text_frame.text.strip() and not _is_off_canvas(*box, w_in, h_in, sh.name)
    ]
    # If cloned closing slide has ZERO text shapes (e.g. FMMU/SZU/IMU/NEFU/CDUT/GDUT blank or art-only closing slide),
    # add crisp centered closing text so Slide 12 is never empty!
    if not all_t:
        head_font = (theme or {}).get("typography", {}).get("pptx_heading_font", "Microsoft YaHei")
        body_font = (theme or {}).get("typography", {}).get("pptx_body_font", "Microsoft YaHei")
        pri = (theme or {}).get("colors", {}).get("primary", "#1B365D")
        _add_textbox(slide, 1.0 * sx, 2.55 * sy, w_in - 2.0 * sx, 0.95 * sy, c_title, head_font, max(22.0, 34.0 * scale), pri, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        _add_textbox(slide, 1.0 * sx, 3.65 * sy, w_in - 2.0 * sx, 0.55 * sy, c_sub, body_font, max(12.0, 17.0 * scale), "#444444", align=PP_ALIGN.CENTER)
        c_meta = "  |  ".join(p for p in [author, c_right] if p)
        if c_meta:
            _add_textbox(slide, 1.0 * sx, 4.45 * sy, w_in - 2.0 * sx, 0.45 * sy, c_meta, body_font, max(10.5, 13.5 * scale), "#595959", align=PP_ALIGN.CENTER)
        return

    closing_kw = ("感谢", "谢谢", "指正", "thank", "演讲结束", "汇报完毕", "汇报结束", "演示结束", "答辩结束", "感谢观看", "感谢聆听", "q&a", "q & a")
    sample_junk_pat = re.compile(
        r"lorem\s+ipsum|输入文本|请输入|商业计划书|项目简介|参考左侧|某某|"
        r"欢迎交流，期待建议|交流与讨论|\[项目或来源[^\]]*\]",
        re.IGNORECASE,
    )
    has_separate_sub = any("指正" in s.text_frame.text and "感谢" not in s.text_frame.text for s, _ in all_t)
    title_done = False
    title_box_used: tuple[float, float, float, float] | None = None
    remaining: list[tuple[Any, tuple[float, float, float, float]]] = []
    closing_row_shapes: list[tuple[Any, float, float, float | None, float]] = []

    for sh, (bx, by, bw, bh) in all_t:
        txt = sh.text_frame.text.strip()
        if _is_vertical_brand_label(sh) or _is_brand_logo_caption(txt, by, bh, h_in) or "designed by" in txt.lower():
            continue
        if _is_slide_number_shape(sh):
            _replace_text_preserve_style(sh, str(total))
            continue
        if sample_junk_pat.search(txt):
            _replace_text_preserve_style(sh, "")
            continue
        # Clamp overly-wide boxes cleanly inside slide
        if bx < 0.0 and (bx + bw) > 1.0:
            try:
                sh.left = Inches(0.5 * sx)
                sh.width = Inches(min(bw, w_in - 1.0 * sx))
                bx, bw = 0.5 * sx, min(bw, w_in - 1.0 * sx)
            except Exception:
                pass
        w_pt = bw * 72.0
        h_pt = bh * 72.0
        low = txt.lower()
        if any(k in low or k in txt for k in closing_kw) or sh.name in _hint("closing_title_shape_names"):
            if "指正" in txt and "感谢" not in txt and has_separate_sub:
                # If subtitle box overlaps the title box above (e.g. HRBEU Slide 12), nudge cleanly below!
                if title_box_used is not None and by < (title_box_used[1] + title_box_used[3] - 0.05):
                    new_y = title_box_used[1] + title_box_used[3] + 0.08 * sy
                    if new_y + bh <= h_in - 0.25 * sy:
                        try:
                            sh.top = Inches(new_y)
                        except Exception:
                            pass
                _replace_text_preserve_style(sh, c_sub, fit_width_pt=w_pt, fit_height_pt=h_pt, min_sz_pt=14.0)
            elif has_separate_sub and not title_done:
                _replace_text_preserve_style(sh, c_title, fit_width_pt=w_pt, fit_height_pt=h_pt, min_sz_pt=18.0)
                title_done = True
                title_box_used = (bx, by, bw, bh)
            elif not title_done:
                _replace_text_preserve_style(sh, [c_title, c_sub], fit_width_pt=w_pt, fit_height_pt=h_pt, min_sz_pt=14.0)
                title_done = True
                title_box_used = (bx, by, bw, bh)
            else:
                _replace_text_preserve_style(sh, "")
        elif any(k in txt for k in ("汇报人", "答辩人", "主讲人", "演讲人", "分享人", "述职人", "报告人")):
            lbl = next(k for k in ("答辩人", "主讲人", "演讲人", "分享人", "述职人", "报告人", "汇报人") if k in txt)
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            used_pt = _replace_text_preserve_style(
                sh,
                f"{lbl}：{author}" if author else "",
                fit_width_pt=w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                closing_row_shapes.append((sh, by, bh, used_pt, orig_sz))
        elif "姓名" in txt and ("团队" in txt or "部门" in txt or "日期" in txt):
            info = "  ·  ".join(p for p in [author, affiliation] if p)
            _replace_text_preserve_style(sh, info, fit_width_pt=w_pt, fit_height_pt=h_pt, min_sz_pt=10.5)
        elif any(k in txt for k in ("所属部门", "汇报部门", "部门", "团队", "项目组", "事业部", "科室", "单位", "公司", "机构")) and len(txt) < 36:
            d_lbl = next(k for k in ("所属部门", "汇报部门", "部门", "团队", "项目组", "事业部", "科室", "单位", "公司", "机构") if k in txt)
            d_val = (organization if d_lbl in ("单位", "公司", "机构") else department) or affiliation or organization
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            used_pt = _replace_text_preserve_style(
                sh,
                f"{d_lbl}：{d_val}" if d_val else "",
                fit_width_pt=w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                closing_row_shapes.append((sh, by, bh, used_pt, orig_sz))
        elif any(k in txt for k in ("指导教师", "指导老师", "导师")):
            adv_lbl = "指导老师" if "指导老师" in txt else ("指导教师" if "指导教师" in txt else "导师")
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            used_pt = _replace_text_preserve_style(
                sh,
                f"{adv_lbl}：{advisor}" if advisor else c_right,
                fit_width_pt=w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                closing_row_shapes.append((sh, by, bh, used_pt, orig_sz))
        elif "时间" in txt or "日期" in txt or ("年" in txt and "月" in txt) or re.fullmatch(r"20[12]\d", txt):
            is_pill = bh < 0.55 * sy
            orig_sz = _get_shape_font_sz(sh) / 100.0
            date_val = date or c_right
            used_pt = _replace_text_preserve_style(
                sh,
                f"时间：{date_val}" if "时间" in txt else (f"日期：{date_val}" if "日期" in txt else (date[:4] if re.fullmatch(r"20[12]\d", txt) and date else date_val)),
                fit_width_pt=w_pt * (0.85 if is_pill else 1.0),
                fit_height_pt=h_pt,
                min_sz_pt=9.5 if is_pill else 10.5,
                max_lines=1 if is_pill else 3,
            )
            if bh < 0.65 * sy:
                closing_row_shapes.append((sh, by, bh, used_pt, orig_sz))
        elif re.search(r"xxx|姓名|作者|学号|your\s+name|\[联系方式", txt, re.IGNORECASE):
            if "[联系方式" in txt:
                _replace_text_preserve_style(sh, c_right, fit_width_pt=w_pt, fit_height_pt=h_pt, min_sz_pt=10.5)
            else:
                info = "  ·  ".join(p for p in [author, affiliation, c_right] if p)
                _replace_text_preserve_style(sh, info, fit_width_pt=w_pt, fit_height_pt=h_pt, min_sz_pt=10.5)
        elif len(txt) > 1:
            remaining.append((sh, (bx, by, bw, bh)))

    # Fallback for generic closing slides reusing cover-like layouts (e.g. Tongji S5, RUC)
    if not title_done and remaining:
        remaining.sort(key=lambda item: (-_get_shape_font_sz(item[0]), item[1][1]))
        top_box, (tbx, tby, bw, bh) = remaining[0]
        _replace_text_preserve_style(top_box, [c_title, c_sub], fit_width_pt=bw * 72.0, fit_height_pt=bh * 72.0, min_sz_pt=14.0)
        # Clear any extra leftover template paragraphs on the closing slide so they don't collide!
        for extra_sh, _ in remaining[1:]:
            if len(extra_sh.text_frame.text.strip()) > 16:
                _replace_text_preserve_style(extra_sh, "")

    _unify_row_font_sizes(closing_row_shapes, y_tol=0.22 * sy)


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
    header_title_tracker: list[tuple[Any, float]] | None = None,
) -> tuple[float, float, float, float]:
    """Strip sample content from ANY cloned university content prototype slide while keeping
    100% of its real chrome (slide, slide_layout, and slide_master headers, nav tabs, left sidebar,
    logos, footers), place the slide title with zero chrome collision, and return the safe body box."""
    sx = w_in / 13.333
    sy = h_in / 7.5
    scale = max(0.45, min(2.25, min(sx, sy)))

    nav_markers = _hint("nav_placeholder_texts")
    has_ustc_nav = any(
        _safe_shape_type(sh) == MSO_SHAPE_TYPE.GROUP
        and ((sh.top or 0) / 914400.0) < 1.6 * sy
        and ((sh.height or 0) / 914400.0) < 1.6 * sy
        and any(
            s.has_text_frame and s.text_frame.text.strip() in nav_markers
            for s in _iter_all_shapes([sh])
        )
        for sh in slide.shapes
    )
    _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)

    left_sidebar_right = 0.0
    right_sidebar_left = w_in
    top_left_chrome_right = 0.0
    top_right_chrome_left = w_in - 0.65 * sx
    top_chrome_bottom = 0.0
    top_decor_bottom = 0.0
    bottom_decor_top = h_in - 0.85 * sy
    title_shape = None
    title_candidates: list[Any] = []

    def _record_chrome_bounds(sh: Any, l_in: float, t_in: float, sw_in: float, sh_in: float, txt: str) -> None:
        nonlocal left_sidebar_right, top_left_chrome_right, top_right_chrome_left
        nonlocal top_chrome_bottom, top_decor_bottom, bottom_decor_top
        # Ignore full-slide background photos / borders
        if sw_in > w_in * 0.78 and sh_in > h_in * 0.65:
            return
        # Left vertical sidebar chrome OR narrow left-margin emblem (e.g. FDU sidebar, DHU left emblem `图片 14`)
        if l_in < 0.25 * sx and 0.6 * sx < sw_in < 2.4 * sx and sh_in > 5.0 * sy:
            left_sidebar_right = max(left_sidebar_right, l_in + sw_in)
            return
        if _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE and l_in < 0.40 * sx and sw_in < 1.2 * sx and 0.4 * sy < sh_in < 2.5 * sy and t_in > 1.2 * sy:
            left_sidebar_right = max(left_sidebar_right, l_in + sw_in)
            return
        # Top-band chrome (logos, nav tabs, header divider lines, top bars)
        if t_in < 1.35 * sy and sh_in < 2.0 * sy:
            top_decor_bottom = max(top_decor_bottom, t_in + sh_in)
            # Thin horizontal divider rule or empty full-width banner shouldn't block horizontal gap,
            # only real localized top chrome (logos, nav tabs with text, badges, groups)
            is_rule = sh_in < 0.14 * sy
            is_empty_banner = (_safe_shape_type(sh) == MSO_SHAPE_TYPE.AUTO_SHAPE and not txt and sw_in > w_in * 0.70)
            if not is_rule and not is_empty_banner:
                top_chrome_bottom = max(top_chrome_bottom, t_in + sh_in)
                if l_in + sw_in / 2.0 < w_in * 0.45:
                    top_left_chrome_right = max(top_left_chrome_right, l_in + sw_in)
                else:
                    top_right_chrome_left = min(top_right_chrome_left, l_in)
        # Bottom-band chrome (footer bars, bottom logos, watermarks)
        elif t_in > h_in - 1.8 * sy and sh_in < 1.8 * sy and sw_in < w_in * 0.90:
            bottom_decor_top = min(bottom_decor_top, t_in)

    # Scan non-placeholder chrome from slide_layout and slide_master FIRST (catches CQU logo + 4 nav tabs!)
    try:
        for parent_container in (slide.slide_layout.shapes, slide.slide_layout.slide_master.shapes):
            for lsh in parent_container:
                if getattr(lsh, "is_placeholder", False):
                    continue
                ll = (lsh.left or 0) / 914400.0
                lt = (lsh.top or 0) / 914400.0
                lw = (lsh.width or 0) / 914400.0
                lh = (lsh.height or 0) / 914400.0
                ltxt = lsh.text_frame.text.strip() if lsh.has_text_frame else ""
                _record_chrome_bounds(lsh, ll, lt, lw, lh, ltxt)
    except Exception:
        pass

    for sh in list(slide.shapes):
        l_in = (sh.left or 0) / 914400.0
        t_in = (sh.top or 0) / 914400.0
        sw_in = (sh.width or 0) / 914400.0
        sh_in = (sh.height or 0) / 914400.0
        txt = sh.text_frame.text.strip() if sh.has_text_frame else ""

        # Track left OR right full-height vertical sidebar/photo panels (e.g. FDU left bar, HUST right campus photo)
        if l_in < 0.25 * sx and 0.6 * sx < sw_in < 2.4 * sx and sh_in > 5.0 * sy:
            left_sidebar_right = max(left_sidebar_right, l_in + sw_in)
            continue
        if _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE and l_in > w_in * 0.48 and sw_in < w_in * 0.55 and sh_in > 5.5 * sy:
            right_sidebar_left = min(right_sidebar_left, l_in)
            continue

        # Always preserve full-slide background photos
        st = _safe_shape_type(sh)
        if st == MSO_SHAPE_TYPE.PICTURE and sw_in > w_in * 0.75 and sh_in > h_in * 0.75:
            continue

        if txt and re.search(r"\[项目或来源[^\]]*\]", txt):
            footer_val = theme.get("name_zh", "") or ""
            _replace_text_preserve_style(sh, footer_val, fit_width_pt=sw_in * 72.0, fit_height_pt=sh_in * 72.0, min_sz_pt=8.5)
            bottom_decor_top = min(bottom_decor_top, t_in)
            continue
        # Always preserve USTC header nav / bottom wave groups, header logos, bottom watermarks/bars, slide numbers
        if _is_slide_number_shape(sh):
            continue
        if sh.name in _hint("header_nav_group_names") and has_ustc_nav and t_in < 1.6 * sy and sh_in < 1.6 * sy:
            _record_chrome_bounds(sh, l_in, t_in, sw_in, sh_in, txt)
            continue
        if sh.name in _hint("footer_decor_group_names") and t_in > h_in - 2.0 * sy and sh_in < 1.8 * sy:
            bottom_decor_top = min(bottom_decor_top, t_in)
            continue
        if st == MSO_SHAPE_TYPE.PICTURE and (t_in < 1.1 * sy or t_in > h_in - 2.0 * sy):
            _record_chrome_bounds(sh, l_in, t_in, sw_in, sh_in, txt)
            continue
        if st == MSO_SHAPE_TYPE.AUTO_SHAPE and not txt and (t_in < 1.1 * sy or t_in > h_in - 1.1 * sy or (sw_in > w_in * 0.75 and sh_in > h_in * 0.60)):
            _record_chrome_bounds(sh, l_in, t_in, sw_in, sh_in, txt)
            continue
        if st == MSO_SHAPE_TYPE.GROUP and t_in < 1.05 * sy and sh_in < 1.15 * sy:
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
            else:
                _record_chrome_bounds(sh, l_in, t_in, sw_in, sh_in, txt)
            continue
        if re.fullmatch(r"0?[1-9]", txt) and t_in < 1.15 * sy and l_in < 2.2 * sx:
            # Preserve section number badge (e.g. FDU `01`)
            _record_chrome_bounds(sh, l_in, t_in, sw_in, sh_in, txt)
            continue

        # Collect all top-band header title textbox candidates (pick the largest-font real title, not a tiny 10pt subtitle!)
        if sh.has_text_frame and t_in <= 1.15 * sy and sh_in <= 0.90 * sy:
            title_candidates.append(sh)
            continue

        # Everything else in mid-canvas (sample tables, SmartArt, sample textboxes/cards/groups) -> remove!
        _remove_shape(sh)

    if title_shape is None and title_candidates:
        title_candidates.sort(key=lambda s: (-_get_shape_font_sz(s), s.top or 0))
        title_shape = title_candidates[0]
        for extra_tc in title_candidates[1:]:
            _remove_shape(extra_tc)
    elif title_shape is not None:
        for extra_tc in title_candidates:
            if extra_tc is not title_shape:
                _remove_shape(extra_tc)

    body_left = max(0.65 * sx, left_sidebar_right + 0.35 * sx)
    body_right_margin = max(0.65 * sx, (w_in - right_sidebar_left) + 0.30 * sx)
    top_right_chrome_left = min(top_right_chrome_left, right_sidebar_left)

    if title_shape is not None:
        tl = (title_shape.left or 0) / 914400.0
        tt = (title_shape.top or 0) / 914400.0
        # Only constrain title width against top-right chrome (e.g. top-right logo) when the title
        # actually sits on the same horizontal band; titles below a header nav bar (e.g. USTC) use full width!
        effective_right = top_right_chrome_left if tt < (top_chrome_bottom - 0.05 * sy) else (w_in - body_right_margin)
        max_tw = max(3.5 * sx, effective_right - tl - 0.25 * sx)
        cur_tw = (title_shape.width or 0) / 914400.0
        if cur_tw > max_tw or cur_tw < min(9.5 * sx, max_tw):
            title_shape.width = Inches(max_tw)
        orig_hdr_pt = _get_shape_font_sz(title_shape) / 100.0
        hdr_pt = _replace_text_preserve_style(
            title_shape,
            title,
            fit_width_pt=((title_shape.width or 0) / 914400.0) * 72.0,
            fit_height_pt=None,
            min_sz_pt=max(14.0, 17.5 * scale),
            max_lines=1,
            max_sz_pt=26.0 * scale,
        )
        # If the template's only top-band textbox was a tiny eyebrow/subtitle (e.g. ECNU/GDUT 10pt),
        # promote it to a readable header size so the slide title is never smaller than body text!
        min_hdr_floor = max(14.5, 18.0 * scale)
        if (hdr_pt is None or hdr_pt < min_hdr_floor - 0.5) and orig_hdr_pt < min_hdr_floor:
            promoted = _fit_font_size_for_box(
                [title],
                max(min_hdr_floor, 21.0 * scale),
                ((title_shape.width or 0) / 914400.0) * 72.0,
                None,
                min_pt=max(13.5, 16.0 * scale),
                max_lines=1,
            )
            _set_shape_uniform_font_pt(title_shape, promoted)
            if ((title_shape.height or 0) / 914400.0) < 0.48 * sy:
                try:
                    title_shape.height = Inches(0.50 * sy)
                except Exception:
                    pass
            hdr_pt = promoted
        if header_title_tracker is not None and hdr_pt is not None and hdr_pt > 0:
            header_title_tracker.append((title_shape, hdr_pt))
        title_bottom = ((title_shape.top or 0) + (title_shape.height or 0)) / 914400.0
        body_top = max(1.20 * sy, title_bottom + 0.22 * sy)
    else:
        # Template content chrome has no title textbox (e.g. FDU Slide 4, CQU Slide 3):
        # Check if there is wide clear horizontal room in the top header bar;
        # if occupied by logo + nav tabs (e.g. CQU), place synthesized title cleanly BELOW the header bar!
        gap_left = max(body_left, top_left_chrome_right + 0.25 * sx)
        gap_right = min(w_in - body_right_margin, top_right_chrome_left - 0.25 * sx)
        gap_w = gap_right - gap_left

        if gap_w >= 5.5 * sx:
            t_x, t_y, t_w, t_h = gap_left, 0.30 * sy, gap_w, 0.62 * sy
            t_sz = _fit_font_size_for_box([title], max(15.0, 24.0 * scale), t_w * 72.0, None, min_pt=max(13.0, 17.5 * scale), max_lines=1)
            tb_hdr = _add_textbox(
                slide, t_x, t_y, t_w, t_h, title,
                theme["typography"]["pptx_heading_font"], t_sz, theme["colors"]["primary"],
                bold=True, valign=MSO_ANCHOR.MIDDLE,
            )
            if header_title_tracker is not None:
                header_title_tracker.append((tb_hdr, t_sz))
            body_top = max(1.22 * sy, top_chrome_bottom + 0.16 * sy)
        else:
            t_y = max(top_chrome_bottom, top_decor_bottom, 0.80 * sy) + 0.14 * sy
            t_h = 0.56 * sy
            t_w = w_in - body_left - body_right_margin
            t_sz = _fit_font_size_for_box([title], max(15.0, 23.0 * scale), t_w * 72.0, None, min_pt=max(13.0, 17.5 * scale), max_lines=1)
            tb_hdr = _add_textbox(
                slide, body_left, t_y, t_w, t_h, title,
                theme["typography"]["pptx_heading_font"], t_sz, theme["colors"]["primary"],
                bold=True, valign=MSO_ANCHOR.MIDDLE,
            )
            if header_title_tracker is not None:
                header_title_tracker.append((tb_hdr, t_sz))
            body_top = t_y + t_h + 0.14 * sy

    if has_ustc_nav:
        body_top = max(body_top, 1.68 * sy)
    if top_decor_bottom > 0.0 and title_shape is not None:
        body_top = max(body_top, top_decor_bottom + 0.12 * sy)

    body_bottom = min(h_in - (1.00 * sy if has_ustc_nav else 0.82 * sy), bottom_decor_top - 0.10 * sy)
    return (body_left, body_top, w_in - body_left - body_right_margin, max(1.5 * sy, body_bottom - body_top))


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
    header_title_tracker: list[tuple[Any, float]] | None = None,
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
        _fill_cloned_cover(slide, slide_ir, meta, total, w_in=w_in, h_in=h_in)
        return slide

    # 2. TOC (use real TOC prototype if present and has enough item slots; otherwise drop and render on content chrome!)
    if role == "toc" and "toc" in proto_map and proto_map["toc"] != proto_map.get("content"):
        slide = _clone_slide(prs, get_proto("toc", 1))
        if _fill_cloned_toc(slide, slide_ir, w_in=w_in, h_in=h_in):
            return slide
        # Prototype TOC had too few text slots (e.g. SUSTech/UPC) -> discard it and fall through to clean content chrome!
        sld_id = prs.slides._sldIdLst[-1]
        prs.part.drop_rel(sld_id.rId)
        prs.slides._sldIdLst.remove(sld_id)

    # 3. Section divider (use real section prototype if present)
    if role == "section" and "section" in proto_map:
        slide = _clone_slide(prs, get_proto("section", 2))
        _fill_cloned_section(slide, slide_ir, max(1, sec_counter), w_in=w_in, h_in=h_in)
        return slide

    # 4. Closing
    if role == "closing":
        slide = _clone_slide(prs, get_proto("closing", len(orig_slides) - 1))
        _fill_cloned_closing(slide, slide_ir, meta, total, w_in=w_in, h_in=h_in, theme=theme)
        return slide

    # 5. Specialized USTC-style prototypes ONLY when the prototype actually carries USTC's named slots!
    if role == "figure" and "figure" in proto_map and (slide_ir.get("figure") or {}).get("takeaways"):
        fig_proto = get_proto("figure", 4)
        # Named-slot prototype convention: some curated prototype decks name their editable shapes
        # explicitly (左栏文本 / 右侧配图 / 卡片文本{i} / 阶段标题{i} / 阶段说明{i} / 节点{i} / 结论条文本 / 表注).
        # A template that follows this naming gets precise slot filling; others use geometric fallbacks.
        is_ustc_fig = any(sh.name in ("左栏文本", "右侧配图") or (sh.has_text_frame and "要点小标题" in sh.text_frame.text) for sh in fig_proto.shapes)
        if is_ustc_fig:
            fig = slide_ir["figure"]
            slide = _clone_slide(prs, fig_proto)
            _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
            for sh in slide.shapes:
                if sh.name in _hint("sample_hint_shape_names") or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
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
                elif _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE and (sh.name == "右侧配图" or (sh.left / 914400.0 > 5.0 and sh.width / 914400.0 < 8.0)):
                    box = (sh.left / 914400.0, sh.top / 914400.0, sh.width / 914400.0, sh.height / 914400.0)
                    _remove_shape(sh)
                    if img_p:
                        _add_picture_fit(slide, img_p, *box)
            return slide

    if role == "cards" and "cards" in proto_map and 2 <= len(slide_ir.get("cards", [])) <= 3:
        cards_proto = get_proto("cards", 5)
        if any(sh.name == "卡片文本0" for sh in cards_proto.shapes):
            cards = slide_ir["cards"]
            slide = _clone_slide(prs, cards_proto)
            _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
            for sh in slide.shapes:
                if sh.name in _hint("sample_hint_shape_names") or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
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
        tl_proto = get_proto("timeline", 7)
        if any(sh.name == "阶段标题0" for sh in tl_proto.shapes):
            steps = slide_ir["timeline"]
            slide = _clone_slide(prs, tl_proto)
            _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
            for sh in slide.shapes:
                if sh.name in _hint("sample_hint_shape_names") or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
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
            sh.name in _hint("table_caption_shape_names") or (sh.has_text_frame and "表注示例" in sh.text_frame.text)
            for sh in tbl_proto.shapes
        )
        if is_dedicated_table_proto:
            slide = _clone_slide(prs, tbl_proto)
            _update_cloned_nav_and_page(slide, idx, total, sections, sec_counter)
            for sh in slide.shapes:
                if sh.name in _hint("sample_hint_shape_names") or (sh.has_text_frame and sh.text_frame.text.strip().startswith("【")):
                    _replace_text_preserve_style(sh, title)
            tbl_spec = slide_ir.get("table") or {}
            tbl_box = (0.95, 1.72, 11.43, 3.50)
            for sh in list(slide.shapes):
                if sh.has_table:
                    tbl_box = (sh.left / 914400.0, sh.top / 914400.0, sh.width / 914400.0, sh.height / 914400.0)
                    _remove_shape(sh)
                elif sh.name in _hint("table_caption_shape_names") or (sh.has_text_frame and "表注示例" in sh.text_frame.text):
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
    safe_box = _prepare_cloned_content_chrome(
        slide, header_title, idx, total, sec_counter, sections, theme, w_in, h_in,
        header_title_tracker=(None if role == "section" else header_title_tracker),
    )
    scale = max(0.45, min(1.08, min(w_in / 13.333, h_in / 7.5)))
    if role == "section":
        # Template had no separate section prototype (e.g. PKU 4-slide template) -> centered section display
        sx_b, sy_b, sw_b, sh_b = safe_box
        _add_textbox(slide, sx_b, sy_b + sh_b * 0.28, sw_b, 0.95 * scale, title, theme["typography"]["pptx_heading_font"], max(18.0, 32.0 * scale), theme["colors"]["primary"], bold=True)
        if slide_ir.get("subtitle"):
            _add_textbox(slide, sx_b, sy_b + sh_b * 0.50, sw_b, 0.65 * scale, slide_ir["subtitle"], theme["typography"]["pptx_body_font"], max(11.0, 16.5 * scale), "#4A4A4A")
        return slide

    _populate_plain_body(slide, slide_ir, idx, theme, ir_dir, cache_dir, safe_box, scale=scale)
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
        def_c_title, def_c_sub = default_closing_texts(meta)
        c_title = slide_ir.get("title") or def_c_title
        c_sub = slide_ir.get("subtitle") or contact.get("thanks_text") or def_c_sub
        c_line = "  |  ".join(p for p in [author, meta_org_unit(meta), contact.get("email", ""), contact.get("github", "")] if p)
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
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    leftovers: list[str] = []
    layout_warnings: list[str] = []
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
        "created by: name",
    )

    def _box_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> tuple[float, float, float]:
        ax1, ay1, aw, ah = a
        bx1, by1, bw, bh = b
        ox = max(0.0, min(ax1 + aw, bx1 + bw) - max(ax1, bx1))
        oy = max(0.0, min(ay1 + ah, by1 + bh) - max(ay1, by1))
        return ox, oy, ox * oy

    for s_idx, slide in enumerate(prs.slides, start=1):
        # Collect content boxes (non-empty textboxes/tables) & layout chrome boxes for collision check
        sy = h_in / 7.5
        content_boxes: list[tuple[str, str, tuple[float, float, float, float], int, bool]] = []
        top_group_id = 0
        for top_sh in slide.shapes:
            top_group_id += 1
            for sh, (bx, by, bw, bh), _, _ in _iter_shapes_with_boxes([top_sh]):
                is_ph = bool(getattr(sh, "is_placeholder", False))
                if sh.has_table:
                    tables += 1
                    content_boxes.append((f"Table({sh.name})", "__table__", (bx, by, bw, bh), top_group_id, is_ph))
                if _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE:
                    pictures += 1
                if sh.has_text_frame:
                    txt = sh.text_frame.text.strip()
                    if txt:
                        text_shapes += 1
                        is_giant_sec_num = bool(re.fullmatch(r"0?[1-9]", txt)) and bh > 1.8 * sy
                        if (
                            not _is_slide_number_shape(sh)
                            and not _is_vertical_brand_label(sh)
                            and not _is_off_canvas(bx, by, bw, bh, w_in, h_in, sh.name)
                            and "designed by" not in txt.lower()
                            and not is_giant_sec_num
                            and not (bw > w_in * 0.85 and bh > h_in * 0.70)
                        ):
                            content_boxes.append((f"{sh.name}('{txt[:18]}')", txt, (bx, by, bw, bh), top_group_id, is_ph))
                    low = txt.lower()
                    for m in placeholder_markers:
                        if m in low or m in txt:
                            leftovers.append(f"Slide {s_idx}: leftover template text '{txt[:45]}'")
                            break

        # Check OOB for real text/table content boxes
        for label, _, (bx, by, bw, bh), _, _ in content_boxes:
            if bx < -0.25 or by < -0.15 or (bx + bw) > w_in + 0.25 or (by + bh) > h_in + 0.20:
                layout_warnings.append(
                    f"Slide {s_idx} OOB: {label} ({bx:.2f},{by:.2f},{bw:.2f}x{bh:.2f}) exceeds {w_in:.2f}x{h_in:.2f}"
                )

        # Also ignore intentional template layered "目录" + "CONTENTS" watermarks & pure dotted leader lines
        def _is_toc_watermark_pair(ta: str, tb: str) -> bool:
            ca, cb = re.sub(r"\s+", "", ta).lower(), re.sub(r"\s+", "", tb).lower()
            wset = {"目录", "contents", "content", "outline", "context"}
            return (ca in wset and cb in wset)

        # Check pair collisions between distinct top-level text/table elements
        for i in range(len(content_boxes)):
            lbl_a, txt_a, box_a, gid_a, _ = content_boxes[i]
            for j in range(i + 1, len(content_boxes)):
                lbl_b, txt_b, box_b, gid_b, _ = content_boxes[j]
                if gid_a == gid_b:
                    continue
                # Ignore intentional template layered shadow duplicates or bilingual `目录`+`CONTENTS` watermarks
                if txt_a != "__table__" and (txt_a == txt_b or _is_toc_watermark_pair(txt_a, txt_b)):
                    continue
                ox, oy, area = _box_overlap(box_a, box_b)
                if area > 0.15 and ox > 0.25 * min(box_a[2], box_b[2]) and oy > 0.25 * min(box_a[3], box_b[3]):
                    layout_warnings.append(f"Slide {s_idx} OVERLAP: {lbl_a} vs {lbl_b} (area={area:.2f} in^2)")

        # Check non-placeholder (synthesized/cloned) content boxes colliding with localized slide_layout chrome
        # (e.g. CQU top-left logo & top-right nav tabs; ignore full-width banners and large background watermarks!)
        try:
            for lsh in slide.slide_layout.shapes:
                if getattr(lsh, "is_placeholder", False):
                    continue
                lx = (lsh.left or 0) / 914400.0
                ly = (lsh.top or 0) / 914400.0
                lw = (lsh.width or 0) / 914400.0
                lh = (lsh.height or 0) / 914400.0
                ltxt = lsh.text_frame.text.strip() if lsh.has_text_frame else ""
                lst = _safe_shape_type(lsh)
                if lw > w_in * 0.65:
                    continue
                # Large centered/corner background watermarks (e.g. ZZU 5.9x5.9, SWPU 3.5x3.0, ECUST 3.9x3.8) sit behind content by design
                if lst == MSO_SHAPE_TYPE.PICTURE and min(lw, lh) > 2.0 * sy:
                    continue
                if lh < 0.14 or (lst == MSO_SHAPE_TYPE.AUTO_SHAPE and not ltxt):
                    continue
                if lst == MSO_SHAPE_TYPE.PICTURE or ltxt:
                    for label, _, box_c, _, is_ph in content_boxes:
                        if is_ph and lst == MSO_SHAPE_TYPE.PICTURE:
                            continue
                        ox, oy, area = _box_overlap(box_c, (lx, ly, lw, lh))
                        if area > 0.15 and ox > 0.25 * min(box_c[2], lw) and oy > 0.25 * min(box_c[3], lh):
                            layout_warnings.append(f"Slide {s_idx} CHROME_OVERLAP: {label} vs layout '{lsh.name}'")
                            break
        except Exception:
            pass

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
        "layout_warnings": layout_warnings,
        "layout_warning_count": len(layout_warnings),
        "layout_ok": len(layout_warnings) == 0,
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
    section_numbers = _section_numbers(slides_ir, sections)
    total = len(slides_ir)
    _set_active_clone_hints(theme)
    inline_math_runs = 0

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
        header_title_tracker: list[tuple[Any, float]] = []
        for idx, slide_ir in enumerate(slides_ir):
            slide = _render_slide_cloned(
                prs,
                orig_slides,
                proto_map,
                slide_ir,
                idx,
                total,
                section_numbers[idx],
                sections,
                meta,
                theme,
                ir_dir,
                cache_dir,
                header_title_tracker=header_title_tracker,
            )
            inline_math_runs += _render_inline_math_in_slide(slide)
            _add_speaker_notes(slide, slide_ir)
        # Harmonize deck-wide inner-slide header titles so consecutive slides keep a consistent heading size
        if len(header_title_tracker) >= 2:
            c_scale = max(0.45, min(2.25, min(prs.slide_width / 914400.0 / 13.333, prs.slide_height / 914400.0 / 7.5)))
            non_tiny = [pt for _, pt in header_title_tracker if pt >= 16.5 * c_scale]
            if non_tiny:
                target_hdr_pt = min(25.0 * c_scale, min(non_tiny))
                for h_sh, h_pt in header_title_tracker:
                    if h_pt > target_hdr_pt + 0.3:
                        _set_shape_uniform_font_pt(h_sh, target_hdr_pt)
        _clear_existing_slides(prs, count=orig_count)

    elif has_tpl:
        mode = "master_layouts"
        prs = Presentation(tpl_path_str)
        orig_slides = list(prs.slides)
        orig_count = len(orig_slides)
        # Self-heal stale cached layout_maps on multi-master templates (e.g. HKUST-GZ/UM/HDU where
        # older v0.3.0 theme.json only indexed slide_masters[0] or mapped content to a CENTER_TITLE cover!)
        resolved_layout_map = dict(pptx_cfg.get("layout_map") or {})
        all_lays = _all_slide_layouts(prs)
        need_recompute = False
        if len(prs.slide_masters) > 1:
            ci = resolved_layout_map.get("content")
            if ci is None or ci >= len(all_lays):
                need_recompute = True
            else:
                c_lay = all_lays[ci]
                c_types = {str(p.placeholder_format.type).split(".")[-1].split(" ")[0] for p in c_lay.placeholders}
                has_photo_bg = any(
                    not getattr(s, "is_placeholder", False)
                    and _safe_shape_type(s) == MSO_SHAPE_TYPE.PICTURE
                    and ((s.width or 0) / max(float(prs.slide_width or 1), 1.0)) >= 0.85
                    and ((s.height or 0) / max(float(prs.slide_height or 1), 1.0)) >= 0.85
                    for s in (*list(c_lay.shapes), *list(c_lay.slide_master.shapes))
                )
                if "CENTER_TITLE" in c_types or has_photo_bg or (ci == resolved_layout_map.get("cover") and len(all_lays) > 2):
                    need_recompute = True
        if need_recompute:
            try:
                from inspect_pptx_template import _describe_layouts

                _, resolved_layout_map = _describe_layouts(prs)
            except Exception:
                pass
        # If sample Slide 1 carries extra non-placeholder visual shapes (e.g. SJTU white logo & motto),
        # keep it available to clone for the Cover before clearing original sample slides.
        orig_cover = None
        if orig_slides:
            extra_vis = sum(
                1
                for sh in orig_slides[0].shapes
                if not sh.is_placeholder
                and _safe_shape_type(sh) in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.AUTO_SHAPE)
            )
            if 2 <= extra_vis <= 18 and len(orig_slides[0].shapes) <= 22:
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
                resolved_layout_map=resolved_layout_map,
            )
            inline_math_runs += _render_inline_math_in_slide(slide)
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
            inline_math_runs += _render_inline_math_in_slide(slide)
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
        "fidelity": _PPTX_MODE_FIDELITY.get(mode, "unknown"),
        "inline_math_runs": inline_math_runs,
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
