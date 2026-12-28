"""Shared utilities for uni-slides skill scripts."""

from __future__ import annotations

import base64
import hashlib
import json
import math
import os
import re
from pathlib import Path
from typing import Any

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCHEMAS_DIR = SKILL_ROOT / "schemas"
TEMPLATES_DIR = SKILL_ROOT / "templates"
REGISTRY_PATH = TEMPLATES_DIR / "registry.json"

WORKPLACE_SCENARIOS = frozenset({"work_report", "project_review", "product_pitch", "training"})


def is_workplace_scenario(meta: dict[str, Any] | None) -> bool:
    """Return True when the deck targets a workplace/enterprise/government presentation
    rather than an academic defense or course report."""
    m = meta or {}
    sc = str(m.get("scenario") or "").strip().lower()
    if sc in WORKPLACE_SCENARIOS:
        return True
    if sc in ("thesis_defense", "proposal", "course_report", "seminar"):
        return False
    if m.get("advisor"):
        return False
    if m.get("department") or m.get("organization") or m.get("confidentiality"):
        return True
    return sc == "general"


def default_closing_texts(meta: dict[str, Any] | None) -> tuple[str, str]:
    """Return scenario- and language-appropriate default closing (title, subtitle)."""
    m = meta or {}
    if str(m.get("language") or "").lower().startswith("en"):
        return ("Thank You", "Questions & Discussion")
    if is_workplace_scenario(m):
        return ("感谢聆听", "欢迎交流与指正")
    return ("感谢各位老师聆听", "敬请批评指正")


def meta_org_unit(meta: dict[str, Any] | None) -> str:
    """Return the presenter's department / organization / affiliation display string."""
    m = meta or {}
    parts = [p for p in (m.get("organization"), m.get("department")) if p]
    if parts:
        return " · ".join(parts)
    return str(m.get("affiliation") or "")


def get_cache_root() -> Path:
    """User-level lazy cache directory for downloaded university templates (~/.cache/uni-slides).
    Keeps the Skill package itself read-only and lightweight (<300 KB even with 100+ schools)."""
    override = os.environ.get("UNI_SLIDES_CACHE_DIR")
    if override:
        return Path(override).expanduser().resolve()
    return (Path.home() / ".cache" / "uni-slides").resolve()


def get_cache_unis_dir() -> Path:
    return get_cache_root() / "universities"


def get_cache_registry_path() -> Path:
    return get_cache_root() / "registry.json"


# ---------------------------------------------------------------------------
# Color helpers
# ---------------------------------------------------------------------------

def normalize_hex(color: str, default: str = "#1B365D") -> str:
    if not color:
        return default
    c = color.strip().lstrip("#")
    if len(c) == 3:
        c = "".join(ch * 2 for ch in c)
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", c):
        return default
    return f"#{c.upper()}"


def hex_to_rgb(color: str) -> tuple[int, int, int]:
    c = normalize_hex(color).lstrip("#")
    return (int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))


def rgb_to_hex(r: int, g: int, b: int) -> str:
    return "#{:02X}{:02X}{:02X}".format(
        max(0, min(255, int(round(r)))),
        max(0, min(255, int(round(g)))),
        max(0, min(255, int(round(b)))),
    )


def mix_hex(c1: str, c2: str, ratio: float = 0.5) -> str:
    """Mix c1 and c2; ratio=0 gives c1, ratio=1 gives c2."""
    r1, g1, b1 = hex_to_rgb(c1)
    r2, g2, b2 = hex_to_rgb(c2)
    return rgb_to_hex(
        r1 + (r2 - r1) * ratio,
        g1 + (g2 - g1) * ratio,
        b1 + (b2 - b1) * ratio,
    )


def darken_hex(color: str, factor: float = 0.25) -> str:
    return mix_hex(color, "#000000", factor)


def lighten_hex(color: str, factor: float = 0.85) -> str:
    return mix_hex(color, "#FFFFFF", factor)


def contrast_on_color(color: str) -> str:
    r, g, b = hex_to_rgb(color)
    luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    return "#1F2329" if luminance > 0.65 else "#FFFFFF"


def derive_palette_from_primary(primary: str, accent: str | None = None) -> dict[str, str]:
    p = normalize_hex(primary)
    a = normalize_hex(accent) if accent else mix_hex(p, "#C99A2E", 0.55)
    return {
        "primary": p,
        "primary_dark": darken_hex(p, 0.28),
        "secondary": mix_hex(p, "#FFFFFF", 0.22),
        "accent": a,
        "background": "#FFFFFF",
        "surface": lighten_hex(p, 0.93),
        "text": "#1F2329",
        "muted": "#5C6470",
        "border": lighten_hex(p, 0.82),
        "on_primary": contrast_on_color(p),
    }


# ---------------------------------------------------------------------------
# Registry & theme loading
# ---------------------------------------------------------------------------

def load_registry() -> dict[str, Any]:
    """Merge bundled lightweight registry with user cache registry (~/.cache/uni-slides/registry.json)."""
    base: dict[str, Any] = {"default": "generic-academic", "universities": []}
    if REGISTRY_PATH.exists():
        base = json.loads(REGISTRY_PATH.read_text(encoding="utf-8"))
    by_id: dict[str, dict[str, Any]] = {}
    for item in base.get("universities", []):
        entry = dict(item)
        entry["_root"] = str(TEMPLATES_DIR)
        by_id[entry["id"]] = entry

    cache_reg_path = get_cache_registry_path()
    if cache_reg_path.exists():
        try:
            c_reg = json.loads(cache_reg_path.read_text(encoding="utf-8"))
            for item in c_reg.get("universities", []):
                entry = dict(item)
                entry["_root"] = str(get_cache_root())
                if entry["id"] not in by_id:
                    by_id[entry["id"]] = entry
        except Exception:
            pass

    return {"default": base.get("default", "generic-academic"), "universities": list(by_id.values())}


def list_universities() -> list[dict[str, Any]]:
    return load_registry().get("universities", [])


def resolve_university_dir(query: str | None) -> Path:
    reg = load_registry()
    default_id = reg.get("default", "generic-academic")
    if not query:
        return TEMPLATES_DIR / "universities" / default_id

    q_path = Path(query).expanduser()
    if q_path.is_dir() and (q_path / "theme.json").exists():
        return q_path.resolve()

    q_norm = query.strip().lower()
    entries = reg.get("universities", [])

    def _entry_dir(item: dict[str, Any]) -> Path:
        root = Path(item.get("_root") or TEMPLATES_DIR)
        cand = (root / item["path"]).resolve()
        if cand.exists():
            return cand
        cache_cand = (get_cache_unis_dir() / item["id"]).resolve()
        if cache_cand.exists():
            return cache_cand
        return (TEMPLATES_DIR / item["path"]).resolve()

    # 1. Exact id / alias match
    for item in entries:
        candidates = [
            item.get("id", ""),
            item.get("name_zh", ""),
            item.get("name_en", ""),
            item.get("short_name", ""),
            *item.get("aliases", []),
        ]
        if any(q_norm == c.strip().lower() for c in candidates if c):
            return _entry_dir(item)

    # 2. Substring match ONLY for multi-character Chinese full names (e.g. "北京航空航天大学计算机学院").
    # Never match short ASCII acronyms as substrings (prevents swu↔swufe, cumt↔cumtb, cug↔cugb collisions).
    for item in entries:
        zh_names = [
            item.get("name_zh", ""),
            *(a for a in item.get("aliases", []) if isinstance(a, str) and not a.isascii() and len(a.strip()) >= 4),
        ]
        if any(c.strip() and len(c.strip()) >= 4 and c.strip().lower() in q_norm for c in zh_names):
            return _entry_dir(item)

    available = ", ".join(f"{e['id']}({e['name_zh']})" for e in entries)
    raise ValueError(f"Unknown university '{query}'. Available built-in/cached universities: {available}")


def _resolve_optional_path(base_dir: Path, rel: str | None, cache_dir: Path | None = None) -> str | None:
    if not rel:
        return None
    p = Path(rel).expanduser()
    if p.is_absolute():
        return str(p) if p.exists() else None
    # Prefer lazy user cache (~/.cache/uni-slides/universities/<id>/...) before skill directory
    if cache_dir is not None:
        cp = (cache_dir / p).resolve()
        if cp.exists():
            return str(cp)
    bp = (base_dir / p).resolve()
    return str(bp) if bp.exists() else None


def load_theme(
    school: str | None = None,
    theme_json_path: str | Path | None = None,
    logo_override: str | None = None,
    pptx_template_override: str | None = None,
    latex_sty_override: str | None = None,
    pptx_variant: str | None = None,
) -> dict[str, Any]:
    if theme_json_path:
        tp = Path(theme_json_path).expanduser().resolve()
        theme = json.loads(tp.read_text(encoding="utf-8"))
        base_dir = tp.parent
        cache_uni_dir: Path | None = None
    else:
        base_dir = resolve_university_dir(school)
        tp = base_dir / "theme.json"
        theme = json.loads(tp.read_text(encoding="utf-8"))
        sid = theme.get("id") or base_dir.name
        cache_uni_dir = (get_cache_unis_dir() / sid).resolve()
        # If cache holds a newer/enriched theme.json for this school (e.g. newly discovered format or variants), overlay it,
        # unless the bundled theme.json migrated to a newer catalog_source_id (and cache is not a user_supplied override).
        cached_tp = cache_uni_dir / "theme.json"
        if cached_tp.exists() and cached_tp.resolve() != tp.resolve():
            try:
                cached_theme = json.loads(cached_tp.read_text(encoding="utf-8"))
                bundled_src = (theme.get("pptx") or {}).get("catalog_source_id")
                cached_src = (cached_theme.get("pptx") or {}).get("catalog_source_id")
                cached_up = str((cached_theme.get("official_resources") or {}).get("upstream_pptx", ""))
                skip_stale_pptx = bool(bundled_src and cached_src != bundled_src and not cached_up.startswith("user_supplied:"))
                for section_key in ("pptx", "pptx_variants", "marp", "latex", "branding", "official_resources"):
                    if section_key == "pptx" and skip_stale_pptx:
                        continue
                    if cached_theme.get(section_key):
                        theme.setdefault(section_key, {}).update(
                            {k: v for k, v in cached_theme[section_key].items() if v is not None}
                        )
            except Exception:
                pass

    # Fill missing color keys deterministically
    colors = theme.setdefault("colors", {})
    derived = derive_palette_from_primary(colors.get("primary", "#1B365D"), colors.get("accent"))
    for k, v in derived.items():
        colors.setdefault(k, v)

    typography = theme.setdefault("typography", {})
    typography.setdefault("heading_zh", "PingFang SC, Microsoft YaHei, Noto Sans CJK SC, sans-serif")
    typography.setdefault("body_zh", "PingFang SC, Microsoft YaHei, Noto Sans CJK SC, sans-serif")
    typography.setdefault("heading_en", "Inter, Helvetica Neue, Arial, sans-serif")
    typography.setdefault("body_en", "Inter, Helvetica Neue, Arial, sans-serif")
    typography.setdefault("mono", "JetBrains Mono, Fira Code, Menlo, Consolas, monospace")
    typography.setdefault("pptx_heading_font", "Microsoft YaHei")
    typography.setdefault("pptx_body_font", "Microsoft YaHei")

    theme.setdefault("archetype", "academic-clean")

    branding = theme.setdefault("branding", {})
    branding.setdefault("logo_monogram", theme.get("short_name", "UNI")[:4])
    branding.setdefault("footer_template", "{school_zh} · {venue}")

    pptx_cfg = theme.setdefault("pptx", {})
    if pptx_variant:
        v_cfg = (theme.get("pptx_variants") or {}).get(pptx_variant)
        if isinstance(v_cfg, dict):
            pptx_cfg = dict(pptx_cfg)
            for vk in ("template_path", "template_kind", "aspect_ratio", "layout_map", "prototype_slides", "catalog_source_id"):
                if vk in v_cfg and v_cfg[vk] is not None:
                    pptx_cfg[vk] = v_cfg[vk]
            pptx_cfg["active_variant"] = pptx_variant
            if isinstance(v_cfg.get("colors"), dict) and v_cfg["colors"].get("primary"):
                v_derived = derive_palette_from_primary(v_cfg["colors"]["primary"], v_cfg["colors"].get("accent"))
                theme["colors"] = {**theme.get("colors", {}), **v_derived, **v_cfg["colors"]}
            theme["pptx"] = pptx_cfg
    pptx_cfg.setdefault("aspect_ratio", "16:9")
    pptx_cfg.setdefault("template_kind", "master_layouts" if pptx_cfg.get("template_path") else "archetype_chrome")
    pptx_cfg.setdefault("layout_map", {})

    latex_cfg = theme.setdefault("latex", {})
    latex_cfg.setdefault("upstream_mode", "generic")
    latex_cfg.setdefault("use_ctex", True)

    marp_cfg = theme.setdefault("marp", {})
    marp_cfg.setdefault("mode", "generic")

    # Resolve file paths (user cache first, then skill dir)
    resolved_logo = (
        str(Path(logo_override).expanduser().resolve())
        if logo_override
        else _resolve_optional_path(base_dir, branding.get("logo_path"), cache_uni_dir)
    )
    resolved_logo_white = _resolve_optional_path(base_dir, branding.get("logo_white_path"), cache_uni_dir)
    resolved_wordmark = _resolve_optional_path(base_dir, branding.get("wordmark_path"), cache_uni_dir)
    resolved_wordmark_white = _resolve_optional_path(base_dir, branding.get("wordmark_white_path"), cache_uni_dir)
    resolved_watermark = _resolve_optional_path(base_dir, branding.get("watermark_path"), cache_uni_dir)
    resolved_cover_decor = _resolve_optional_path(base_dir, branding.get("cover_decor_path"), cache_uni_dir)
    resolved_pptx = (
        str(Path(pptx_template_override).expanduser().resolve())
        if pptx_template_override
        else _resolve_optional_path(base_dir, pptx_cfg.get("template_path"), cache_uni_dir)
    )
    resolved_sty = (
        str(Path(latex_sty_override).expanduser().resolve())
        if latex_sty_override
        else _resolve_optional_path(base_dir, latex_cfg.get("theme_sty"), cache_uni_dir)
    )
    resolved_beamer_dir = _resolve_optional_path(base_dir, latex_cfg.get("upstream_dir"), cache_uni_dir)
    resolved_marp_dir = _resolve_optional_path(base_dir, marp_cfg.get("upstream_dir"), cache_uni_dir)

    # Auto-discover user-dropped official files in cache or school directory
    search_dirs = [d for d in (cache_uni_dir, base_dir) if d is not None and d.exists()]
    if not resolved_pptx:
        for d in search_dirs:
            for candidate in ("pptx/template.pptx", "upstream/pptx/template.pptx"):
                cpath = d / candidate
                if cpath.exists():
                    resolved_pptx = str(cpath.resolve())
                    break
            if resolved_pptx:
                break
    if not resolved_logo:
        for d in search_dirs:
            for candidate in (
                "assets/official_logo.png",
                "assets/official_logo.svg",
                "assets/logo.png",
                "assets/logo.svg",
                "upstream/assets/logo.png",
            ):
                cpath = d / candidate
                if cpath.exists():
                    resolved_logo = str(cpath.resolve())
                    break
            if resolved_logo:
                break

    theme["_meta"] = {
        "base_dir": str(base_dir),
        "cache_dir": str(cache_uni_dir) if cache_uni_dir else None,
        "resolved_logo": resolved_logo,
        "resolved_logo_white": resolved_logo_white,
        "resolved_wordmark": resolved_wordmark,
        "resolved_wordmark_white": resolved_wordmark_white,
        "resolved_watermark": resolved_watermark,
        "resolved_cover_decor": resolved_cover_decor,
        "resolved_pptx_template": resolved_pptx,
        "resolved_latex_sty": resolved_sty,
        "resolved_upstream_beamer_dir": resolved_beamer_dir,
        "resolved_upstream_marp_dir": resolved_marp_dir,
    }
    return theme


# ---------------------------------------------------------------------------
# Emblem / Logo helpers
# ---------------------------------------------------------------------------

def build_monogram_svg(theme: dict[str, Any], on_dark: bool = False) -> str:
    colors = theme["colors"]
    monogram = theme.get("branding", {}).get("logo_monogram") or theme.get("short_name", "UNI")[:4]
    ring = colors["on_primary"] if on_dark else colors["primary"]
    fill = "rgba(255,255,255,0.12)" if on_dark else colors["surface"]
    accent = colors["accent"]
    font_size = 18 if len(monogram) <= 3 else 14
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="44" height="44" role="img" aria-label="{monogram}">'
        f'<circle cx="32" cy="32" r="29" fill="{fill}" stroke="{ring}" stroke-width="2.8"/>'
        f'<circle cx="32" cy="32" r="23.5" fill="none" stroke="{accent}" stroke-width="1.2" stroke-dasharray="3 2"/>'
        f'<text x="32" y="38" text-anchor="middle" font-family="Georgia, serif" font-weight="700" '
        f'font-size="{font_size}" letter-spacing="0.5" fill="{ring}">{monogram}</text>'
        f"</svg>"
    )


def build_monogram_png(theme: dict[str, Any], out_path: Path, size: int = 256, on_dark: bool = False) -> Path:
    """Create a crisp anti-aliased circular monogram PNG badge with Pillow for PPTX / LaTeX embedding."""
    from PIL import Image, ImageDraw, ImageFont

    out_path.parent.mkdir(parents=True, exist_ok=True)
    ss = size * 2  # 2x supersampling for crisp anti-aliased rings
    img = Image.new("RGBA", (ss, ss), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    colors = theme["colors"]
    ring_rgb = hex_to_rgb(colors["on_primary"] if on_dark else colors["primary"])
    fill_rgb = (255, 255, 255, 28) if on_dark else (*hex_to_rgb(colors["surface"]), 255)
    accent_rgb = hex_to_rgb(colors["accent"])

    pad = int(ss * 0.05)
    draw.ellipse([pad, pad, ss - pad, ss - pad], fill=fill_rgb, outline=(*ring_rgb, 255), width=max(8, ss // 24))
    pad2 = int(ss * 0.13)
    draw.ellipse([pad2, pad2, ss - pad2, ss - pad2], outline=(*accent_rgb, 230), width=max(4, ss // 64))

    monogram = (theme.get("branding", {}).get("logo_monogram") or theme.get("short_name", "UNI"))[:4]
    font_size = int(ss * (0.21 if len(monogram) <= 3 else 0.17))
    font = None
    for font_name in (
        "/System/Library/Fonts/Supplemental/Georgia Bold.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
        "DejaVuSerif-Bold.ttf",
    ):
        try:
            font = ImageFont.truetype(font_name, font_size)
            break
        except Exception:
            continue
    if font is None:
        font = ImageFont.load_default()

    bbox = draw.textbbox((0, 0), monogram, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    tx = (ss - tw) / 2 - bbox[0]
    ty = (ss - th) / 2 - bbox[1]
    draw.text((tx, ty), monogram, fill=(*ring_rgb, 255), font=font)

    img = img.resize((size, size), Image.Resampling.LANCZOS)
    img.save(out_path, format="PNG")
    return out_path


def file_to_data_uri(path: str | Path) -> str:
    p = Path(path)
    ext = p.suffix.lower().lstrip(".")
    mime_map = {
        "png": "image/png",
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "webp": "image/webp",
        "gif": "image/gif",
        "svg": "image/svg+xml",
    }
    mime = mime_map.get(ext, "application/octet-stream")
    data = base64.b64encode(p.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{data}"


# ---------------------------------------------------------------------------
# Declarative Matplotlib chart renderer (shared across PPTX / LaTeX / HTML)
# ---------------------------------------------------------------------------

def _configure_cjk_matplotlib_font() -> None:
    import matplotlib
    from matplotlib import font_manager

    matplotlib.use("Agg")
    preferred = [
        "PingFang SC",
        "Heiti SC",
        "STHeiti",
        "Songti SC",
        "Hiragino Sans GB",
        "Microsoft YaHei",
        "SimHei",
        "Noto Sans CJK SC",
        "WenQuanYi Zen Hei",
        "Arial Unicode MS",
        "DejaVu Sans",
    ]
    available = {f.name for f in font_manager.fontManager.ttflist}
    chosen = [name for name in preferred if name in available]
    if chosen:
        matplotlib.rcParams["font.sans-serif"] = chosen + ["DejaVu Sans"]
    matplotlib.rcParams["axes.unicode_minus"] = False


def render_chart_png(
    chart: dict[str, Any],
    theme: dict[str, Any],
    out_dir: Path,
    name_hint: str = "chart",
    dark_bg: bool = False,
) -> Path:
    """Render a declarative chart spec into a high-DPI PNG styled with theme colors."""
    _configure_cjk_matplotlib_font()
    import matplotlib.pyplot as plt

    out_dir.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha1(json.dumps(chart, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:8]
    out_path = out_dir / f"{name_hint}_{'dark_' if dark_bg else ''}{digest}.png"

    colors = theme["colors"]
    if dark_bg:
        fig_bg = "#132238"
        ax_bg = "#132238"
        text_fg = "#F1F5F9"
        muted_fg = "#CBD5E1"
        title_fg = "#FFFFFF"
        border_fg = "#475569"
        palette = ["#38BDF8", "#FBBF24", "#34D399", "#A78BFA", "#FB7185"]
    else:
        fig_bg = "#FFFFFF"
        ax_bg = "#FFFFFF"
        text_fg = colors["text"]
        muted_fg = colors["muted"]
        title_fg = colors["primary_dark"]
        border_fg = colors["border"]
        palette = [
            colors["primary"],
            colors["accent"],
            colors["secondary"],
            mix_hex(colors["primary"], "#2E7D6B", 0.55),
            colors["muted"],
        ]

    chart_type = chart.get("type", "bar")
    labels = chart.get("labels", [])
    series = chart.get("series", [])

    fig, ax = plt.subplots(figsize=(7.6, 4.4), dpi=240)
    fig.patch.set_facecolor(fig_bg)
    ax.set_facecolor(ax_bg)

    x_positions = list(range(len(labels)))
    n_series = max(1, len(series))

    if chart_type in ("bar", "grouped_bar"):
        total_width = 0.72
        bar_w = total_width / n_series
        for idx, s in enumerate(series):
            offset = (idx - (n_series - 1) / 2.0) * bar_w
            xs = [x + offset for x in x_positions]
            vals = s.get("values", [])
            bars = ax.bar(xs, vals, width=bar_w * 0.9, label=s.get("name", f"S{idx+1}"), color=palette[idx % len(palette)], edgecolor="none", zorder=3)
            for b in bars:
                h = b.get_height()
                ax.annotate(
                    f"{h:g}",
                    xy=(b.get_x() + b.get_width() / 2, h),
                    xytext=(0, 3),
                    textcoords="offset points",
                    ha="center",
                    va="bottom",
                    fontsize=8.5,
                    color=text_fg,
                )
        ax.set_xticks(x_positions)
        ax.set_xticklabels(labels, fontsize=10, color=text_fg)
    elif chart_type == "horizontal_bar":
        total_h = 0.72
        bar_h = total_h / n_series
        for idx, s in enumerate(series):
            offset = (idx - (n_series - 1) / 2.0) * bar_h
            ys = [y + offset for y in x_positions]
            vals = s.get("values", [])
            bars = ax.barh(ys, vals, height=bar_h * 0.9, label=s.get("name", f"S{idx+1}"), color=palette[idx % len(palette)], zorder=3)
            for b in bars:
                w = b.get_width()
                ax.annotate(
                    f"{w:g}",
                    xy=(w, b.get_y() + b.get_height() / 2),
                    xytext=(4, 0),
                    textcoords="offset points",
                    ha="left",
                    va="center",
                    fontsize=8.5,
                    color=text_fg,
                )
        ax.set_yticks(x_positions)
        ax.set_yticklabels(labels, fontsize=10, color=text_fg)
        ax.invert_yaxis()
    elif chart_type == "line":
        markers = ["o", "s", "^", "D", "v"]
        for idx, s in enumerate(series):
            vals = s.get("values", [])
            ax.plot(
                x_positions,
                vals,
                marker=markers[idx % len(markers)],
                linewidth=2.4,
                markersize=6.5,
                label=s.get("name", f"S{idx+1}"),
                color=palette[idx % len(palette)],
                zorder=3,
            )
            for x, y in zip(x_positions, vals):
                ax.annotate(
                    f"{y:g}",
                    xy=(x, y),
                    xytext=(0, 6),
                    textcoords="offset points",
                    ha="center",
                    fontsize=8.5,
                    color=text_fg,
                )
        ax.set_xticks(x_positions)
        ax.set_xticklabels(labels, fontsize=10, color=text_fg)

    ax.grid(axis="x" if chart_type == "horizontal_bar" else "y", linestyle="--", alpha=0.35, color=muted_fg, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(border_fg)
    ax.spines["bottom"].set_color(border_fg)
    ax.tick_params(colors=muted_fg)

    has_legend = len(series) > 1 or (len(series) == 1 and bool(series[0].get("name")))
    if chart.get("title"):
        ax.set_title(
            chart["title"],
            fontsize=12.5,
            fontweight="bold",
            color=title_fg,
            pad=28 if has_legend else 12,
        )
    if chart.get("x_label"):
        ax.set_xlabel(chart["x_label"], fontsize=10, color=muted_fg, labelpad=6)
    if chart.get("y_label"):
        ax.set_ylabel(chart["y_label"], fontsize=10, color=muted_fg, labelpad=6)
    if has_legend:
        leg = ax.legend(
            frameon=False,
            fontsize=9.5,
            loc="lower center",
            bbox_to_anchor=(0.5, 1.01),
            ncol=min(len(series), 4),
        )
        if dark_bg and leg is not None:
            for t in leg.get_texts():
                t.set_color(text_fg)

    # Add headroom for value labels
    if chart_type != "horizontal_bar":
        ymin, ymax = ax.get_ylim()
        span = ymax - ymin if ymax > ymin else 1.0
        ax.set_ylim(ymin, ymax + span * 0.16)
    else:
        xmin, xmax = ax.get_xlim()
        span = xmax - xmin if xmax > xmin else 1.0
        ax.set_xlim(xmin, xmax + span * 0.16)

    fig.tight_layout()
    fig.savefig(out_path, dpi=240, bbox_inches="tight", facecolor=fig_bg)
    plt.close(fig)
    return out_path


# ---------------------------------------------------------------------------
# Text helpers
# ---------------------------------------------------------------------------

def format_footer(theme: dict[str, Any], meta: dict[str, Any]) -> str:
    if meta.get("footer_text"):
        return meta["footer_text"]
    tpl = theme.get("branding", {}).get("footer_template", "{school_zh} · {venue}")
    values = {
        "school_zh": theme.get("name_zh", ""),
        "school_en": theme.get("name_en", ""),
        "short_name": theme.get("short_name", ""),
        "venue": meta.get("venue") or meta.get("title", ""),
        "author": meta.get("author", ""),
        "date": meta.get("date", ""),
    }
    try:
        rendered = tpl.format(**values)
    except Exception:
        rendered = f"{values['school_zh']} · {values['venue']}"
    return re.sub(r"\s*·\s*$", "", rendered).strip(" ·")


def normalize_bullet(item: str | dict[str, Any]) -> dict[str, Any]:
    if isinstance(item, str):
        return {"label": "", "text": item, "sub": []}
    return {
        "label": item.get("label", ""),
        "text": item.get("text", ""),
        "sub": item.get("sub", []) or [],
    }


def resolve_slide_image(path_str: str | None, ir_dir: Path) -> Path | None:
    if not path_str:
        return None
    p = Path(path_str).expanduser()
    if p.is_absolute() and p.exists():
        return p
    cand = (ir_dir / p).resolve()
    if cand.exists():
        return cand
    return None


def safe_slug(text: str) -> str:
    s = re.sub(r"[^\w\-]+", "_", text.strip())
    return s.strip("_") or "deck"
