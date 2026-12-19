#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Inspect an existing university LaTeX Beamer .sty/.tex template (BYOT) and extract theme tokens."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from common import derive_palette_from_primary, hex_to_rgb, normalize_hex, rgb_to_hex, safe_slug


def _parse_latex_colors(source: str) -> list[tuple[str, str]]:
    """Parse \\definecolor{name}{HTML|RGB|rgb}{value} declarations."""
    found: list[tuple[str, str]] = []

    # HTML format: \definecolor{thuPurple}{HTML}{660874}
    for m in re.finditer(r"\\definecolor\{([^}]+)\}\{HTML\}\{([0-9A-Fa-f]{6})\}", source):
        found.append((m.group(1).strip(), normalize_hex(m.group(2))))

    # RGB (0-255): \definecolor{sjtuRed}{RGB}{167,25,48}
    for m in re.finditer(r"\\definecolor\{([^}]+)\}\{RGB\}\{\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\}", source):
        hx = rgb_to_hex(int(m.group(2)), int(m.group(3)), int(m.group(4)))
        found.append((m.group(1).strip(), hx))

    # rgb (0.0-1.0): \definecolor{zjuBlue}{rgb}{0,0.247,0.533}
    for m in re.finditer(r"\\definecolor\{([^}]+)\}\{rgb\}\{\s*([0-9.]+)\s*,\s*([0-9.]+)\s*,\s*([0-9.]+)\s*\}", source):
        hx = rgb_to_hex(float(m.group(2)) * 255, float(m.group(3)) * 255, float(m.group(4)) * 255)
        found.append((m.group(1).strip(), hx))

    return found


def _is_neutral(hx: str) -> bool:
    r, g, b = hex_to_rgb(hx)
    mx, mn = max(r, g, b), min(r, g, b)
    sat = (mx - mn) / max(mx, 1)
    return mx < 38 or mn > 225 or sat < 0.16


def inspect_beamer_template(
    sty_path: Path,
    out_dir: Path | None = None,
    school_id: str | None = None,
    name_zh: str | None = None,
    name_en: str | None = None,
    short_name: str | None = None,
) -> dict[str, Any]:
    sty_path = sty_path.expanduser().resolve()
    if not sty_path.exists():
        raise FileNotFoundError(f"LaTeX Beamer template not found: {sty_path}")

    source = sty_path.read_text(encoding="utf-8", errors="ignore")
    colors = _parse_latex_colors(source)

    # Prefer non-neutral colors with semantic names: primary/main first, accent/secondary last for primary selection
    non_neutral = [(n, c) for n, c in colors if not _is_neutral(c)]

    def _primary_rank(name: str) -> int:
        low = name.lower()
        if any(k in low for k in ("accent", "secondary", "gold", "muted", "border", "surface")):
            return 3
        if any(k in low for k in ("primary", "main")) and "dark" not in low:
            return 0
        if any(k in low for k in ("theme", "brand", "school", "uni")):
            return 1
        return 2

    ranked = sorted(non_neutral, key=lambda item: _primary_rank(item[0]))
    primary = ranked[0][1] if ranked else "#1B365D"

    accent_candidates = sorted(
        [(n, c) for n, c in non_neutral if c != primary],
        key=lambda item: 0 if any(k in item[0].lower() for k in ("accent", "gold", "secondary")) else 1,
    )
    accent = accent_candidates[0][1] if accent_candidates else None

    palette = derive_palette_from_primary(primary, accent)

    theme_match = re.search(r"\\usetheme(?:\[[^\]]*\])?\{([^}]+)\}", source)
    base_theme = theme_match.group(1).strip() if theme_match else "Madrid"
    use_ctex = bool(re.search(r"\\usepackage(?:\[[^\]]*\])?\{(ctex|xeCJK)\}", source))

    stem = re.sub(r"^beamertheme", "", sty_path.stem, flags=re.IGNORECASE)
    sid = safe_slug(school_id or stem).lower()
    zh = name_zh or stem
    en = name_en or stem
    short = short_name or re.sub(r"[^A-Za-z0-9]", "", en).upper()[:4] or "UNI"

    copied_sty_rel: str | None = str(sty_path)
    if out_dir is not None:
        out_dir = out_dir.expanduser().resolve()
        sty_dest = out_dir / "latex" / sty_path.name
        sty_dest.parent.mkdir(parents=True, exist_ok=True)
        if sty_path != sty_dest:
            shutil.copy2(sty_path, sty_dest)
        copied_sty_rel = f"latex/{sty_path.name}"

    theme = {
        "id": sid,
        "name_zh": zh,
        "name_en": en,
        "short_name": short,
        "aliases": [sid, zh, en, short],
        "motto": "",
        "colors": palette,
        "typography": {
            "heading_zh": "PingFang SC, Microsoft YaHei, Noto Sans CJK SC, sans-serif",
            "body_zh": "PingFang SC, Microsoft YaHei, Noto Sans CJK SC, sans-serif",
            "heading_en": "Inter, Helvetica Neue, Arial, sans-serif",
            "body_en": "Inter, Helvetica Neue, Arial, sans-serif",
            "mono": "JetBrains Mono, Fira Code, Menlo, Consolas, monospace",
            "pptx_heading_font": "Microsoft YaHei",
            "pptx_body_font": "Microsoft YaHei",
        },
        "branding": {
            "logo_path": None,
            "logo_monogram": short,
            "header_style": "top-bar",
            "cover_style": "split-banner",
            "footer_template": "{school_zh} · {venue}",
        },
        "pptx": {
            "template_path": None,
            "aspect_ratio": "16:9",
            "layout_map": {},
        },
        "latex": {
            "theme_sty": copied_sty_rel if sty_path.suffix.lower() == ".sty" else None,
            "base_theme": base_theme,
            "outer_theme": "miniframes",
            "use_ctex": use_ctex or True,
            "community_repo_hint": "",
        },
        "official_resources": {
            "vi_portal_note": f"Auto-extracted from user-supplied LaTeX Beamer file: {sty_path.name}",
            "license": "User-supplied local Beamer template",
        },
    }

    report = {
        "source_file": str(sty_path),
        "parsed_colors": colors,
        "selected_primary": primary,
        "selected_accent": palette["accent"],
        "detected_base_theme": base_theme,
        "detected_ctex": use_ctex,
    }

    if out_dir is not None:
        (out_dir / "theme.json").write_text(json.dumps(theme, ensure_ascii=False, indent=2), encoding="utf-8")
        (out_dir / "beamer_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    return {"theme": theme, "report": report}


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract university theme tokens from a LaTeX Beamer .sty/.tex file (BYOT).")
    parser.add_argument("sty_path", type=Path, help="Path to existing Beamer .sty or .tex template")
    parser.add_argument("--out", type=Path, help="Directory to save extracted theme.json and template copy")
    parser.add_argument("--school-id", help="Slug ID for the extracted school theme")
    parser.add_argument("--name-zh", help="Chinese university name")
    parser.add_argument("--name-en", help="English university name")
    parser.add_argument("--short-name", help="Short abbreviation")
    args = parser.parse_args()

    res = inspect_beamer_template(
        args.sty_path,
        out_dir=args.out,
        school_id=args.school_id,
        name_zh=args.name_zh,
        name_en=args.name_en,
        short_name=args.short_name,
    )
    print(json.dumps(res["report"], ensure_ascii=False, indent=2))
    if args.out:
        print(f"\nSaved extracted Beamer theme bundle to: {args.out.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
