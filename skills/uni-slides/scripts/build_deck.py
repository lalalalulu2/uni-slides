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
"""Unified CLI entrypoint for uni-slides: validates Slide IR, resolves built-in or BYOT university theme, and renders HTML/PPTX/LaTeX."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from common import list_universities, load_theme, safe_slug
from discover_template import ensure_school_templates, save_user_template
from inspect_beamer_template import inspect_beamer_template
from inspect_pptx_template import inspect_pptx_template
from render_html import render_html
from render_latex import render_latex
from render_pptx import render_pptx
from validate_ir import validate_ir


def _parse_formats(raw: str) -> list[str]:
    valid = ("html", "pptx", "latex")
    if raw.strip().lower() == "all":
        return list(valid)
    chosen: list[str] = []
    for part in raw.split(","):
        p = part.strip().lower()
        if p in ("tex", "beamer"):
            p = "latex"
        if p in ("ppt", "powerpoint"):
            p = "pptx"
        if p not in valid:
            raise ValueError(f"Unsupported format '{part}'. Choose from: html, pptx, latex, all.")
        if p not in chosen:
            chosen.append(p)
    return chosen


def build_deck(
    ir_path: Path,
    out_dir: Path,
    formats: list[str],
    school: str | None = None,
    variant: str | None = None,
    theme_json: Path | None = None,
    pptx_template: Path | None = None,
    beamer_template: Path | None = None,
    logo: Path | None = None,
    school_name: str | None = None,
    strict: bool = False,
    auto_fetch: bool = True,
    save_school: bool = False,
) -> dict[str, Any]:
    ir_path = ir_path.expanduser().resolve()
    out_dir = out_dir.expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. Validate IR
    errors, warnings = validate_ir(ir_path, strict=strict)
    if errors:
        return {
            "ok": False,
            "stage": "validate_ir",
            "errors": errors,
            "warnings": warnings,
        }

    ir_data = json.loads(ir_path.read_text(encoding="utf-8"))
    meta = ir_data.get("meta", {})
    effective_school = school or meta.get("org_hint") or meta.get("school_hint") or "generic-academic"

    # 2. Resolve university theme (Local Built-in -> Auto-Fetch Catalog / GitHub -> BYOT)
    byot_report: dict[str, Any] | None = None
    discovery_report: dict[str, Any] | None = None
    saved_school_report: dict[str, Any] | None = None
    if theme_json:
        theme = load_theme(
            theme_json_path=theme_json,
            logo_override=str(logo) if logo else None,
            pptx_template_override=str(pptx_template) if pptx_template else None,
            latex_sty_override=str(beamer_template) if beamer_template else None,
        )
    elif (pptx_template or beamer_template) and save_school and (school or school_name):
        target_school_q = school or school_name or effective_school
        saved_school_report = save_user_template(
            school_query=target_school_q,
            pptx_template=pptx_template,
            beamer_template=beamer_template,
            school_name=school_name,
            variant=variant,
        )
        effective_school = saved_school_report["school_id"]
        saved_variant_id = saved_school_report.get("selected_variant")
        if auto_fetch:
            discovery_report = ensure_school_templates(
                school_query=effective_school,
                formats=formats,
                auto_fetch=True,
                search_github=False,
                variant=saved_variant_id,
            )
        theme = load_theme(
            school=effective_school,
            logo_override=str(logo) if logo else None,
            pptx_variant=saved_variant_id,
        )
    elif pptx_template:
        byot_dir = out_dir / "_byot_theme"
        extracted = inspect_pptx_template(
            pptx_template,
            out_dir=byot_dir,
            name_zh=school_name,
        )
        byot_report = extracted["report"]
        theme = load_theme(
            theme_json_path=byot_dir / "theme.json",
            logo_override=str(logo) if logo else None,
            latex_sty_override=str(beamer_template) if beamer_template else None,
        )
        # If user also specified a known built-in school alongside --template, inherit school names/motto
        if school:
            try:
                builtin = load_theme(school=school)
                theme["name_zh"] = school_name or builtin["name_zh"]
                theme["name_en"] = builtin["name_en"]
                theme["short_name"] = builtin["short_name"]
                theme["motto"] = builtin.get("motto", "")
                theme["branding"]["logo_monogram"] = builtin["branding"]["logo_monogram"]
            except ValueError:
                pass
    elif beamer_template:
        byot_dir = out_dir / "_byot_theme"
        extracted = inspect_beamer_template(
            beamer_template,
            out_dir=byot_dir,
            name_zh=school_name,
        )
        byot_report = extracted["report"]
        theme = load_theme(
            theme_json_path=byot_dir / "theme.json",
            logo_override=str(logo) if logo else None,
        )
        if school:
            try:
                builtin = load_theme(school=school)
                theme["name_zh"] = school_name or builtin["name_zh"]
                theme["name_en"] = builtin["name_en"]
                theme["short_name"] = builtin["short_name"]
                theme["motto"] = builtin.get("motto", "")
            except ValueError:
                pass
    else:
        resolved_variant_id: str | None = variant
        if auto_fetch and effective_school != "generic-academic":
            discovery_report = ensure_school_templates(
                school_query=effective_school,
                formats=formats,
                auto_fetch=True,
                search_github=True,
                variant=variant,
            )
            effective_school = discovery_report["school_id"]
            resolved_variant_id = discovery_report.get("selected_variant")
        elif effective_school != "generic-academic":
            discovery_report = ensure_school_templates(
                school_query=effective_school,
                formats=formats,
                auto_fetch=False,
                search_github=False,
                variant=variant,
            )
            effective_school = discovery_report["school_id"]
            resolved_variant_id = discovery_report.get("selected_variant")
        theme = load_theme(
            school=effective_school,
            logo_override=str(logo) if logo else None,
            pptx_variant=resolved_variant_id,
        )

    if school_name:
        theme["name_zh"] = school_name

    # 3. Render requested format(s)
    slug = safe_slug(f"{theme['id']}_{ir_path.stem.replace('.ir', '')}")
    outputs: dict[str, Any] = {}

    if "html" in formats:
        outputs["html"] = render_html(ir_data, theme, out_dir / f"{slug}.html", ir_dir=ir_path.parent)
    if "pptx" in formats:
        outputs["pptx"] = render_pptx(ir_data, theme, out_dir / f"{slug}.pptx", ir_dir=ir_path.parent)
    if "latex" in formats:
        outputs["latex"] = render_latex(ir_data, theme, out_dir / f"{slug}_latex", ir_dir=ir_path.parent)

    fidelity_summary, fidelity_warnings = _annotate_fidelity(outputs, theme)

    all_ok = True
    if "pptx" in outputs and not outputs["pptx"]["audit"]["ok"]:
        all_ok = False
    if "latex" in outputs and not outputs["latex"]["lint"]["ok"]:
        all_ok = False

    report = {
        "ok": all_ok,
        "ir_path": str(ir_path),
        "school": {
            "id": theme["id"],
            "name_zh": theme["name_zh"],
            "name_en": theme["name_en"],
            "primary_color": theme["colors"]["primary"],
            "accent_color": theme["colors"]["accent"],
            "pptx_variant": (theme.get("pptx") or {}).get("active_variant") or "default",
        },
        "validation_warnings": warnings,
        "template_discovery": discovery_report,
        "byot_extraction": byot_report,
        "saved_school_cache": saved_school_report,
        "fidelity_summary": fidelity_summary,
        "fidelity_warnings": fidelity_warnings,
        "outputs": outputs,
    }
    (out_dir / "build_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


_FIDELITY_NOTES = {
    "native": "直接复用真实上游模板（原母版/原页面/原 Marp 主题/原 .sty）",
    "derived": "该格式没有可直接复用的真实模板：版式由 uni-slides 生成，仅沿用从真实模板提取的配色、校徽与背景图",
    "colors_only": "仅使用上游配色包与校徽，Beamer 版式为 uni-slides 通用版式",
    "generic": "未找到该单位此格式的真实模板，使用 uni-slides 通用版式",
}


def _annotate_fidelity(outputs: dict[str, Any], theme: dict[str, Any]) -> tuple[dict[str, str], list[str]]:
    """Label every rendered format with how faithfully it reuses a real template.

    native      – real upstream template reused as-is
    derived     – layout generated by uni-slides on top of assets extracted from a real template
    colors_only – only an upstream color/logo pack is used (Beamer collection)
    generic     – no real template for this format; generic layout
    """
    summary: dict[str, str] = {}
    warnings: list[str] = []
    for fmt, rep in outputs.items():
        if fmt == "pptx":
            level = rep.get("fidelity") or ("native" if rep.get("mode") in ("clone_slides", "master_layouts") else "derived")
            if level == "derived" and not (theme.get("_meta") or {}).get("resolved_upstream_marp_dir") and not (theme.get("branding") or {}).get("logo_path"):
                level = "generic"
        elif fmt == "html":
            mode = (theme.get("marp") or {}).get("mode", "generic")
            level = "derived" if mode == "pptx_derived_marp" else ("generic" if mode == "generic" else "native")
        elif fmt == "latex":
            if rep.get("mode") and rep.get("mode") != "generic":
                level = "native"
            elif (theme.get("official_resources") or {}).get("upstream_beamer_collection"):
                level = "colors_only"
            else:
                level = "generic"
        else:
            continue
        rep["fidelity"] = level
        rep["fidelity_note"] = _FIDELITY_NOTES[level]
        summary[fmt] = level
        if level != "native":
            warnings.append(f"{fmt}: {level} — {_FIDELITY_NOTES[level]}")
    return summary, warnings


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Uni-Slides unified builder: render Slide IR into university-branded HTML, PPTX, and/or LaTeX Beamer."
    )
    parser.add_argument("--list-schools", "--list-orgs", dest="list_schools", action="store_true", help="List built-in and cached universities/organizations and exit")
    parser.add_argument("--ir", type=Path, help="Path to validated deck.ir.json")
    parser.add_argument("--school", "--org", dest="school", help="University or workplace/organization id/name/alias (e.g. fdu, 复旦大学, 星辰科技)")
    parser.add_argument("--variant", default=None, help="Optional PPTX template style variant id/label (e.g. campus_photo, 周报版, 年终总结)")
    parser.add_argument("--theme-json", type=Path, help="Custom university/org theme.json path")
    parser.add_argument("--template", type=Path, help="User-provided university or company/department .pptx template (BYOT)")
    parser.add_argument("--beamer-template", type=Path, help="User-provided Beamer .sty/.tex template (BYOT)")
    parser.add_argument("--logo", type=Path, help="Override logo file (.png / .svg)")
    parser.add_argument("--school-name", "--org-name", dest="school_name", help="Override display university/organization name (useful with BYOT templates)")
    parser.add_argument("--formats", default="html,pptx,latex", help="Comma-separated formats: html,pptx,latex or all")
    parser.add_argument("--out", type=Path, default=Path("./output"), help="Output directory")
    parser.add_argument("--strict", action="store_true", help="Fail if IR validation has any warnings")
    parser.add_argument("--no-auto-fetch", action="store_true", help="Disable automatic catalog/GitHub template discovery")
    parser.add_argument(
        "--save-school",
        "--save-org",
        dest="save_school",
        action="store_true",
        help="Persistently cache a user-supplied --template / --beamer-template under ~/.cache/uni-slides/ for this university or workplace (combine with --variant to save multiple styles per org)",
    )
    args = parser.parse_args()

    if args.list_schools:
        unis = list_universities()
        print("Built-in universities (plus any custom school via --template / --beamer-template):")
        for u in unis:
            aliases = ", ".join(u.get("aliases", [])[:4])
            print(f"  - {u['id']:18s} | {u['name_zh']} ({u['name_en']}) | aliases: {aliases}")
        return 0

    if not args.ir:
        parser.error("--ir is required unless --list-schools is specified.")

    formats = _parse_formats(args.formats)
    report = build_deck(
        ir_path=args.ir,
        out_dir=args.out,
        formats=formats,
        school=args.school,
        variant=args.variant,
        theme_json=args.theme_json,
        pptx_template=args.template,
        beamer_template=args.beamer_template,
        logo=args.logo,
        school_name=args.school_name,
        strict=args.strict,
        auto_fetch=not args.no_auto_fetch,
        save_school=args.save_school,
    )
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
