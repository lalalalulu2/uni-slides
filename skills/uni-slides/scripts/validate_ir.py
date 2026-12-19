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
"""Validate a Slide IR JSON file against schema and academic visual-density guardrails."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import jsonschema

from common import SCHEMAS_DIR, normalize_bullet, resolve_slide_image


def load_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def validate_ir(ir_path: Path, strict: bool = False) -> tuple[list[str], list[str]]:
    """Return (errors, warnings) for the given Slide IR JSON file."""
    errors: list[str] = []
    warnings: list[str] = []

    if not ir_path.exists():
        return [f"IR file not found: {ir_path}"], warnings

    try:
        data = load_json(ir_path)
    except Exception as exc:
        return [f"Invalid JSON in {ir_path}: {exc}"], warnings

    schema_path = SCHEMAS_DIR / "deck_ir.schema.json"
    schema = load_json(schema_path)
    validator = jsonschema.Draft202012Validator(schema)
    for err in sorted(validator.iter_errors(data), key=lambda e: list(e.path)):
        loc = ".".join(str(p) for p in err.path) or "<root>"
        errors.append(f"Schema violation at {loc}: {err.message}")

    if errors:
        return errors, warnings

    ir_dir = ir_path.parent
    slides = data.get("slides", [])
    if len(slides) < 3:
        warnings.append(f"Deck only has {len(slides)} slides; typical presentations have 6-20 slides.")

    seen_ids: set[str] = set()
    for idx, slide in enumerate(slides, start=1):
        sid = slide.get("id") or f"slide_{idx:02d}"
        if sid in seen_ids:
            warnings.append(f"Duplicate slide id '{sid}' at index {idx}.")
        seen_ids.add(sid)

        layout = slide.get("layout")
        title = slide.get("title", "")
        if layout not in ("cover", "closing") and not title:
            warnings.append(f"[{sid}] Missing 'title' for layout '{layout}'.")
        if len(title) > 42:
            warnings.append(f"[{sid}] Title is long ({len(title)} chars); consider trimming to <= 36 chars to avoid wrapping.")

        # Bullet density checks
        bullets = slide.get("bullets", [])
        if len(bullets) > 6:
            warnings.append(f"[{sid}] Has {len(bullets)} top-level bullets (recommended <= 5 to avoid text wall).")
        total_chars = sum(len(normalize_bullet(b)["text"]) + sum(len(s) for s in normalize_bullet(b)["sub"]) for b in bullets)
        if total_chars > 320:
            warnings.append(f"[{sid}] Dense bullet text ({total_chars} chars); consider splitting into 2 slides or cards.")

        # Layout-specific completeness checks
        if layout == "two_column":
            if not slide.get("left") or not slide.get("right"):
                errors.append(f"[{sid}] Layout 'two_column' requires both 'left' and 'right' blocks.")
            for side in ("left", "right"):
                blk = slide.get(side) or {}
                if blk.get("image") and not resolve_slide_image(blk["image"], ir_dir):
                    errors.append(f"[{sid}] Missing image in {side}: {blk['image']}")

        elif layout == "cards":
            cards = slide.get("cards", [])
            if not cards:
                errors.append(f"[{sid}] Layout 'cards' requires non-empty 'cards' list.")
            elif len(cards) > 4:
                warnings.append(f"[{sid}] {len(cards)} cards may feel cramped on Beamer/PPTX; 3-4 cards is ideal.")

        elif layout == "table":
            tbl = slide.get("table")
            if not tbl:
                errors.append(f"[{sid}] Layout 'table' requires 'table' object.")
            else:
                ncols = len(tbl.get("headers", []))
                if ncols > 7:
                    warnings.append(f"[{sid}] Table has {ncols} columns; >6 columns risks overflow in Beamer/PPTX.")
                if len(tbl.get("rows", [])) > 8:
                    warnings.append(f"[{sid}] Table has {len(tbl['rows'])} rows; consider highlighting top rows only.")
                for r_i, row in enumerate(tbl.get("rows", [])):
                    if len(row) != ncols:
                        errors.append(f"[{sid}] Table row {r_i} has {len(row)} cells, expected {ncols}.")

        elif layout == "figure":
            fig = slide.get("figure")
            if not fig or (not fig.get("path") and not fig.get("chart")):
                errors.append(f"[{sid}] Layout 'figure' requires 'figure.path' or 'figure.chart'.")
            elif fig.get("path") and not resolve_slide_image(fig["path"], ir_dir):
                errors.append(f"[{sid}] Missing figure image: {fig['path']}")

        elif layout == "formula":
            fm = slide.get("formula")
            if not fm or not fm.get("latex"):
                errors.append(f"[{sid}] Layout 'formula' requires 'formula.latex'.")
            else:
                latex = fm["latex"]
                if latex.count("{") != latex.count("}"):
                    errors.append(f"[{sid}] Unbalanced braces in formula.latex.")

        elif layout == "timeline":
            if not slide.get("timeline"):
                errors.append(f"[{sid}] Layout 'timeline' requires 'timeline' list.")

        elif layout == "references":
            refs = slide.get("references", [])
            if not refs:
                warnings.append(f"[{sid}] Layout 'references' has no references listed.")

        # Validate chart series length consistency
        for chart_holder in [
            (slide.get("figure") or {}).get("chart"),
            (slide.get("left") or {}).get("chart"),
            (slide.get("right") or {}).get("chart"),
        ]:
            if chart_holder:
                n_labels = len(chart_holder.get("labels", []))
                for s in chart_holder.get("series", []):
                    if len(s.get("values", [])) != n_labels:
                        errors.append(
                            f"[{sid}] Chart series '{s.get('name')}' has {len(s.get('values', []))} values, expected {n_labels}."
                        )

    if strict and warnings:
        errors.extend(f"[strict] {w}" for w in warnings)
        warnings = []

    return errors, warnings


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate a uni-slides Slide IR JSON file.")
    parser.add_argument("ir_path", type=Path, help="Path to deck.ir.json")
    parser.add_argument("--strict", action="store_true", help="Treat warnings as errors")
    parser.add_argument("--json", dest="as_json", action="store_true", help="Output result as JSON")
    args = parser.parse_args()

    errors, warnings = validate_ir(args.ir_path, strict=args.strict)
    if args.as_json:
        print(json.dumps({"ok": len(errors) == 0, "errors": errors, "warnings": warnings}, ensure_ascii=False, indent=2))
    else:
        if errors:
            print("ERRORS:")
            for e in errors:
                print(f"  - {e}")
        if warnings:
            print("WARNINGS:")
            for w in warnings:
                print(f"  - {w}")
        if not errors:
            print(f"OK: {args.ir_path} passed validation ({len(warnings)} warning(s)).")
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
