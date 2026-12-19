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
"""Inspect any existing university .pptx template (BYOT) and extract theme tokens, layout map, and logo assets."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from common import derive_palette_from_primary, hex_to_rgb, normalize_hex, safe_slug

A_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def _is_neutral_hex(hex_color: str) -> bool:
    r, g, b = hex_to_rgb(hex_color)
    mx, mn = max(r, g, b), min(r, g, b)
    sat = (mx - mn) / max(mx, 1)
    # Filter near-white, near-black, and low-saturation grays
    lum = 0.299 * r + 0.587 * g + 0.114 * b
    if mx < 38 or mn > 225 or sat < 0.16 or lum > 195:
        return True
    return False


def _extract_theme_xml_info(pptx_path: Path) -> dict[str, Any]:
    """Read ppt/theme/theme1.xml inside a .pptx archive for Office scheme colors and fonts."""
    info: dict[str, Any] = {"scheme_colors": {}, "fonts": {}}
    with zipfile.ZipFile(pptx_path, "r") as zf:
        theme_files = sorted(n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
        if not theme_files:
            return info
        root = ET.fromstring(zf.read(theme_files[0]))

    clr_scheme = root.find(".//a:clrScheme", A_NS)
    if clr_scheme is not None:
        for child in clr_scheme:
            tag = child.tag.split("}")[-1]
            srgb = child.find("a:srgbClr", A_NS)
            sys_clr = child.find("a:sysClr", A_NS)
            val = None
            if srgb is not None and srgb.attrib.get("val"):
                val = normalize_hex(srgb.attrib["val"])
            elif sys_clr is not None and sys_clr.attrib.get("lastClr"):
                val = normalize_hex(sys_clr.attrib["lastClr"])
            if val:
                info["scheme_colors"][tag] = val

    font_scheme = root.find(".//a:fontScheme", A_NS)
    if font_scheme is not None:
        for kind in ("majorFont", "minorFont"):
            node = font_scheme.find(f"a:{kind}", A_NS)
            if node is not None:
                ea = node.find("a:ea", A_NS)
                latin = node.find("a:latin", A_NS)
                info["fonts"][kind] = {
                    "ea": ea.attrib.get("typeface", "") if ea is not None else "",
                    "latin": latin.attrib.get("typeface", "") if latin is not None else "",
                }
    return info


def _collect_dominant_shape_colors(prs: Presentation) -> list[str]:
    """Scan slide masters and layouts for explicit RGB fills (common in custom university templates)."""
    counter: Counter[str] = Counter()

    def scan_shapes(shapes: Any) -> None:
        for shape in shapes:
            try:
                if shape.fill and shape.fill.type == 1:  # SOLID
                    rgb = shape.fill.fore_color.rgb
                    if rgb is not None:
                        hx = normalize_hex(str(rgb))
                        if not _is_neutral_hex(hx):
                            # Weight by rough area so banners outweigh tiny accents
                            area_w = max(1, int((shape.width * shape.height) / (914400 * 914400)))
                            counter[hx] += area_w
            except Exception:
                pass
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                try:
                    scan_shapes(shape.shapes)
                except Exception:
                    pass

    for master in prs.slide_masters:
        scan_shapes(master.shapes)
        for layout in master.slide_layouts:
            scan_shapes(layout.shapes)
    for slide in list(prs.slides)[:5]:
        scan_shapes(slide.shapes)

    return [c for c, _ in counter.most_common(6)]


def _extract_logo_candidate(prs: Presentation, assets_dir: Path) -> str | None:
    """Extract the most likely university logo image embedded on masters/layouts."""
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    candidates: list[tuple[float, bytes, str]] = []

    def inspect_container(shapes: Any, bonus: float = 0.0) -> None:
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    img = shape.image
                    w_ratio = shape.width / max(slide_w, 1)
                    h_ratio = shape.height / max(slide_h, 1)
                    # Skip full-slide background images
                    if w_ratio > 0.65 and h_ratio > 0.65:
                        continue
                    if w_ratio < 0.015 or h_ratio < 0.015:
                        continue
                    # Prefer images near corners / header (top 30% or bottom 20%)
                    top_ratio = shape.top / max(slide_h, 1)
                    score = bonus
                    if top_ratio < 0.30:
                        score += 3.0
                    elif top_ratio > 0.78:
                        score += 1.5
                    # Prefer reasonable logo aspect ratio
                    aspect = shape.width / max(shape.height, 1)
                    if 0.5 <= aspect <= 5.0:
                        score += 2.0
                    if img.ext.lower() in ("png", "svg"):
                        score += 1.5
                    candidates.append((score, img.blob, img.ext.lower()))
                except Exception:
                    continue

    for master in prs.slide_masters:
        inspect_container(master.shapes, bonus=4.0)
        for layout in master.slide_layouts:
            inspect_container(layout.shapes, bonus=2.0)
    for slide in list(prs.slides)[:3]:
        inspect_container(slide.shapes, bonus=1.0)

    if not candidates:
        return None

    candidates.sort(key=lambda item: item[0], reverse=True)
    _, blob, ext = candidates[0]
    if ext not in ("png", "jpg", "jpeg", "svg", "gif", "webp"):
        ext = "png"
    assets_dir.mkdir(parents=True, exist_ok=True)
    out_file = assets_dir / f"extracted_logo.{ext}"
    out_file.write_bytes(blob)
    return str(out_file)


def _all_slide_layouts(prs: Presentation) -> list[tuple[int, Any]]:
    """Return every (master_idx, slide_layout) across ALL slide masters in flat order.
    Note: `prs.slide_layouts` in python-pptx only exposes `prs.slide_masters[0]`,
    missing content layouts in multi-master templates (e.g. HKUST-GZ, UM, HDU, PolyU)."""
    out: list[tuple[int, Any]] = []
    for mi, master in enumerate(prs.slide_masters):
        for layout in master.slide_layouts:
            out.append((mi, layout))
    return out


def _describe_layouts(prs: Presentation) -> tuple[list[dict[str, Any]], dict[str, int]]:
    """Inspect all slide layouts across all slide masters and map logical uni-slides roles
    to flat layout indices, validating real placeholder structure alongside layout names."""
    all_layouts = _all_slide_layouts(prs)
    slide_w = float(prs.slide_width or 1)
    slide_h = float(prs.slide_height or 1)
    layouts_info: list[dict[str, Any]] = []
    partname_to_idx: dict[str, int] = {}
    for idx, (master_idx, layout) in enumerate(all_layouts):
        try:
            partname_to_idx[str(layout.part.partname)] = idx
        except Exception:
            pass
        # Detect full-slide photo/dark-overlay backgrounds (e.g. HKUST-GZ dark photo master M3 vs clean white M4)
        has_full_photo_bg = False
        try:
            for sh in (*list(layout.shapes), *list(layout.slide_master.shapes)):
                if getattr(sh, "is_placeholder", False):
                    continue
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    if ((sh.width or 0) / slide_w) >= 0.85 and ((sh.height or 0) / slide_h) >= 0.85:
                        has_full_photo_bg = True
                        break
        except Exception:
            pass
        phs: list[dict[str, Any]] = []
        for ph in layout.placeholders:
            try:
                pht = ph.placeholder_format.type
                type_name = str(pht).split(".")[-1].split(" ")[0]
            except Exception:
                type_name = "UNKNOWN"
            phs.append({
                "idx": ph.placeholder_format.idx,
                "type": type_name,
                "name": ph.name,
                "left_in": round((ph.left or 0) / 914400, 2),
                "top_in": round((ph.top or 0) / 914400, 2),
                "width_in": round((ph.width or 0) / 914400, 2),
                "height_in": round((ph.height or 0) / 914400, 2),
            })
        layouts_info.append({
            "index": idx,
            "master_index": master_idx,
            "name": layout.name or f"Layout {idx}",
            "has_full_photo_bg": has_full_photo_bg,
            "placeholders": phs,
        })

    def count_exact(lay: dict[str, Any], *types: str) -> int:
        return sum(1 for p in lay["placeholders"] if p["type"] in types)

    def has_header_title(lay: dict[str, Any]) -> int:
        return count_exact(lay, "TITLE", "VERTICAL_TITLE")

    def has_center_title(lay: dict[str, Any]) -> int:
        return count_exact(lay, "CENTER_TITLE")

    def has_subtitle(lay: dict[str, Any]) -> int:
        return count_exact(lay, "SUBTITLE")

    def content_body_count(lay: dict[str, Any]) -> int:
        """Count real content BODY/OBJECT placeholders (ignoring tiny section-number badges)."""
        n = 0
        for p in lay["placeholders"]:
            if p["type"] not in ("BODY", "OBJECT"):
                continue
            # Tiny corner badges (e.g. HDU `01` badge 0.8x0.6 in) are not main content boxes
            if p["width_in"] > 0 and p["height_in"] > 0 and p["width_in"] < 1.6 and p["height_in"] < 1.2:
                continue
            n += 1
        return n

    def non_meta_count(lay: dict[str, Any]) -> int:
        return sum(
            1
            for p in lay["placeholders"]
            if p["type"] not in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")
        )

    def name_match(lay: dict[str, Any], keywords: tuple[str, ...]) -> bool:
        nm = lay["name"].lower()
        return any(k in nm for k in keywords)

    layout_map: dict[str, int] = {}

    # 1. Cover: prefer Slide 0's actual layout if it's a title/cover layout, else first match
    for lay in layouts_info:
        if name_match(lay, ("封面", "title slide", "标题幻灯片", "首页", "cover")) or has_center_title(lay) > 0:
            layout_map["cover"] = lay["index"]
            break
    layout_map.setdefault("cover", 0)

    # 2. TOC (separate from section!)
    for lay in layouts_info:
        if lay["index"] == layout_map["cover"]:
            continue
        if name_match(lay, ("目录", "outline", "contents", "toc", "agenda")):
            layout_map["toc"] = lay["index"]
            break

    # 3. Section divider
    for lay in layouts_info:
        if lay["index"] in (layout_map["cover"], layout_map.get("toc")):
            continue
        if name_match(lay, ("节标题", "章节", "section", "过渡", "divider")):
            layout_map["section"] = lay["index"]
            break

    # Prefer clean non-photo-background masters for content/two-column/table slides (e.g. HKUST-GZ M4 white over M3 dark photo!)
    light_first = sorted(layouts_info, key=lambda l: (1 if l.get("has_full_photo_bg") else 0, l["index"]))

    # 4. Comparison & Two-column: require >=2 real body/object slots so misnamed layouts
    #    (e.g. HKUST-GZ `Comparison` which only has 1 TITLE) never hijack two-column slides!
    for lay in light_first:
        if name_match(lay, ("比较", "comparison")) and content_body_count(lay) >= 2:
            layout_map["comparison"] = lay["index"]
            break
    for lay in light_first:
        if lay["index"] == layout_map.get("comparison"):
            continue
        if (name_match(lay, ("两栏", "双栏", "two content")) and content_body_count(lay) >= 2) or (
            has_header_title(lay) >= 1 and content_body_count(lay) == 2
        ):
            layout_map["two_column"] = lay["index"]
            break

    # 5. Content: prioritize real header-title + body/object layouts (never CENTER_TITLE cover clones
    #    like HKUST-GZ M0.L1 which is misnamed `Title and Content` despite being a dark photo cover!)
    reserved = {layout_map.get("cover"), layout_map.get("toc"), layout_map.get("section"), layout_map.get("two_column"), layout_map.get("comparison")}
    for lay in light_first:
        if lay["index"] in reserved:
            continue
        if name_match(lay, ("标题和内容", "title and content", "正文", "内容")) and has_header_title(lay) >= 1 and content_body_count(lay) >= 1:
            layout_map["content"] = lay["index"]
            break
    if "content" not in layout_map:
        for lay in light_first:
            if lay["index"] in reserved:
                continue
            if has_header_title(lay) >= 1 and content_body_count(lay) == 1 and has_center_title(lay) == 0:
                layout_map["content"] = lay["index"]
                break
    if "content" not in layout_map:
        # Custom templates (e.g. SJTU) use a top BODY title + lower BODY content with no CENTER_TITLE
        for lay in light_first:
            if lay["index"] in reserved:
                continue
            if name_match(lay, ("标题和内容", "title and content", "正文", "内容")) and has_center_title(lay) == 0 and has_subtitle(lay) == 0:
                layout_map["content"] = lay["index"]
                break
    if "content" not in layout_map:
        for lay in light_first:
            if lay["index"] in reserved:
                continue
            if name_match(lay, ("标题和内容", "title and content", "正文", "内容")):
                layout_map["content"] = lay["index"]
                break

    # 6. Title-only: strictly require a header title and 0 body/object/subtitle placeholders
    for lay in light_first:
        if has_header_title(lay) >= 1 and content_body_count(lay) == 0 and has_subtitle(lay) == 0:
            if name_match(lay, ("仅标题", "title only", "空白页")):
                layout_map["title_only"] = lay["index"]
                break
    if "title_only" not in layout_map:
        for lay in light_first:
            if lay["index"] in (layout_map.get("cover"), layout_map.get("section")):
                continue
            if has_header_title(lay) >= 1 and content_body_count(lay) == 0 and has_subtitle(lay) == 0:
                layout_map["title_only"] = lay["index"]
                break

    # 7. Closing / Ending layout (by name, or inferred from a thank-you sample slide using a distinct layout)
    for lay in layouts_info:
        if name_match(lay, ("封底", "末尾", "结束", "致谢", "感谢", "closing", "ending", "thank")):
            layout_map["closing"] = lay["index"]
            break
    if "closing" not in layout_map and len(prs.slides) >= 2:
        for tail_slide in list(prs.slides)[-2:]:
            tail_txt = _collect_slide_all_text(tail_slide.shapes).lower()
            if any(k in tail_txt for k in ("thank", "感谢", "谢谢", "致谢", "指正")):
                try:
                    t_idx = partname_to_idx.get(str(tail_slide.slide_layout.part.partname))
                except Exception:
                    t_idx = None
                if t_idx is not None and t_idx not in (layout_map.get("cover"), layout_map.get("content")):
                    layout_map["closing"] = t_idx
                    break

    # 8. Blank: strictly 0 non-meta placeholders
    for lay in light_first:
        if non_meta_count(lay) == 0 and name_match(lay, ("空白", "blank")):
            layout_map["blank"] = lay["index"]
            break
    if "blank" not in layout_map:
        for lay in light_first:
            if non_meta_count(lay) == 0:
                layout_map["blank"] = lay["index"]
                break

    # Fallbacks
    fallback_idx = 1 if len(layouts_info) > 1 else 0
    layout_map.setdefault("content", fallback_idx)
    layout_map.setdefault("toc", layout_map["content"])
    layout_map.setdefault("section", layout_map["cover"])
    layout_map.setdefault("two_column", layout_map.get("comparison", layout_map["content"]))
    layout_map.setdefault("title_only", layout_map.get("content", layout_map.get("blank", fallback_idx)))
    layout_map.setdefault("blank", layouts_info[-1]["index"] if layouts_info else 0)

    return layouts_info, layout_map


def _collect_slide_all_text(shapes: Any) -> str:
    parts: list[str] = []
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                parts.append(_collect_slide_all_text(sh.shapes))
            except Exception:
                pass
        elif sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                parts.append(t)
    return " ".join(parts)


def _detect_template_kind_and_prototypes(prs: Presentation) -> tuple[str, dict[str, int]]:
    """Auto-detect whether a .pptx template is master-layout-driven or prototype-slide-driven.

    - `master_layouts`: visual chrome lives on Slide Masters / Slide Layouts (e.g. THU-PPT-Theme).
    - `clone_slides`: visual chrome (background photos, nav bars, waves, logos) lives directly on
      sample slides themselves as non-placeholder shapes (e.g. ustc-ppt-template).
    """
    n_slides = len(prs.slides)
    if n_slides < 2:
        return "master_layouts", {}

    # Count non-placeholder visual shapes on masters & layouts
    master_decor = 0
    for master in prs.slide_masters:
        master_decor += sum(1 for sh in master.shapes if not sh.is_placeholder)
        for layout in master.slide_layouts:
            master_decor += sum(1 for sh in layout.shapes if not sh.is_placeholder)

    slide_chrome_hits = 0
    ph_text_slides = 0
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    prototypes: dict[str, int] = {}

    for idx, slide in enumerate(prs.slides):
        non_ph_visual = sum(
            1
            for sh in slide.shapes
            if not sh.is_placeholder
            and sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.AUTO_SHAPE)
        )
        # Only count real content/title placeholders (ignore DATE/FOOTER/SLIDE_NUMBER)
        has_ph_text = False
        for sh in slide.shapes:
            if sh.is_placeholder and sh.has_text_frame and sh.text_frame.text.strip():
                pht = str(sh.placeholder_format.type)
                if not any(k in pht for k in ("DATE", "FOOTER", "SLIDE_NUMBER")):
                    has_ph_text = True
                    break
        if has_ph_text:
            ph_text_slides += 1
        if non_ph_visual >= 2:
            slide_chrome_hits += 1

        all_txt = _collect_slide_all_text(slide.shapes).lower()
        has_table = any(sh.has_table for sh in slide.shapes)
        has_content_pic = any(
            sh.shape_type == MSO_SHAPE_TYPE.PICTURE
            and (sh.width / max(slide_w, 1)) < 0.75
            and (sh.height / max(slide_h, 1)) < 0.75
            and (sh.width / max(slide_w, 1)) > 0.22
            for sh in slide.shapes
        )

        if idx == 0:
            prototypes["cover"] = 0
        if "toc" not in prototypes and idx > 0 and any(k in all_txt for k in ("目录", "目  录", "目 录", "contents", "outline")):
            prototypes["toc"] = idx
        if (
            "section" not in prototypes
            and idx > 0
            and idx != prototypes.get("toc")
            and len(slide.shapes) <= 10
            and (
                any(k in all_txt for k in ("本章标题", "part 1", "章节", "section", "分隔页", "过渡页", "divider"))
                or (re.search(r"\b01\b", all_txt) and len(all_txt) < 60)
            )
        ):
            prototypes["section"] = idx
        if (
            "table" not in prototypes
            and has_table
            and idx > 0
            and idx not in (prototypes.get("toc"), prototypes.get("section"), prototypes.get("closing"))
        ):
            prototypes["table"] = idx
        if "timeline" not in prototypes and any(k in all_txt for k in ("时间线", "阶段一", "流程页", "timeline")):
            prototypes["timeline"] = idx
        if "cards" not in prototypes and any(k in all_txt for k in ("三要点", "并列论点", "论点一", "卡片页")):
            prototypes["cards"] = idx
        if "figure" not in prototypes and idx > 1 and has_content_pic and any(k in all_txt for k in ("配图", "两栏图文", "要点")):
            prototypes["figure"] = idx
        if idx == n_slides - 1 and any(k in all_txt for k in ("感谢", "谢谢", "指正", "thank", "q&a")):
            prototypes["closing"] = idx

    # Decide mode: prototype-slide-driven decks carry slide-level non-placeholder chrome and rarely fill content placeholders
    if slide_chrome_hits >= max(2, int(n_slides * 0.6)) and ph_text_slides <= int(n_slides * 0.35):
        prototypes.setdefault("cover", 0)
        prototypes.setdefault("closing", n_slides - 1)
        # Prefer cleanest sparse content slide (e.g. "请输入标题" or sparse body) if no table slide
        clean_content = prototypes.get("table")
        if clean_content is None:
            for idx, slide in enumerate(prs.slides):
                if idx in (prototypes.get("cover"), prototypes.get("toc"), prototypes.get("section"), prototypes.get("closing")):
                    continue
                t = _collect_slide_all_text(slide.shapes)
                if "请输入标题" in t or (len(slide.shapes) <= 7 and idx >= 1):
                    clean_content = idx
                    break
        prototypes.setdefault("content", clean_content if clean_content is not None else min(1, n_slides - 1))
        prototypes.setdefault("two_column", prototypes.get("figure", prototypes["content"]))
        return "clone_slides", prototypes

    return "master_layouts", {}


def inspect_pptx_template(
    pptx_path: Path | str,
    out_dir: Path | None = None,
    school_id: str | None = None,
    name_zh: str | None = None,
    name_en: str | None = None,
    short_name: str | None = None,
) -> dict[str, Any]:
    pptx_path = Path(pptx_path).expanduser().resolve()
    if not pptx_path.exists():
        raise FileNotFoundError(f"PPTX template not found: {pptx_path}")

    prs = Presentation(str(pptx_path))
    xml_info = _extract_theme_xml_info(pptx_path)
    shape_colors = _collect_dominant_shape_colors(prs)
    layouts_info, layout_map = _describe_layouts(prs)
    template_kind, prototype_slides = _detect_template_kind_and_prototypes(prs)

    # Determine primary & accent colors: prioritize dominant non-neutral master shape colors, else theme accent1
    scheme = xml_info.get("scheme_colors", {})
    primary = None
    accent = None
    if shape_colors:
        primary = shape_colors[0]
        if len(shape_colors) > 1:
            accent = shape_colors[1]
    if not primary:
        for key in ("accent1", "dk2", "accent2"):
            c = scheme.get(key)
            if c and not _is_neutral_hex(c):
                primary = c
                break
    if not accent:
        for key in ("accent2", "accent3", "accent4"):
            c = scheme.get(key)
            if c and not _is_neutral_hex(c) and c != primary:
                accent = c
                break

    palette = derive_palette_from_primary(primary or "#1B365D", accent)

    # Aspect ratio
    w_in = round(prs.slide_width / 914400, 3)
    h_in = round(prs.slide_height / 914400, 3)
    aspect = "4:3" if (w_in / max(h_in, 0.1)) < 1.55 else "16:9"

    # Fonts
    fonts = xml_info.get("fonts", {})
    major_ea = (fonts.get("majorFont") or {}).get("ea") or (fonts.get("majorFont") or {}).get("latin") or "Microsoft YaHei"
    minor_ea = (fonts.get("minorFont") or {}).get("ea") or (fonts.get("minorFont") or {}).get("latin") or "Microsoft YaHei"

    stem = pptx_path.stem
    sid = safe_slug(school_id or stem).lower()
    zh = name_zh or stem
    en = name_en or stem
    short = (short_name or re.sub(r"[^A-Za-z0-9]", "", en).upper()[:4] or "UNI")

    extracted_logo_rel: str | None = None
    copied_tpl_rel: str | None = str(pptx_path)

    if out_dir is not None:
        out_dir = out_dir.expanduser().resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        tpl_dest = out_dir / "pptx" / "template.pptx"
        tpl_dest.parent.mkdir(parents=True, exist_ok=True)
        if pptx_path != tpl_dest:
            shutil.copy2(pptx_path, tpl_dest)
        copied_tpl_rel = "pptx/template.pptx"

        logo_abs = _extract_logo_candidate(prs, out_dir / "assets")
        if logo_abs:
            extracted_logo_rel = f"assets/{Path(logo_abs).name}"

    theme: dict[str, Any] = {
        "id": sid,
        "name_zh": zh,
        "name_en": en,
        "short_name": short,
        "aliases": [sid, zh, en, short],
        "motto": "",
        "colors": palette,
        "typography": {
            "heading_zh": f"{major_ea}, PingFang SC, Microsoft YaHei, sans-serif",
            "body_zh": f"{minor_ea}, PingFang SC, Microsoft YaHei, sans-serif",
            "heading_en": f"{(fonts.get('majorFont') or {}).get('latin') or 'Inter'}, Helvetica Neue, Arial, sans-serif",
            "body_en": f"{(fonts.get('minorFont') or {}).get('latin') or 'Inter'}, Helvetica Neue, Arial, sans-serif",
            "mono": "JetBrains Mono, Fira Code, Menlo, Consolas, monospace",
            "pptx_heading_font": major_ea,
            "pptx_body_font": minor_ea,
        },
        "branding": {
            "logo_path": extracted_logo_rel,
            "logo_monogram": short,
            "header_style": "top-bar",
            "cover_style": "split-banner",
            "footer_template": "{school_zh} · {venue}",
        },
        "pptx": {
            "template_path": copied_tpl_rel,
            "template_kind": template_kind,
            "aspect_ratio": aspect,
            "layout_map": layout_map,
            "prototype_slides": prototype_slides,
            "slide_width_in": w_in,
            "slide_height_in": h_in,
        },
        "latex": {
            "theme_sty": None,
            "base_theme": "Madrid",
            "outer_theme": "miniframes",
            "use_ctex": True,
            "community_repo_hint": "",
        },
        "official_resources": {
            "vi_portal_note": f"Auto-extracted from user-supplied PPTX template: {pptx_path.name}",
            "license": "User-supplied local template",
        },
    }

    report = {
        "source_pptx": str(pptx_path),
        "slide_size_in": [w_in, h_in],
        "aspect_ratio": aspect,
        "dominant_shape_colors": shape_colors,
        "scheme_colors": scheme,
        "fonts": fonts,
        "extracted_logo": extracted_logo_rel,
        "template_kind": template_kind,
        "prototype_slides": prototype_slides,
        "layout_map": layout_map,
        "layouts": layouts_info,
    }

    if out_dir is not None:
        (out_dir / "theme.json").write_text(json.dumps(theme, ensure_ascii=False, indent=2), encoding="utf-8")
        (out_dir / "layout_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    return {"theme": theme, "report": report}


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract university theme & layout map from a .pptx template (BYOT).")
    parser.add_argument("pptx_path", type=Path, help="Path to existing university .pptx template")
    parser.add_argument("--out", type=Path, help="Directory to save extracted theme.json, template copy, and assets")
    parser.add_argument("--school-id", help="Slug ID for the extracted school theme")
    parser.add_argument("--name-zh", help="Chinese university name")
    parser.add_argument("--name-en", help="English university name")
    parser.add_argument("--short-name", help="Short abbreviation (e.g. USTC)")
    args = parser.parse_args()

    res = inspect_pptx_template(
        args.pptx_path,
        out_dir=args.out,
        school_id=args.school_id,
        name_zh=args.name_zh,
        name_en=args.name_en,
        short_name=args.short_name,
    )
    print(json.dumps(res["report"], ensure_ascii=False, indent=2))
    if args.out:
        print(f"\nSaved extracted theme bundle to: {args.out.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
