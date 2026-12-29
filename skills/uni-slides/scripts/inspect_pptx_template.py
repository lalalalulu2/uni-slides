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
from pptx.oxml.ns import qn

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


def _safe_shape_type(shape: Any) -> Any:
    """Safely read shape.shape_type without crashing on exotic WPS/Office shapes (e.g. Ink/3D)."""
    try:
        return shape.shape_type
    except Exception:
        return None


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
            if _safe_shape_type(shape) == MSO_SHAPE_TYPE.GROUP:
                try:
                    scan_shapes(shape.shapes)
                except Exception:
                    pass

    for master in prs.slide_masters:
        scan_shapes(master.shapes)
        for layout in master.slide_layouts:
            ltxt = _collect_slide_all_text(layout.shapes).lower()
            if any(k in ltxt for k in ("presentationgo", "slidescarnival", "slidesgo")):
                continue
            scan_shapes(layout.shapes)
    for slide in list(prs.slides)[:5]:
        stxt = _collect_slide_all_text(slide.shapes).lower()
        if any(k in stxt for k in ("presentationgo", "slidescarnival", "slidesgo")):
            continue
        scan_shapes(slide.shapes)

    return [c for c, _ in counter.most_common(6)]


def _extract_logo_candidate(prs: Presentation, assets_dir: Path) -> str | None:
    """Extract the most likely university logo image embedded on masters/layouts."""
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    candidates: list[tuple[float, bytes, str]] = []

    def inspect_container(shapes: Any, bonus: float = 0.0) -> None:
        for shape in shapes:
            if _safe_shape_type(shape) == MSO_SHAPE_TYPE.PICTURE:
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
    # Track which slide masters are actually referenced by sample slides or carry non-full-photo branding (e.g. NUFE M1 vs unused blank M0)
    used_master_ids: set[int] = set()
    for sl in prs.slides:
        try:
            used_master_ids.add(id(sl.slide_layout.slide_master))
        except Exception:
            pass

    master_has_logo_or_decor: dict[int, bool] = {}
    for mi, master in enumerate(prs.slide_masters):
        has_decor = False
        for container in (master, *master.slide_layouts):
            try:
                for sh in container.shapes:
                    if getattr(sh, "is_placeholder", False):
                        continue
                    if _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE:
                        if not (((sh.width or 0) / slide_w) >= 0.85 and ((sh.height or 0) / slide_h) >= 0.85):
                            has_decor = True
                            break
            except Exception:
                pass
            if has_decor:
                break
        master_has_logo_or_decor[mi] = has_decor or (id(master) in used_master_ids)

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
                if _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE:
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
            "master_branded": master_has_logo_or_decor.get(master_idx, False),
            "placeholders": phs,
        })

    def count_exact(lay: dict[str, Any], *types: str) -> int:
        return sum(1 for p in lay["placeholders"] if p["type"] in types)

    def has_header_title(lay: dict[str, Any]) -> int:
        return count_exact(lay, "TITLE", "VERTICAL_TITLE")

    slide_h_in = slide_h / 914400.0

    def has_top_header_title(lay: dict[str, Any]) -> bool:
        """True when a TITLE placeholder sits near the top of the slide (rejecting bottom/mid dividers)."""
        for p in lay["placeholders"]:
            if p["type"] in ("TITLE", "VERTICAL_TITLE"):
                if p["top_in"] <= slide_h_in * 0.38:
                    return True
        return False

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

    # 1. Cover: prefer explicit title/cover layout names or CENTER_TITLE (preferring branded/used masters over blank unused M0!)
    branded_first = sorted(layouts_info, key=lambda l: (0 if l.get("master_branded") else 1, l["index"]))
    for lay in branded_first:
        nm_low = lay["name"].strip().lower()
        if (
            name_match(lay, ("封面", "title slide", "标题幻灯片", "標題投影片", "full title", "simple title", "title opener", "首页", "cover"))
            or nm_low == "title"
            or has_center_title(lay) > 0
        ):
            layout_map["cover"] = lay["index"]
            break
    layout_map.setdefault("cover", branded_first[0]["index"] if branded_first else 0)

    # 2. TOC (separate from section!)
    for lay in branded_first:
        if lay["index"] == layout_map["cover"]:
            continue
        if name_match(lay, ("目录", "outline", "contents", "toc", "agenda")):
            layout_map["toc"] = lay["index"]
            break

    # 3. Section divider
    for lay in branded_first:
        if lay["index"] in (layout_map["cover"], layout_map.get("toc")):
            continue
        if name_match(lay, ("节标题", "章节", "section", "过渡", "分隔", "divider")):
            layout_map["section"] = lay["index"]
            break

    # Prefer clean non-photo-background masters (and branded/used masters over empty unused M0!) for content/two-column/table slides
    light_first = sorted(
        layouts_info,
        key=lambda l: (1 if l.get("has_full_photo_bg") else 0, 0 if l.get("master_branded") else 1, l["index"]),
    )

    # 4. Comparison & Two-column: require >=2 real body/object slots so misnamed layouts
    #    (e.g. HKUST-GZ `Comparison` which only has 1 TITLE) never hijack two-column slides!
    for lay in light_first:
        if name_match(lay, ("比较", "comparison")) and content_body_count(lay) >= 2:
            layout_map["comparison"] = lay["index"]
            break
    for lay in light_first:
        if lay["index"] == layout_map.get("comparison"):
            continue
        if (name_match(lay, ("两栏", "双栏", "兩項物件", "two content", "two column")) and content_body_count(lay) >= 2) or (
            has_header_title(lay) >= 1 and has_top_header_title(lay) and content_body_count(lay) == 2
        ):
            layout_map["two_column"] = lay["index"]
            break

    # 5. Content: prioritize real top-header-title + body/object layouts (never CENTER_TITLE cover clones,
    #    section dividers, bottom-title slides, instruction layouts, or cover/closing layouts!)
    reserved = {layout_map.get("cover"), layout_map.get("toc"), layout_map.get("section"), layout_map.get("two_column"), layout_map.get("comparison")}
    cover_or_closing_kw = ("封面", "首页", "封底", "尾页", "cover", "closing", "ending", "title slide", "标题幻灯片", "標題投影片", "0_title_")
    non_content_kw = (*cover_or_closing_kw, "section", "divider", "分隔", "过渡", "节标题", "章节", "bottom", "instructions", "conversions")
    content_kw = (
        "标题和内容", "標題及物件", "title and content", "title and objects", "title and body",
        "1_standard", "header w/bullets", "header w/copy", "bulleted list", "content", "正文", "内容", "内页",
    )

    def is_cover_or_closing_name(lay: dict[str, Any]) -> bool:
        nm_low = lay["name"].strip().lower()
        return nm_low == "title" or name_match(lay, cover_or_closing_kw)

    def is_non_content_name(lay: dict[str, Any]) -> bool:
        nm_low = lay["name"].strip().lower()
        return nm_low == "title" or name_match(lay, non_content_kw)

    def is_two_col_name(lay: dict[str, Any]) -> bool:
        return name_match(lay, ("two content", "two column", "两栏", "双栏", "兩項物件", "comparison", "比较"))

    for lay in light_first:
        if lay["index"] in reserved or is_non_content_name(lay) or is_two_col_name(lay):
            continue
        if name_match(lay, content_kw) and has_top_header_title(lay) and content_body_count(lay) >= 1:
            layout_map["content"] = lay["index"]
            break
    if "content" not in layout_map:
        for lay in light_first:
            if lay["index"] in reserved or is_non_content_name(lay) or is_two_col_name(lay):
                continue
            if has_top_header_title(lay) and content_body_count(lay) == 1 and has_center_title(lay) == 0:
                layout_map["content"] = lay["index"]
                break
    if "content" not in layout_map:
        # Custom templates (e.g. SJTU `标题和内容`, BIT `内页样式1-常规`, NEU `内页`, Yale `Bulleted List`)
        for lay in light_first:
            if lay["index"] in reserved or is_non_content_name(lay) or is_two_col_name(lay):
                continue
            if name_match(lay, content_kw) and has_center_title(lay) == 0 and has_subtitle(lay) == 0:
                layout_map["content"] = lay["index"]
                break
    if "content" not in layout_map:
        for lay in light_first:
            if lay["index"] in reserved or is_non_content_name(lay) or is_two_col_name(lay):
                continue
            if name_match(lay, content_kw):
                layout_map["content"] = lay["index"]
                break

    # 6. Title-only: strictly require a TOP header title and 0 body/object/subtitle placeholders
    for lay in light_first:
        if is_non_content_name(lay):
            continue
        if has_top_header_title(lay) and content_body_count(lay) == 0 and has_subtitle(lay) == 0:
            if name_match(lay, ("仅标题", "title only", "title at the top", "空白页", "内页")):
                layout_map["title_only"] = lay["index"]
                break
    if "title_only" not in layout_map:
        for lay in light_first:
            if lay["index"] in (layout_map.get("cover"), layout_map.get("section")) or is_non_content_name(lay):
                continue
            if has_top_header_title(lay) and content_body_count(lay) == 0 and has_subtitle(lay) == 0:
                layout_map["title_only"] = lay["index"]
                break

    # 7. Closing / Ending layout (by name, or inferred from a thank-you sample slide using a distinct layout)
    for lay in layouts_info:
        if name_match(lay, ("封底", "尾页", "末尾", "结束", "致谢", "感谢", "closing", "ending", "thank")):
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
        if _safe_shape_type(sh) == MSO_SHAPE_TYPE.GROUP:
            try:
                parts.append(_collect_slide_all_text(sh.shapes))
            except Exception:
                pass
        elif sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                parts.append(t)
    return " ".join(parts)


def _count_text_shapes(shapes: Any) -> int:
    n = 0
    for sh in shapes:
        if _safe_shape_type(sh) == MSO_SHAPE_TYPE.GROUP:
            try:
                n += _count_text_shapes(sh.shapes)
            except Exception:
                pass
        elif sh.has_text_frame and sh.text_frame.text.strip():
            n += 1
    return n


def _detect_template_kind_and_prototypes(prs: Presentation) -> tuple[str, dict[str, int]]:
    """Auto-detect whether a .pptx template is master-layout-driven or prototype-slide-driven.

    - `master_layouts`: visual chrome lives on Slide Masters / Slide Layouts (e.g. THU-PPT-Theme).
    - `clone_slides`: visual chrome (background photos, nav bars, waves, logos) lives directly on
      sample slides themselves as non-placeholder shapes (e.g. ustc-ppt-template).
    """
    n_slides = len(prs.slides)
    if n_slides < 2:
        return "master_layouts", {}

    def _has_bg_blip(elem: Any) -> bool:
        try:
            bg = elem.cSld.find(qn("p:bg"))
            return bg is not None and bg.find(f".//{qn('a:blip')}") is not None
        except Exception:
            return False

    # Check whether ANY slide layout across ALL masters has usable TITLE + BODY/OBJECT placeholders,
    # and whether masters/layouts carry actual branding artwork (images, background blips, or banners).
    has_any_usable_content_layout = False
    master_has_branding_visual = False
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    for master in prs.slide_masters:
        if _has_bg_blip(master._element):
            master_has_branding_visual = True
        for sh in master.shapes:
            if not getattr(sh, "is_placeholder", False) and _safe_shape_type(sh) in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP):
                master_has_branding_visual = True
        for layout in master.slide_layouts:
            if _has_bg_blip(layout._element):
                master_has_branding_visual = True
            for sh in layout.shapes:
                if not getattr(sh, "is_placeholder", False) and _safe_shape_type(sh) in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP):
                    master_has_branding_visual = True
            has_t = False
            has_b = False
            for ph in layout.placeholders:
                try:
                    pht = str(ph.placeholder_format.type).split(".")[-1].split(" ")[0]
                except Exception:
                    continue
                if pht in ("TITLE", "VERTICAL_TITLE"):
                    has_t = True
                elif pht in ("BODY", "OBJECT"):
                    has_b = True
            if has_t and has_b:
                has_any_usable_content_layout = True

    slide_chrome_hits = 0
    slide_bg_image_hits = 0
    ph_text_slides = 0
    prototypes: dict[str, int] = {}
    toc_candidates: list[tuple[int, int]] = []  # (score, idx)
    notice_markers = ("使用说明", "更新日志", "注意事项", "请使用office", "changelog", "ppt封面版式", "封面版式", "提示")

    for idx, slide in enumerate(prs.slides):
        non_ph_visual = sum(
            1
            for sh in slide.shapes
            if not sh.is_placeholder
            and _safe_shape_type(sh) in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.AUTO_SHAPE)
        )
        if _has_bg_blip(slide._element) and not _has_bg_blip(slide.slide_layout._element) and not _has_bg_blip(slide.slide_layout.slide_master._element):
            slide_bg_image_hits += 1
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
        n_txt = _count_text_shapes(slide.shapes)
        has_table = any(sh.has_table for sh in slide.shapes)
        has_content_pic = any(
            _safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE
            and ((sh.width or 0) / max(slide_w, 1)) < 0.75
            and ((sh.height or 0) / max(slide_h, 1)) < 0.75
            and ((sh.width or 0) / max(slide_w, 1)) > 0.22
            for sh in slide.shapes
        )

        # Cover: skip usage-notice / changelog / category-divider intro slides (e.g. SCUT Slide 0/1, UPC Slide 0)
        if "cover" not in prototypes and idx <= 5:
            is_notice = any(m in all_txt for m in notice_markers) and (len(all_txt) < 120 or "更新日志" in all_txt or "office" in all_txt)
            if not is_notice and not has_table and n_txt >= 1:
                prototypes["cover"] = idx

        # TOC: collect scored candidates (never slides with tables; strongly prefer `目录`/`contents` with >=3 text boxes!)
        if idx > prototypes.get("cover", 0) and not has_table:
            if any(k in all_txt for k in ("目录", "目  录", "目 录", "contents", "outline")):
                score = 0
                if any(k in all_txt for k in ("目录", "目  录", "目 录", "contents")):
                    score += 5
                if n_txt >= 4:
                    score += 4
                elif n_txt >= 3:
                    score += 2
                if any(m in all_txt for m in ("01", "1", "章节一", "part 1")):
                    score += 3
                toc_candidates.append((score, idx))

        if (
            "section" not in prototypes
            and idx > prototypes.get("cover", 0)
            and not has_table
            and len(slide.shapes) <= 10
            and not any(k in all_txt for k in ("目录", "目  录", "contents"))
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
            and idx not in (prototypes.get("section"), prototypes.get("closing"))
        ):
            prototypes["table"] = idx
        if "timeline" not in prototypes and any(k in all_txt for k in ("时间线", "阶段一", "流程页", "timeline")):
            prototypes["timeline"] = idx
        if "cards" not in prototypes and any(k in all_txt for k in ("三要点", "并列论点", "论点一", "卡片页")):
            prototypes["cards"] = idx
        if "figure" not in prototypes and idx > 1 and has_content_pic and any(k in all_txt for k in ("配图", "两栏图文", "要点")):
            prototypes["figure"] = idx

    if toc_candidates:
        toc_candidates.sort(key=lambda item: (-item[0], item[1]))
        prototypes["toc"] = toc_candidates[0][1]
        if prototypes.get("section") == prototypes["toc"]:
            prototypes.pop("section", None)

    # Search from the end backwards for a clean closing slide (never pick a table slide or dense instruction slide!)
    for idx in range(n_slides - 1, 0, -1):
        sl = prs.slides[idx]
        if any(sh.has_table for sh in sl.shapes):
            continue
        all_txt = _collect_slide_all_text(sl.shapes).lower()
        if len(sl.shapes) <= 16 and any(
            k in all_txt for k in ("感谢", "谢谢", "指正", "thank", "q&a", "q & a", "演讲结束", "汇报完毕", "答辩结束")
        ):
            prototypes["closing"] = idx
            break

    # Decide mode:
    # 1. Per-slide background-image templates whose SlideMaster/Layouts are plain white (e.g. LZU official templates), OR
    # 2. Standard prototype-slide-driven decks (slide-level visual chrome, minimal placeholder text), OR
    # 3. Templates whose SlideLayouts have ZERO usable TITLE+BODY/OBJECT placeholders (e.g. XJTU, HFUT, NENU!)
    # Guard: a 2-slide deck whose SlideMaster/Layouts ALREADY carry branding artwork + usable layouts
    # (e.g. Imperial College London) is master_layouts even if someone pasted graphics on the 2 sample slides.
    per_slide_bg_mode = slide_bg_image_hits >= max(2, int(n_slides * 0.6)) and not master_has_branding_visual
    is_tiny_master_deck = (
        n_slides <= 2 and master_has_branding_visual and has_any_usable_content_layout and slide_bg_image_hits == 0
    )
    is_clone_mode = per_slide_bg_mode or (
        not is_tiny_master_deck
        and (
            (slide_chrome_hits >= max(2, int(n_slides * 0.6)) and ph_text_slides <= int(n_slides * 0.35))
            or (not has_any_usable_content_layout and ph_text_slides <= int(n_slides * 0.35))
        )
    )
    if is_clone_mode:
        prototypes.setdefault("cover", 0)
        if "closing" not in prototypes:
            last_sl = prs.slides[n_slides - 1]
            last_txt = _collect_slide_all_text(last_sl.shapes).lower()
            last_has_table = any(sh.has_table for sh in last_sl.shapes)
            looks_like_sample_content = last_has_table or any(
                m in last_txt for m in ("请输入文本", "输入文本", "商业计划书", "项目简介", "参考左侧", "lorem ipsum")
            )
            if not looks_like_sample_content and len(last_sl.shapes) <= 6 and n_slides > 2:
                prototypes["closing"] = n_slides - 1
            else:
                prototypes["closing"] = prototypes["cover"]
        # Prefer cleanest sparse LIGHT-background content slide (never section dividers like UCAS `Part.02`
        # dark blue slides, nor TOC/Cover/Closing/icon-pack slides!)
        bad_lay_kw = ("目录", "contents", "toc", "封面", "cover", "封底", "尾页", "closing", "ending")
        divider_txt_kw = ("part.", "part ", "章节", "过渡页", "备用图标", "致  谢", "致谢")

        def _slide_is_dark(sl: Any) -> bool:
            try:
                for sh in sl.shapes:
                    if _safe_shape_type(sh) == MSO_SHAPE_TYPE.AUTO_SHAPE:
                        if ((sh.width or 0) / max(slide_w, 1)) >= 0.72 and ((sh.height or 0) / max(slide_h, 1)) >= 0.72:
                            if sh.fill and sh.fill.type == 1 and sh.fill.fore_color.rgb is not None:
                                r, g, b = sh.fill.fore_color.rgb
                                if (0.299 * r + 0.587 * g + 0.114 * b) < 115:
                                    return True
            except Exception:
                pass
            return False

        clean_content = prototypes.get("table")
        if clean_content is None:
            scored_content: list[tuple[int, int]] = []
            for idx, slide in enumerate(prs.slides):
                if idx in (prototypes.get("cover"), prototypes.get("toc"), prototypes.get("section"), prototypes.get("closing")):
                    continue
                lay_nm = (slide.slide_layout.name or "").lower()
                if any(k in lay_nm for k in bad_lay_kw):
                    continue
                t = _collect_slide_all_text(slide.shapes)
                tl = t.lower()
                if any(m in tl for m in notice_markers) or any(m in tl for m in divider_txt_kw):
                    continue
                is_dark = _slide_is_dark(slide)
                sc = 0
                if not is_dark:
                    sc += 10
                if "请输入标题" in t:
                    sc += 8
                if 4 <= len(slide.shapes) <= 18:
                    sc += 4
                elif len(slide.shapes) <= 26:
                    sc += 2
                scored_content.append((sc, -len(slide.shapes), idx))
            if scored_content:
                scored_content.sort(key=lambda item: (-item[0], -item[1], item[2]))
                clean_content = scored_content[0][2]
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
