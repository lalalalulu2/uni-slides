"""End-to-end tests for uni-slides: 6/6 real PPTX + Marp + Beamer templates, catalog discovery & BYOT."""

from __future__ import annotations

import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "skills" / "uni-slides" / "scripts"
EXAMPLES_DIR = REPO_ROOT / "skills" / "uni-slides" / "examples"
TEMPLATES_DIR = REPO_ROOT / "skills" / "uni-slides" / "templates" / "universities"
sys.path.insert(0, str(SCRIPTS_DIR))

from build_deck import build_deck  # noqa: E402
from common import get_cache_root, get_cache_unis_dir, list_universities, load_theme, resolve_university_dir  # noqa: E402
from discover_template import ensure_school_templates, find_catalog_entry  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE_TYPE  # noqa: E402
from validate_ir import validate_ir  # noqa: E402
from verify_catalog import verify_catalog  # noqa: E402


def _make_mock_university_pptx(path: Path, logo_png: Path) -> Path:
    img = Image.new("RGBA", (128, 128), (11, 93, 59, 255))
    draw = ImageDraw.Draw(img)
    draw.ellipse([16, 16, 112, 112], outline=(218, 165, 32, 255), width=8)
    img.save(logo_png, format="PNG")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    banner = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.45))
    banner.fill.solid()
    banner.fill.fore_color.rgb = RGBColor(0x0B, 0x5D, 0x3B)
    banner.line.fill.background()

    accent = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.45), Inches(3.2), Inches(0.08))
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(0xDA, 0xA5, 0x20)
    accent.line.fill.background()

    s1.shapes.add_picture(str(logo_png), Inches(12.2), Inches(0.55), width=Inches(0.75), height=Inches(0.75))
    s1.shapes.title.text = "Official Sample Cover"

    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Official Sample Content"

    prs.save(str(path))
    return path


def test_registry_and_catalog_aliases() -> None:
    unis = list_universities()
    ids = {u["id"] for u in unis}
    assert {"generic-academic", "thu", "pku", "sjtu", "zju", "fdu", "ustc"}.issubset(ids)

    assert resolve_university_dir("清华大学").name == "thu"
    assert resolve_university_dir("上交").name == "sjtu"
    assert resolve_university_dir("ZJU").name == "zju"
    assert resolve_university_dir("复旦").name == "fdu"
    assert resolve_university_dir("北大").name == "pku"
    assert resolve_university_dir("中科大").name == "ustc"

    # Catalog lookup covers 24 universities including non-preinstalled schools
    for query, exp_id in [
        ("武汉大学", "whu"), ("南大", "nju"), ("北航", "buaa"), ("国科大", "ucas"),
        ("西安交大", "xjtu"), ("哈工大", "hit"), ("华科", "hust"),
        ("港大", "hku"), ("港中文", "cuhk"), ("港科大", "hkust"), ("澳大", "um"),
        ("南科大", "sustech"), ("上科大", "shanghaitech"), ("西湖大学", "westlake"), ("港科广", "hkustgz"),
    ]:
        hit = find_catalog_entry(query)
        assert hit is not None and hit["id"] == exp_id

    thu_theme = load_theme(school="清华")
    assert thu_theme["colors"]["primary"] == "#660874"
    assert thu_theme["pptx"]["template_kind"] == "master_layouts"


def test_examples_validate_cleanly() -> None:
    for name in ("thesis_defense.ir.json", "course_report.ir.json"):
        errors, warnings = validate_ir(EXAMPLES_DIR / name)
        assert errors == [], f"Unexpected errors in {name}: {errors}"
        assert warnings == [], f"Unexpected warnings in {name}: {warnings}"


def test_all_six_core_schools_use_real_pptx_marp_and_beamer(tmp_path: Path) -> None:
    expected = {
        "thu": ("THUslides", "master_layouts", "thu_tuna", "Tsinghua.sty"),
        "pku": ("PKUSimple", "clone_slides", "pku_infaaa", "PekingU.sty"),
        "zju": ("zju", "clone_slides", "zju_qychen", "zju_beamer.sty"),
        "fdu": ("FDUBlue", "clone_slides", "fdu_chenyadong", "fudan_beamer.sty"),
        "sjtu": ("SJTU", "master_layouts", "sjtu_sjtug", "beamerthemesjtubeamer.sty"),
        "ustc": ("USTC", "clone_slides", "ustc_ustctug", "ustcbeamer.sty"),
    }
    for school_id, (exp_marp, exp_pptx_mode, exp_tex_mode, exp_sty) in expected.items():
        out_dir = tmp_path / f"{school_id}_out"
        report = build_deck(
            ir_path=EXAMPLES_DIR / "thesis_defense.ir.json",
            out_dir=out_dir,
            formats=["html", "pptx", "latex"],
            school=school_id,
            auto_fetch=False,
        )
        assert report["ok"] is True, f"{school_id} failed: {report}"

        # HTML: real Marp theme, offline self-contained
        html_res = report["outputs"]["html"]
        assert html_res["engine"] == "marp-cli"
        assert html_res["marp_theme"] == exp_marp
        assert Path(html_res["markdown_path"]).exists()
        html_text = Path(html_res["output_path"]).read_text(encoding="utf-8")
        assert not re.search(r"@import\s+url\([\"']?https?://", html_text)

        # PPTX: ALL 6 schools reuse real upstream .pptx templates (master_layouts or clone_slides!)
        pptx_res = report["outputs"]["pptx"]
        assert pptx_res["mode"] == exp_pptx_mode, f"{school_id}: expected {exp_pptx_mode}, got {pptx_res['mode']}"
        assert pptx_res["source_template"] is not None
        assert pptx_res["audit"]["ok"] is True
        assert pptx_res["audit"]["slide_count"] == 12
        assert pptx_res["audit"]["placeholder_leftovers"] == []
        assert pptx_res["audit"]["slides_with_notes"] == 12

        # LaTeX: real upstream .sty bundled in Overleaf zip
        tex_res = report["outputs"]["latex"]
        assert tex_res["mode"] == exp_tex_mode
        assert tex_res["lint"]["ok"] is True
        with zipfile.ZipFile(tex_res["overleaf_bundle"]) as zf:
            assert exp_sty in zf.namelist(), f"{exp_sty} missing from {school_id} Overleaf zip"


def test_discover_template_local_cache_hit() -> None:
    res = ensure_school_templates("北京大学", ["html", "pptx", "latex"], auto_fetch=False)
    assert res["school_id"] == "pku"
    assert res["formats"]["html"]["ready"] is True
    assert res["formats"]["pptx"]["ready"] is True
    assert res["formats"]["latex"]["ready"] is True


def test_byot_pptx_auto_detects_master_and_clone_modes(tmp_path: Path) -> None:
    # 1. Master-layout BYOT .pptx
    mock_tpl = _make_mock_university_pptx(tmp_path / "mock_uni.pptx", tmp_path / "mock_logo.png")
    report_m = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=tmp_path / "byot_master_out",
        formats=["pptx", "html", "latex"],
        pptx_template=mock_tpl,
        school_name="翡翠理工大学",
        auto_fetch=False,
    )
    assert report_m["ok"] is True
    assert report_m["school"]["primary_color"] == "#0B5D3B"
    assert report_m["byot_extraction"]["template_kind"] == "master_layouts"
    assert report_m["outputs"]["pptx"]["mode"] == "master_layouts"
    assert report_m["outputs"]["pptx"]["audit"]["ok"] is True

    # 2. Slide-prototype BYOT .pptx (pass real ZJU .pptx from user cache via generic --template)
    zju_tpl = get_cache_unis_dir() / "zju" / "upstream" / "pptx" / "template.pptx"
    report_c = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=tmp_path / "byot_clone_out",
        formats=["pptx"],
        pptx_template=zju_tpl,
        school_name="自定义克隆模板校",
        auto_fetch=False,
    )
    assert report_c["ok"] is True
    assert report_c["byot_extraction"]["template_kind"] == "clone_slides"
    assert report_c["outputs"]["pptx"]["mode"] == "clone_slides"
    assert report_c["outputs"]["pptx"]["audit"]["ok"] is True


def test_byot_beamer_sty_adaptation(tmp_path: Path) -> None:
    sty_file = tmp_path / "beamerthememocktech.sty"
    sty_file.write_text(
        "\\ProvidesPackage{beamerthememocktech}\n"
        "\\definecolor{uniPrimary}{HTML}{124E78}\n"
        "\\definecolor{uniAccent}{HTML}{D97706}\n"
        "\\usetheme{Madrid}\n",
        encoding="utf-8",
    )
    out_dir = tmp_path / "byot_beamer_out"
    report = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=out_dir,
        formats=["latex", "html", "pptx"],
        beamer_template=sty_file,
        school_name="星海科技大学",
        auto_fetch=False,
    )
    assert report["ok"] is True
    assert report["school"]["primary_color"] == "#124E78"
    assert report["outputs"]["latex"]["mode"] == "byot_sty"
    assert report["outputs"]["latex"]["lint"]["ok"] is True
    main_tex = Path(report["outputs"]["latex"]["main_tex"]).read_text(encoding="utf-8")
    assert "\\usetheme{mocktech}" in main_tex


def test_verify_catalog_offline_and_slim_skill_dir() -> None:
    res = verify_catalog(check_remote=False)
    assert res["ok"] is True, f"Catalog validation failed: {res['errors']}"
    assert res["coverage"]["total"] >= 253
    assert res["coverage"]["tier_985"] == 39
    assert res["coverage"]["tier_211"] == 76
    assert res["coverage"]["tier_ucas"] == 1
    assert res["coverage"]["tier_double_first_class"] == 31
    # All 147 official 2nd-Round Double First-Class universities covered 100%!
    assert (
        res["coverage"]["tier_985"]
        + res["coverage"]["tier_211"]
        + res["coverage"]["tier_ucas"]
        + res["coverage"]["tier_double_first_class"]
        == 147
    )
    assert res["coverage"]["tier_hk_mo"] == 8
    assert res["coverage"]["tier_featured"] >= 54
    assert res["coverage"]["tier_overseas"] >= 39
    assert res["coverage"]["tier_research_institute"] >= 4
    assert res["coverage"]["pptx"] >= 162
    assert res["coverage"]["marp"] >= 18
    assert res["coverage"]["beamer"] >= 157

    # Ensure Skill directory itself remains lightweight with zero bundled upstream binaries
    upstream_dirs = list(TEMPLATES_DIR.glob("*/upstream"))
    assert upstream_dirs == [], f"Binary upstream templates leaked into Skill dir: {upstream_dirs}"


def test_intranet_school_prompts_user_and_save_school_persists(monkeypatch, tmp_path: Path) -> None:
    """Verify intranet-only 985/211 school immediately prompts user for .pptx,
    and --save-school caches their uploaded .pptx permanently under ~/.cache/uni-slides/."""
    custom_cache = tmp_path / "user_cache"
    monkeypatch.setenv("UNI_SLIDES_CACHE_DIR", str(custom_cache))

    # 1. NUDT (国防科技大学) has pptx_availability='intranet_only' -> immediate user prompt
    disc = ensure_school_templates("国防科技大学", ["pptx"], auto_fetch=True, search_github=True)
    assert disc["school_id"] == "nudt"
    assert disc["requires_user_template"] is True
    assert disc["formats"]["pptx"]["ready"] is False
    assert disc["formats"]["pptx"]["source"] == "intranet_only"
    assert "请直接发送" in disc["formats"]["pptx"]["user_prompt"]

    # 2. User sends their school's official .pptx once with save_school=True
    mock_nudt = _make_mock_university_pptx(tmp_path / "nudt_official.pptx", tmp_path / "nudt_logo.png")
    report = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=tmp_path / "nudt_out",
        formats=["pptx"],
        school="国防科技大学",
        pptx_template=mock_nudt,
        auto_fetch=False,
        save_school=True,
    )
    assert report["ok"] is True
    assert report["saved_school_cache"]["saved"] is True
    assert report["saved_school_cache"]["school_id"] == "nudt"
    assert (custom_cache / "universities" / "nudt" / "upstream" / "pptx" / "template.pptx").exists()

    # 3. Next time user only says "国防科大" -> instant local cache hit, no upload needed!
    disc2 = ensure_school_templates("国防科大", ["pptx", "html"], auto_fetch=False)
    assert disc2["school_id"] == "nudt"
    assert disc2["formats"]["pptx"]["ready"] is True
    assert disc2["formats"]["pptx"]["source"] == "local_cache"
    # Saving a real .pptx also automatically derives a real-asset Marp HTML theme!
    assert disc2["formats"]["html"]["ready"] is True
    assert (custom_cache / "universities" / "nudt" / "upstream" / "marp_from_pptx" / "theme.css").exists()

    # 4. Build HTML directly from that derived real-PPTX Marp theme -> self-contained offline HTML with real logo
    html_report = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=tmp_path / "nudt_html_out",
        formats=["html"],
        school="国防科大",
        auto_fetch=False,
    )
    assert html_report["ok"] is True
    assert html_report["outputs"]["html"]["marp_theme"] == "uni_nudt"
    html_text = Path(html_report["outputs"]["html"]["output_path"]).read_text(encoding="utf-8")
    assert "data:image/" in html_text
    assert "@import url('http" not in html_text and '@import url("http' not in html_text


def test_short_acronym_ids_never_collide_in_resolution(monkeypatch, tmp_path: Path) -> None:
    """Regression test: caching 'swu' must NEVER cause 'swufe' to resolve to 'swu' (and similarly cumt/cumtb, cug/cugb)."""
    import json
    from common import resolve_university_dir
    from discover_template import _register_university, find_catalog_entry

    custom_cache = tmp_path / "collision_cache"
    monkeypatch.setenv("UNI_SLIDES_CACHE_DIR", str(custom_cache))
    swu_dir = custom_cache / "universities" / "swu"
    swu_dir.mkdir(parents=True)
    swu_theme = {"id": "swu", "name_zh": "西南大学", "name_en": "Southwest University", "short_name": "SWU", "aliases": ["西大", "西南大学", "SWU"]}
    (swu_dir / "theme.json").write_text(json.dumps(swu_theme, ensure_ascii=False), encoding="utf-8")
    _register_university(swu_theme)

    # Exact catalog lookup must distinguish swu vs swufe, cumt vs cumtb, cug vs cugb
    assert find_catalog_entry("swufe")["id"] == "swufe"
    assert find_catalog_entry("cumtb")["id"] == "cumtb"
    assert find_catalog_entry("cugb")["id"] == "cugb"

    # resolve_university_dir('swufe') must NOT return cached 'swu'
    try:
        resolved = resolve_university_dir("swufe")
        assert resolved.name != "swu", f"swufe wrongly collided with {resolved}"
    except ValueError:
        pass

    # Multi-character Chinese full name with college suffix still resolves cleanly
    assert resolve_university_dir("西南大学计算机学院").name == "swu"


def test_cache_dir_env_isolation(monkeypatch, tmp_path: Path) -> None:
    custom_cache = tmp_path / "isolated_cache"
    monkeypatch.setenv("UNI_SLIDES_CACHE_DIR", str(custom_cache))
    assert get_cache_root() == custom_cache
    assert get_cache_unis_dir() == custom_cache / "universities"

    # Bundled core schools still resolve even with an empty cache dir
    ids = {u["id"] for u in list_universities()}
    assert {"generic-academic", "thu", "pku", "zju", "fdu", "sjtu", "ustc"}.issubset(ids)


def test_cloned_content_slides_have_zero_logo_or_decor_overlaps(tmp_path: Path) -> None:
    def _box(sh) -> tuple[float, float, float, float]:
        l, t, w, h = sh.left / 914400, sh.top / 914400, sh.width / 914400, sh.height / 914400
        return (l, t, l + w, t + h)

    def _inter(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
        return max(0.0, min(a[2], b[2]) - max(a[0], b[0])) * max(0.0, min(a[3], b[3]) - max(a[1], b[1]))

    for school_id in ("pku", "fdu"):
        report = build_deck(
            ir_path=EXAMPLES_DIR / "thesis_defense.ir.json",
            out_dir=tmp_path / f"{school_id}_geo",
            formats=["pptx"],
            school=school_id,
            auto_fetch=False,
        )
        prs = Presentation(report["outputs"]["pptx"]["output_path"])
        sw, sh = prs.slide_width / 914400, prs.slide_height / 914400
        for idx in range(4, 12):  # Content slides S4..S11
            sl = prs.slides[idx - 1]
            texts, pics = [], []
            for shape in sl.shapes:
                b = _box(shape)
                w, h = b[2] - b[0], b[3] - b[1]
                if shape.has_text_frame and shape.text_frame.text.strip():
                    assert b[0] >= -0.1 and b[1] >= -0.1 and b[2] <= sw + 0.15 and b[3] <= sh + 0.15
                    texts.append((shape.name, b))
                elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    if (w * h) / (sw * sh) < 0.55 and w > 0.25 and h > 0.25:
                        pics.append((shape.name, b))
            for tn, tb in texts:
                for pn, pb in pics:
                    assert _inter(tb, pb) <= 0.05, f"{school_id} S{idx}: {tn} overlaps {pn}"


def test_standalone_copied_skill_runs_from_unrelated_workspace(tmp_path: Path) -> None:
    """Copy ONLY skills/uni-slides (no repo, no pyproject.toml, no .venv, no node_modules)
    and invoke it via `uv run` from an unrelated directory containing a conflicting pyproject.toml."""
    copied_skill = tmp_path / "installed_skill" / "uni-slides"
    shutil.copytree(
        REPO_ROOT / "skills" / "uni-slides",
        copied_skill,
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc"),
    )

    unrelated_ws = tmp_path / "student_thesis"
    unrelated_ws.mkdir()
    (unrelated_ws / "pyproject.toml").write_text(
        '[project]\nname = "unrelated-thesis"\nversion = "0.0.1"\nrequires-python = ">=3.10"\ndependencies = []\n',
        encoding="utf-8",
    )

    # 1. validate_ir via PEP 723 from unrelated workspace
    ir_file = copied_skill / "examples" / "course_report.ir.json"
    p_val = subprocess.run(
        ["uv", "run", str(copied_skill / "scripts" / "validate_ir.py"), str(ir_file)],
        cwd=unrelated_ws,
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert p_val.returncode == 0, f"validate_ir failed:\n{p_val.stdout}\n{p_val.stderr}"

    # 2. Full pptx + html + latex build via PEP 723 from unrelated workspace
    out_dir = unrelated_ws / "deck_out"
    p_bld = subprocess.run(
        [
            "uv",
            "run",
            str(copied_skill / "scripts" / "build_deck.py"),
            "--ir",
            str(ir_file),
            "--school",
            "北京大学",
            "--formats",
            "pptx,html,latex",
            "--out",
            str(out_dir),
            "--no-auto-fetch",
        ],
        cwd=unrelated_ws,
        capture_output=True,
        text=True,
        timeout=120,
    )
    assert p_bld.returncode == 0, f"build_deck failed:\n{p_bld.stdout}\n{p_bld.stderr}"
    assert (out_dir / "pku_course_report.pptx").exists()
    assert (out_dir / "pku_course_report.html").exists()
    assert (out_dir / "pku_course_report_latex" / "overleaf_bundle.zip").exists()
    assert list(copied_skill.glob("templates/universities/*/upstream")) == []


def test_all_core_schools_pass_geometric_layout_audit(tmp_path: Path) -> None:
    """Every core bundled school (master_layouts + clone_slides) must pass both leftover
    and geometric OOB/overlap audit with zero layout warnings."""
    for school_id in ("thu", "pku", "sjtu", "fdu", "zju", "ustc"):
        report = build_deck(
            ir_path=EXAMPLES_DIR / "thesis_defense.ir.json",
            out_dir=tmp_path / f"audit_{school_id}",
            formats=["pptx"],
            school=school_id,
            auto_fetch=False,
        )
        aud = report["outputs"]["pptx"]["audit"]
        assert aud["ok"] is True, f"{school_id} leftovers: {aud['placeholder_leftovers']}"
        assert aud["layout_ok"] is True, f"{school_id} layout warnings: {aud['layout_warnings']}"


def test_layout_chrome_collision_avoidance_and_decorative_shape_safety(tmp_path: Path) -> None:
    """Regression test for CQU-style templates where top-left logo + top-right nav tabs live on
    slide_layout and decorative giant AutoShapes carry stray characters on TOC/Section slides."""
    import copy
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    tpl_path = tmp_path / "cqu_like.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Put top-left brand badge + 4 top-right nav tabs onto content_lay (slide_layouts[6]);
    # cover/TOC/section/closing use clean blank layout slide_layouts[5] without content header chrome (just like CQU!)
    clean_lay = prs.slide_layouts[5]
    content_lay = prs.slide_layouts[6]
    tmp_slide = prs.slides.add_slide(content_lay)
    logo_box = tmp_slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.39), Inches(0.10), Inches(1.84), Inches(0.59))
    logo_box.text_frame.text = "测试大学"
    content_lay.shapes._spTree.append(copy.deepcopy(logo_box._element))
    for i, nav_txt in enumerate(("研究背景", "研究方法", "研究内容", "研究结论")):
        tab = tmp_slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.25 + i * 1.77), Inches(0.0), Inches(1.77), Inches(0.79))
        tab.text_frame.text = nav_txt
        content_lay.shapes._spTree.append(copy.deepcopy(tab._element))
    # Drop helper tmp_slide
    sld_id = prs.slides._sldIdLst[0]
    prs.part.drop_rel(sld_id.rId)
    prs.slides._sldIdLst.remove(sld_id)

    # Slide 0: Cover
    s0 = prs.slides.add_slide(clean_lay)
    for ph in list(s0.placeholders):
        ph._element.getparent().remove(ph._element)
    for _ in range(2):
        s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(1.0), Inches(0.2))
    tb_t = s0.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(9.5), Inches(1.5))
    tb_t.text_frame.text = "测试大学PPT模板"
    tb_t.text_frame.paragraphs[0].runs[0].font.size = Pt(36)
    tb_a = s0.shapes.add_textbox(Inches(0.8), Inches(4.5), Inches(4.5), Inches(0.9))
    tb_a.text_frame.text = "汇报人：XXX\n日期：2026年6月"

    # Slide 1: TOC with giant decorative parallelogram holding stray `'v'`
    s1 = prs.slides.add_slide(clean_lay)
    for ph in list(s1.placeholders):
        ph._element.getparent().remove(ph._element)
    para = s1.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(5.06), Inches(0.0), Inches(3.82), Inches(7.5))
    para.text_frame.text = "v"
    s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.5), Inches(0.14), Inches(0.6))
    h_toc = s1.shapes.add_textbox(Inches(0.55), Inches(0.53), Inches(1.5), Inches(0.5))
    h_toc.text_frame.text = "目录"
    for i, lbl in enumerate(("研究背景", "研究方法", "研究内容", "研究成果")):
        tb = s1.shapes.add_textbox(Inches(1.5), Inches(2.2 + i * 1.0), Inches(2.2), Inches(0.45))
        tb.text_frame.text = lbl

    # Slide 2: Section with giant decorative parallelogram + right-panel ribbon title
    s2 = prs.slides.add_slide(clean_lay)
    for ph in list(s2.placeholders):
        ph._element.getparent().remove(ph._element)
    para2 = s2.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(5.5), Inches(0.0), Inches(3.82), Inches(7.5))
    para2.text_frame.text = "v"
    s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.0), Inches(3.8), Inches(5.8), Inches(0.9))
    num = s2.shapes.add_textbox(Inches(10.3), Inches(1.8), Inches(2.0), Inches(1.5))
    num.text_frame.text = "01"
    sec_t = s2.shapes.add_textbox(Inches(9.49), Inches(3.92), Inches(2.76), Inches(0.71))
    sec_t.text_frame.text = "研究背景"

    # Slide 3: Content prototype (inherits layout logo + 4 top-right nav tabs, no title textbox)
    s3 = prs.slides.add_slide(content_lay)
    s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(2.0), Inches(3.0), Inches(2.0))
    s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.5), Inches(2.0), Inches(3.0), Inches(2.0))

    # Slide 4: Closing
    s4 = prs.slides.add_slide(clean_lay)
    for ph in list(s4.placeholders):
        ph._element.getparent().remove(ph._element)
    for _ in range(2):
        s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(1.0), Inches(0.2))
    c_tb = s4.shapes.add_textbox(Inches(2.5), Inches(3.0), Inches(8.0), Inches(1.0))
    c_tb.text_frame.text = "感谢各位老师聆听"

    prs.save(str(tpl_path))

    report = build_deck(
        ir_path=EXAMPLES_DIR / "thesis_defense.ir.json",
        out_dir=tmp_path / "cqu_out",
        formats=["pptx"],
        pptx_template=str(tpl_path),
        auto_fetch=False,
    )
    out_pptx = Path(report["outputs"]["pptx"]["output_path"])
    aud = report["outputs"]["pptx"]["audit"]
    assert report["outputs"]["pptx"]["mode"] == "clone_slides"
    assert aud["ok"] is True, aud["placeholder_leftovers"]
    assert aud["layout_ok"] is True, aud["layout_warnings"]

    # Confirm decorative parallelogram stayed empty and synthesized content title sat below nav bar (>= 0.85 in)
    out_prs = Presentation(str(out_pptx))
    for sh in out_prs.slides[1].shapes:
        if sh.name == "Parallelogram 2" or (sh.width / 914400 > 3.5 and sh.height / 914400 > 7.0):
            assert not (sh.has_text_frame and sh.text_frame.text.strip())
    # Slide 4 is first content slide; its title textbox must sit cleanly below top nav tabs (top >= 0.85 in)
    s4_titles = [
        sh for sh in out_prs.slides[3].shapes
        if sh.has_text_frame and "边缘端 ViT" in sh.text_frame.text
    ]
    assert s4_titles and (s4_titles[0].top / 914400.0) >= 0.85


def test_small_canvas_scaling_and_table_fit(tmp_path: Path) -> None:
    """Regression test for 10.00 x 5.62 in templates (e.g. HKUST-GZ, NBU, SWPU):
    tables, bullets, and callouts must scale proportionally with zero OOB or overlap."""
    from pptx.util import Inches

    tpl_path = tmp_path / "small_10x562.pptx"
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    # Proportionally scale default 4:3 (10x7.5) layout placeholders to genuine 16:9 (10x5.625)
    for lay in prs.slide_layouts:
        for ph in lay.placeholders:
            if ph.top is not None:
                ph.top = int(ph.top * 0.75)
            if ph.height is not None:
                ph.height = int(ph.height * 0.75)
    # Add 1 sample slide so it stays in master_layouts mode
    prs.slides.add_slide(prs.slide_layouts[0])
    prs.save(str(tpl_path))

    report = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=tmp_path / "small_out",
        formats=["pptx"],
        pptx_template=str(tpl_path),
        auto_fetch=False,
    )
    aud = report["outputs"]["pptx"]["audit"]
    assert aud["ok"] is True, aud["placeholder_leftovers"]
    assert aud["layout_ok"] is True, aud["layout_warnings"]
    out_prs = Presentation(report["outputs"]["pptx"]["output_path"])
    # Verify table on Slide 5 fits completely inside 5.625 in slide height
    tbl_shapes = [sh for sh in out_prs.slides[4].shapes if sh.has_table]
    assert tbl_shapes
    assert ((tbl_shapes[0].top + tbl_shapes[0].height) / 914400.0) <= 5.55


def test_multi_master_layout_flattening_and_light_master_preference() -> None:
    """Regression test for multi-master templates (e.g. HKUST-GZ, UM, HDU):
    _describe_layouts must scan ALL slide masters, reject misnamed CENTER_TITLE layouts
    as content, reject 0-body 'Comparison' layouts, and prefer clean light masters over
    full-slide photo-background masters."""
    from types import SimpleNamespace
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from inspect_pptx_template import _describe_layouts

    def _ph(idx: int, ptype: str, w: float = 8.0, h: float = 3.5):
        return SimpleNamespace(
            is_placeholder=True,
            placeholder_format=SimpleNamespace(idx=idx, type=f"PP_PLACEHOLDER.{ptype} (1)"),
            name=f"ph_{idx}",
            left=int(0.5 * 914400),
            top=int(0.5 * 914400),
            width=int(w * 914400),
            height=int(h * 914400),
        )

    def _lay(name: str, phs: list, master_shapes: list, partname: str):
        master = SimpleNamespace(shapes=master_shapes, slide_layouts=[])
        lay = SimpleNamespace(
            name=name,
            placeholders=phs,
            shapes=[],
            slide_master=master,
            part=SimpleNamespace(partname=partname),
        )
        return lay

    full_photo = SimpleNamespace(
        is_placeholder=False,
        shape_type=MSO_SHAPE_TYPE.PICTURE,
        width=int(10.0 * 914400),
        height=int(5.625 * 914400),
    )

    # Master 0: only cover & misnamed cover ('Title and Content' with CENTER_TITLE+SUBTITLE)
    m0 = SimpleNamespace(shapes=[full_photo], slide_layouts=[])
    m0.slide_layouts = [
        _lay("Title Slide", [_ph(0, "CENTER_TITLE"), _ph(1, "SUBTITLE")], [full_photo], "/ppt/slideLayouts/slideLayout1.xml"),
        _lay("Title and Content", [_ph(0, "CENTER_TITLE"), _ph(1, "SUBTITLE")], [full_photo], "/ppt/slideLayouts/slideLayout2.xml"),
    ]
    # Master 1: dark full-photo content layouts (like HKUST-GZ M3)
    m1 = SimpleNamespace(shapes=[full_photo], slide_layouts=[])
    m1.slide_layouts = [
        _lay("Title and Content", [_ph(0, "TITLE", 8.5, 0.8), _ph(1, "OBJECT")], [full_photo], "/ppt/slideLayouts/slideLayout3.xml"),
        _lay("Two Content", [_ph(0, "TITLE", 8.5, 0.8), _ph(1, "OBJECT", 4.0, 3.5), _ph(2, "OBJECT", 4.0, 3.5)], [full_photo], "/ppt/slideLayouts/slideLayout4.xml"),
        _lay("Comparison", [_ph(0, "TITLE", 8.5, 0.8)], [full_photo], "/ppt/slideLayouts/slideLayout5.xml"),
    ]
    # Master 2: clean light white content layouts (like HKUST-GZ M4)
    m2 = SimpleNamespace(shapes=[], slide_layouts=[])
    m2.slide_layouts = [
        _lay("Title and Content", [_ph(0, "TITLE", 8.5, 0.8), _ph(1, "OBJECT")], [], "/ppt/slideLayouts/slideLayout6.xml"),
        _lay("Two Content", [_ph(0, "TITLE", 8.5, 0.8), _ph(1, "OBJECT", 4.0, 3.5), _ph(2, "OBJECT", 4.0, 3.5)], [], "/ppt/slideLayouts/slideLayout7.xml"),
        _lay("Comparison", [_ph(0, "TITLE", 8.5, 0.8)], [], "/ppt/slideLayouts/slideLayout8.xml"),
    ]
    for m in (m0, m1, m2):
        for lay in m.slide_layouts:
            lay.slide_master = m

    fake_prs = SimpleNamespace(
        slide_width=int(10.0 * 914400),
        slide_height=int(5.625 * 914400),
        slide_masters=[m0, m1, m2],
        slides=[],
    )
    layouts_info, layout_map = _describe_layouts(fake_prs)
    assert len(layouts_info) == 8
    assert layout_map["cover"] == 0
    assert layout_map["content"] == 5      # Master 2 light 'Title and Content', NOT M0.L1 cover or M1 dark photo!
    assert layout_map["two_column"] == 6   # Master 2 light 'Two Content'
    assert "comparison" not in layout_map  # Misnamed 0-body 'Comparison' rejected!
    assert layout_map["title_only"] == 7   # Master 2 light TITLE-only layout!


def test_extract_source_pdf_docx_markdown_and_build_deck(tmp_path: Path) -> None:
    """End-to-end test for source-to-slides intake: .md, .pdf, and .docx documents
    with real embedded figures, tables, formulas, and references extract cleanly into
    a schema-valid Slide IR and render onto a real university template with zero overlaps."""
    import json
    from PIL import Image

    script = REPO_ROOT / "skills" / "uni-slides" / "scripts" / "extract_source.py"
    validate_script = REPO_ROOT / "skills" / "uni-slides" / "scripts" / "validate_ir.py"

    # 1. Create a real sample figure PNG
    fig_png = tmp_path / "exp_curve.png"
    Image.new("RGB", (480, 320), (30, 80, 150)).save(fig_png)

    # 2. Markdown source with headings, pipe table, formula, local image, and references
    md_file = tmp_path / "lab_report.md"
    md_file.write_text(
        "# 基于动态剪枝的边缘视觉推理优化\n\n"
        "## 1. 研究背景与问题定义\n"
        "边缘设备上 Vision Transformer 的二次方注意力开销导致延迟超过 40ms。\n"
        "现有静态剪枝方法难以兼顾复杂目标场景的识别精度。\n\n"
        "## 2. 方法设计与优化目标\n"
        "我们提出硬件延迟感知的动态令牌路由模块，联合优化分类损失与期望延迟：\n"
        "$$\\mathcal{L}_{total} = \\mathcal{L}_{CE}(y, \\hat{y}) + \\lambda \\sum_{l=1}^{L} (T_l / T_{target} - 1)^2$$\n\n"
        "## 3. 实验结果与对比\n"
        "![图 1: Jetson Orin Nano 实测延迟与精度对比](exp_curve.png)\n\n"
        "| 模型配置 | GFLOPs | 实测延迟 (ms) | Top-1 Acc (%) |\n"
        "| --- | --- | --- | --- |\n"
        "| ViT-Base | 17.6 | 43.2 | 82.0 |\n"
        "| 本文方法 | 8.3 | 18.0 | 82.6 |\n\n"
        "## 参考文献\n"
        "[1] Dosovitskiy A, et al. An Image is Worth 16x16 Words. ICLR, 2021.\n"
        "[2] Rao Y, et al. DynamicViT: Efficient Vision Transformers. NeurIPS, 2021.\n",
        encoding="utf-8",
    )

    md_out = tmp_path / "md_extracted"
    md_draft = tmp_path / "md_draft.ir.json"
    p_md = subprocess.run(
        ["uv", "run", str(script), str(md_file), "--out", str(md_out), "--draft-ir", str(md_draft)],
        capture_output=True,
        text=True,
        timeout=90,
    )
    assert p_md.returncode == 0, f"extract_source md failed:\n{p_md.stdout}\n{p_md.stderr}"
    md_summary = json.loads(p_md.stdout)
    assert md_summary["source_type"] == "markdown"
    assert md_summary["sections_count"] >= 3
    assert md_summary["tables_count"] == 1
    assert md_summary["figures_count"] == 1
    assert md_summary["formulas_count"] == 1
    assert md_summary["references_count"] == 2

    # Validate generated draft IR against official deck_ir.schema.json
    p_val = subprocess.run(["uv", "run", str(validate_script), str(md_draft)], capture_output=True, text=True, timeout=60)
    assert p_val.returncode == 0, f"validate_ir failed on draft IR:\n{p_val.stdout}\n{p_val.stderr}"

    # Build a real university PPTX (THU) directly from the extracted draft IR!
    report = build_deck(
        ir_path=md_draft,
        out_dir=tmp_path / "deck_from_md",
        formats=["pptx"],
        school="thu",
        auto_fetch=False,
    )
    aud = report["outputs"]["pptx"]["audit"]
    assert aud["ok"] is True, aud["placeholder_leftovers"]
    assert aud["layout_ok"] is True, aud["layout_warnings"]
    assert aud["native_tables"] >= 1
    assert aud["embedded_pictures"] >= 1

    # 3. Also create a real synthetic PDF & DOCX inside a uv helper and verify both extract cleanly
    gen_code = f"""
import pymupdf, docx
from pathlib import Path
fig = Path({str(fig_png)!r})
# PDF with text + embedded figure
doc = pymupdf.open()
pg = doc.new_page()
pg.insert_text((72, 72), "Distributed Consensus Engine Design\\n1 Introduction\\nConsensus guarantees safety.\\n2 Experiments\\nFigure 1: Throughput scaling curve.\\n[1] Ongaro D, Ousterhout J. Raft Consensus Algorithm. USENIX ATC, 2014.")
pg.insert_image(pymupdf.Rect(72, 220, 360, 400), filename=str(fig))
doc.save({str(tmp_path / "sample.pdf")!r})
doc.close()
# DOCX with heading + table + embedded figure
d = docx.Document()
d.add_heading("Distributed Consensus Report", level=0)
d.add_heading("1. System Architecture", level=1)
d.add_paragraph("Decoupled state machine with ReadIndex optimization.")
t = d.add_table(rows=2, cols=3)
for i, h in enumerate(["Method", "QPS", "P99"]): t.rows[0].cells[i].text = h
for i, v in enumerate(["ReadIndex", "45.1k", "7.6ms"]): t.rows[1].cells[i].text = v
d.add_picture(str(fig), width=docx.shared.Inches(3.5))
d.save({str(tmp_path / "sample.docx")!r})
"""
    p_gen = subprocess.run(
        ["uv", "run", "--with", "pymupdf", "--with", "python-docx", "python3", "-c", gen_code],
        capture_output=True,
        text=True,
        timeout=90,
    )
    assert p_gen.returncode == 0, p_gen.stderr

    p_pdf = subprocess.run(
        ["uv", "run", str(script), str(tmp_path / "sample.pdf"), "--out", str(tmp_path / "pdf_ext"), "--draft-ir", str(tmp_path / "pdf_draft.ir.json")],
        capture_output=True,
        text=True,
        timeout=90,
    )
    assert p_pdf.returncode == 0, f"PDF extract failed:\n{p_pdf.stdout}\n{p_pdf.stderr}"
    pdf_sum = json.loads(p_pdf.stdout)
    assert pdf_sum["source_type"] == "pdf" and pdf_sum["figures_count"] >= 1 and pdf_sum["references_count"] >= 1

    p_docx = subprocess.run(
        ["uv", "run", str(script), str(tmp_path / "sample.docx"), "--out", str(tmp_path / "docx_ext"), "--draft-ir", str(tmp_path / "docx_draft.ir.json")],
        capture_output=True,
        text=True,
        timeout=90,
    )
    assert p_docx.returncode == 0, f"DOCX extract failed:\n{p_docx.stdout}\n{p_docx.stderr}"
    docx_sum = json.loads(p_docx.stdout)
    assert docx_sum["source_type"] == "docx" and docx_sum["tables_count"] == 1 and docx_sum["figures_count"] == 1


def test_multi_variant_pptx_resolution_and_isolation(tmp_path: Path, monkeypatch: Any) -> None:
    """Verify catalog pptx_variants resolution (default vs named/aliased variant) and isolated caching."""
    import json
    import pytest
    import discover_template as dt
    from common import load_theme

    fdu = dt.find_catalog_entry("复旦大学")
    assert fdu is not None
    variants = dt._list_catalog_pptx_variants(fdu)
    assert len(variants) >= 2
    assert variants[0]["default"] is True and variants[0]["id"] == "blue_formal"
    assert any(v["id"] == "campus_photo" for v in variants)

    # Default aliases map cleanly to None (default slot) with template-assets URL
    for q in (None, "default", "blue_formal", "蓝白通栏"):
        vid, spec = dt._resolve_pptx_variant(fdu, q)
        assert vid is None
        assert spec is not None and "template-assets/fdu_blue_defense.pptx" in spec.get("url", "")

    # Variant id / Chinese alias maps cleanly to campus_photo (JinnyWong/FudanPPT)
    for q in ("campus_photo", "校园大图版", "校园", "campus"):
        vid, spec = dt._resolve_pptx_variant(fdu, q)
        assert vid == "campus_photo"
        assert spec is not None and spec.get("repo") == "JinnyWong/FudanPPT"

    with pytest.raises(ValueError, match="Unknown PPTX variant"):
        dt._resolve_pptx_variant(fdu, "nonexistent_style_xyz")

    # Isolated cache verification: installing a variant does not overwrite the default template slot
    iso_cache = tmp_path / "iso_cache"
    monkeypatch.setenv("UNI_SLIDES_CACHE_DIR", str(iso_cache))
    uni_dir = iso_cache / "universities" / "fdu"
    uni_dir.mkdir(parents=True)
    default_tpl = _make_mock_university_pptx(tmp_path / "def.pptx", tmp_path / "logo1.png")
    variant_tpl = _make_mock_university_pptx(tmp_path / "var.pptx", tmp_path / "logo2.png")
    theme = dt._load_or_init_theme(uni_dir, fdu)
    dt._install_pptx_into_uni(default_tpl, uni_dir, theme, "https://example.com/default.pptx", variant_id=None, source_key="url:default")
    dt._install_pptx_into_uni(variant_tpl, uni_dir, theme, "JinnyWong/FudanPPT", variant_id="campus_photo", source_key="gh:campus")
    (uni_dir / "theme.json").write_text(json.dumps(theme, ensure_ascii=False, indent=2), encoding="utf-8")

    t_def = load_theme(school="fdu")
    t_var = load_theme(school="fdu", pptx_variant="campus_photo")
    assert Path(t_def["_meta"]["resolved_pptx_template"]).name == "template.pptx"
    assert "variants/campus_photo/template.pptx" not in t_def["_meta"]["resolved_pptx_template"]
    assert "variants/campus_photo/template.pptx" in t_var["_meta"]["resolved_pptx_template"]
    assert t_var["pptx"]["active_variant"] == "campus_photo"


def test_typography_scale_and_sibling_uniformity(tmp_path: Path) -> None:
    """Verify projection-readable body/table font sizes, deck-wide inner header consistency,
    cover title > subtitle hierarchy, and uniform sibling TOC/pill sizes."""
    from pptx import Presentation

    for sid in ("fdu", "zju", "ustc"):
        out_dir = tmp_path / f"typo_{sid}"
        rep = build_deck(
            ir_path=EXAMPLES_DIR / "thesis_defense.ir.json",
            out_dir=out_dir,
            formats=["pptx"],
            school=sid,
            auto_fetch=False,
        )
        assert rep["ok"] is True
        assert rep["outputs"]["pptx"]["audit"]["layout_ok"] is True
        prs = Presentation(rep["outputs"]["pptx"]["output_path"])

        # Slide 4 body primary bullets must be projection-readable (>= 16.5pt on 16:9)
        s4_pts = [
            round(r.font.size.pt, 1)
            for sh in prs.slides[3].shapes
            if sh.has_text_frame and "二次方注意力开销" in sh.text_frame.text
            for p in sh.text_frame.paragraphs
            for r in p.runs
            if r.font.size
        ]
        assert s4_pts and max(s4_pts) >= 16.5, f"{sid} S4 body too small: {s4_pts}"

        # Slide 9 table body must be >= 13.5pt on 16:9
        s9_tbl_pts = [
            round(r.font.size.pt, 1)
            for sh in prs.slides[8].shapes
            if sh.has_table
            for row in sh.table.rows
            for cell in row.cells
            for p in cell.text_frame.paragraphs
            for r in p.runs
            if r.font.size
        ]
        assert s9_tbl_pts and min(s9_tbl_pts) >= 13.5, f"{sid} S9 table too small: {s9_tbl_pts}"

        # FDU S1 3 cover pills must share the exact same uniform font size
        if sid == "fdu":
            pill_pts = []
            for sh in prs.slides[0].shapes:
                if sh.has_text_frame and any(k in sh.text_frame.text for k in ("汇报人", "指导老师", "时间")):
                    pts = [round(r.font.size.pt, 1) for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
                    if pts:
                        pill_pts.append(pts[0])
            assert len(pill_pts) == 3 and len(set(pill_pts)) == 1, f"FDU cover pills not uniform: {pill_pts}"

        # ZJU S2 TOC items (nested inside group shapes) must share the exact same uniform font size
        if sid == "zju":
            from render_pptx import _iter_all_shapes

            toc_pts = []
            for sh in _iter_all_shapes(prs.slides[1].shapes):
                if sh.has_text_frame and any(k in sh.text_frame.text for k in ("研究背景", "动态令牌", "实验评估", "工作总结")):
                    pts = [round(r.font.size.pt, 1) for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
                    if pts:
                        toc_pts.append(pts[0])
            assert len(toc_pts) == 4 and len(set(toc_pts)) == 1, f"ZJU TOC items not uniform: {toc_pts}"

        # USTC S4 content header title must stay full-width >= 20pt (never crushed to 15pt)
        if sid == "ustc":
            hdr_pts = [
                round(r.font.size.pt, 1)
                for sh in prs.slides[3].shapes
                if sh.has_text_frame and "边缘端 ViT" in sh.text_frame.text
                for p in sh.text_frame.paragraphs
                for r in p.runs
                if r.font.size
            ]
            assert hdr_pts and min(hdr_pts) >= 20.0, f"USTC S4 title crushed: {hdr_pts}"


def _make_mock_corporate_clone_pptx(path: Path, accent_rgb: tuple[int, int, int] = (15, 76, 129)) -> Path:
    """Create a realistic 4-slide corporate clone_slides .pptx template (Cover, TOC, Content, Closing)
    with typical enterprise fields (主讲人 / 所属部门 / 时间 / 版本号) and zero academic wording."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    pri = RGBColor(*accent_rgb)

    # Slide 1: Corporate Cover
    s1 = prs.slides.add_slide(blank)
    bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.1))
    bar.fill.solid()
    bar.fill.fore_color.rgb = pri
    bar.line.fill.background()
    t1 = s1.shapes.add_textbox(Inches(0.9), Inches(2.0), Inches(11.5), Inches(1.4))
    t1.text_frame.text = "工作总结汇报模板"
    t1.text_frame.paragraphs[0].runs[0].font.size = Pt(36)
    t1.text_frame.paragraphs[0].runs[0].font.bold = True
    s_sub = s1.shapes.add_textbox(Inches(0.9), Inches(3.5), Inches(10.0), Inches(0.6))
    s_sub.text_frame.text = "副标题内容"
    s_sub.text_frame.paragraphs[0].runs[0].font.size = Pt(18)
    for lx, txt in [(0.9, "主讲人：XXX"), (4.5, "所属部门：XXX"), (8.5, "时间：202X-XX-XX")]:
        pill = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(lx), Inches(5.1), Inches(3.3), Inches(0.45))
        pill.fill.solid()
        pill.fill.fore_color.rgb = pri
        pill.text_frame.text = txt
        pill.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
        pill.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    ver = s1.shapes.add_textbox(Inches(0.9), Inches(6.7), Inches(3.0), Inches(0.35))
    ver.text_frame.text = "版本号：v0.1"
    ver.text_frame.paragraphs[0].runs[0].font.size = Pt(11)

    # Slide 2: TOC
    s2 = prs.slides.add_slide(blank)
    hdr2 = s2.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(3.0), Inches(0.7))
    hdr2.text_frame.text = "目录"
    hdr2.text_frame.paragraphs[0].runs[0].font.size = Pt(28)
    for i in range(4):
        y = 1.6 + i * 1.25
        nbox = s2.shapes.add_textbox(Inches(1.0), Inches(y), Inches(0.8), Inches(0.5))
        nbox.text_frame.text = f"0{i+1}"
        nbox.text_frame.paragraphs[0].runs[0].font.size = Pt(22)
        ibox = s2.shapes.add_textbox(Inches(2.0), Inches(y), Inches(6.0), Inches(0.5))
        ibox.text_frame.text = f"请输入章节标题{i+1}"
        ibox.text_frame.paragraphs[0].runs[0].font.size = Pt(20)
        dbox = s2.shapes.add_textbox(Inches(2.0), Inches(y + 0.52), Inches(6.5), Inches(0.38))
        dbox.text_frame.text = "这里是正文内容描述示例"
        dbox.text_frame.paragraphs[0].runs[0].font.size = Pt(13)

    # Slide 3: Content chrome
    s3 = prs.slides.add_slide(blank)
    top3 = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.14))
    top3.fill.solid()
    top3.fill.fore_color.rgb = pri
    top3.line.fill.background()
    h3 = s3.shapes.add_textbox(Inches(0.65), Inches(0.30), Inches(10.5), Inches(0.60))
    h3.text_frame.text = "请输入本页面标题"
    h3.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
    sample3 = s3.shapes.add_textbox(Inches(0.65), Inches(1.5), Inches(11.0), Inches(4.5))
    sample3.text_frame.text = "此处添加详细文本描述示例"
    sample3.text_frame.paragraphs[0].runs[0].font.size = Pt(16)

    # Slide 4: Closing
    s4 = prs.slides.add_slide(blank)
    bar4 = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(6.5), Inches(13.333), Inches(1.0))
    bar4.fill.solid()
    bar4.fill.fore_color.rgb = pri
    bar4.line.fill.background()
    c4 = s4.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.3), Inches(1.2))
    c4.text_frame.text = "感谢观看"
    c4.text_frame.paragraphs[0].runs[0].font.size = Pt(40)
    for lx, txt in [(1.5, "主讲人：XXX"), (5.1, "所属部门：XXX"), (8.7, "时间：202X-XX-XX")]:
        tb = s4.shapes.add_textbox(Inches(lx), Inches(4.5), Inches(3.2), Inches(0.42))
        tb.text_frame.text = txt
        tb.text_frame.paragraphs[0].runs[0].font.size = Pt(14)

    prs.save(str(path))
    return path


def test_workplace_org_multi_variant_and_corporate_fields(tmp_path: Path, monkeypatch: Any) -> None:
    """End-to-end test for workplace/enterprise usage: private org prompt (no bogus GitHub search),
    multi-variant org template saving (--save-org + --variant), corporate cover/closing fields
    (主讲人/所属部门/版本号), zero academic wording leakage, and work_report source extraction."""
    import json
    from pptx import Presentation

    iso_cache = tmp_path / "workplace_cache"
    monkeypatch.setenv("UNI_SLIDES_CACHE_DIR", str(iso_cache))

    # 1. Before any upload, a company name triggers private_org prompt without searching GitHub
    disc0 = ensure_school_templates("星辰科技有限公司", ["pptx"], auto_fetch=True, search_github=True)
    assert disc0["org_type"] == "workplace"
    assert disc0["requires_user_template"] is True
    assert disc0["formats"]["pptx"]["source"] == "private_org"
    assert "企业/部门" in disc0["formats"]["pptx"]["user_prompt"]

    # 2. Save TWO distinct templates for the SAME workplace (周报版 & 年终总结)
    tpl_weekly = _make_mock_corporate_clone_pptx(tmp_path / "corp_weekly.pptx", accent_rgb=(15, 76, 129))
    tpl_annual = _make_mock_corporate_clone_pptx(tmp_path / "corp_annual.pptx", accent_rgb=(139, 30, 63))

    rep_save1 = build_deck(
        ir_path=EXAMPLES_DIR / "work_report.ir.json",
        out_dir=tmp_path / "out_weekly_save",
        formats=["pptx", "html"],
        school="星辰科技有限公司",
        variant="周报版",
        pptx_template=tpl_weekly,
        save_school=True,
    )
    assert rep_save1["ok"] is True
    assert rep_save1["saved_school_cache"]["saved"] is True
    assert rep_save1["outputs"]["pptx"]["audit"]["layout_ok"] is True
    assert rep_save1["outputs"]["html"]["engine"] == "marp-cli"

    rep_save2 = build_deck(
        ir_path=EXAMPLES_DIR / "work_report.ir.json",
        out_dir=tmp_path / "out_annual_save",
        formats=["pptx"],
        school="星辰科技有限公司",
        variant="年终总结",
        pptx_template=tpl_annual,
        save_school=True,
    )
    assert rep_save2["ok"] is True
    assert len(rep_save2["saved_school_cache"]["available_pptx_variants"]) >= 2

    # 3. Reuse saved workplace templates by org name + Chinese variant name WITHOUT passing --template!
    # Also strip explicit closing title/subtitle to verify workplace fallback wording (no 感谢各位老师!)
    work_ir_data = json.loads((EXAMPLES_DIR / "work_report.ir.json").read_text(encoding="utf-8"))
    work_ir_data["slides"][-1].pop("title", None)
    work_ir_data["slides"][-1].pop("subtitle", None)
    work_ir_stripped = tmp_path / "work_fallback_closing.ir.json"
    work_ir_stripped.write_text(json.dumps(work_ir_data, ensure_ascii=False, indent=2), encoding="utf-8")

    rep_reuse = build_deck(
        ir_path=work_ir_stripped,
        out_dir=tmp_path / "out_annual_reuse",
        formats=["pptx", "html"],
        school="星辰科技有限公司",
        variant="年终总结",
        auto_fetch=True,
    )
    assert rep_reuse["ok"] is True
    assert rep_reuse["outputs"]["pptx"]["audit"]["layout_ok"] is True
    assert rep_reuse["outputs"]["pptx"]["audit"]["placeholder_leftovers"] == []
    assert "variants/" in rep_reuse["outputs"]["pptx"]["source_template"]

    prs = Presentation(rep_reuse["outputs"]["pptx"]["output_path"])
    all_text = "\n".join(
        sh.text_frame.text
        for sl in prs.slides
        for sh in sl.shapes
        if sh.has_text_frame
    )
    assert "主讲人：张明远" in all_text
    assert "所属部门：基础架构部 · 订单平台组" in all_text
    assert "版本号：v1.0" in all_text
    assert "感谢聆听" in all_text
    assert "欢迎交流与指正" in all_text
    assert "各位老师" not in all_text
    assert "批评指正" not in all_text
    assert "指导教师" not in all_text
    assert "XXX" not in all_text

    html_text = Path(rep_reuse["outputs"]["html"]["output_path"]).read_text(encoding="utf-8")
    assert "感谢聆听" in html_text
    assert "各位老师" not in html_text

    # 4. Verify extract_source.py --scenario work_report produces valid workplace draft IR
    md_biz = tmp_path / "q4_biz.md"
    md_biz.write_text(
        "# 2026 Q4 业务复盘\n\n## 核心进展\n完成多区域容灾架构升级，可用性达 99.995%。\n\n## 下阶段计划\n推进自动化灰度发布。\n",
        encoding="utf-8",
    )
    draft_biz = tmp_path / "biz_draft.ir.json"
    p_ext = subprocess.run(
        [
            "uv", "run", str(REPO_ROOT / "skills/uni-slides/scripts/extract_source.py"),
            str(md_biz), "--out", str(tmp_path / "biz_ext"),
            "--draft-ir", str(draft_biz), "--scenario", "work_report",
        ],
        capture_output=True, text=True, timeout=60,
    )
    assert p_ext.returncode == 0, p_ext.stderr
    draft_obj = json.loads(draft_biz.read_text(encoding="utf-8"))
    assert draft_obj["slides"][-1]["title"] == "感谢聆听"
    assert "老师" not in json.dumps(draft_obj, ensure_ascii=False)
    p_val = subprocess.run(
        ["uv", "run", str(REPO_ROOT / "skills/uni-slides/scripts/validate_ir.py"), str(draft_biz)],
        capture_output=True, text=True, timeout=60,
    )
    assert p_val.returncode == 0, p_val.stdout + p_val.stderr


def test_builtin_workplace_presets_routing_and_dark_theme_rendering(tmp_path: Path) -> None:
    """Verify the 7 built-in open-source commercial-safe workplace presets in catalog.json,
    direct style-alias resolution (e.g. '极简白' -> workplace:minimal_cn), LibreOffice-style
    Content layout classification, and dark-background slide/chart polarity rendering."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches
    from discover_template import find_catalog_entry_with_variant
    from inspect_pptx_template import inspect_pptx_template
    from render_pptx import _slide_has_dark_background

    cat_res = verify_catalog(check_remote=False)
    assert cat_res["ok"] is True
    assert cat_res["coverage"]["tier_workplace_preset"] == 1
    assert cat_res["coverage"]["workplace_pptx_templates"] == 7

    # Direct style aliases route cleanly to workplace + variant without explicit --variant
    for query, expected_variant in [
        ("通用商务", None),
        ("workplace", None),
        ("城市蓝", None),
        ("商务蓝", None),
        ("玻璃幕墙", "glass_tower"),
        ("黑金天际线", "executive_gold"),
        ("深蓝流线", "corporate_wave"),
        ("青灰几何", "teal_modern"),
        ("金融蓝金", "finance_navy"),
        ("经典红灰", "red_gray_biz"),
    ]:
        entry, implicit_v = find_catalog_entry_with_variant(query)
        assert entry is not None and entry["id"] == "workplace", f"{query} did not resolve to workplace"
        assert implicit_v == expected_variant, f"{query}: expected variant {expected_variant}, got {implicit_v}"

    # Verify dark full-slide background detection + dark-mode chart/table rendering on a mock dark master deck
    dark_tpl = tmp_path / "dark_blueprint_mock.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    # Paint master background dark navy (#0E2A47)
    bg_fill = prs.slide_masters[0].background.fill
    bg_fill.solid()
    bg_fill.fore_color.rgb = RGBColor(0x0E, 0x2A, 0x47)
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Dark Cover"
    prs.save(str(dark_tpl))

    insp = inspect_pptx_template(dark_tpl, out_dir=tmp_path / "dark_insp")
    assert insp["report"]["template_kind"] == "master_layouts"

    rep = build_deck(
        ir_path=EXAMPLES_DIR / "work_report.ir.json",
        out_dir=tmp_path / "dark_out",
        formats=["pptx"],
        school="dark_tech_test",
        school_name="星辰科技",
        pptx_template=dark_tpl,
        auto_fetch=False,
    )
    assert rep["ok"] is True
    assert rep["outputs"]["pptx"]["audit"]["layout_ok"] is True
    out_prs = Presentation(rep["outputs"]["pptx"]["output_path"])
    assert _slide_has_dark_background(out_prs.slides[0]) is True
    assert _slide_has_dark_background(out_prs.slides[5]) is True



# ---------------------------------------------------------------------------------------------
# Inline math, chapter badges, fidelity labels, clone hints & docs consistency
# ---------------------------------------------------------------------------------------------


def test_inline_math_segments_and_currency_safety() -> None:
    import render_pptx as rp

    assert rp._latex_math_segments(r"\rho_l") == [("ρ", 0), ("l", -1)]
    assert rp._latex_math_segments(r"\mathcal{L}_{CE}") == [("L", 0), ("CE", -1)]
    assert rp._latex_math_segments(r"x^{2}") == [("x", 0), ("2", 1)]
    assert rp._pretty_math_unicode(r"\rho_l") == "ρₗ"
    assert rp._text_has_inline_math("第 $l$ 层")
    # Currency must not be treated as math
    assert not rp._text_has_inline_math("预算 $5 和 $10 万")
    segs = rp._inline_math_segments("复杂度 $O(n^2)$。")
    assert segs == [("复杂度 O(n", 0), ("2", 1), (")。", 0)]


def test_pptx_inline_math_becomes_native_subscript_runs(tmp_path: Path) -> None:
    out = tmp_path / "out"
    report = build_deck(
        ir_path=EXAMPLES_DIR / "thesis_defense.ir.json",
        out_dir=out,
        formats=["pptx"],
        school="generic-academic",
        auto_fetch=False,
    )
    pptx_rep = report["outputs"]["pptx"]
    assert pptx_rep["inline_math_runs"] > 0
    prs = Presentation(pptx_rep["output_path"])
    all_text = []
    baselines = []
    for slide in prs.slides:
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    all_text.append(run.text)
                    rpr = run._r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
                    if rpr is not None and rpr.get("baseline"):
                        baselines.append(rpr.get("baseline"))
    joined = "".join(all_text)
    assert "$l$" not in joined and "\\rho" not in joined, "raw LaTeX leaked into PPTX text"
    assert "-25000" in baselines, "expected native subscript runs"


def test_section_numbers_follow_slide_sections() -> None:
    import json

    import render_pptx as rp

    ir = json.loads((EXAMPLES_DIR / "thesis_defense.ir.json").read_text(encoding="utf-8"))
    sections = rp._collect_sections(ir["slides"])
    nums = rp._section_numbers(ir["slides"], sections)
    by_section = {}
    for s, n in zip(ir["slides"], nums):
        if s.get("layout") not in ("cover", "toc", "references", "closing") and s.get("section"):
            by_section.setdefault(s["section"], set()).add(n)
    assert by_section["研究背景"] == {1}
    assert by_section["实验评估"] == {3}
    assert max(nums) == 4


def test_fidelity_summary_reported(tmp_path: Path) -> None:
    report = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=tmp_path / "out",
        formats=["pptx"],
        school="generic-academic",
        auto_fetch=False,
    )
    level = report["fidelity_summary"]["pptx"]
    assert level in ("native", "derived", "colors_only", "generic")
    assert report["outputs"]["pptx"]["fidelity_note"]
    if level != "native":
        assert report["fidelity_warnings"], "non-native output must produce a fidelity warning"


def test_clone_hints_overridable_from_theme() -> None:
    import render_pptx as rp

    rp._set_active_clone_hints({"pptx": {"clone_hints": {"page_counter_shape_names": ["页码框"]}}})
    try:
        assert rp._hint("page_counter_shape_names") == ("页码框",)
        assert "导航一" in rp._hint("nav_placeholder_texts")
    finally:
        rp._set_active_clone_hints(None)
    assert rp._hint("page_counter_shape_names") == ("TextBox 59",)


def test_docs_numbers_in_sync_with_catalog() -> None:
    proc = subprocess.run(
        ["uv", "run", "-q", str(REPO_ROOT / "scripts" / "generate_universities_doc.py"), "--check"],
        capture_output=True,
        text=True,
        cwd=REPO_ROOT,
    )
    assert proc.returncode == 0, proc.stderr + proc.stdout


def test_escaped_literal_dollar_unescaped_without_math() -> None:
    import render_pptx as rp
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb1 = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    tb1.text_frame.text = r"单价 \$50，区间 \$5 到 \$10"
    tb2 = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(6), Inches(1))
    tb2.text_frame.text = r"预算 \$100，复杂度 $O(n^2)$"
    rewritten = rp._render_inline_math_in_slide(slide)
    assert rewritten == 2
    assert tb1.text_frame.text == "单价 $50，区间 $5 到 $10"
    assert tb2.text_frame.text == "预算 $100，复杂度 O(n2)"


def test_network_failure_state_isolated_and_hint_scoped(monkeypatch: Any, tmp_path: Path) -> None:
    import netutil
    from discover_template import ensure_school_templates

    monkeypatch.setenv("UNI_SLIDES_CACHE_DIR", str(tmp_path / "net_iso"))

    # 1. Hint distinguishes GitHub failures vs non-GitHub (.edu.cn / presentationgo) failures
    assert "UNI_SLIDES_GH_PROXY" in netutil.failure_hint_for(["https://raw.githubusercontent.com/org/repo/main/a.pptx"])
    assert "UNI_SLIDES_GH_PROXY" in netutil.failure_hint_for(["git clone org/repo"])
    non_gh_hint = netutil.failure_hint_for(["https://www.presentationgo.com/download/x/"])
    assert "UNI_SLIDES_GH_PROXY" not in non_gh_hint

    # 2. Previous process failures must not leak into subsequent ensure_school_templates() calls
    netutil.record_failure("https://github.com/stale/repo.git")
    res = ensure_school_templates("国防科技大学", ["pptx"], auto_fetch=False, search_github=False)
    assert res["network_errors"] == []
    assert "network_hint" not in res


def test_overseas_and_research_institute_expansion_and_beamercolortheme(tmp_path: Path) -> None:
    """Verify expanded overseas universities, CAS research institutes, newly patched 985/211
    entries, zero alias collisions, and beamercolortheme*.sty rendering."""
    import discover_template as dt

    for query, expected_id in [
        ("MIT", "mit"),
        ("麻省理工", "mit"),
        ("Stanford", "stanford"),
        ("CMU", "cmu"),
        ("Oxford", "oxford"),
        ("剑桥大学", "cambridge"),
        ("ETH Zurich", "eth"),
        ("慕尼黑工大", "tum"),
        ("NUS", "nus"),
        ("NTU", "ntu-sg"),
        ("台大", "ntu-tw"),
        ("南大", "nju"),
        ("东京大学", "utokyo"),
        ("KAIST", "kaist"),
        ("中科院计算所", "cas-ict"),
        ("自动化所", "cas-ia"),
        ("软件所", "cas-iscas"),
        ("鹏城实验室", "pcl"),
        ("昆山杜克", "dku"),
        ("江西财经大学", "jxufe"),
        ("西南政法大学", "swupl"),
        ("兰州大学", "lzu"),
        ("南京理工大学", "njust"),
        ("上海中医药大学", "shutcm"),
        ("南京中医药大学", "njucm"),
        ("北京协和医学院", "pumc"),
        ("中央美术学院", "cafa"),
        ("中国美术学院", "caa"),
        ("上海体育大学", "sus"),
        ("广州医科大学", "gzhmu"),
        ("上海理工大学", "usst"),
        ("南京财经大学", "nufe"),
        ("南京审计大学", "nau"),
        ("北京信息科技大学", "bistu"),
        ("湖南农业大学", "hunau"),
        ("河南师范大学", "htu"),
        ("重庆医科大学", "cqmu"),
    ]:
        hit = find_catalog_entry(query)
        assert hit is not None and hit["id"] == expected_id, f"'{query}' resolved to {hit and hit['id']}, expected {expected_id}"

    # Verify UTF-8 + GBK ZIP filename decoding (handles both macOS/Linux UTF-8 and Windows GBK Chinese ZIPs)
    utf8_mojibake = "南中医校庆.pptx".encode("utf-8").decode("cp437")
    gbk_mojibake = "南京财经大学模板2.pptx".encode("gbk").decode("cp437")
    assert dt._decode_zip_name(utf8_mojibake) == "南中医校庆.pptx"
    assert dt._decode_zip_name(gbk_mojibake) == "南京财经大学模板2.pptx"

    # Verify newly patched LZU (985) + Stanford + HKUST(GZ) multi-variant specs
    lzu = find_catalog_entry("兰州大学")
    assert lzu is not None and lzu["pptx_availability"] == "public"
    assert len(dt._list_catalog_pptx_variants(lzu)) >= 3
    vid_red, spec_red = dt._resolve_pptx_variant(lzu, "经典红")
    assert vid_red == "red_classic" and spec_red is not None

    stan = find_catalog_entry("Stanford")
    assert stan is not None
    vid_med, _ = dt._resolve_pptx_variant(stan, "medicine")
    assert vid_med == "stanford_med"

    gz = find_catalog_entry("港科广")
    assert gz is not None
    vid_navy, _ = dt._resolve_pptx_variant(gz, "深蓝")
    assert vid_navy == "navy_campus"

    # Verify beamercolortheme*.sty emits \usetheme{Madrid} + \usecolortheme{...}
    color_sty = tmp_path / "beamercolorthememit.sty"
    color_sty.write_text(
        "\\ProvidesPackage{beamercolorthememit}\n"
        "\\definecolor{mitred}{HTML}{A31F34}\n",
        encoding="utf-8",
    )
    rep = build_deck(
        ir_path=EXAMPLES_DIR / "course_report.ir.json",
        out_dir=tmp_path / "mit_color_beamer",
        formats=["latex"],
        beamer_template=color_sty,
        school_name="MIT",
        auto_fetch=False,
    )
    assert rep["ok"] is True
    main_tex = Path(rep["outputs"]["latex"]["main_tex"]).read_text(encoding="utf-8")
    assert "\\usetheme{Madrid}" in main_tex
    assert "\\usecolortheme{mit}" in main_tex

