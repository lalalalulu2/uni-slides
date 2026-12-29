#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Single source of truth for coverage numbers.

* Generates docs/UNIVERSITIES.md from skills/uni-slides/templates/catalog.json.
* Patches the coverage numbers / skill size quoted in README.md so they never drift.
* `--check` (used in CI) fails if either file is out of date instead of writing it.

Usage:
    uv run scripts/generate_universities_doc.py          # regenerate + patch README
    uv run scripts/generate_universities_doc.py --check  # CI: verify docs are in sync
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = REPO_ROOT / "skills" / "uni-slides"
CATALOG_PATH = SKILL_DIR / "templates" / "catalog.json"
OUT_PATH = REPO_ROOT / "docs" / "UNIVERSITIES.md"
README_PATH = REPO_ROOT / "README.md"
SKILL_MD_PATH = SKILL_DIR / "SKILL.md"

UNIVERSITY_TIERS = ("985", "211", "ucas", "research_institute", "hk_mo", "overseas", "double_first_class", "featured")
OFFICIAL_DOMAINS = (
    ".edu.cn", ".edu.hk", ".edu.mo", ".edu", ".ac.uk", ".edu.sg", ".edu.au",
    ".ethz.ch", ".epfl.ch", ".tum.de", ".utoronto.ca", ".ubc.ca", ".uwaterloo.ca",
    ".ac.cn", ".ac.jp", ".ac.kr", ".edu.tw",
)
SKIP_SIZE_PARTS = {"__pycache__", ".pytest_cache", "upstream", ".DS_Store"}


def _pct(a: int, b: int) -> str:
    return f"{a * 100 / b:.1f}%" if b else "0.0%"


def _has(u: dict, *keys: str) -> bool:
    src = u.get("sources") or {}
    return any(src.get(k) for k in keys)


def skill_size_kb() -> int:
    total = 0
    for p in SKILL_DIR.rglob("*"):
        if p.is_file() and not (set(p.relative_to(SKILL_DIR).parts) & SKIP_SIZE_PARTS) and p.suffix != ".pyc":
            total += p.stat().st_size
    return round(total / 1024)


def compute_stats(data: dict) -> dict:
    entries = data.get("universities", [])
    unis = [u for u in entries if u.get("tier") in UNIVERSITY_TIERS]
    by_tier = {t: [u for u in unis if u.get("tier") == t] for t in UNIVERSITY_TIERS}
    workplace = [u for u in entries if u.get("tier") == "workplace_preset"]
    wp_templates = sum((1 if _has(u, "pptx") else 0) + len((u.get("sources") or {}).get("pptx_variants") or []) for u in workplace)
    dfc_all = by_tier["985"] + by_tier["211"] + by_tier["ucas"] + by_tier["double_first_class"]
    return {
        "unis": unis,
        "by_tier": by_tier,
        "workplace": workplace,
        "total": len(unis),
        "dfc_total": len(dfc_all),
        "workplace_templates": wp_templates,
        "pptx": sum(_has(u, "pptx") for u in unis),
        "pptx_985": sum(_has(u, "pptx") for u in by_tier["985"]),
        "pptx_211": sum(_has(u, "pptx") for u in by_tier["211"]),
        "pptx_dfc": sum(_has(u, "pptx") for u in dfc_all),
        "pptx_dfc_non211": sum(_has(u, "pptx") for u in by_tier["double_first_class"]),
        "pptx_hkmo": sum(_has(u, "pptx") for u in by_tier["hk_mo"]),
        "pptx_overseas": sum(_has(u, "pptx") for u in by_tier["overseas"]),
        "marp_native": sum(_has(u, "marp") for u in unis),
        "html": sum(_has(u, "marp", "pptx") for u in unis),
        "beamer": sum(_has(u, "beamer", "beamer_collection_code") for u in unis),
        "beamer_full": sum(_has(u, "beamer") for u in unis),
        "beamer_colors_only": sum(_has(u, "beamer_collection_code") and not _has(u, "beamer") for u in unis),
        "beamer_985": sum(_has(u, "beamer", "beamer_collection_code") for u in by_tier["985"]),
        "beamer_dfc": sum(_has(u, "beamer", "beamer_collection_code") for u in dfc_all),
        "beamer_hkmo": sum(_has(u, "beamer", "beamer_collection_code") for u in by_tier["hk_mo"]),
        "beamer_overseas": sum(_has(u, "beamer", "beamer_collection_code") for u in by_tier["overseas"]),
        "beamer_research": sum(_has(u, "beamer", "beamer_collection_code") for u in by_tier["research_institute"]),
        "size_kb": skill_size_kb(),
    }


def _fmt_pptx(u: dict) -> str:
    sources = u.get("sources") or {}
    spec = sources.get("pptx")
    if not spec:
        return "需首次发模板 (`--save-school`)"
    if spec.get("repo"):
        repo = spec["repo"]
        base = f"✅ [`{repo}`](https://github.com/{repo})"
    else:
        url = spec.get("url", "")
        host = url.split("/")[2] if "://" in url else url
        if "releases/download/template-assets/" in url and spec.get("label"):
            base = f"✅ [{spec['label']}]({url})"
        else:
            tag = "官网直链" if any(host == d.lstrip(".") or host.endswith(d) for d in OFFICIAL_DOMAINS) else "公开直链"
            base = f"✅ [{tag} (`{host}`)]({url})"
    variants = sources.get("pptx_variants") or []
    if variants:
        v_labels = " / ".join(f"`--variant {v['id']}` ({v.get('label', v['id'])})" for v in variants)
        base += f"；另含可选：{v_labels}"
    return base


def _fmt_html(u: dict) -> str:
    sources = u.get("sources") or {}
    if "marp" in sources:
        repo = sources["marp"]["repo"]
        return f"✅ 原生 Marp ([`{repo}`](https://github.com/{repo}))"
    if "pptx" in sources:
        return "🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式）"
    return "⚪ 需提供模板"


def _fmt_latex(u: dict) -> str:
    sources = u.get("sources") or {}
    if "beamer" in sources:
        repo = sources["beamer"]["repo"]
        return f"✅ [`{repo}`](https://github.com/{repo})"
    if "beamer_collection_code" in sources:
        code = sources["beamer_collection_code"]
        return f"🟡 仅配色+校徽 ([University_Beamer_Collection `{code}`](https://github.com/Anthony827624/University_Beamer_Collection))"
    return "⚪ 需提供 `.sty`"


def render_universities_md(st: dict) -> str:
    n = st["total"]
    t985 = st["by_tier"]["985"]
    hk = st["by_tier"]["hk_mo"]
    ov = st["by_tier"]["overseas"]
    ri = st["by_tier"]["research_institute"]
    lines = [
        f"# 高校与科研院所真实模板支持矩阵（共 {n} 所：全部 {st['dfc_total']} 所双一流 / 港澳 / 海外顶尖名校 / 中科院院所 / 国内特色强校）",
        "",
        "> 本表由 [`scripts/generate_universities_doc.py`](../scripts/generate_universities_doc.py) 根据 [`catalog.json`](../skills/uni-slides/templates/catalog.json) 自动生成，请勿手改；CI 会用 `--check` 校验同步。",
        "",
        "## 覆盖率总览",
        "",
        "| 格式 | 覆盖校数 | 说明 |",
        "| --- | --- | --- |",
        f"| **PPTX / POTX** | **{st['pptx']} / {n}（{_pct(st['pptx'], n)}）** | 985 达 **{st['pptx_985']}/{len(t985)}（{_pct(st['pptx_985'], len(t985))}）**，全部双一流 {st['pptx_dfc']}/{st['dfc_total']}，港澳名校 {st['pptx_hkmo']}/{len(hk)}，海外名校 {st['pptx_overseas']}/{len(ov)} |",
        f"| **HTML (Marp)** | **{st['html']} / {n}（{_pct(st['html'], n)}）** | 其中 **{st['marp_native']}** 所为原生 Marp 主题，其余由真实 PPTX 的校徽/底图/校色派生 |",
        f"| **LaTeX (Beamer)** | **{st['beamer']} / {n}（{_pct(st['beamer'], n)}）** | 完整 Beamer 主题 {st['beamer_full']} 所 + 仅配色/校徽包 {st['beamer_colors_only']} 所；985 为 {st['beamer_985']}/{len(t985)}，双一流 {st['beamer_dfc']}/{st['dfc_total']}，港澳 {st['beamer_hkmo']}/{len(hk)}，海外名校 {st['beamer_overseas']}/{len(ov)}，科研院所 {st['beamer_research']}/{len(ri)} |",
        "",
        "图例：✅ 直接复用真实模板 · 🟡 派生/仅配色（版式由 uni-slides 生成，`build_report.json` 中 `fidelity` 会如实标注）· ⚪ 需用户提供",
        "",
        "💡 标注 `需首次发模板 (--save-school)` 的高校/机构为校内网/SSO/WAF 门禁分发；只需把本校/本院所 `.pptx` 发给 Agent 一次即可永久缓存至 `~/.cache/uni-slides/`（同时解锁 PPTX 与派生 HTML），也欢迎通过 [模板提交 Issue](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml) 共建！",
        "",
    ]

    def _emit_section(title: str, items: list[dict]) -> None:
        if not items:
            return
        lines.append(f"## {title}（{len(items)} 所）")
        lines.append("")
        lines.append("| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |")
        lines.append("| --- | --- | --- | --- | --- |")
        for u in items:
            lines.append(f"| {u['name_zh']} | `{u['id']}` | {_fmt_pptx(u)} | {_fmt_html(u)} | {_fmt_latex(u)} |")
        lines.append("")

    bt = st["by_tier"]
    _emit_section("一、985 工程高校", bt["985"])
    _emit_section("二、中国科学院大学", bt["ucas"])
    _emit_section("三、中科院核心院所与科研实验室", bt["research_institute"])
    _emit_section("四、港澳顶尖名校", bt["hk_mo"])
    _emit_section("五、海外顶尖名校（北美 / 英国 / 新加坡 / 欧陆 / 亚太）", bt["overseas"])
    _emit_section("六、双一流（非 211）全部高校", bt["double_first_class"])
    _emit_section("七、新型研究型 / 中外合办 / 医药财经政法及特色强校", bt["featured"])
    _emit_section("八、211 工程高校（非 985）", bt["211"])

    if st["workplace"]:
        lines.append(f"## 附：内置职场商务模板（{st['workplace_templates']} 套）")
        lines.append("")
        lines.append("| 风格 ID | 名称 | 来源 |")
        lines.append("| --- | --- | --- |")
        for u in st["workplace"]:
            src = u.get("sources") or {}
            specs = ([src["pptx"]] if src.get("pptx") else []) + list(src.get("pptx_variants") or [])
            for sp in specs:
                vid = sp.get("variant_id") or sp.get("id") or "default"
                ref = sp.get("referer") or sp.get("url", "")
                lines.append(f"| `{vid}` | {sp.get('label', vid)} | [链接]({ref}) |")
        lines.append("")
    return "\n".join(lines)


def readme_patches(st: dict) -> list[tuple[str, str]]:
    """(regex, replacement) pairs that keep README numbers in sync with the catalog."""
    n, t985 = st["total"], len(st["by_tier"]["985"])
    hk = len(st["by_tier"]["hk_mo"])
    ov = len(st["by_tier"]["overseas"])
    ri = len(st["by_tier"]["research_institute"])
    return [
        (r"985%20覆盖-\d+%2F\d+%20\([\d.]+%25\)", f"985%20覆盖-{st['pptx_985']}%2F{t985}%20({_pct(st['pptx_985'], t985).rstrip('%')}%25)"),
        (r"双一流全收录-\d+%2F\d+%20\(100%25\)", f"双一流全收录-{st['dfc_total']}%2F{st['dfc_total']}%20(100%25)"),
        (r"公开直用-\d+%20高校%20%2B%20\d+%20套商务模板", f"公开直用-{st['pptx']}%20高校%20%2B%20{st['workplace_templates']}%20套商务模板"),
        (r"Skill%20体积-~\d+%20KB", f"Skill%20体积-~{st['size_kb']}%20KB"),
        (r"查我的学校（\d+ 所）", f"查我的学校（{n} 所）"),
        (r"已完整收录 \*\*\d+ 所(?:高校与科研院所|高热度高校|高校)\*\*", f"已完整收录 **{n} 所高校与科研院所**"),
        (r"\| \*\*PPTX / POTX\*\* \| \*\*\d+ / \d+ 所（[\d.]+%）\*\* \| \*\*\d+/\d+ 所 985（[\d.]+%）\*\* \+ \d+/\d+ 所 211 \+ 港澳 \d+/\d+(?: \+ 海外名校 \d+/\d+)?",
         f"| **PPTX / POTX** | **{st['pptx']} / {n} 所（{_pct(st['pptx'], n)}）** | **{st['pptx_985']}/{t985} 所 985（{_pct(st['pptx_985'], t985)}）** + {st['pptx_211']}/{len(st['by_tier']['211'])} 所 211 + 港澳 {st['pptx_hkmo']}/{hk} + 海外名校 {st['pptx_overseas']}/{ov}"),
        (r"\| \*\*HTML \(Marp\)\*\* \| \*\*\d+ / \d+ 所（[\d.]+%）\*\* \| 含 \*\*\d+ 所\*\*原生 Marp 主题",
         f"| **HTML (Marp)** | **{st['html']} / {n} 所（{_pct(st['html'], n)}）** | 含 **{st['marp_native']} 所**原生 Marp 主题"),
        (r"\| \*\*LaTeX \(Beamer\)\*\* \| \*\*\d+ / \d+ 所（[\d.]+%）\*\* \| \*\*\d+/\d+ 全部 985（[\d.]+%）\*\* \+ \*\*\d+/\d+ 港澳名校\*\*(?: \+ \*\*\d+/\d+ 海外名校\*\* \+ \*\*\d+ 所科研院所\*\*)?",
         f"| **LaTeX (Beamer)** | **{st['beamer']} / {n} 所（{_pct(st['beamer'], n)}）** | **{st['beamer_985']}/{t985} 全部 985（{_pct(st['beamer_985'], t985)}）** + **{st['beamer_hkmo']}/{hk} 港澳名校** + **{st['beamer_overseas']}/{ov} 海外名校** + **{st['beamer_research']} 所科研院所**"),
        (r"查看全部 \d+ 所(?:高校与科研院所|高校)", f"查看全部 {n} 所高校与科研院所"),
        (r"为什么收录 \d+ 所(?:高校与科研院所|高校) \+ 工作单位适配却只有 ~\d+ KB", f"为什么收录 {n} 所高校与科研院所 + 工作单位适配却只有 ~{st['size_kb']} KB"),
        (r"Skill 本体仅 ~\d+ KB", f"Skill 本体仅 ~{st['size_kb']} KB"),
        (r"纯独立复制安装（~\d+ KB", f"纯独立复制安装（~{st['size_kb']} KB"),
    ]


def patch_readme(text: str, st: dict) -> tuple[str, list[str]]:
    missing: list[str] = []
    for pat, rep in readme_patches(st):
        new_text, k = re.subn(pat, lambda _m, r=rep: r, text)
        if k == 0:
            missing.append(pat)
        text = new_text
    return text, missing


def check_skill_md(st: dict) -> list[str]:
    """SKILL.md must not hard-code coverage numbers (they drift); point to UNIVERSITIES.md instead."""
    problems: list[str] = []
    txt = SKILL_MD_PATH.read_text(encoding="utf-8")
    pat = r"\b\d{2,3}\+?(?:[- ][A-Za-z]+){0,3}[- ](?:universities|university|schools)\b|\d{2,3}\s*所"
    for m in re.finditer(pat, txt, re.IGNORECASE):
        problems.append(f"SKILL.md hard-codes a coverage number: '{m.group(0)}'")
    if re.search(r"\d+\s*KB", txt):
        problems.append("SKILL.md hard-codes a skill size in KB")
    return problems


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--check", action="store_true", help="Fail (exit 1) if docs are out of date instead of writing them")
    args = ap.parse_args()

    st = compute_stats(json.loads(CATALOG_PATH.read_text(encoding="utf-8")))
    uni_md = render_universities_md(st)
    readme_old = README_PATH.read_text(encoding="utf-8")
    if args.check:
        # Skill size drifts with every script edit; only flag it when off by more than 5% / 20 KB.
        m = re.search(r"Skill%20体积-~(\d+)%20KB", readme_old)
        if m:
            claimed = int(m.group(1))
            if abs(claimed - st["size_kb"]) <= max(20, 0.05 * st["size_kb"]):
                st = {**st, "size_kb": claimed}
    readme_new, missing = patch_readme(readme_old, st)
    problems = check_skill_md(st)
    problems += [f"README.md pattern not found (wording changed? update readme_patches): {p}" for p in missing]

    summary = (
        f"{st['total']} schools: pptx={st['pptx']}, html={st['html']}[native={st['marp_native']}], "
        f"beamer={st['beamer']}[full={st['beamer_full']}, colors_only={st['beamer_colors_only']}], "
        f"workplace_templates={st['workplace_templates']}, skill_size≈{st['size_kb']} KB"
    )
    if args.check:
        current = OUT_PATH.read_text(encoding="utf-8") if OUT_PATH.exists() else ""
        if current != uni_md:
            problems.append("docs/UNIVERSITIES.md is out of date — run `uv run scripts/generate_universities_doc.py`")
        if readme_new != readme_old:
            problems.append("README.md coverage numbers are out of date — run `uv run scripts/generate_universities_doc.py`")
        for p in problems:
            print(f"ERROR: {p}", file=sys.stderr)
        print(("FAIL: " if problems else "OK: ") + summary)
        return 1 if problems else 0

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_PATH.write_text(uni_md, encoding="utf-8")
    README_PATH.write_text(readme_new, encoding="utf-8")
    for p in problems:
        print(f"WARNING: {p}", file=sys.stderr)
    print(f"Wrote {OUT_PATH.relative_to(REPO_ROOT)} and patched README.md ({summary})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
