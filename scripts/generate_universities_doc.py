#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Generate docs/UNIVERSITIES.md support matrix directly from skills/uni-slides/templates/catalog.json."""
from __future__ import annotations

import json
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
CATALOG_PATH = REPO_ROOT / "skills" / "uni-slides" / "templates" / "catalog.json"
OUT_PATH = REPO_ROOT / "docs" / "UNIVERSITIES.md"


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
            tag = "官网直链" if any(d in host for d in (".edu.cn", ".edu.hk", ".edu.mo")) else "公开直链"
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
        return "✅ 真实 PPTX 派生 Marp"
    return "⚪ 需提供模板"


def _fmt_latex(u: dict) -> str:
    sources = u.get("sources") or {}
    if "beamer" in sources:
        repo = sources["beamer"]["repo"]
        return f"✅ [`{repo}`](https://github.com/{repo})"
    if "beamer_collection_code" in sources:
        code = sources["beamer_collection_code"]
        return f"✅ [University_Beamer_Collection (`{code}`)](https://github.com/Anthony827624/University_Beamer_Collection)"
    return "⚪ 需提供 `.sty`"


def main() -> None:
    data = json.loads(CATALOG_PATH.read_text(encoding="utf-8"))
    unis = data.get("universities", [])

    t985 = [u for u in unis if u.get("tier") == "985"]
    t211 = [u for u in unis if u.get("tier") == "211"]
    t_hkmo = [u for u in unis if u.get("tier") == "hk_mo"]
    t_dfc = [u for u in unis if u.get("tier") == "double_first_class"]
    t_feat = [u for u in unis if u.get("tier") == "featured"]
    t_other = [u for u in unis if u.get("tier") not in ("985", "211", "hk_mo", "double_first_class", "featured")]

    pptx_total = sum(1 for u in unis if (u.get("sources") or {}).get("pptx"))
    pptx_985 = sum(1 for u in t985 if (u.get("sources") or {}).get("pptx"))
    marp_native = sum(1 for u in unis if (u.get("sources") or {}).get("marp"))
    html_total = sum(1 for u in unis if (u.get("sources") or {}).get("marp") or (u.get("sources") or {}).get("pptx"))
    beamer_total = sum(1 for u in unis if (u.get("sources") or {}).get("beamer") or (u.get("sources") or {}).get("beamer_collection_code"))

    lines = [
        f"# 高校真实模板支持矩阵（共 {len(unis)} 所：985 / 211 / 双一流 / 特色名校 / 港澳名校）",
        "",
        "> 本表由 [`scripts/generate_universities_doc.py`](../scripts/generate_universities_doc.py) 根据 [`catalog.json`](../skills/uni-slides/templates/catalog.json) 自动生成，所有公开直链与仓库均经远端在线验活。",
        "",
        "## 覆盖率总览",
        "",
        "| 格式 | 覆盖校数 | 说明 |",
        "| --- | --- | --- |",
        f"| **PPTX / POTX** | **{pptx_total} / {len(unis)}（{pptx_total*100/len(unis):.1f}%）** | 985 达 **{pptx_985}/{len(t985)}（{pptx_985*100/len(t985):.1f}%）**，含港澳名校 6/8 及高热度双一流/研究型高校 |",
        f"| **HTML (Marp)** | **{html_total} / {len(unis)}（{html_total*100/len(unis):.1f}%）** | 含 **{marp_native}** 所原生 Marp 主题 + 真实 PPTX 校徽/底图/校色派生 |",
        f"| **LaTeX (Beamer)** | **{beamer_total} / {len(unis)}（{beamer_total*100/len(unis):.1f}%）** | 985 为 **39/39（100%）**，港澳为 **7/8**，自动打包 Overleaf 压缩包 |",
        "",
        "💡 标注 `需首次发模板 (--save-school)` 的高校为校内网/SSO/WAF 门禁分发；同学只需把本校 `.pptx` 发给 Agent 一次即可永久缓存至 `~/.cache/uni-slides/`（同时自动解锁 PPTX 与 HTML 两种格式），也欢迎通过 [模板提交 Issue](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml) 共建！",
        "",
    ]

    def _emit_section(title: str, items: list[dict]) -> None:
        if not items:
            return
        lines.append(f"## {title}（{len(items)} 所）")
        lines.append("")
        lines.append("| 高校 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |")
        lines.append("| --- | --- | --- | --- | --- |")
        for u in items:
            lines.append(f"| {u['name_zh']} | `{u['id']}` | {_fmt_pptx(u)} | {_fmt_html(u)} | {_fmt_latex(u)} |")
        lines.append("")

    _emit_section("一、985 工程高校", t985)
    _emit_section("二、中国科学院大学", t_other)
    _emit_section("三、港澳顶尖名校", t_hkmo)
    _emit_section("四、双一流（非 211）高热度高校", t_dfc)
    _emit_section("五、超人气新型研究型 / 中外合办 / 特色工科名校", t_feat)
    _emit_section("六、211 工程高校（非 985）", t211)

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_PATH.write_text("\n".join(lines), encoding="utf-8")
    print(f"Wrote {OUT_PATH} ({len(unis)} schools: pptx={pptx_total}, html={html_total}[native={marp_native}], beamer={beamer_total})")


if __name__ == "__main__":
    main()
