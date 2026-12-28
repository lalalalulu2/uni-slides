---
name: uni-slides
description: >-
  Generate university-branded or workplace/enterprise-branded presentations in
  PowerPoint (.pptx), offline HTML (Marp), or LaTeX Beamer format by DIRECTLY
  reusing real existing templates (152 Greater China universities + 7 built-in
  human-designed commercial-usable corporate templates from PresentationGO, plus
  any company, department, institute, or government agency .pptx template cached
  permanently on first upload with multi-variant style support per org) with
  zero AI-fabricated templates or over-modification. Use this skill whenever a
  student, researcher, or workplace professional asks to make slides from a real
  university, workplace preset, or company/department template—including thesis
  defenses, proposals, course reports, seminars, work reports, quarterly reviews,
  project retrospectives, product pitches, or internal training decks.
---

# Uni-Slides: School / Org Name + Format → Real Template Slides (Zero AI-Slop)

**User Experience Goal**: The user only needs to tell the Agent:
1. **University OR Workplace / Organization name** (e.g. `复旦大学`, `清华大学`, `武汉大学`, `香港大学`, OR any company / department / institute / agency like `星辰科技`, `研发中心`)
2. **Desired format(s)**: `PPT` (`.pptx`), `HTML` (offline Marp), or `LaTeX` (Beamer)
3. **Content source**: topic, outline, paper PDF, work report Word `.docx`, PRD Markdown, or meeting notes

`uni-slides` automatically resolves or fetches that school/organization's **real existing template** and fills it directly—zero AI-invented layouts, zero fake cards, zero over-modification.

## Quick Reference

- **Academic storytelling & Anti-AI-Slop rules**: [academic-guidelines.md](./references/academic-guidelines.md)
- **Workplace / Enterprise / Gov storytelling rules**: [workplace-guidelines.md](./references/workplace-guidelines.md)
- **Slide IR authoring manual**: [ir-authoring-guide.md](./references/ir-authoring-guide.md)
- **Format comparison & troubleshooting**: [format-tradeoffs.md](./references/format-tradeoffs.md)
- **Curated 152-university Greater China real template catalog**: [catalog.json](./templates/catalog.json)
- **IR JSON Schema**: [deck_ir.schema.json](./schemas/deck_ir.schema.json)
- **Document-to-Slides extractor (`.pdf` / `.docx` / `.md`)**: [extract_source.py](./scripts/extract_source.py)

## Core Principle: Lightweight Skill + Lazy Cache + Real Templates As-Is

1. **Zero-bloat read-only Skill + Lazy `~/.cache/uni-slides/` Cache**:
   - The `uni-slides` Skill directory itself stays **< 650 KB** and contains **zero bundled binary `.pptx`/image/`.sty` files**—only lightweight scripts, schemas, and the URL metadata catalog (`templates/catalog.json`).
   - All downloaded upstream templates, auto-generated `theme.json` overrides, and dynamic school registrations are cached lazily per user in **`~/.cache/uni-slides/`** (overridable via `UNI_SLIDES_CACHE_DIR`), so scaling the catalog to 150+ universities adds only a few kilobytes to the Skill.

2. **Automatic 3-tier real template lookup (`discover_template.py` + `build_deck.py`)**:
   - **Tier 1 — Core 6 schools (`thu`, `pku`, `zju`, `fdu`, `sjtu`, `ustc`)**: Curated real upstream `.pptx` + Marp HTML + Beamer `.sty` definitions ready for instant lazy sync into `~/.cache/uni-slides/` (or zero-latency cache hit once fetched).
   - **Tier 2 — Greater China 152-university + 7 Built-in Workplace Presets catalog (`templates/catalog.json`)**:
     - Covers **all 39 Project 985 + all 76 non-985 Project 211 + UCAS + 8 Hong Kong/Macau + 16 Double First-Class + 12 top research/tech universities** with verified real `.pptx` (114 public) / Marp `.css` (115 real-visual via native Marp + PPTX-to-Marp bridge) / Beamer `.sty` (93) sources, plus explicit `pptx_availability: "intranet_only"` metadata for schools behind campus intranet.
     - Also includes **`workplace` (`通用职场商务`) — 7 real, human-designed, commercial-usable corporate `.potx` templates** fetched directly on demand from [PresentationGO](https://www.presentationgo.com/) (zero AI-generated gradients/orbs, zero watermarks):
       - `skyline_blue` / `城市蓝` (default, Blue Business District Corporate Skyline) — daily work reports & quarterly summaries
       - `glass_tower` / `现代玻璃幕墙` (Corporate Glass Skyline) — big-tech, engineering & consulting reviews
       - `executive_gold` / `黑金天际线` (Executive Skyline) — executive annual reviews & strategy decks
       - `corporate_wave` / `深蓝商务流线` (Blue Wave Corporate) — department briefings & enterprise proposals
       - `teal_modern` / `青灰几何商务` (Teal Geometry) — retrospectives, consulting & internal training
       - `finance_navy` / `金融蓝金` (Global Finance) — financial analysis, management reports & business plans
       - `red_gray_biz` / `经典红灰商务` (Modern Business Widescreen) — formal annual reviews, board & SOE/gov-adjacent decks
     - Users can invoke any built-in workplace style directly via `--org 城市蓝` / `--org 现代玻璃幕墙` / `--org 经典红灰` OR `--org workplace --variant <style>`. Validate catalog health anytime with `verify_catalog.py --check-remote`.
   - **Tier 3 — Live GitHub discovery for ANY other university**: Automatically searches GitHub for `<university>` PPTX / Marp / Beamer repos, inspects actual template files via blobless git tree inspection, downloads the top verified real template into `~/.cache/uni-slides/`, auto-generates `theme.json`, and builds directly on it.
   - **Strict anti-fabrication, intranet & private workplace-org template rule**: If `discover_template.py` returns `requires_user_template: true` (e.g. an intranet-only university `.pptx`, OR a specific company / department / government agency whose own VI template is private), **DO NOT fabricate an AI template**. Immediately show the user `user_prompt` offering: (a) upload their official `.pptx` template once (`--org "<单位或高校名>" --template <path.pptx> --save-org`, optional `--variant "<用途名>"`) to cache permanently, OR (b) for workplace decks without a company template on hand, pick any of the **7 built-in human-designed corporate presets** (`--org workplace --variant <城市蓝|玻璃幕墙|黑金天际线|深蓝流线|青灰几何|金融蓝金|经典红灰>`).

3. **Direct template reuse engines (zero over-modification)**:
   - **PPTX (`render_pptx.py`)**:
     - `master_layouts` (e.g. `THU`, `SJTU`, or BYOT master `.pptx`): fills native master placeholders WITHOUT overriding template fonts, colors, or bullets.
     - `clone_slides` (e.g. `USTC`, `PKU`, `ZJU`, `FDU`, or BYOT slide-based `.pptx`): full OOXML slide cloning preserving 100% of original background photos, nav tabs, logos, sidebars, and run styles, replacing text/pictures/tables in-place.
     - `inspect_pptx_template.py` auto-detects `master_layouts` vs `clone_slides` for any newly fetched or user-supplied `.pptx`.
   - **HTML (`render_html.py`)**: Directly compiles each school's real upstream Marp CSS theme via official `@marp-team/marp-cli` (`--theme`), emitting both editable Markdown (`.md`) and offline self-contained `.html` with inline MathJax SVG formulas.
   - **LaTeX Beamer (`render_latex.py`)**: Directly bundles the school's real `.sty` + logo/figure assets into an Overleaf-ready zip using purely native Beamer environments (`\begin{frame}`, `\begin{block}`, `booktabs`).

## Workflow (Minimal-Friction, Works From Any Directory)

> **Path & Runtime Convention**: Let `<SKILL_DIR>` be the absolute directory containing this `SKILL.md` file (e.g. `~/.gemini/config/skills/uni-slides`, `~/.claude/skills/uni-slides`, or `~/.agents/skills/uni-slides`). Always invoke scripts as **`uv run <SKILL_DIR>/scripts/<script>.py`** (do **NOT** use `uv run python ...` or assume a relative `skills/uni-slides/` path in the user's workspace). Every script embeds PEP 723 inline dependencies (`# /// script`), so `uv run` auto-provisions and caches its isolated environment from any working directory—no repository clone or `pyproject.toml` required. If `uv` is not installed yet on the user's machine, offer to install it first (`curl -LsSf https://astral.sh/uv/install.sh | sh` on macOS/Linux). HTML rendering automatically uses local `marp`, `~/.cache/uni-slides/marp-cli`, global `marp`, or `npx -y @marp-team/marp-cli`.

### Step 1: Collect Only What Is Missing (School/Org + Format + Content)

If the user hasn't stated them yet, ask concisely for:
1. **University or Organization / Company name** (plus optional template style if using multiple templates for one org)
2. **Format**: `pptx` | `html` | `latex` (for workplace decks, default to `pptx` unless the user asks for `html`)
3. **Content source**: topic, outline, paper, work report, PRD, or meeting notes

### Step 2: Check / Auto-Fetch Real Template

Before writing slides, verify that a real template is available for `<school/org>` + `<format>`:

```bash
uv run "<SKILL_DIR>/scripts/discover_template.py" \
  --org "<高校或工作单位名称>" \
  --format "<pptx|html|latex>" \
  --auto-fetch
# Optional: when a school or workplace has multiple PPTX styles (check available_pptx_variants in JSON output), pass --variant <id_or_label>
```

- If `formats.<fmt>.ready == true`: proceed directly! (When `available_pptx_variants` has >1 style — e.g. 复旦默认蓝白通栏版 vs `--variant campus_photo`, or a company's `周报版` vs `年终总结` — honor any style preference via `--variant`.)
- If `requires_user_template == true` (e.g. `source == "private_org"`, `source == "intranet_only"`, or not found publicly): **stop before building** and ask the user concisely using `formats.<fmt>.user_prompt` to send/upload their official `.pptx` (or `.sty`) template once. Once sent, pass `--save-org` (and optional `--variant <用途名>`) in Step 4 so it is permanently cached in `~/.cache/uni-slides/`!

### Step 2.5 (Optional): Extract Real Figures, Tables & Structure From a Local Document

Whenever the user supplies a local **`.pdf`**, **`.docx`**, or **`.md`** file (thesis PDF, work report Word doc, PRD, lab report, or quarterly summary), run `extract_source.py` FIRST so the deck embeds the author's **real figures, real quantitative tables, real formulas, and real references** (never fabricate metrics or charts!):

```bash
uv run "<SKILL_DIR>/scripts/extract_source.py" path/to/document.pdf \
  --out work/extracted \
  --draft-ir work/draft.ir.json \
  --scenario <thesis_defense|work_report|project_review|product_pitch|training|course_report|proposal|seminar|general>
```

Then read `work/extracted/source_manifest.json` (and `work/draft.ir.json`), synthesize crisp slides referencing the real `figures/*.png` paths in `figure.path`, real `table` values, real `formula.latex`, plus speaker notes.

### Step 3: Author & Validate Unified Slide IR (`work/deck.ir.json`)

Read [academic-guidelines.md](./references/academic-guidelines.md) (for university/research decks) or [workplace-guidelines.md](./references/workplace-guidelines.md) (for company/department/government decks) plus [ir-authoring-guide.md](./references/ir-authoring-guide.md). For workplace decks, set `meta.scenario` to `work_report` / `project_review` / `product_pitch` / `training`, fill `meta.organization` & `meta.department` (never `advisor`), and use workplace closing wording (`感谢聆听` / `欢迎交流与指正`). Then validate:

```bash
uv run "<SKILL_DIR>/scripts/validate_ir.py" work/deck.ir.json
```

### Step 4: Build Presentation Directly on the Real Template

```bash
# Built-in / catalog university OR already-cached workplace org (optional --variant for multi-style orgs):
uv run "<SKILL_DIR>/scripts/build_deck.py" \
  --ir work/deck.ir.json \
  --org "<高校或工作单位名称>" \
  --formats "<pptx|html|latex>" \
  --out work/output

# First-time workplace / intranet-school template import (add --save-org to cache permanently; combine with --variant to save multiple styles per org!):
uv run "<SKILL_DIR>/scripts/build_deck.py" \
  --ir work/deck.ir.json \
  --org "<工作单位或高校名称>" \
  --template path/to/official_template.pptx \
  --variant "<可选用途名如 周报版 / 年终总结>" \
  --save-org \
  --formats pptx,html \
  --out work/output
```

### Step 5: Verify `build_report.json` & Deliver

Confirm in `<out>/build_report.json`:
- **PPTX**: `mode` is `master_layouts` or `clone_slides` (with `source_template` pointing to the real `.pptx`), `audit.ok == true`, `audit.layout_ok == true` (zero geometric OOB/overlap warnings), zero `placeholder_leftovers`, expected `slide_count`, and speaker notes attached.
- **HTML**: `engine == "marp-cli"`, real Marp theme compiled, offline self-contained, editable `.md` saved alongside `.html`.
- **LaTeX**: real `.sty` + assets bundled in `overleaf_bundle.zip`, `lint.ok == true`.
- Report the exact upstream template source used to the user.
