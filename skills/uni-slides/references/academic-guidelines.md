# Academic Presentation Guidelines & Anti-AI-Slop Rules

Use these guidelines when authoring `deck.ir.json` so the resulting slides look
like a genuine university student/researcher crafted them using their school's
official template—NOT an AI-generated marketing deck.

## 1. Anti-AI-Slop Checklist（去 AI 味硬约束）

### Visual & Structural Restraint
- **Real template first**: Always respect the target university's actual header,
  navigation bar, logo placement, watermark, and footline geometry. Never
  override an official template with decorative gradients or SaaS card grids.
- **White space over boxes**: Leave generous pure white background (`#FFFFFF`).
  Avoid wrapping every bullet list in colored boxes or repeating `callout` on
  every single slide (use `callout` on at most 2–3 key slides in an entire deck).
- **No decorative SaaS KPIs**: Do NOT invent flashy headline numbers (`-54% FLOPs`,
  `3.2× QPS`) just to fill `cards[].metric`. Only show numbers backed by real
  experimental tables/figures, and prefer real three-line tables (`table`) or
  plots (`figure.chart`) for quantitative results.
- **Standard academic tables**: Present experimental comparisons as concise
  three-line tables (`booktabs` / 三线表), bolding only the best/proposed row.

### Prose & Tone Restraint
- **Avoid AI buzzwords**: Do NOT use inflated corporate/AI phrasing like
  `全面赋能`、`三层协同`、`全链路闭环`、`全档位覆盖`、`降维打击`、`显著重塑`.
- **Write like an academic paper/talk**:
  - Good title: `动态令牌剪枝在 18 ms 约束下将 ImageNet 精度提升至 82.6%`
  - Bad AI title: `多维赋能！提出三层协同的自适应轻量化视觉推理新范式`
- **Concise phrasing**: Each bullet should be 1–2 short clauses (≤ 35 Chinese
  chars) that support spoken delivery rather than duplicating a full paragraph.

## 2. Scenario Blueprints

### `thesis_defense` (毕业论文答辩 · 10–16 slides)
1. `cover` — 论文题目、汇报人、院系、导师、日期
2. `toc` — 4 个核心章节（简洁清晰）
3. `section` + `content` — 研究背景、现有方法局限与本文研究问题（2–3 页）
4. `section` + `content` / `formula` / `two_column` — 核心方法与理论推导（3–4 页）
5. `section` + `figure` / `table` — 实验设置、主结果与消融分析（2–3 页）
6. `content` / `timeline` — 总结、局限性与后续工作（1–2 页）
7. `references` — 核心参考文献（1 页）
8. `closing` — 致谢（在 `qa_predictions` 中准备评委常见提问）

### `proposal` (开题 / 中期报告 · 10–14 slides)
- 重点突出 **研究问题与意义**、**国内外研究现状对比（`table`）**、**技术路线与初步结果（`figure`）** 与 **后续进度安排（`timeline`）**。

### `course_report` (课程大作业 / 专题汇报 · 6–10 slides)
- 问题与需求 → 系统设计/核心代码（`two_column`）→ 实测性能曲线（`figure`）→ 正确性/容错测试（`table`）→ 总结。

### `seminar` (组会 / 文献精读 · 8–12 slides)
- 论文出处与动机 → 核心方法与关键公式（`formula`）→ 主要实验结果（`table`/`figure`）→ 优缺点评述与对本课题组的启发。
