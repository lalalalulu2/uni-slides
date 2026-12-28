# Slide IR Authoring Guide (`deck.ir.json`)

The Slide IR decouples **presentation content** from **output format** so one
validated JSON file renders cleanly to PPTX, LaTeX Beamer, and HTML.

## Top-Level Structure

```json
{
  "schema_version": "1.0",
  "meta": {
    "title": "主标题",
    "subtitle": "副标题",
    "author": "张三",
    "affiliation": "计算机科学与技术系",
    "advisor": "李四 教授",
    "date": "2026-06-01",
    "venue": "2026 届本科毕业论文答辩",
    "scenario": "thesis_defense",
    "language": "zh-CN",
    "aspect_ratio": "16:9",
    "school_hint": "thu"
  },
  "slides": [ ... ]
}
```

## Supported Layouts (12 Types)

| Layout | Required / Key Fields | Best Used For |
| :--- | :--- | :--- |
| `cover` | `title`, `subtitle` (falls back to `meta`) | 首页封面（自动读取 `meta` 作者/学院/导师/日期） |
| `toc` | `title`, `toc_items` (`[{index, title, desc}]`) | 章节目录导航 |
| `section` | `kicker`, `title`, `subtitle` | 章节过渡页（在 Beamer 中自动生成 `\section{}`） |
| `content` | `title`, `lead`, `bullets`, optional `callout` | 单栏逻辑论证与要点总结 |
| `two_column` | `title`, `left`, `right` (`title/text/bullets/image/chart/code/latex`) | 对比分析、左文右图、算法伪代码与说明 |
| `cards` | `title`, `cards` (`2–4` items: `badge`, `title`, `metric`, `text`, `bullets`) | 核心创新点、指标总览、系统模块 |
| `table` | `title`, `table` (`headers`, `rows`, `highlight_row`, `caption`), optional `callout` | 实验结果对比、相关工作横向比较 |
| `figure` | `title`, `figure` (`path` or `chart`, `caption`, `takeaways`) | 数据图表或架构图展示 + 右侧/底部核心洞察 |
| `formula` | `title`, `formula` (`latex`, `description`, `symbols`, `note`) | 核心数学建模、损失函数、定理推导 |
| `timeline` | `title`, `timeline` (`2–5` items: `period`, `title`, `detail`, `status`) | 开题研究计划、项目里程碑、方法演进 |
| `references` | `title`, `references` (`string[]`) | 参考文献列表、已发表论文清单 |
| `closing` | `title`, `subtitle`, `contact` (`email`, `github`, `thanks_text`), `qa_predictions` | 致谢 / Q&A 结束页 |

> Give every non-cover slide a `section` whose wording matches (or is contained in) one of the
> `toc` titles — templates with chapter badges number slides from it.

## Inline Math in Text Fields

Any text field (bullets, labels, captions, `formula.symbols[].meaning`, table cells…) may contain
inline LaTeX as `$...$`, e.g. `"第 $l$ 层的保留率 $\\rho_l$"`. Opening `$` must be followed by a
non-space and closing `$` must not be followed by a digit, so `预算 $5 和 $10` stays literal; use
`\\$` for an explicit dollar sign.
- **PPTX**: converted to Unicode with native subscript/superscript runs (`ρₗ`, `x²`).
- **HTML / LaTeX**: passed through to MathJax / LaTeX unchanged.

> Every slide also accepts optional `speaker_notes` (or `notes`) for presenter remarks embedded in PPTX notes, Marp HTML comments, and Beamer `% NOTE:` comments.

## Declarative Charts (`figure.chart`)

Instead of relying on external screenshots for quantitative results, declare a
chart inline. The build script renders it via Matplotlib in the selected
university's exact color palette and embeds the same crisp figure into HTML,
PPTX, and LaTeX:

```json
"figure": {
  "chart": {
    "type": "grouped_bar",
    "title": "各数据集准确率对比 (%)",
    "x_label": "数据集",
    "y_label": "Accuracy (%)",
    "labels": ["Cora", "CiteSeer", "PubMed"],
    "series": [
      { "name": "Baseline", "values": [81.5, 70.3, 79.0] },
      { "name": "Ours", "values": [86.8, 76.2, 84.5] }
    ]
  },
  "caption": "图 1：在三个标准基准数据集上的性能对比。",
  "takeaways": [
    "在全部三个基准上稳定超越基线 +5.3% 至 +5.9%",
    "在稀疏图 CiteSeer 上提升幅度最为显著"
  ]
}
```

## Formula Escaping Rules

In `formula.latex`, write standard LaTeX math **without** outer `$ ... $` or
`\[ ... \]` delimiters (remember to escape backslashes in JSON, e.g. `"\\mathcal{L}(\\theta) = ..."`).
- **HTML** renders it via inline MathJax SVG (100% offline, zero external CDN/font requests).
- **LaTeX Beamer** embeds it natively inside `\[ ... \]`.
- **PPTX** renders crisp high-DPI math PNG via Matplotlib mathtext (and stores the raw LaTeX in speaker notes for reference).
