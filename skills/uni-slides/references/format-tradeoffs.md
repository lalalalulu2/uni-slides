# Format Trade-offs & Troubleshooting

## Choosing the Right Output Format

| Dimension | PowerPoint (`.pptx`) | LaTeX Beamer (`.tex` / PDF) | Standalone HTML (`.html`) |
| :--- | :--- | :--- | :--- |
| **Best Scenarios** | 课程汇报、本科/硕博答辩、需要导师或队友手动微调、必须提交 `.pptx` 的场合 | 理工科/数学/CS 学术报告、组会、顶会 Oral、大量公式与定理推导 | 个人技术展示、在线分享/GitHub Pages、代码与交互展示、跨设备零乱码放映 |
| **School Official Template Fidelity** | **最高**：直接复用学校原生 `.pptx` 母版/原页面、背景图、校徽与字体（`native`）；无 `.pptx` 时为 uni-slides 自绘版式（`derived`） | 有上游 `.sty` 时直接套用（`native`）；仅有配色包的学校为通用 Beamer 版式 + 校色/校徽（`colors_only`） | 有原生 Marp 主题时直接套用（`native`）；多数学校为从真实 `.pptx` 提取校徽/底图/校色的派生主题（`derived`） |
| **Post-Generation Editing** | 任意同学可用 PowerPoint / WPS 直接拖拽修改 | 用 Overleaf 或本地 VS Code + TeX 编译修改源码 | 文本编辑器改 JSON 重跑，或直接编辑 HTML |
| **Local Prerequisites** | 仅需 Python (`python-pptx`)，无需装 Office | 生成工程无需 TeX；本地出 PDF 需 `xelatex`（或上传 Overleaf 一键编译） | 零依赖，任意现代浏览器双击打开；`Ctrl/Cmd+P` 导出高清 PDF |

**Tip**: Each output's `fidelity` in `build_report.json` tells you which case applies. You can pass `--formats pptx,latex,html` to build all three from the same `deck.ir.json` in one command!

## Common Troubleshooting

1. **PPTX 中文字体在 macOS / Windows 上换行略微变化**：
   - 学校 `.pptx` 模板可能使用 Windows 专有字体（如微软雅黑/黑体）。本技能在文本框中预留了安全留白，并在必要时开启自动缩字（fit text），降低跨平台换行溢出的概率。
2. **本机没有安装 `xelatex`**：
   - `render_latex.py` 会自动生成完整的 `latex/` 目录与 `overleaf_bundle.zip`。只需打开 [Overleaf](https://www.overleaf.com/) → New Project → Upload Project 上传该压缩包，并在左侧 Menu 将 Compiler 切换为 **XeLaTeX** 即可一键编译出 PDF。
3. **HTML 离线环境的数学公式渲染**：
   - Marp 以内联 MathJax SVG 渲染公式，HTML 完全自包含，断网放映也能正常显示，无任何 CDN 请求。
4. **下载模板很慢或失败**：
   - 进度会打印到 stderr；传输停滞约 30 秒即中止。可设置 `UNI_SLIDES_GH_PROXY=<前缀式 GitHub 镜像>` 后重试（失败时仍会回退原始地址），或让用户手动下载模板后用 `--template <path> --save-org` 导入。
5. **想确认每页实际效果**：
   - `uv run "<SKILL_DIR>/scripts/preview_deck.py" <deck.pptx>` 通过 LibreOffice 转成逐页 PNG 与 `contact_sheet.png`。
6. **自带 `.pptx` 模板版式映射不够理想**：
   - 先运行 `inspect_pptx_template.py school.pptx --out ./my_theme`，检查生成的 `theme.json` 中的 `pptx.layout_map`（各版式对应的 Slide Layout 编号），手动微调索引后传入 `--theme-json ./my_theme/theme.json` 即可精准控制每一页套用哪个母版版式。
