# `uni-slides` — 报出学校名 + 格式，直接套用真实高校模板做 PPT 的 Agent Skill

[![CI & Catalog Health](https://github.com/lalalalulu2/uni-slides/actions/workflows/ci.yml/badge.svg)](https://github.com/lalalalulu2/uni-slides/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Universities](https://img.shields.io/badge/985%2F211%20Coverage-116%20Schools-660874.svg)](./skills/uni-slides/templates/catalog.json)
[![Skill Size](https://img.shields.io/badge/Skill%20Size-~400%20KB-00693E.svg)](./skills/uni-slides)

面向大学生的开源跨平台 AI Agent Skill（原生兼容 **Antigravity / Claude Code / Codex / Cursor**）。

核心目标：**使用者只需告诉 Agent 自己学校的名称 + 目标格式（HTML / PPTX / LaTeX）+ 内容素材，即可自动匹配并原汁原味套用该校现成的真实模板制作演示文稿**——绝不自造假模板，彻底消除“AI 味”。

---

## 真实渲染效果（直接套用高校现成模板，零 AI 编造版式）

> 下图分别为同一份论文答辩内容直接套用 **清华 / 北大 / 浙大 / 复旦 / 上交 / 中科大** 真实开源高校模板生成的封面与公式内页：

![6 所核心高校真实模板封面效果](./docs/assets/showcase_covers.png)

![6 所核心高校真实模板公式与内页效果](./docs/assets/showcase_inner.png)

> 更多 985 高校（**武大 / 重大 / 人大 / 西工大 / 西农 / 民大**）直接套用各自真实模板生成的封面效果：

![更多 985 高校真实模板封面效果](./docs/assets/showcase_more_schools.png)

---

## 核心特性

1. **极轻只读 Skill 包（< 400 KB）+ 按需懒加载缓存（`~/.cache/uni-slides/`）**
   - Skill 本体只存放脚本、规范与高校模板地址索引（[`catalog.json`](./skills/uni-slides/templates/catalog.json)，仅 58 KB），**不打包任何二进制 `.pptx` / 图片 / `.sty` 文件**；即使收录全国全部 985/211 高校，加载依然毫秒级。
   - 首次指定某所高校时，按需将**该校单个真实模板**下载并缓存至 `~/.cache/uni-slides/`（可通过 `UNI_SLIDES_CACHE_DIR` 自定义），后续秒级命中。

2. **完整适配中国全部 985 / 211 高校（共 116 所：39 所 985 + 76 所 211 + 中国科学院大学）**
   - **6 所核心高校全格式深度验证**：清华（`THU-PPT-Theme` + `THUslides` + `THU-Beamer-Theme`）、北大（`pku-academic-ppt` + `PKUSimple` + `PKU-Beamer-Theme`）、浙大（`ZJU_Slide` + `zju.css` + `ZJU-Beamer-Template`）、复旦（`FudanPPT` + `FDUBlue` + `Fudan-beamer`）、上交（交大文明办`诗意校园-2023赤霞银珠` + `Marp_SJTU_theme` + `SJTUBeamer`）、中科大（`ustc-ppt-template` + 校园底图 Marp + `ustcbeamer`）。
   - **全部 116 所 985/211 高校远程验活索引**（查看完整逐校表格 👉 [**116 所高校支持矩阵 `docs/UNIVERSITIES.md`**](./docs/UNIVERSITIES.md)）：
     - **91 所高校（78.4%）**已接入公开可直拉的真实 `.pptx` / `.potx` 模板（涵盖 **37/39 所 985 高校（94.9%）** + **53/76 所 211 高校（69.7%）** + 中国科学院大学；覆盖开源 GitHub 仓库/Releases 与各高校/学院官网 `.edu.cn` 公开直链，并支持 `.potx` 自动标准化、**HTTP 206 Range 远端 ZIP 单文件提取**与流式 `.rar` 提取）；
     - **91 所高校（78.4%）**现已支持真实视觉 **HTML (Marp)** 离线幻灯片：含 **11 所**原生高校 Marp CSS 主题，以及自动从真实 `.pptx` 模板提取**真实校徽、真实封面底图与真实校色**生成的 Marp 主题（零 AI 瞎编样式，0.6 秒离线编译）；
     - **69 所高校**（含 **39/39 全部 985 高校**）已接入真实 LaTeX Beamer 模板；
     - **其余 25 所官方 `.pptx` 仅在内网/验证码/微信网盘发布的高校**：精准标注 `intranet_only`，当同学请求 `.pptx` 时**不会瞎造 AI 模板**，而是立刻提示同学把本校 `.pptx` 模板发给 Agent 一次，并用 `--save-school` 永久缓存到 `~/.cache/uni-slides/`（同时自动解锁该校的 PPTX + HTML 两种格式！）。
   - **自动链接健康巡检**：内置 [`verify_catalog.py`](./skills/uni-slides/scripts/verify_catalog.py) 与 GitHub Actions 每周定时验活。

3. **三大格式零魔改渲染引擎**
   - **PPTX**：支持原生母版占位符填充（`master_layouts`）与通用 OOXML 原位页面克隆（`clone_slides`），100% 保留原模板背景图、导航栏、校徽与文字样式，动态避让顶/底部校徽装饰。
   - **HTML**：直接调用官方 `@marp-team/marp-cli` 编译真实大学 Marp 主题（离线内联 MathJax SVG 公式，零外链），同时保留可编辑 `.md`。
   - **LaTeX Beamer**：直接打包真实大学 `.sty` 与校徽/背景图资产，一键输出 Overleaf 可直接上传的 `overleaf_bundle.zip`。

---

## 快速开始

### 1. 安装为 AI Agent Skill（零配置、任意目录开箱即用）

只需电脑上装有 [`uv`](https://docs.astral.sh/uv/)（生成 HTML 时需 Node.js / `npm`）。所有脚本内嵌 **PEP 723 依赖声明**，无需手动 `uv sync` 或配虚拟环境——在任意论文/课程目录中都能直接运行：

**方式 A：通过 `skills` CLI 一键安装（推荐，兼容 Claude Code / Antigravity / Codex / Cursor）**

```bash
npx skills add lalalalulu2/uni-slides
```

**方式 B：克隆后使用安装脚本**

```bash
git clone https://github.com/lalalalulu2/uni-slides.git
cd uni-slides
./scripts/install_skill.sh antigravity        # 安装到 Antigravity (~/.gemini/config/skills/uni-slides)
./scripts/install_skill.sh antigravity --copy # 纯独立复制安装（400KB，可脱离仓库单独分发）
./scripts/install_skill.sh claude             # 安装到 Claude Code (~/.claude/skills/uni-slides)
./scripts/install_skill.sh all                # 同时安装到 Antigravity / Claude Code / Codex
```

装好后直接对你的 AI Agent 说：
> “帮我把这份论文大纲做成 **浙江大学** 的 **PPTX**（或 HTML / LaTeX）答辩演示文稿。”

### 2. 命令行直接调用（任意工作目录均可用）

```bash
# 直接指定任意 985/211 高校名 + 格式（自动按需缓存到 ~/.cache/uni-slides/）
uv run ~/.gemini/config/skills/uni-slides/scripts/build_deck.py \
  --ir ~/.gemini/config/skills/uni-slides/examples/thesis_defense.ir.json \
  --school "北京大学" \
  --formats html,pptx,latex \
  --out ./pku_thesis_defense

# 对内网/验证码门户才提供官方 .pptx 的高校：导入一次并永久记住，以后只需报学校名！
uv run ~/.gemini/config/skills/uni-slides/scripts/build_deck.py \
  --ir ~/.gemini/config/skills/uni-slides/examples/course_report.ir.json \
  --school "兰州大学" \
  --template ./lzu_official.pptx \
  --save-school \
  --formats pptx \
  --out ./lzu_report

# 查看全部 116 所高校索引 / 远程验活全部上游链接
uv run ~/.gemini/config/skills/uni-slides/scripts/discover_template.py --list-catalog
uv run ~/.gemini/config/skills/uni-slides/scripts/verify_catalog.py --check-remote
```

### 3. 本地开发与跑测试

```bash
uv sync --extra dev
npm install
uv run pytest -v
```

### 4. 共建高校模板目录

欢迎各位同学补充自己学校（含最后 25 所 985/211 及所有双非/海外高校）的真实公开 `.pptx` / Marp / Beamer 模板！
- **不会改代码？** 直接点这里填写 [**提交高校真实模板 Issue 表单**](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml)；
- **直接提 PR？** 只需在 [`catalog.json`](./skills/uni-slides/templates/catalog.json) 中更新 1 条 JSON 索引（无需上传任何二进制文件），PR 会由 GitHub Actions 自动远程验活，详见 [CONTRIBUTING.md](./CONTRIBUTING.md)。

---

## 版权与合规说明

本仓库代码遵循 [MIT License](./LICENSE)。各高校官方校徽、校名标准字与专有视觉识别资产版权归属对应高校所有，上游开源模板遵循各自原仓库许可协议，仅限教学科研与非商业学术汇报使用。
