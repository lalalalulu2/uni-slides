<div align="center">

# 🎓 uni-slides

### 报出学校 / 单位名 + 格式，直接套用真实官方模板做 PPT，告别“AI 味”

[![CI & Catalog Health](https://github.com/lalalalulu2/uni-slides/actions/workflows/ci.yml/badge.svg)](https://github.com/lalalalulu2/uni-slides/actions/workflows/ci.yml)
[![985 Coverage](https://img.shields.io/badge/985%20覆盖-37%2F39%20(94.9%25)-660874.svg)](./docs/UNIVERSITIES.md)
[![Public Templates](https://img.shields.io/badge/公开直用-114%20高校%20%2B%207%20套商务模板-00693E.svg)](./docs/UNIVERSITIES.md)
[![Skill Size](https://img.shields.io/badge/Skill%20体积-~674%20KB-E67E22.svg)](#architecture)
[![LINUX DO](https://img.shields.io/badge/LINUX%20DO-社区认可-1E88E5.svg)](https://linux.do/)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

适用于 **Claude Code · Antigravity · Codex · Cursor** 的开源 Agent Skill · 输出 **PPTX / 离线 HTML / LaTeX Beamer**

[**✨ 效果**](#showcase) · [**🚀 上手**](#quickstart) · [**🏫 查我的学校（152 所）**](./docs/UNIVERSITIES.md) · [**❓ FAQ**](#faq) · [**🤝 提交本校模板**](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml)

</div>

---

用 AI 做答辩、组会 PPT，最怕满屏紫色渐变、圆角卡片和塑料图标，导师一眼就看出是 AI 做的；回头还得自己去校网找模板，一页页复制粘贴调字号。

**`uni-slides` 只做一件事**：你告诉 Agent **学校名（或单位名）+ 格式 + 内容**，它去拉取你们学校**现成的真实模板**，把内容填进去，不改模板本身的样式。找不到模板时会直接说明并请你提供，不会自己编一套。

```bash
npx skills add lalalalulu2/uni-slides
```

装完对你的 Agent 说：

> **“帮我把这份论文大纲做成武汉大学的 PPTX 答辩演示文稿。”**

---

<a id="showcase"></a>
## ✨ 真实效果

同一份毕业答辩大纲，直接套用 **清华 / 北大 / 浙大 / 复旦 / 上交 / 中科大** 的真实模板：

![清华、北大、浙大、复旦、上交、中科大真实模板封面效果](./docs/assets/showcase_covers.png)

公式、实验表格与双栏内页（自动避让校徽装饰，每页附演讲者备注）：

![6 所核心高校真实模板公式与内页效果](./docs/assets/showcase_inner.png)

<details>
<summary><b>更多学校与职场模板效果（点击展开）</b></summary>

**武大 / 重大 / 人大 / 西工大 / 西农 / 中央民大**：

![武大、重大、人大、西工大、西农、中央民大真实模板封面效果](./docs/assets/showcase_more_schools.png)

**港大 / 港理工 / 港科广封面 + 合工大、华工目录页 + 西交公式页**：

![港大、港理工、港科广封面与合工大、华工目录、西交公式真实效果](./docs/assets/showcase_v040_schools.png)

**7 套内置商务模板（PresentationGO，真人设计）**：

![7 套内置真人设计师商务模板真实渲染效果](./docs/assets/showcase_workplace.png)

</details>

<a id="audit-quality"></a>
> **🔬 全量压测（`v0.4.0`）**：用同一份 12 页答辩大纲，对目录内全部 114 所公开 `.pptx` 高校逐一渲染，并做几何碰撞/越界巡检（`audit_pptx`）和 LibreOffice 视觉核验：114/114 零崩溃、零空白页、零漏页，其中 99/114 零几何警告。

---

## ⚙️ 它是怎么工作的

```mermaid
flowchart LR
    A["你：学校/单位 + 格式 + 内容"] --> B["查找真实模板<br/>本地缓存 → 内置目录 → GitHub"]
    A --> C["抽取论文/报告中的<br/>真实图表、公式、参考文献"]
    B --> D["Agent 撰写 Slide IR<br/>(deck.ir.json)"]
    C --> D
    D --> E["渲染到真实模板<br/>PPTX / HTML / LaTeX"]
    E --> F["几何审计 + 逐页截图自检<br/>+ 模板真实度标注"]
    F --> G["交付成品"]
```

| | 普通 AI 生成 PPT | `uni-slides` |
| --- | --- | --- |
| **视觉与母版** | AI 自己画的渐变卡片、通用图标 | 直接套用本校真实 `.pptx` / Marp / Beamer 模板，保留原校徽、底图与字体 |
| **数据真实性** | 喂 PDF/Word 常丢图丢表，甚至编造数字 | `extract_source.py` 从 PDF / `.docx` / `.md` 抽取真实实验图、表格、公式与参考文献 |
| **排版质量** | 换个模板就文字压校徽、越界裁切 | 内置几何重叠/越界巡检，自动避让校徽与侧边栏；交付前逐页截图自检 |
| **输出格式** | 常只能在线预览或付费导出 | 一份内容同时输出 PPTX、离线单文件 HTML、Overleaf 压缩包 |
| **体积** | 打包上百套模板动辄几个 GB | Skill 本体仅 ~674 KB（只存地址索引），用到哪所才下载哪所 |

---

<a id="quickstart"></a>
## 🚀 快速上手

**环境要求**：[`uv`](https://docs.astral.sh/uv/)（必需）· Node.js（输出 HTML 时需要）· [LibreOffice](https://www.libreoffice.org/)（可选，用于逐页截图自检）。不需要手动建虚拟环境或 `pip install`，脚本会自动准备依赖。

### 1. 安装

```bash
npx skills add lalalalulu2/uni-slides
```

<details>
<summary>或者克隆仓库手动安装（可指定 Antigravity / Claude Code / Codex）</summary>

```bash
git clone https://github.com/lalalalulu2/uni-slides.git
cd uni-slides
./scripts/install_skill.sh antigravity        # 安装到 Antigravity (~/.gemini/config/skills/uni-slides)
./scripts/install_skill.sh antigravity --copy # 纯独立复制安装（~674 KB，可脱离仓库使用）
./scripts/install_skill.sh claude             # 安装到 Claude Code (~/.claude/skills/uni-slides)
./scripts/install_skill.sh all                # 同时安装到 Antigravity / Claude Code / Codex
```

</details>

### 2. 对 Agent 这样说（复制即用）

| 场景 | 示例指令 |
| --- | --- |
| 📄 **论文 → 答辩 PPT** | “把 `./thesis.pdf` 做成**浙江大学**的 **PPTX** 答辩演示文稿，保留核心实验图、数据表和公式，附每页讲稿和可能被问到的问题。” |
| 💻 **组会 / 课程汇报** | “把这份 Markdown 笔记做成**武汉大学**的 **HTML** 演示文稿，保留 LaTeX 公式，我要离线用浏览器放。” |
| 📐 **学术报告** | “基于这份实验记录做一份**清华大学**的 **LaTeX Beamer** 汇报，打包成能直接上传 Overleaf 的压缩包。” |
| 🏢 **工作汇报（内置模板）** | “把 `./q4_review.docx` 用内置的**城市蓝**模板做成 **PPTX** 季度汇报，主讲人张明远，基础架构部。” |
| 🏢 **工作汇报（自家模板）** | “把这份公司模板存为**星辰科技**的**年终总结**模板，以后我只报单位名就直接用它出 PPTX 和 HTML。” |
| 🔒 **学校模板只在内网** | 直接说校名即可。Agent 会请你把本校 `.pptx` 发它一次，之后永久缓存在本地。 |

### 3. 拿到成品

- **PPTX**：原生可编辑的 `.pptx`（不是整页截图），保留学校原母版、原生表格和每页演讲者备注
- **HTML**：离线单文件 `.html`（内联校徽、底图和 MathJax SVG 公式，断网可放映），外加可继续修改的 `.md`
- **LaTeX**：包含本校 `.sty` 与校徽资源的 `overleaf_bundle.zip`，拖进 Overleaf 即可编译
- **`build_report.json`**：记录用了哪个上游模板、审计结果，以及每种格式的模板真实度

---

## 🏫 我的学校支持吗？

已完整收录 **152 所高热度高校**（全部 39 所 985 + 76 所 211 + 国科大，以及 8 所港澳名校、16 所双一流非 211、12 所新型研究型/合办/工科强校）。所有公开链接由 GitHub Actions 定期自动验活：

| 输出格式 | 当前覆盖 | 说明 |
| --- | --- | --- |
| **PPTX / POTX** | **114 / 152 所（75.0%）** | **37/39 所 985（94.9%）** + 53/76 所 211 + 港澳 6/8 + 南科大/上科大/西湖/港科广/深大/杭电等 |
| **HTML (Marp)** | **115 / 152 所（75.7%）** | 含 **15 所**原生 Marp 主题，其余由真实 `.pptx` 的校徽、底图、校色派生 |
| **LaTeX (Beamer)** | **93 / 152 所（61.2%）** | **39/39 全部 985（100.0%）** + **7/8 港澳名校**，部分学校仅有配色/校徽包 |

> [!NOTE]
> **“真实模板”的程度**：有公开 `.pptx` 时，PPTX 直接复用原母版或原页面；HTML 只有部分学校是原生 Marp 主题，其余是从真实 `.pptx` 派生（版式为通用版式）；部分学校的 Beamer 只有配色和校徽包。每次构建的 `build_report.json` 都会用 `fidelity`（`native` / `derived` / `colors_only` / `generic`）如实标注，Agent 也会在交付时告诉你。

<details>
<summary><b>已支持的高校名单（摘要）</b></summary>

- **985 公开直拉 `.pptx`（37/39）**：清华 · 北大 · 人大 · 北航 · 北理 · 农大 · 北师大 · 中央民大 · 南开 · 天大 · 大工 · 东北大 · 吉大 · 哈工大 · 复旦 · 同济 · 上交 · 华东师大 · 南大 · 东南 · 浙大 · 中科大 · 厦大 · 山大 · 海大 · 武大 · 华科 · 湖大 · 中南 · 中山 · 华工 · 川大 · 重大 · 电子科大 · 西交 · 西工大 · 西农
- **港澳名校（8 所）**：香港大学 · 香港中文大学 · 香港科技大学 · 香港理工大学 · 香港城市大学 · 香港浸会大学 · 澳门大学 · 澳门科技大学
- **双一流与特色名校（28 所）**：南方科技大学 · 上海科技大学 · 西湖大学 · 港中深 · 港科广 · 深圳大学 · 西交利物浦 · 杭州电子科技大学 · 重庆邮电大学 · 浙江工业大学 · 广东工业大学 · 南京邮电大学 · 南京信息工程大学 · 宁波大学 · 华南农业大学 · 西南石油大学 · 成都理工大学 · 南京医科大学 · 天津工业大学 · 江苏大学 · 燕山大学 · 南京林业大学 · 湘潭大学 · 首都师范大学 等

</details>

👉 [**查看全部 152 所高校完整支持矩阵 (`docs/UNIVERSITIES.md`)**](./docs/UNIVERSITIES.md)

**没看到你的学校？** 一样能用：Agent 会先在 GitHub 公开仓库里检索；你也可以把本校官方 `.pptx` 或 `.sty` 发给 Agent 一次（`--save-org`），之后永久记住。

---

## 🏢 工作单位：7 套内置商务模板

手头没有本单位模板时，直接报风格名（或 `--org workplace --variant <风格>`）即可。模板按需从 [PresentationGO](https://www.presentationgo.com/) 官方地址下载缓存，不二次打包；全部是真人设计师制作的 16:9 原生 PowerPoint 母版，支持输出 **PPTX + 离线 HTML**。

| 风格 | 调用参数（任选其一） | 推荐场景 | 视觉特征 | 来源 |
| --- | --- | --- | --- | --- |
| **城市蓝天际线**（默认） | `--org workplace` / `--org 城市蓝` | 日常工作汇报、周月报、季度总结 | 实景商务区楼宇 + 纯白正文区 | [Blue Business District](https://www.presentationgo.com/presentation/blue-business-district-corporate-skyline-template/) |
| **现代玻璃幕墙** | `--org 玻璃幕墙` / `--variant glass_tower` | 大厂汇报、科技/研发项目评审 | 斜切玻璃幕墙 + 纯净白底 | [Corporate Glass Skyline](https://www.presentationgo.com/presentation/corporate-glass-skyline-presentation-template/) |
| **黑金天际线** | `--org 黑金天际线` / `--variant executive_gold` | 高管述职、年度总结、战略规划 | 纯白正文 + 黑金城市剪影 | [Executive Skyline](https://www.presentationgo.com/presentation/executive-skyline-presentation-template/) |
| **深蓝商务流线** | `--org 深蓝流线` / `--variant corporate_wave` | 部门汇报、解决方案 | 企业深蓝流线边饰 | [Blue Wave Corporate](https://www.presentationgo.com/presentation/blue-wave-corporate-powerpoint-template/) |
| **青灰几何商务** | `--org 青灰几何` / `--variant teal_modern` | 咨询复盘、产品方案、内部培训 | 青灰几何折角 + 现代排版 | [Teal Geometry](https://www.presentationgo.com/presentation/teal-geometry-presentation-template/) |
| **金融蓝金** | `--org 金融蓝金` / `--variant finance_navy` | 经营分析、财务汇报、商业计划 | 香槟金 + 金融深蓝波浪 | [Global Finance](https://www.presentationgo.com/presentation/global-finance-powerpoint-google-slides-template/) |
| **经典红灰商务** | `--org 经典红灰` / `--variant red_gray_biz` | 正式年度汇报、国企/机关评审 | 炭灰 + 正红侧栏 | [Modern Business 16:9](https://www.presentationgo.com/presentation/modern-business-template-powerpoint-google-slides/) |

> 有公司或部门专属模板时，发给 Agent 一次并加 `--save-org`（配合 `--variant` 可以一个单位存多套，如 `周报版` / `年终总结`），之后只报单位名即可复用。

---

<a id="faq"></a>
## ❓ 常见问题

<details>
<summary><b>下载模板很慢或失败怎么办？</b></summary>

下载进度会打印出来；传输停滞约 30 秒会自动中止并换备用方式。如果访问 GitHub 慢，可以设置前缀式镜像后重试（镜像失败时仍会回退原地址）：

```bash
export UNI_SLIDES_GH_PROXY="https://<你的 GitHub 镜像>/"
```

也可以手动下载模板文件，再让 Agent 用 `--template <文件> --save-org` 导入。

</details>

<details>
<summary><b>报告里写 <code>derived</code> / <code>colors_only</code> 是什么意思？</b></summary>

表示该格式没有可直接复用的真实模板：版式由 uni-slides 生成，只沿用了真实模板里的配色、校徽或背景图。PPTX 一般是 `native`（原模板直接复用）；想要原汁原味的 HTML 或 Beamer，可以把本校模板发给 Agent。

</details>

<details>
<summary><b>怎么确认每一页的实际效果？</b></summary>

Agent 交付前会自动逐页截图检查。你也可以自己运行（需要 LibreOffice）：

```bash
uv run <SKILL_DIR>/scripts/preview_deck.py ./output/deck.pptx --out ./output/preview
```

会生成每页 PNG 和一张总览图 `contact_sheet.png`。

</details>

<details>
<summary><b>我们学校的模板只在校园内网能下载？</b></summary>

直接报校名。Agent 不会编造模板，而是请你把本校 `.pptx` 发它一次；发完永久缓存到 `~/.cache/uni-slides/`（可用 `UNI_SLIDES_CACHE_DIR` 修改），以后只报校名就能出 PPTX 和 HTML。

</details>

<details>
<summary><b>怎么更新到最新版？</b></summary>

重新执行 `npx skills add lalalalulu2/uni-slides`；如果是克隆安装（软链接方式），在仓库目录 `git pull` 即可。已下载的模板缓存会保留。

</details>

---

<a id="architecture"></a>
## 🛠️ 进阶用法与技术原理

<details>
<summary><b>命令行直接调用（不通过 Agent 也能单跑脚本）</b></summary>

```bash
# 按安装位置设置 Skill 目录（下面以 Antigravity 为例）
SKILL_DIR=~/.gemini/config/skills/uni-slides

# 0. 从本地论文 PDF / Word (.docx) / Markdown 抽取章节、真图、表格、公式和参考文献
uv run $SKILL_DIR/scripts/extract_source.py ./my_thesis.pdf --out ./extracted_assets --draft-ir ./draft.ir.json

# 1. 指定任意高校 + 格式（自动缓存到 ~/.cache/uni-slides/；多风格高校可加 --variant，如复旦 campus_photo）
uv run $SKILL_DIR/scripts/build_deck.py \
  --ir $SKILL_DIR/examples/thesis_defense.ir.json \
  --org "复旦大学" --formats html,pptx,latex --out ./fdu_thesis_defense

# 2. 内置商务模板（也可 --org workplace --variant 城市蓝 / 玻璃幕墙 / 黑金天际线 / 深蓝流线 / 青灰几何 / 金融蓝金 / 经典红灰）
uv run $SKILL_DIR/scripts/build_deck.py \
  --ir $SKILL_DIR/examples/work_report.ir.json \
  --org "经典红灰" --formats pptx,html --out ./workplace_report

# 3. 导入自己单位 / 内网高校的 .pptx 并永久记住（以后只需 --org "星辰科技" --variant "年终总结"）
uv run $SKILL_DIR/scripts/build_deck.py \
  --ir $SKILL_DIR/examples/work_report.ir.json \
  --org "星辰科技" --template ./corp_annual.pptx --variant "年终总结" --save-org \
  --formats pptx,html --out ./corp_q4_report

# 4. 逐页截图检查效果（需要 LibreOffice）
uv run $SKILL_DIR/scripts/preview_deck.py ./fdu_thesis_defense/fdu_thesis_defense.pptx

# 5. 查看全部高校与职场预设索引 / 远程验活全部上游链接
uv run $SKILL_DIR/scripts/discover_template.py --list-catalog
uv run $SKILL_DIR/scripts/verify_catalog.py --check-remote
```

</details>

<details>
<summary><b>为什么收录 152 所高校 + 工作单位适配却只有 ~674 KB？（架构说明）</b></summary>

- **不打包任何二进制**：Skill 本体只有内嵌 PEP 723 依赖的 Python 脚本、IR 规范与 [`catalog.json`](./skills/uni-slides/templates/catalog.json) 地址索引，不含任何 `.pptx` / 图片 / `.sty`
- **按需下载缓存**：第一次用到某所学校时，才把它的模板下载到 `~/.cache/uni-slides/`；高校官网几百 MB 的 ZIP / RAR 大包用 HTTP Range 只取需要的文件
- **两种 PPTX 渲染引擎**：自动识别 `master_layouts`（填充原生母版占位符）与 `clone_slides`（原位克隆模板页面），都不改模板样式；HTML 可从真实 `.pptx` 派生 Marp 主题

更多细节见 [architecture.md](./skills/uni-slides/references/architecture.md)。

</details>

<details>
<summary><b>本地开发与运行测试</b></summary>

```bash
uv sync --extra dev
npm install
uv run pytest -v
uv run scripts/generate_universities_doc.py   # 修改 catalog.json 后同步 README 与支持矩阵中的数字
```

</details>

---

## 🤝 一起把全国高校模板补齐

如果这里还没有你的学校（或你有更好看的新版官方模板），欢迎一起共建：

- **不会改代码？** 填写 👉 [**提交高校真实模板 Issue 表单**](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml)，贴上官网直链或 GitHub 仓库即可
- **会提 PR？** 在 [`catalog.json`](./skills/uni-slides/templates/catalog.json) 里加 1 条 JSON 索引（无需上传二进制文件），GitHub Actions 会自动验活，详见 [CONTRIBUTING.md](./CONTRIBUTING.md)

如果这个项目帮你省下了熬夜调格式的时间，欢迎点一个 ⭐ **Star**！

---

## 🌐 社区认可与友情链接

本项目认可并支持 [**LINUX DO 社区**](https://linux.do/)（真诚、友善、团结、专业的开发者技术社区）的开源分享精神，感谢社区为开源项目提供交流与展示平台。欢迎各位佬友前往 [LINUX DO](https://linux.do/) 或本仓库 Issues 交流使用体验、提交本校模板与改进建议！

---

<sub>**版权与合规说明**：本仓库代码遵循 [MIT License](./LICENSE)。各高校官方校徽、校名标准字与专有视觉识别资产版权归属对应高校所有，高校开源模板遵循各自原仓库许可协议，仅限教学科研与非商业学术汇报使用；内置 7 套通用商务模板直接索引自 [PresentationGO](https://www.presentationgo.com/) 官方下载链接（不二次分发原文件），按其官方条款可免费用于个人、教育与商业演示（使用时请按 PresentationGO 条款保留来源署名或链接）。</sub>
