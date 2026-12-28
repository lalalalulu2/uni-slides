<div align="center">

# 🎓 uni-slides

### 报出高校 / 工作单位名 + 格式，直接套用真实官方模板做 PPT —— 彻底告别“AI 味”

[![CI & Catalog Health](https://github.com/lalalalulu2/uni-slides/actions/workflows/ci.yml/badge.svg)](https://github.com/lalalalulu2/uni-slides/actions/workflows/ci.yml)
[![985 Coverage](https://img.shields.io/badge/985%20覆盖-37%2F39%20(94.9%25)-660874.svg)](./docs/UNIVERSITIES.md)
[![Public Templates](https://img.shields.io/badge/公开直用-114%20高校%20%2B%207%20套商务模板-00693E.svg)](./docs/UNIVERSITIES.md)
[![114-School Audited](https://img.shields.io/badge/114%20校压测-0%20崩溃%20·%20自动防重叠-0A7E8C.svg)](#audit-quality)
[![Formats](https://img.shields.io/badge/格式-PPTX%20%C2%B7%20HTML%20%C2%B7%20LaTeX-1B4F9C.svg)](#quickstart)
[![Skill Size](https://img.shields.io/badge/Skill%20体积-~674%20KB-E67E22.svg)](#architecture)
[![LINUX DO](https://img.shields.io/badge/LINUX%20DO-社区认可-1E88E5.svg)](https://linux.do/)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

兼容 **Claude Code · Antigravity · Codex · Cursor** 的开源跨平台 AI Agent Skill

[**✨ 看真实效果**](#showcase) · [**🚀 10 秒上手**](#quickstart) · [**🏫 查我的学校（152 所）**](./docs/UNIVERSITIES.md) · [**🤝 提交本校模板**](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml)

</div>

---

> **用 AI 做答辩 / 组会 PPT，最尴尬的是什么？**
> 满屏紫色渐变、圆角假卡片、塑料图标——**导师扫一眼就知道是 AI 生成的**；回头还得自己去校网找模板，一页一页复制粘贴调字号。
>
> **`uni-slides` 只做一件事**：你只需要告诉 Agent **学校名 + 目标格式（PPTX / HTML / LaTeX）+ 内容**，它直接拉取并**原汁原味套用你们学校现成的真实模板**——绝不自造假模板，做出来就像自己熬夜排的一样。

```bash
# 一行命令安装（兼容 Claude Code / Antigravity / Codex / Cursor）
npx skills add lalalalulu2/uni-slides
```

装完直接对你的 Agent 说：
> **“帮我把这份论文大纲做成 武汉大学 的 PPTX 答辩演示文稿。”**

---

<a id="showcase"></a>
## ✨ 真实效果：同一份大纲，直接套用各校真实模板

零 AI 编造版式、零魔改母版——校徽、校色、底图、导航栏 100% 来自各高校官网或开源社区的真实模板：

**清华 / 北大 / 浙大 / 复旦 / 上交 / 中科大**（同一份毕业论文答辩大纲一键直出封面）：

![清华、北大、浙大、复旦、上交、中科大真实模板封面效果](./docs/assets/showcase_covers.png)

**武大 / 重大 / 人大 / 西工大 / 西农 / 中央民大**（更多 985 高校官方/开源模板真实封面）：

![武大、重大、人大、西工大、西农、中央民大真实模板封面效果](./docs/assets/showcase_more_schools.png)

**港澳名校 + 双一流 / 985 多版式实战**（港大、港理工、港科广真实封面 + 合工大/华工原生目录 + 西交母版公式页）：

![港大、港理工、港科广封面与合工大、华工目录、西交公式真实效果](./docs/assets/showcase_v040_schools.png)

**公式、实验表格与双栏内页效果**（自动避让校徽装饰、零重叠、附演讲稿备注）：

![6 所核心高校真实模板公式与内页效果](./docs/assets/showcase_inner.png)

**工作单位开箱即用：7 套内置真人设计师 16:9 商务 `.potx` 模板**（直连 [PresentationGO](https://www.presentationgo.com/) 按需拉取、免费可商用、零 AI 味渐变球、7/7 零几何警告）：

![7 套内置真人设计师商务模板真实渲染效果](./docs/assets/showcase_workplace.png)

<a id="audit-quality"></a>
> **🔬 114 所公开 `.pptx` 全量真实压测背书（`v0.4.0`）**：
> 我们用同一份 12 页毕业论文答辩大纲，对目录内全部 **114 所公开 `.pptx` 高校**逐一执行了渲染与几何碰撞/越界巡检（`audit_pptx`）+ LibreOffice 视觉核验：**114/114 零崩溃、零空白页、零漏封面/目录/内页**（99/114 零几何警告纯净通过），并自动规避各校母版侧边校徽栏、右上角校徽、多母版坐标漂移与深色底图文字反白问题。

---

## 😤 和普通 AI PPT 工具比，差在哪？

| 对比维度 | 普通 AI 生成 PPT | `uni-slides` |
| --- | --- | --- |
| **视觉与母版** | AI 自己画的渐变卡片、通用图标，一眼“AI 味” | **直接套用本校真实 `.pptx` / Marp / Beamer 模板**，保留原校徽、底图与字体样式 |
| **论文直抽与真实性** | 喂 PDF/Word 常丢图丢表，甚至瞎编实验数字 | **内置 `extract_source.py` 一键抽取论文 PDF / `.docx` / `.md`** 中的真实高清实验图、原生表格、LaTeX 公式与参考文献 |
| **排版防重叠保证** | 换个模板就文字压校徽、越界裁切 | **114 所公开 `.pptx` 全量实测 + 内置几何重叠/越界自动巡检（`audit_pptx`）**，自动避让校徽与侧边栏 |
| **输出格式** | 往往只支持在线预览或收费导出 PPT | **一次写稿，自由输出 PPTX / HTML（离线单文件）/ LaTeX（Overleaf 压缩包）** |
| **Skill 体积** | 打包 100 所模板动辄几个 GB | **Skill 本体仅 ~674 KB**（只存地址索引），用哪所学校/单位才按需拉取或本地缓存哪所 |

---

<a id="quickstart"></a>
## 🚀 10 秒装上，立刻能用

> 前置环境：电脑已安装 [`uv`](https://docs.astral.sh/uv/)（生成 HTML 格式时需 Node.js / `npm`）。无需手动建虚拟环境或 `pip install`，任意目录开箱即用。

### 第 1 步：安装 Skill

```bash
npx skills add lalalalulu2/uni-slides
```

<details>
<summary>或者手动克隆安装（支持指定 Antigravity / Claude Code / Codex）</summary>

```bash
git clone https://github.com/lalalalulu2/uni-slides.git
cd uni-slides
./scripts/install_skill.sh antigravity        # 安装到 Antigravity (~/.gemini/config/skills/uni-slides)
./scripts/install_skill.sh antigravity --copy # 纯独立复制安装（~674 KB，可脱离仓库使用）
./scripts/install_skill.sh claude             # 安装到 Claude Code (~/.claude/skills/uni-slides)
./scripts/install_skill.sh all                # 同时安装到 Antigravity / Claude Code / Codex
```

</details>

### 第 2 步：直接这样对你的 Agent 说（复制即用）

- 📄 **论文 PDF / Word 毕业设计直出答辩 PPT（自动抽真图真表，绝不编造数据）**
  > “帮我把这份 `./thesis.pdf`（或 `./report.docx`）做成 **浙江大学** 的 **PPTX** 答辩演示文稿，保留原文核心实验图、数据表和公式，附带每页答辩讲稿和可能被问到的问题。”
- 💻 **组会 / 课程汇报（离线 `HTML`，带数学公式）**
  > “把这份 Markdown 笔记做成 **武汉大学** 的 **HTML** 演示文稿，保留所有 LaTeX 公式，方便我离线用浏览器直接放。”
- 📐 **学术研讨 / 顶会报告（`LaTeX Beamer`）**
  > “基于这份实验记录做一份 **清华大学** 的 **LaTeX Beamer** 汇报，打包成能直接上传 Overleaf 编译的压缩包。”
- 🏢 **工作单位 / 企业 / 政企部门汇报（开箱即用 7 套真人设计商务模板 + 支持上传单位模板永久记住）**
  - **手头没模板直接用内置 7 套**：> “帮我把这份 `./q4_review.docx` 用内置的 **城市蓝**（或 **现代玻璃幕墙 / 黑金天际线 / 深蓝流线 / 青灰几何 / 金融蓝金 / 经典红灰**）模板做成 **PPTX** 季度工作汇报，主讲人张明远，所属部门基础架构部。”
  - **用自己公司的真实模板**：> “把这份公司模板存为 **星辰科技** 的 **年终总结** 模板（同一单位支持按用途保存多套如 `周报版` / `年终总结` / `对外方案`），以后只需报单位名即可直接生成无 AI 味的 PPTX 与离线 HTML！”
- 🔒 **如果你的学校只在校园内网发模板**
  > 直接说校名即可，Agent 不会瞎造假模板，而是提示你把本校 `.pptx` 发它一次——发完自动永久缓存到本地，以后只报校名就能直接出 **PPTX + HTML** 两种格式！

### 第 3 步：拿到即用成品

- **PPTX**：原生可编辑 `.pptx`（非整页截图），完整保留学校原母版、原生表格与每页演讲者备注；
- **HTML**：离线单文件 `.html`（内联校徽底图与 MathJax SVG 公式，断网秒开）+ 可继续手动微调的 `.md`；
- **LaTeX**：自带本校 `.sty` 与矢量校徽资产的 `overleaf_bundle.zip`，拖进 Overleaf 即可编译 PDF。

---

## 🏫 我的学校支持吗？

已完整收录 **152 所高热度高校**（全国全部 **39 所 985 + 76 所 211 + 国科大**，以及 **8 所港澳顶尖名校 + 16 所高热度双一流非 211 + 12 所超人气新型研究型/合办/工科强校**），所有公开链接均由 GitHub Actions 定期自动验活：

| 输出格式 | 当前覆盖 | 亮点说明 |
| --- | --- | --- |
| **PPTX / POTX** | **114 / 152 所（75.0%）** | **37/39 所 985（94.9%）** + 53/76 所 211 + 港澳 6/8 + 南科大/上科大/西湖/港科广/深大/杭电等 |
| **HTML (Marp)** | **115 / 152 所（75.7%）** | 含 **15 所**原生 Marp 主题 + 自动提取真实 `.pptx` 校徽/底图/校色派生，0.6 秒离线编译 |
| **LaTeX (Beamer)** | **93 / 152 所（61.2%）** | **39/39 全部 985（100.0%）** + **7/8 港澳名校**，一键输出 Overleaf 压缩包 |

- **985 公开直拉 `.pptx`（37/39）**：清华 · 北大 · 人大 · 北航 · 北理 · 农大 · 北师大 · 中央民大 · 南开 · 天大 · 大工 · 东北大 · 吉大 · 哈工大 · 复旦 · 同济 · 上交 · 华东师大 · 南大 · 东南 · 浙大 · 中科大 · 厦大 · 山大 · 海大 · 武大 · 华科 · 湖大 · 中南 · 中山 · 华工 · 川大 · 重大 · 电子科大 · 西交 · 西工大 · 西农
- **港澳名校（8 所）**：香港大学 · 香港中文大学 · 香港科技大学 · 香港理工大学 · 香港城市大学 · 香港浸会大学 · 澳门大学 · 澳门科技大学
- **双一流与超人气特色名校（28 所）**：南方科技大学 · 上海科技大学 · 西湖大学 · 港中深 · 港科广 · 深圳大学 · 西交利物浦 · 杭州电子科技大学 · 重庆邮电大学 · 浙江工业大学 · 广东工业大学 · 南京邮电大学 · 南京信息工程大学 · 宁波大学 · 华南农业大学 · 西南石油大学 · 成都理工大学 · 南京医科大学 · 天津工业大学 · 江苏大学 · 燕山大学 · 南京林业大学 · 湘潭大学 · 首都师范大学 等

> **关于“真实模板”的程度**：PPTX 在有公开 `.pptx` 时直接复用原母版/原页面；HTML 只有部分学校是原生 Marp 主题，其余由真实 `.pptx` 的校徽、底图与校色派生（版式为通用版式）；部分学校的 Beamer 仅有配色/校徽包。每次构建的 `build_report.json` 都会用 `fidelity`（`native` / `derived` / `colors_only` / `generic`）如实标注。

👉 [**查看全部 152 所高校完整支持矩阵 (`docs/UNIVERSITIES.md`)**](./docs/UNIVERSITIES.md)

> **没看到你的学校（或其他本科院校 / 海外名校 / 少数内网门禁高校）？**
> 一样能用！除了会自动检索 GitHub 公开仓库外，你也可以直接把本校官方 `.pptx` 或 `.sty` 拖给 Agent 一次（`--save-school`），立刻永久记住你的学校。

---

## 🏢 工作单位内置 7 套真人设计师 16:9 商务模板（PresentationGO · 免费可商用）

手头暂时没有本单位 `.pptx` 模板的职场用户，直接报风格名或 `--org workplace --variant <风格>` 即可直接从 [PresentationGO](https://www.presentationgo.com/) 官方地址按需拉取缓存（不二次打包、Skill 体积零膨胀），**全部为真实人类设计师制作的 16:9 原生 PowerPoint `.potx` 母版，彻底告别 AI 渐变球/霓虹线框味**，支持一键输出 **PPTX + 离线 HTML**：

| 风格名称 | 调用参数（任选其一） | 推荐职场场景 | 视觉特征 | 真实来源 |
| --- | --- | --- | --- | --- |
| **城市蓝天际线**（默认） | `--org workplace` / `--org 城市蓝` | 日常工作汇报、周月报、季度总结 | 实景商务区楼宇 + 纯白高可读正文区 | [Blue Business District](https://www.presentationgo.com/presentation/blue-business-district-corporate-skyline-template/) |
| **现代玻璃幕墙** | `--org 玻璃幕墙` / `--variant glass_tower` | 大厂汇报、科技/研发项目评审 | 左侧斜切现代玻璃幕墙 + 右侧纯净白底 | [Corporate Glass Skyline](https://www.presentationgo.com/presentation/corporate-glass-skyline-presentation-template/) |
| **黑金天际线** | `--org 黑金天际线` / `--variant executive_gold` | 高管述职、年度总结、战略规划 | 纯白正文 + 典雅黑金城市剪影边饰 | [Executive Skyline](https://www.presentationgo.com/presentation/executive-skyline-presentation-template/) |
| **深蓝商务流线** | `--org 深蓝流线` / `--variant corporate_wave` | 部门汇报、解决方案、常规企业演示 | 经典企业深蓝流线边饰 + 纯净阅读区 | [Blue Wave Corporate](https://www.presentationgo.com/presentation/blue-wave-corporate-powerpoint-template/) |
| **青灰几何商务** | `--org 青灰几何` / `--variant teal_modern` | 咨询复盘、产品方案、内部培训分享 | 建筑感青灰几何折角 + 简洁现代排版 | [Teal Geometry](https://www.presentationgo.com/presentation/teal-geometry-presentation-template/) |
| **金融蓝金** | `--org 金融蓝金` / `--variant finance_navy` | 经营分析、财务汇报、投研/商业计划 | 香槟金与金融深蓝波浪 + 暖米白内页 | [Global Finance](https://www.presentationgo.com/presentation/global-finance-powerpoint-google-slides-template/) |
| **经典红灰商务** | `--org 经典红灰` / `--variant red_gray_biz` | 正式年度汇报、国企/机关/管理层评审 | 沉稳炭灰 + 经典正红侧栏，零多余装饰 | [Modern Business 16:9](https://www.presentationgo.com/presentation/modern-business-template-powerpoint-google-slides/) |

> 有公司/部门专属 `.pptx` 模板时，直接发给 Agent 一次并加上 `--save-org`（配合 `--variant` 支持一单位存多套），后续只报单位名即可永久复用本单位真实母版！

---

<a id="architecture"></a>
## 🛠️ 进阶用法与技术原理

<details>
<summary><b>命令行直接调用（不通过 Agent 也能单跑脚本）</b></summary>

```bash
# 0. 从本地论文 PDF / Word (.docx) / Markdown 自动抽取章节、真图、表格、公式和参考文献
uv run ~/.gemini/config/skills/uni-slides/scripts/extract_source.py \
  ./my_thesis.pdf --out ./extracted_assets --draft-ir ./draft.ir.json

# 1. 直接指定任意高校名 + 格式（自动按需缓存到 ~/.cache/uni-slides/；多风格高校可用 --variant 切换）
uv run ~/.gemini/config/skills/uni-slides/scripts/build_deck.py \
  --ir ~/.gemini/config/skills/uni-slides/examples/thesis_defense.ir.json \
  --school "复旦大学" \
  --formats html,pptx,latex \
  --out ./fdu_thesis_defense
# 可选切换同校其他风格（如复旦校园实景大图版）：追加 --variant campus_photo

# 2. 工作单位开箱即用内置 7 套真人设计师商务模板（无需自备模板，直接报风格名或 --org workplace --variant）
uv run ~/.gemini/config/skills/uni-slides/scripts/build_deck.py \
  --ir ~/.gemini/config/skills/uni-slides/examples/work_report.ir.json \
  --org "经典红灰" \
  --formats pptx,html \
  --out ./workplace_red_gray_report
# 也支持 --org workplace --variant 城市蓝 / 玻璃幕墙 / 黑金天际线 / 深蓝流线 / 青灰几何 / 金融蓝金 / 经典红灰

# 3. 工作单位 / 企业 / 内网高校：导入一次真实 .pptx 并永久记住（支持同一单位按 --variant 存多套用途模板，同时自动解锁 PPTX + HTML）
uv run ~/.gemini/config/skills/uni-slides/scripts/build_deck.py \
  --ir ~/.gemini/config/skills/uni-slides/examples/work_report.ir.json \
  --org "星辰科技" \
  --template ./corp_annual.pptx \
  --variant "年终总结" \
  --save-org \
  --formats pptx,html \
  --out ./corp_q4_report
# 以后只需报单位名 + 可选风格即可直接复用，无需再次上传模板：
# --org "星辰科技" --variant "年终总结"

# 4. 查看全部 152 所高校 + 职场预设索引 / 远程验活全部上游链接
uv run ~/.gemini/config/skills/uni-slides/scripts/discover_template.py --list-catalog
uv run ~/.gemini/config/skills/uni-slides/scripts/verify_catalog.py --check-remote
```

</details>

<details>
<summary><b>为什么收录 152 所高校 + 工作单位适配却只有 ~674 KB？（架构说明）</b></summary>

- **零二进制只读 Skill**：Skill 本体仅包含内嵌 PEP 723 依赖的 Python 脚本、IR 规范与 [`catalog.json`](./skills/uni-slides/templates/catalog.json) 地址索引，不打包任何 `.pptx` / 图片 / `.sty`；
- **按需懒加载缓存**：首次指定某所高校时，才把该校单个模板拉取到 `~/.cache/uni-slides/`（支持 `UNI_SLIDES_CACHE_DIR` 自定义），对高校官网几百 MB 的 ZIP / RAR 大包自动采用 **HTTP 206 Range 单文件提取**，无需整包下载；
- **双引擎零魔改渲染**：自动识别 `master_layouts`（原生母版占位符填充）与 `clone_slides`（OOXML 原位整页克隆），并可从真实 `.pptx` 自动提取校徽、封面底图与校色派生离线 Marp HTML 主题。

</details>

<details>
<summary><b>本地开发与运行测试</b></summary>

```bash
uv sync --extra dev
npm install
uv run pytest -v
```

</details>

---

## 🤝 一起把全国高校模板补齐

如果这里还没有你的学校（或你有更好看的新版校庆/官方模板），欢迎花 30 秒一起共建：

- **不会改代码？** 直接填写 👉 [**提交高校真实模板 Issue 表单**](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml)（贴上官网直链或 GitHub 仓库即可）；
- **会提 PR？** 只需在 [`catalog.json`](./skills/uni-slides/templates/catalog.json) 中加 1 条 JSON 索引（无需上传任何二进制文件），GitHub Actions 会自动验活，详见 [CONTRIBUTING.md](./CONTRIBUTING.md)。

如果这个项目帮你的答辩/汇报省下了几个小时熬夜调格式的时间，欢迎顺手点一个 ⭐ **Star**！

---

## 🌐 社区认可与友情链接

本项目认可并支持 [**LINUX DO 社区**](https://linux.do/)（真诚、友善、团结、专业的开发者技术社区）的开源分享精神，感谢社区为开源项目提供交流与展示平台。欢迎各位佬友前往 [LINUX DO](https://linux.do/) 或本仓库 Issues 交流使用体验、提交本校模板与改进建议！

---

<sub>**版权与合规说明**：本仓库代码遵循 [MIT License](./LICENSE)。各高校官方校徽、校名标准字与专有视觉识别资产版权归属对应高校所有，高校开源模板遵循各自原仓库许可协议，仅限教学科研与非商业学术汇报使用；内置 7 套通用商务模板直接索引自 [PresentationGO](https://www.presentationgo.com/) 官方下载链接（不二次分发原文件），按其官方条款可免费用于个人、教育与商业演示（使用时请按 PresentationGO 条款保留来源署名或链接）。</sub>
