# `uni-slides` 社区首发推广文案（可直接复制使用）

本文档包含 3 套针对不同社区调性打磨好的发布文案，配图均可直接使用仓库内的真实渲染效果截图：
- `docs/assets/showcase_covers.png`（清北浙复交科 6 校封面同源对比）
- `docs/assets/showcase_more_schools.png`（武大/重大/人大/西工大/西农/中央民大封面）
- `docs/assets/showcase_v040_schools.png`（港大/港理工/港科广 + 合工大/华工目录 + 西交公式）
- `docs/assets/showcase_inner.png`（6 校 LaTeX 公式内页实测）

---

## 1. 知乎 / 掘金技术向长文

**推荐标题（任选其一）**：
- 《受够了 AI 做答辩 PPT 满屏紫色渐变？我开源了一个直套 152 所高校真实模板的 Agent Skill》
- 《告别 AI 味 PPT：报出学校名 + 格式，直接套用本校官方母版（PPTX / HTML / LaTeX 三格式，开源免费）》

**正文**：

每到毕业答辩、开题报告或者周组会，很多同学第一反应都是让 AI 帮忙做 PPT。

但用过的人大概都有同感：**普通 AI PPT 工具生成出来的东西，导师扫一眼就知道是 AI 做的**——满屏紫色渐变背景、圆角塑料卡片、毫无学术感的通用图标；最后还得自己去校网找学校官方模板，一页一页复制粘贴、重调字号和对齐，甚至还不如从零手写快。

为了彻底解决这个痛点，我开源了一个跨平台 AI Agent Skill —— **`uni-slides`**（兼容 **Claude Code / Antigravity / Codex / Cursor**）。

GitHub 仓库：https://github.com/lalalalulu2/uni-slides

### 它和普通 AI PPT 工具的核心区别

1. **绝不自造假模板，100% 复用高校真实母版**
   你只需要告诉 Agent「**学校名 + 输出格式 + 论文/报告文件**」，它会自动按需拉取该校官方或开源社区维护的真实 `.pptx` / Marp / Beamer 模板，保留原始校徽、校色、底图、页眉页脚与版式，只做严格的内容与版面填充。

2. **一次写稿，同时支持 PPTX / HTML / LaTeX 三种格式**
   - **PPTX**：原生可编辑 PowerPoint（绝非整页截图），保留学校母版、原生表格、矢量公式与每页答辩讲稿备注；
   - **HTML**：离线单文件 HTML，自带校徽底图与 MathJax 数学公式，没网也能浏览器全屏放映；
   - **LaTeX Beamer**：直接打包带 `.sty` 宏包与矢量校徽的 `overleaf_bundle.zip`，拖进 Overleaf 即可编译 PDF。

3. **论文 PDF / Word (.docx) / Markdown 直接喂给它**
   内置 `extract_source.py`，能够自动从你的本地论文 PDF、Word 毕业设计文档或 Markdown 笔记中提取章节结构、原生数据表格、`$$...$$` 数学公式、真实高清实验图片（自动过滤小图标与重复图）以及 `[1]` 参考文献，直接装配进本校母版——**拒绝 AI 编造假数据、假图表**。

4. **收录 152 所高校，但 Skill 本体只有 ~570 KB**
   很多人会担心：集成了 152 所高校的模板，装个 Skill 岂不是要下几个 GB？
   `uni-slides` 采用**零二进制只读索引 + 按需懒加载缓存**架构：Skill 仓库本身不打包任何 `.pptx` 二进制文件，只保存一份经 GitHub Actions 定期自动验活的 `catalog.json` 索引。你用到哪所学校，才按需下载缓存那一所到 `~/.cache/uni-slides/`；碰到官网几百 MB 的压缩包，还会用 HTTP 206 Range 只抽取里面那个 `.pptx`。

### 目前的高校覆盖与真实全量测试

目前目录已覆盖 **152 所高热度高校**（全部 39 所 985 + 76 所 211 + 国科大 + 8 所港澳名校 + 28 所高热度双一流/新型研究型高校）：
- **公开直拉 `.pptx`**：114 / 152 所（含 37/39 所 985，覆盖率 94.9%）
- **离线 HTML (Marp)**：115 / 152 所
- **LaTeX Beamer**：93 / 152 所（39/39 全部 985 覆盖）

为了让排出来的每一页都不翻车，我们在 `v0.4.0` 中对全部 **114 所公开 `.pptx` 高校**逐一跑了 12 页完整答辩大纲的自动化几何审计 + LibreOffice 渲染核验：
- **114 / 114 所**：0 崩溃、0 空白页、0 漏封面/目录/内容页；
- 自动规避各校模板五花八门的侧边校徽栏、右上角校徽、多母版坐标偏差与深色底图对比度问题，并内置 `audit_pptx()` 几何重叠/越界自动巡检。
- 对于少数仅在校内网提供模板的高校，Agent 也不会瞎编假模板，而是提示你把本校 `.pptx` 发它一次（`--save-school`），本地永久缓存后立刻同时解锁 PPTX + HTML。

*(此处插入 `showcase_covers.png`、`showcase_v040_schools.png` 和 `showcase_inner.png`)*

### 10 秒安装体验

确保本机装有 `uv` 后，一行命令安装：

```bash
npx skills add lalalalulu2/uni-slides
```

装完直接对 Claude Code / Antigravity / Cursor 说：

> “帮我把这份 `./thesis.pdf` 做成 **武汉大学** 的 **PPTX** 答辩演示文稿，12 页左右，附带每页答辩讲稿。”

如果还没收录你的学校，或者你有更好看的新版校庆模板，欢迎直接提 Issue / PR 一起补齐（只需在 `catalog.json` 里加一条公开链接，不用传大文件）：https://github.com/lalalalulu2/uni-slides

---

## 2. 小红书图文文案

**推荐标题**：
`做答辩PPT别再用AI画假模板了！直套152所高校官方母版🎓`

**配图顺序建议**：
1. 封面图：`docs/assets/showcase_covers.png`（清北浙复交科 6 校同框，一眼抓住注意力）
2. 图 2：`docs/assets/showcase_v040_schools.png`（港大/港理工/港科广 + 目录/公式页实拍）
3. 图 3：`docs/assets/showcase_more_schools.png`（武大/重大/人大/西工大/西农/中央民大）
4. 图 4：`docs/assets/showcase_inner.png`（数学公式 + 实验分析排版，展示无重叠细节）

**正文**：

写完论文还要通宵调 PPT 格式真的会崩溃 😭
之前试过不少 AI PPT 工具，做出来全是紫色渐变大卡片，塑料感拉满，导师一眼看穿是 AI 糊的，根本不敢拿上答辩台……

最近自己折腾并开源了一个 AI Agent 技能 **`uni-slides`**，专门解决“AI 味太重”的问题！

✨ 怎么用？超简单：
安装后直接跟你的 AI（Claude Code / Cursor / Antigravity / Codex）说一句话就行：
💬 “帮我把这份论文 PDF 做成 浙江大学 的 PPTX 答辩演示文稿，带每页答辩讲稿”

它就会：
1️⃣ 直接从你的 PDF / Word 里提取真实章节、实验图表、数据表格和公式（不胡编数据！）
2️⃣ 自动按需拉取你们学校真实官方/开源 PPT 模板（原版校徽、校色、母版一比一保留）
3️⃣ 一键生成原生可编辑的 `.pptx`，还能同时导出离线 `HTML` 和 `LaTeX Beamer`（Overleaf 压缩包）！

🏫 目前已经支持 **152 所高校**：
- 全部 985 / 211（37/39 所 985 公开直拉 PPTX，39/39 全部支持 Beamer！）
- 港澳名校 8 所（港大、港中文、港科大、港理工、城大、澳大等）
- 双一流和新型研究型名校（南科大、上科大、西湖、港科广、深大、杭电、重邮等）
- 就算你的学校模板只在内网，把 `.pptx` 发它一次就能本地永久记住！

最离谱的是整个工具本体才 **~570 KB**，用哪所学校才下哪所，完全不占硬盘，而且全流程开源免费，不绑任何会员～

项目已在 GitHub 开源，搜 **`lalalalulu2/uni-slides`** 就能免费用，顺手求个 Star ⭐ 祝大家开题/毕业答辩一遍过！

#毕业答辩PPT #论文答辩 #高校PPT模板 #研究生日常 #AI工具 #开源项目 #ClaudeCode #Cursor #学术汇报 #LaTeXBeamer

---

## 3. V2EX / Linux.do / 校园开源群短帖

**标题**：
`[开源] uni-slides：告别“AI 味”PPT，报出高校名直接套用 152 所高校真实模板的 Agent Skill（PPTX / HTML / LaTeX）`

**正文**：

做了一个面向大学生与科研人员的跨平台 AI Agent Skill（兼容 Claude Code / Antigravity / Codex / Cursor）：**`uni-slides`**。

GitHub：https://github.com/lalalalulu2/uni-slides

**解决什么痛点？**
让 AI 直接写 PPT 最大的问题是“AI 味太重”（满屏渐变卡片、假模板），根本没法直接拿去做毕业答辩或组会汇报。`uni-slides` 的核心理念是**绝不让 AI 自造模板**：直接按需拉取各高校官方/开源社区的真实 `.pptx` / Marp / Beamer 模板，只做原生母版填充、防重叠几何审计与内容装配。

**主要特性（`v0.4.0`）**：
- **152 所高校覆盖**：全量 985（37/39 公开直拉 PPTX，39/39 Beamer）+ 76 所 211 + 8 所港澳名校 + 28 所高热度双一流/新型研究型高校；
- **114 所公开 `.pptx` 全量压测**：实跑 12 页答辩大纲 + `audit_pptx()` 几何重叠/越界自动审计 + LibreOffice 渲染核验，114/114 零崩溃、零空白页；
- **PDF / Word / Markdown 源码直抽**：内置 `extract_source.py` 自动从论文提取真实高清图、表格、LaTeX 公式与参考文献，拒绝 AI 瞎编数据；
- **一稿三端输出**：原生可编辑 `.pptx`（带演讲备注）/ 离线单文件 `.html`（带 MathJax 公式）/ `overleaf_bundle.zip`（LaTeX Beamer）；
- **轻量无负担**：Skill 本体仅 ~570 KB（纯脚本 + `catalog.json` 索引，无任何二进制模板），首次用到某校才按需懒加载缓存到 `~/.cache/uni-slides/`，官网几百 MB 压缩包支持 HTTP 206 Range 单文件抽取；
- **内网模板支持**：内网门禁高校发一次 `.pptx` 给 Agent（`--save-school`），本地永久缓存，自动解锁 PPTX + HTML。

**一行安装**：
```bash
npx skills add lalalalulu2/uni-slides
```

欢迎试用拍砖，也欢迎通过 Issue 表单提交你母校的官方模板直链！
