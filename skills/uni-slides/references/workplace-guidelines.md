# Workplace & Enterprise Presentation Guidelines (Anti-AI-Slop)

Use these principles whenever `meta.scenario` is `work_report`, `project_review`, `product_pitch`, `training`, or any company / department / government agency deck.

## 1. Real Templates Only: Own Org `.pptx` OR 7 Built-in Commercial-Safe Presets

- **Never invent fake corporate templates.** Always use either the user's own organization `.pptx` OR one of the 7 real open-source commercial-safe workplace presets in `catalog.json`.
- **Option A — Company / Department's Own `.pptx` (BYOT, cached permanently on first upload)**:
  - Single default template: `--org "星辰科技" --template ./corp.pptx --save-org`
  - Multiple scenario templates for the SAME workplace: add `--variant <用途>` (e.g. `--variant 周报版`, `--variant 年终总结`, `--variant 对外方案`). Each variant is stored in an isolated cache slot and immediately unlocks offline HTML export too.
  - On subsequent runs, the user only needs to mention the organization name (and optional style name)—no re-uploading required.
- **Option B — 7 Built-in Human-Designed Corporate Presets (`--org workplace`, direct from [PresentationGO](https://www.presentationgo.com/), free for commercial use with attribution)**:
  - Use whenever the user doesn't have a company `.pptx` on hand (or asks for a clean generic business style). Can be invoked via `--org workplace --variant <style>` OR directly via `--org <style>` (e.g. `--org 城市蓝`, `--org 现代玻璃幕墙`, `--org 经典红灰`):
    - `skyline_blue` / `城市蓝` (default, Blue Business District Corporate Skyline) — daily work reports, weekly/monthly updates, quarterly reviews
    - `glass_tower` / `现代玻璃幕墙` (Corporate Glass Skyline) — big-tech, engineering & consulting reviews
    - `executive_gold` / `黑金天际线` (Executive Skyline) — executive briefings, annual reviews, strategy decks
    - `corporate_wave` / `深蓝商务流线` (Blue Wave Corporate) — department reports & enterprise proposals
    - `teal_modern` / `青灰几何商务` (Teal Geometry) — project retrospectives, consulting & internal training
    - `finance_navy` / `金融蓝金` (Global Finance) — financial analysis, management reports & business plans
    - `red_gray_biz` / `经典红灰商务` (Modern Business Widescreen) — formal annual reviews, board & SOE/gov-adjacent decks

## 2. Executive & Workplace Storytelling Rules

1. **Conclusion-First Titles (金字塔原则)**
   - Every content slide title states the takeaway or decision, not a vague topic label.
   - Bad: `Q4 业务数据情况`
   - Good: `Q4 核心履约时效缩短 24%，投诉率降至近三年最低`
2. **Hard Metrics Over Empty Buzzwords**
   - Ban hollow AI-corporate clichés: `全面赋能`, `深度融合`, `抓手闭环`, `降本增效显著提升` without numbers.
   - Replace with concrete figures, deltas, owners, and target dates (`P99 延迟 180ms → 62ms`, `人效 +31%`, `负责人：研发二组`, `DDL: 03-15`).
3. **One Layout Pattern Per Message**
   - `cards`: 3–4 headline KPIs or quarterly milestones with `metric` values.
   - `two_column`: Before vs After, Current Bottleneck vs Proposed Architecture, or Option A vs Option B.
   - `figure`: Real charts/screenshots extracted from the user's report/PRD (or clean quantitative data charts).
   - `table`: Structured KPI scorecard, resource budget, or risk & mitigation matrix (`风险 | 影响 | 应对措施 | 负责人`).
   - `timeline`: Quarterly roadmap or release milestones with concrete dates/periods.
4. **Appropriate Tone & Metadata**
   - Populate `meta.organization`, `meta.department`, `meta.author`, `meta.date` (and optional `meta.version`, `meta.confidentiality`). Never fill `meta.advisor` for workplace decks.
   - Closing slide uses clean workplace phrasing (`感谢聆听` / `欢迎交流与指正` or `Thank You` / `Q&A & Next Steps`)—never academic defense wording (`感谢各位老师聆听`).

## 3. Recommended Deck Blueprints

- **`work_report` (工作汇报 / 述职 · 8–12 slides)**: Cover → TOC → Core KPIs (`cards`) → Key Progress & Deliverables (`content`/`two_column`) → Data Trend (`figure`) → Scorecard (`table`) → Challenges & Mitigation (`two_column`) → Next-Quarter Roadmap (`timeline`) → Closing.
- **`project_review` (项目复盘 / 评审 · 8–12 slides)**: Cover → Goal vs Actual (`table`) → Architecture / Execution (`two_column`) → Root-Cause Analysis (`content`) → Action Items & Owners (`table`/`timeline`) → Closing.
- **`product_pitch` (产品 / 解决方案宣讲 · 8–12 slides)**: Cover → Customer Pain Points (`content`) → Solution Overview (`cards`) → Core Differentiators (`two_column`) → Benchmark / Case Study (`figure`/`table`) → Implementation Plan (`timeline`) → Closing.
- **`training` (内部培训 / 技术分享 · 10–15 slides)**: Cover → Agenda → Concepts & Architecture → Hands-On Walkthrough / Code (`two_column`) → Common Pitfalls (`cards`) → Takeaways & Q&A.
