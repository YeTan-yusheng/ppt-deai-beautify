---
name: ppt-deai-beautify
description: PPT 去 AI 味与美化：诊断并改造 .pptx 的版式、配色、字体、文案、背景与节奏，使成品接近人类设计。内置 9 种风格、16:9 设计系统、24 种版式、deck_kit.py 构建库、纯色背景规则与零依赖审计脚本，并支持 1ppt/Canva 等模板改造（只借结构，不借皮肤）。用于生成或修改 PPT，以及用户提出“去 AI 化 / 去 AI 味 / 美化 / 太像 AI / 模板感 / 像人做的 / 用模板改”时。仅处理 PPTX，不生成演讲备注。
---

# PPT 去 AI 味与美化

把 AI 生成的 PPT 改造成“像人做的” PPT：先建系统、再做减法，用对比、留白、节奏与真实内容消除 AI 感。仅处理 `.pptx`，固定 16:9，零演讲备注，默认纯色平背景。

## 按需加载路由（省 token，严禁通读全部 references）

只读当前任务需要的文件（路径相对于本 `SKILL.md` 所在目录）：

| 任务模式 | 必读 | 仅在需要时读 |
|---|---|---|
| **从零生成** | `assets/palettes.json`（只取选定 `style_id`）、`references/layout-patterns.md`、`references/pptx-playbook.md` | 改文案读 `copy-humanize.md`；查细节读 `design-tokens.md` |
| **改造 / 纯去 AI** | 先跑 `audit_deck.py --compact`；**只按命中错误码查对应文档** | `pptx-playbook.md`、`ai-tells.md` |
| **模板改造** | `references/template-library.md` + `audit_deck.py --template --compact` | `assets/palettes.json`（目标风格） |
| **最终验收** | `references/qa-checklist.md`（仅三闸门与评分表） | — |

## 12 条硬规则

1. **16:9**：13.333 × 7.5 in；4:3 必须重排，禁拉伸。
2. **原生可编辑**：真文本框/图表/表格；禁文字转图、整页贴图。
3. **真实热门字体（防回退）**：优先使用本机真名 `Noto Serif SC`（思源宋体）、`Noto Sans SC`（思源黑体）、`STZhongsong`、`MiSans`、`YouSheBiaoTiHei` + 西文 `Georgia` / `Garamond` / `Bahnschrift` / `Segoe UI`（等宽 `Cascadia Mono` / `Consolas`）。**必须通过 `deck_kit.load_style()` 自动解析本机已安装字体**，禁盲写中文别名导致静默回退；每稿 ≤3 家族（等宽除外）。
4. **字号与角色层级**：正文 ≥18pt（硬下限）；内页标题 32–44pt（≥正文 2×）；眉标/标签 `role:eyebrow`/`meta` 11–12pt、图注/批注/表格 `role:caption`/`annotation` 12–16pt、来源/页脚 `role:footer` 10–12pt 均豁免正文下限。
5. **颜色与统一底色**：禁纯黑 `#000000` / 纯白 `#FFFFFF` 及 Office 默认蓝；1 强调色 + 中性色；全稿文字颜色 ≤4 种。**浅色风格全稿保持统一浅底（禁强行插黑底反转页或左黑右白对切）**，仅用 `bg` 与 `surface` 同色系柔和微差 + 留白 + 真实图片制造节奏；深色底仅在用户选择 `dark-tech` 时全稿统一使用。
6. **强调**：只用加粗或唯一强调色；禁逐句换色、渐变文字。
7. **一页一观点**：标题写结论（action title）；删到不能再删。
8. **卡片克制**：仅 2–4 个真正并列项使用；禁圆角+阴影同时出现；优先发丝线、留白、表格、双栏。
9. **零备注**：新生成/重写页备注必须为空，禁访问 `slide.notes_slide`（会创建备注页）；原稿已有备注保留。
10. **真实感、配图、章节页与反克隆**：≥4 种版式轮换；**凡分章 PPT（≥2 章或使用 `section_tracker`），每一章开头必须有 1 张独立章节页**（调用 `add_soft_section_slide()`，同色系浅底、无页眉横线、无面包屑）；`01/02/03` 垂直发丝线列表全稿最多用 1 次，其余并列内容改用 `add_columns_band()` / `add_photo_split()` / 表格；图片一律用 `add_image_cover()` 等比裁切（禁拉伸变形），无图时用 `add_image_placeholder()` 留白占位（禁通用 AI 插画或手搓 SVG 简笔画）。
11. **纯色背景**：显式设置每页 `p:bg` 为 `solidFill`；禁渐变/光斑/网格/点阵/玻璃拟态/透明/发光层；全出血照片作 `p:pic` + 70–80% 遮罩。
12. **模板只借结构**：保留页面序列/网格/层级；替换背景、字体、颜色、装饰与库存图；确认授权。

## 场景 → 风格与骨架变体（`style_id` 见 `assets/palettes.json`）

各风格已拉开色系距离（冷蓝 / 森林绿 / 暖宣纸 / 青瓷黛青 / 海报橙 / 深炭科技）。**同一会话或连续多份不同 PPT，严禁默认重复同一色系与同一骨架变体**：

| 场景 | 首选 `style_id`（色系） | 推荐骨架（页眉 / 章节页） | 备选 |
|---|---|---|---|
| 商业汇报 / 战略 / 复盘 | `consulting`（冷灰白 + 深海蓝） | `classic` / `bottom` | `swiss-grid` |
| 学术答辩 / 开题 / 会议 | `academic`（象牙白 + 学院蓝） | `classic` / `centered` | `consulting` |
| 数据复盘 / 运营 / 路演 | `data-story`（冰雾蓝 + 钴蓝） | `accent_bar` / `bottom` | `consulting` |
| 产品发布 / 技术分享 | `dark-tech`（深炭 + 青绿） | `minimal` / `bottom` | `swiss-grid` |
| 品牌 / 营销 / 活动 | `bold-poster`（暖白 + 电光橙） | `accent_bar` / `centered` | `swiss-grid` |
| 观点分享 / 人文 / 杂志故事 | `magazine`（暖宣纸 + 酒红） | `classic` / `split` | `warm-minimal` |
| 培训 / 分享 / 内部指南 | `warm-minimal`（浅雾绿 + 森林绿） | `minimal` / `centered` | `eastern-elegant` |
| 文化 / 教育 / 东方主题 | `eastern-elegant`（青瓷灰 + 黛青） | `minimal` / `split` | `magazine` |
| 设计评审 / 作品集 | `swiss-grid`（冷灰 + 克莱因蓝） | `accent_bar` / `bottom` | `bold-poster` |

## 最短工作流

1. **定场景与风格**：确认受众与页数，从上表选 1 个 `style_id`。
2. **盘点（已有稿件/模板）**：跑 `python <skill_dir>/scripts/audit_deck.py deck.pptx --compact`（模板加 `--template`）。仅记录问题，不要边看边改。
3. **批量构建 / 重构**：**直接 `import scripts/deck_kit.py`（v2 流式引擎）**，禁止盲猜 Y 坐标或手写装饰性 SVG 简笔画。优先用 `add_slide_header()`、`VStack`、`split_columns()`、`optical_center_y()`、`add_rich_text()` 及 6 大复合组件一次批量落版完。
4. **集中审计（最多 2 轮收敛）**：**禁止逐页跑审计**。全部页面写完后运行 1 次：
   ```bash
   python <skill_dir>/scripts/audit_deck.py deck_v2.pptx --strict-notes --compact
   ```
   仅修复命中的 P0/P1（及 `VERTICAL_IMBALANCE` 重心失衡），再复检 1 次确认通过（P0=0，总分 ≥80，背景闸门=PASS）。
5. **单图视觉验收（Gate B）**：运行 `python <skill_dir>/scripts/render_contact_sheet.py deck_v2.pptx`（Windows 自动优先本机 PowerPoint COM，次选 LibreOffice），生成 **1 张缩略图拼图** 即可复检全稿视觉重心、溢出、孤字与节奏；仅在无可用后端时声明“未做视觉渲染验收”。
6. **交付**：输出 `.pptx` + 简短变更说明。仅在用户需要完整报告时再加 `--md audit_after.md`（不必默认同时生成 `--md` 和 `--json`）。

## 资源索引

| 文件 | 用途 |
|---|---|
| `scripts/deck_kit.py` | v2 16:9 流式排版与复合组件库（测高、`VStack`、富文本、眉标、6 大复合组件） |
| `scripts/audit_deck.py` | 零依赖 OOXML 审计脚本（角色感知豁免、重心偏置检测、`--compact`/`--template`） |
| `scripts/render_contact_sheet.py` | Gate B 缩略图拼图渲染（Windows PowerPoint COM + LibreOffice） |
| `assets/palettes.json` | **唯一数据源**：9 套风格色板与字体配对 |
| `references/pptx-playbook.md` | `deck_kit.py` API 速查与关键坑 |
| `references/layout-patterns.md` | 24 种页面原型速查表 |
| `references/design-tokens.md` | 网格、间距、字号阶梯、色彩与排版刻度 |
| `references/style-archetypes.md` | 9 种风格气质、适用/禁忌与背景例外 |
| `references/ai-tells.md` | AI 感问题速查矩阵（按错误码/症状查阅） |
| `references/copy-humanize.md` | 文案去 AI 味公式、核心词表与改写示例 |
| `references/template-library.md` | 模板来源授权、映射与拆解 8 步 |
| `references/qa-checklist.md` | 三闸门流程、100 分评分表与交付清单 |
