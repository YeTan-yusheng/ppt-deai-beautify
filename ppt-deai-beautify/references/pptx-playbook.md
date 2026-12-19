# 原生 PPTX 构建速查（`scripts/deck_kit.py` v2）

构建 `.pptx` 时直接 `import deck_kit`，**不要盲猜 Y 轴坐标**、不要手写字体槽/背景样板代码、不要手搓装饰性 SVG 简笔画。仅依赖 `python-pptx`。

## 快速导入

```python
import sys
sys.path.insert(0, r"<skill_dir>/scripts")
import deck_kit as dk
from pptx.enum.chart import XL_CHART_TYPE

style = dk.load_style("consulting")   # 读取 assets/palettes.json
prs = dk.new_deck_16x9()              # 13.333 × 7.5 in
slide = dk.add_blank_slide(prs, bg_hex=style["colors"]["bg"])
body_y = dk.add_slide_header(
    slide, "华东贡献 62% 新增营收，但 Q3 放缓", style,
    eyebrow="01 / REGIONAL PERFORMANCE",
    section_tracker=["现状", "拆解", "策略", "路线图"], active_section=0,
)
```

## 1. 流式排版与测量原语（消灭上挤下空）

| 函数 / 类 | 用途 |
|---|---|
| `VStack(slide, left_in, width_in, start_y_in, gap_in, style)` | 垂直流式容器，自动累加高度；支持 `.add_eyebrow()` / `.add_text()` / `.add_rich_text()` / `.add_hairline()` / `.spacer()` |
| `split_columns(ratios, left_in=0.6, total_width_in=12.133, gap_in=0.35)` | 按比例返回 `[(col_left_in, col_width_in), ...]` |
| `grid_span_in(start_col, span)` / `grid_box(start_col, span, top_in, height_in)` | 12 列网格坐标换算 |
| `measure_text_lines(text, width_in, size_pt, line_spacing=1.25)` | 返回 `(lines, height_in, last_line_chars)`，估算 CJK/Latin 真实折行 |
| `optical_center_y(content_h, top_bound=1.5, bottom_bound=6.8, upper_ratio=0.42)` | 按 `42:58` 黄金视觉重心计算起始 `top_in` |
| `fit_pill(slide, text, left_in, top_in, style, size_pt=11.5)` | 宽度紧贴文本的直角徽章/标签（`role:meta`） |

## 2. 微观排版原语

- `add_eyebrow(slide, text, left, top, width, style, size_pt=11.5, tracking_pt=1.8)`：带 OOXML 字距 `spc` 的大写眉标（`role:eyebrow`）。
- `add_rich_text(slide, markup, ..., hanging_indent_in=0.0, role="body")`：单框内支持：
  - `**加粗锚定**` → `ink` 深色 Bold
  - `` `62.4%` `` → `JetBrains Mono` + `accent` 强调色 + `1.06×` 字号
  - `*辅助补充*` → `muted` 次要灰 Regular
  - `hanging_indent_in > 0` → 原生 `marL`/`indent` 悬挂缩进
- `add_text(...)` / `add_rect(...)` / `add_hairline(...)` / `add_image_masked(...)` / `add_source_footer(..., divider=False)`

## 3. 6 大咨询 / 编辑级原生复合组件

| 函数 | 用途 |
|---|---|
| `add_slide_header(slide, title, style, ..., variant="classic")` | 页眉变体：`"classic"`（细横线）/ `"minimal"`（无横线大留白）/ `"accent_bar"`（左侧 `3.5pt` 竖线） |
| `add_chart_clean(..., clean_axes=True)` | 净化的原生图表（淡网格线、去冗余轴线、1 强调系列） |
| `add_chart_refline(slide, x, y, length, label, style, vertical=False)` | 目标/均值虚线参考线 + 标签（`role:annotation`） |
| `add_chart_callout(slide, text, left_in, top_in, style, width_in=2.4)` | 图表拐点/峰值观点批注框（`role:annotation`） |
| `add_big_number_block(slide, value, label, style, left_in, top_in, width_in, delta, context_items)` | 英雄指标块（等宽大数字 + 差值徽章 + 归因说明） |
| `add_quadrant_matrix(slide, x_labels, y_labels, quadrants, style, left_in, top_in, highlight_idx=1)` | 2×2 战略象限矩阵（3 灰 1 浅底高亮） |
| `add_process_track(slide, steps, style, left_in, top_in, width_in, active_idx=None)` | 横向里程碑轨道（基线 + 节点圆点 + 动词标题 + 交付物） |
| `add_pull_quote(slide, quote, attribution, style, left_in, top_in, width_in)` | 左侧 `3pt` 强调色竖线引文块 |
| `add_table_clean(..., highlight_col=None)` | 发丝线表格（文字左对齐、数字右对齐、支持高亮推荐列） |
| `add_image_cover(slide, img_path, x, y, w, h, focus=(0.5,0.5), caption, style)` | Pillow `object-fit: cover` 焦点裁切插图（零拉伸变形）+ 精致图注 |
| `add_image_placeholder(slide, x, y, w, h, style, hint, ratio_label)` | 无真实图片时的克制留白占位槽（`surface` 底 + 裁切角标 + 比例与取图提示） |
| `add_photo_split(slide, title, body_markup, style, img_path=None, img_side="left", img_ratio=0.46, eyebrow, caption, img_hint)` | 统一浅色底图文分栏页（有图自动裁切，无图自动落占位槽） |
| `add_soft_section_slide(prs, number, title, subtitle, style, ..., variant="split")` | 章节页变体：`"split"`（左字右图）/ `"centered"`（居中大留白）/ `"bottom"`（上方横幅+底部序号标题） |

## 4. 关键纪律

- **底色统一**：浅色风格全稿保持统一浅纸底（仅用 `bg` / `surface` 柔和微差做层次），**禁止强行插黑底反转页或左黑右白对切**。
- **分章必有章节页**：凡使用 `section_tracker` 的分章 deck，**每一章开头先插 1 页 `add_soft_section_slide()`**（编号 `01/02/03…` + 章节主标题 + 1 句导语，无页眉线/面包屑），章节内正文页再显示 `section_tracker` 并高亮当前章。
- **语义角色**：`deck_kit` 自动写入 `cNvPr/@descr = "role:<name>"`；`audit_deck.py` 对 `eyebrow/caption/annotation/meta/footer/hero/chrome` 豁免正文 ≥18pt 检查。
- **备注禁令**：探测备注只用 `slide.has_notes_slide`，禁访问 `slide.notes_slide`。
- **单图验收**：落版后先跑 `audit_deck.py --strict-notes --compact`，再跑 `render_contact_sheet.py` 生成 1 张拼图目检。
