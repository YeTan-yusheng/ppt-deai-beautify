# 原生 PPTX 构建速查（`scripts/deck_kit.py`）

构建 `.pptx` 时直接 `import deck_kit`，避免每次手写字体槽、纯色背景、网格与图表 XML 样板代码。仅依赖 `python-pptx`。

## 快速导入

```python
import sys
sys.path.insert(0, r"<skill_dir>/scripts")
import deck_kit as dk
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN

style = dk.load_style("consulting")   # 读取 assets/palettes.json
prs = dk.new_deck_16x9()              # 13.333 × 7.5 in
slide = dk.add_blank_slide(prs, bg_hex=style["colors"]["bg"])
```

## API 速查

| 函数 | 用途与关键参数 |
|---|---|
| `load_style(style_id)` | 从 `assets/palettes.json` 读取 `colors` / `fonts`（支持 `id` 或中文名） |
| `new_deck_16x9()` | 创建 16:9 空白演示文稿 |
| `add_blank_slide(prs, bg_hex=None)` | 新增空白页并显式设置纯色 `p:bg` |
| `grid_box(start_col, span, top_in, height_in)` | 12 列网格坐标换算（1-based），返回 `(left, top, width, height)` |
| `set_solid_bg(slide, hex_color)` | 覆盖纯色 `solidFill` 背景并清空 `effectLst` |
| `strip_bg_decor(slide, min_area_ratio=0.25)` | 删除面积 >25% 且含渐变/透明/发光/柔边/图案的无文字装饰形状 |
| `set_run_font(run, latin, ea, size_pt, color_hex, bold)` | 同时写 `a:latin` 和 `a:ea`（防中文回退宋体） |
| `add_text(slide, text, left, top, width, height, size_pt=20, color_hex=..., latin=..., ea=..., bold=False, align=PP_ALIGN.LEFT, line_spacing=1.25)` | 原生文本框；关闭 `auto_size`、清默认边距、开 `word_wrap` |
| `add_rect(slide, left, top, width, height, fill_hex=None, line_hex=None, line_pt=0.75)` | 直角无阴影矩形；填充与描边二选一 |
| `add_hairline(slide, left, top, length, color_hex=..., width_pt=0.75, vertical=False)` | 水平或垂直发丝线 |
| `add_image_masked(slide, img_path, left=0, top=0, width=SLIDE_W, height=SLIDE_H, mask_hex="#111111", mask_alpha=0.75)` | `p:pic` 真实照片 + 75% 纯色遮罩（用于 P14） |
| `add_table_clean(slide, headers, rows, left, top, width, height, style=style, header_pt=16, body_pt=15, col_ratios=None)` | 无粗黑网格发丝线表；文字左对齐、数字右对齐 |
| `add_chart_clean(slide, categories, series, left, top, width, height, style=style, chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED, accent_index=0, font_pt=13)` | 原生平面图表；仅 `accent_index` 系列上强调色 |
| `add_source_footer(slide, text, style, page_no=None)` | 统一底部 11pt 来源行 + 可选页码 |

## 关键坑与性能纪律

- **中文字体槽**：只设 `font.name` 中文会回退宋体，务必用 `deck_kit` 同时写 `a:ea`。
- **备注禁令**：探测备注只用 `slide.has_notes_slide`，**禁访问 `slide.notes_slide`**（会创建空白备注页）。
- **批量构建、集中审计**：全部页面落版完再跑 1 次 `audit_deck.py --strict-notes --compact`；**不要逐页跑审计**。
- **渲染抽检**：有 LibreOffice 时用 `soffice --headless --convert-to pdf` + `pdftoppm -png -r 100` 转图，默认只抽检封面 + 图表/表格页 + 高密度页 + 报警页。
- **存量修改**：保留母版与可编辑结构，优先改 run 级文本；禁止文字转图或整页贴图。
