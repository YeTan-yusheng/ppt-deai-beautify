# 原生 PPTX 落地手册

目标：输出 16:9、原生可编辑、无演讲备注、字体可商用的 `.pptx`。

## 1. 工具顺序

1. 优先使用当前环境已有的 PPTX 能力（PPTX skill、MCP 工具、python-pptx）。
2. 没有高层工具时，再用 python-pptx 写原生对象。
3. 不要用 HTML 幻灯片替代 PPTX。
4. 不要把页面渲染成图片再塞进 PPTX。

## 2. 16:9 画布

```python
from pptx import Presentation
from pptx.util import Emu

prs = Presentation()
prs.slide_width = Emu(12192000)   # 13.333 in
prs.slide_height = Emu(6858000)   # 7.5 in
```

已有 4:3 稿件：按 16:9 重新排布，不要改 `slide_width` 后拉伸内容。

## 3. 盘点现有稿件

编辑前先记录：

- 页数与尺寸
- 每页标题与正文
- 字体家族与东亚字体槽
- 文本颜色与填充色
- 圆角/阴影/渐变数量
- 图片、图表、表格数量
- 备注是否存在
- 占位符与版本标签

可直接用 `scripts/audit_deck.py` 生成盘点报告，再决定改哪些页。

## 4. 中文字体（关键坑）

python-pptx 的 `font.name` 只写西文槽；中文会回退到宋体。必须同时写 `a:latin` 和 `a:ea`。

```python
from lxml import etree
from pptx.oxml.ns import qn

def set_run_font(run, latin="Inter", ea="思源黑体"):
    run.font.name = latin
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:latin", latin), ("a:ea", ea)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)
```

同时设置段落默认字体（`a:defRPr`）和文本框内所有 run，避免漏网。

字体名必须与系统安装名一致：`思源黑体` / `Source Han Sans SC`、`思源宋体` / `Source Han Serif SC`、`MiSans`、`Inter`。

## 5. 备注禁令

- 新生成/重写的页面：不写备注，备注页必须为空。
- python-pptx 中访问 `slide.notes_slide` 会**创建**备注页；不要访问。
- 检查用 `slide.has_notes_slide`，不要用 `notes_slide` 探测。
- 原稿已有备注：默认保留，不新增、不删除。
- 交付前用 `audit_deck.py` 检查备注；新生成页有备注按 P0 处理。

## 6. 文本框与溢出

```python
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE

box = slide.shapes.add_textbox(Inches(0.6), Inches(0.5), Inches(8), Inches(1))
tf = box.text_frame
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.margin_left = 0
tf.margin_right = 0
tf.margin_top = 0
tf.margin_bottom = 0
```

- `MSO_AUTO_SIZE.NONE` 不让 PowerPoint 自动缩放，但要求你自己控制字数。
- 先按字号估算：中文行数 ≈ 字数 × 字号 ÷ 文本框宽度（pt）；超过文本框高度就删字/拆页。
- 标题框和正文框分开，不要一个框塞完。
- 中文行距 1.2–1.4；英文 1.1–1.3。

## 7. 形状与装饰

```python
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

shape = slide.shapes.add_shape(
    MSO_SHAPE.RECTANGLE, x, y, cx, cy
)
shape.fill.solid()
shape.fill.fore_color.rgb = RGBColor(0xF1, 0xF0, 0xEA)
shape.line.fill.background()
shape.shadow.inherit = False
```

- 用 `RECTANGLE`，不用 `ROUNDED_RECTANGLE`。
- `shape.shadow.inherit = False` 去掉继承阴影。
- 填充与描边二选一：填充了就不要再加边框。
- 不用 3D、发光、渐变；避免触发 PowerPoint 修复提示。
- 发丝线：`shape.line.width = Pt(0.75)`，颜色用中性灰。

## 7.5 背景设置与清理

模板和旧稿的 AI 感，很多来自背景：渐变、光斑、网格、玻璃拟态。

设置纯色背景：

```python
from lxml import etree
from pptx.oxml.ns import qn

def set_solid_bg(slide, hex_color):
    cSld = slide._element.find(qn("p:cSld"))
    for old in cSld.findall(qn("p:bg")):
        cSld.remove(old)
    bg = etree.Element(qn("p:bg"))
    bgPr = etree.SubElement(bg, qn("p:bgPr"))
    fill = etree.SubElement(bgPr, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"))
    clr.set("val", hex_color)
    etree.SubElement(bgPr, qn("a:effectLst"))
    cSld.insert(0, bg)
```

- 清理装饰层：删除无文字、面积 >25%、带渐变/透明/柔边/发光的形状。
- 不要用 `p:bg` 图片背景；全出血照片用 `p:pic` + 70–80% 遮罩。
- 母版/版式/主题有渐变时，逐页覆盖 `p:bg` 纯色，或改母版。
- 改完跑审计，确认 `背景闸门: 通过`。

## 8. 原生图表

```python
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

data = CategoryChartData()
data.categories = ["Q1", "Q2", "Q3"]
data.add_series("营收", (120, 150, 138))
gf = slide.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, data
)
chart = gf.chart
chart.font.size = Pt(14)
chart.font.name = "Inter"
```

- 图表标题写结论；在文本框里写，不依赖图表自带标题样式。
- 一个强调系列：其余系列灰化。
- 去掉 3D、阴影、渐变；饼图 ≤4 类。
- 数据标签字号 12–14pt；单位写进标题或轴标签。
- 底部文本框写来源、时间范围、样本量。

## 9. 原生表格

```python
gf = slide.shapes.add_table(rows=4, cols=3, left=x, top=y, width=cx, height=cy)
table = gf.table
cell = table.cell(0, 0)
cell.text = "指标"
```

- 表头 16–18pt 加粗；正文 14–16pt。
- 去掉粗黑网格；用发丝线分隔行。
- 左对齐文字、右对齐数字；单位写表头。
- 不要合并出复杂结构；复杂表格拆页。

## 10. 图片与遮罩

```python
pic = slide.shapes.add_picture(path, x, y, width=cx, height=cy)
```

- 先按目标比例裁切，再插入；不要拉伸。
- 全出血：图片铺满 13.333×7.5in。
- 文字压图：加 70–80% 黑色遮罩。python-pptx 不直接支持透明度，可写 XML：

```python
from lxml import etree
from pptx.oxml.ns import qn

overlay = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
overlay.fill.solid()
overlay.fill.fore_color.rgb = RGBColor(0, 0, 0)
overlay.line.fill.background()
srgb = overlay.fill.fore_color._xFill.find(qn("a:srgbClr"))
alpha = etree.SubElement(srgb, qn("a:alpha"))
alpha.set("val", "75000")  # 75%
```

- 图片要真实、清晰（≥1920×1080）、与内容直接相关。
- 同一 deck 统一裁切比例与色调。

## 11. 修改现有稿件

- 保留母版与版式；优先改 run 级文本，不要整框删除。
- 替换文本后重新检查字号、行数、溢出。
- 删除装饰形状前确认不是分隔线/背景。
- 不要把整页截图替换原页。
- 改完逐页跑审计；不要一次性全改完再检查。
- 模板改造：保留页面序列、网格、层级；替换字体、颜色、背景、素材；最终稿占位符清零；确认授权。

## 12. 渲染验收

有 LibreOffice 时：

```bash
soffice --headless --convert-to pdf --outdir render deck.pptx
pdftoppm -png -r 110 render/deck.pdf render/slide
```

Windows 常见路径：

```bash
"C:/Program Files/LibreOffice/program/soffice.exe" --headless --convert-to pdf --outdir render deck.pptx
```

没有 LibreOffice：

- 请用户在 PowerPoint 中导出 PDF/PNG；
- 或用系统自带预览工具逐页检查；
- 不能渲染时，明确告知用户“未做视觉渲染验收”，不要声称已检查。

检查项：溢出、碰撞、文字压图、对比度、页边距、字体回退、图表标签、备注是否为空。

## 13. 字体回退与交付

- 目标机器没装思源字体时，PowerPoint 会回退，版式可能变。
- 优先用目标环境已安装的可商用字体。
- OFL 字体可在 PowerPoint 中嵌入：文件 → 选项 → 保存 → 嵌入字体。
- 交付时附 PDF 预览，保证对方看到的是最终效果。
- 不随 deck 分发字体文件。

## 14. 常见错误

| 错误 | 后果 | 处理 |
|---|---|---|
| 只设 `font.name` | 中文回退宋体 | 同时写 `a:ea` |
| 访问 `slide.notes_slide` | 自动创建备注页 | 用 `has_notes_slide` |
| 4:3 直接拉宽 | 字体变形 | 重排版式 |
| 文本框自动缩放 | 字号不一致 | `MSO_AUTO_SIZE.NONE` + 控制字数 |
| 圆角 + 阴影 | 典型 AI 卡片 | 直角、无阴影、发丝线 |
| 渐变/图片/图案背景 | AI 感重 | 设纯色 `p:bg` |
| 光斑/玻璃拟态/透明层 | AI 感重 | 删除装饰层 |
| 模板母版自带渐变 | 全篇背景脏 | 母版清除或逐页覆盖 |
| 图表用图片 | 不可编辑 | 原生图表 |
| 文字转图片 | 不可编辑、不可检索 | 真文本框 |
| 主题色被母版覆盖 | 颜色不一致 | 关键文本写显式 RGB |
| 图表字体未设 | 默认字体突兀 | 设 `chart.font` |
| 动画过多 | 像模板演示 | 80% 页面无动画，只用淡入 |

## 15. 最小交付检查

- [ ] 16:9，13.333×7.5in
- [ ] 所有文本为真文本框
- [ ] 图表/表格为原生对象
- [ ] 中文字体槽已设置
- [ ] 字体在安全池内，≤2 家族
- [ ] 新页面备注为空
- [ ] 无占位符/版本标签
- [ ] 已渲染目检或明确告知未目检