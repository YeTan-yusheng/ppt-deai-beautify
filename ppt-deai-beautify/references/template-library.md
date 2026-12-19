# 模板库与模板改造

原则：**只借结构，不借皮肤**。保留页面序列、网格、层级和节奏；重做背景、字体、颜色、装饰与图片。模板不覆盖 12 条硬规则。

## 1. 来源与授权红线

- **1ppt**：版权归原作者，未明示商用授权；仅作参考，商用须确认授权。
- **Canva**：素材许可限 Canva 平台内，禁止提取素材到成品外。
- **Microsoft Create / Slidesgo / Pitch**：逐项确认免费商用与署名要求。
- **学校/公司自有模板**：优先使用，按品牌规范执行。
- 不随 skill 分发任何模板、字体或图片素材。

## 2. 模板类型 → `style_id` 映射

| 模板类型 | 首选 `style_id` | 备选 |
|---|---|---|
| 商务汇报 / 年终总结 / 咨询 | `consulting` | `data-story` |
| 答辩 / 开题 / 学术会议 | `academic` | `swiss-grid` |
| 简约 / 文艺 / 生活方式 | `warm-minimal` | `magazine` |
| 中国风 / 节日 / 文化 | `eastern-elegant` | `magazine` |
| 科技 / 产品发布 / 路演 | `dark-tech` | `swiss-grid` |
| 品牌 / 活动 / 营销 | `bold-poster` | `magazine` |
| 设计 / 作品集 / 评审 | `swiss-grid` | `bold-poster` |
| 培训 / 教育 / 内部 | `warm-minimal` | `academic` |
| 数据复盘 / 运营 | `data-story` | `consulting` |

## 3. 模板拆解 8 步

1. **盘点**：页数、尺寸、母版/版式、字体、背景、占位符、备注。
2. **体检**：`python <skill_dir>/scripts/audit_deck.py template.pptx --template --compact`（自动忽略占位符/文案问题，重点看 `BG_*`、字体、颜色、卡片）。
3. **留骨架**：保留封面/目录/章节/内容/数据/结尾的页面序列与网格。
4. **定风格**：按上表映射 1 个 `style_id`（读取 `assets/palettes.json`）。
5. **清背景**：逐页调 `deck_kit.set_solid_bg()` + `strip_bg_decor()`；删除渐变、光斑、网格、玻璃拟态与母版渐变。
6. **换字体**：全部替换为安全池字体，同时写 `a:latin` 和 `a:ea`。
7. **换素材**：删除库存微笑图与装饰图标；换真实照片、截图、原生图表。
8. **改文案 + 验收**：结论式标题、删 30–50% 字、占位符清零、新页零备注；跑 `audit_deck.py --strict-notes --compact` 与 Gate B 抽检。
