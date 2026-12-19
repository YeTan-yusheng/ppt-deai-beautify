# 质量闸门（三闸门）

## Gate A：自动审计（零依赖，最多 2 轮收敛）

```bash
# 日常诊断 / 复检（精简 stdout，省 token）
python <skill_dir>/scripts/audit_deck.py deck.pptx --strict-notes --compact

# 模板体检（忽略占位符与文案类问题）
python <skill_dir>/scripts/audit_deck.py template.pptx --template --compact

# 仅在用户需要完整交付报告时生成 Markdown
python <skill_dir>/scripts/audit_deck.py deck.pptx --strict-notes --compact --md audit_after.md
```

通过标准：**总分 ≥80**、**P0 = 0**、**背景闸门 = PASS**（退出码 `0`）。

## Gate B：单图缩略图拼图验收

```bash
# Windows 自动优先本机 PowerPoint COM，次选 LibreOffice；输出 1 张 Contact Sheet 拼图
python <skill_dir>/scripts/render_contact_sheet.py deck.pptx --cols 4
```

只读取 **1 张拼图** 即可全局复核：

- [ ] 无文字溢出文本框、无元素重叠/遮挡
- [ ] 标题位置全篇统一，页边距安全
- [ ] 文字压图有 70–80% 遮罩，对比充足
- [ ] 图片无拉伸变形，图表标签完整
- [ ] 字体未回退宋体，背景纯色无渐变/光斑/玻璃拟态
- [ ] 无法渲染时，明确告知“未做视觉渲染验收”

## Gate C：人味审读

- [ ] **只读标题**：按顺序读能构成完整论证，无“市场分析/下一步”类主题词。
- [ ] **AI 词扫描**：见 `copy-humanize.md`，答不出“谁/多少/何时”就改写或删。
- [ ] **收尾**：结尾有明确下一步、责任人或时间，不只写“谢谢”。

## 100 分评分表

| 维度 | 分值 | 核心要求 |
|---|---|---|
| 字体与排版 | 20 | 正文 ≥18pt；标题 32–44pt（≥2×）；≤2 家族；双字体槽 |
| 配色与背景 | 20 | 1 强调 + 中性；禁纯黑纯白/默认蓝；纯色 `p:bg`；文字色 ≤3 |
| 版式 | 20 | 12 列网格；单一焦点；留白 30–40%；卡片克制；无溢出 |
| 文案 | 20 | 结论式标题；一页一观点；具体数字；无 AI 词；≤150 汉字 |
| 节奏与真实感 | 10 | ≥3 种原型；低—高—低；真实图片/数据 |
| 一致性与可编辑 | 10 | 标题/页脚位置统一；原生对象；新页零备注 |

等级：**A** ≥85 / **B** 80–84（均需 P0=0 才可交付）/ **C** 70–79 / **D** <70。

## 交付清单

- [ ] `.pptx`（16:9，原生可编辑，新页零备注）
- [ ] Gate A 通过（`--strict-notes --compact` 退出码 0）
- [ ] Gate B 已抽检或已声明未渲染验收
- [ ] 简短变更说明（改了什么、为什么、剩余风险）
