# ppt-deai-beautify

面向 AI Agent 的 PPT 去 AI 味与美化技能：诊断并改造 `.pptx` 的版式、配色、字体、文案、背景与节奏，让成品更接近人类设计。

## 特性

- **9 种风格**：瑞士网格、咨询分析、杂志编辑、暖调极简、深色科技、品牌海报、学术答辩、数据叙事、东方雅致。
- **16:9 设计系统**：12 列网格、字号阶梯、可商用字体池、24 种页面原型。
- **背景闸门**：渐变、光斑、网格、玻璃拟态、透明/发光层直接不通过；默认纯色平背景。
- **零依赖审计**：Python 标准库直接解析 OOXML，无需 `pip install`。
- **模板改造**：1ppt、Canva 等模板只借结构，不借皮肤；内置模板体检模式。
- **只做 PPTX**：原生可编辑文本/图表/表格；不生成演讲备注。

## 安装

把 `ppt-deai-beautify/` 整个文件夹复制到：

- 项目级：`.qoder/skills/ppt-deai-beautify/`
- 用户级：`~/.qoder/skills/ppt-deai-beautify/`

然后 `/skills reload` 或重启会话，用 `/ppt-deai-beautify` 或直接描述任务触发。

## 使用

审计现有 PPT：

```bash
python ppt-deai-beautify/scripts/audit_deck.py deck.pptx --md audit.md --json audit.json
```

最终交付加严格备注检查：

```bash
python ppt-deai-beautify/scripts/audit_deck.py deck.pptx --strict-notes --md audit_final.md --json audit_final.json
```

模板体检（忽略占位符/文案类问题，只检查背景、字体、颜色、卡片、版式）：

```bash
python ppt-deai-beautify/scripts/audit_deck.py template.pptx --template --md template_check.md --json template_check.json
```

审计输出 P0/P1/P2、100 分制评分和背景闸门。P0 未清零、低于 80 分或背景闸门失败都不通过。

## 结构

```text
ppt-deai-beautify/
├── SKILL.md
├── references/
│   ├── ai-tells.md
│   ├── design-tokens.md
│   ├── style-archetypes.md
│   ├── layout-patterns.md
│   ├── copy-humanize.md
│   ├── pptx-playbook.md
│   ├── qa-checklist.md
│   └── template-library.md
├── scripts/
│   └── audit_deck.py
└── assets/
    └── palettes.json
```

## 背景规则

- 默认纯色平背景，背景色取风格色板的 `bg`。
- 禁止渐变、光斑/blob、波浪、网格、点阵、粒子、玻璃拟态、透明/发光层。
- 图片背景只允许真实照片 + 70–80% 遮罩；全出血照片作为内容，不设为 `p:bg`。
- 母版/版式/主题自带渐变时，必须清除或逐页覆盖纯色。

## 模板与授权

1ppt、Canva 等模板只作为结构与风格参考，不随本仓库分发模板、字体、图片。商用或二次分发前请确认原作者授权；Canva 素材许可在平台内，不要提取到其他工具。

## 说明

- 仅处理 `.pptx`，不处理 HTML 幻灯片。
- 不生成演讲备注；原稿已有备注默认保留。
- 字体池均为免费商用字体，不随仓库分发字体文件。