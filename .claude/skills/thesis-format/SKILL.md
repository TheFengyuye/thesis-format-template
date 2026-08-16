---
name: thesis-format
description: 把学校的论文格式要求文档转成带全套命名样式的 Word 模板。导入要求文档 → 提取每部分格式 → 生成可直接套用样式的 .docx 模板。
---

# 论文格式模板生成

用户写毕业论文时，学校只给一份格式要求文档（Word/PDF/文字），没有现成的格式模板。
本 skill 把「要求文档」转成一个**带全套命名样式的 Word 模板**：标题、正文、摘要、
参考文献等各类部分各自存成一个 Word 样式，写正文时选中文字、点一下样式名即可套用。

> 用户也可以直接用图形界面版（`gui.py` / `dist\论文格式工具.exe`）：导入要求文档后
> 由内置规则引擎自动提取规范（常见句式可覆盖），提取结果可在界面里修改确认。
> 本 skill 的优势在于：规则提取不到位的复杂/特殊条款，由 Claude 理解后精确提取。

## 工作流程

1. **读要求文档**：用 Read（或 pypdf / pandoc 工具）读取用户提供的格式要求文档全文。
   如果是 .docx，直接解包或 `pandoc -t markdown`；如果是 PDF，用 `pypdf`（已装）或
   Read 的 PDF 页读取。不要凭空编造格式。

2. **提取结构化格式**：逐条把要求整理成格式规范 JSON。这是本 skill 的核心——
   Claude 要负责把自然语言要求（如「正文：宋体小四，1.5 倍行距，首行缩进 2 字符」）
   准确地映射到下面的字段，并当场换算中文「字号名 → 磅值」（见字段说明）。
   JSON 存到 `schools/<学校名>.json`。

3. **生成模板**：用入口脚本：

   ```bash
   python run.py <学校名>           # 按名称生成
   python run.py --spec schools/xxx.json  # 或直接指定规范文件
   python make_template.py schools/xxx.json 输出.docx  # 底层引擎
   ```

4. **交代用法**：告诉用户打开生成的 .docx，Word「开始」选项卡的样式库里
   （或 Ctrl+Alt+Shift+S 样式窗格）会看到这些命名样式，选中文字点样式名即套用；
   标题会自动编号，并能进目录。

> 引擎会自动处理这些 Word 细节，无需你操心：
> - **样式命名**：所有样式用 ASCII styleId（Thesis1..N）+ 中文显示名，符合 OOXML 规范。
> - **精简预置格式**：生成后自动清空 python-docx 默认塞入的 160+ 预置样式、
>   latentStyles 和主题字体默认值，样式库里只留 Normal + 必需项 + 论文样式，
>   并清理悬空的 link 引用，避免 Word 报「无法读取内容」。

## format_spec.json 字段说明

顶层字段：

| 字段 | 说明 |
|---|---|
| `page` | 页面设置：`width_cm`/`height_cm`（默认 21/29.7 即 A4）、`margins_cm`(top/bottom/left/right) |
| `normal` | Normal 样式（全文兜底格式），字段同下 |
| `numbering` | 标题自动编号方案，见下 |
| `styles` | 样式数组，每条一种格式 |

`page` 字段支持：
`width_cm`/`height_cm`（A4 默认 21/29.7）、`margins_cm`(top/bottom/left/right)、
`gutter_cm`（装订线）、`header_cm`/`footer_cm`（页眉/页脚距）。

`styles` 数组每条（段落样式或字符样式）支持的字段：

| 字段 | 类型 | 说明 |
|---|---|---|
| `name` | str | 样式显示名，如「第X章标题」「正文」「参考文献」 |
| `type` | str | `"paragraph"`（默认）或 `"character"` |
| `based_on` | str | 继承的样式名，常为 `"Normal"` |
| `font` | str | 西文字体，如 `"Times New Roman"` |
| `east_asia_font` | str | 中文字体，如 `"宋体"` / `"黑体"` |
| `size` | str/num | 字号，支持磅值 `14` 或中文名 `"三号"` `"小四"` `"五号"` |
| `bold` / `italic` | bool | 加粗 / 斜体 |
| `align` | str | `left`/`center`/`right`/`justify`（两端对齐） |
| `line_spacing` | num/str | 行距倍数 `1.5`，或 `"20磅"`（固定值） |
| `space_before_pt` / `space_after_pt` | num | 段前/段后间距（磅） |
| `first_line_indent_chars` | num | 首行缩进字符数，`2` 即首行缩进 2 字符 |
| `first_line_indent_pt` | num | 首行缩进磅值（与上二选一） |
| `is_heading` | bool | 是否为标题（进目录/导航） |
| `outline_level` | int | 大纲级别 0~8，0=最高级（章） |
| `number_level` | int | 用编号时对应第几级（0=章、1=节、2=小节） |
| `superscript` / `subscript` | bool | 上标/下标（引文标注、化学式下标） |
| `tab_stops` | array | 制表位，如 `[{"pos_cm":7.5,"align":"center"}]`，用于公式居中+编号右对齐 |

`numbering` 字段：

```json
{ "style": "chapter", "depth": 3 }
```

`style` 取值：
- `"chapter"` → 编号「第一章 / 1.1 / 1.1.1」（中文「第一章」）
- `"decimal"` → 编号「1 / 1.1 / 1.1.1」
- `"decimal_dot"` → 编号「1. / 1.1 / 1.1.1」（带全角空格后缀）
- `"chinese"` → 编号「第一章 / 1.1 / 1.1.1」
- `"none"` → 不编号

**中文「字号名 → 磅值」换算表**（提取要求时务必用）：

| 字号名 | 磅值 | 字号名 | 磅值 |
|---|---|---|---|
| 初号 | 42 | 小四 | 12 |
| 小初 | 36 | 五号 | 10.5 |
| 一号 | 26 | 小五 | 9 |
| 小一 | 24 | 六号 | 7.5 |
| 二号 | 22 | 小六 | 6.5 |
| 小二 | 18 | 七号 | 5.5 |
| 三号 | 16 | 八号 | 5 |
| 小三 | 15 | | |
| 四号 | 14 | | |

> 字段里 `size` 可以直接写 `"三号"`、`"小四"` 等中文名，引擎会自动换算；但建议
> 同时保留中文名以方便校对。

## 常见要求的映射要点

- 「正文：宋体小四，1.5 倍行距，首行缩进 2 字符，两端对齐」→
  `{east_asia_font:"宋体", size:"小四", line_spacing:1.5, first_line_indent_chars:2, align:"justify"}`
- 「一级标题：黑体三号，居中，段前段后 12 磅」→ 加 `is_heading:true, outline_level:0`
- 「标题自动编号：第一章、1.1、1.1.1」→ `numbering.style:"chinese"`
- 「页边距：上 2.5cm 下 2.5cm 左 3cm 右 2.5cm」→ `page.margins_cm`
- 要求里有「摘要」「Abstract」「参考文献」「致谢」「图表标题」等独立部分，各自建一条样式。

## 参考

- 学校格式规范：`schools/` 目录（每个学校一个 JSON，新学校放进去即出现在菜单）
- 交互式入口：`run.py`（菜单选号 / 按名称 / --spec 自定义）
- 引擎：`make_template.py`
- 已有学校：中国计量大学、上海交通大学、通用模板
