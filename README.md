# 论文格式模板工具 / Thesis Format Template

> **English** — Turn a university's thesis formatting requirements document into a
> ready-to-use Word template with a full set of named styles. Headings, body text,
> abstract, references, and every other section each become a Word style — select
> text and click a style name to apply the format, no manual font/spacing tweaking.
> See [Quick start](#快速开始) below for usage; the tool is dependency-light
> (`pip install python-docx`) and ships with three built-in format specs
> (中国计量大学, 上海交通大学, and a generic template).

把学校给的「论文格式要求文档」转成**带全套命名样式的 Word 模板**——标题、正文、摘要、
参考文献等各类部分各自存成一个 Word 样式，写完正文后选中文字、点样式名即可一键套用格式，
不用逐段手调字体字号行距。

## 它能解决什么

毕业论文学校只发一份格式要求文档（Word / PDF / 纯文字），没有现成格式模板。手动排版
容易漏、容易错，尤其自动编号（第1章 / 1.1 / 1.1.1）和「首行缩进 2 字符」这种 Word 特有
细节最折磨人。本工具把要求提取成结构化格式，一次性生成模板。

## 目录结构

```
├── run.py                 # 交互式入口：菜单选号 / 按名称 / --spec 自定义
├── make_template.py       # 生成引擎：格式规范 JSON → 带命名样式的 .docx
├── schools/               # 各学校格式规范（每个学校一个 JSON，放进去自动进菜单）
│   ├── 中国计量大学.json
│   ├── 上海交通大学.json
│   └── 通用模板.json
├── .claude/skills/thesis-format/SKILL.md   # Claude skill：读要求文档→提取→生成
└── README.md
```

## 快速开始

### 方式一：交互式命令（推荐）

```bash
python run.py                    # 列出学校菜单，选号生成
python run.py 中国计量大学        # 直接按名称生成
python run.py 上海交通大学 我的论文.docx  # 指定输出文件名
python run.py --spec schools/通用模板.json  # 用自定义规范
```

依赖：`pip install python-docx`

### 方式二：用 Claude skill

直接把学校的格式要求文档拖进对话，说一句：

> 帮我根据这份格式要求生成论文格式模板

Claude 会读取文档、提取各部分的格式，把规范写进 `schools/<学校名>.json` 并生成模板。

### 方式三：手动加学校

1. 复制 `schools/通用模板.json` 改名成 `<学校名>.json`，按学校要求改字段（字段说明见下）。
2. 运行 `python run.py <学校名>`。新学校会自动出现在菜单里。

## 生成后怎么用

打开生成的 `.docx`，在 Word「开始」选项卡的样式库（或 `Ctrl+Alt+Shift+S` 样式窗格）
会看到这些命名样式：

- **章标题 / 节标题 / 条标题** —— 自动编号「第一章 / 1.1 / 1.1.1」，且进目录
- **正文 / 摘要正文** —— 首行缩进 2 字符
- **图标题 / 表标题 / 表内文字 / 公式 / 引文标注 / 参考文献 / 致谢** 等

写正文时：选中段落 → 点对应样式名 → 格式即套用。标题编号自动递增，改标题后目录可
`引用 → 目录` 一键生成。

## 格式规范字段速查

```jsonc
{
  "page": {                          // 页面设置
    "width_cm": 21.0, "height_cm": 29.7,
    "margins_cm": { "top": 3.0, "bottom": 2.5, "left": 3.0, "right": 2.5 },
    "gutter_cm": 0.5,                // 装订线（可选）
    "header_cm": 2.5, "footer_cm": 3.0  // 页眉/页脚距（可选）
  },
  "normal": {                        // Normal 兜底样式
    "east_asia_font": "宋体", "font": "Times New Roman",
    "size": "小四", "line_spacing": 1.25
  },
  "numbering": { "style": "chapter", "depth": 3 },   // 第一章 / 1.1 / 1.1.1
  "styles": [                        // 每条一种格式
    {
      "name": "正文", "type": "paragraph", "based_on": "Normal",
      "east_asia_font": "宋体", "font": "Times New Roman", "size": "小四",
      "align": "justify", "line_spacing": 1.25, "first_line_indent_chars": 2
    },
    {
      "name": "章标题", "is_heading": true, "outline_level": 0, "number_level": 0,
      "east_asia_font": "黑体", "size": "三号",
      "align": "center", "space_before_pt": 6, "space_after_pt": 6
    }
  ]
}
```

### 字段说明

| 字段 | 说明 |
|---|---|
| `font` / `east_asia_font` | 西文 / 中文字体（中文走 `east_asia_font`） |
| `size` | 字号：磅值 `14` 或中文名 `"三号"` `"小四"` `"五号"` |
| `bold` / `italic` | 加粗 / 斜体 |
| `align` | `left` / `center` / `right` / `justify` |
| `line_spacing` | 行距倍数 `1.25`，或固定值 `"20磅"` |
| `space_before_pt` / `space_after_pt` | 段前 / 段后间距（磅） |
| `first_line_indent_chars` | 首行缩进字符数（`2` = 缩进 2 字符） |
| `is_heading` / `outline_level` | 是否标题 / 大纲级别（0=章、1=节…） |
| `number_level` | 自动编号层级（0=章、1=节、2=小节） |
| `superscript` / `subscript` | 上标 / 下标（引文标注、化学式下标） |
| `tab_stops` | 制表位数组，如 `[{"pos_cm":7.5,"align":"center"}]` |

`numbering.style`：
- `chapter`（第一章/1.1/1.1.1）· `decimal`（1/1.1/1.1.1）·
- `decimal_dot`（1. /1.1/1.1.1）· `chinese`（第一章/1.1/1.1.1）· `none`（不编号）

### 中文「字号名 → 磅值」

| 字号名 | 磅值 | 字号名 | 磅值 | 字号名 | 磅值 |
|---|---|---|---|---|---|
| 初号 | 42 | 三号 | 16 | 小五 | 9 |
| 小初 | 36 | 小三 | 15 | 六号 | 7.5 |
| 一号 | 26 | 四号 | 14 | 小六 | 6.5 |
| 小一 | 24 | 小四 | 12 | 七号 | 5.5 |
| 二号 | 22 | 五号 | 10.5 | 八号 | 5 |

## 引擎自动处理的 Word 细节

- **样式命名**：所有样式用 ASCII styleId + 中文显示名，符合 OOXML 规范。
- **精简预置格式**：生成后自动清空 python-docx 默认塞入的 160+ 预置样式、
  latentStyles 和主题字体默认值，样式库里只留 Normal + 必需项 + 论文样式。
- **清理悬空引用**：避免 Word 打开时报「无法读取内容」。

## 局限与后续可扩展

- 目前生成的是**样式模板**（.docx），不含封面、题名页、页眉页脚的实际内容占位；
  这些可在生成后用 Word 补，或后续扩展引擎加「封面/目录页」占位段落。
- 页眉页码的「前置部分罗马数字 / 正文阿拉伯数字」需要 Word 分节，属于版面操作，
  模板里暂不能预置成「点一下就用」。
- 暂未内置「依据已有 Word 批量套用」——若已有写完的正文，可用 Word 打开后整体
  应用样式，或后续加一个「批量替换样式」脚本。
