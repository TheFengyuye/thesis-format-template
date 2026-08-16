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
├── gui.py                 # 图形界面版（customtkinter，主入口）
├── md_editor.py           # 写作编辑：Markdown 解析/预览渲染/样式标记/导出 docx
├── extractor.py           # 规则提取引擎：要求文档文本 → 格式规范 JSON
├── run.py                 # 命令行入口：菜单选号 / 按名称 / --spec / --validate
├── make_template.py       # 生成引擎：格式规范 JSON → 带命名样式的 .docx
├── schools/               # 各学校格式规范（每个学校一个 JSON，放进去自动进菜单）
│   ├── 中国计量大学.json
│   ├── 上海交通大学.json
│   └── 通用模板.json
├── tests/                 # 冒烟测试（pytest）：引擎/提取器/编辑器/生成全链路
├── conftest.py            # pytest 根配置
├── requirements.txt       # 运行时依赖（python-docx + pypdf）
├── requirements-dev.txt   # 开发/打包依赖（pytest + customtkinter + Pillow）
├── build.bat / build_exe.py   # 打包成单文件 exe（PyInstaller，产物在 dist/）
├── make_icon.py           # 生成应用图标 assets/icon.ico
├── assets/                # 图标等静态资源
├── .claude/skills/thesis-format/SKILL.md   # Claude skill：读要求文档→提取→生成
└── README.md
```

## 快速开始

### 方式零：Windows 免安装版（exe，图形界面，推荐）

双击 `论文格式工具.exe`，左侧导航分五步：

1. **① 导入要求文件** —— 导入学校发的论文格式要求文档（`.docx / .pdf / .txt`）；
2. **② 规范确认** —— 自动提取出格式规范 JSON（字体、字号、行距、缩进、页边距、
   标题层级等），可直接在界面里修改确认，也可「保存为学校规范」留作以后用；
3. **③ 输出设置** —— 文件名与保存位置；
4. **④ 写作编辑** —— **直接在软件里写论文**：支持 Markdown 语法，分栏实时预览；
   **选中文字点上方样式按钮即套用格式**（格式刷，可多选段落批量套用，如选中几段
   参考文献再点「参考文献」）；写完后「导出 Word」即生成套用命名样式的 .docx；
5. **⑤ 生成结果** —— 显示样式清单，一键打开所在文件夹。

界面采用「纸·墨·竹」主题（米白纸底、墨色文字、竹绿强调，明暗主题可切换），
设计语言借鉴开源便签应用[花笺](https://github.com/Achilng/floral-notepaper)。

> 提取是**规则引擎尽力而为**：常见句式（「正文：宋体小四，1.5 倍行距，首行缩进
> 2 字符」）都能识别；写法特殊的条款请对照原文在 ② 里补一下。扫描件 PDF 请先
> 转成文字版。没有要求文件时，也可直接选「用内置学校」（中国计量大学、上海交通
> 大学、通用模板）一键生成。

- 三所学校已内置；想加自己的学校，在 **exe 同目录**建一个 `schools/` 文件夹，
  把 `<学校名>.json` 放进去即可（自动覆盖/扩充内置列表）。
- 界面右上角可切换深色/浅色主题。
- 自己构建 exe（需要 Python + PyInstaller）：双击 `build.bat`，产物在 `dist\论文格式工具.exe`。

### 方式一：命令行（推荐）

```bash
python run.py                    # 列出学校菜单，选号生成
python run.py 中国计量大学        # 直接按名称生成
python run.py 上海交通大学 我的论文.docx  # 指定输出文件名
python run.py --spec schools/通用模板.json  # 用自定义规范
python run.py --validate schools/xxx.json   # 只校验规范，不生成
```

依赖：`pip install -r requirements.txt`（python-docx + pypdf；图形界面版另需
`pip install customtkinter`）。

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
  "header": { "text": "××××大学学位论文", "style": "页眉", "align": "center" },  // 可选
  "footer": { "page_number": true, "style": "页码", "align": "center" },         // 可选
  "toc": { "title": "目  录", "levels": "1-3" },                                 // 可选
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

顶层可选字段：

| 字段 | 说明 |
|---|---|
| `header` | 页眉内容：`text` 页眉文字、`style` 字符样式名（如「页眉」）、`align` 对齐 |
| `footer` | 页脚内容：`page_number` 是否插入页码域、`text` 页码前的前缀文字、`style`、`align` |
| `toc` | 预置目录域：`title` 目录标题文字、`title_style` 标题样式名（缺省 Normal）、`levels` 大纲级别范围（默认 `"1-3"`）。生成后 Word 打开会自动更新域，也可右键目录段落手动「更新域」 |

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
  latentStyles、主题字体默认值和默认编号定义，样式库里只留 Normal + 必需项
  + 论文样式，编号只留被标题样式实际引用的那一组。
- **清理悬空引用**：样式裁剪时同步清理 basedOn / link / next 指向已删样式的
  引用，避免 Word 打开时报「无法读取内容」。
- **页眉 / 页脚 / 目录**：spec 里写 `header` / `footer` / `toc` 字段时，引擎自动
  写入页眉文字、居中页码域（PAGE 域）和 TOC 目录域，并置 `updateFields` 让
  Word 打开时自动更新域。

## 开发 / 测试

冒烟测试覆盖：全部内置学校规范生成后可重开、样式齐全、无悬空引用、编号
裁剪正确、行距/字号/缩进换算、同进程连续生成不冲突：

```bash
pip install -r requirements-dev.txt
python -m pytest tests/ -q
```

## 局限与后续可扩展

- 目前生成的是**样式模板**（.docx），不含封面、题名页的实际内容占位；
  这些可在生成后用 Word 补，或后续扩展引擎加「封面/目录页」占位段落。
- 页眉页码的「前置部分罗马数字 / 正文阿拉伯数字」需要 Word 分节，属于版面操作，
  模板里暂不能预置成「点一下就用」；简单的页眉文字 + 统一页码可由 `header` /
  `footer` 字段预置。
- 暂未内置「依据已有 Word 批量套用」——若已有写完的正文，可用 Word 打开后整体
  应用样式，或后续加一个「批量替换样式」脚本。
