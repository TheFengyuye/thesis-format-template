# -*- coding: utf-8 -*-
"""论文 Markdown 编辑器核心逻辑（纯逻辑层，GUI 无关，可测试）。

能力：
1. 样式标记：段落前一行 `<!-- 样式:章标题 -->` 标注该段套用的 Word 样式
   （即"格式刷"的内部表示），编辑时可见、导出时映射为 Word 命名样式；
2. Markdown 解析：标题 / 列表 / 引用 / 代码块 / 分割线 / 行内粗体斜体代码链接；
3. 预览渲染：把 Markdown + 样式标记渲染成带 tag 的 Tk Text 内容；
4. 导出 docx：按样式标记 + Markdown 结构生成套用命名样式的 Word 文档。

用法（GUI 里）：
    md_editor.refresh_preview(preview_widget, text, spec)
    md_editor.apply_style_to_paragraph(editor_widget, "章标题")
    md_editor.export_docx(md_text, spec, out_path)
"""

import re

from make_template import FONT_SIZE_MAP, prepare_document

# ---------------------------------------------------------------------------
# 样式标记：<!-- 样式:章标题 -->
# MULTILINE 保证 finditer 全文匹配时 ^ 锚定每一行行首
# ---------------------------------------------------------------------------
STYLE_MARK = re.compile(r"^\s*<!--\s*样式[:：]\s*([^->]+?)\s*-->\s*$", re.MULTILINE)

# 行内语法：**粗体** *斜体* `代码` [文字](链接)
INLINE_RE = re.compile(r"(\*\*.+?\*\*|\*[^*\n]+?\*|`[^`\n]+?`|\[[^\]\n]+?\]\([^)]+?\))")

HEADING_RE = re.compile(r"^(#{1,4})\s+(.*)$")
LIST_RE = re.compile(r"^[-*+]\s+(.*)$")
CODE_FENCE_RE = re.compile(r"^```")


def iter_blocks(md_text):
    """把 Markdown 文本逐行切块，产出 (kind, content)。

    kind ∈ mark / h1~h4 / para / quote / list / code / hr。
    """
    lines = md_text.split("\n")
    i, n = 0, len(lines)
    while i < n:
        line = lines[i].rstrip()
        s = line.strip()
        if not s:
            i += 1
            continue
        m = STYLE_MARK.match(s)
        if m:
            yield ("mark", m.group(1).strip())
            i += 1
            continue
        if s in ("---", "***", "___"):
            yield ("hr", "")
            i += 1
            continue
        hm = HEADING_RE.match(s)
        if hm:
            yield (f"h{len(hm.group(1))}", hm.group(2))
            i += 1
            continue
        if CODE_FENCE_RE.match(s):
            buf = []
            i += 1
            while i < n and not CODE_FENCE_RE.match(lines[i].strip()):
                buf.append(lines[i])
                i += 1
            i += 1
            yield ("code", "\n".join(buf))
            continue
        if s.startswith("> "):
            yield ("quote", s[2:])
            i += 1
            continue
        lm = LIST_RE.match(s)
        if lm:
            yield ("list", lm.group(1))
            i += 1
            continue
        yield ("para", s)
        i += 1


def split_inline(text):
    """把一行文本按行内语法切成 [(片段, 标记集合), ...]。"""
    parts = []
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            parts.append((text[pos:m.start()], set()))
        token = m.group(0)
        if token.startswith("**"):
            parts.append((token[2:-2], {"bold"}))
        elif token.startswith("*"):
            parts.append((token[1:-1], {"italic"}))
        elif token.startswith("`"):
            parts.append((token[1:-1], {"mono"}))
        else:  # [文字](链接)
            label = token[1:token.index("](")]
            parts.append((label, {"link"}))
        pos = m.end()
    if pos < len(text):
        parts.append((text[pos:], set()))
    return parts


# ---------------------------------------------------------------------------
# 样式 → 字号磅值
# ---------------------------------------------------------------------------
def size_pt(size):
    if isinstance(size, (int, float)):
        return float(size)
    if size in FONT_SIZE_MAP:
        return float(FONT_SIZE_MAP[size])
    try:
        return float(str(size).replace("pt", "").strip())
    except ValueError:
        return 13.0


def find_heading_styles(spec):
    """返回 Markdown 标题（#→章、##→节、###→条）对应的样式名列表。

    优先用带编号的标题链（number_level 0,1,2…，如 章标题/一级节标题/…）；
    没有编号链时退回 is_heading + outline_level 排序。
    """
    numbered = [s for s in spec.get("styles", []) if s.get("number_level") is not None]
    if numbered:
        numbered.sort(key=lambda s: s["number_level"])
        return [s["name"] for s in numbered]
    headings = [
        s for s in spec.get("styles", [])
        if s.get("is_heading") and s.get("outline_level") is not None
    ]
    headings.sort(key=lambda s: s["outline_level"])
    return [s["name"] for s in headings]


# ---------------------------------------------------------------------------
# 编辑器操作：给光标所在段落套用样式（格式刷）
# ---------------------------------------------------------------------------
def get_cursor_paragraph(widget):
    """返回 (行首, 行尾) 索引与当前行文本。"""
    idx = widget.index("insert")
    line_start = widget.index(f"{idx} linestart")
    line_end = widget.index(f"{idx} lineend")
    return line_start, line_end, widget.get(line_start, line_end)


def apply_style_to_paragraph(widget, style_name):
    """给选中行（或光标所在段）套用样式：每行前插入/替换样式标记行。

    有选区 → 批量套用（"格式刷"）；无选区 → 光标所在段落。
    """
    sel = widget.tag_ranges("sel")
    if sel:
        start, end = sel
        start_line = int(str(widget.index(start)).split(".")[0])
        end_line = int(str(widget.index(end)).split(".")[0])
        if widget.index(f"{end} linestart") == end or str(end).endswith(".0"):
            end_line = max(start_line, end_line - 1)
        for line_no in range(end_line, start_line - 1, -1):  # 倒序插入，避免行号错位
            _set_mark_at_line(widget, line_no, style_name)
    else:
        line_no = int(str(widget.index("insert")).split(".")[0])
        _set_mark_at_line(widget, line_no, style_name)


def _set_mark_at_line(widget, line_no, style_name):
    line_start = f"{line_no}.0"
    line_end = f"{line_no}.end"
    current = widget.get(line_start, line_end)
    mark = f"<!-- 样式:{style_name} -->"
    if STYLE_MARK.match(current.strip()):
        widget.delete(line_start, line_end)
        widget.insert(line_start, mark)
    else:
        widget.insert(line_start, mark + "\n")


def clear_paragraph_style(widget):
    """移除光标所在段落的样式标记（若有）。"""
    line_start, line_end, current = get_cursor_paragraph(widget)
    if STYLE_MARK.match(current.strip()):
        widget.delete(line_start, line_end)
        if widget.get(line_start + " linestart", line_start + " lineend").strip() == "":
            # 标记独占一行时连同换行一起删
            widget.delete(line_start, line_start + " lineend+1c")
        else:
            widget.delete(line_start, line_start + " lineend")


# ---------------------------------------------------------------------------
# 预览渲染：Markdown + 样式标记 → Tk Text tag
# ---------------------------------------------------------------------------
_PREVIEW_TAGS = None


def _ensure_preview_tags(widget, spec, colors=None):
    """配置预览用固定 tag（标题/引用/代码等）。

    预览控件是 tk.Text（非 CTkTextbox，后者禁止 tag 设字体）。
    colors 提供当前主题色（如 {"bamboo": ...}）；未提供的颜色继承控件前景。
    """
    bamboo = (colors or {}).get("bamboo", None)
    widget.tag_config("h1", font=("Microsoft YaHei", 20, "bold"))
    widget.tag_config("h2", font=("Microsoft YaHei", 17, "bold"))
    widget.tag_config("h3", font=("Microsoft YaHei", 15, "bold"))
    widget.tag_config("h4", font=("Microsoft YaHei", 14, "bold"))
    widget.tag_config("quote", lmargin1=24, lmargin2=24)
    widget.tag_config("list", lmargin1=16, lmargin2=28)
    if bamboo:
        widget.tag_config("code", font=("Consolas", 12), foreground=bamboo)
        widget.tag_config("style_mark", foreground=bamboo, font=("Microsoft YaHei", 10))
    else:
        widget.tag_config("code", font=("Consolas", 12))
        widget.tag_config("style_mark", font=("Microsoft YaHei", 10))
    widget.tag_config("hr", foreground="#8a8a80")
    widget.tag_config("bold", font=("Microsoft YaHei", 13, "bold"))
    widget.tag_config("italic", font=("Microsoft YaHei", 13, "italic"))
    widget.tag_config("mono", font=("Consolas", 12))
    widget.tag_config("body", font=("Microsoft YaHei", 13))
    # 每个样式一个动态 tag（格式刷效果：套了样式的段落按该样式字号/加粗/对齐渲染）
    for s in spec.get("styles", []):
        name = s.get("name")
        if not name or s.get("type") == "character":
            continue
        pts = size_pt(s.get("size", 13))
        f = ("Microsoft YaHei", int(pts), "bold" if s.get("bold") else "normal")
        widget.tag_config(f"st:{name}", font=f,
                          justify="center" if s.get("align") == "center" else "left")


def _insert_inline(widget, text, base_tag=None):
    tags = [base_tag] if base_tag else ["body"]
    for frag, marks in split_inline(text):
        t = list(tags)
        for m in ("bold", "italic", "mono"):
            if m in marks:
                t.append(m)
        widget.insert("end", frag + "\n" if False else frag, tuple(t))
    widget.insert("end", "\n")


def refresh_preview(widget, md_text, spec, colors=None):
    """把 Markdown 文本渲染进只读预览控件。colors 传当前主题色（如 {"bamboo": ...}）。"""
    widget.configure(state="normal")
    widget.delete("1.0", "end")
    _ensure_preview_tags(widget, spec, colors)
    pending_style = None  # 样式标记只作用于紧随其后的一个块
    for kind, content in iter_blocks(md_text):
        if kind == "mark":
            pending_style = content
            widget.insert("end", f"　样式：{content}\n", ("style_mark",))
            continue
        style = pending_style
        pending_style = None
        if kind.startswith("h"):
            widget.insert("end", content + "\n", (kind,))
        elif kind == "quote":
            widget.insert("end", content + "\n", ("quote",))
        elif kind == "list":
            widget.insert("end", "• " + content + "\n", ("list",))
        elif kind == "code":
            widget.insert("end", content + "\n", ("code",))
        elif kind == "hr":
            widget.insert("end", "─" * 40 + "\n", ("hr",))
        else:  # para
            tag = f"st:{style}" if style else None
            _insert_inline(widget, content, tag)
    widget.configure(state="disabled")


# ---------------------------------------------------------------------------
# 导出 docx：样式标记 + Markdown → 套用命名样式的 Word 文档
# ---------------------------------------------------------------------------
def export_docx(md_text, spec, out_path):
    """把 Markdown 正文按样式标记导出为带命名样式的 .docx。"""
    doc = prepare_document(spec)
    style_names = {s["name"] for s in spec.get("styles", [])}
    headings = find_heading_styles(spec)
    default_style = "正文" if "正文" in style_names else None

    pending_style = None  # 样式标记只作用于紧随其后的一个块
    for kind, content in iter_blocks(md_text):
        if kind == "mark":
            pending_style = content if content in style_names else None
            continue
        current_style = pending_style
        pending_style = None
        style_name = None
        prefix = ""
        if kind.startswith("h"):
            level = int(kind[1]) - 1
            style_name = headings[level] if level < len(headings) else None
        elif kind == "para":
            style_name = current_style or default_style
        elif kind == "list":
            style_name = current_style or default_style
            prefix = "• "
        elif kind == "quote":
            style_name = current_style or default_style
            prefix = "> "
        elif kind == "code":
            p = doc.add_paragraph()
            run = p.add_run(content)
            run.font.name = "Consolas"
            continue
        elif kind == "hr":
            doc.add_paragraph("─" * 30)
            continue

        p = doc.add_paragraph(style=style_name) if style_name else doc.add_paragraph()
        if prefix:
            p.add_run(prefix)
        for frag, marks in split_inline(content):
            run = p.add_run(frag)
            if "bold" in marks:
                run.bold = True
            if "italic" in marks:
                run.italic = True
            if "mono" in marks:
                run.font.name = "Consolas"
    doc.save(out_path)
    return out_path
