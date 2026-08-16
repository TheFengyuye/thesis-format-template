# -*- coding: utf-8 -*-
"""从论文格式要求文档中提取格式规范 —— 本地规则引擎（尽力而为）。

支持输入：.docx / .pdf / .txt / .md
输出：make_template.build_template 可用的规范 dict。

规则覆盖常见中文格式要求句式，例如：
    "正文：宋体小四，1.5倍行距，首行缩进2字符，两端对齐"
    "一级标题：黑体三号，居中，段前段后12磅"
    "页边距：上3.0cm，下2.5cm，左3.0cm，右2.5cm"
    "行距：固定值20磅"

注意：要求文档写法千差万别，规则引擎是「尽力而为」——提取结果应经
人工确认/微调后再生成模板（GUI 里直接展示可编辑的 JSON）。

用法：
    spec = extract_text(requirements_text)      # 从纯文本提取
    spec = extract_file("要求.docx")            # 读文件再提取
"""

import os
import re

from make_template import FONT_SIZE_MAP

# ---------------------------------------------------------------------------
# 读文件 → 纯文本
# ---------------------------------------------------------------------------
def read_docx(path):
    """读 .docx：段落 + 表格单元格文本。"""
    from docx import Document
    doc = Document(path)
    lines = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells if c.text.strip()]
            if cells:
                lines.append(" | ".join(cells))
    return "\n".join(lines)


def read_pdf(path):
    """读 .pdf（文本型 PDF；扫描件需先 OCR）。"""
    from pypdf import PdfReader
    reader = PdfReader(path)
    return "\n".join(page.extract_text() or "" for page in reader.pages)


def read_text(path, encoding="utf-8"):
    with open(path, "r", encoding=encoding, errors="ignore") as f:
        return f.read()


def extract_file(path):
    """按扩展名读取文件并返回提取的纯文本。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return read_docx(path)
    if ext == ".pdf":
        return read_pdf(path)
    return read_text(path)


# ---------------------------------------------------------------------------
# 单属性解析
# ---------------------------------------------------------------------------
_SIZE_WORDS = "|".join(sorted(FONT_SIZE_MAP, key=len, reverse=True))

_FONT_NAMES = [
    "宋体", "黑体", "楷体_GB2312", "楷体", "仿宋_GB2312", "仿宋", "微软雅黑",
    "Times New Roman", "Arial", "Calibri", "华文中宋", "华文楷体", "幼圆", "隶书",
]
_FONT_RE = "|".join(sorted(_FONT_NAMES, key=len, reverse=True))


def parse_size(text):
    """返回字号：中文名（"小四"）或磅值数字；找不到返回 None。"""
    m = re.search(_SIZE_WORDS, text)
    if m:
        return m.group(0)
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:磅|pt|号)", text, re.I)
    if m:
        return float(m.group(1))
    return None


def parse_font(text):
    """返回 (east_asia_font, font)；西文字体只在显式出现时返回。"""
    found = re.findall(_FONT_RE, text)
    east = None
    west = None
    for f in found:
        if f in ("Times New Roman", "Arial", "Calibri"):
            west = f
        else:
            east = f
    return east, west


def parse_line_spacing(text):
    """行距：返回倍数数字，或 "N磅" 字符串（固定值）；找不到 None。"""
    m = re.search(r"固定值\s*(\d+(?:\.\d+)?)\s*磅", text)
    if m:
        return f"{m.group(1)}磅"
    m = re.search(r"(\d+(?:\.\d+)?)\s*倍", text)
    if m:
        return float(m.group(1))
    if "单倍" in text:
        return 1.0
    return None


def parse_align(text):
    for kw, val in (
        ("两端对齐", "justify"), ("分散对齐", "distribute"),
        ("居中", "center"), ("左对齐", "left"), ("右对齐", "right"),
    ):
        if kw in text:
            return val
    return None


def parse_indent(text):
    m = re.search(r"首行缩进\s*(\d+(?:\.\d+)?)\s*(?:字符|个字|字)", text)
    if m:
        return float(m.group(1))
    return None


def parse_space(text):
    """段前/段后：返回 (before_pt, after_pt)，单位磅；"0.5行" 按 10 磅/行折算。"""
    before = after = None
    for kw, attr in (("段前", "before"), ("段后", "after")):
        m = re.search(kw + r"\s*(\d+(?:\.\d+)?)\s*(磅|行)", text)
        if m:
            val = float(m.group(1))
            if m.group(2) == "行":
                val = round(val * 10, 1)
            if attr == "before":
                before = val
            else:
                after = val
    return before, after


def parse_bold(text):
    return "加粗" in text or "粗体" in text


# ---------------------------------------------------------------------------
# 部分（style）识别
# ---------------------------------------------------------------------------
# (正则, 样式名, 是否标题, 大纲级别, 编号级别)
# 匹配对象是「部分名」（冒号前的词），避免"摘要正文"被"摘要标题"模式吞掉。
_SECTIONS = [
    (r"章标题|第[一二三四五六七八九十\d]+章|一级标题|第1级标题|大标题", "章标题", True, 0, 0),
    (r"节标题|二级标题|第2级标题", "节标题", True, 1, 1),
    (r"条标题|三级标题|第3级标题", "条标题", True, 2, 2),
    (r"四级标题|第4级标题", "四级标题", True, 3, 3),
    (r"英文摘要\s*(正文|内容)", "英文摘要正文", False, None, None),
    (r"摘要\s*标题", "摘要标题", True, 0, None),
    (r"摘要(正文|内容|文字)|^摘\s*要$", "摘要正文", False, None, None),
    (r"关键词|关键字", "关键词", False, None, None),
    (r"abstract|英文摘要", "英文摘要", True, 0, None),
    (r"参考文献\s*标题", "参考文献标题", True, 0, None),
    (r"参考文献", "参考文献", False, None, None),
    (r"致谢\s*标题", "致谢标题", True, 0, None),
    (r"致谢(正文|内容)?", "致谢正文", False, None, None),
    (r"目录\s*标题", "目录标题", True, 0, None),
    (r"目录(条目|内容)?", "目录条目", False, None, None),
    (r"图(的)?标题|图题|图表标题", "图标题", False, None, None),
    (r"表(的)?标题|表题", "表标题", False, None, None),
    (r"表(内|格内)?(文字|内容|数据)|表格(内)?文字", "表内文字", False, None, None),
    (r"公式", "公式", False, None, None),
    (r"引文标注|文献标注|引用标注", "引文标注", False, None, None),
    (r"脚注(文字|内容)?", "脚注文字", False, None, None),
    (r"正文", "正文", False, None, None),
    (r"页眉", "页眉", False, None, None),
    (r"页码", "页码", False, None, None),
]


def _match_section(ln):
    """取「部分名」（冒号前的词）匹配；无冒号的行退化为整行匹配。"""
    head = ln
    for sep in ("：", ":"):
        if sep in ln:
            head = ln.split(sep)[0].strip()
            break
    for pat, name, is_heading, outline, num_level in _SECTIONS:
        if re.search(pat, head, re.I):
            return name, is_heading, outline, num_level
    # 兜底：无冒号的短行（如"黑体三号 居中"整行），按整行匹配
    for pat, name, is_heading, outline, num_level in _SECTIONS:
        if re.search(pat, ln, re.I):
            return name, is_heading, outline, num_level
    return None, None, None, None


# ---------------------------------------------------------------------------
# 页面设置
# ---------------------------------------------------------------------------
def _parse_page(text):
    page = {}
    m = re.search(r"页边距[:：]?\s*上\s*([\d.]+)\s*(cm|mm)", text, re.I)
    if m:
        top = _cm(m.group(1), m.group(2))
        # 同行内继续找下/左/右
        rest = m.group(0) + text[m.end():m.end() + 120]
        def _side(kw):
            mm = re.search(kw + r"\s*([\d.]+)\s*(cm|mm)", rest, re.I)
            return _cm(mm.group(1), mm.group(2)) if mm else None
        bottom, left, right = _side("下"), _side("左"), _side("右")
        page["margins_cm"] = {
            "top": top,
            "bottom": bottom if bottom is not None else top,
            "left": left if left is not None else 3.0,
            "right": right if right is not None else 2.5,
        }
    else:
        # 分散写法：上边距 X
        margins = {}
        for kw, key in (("上", "top"), ("下", "bottom"), ("左", "left"), ("右", "right")):
            m = re.search(kw + r"(?:页)?(?:边距)?[:：]?\s*([\d.]+)\s*(cm|mm)", text, re.I)
            if m:
                margins[key] = _cm(m.group(1), m.group(2))
        if len(margins) >= 2:
            page["margins_cm"] = margins
    # 装订线
    m = re.search(r"装订线[:：]?\s*([\d.]+)\s*(cm|mm)", text, re.I)
    if m:
        page["gutter_cm"] = _cm(m.group(1), m.group(2))
    # 页眉/页脚距离（常见写法：页眉距边界2.5cm / 页眉距离2.5cm / 页眉：2.5cm）
    for kw, key in (("页眉", "header_cm"), ("页脚", "footer_cm")):
        m = re.search(kw + r"(?:距离|边距|距边界|距边|距)?[:：]?\s*([\d.]+)\s*(cm|mm)", text, re.I)
        if m:
            page[key] = _cm(m.group(1), m.group(2))
    return page


def _cm(val, unit):
    v = float(val)
    return round(v / 10, 2) if unit.lower() == "mm" else v


# ---------------------------------------------------------------------------
# 主入口
# ---------------------------------------------------------------------------
def extract_text(text):
    """从要求文档纯文本中提取规范 dict。"""
    spec = {"styles": []}
    lines = [ln.strip() for ln in re.split(r"[\n\r]+", text) if ln.strip()]

    # 全局行距（单独一行写明「行距：1.5倍」时，作为 normal 行距）
    global_spacing = None
    for ln in lines:
        if re.search(r"^行距[:：]", ln) and len(ln) < 30:
            global_spacing = parse_line_spacing(ln)
            break

    # 逐行识别「部分：格式描述」
    for ln in lines:
        # 跳过过长的句子（可能是正文说明）与目录行
        if len(ln) > 80 and "：" not in ln[:30]:
            continue
        section = _match_section(ln)
        if not section[0]:
            continue
        name, is_heading, outline, num_level = section
        east, west = parse_font(ln)
        size = parse_size(ln)
        spacing = parse_line_spacing(ln) or global_spacing
        align = parse_align(ln)
        indent = parse_indent(ln)
        before, after = parse_space(ln)
        bold = parse_bold(ln)

        style = {"name": name, "type": "paragraph", "based_on": "Normal"}
        if east:
            style["east_asia_font"] = east
        if west:
            style["font"] = west
        if size:
            style["size"] = size
        if spacing:
            style["line_spacing"] = spacing
        if align:
            style["align"] = align
        if indent:
            style["first_line_indent_chars"] = indent
        if before is not None:
            style["space_before_pt"] = before
        if after is not None:
            style["space_after_pt"] = after
        if bold:
            style["bold"] = True
        if is_heading:
            style["is_heading"] = True
            if outline is not None:
                style["outline_level"] = outline
        if num_level is not None:
            style["number_level"] = num_level
        if name in ("引文标注",):
            style["type"] = "character"
            style["superscript"] = True
        elif name in ("页眉", "页码"):
            style["type"] = "character"
        elif name in ("公式",):
            style["tab_stops"] = [
                {"pos_cm": 7.5, "align": "center"},
                {"pos_cm": 15.0, "align": "right"},
            ]

        # 去重：同名样式保留后出现的（更具体）
        spec["styles"] = [s for s in spec["styles"] if s["name"] != name]
        spec["styles"].append(style)

    page = _parse_page(text)
    if page:
        spec["page"] = page

    # normal：优先用「正文」的提取值，否则通用默认
    normal = {"east_asia_font": "宋体", "font": "Times New Roman", "size": "小四",
              "line_spacing": 1.5}
    for s in spec["styles"]:
        if s["name"] == "正文":
            for k in ("east_asia_font", "font", "size", "line_spacing", "align",
                      "first_line_indent_chars"):
                if k in s:
                    normal[k] = s[k]
            break
    spec["normal"] = normal

    # 标题编号：有标题就按层级数建
    headings = [s for s in spec["styles"] if s.get("is_heading")]
    if headings:
        levels = [s.get("outline_level", 0) for s in headings]
        depth = max(levels) + 1
        spec["numbering"] = {"style": "chapter", "depth": depth}

    return spec
