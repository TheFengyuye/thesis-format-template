# -*- coding: utf-8 -*-
"""论文格式模板生成引擎。

读取一份「格式规范」JSON，生成带全套命名样式的 Word 模板 (.docx)。
每种格式（第X章标题 / 正文 / 摘要 / 参考文献……）各存成一个 Word 样式，
写正文时选中文字、点一下样式名即可套用，无需逐段手调。

用法：
    python make_template.py format_spec.json 论文格式模板.docx

格式规范 JSON 结构见 README.md，或参考 schools/ 目录下的示例
（如 schools/通用模板.json）。
"""

import json
import re
import sys
import warnings
from itertools import count

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.parser import parse_xml
from docx.shared import Cm, Pt

# ---------------------------------------------------------------------------
# 中文「字号名」→ 磅值
# ---------------------------------------------------------------------------
FONT_SIZE_MAP = {
    "初号": 42, "小初": 36,
    "一号": 26, "小一": 24,
    "二号": 22, "小二": 18,
    "三号": 16, "小三": 15,
    "四号": 14, "小四": 12,
    "五号": 10.5, "小五": 9,
    "六号": 7.5, "小六": 6.5,
    "七号": 5.5, "八号": 5,
}

ALIGN_MAP = {
    "left": "left",
    "center": "center",
    "right": "right",
    "justify": "both",   # Word 的两端对齐在 OOXML 里是 "both"
    "both": "both",
    "distribute": "distribute",
}

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _to_pt(value):
    """把字号/磅值字段转成 Pt 长度。支持 14 / 14.5 / '小四' / '三号' / '12pt'。"""
    if isinstance(value, (int, float)):
        return Pt(float(value))
    s = str(value).strip()
    low = s.lower()
    if low.endswith("pt"):
        try:
            return Pt(float(low[:-2]))
        except ValueError:
            pass
    if s in FONT_SIZE_MAP:
        return Pt(FONT_SIZE_MAP[s])
    try:
        return Pt(float(s))
    except ValueError:
        raise ValueError(f"无法识别的字号: {value!r}")


def _half_points(value):
    """字号 → 半磅数（w:sz 的 val 单位，1 磅 = 2 半磅）。"""
    return int(round(_to_pt(value).pt * 2))


def _twips(value):
    """磅值 → twips（w:spacing 的 before/after/line 单位，1 磅 = 20 twips）。"""
    return int(round(_to_pt(value).pt * 20))


def _extract_number(s):
    """从字符串里抠出第一个数字（含小数），抠不到返回 None。"""
    m = re.search(r"\d+(?:\.\d+)?", s)
    return m.group(0) if m else None


def _set_fonts(rpr, spec):
    """在 rPr 上设置西文/中文字体，并清除主题字体，避免回落成主题默认。"""
    font = spec.get("font")
    east = spec.get("east_asia_font")
    rfonts = rpr.get_or_add_rFonts()
    # 清除内置样式（如 Heading）自带的主题字体，否则优先级高于显式字体
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rfonts.get(qn(theme_attr)) is not None:
            del rfonts.attrib[qn(theme_attr)]
    if font:
        rfonts.set(qn("w:ascii"), font)
        rfonts.set(qn("w:hAnsi"), font)
    # 中文等东亚字体走 w:eastAsia；未单独指定时跟随西文字体，避免中文落到默认字体。
    ea = east or font
    if ea:
        rfonts.set(qn("w:eastAsia"), ea)


def _apply_char_format(rpr, spec):
    """把字符级格式（字体/字号/加粗/斜体）写入 rPr。"""
    _set_fonts(rpr, spec)
    if "size" in spec:
        half = str(_half_points(spec["size"]))
        rpr.get_or_add_sz().set(qn("w:val"), half)
        szCs = rpr.find(qn("w:szCs"))
        if szCs is None:
            szCs = OxmlElement("w:szCs")
            rpr.append(szCs)
        szCs.set(qn("w:val"), half)
    if spec.get("bold"):
        rpr.get_or_add_b().set(qn("w:val"), "1")
    elif "bold" in spec:
        rpr.get_or_add_b().set(qn("w:val"), "0")
    if spec.get("italic"):
        rpr.get_or_add_i().set(qn("w:val"), "1")
    elif "italic" in spec:
        rpr.get_or_add_i().set(qn("w:val"), "0")
    # 上标/下标（引文标注 [231]、化学式下标等）
    if spec.get("superscript"):
        rpr.get_or_add_vertAlign().set(qn("w:val"), "superscript")
    elif spec.get("subscript"):
        rpr.get_or_add_vertAlign().set(qn("w:val"), "subscript")


def _set_spacing(pPr, spec):
    """段前/段后间距 + 行距。"""
    spacing = pPr.get_or_add_spacing()
    if spec.get("space_before_pt") is not None:
        spacing.set(qn("w:before"), str(_twips(spec["space_before_pt"])))
    if spec.get("space_after_pt") is not None:
        spacing.set(qn("w:after"), str(_twips(spec["space_after_pt"])))

    ls = spec.get("line_spacing")
    if ls is None:
        # 兼容旧字段：直接给磅值的固定行距
        if spec.get("line_spacing_pt") is not None:
            spacing.set(qn("w:line"), str(_twips(spec["line_spacing_pt"])))
            spacing.set(qn("w:lineRule"), "exact")
        return

    s = str(ls).strip()
    if "磅" in s:
        # 固定行距："20磅" / "固定值20磅"
        pt_val = _extract_number(s)
        if pt_val is not None:
            spacing.set(qn("w:line"), str(_twips(float(pt_val))))
            spacing.set(qn("w:lineRule"), "exact")
            return
    # 倍数行距："1.5" / "1.5倍" / "1.5倍行距"
    mult = _extract_number(s)
    if mult is not None:
        spacing.set(qn("w:line"), str(int(round(float(mult) * 240))))
        spacing.set(qn("w:lineRule"), "auto")
        return
    # 解析失败时明确警告，而不是静默丢格式
    warnings.warn(f"无法识别的行距设置：{ls!r}，已忽略", stacklevel=2)


def _set_indent(pPr, spec):
    """首行缩进。优先「X 字符」(w:firstLineChars)，否则用磅值。"""
    chars = spec.get("first_line_indent_chars")
    if chars is not None:
        ind = pPr.get_or_add_ind()
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), str(int(round(float(chars) * 100))))
        return
    if spec.get("first_line_indent_pt") is not None:
        pPr.get_or_add_ind().set(qn("w:firstLine"), str(_twips(spec["first_line_indent_pt"])))


def _set_alignment(pPr, spec):
    key = str(spec.get("align", "")).strip().lower()
    if key in ALIGN_MAP:
        pPr.get_or_add_jc().set(qn("w:val"), ALIGN_MAP[key])


def _set_tabs(pPr, spec):
    """制表位。用于「公式居中 + 编号右对齐」这类同行排版。

    spec 里 tab_stops 是数组：[{"pos_cm": 7.75, "align": "center"}, ...]
    align 取值 left/center/right/decimal；可选 leader 取值 dot/middle/underscore。
    """
    tabs = spec.get("tab_stops")
    if not tabs:
        return
    tabs_el = pPr.get_or_add_tabs()
    for t in tabs:
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), t.get("align", "left"))
        # pos 单位 twips（1/20 磅）；1 cm ≈ 566.93 twips
        tab.set(qn("w:pos"), str(int(round(float(t["pos_cm"]) * 566.93))))
        if t.get("leader"):
            tab.set(qn("w:leader"), t["leader"])
        tabs_el.append(tab)


def _set_outline(pPr, level):
    """大纲级别：决定样式进入目录/导航窗格。level 0~8 为标题级别。"""
    if level is None:
        return
    lvl = int(level)
    if lvl < 0 or lvl > 8:
        lvl = 9  # 9 = 正文（不进目录）
    pPr.get_or_add_outlineLvl().set(qn("w:val"), str(lvl))


def _apply_style_format(style, spec):
    """把一段格式描述应用到样式对象。"""
    if style.type == WD_STYLE_TYPE.CHARACTER:
        _apply_char_format(style.element.get_or_add_rPr(), spec)
        return

    pPr = style.element.get_or_add_pPr()
    if spec.get("align"):
        _set_alignment(pPr, spec)
    if spec.get("tab_stops"):
        _set_tabs(pPr, spec)
    if any(k in spec for k in ("space_before_pt", "space_after_pt", "line_spacing", "line_spacing_pt")):
        _set_spacing(pPr, spec)
    if any(k in spec for k in ("first_line_indent_chars", "first_line_indent_pt")):
        _set_indent(pPr, spec)
    if spec.get("is_heading"):
        _set_outline(pPr, spec.get("outline_level", 0))

    _apply_char_format(style.element.get_or_add_rPr(), spec)


def _ensure_style(doc, name, style_type, style_seq):
    """取样式；不存在则新建。新建的自定义样式用 ASCII styleId，中文仅作显示名。"""
    try:
        return doc.styles[name]
    except KeyError:
        if style_type == "character":
            style = doc.styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
        else:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.element.set(qn("w:styleId"), "Thesis" + str(next(style_seq)))
        return style


# ---------------------------------------------------------------------------
# 多级自动编号：第1章 / 1.1 / 1.1.1
# ---------------------------------------------------------------------------
_NUM_STYLES = {
    "chapter": {"fmt": "decimal", "texts": ["第%1章", "%1.%2", "%1.%2.%3"]},
    "decimal": {"fmt": "decimal", "texts": ["%1", "%1.%2", "%1.%2.%3"]},
    "decimal_dot": {"fmt": "decimal", "texts": ["%1.　", "%1.%2", "%1.%2.%3"]},
    "chinese": {"fmt": "chineseCounting", "texts": ["第%1章", "%1.%2", "%1.%2.%3"]},
    "none": None,
}


def _next_numbering_ids(numbering_el):
    """在现有 numbering part 里找两个未占用的 id（abstractNumId 与 numId 各一）。

    不再硬编码 100/10：同一进程连续生成多个模板时不会撞 id，也无需去重。
    """
    used = set()
    for tag, attr in (("w:abstractNum", "w:abstractNumId"), ("w:num", "w:numId")):
        for el in numbering_el.findall(qn(tag)):
            val = el.get(qn(attr))
            if val is not None:
                used.add(int(val))
    n = 1
    while n in used:
        n += 1
    abstract_num_id = n
    n += 1
    while n in used:
        n += 1
    return abstract_num_id, n


def _build_numbering(doc, numbering_spec):
    """构造一个多级 numbering，返回 numId。"""
    style_key = numbering_spec.get("style", "chapter")
    cfg = _NUM_STYLES.get(style_key)
    if not cfg:
        return None
    depth = int(numbering_spec.get("depth", 3))
    texts = cfg["texts"]

    numbering_el = doc.part.numbering_part.element
    abstract_num_id, num_id = _next_numbering_ids(numbering_el)

    abstract_xml = (
        f'<w:abstractNum xmlns:w="{_W}" w:abstractNumId="{abstract_num_id}" '
        f'w:multiLevelType="multilevel" w:tmpl="00000000">'
    )
    for i in range(depth):
        text = texts[i] if i < len(texts) else ("%1." + ".".join(f"%{j}" for j in range(2, i + 2)))
        abstract_xml += (
            f'<w:lvl w:ilvl="{i}">'
            f'<w:start w:val="1"/>'
            f'<w:numFmt w:val="{cfg["fmt"]}"/>'
            f'<w:lvlText w:val="{text}"/>'
            f'<w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr>'
            f'</w:lvl>'
        )
    abstract_xml += "</w:abstractNum>"

    # OOXML 规范：w:numbering 内所有 abstractNum 必须在前、所有 num 在后。
    # 因此 abstractNum 要插到第一个 <w:num> 之前，而不是 append 到末尾。
    abstract_el = parse_xml(abstract_xml)
    num_el = parse_xml(
        f'<w:num xmlns:w="{_W}" w:numId="{num_id}">'
        f'<w:abstractNumId w:val="{abstract_num_id}"/>'
        f'</w:num>'
    )
    first_num = numbering_el.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract_el)
    else:
        numbering_el.append(abstract_el)
    numbering_el.append(num_el)
    return num_id


def _apply_numbering(style, num_id, number_level):
    pPr = style.element.get_or_add_pPr()
    numPr = pPr.get_or_add_numPr()
    numPr.get_or_add_ilvl().set(qn("w:val"), str(int(number_level)))
    numPr.get_or_add_numId().set(qn("w:val"), str(num_id))


# ---------------------------------------------------------------------------
# 规范校验：字段名拼错/取值非法时尽早报错，而不是静默生成错误模板
# ---------------------------------------------------------------------------
KNOWN_TOP_KEYS = {"page", "normal", "numbering", "styles", "header", "footer", "toc"}
KNOWN_PAGE_KEYS = {"width_cm", "height_cm", "margins_cm", "gutter_cm", "header_cm", "footer_cm"}
KNOWN_STYLE_KEYS = {
    "name", "type", "based_on", "font", "east_asia_font", "size",
    "bold", "italic", "align", "line_spacing", "line_spacing_pt",
    "space_before_pt", "space_after_pt", "first_line_indent_chars",
    "first_line_indent_pt", "is_heading", "outline_level", "number_level",
    "superscript", "subscript", "tab_stops",
}


def validate_spec(spec):
    """检查格式规范的结构问题。

    返回 [(level, msg), ...]，level ∈ {"error", "warning"}：
    error —— 必然生成错误结果；warning —— 可疑但可能有意为之。
    """
    problems = []
    for k in sorted(set(spec) - KNOWN_TOP_KEYS):
        problems.append(("warning", f"未知顶层字段: {k}"))

    for key in ("page", "normal", "numbering", "styles", "header", "footer", "toc"):
        v = spec.get(key)
        if v is not None and not isinstance(v, dict) and key != "styles":
            problems.append(("error", f"{key} 必须是对象"))
        if key == "styles" and v is not None and not isinstance(v, list):
            problems.append(("error", "styles 必须是数组"))

    page = spec.get("page")
    if isinstance(page, dict):
        for k in sorted(set(page) - KNOWN_PAGE_KEYS):
            problems.append(("warning", f"page: 未知字段 {k}"))

    numbering = spec.get("numbering")
    if isinstance(numbering, dict):
        sk = numbering.get("style")
        if sk is not None and sk not in _NUM_STYLES:
            problems.append((
                "error",
                f"numbering.style {sk!r} 无效（可选: {', '.join(sorted(_NUM_STYLES))}）",
            ))

    seen = set()
    for i, s in enumerate(spec.get("styles") or [], 1):
        if not isinstance(s, dict):
            problems.append(("error", f"styles[{i}]: 必须是对象"))
            continue
        name = s.get("name")
        label = name if name else f"styles[{i}]"
        if not name:
            problems.append(("error", f"styles[{i}]: 缺少 name"))
        elif name in seen:
            problems.append(("error", f"样式名重复: {name}"))
        seen.add(name)
        for k in sorted(set(s) - KNOWN_STYLE_KEYS):
            problems.append(("warning", f"样式 {label}: 未知字段 {k}"))
        if s.get("type") not in (None, "paragraph", "character"):
            problems.append(("error", f"样式 {label}: type 必须为 paragraph 或 character"))
        if "size" in s:
            try:
                _to_pt(s["size"])
            except ValueError as e:
                problems.append(("error", f"样式 {label}: {e}"))
        if s.get("align") is not None and str(s["align"]).strip().lower() not in ALIGN_MAP:
            problems.append(("error", f"样式 {label}: 对齐方式 {s['align']!r} 无效"))
        ls = s.get("line_spacing")
        if isinstance(ls, str) and not re.search(r"\d", ls):
            problems.append(("warning", f"样式 {label}: 行距 {ls!r} 不含数字，将被忽略"))
    return problems


# ---------------------------------------------------------------------------
# 精简样式：去掉 python-docx 默认塞入的大量预置样式，只留论文需要的
# ---------------------------------------------------------------------------
# 始终保留的内置样式（Normal、正文段落/字符默认、无列表编号等 Word 必需项）
_KEEP_STYLE_IDS = {
    "Normal",
    "DefaultParagraphFont",
    "TableNormal",
    "NoList",
    "Header",
    "Footer",
}


def _prune_styles(doc):
    """删除所有未被论文格式规范引用的预置样式，并精简 latentStyles 与 docDefaults。

    结果只保留：Normal、论文定义的样式（styleId 以 Thesis 开头）、
    少量 Word 必需的内置项（默认字体、表格、编号、页眉页脚）。
    """
    styles_el = doc.styles.element

    # 1. 收集需要保留的 styleId：白名单 + 论文自定义样式（ThesisN）
    keep_ids = set(_KEEP_STYLE_IDS)
    for s in doc.styles:
        sid = s.element.get(qn("w:styleId"))
        if sid and sid.startswith("Thesis"):
            keep_ids.add(sid)

    # 2. 删除显式 <w:style> 中不在保留清单里的
    for style_el in styles_el.findall(qn("w:style")):
        sid = style_el.get(qn("w:styleId"))
        if sid not in keep_ids:
            styles_el.remove(style_el)

    # 2b. 清掉保留下来的样式里指向已删样式的 basedOn/link/next 引用，
    #     否则 Word 会因悬空引用报「无法读取内容」（如 based_on 内置 Heading 时）。
    for style_el in styles_el.findall(qn("w:style")):
        for tag in ("w:basedOn", "w:link", "w:next"):
            ref = style_el.find(qn(tag))
            if ref is not None and ref.get(qn("w:val")) not in keep_ids:
                style_el.remove(ref)

    # 3. latentStyles：清掉默认隐藏的海量预置样式（只保留 Normal）
    latent = styles_el.find(qn("w:latentStyles"))
    if latent is not None:
        for exc in latent.findall(qn("w:lsdException")):
            nm = exc.get(qn("w:name"))
            if nm != "Normal":
                latent.remove(exc)

    # 4. docDefaults：把默认字体/字号交给 Normal 样式控制，清掉主题字体默认值，
    #    避免未套样式时回落成主题字体。
    dd = styles_el.find(qn("w:docDefaults"))
    if dd is not None:
        rprd = dd.find(qn("w:rPrDefault"))
        if rprd is not None:
            dd.remove(rprd)
        pprd = dd.find(qn("w:pPrDefault"))
        if pprd is not None:
            dd.remove(pprd)


def _prune_numbering(doc):
    """删除 numbering part 中未被任何样式引用的编号定义。

    与 _prune_styles 同理：python-docx 默认模板会带 9 组 abstractNum/num，
    样式裁剪后它们全部无人引用，删掉减少体积与噪音；只保留论文样式实际
    用到的编号（含本引擎新建的那组）。
    """
    numbering_el = doc.part.numbering_part.element

    # 1. 收集仍被样式引用的 numId（numId 0 表示「无编号」，不算）
    used_num_ids = set()
    for style_el in doc.styles.element.findall(qn("w:style")):
        pPr = style_el.find(qn("w:pPr"))
        if pPr is None:
            continue
        numPr = pPr.find(qn("w:numPr"))
        if numPr is None:
            continue
        num_id_el = numPr.find(qn("w:numId"))
        val = num_id_el.get(qn("w:val")) if num_id_el is not None else None
        if val and val != "0":
            used_num_ids.add(val)

    # 2. num → abstractNum 依赖
    used_abstract_ids = set()
    for num_el in numbering_el.findall(qn("w:num")):
        if num_el.get(qn("w:numId")) in used_num_ids:
            aid = num_el.find(qn("w:abstractNumId"))
            if aid is not None:
                used_abstract_ids.add(aid.get(qn("w:val")))

    # 3. 删除未使用的定义
    for num_el in numbering_el.findall(qn("w:num")):
        if num_el.get(qn("w:numId")) not in used_num_ids:
            numbering_el.remove(num_el)
    for abs_el in numbering_el.findall(qn("w:abstractNum")):
        if abs_el.get(qn("w:abstractNumId")) not in used_abstract_ids:
            numbering_el.remove(abs_el)


# ---------------------------------------------------------------------------
# 页面设置
# ---------------------------------------------------------------------------
def _apply_page_setup(doc, spec):
    page = spec.get("page", {})
    if not page:
        return
    for section in doc.sections:
        if page.get("width_cm"):
            section.page_width = Cm(page["width_cm"])
        if page.get("height_cm"):
            section.page_height = Cm(page["height_cm"])
        m = page.get("margins_cm", {})
        if m.get("top") is not None:
            section.top_margin = Cm(m["top"])
        if m.get("bottom") is not None:
            section.bottom_margin = Cm(m["bottom"])
        if m.get("left") is not None:
            section.left_margin = Cm(m["left"])
        if m.get("right") is not None:
            section.right_margin = Cm(m["right"])
        if page.get("gutter_cm") is not None:
            section.gutter = Cm(page["gutter_cm"])
        if page.get("header_cm") is not None:
            section.header_distance = Cm(page["header_cm"])
        if page.get("footer_cm") is not None:
            section.footer_distance = Cm(page["footer_cm"])


# ---------------------------------------------------------------------------
# 页眉 / 页脚 / 目录域
# ---------------------------------------------------------------------------
def _add_field(paragraph, instr_text, result_text=""):
    """在段落里追加一个 Word 域（如 PAGE / TOC），返回承载域的 run。"""
    run = paragraph.add_run()
    r = run._r
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instr_text
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    r.append(begin)
    r.append(instr)
    r.append(separate)
    if result_text:
        t = OxmlElement("w:t")
        t.text = result_text
        r.append(t)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    r.append(end)
    return run


def _style_run(run, doc, style_name):
    """给 run 套字符样式；样式不存在时静默跳过。"""
    if style_name:
        try:
            run.style = doc.styles[style_name]
        except KeyError:
            pass


def _write_header(doc, section, spec):
    text = spec.get("text")
    if not text:
        return
    header = section.header
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    run = p.add_run(text)
    _style_run(run, doc, spec.get("style"))
    _set_alignment(p._p.get_or_add_pPr(), spec)


def _write_footer(doc, section, spec):
    footer = section.footer
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    if spec.get("text"):
        run = p.add_run(spec["text"])
        _style_run(run, doc, spec.get("style"))
    if spec.get("page_number"):
        run = _add_field(p, "PAGE", "1")
        _style_run(run, doc, spec.get("style"))
    _set_alignment(p._p.get_or_add_pPr(), spec)


def _apply_header_footer(doc, spec):
    """按 spec.header / spec.footer 往分节写入页眉文字与页脚页码域。"""
    header_spec = spec.get("header")
    footer_spec = spec.get("footer")
    if not isinstance(header_spec, dict) and not isinstance(footer_spec, dict):
        return
    for section in doc.sections:
        if isinstance(header_spec, dict):
            _write_header(doc, section, header_spec)
        if isinstance(footer_spec, dict):
            _write_footer(doc, section, footer_spec)


def _add_toc(doc, toc_spec):
    """预置一个 TOC 目录域段落，并让 Word 打开时自动更新域。

    用户在 Word 里对目录段落右键「更新域」即可生成目录；
    w:updateFields 让 Word 每次打开自动刷新。
    """
    title = toc_spec.get("title")
    if title:
        p = doc.add_paragraph()
        run = p.add_run(title)
        _style_run(run, doc, toc_spec.get("title_style"))
        _set_alignment(p._p.get_or_add_pPr(), {"align": "center"})
    levels = toc_spec.get("levels", "1-3")
    p = doc.add_paragraph()
    _add_field(p, f' TOC \\o "{levels}" \\h \\z \\u ', "右键此处更新目录")

    # <w:updateFields w:val="true"/>：打开文档时自动更新所有域
    settings_el = doc.settings.element
    uf = settings_el.find(qn("w:updateFields"))
    if uf is None:
        uf = OxmlElement("w:updateFields")
        settings_el.append(uf)
    uf.set(qn("w:val"), "true")


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def prepare_document(spec):
    """按规范构建一个带全套命名样式、但正文为空的 Document。

    供编辑器导出复用：先 prepare_document 得到样式完备的文档，
    再往里写正文段落（套用命名样式），最后 save。
    """
    doc = Document()

    _apply_page_setup(doc, spec)

    if spec.get("normal"):
        _apply_style_format(doc.styles["Normal"], spec["normal"])

    # 全局编号（标题用），只建一次
    num_id = None
    if spec.get("numbering"):
        num_id = _build_numbering(doc, spec["numbering"])

    style_seq = count(1)
    for s in spec.get("styles", []):
        style = _ensure_style(doc, s["name"], s.get("type", "paragraph"), style_seq)
        if s.get("based_on"):
            try:
                style.base_style = doc.styles[s["based_on"]]
            except KeyError:
                pass
        _apply_style_format(style, s)
        if s.get("is_heading") and num_id and s.get("number_level") is not None:
            _apply_numbering(style, num_id, s["number_level"])

    # 精简：去掉 python-docx 默认塞入的预置样式与编号定义
    _prune_styles(doc)
    _prune_numbering(doc)
    return doc


def build_template(spec, out_path):
    doc = prepare_document(spec)

    # 可选内容：页眉/页脚/目录域
    _apply_header_footer(doc, spec)
    if spec.get("toc"):
        _add_toc(doc, spec["toc"])

    # 修 python-docx 默认生成的一处坏 XML：<w:zoom> 缺少必需的 percent 属性，
    # 会导致 Word 打开时报「无法读取内容」。
    settings_el = doc.settings.element
    zoom = settings_el.find(qn("w:zoom"))
    if zoom is not None and zoom.get(qn("w:percent")) is None:
        zoom.set(qn("w:percent"), "100")

    doc.save(out_path)
    return out_path


def main(argv):
    if len(argv) < 3:
        print("用法: python make_template.py <format_spec.json> <输出.docx>")
        return 2
    with open(argv[1], "r", encoding="utf-8-sig") as f:  # 兼容带 BOM 的 JSON
        spec = json.load(f)
    build_template(spec, argv[2])
    print(f"已生成模板: {argv[2]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
