# -*- coding: utf-8 -*-
"""论文格式模板生成引擎。

读取一份「格式规范」JSON，生成带全套命名样式的 Word 模板 (.docx)。
每种格式（第X章标题 / 正文 / 摘要 / 参考文献……）各存成一个 Word 样式，
写正文时选中文字、点一下样式名即可套用，无需逐段手调。

用法：
    python make_template.py format_spec.json 论文格式模板.docx

格式规范 JSON 结构见 README.md，或参考本目录的 format_spec.json。
"""

import json
import sys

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
    """字号 → 半磅数（w:sz 的 val 单位）。"""
    return int(round(_to_pt(value) / 6350))  # 12700/2


def _twips(value):
    """磅值 → twips（w:spacing 的 before/after/line 单位，1/20 磅）。"""
    return int(round(_to_pt(value) * 20 / 12700))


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
    if ls is not None:
        if isinstance(ls, str) and ("磅" in ls or ls.rstrip("磅").isdigit() is False and ls.endswith("磅")):
            # "固定值20磅" / "20磅" → 固定行距
            pt_val = ls.replace("固定值", "").replace("磅", "").strip()
            try:
                spacing.set(qn("w:line"), str(_twips(float(pt_val))))
                spacing.set(qn("w:lineRule"), "exact")
            except ValueError:
                pass
        else:
            # 倍数："1.5" / "1.5倍" / 数字
            s = str(ls).replace("倍", "").strip()
            try:
                spacing.set(qn("w:line"), str(int(round(float(s) * 240))))
                spacing.set(qn("w:lineRule"), "auto")
            except ValueError:
                pass
    elif spec.get("line_spacing_pt") is not None:
        spacing.set(qn("w:line"), str(_twips(spec["line_spacing_pt"])))
        spacing.set(qn("w:lineRule"), "exact")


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


def _ensure_style(doc, name, style_type):
    """取样式；不存在则新建。新建的自定义样式用 ASCII styleId，中文仅作显示名。"""
    try:
        return doc.styles[name]
    except KeyError:
        if style_type == "character":
            style = doc.styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
        else:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.element.set(qn("w:styleId"), "Thesis" + str(_style_counter()))
        return style


_style_seq = [0]


def _style_counter():
    _style_seq[0] += 1
    return _style_seq[0]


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


def _build_numbering(doc, numbering_spec):
    """构造一个多级 numbering，返回 numId。"""
    style_key = numbering_spec.get("style", "chapter")
    cfg = _NUM_STYLES.get(style_key)
    if not cfg:
        return None
    depth = int(numbering_spec.get("depth", 3))
    texts = cfg["texts"]

    abstract_xml = (
        f'<w:abstractNum xmlns:w="{_W}" w:abstractNumId="100" '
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

    numbering_el = doc.part.numbering_part.element
    # 去掉可能重复的 abstractNumId=100 / numId=10（重复生成时）
    for tag in ("w:abstractNum", "w:num"):
        for el in numbering_el.findall(qn(tag)):
            aid = el.get(qn("w:abstractNumId")) or el.get(qn("w:numId"))
            if aid in ("100", "10"):
                numbering_el.remove(el)

    # OOXML 规范：w:numbering 内所有 abstractNum 必须在前、所有 num 在后。
    # 因此 abstractNum 要插到第一个 <w:num> 之前，而不是 append 到末尾。
    abstract_el = parse_xml(abstract_xml)
    num_el = parse_xml(
        f'<w:num xmlns:w="{_W}" w:numId="10">'
        f'<w:abstractNumId w:val="100"/>'
        f'</w:num>'
    )
    first_num = numbering_el.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract_el)
    else:
        numbering_el.append(abstract_el)
    numbering_el.append(num_el)
    return 10


def _apply_numbering(style, num_id, number_level):
    pPr = style.element.get_or_add_pPr()
    numPr = pPr.get_or_add_numPr()
    numPr.get_or_add_ilvl().set(qn("w:val"), str(int(number_level)))
    numPr.get_or_add_numId().set(qn("w:val"), str(num_id))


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

    # 2b. 清掉保留下来的样式里指向已删样式的 link（如 Header->HeaderChar），
    #     否则 Word 会因悬空引用报错。
    for style_el in styles_el.findall(qn("w:style")):
        link = style_el.find(qn("w:link"))
        if link is not None and link.get(qn("w:val")) not in keep_ids:
            style_el.remove(link)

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
# 主流程
# ---------------------------------------------------------------------------
def build_template(spec, out_path):
    doc = Document()

    _apply_page_setup(doc, spec)

    if spec.get("normal"):
        _apply_style_format(doc.styles["Normal"], spec["normal"])

    # 全局编号（标题用），只建一次
    num_id = None
    if spec.get("numbering"):
        num_id = _build_numbering(doc, spec["numbering"])

    for s in spec.get("styles", []):
        style = _ensure_style(doc, s["name"], s.get("type", "paragraph"))
        if s.get("based_on"):
            try:
                style.base_style = doc.styles[s["based_on"]]
            except KeyError:
                pass
        _apply_style_format(style, s)
        if s.get("is_heading") and num_id and s.get("number_level") is not None:
            _apply_numbering(style, num_id, s["number_level"])

    # 精简：去掉 python-docx 默认塞入的预置样式
    _prune_styles(doc)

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
    with open(argv[1], "r", encoding="utf-8") as f:
        spec = json.load(f)
    build_template(spec, argv[2])
    print(f"已生成模板: {argv[2]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
