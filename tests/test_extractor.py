# -*- coding: utf-8 -*-
"""extractor 规则提取引擎的测试：典型格式要求句式。"""

import extractor


def _style(spec, name):
    for s in spec.get("styles", []):
        if s["name"] == name:
            return s
    return None


def test_body_paragraph_full():
    text = "正文：宋体小四，1.5倍行距，首行缩进2字符，两端对齐。"
    spec = extractor.extract_text(text)
    body = _style(spec, "正文")
    assert body is not None
    assert body["east_asia_font"] == "宋体"
    assert body["size"] == "小四"
    assert body["line_spacing"] == 1.5
    assert body["first_line_indent_chars"] == 2
    assert body["align"] == "justify"
    assert spec["normal"]["size"] == "小四"


def test_heading_levels_and_numbering():
    text = (
        "一级标题：黑体三号，居中，段前段后12磅。\n"
        "二级标题：黑体四号，左对齐。\n"
        "三级标题：黑体小四。"
    )
    spec = extractor.extract_text(text)
    assert _style(spec, "章标题")["is_heading"] is True
    assert _style(spec, "章标题")["outline_level"] == 0
    assert _style(spec, "章标题")["number_level"] == 0
    assert _style(spec, "节标题")["outline_level"] == 1
    assert _style(spec, "条标题")["outline_level"] == 2
    assert spec["numbering"]["depth"] == 3


def test_fixed_line_spacing():
    text = "正文：宋体小四，行距固定值20磅。"
    spec = extractor.extract_text(text)
    assert _style(spec, "正文")["line_spacing"] == "20磅"


def test_page_margins():
    text = "页边距：上3.0cm，下2.5cm，左3.0cm，右2.5cm；装订线0.5cm。"
    spec = extractor.extract_text(text)
    m = spec["page"]["margins_cm"]
    assert m["top"] == 3.0 and m["bottom"] == 2.5
    assert m["left"] == 3.0 and m["right"] == 2.5
    assert spec["page"]["gutter_cm"] == 0.5


def test_sections_mapped():
    text = (
        "摘要标题：黑体三号居中。\n"
        "摘要正文：宋体小四，首行缩进2字符。\n"
        "关键词：宋体小四。\n"
        "参考文献：宋体五号。\n"
        "图标题：楷体五号居中。\n"
        "表内文字：宋体五号。\n"
        "引文标注：上标。"
    )
    spec = extractor.extract_text(text)
    assert _style(spec, "摘要标题")["is_heading"] is True
    assert _style(spec, "摘要正文") is not None
    assert _style(spec, "关键词") is not None
    assert _style(spec, "参考文献") is not None
    assert _style(spec, "图标题")["east_asia_font"] == "楷体"
    assert _style(spec, "表内文字") is not None
    cite = _style(spec, "引文标注")
    assert cite["type"] == "character" and cite["superscript"] is True


def test_western_font_detected():
    text = "正文：Times New Roman 小四，1.5倍行距。"
    spec = extractor.extract_text(text)
    body = _style(spec, "正文")
    assert body["font"] == "Times New Roman"


def test_space_before_after():
    text = "章标题：黑体三号，段前12磅，段后12磅。"
    spec = extractor.extract_text(text)
    h = _style(spec, "章标题")
    assert h["space_before_pt"] == 12 and h["space_after_pt"] == 12


def test_bold_detected():
    text = "摘要标题：黑体三号，加粗，居中。"
    spec = extractor.extract_text(text)
    assert _style(spec, "摘要标题")["bold"] is True


def test_generated_spec_valid_and_builds(tmp_path):
    import json

    import make_template

    text = (
        "页边距：上3.0cm，下2.5cm，左3.0cm，右2.5cm。\n"
        "正文：宋体小四，1.5倍行距，首行缩进2字符，两端对齐。\n"
        "一级标题：黑体三号，居中，段前段后12磅。\n"
        "二级标题：黑体四号。\n"
        "摘要标题：黑体三号居中。\n"
        "参考文献：宋体五号。"
    )
    spec = extractor.extract_text(text)
    # 提取结果必须能被引擎接受（无 error）
    problems = make_template.validate_spec(spec)
    errors = [m for lv, m in problems if lv == "error"]
    assert not errors, errors
    out = tmp_path / "extracted.docx"
    make_template.build_template(spec, str(out))
    from docx import Document
    doc = Document(str(out))
    names = {s.name for s in doc.styles}
    assert "正文" in names and "章标题" in names and "摘要标题" in names


def test_extract_from_docx_file(tmp_path):
    from docx import Document

    req = tmp_path / "要求.docx"
    doc = Document()
    doc.add_paragraph("正文：宋体小四，1.5倍行距，首行缩进2字符。")
    doc.add_paragraph("一级标题：黑体三号，居中。")
    doc.save(str(req))

    text = extractor.extract_file(str(req))
    assert "正文" in text and "一级标题" in text
    spec = extractor.extract_text(text)
    assert _style(spec, "正文")["first_line_indent_chars"] == 2
    assert _style(spec, "章标题") is not None


def test_english_abstract_not_clobber_chinese():
    text = "摘要正文：宋体小四。\n英文摘要正文：Times New Roman 小四。"
    spec = extractor.extract_text(text)
    assert _style(spec, "摘要正文")["east_asia_font"] == "宋体"
    assert _style(spec, "英文摘要正文")["font"] == "Times New Roman"
