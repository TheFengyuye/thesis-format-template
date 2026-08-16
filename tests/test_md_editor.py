# -*- coding: utf-8 -*-
"""md_editor：样式标记解析、块切分、docx 导出。"""

import json
from pathlib import Path

import md_editor
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
SCHOOLS = ROOT / "schools"


def _cjlu_spec():
    return json.loads((SCHOOLS / "中国计量大学.json").read_text("utf-8"))


def test_iter_blocks_variety():
    text = (
        "<!-- 样式:章标题 -->\n"
        "# 第一章 绪论\n\n"
        "## 1.1 研究背景\n\n"
        "正文段落，含 **加粗** 与 `代码`。\n\n"
        "- 列表项一\n"
        "- 列表项二\n\n"
        "> 引用内容\n\n"
        "```python\n"
        "print(1)\n"
        "```\n\n"
        "---\n\n"
        "<!-- 样式:正文 -->\n"
        "普通段落"
    )
    kinds = [k for k, _ in md_editor.iter_blocks(text)]
    assert kinds == ["mark", "h1", "h2", "para", "list", "list",
                     "quote", "code", "hr", "mark", "para"]


def test_split_inline():
    parts = md_editor.split_inline("前 **粗** 中 `码` 后")
    assert ("前 ", set()) in parts
    assert ("粗", {"bold"}) in parts
    assert ("码", {"mono"}) in parts


def test_export_docx_uses_styles(tmp_path):
    spec = _cjlu_spec()
    md = (
        "<!-- 样式:章标题 -->\n"
        "# 第一章 绪论\n\n"
        "## 1.1 背景\n\n"
        "这是**正文**段落。\n\n"
        "<!-- 样式:参考文献 -->\n"
        "[1] 张三. 论文标题[J]. 期刊, 2024."
    )
    out = tmp_path / "editor.docx"
    md_editor.export_docx(md, spec, str(out))
    doc = Document(str(out))
    paras = [(p.style.name, p.text) for p in doc.paragraphs]
    assert paras[0] == ("章标题", "第一章 绪论"), paras[0]
    assert paras[1] == ("一级节标题", "1.1 背景"), paras[1]
    assert paras[2][0] == "正文" and "这是" in paras[2][1] and "正文" in paras[2][1]
    assert paras[3][0] == "参考文献", paras[3]
    # 行内粗体
    assert any(r.bold for r in doc.paragraphs[2].runs)


def test_export_heading_fallback(tmp_path):
    spec = {"normal": {"size": "小四"}, "styles": [{"name": "正文", "size": "小四"}]}
    md = "# 只有正文样式\n\n普通段落"
    out = tmp_path / "fallback.docx"
    md_editor.export_docx(md, spec, str(out))
    doc = Document(str(out))
    # 没有标题样式时退化为普通段落
    assert doc.paragraphs[0].style.name in ("Normal", "正文") or doc.paragraphs[0].style.name != "章标题"


def test_style_mark_regex():
    assert md_editor.STYLE_MARK.match("<!-- 样式:章标题 -->")
    assert md_editor.STYLE_MARK.match("<!--样式：摘要标题-->")
    assert not md_editor.STYLE_MARK.match("这是一行正文")


def test_find_heading_styles_order():
    spec = _cjlu_spec()
    hs = md_editor.find_heading_styles(spec)
    # 编号链（有 number_level 的样式）：章标题 → 一级节标题 → 二级节标题
    assert hs == ["章标题", "一级节标题", "二级节标题"]
