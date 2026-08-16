# -*- coding: utf-8 -*-
"""冒烟测试：生成模板 → 重开 → 校验结构与关键格式。

引擎里全是 OOXML 手工操作（样式裁剪、编号构造、行距/字号换算），
这些测试保证核心行为不回归，且不需要 Word 参与。
"""

import json
import re
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

import make_template

ROOT = Path(__file__).resolve().parents[1]
SCHOOLS = ROOT / "schools"


def _xml(path, part="word/styles.xml"):
    with zipfile.ZipFile(path) as z:
        return z.read(part).decode("utf-8")


def _dangling_refs(styles_xml):
    ids = set(re.findall(r'w:styleId="([^"]+)"', styles_xml))
    out = []
    for m in re.finditer(r'<w:(basedOn|link|next)\b[^>]*w:val="([^"]+)"', styles_xml):
        if m.group(2) not in ids:
            out.append((m.group(1), m.group(2)))
    return out


# ---------------------------------------------------------------------------
# 全部内置学校规范：能生成、能重开、样式齐全、无悬空引用
# ---------------------------------------------------------------------------
def test_all_school_specs_generate_and_reopen(tmp_path):
    for spec_path in sorted(SCHOOLS.glob("*.json")):
        spec = json.loads(spec_path.read_text("utf-8"))
        out = tmp_path / (spec_path.stem + ".docx")
        make_template.build_template(spec, str(out))

        doc = Document(str(out))
        style_names = {s.name for s in doc.styles}
        for entry in spec.get("styles", []):
            assert entry["name"] in style_names, (
                f"{spec_path.name}: 缺少样式 {entry['name']}"
            )
        assert not _dangling_refs(_xml(str(out))), (
            f"{spec_path.name}: 存在悬空样式引用"
        )


# ---------------------------------------------------------------------------
# Bug 修复 1：行距解析不能静默失败
# ---------------------------------------------------------------------------
@pytest.mark.parametrize(
    "value,line,rule",
    [
        ("1.5", "360", "auto"),
        (1.5, "360", "auto"),
        ("1.5倍", "360", "auto"),
        ("1.5倍行距", "360", "auto"),   # 旧代码会静默失效
        ("20磅", "400", "exact"),
        ("固定值20磅", "400", "exact"),
    ],
)
def test_line_spacing_variants(value, line, rule):
    doc = Document()
    p = doc.add_paragraph()
    make_template._set_spacing(p._p.get_or_add_pPr(), {"line_spacing": value})
    sp = p._p.get_or_add_pPr().find(qn("w:spacing"))
    assert sp is not None
    assert sp.get(qn("w:line")) == line
    assert sp.get(qn("w:lineRule")) == rule


def test_line_spacing_pt_fallback():
    doc = Document()
    p = doc.add_paragraph()
    make_template._set_spacing(p._p.get_or_add_pPr(), {"line_spacing_pt": 20})
    sp = p._p.get_or_add_pPr().find(qn("w:spacing"))
    assert sp.get(qn("w:line")) == "400"
    assert sp.get(qn("w:lineRule")) == "exact"


def test_unparseable_line_spacing_warns():
    doc = Document()
    p = doc.add_paragraph()
    with pytest.warns(UserWarning, match="无法识别的行距设置"):
        make_template._set_spacing(p._p.get_or_add_pPr(), {"line_spacing": "行距不明确"})


# ---------------------------------------------------------------------------
# Bug 修复 2：based_on 指向被裁剪的内置样式时不留悬空引用
# ---------------------------------------------------------------------------
def test_based_on_builtin_heading_has_no_dangling_ref(tmp_path):
    spec = {
        "styles": [
            {
                "name": "我的标题",
                "is_heading": True,
                "outline_level": 0,
                "based_on": "Heading 1",
                "east_asia_font": "黑体",
                "size": "三号",
            }
        ]
    }
    out = tmp_path / "t.docx"
    make_template.build_template(spec, str(out))
    assert not _dangling_refs(_xml(str(out)))


# ---------------------------------------------------------------------------
# 字号 / 缩进 / 字符样式换算
# ---------------------------------------------------------------------------
@pytest.mark.parametrize("size,half", [("小四", "24"), ("三号", "32"), ("五号", "21")])
def test_font_size_half_points(size, half):
    doc = Document()
    run = doc.add_paragraph().add_run("测试")
    make_template._apply_char_format(run._r.get_or_add_rPr(), {"size": size})
    rPr = run._r.find(qn("w:rPr"))
    assert rPr.find(qn("w:sz")).get(qn("w:val")) == half


def test_first_line_indent_chars():
    doc = Document()
    p = doc.add_paragraph()
    make_template._set_indent(p._p.get_or_add_pPr(), {"first_line_indent_chars": 2})
    ind = p._p.get_or_add_pPr().find(qn("w:ind"))
    assert ind.get(qn("w:firstLineChars")) == "200"
    assert ind.get(qn("w:firstLine")) == "0"


def test_character_style_superscript(tmp_path):
    spec = {
        "styles": [
            {"name": "引文标注", "type": "character", "size": "小四", "superscript": True}
        ]
    }
    out = tmp_path / "t.docx"
    make_template.build_template(spec, str(out))
    doc = Document(str(out))
    rPr = doc.styles["引文标注"].element.get_or_add_rPr()
    va = rPr.find(qn("w:vertAlign"))
    assert va is not None and va.get(qn("w:val")) == "superscript"


# ---------------------------------------------------------------------------
# 样式裁剪：样式库只留必需的，编号定义只留被引用的
# ---------------------------------------------------------------------------
def test_styles_pruned_to_essentials(tmp_path):
    spec = json.loads((SCHOOLS / "中国计量大学.json").read_text("utf-8"))
    out = tmp_path / "cjlu.docx"
    make_template.build_template(spec, str(out))
    doc = Document(str(out))
    names = {s.name for s in doc.styles}
    assert len(doc.styles) <= 32  # 24 个论文样式 + 少量 Word 必需内置
    for expected in ("正文", "章标题", "引文标注", "参考文献"):
        assert expected in names


def test_numbering_pruned_to_used(tmp_path):
    spec = json.loads((SCHOOLS / "中国计量大学.json").read_text("utf-8"))
    out = tmp_path / "cjlu.docx"
    make_template.build_template(spec, str(out))

    num_xml = _xml(str(out), "word/numbering.xml")
    abstracts = re.findall(r'<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"', num_xml)
    nums = re.findall(r'<w:num\b[^>]*w:numId="(\d+)"', num_xml)
    assert len(abstracts) == 1, f"应只剩 1 组 abstractNum，实际 {abstracts}"
    assert len(nums) == 1, f"应只剩 1 个 num，实际 {nums}"
    # 标题样式确实引用了这个 numId（styles.xml 里 numId 是 w:val 属性）
    assert f'w:numId w:val="{nums[0]}"' in _xml(str(out))


def test_numbering_valid_across_builds(tmp_path):
    """同一进程连续生成多次：每份文档编号自洽、样式引用可解析。"""
    spec = json.loads((SCHOOLS / "中国计量大学.json").read_text("utf-8"))
    outs = []
    for i in range(3):
        out = tmp_path / f"t{i}.docx"
        make_template.build_template(spec, str(out))
        outs.append(out)

    for out in outs:
        num_xml = _xml(str(out), "word/numbering.xml")
        abstracts = re.findall(r'<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"', num_xml)
        nums = re.findall(r'<w:num\b[^>]*w:numId="(\d+)"', num_xml)
        assert len(abstracts) == 1 and len(nums) == 1, (abstracts, nums)
        assert f'w:numId w:val="{nums[0]}"' in _xml(str(out))
        assert not _dangling_refs(_xml(str(out)))


# ---------------------------------------------------------------------------
# 标题样式：有大纲级别 + 编号
# ---------------------------------------------------------------------------
def test_heading_styles_have_outline_and_numbering(tmp_path):
    spec = json.loads((SCHOOLS / "上海交通大学.json").read_text("utf-8"))
    out = tmp_path / "sjtu.docx"
    make_template.build_template(spec, str(out))
    doc = Document(str(out))
    for st in doc.styles:
        if st.name in ("章标题", "节标题", "条标题"):
            pPr = st.element.find(qn("w:pPr"))
            assert pPr is not None, f"{st.name} 缺 pPr"
            assert pPr.find(qn("w:outlineLvl")) is not None, f"{st.name} 缺大纲级别"
            numPr = pPr.find(qn("w:numPr"))
            assert numPr is not None, f"{st.name} 缺编号"
            num_id = numPr.find(qn("w:numId")).get(qn("w:val"))
            assert num_id and num_id != "0", f"{st.name} 编号异常"


# ---------------------------------------------------------------------------
# 无编号规范：默认模板自带的编号定义被全部裁剪
# ---------------------------------------------------------------------------
def test_no_numbering_spec_prunes_all_numbering(tmp_path):
    spec = {"normal": {"size": "小四"}, "styles": [{"name": "正文", "size": "小四"}]}
    out = tmp_path / "plain.docx"
    make_template.build_template(spec, str(out))
    num_xml = _xml(str(out), "word/numbering.xml")
    assert not re.findall(r"<w:abstractNum\b", num_xml)
    assert not re.findall(r"<w:num\b", num_xml)


# ---------------------------------------------------------------------------
# 页眉 / 页脚 / 目录域（header / footer / toc 字段）
# ---------------------------------------------------------------------------
def test_header_footer_and_toc_from_generic_spec(tmp_path):
    spec = json.loads((SCHOOLS / "通用模板.json").read_text("utf-8"))
    out = tmp_path / "ty.docx"
    make_template.build_template(spec, str(out))
    doc = Document(str(out))
    section = doc.sections[0]

    # 页眉：文字 + 套用「页眉」字符样式
    hp = section.header.paragraphs[0]
    assert "大学学位论文" in hp.text
    assert hp.runs[0].style.name == "页眉"

    # 页脚：PAGE 页码域 + 套用「页码」样式
    fp = section.footer.paragraphs[0]
    assert "PAGE" in fp._p.xml
    assert fp.runs[0].style.name == "页码"

    # 目录域：TOC 指令 + 打开自动更新域
    body = doc.element.xml
    assert 'TOC' in body and '\\o "1-3"' in body
    assert re.search(r'<w:updateFields w:val="true"/>', _xml(str(out), "word/settings.xml"))


def test_toc_only_spec(tmp_path):
    spec = {"toc": {"title": "目  录", "levels": "2-3"}, "styles": []}
    out = tmp_path / "toc.docx"
    make_template.build_template(spec, str(out))
    doc = Document(str(out))
    assert 'TOC' in doc.element.xml and '\\o "2-3"' in doc.element.xml
    assert '右键' in "".join(p.text for p in doc.paragraphs)
    assert re.search(r'<w:updateFields w:val="true"/>', _xml(str(out), "word/settings.xml"))


def test_no_header_footer_when_absent(tmp_path):
    spec = json.loads((SCHOOLS / "中国计量大学.json").read_text("utf-8"))
    out = tmp_path / "cjlu.docx"
    make_template.build_template(spec, str(out))
    with zipfile.ZipFile(str(out)) as z:
        assert not [n for n in z.namelist() if "header" in n or "footer" in n]


# ---------------------------------------------------------------------------
# 规范校验（validate_spec）
# ---------------------------------------------------------------------------
def test_validate_spec_reports_problems():
    spec = {
        "unknown_top": 1,
        "page": {"foo": 1},
        "numbering": {"style": "bogus"},
        "styles": [
            {"name": "正文", "size": "小四"},
            {"name": "正文", "size": "not-a-size", "align": "diagonal", "type": "table"},
            {"size": "五号"},
        ],
    }
    problems = make_template.validate_spec(spec)
    levels = {lv for lv, _ in problems}
    assert "error" in levels
    msgs = " | ".join(m for _, m in problems)
    assert "未知顶层字段" in msgs and "unknown_top" in msgs
    assert "page" in msgs and "foo" in msgs
    assert "bogus" in msgs
    assert "样式名重复" in msgs
    assert "无法识别" in msgs and "not-a-size" in msgs
    assert "对齐方式" in msgs and "diagonal" in msgs
    assert "type 必须" in msgs
    assert "styles[3]" in msgs and "缺少 name" in msgs
    assert any(lv == "warning" for lv, _ in problems)


def test_validate_spec_clean_for_all_schools():
    for spec_path in SCHOOLS.glob("*.json"):
        spec = json.loads(spec_path.read_text("utf-8"))
        problems = make_template.validate_spec(spec)
        errors = [m for lv, m in problems if lv == "error"]
        assert not errors, f"{spec_path.name}: {errors}"
