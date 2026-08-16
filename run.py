# -*- coding: utf-8 -*-
"""论文格式模板工具 —— 交互式入口。

用法：
    python run.py                     # 列出学校菜单，选号生成
    python run.py 中国计量大学         # 直接按学校名生成
    python run.py 中国计量大学 输出.docx  # 指定输出文件名
    python run.py --spec 自定义.json   # 用自定义格式规范生成
    python run.py --validate 自定义.json  # 只校验规范，不生成

学校配置放在 schools/ 目录，每个学校一个 JSON；新增学校时把 JSON 放进去，
菜单会自动识别。
"""

import glob
import json
import os
import sys

import make_template

HERE = os.path.dirname(os.path.abspath(__file__))


def _schools_dir():
    """定位 schools/ 目录。

    打包成 exe 后：
    1. 优先用 exe 旁边的 schools/（用户可放自己的学校 JSON 扩展）；
    2. 否则用打进 exe 的内置 schools/（sys._MEIPASS 解包目录）。
    开发模式下就是脚本旁的 schools/。
    """
    if getattr(sys, "frozen", False):
        side = os.path.join(os.path.dirname(sys.executable), "schools")
        if os.path.isdir(side):
            return side
        meipass = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
        return os.path.join(meipass, "schools")
    return os.path.join(HERE, "schools")


def _school_name(path):
    return os.path.splitext(os.path.basename(path))[0]


def _list_schools():
    paths = sorted(glob.glob(os.path.join(_schools_dir(), "*.json")))
    return paths


def _print_menu(paths):
    print("=" * 46)
    print("  论文格式模板生成工具")
    print("=" * 46)
    print("可用学校格式规范：")
    for i, p in enumerate(paths, 1):
        print(f"  {i}. {_school_name(p)}")
    print("  0. 退出")
    print("-" * 46)


def _choose(paths):
    while True:
        raw = input("请输入序号（回车选 1）：").strip()
        if raw == "":
            return 0
        if raw == "0":
            return None
        try:
            idx = int(raw) - 1
            if 0 <= idx < len(paths):
                return idx
        except ValueError:
            pass
        print(f"输入无效，请输入 1~{len(paths)} 之间的序号。")


def _print_problems(problems):
    for level, msg in problems:
        print(f"[{level.upper()}] {msg}")


def _generate(spec_path, out_path):
    print(f"正在生成：{_school_name(spec_path)}")
    spec = _load_spec(spec_path)
    # 生成前先校验，字段拼错/取值非法时给出提示（有 error 也不阻断，见 --validate）
    _print_problems(make_template.validate_spec(spec))
    make_template.build_template(spec, out_path)
    print(f"完成 → {out_path}")


def _load_spec(spec_path):
    """读取规范 JSON。用 utf-8-sig 兼容记事本等写出的带 BOM 文件。"""
    try:
        with open(spec_path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        print(f"错误：无法解析规范文件 {spec_path}：{e}")
        raise SystemExit(2)


def _validate(argv):
    """--validate <spec.json>：只校验规范结构，不生成模板。"""
    if "--validate" not in argv:
        return None
    i = argv.index("--validate")
    if i + 1 >= len(argv):
        print("错误：--validate 后需要跟 JSON 路径")
        return 2
    spec_path = argv[i + 1]
    if not os.path.exists(spec_path):
        print(f"错误：找不到规范文件 {spec_path}")
        return 2
    problems = make_template.validate_spec(_load_spec(spec_path))
    if not problems:
        print("校验通过：未发现问题。")
        return 0
    _print_problems(problems)
    return 2 if any(level == "error" for level, _ in problems) else 0


def _find_school(name):
    """按名称（可省略「大学」等）匹配学校配置，返回路径或 None。"""
    paths = _list_schools()
    for p in paths:
        n = _school_name(p)
        if n == name or name in n or n in name:
            return p
    return None


def main(argv):
    # 只校验规范（--validate 路径）
    rc = _validate(argv)
    if rc is not None:
        return rc

    # 自定义规范：--spec 路径
    if "--spec" in argv:
        i = argv.index("--spec")
        if i + 1 >= len(argv):
            print("错误：--spec 后需要跟 JSON 路径")
            return 2
        spec_path = argv[i + 1]
        if not os.path.exists(spec_path):
            print(f"错误：找不到规范文件 {spec_path}")
            return 2
        out_path = argv[i + 2] if i + 2 < len(argv) else (
            _school_name(spec_path) + "论文格式模板.docx"
        )
        _generate(spec_path, out_path)
        return 0

    paths = _list_schools()
    if not paths:
        print("错误：schools/ 目录下没有找到任何格式规范 JSON。")
        return 2

    # 带学校名参数：直接生成
    if len(argv) >= 2:
        spec_path = _find_school(argv[1])
        if spec_path is None:
            print(f"未找到学校「{argv[1]}」。可用学校：")
            for p in paths:
                print(f"  - {_school_name(p)}")
            return 2
        out_path = argv[2] if len(argv) >= 3 else (
            _school_name(spec_path) + "论文格式模板.docx"
        )
        _generate(spec_path, out_path)
        return 0

    # 无参数：交互式菜单
    _print_menu(paths)
    idx = _choose(paths)
    if idx is None:
        print("已退出。")
        return 0
    spec_path = paths[idx]
    out_path = _school_name(spec_path) + "论文格式模板.docx"
    _generate(spec_path, out_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
