# -*- coding: utf-8 -*-
"""论文格式模板工具 —— 交互式入口。

用法：
    python run.py                     # 列出学校菜单，选号生成
    python run.py 中国计量大学         # 直接按学校名生成
    python run.py 中国计量大学 输出.docx  # 指定输出文件名
    python run.py --spec 自定义.json   # 用自定义格式规范生成

学校配置放在 schools/ 目录，每个学校一个 JSON；新增学校时把 JSON 放进去，
菜单会自动识别。
"""

import glob
import json
import os
import sys

import make_template

HERE = os.path.dirname(os.path.abspath(__file__))
SCHOOLS_DIR = os.path.join(HERE, "schools")


def _school_name(path):
    return os.path.splitext(os.path.basename(path))[0]


def _list_schools():
    paths = sorted(glob.glob(os.path.join(SCHOOLS_DIR, "*.json")))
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


def _generate(spec_path, out_path):
    print(f"正在生成：{_school_name(spec_path)}")
    make_template.build_template(
        _load_spec(spec_path), out_path
    )
    print(f"完成 → {out_path}")


def _load_spec(spec_path):
    with open(spec_path, "r", encoding="utf-8") as f:
        return json.load(f)


def _find_school(name):
    """按名称（可省略「大学」等）匹配学校配置，返回路径或 None。"""
    paths = _list_schools()
    for p in paths:
        n = _school_name(p)
        if n == name or name in n or n in name:
            return p
    return None


def main(argv):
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
