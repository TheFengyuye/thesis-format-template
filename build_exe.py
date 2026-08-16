# -*- coding: utf-8 -*-
"""论文格式模板工具 - 打包成单文件 exe。

用法：
    python build_exe.py            # 产物：dist/论文格式工具.exe（图形界面版）

说明：
    - 入口是 gui.py（customtkinter 图形界面，--windowed 无控制台窗口）；
    - schools/ 与 assets/ 打进 exe；exe 旁边放一个 schools/ 目录可
      覆盖/扩充学校列表；
    - 用 Python 写打包逻辑而不是 .bat/.ps1，避免 Windows 控制台代码页
      把 UTF-8 中文（exe 名等）解析乱码的问题。
"""

import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def main():
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--windowed",
        "--name", "论文格式工具",
        "--icon", os.path.join(HERE, "assets", "icon.ico"),
        "--add-data", os.path.join(HERE, "schools") + ";schools",
        "--add-data", os.path.join(HERE, "assets") + ";assets",
        "--collect-all", "customtkinter",
        "--collect-data", "docx",
        "--exclude-module", "PIL",  # GUI 不用 PIL 图片，排除可瘦身约 6MB
        os.path.join(HERE, "gui.py"),
    ]
    print(">>> PyInstaller", " ".join(cmd[2:]))
    return subprocess.run(cmd, cwd=HERE).returncode


if __name__ == "__main__":
    sys.exit(main())
