# -*- coding: utf-8 -*-
"""论文格式模板生成工具 —— 图形界面版。

界面完整还原开源便签应用「花笺」(floral-notepaper, MIT) 的页面设计：
    「纸·墨·竹」主题：米白纸底 / 暖纸次级表面 / 墨色文字 / 竹绿强调；
    侧边栏（搜索框 + 操作按钮 + 列表 + 等宽小字标签）；
    编辑器（24px 圆角工具按钮 + 滑动高亮按钮组 + 20px 粗体标题 +
    等宽状态行 + 无边框编辑区 / 分栏预览）。

功能流程：
    ① 导入要求 → ② 规范确认 → ③ 输出设置 → ④ 写作编辑 → ⑤ 生成结果
写作编辑支持 Markdown、样式格式刷（选中多段批量套用）、分栏实时预览、
导出套用命名样式的 Word 文档。

用法：python gui.py
依赖：pip install customtkinter pypdf
"""

import json
import os
import sys
import time
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

import extractor
import make_template
import md_editor
import run as run_cli

APP_TITLE = "论文格式模板生成工具"
HERE = os.path.dirname(os.path.abspath(__file__))

FILE_TYPES = [
    ("要求文档", "*.docx *.pdf *.txt *.md"),
    ("Word 文档", "*.docx"),
    ("PDF 文档", "*.pdf"),
    ("纯文本", "*.txt *.md"),
    ("所有文件", "*.*"),
]

# ---------------------------------------------------------------------------
# 「纸·墨·竹」配色（(浅色, 深色) 元组，主题切换自动生效）
# ---------------------------------------------------------------------------
PAPER = ("#f6f3ec", "#222120")          # 米白纸 —— 窗口背景
PAPER_WARM = ("#f0ebe0", "#2c2a27")     # 暖纸 —— 次级表面/输入框底
PAPER_DEEP = ("#e8e1d3", "#3c3935")     # 深纸 —— 边框/分隔线
INK = ("#1a1a18", "#e5e1da")            # 墨 —— 主文字
INK_SOFT = ("#3d3d38", "#b5b1a8")       # 次级文字
INK_FAINT = ("#8a8a80", "#928f87")      # 弱文字（小标签）
INK_GHOST = ("#b8b8ae", "#706d67")      # 占位文字
BAMBOO = ("#2d5a3d", "#4faa70")         # 竹绿 —— 强调/选中
BAMBOO_LIGHT = ("#3a7a52", "#5fc085")   # 亮竹绿 —— hover
BAMBOO_MIST = ("#e8f0eb", "#1c2e22")    # 竹绿浅底 —— 选中背景
CLOUD = ("#ffffff", "#1a1917")          # 白色表面 —— 卡片/滑块
DANGER = ("#c45c4a", "#e87462")         # 陶土红 —— 错误
AMBER = ("#b8860b", "#d4a948")          # 琥珀 —— 未保存


def _resource_path(rel):
    base = getattr(sys, "_MEIPASS", HERE)
    return os.path.join(base, rel)


def _writable_schools_dir():
    d = run_cli._schools_dir()
    probe = os.path.join(d, ".write_probe")
    try:
        with open(probe, "w", encoding="utf-8") as f:
            f.write("")
        os.remove(probe)
        return d
    except OSError:
        base = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else HERE
        side = os.path.join(base, "schools")
        os.makedirs(side, exist_ok=True)
        return side


# ---------------------------------------------------------------------------
# 花笺式「滑动高亮按钮组」（纸暖底 + 白色滑块 + 竹绿选中文字）
# ---------------------------------------------------------------------------
class SlidingButtonGroup(ctk.CTkFrame):
    def __init__(self, master, options, command, height=30, font_size=11,
                 btn_width=56, **kwargs):
        super().__init__(master, fg_color=PAPER_WARM, corner_radius=8,
                         border_width=1, border_color=PAPER_DEEP, **kwargs)
        self._command = command
        self._value = None
        self._slider_x = None
        self._buttons = {}
        # 滑块先建（在按钮下层）；宽高由 configure 设置，place 只动 x
        self._slider = ctk.CTkFrame(self, corner_radius=6, fg_color=CLOUD,
                                    width=btn_width, height=height - 4)
        for col, (value, label) in enumerate(options):
            btn = ctk.CTkButton(
                self, text=label, width=btn_width, height=height - 4, corner_radius=6,
                fg_color="transparent", hover_color=PAPER_WARM,
                text_color=INK_GHOST, font=ctk.CTkFont(size=font_size),
                command=lambda v=value: self.set(v),
            )
            btn.grid(row=0, column=col, padx=2, pady=2)
            self._buttons[value] = btn
        if options:
            self.set(options[0][0], animate=False, emit=False)

    def set(self, value, animate=True, emit=True):
        self._value = value
        for v, btn in self._buttons.items():
            active = v == value
            btn.configure(
                text_color=BAMBOO if active else INK_GHOST,
                font=ctk.CTkFont(size=11, weight="bold" if active else "normal"),
            )
        if emit and self._command:
            self._command(value)
        self._animate(value, animate)

    def _animate(self, value, animate, duration=0.2):
        btn = self._buttons[value]
        self.update_idletasks()
        target_x = btn.winfo_x()
        if self._slider_x is None:
            self._slider.configure(width=btn.winfo_width(), height=btn.winfo_height())
            self._slider.place(x=target_x, y=btn.winfo_y())
            self._slider_x = target_x
            return
        if not animate:
            self._slider.place(x=target_x, y=btn.winfo_y())
            self._slider_x = target_x
            return
        start_x = self._slider_x
        start_y = btn.winfo_y()
        t0 = time.monotonic()

        def tick():
            t = min(1.0, (time.monotonic() - t0) / duration)
            e = 1 - (1 - t) ** 3
            self._slider.place(x=start_x + (target_x - start_x) * e, y=start_y)
            if t < 1:
                self.after(16, tick)
            else:
                self._slider_x = target_x

        tick()

    def get(self):
        return self._value


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1120x820")
        self.minsize(900, 680)
        self.configure(fg_color=PAPER)

        icon = _resource_path(os.path.join("assets", "icon.ico"))
        if os.path.exists(icon):
            try:
                self.iconbitmap(icon)
            except Exception:
                pass

        self.schools = []
        self.imported_text = ""
        self.imported_src = None
        self.import_mode = tk.BooleanVar(value=False)
        self._box_mode = None
        self.last_out = None
        self._page = None
        self._editor_spec = {}
        self._preview_job = None
        self._doc_saved = True
        self._load_schools()
        self._build_ui()

    # ------------------------------------------------------------------
    # 数据
    # ------------------------------------------------------------------
    def _load_schools(self):
        self.schools = [(run_cli._school_name(p), p) for p in run_cli._list_schools()]

    # ------------------------------------------------------------------
    # 界面骨架：花笺式侧边栏 + 内容区
    # ------------------------------------------------------------------
    def _build_ui(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # —— 左侧边栏（花笺：paper 半透明底 + 右分隔线）——
        nav = ctk.CTkFrame(self, width=236, corner_radius=0, fg_color=PAPER)
        nav.grid(row=0, column=0, sticky="nsw")
        nav.grid_propagate(False)
        nav.grid_columnconfigure(0, weight=1)
        sep = ctk.CTkFrame(self, width=1, fg_color=PAPER_DEEP)
        sep.grid(row=0, column=0, sticky="nse", padx=(236, 0))

        # 应用标识（花笺：名称 + 等宽副标）
        ctk.CTkLabel(
            nav, text=APP_TITLE, font=ctk.CTkFont(size=15, weight="bold"),
            text_color=INK, anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=18, pady=(24, 0))
        ctk.CTkLabel(
            nav, text="论文格式 · 一键生成", font=ctk.CTkFont(family="Consolas", size=10),
            text_color=INK_FAINT, anchor="w",
        ).grid(row=1, column=0, sticky="ew", padx=18, pady=(2, 16))

        # 导航（花笺：列表项 hover 纸色，选中白色滑块 + 竹绿文字）
        self._nav_slider = ctk.CTkFrame(nav, width=200, height=36, corner_radius=8, fg_color=CLOUD)
        self._slider_pos = None
        self._nav_buttons = {}
        items = [("import", "① 导入要求"), ("spec", "② 规范确认"),
                 ("output", "③ 输出设置"), ("edit", "④ 写作编辑"),
                 ("result", "⑤ 生成结果")]
        for i, (key, label) in enumerate(items):
            btn = ctk.CTkButton(
                nav, text=label, anchor="w", height=36, corner_radius=8,
                fg_color="transparent", text_color=INK_FAINT, hover_color=PAPER_WARM,
                font=ctk.CTkFont(size=12),
                command=lambda k=key: self._switch_page(k),
            )
            btn.grid(row=2 + i, column=0, sticky="ew", padx=18, pady=2)
            self._nav_buttons[key] = btn

        # 学校规范列表（花笺笔记列表：搜索框 + hover/选中竹绿浅底）
        ctk.CTkLabel(
            nav, text="SCHOOLS", font=ctk.CTkFont(family="Consolas", size=9),
            text_color=INK_GHOST, anchor="w",
        ).grid(row=7, column=0, sticky="ew", padx=20, pady=(18, 4))
        self.school_search = ctk.CTkEntry(
            nav, height=28, corner_radius=8, font=ctk.CTkFont(size=12),
            fg_color=PAPER_WARM, text_color=INK, border_width=1, border_color=PAPER_DEEP,
            placeholder_text="搜索学校…",
        )
        self.school_search.grid(row=8, column=0, sticky="ew", padx=18, pady=(0, 6))
        self.school_search.bind("<KeyRelease>", lambda e: self._filter_schools())
        self._school_list = ctk.CTkScrollableFrame(nav, height=110, fg_color="transparent")
        self._school_list.grid(row=9, column=0, sticky="ew", padx=10)
        self._school_list.grid_columnconfigure(0, weight=1)
        self._school_buttons = {}
        self._active_school = None
        for name, _path in self.schools:
            btn = ctk.CTkButton(
                self._school_list, text=name, anchor="w", height=28, corner_radius=6,
                fg_color="transparent", text_color=INK_SOFT, hover_color=BAMBOO_MIST,
                font=ctk.CTkFont(size=12),
                command=lambda n=name: self._open_school(n),
            )
            btn.grid(row=len(self._school_buttons), column=0, sticky="ew", padx=2, pady=1)
            self._school_buttons[name] = btn

        # 底部：主题（花笺滑动按钮组）+ 操作按钮
        ctk.CTkLabel(
            nav, text="主题", font=ctk.CTkFont(size=10), text_color=INK_FAINT, anchor="w",
        ).grid(row=10, column=0, sticky="ew", padx=20, pady=(14, 4))
        self.theme_group = SlidingButtonGroup(
            nav, [("系统", "系统"), ("浅色", "浅色"), ("深色", "深色")],
            self._change_theme, height=28, font_size=11,
        )
        self.theme_group.grid(row=11, column=0, sticky="ew", padx=18, pady=(0, 10))
        ctk.CTkButton(
            nav, text="导入要求文件…", height=32, corner_radius=8,
            font=ctk.CTkFont(size=12), fg_color=BAMBOO, hover_color=BAMBOO_LIGHT,
            text_color=CLOUD, command=self._pick_import_file,
        ).grid(row=12, column=0, sticky="ew", padx=18, pady=(6, 8))
        ctk.CTkLabel(
            nav, text="v1.0 · 纸墨竹", font=ctk.CTkFont(family="Consolas", size=9),
            text_color=INK_GHOST, anchor="w",
        ).grid(row=13, column=0, sticky="ew", padx=20, pady=(0, 14))

        # —— 右侧内容区（五页，切换 tkraise）——
        self.content = ctk.CTkFrame(self, corner_radius=0, fg_color=PAPER)
        self.content.grid(row=0, column=1, sticky="nsew")
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)

        self.pages = {}
        self.pages["import"] = self._build_import_page(self.content)
        self.pages["spec"] = self._build_spec_page(self.content)
        self.pages["output"] = self._build_output_page(self.content)
        self.pages["edit"] = self._build_editor_page(self.content)
        self.pages["result"] = self._build_result_page(self.content)
        for page in self.pages.values():
            page.grid(row=0, column=0, sticky="nsew")

        self._switch_page("import")

    def _page_header(self, parent, title, subtitle):
        head = ctk.CTkFrame(parent, fg_color="transparent")
        head.pack(fill="x", pady=(26, 14))
        ctk.CTkLabel(
            head, text=title, font=ctk.CTkFont(size=20, weight="bold"), text_color=INK,
        ).pack(anchor="w")
        ctk.CTkLabel(
            head, text=subtitle, font=ctk.CTkFont(family="Consolas", size=10),
            text_color=INK_FAINT,
        ).pack(anchor="w", pady=(4, 0))

    def _card(self, parent):
        return ctk.CTkFrame(
            parent, corner_radius=12, fg_color=CLOUD,
            border_width=1, border_color=PAPER_DEEP,
        )

    def _ghost_button(self, parent, text, width, command, disabled=False):
        return ctk.CTkButton(
            parent, text=text, width=width, height=30, corner_radius=8,
            font=ctk.CTkFont(size=12), fg_color="transparent",
            border_width=1, border_color=PAPER_DEEP, text_color=INK_SOFT,
            hover_color=BAMBOO_MIST,
            state="disabled" if disabled else "normal", command=command,
        )

    # ---------------- ① 导入要求 ----------------
    def _build_import_page(self, parent):
        page = ctk.CTkFrame(parent, fg_color="transparent")
        self._page_header(page, "导入学校格式要求",
                          "// 导入学校论文格式要求文档，自动提取格式规范")

        card = self._card(page)
        card.pack(fill="x", padx=4, pady=(0, 16))
        card.grid_columnconfigure(0, weight=1)
        self.import_btn = ctk.CTkButton(
            card, text="选择要求文件…", height=44, corner_radius=10,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color=BAMBOO, hover_color=BAMBOO_LIGHT, text_color=CLOUD,
            command=self._pick_import_file,
        )
        self.import_btn.grid(row=0, column=0, sticky="ew", padx=28, pady=(26, 10))
        self.import_status = ctk.CTkLabel(
            card, text="尚未导入文件（可直接用左侧学校规范）",
            font=ctk.CTkFont(size=12), text_color=INK_FAINT,
        )
        self.import_status.grid(row=1, column=0, sticky="n", padx=28, pady=(4, 6))
        self.view_text_btn = ctk.CTkButton(
            card, text="查看提取到的原文", height=32, corner_radius=8,
            font=ctk.CTkFont(size=12), fg_color="transparent",
            border_width=1, border_color=PAPER_DEEP, text_color=INK_SOFT,
            hover_color=BAMBOO_MIST, state="disabled", command=self._view_source_text,
        )
        self.view_text_btn.grid(row=2, column=0, padx=28, pady=(2, 10))
        ctk.CTkLabel(
            card, text="支持 .docx / .pdf / .txt / .md —— 自动提取字体、字号、行距、缩进、"
                       "对齐、页边距、标题层级等；扫描件 PDF 请先转成文字版。",
            font=ctk.CTkFont(size=11), text_color=INK_GHOST, justify="left",
        ).grid(row=3, column=0, sticky="w", padx=28, pady=(0, 22))

        tip = ctk.CTkFrame(page, corner_radius=10, fg_color=BAMBOO_MIST)
        tip.pack(fill="x", padx=4)
        ctk.CTkLabel(
            tip, text="没有要求文档？左侧「SCHOOLS」列表里有内置学校规范，点一下即用。",
            font=ctk.CTkFont(size=12), text_color=BAMBOO, justify="left",
        ).pack(anchor="w", padx=16, pady=12)
        return page

    # ---------------- ② 规范确认 ----------------
    def _build_spec_page(self, parent):
        page = ctk.CTkFrame(parent, fg_color="transparent")
        self._page_header(page, "格式规范", "// 提取结果可直接编辑，确认后去 ③ 或 ④")

        mode = ctk.CTkFrame(page, fg_color="transparent")
        mode.pack(fill="x", pady=(0, 10))
        mode.grid_columnconfigure(0, weight=1)
        self.radio_import = ctk.CTkRadioButton(
            mode, text="从导入文件提取", variable=self.import_mode, value=True,
            command=self._on_mode_change, font=ctk.CTkFont(size=13),
            text_color=INK_SOFT, fg_color=BAMBOO, hover_color=BAMBOO_LIGHT,
        )
        self.radio_import.grid(row=0, column=0, sticky="w")
        self.radio_builtin = ctk.CTkRadioButton(
            mode, text="用内置学校", variable=self.import_mode, value=False,
            command=self._on_mode_change, font=ctk.CTkFont(size=13),
            text_color=INK_SOFT, fg_color=BAMBOO, hover_color=BAMBOO_LIGHT,
        )
        self.radio_builtin.grid(row=0, column=1, padx=(16, 0))
        self.school_menu = ctk.CTkOptionMenu(
            mode, values=[n for n, _ in self.schools] or ["（无学校规范）"],
            font=ctk.CTkFont(size=12), width=190, height=32,
            fg_color=CLOUD, button_color=PAPER_WARM, button_hover_color=PAPER_DEEP,
            text_color=INK_SOFT, dropdown_fg_color=CLOUD,
            dropdown_hover_color=BAMBOO_MIST, dropdown_text_color=INK_SOFT,
            command=self._on_school_change,
        )
        self.school_menu.grid(row=0, column=2, padx=(12, 0))
        if self.schools:
            self.school_menu.set(self.schools[0][0])

        self.spec_box = ctk.CTkTextbox(
            page, wrap="none", font=ctk.CTkFont(family="Consolas", size=13),
            fg_color=CLOUD, text_color=INK_SOFT, border_width=1, border_color=PAPER_DEEP,
            corner_radius=10,
        )
        self.spec_box.pack(fill="both", expand=True, padx=4, pady=(10, 0))

        tools = ctk.CTkFrame(page, fg_color="transparent")
        tools.pack(fill="x", pady=(10, 0))
        tools.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            tools, text="将当前规范存入 schools/，供以后一键选用",
            font=ctk.CTkFont(size=11), text_color=INK_GHOST,
        ).grid(row=0, column=0, sticky="w")
        self.reextract_btn = self._ghost_button(tools, "重新提取", 90, self._extract_and_fill, True)
        self.reextract_btn.grid(row=0, column=1, padx=6)
        self.save_school_btn = self._ghost_button(tools, "保存为学校规范…", 150, self._save_as_school, True)
        self.save_school_btn.grid(row=0, column=2)
        return page

    # ---------------- ③ 输出设置 ----------------
    def _build_output_page(self, parent):
        page = ctk.CTkFrame(parent, fg_color="transparent")
        self._page_header(page, "输出设置", "// 文件名与保存位置")

        card = self._card(page)
        card.pack(fill="x", padx=4)
        card.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(
            card, text="文件名", font=ctk.CTkFont(size=12), text_color=INK_FAINT,
        ).grid(row=0, column=0, sticky="w", padx=(24, 10), pady=(22, 8))
        self.filename_entry = ctk.CTkEntry(
            card, height=36, corner_radius=8, font=ctk.CTkFont(size=13),
            fg_color=PAPER, text_color=INK, border_width=1, border_color=PAPER_DEEP,
        )
        self.filename_entry.grid(row=0, column=1, columnspan=2, sticky="ew", padx=10, pady=(22, 8))
        ctk.CTkLabel(
            card, text="保存到", font=ctk.CTkFont(size=12), text_color=INK_FAINT,
        ).grid(row=1, column=0, sticky="w", padx=(24, 10), pady=(0, 8))
        self.dir_var = ctk.StringVar(value=os.getcwd())
        self.dir_entry = ctk.CTkEntry(
            card, textvariable=self.dir_var, height=36, corner_radius=8,
            font=ctk.CTkFont(size=12), fg_color=PAPER, text_color=INK_SOFT,
            border_width=1, border_color=PAPER_DEEP,
        )
        self.dir_entry.grid(row=1, column=1, sticky="ew", padx=10, pady=(0, 8))
        ctk.CTkButton(
            card, text="浏览…", width=76, height=34, corner_radius=8,
            font=ctk.CTkFont(size=12), fg_color="transparent", border_width=1,
            border_color=PAPER_DEEP, text_color=INK_SOFT, hover_color=BAMBOO_MIST,
            command=self._pick_dir,
        ).grid(row=1, column=2, padx=(4, 24), pady=(0, 8))
        self.gen_btn = ctk.CTkButton(
            card, text="生成模板", height=46, corner_radius=10,
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color=BAMBOO, hover_color=BAMBOO_LIGHT, text_color=CLOUD,
            command=self._generate,
        )
        self.gen_btn.grid(row=2, column=0, columnspan=3, sticky="ew", padx=24, pady=(16, 24))
        return page

    # ---------------- ④ 写作编辑（花笺式） ----------------
    def _build_editor_page(self, parent):
        page = ctk.CTkFrame(parent, fg_color="transparent")

        # 工具行：markdown 快捷按钮（左）· 视图滑动按钮组（右）
        bar = ctk.CTkFrame(page, fg_color="transparent")
        bar.pack(fill="x", padx=6, pady=(18, 6))
        bar.grid_columnconfigure(1, weight=1)
        md_tools = ctk.CTkFrame(bar, fg_color="transparent")
        md_tools.grid(row=0, column=0, sticky="w")
        for i, (label, before, after, sample, title) in enumerate([
            ("B", "**", "**", "粗体", "加粗"), ("I", "*", "*", "斜体", "斜体"),
            ("H", "## ", "", "标题", "标题"), ("•", "- ", "", "列表项", "列表"),
            ("❝", "> ", "", "引用", "引用"), ("</>", "```\n", "\n```", "代码", "代码块"),
        ]):
            ctk.CTkButton(
                md_tools, text=label, width=26, height=26, corner_radius=7,
                font=ctk.CTkFont(size=11, weight="bold"), fg_color="transparent",
                text_color=INK_GHOST, hover_color=PAPER_WARM,
                command=lambda b=before, a=after, s=sample: self._md_insert(b, a, s),
            ).grid(row=0, column=i, padx=1)
        self.view_group = SlidingButtonGroup(
            bar, [("编辑", "编辑"), ("分栏", "分栏"), ("预览", "预览")],
            self._set_editor_view, height=28, font_size=11,
        )
        self.view_group.grid(row=0, column=2, sticky="e", padx=(12, 0))

        # 样式格式刷工具栏（横向滚动）
        self.style_bar = ctk.CTkScrollableFrame(
            page, orientation="horizontal", height=38,
            fg_color=CLOUD, corner_radius=10,
            border_width=1, border_color=PAPER_DEEP,
        )
        self.style_bar.pack(fill="x", padx=6, pady=(0, 4))

        # 标题行：20px 粗体标题 + 等宽状态行（花笺）
        self.title_entry = ctk.CTkEntry(
            page, height=40, font=ctk.CTkFont(size=20, weight="bold"),
            fg_color="transparent", border_width=0, text_color=INK,
            placeholder_text="无标题论文",
        )
        self.title_entry.pack(fill="x", padx=18, pady=(6, 0))
        self.title_entry.bind("<KeyRelease>", lambda e: self._mark_unsaved())
        self.status_row = ctk.CTkFrame(page, fg_color="transparent")
        self.status_row.pack(fill="x", padx=20, pady=(2, 4))
        self.status_row.grid_columnconfigure(0, weight=1)
        self.editor_status = ctk.CTkLabel(
            self.status_row, text="", font=ctk.CTkFont(family="Consolas", size=10),
            text_color=INK_GHOST, anchor="w",
        )
        self.editor_status.grid(row=0, column=0, sticky="w")
        self.save_state_label = ctk.CTkLabel(
            self.status_row, text="已保存", font=ctk.CTkFont(family="Consolas", size=10),
            text_color=BAMBOO, anchor="e",
        )
        self.save_state_label.grid(row=0, column=1, sticky="e")
        sep2 = ctk.CTkFrame(page, height=1, fg_color=PAPER_DEEP)
        sep2.pack(fill="x", padx=18, pady=(0, 6))

        # 操作按钮行
        ops = ctk.CTkFrame(page, fg_color="transparent")
        ops.pack(fill="x", padx=18, pady=(0, 8))
        ops.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            ops, text="选中文字点样式按钮套用格式（可多选批量）；# 标题 / **加粗** / `代码` / - 列表",
            font=ctk.CTkFont(size=11), text_color=INK_GHOST, justify="left",
        ).grid(row=0, column=0, sticky="w")
        self.export_btn = ctk.CTkButton(
            ops, text="导出 Word(.docx)", width=132, height=30, corner_radius=8,
            font=ctk.CTkFont(size=12), fg_color=BAMBOO, hover_color=BAMBOO_LIGHT,
            text_color=CLOUD, command=self._export_editor_docx,
        )
        self.export_btn.grid(row=0, column=1, padx=(0, 6))
        self.save_md_btn = self._ghost_button(ops, "保存 .md", 84, self._save_editor_md)
        self.save_md_btn.grid(row=0, column=2)

        # 主区：编辑 + 预览（tk.Text 无边框白纸）
        self.editor_area = ctk.CTkFrame(page, fg_color="transparent")
        self.editor_area.pack(fill="both", expand=True, padx=18, pady=(0, 16))
        self.editor_frame = ctk.CTkFrame(self.editor_area, fg_color=CLOUD, corner_radius=10)
        self.editor = tk.Text(
            self.editor_frame, wrap="word", font=("Consolas", 13),
            bg="#ffffff", fg="#1a1a18", relief="flat", borderwidth=0,
            padx=16, pady=12, spacing1=3, spacing3=3, undo=True,
            insertbackground="#1a1a18",
        )
        self.editor_scroll = tk.Scrollbar(self.editor_frame, command=self.editor.yview, width=10)
        self.editor.configure(yscrollcommand=self.editor_scroll.set)
        self.editor.bind("<KeyRelease>", self._on_editor_change)
        self.preview_frame = ctk.CTkFrame(self.editor_area, fg_color=CLOUD, corner_radius=10)
        self.preview = tk.Text(
            self.preview_frame, wrap="word", font=("Microsoft YaHei", 13),
            bg="#ffffff", fg="#3d3d38", relief="flat", borderwidth=0,
            padx=16, pady=12, spacing1=3, spacing3=3, cursor="arrow",
            state="disabled", takefocus=0,
        )
        self.preview_scroll = tk.Scrollbar(self.preview_frame, command=self.preview.yview, width=10)
        self.preview.configure(yscrollcommand=self.preview_scroll.set)

        self.editor.insert("1.0", (
            "<!-- 样式:章标题 -->\n"
            "# 第一章 绪论\n\n"
            "正文从这里开始写。选中文字后点上方样式按钮即可套用格式；"
            "支持 **加粗**、*斜体*、`代码`、列表、引用等 Markdown 语法。\n\n"
            "<!-- 样式:参考文献 -->\n"
            "[1] 作者. 论文标题[J]. 期刊, 2024.\n"
        ))
        self._style_editor_widgets()
        self._set_editor_view("分栏")
        return page

    # ---------------- ⑤ 生成结果 ----------------
    def _build_result_page(self, parent):
        page = ctk.CTkFrame(parent, fg_color="transparent")
        self._page_header(page, "生成结果", "// 模板已就绪，样式清单见下")

        bar = ctk.CTkFrame(page, fg_color="transparent")
        bar.pack(fill="x", pady=(0, 10))
        bar.grid_columnconfigure(0, weight=1)
        self.open_btn = ctk.CTkButton(
            bar, text="打开所在文件夹", width=150, height=32, corner_radius=8,
            font=ctk.CTkFont(size=12), fg_color=BAMBOO, hover_color=BAMBOO_LIGHT,
            text_color=CLOUD, state="disabled", command=self._open_output_dir,
        )
        self.open_btn.grid(row=0, column=1, sticky="e")
        self.output = ctk.CTkTextbox(
            page, wrap="word", font=ctk.CTkFont(size=13),
            fg_color=CLOUD, text_color=INK_SOFT, border_width=1, border_color=PAPER_DEEP,
            corner_radius=10, state="disabled",
        )
        self.output.pack(fill="both", expand=True, padx=4)
        return page

    # ------------------------------------------------------------------
    # 导航
    # ------------------------------------------------------------------
    def _switch_page(self, key):
        self._page = key
        self.pages[key].tkraise()
        for k, btn in self._nav_buttons.items():
            active = k == key
            btn.configure(
                fg_color="transparent",
                text_color=BAMBOO if active else INK_FAINT,
                font=ctk.CTkFont(size=12, weight="bold" if active else "normal"),
            )
        if key == "edit":
            self._refresh_style_buttons()
            self._refresh_preview()
        self._animate_nav_slider(key)

    def _animate_nav_slider(self, key, duration=0.2):
        btn = self._nav_buttons[key]
        self.update_idletasks()
        target = (btn.winfo_x(), btn.winfo_y())
        if self._slider_pos is None:
            self._nav_slider.place(x=target[0], y=target[1])
            self._slider_pos = target
            return
        start = self._slider_pos
        t0 = time.monotonic()

        def tick():
            t = min(1.0, (time.monotonic() - t0) / duration)
            e = 1 - (1 - t) ** 3
            self._nav_slider.place(
                x=start[0] + (target[0] - start[0]) * e,
                y=start[1] + (target[1] - start[1]) * e,
            )
            if t < 1:
                self.after(16, tick)
            else:
                self._slider_pos = target

        tick()

    def _filter_schools(self):
        """按搜索词过滤 SCHOOLS 列表（花笺搜索框）。"""
        query = self.school_search.get().strip()
        for i, (name, btn) in enumerate(self._school_buttons.items()):
            if not query or query in name:
                btn.grid(row=i, column=0, sticky="ew", padx=2, pady=1)
            else:
                btn.grid_remove()

    def _open_school(self, name):
        """侧边栏点学校 → 切到规范页并选中（花笺选中态：竹绿浅底）。"""
        if not self.import_mode.get():
            self.school_menu.set(name)
            self._fill_builtin_spec()
        self._active_school = name
        for n, btn in self._school_buttons.items():
            active = n == name
            btn.configure(
                fg_color=BAMBOO_MIST if active else "transparent",
                text_color=BAMBOO if active else INK_SOFT,
            )
        self._switch_page("spec")

    def _change_theme(self, mode):
        ctk.set_appearance_mode({"系统": "system", "浅色": "light", "深色": "dark"}[mode])
        self._style_editor_widgets()
        self._refresh_preview()

    # ------------------------------------------------------------------
    # 模式与数据
    # ------------------------------------------------------------------
    def _on_mode_change(self):
        import_mode = self.import_mode.get()
        if import_mode and self.imported_text and self._box_mode != "import":
            self._extract_and_fill()
        elif not import_mode and self.schools and self._box_mode != "builtin":
            self._fill_builtin_spec()
        self.spec_box.configure(state="normal" if import_mode else "disabled")
        self.reextract_btn.configure(state="normal" if self.imported_text else "disabled")
        self.save_school_btn.configure(state="normal" if import_mode else "disabled")
        self.school_menu.configure(state="normal" if not import_mode else "disabled")

    def _on_school_change(self, _=None):
        if not self.schools:
            return
        name = self.school_menu.get()
        if name and not self.import_mode.get():
            self.filename_entry.delete(0, "end")
            self.filename_entry.insert(0, f"{name}论文格式模板.docx")
            if self._box_mode != "builtin":
                self._fill_builtin_spec()

    def _fill_builtin_spec(self):
        if not self.schools:
            return
        name = self.school_menu.get() or self.schools[0][0]
        path = next(p for n, p in self.schools if n == name)
        spec = run_cli._load_spec(path)
        self.spec_box.configure(state="normal")
        self.spec_box.delete("1.0", "end")
        self.spec_box.insert("1.0", json.dumps(spec, ensure_ascii=False, indent=2))
        self._box_mode = "builtin"

    # ------------------------------------------------------------------
    # 导入与提取
    # ------------------------------------------------------------------
    def _pick_import_file(self):
        path = filedialog.askopenfilename(title="选择学校论文格式要求文件", filetypes=FILE_TYPES)
        if not path:
            return
        try:
            text = extractor.extract_file(path)
        except Exception as e:
            messagebox.showerror("读取失败", f"无法读取该文件：\n{e}")
            return
        if not text.strip():
            messagebox.showwarning(
                "没有提取到文字",
                "该文件没有提取到任何文字。\n\n扫描件 PDF 请先用 OCR 转成文字版，"
                "或改用 .docx / .txt 文件。",
            )
            return
        self.imported_text = text
        self.imported_src = path
        self.import_mode.set(True)
        self.import_status.configure(text=f"已导入：{os.path.basename(path)}（{len(text)} 字符）")
        self.view_text_btn.configure(state="normal")
        self._extract_and_fill()
        self._on_mode_change()
        self._switch_page("spec")

    def _extract_and_fill(self):
        if not self.imported_text:
            return
        try:
            spec = extractor.extract_text(self.imported_text)
        except Exception as e:
            messagebox.showerror("提取失败", f"提取规范时出错：\n{e}")
            return
        self.spec_box.configure(state="normal")
        self.spec_box.delete("1.0", "end")
        self.spec_box.insert("1.0", json.dumps(spec, ensure_ascii=False, indent=2))
        self._box_mode = "import"
        n = len(spec.get("styles", []))
        heading = "、".join(s["name"] for s in spec.get("styles", []) if s.get("is_heading"))
        self._append(f"✓ 已自动提取 {n} 个样式" + (f"（标题：{heading}）" if heading else ""))
        self._append("可在 ② 里核对/微调规范，然后去 ④ 写作编辑。")
        if self.imported_src:
            base = os.path.splitext(os.path.basename(self.imported_src))[0]
            self.filename_entry.delete(0, "end")
            self.filename_entry.insert(0, f"{base}论文格式模板.docx")

    def _view_source_text(self):
        if not self.imported_text:
            return
        top = ctk.CTkToplevel(self)
        top.title("提取到的原文")
        top.geometry("720x560")
        top.transient(self)
        box = ctk.CTkTextbox(top, wrap="word", font=ctk.CTkFont(size=13),
                             fg_color=CLOUD, text_color=INK_SOFT)
        box.pack(fill="both", expand=True, padx=14, pady=14)
        box.insert("1.0", self.imported_text)
        box.configure(state="disabled")

    # ------------------------------------------------------------------
    # 保存规范 / 生成
    # ------------------------------------------------------------------
    def _save_as_school(self):
        name = messagebox.askstring("保存为学校规范", "学校名称（将保存为 schools/<名称>.json）：")
        if not name or not name.strip():
            return
        name = name.strip()
        try:
            spec = self._current_spec()
        except Exception as e:
            messagebox.showerror("规范无效", f"当前规范 JSON 解析失败：\n{e}")
            return
        problems = [m for lv, m in make_template.validate_spec(spec) if lv == "error"]
        if problems:
            if not messagebox.askyesno(
                "规范有问题", "当前规范存在错误：\n" + "\n".join(problems[:8]) + "\n\n仍要保存吗？"
            ):
                return
        target = os.path.join(_writable_schools_dir(), f"{name}.json")
        with open(target, "w", encoding="utf-8") as f:
            json.dump(spec, f, ensure_ascii=False, indent=2)
        self._load_schools()
        self.school_menu.configure(values=[n for n, _ in self.schools])
        self.school_menu.set(name)
        self._append(f"✓ 已保存学校规范：{target}")

    def _current_spec(self):
        if self.import_mode.get():
            raw = self.spec_box.get("1.0", "end").strip()
            spec = json.loads(raw)
            if not isinstance(spec, dict):
                raise ValueError("规范必须是 JSON 对象")
            return spec
        if not self.schools:
            raise ValueError("没有可用学校规范，请先导入要求文件")
        name = self.school_menu.get() or self.schools[0][0]
        path = next(p for n, p in self.schools if n == name)
        return run_cli._load_spec(path)

    def _pick_dir(self):
        d = filedialog.askdirectory(initialdir=self.dir_var.get() or os.getcwd())
        if d:
            self.dir_var.set(d)

    def _append(self, text, color=None):
        self.output.configure(state="normal")
        self.output.insert("end", text + "\n")
        if color:
            tag = f"c{len(self.output.tag_names())}"
            self.output.tag_add(tag, f"end-{len(text)+1}c", "end-1c")
            self.output.tag_config(tag, foreground=color)
        self.output.configure(state="disabled")
        self.output.see("end")

    def _generate(self):
        try:
            spec = self._current_spec()
            src = "导入文件提取" if self.import_mode.get() else self.school_menu.get()
        except Exception as e:
            self._append(f"✗ 规范无效：{e}", DANGER[0])
            return
        name = self.school_menu.get() if not self.import_mode.get() else os.path.basename(
            self.imported_src or "模板")
        filename = self.filename_entry.get().strip() or f"{name}论文格式模板.docx"
        if not filename.lower().endswith(".docx"):
            filename += ".docx"
        out_dir = self.dir_var.get().strip() or os.getcwd()
        out_path = os.path.join(out_dir, filename)

        self.gen_btn.configure(state="disabled", text="正在生成…")
        self._append(f"▶ 规范来源：{src}")
        self._switch_page("result")
        try:
            problems = make_template.validate_spec(spec)
            for level, msg in problems:
                color = "orange" if level == "warning" else DANGER[0]
                self._append(f"  [{level.upper()}] {msg}", color)
            if any(level == "error" for level, _ in problems):
                self._append("✗ 规范存在错误，已停止生成。", DANGER[0])
                return
            os.makedirs(out_dir, exist_ok=True)
            make_template.build_template(spec, out_path)
            styles = spec.get("styles", [])
            self._append(f"✓ 已生成：{out_path}", BAMBOO[0])
            self._append(f"  共 {len(styles)} 个命名样式：")
            for s in styles:
                st = s.get("type", "paragraph")
                suffix = "（字符样式）" if st == "character" else ""
                self._append(f"    · {s.get('name')}{suffix}")
            self._append("  打开文档后，在 Word「开始 → 样式」里选中文字点样式名即可套用；"
                         "标题自动编号，可「引用 → 目录」生成目录。")
            self.last_out = out_path
            self.open_btn.configure(state="normal")
        except Exception as e:  # noqa: BLE001
            self._append(f"✗ 生成失败：{e}", DANGER[0])
            self._append(traceback.format_exc())
        finally:
            self.gen_btn.configure(state="normal", text="生成模板")

    def _open_output_dir(self):
        if not self.last_out:
            return
        folder = os.path.dirname(self.last_out)
        if sys.platform.startswith("win"):
            os.startfile(folder)  # noqa: S606
        else:
            import subprocess
            subprocess.Popen(["xdg-open", folder])

    # ------------------------------------------------------------------
    # 写作编辑：行为
    # ------------------------------------------------------------------
    def _is_dark(self):
        return ctk.get_appearance_mode().lower() == "dark"

    def _style_editor_widgets(self):
        dark = self._is_dark()
        paper = "#1a1917" if dark else "#ffffff"
        ink = "#b5b1a8" if dark else "#1a1a18"
        ink_soft = "#b5b1a8" if dark else "#3d3d38"
        self.editor.configure(bg=paper, fg=ink, insertbackground=ink)
        self.preview.configure(bg=paper, fg=ink_soft, insertbackground=ink_soft)
        self.editor_frame.configure(fg_color=paper, border_color="#3c3935" if dark else "#e8e1d3")
        self.preview_frame.configure(fg_color=paper, border_color="#3c3935" if dark else "#e8e1d3")

    def _preview_colors(self):
        return {"bamboo": "#4faa70" if self._is_dark() else "#2d5a3d"}

    def _set_editor_view(self, mode):
        self.editor_frame.pack_forget()
        self.preview_frame.pack_forget()
        if mode == "编辑":
            self.editor.pack(fill="both", expand=True, side="left")
            self.editor_scroll.pack(fill="y", side="right")
            self.editor_frame.pack(fill="both", expand=True)
        elif mode == "预览":
            self.preview.pack(fill="both", expand=True, side="left")
            self.preview_scroll.pack(fill="y", side="right")
            self.preview_frame.pack(fill="both", expand=True)
        else:
            self.editor.pack(fill="both", expand=True, side="left")
            self.editor_scroll.pack(fill="y", side="right")
            self.editor_frame.pack(side="left", fill="both", expand=True, padx=(0, 6))
            self.preview.pack(fill="both", expand=True, side="left")
            self.preview_scroll.pack(fill="y", side="right")
            self.preview_frame.pack(side="left", fill="both", expand=True, padx=(6, 0))
        self._refresh_preview()

    def _mark_unsaved(self):
        self._doc_saved = False
        self.save_state_label.configure(text="未保存", text_color=AMBER)

    def _on_editor_change(self, _event=None):
        self._mark_unsaved()
        if self._preview_job:
            self.after_cancel(self._preview_job)
        self._preview_job = self.after(400, self._refresh_preview)

    def _refresh_preview(self):
        self._preview_job = None
        text = self.editor.get("1.0", "end-1c")
        spec = self._editor_spec or {}
        try:
            md_editor.refresh_preview(self.preview, text, spec, self._preview_colors())
        except Exception:  # noqa: BLE001
            pass
        self._soften_style_marks()
        chars = len(text.replace("\n", ""))
        n_styles = len(spec.get("styles", []))
        self.editor_status.configure(
            text=f"{chars:>4} 字 · {n_styles} 个样式 · 〽=样式标记"
        )

    def _soften_style_marks(self):
        """编辑区里把「<!-- 样式:x -->」标记行弱化为灰色小字，写作更干净。"""
        self.editor.tag_remove("style_mark_edit", "1.0", "end")
        self.editor.tag_config(
            "style_mark_edit",
            foreground="#8a8a80" if not self._is_dark() else "#706d67",
            font=("Consolas", 10),
        )
        text = self.editor.get("1.0", "end-1c")
        for m in md_editor.STYLE_MARK.finditer(text):
            start = self.editor.index(f"1.0 + {m.start()}c")
            end = self.editor.index(f"1.0 + {m.end()}c")
            self.editor.tag_add("style_mark_edit", start, end)

    def _refresh_style_buttons(self):
        for w in self.style_bar.winfo_children():
            w.destroy()
        try:
            spec = self._current_spec()
        except Exception:  # noqa: BLE001
            spec = {}
        self._editor_spec = spec or {}
        for s in self._editor_spec.get("styles", []):
            name = s.get("name")
            if not name or s.get("type") == "character":
                continue
            ctk.CTkButton(
                self.style_bar, text=name, height=26, corner_radius=7,
                font=ctk.CTkFont(size=12), fg_color="transparent",
                text_color=INK_SOFT, hover_color=BAMBOO_MIST,
                command=lambda n=name: self._apply_style(n),
            ).pack(side="left", padx=3, pady=5)

    def _apply_style(self, name):
        md_editor.apply_style_to_paragraph(self.editor, name)
        self._mark_unsaved()
        self._refresh_preview()

    def _md_insert(self, before, after, sample):
        idx = self.editor.index("insert")
        self.editor.insert(idx, before + sample + after)
        start = self.editor.index(f"{idx}+{len(before)}c")
        end = self.editor.index(f"{start}+{len(sample)}c")
        self.editor.tag_add("sel", start, end)
        self.editor.focus_set()
        self._mark_unsaved()
        self._on_editor_change()

    def _export_editor_docx(self):
        text = self.editor.get("1.0", "end-1c")
        if not text.strip():
            messagebox.showinfo("提示", "正文还是空的，先写点内容吧。")
            return
        if not self._editor_spec:
            messagebox.showwarning("缺少规范", "请先在 ② 里导入要求文件或选择内置学校。")
            return
        name = self.school_menu.get() if (self.schools and not self.import_mode.get()) else "论文正文"
        path = filedialog.asksaveasfilename(
            title="导出 Word 文档", defaultextension=".docx",
            initialfile=f"{name}.docx", filetypes=[("Word 文档", "*.docx")],
        )
        if not path:
            return
        try:
            md_editor.export_docx(text, self._editor_spec, path)
        except Exception as e:
            messagebox.showerror("导出失败", f"{e}")
            return
        self.last_out = path
        self.open_btn.configure(state="normal")
        self.save_state_label.configure(text="已保存", text_color=BAMBOO)
        self._doc_saved = True
        self._append(f"✓ 已导出正文：{path}", BAMBOO[0])
        self._append("  样式已按规范套用（标题编号、正文缩进、参考文献等）。")
        self._switch_page("result")

    def _save_editor_md(self):
        text = self.editor.get("1.0", "end-1c")
        name = self.school_menu.get() if (self.schools and not self.import_mode.get()) else "论文正文"
        path = filedialog.asksaveasfilename(
            title="保存 Markdown", defaultextension=".md",
            initialfile=f"{name}.md", filetypes=[("Markdown", "*.md")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8") as f:
            f.write(text)
        self.save_state_label.configure(text="已保存", text_color=BAMBOO)
        self._doc_saved = True
        self.editor_status.configure(text=f"已保存：{path}")


def main():
    ctk.set_appearance_mode("system")
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
