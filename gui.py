#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
一键Word公文格式规范 —— 图形界面（双击运行）

界面设计：简洁两步式
  · 主界面只保留「① 选择规范标准」「② 选择要处理的文档」两步，干净清爽
  · 处理方式、输出位置、可选项全部收进①里的「规范详情与选项…」对话框
  · 处理结果日志默认收起，点「查看处理结果」展开；开始处理后自动展开
  · 高 DPI 自适应；底栏固定，「开始处理」按钮永远不会被截断
  · 三种配色可切换（政务蓝 / 石墨灰 / 党政红），选择会被记住

作者：不了的传说　抖音号 dyrkfcbeufuj　微信号 cn_sbl
"""

from __future__ import annotations

import io
import os
import queue
import sys
import threading
import traceback
from pathlib import Path

# 双击运行时没有控制台，stdout/stderr 为 None，先兜底避免 print 报错
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

sys.path.insert(0, str(Path(__file__).resolve().parent))
import word_format as wf  # noqa: E402

APP_TITLE = "一键Word公文格式规范"
APP_VERSION = "1.0"
APP_AUTHOR = "不了的传说"          # 界面与公开信息一律使用网名
APP_CONTACT = "抖音号 dyrkfcbeufuj　微信号 cn_sbl"
APP_PROMO = "更多信息见抖音号 dyrkfcbeufuj、微信号 cn_sbl"
APP_COPYRIGHT = ("版权所有 © 2025 不了的传说　Apache-2.0 开源许可，"
                 "可自由使用、传播及商业使用，请保留本署名与出处")
APP_DISCLAIMER = ("本工具会批量改写所选文档的格式（正式处理前会自动备份到 _backup 文件夹）。\n"
                  "使用前请自行确认文档已备份，作者不对使用本工具造成的数据损失承担责任。\n"
                  "本工具不会把任何作者信息写入被处理的文档，输出文档保持规范的公文格式。")

# 真实姓名默认不写入任何交付物（界面、关于、exe 属性都不出现）。
# 如确需在「关于」里显示，可在同目录 界面配置.json 中设置 "realname": "姓名"。
REALNAME = ""


def about_text() -> str:
    who = f"{APP_AUTHOR}（本名：{REALNAME}）" if REALNAME else APP_AUTHOR
    return (
        f"{APP_TITLE}　v{APP_VERSION}\n\n"
        f"作者：{who}\n"
        f"{APP_COPYRIGHT}\n"
        f"{APP_PROMO}\n\n"
        f"支持两套规范：\n"
        f"　· 公司一般规范\n"
        f"　· 党政机关公文格式 GB/T 9704—2012（现行有效版本）\n\n"
        f"{APP_DISCLAIMER}"
    )

# --------------------------------------------------------------------------
# 配色方案（三选一，界面右上角可切换）
# --------------------------------------------------------------------------
THEMES: dict[str, dict] = {
    "A": {
        "name": "政务蓝", "key": "A",
        "bg": "#eef1f6", "card": "#ffffff", "border": "#d3dbe6",
        "accent": "#1a5fb4", "accent_d": "#14498c", "accent_l": "#e8f0fb",
        "text": "#1f2733", "muted": "#6b7684", "field": "#f7f9fc",
        "header_bg": "#1a5fb4", "header_fg": "#ffffff", "header_sub": "#c9dcf5",
        "ok": "#17663a",
    },
    "B": {
        "name": "石墨灰", "key": "B",
        "bg": "#f2f3f5", "card": "#ffffff", "border": "#dbdee3",
        "accent": "#3d4b5c", "accent_d": "#2b3746", "accent_l": "#eceff3",
        "text": "#232a33", "muted": "#78828e", "field": "#f8f9fa",
        "header_bg": "#ffffff", "header_fg": "#2b3746", "header_sub": "#7a838f",
        "ok": "#1f6b41",
    },
    "C": {
        "name": "党政红", "key": "C",
        "bg": "#f7f2f0", "card": "#ffffff", "border": "#e4d9d5",
        "accent": "#a4262c", "accent_d": "#8a1f24", "accent_l": "#f8eaea",
        "text": "#2a2320", "muted": "#7d6f6a", "field": "#fdf8f7",
        "header_bg": "#a4262c", "header_fg": "#ffffff", "header_sub": "#f0cfcf",
        "ok": "#1f6b41",
    },
}

F_BASE = ("Microsoft YaHei UI", 10)
F_SMALL = ("Microsoft YaHei UI", 9)
F_TINY = ("Microsoft YaHei UI", 8)
F_BOLD = ("Microsoft YaHei UI", 10, "bold")
F_CARD = ("Microsoft YaHei UI", 11, "bold")
F_HEAD = ("Microsoft YaHei UI", 15, "bold")
F_BTN = ("Microsoft YaHei UI", 11, "bold")
F_LOG = ("Microsoft YaHei UI", 9)

CONFIG_NAME = "界面配置.json"

MODE_LABEL = {"run": "正式处理（自动备份）", "dry": "演练（不写文件）",
              "inspect": "只体检（不改动）"}
MODE_BUTTON = {"run": "开始处理", "dry": "开始演练", "inspect": "开始体检"}


def config_candidates() -> list:
    """配置文件可能的位置（按优先级）。

    注意：exe 是 PyInstaller onefile 打包，__file__ 指向临时解压目录，
    把配置写在那里退出后就被删除了——所以打包运行时要写到 exe 所在目录。
    """
    out: list[Path] = []
    if getattr(sys, "frozen", False):
        out.append(Path(sys.executable).resolve().parent / CONFIG_NAME)
    out.append(Path(__file__).resolve().parent / CONFIG_NAME)
    appdata = os.environ.get("APPDATA")
    if appdata:
        out.append(Path(appdata) / "WordFormatTool" / CONFIG_NAME)
    uniq: list[Path] = []
    for p in out:
        if p not in uniq:
            uniq.append(p)
    return uniq


def load_config() -> dict:
    """读取界面配置：配色 + 可选的真实姓名（默认为空，即不显示真名）。"""
    cfg = {"theme": "A", "realname": ""}
    import json
    for path in config_candidates():
        try:
            if not path.exists():
                continue
            raw = json.loads(path.read_text(encoding="utf-8-sig"))
        except Exception:
            continue
        key = str(raw.get("theme", "A")).upper()
        cfg["theme"] = key if key in THEMES else "A"
        cfg["realname"] = str(raw.get("realname", "") or "").strip()
        break
    return cfg


def save_theme(key: str) -> bool:
    """保存界面配色（写入程序所在目录；不可写时退回用户目录）。"""
    import json
    data = {"theme": key}
    if REALNAME:
        data["realname"] = REALNAME
    data["_说明"] = "theme：界面配色 A/B/C；realname 留空则软件内不显示真实姓名"
    text = json.dumps(data, ensure_ascii=False, indent=2)
    for path in config_candidates():
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(text, encoding="utf-8")
            return True
        except Exception:
            continue
    return False


def load_theme() -> str:
    return load_config()["theme"]


class App(tk.Tk):
    def __init__(self, theme: str = "A") -> None:
        super().__init__()
        self.P = dict(THEMES.get(theme, THEMES["A"]))
        self.scale = max(1.0, self.winfo_fpixels("1i") / 96.0)   # 高 DPI 自适应

        self.title(f"{APP_TITLE} v{APP_VERSION}（作者：{APP_AUTHOR}）")
        self._size_window()
        self.configure(bg=self.P["bg"])

        self.queue: "queue.Queue[tuple]" = queue.Queue()
        self.busy = False
        self._closing = False
        self.interactive = True
        self._poll_id: str | None = None
        self._wrap_labels: list = []
        self.scroll_inner = None
        self.log_card = None
        self.settings_win = None
        self.target_paths: list[Path] = []
        self.out_dir: str = ""
        self.last_result: dict | None = None
        self._log_text = ""
        self._snapshot: dict = {}

        # 全部状态放在 tk 变量里：主界面与设置对话框共用
        self.var_profile = tk.StringVar(value=wf.DEFAULT_PROFILE)
        self.var_theme = tk.StringVar(value=self.P["key"])
        self.var_mode = tk.StringVar(value="run")
        self.var_output = tk.StringVar(value="inplace")
        self.var_target = tk.StringVar(value="尚未选择文件或文件夹")
        self.var_out = tk.StringVar(value="")
        self.var_summary = tk.StringVar(value="")
        self.var_recursive = tk.BooleanVar(value=False)
        self.var_page = tk.BooleanVar(value=True)
        self.var_sign = tk.BooleanVar(value=True)
        self.var_seal = tk.BooleanVar(value=False)
        self.var_arabic = tk.BooleanVar(value=True)
        self.var_header = tk.BooleanVar(value=True)
        self.var_doc = tk.BooleanVar(value=True)
        self.var_pagesetup = tk.BooleanVar(value=True)
        self.var_cpl = tk.BooleanVar(value=False)
        self.var_report = tk.BooleanVar(value=False)
        self.var_status = tk.StringVar(value="就绪")
        self.var_log_shown = tk.BooleanVar(value=False)

        self._build_all()
        self.bind("<Configure>", self._on_resize)
        self._poll_id = self.after(120, self._poll)
        self._on_profile_change(first=True)
        self._update_summary()

    # ------------------------------------------------------------------ 基础
    def S(self, v: float) -> int:
        return int(round(v * self.scale))

    def _size_window(self) -> None:
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(self.S(880), sw - self.S(60))
        h = min(self.S(560), sh - self.S(90))
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 4)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(self.S(680), self.S(420))

    def _build_all(self) -> None:
        self._init_style()
        self._build_header()
        self._build_footer()
        self._build_body()
        self._log(f"{APP_TITLE} v{APP_VERSION}　已就绪。")
        self._log(f"作者：{APP_AUTHOR}　{APP_PROMO}")
        self._log("")
        self._log("使用步骤：① 选择规范标准 → ② 选择文件或文件夹 → 点击「开始处理」。")
        self._log("需要调整处理方式或可选项时，点①里的「规范详情与选项…」。")
        self._log("正式处理会自动把原文件备份到同目录的 _backup 文件夹，可随时还原。")

    def _init_style(self) -> None:
        P = self.P
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure(".", background=P["bg"], foreground=P["text"], font=F_BASE)
        st.configure("Card.TFrame", background=P["card"])
        st.configure("Page.TFrame", background=P["bg"])
        st.configure("Radio.TRadiobutton", background=P["card"], foreground=P["text"], font=F_BASE)
        st.map("Radio.TRadiobutton", background=[("active", P["card"])])
        st.configure("RadioDim.TRadiobutton", background=P["card"], foreground="#a9b2bd",
                     font=F_BASE)
        st.map("RadioDim.TRadiobutton", background=[("active", P["card"])])
        st.configure("Check.TCheckbutton", background=P["card"], foreground=P["text"], font=F_BASE)
        st.map("Check.TCheckbutton", background=[("active", P["card"])])
        st.configure("CheckDim.TCheckbutton", background=P["card"], foreground="#a9b2bd",
                     font=F_BASE)
        st.map("CheckDim.TCheckbutton", background=[("active", P["card"])])
        st.configure("Primary.TButton", background=P["accent"], foreground="#ffffff",
                     font=F_BTN, padding=(self.S(26), self.S(11)), borderwidth=0,
                     focusthickness=0)
        st.map("Primary.TButton",
               background=[("pressed", P["accent_d"]), ("active", P["accent_d"]),
                           ("disabled", "#adbccd")],
               foreground=[("disabled", "#f2f5f9")])
        st.configure("Secondary.TButton", background=P["card"], foreground=P["text"],
                     font=F_BASE, padding=(self.S(13), self.S(7)), borderwidth=1,
                     relief="solid", bordercolor=P["border"])
        st.map("Secondary.TButton", background=[("pressed", P["accent_l"]),
                                                ("active", P["accent_l"])])
        st.configure("Ghost.TButton", background=P["card"], foreground=P["muted"],
                     font=F_BASE, padding=(self.S(9), self.S(6)), borderwidth=0)
        st.map("Ghost.TButton", background=[("active", P["accent_l"])],
               foreground=[("active", P["text"])])
        st.configure("Link.TButton", background=P["card"], foreground=P["accent"],
                     font=F_BASE, padding=(self.S(8), self.S(5)), borderwidth=0)
        st.map("Link.TButton", background=[("active", P["accent_l"])])
        st.configure("Bar.Horizontal.TProgressbar", background=P["accent"],
                     troughcolor=P["border"], borderwidth=0, thickness=self.S(10))
        st.configure("Theme.TCombobox", padding=(self.S(4), self.S(2)))

    # ------------------------------------------------------------------ 头部
    def _build_header(self) -> None:
        P = self.P
        head = tk.Frame(self, bg=P["header_bg"])
        head.pack(fill="x", side="top")
        box = tk.Frame(head, bg=P["header_bg"])
        box.pack(fill="x", padx=self.S(16), pady=self.S(10))
        left = tk.Frame(box, bg=P["header_bg"])
        left.pack(side="left")
        titlerow = tk.Frame(left, bg=P["header_bg"])
        titlerow.pack(anchor="w")
        tk.Label(titlerow, text=APP_TITLE, bg=P["header_bg"], fg=P["header_fg"],
                 font=F_HEAD).pack(side="left")
        tk.Label(titlerow, text=f"v{APP_VERSION}", bg=P["header_bg"], fg=P["header_sub"],
                 font=F_SMALL).pack(side="left", padx=(self.S(6), 0), pady=(self.S(4), 0))
        tk.Label(left, text=f"作者：{APP_AUTHOR}　·　版权所有 © 2025　·　Apache-2.0 开源许可，可自由使用与商用",
                 bg=P["header_bg"], fg=P["header_sub"], font=F_SMALL).pack(
            anchor="w", pady=(self.S(3), 0))
        tk.Label(left, text=APP_PROMO, bg=P["header_bg"], fg=P["header_sub"],
                 font=F_TINY).pack(anchor="w")

        right = tk.Frame(box, bg=P["header_bg"])
        right.pack(side="right")
        self.lbl_badge = tk.Label(right, text="", bg=P["card"], fg=P["accent"],
                                  font=F_BOLD, padx=self.S(12), pady=self.S(6))
        self.lbl_badge.pack(anchor="e")
        tf = tk.Frame(right, bg=P["header_bg"])
        tf.pack(anchor="e", pady=(self.S(6), 0))
        tk.Label(tf, text="界面配色", bg=P["header_bg"], fg=P["header_sub"],
                 font=F_SMALL).pack(side="left", padx=(0, self.S(6)))
        cb = ttk.Combobox(tf, state="readonly", width=8, style="Theme.TCombobox",
                          values=[v["name"] for v in THEMES.values()])
        cb.set(P["name"])
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", self._on_theme_change)
        self.cmb_theme = cb
        tk.Frame(self, bg=P["accent"], height=self.S(3)).pack(fill="x", side="top")

    # ------------------------------------------------------------------ 底栏（固定）
    def _build_footer(self) -> None:
        P = self.P
        foot = tk.Frame(self, bg=P["bg"])
        foot.pack(fill="x", side="bottom", padx=self.S(14), pady=(self.S(8), self.S(12)))
        foot.columnconfigure(2, weight=1)

        self.btn_start = ttk.Button(foot, text="开始处理", style="Primary.TButton",
                                    command=self.start)
        self.btn_start.grid(row=0, column=0, sticky="w")
        self.btn_open = ttk.Button(foot, text="打开所在文件夹", style="Secondary.TButton",
                                   command=self.open_location, state="disabled")
        self.btn_open.grid(row=0, column=1, sticky="w", padx=self.S(10))
        ttk.Button(foot, text="关于", style="Secondary.TButton",
                   command=self.show_about).grid(row=0, column=3, sticky="e",
                                                 padx=(0, self.S(8)))
        ttk.Button(foot, text="退出", style="Secondary.TButton",
                   command=self.destroy).grid(row=0, column=4, sticky="e")

        bar = tk.Frame(foot, bg=P["bg"])
        bar.grid(row=1, column=0, columnspan=5, sticky="ew", pady=(self.S(9), 0))
        bar.columnconfigure(1, weight=1)
        self.btn_log = ttk.Button(bar, text="▸ 查看处理结果", style="Ghost.TButton",
                                  command=self.toggle_log)
        self.btn_log.grid(row=0, column=0, padx=(0, self.S(10)))
        self.progress = ttk.Progressbar(bar, style="Bar.Horizontal.TProgressbar",
                                        mode="determinate", maximum=100)
        self.progress.grid(row=0, column=1, sticky="ew")
        tk.Label(bar, textvariable=self.var_status, bg=P["bg"], fg=P["ok"], font=F_BOLD,
                 anchor="e").grid(row=0, column=2, padx=(self.S(12), 0))

        tk.Label(foot, textvariable=self.var_summary, bg=P["bg"], fg=P["muted"],
                 font=F_SMALL, anchor="w").grid(row=2, column=0, columnspan=5,
                                                sticky="w", pady=(self.S(6), 0))

    # ------------------------------------------------------------------ 主体（两步）
    def _build_body(self) -> None:
        P = self.P
        outer = tk.Frame(self, bg=P["bg"])
        outer.pack(fill="both", expand=True, padx=self.S(14), pady=(self.S(12), 0))
        outer.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)

        canvas = tk.Canvas(outer, bg=P["bg"], highlightthickness=0, bd=0)
        canvas.grid(row=0, column=0, sticky="nsew")
        vbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        vbar.grid(row=0, column=1, sticky="ns")
        canvas.configure(yscrollcommand=vbar.set)

        inner = tk.Frame(canvas, bg=P["bg"])
        win = canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.columnconfigure(0, weight=1)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win, width=e.width))
        self.scroll_canvas = canvas
        self.scroll_inner = inner
        canvas.bind_all("<MouseWheel>", self._on_wheel)

        gap = self.S(10)
        self._card_profile(inner).grid(row=0, column=0, sticky="ew", pady=(0, gap))
        self._card_target(inner).grid(row=1, column=0, sticky="ew", pady=(0, gap))
        self.log_card = self._card_log(inner)
        self.log_card.grid(row=2, column=0, sticky="ew")
        self.log_card.grid_remove()            # 日志默认收起，界面更干净

    def _on_wheel(self, event) -> None:
        if self.scroll_inner is None:
            return
        try:
            first, last = self.scroll_canvas.yview()
            if first <= 0.0 and last >= 1.0:
                return
            self.scroll_canvas.yview_scroll(int(-event.delta / 120), "units")
        except Exception:
            pass

    def _card(self, parent, num: str, title: str, hint: str = "") -> tuple:
        P = self.P
        outer = tk.Frame(parent, bg=P["bg"])
        outer.columnconfigure(0, weight=1)
        inner = tk.Frame(outer, bg=P["card"], highlightbackground=P["border"],
                         highlightthickness=1, bd=0)
        inner.grid(row=0, column=0, sticky="nsew")
        inner.columnconfigure(0, weight=1)
        head = tk.Frame(inner, bg=P["card"])
        head.grid(row=0, column=0, sticky="ew", padx=self.S(16),
                  pady=(self.S(12), self.S(2)))
        tk.Label(head, text=num, bg=P["accent_l"], fg=P["accent"], font=F_BOLD,
                 padx=self.S(8), pady=self.S(1)).pack(side="left")
        tk.Label(head, text=title, bg=P["card"], fg=P["text"], font=F_CARD).pack(
            side="left", padx=self.S(9))
        if hint:
            tk.Label(head, text=hint, bg=P["card"], fg=P["muted"], font=F_SMALL).pack(
                side="right")
        content = tk.Frame(inner, bg=P["card"])
        content.grid(row=1, column=0, sticky="ew", padx=self.S(16),
                     pady=(self.S(6), self.S(14)))
        content.columnconfigure(0, weight=1)
        return outer, content

    def _card_profile(self, parent):
        P = self.P
        outer, c = self._card(parent, "1", "选择规范标准")
        row = tk.Frame(c, bg=P["card"])
        row.grid(row=0, column=0, sticky="ew")
        for i, (key, prof) in enumerate(wf.PROFILES.items()):
            ttk.Radiobutton(row, text=prof.name, value=key, variable=self.var_profile,
                            style="Radio.TRadiobutton",
                            command=self._on_profile_change).pack(
                side="left", padx=(0, self.S(26)))
        ttk.Button(row, text="规范详情与选项…", style="Link.TButton",
                   command=self.open_settings).pack(side="right")
        return outer

    def _card_target(self, parent):
        P = self.P
        outer, c = self._card(parent, "2", "选择要处理的文档")
        bar = tk.Frame(c, bg=P["card"])
        bar.grid(row=0, column=0, sticky="ew", pady=(self.S(4), 0))
        ttk.Button(bar, text="选择文件…", style="Secondary.TButton",
                   command=self.choose_files).pack(side="left")
        ttk.Button(bar, text="选择文件夹…", style="Secondary.TButton",
                   command=self.choose_folder).pack(side="left", padx=self.S(8))
        ttk.Button(bar, text="清空", style="Ghost.TButton",
                   command=self.clear_targets).pack(side="left")
        ttk.Checkbutton(bar, text="包含子文件夹", variable=self.var_recursive,
                        style="Check.TCheckbutton").pack(side="left", padx=self.S(14))
        box = tk.Frame(c, bg=P["field"], highlightbackground=P["border"], highlightthickness=1)
        box.grid(row=1, column=0, sticky="ew", pady=(self.S(10), 0))
        lbl = tk.Label(box, textvariable=self.var_target, bg=P["field"], fg=P["text"],
                       font=F_SMALL, justify="left", anchor="w",
                       wraplength=self.S(780), padx=self.S(10), pady=self.S(8))
        lbl.pack(fill="x")
        self._wrap_labels.append((lbl, self.S(80)))
        return outer

    def _card_log(self, parent):
        P = self.P
        outer, c = self._card(parent, "▤", "处理结果")
        self.log = ScrolledText(c, height=11, font=F_LOG, wrap="word", bd=0,
                                highlightbackground=P["border"], highlightthickness=1,
                                background="#fcfdfe", foreground=P["text"],
                                insertbackground=P["text"])
        self.log.grid(row=0, column=0, sticky="nsew", pady=(self.S(4), 0))
        c.rowconfigure(0, weight=1)
        return outer

    # ------------------------------------------------------------------ 设置对话框
    def open_settings(self) -> None:
        """① 里的详情入口：规范说明 + 处理方式 + 输出位置 + 可选项。"""
        if self.settings_win is not None and self.settings_win.winfo_exists():
            self.settings_win.lift()
            self.settings_win.focus_set()
            return
        P = self.P
        self._snapshot = {v: getattr(self, v).get() for v in
                          ("var_mode", "var_output", "var_recursive", "var_page",
                           "var_sign", "var_seal", "var_arabic", "var_header",
                           "var_doc", "var_pagesetup", "var_cpl", "var_report")}
        win = tk.Toplevel(self)
        self.settings_win = win
        win.title("规范详情与选项")
        win.configure(bg=P["bg"])
        win.transient(self)
        w = self.S(700)
        h = min(self.S(560), self.winfo_screenheight() - self.S(140))
        x = self.winfo_rootx() + (self.winfo_width() - w) // 2
        y = self.winfo_rooty() + self.S(40)
        y = min(y, self.winfo_screenheight() - h - self.S(60))
        win.geometry(f"{w}x{h}+{max(0, x)}+{max(0, y)}")
        win.minsize(self.S(600), min(self.S(420), h))

        body = tk.Frame(win, bg=P["card"], highlightbackground=P["border"],
                        highlightthickness=1)
        body.pack(fill="both", expand=True, padx=self.S(14), pady=(self.S(14), self.S(6)))
        body.columnconfigure(0, weight=1)

        def section(row: int, title: str) -> tk.Frame:
            head = tk.Frame(body, bg=P["card"])
            head.grid(row=row, column=0, sticky="ew", padx=self.S(16),
                      pady=(self.S(12), self.S(2)))
            tk.Label(head, text=title, bg=P["card"], fg=P["accent"], font=F_BOLD).pack(
                side="left")
            f = tk.Frame(body, bg=P["card"])
            f.grid(row=row + 1, column=0, sticky="ew", padx=self.S(16))
            return f

        # 规范说明
        f1 = section(0, "规范说明")
        self.lbl_note = tk.Label(f1, text="", bg=P["card"], fg=P["text"], font=F_SMALL,
                                 justify="left", anchor="w", wraplength=self.S(600))
        self.lbl_note.pack(fill="x")

        # 处理方式
        f2 = section(2, "处理方式")
        for text, val in (("正式处理（自动备份原文件）", "run"),
                          ("演练（不写文件）", "dry"),
                          ("只体检（看结构不改动）", "inspect")):
            ttk.Radiobutton(f2, text=text, value=val, variable=self.var_mode,
                            style="Radio.TRadiobutton",
                            command=self._update_summary).pack(anchor="w",
                                                               pady=(0, self.S(2)))
        out = tk.Frame(f2, bg=P["card"])
        out.pack(fill="x", pady=(self.S(6), 0))
        ttk.Radiobutton(out, text="原地覆盖", value="inplace", variable=self.var_output,
                        style="Radio.TRadiobutton",
                        command=self._on_output_change).pack(side="left")
        ttk.Radiobutton(out, text="输出到新文件夹", value="outdir", variable=self.var_output,
                        style="Radio.TRadiobutton",
                        command=self._on_output_change).pack(side="left",
                                                             padx=(self.S(18), self.S(8)))
        self.btn_out = ttk.Button(out, text="浏览…", style="Secondary.TButton",
                                  command=self.choose_outdir)
        self.btn_out.pack(side="left")
        tk.Label(out, textvariable=self.var_out, bg=P["card"], fg=P["muted"],
                 font=F_SMALL).pack(side="left", padx=self.S(8))
        self._on_output_change()

        # 可选项
        f3 = section(4, "可选项")
        g1 = tk.Frame(f3, bg=P["card"])
        g1.pack(fill="x")
        for text, var in (("设置页码", self.var_page),
                          ("处理落款（署名与成文日期）", self.var_sign),
                          ("表头加粗并跨页重复", self.var_header),
                          ("自动转换 .doc 旧格式", self.var_doc)):
            ttk.Checkbutton(g1, text=text, variable=var,
                            style="Check.TCheckbutton").pack(side="left",
                                                             padx=(0, self.S(16)))
        g2 = tk.Frame(f3, bg=P["card"])
        g2.pack(fill="x", pady=(self.S(6), 0))
        tk.Label(g2, text="落款方式：", bg=P["card"], fg=P["text"], font=F_BASE).pack(
            side="left")
        self.rb_noseal = ttk.Radiobutton(
            g2, text="不加盖印章（署名右空二字）", value=False, variable=self.var_seal,
            style="Radio.TRadiobutton")
        self.rb_noseal.pack(side="left")
        self.rb_seal = ttk.Radiobutton(
            g2, text="加盖印章（日期右空四字、署名居中）", value=True, variable=self.var_seal,
            style="Radio.TRadiobutton")
        self.rb_seal.pack(side="left", padx=self.S(14))
        g3 = tk.Frame(f3, bg=P["card"])
        g3.pack(fill="x", pady=(self.S(6), 0))
        ttk.Checkbutton(g3, text="按标准设置页面", variable=self.var_pagesetup,
                        style="Check.TCheckbutton").pack(side="left", padx=(0, self.S(16)))
        self.cb_cpl = ttk.Checkbutton(g3, text="严格每行 28 字", variable=self.var_cpl,
                                      style="Check.TCheckbutton")
        self.cb_cpl.pack(side="left", padx=(0, self.S(16)))
        ttk.Checkbutton(g3, text="成文日期转阿拉伯数字", variable=self.var_arabic,
                        style="Check.TCheckbutton").pack(side="left", padx=(0, self.S(16)))
        ttk.Checkbutton(g3, text="生成 JSON 报告文件", variable=self.var_report,
                        style="Check.TCheckbutton").pack(side="left")

        tk.Label(body, text="（两套规范的默认值不同，切换规范后此处会自动更新）",
                 bg=P["card"], fg=P["muted"], font=F_SMALL, anchor="w").grid(
            row=6, column=0, sticky="w", padx=self.S(16), pady=(self.S(10), self.S(4)))

        bar = tk.Frame(win, bg=P["bg"])
        bar.pack(fill="x", padx=self.S(14), pady=(0, self.S(14)))
        ttk.Button(bar, text="确定", style="Primary.TButton",
                   command=self._close_settings).pack(side="right")
        ttk.Button(bar, text="取消", style="Secondary.TButton",
                   command=self._cancel_settings).pack(side="right", padx=self.S(8))
        win.protocol("WM_DELETE_WINDOW", self._cancel_settings)
        win.bind("<Escape>", lambda e: self._cancel_settings())
        self._refresh_settings()

    def _close_settings(self) -> None:
        if self.settings_win is not None:
            self.settings_win.destroy()
            self.settings_win = None
        self._update_summary()

    def _cancel_settings(self) -> None:
        for name, val in self._snapshot.items():
            try:
                getattr(self, name).set(val)
            except Exception:
                pass
        self._close_settings()

    def _refresh_settings(self) -> None:
        """同步设置对话框里与规范相关的项（含置灰）。"""
        key = self.var_profile.get()
        prof = wf.PROFILES[key]
        gb = key == "gb9704"
        if self.settings_win is not None and self.settings_win.winfo_exists():
            try:
                self.lbl_note.configure(text=prof.note)
            except Exception:
                pass
            for w in (getattr(self, "rb_seal", None), getattr(self, "rb_noseal", None)):
                if w is None:
                    continue
                w.configure(style="Radio.TRadiobutton" if gb else "RadioDim.TRadiobutton")
                w.state(["!disabled"] if gb else ["disabled"])
            w = getattr(self, "cb_cpl", None)
            if w is not None:
                w.configure(style="Check.TCheckbutton" if gb else "CheckDim.TCheckbutton")
                w.state(["!disabled"] if gb else ["disabled"])
        self._update_summary()

    def _update_summary(self) -> None:
        prof = wf.PROFILES.get(self.var_profile.get())
        mode = MODE_LABEL.get(self.var_mode.get(), "")
        out = ("输出到新文件夹" if self.var_output.get() == "outdir" else "原地覆盖")
        if self.var_output.get() == "outdir" and self.out_dir:
            out += f"（{Path(self.out_dir).name}）"
        self.var_summary.set(f"当前设置：{prof.name if prof else ''}　·　{mode}　·　{out}"
                             f"　·　点「规范详情与选项…」可调整")
        try:
            self.btn_start.configure(text=MODE_BUTTON.get(self.var_mode.get(), "开始处理"))
        except Exception:
            pass

    # ------------------------------------------------------------------ 交互
    def toggle_log(self) -> None:
        if self.log_card is None:
            return
        if self.var_log_shown.get():
            self.log_card.grid_remove()
            self.var_log_shown.set(False)
            self.btn_log.configure(text="▸ 查看处理结果")
        else:
            self.log_card.grid()
            self.var_log_shown.set(True)
            self.btn_log.configure(text="▾ 收起处理结果")
            try:
                self.update_idletasks()
                self.scroll_canvas.yview_moveto(1.0)
            except Exception:
                pass

    def _show_log(self) -> None:
        if not self.var_log_shown.get():
            self.toggle_log()

    def _on_resize(self, event=None) -> None:
        if getattr(event, "widget", None) is not self:
            return
        width = self.winfo_width() - self.S(90)
        for lbl, margin in self._wrap_labels:
            try:
                lbl.configure(wraplength=max(self.S(240), width - margin))
            except Exception:
                pass

    def _on_theme_change(self, event=None) -> None:
        name = self.cmb_theme.get()
        key = next((k for k, v in THEMES.items() if v["name"] == name), "A")
        if key == self.P["key"]:
            return
        self._log_text = self.log.get("1.0", "end") if hasattr(self, "log") else ""
        shown = self.var_log_shown.get()
        self.P = dict(THEMES[key])
        self.var_theme.set(key)
        save_theme(key)
        if self.settings_win is not None:
            try:
                self.settings_win.destroy()
            except Exception:
                pass
            self.settings_win = None
        for child in list(self.winfo_children()):
            child.destroy()
        self._wrap_labels = []
        self.scale = max(1.0, self.winfo_fpixels("1i") / 96.0)
        self.configure(bg=self.P["bg"])
        self._build_all()
        if self._log_text:
            self.log.delete("1.0", "end")
            self.log.insert("1.0", self._log_text)
            self.log.see("end")
        if shown:
            self.log_card.grid()
            self.var_log_shown.set(True)
            self.btn_log.configure(text="▾ 收起处理结果")

    def _on_profile_change(self, first: bool = False) -> None:
        key = self.var_profile.get()
        prof = wf.PROFILES[key]
        self.lbl_badge.configure(text=f"当前标准：{prof.name}")
        self.var_seal.set(getattr(prof, "signature_mode", "simple") == "seal")
        self.var_arabic.set(getattr(prof, "arabic_date", True))
        self.var_pagesetup.set(bool(prof.page_setup))
        self._refresh_settings()
        if not first:
            self._log(f"已切换标准：{prof.name}")

    def _on_output_change(self) -> None:
        if self.var_output.get() == "outdir":
            if hasattr(self, "btn_out"):
                self.btn_out.configure(state="normal")
            self.var_out.set(self.out_dir or "（尚未选择输出文件夹）")
        else:
            if hasattr(self, "btn_out"):
                self.btn_out.configure(state="disabled")
            self.var_out.set("")
        self._update_summary()

    def choose_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="选择要规范的 Word 文档（可多选）",
            filetypes=[("Word 文档", "*.docx *.docm *.doc"), ("所有文件", "*.*")])
        if files:
            self.target_paths = [Path(f) for f in files]
            names = "、".join(Path(f).name for f in files[:5])
            more = f" 等 {len(files)} 个文件" if len(files) > 5 else ""
            self.var_target.set(f"已选择：{names}{more}")

    def choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含 Word 文档的文件夹")
        if folder:
            self.target_paths = [Path(folder)]
            self.var_target.set(f"已选择文件夹：{folder}")

    def choose_outdir(self) -> None:
        folder = filedialog.askdirectory(title="选择输出文件夹")
        if folder:
            self.out_dir = folder
            self._on_output_change()

    def clear_targets(self) -> None:
        self.target_paths = []
        self.var_target.set("尚未选择文件或文件夹")

    def show_about(self) -> None:
        messagebox.showinfo(f"关于 {APP_TITLE} v{APP_VERSION}", about_text())

    def open_location(self) -> None:
        target = None
        if self.last_result:
            target = (self.last_result.get("report_file")
                      or self.last_result.get("outdir")
                      or self.last_result.get("backup"))
            if not target and self.last_result.get("reports"):
                target = self.last_result["reports"][0].get("file")
        elif self.target_paths:
            target = str(self.target_paths[0])
        if not target:
            return
        p = Path(target)
        try:
            os.startfile(str(p.parent if p.is_file() else p))    # noqa: S606
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"无法打开：{exc}")

    # ------------------------------------------------------------------ 执行
    def _build_options(self) -> "wf.Options":
        key = self.var_profile.get()
        opts = wf.Options.from_profile(key)
        opts.do_signature = self.var_sign.get()
        opts.arabic_date = self.var_arabic.get()
        opts.page_number = self.var_page.get()
        opts.header_bold = self.var_header.get()
        opts.header_repeat = self.var_header.get()
        opts.convert_doc = self.var_doc.get()
        if key == "gb9704":
            opts.signature_mode = "seal" if self.var_seal.get() else "no_seal"
            if self.var_cpl.get():
                opts.chars_per_line = 28
        if not self.var_pagesetup.get():
            opts.page_setup = None
        return opts

    def start(self) -> None:
        if self.busy:
            return
        if not self.target_paths:
            messagebox.showwarning(APP_TITLE, "请先选择要处理的文件或文件夹。")
            return
        mode = self.var_mode.get()
        outdir = None
        if mode != "inspect" and self.var_output.get() == "outdir":
            if not self.out_dir:
                messagebox.showwarning(APP_TITLE, "请选择输出文件夹。")
                return
            outdir = self.out_dir
        self._show_log()
        self.busy = True
        self.btn_start.state(["disabled"])
        self.btn_start.configure(text="处理中…")
        self.btn_open.configure(state="disabled")
        self.progress.configure(value=0)
        self.var_status.set("正在处理…")
        args = (mode, outdir, self._build_options(), self.var_recursive.get(),
                list(self.target_paths), self.var_report.get())
        threading.Thread(target=self._worker, args=args, daemon=True).start()

    def _worker(self, mode, outdir, opts, recursive, targets, report) -> None:
        try:
            if mode == "inspect":
                self._inspect_worker(targets, recursive)
                return
            dry = mode == "dry"
            folders = [p for p in targets if p.is_dir()]
            files = [p for p in targets if p.is_file()]
            results = []
            total = len(folders) + len(files)
            done = 0

            def progress(i, n, f):
                self.queue.put(("progress", (done + (i - 1) / max(n, 1)) / max(total, 1),
                                f"正在处理：{f.name}"))

            for folder in folders:
                results.append(wf.format_folder(
                    folder, recursive=recursive, outdir=outdir, dry_run=dry, opts=opts,
                    progress=progress, write_report=report))
                done += 1
            if files:
                results.append(wf.format_files(
                    files, opts=opts, outdir=outdir, dry_run=dry, progress=progress,
                    write_report=report))
            self.queue.put(("done", self._merge(results), mode))
        except Exception:
            self.queue.put(("error", traceback.format_exc()))

    def _inspect_worker(self, targets, recursive) -> None:
        lines = []
        for p in targets:
            if p.is_dir():
                items = wf.inspect_folder(p, recursive)
            elif p.is_file():
                items = [wf.inspect_one(p)]
            else:
                continue
            lines.append(f"【体检】{p}")
            lines.append(f"共 {len(items)} 个 Word 文档（未做任何修改）")
            lines.append("-" * 66)
            for d in items:
                if d.get("status") != "ok":
                    lines.append(f"[读取失败] {d['name']}：{d.get('error')}")
                    continue
                c = d["counts"]
                lines.append(f"{d['name']}")
                lines.append(f"    段落 {d['paragraphs']}　表格 {d['tables']}"
                             f"　编号标题 一/（一）/1./（1） = "
                             f"{c.get(1, 0)}/{c.get(2, 0)}/{c.get(3, 0)}/{c.get(4, 0)}")
                lines.append(f"    首段（疑似大标题）：{d['title'][:46]}")
                for lvl, label in ((1, "一、"), (2, "（一）"), (3, "1."), (4, "（1）")):
                    if d[f"level{lvl}"]:
                        lines.append(f"    {label} {d[f'level{lvl}'][0]}")
            lines.append("")
        self.queue.put(("text", "\n".join(lines)))

    def _merge(self, results):
        if not results:
            return {"folder": "", "profile_name": "", "total": 0, "ok": 0, "error": 0,
                    "reports": [], "doc_converted": [], "doc_failed": [], "options": {}}
        if len(results) == 1:
            return results[0]
        m = dict(results[0])
        m["reports"] = [r for res in results for r in res.get("reports", [])]
        m["doc_converted"] = [x for res in results for x in res.get("doc_converted", [])]
        m["doc_failed"] = [x for res in results for x in res.get("doc_failed", [])]
        m["ok"] = sum(r.get("ok", 0) for r in results)
        m["error"] = sum(r.get("error", 0) for r in results)
        m["total"] = sum(r.get("total", 0) for r in results)
        m["folder"] = "；".join(str(r.get("folder", "")) for r in results)
        m["report_file"] = next((r.get("report_file") for r in results
                                 if r.get("report_file")), None)
        m["backup"] = next((r.get("backup") for r in results if r.get("backup")), None)
        m["outdir"] = next((r.get("outdir") for r in results if r.get("outdir")), None)
        return m

    # ------------------------------------------------------------------ 轮询
    def _poll(self) -> None:
        if self._closing:
            return
        try:
            while True:
                kind, *payload = self.queue.get_nowait()
                if kind == "progress":
                    frac, text = payload
                    self.progress.configure(value=max(0, min(100, frac * 100)))
                    self.var_status.set(text)
                elif kind == "text":
                    self._log(payload[0])
                    self._finish(None, None)
                elif kind == "done":
                    result, mode = payload
                    self.last_result = result
                    self._log("")
                    self._log(wf.summary_text(result, dry_run=(mode == "dry")))
                    self._finish(result, mode)
                elif kind == "error":
                    self._log("处理失败：\n" + payload[0])
                    self._finish(None, None, failed=True)
        except queue.Empty:
            pass
        self._poll_id = self.after(120, self._poll)

    def _finish(self, result, mode, failed: bool = False) -> None:
        self.busy = False
        self.btn_start.state(["!disabled"])
        self._update_summary()
        self.btn_open.configure(state="normal")
        if failed:
            self.var_status.set("处理失败，详见处理结果")
            self.progress.configure(value=0)
            return
        self.progress.configure(value=100)
        if result:
            ok, err = result.get("ok", 0), result.get("error", 0)
            self.var_status.set(f"完成：成功 {ok} 个，失败 {err} 个"
                                + ("（演练，未写文件）" if mode == "dry" else ""))
            if mode == "run" and err == 0 and self.interactive:
                messagebox.showinfo(
                    APP_TITLE,
                    f"处理完成：成功 {ok} 个文档。\n\n"
                    f"原文件已备份到各目录下的 _backup 文件夹。")
        else:
            self.var_status.set("体检完成（未修改任何文件）")

    def _clear_log(self) -> None:
        self.log.delete("1.0", "end")

    def _log(self, text: str) -> None:
        self.log.insert("end", text + "\n")
        self.log.see("end")

    def destroy(self) -> None:
        self._closing = True
        if self._poll_id:
            try:
                self.after_cancel(self._poll_id)
            except Exception:
                pass
            self._poll_id = None
        try:
            self.unbind_all("<MouseWheel>")
        except Exception:
            pass
        super().destroy()


# --------------------------------------------------------------------------
# 自检：界面布局审计 + 流程冒烟
# --------------------------------------------------------------------------
def layout_audit(app: "App", window=None) -> list:
    """检查窗口内控件是否被挤瘪或超出该窗口（返回问题清单）。

    window 默认为主窗口；传入设置对话框即可单独审计对话框。
    """
    win = window if window is not None else app
    win.deiconify()
    win.update_idletasks()
    win.update()
    problems: list = []
    W, H = win.winfo_width(), win.winfo_height()
    in_scroll = set()

    if win is app and app.scroll_inner is not None:
        def collect(w):
            for ch in w.winfo_children():
                in_scroll.add(ch)
                collect(ch)
        collect(app.scroll_inner)

    def walk(w):
        for ch in w.winfo_children():
            yield ch
            yield from walk(ch)

    for w in walk(win):
        if not w.winfo_ismapped() or w.winfo_toplevel() is not win:
            continue
        cls = w.winfo_class()
        if cls in ("Frame", "TFrame", "Canvas", "TScrollbar", "Text"):
            continue
        req, act = w.winfo_reqwidth(), w.winfo_width()
        if req > act + 1:
            problems.append(f"{cls}「{_text_of(w)}」宽度被压缩：需要{req} 实际{act}")
        if w in in_scroll:
            continue
        x = w.winfo_rootx() - win.winfo_rootx() + act
        y = w.winfo_rooty() - win.winfo_rooty() + w.winfo_height()
        if x > W + 1 or y > H + 1:
            problems.append(f"{cls}「{_text_of(w)}」超出窗口：右下({x},{y}) > 窗口({W},{H})")
    return problems


def _text_of(w) -> str:
    try:
        t = str(w.cget("text"))
    except Exception:
        t = ""
    return (t[:14] + "…") if len(t) > 14 else t


def run_smoke_test() -> int:
    """自动冒烟测试：不开对话框，直接跑一遍界面流程（供自检使用）。"""
    import shutil
    import tempfile
    import time

    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import selftest as st

    tmp = Path(tempfile.mkdtemp(prefix="wf_gui_"))
    fails: list[str] = []

    def _bail() -> None:
        print("GUI 自检超过 240 秒，判定卡死，强制退出")
        os._exit(3)

    watchdog = threading.Timer(240.0, _bail)
    watchdog.daemon = True
    watchdog.start()

    app = App()
    app.interactive = False
    try:
        folder = tmp / "文档"
        folder.mkdir()
        st.make_sample(folder / "样例.docx")

        # 1) 三套配色的布局审计（含设置对话框）
        for theme in THEMES:
            app.P = dict(THEMES[theme])
            app.update()
            problems = [p for p in layout_audit(app)
                        if "开始处理" in p or "超出窗口" in p or "开始演练" in p]
            print(f"  [GUI] 配色 {THEMES[theme]['name']} 主界面布局 → "
                  f"{'通过' if not problems else '发现 ' + str(len(problems)) + ' 项'}")
            fails.extend(f"布局[{theme}]: {p}" for p in problems)

        app.open_settings()
        app.update()
        app.deiconify()
        app.update()
        dlg_problems = layout_audit(app, window=app.settings_win)
        dlg_problems = [p for p in dlg_problems if "超出窗口" in p or "被压缩" in p]
        got_note = bool(app.lbl_note.cget("text"))
        dlg_ok = not dlg_problems and got_note
        print(f"  [GUI] 设置对话框（规范详情与选项）→ {'通过' if dlg_ok else '失败'}")
        if not dlg_ok:
            fails.append(f"设置对话框问题: {dlg_problems[:3]} note={got_note}")
        app._close_settings()
        app.update()

        # 2) 日志默认收起，开始后自动展开
        collapsed = not app.var_log_shown.get()
        print(f"  [GUI] 处理结果默认收起 → {'通过' if collapsed else '失败'}")
        if not collapsed:
            fails.append("日志未默认收起")

        def wait_idle(limit: float = 180.0) -> None:
            app.deiconify()
            t0 = time.time()
            while app.busy and time.time() - t0 < limit:
                app.update()
                time.sleep(0.05)
            app.update()

        # 3) 两套档案的演练
        for profile in ("company", "gb9704"):
            app.log.delete("1.0", "end")
            app.var_profile.set(profile)
            app._on_profile_change()
            app.target_paths = [folder]
            app.var_mode.set("dry")
            app.var_output.set("inplace")
            app.start()
            wait_idle()
            text = app.log.get("1.0", "end")
            prof = wf.PROFILES[profile]
            bad = []
            if prof.name not in text:
                bad.append("日志缺少标准名称")
            if "成功 1" not in text:
                bad.append("未显示处理成功")
            if "大标题：" not in text:
                bad.append("未输出处理摘要")
            if profile == "gb9704" and "页边距" not in text:
                bad.append("未输出页面设置")
            if not app.var_log_shown.get():
                bad.append("开始后日志未自动展开")
            print(f"  [GUI] {prof.name} → {'通过' if not bad else '失败 ' + str(bad)}")
            fails.extend(f"{profile}: {b}" for b in bad)

        # 4) 正式处理
        app.log.delete("1.0", "end")
        app.var_profile.set("company")
        app._on_profile_change()
        app.var_mode.set("run")
        app.start()
        wait_idle()
        text = app.log.get("1.0", "end")
        doc = wf.Document(io.BytesIO((folder / "样例.docx").read_bytes()))
        rf = doc.paragraphs[0].runs[0]._element.find(wf.qn("w:rPr")).find(wf.qn("w:rFonts"))
        ok = (rf.get(wf.qn("w:eastAsia")) == "方正小标宋简体"
              and (folder / "_backup" / "样例.docx").exists())
        if not ok:
            fails.append("formal: 正式处理未生效或未备份")
        if "成功 1" not in text:
            fails.append("formal: 未显示处理成功")
        if list(folder.glob("_format_report_*.json")):
            fails.append("formal: 生成了多余的 json 报告文件")
        print("  [GUI] 正式处理（原地+备份、不生成 json）→ " + ("通过" if ok else "失败"))

        # 5) 体检
        app.log.delete("1.0", "end")
        app.var_mode.set("inspect")
        app.start()
        wait_idle()
        text = app.log.get("1.0", "end")
        ok2 = "【体检】" in text and "未做任何修改" in text
        if not ok2:
            fails.append("inspect: 输出异常")
        print("  [GUI] 体检模式 → " + ("通过" if ok2 else "失败"))

        # 6) 取消设置应还原
        app.var_mode.set("run")
        app.open_settings()
        app.var_mode.set("inspect")
        app._cancel_settings()
        restored = app.var_mode.get() == "run"
        print(f"  [GUI] 设置取消后还原 → {'通过' if restored else '失败'}")
        if not restored:
            fails.append("取消设置未还原")

        print(f"GUI 冒烟测试：{'全部通过' if not fails else '失败'}")
        return 1 if fails else 0
    finally:
        watchdog.cancel()
        app.destroy()
        shutil.rmtree(tmp, ignore_errors=True)


def main() -> int:
    global REALNAME
    args = sys.argv[1:]
    theme = None
    if "--theme" in args:
        theme = args[args.index("--theme") + 1].upper()
    if "--set-theme" in args:
        key = args[args.index("--set-theme") + 1].upper()
        if key not in THEMES:
            print(f"未知配色：{key}（可选 {'、'.join(THEMES)}）")
            return 2
        ok = save_theme(key)
        print(f"已把默认配色设为 {THEMES[key]['name']}："
              f"{'成功' if ok else '写入失败'}")
        return 0 if ok else 1
    if "--selftest" in args:
        return run_smoke_test()
    cfg = load_config()
    REALNAME = cfg["realname"]
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    app = App(theme=theme or cfg["theme"])
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
