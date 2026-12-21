# -*- coding: utf-8 -*-
"""图谱添加小工具 —— 桌面窗口界面（tkinter）。

五个页签：
    图谱加标题 / 书签转目录 / 书签 & 链接 / A4·Letter 转换 / 连续页码
所有处理都在本机完成，不联网。
"""

import os
import queue
import sys
import threading
import traceback

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

import core

APP_TITLE = "图谱添加小工具"
APP_VERSION = "v1.0"

BG = "#eef2f8"
CARD = "#ffffff"
ACCENT = "#1f6feb"
TEXT = "#1b2430"
MUTED = "#5b6b80"
OK_COLOR = "#137333"
ERR_COLOR = "#c5221f"

POS_LABELS = [("底部居中", "bottom-center"), ("底部靠右", "bottom-right"), ("底部靠左", "bottom-left"),
              ("顶部居中", "top-center"), ("顶部靠右", "top-right"), ("顶部靠左", "top-left")]


def base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} {APP_VERSION}")
        self.geometry("980x860")
        self.minsize(900, 820)
        self.configure(bg=BG)
        self.ui_font = self._pick_ui_font()
        self._init_style()
        self._build_header()

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=14, pady=(2, 6))

        self._build_tab_titles()
        self._build_tab_toc_from_bookmarks()
        self._build_tab_bookmarks()
        self._build_tab_convert()
        self._build_tab_pagenum()

        self._build_footer()

    # ------------------------------------------------------------------ 基础
    def _pick_ui_font(self):
        fams = set(tkfont.families(self))
        for f in ("Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB",
                  "Noto Sans CJK SC", "WenQuanYi Micro Hei", "Source Han Sans SC",
                  "AR PL UMing CN"):
            if f in fams:
                return f
        return "TkDefaultFont"

    def _init_style(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        f = self.ui_font
        st.configure(".", font=(f, 10), background=BG, foreground=TEXT)
        st.configure("TFrame", background=CARD)
        st.configure("Card.TFrame", background=CARD)
        st.configure("TLabel", background=CARD, foreground=TEXT)
        st.configure("Muted.TLabel", background=CARD, foreground=MUTED, font=(f, 9))
        st.configure("TLabelframe", background=CARD)
        st.configure("TLabelframe.Label", background=CARD, foreground=ACCENT, font=(f, 10, "bold"))
        st.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 4, 0, 0))
        st.configure("TNotebook.Tab", font=(f, 10), padding=(16, 8), background="#dde5f0",
                     foreground="#3a4a5e", borderwidth=0)
        st.map("TNotebook.Tab",
               background=[("selected", CARD), ("active", "#e9eef6")],
               foreground=[("selected", ACCENT)],
               font=[("selected", (f, 10, "bold"))])
        st.configure("TButton", font=(f, 10), padding=(12, 6))
        st.configure("Accent.TButton", font=(f, 11, "bold"), padding=(20, 8),
                     background=ACCENT, foreground="#ffffff", borderwidth=0)
        st.map("Accent.TButton",
               background=[("active", "#1558c0"), ("disabled", "#9db8e6")],
               foreground=[("disabled", "#f0f4fb")])
        st.configure("TEntry", padding=4)
        st.configure("TCombobox", padding=3)
        st.configure("TCheckbutton", background=CARD)

    def _build_header(self):
        f = self.ui_font
        h = tk.Frame(self, bg=BG)
        h.pack(fill="x", padx=18, pady=(14, 6))
        bar = tk.Frame(h, bg=ACCENT, width=5, height=46)
        bar.pack(side="left", fill="y", padx=(0, 12))
        bar.pack_propagate(False)
        col = tk.Frame(h, bg=BG)
        col.pack(side="left", fill="x", expand=True)
        tk.Label(col, text=APP_TITLE, bg=BG, fg="#16324f",
                 font=(f, 17, "bold")).pack(anchor="w")
        tk.Label(col, text="图谱加标题 · 书签转目录 · 书签&链接管理 · A4/Letter 转换 · 连续页码　|　本机离线处理",
                 bg=BG, fg=MUTED, font=(f, 9)).pack(anchor="w", pady=(2, 0))
        tk.Label(h, text=APP_VERSION, bg=BG, fg=MUTED, font=(f, 9)).pack(side="right", anchor="n")

    def _build_footer(self):
        tk.Label(self, text="所有处理都在本机完成，文件不会上传网络", bg=BG, fg=MUTED,
                 font=(self.ui_font, 8)).pack(pady=(0, 6))

    # ------------------------------------------------------------------ 小工具
    def _new_tab(self):
        t = ttk.Frame(self.nb, style="Card.TFrame", padding=(4, 6))
        t.columnconfigure(1, weight=1)
        return t

    def _file_row(self, parent, row, label, var, browse_cmd, btn_text="浏览…"):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=(18, 10), pady=7)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, columnspan=2, sticky="ew", pady=7, padx=(0, 6))
        ttk.Button(parent, text=btn_text, command=browse_cmd, width=8).grid(row=row, column=3, padx=(4, 18), pady=7)

    def _param(self, parent, row, col, label, widget):
        """在 grid 里放一个 标签+控件，col 为 0/2/4 起始列。"""
        ttk.Label(parent, text=label).grid(row=row, column=col, sticky="e", padx=(18 if col == 0 else 12, 6), pady=6)
        widget.grid(row=row, column=col + 1, sticky="w", pady=6, padx=(0, 6))

    def _browse_open(self, var, title, types):
        p = filedialog.askopenfilename(title=title, filetypes=types)
        if p:
            var.set(p)

    def _browse_save(self, var, title, defname, types):
        p = filedialog.asksaveasfilename(title=title, initialfile=defname, defaultextension=".pdf",
                                         filetypes=types)
        if p:
            var.set(p)

    def _set_status(self, label, text, ok=None):
        color = MUTED if ok is None else (OK_COLOR if ok else ERR_COLOR)
        label.configure(text=text, fg=color)

    def _run_async(self, btn, status, work, on_done):
        """后台线程执行 work()，主线程轮询队列取结果（tkinter 只能在主线程操作界面）。"""
        btn.configure(state="disabled")
        self._set_status(status, "处理中，请稍候…")
        self.update_idletasks()
        q = queue.Queue()

        def runner():
            try:
                q.put((work(), None))
            except Exception as e:  # noqa: BLE001
                traceback.print_exc()
                q.put((None, e))

        threading.Thread(target=runner, daemon=True).start()

        def poll():
            try:
                res, err = q.get_nowait()
            except queue.Empty:
                self.after(60, poll)
                return
            self._finish(btn, status, res, err, on_done)

        self.after(60, poll)

    def _finish(self, btn, status, res, err, on_done):
        btn.configure(state="normal")
        if err is not None:
            self._set_status(status, "✘ 处理失败：" + str(err), ok=False)
        else:
            on_done(res)

    # ================================================================== 页签1：图谱加标题
    def _build_tab_titles(self):
        t = self._new_tab()
        self.nb.add(t, text="  图谱加标题  ")

        self.pdf1 = tk.StringVar()
        self.toc_path = tk.StringVar()
        self.title_font = tk.StringVar(value=core.MIXED_CN_LATIN)
        self.title_size = tk.StringVar(value="10")
        self.title_left = tk.StringVar(value="56")
        self.title_bottom = tk.StringVar(value="28")
        self.title_wrap = tk.StringVar(value="42")
        self.title_align = tk.StringVar(value="居中对齐")
        self.title_out = tk.StringVar()

        self._file_row(t, 0, "图谱 PDF", self.pdf1,
                       lambda: self._pick_pdf(self.pdf1, lambda: (self._default_title_out(), self._check_toc_pages(True))), "选择…")
        self._file_row(t, 1, "标题表 TOC.xlsx", self.toc_path,
                       self._pick_toc, "选择…")
        # 页数核对提示紧跟在 TOC 行下方，选完 PDF / TOC 立即反馈
        self.title_match = tk.Label(t, text="选择 PDF 和 TOC 后自动核对页数", bg=CARD, fg=MUTED,
                                    font=(self.ui_font, 10), anchor="w", justify="left")
        self.title_match.grid(row=2, column=0, columnspan=4, sticky="w", padx=(20, 18), pady=(0, 2))

        # 参数区
        box = ttk.LabelFrame(t, text=" 标题参数（在软件里设置：字体 / 字号 / 对齐 / 间距 / 换行） ", padding=(4, 6))
        box.grid(row=3, column=0, columnspan=4, sticky="ew", padx=14, pady=(8, 4))
        for c in (1, 3, 5):
            box.columnconfigure(c, weight=1)

        ttk.Label(box, text="字体").grid(row=0, column=0, sticky="e", padx=(14, 6), pady=6)
        cb = ttk.Combobox(box, textvariable=self.title_font,
                          values=[core.MIXED_CN_LATIN, core.PURE_SONG, core.PURE_TIMES],
                          state="readonly", width=18)
        cb.grid(row=0, column=1, sticky="w", pady=6)
        ttk.Label(box, text="字号 (pt)").grid(row=0, column=2, sticky="e", padx=(16, 6), pady=6)
        ttk.Spinbox(box, from_=6, to=36, textvariable=self.title_size, width=8).grid(row=0, column=3, sticky="w", pady=6)
        ttk.Label(box, text="对齐方式").grid(row=0, column=4, sticky="e", padx=(16, 6), pady=6)
        ttk.Combobox(box, textvariable=self.title_align, values=["左对齐", "居中对齐", "右对齐"],
                     state="readonly", width=10).grid(row=0, column=5, sticky="w", pady=6)

        ttk.Label(box, text="与左侧间距").grid(row=1, column=0, sticky="e", padx=(14, 6), pady=6)
        ttk.Spinbox(box, from_=0, to=600, increment=1, textvariable=self.title_left, width=8).grid(row=1, column=1, sticky="w", pady=6)
        ttk.Label(box, text="与底部间距").grid(row=1, column=2, sticky="e", padx=(16, 6), pady=6)
        ttk.Spinbox(box, from_=0, to=400, increment=1, textvariable=self.title_bottom, width=8).grid(row=1, column=3, sticky="w", pady=6)
        ttk.Label(box, text="每行字数(换行)").grid(row=1, column=4, sticky="e", padx=(16, 6), pady=6)
        ttk.Spinbox(box, from_=5, to=200, textvariable=self.title_wrap, width=8).grid(row=1, column=5, sticky="w", pady=6)

        ttk.Button(t, text="重新读取 TOC 标题", command=self._load_toc_params).grid(
            row=4, column=0, columnspan=2, sticky="w", padx=18, pady=(2, 4))
        self._file_row(t, 5, "输出 PDF", self.title_out,
                       lambda: self._browse_save(self.title_out, "保存为", "Result.pdf", [("PDF", "*.pdf")]), "另存…")

        self.btn1 = ttk.Button(t, text="一键生成标题 + 书签", style="Accent.TButton", command=self.do_titles)
        self.btn1.grid(row=6, column=0, columnspan=4, pady=(10, 6))
        self.status1 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=820, justify="left")
        self.status1.grid(row=7, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 6))

    def _pick_pdf(self, var, after=None):
        p = filedialog.askopenfilename(title="选择 PDF", filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")])
        if p:
            var.set(p)
            if after:
                after()

    def _pick_toc(self):
        p = filedialog.askopenfilename(title="选择标题表", filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")])
        if p:
            self.toc_path.set(p)
            self._load_toc_params()

    def _load_toc_params(self):
        p = self.toc_path.get().strip()
        if not p:
            self._set_status(self.status1, "请先选择 TOC.xlsx", ok=False)
            return
        try:
            cfg = core.read_toc_xlsx(p)
        except Exception as e:  # noqa: BLE001
            self._set_status(self.status1, "✘ 读取 TOC 失败：" + str(e), ok=False)
            return
        # 字体/字号/对齐等一律以界面当前设置为准，TOC 只提供标题列表
        titles = cfg.get("titles") or []
        preview = titles[0] if titles else ""
        self._default_title_out()
        if self.pdf1.get().strip():
            self._check_toc_pages(True)
        else:
            self._check_toc_pages(False)
            self._set_status(self.status1, "已读取 TOC：共 %d 条标题（如“%s”）；字体、字号、对齐等按界面设置为准"
                             % (len(titles), preview), ok=True)

    @staticmethod
    def _count_diff_text(pages, num):
        """返回 TOC 相比 PDF 多了/少了多少条的人话说明。"""
        if num < pages:
            diff = pages - num
            if diff == 1:
                return "TOC 少了 1 条（缺第 %d 页对应的标题）" % pages
            return "TOC 少了 %d 条（缺第 %d～%d 页对应的标题）" % (diff, num + 1, pages)
        if num > pages:
            diff = num - pages
            if diff == 1:
                return "TOC 多了 1 条（多在第 %d 行）" % num
            return "TOC 多了 %d 条（多在第 %d～%d 行）" % (diff, pages + 1, num)
        return ""

    def _check_toc_pages(self, show_status=True):
        """核对 PDF 页数与 TOC 行数（每行一个标题，应一一相等）。"""
        pdf = self.pdf1.get().strip()
        toc = self.toc_path.get().strip()
        pages = None
        num = None
        if pdf and os.path.isfile(pdf):
            try:
                pages = core.count_pdf_pages(pdf)
            except Exception:
                pages = None
        if toc and os.path.isfile(toc):
            try:
                num = len(core.read_toc_xlsx(toc).get("titles") or [])
            except Exception:
                num = None
        lb = getattr(self, "title_match", None)
        if lb is None:
            return None
        if pages is None and num is None:
            lb.configure(text="选择 PDF 和 TOC 后自动核对页数", fg=MUTED)
        elif pages is None:
            lb.configure(text="TOC：%d 条标题 ｜ 待选 PDF" % num, fg=MUTED)
        elif num is None:
            lb.configure(text="PDF：%d 页 ｜ 待选 TOC" % pages, fg=MUTED)
        elif pages == num:
            lb.configure(text="✔ PDF：%d 页 ｜ TOC：%d 条 → 数量一致" % (pages, num), fg=OK_COLOR)
            return True
        else:
            diff_text = self._count_diff_text(pages, num)
            lb.configure(text="✘ PDF：%d 页 ｜ TOC：%d 条 → %s" % (pages, num, diff_text), fg=ERR_COLOR)
            return False
        return None

    def _default_title_out(self):
        p = self.pdf1.get().strip()
        if p:
            d = os.path.dirname(p)
            stem = os.path.splitext(os.path.basename(p))[0]
            self.title_out.set(os.path.join(d, stem + "_图谱标题.pdf"))

    def do_titles(self):
        pdf = self.pdf1.get().strip()
        toc = self.toc_path.get().strip()
        out = self.title_out.get().strip()
        if not pdf or not toc:
            self._set_status(self.status1, "请先选择图谱 PDF 和 TOC.xlsx", ok=False)
            return
        if not out:
            self._default_title_out()
            out = self.title_out.get()
        try:
            size = float(self.title_size.get())
            left = float(self.title_left.get())
            bottom = float(self.title_bottom.get())
            wrap_len = int(float(self.title_wrap.get()))
        except ValueError:
            self._set_status(self.status1, "字号/间距/换行长度必须是数字", ok=False)
            return
        align_text = self.title_align.get()
        align = {"左对齐": "left", "居中对齐": "center", "右对齐": "right"}.get(align_text, "center")
        font = self.title_font.get()

        # 生成前先核对页数，不匹配直接红字提示，不启动处理
        try:
            pages = core.count_pdf_pages(pdf)
            nt = len(core.read_toc_xlsx(toc).get("titles") or [])
        except Exception as e:  # noqa: BLE001
            self._set_status(self.status1, "✘ 读取失败：" + str(e), ok=False)
            return
        if pages != nt:
            self._check_toc_pages(False)
            self._set_status(self.status1, "✘ 数量不一致：PDF 共 %d 页，TOC 共 %d 条标题——%s。"
                             "TOC 每行对应 PDF 一页，请据提示补齐或删减后再生成。"
                             % (pages, nt, self._count_diff_text(pages, nt)), ok=False)
            return

        def work():
            cfg = core.read_toc_xlsx(toc)
            n = core.add_titles(pdf, out, cfg["titles"], font=font, size=size, left_margin=left,
                                bottom_margin=bottom, wrap_length=wrap_len, align=align)
            return n, len(cfg["titles"]), core.describe_fonts(font)

        self._run_async(self.btn1, self.status1, work, lambda r: self._set_status(
            self.status1, "✔ 完成：共 %d 页，已写入 %d 条标题并生成同名书签（%s）\n实际使用字体：%s\n输出：%s"
            % (r[0], r[1], self.title_align.get(), r[2], out), ok=True))

    # ================================================================== 页签2：书签转目录
    def _build_tab_toc_from_bookmarks(self):
        t = self._new_tab()
        self.nb.add(t, text="  书签转目录  ")

        self.toc2_pdf = tk.StringVar()
        self.toc2_heading = tk.StringVar(value="目  录")
        self.toc2_font = tk.StringVar(value=core.MIXED_CN_LATIN)
        self.toc2_size = tk.StringVar(value="10.5")
        self.toc2_link = tk.BooleanVar(value=True)
        self.toc2_out = tk.StringVar()
        self.toc2_level_vars = []        # 4 行：{size,bold,indent,leading,dots}

        self._file_row(t, 0, "PDF（已有书签）", self.toc2_pdf,
                       lambda: self._pick_pdf(self.toc2_pdf, self._default_toc2_out), "选择…")

        box = ttk.LabelFrame(t, text=" 目录样式 ", padding=(4, 6))
        box.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(8, 4))
        box.columnconfigure(1, weight=1)
        box.columnconfigure(3, weight=1)
        ttk.Label(box, text="目录标题").grid(row=0, column=0, sticky="e", padx=(14, 6), pady=5)
        ttk.Entry(box, textvariable=self.toc2_heading).grid(row=0, column=1, sticky="w", pady=5)
        ttk.Label(box, text="字体").grid(row=0, column=2, sticky="e", padx=(16, 6), pady=5)
        ttk.Combobox(box, textvariable=self.toc2_font,
                     values=[core.MIXED_CN_LATIN, core.PURE_SONG, core.PURE_TIMES],
                     state="readonly", width=18).grid(row=0, column=3, sticky="w", pady=5)
        ttk.Label(box, text="字号 (pt)").grid(row=1, column=0, sticky="e", padx=(14, 6), pady=5)
        ttk.Spinbox(box, from_=6, to=24, increment=0.5, textvariable=self.toc2_size, width=8).grid(
            row=1, column=1, sticky="w", pady=5)
        ttk.Checkbutton(box, text="超链接样式：条目显示为正蓝色（鼠标移上去变手型，点击跳转）",
                        variable=self.toc2_link).grid(row=1, column=2, columnspan=2, sticky="w", padx=(16, 6), pady=5)

        # ---- 按大纲级别直接设置（不再用弹窗） ----
        style_box = ttk.LabelFrame(t, text=" 按大纲级别样式（1～4 级；更深层级沿用第 4 级） ", padding=(4, 5))
        style_box.grid(row=2, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        table = ttk.Frame(style_box, style="Card.TFrame", padding=(10, 6))
        table.grid(row=0, column=0, sticky="w", padx=8, pady=(2, 2))
        headers = ["大纲级别", "字号 (pt)", "加粗", "缩进量 (pt)", "行距 (pt)", "点线引导"]
        for c, htxt in enumerate(headers):
            tk.Label(table, text=htxt, bg=CARD, fg=TEXT, font=(self.ui_font, 10, "bold")).grid(
                row=0, column=c, padx=(8, 10), pady=(0, 5), sticky="w")
        level_names = ["一级大纲（1 级）", "二级大纲（2 级）", "三级大纲（3 级）", "四级大纲（4 级）"]
        for i in range(1, core.TOC_LEVEL_COUNT + 1):
            row_vars = {
                "size": tk.StringVar(value=""),
                "bold": tk.BooleanVar(value=False),
                "indent": tk.StringVar(value=""),
                "leading": tk.StringVar(value=""),
                "dots": tk.BooleanVar(value=True),
            }
            self.toc2_level_vars.append(row_vars)
            tk.Label(table, text=level_names[i - 1], bg=CARD, fg=TEXT, font=(self.ui_font, 10)).grid(
                row=i, column=0, padx=(8, 10), pady=4, sticky="w")
            ttk.Spinbox(table, from_=4, to=72, increment=0.5, textvariable=row_vars["size"], width=7).grid(
                row=i, column=1, padx=(8, 10), pady=4, sticky="w")
            ttk.Checkbutton(table, text="加粗", variable=row_vars["bold"]).grid(
                row=i, column=2, padx=(8, 10), pady=4, sticky="w")
            ttk.Spinbox(table, from_=0, to=500, increment=1, textvariable=row_vars["indent"], width=8).grid(
                row=i, column=3, padx=(8, 10), pady=4, sticky="w")
            ttk.Spinbox(table, from_=4, to=200, increment=0.5, textvariable=row_vars["leading"], width=8).grid(
                row=i, column=4, padx=(8, 10), pady=4, sticky="w")
            ttk.Checkbutton(table, text="画点线", variable=row_vars["dots"]).grid(
                row=i, column=5, padx=(8, 10), pady=4, sticky="w")

        sbar = ttk.Frame(style_box)
        sbar.grid(row=1, column=0, sticky="ew", padx=14, pady=(2, 4))
        ttk.Button(sbar, text="恢复默认样式", width=14, command=self._reset_toc_level_vars).pack(side="left")
        ttk.Label(sbar, text="单位 pt；缩进相对左页边距 72pt（一级默认 0，以后每级约 +18.9pt）；行距不小于字号 1.05 倍。"
                             "右侧“字号 (pt)”为基础字号：决定目录标题大小，也用于“恢复默认样式”。",
                  style="Muted.TLabel", wraplength=720, justify="left").pack(side="left", padx=(12, 0))
        self._reset_toc_level_vars()

        ttk.Label(t, text="提示：读取 PDF 现有书签，自动生成目录页插入到文首；每个条目（含右侧页码）都是超链接，点击即跳到对应页。"
                          "在“按大纲级别样式”中可为 1～4 级分别设置字号、加粗、缩进量、行距和点线引导开关；取消勾选超链接样式则只保留链接、不改文字颜色。",
                  style="Muted.TLabel", wraplength=880, justify="left").grid(
            row=3, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 2))

        self._file_row(t, 4, "输出 PDF", self.toc2_out,
                       lambda: self._browse_save(self.toc2_out, "保存为", "带目录.pdf", [("PDF", "*.pdf")]), "另存…")

        self.btn2 = ttk.Button(t, text="生成目录页（插入文首）", style="Accent.TButton", command=self.do_toc_from_bookmarks)
        self.btn2.grid(row=5, column=0, columnspan=4, pady=(8, 4))
        self.status2 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=880, justify="left")
        self.status2.grid(row=6, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 4))

    def _default_toc2_out(self):
        p = self.toc2_pdf.get().strip()
        if p:
            self.toc2_out.set(os.path.join(os.path.dirname(p), os.path.splitext(os.path.basename(p))[0] + "_带目录.pdf"))

    def _toc_base_size(self):
        try:
            v = float(self.toc2_size.get())
            return v if v > 0 else 10.5
        except Exception:
            return 10.5

    def _reset_toc_level_vars(self):
        """把 4 行级别样式恢复为当前基础字号下的默认值。"""
        if not self.toc2_level_vars:
            return
        defaults = core.normalize_toc_level_styles(self._toc_base_size())
        for row, lv in zip(self.toc2_level_vars, range(1, core.TOC_LEVEL_COUNT + 1)):
            st = defaults[lv]
            row["size"].set("%g" % st["size"])
            row["bold"].set(bool(st["bold"]))
            row["indent"].set("%g" % round(st["indent"], 2))
            row["leading"].set("%g" % round(st["leading"], 2))
            row["dots"].set(bool(st["dots"]))

    def _read_toc_level_styles(self):
        """读取页面上 4 行级别样式；不合法时抛 ValueError（带中文说明）。"""
        styles = {}
        for i, row in enumerate(self.toc2_level_vars, 1):
            try:
                sz = float(row["size"].get())
                indent = float(row["indent"].get())
                leading = float(row["leading"].get())
            except ValueError:
                raise ValueError("第 %d 级的字号、缩进量、行距都必须是数字" % i)
            if not (4 <= sz <= 72):
                raise ValueError("第 %d 级字号应在 4～72 pt 之间" % i)
            if not (0 <= indent <= 500):
                raise ValueError("第 %d 级缩进量应在 0～500 pt 之间" % i)
            if not (4 <= leading <= 200):
                raise ValueError("第 %d 级行距应在 4～200 pt 之间" % i)
            if leading < sz * 1.05 - 1e-6:
                raise ValueError("第 %d 级行距 %.2g pt 小于字号的 1.05 倍（约 %.1f pt），多行标题会重叠；请调大行距"
                                 % (i, leading, sz * 1.05))
            styles[i] = {"size": sz, "bold": bool(row["bold"].get()), "indent": indent,
                         "leading": leading, "dots": bool(row["dots"].get())}
        return styles

    def do_toc_from_bookmarks(self):
        pdf = self.toc2_pdf.get().strip()
        out = self.toc2_out.get().strip()
        if not pdf:
            self._set_status(self.status2, "请先选择 PDF", ok=False)
            return
        if not out:
            self._default_toc2_out()
            out = self.toc2_out.get()
        try:
            size = float(self.toc2_size.get())
            if not (6 <= size <= 24):
                raise ValueError
        except ValueError:
            self._set_status(self.status2, "字号必须是 6～24 之间的数字", ok=False)
            return
        heading = self.toc2_heading.get() or "目  录"
        font = self.toc2_font.get()
        link_style = bool(self.toc2_link.get())
        try:
            level_styles = self._read_toc_level_styles()
        except ValueError as e:
            self._set_status(self.status2, "✘ " + str(e), ok=False)
            return

        def work():
            return core.bookmarks_to_toc(pdf, out, heading=heading, font=font, size=size,
                                         link_style=link_style, level_styles=level_styles)

        self._run_async(self.btn2, self.status2, work, lambda k: self._set_status(
            self.status2, "✔ 完成：生成 %d 页带超链接的目录并插入到文首（点击条目/页码可跳转）\n输出：%s" % (k, out), ok=True))

    # ================================================================== 页签4：A4 / Letter 转换
    def _build_tab_convert(self):
        t = self._new_tab()
        self.nb.add(t, text="  A4 / Letter 转换  ")

        self.conv_pdf = tk.StringVar()
        self.conv_target = tk.StringVar(value="A4")
        self.conv_out = tk.StringVar()

        self._file_row(t, 0, "原 PDF", self.conv_pdf,
                       lambda: self._pick_pdf(self.conv_pdf, self._default_conv_out), "选择…")

        box = ttk.LabelFrame(t, text=" 目标纸张 ", padding=(4, 6))
        box.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(10, 4))
        ttk.Radiobutton(box, text="A4（210 × 297 mm）", variable=self.conv_target, value="A4",
                        command=self._default_conv_out).grid(row=0, column=0, sticky="w", padx=14, pady=6)
        ttk.Radiobutton(box, text="Letter（8.5 × 11 in）", variable=self.conv_target, value="Letter",
                        command=self._default_conv_out).grid(row=0, column=1, sticky="w", padx=14, pady=6)

        ttk.Label(t, text="提示：页面内容等比缩放并居中到目标纸张，不裁剪、不变形；横版页面自动保持横版；原有书签保留。",
                  style="Muted.TLabel", wraplength=820, justify="left").grid(
            row=2, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 4))

        self._file_row(t, 3, "输出 PDF", self.conv_out,
                       lambda: self._browse_save(self.conv_out, "保存为", "转换.pdf", [("PDF", "*.pdf")]), "另存…")

        self.btn4 = ttk.Button(t, text="开始转换", style="Accent.TButton", command=self.do_convert)
        self.btn4.grid(row=4, column=0, columnspan=4, pady=(10, 6))
        self.status4 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=820, justify="left")
        self.status4.grid(row=5, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 6))

    def _default_conv_out(self):
        p = self.conv_pdf.get().strip()
        if p:
            stem = os.path.splitext(os.path.basename(p))[0]
            self.conv_out.set(os.path.join(os.path.dirname(p), "%s_%s.pdf" % (stem, self.conv_target.get())))

    def do_convert(self):
        pdf = self.conv_pdf.get().strip()
        out = self.conv_out.get().strip()
        if not pdf:
            self._set_status(self.status4, "请先选择 PDF", ok=False)
            return
        if not out:
            self._default_conv_out()
            out = self.conv_out.get()
        target = self.conv_target.get()

        def work():
            return core.convert_page_size(pdf, out, target=target)

        self._run_async(self.btn4, self.status4, work, lambda n: self._set_status(
            self.status4, "✔ 完成：%d 页已转换为 %s（等比缩放、居中、书签保留）\n输出：%s" % (n, target, out), ok=True))

    # ================================================================== 页签5：连续页码
    def _build_tab_pagenum(self):
        t = self._new_tab()
        self.nb.add(t, text="  连续页码  ")

        self.pn_pdf = tk.StringVar()
        self.pn_fmt = tk.StringVar(value="第 {n} 页 共 {total} 页")
        self.pn_start = tk.StringVar(value="1")
        self.pn_size = tk.StringVar(value="9")
        self.pn_pos = tk.StringVar(value="底部居中")
        self.pn_margin = tk.StringVar(value="24")
        self.pn_skip = tk.BooleanVar(value=False)
        self.pn_out = tk.StringVar()

        self._file_row(t, 0, "PDF", self.pn_pdf,
                       lambda: self._pick_pdf(self.pn_pdf, self._default_pn_out), "选择…")

        box = ttk.LabelFrame(t, text=" 页码设置 ", padding=(4, 6))
        box.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(10, 4))
        for c in (1, 3, 5):
            box.columnconfigure(c, weight=1)

        ttk.Label(box, text="格式").grid(row=0, column=0, sticky="e", padx=(14, 6), pady=6)
        ttk.Combobox(box, textvariable=self.pn_fmt, width=24,
                     values=["第 {n} 页 共 {total} 页", "{n} / {total}", "第 {n} 页", "- {n} -", "{n}"]).grid(
            row=0, column=1, sticky="w", pady=6)
        ttk.Label(box, text="起始页码").grid(row=0, column=2, sticky="e", padx=(16, 6), pady=6)
        ttk.Spinbox(box, from_=1, to=99999, textvariable=self.pn_start, width=8).grid(row=0, column=3, sticky="w", pady=6)
        ttk.Label(box, text="字号 (pt)").grid(row=0, column=4, sticky="e", padx=(16, 6), pady=6)
        ttk.Spinbox(box, from_=5, to=24, textvariable=self.pn_size, width=8).grid(row=0, column=5, sticky="w", pady=6)

        ttk.Label(box, text="位置").grid(row=1, column=0, sticky="e", padx=(14, 6), pady=6)
        ttk.Combobox(box, textvariable=self.pn_pos, values=[x[0] for x in POS_LABELS],
                     state="readonly", width=10).grid(row=1, column=1, sticky="w", pady=6)
        ttk.Label(box, text="边距 (pt)").grid(row=1, column=2, sticky="e", padx=(16, 6), pady=6)
        ttk.Spinbox(box, from_=0, to=200, textvariable=self.pn_margin, width=8).grid(row=1, column=3, sticky="w", pady=6)
        ttk.Checkbutton(box, text="跳过第 1 页（封面）", variable=self.pn_skip).grid(
            row=1, column=4, columnspan=2, sticky="w", padx=(16, 6), pady=6)

        ttk.Label(t, text="提示：格式里可用 {n} 表示当前页码、{total} 表示总页数（最大页码）。若图谱标题已居中放在页脚，"
                          "页码建议选“顶部靠右”或“底部靠右”，避免与标题重叠。",
                  style="Muted.TLabel", wraplength=820, justify="left").grid(
            row=2, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 4))

        self._file_row(t, 3, "输出 PDF", self.pn_out,
                       lambda: self._browse_save(self.pn_out, "保存为", "页码.pdf", [("PDF", "*.pdf")]), "另存…")

        self.btn5 = ttk.Button(t, text="添加连续页码", style="Accent.TButton", command=self.do_pagenum)
        self.btn5.grid(row=4, column=0, columnspan=4, pady=(10, 6))
        self.status5 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=820, justify="left")
        self.status5.grid(row=5, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 6))

    def _default_pn_out(self):
        p = self.pn_pdf.get().strip()
        if p:
            stem = os.path.splitext(os.path.basename(p))[0]
            self.pn_out.set(os.path.join(os.path.dirname(p), stem + "_页码.pdf"))

    def do_pagenum(self):
        pdf = self.pn_pdf.get().strip()
        out = self.pn_out.get().strip()
        if not pdf:
            self._set_status(self.status5, "请先选择 PDF", ok=False)
            return
        if not out:
            self._default_pn_out()
            out = self.pn_out.get()
        try:
            start = int(float(self.pn_start.get()))
            size = float(self.pn_size.get())
            margin = float(self.pn_margin.get())
        except ValueError:
            self._set_status(self.status5, "起始页码/字号/边距必须是数字", ok=False)
            return
        pos = dict(POS_LABELS).get(self.pn_pos.get(), "bottom-center")
        fmt = self.pn_fmt.get()
        skip = bool(self.pn_skip.get())

        def work():
            return core.add_page_numbers(pdf, out, fmt=fmt, start=start, font="宋体", size=size,
                                         position=pos, margin=margin, skip_first=skip)

        self._run_async(self.btn5, self.status5, work, lambda n: self._set_status(
            self.status5, "✔ 完成：已为 %d 页添加页码（%s，位置：%s）\n输出：%s" % (n, fmt, self.pn_pos.get(), out), ok=True))


    # ================================================================== 页签3：书签 & 链接
    def _build_tab_bookmarks(self):
        t = self._new_tab()
        self.nb.add(t, text="  书签 & 链接  ")

        self.bm_pdf = tk.StringVar()
        self.bm_panel = tk.BooleanVar(value=True)
        self.bm_out = tk.StringVar()
        self.link_r = tk.StringVar(value="0")
        self.link_g = tk.StringVar(value="0")
        self.link_b = tk.StringVar(value="255")

        self._file_row(t, 0, "PDF（书签/链接）", self.bm_pdf,
                       lambda: self._pick_pdf(self.bm_pdf, self._default_bm_out), "选择…")

        box = ttk.LabelFrame(t, text=" 书签操作 ", padding=(4, 8))
        box.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(8, 4))

        ttk.Label(box, text="缩放", width=8).grid(row=0, column=0, sticky="e", padx=(14, 6), pady=5)
        self.btn_bm_zoom = ttk.Button(box, text="一键承前缩放", width=16, command=self.do_bm_inherit_zoom)
        self.btn_bm_zoom.grid(row=0, column=1, sticky="w", pady=5, padx=(0, 10))
        ttk.Label(box, text="全部书签跳转改为“继承当前缩放”：点击书签只跳到位置，缩放比例保持你当前看到的大小，不再被书签自带的固定缩放改掉。",
                  style="Muted.TLabel", wraplength=560, justify="left").grid(
            row=0, column=2, columnspan=3, sticky="w", pady=5, padx=(0, 10))

        ttk.Label(box, text="展开/折叠", width=8).grid(row=1, column=0, sticky="e", padx=(14, 6), pady=5)
        bf = ttk.Frame(box, style="Card.TFrame")
        bf.grid(row=1, column=1, columnspan=2, sticky="w", pady=5, padx=(0, 10))
        self.btn_bm_expand = ttk.Button(bf, text="一键全部展开", width=14, command=lambda: self.do_bm_expanded(True))
        self.btn_bm_expand.pack(side="left")
        self.btn_bm_collapse = ttk.Button(bf, text="一键全部折叠", width=14, command=lambda: self.do_bm_expanded(False))
        self.btn_bm_collapse.pack(side="left", padx=(8, 0))
        ttk.Label(box, text="展开/折叠全部层级；同时把文档打开时的默认状态设为在左侧显示书签面板。",
                  style="Muted.TLabel", wraplength=430, justify="left").grid(
            row=1, column=3, columnspan=2, sticky="w", pady=5)
        ttk.Checkbutton(box, text="打开文档时自动显示书签面板（书签栏）", variable=self.bm_panel).grid(
            row=2, column=1, columnspan=3, sticky="w", pady=(0, 2))

        lbox = ttk.LabelFrame(t, text=" 链接管理 · 书签&链接审计 ", padding=(4, 6))
        lbox.grid(row=2, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))

        # 1) 链接缩放
        ttk.Label(lbox, text="链接缩放", width=8).grid(row=0, column=0, sticky="e", padx=(14, 6), pady=4)
        self.btn_link_zoom = ttk.Button(lbox, text="一键承前缩放", width=20, command=self.do_link_zoom)
        self.btn_link_zoom.grid(row=0, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox, text="仅改内部链接跳转为“承前缩放”（保持当前缩放），保留目标页与位置；不改颜色。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=0, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        # 2) 链接颜色（任意 RGB）
        ttk.Label(lbox, text="链接颜色", width=8).grid(row=1, column=0, sticky="e", padx=(14, 6), pady=4)
        cf = ttk.Frame(lbox, style="Card.TFrame")
        cf.grid(row=1, column=1, sticky="w", pady=3, padx=(0, 8))
        for ch, var in (("R", self.link_r), ("G", self.link_g), ("B", self.link_b)):
            tk.Label(cf, text=ch, bg=CARD, fg=TEXT, font=(self.ui_font, 10)).pack(side="left")
            ttk.Spinbox(cf, from_=0, to=255, increment=1, textvariable=var, width=4).pack(side="left", padx=(2, 7))
            var.trace_add("write", self._update_link_swatch)
        self.btn_link_color = ttk.Button(cf, text="应用链接颜色", width=14, command=self.do_link_color)
        self.btn_link_color.pack(side="left", padx=(2, 0))
        self.link_swatch = tk.Label(cf, width=3, bg="#0000ff", relief="solid", borderwidth=1)
        self.link_swatch.pack(side="left", padx=(8, 0))
        ttk.Label(lbox, text="按 RGB（0～255）设置有效链接颜色，默认正蓝 0,0,255；右侧方块可预览。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=1, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        # 3) 无效清理
        ttk.Label(lbox, text="无效清理", width=8).grid(row=2, column=0, sticky="e", padx=(14, 6), pady=4)
        self.btn_link_clean = ttk.Button(lbox, text="一键删除无效链接", width=20, command=self.do_link_clean)
        self.btn_link_clean.grid(row=2, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox, text="删除目标失效的无效链接；有效链接保持原样。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=2, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        # 4) 书签&链接审计
        ttk.Label(lbox, text="书签审计", width=8).grid(row=3, column=0, sticky="e", padx=(14, 6), pady=4)
        self.btn_audit = ttk.Button(lbox, text="审计书签和链接", width=20, command=self.do_audit)
        self.btn_audit.grid(row=3, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox, text="逐条检查书签与链接是否有效，弹窗查看并保存 TXT 报告。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=3, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        ttk.Label(t, text="提示：处理结果另存为新 PDF，原文件不会被改动；如输出路径与原文件相同则覆盖原文件（建议先另存）。",
                  style="Muted.TLabel", wraplength=820, justify="left").grid(
            row=3, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 4))

        self._file_row(t, 4, "输出 PDF", self.bm_out,
                       lambda: self._browse_save(self.bm_out, "保存为", "书签管理.pdf", [("PDF", "*.pdf")]), "另存…")

        self.status6 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=860, justify="left")
        self.status6.grid(row=5, column=0, columnspan=4, sticky="w", padx=20, pady=(8, 6))

    def _default_bm_out(self):
        p = self.bm_pdf.get().strip()
        if p:
            self.bm_out.set(os.path.join(os.path.dirname(p), os.path.splitext(os.path.basename(p))[0] + "_书签管理.pdf"))

    def _bm_prepare(self):
        pdf = self.bm_pdf.get().strip()
        if not pdf:
            self._set_status(self.status6, "请先选择 PDF", ok=False)
            return None, None
        out = self.bm_out.get().strip()
        if not out:
            self._default_bm_out()
            out = self.bm_out.get()
        return pdf, out

    def do_bm_inherit_zoom(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return
        show_panel = bool(self.bm_panel.get())

        def work():
            return core.bookmarks_inherit_zoom(pdf, out, show_panel=show_panel)

        self._run_async(self.btn_bm_zoom, self.status6, work, lambda n: self._set_status(
            self.status6, "✔ 完成：%d 条书签已改为“承前缩放”（跳转后保持当前缩放比例）\n输出：%s" % (n, out), ok=True))

    def do_bm_expanded(self, expand):
        pdf, out = self._bm_prepare()
        if not pdf:
            return
        btn = self.btn_bm_expand if expand else self.btn_bm_collapse
        show_panel = bool(self.bm_panel.get())

        def work():
            return core.set_bookmarks_expanded(pdf, out, expand=expand, show_panel=show_panel)

        word = "展开" if expand else "折叠"
        self._run_async(btn, self.status6, work, lambda n: self._set_status(
            self.status6, "✔ 完成：已一键%s全部书签（共 %d 条）\n输出：%s" % (word, n, out), ok=True))

    def _link_rgb(self):
        vals = []
        for name, var in (("R", self.link_r), ("G", self.link_g), ("B", self.link_b)):
            txt = var.get().strip()
            try:
                v = int(float(txt))
            except Exception:
                raise ValueError("%s 必须是 0～255 的整数" % name)
            if v < 0 or v > 255:
                raise ValueError("%s 必须在 0～255 之间" % name)
            vals.append(v)
        return tuple(vals)

    def _update_link_swatch(self, *_):
        try:
            rgb = self._link_rgb()
            self.link_swatch.configure(bg="#%02x%02x%02x" % rgb)
        except Exception:
            pass

    def do_link_zoom(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return

        def work():
            return core.links_inherit_zoom(pdf, out)

        def done(st):
            if st["total"] == 0:
                msg = "✔ 完成：文档中没有链接注解（Link），已另存副本。\n输出：%s" % out
            elif st["internal"] == 0:
                msg = ("✔ 完成：共检查 %d 条链接，其中没有内部跳转链接（外部链接无需缩放），颜色未改动。\n输出：%s"
                       % (st["total"], out))
            else:
                msg = ("✔ 完成：共检查 %d 条链接，其中 %d 条内部链接已改为“承前缩放”"
                       "（%d 条原有固定缩放被修正；其余 %d 条外部链接或无效链接未改动，颜色保持不变）\n输出：%s"
                       % (st["total"], st["internal"], st["zoom_changed"], st["total"] - st["internal"], out))
            self._set_status(self.status6, msg, ok=True)

        self._run_async(self.btn_link_zoom, self.status6, work, done)

    def do_link_color(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return
        try:
            rgb = self._link_rgb()
        except ValueError as e:
            self._set_status(self.status6, "✘ " + str(e), ok=False)
            return

        def work():
            return core.links_set_color(pdf, out, color=rgb)

        def done(st):
            if st["total"] == 0:
                msg = "✔ 完成：文档中没有链接注解（Link），已另存副本。\n输出：%s" % out
            else:
                msg = ("✔ 完成：%d 条有效链接的颜色已设为 RGB(%d,%d,%d)；%d 条无效链接未改动（跳转/缩放保持不变）\n输出：%s"
                       % (st["colored"], rgb[0], rgb[1], rgb[2], st["total"] - st["colored"], out))
            self._set_status(self.status6, msg, ok=True)

        self._run_async(self.btn_link_color, self.status6, work, done)

    def do_link_clean(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return

        def work():
            return core.remove_invalid_links(pdf, out)

        def done(st):
            if st["removed"] == 0:
                msg = "✔ 完成：检查 %d 条链接，未发现无效链接，全部保留。\n输出：%s" % (st["total"], out)
            else:
                samples = []
                for it in st["removed_items"][:3]:
                    samples.append("第%d页第%d个链接：%s" % (it["page"], it["link_index"], it["reason"]))
                extra = "；".join(samples)
                if st["removed"] > 3:
                    extra += " 等"
                msg = ("✔ 完成：检查 %d 条链接，删除 %d 条无效链接，保留 %d 条有效链接。\n已删除示例：%s\n输出：%s"
                       % (st["total"], st["removed"], st["kept"], extra, out))
            self._set_status(self.status6, msg, ok=True)

        self._run_async(self.btn_link_clean, self.status6, work, done)

    def do_audit(self):
        pdf = self.bm_pdf.get().strip()
        if not pdf:
            self._set_status(self.status6, "请先选择 PDF", ok=False)
            return
        stem = os.path.splitext(os.path.basename(pdf))[0]
        report_path = os.path.join(os.path.dirname(pdf), stem + "_书签链接审计.txt")

        def work():
            return core.audit_bookmarks_links(pdf, report_path)

        def done(res):
            bm = res["bookmarks"]
            lk = res["links"]
            icon = "✔" if res["ok"] else "✘"
            self._set_status(
                self.status6,
                "%s 审计完成：书签 %d 条（有效 %d，无效 %d）；链接 %d 条（有效 %d，无效 %d）\n报告：%s"
                % (icon, bm["total"], bm["valid"], bm["invalid_count"],
                   lk["total"], lk["valid"], lk["invalid_count"], report_path),
                ok=res["ok"])
            self._show_audit_window(res.get("report_text", ""), report_path)

        self._run_async(self.btn_audit, self.status6, work, done)

    def _show_audit_window(self, text, report_path):
        win = tk.Toplevel(self)
        win.title("书签 & 链接审计报告")
        win.geometry("840x580")
        win.configure(bg=BG)
        frame = ttk.Frame(win, padding=12)
        frame.pack(fill="both", expand=True)
        txt = tk.Text(frame, wrap="word", font=(self.ui_font, 10), bg="#ffffff", fg=TEXT,
                      relief="solid", borderwidth=1, padx=10, pady=8)
        sb = ttk.Scrollbar(frame, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        txt.insert("1.0", text)
        txt.configure(state="disabled")
        bar = ttk.Frame(win, style="Card.TFrame")
        bar.pack(fill="x", padx=12, pady=(0, 10))
        tk.Label(bar, text="报告已保存：" + report_path, bg=CARD, fg=MUTED,
                 font=(self.ui_font, 9)).pack(side="left")
        ttk.Button(bar, text="关闭", command=win.destroy).pack(side="right")
        return win


def main():
    core.set_local_font_dir(os.path.join(base_dir(), "fonts"))
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()