# -*- coding: utf-8 -*-
"""错题本助手 —— 每日拍照录入错题，按艾宾浩斯曲线自动整理并导出 Word。

双击使用：录入照片 → 生成当天文档 → 直接拖进飞书文档即可。
命令行：错题本助手.exe --daily  静默生成当天文档（可配 Windows 任务计划每日自动跑）。
"""

import os
import subprocess
import sys
import queue
import threading
import traceback
from datetime import date, datetime
from pathlib import Path

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

import exporter
import paths
import schedule
import store

APP_TITLE = "错题本助手"
FONT = "Microsoft YaHei UI"
FONT_FALLBACK = "Microsoft YaHei"

C_BG = "#F4F6F9"
C_CARD = "#FFFFFF"
C_ACCENT = "#2B6CB0"
C_TEXT = "#1F2A37"
C_SUB = "#6B7280"
C_LINE = "#E2E8F0"


# ---------------------------------------------------------------- 小工具
def open_path(path: Path):
    """用系统默认程序打开文件或文件夹。"""
    p = str(path)
    try:
        if sys.platform.startswith("win"):
            os.startfile(p)  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", p])
        else:
            subprocess.Popen(["xdg-open", p])
    except Exception as exc:
        messagebox.showwarning("打不开", f"无法打开：{p}\n{exc}")


def log(msg: str):
    f = paths.data_dir() / "运行日志.txt"
    with open(f, "a", encoding="utf-8") as fh:
        fh.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}\n")


# ---------------------------------------------------------------- 主窗口
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        global FONT
        FONT = self._pick_font()
        store.init_db()
        self.cfg = store.load_config()
        self.today = date.today()

        self.title(f"{APP_TITLE} · 艾宾浩斯错题复习")
        self.geometry("1060x720")
        self.minsize(940, 640)
        self.configure(bg=C_BG)
        self._set_style()
        self._build_header()
        self._build_tabs()
        self._build_status()

        self._queue = queue.Queue()      # 后台线程只往队列丢结果，界面只在主线程更新
        self._poll_queue()

        self.refresh_today()
        self.refresh_library()
        self._maybe_auto_export()

    def _pick_font(self) -> str:
        """挑一个系统里存在的中文字体，避免方框字。"""
        try:
            fams = set(tkfont.families(self))
        except Exception:
            return FONT
        for name in ("Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑",
                     "PingFang SC", "Hiragino Sans GB", "Heiti SC", "STHeiti",
                     "Noto Sans CJK SC", "Source Han Sans SC",
                     "SimHei", "SimSun"):
            if name in fams:
                return name
        return "TkDefaultFont"

    # ------------------------------------------------------------ 样式
    def _set_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        self.option_add("*Font", (FONT, 10))
        style.configure(".", background=C_BG, foreground=C_TEXT, font=(FONT, 10))
        style.configure("TFrame", background=C_BG)
        style.configure("Card.TFrame", background=C_CARD)
        style.configure("TLabel", background=C_BG, foreground=C_TEXT, font=(FONT, 10))
        style.configure("Sub.TLabel", foreground=C_SUB, font=(FONT, 9))
        style.configure("Title.TLabel", font=(FONT, 18, "bold"), foreground=C_TEXT)
        style.configure("TNotebook", background=C_BG, borderwidth=0)
        style.configure("TNotebook.Tab", padding=(18, 8), font=(FONT, 10))
        style.map("TNotebook.Tab",
                  background=[("selected", C_CARD)], foreground=[("selected", C_ACCENT)])
        style.configure("Treeview", rowheight=27, font=(FONT, 10),
                        background=C_CARD, fieldbackground=C_CARD, borderwidth=0)
        style.configure("Treeview.Heading", font=(FONT, 9, "bold"), foreground=C_SUB,
                        background="#EDF2F7", borderwidth=0)
        style.configure("Primary.TButton", font=(FONT, 10, "bold"), padding=(14, 9))
        style.configure("TButton", font=(FONT, 10), padding=(10, 6))

    # ------------------------------------------------------------ 顶部
    def _build_header(self):
        bar = tk.Frame(self, bg=C_CARD, height=76)
        bar.pack(fill="x")
        bar.pack_propagate(False)

        left = tk.Frame(bar, bg=C_CARD)
        left.pack(side="left", padx=22, pady=12)
        tk.Label(left, text=APP_TITLE, bg=C_CARD, fg=C_TEXT,
                 font=(FONT, 17, "bold")).pack(anchor="w")
        tk.Label(left, text="拍照录入 → 按 1 / 3 / 7 / 15 天自动复习 → 导出 Word 拖进飞书",
                 bg=C_CARD, fg=C_SUB, font=(FONT, 9)).pack(anchor="w", pady=(3, 0))

        right = tk.Frame(bar, bg=C_CARD)
        right.pack(side="right", padx=18)
        ttk.Button(right, text="设置", command=self.open_settings).pack(side="right", padx=4)
        ttk.Button(right, text="打开数据文件夹",
                   command=lambda: open_path(paths.data_dir())).pack(side="right", padx=4)
        tk.Frame(self, bg=C_LINE, height=1).pack(fill="x")

    # ------------------------------------------------------------ 主体
    def _build_tabs(self):
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=14, pady=10)

        self.tab_today = ttk.Frame(self.nb, padding=12)
        self.tab_input = ttk.Frame(self.nb, padding=12)
        self.tab_lib = ttk.Frame(self.nb, padding=12)
        self.nb.add(self.tab_today, text="  今日复习  ")
        self.nb.add(self.tab_input, text="  录入错题  ")
        self.nb.add(self.tab_lib, text="  错题库  ")

        self._build_today()
        self._build_input()
        self._build_library()

    # ---------------- 今日
    def _build_today(self):
        f = self.tab_today
        f.columnconfigure(0, weight=1)
        f.rowconfigure(2, weight=1)

        # 日期 + 统计卡
        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew")
        tk.Label(top, text=f"{self.today.year} 年 {self.today.month} 月 {self.today.day} 日",
                 bg=C_BG, fg=C_TEXT, font=(FONT, 16, "bold")).pack(side="left")

        cards = ttk.Frame(f)
        cards.grid(row=1, column=0, sticky="ew", pady=(10, 8))
        for i in range(3):
            cards.columnconfigure(i, weight=1, uniform="c")
        self.card_new = self._stat_card(cards, 0, "今日新增错题", "0", "题")
        self.card_due = self._stat_card(cards, 1, "今日待复习", "0", "题")
        self.card_all = self._stat_card(cards, 2, "累计收录", "0", "题")

        # 任务列表
        mid = ttk.Frame(f)
        mid.grid(row=2, column=0, sticky="nsew")
        mid.columnconfigure(0, weight=1)
        mid.rowconfigure(1, weight=1)

        head = ttk.Frame(mid)
        head.grid(row=0, column=0, sticky="ew", pady=(6, 6))
        ttk.Label(head, text="今天的清单", font=(FONT, 11, "bold")).pack(side="left")
        self.today_hint = ttk.Label(head, text="", style="Sub.TLabel")
        self.today_hint.pack(side="left", padx=10)

        cols = ("no", "subject", "created", "round", "plan", "state", "type")
        self.tv_today = ttk.Treeview(mid, columns=cols, show="headings", height=10)
        for c, t, w in [("no", "#", 44), ("subject", "科目", 110), ("created", "录入日期", 100),
                        ("round", "轮次", 90), ("plan", "计划日期", 100),
                        ("state", "状态", 90), ("type", "类别", 90)]:
            self.tv_today.heading(c, text=t)
            self.tv_today.column(c, width=w, anchor="center" if c != "subject" else "w")
        self.tv_today.grid(row=1, column=0, sticky="nsew")
        sb = ttk.Scrollbar(mid, orient="vertical", command=self.tv_today.yview)
        self.tv_today.configure(yscroll=sb.set)
        sb.grid(row=1, column=1, sticky="ns")

        # 操作区
        ops = ttk.Frame(f)
        ops.grid(row=3, column=0, sticky="ew", pady=(10, 2))
        self.btn_export = ttk.Button(ops, text="生成今天的 Word 文档",
                                     style="Primary.TButton", command=self.do_export)
        self.btn_export.pack(side="left")
        ttk.Button(ops, text="刷新", command=self.refresh_today).pack(side="left", padx=8)
        ttk.Button(ops, text="打开导出文件夹",
                   command=lambda: open_path(store.output_dir(self.cfg))).pack(side="left")

        self.export_hint = ttk.Label(
            f, style="Sub.TLabel", wraplength=960, justify="left",
            text="生成后得到一份「日期_错题复习.docx」，图片已嵌入文档，直接拖进飞书文档即可。")
        self.export_hint.grid(row=4, column=0, sticky="ew", pady=(6, 0))

    def _stat_card(self, parent, col, title, value, unit):
        card = tk.Frame(parent, bg=C_CARD, highlightbackground=C_LINE, highlightthickness=1)
        card.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 8, 0))
        inner = tk.Frame(card, bg=C_CARD)
        inner.pack(fill="x", padx=16, pady=12)
        tk.Label(inner, text=title, bg=C_CARD, fg=C_SUB,
                 font=(FONT, 9)).pack(anchor="w")
        row = tk.Frame(inner, bg=C_CARD)
        row.pack(anchor="w", pady=(4, 0))
        val = tk.Label(row, text=value, bg=C_CARD, fg=C_ACCENT, font=(FONT, 22, "bold"))
        val.pack(side="left")
        tk.Label(row, text=f" {unit}", bg=C_CARD, fg=C_SUB,
                 font=(FONT, 9)).pack(side="left", pady=(8, 0))
        card.value_label = val
        return card

    # ---------------- 录入
    def _build_input(self):
        f = self.tab_input
        f.columnconfigure(0, weight=3)
        f.columnconfigure(1, weight=2)
        f.rowconfigure(0, weight=1)

        # 左：照片列表
        lf = ttk.LabelFrame(f, text=" 今天拍的错题照片 ", padding=10)
        lf.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        lf.rowconfigure(1, weight=1)
        lf.columnconfigure(0, weight=1)

        pick = ttk.Frame(lf)
        pick.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        ttk.Button(pick, text="选择照片…", command=self.pick_photos).pack(side="left")
        ttk.Button(pick, text="移除选中", command=self.remove_photo).pack(side="left", padx=6)
        ttk.Label(pick, text="每张照片算一道错题，可一次选多张", style="Sub.TLabel").pack(side="left", padx=8)

        self.lb_photos = tk.Listbox(lf, font=(FONT, 10), activestyle="none",
                                    bg=C_CARD, selectbackground="#D6E4F5",
                                    selectforeground=C_TEXT, borderwidth=1,
                                    relief="solid", highlightthickness=0)
        self.lb_photos.grid(row=1, column=0, sticky="nsew")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.lb_photos.yview)
        self.lb_photos.configure(yscrollcommand=sb.set)
        sb.grid(row=1, column=1, sticky="ns")
        self.photo_paths = []

        # 右：信息
        rf = ttk.LabelFrame(f, text=" 这批错题的信息（可留空） ", padding=12)
        rf.grid(row=0, column=1, sticky="nsew")
        rf.columnconfigure(1, weight=1)

        ttk.Label(rf, text="科目").grid(row=0, column=0, sticky="w", pady=8)
        self.cb_subject = ttk.Combobox(rf, values=self.cfg["subjects"], width=16)
        self.cb_subject.grid(row=0, column=1, sticky="w", pady=8)

        ttk.Label(rf, text="标签").grid(row=1, column=0, sticky="w", pady=8)
        self.e_tags = ttk.Entry(rf, width=22)
        self.e_tags.grid(row=1, column=1, sticky="ew", pady=8)
        ttk.Label(rf, text="例：二次函数 / 计算失误", style="Sub.TLabel").grid(
            row=2, column=1, sticky="w")

        ttk.Label(rf, text="备注").grid(row=3, column=0, sticky="nw", pady=8)
        self.t_note = tk.Text(rf, height=6, font=(FONT, 10), wrap="word",
                              borderwidth=1, relief="solid", highlightthickness=0,
                              bg=C_CARD, fg=C_TEXT)
        self.t_note.grid(row=3, column=1, sticky="nsew", pady=8)
        rf.rowconfigure(3, weight=1)

        ttk.Button(rf, text="保存到错题库", style="Primary.TButton",
                   command=self.do_save).grid(row=4, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        ttk.Label(rf, text="照片会压缩归档到「错题数据/图片/日期」，原图不动。",
                  style="Sub.TLabel").grid(row=5, column=0, columnspan=2, sticky="w", pady=(6, 0))

    # ---------------- 错题库
    def _build_library(self):
        f = self.tab_lib
        f.columnconfigure(0, weight=1)
        f.rowconfigure(1, weight=1)

        head = ttk.Frame(f)
        head.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.lib_count = ttk.Label(head, text="", font=(FONT, 11, "bold"))
        self.lib_count.pack(side="left")
        ttk.Button(head, text="打开所选图片", command=self.open_selected).pack(side="right")
        ttk.Button(head, text="删除所选", command=self.delete_selected).pack(side="right", padx=8)
        ttk.Button(head, text="刷新", command=self.refresh_library).pack(side="right")

        cols = ("date", "time", "subject", "tags", "note", "progress", "next")
        self.tv_lib = ttk.Treeview(f, columns=cols, show="headings")
        for c, t, w in [("date", "录入日期", 100), ("time", "时间", 70), ("subject", "科目", 90),
                        ("tags", "标签", 170), ("note", "备注", 260),
                        ("progress", "复习进度", 100), ("next", "下次复习", 130)]:
            self.tv_lib.heading(c, text=t)
            self.tv_lib.column(c, width=w, anchor="w" if c in ("tags", "note") else "center")
        self.tv_lib.grid(row=1, column=0, sticky="nsew")
        sb = ttk.Scrollbar(f, orient="vertical", command=self.tv_lib.yview)
        self.tv_lib.configure(yscrollcommand=sb.set)
        sb.grid(row=1, column=1, sticky="ns")
        self.tv_lib.bind("<Double-1>", lambda e: self.open_selected())

        ttk.Label(f, text="复习进度：已复习次数 / 总次数（1/3/7/15 天共 4 次）。双击可打开图片。",
                  style="Sub.TLabel").grid(row=2, column=0, sticky="w", pady=(8, 0))

    def _build_status(self):
        tk.Frame(self, bg=C_LINE, height=1).pack(fill="x", side="bottom")
        bar = tk.Frame(self, bg=C_CARD)
        bar.pack(fill="x", side="bottom")
        self.status = tk.StringVar(value=f"数据位置：{paths.data_dir()}")
        tk.Label(bar, textvariable=self.status, bg=C_CARD, fg=C_SUB,
                 font=(FONT, 9), anchor="w").pack(fill="x", padx=16, pady=6)

    # ------------------------------------------------------------ 刷新
    def refresh_today(self, data=None):
        self.today = date.today()
        data = data or store.summary(self.today, self.cfg)
        self.card_new.value_label.config(text=str(data["new_count"]))
        self.card_due.value_label.config(text=str(data["due_count"]))
        self.card_all.value_label.config(text=str(len(store.list_questions())))

        self.tv_today.delete(*self.tv_today.get_children())
        idx = 0
        for q in data["new_questions"]:
            idx += 1
            self.tv_today.insert("", "end", values=(
                idx, q["subject"] or "未分类", q["created_date"],
                "今日录入", q["created_date"], "已录入", "新增"))
        for it in data["due_items"]:
            idx += 1
            state = "逾期" if it["late_days"] > 0 else "待复习"
            self.tv_today.insert("", "end", values=(
                idx, it["question"]["subject"] or "未分类", it["question"]["created_date"],
                f"第{it['round']}次", it["plan_date"], state, "复习"))

        if data["new_count"] + data["due_count"] == 0:
            self.today_hint.config(text="今天没有任务，先到「录入错题」上传今天的照片")
        else:
            has_doc = (store.output_dir(self.cfg) / exporter.doc_name(self.today)).exists()
            self.today_hint.config(
                text="今天文档已生成，可重复生成覆盖" if has_doc
                else f"共 {data['new_count'] + data['due_count']} 道题待整理，点右下按钮生成文档")

    def refresh_library(self):
        self.tv_lib.delete(*self.tv_lib.get_children())
        questions = store.list_questions()
        total_rounds = schedule.total_rounds(self.cfg["intervals"])
        for q in questions:
            start = datetime.strptime(q["created_date"], "%Y-%m-%d").date()
            done = store.done_rounds(q["id"])
            nxt = schedule.next_due(start, date.today(), done, self.cfg["intervals"])
            next_txt = "已完成全部复习" if not nxt else f"{nxt[1]:%m-%d} 第{nxt[0]}次"
            self.tv_lib.insert("", "end", iid=str(q["id"]), values=(
                q["created_date"], q["created_at"], q["subject"] or "未分类",
                q["tags"], q["note"], f"{len(done)}/{total_rounds}", next_txt))
        self.lib_count.config(text=f"错题库共 {len(questions)} 道")

    # ------------------------------------------------------------ 录入
    def pick_photos(self):
        files = filedialog.askopenfilenames(
            title="选择今天拍的错题照片",
            filetypes=[("图片", "*.jpg *.jpeg *.png *.bmp *.webp *.gif"), ("全部文件", "*.*")]
        )
        for fpath in files:
            if fpath and fpath not in self.photo_paths:
                self.photo_paths.append(fpath)
                self.lb_photos.insert("end", f"  {Path(fpath).name}")

    def remove_photo(self):
        for i in reversed(self.lb_photos.curselection()):
            self.lb_photos.delete(i)
            del self.photo_paths[i]

    def do_save(self):
        if not self.photo_paths:
            messagebox.showinfo("还没选照片", "先点「选择照片…」，把今天拍的错题选进来。")
            return
        subject = self.cb_subject.get().strip()
        tags = self.e_tags.get().strip()
        note = self.t_note.get("1.0", "end").strip()
        try:
            n = store.add_question(self.photo_paths, subject, tags, note)
        except Exception as exc:
            log("保存失败：" + traceback.format_exc())
            messagebox.showerror("保存失败", f"{exc}")
            return
        self.photo_paths.clear()
        self.lb_photos.delete(0, "end")
        self.e_tags.delete(0, "end")
        self.t_note.delete("1.0", "end")
        self.status.set(f"已保存 {n} 道错题，按 1/3/7/15 天排好复习计划")
        self.refresh_today()
        self.refresh_library()
        messagebox.showinfo("已保存", f"录入 {n} 道错题。\n到「今日复习」点生成文档即可导出。")

    # ------------------------------------------------------------ 导出
    def do_export(self):
        self.btn_export.config(state="disabled", text="正在生成…")
        threading.Thread(target=self._export_worker, daemon=True).start()

    def _export_worker(self):
        try:
            self._queue.put(("ok", exporter.export_today()))
        except Exception:
            msg = traceback.format_exc()
            log("导出失败：" + msg)
            self._queue.put(("err", msg))

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self._queue.get_nowait()
                if kind == "ok":
                    self._export_done(payload, None)
                else:
                    self._export_done(None, payload)
        except queue.Empty:
            pass
        self.after(120, self._poll_queue)

    def _export_done(self, result, err):
        self.btn_export.config(state="normal", text="生成今天的 Word 文档")
        if err:
            messagebox.showerror("生成失败", err.splitlines()[-1])
            return
        if result and result.get("skipped"):
            messagebox.showinfo("今天没有错题", "没有新增错题，也没有到期的复习任务。")
            self.refresh_today()
            return
        path = result["path"]
        self.status.set(f"已生成：{path}")
        self.export_hint.config(text=f"已生成 {path.name}（新增 {result['new']} 题，复习 {result['due']} 题）。"
                                    f"直接把这个文件拖进飞书文档即可。")
        self.refresh_today()
        if messagebox.askyesno("生成好了", f"文件：{path.name}\n\n要现在打开看看吗？"):
            open_path(path)

    # ------------------------------------------------------------ 题库操作
    def open_selected(self):
        sel = self.tv_lib.selection()
        if not sel:
            return
        q = store.list_questions()
        item = next((x for x in q if str(x["id"]) == sel[0]), None)
        if item:
            open_path(store.photo_abs(item["image"]))

    def delete_selected(self):
        sel = self.tv_lib.selection()
        if not sel:
            return
        if not messagebox.askyesno("删除", f"删除选中的 {len(sel)} 道错题？图片文件会保留。"):
            return
        for iid in sel:
            store.delete_question(int(iid))
        self.refresh_today()
        self.refresh_library()

    # ------------------------------------------------------------ 设置
    def open_settings(self):
        win = tk.Toplevel(self)
        win.title("设置")
        win.configure(bg=C_BG)
        win.geometry("520x360")
        win.transient(self)
        win.grab_set()

        body = ttk.Frame(win, padding=16)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="复习间隔（天，用逗号分隔）", font=(FONT, 10, "bold")).pack(anchor="w")
        e_int = ttk.Entry(body)
        e_int.insert(0, ",".join(str(i) for i in self.cfg["intervals"]))
        e_int.pack(fill="x", pady=(6, 4))
        ttk.Label(body, text="轻量版 1,3,7,15 ｜ 标准版 1,2,4,7,15,30", style="Sub.TLabel").pack(anchor="w")

        var_auto = tk.BooleanVar(value=bool(self.cfg.get("auto_generate")))
        ttk.Checkbutton(body, text="启动程序时自动生成当天的文档", variable=var_auto).pack(anchor="w", pady=(14, 0))

        ttk.Label(body, text="导出目录（留空 = 错题数据/导出文档）", font=(FONT, 10, "bold")).pack(anchor="w", pady=(14, 0))
        row = ttk.Frame(body)
        row.pack(fill="x", pady=(6, 0))
        e_out = ttk.Entry(row)
        e_out.insert(0, self.cfg.get("output_dir", ""))
        e_out.pack(side="left", fill="x", expand=True)

        def browse():
            d = filedialog.askdirectory(title="选择导出目录")
            if d:
                e_out.delete(0, "end")
                e_out.insert(0, d)

        ttk.Button(row, text="选择…", command=browse).pack(side="left", padx=6)

        def save():
            raw = e_int.get().replace("，", ",").replace(" ", "")
            try:
                vals = [int(x) for x in raw.split(",") if x.strip()]
            except ValueError:
                messagebox.showwarning("格式不对", "复习间隔只能填数字，例如：1,3,7,15")
                return
            if not vals or any(v <= 0 for v in vals):
                messagebox.showwarning("格式不对", "复习间隔要写正整数天数。")
                return
            self.cfg["intervals"] = sorted(set(vals))
            self.cfg["auto_generate"] = bool(var_auto.get())
            self.cfg["output_dir"] = e_out.get().strip()
            store.save_config(self.cfg)
            win.destroy()
            self.refresh_today()
            self.refresh_library()
            self.status.set("设置已保存")

        ttk.Button(body, text="保存设置", style="Primary.TButton",
                   command=save).pack(fill="x", pady=(20, 0))

    # ------------------------------------------------------------ 自动生成
    def _maybe_auto_export(self):
        if not self.cfg.get("auto_generate"):
            return
        if self.cfg.get("last_export_date") == self.today.isoformat():
            return
        data = store.summary(self.today, self.cfg)
        if data["new_count"] + data["due_count"] == 0:
            return
        self.after(600, self.do_export)


# ---------------------------------------------------------------- 静默每日模式
def run_daily():
    """--daily：不开界面，直接生成当天文档（给 Windows 任务计划程序用）。"""
    try:
        store.init_db()
        result = exporter.export_today()
        if result.get("skipped"):
            log("每日任务：今天没有错题，跳过。")
        else:
            log(f"每日任务：已生成 {result['path']}（新增 {result['new']}，复习 {result['due']}）")
    except Exception:
        log("每日任务失败：\n" + traceback.format_exc())


def main():
    if "--daily" in sys.argv:
        run_daily()
        return
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
