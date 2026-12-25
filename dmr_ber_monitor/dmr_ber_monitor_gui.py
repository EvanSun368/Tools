#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DMR Radio 误码率（BER）长时间监测与统计 GUI 工具（轻量 tkinter 版）

零重量级 GUI 依赖（仅使用 Python 内置 tkinter + ttk），复用 dmr_ber_monitor.py 核心：
  - Win32 控件文本读取（优先）/ uiautomation（可选）
  - Windows 内置 OCR 区域识别（自动回退，仅依赖 Pillow）
  - 支持鼠标倒计时拾取控件、全屏拖拽框选 OCR 区域、窗口列表选择
  - 内置 Canvas 实时趋势曲线、8 项统计卡片、实时日志表、区间分布汇总
  - 后台线程采集 + CSV 每行 flush 实时落盘
"""

import csv
import os
import queue
import re
import sys
import threading
import time
import tkinter as tk
from collections import deque
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional, Tuple

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
if THIS_DIR not in sys.path:
    sys.path.insert(0, THIS_DIR)

import dmr_ber_monitor as core  # noqa: E402


# ---------------------------------------------------------------------------
# 全屏拖拽框选 OCR 区域遮罩（tkinter）
# ---------------------------------------------------------------------------

class RegionSelectOverlay:
    """半透明全屏截图框选器，输出物理像素 bbox=(x1, y1, x2, y2)。"""

    def __init__(self, parent: tk.Tk, on_selected, on_cancelled) -> None:
        self.parent = parent
        self.on_selected = on_selected
        self.on_cancelled = on_cancelled
        self._start: Optional[Tuple[int, int]] = None
        self._rect_id = None
        self._text_id = None

        self.win = tk.Toplevel(parent)
        self.win.attributes("-topmost", True)
        self.win.attributes("-alpha", 0.32)
        self.win.overrideredirect(True)

        # 覆盖主屏/虚拟桌面
        sw = self.win.winfo_screenwidth()
        sh = self.win.winfo_screenheight()
        self.win.geometry(f"{sw}x{sh}+0+0")
        self.win.configure(bg="#000000")

        self.canvas = tk.Canvas(
            self.win, bg="#000000", highlightthickness=0, cursor="crosshair"
        )
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas.create_text(
            sw // 2, 42,
            text="拖拽鼠标框选误码率显示区域（按 Esc 或右键取消）",
            fill="#ffffff",
            font=("Microsoft YaHei UI", 14, "bold"),
        )

        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        self.canvas.bind("<Button-3>", self._cancel)
        self.win.bind("<Escape>", self._cancel)
        self.win.focus_force()

    def _on_press(self, event) -> None:
        self._start = (event.x_root, event.y_root)
        self._sx, self._sy = event.x, event.y
        if self._rect_id:
            self.canvas.delete(self._rect_id)
        if self._text_id:
            self.canvas.delete(self._text_id)
        self._rect_id = self.canvas.create_rectangle(
            event.x, event.y, event.x, event.y,
            outline="#ff4d4f", width=2, fill="#ffffff", stipple="gray12"
        )
        self._text_id = self.canvas.create_text(
            event.x + 6, max(14, event.y - 12),
            text="", fill="#ffffff", anchor="w", font=("Consolas", 10, "bold")
        )

    def _on_drag(self, event) -> None:
        if self._start is None:
            return
        self.canvas.coords(self._rect_id, self._sx, self._sy, event.x, event.y)
        w = abs(event.x - self._sx)
        h = abs(event.y - self._sy)
        self.canvas.coords(self._text_id, min(self._sx, event.x), max(14, min(self._sy, event.y) - 12))
        self.canvas.itemconfigure(self._text_id, text=f"{w} x {h}")

    def _on_release(self, event) -> None:
        if self._start is None:
            return
        x1, y1 = self._start
        x2, y2 = event.x_root, event.y_root
        self.win.destroy()
        if abs(x2 - x1) >= 4 and abs(y2 - y1) >= 4:
            self.on_selected((min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2)))
        else:
            self.on_cancelled()

    def _cancel(self, _event=None) -> None:
        self.win.destroy()
        self.on_cancelled()


# ---------------------------------------------------------------------------
# 窗口与控件列表选择对话框
# ---------------------------------------------------------------------------

class WindowPickerDialog(tk.Toplevel):
    def __init__(self, parent: tk.Tk, on_selected) -> None:
        super().__init__(parent)
        self.title("从窗口列表选择 Win32 控件")
        self.geometry("820x520")
        self.transient(parent)
        self.grab_set()
        self.on_selected = on_selected
        self._windows: List[Tuple[int, str, str]] = []
        self._controls: List[Tuple[int, str, str, Tuple[int, int, int, int]]] = []
        self._selected_parent_title = ""

        top = ttk.Frame(self, padding=8)
        top.pack(fill=tk.X)
        ttk.Label(top, text="标题过滤:").pack(side=tk.LEFT)
        self.filter_var = tk.StringVar()
        self.filter_var.trace_add("write", lambda *_: self._load_windows())
        ttk.Entry(top, textvariable=self.filter_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6)
        ttk.Button(top, text="刷新", command=self._load_windows).pack(side=tk.LEFT)

        pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        pane.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        wf = ttk.LabelFrame(pane, text="可见窗口")
        self.win_list = tk.Listbox(wf, exportselection=False)
        wsb = ttk.Scrollbar(wf, orient=tk.VERTICAL, command=self.win_list.yview)
        self.win_list.configure(yscrollcommand=wsb.set)
        self.win_list.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        wsb.pack(side=tk.RIGHT, fill=tk.Y)
        pane.add(wf, weight=2)

        cf = ttk.LabelFrame(pane, text="子控件（双击或点确定选定）")
        self.ctrl_list = tk.Listbox(cf, exportselection=False, font=("Consolas", 9))
        csb = ttk.Scrollbar(cf, orient=tk.VERTICAL, command=self.ctrl_list.yview)
        self.ctrl_list.configure(yscrollcommand=csb.set)
        self.ctrl_list.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        csb.pack(side=tk.RIGHT, fill=tk.Y)
        pane.add(cf, weight=3)

        btns = ttk.Frame(self, padding=8)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="取消", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        self.ok_btn = ttk.Button(btns, text="选定此控件", command=self._accept, state=tk.DISABLED)
        self.ok_btn.pack(side=tk.RIGHT)

        self.win_list.bind("<<ListboxSelect>>", self._on_win_select)
        self.ctrl_list.bind("<<ListboxSelect>>", self._on_ctrl_select)
        self.ctrl_list.bind("<Double-Button-1>", lambda _e: self._accept())

        self._load_windows()

    def _load_windows(self) -> None:
        self.win_list.delete(0, tk.END)
        self.ctrl_list.delete(0, tk.END)
        self._controls = []
        self.ok_btn.configure(state=tk.DISABLED)
        kw = self.filter_var.get().strip()
        self._windows = core.list_visible_windows(kw)
        for _hwnd, title, cls in self._windows:
            self.win_list.insert(tk.END, f"{title}  [{cls}]")

    def _on_win_select(self, _event=None) -> None:
        sel = self.win_list.curselection()
        if not sel:
            return
        idx = sel[0]
        hwnd, title, _cls = self._windows[idx]
        self._selected_parent_title = title
        self.ctrl_list.delete(0, tk.END)
        self.ok_btn.configure(state=tk.DISABLED)
        self._controls = core.list_child_controls(hwnd)
        if not self._controls:
            self.ctrl_list.insert(tk.END, "（无 Win32 子控件，请改用「框选屏幕区域 OCR」）")
            return
        for ch, cls, text, _rect in self._controls:
            disp = text.replace("\r", " ").replace("\n", " ")
            if len(disp) > 48:
                disp = disp[:45] + "..."
            self.ctrl_list.insert(tk.END, f"[0x{ch:X}] {cls}: {disp!r}")

    def _on_ctrl_select(self, _event=None) -> None:
        sel = self.ctrl_list.curselection()
        if sel and sel[0] < len(self._controls):
            self.ok_btn.configure(state=tk.NORMAL)
        else:
            self.ok_btn.configure(state=tk.DISABLED)

    def _accept(self) -> None:
        sel = self.ctrl_list.curselection()
        if not sel or sel[0] >= len(self._controls):
            return
        hwnd, cls, _text, rect = self._controls[sel[0]]
        cfg = {
            "mode": "auto",
            "hwnd": hwnd,
            "window_title": self._selected_parent_title,
            "class_name": cls,
            "bbox": list(rect),
        }
        self.destroy()
        self.on_selected(cfg)


# ---------------------------------------------------------------------------
# 轻量级实时趋势图（tk.Canvas）
# ---------------------------------------------------------------------------

class BerTrendChart(tk.Canvas):
    def __init__(self, parent, max_points: int = 1200, **kwargs) -> None:
        super().__init__(parent, bg="#ffffff", highlightthickness=1, highlightbackground="#e5e7eb", **kwargs)
        self._points: deque = deque(maxlen=max_points)
        self._threshold: Optional[float] = None
        self._mean: Optional[float] = None
        self.bind("<Configure>", lambda _e: self.redraw())

    def clear(self) -> None:
        self._points.clear()
        self._mean = None
        self.redraw()

    def set_threshold(self, threshold: Optional[float]) -> None:
        self._threshold = threshold
        self.redraw()

    def add_point(self, elapsed_s: float, ber_pct: float, mean: Optional[float] = None) -> None:
        self._points.append((elapsed_s, ber_pct))
        self._mean = mean
        self.redraw()

    def redraw(self) -> None:
        self.delete("all")
        w = max(self.winfo_width(), 200)
        h = max(self.winfo_height(), 140)
        ml, mr, mt, mb = 60, 18, 16, 26
        x0, y0 = ml, mt
        x1, y1 = w - mr, h - mb
        pw, ph = max(10, x1 - x0), max(10, y1 - y0)

        self.create_rectangle(x0, y0, x1, y1, outline="#e5e7eb")
        if not self._points:
            self.create_text((x0 + x1) // 2, (y0 + y1) // 2, text="等待采样数据…", fill="#9ca3af", font=("Microsoft YaHei UI", 10))
            return

        xs = [pt[0] for pt in self._points]
        ys = [pt[1] for pt in self._points]
        x_min, x_max = xs[0], xs[-1]
        if x_max <= x_min:
            x_max = x_min + 1.0

        y_max = max(ys)
        if self._threshold is not None:
            y_max = max(y_max, self._threshold * 1.15)
        y_max = max(y_max * 1.12, 0.5)
        y_min = 0.0

        def map_x(xv: float) -> float:
            return x0 + (xv - x_min) / (x_max - x_min) * pw

        def map_y(yv: float) -> float:
            return y1 - (yv - y_min) / (y_max - y_min) * ph

        for i in range(5):
            val = y_min + (y_max - y_min) * i / 4.0
            yy = map_y(val)
            if 0 < i < 4:
                self.create_line(x0 + 1, yy, x1 - 1, yy, fill="#f3f4f6")
            self.create_text(x0 - 6, yy, text=f"{val:.2f}%", anchor="e", fill="#6b7280", font=("Consolas", 8))

        self.create_text(x0, y1 + 12, text=core.format_duration(x_min), anchor="w", fill="#6b7280", font=("Consolas", 8))
        self.create_text(x1, y1 + 12, text=core.format_duration(x_max), anchor="e", fill="#6b7280", font=("Consolas", 8))

        if self._mean is not None and y_min <= self._mean <= y_max:
            ym = map_y(self._mean)
            self.create_line(x0, ym, x1, ym, fill="#10b981", dash=(4, 3), width=1)

        if self._threshold is not None and y_min <= self._threshold <= y_max:
            yt = map_y(self._threshold)
            self.create_line(x0, yt, x1, yt, fill="#ef4444", dash=(5, 3), width=1.5)
            self.create_text(x0 + 6, max(y0 + 10, yt - 8), text=f"阈值 {self._threshold:.2f}%", anchor="w", fill="#ef4444", font=("Microsoft YaHei UI", 8))

        if len(xs) >= 2:
            coords: List[float] = []
            for xv, yv in zip(xs, ys):
                coords.extend([map_x(xv), map_y(yv)])
            self.create_line(*coords, fill="#2563eb", width=2)

        lx, ly = map_x(xs[-1]), map_y(ys[-1])
        dot_color = "#ef4444" if (self._threshold is not None and ys[-1] > self._threshold) else "#2563eb"
        self.create_oval(lx - 3, ly - 3, lx + 3, ly + 3, fill=dot_color, outline="")


# ---------------------------------------------------------------------------
# 主窗口（tkinter）
# ---------------------------------------------------------------------------

class StatCard(tk.Frame):
    def __init__(self, parent, title: str, value: str = "--") -> None:
        super().__init__(parent, bg="#f9fafb", highlightbackground="#e5e7eb", highlightthickness=1, padx=10, pady=4)
        tk.Label(self, text=title, bg="#f9fafb", fg="#6b7280", font=("Microsoft YaHei UI", 9)).pack(anchor="w")
        self.val_lbl = tk.Label(self, text=value, bg="#f9fafb", fg="#111827", font=("Consolas", 13, "bold"))
        self.val_lbl.pack(anchor="w")

    def set_value(self, text: str, color: str = "#111827") -> None:
        self.val_lbl.configure(text=text, fg=color)


class BerMonitorApp:
    MAX_TABLE_ROWS = 500

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("DMR Radio 误码率（BER）长时间监测工具")
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        win_w = min(1040, max(820, sw - 60))
        win_h = min(760, max(620, sh - 90))
        pos_x = max(0, (sw - win_w) // 2)
        pos_y = max(0, (sh - win_h) // 2 - 20)
        self.root.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
        self.root.minsize(820, 600)

        self._target_cfg: Dict = {
            "mode": "auto",
            "hwnd": None,
            "window_title": "",
            "class_name": "",
            "bbox": None,
        }
        self._msg_queue: queue.Queue = queue.Queue()
        self._worker_thread: Optional[threading.Thread] = None
        self._stop_event = threading.Event()
        self._preview_ocr = core.ScreenOCR()
        self._preview_uia = core.UIAReader()
        self._pick_countdown = 0

        self._build_ui()
        self._load_saved_config()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self) -> None:
        # 先 pack 底部状态栏，确保任何窗口高度下都不会被裁剪
        self.status_var = tk.StringVar(value="就绪。先拾取控件或框选屏幕区域，然后点击「开始监测」。")
        ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor="w", padding=(6, 2)).pack(fill=tk.X, side=tk.BOTTOM)

        outer = ttk.Frame(self.root, padding=(8, 6, 8, 4))
        outer.pack(fill=tk.BOTH, expand=True)

        # ---- 1. 目标选择区 ----
        tbox = ttk.LabelFrame(outer, text="采集目标（Win32 控件文本 + Windows 内置 OCR 双模式）", padding=(8, 5))
        tbox.pack(fill=tk.X, pady=(0, 5))

        brow = ttk.Frame(tbox)
        brow.pack(fill=tk.X)
        self.pick_ctrl_btn = ttk.Button(brow, text="拾取控件 (3s 倒计时)", command=self._start_pick_control)
        self.pick_ctrl_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.pick_ocr_btn = ttk.Button(brow, text="框选屏幕区域 (OCR)", command=self._start_pick_ocr_region)
        self.pick_ocr_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.pick_list_btn = ttk.Button(brow, text="从窗口列表选择", command=self._open_window_picker)
        self.pick_list_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.test_btn = ttk.Button(brow, text="试读一次", command=self._test_read_once)
        self.test_btn.pack(side=tk.LEFT)

        self.target_var = tk.StringVar(value="当前目标：未选择")
        ttk.Label(tbox, textvariable=self.target_var, font=("Consolas", 9)).pack(anchor="w", pady=(6, 2))
        self.test_lbl = tk.Label(tbox, text="试读结果：--", fg="#2563eb", font=("Consolas", 9), anchor="w")
        self.test_lbl.pack(fill=tk.X)

        # ---- 2. 参数与控制区 ----
        cbox = ttk.LabelFrame(outer, text="监测参数", padding=(8, 5))
        cbox.pack(fill=tk.X, pady=(0, 5))

        grid = ttk.Frame(cbox)
        grid.pack(fill=tk.X)

        self.mode_var = tk.StringVar(value="auto")
        self.interval_var = tk.StringVar(value="1.0")
        self.duration_var = tk.StringVar(value="0")
        self.thr_enabled_var = tk.BooleanVar(value=True)
        self.thr_var = tk.StringVar(value="1.0")
        self.unit_var = tk.StringVar(value="auto")
        self.regex_var = tk.StringVar(value="")
        self.only_changed_var = tk.BooleanVar(value=False)

        ttk.Label(grid, text="模式:").grid(row=0, column=0, sticky="w", padx=(0, 4), pady=2)
        ttk.Combobox(grid, textvariable=self.mode_var, values=("auto", "win32", "uia", "ocr"), width=9, state="readonly").grid(row=0, column=1, sticky="w", padx=(0, 12))

        ttk.Label(grid, text="采样间隔(s):").grid(row=0, column=2, sticky="w", padx=(0, 4))
        ttk.Entry(grid, textvariable=self.interval_var, width=9).grid(row=0, column=3, sticky="w", padx=(0, 12))

        ttk.Label(grid, text="监测时长(s, 0=不限):").grid(row=0, column=4, sticky="w", padx=(0, 4))
        ttk.Entry(grid, textvariable=self.duration_var, width=10).grid(row=0, column=5, sticky="w")

        ttk.Checkbutton(grid, text="告警阈值(%):", variable=self.thr_enabled_var, command=self._sync_threshold).grid(row=1, column=0, sticky="w", pady=4)
        self.thr_entry = ttk.Entry(grid, textvariable=self.thr_var, width=10)
        self.thr_entry.grid(row=1, column=1, sticky="w", padx=(0, 12))
        self.thr_var.trace_add("write", lambda *_: self._sync_threshold())

        ttk.Label(grid, text="单位:").grid(row=1, column=2, sticky="w", padx=(0, 4))
        ttk.Combobox(grid, textvariable=self.unit_var, values=("auto", "percent", "ratio"), width=9, state="readonly").grid(row=1, column=3, sticky="w", padx=(0, 12))

        ttk.Label(grid, text="自定义正则:").grid(row=1, column=4, sticky="w", padx=(0, 4))
        ttk.Entry(grid, textvariable=self.regex_var, width=26).grid(row=1, column=5, sticky="ew")
        grid.columnconfigure(5, weight=1)

        ctrl = ttk.Frame(cbox)
        ctrl.pack(fill=tk.X, pady=(6, 0))
        ttk.Checkbutton(ctrl, text="仅在数值或文本变化时记录", variable=self.only_changed_var).pack(side=tk.LEFT)

        ttk.Button(ctrl, text="打开日志目录", command=self._open_log_dir).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(ctrl, text="导入 CSV 统计", command=self._import_csv_summary).pack(side=tk.RIGHT, padx=(6, 0))
        self.stop_btn = ttk.Button(ctrl, text="停止", command=self._stop_monitor, state=tk.DISABLED)
        self.stop_btn.pack(side=tk.RIGHT, padx=(6, 0))
        self.start_btn = ttk.Button(ctrl, text="开始监测", command=self._start_monitor)
        self.start_btn.pack(side=tk.RIGHT)

        # ---- 3. 统计卡片 ----
        cards = ttk.Frame(outer)
        cards.pack(fill=tk.X, pady=(0, 6))
        self.card_cur = StatCard(cards, "当前 BER")
        self.card_avg = StatCard(cards, "平均值 / 中位数")
        self.card_minmax = StatCard(cards, "最小 / 最大")
        self.card_std = StatCard(cards, "标准差 / P95")
        self.card_count = StatCard(cards, "有效 / 总样本")
        self.card_over = StatCard(cards, "超限次数 / 最长连续")
        self.card_zero = StatCard(cards, "零误码率")
        self.card_time = StatCard(cards, "监测时长")
        card_list = [
            self.card_cur, self.card_avg, self.card_minmax, self.card_std,
            self.card_count, self.card_over, self.card_zero, self.card_time,
        ]
        for i, c in enumerate(card_list):
            c.grid(row=i // 4, column=i % 4, sticky="ew", padx=3, pady=3)
            cards.columnconfigure(i % 4, weight=1)

        # ---- 4. 曲线 + 日志/汇总 ----
        pane = ttk.PanedWindow(outer, orient=tk.VERTICAL)
        pane.pack(fill=tk.BOTH, expand=True)

        self.chart = BerTrendChart(pane, height=160)
        pane.add(self.chart, weight=2)

        nb = ttk.Notebook(pane)
        pane.add(nb, weight=2)

        log_frame = ttk.Frame(nb)
        cols = ("ts", "elapsed", "mode", "ber", "raw", "status")
        self.tree = ttk.Treeview(log_frame, columns=cols, show="headings", height=6)
        for col, text, width in [
            ("ts", "时间", 160),
            ("elapsed", "耗时(s)", 70),
            ("mode", "模式", 95),
            ("ber", "BER(%)", 80),
            ("raw", "原始文本", 260),
            ("status", "状态", 80),
        ]:
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor="w")
        self.tree.tag_configure("err", foreground="#dc2626")
        self.tree.tag_configure("over", foreground="#b91c1c")
        tsb = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tsb.pack(side=tk.RIGHT, fill=tk.Y)
        nb.add(log_frame, text="实时日志（最近 500 条）")

        sum_frame = ttk.Frame(nb)
        self.summary_text = tk.Text(sum_frame, height=6, font=("Consolas", 10), state=tk.DISABLED, bg="#ffffff")
        ssb = ttk.Scrollbar(sum_frame, orient=tk.VERTICAL, command=self.summary_text.yview)
        self.summary_text.configure(yscrollcommand=ssb.set)
        self.summary_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ssb.pack(side=tk.RIGHT, fill=tk.Y)
        nb.add(sum_frame, text="统计汇总与区间分布")

    # ---- 配置与辅助 ----

    def _current_threshold(self) -> Optional[float]:
        if not self.thr_enabled_var.get():
            return None
        try:
            return float(self.thr_var.get().strip())
        except ValueError:
            return None

    def _sync_threshold(self) -> None:
        self.thr_entry.configure(state=tk.NORMAL if self.thr_enabled_var.get() else tk.DISABLED)
        self.chart.set_threshold(self._current_threshold())

    def _update_target_label(self) -> None:
        hwnd = self._target_cfg.get("hwnd")
        bbox = self._target_cfg.get("bbox")
        title = self._target_cfg.get("window_title") or ""
        cls = self._target_cfg.get("class_name") or ""
        parts = []
        if hwnd:
            parts.append(f"HWND=0x{int(hwnd):X} ({cls})")
        if title:
            parts.append(f"窗口={title!r}")
        if bbox:
            parts.append(f"区域={tuple(bbox)}")
        self.target_var.set("当前目标：" + ("  |  ".join(parts) if parts else "未选择"))

    def _load_saved_config(self) -> None:
        cfg = core.load_last_config()
        if not cfg:
            return
        self._target_cfg.update({
            "mode": cfg.get("mode", "auto"),
            "hwnd": cfg.get("hwnd"),
            "window_title": cfg.get("window_title", ""),
            "class_name": cfg.get("class_name", ""),
            "bbox": cfg.get("bbox"),
        })
        self.mode_var.set(cfg.get("mode", "auto"))
        self.interval_var.set(str(cfg.get("interval", 1.0)))
        self.duration_var.set(str(cfg.get("duration", 0)))
        thr = cfg.get("threshold")
        self.thr_enabled_var.set(thr is not None)
        if thr is not None:
            self.thr_var.set(str(thr))
        self.unit_var.set(cfg.get("unit", "auto"))
        if cfg.get("regex"):
            self.regex_var.set(str(cfg["regex"]))
        self.only_changed_var.set(bool(cfg.get("only_changed", False)))
        self._update_target_label()
        self._sync_threshold()

    def _collect_cfg(self) -> Dict:
        interval = max(0.1, float(self.interval_var.get().strip() or "1.0"))
        duration = max(0.0, float(self.duration_var.get().strip() or "0"))
        threshold = None
        if self.thr_enabled_var.get():
            threshold = float(self.thr_var.get().strip())
        regex_str = self.regex_var.get().strip() or None
        if regex_str:
            re.compile(regex_str)
        return {
            "mode": self.mode_var.get(),
            "hwnd": self._target_cfg.get("hwnd"),
            "window_title": self._target_cfg.get("window_title", ""),
            "class_name": self._target_cfg.get("class_name", ""),
            "bbox": self._target_cfg.get("bbox"),
            "interval": interval,
            "duration": duration,
            "threshold": threshold,
            "regex": regex_str,
            "unit": self.unit_var.get(),
            "only_changed": self.only_changed_var.get(),
        }

    # ---- 目标拾取 ----

    def _start_pick_control(self) -> None:
        self._pick_countdown = 3
        self.pick_ctrl_btn.configure(state=tk.DISABLED, text=f"请移鼠标到目标控件 ({self._pick_countdown}s)")
        self.status_var.set("请在 3 秒内把鼠标悬停在 PC 软件显示误码率的控件上…")
        self.root.after(1000, self._on_pick_tick)

    def _on_pick_tick(self) -> None:
        self._pick_countdown -= 1
        if self._pick_countdown > 0:
            self.pick_ctrl_btn.configure(text=f"请移鼠标到目标控件 ({self._pick_countdown}s)")
            self.root.after(1000, self._on_pick_tick)
            return
        self.pick_ctrl_btn.configure(state=tk.NORMAL, text="拾取控件 (3s 倒计时)")
        try:
            x, y = core.get_cursor_pos()
            hwnd = core.get_window_from_point(x, y)
            if not hwnd:
                raise RuntimeError("未检测到鼠标下的窗口控件")
            rect = core.get_window_rect(hwnd)
            cls = core.get_window_class(hwnd)
            title = core.get_top_window_title(hwnd)
            self._target_cfg = {
                "mode": "auto",
                "hwnd": hwnd,
                "window_title": title,
                "class_name": cls,
                "bbox": list(rect),
            }
            self.mode_var.set("auto")
            self._update_target_label()
            self._test_read_once()
        except Exception as exc:
            messagebox.showwarning("拾取失败", str(exc), parent=self.root)

    def _start_pick_ocr_region(self) -> None:
        self.root.iconify()
        self.root.update_idletasks()
        self.root.after(180, lambda: RegionSelectOverlay(self.root, self._on_region_selected, self._on_region_cancelled))

    def _on_region_selected(self, bbox: Tuple[int, int, int, int]) -> None:
        self.root.deiconify()
        self.root.lift()
        self._target_cfg = {
            "mode": "ocr",
            "hwnd": None,
            "window_title": "",
            "class_name": "",
            "bbox": list(bbox),
        }
        self.mode_var.set("ocr")
        self._update_target_label()
        self._test_read_once()

    def _on_region_cancelled(self) -> None:
        self.root.deiconify()
        self.root.lift()
        self.status_var.set("已取消框选。")

    def _open_window_picker(self) -> None:
        def on_sel(cfg: Dict) -> None:
            self._target_cfg = cfg
            self.mode_var.set("auto")
            self._update_target_label()
            self._test_read_once()

        WindowPickerDialog(self.root, on_sel)

    def _test_read_once(self) -> None:
        try:
            cfg = self._collect_cfg()
            mode, raw, is_ocr = core.read_sample(cfg, self._preview_ocr, self._preview_uia)
            parsed = core.parse_ber(raw, regex_str=cfg["regex"], unit_hint=cfg["unit"], is_ocr=is_ocr)
            if parsed is not None:
                val, unit, ber_pct = parsed
                self.test_lbl.configure(
                    text=f"试读成功 [{mode}] : raw={raw!r}  ->  BER={ber_pct:.4f}% (原值 {val:g} {unit})",
                    fg="#059669",
                )
            else:
                self.test_lbl.configure(
                    text=f"试读未解析出数值 [{mode}] : raw={raw!r}（可调整选区或填写正则）",
                    fg="#d97706",
                )
            self.status_var.set("试读完成。")
        except Exception as exc:
            self.test_lbl.configure(text=f"试读失败：{exc}", fg="#dc2626")

    # ---- 后台监测线程 ----

    def _start_monitor(self) -> None:
        if self._worker_thread and self._worker_thread.is_alive():
            return
        try:
            cfg = self._collect_cfg()
        except Exception as exc:
            messagebox.showwarning("参数错误", str(exc), parent=self.root)
            return
        if not cfg.get("hwnd") and not cfg.get("bbox"):
            messagebox.showinfo("提示", "请先拾取控件或框选屏幕区域。", parent=self.root)
            return

        os.makedirs(core.LOG_DIR, exist_ok=True)
        core.save_last_config(cfg)
        ts_name = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = os.path.join(core.LOG_DIR, f"ber_{ts_name}.csv")

        for item in self.tree.get_children():
            self.tree.delete(item)
        self.chart.clear()
        self.chart.set_threshold(cfg.get("threshold"))
        self._set_summary_text("")

        self._stop_event.clear()
        self._set_running_ui(True)
        self.status_var.set(f"正在监测… 日志实时写入：{out_path}")

        self._worker_thread = threading.Thread(target=self._worker_loop, args=(cfg, out_path), daemon=True)
        self._worker_thread.start()
        self.root.after(100, self._poll_queue)

    def _stop_monitor(self) -> None:
        if self._worker_thread and self._worker_thread.is_alive():
            self.stop_btn.configure(state=tk.DISABLED)
            self.status_var.set("正在停止并生成统计汇总…")
            self._stop_event.set()

    def _worker_loop(self, cfg: Dict, out_path: str) -> None:
        ocr = core.ScreenOCR()
        uia = core.UIAReader()
        interval = max(0.1, float(cfg.get("interval", 1.0)))
        duration = max(0.0, float(cfg.get("duration", 0.0)))
        threshold = cfg.get("threshold")
        regex_str = cfg.get("regex")
        unit_hint = cfg.get("unit", "auto")
        only_changed = bool(cfg.get("only_changed", False))

        values: List[float] = []
        total_rows = 0
        read_errors = 0
        parse_errors = 0
        last_raw: Optional[str] = None
        last_ber: Optional[float] = None
        start_mono = time.monotonic()
        next_tick = start_mono

        headers = ["timestamp", "elapsed_s", "mode", "raw_text", "value", "unit", "ber_pct", "over_threshold", "status"]
        try:
            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(headers)
                f.flush()

                while not self._stop_event.is_set():
                    elapsed = time.monotonic() - start_mono
                    if duration > 0 and elapsed >= duration:
                        break
                    ts_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
                    payload: Optional[Dict] = None
                    try:
                        actual_mode, raw_text, is_ocr = core.read_sample(cfg, ocr, uia)
                    except Exception as exc:
                        read_errors += 1
                        total_rows += 1
                        msg = str(exc).replace("\r", " ").replace("\n", " ")
                        writer.writerow([ts_str, f"{elapsed:.2f}", cfg.get("mode", ""), msg, "", "", "", "", "READ_ERR"])
                        f.flush()
                        payload = {"ts": ts_str, "elapsed": elapsed, "mode": cfg.get("mode", ""), "raw": msg, "ber": None, "over": False, "status": "READ_ERR"}
                    else:
                        parsed = core.parse_ber(raw_text, regex_str=regex_str, unit_hint=unit_hint, is_ocr=is_ocr)
                        if parsed is None:
                            parse_errors += 1
                            total_rows += 1
                            writer.writerow([ts_str, f"{elapsed:.2f}", actual_mode, raw_text, "", "", "", "", "PARSE_ERR"])
                            f.flush()
                            payload = {"ts": ts_str, "elapsed": elapsed, "mode": actual_mode, "raw": raw_text, "ber": None, "over": False, "status": "PARSE_ERR"}
                        else:
                            value, unit, ber_pct = parsed
                            if not (only_changed and last_ber is not None and ber_pct == last_ber and raw_text == last_raw):
                                last_raw = raw_text
                                last_ber = ber_pct
                                total_rows += 1
                                values.append(ber_pct)
                                is_over = (threshold is not None and ber_pct > threshold)
                                over_flag = "" if threshold is None else ("1" if is_over else "0")
                                writer.writerow([ts_str, f"{elapsed:.2f}", actual_mode, raw_text, f"{value:.6g}", unit, f"{ber_pct:.6f}", over_flag, "OK"])
                                f.flush()
                                payload = {"ts": ts_str, "elapsed": elapsed, "mode": actual_mode, "raw": raw_text, "ber": ber_pct, "over": is_over, "status": "OK"}

                    if payload is not None:
                        payload["stats"] = core.compute_stats(
                            values=values, threshold=threshold, total_rows=total_rows,
                            read_errors=read_errors, parse_errors=parse_errors, elapsed_s=elapsed,
                        )
                        self._msg_queue.put(("sample", payload))

                    next_tick += interval
                    while not self._stop_event.is_set():
                        rem = next_tick - time.monotonic()
                        if rem <= 0:
                            break
                        time.sleep(min(rem, 0.1))
                    if time.monotonic() - next_tick > interval:
                        next_tick = time.monotonic()
        finally:
            ocr.close()

        final_stats = core.compute_stats(
            values=values, threshold=threshold, total_rows=total_rows,
            read_errors=read_errors, parse_errors=parse_errors, elapsed_s=time.monotonic() - start_mono,
        )
        self._msg_queue.put(("done", (final_stats, out_path)))

    def _poll_queue(self) -> None:
        done = False
        while True:
            try:
                kind, data = self._msg_queue.get_nowait()
            except queue.Empty:
                break
            if kind == "sample":
                self._on_sample(data)
            elif kind == "done":
                stats, out_path = data
                self._on_finished(stats, out_path)
                done = True
        if not done and self._worker_thread and self._worker_thread.is_alive():
            self.root.after(100, self._poll_queue)

    def _set_running_ui(self, running: bool) -> None:
        st_idle = tk.DISABLED if running else tk.NORMAL
        self.start_btn.configure(state=st_idle)
        self.stop_btn.configure(state=tk.NORMAL if running else tk.DISABLED)
        self.pick_ctrl_btn.configure(state=st_idle)
        self.pick_ocr_btn.configure(state=st_idle)
        self.pick_list_btn.configure(state=st_idle)
        self.test_btn.configure(state=st_idle)

    def _on_sample(self, payload: Dict) -> None:
        stats = payload["stats"]
        self._update_cards(stats, payload.get("ber"), payload.get("over", False))
        if payload["status"] == "OK" and payload["ber"] is not None:
            self.chart.add_point(payload["elapsed"], payload["ber"], stats.get("mean"))

        ber_str = f"{payload['ber']:.4f}" if payload["ber"] is not None else "--"
        status_str = "OVER" if payload["over"] else payload["status"]
        tag = "err" if payload["status"] != "OK" else ("over" if payload["over"] else "")
        item = self.tree.insert(
            "", tk.END,
            values=(payload["ts"], f"{payload['elapsed']:.1f}", payload["mode"], ber_str, payload["raw"], status_str),
            tags=(tag,) if tag else (),
        )
        children = self.tree.get_children()
        if len(children) > self.MAX_TABLE_ROWS:
            self.tree.delete(children[0])
        self.tree.see(item)

    def _on_finished(self, stats: Dict, out_path: str) -> None:
        self._set_running_ui(False)
        self._update_cards(stats, None, False)
        self._set_summary_text(self._format_summary_text(stats, os.path.basename(out_path)))
        self.status_var.set(f"监测已结束，CSV 已保存：{out_path}")

    def _update_cards(self, stats: Dict, cur_ber: Optional[float], is_over: bool) -> None:
        if cur_ber is not None:
            self.card_cur.set_value(f"{cur_ber:.4f}%", "#dc2626" if is_over else "#2563eb")
        self.card_time.set_value(core.format_duration(stats.get("elapsed_s", 0.0)))
        self.card_count.set_value(f"{stats.get('valid', 0)} / {stats.get('total_rows', 0)}")
        if stats.get("valid", 0) > 0:
            self.card_avg.set_value(f"{stats['mean']:.3f}% / {stats['median']:.3f}%")
            self.card_minmax.set_value(f"{stats['min']:.3f}% / {stats['max']:.3f}%")
            self.card_std.set_value(f"{stats['stdev']:.3f}% / {stats['p95']:.3f}%")
            self.card_zero.set_value(f"{stats['zero_ratio']:.2f}%")
            if "threshold" in stats:
                self.card_over.set_value(
                    f"{stats['over_count']} / {stats['max_streak']}",
                    "#dc2626" if stats["over_count"] > 0 else "#059669",
                )
            else:
                self.card_over.set_value("--")

    def _set_summary_text(self, text: str) -> None:
        self.summary_text.configure(state=tk.NORMAL)
        self.summary_text.delete("1.0", tk.END)
        self.summary_text.insert("1.0", text)
        self.summary_text.configure(state=tk.DISABLED)

    def _format_summary_text(self, stats: Dict, name: str) -> str:
        lines = [
            "=" * 58,
            f"  BER 统计汇总 - {name}",
            "=" * 58,
            f"  监测时长     : {core.format_duration(stats.get('elapsed_s', 0.0))}",
            f"  采样总数     : {stats.get('total_rows', 0)}  "
            f"(有效 {stats.get('valid', 0)}, 解析失败 {stats.get('parse_errors', 0)}, 读取错误 {stats.get('read_errors', 0)})",
        ]
        total_rows = stats.get("total_rows", 0)
        if total_rows > 0:
            lines.append(f"  有效率       : {stats.get('valid', 0) / total_rows * 100.0:.2f}%")
        if stats.get("valid", 0) == 0:
            lines.append("  暂无有效 BER 样本。")
            return "\n".join(lines)
        lines.extend([
            "-" * 58,
            f"  最小值 (Min) : {stats['min']:.4f}%",
            f"  最大值 (Max) : {stats['max']:.4f}%",
            f"  平均值 (Avg) : {stats['mean']:.4f}%",
            f"  中位数 (Med) : {stats['median']:.4f}%",
            f"  标准差 (Std) : {stats['stdev']:.4f}%",
            f"  P95 / P99    : {stats['p95']:.4f}% / {stats['p99']:.4f}%",
            f"  零误码次数   : {stats['zero_count']} ({stats['zero_ratio']:.2f}%)",
        ])
        if "threshold" in stats:
            lines.extend([
                "-" * 58,
                f"  告警阈值     : > {stats['threshold']:.4f}%",
                f"  超限次数     : {stats['over_count']} ({stats['over_ratio']:.2f}%)",
                f"  最长连续超限 : {stats['max_streak']} 次",
            ])
        lines.extend(["-" * 58, "  区间分布:"])
        total = stats["valid"]
        for label, count in stats["buckets"]:
            pct = count / total * 100.0
            bar = "#" * int(round(pct / 4.0))
            lines.append(f"    {label:<10} : {count:>6} ({pct:>6.2f}%) {bar}")
        lines.append("=" * 58)
        return "\n".join(lines)

    # ---- 辅助操作 ----

    def _import_csv_summary(self) -> None:
        init_dir = core.LOG_DIR if os.path.isdir(core.LOG_DIR) else THIS_DIR
        path = filedialog.askopenfilename(
            parent=self.root,
            title="选择 BER CSV 日志文件",
            initialdir=init_dir,
            filetypes=[("CSV 文件", "*.csv"), ("所有文件", "*.*")],
        )
        if not path:
            return
        values: List[float] = []
        pts: List[Tuple[float, float]] = []
        total_rows = 0
        read_err = 0
        parse_err = 0
        max_elapsed = 0.0
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                total_rows += 1
                try:
                    el = float(row.get("elapsed_s") or 0.0)
                    max_elapsed = max(max_elapsed, el)
                except ValueError:
                    el = 0.0
                status = (row.get("status") or "").strip().upper()
                if status == "READ_ERR":
                    read_err += 1
                elif status == "PARSE_ERR":
                    parse_err += 1
                elif status == "OK":
                    try:
                        v = float(row["ber_pct"])
                        values.append(v)
                        pts.append((el, v))
                    except (KeyError, TypeError, ValueError):
                        parse_err += 1

        stats = core.compute_stats(
            values=values, threshold=self._current_threshold(),
            total_rows=total_rows, read_errors=read_err, parse_errors=parse_err, elapsed_s=max_elapsed,
        )
        self._update_cards(stats, values[-1] if values else None, False)
        self._set_summary_text(self._format_summary_text(stats, os.path.basename(path)))
        self.chart.clear()
        self.chart.set_threshold(self._current_threshold())
        step = max(1, len(pts) // 1000)
        for el, v in pts[::step]:
            self.chart.add_point(el, v, stats.get("mean"))
        self.status_var.set(f"已加载 CSV 统计：{path}")

    def _open_log_dir(self) -> None:
        os.makedirs(core.LOG_DIR, exist_ok=True)
        os.startfile(core.LOG_DIR)

    def _on_close(self) -> None:
        if self._worker_thread and self._worker_thread.is_alive():
            self._stop_event.set()
            self._worker_thread.join(timeout=2.0)
        self._preview_ocr.close()
        self.root.destroy()


def main() -> int:
    if sys.platform != "win32":
        print("[错误] 本工具依赖 Windows 窗口/截图接口，仅支持 Windows 运行。")
        return 1
    core.enable_dpi_awareness()
    root = tk.Tk()
    BerMonitorApp(root)
    root.lift()
    root.attributes("-topmost", True)
    root.after(200, lambda: root.attributes("-topmost", False))
    root.focus_force()
    print("DMR BER 监测 GUI（tkinter）已启动。", flush=True)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
