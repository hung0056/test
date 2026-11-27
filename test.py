"""
Mini-Minitab: ứng dụng vẽ Boxplot bằng Python.

Cài thư viện:
    pip install pandas matplotlib openpyxl tksheet

Chạy:
    python boxplot_app.py
"""
import ctypes
import io
import json
import math
import os
import re
import sys
import tkinter as tk
from functools import lru_cache
from pathlib import Path
from statistics import NormalDist
from tkinter import ttk, filedialog, messagebox, colorchooser, simpledialog

import matplotlib
import matplotlib.style
import numpy as np
import pandas as pd
from matplotlib import font_manager
from matplotlib.colors import to_hex, to_rgb, to_rgba
from matplotlib.figure import Figure
from matplotlib.patches import Patch
from matplotlib.cbook import boxplot_stats
from matplotlib.ticker import MultipleLocator, FormatStrFormatter, AutoMinorLocator, PercentFormatter
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from tksheet import Sheet

APP_DIR = Path.home() / ".mini_minitab_boxplot"   # nơi lưu profile + cài đặt app
PROFILE_VARS = [   # các biến giao diện được lưu trong profile
    "palette_var", "lw_var", "width_var", "out_shape", "out_size", "var_mean", "mean_shape",
    "var_points", "var_notch", "var_horizontal", "pos_var", "dec_var", "fs_var", "prefix_var",
    "ymin", "ymax", "ystep", "yscale", "ydec", "ytitle", "xtitle", "tick_fs", "axis_fs",
    "title_fs", "hide_title", "hide_ytitle", "hide_xtitle", "hide_valtick", "hide_xtick",
    "hide_legend", "hide_spines", "grid_mode", "legend_loc", "last_mode",
    "violin_on", "show_n", "label_rows", "hatch_mode", "connect_mode", "minor_ticks", "xrot",
    "style_name", "font_name", "hover_on",
    "export_custom", "export_w", "export_h", "export_dpi", "export_transp",
    "chart_type", "bar_stat", "err_mode", "bar_labels", "bins", "hist_stat", "hist_norm", "kde_fill",
    "reg_line", "reg_ci", "reg_eq", "pt_size", "pt_alpha", "cmap_name", "line_markers", "line_smooth",
    "ctrl_zones", "pareto_top", "pie_donut", "panel_mode", "panel_cols", "panel_share",
    "auto_outliers", "auto_extremes", "auto_arrow", "annot_fs", "xmin", "xmax", "merge_y_group",
]
PROFILE_COLORS = ("edge_color", "out_color", "rl_color")
MPL_NEW = tuple(int(x) for x in matplotlib.__version__.split(".")[:2]) >= (3, 10)
STYLE_DEFAULT = "Mặc định"
STYLE_CANDIDATES = ["ggplot", "seaborn-v0_8", "seaborn-v0_8-whitegrid", "bmh", "fivethirtyeight",
                    "grayscale", "Solarize_Light2", "tableau-colorblind10"]
FONT_DEFAULT = "Mặc định"
FONT_CANDIDATES = ["Arial", "Times New Roman", "Calibri", "Segoe UI", "Tahoma", "Verdana",
                   "Cambria", "Consolas", "Helvetica", "Liberation Sans", "Ubuntu"]
HATCHES = ["//", "\\\\", "xx", "..", "oo", "--", "++", "**"]
HATCH_MODES = ["Không", "Theo nhóm màu", "Giống nhau cho mọi hộp"]
CONNECT_MODES = ["Không", "Nối trung bình", "Nối median"]
CMAP_NAMES = ["viridis", "plasma", "coolwarm", "Spectral", "Blues", "YlOrRd"]


def available_styles():
    return [STYLE_DEFAULT] + [n for n in STYLE_CANDIDATES if n in matplotlib.style.available]


def available_fonts():
    names = {f.name for f in font_manager.fontManager.ttflist}
    return [FONT_DEFAULT] + [n for n in FONT_CANDIDATES if n in names]


def get_cmap(name):
    if hasattr(matplotlib, "colormaps"):
        return matplotlib.colormaps[name]
    return matplotlib.cm.get_cmap(name)


def darker(color, f=0.6):
    r, g, b = to_rgb(color)
    return to_hex((r * f, g * f, b * f))


CHARTS = {
    "Boxplot": "box",
    "Violin": "violin",
    "Individual value (điểm rải)": "strip",
    "Interval plot (trung bình ± sai số)": "interval",
    "Biểu đồ cột (Bar)": "bar",
    "Histogram": "hist",
    "Mật độ (KDE)": "kde",
    "ECDF (phân phối tích luỹ)": "ecdf",
    "Probability plot (Q–Q chuẩn)": "qq",
    "Scatter (+ hồi quy)": "scatter",
    "Đường / chuỗi thời gian": "line",
    "Control chart (I-chart)": "control",
    "Hexbin (mật độ 2D)": "hexbin",
    "Pareto": "pareto",
    "Tròn / Donut": "pie",
    "Heatmap tương quan": "heatmap",
    "Ma trận scatter": "matrix",
}
GROUP_CHARTS = {"box", "violin", "strip", "interval", "bar"}
CHART_HINTS = {
    "box": "Cần: biến Y (chọn nhiều + nhóm → tự chia khung theo Y). Nhóm tối đa 4 biến.",
    "violin": "Cần: biến Y. Nhóm tuỳ chọn. Hộp mini bên trong cho thấy Q1–Q3 và median.",
    "strip": "Cần: biến Y. Nhóm tuỳ chọn. Mỗi quan sát là một điểm (có rung ngang).",
    "interval": "Cần: biến Y. Trung bình ± sai số (chọn SD / SE / CI 95% ở tab Kiểu).",
    "bar": "Cần: biến Y. Chọn thống kê (trung bình, tổng, đếm...) ở tab Kiểu.",
    "hist": "Cần: biến Y. Nhóm → chồng nhiều histogram. Có thể chồng đường chuẩn.",
    "kde": "Cần: biến Y. Ước lượng mật độ (Gaussian). Nhóm → nhiều đường.",
    "ecdf": "Cần: biến Y. Phân phối tích luỹ thực nghiệm. Nhóm → nhiều đường.",
    "qq": "Cần: biến Y. Điểm gần đường thẳng = dữ liệu gần phân phối chuẩn.",
    "scatter": "Cần: biến X (chọn nhiều được) và biến Y. Nhiều X/Y → mỗi cặp một khung. Nhóm → màu.",
    "line": "Cần: biến Y. Biến X (tuỳ chọn, số / ngày); bỏ trống = theo thứ tự dòng.",
    "control": "Cần: đúng 1 biến Y. Giới hạn UCL/LCL từ moving range. Điểm vi phạm tô đỏ.",
    "hexbin": "Cần: biến X (chọn nhiều được) và biến Y. Nhiều X/Y → mỗi cặp một khung.",
    "pareto": "Cần: ít nhất 1 biến nhóm (phân loại). Có biến Y → cộng tổng Y, không → đếm.",
    "pie": "Cần: ít nhất 1 biến nhóm. Có biến Y → cộng tổng Y, không → đếm.",
    "heatmap": "Cần: từ 2 biến Y trở lên. Ma trận hệ số tương quan Pearson.",
    "matrix": "Cần: từ 2 biến Y trở lên (tối đa 6). Nhóm đầu tiên → màu.",
}
HIST_STATS = ["Số lượng", "Phần trăm", "Mật độ"]
BAR_STATS = {"Trung bình": np.mean, "Median": np.median, "Tổng": np.sum,
             "Đếm": len, "Min": np.min, "Max": np.max}
ERR_MODES = ["Không", "SD", "SE", "CI 95%"]
PANEL_NONE = "Không chia khung"
PANEL_VAR = "Theo biến chia khung (chọn bên dưới)"
PANEL_Y = "Mỗi biến Y một khung"
SHARE_MODES = ["Tự động", "Có", "Không"]
ANNOT_KINDS = ["Dòng số (Excel)", "Toạ độ x, y"]
ARROW_STYLES = {
    "Mũi tên thẳng": ("->", "arc3"),
    "Mũi tên đặc": ("-|>", "arc3"),
    "Mũi tên cong": ("->", "arc3,rad=0.3"),
    "Mũi tên gấp khúc": ("-|>", "angle,angleA=0,angleB=90,rad=8"),
    "Mũi tên rộng": ("simple,head_width=0.6,tail_width=0.15", "arc3"),
    "Đường chỉ (không đầu)": ("-", "arc3"),
}
SCATTER_MARKERS = ["o", "s", "^", "D", "v", "P", "X"]

# ---- Quy tắc: tuỳ chọn nào có tác dụng với loại biểu đồ nào (để giao diện chỉ hiện cái liên quan)
ALL_CH = set(CHARTS.values())
DIST = {"hist", "kde", "ecdf", "qq"}
NO_AXES = {"pie", "heatmap", "matrix"}
HAS_AXES = ALL_CH - NO_AXES
USES_GROUPS = ALL_CH - {"heatmap", "hexbin", "control"}
COLORED = GROUP_CHARTS | DIST | {"scatter", "line", "pareto", "pie", "matrix"}
HAS_LEGEND = GROUP_CHARTS | DIST | {"scatter", "line", "matrix"}
REF_TAB = GROUP_CHARTS | DIST | {"scatter", "hexbin", "line"}
ROT_CH = GROUP_CHARTS | {"scatter", "hexbin", "line", "control", "pareto"}
XNUM = {"scatter", "hexbin", "line", "control"}
ARROW_OUT = {"box", "strip", "violin", "qq", "control"}
ARROW_EXT = GROUP_CHARTS | {"scatter", "line", "control", "pareto"}
HAS_STATLAB = {"box", "violin", "strip", "interval"}
VAR_RULES = {
    # tab Kiểu
    "palette_var": COLORED,
    "lw_var": GROUP_CHARTS | {"hist", "pareto", "pie"},
    "width_var": GROUP_CHARTS | {"pareto"},
    "out_shape": {"box"}, "out_size": {"box"},
    "var_mean": {"box", "violin", "strip"}, "mean_shape": {"box", "violin", "strip"},
    "var_points": {"box", "violin", "bar", "interval"},
    "var_notch": {"box"}, "var_horizontal": GROUP_CHARTS,
    "violin_on": {"box", "strip"}, "show_n": GROUP_CHARTS, "label_rows": {"box"},
    "hatch_mode": GROUP_CHARTS | {"pareto"}, "connect_mode": GROUP_CHARTS,
    "bar_stat": {"bar"}, "err_mode": {"interval", "bar"}, "bar_labels": {"bar"},
    "bins": {"hist", "hexbin"}, "hist_stat": {"hist"}, "hist_norm": {"hist"},
    "kde_fill": {"kde"},
    "reg_line": {"scatter", "matrix"},
    "reg_ci": lambda a, ch: ch == "scatter" and a.reg_line.get(),
    "reg_eq": lambda a, ch: ch == "scatter" and a.reg_line.get(),
    "pt_size": {"strip", "qq", "scatter", "matrix"}, "pt_alpha": {"strip", "qq", "scatter", "matrix"},
    "cmap_name": {"scatter", "hexbin"},
    "line_markers": {"line"}, "line_smooth": {"line"}, "ctrl_zones": {"control"},
    "pareto_top": {"pareto"}, "pie_donut": {"pie"},
    # tab Trục
    "ymin": HAS_AXES, "ymax": HAS_AXES, "ystep": HAS_AXES, "yscale": HAS_AXES,
    "ydec": HAS_AXES, "ytitle": HAS_AXES, "minor_ticks": HAS_AXES, "xtitle": HAS_AXES,
    "xrot": ROT_CH, "xmin": XNUM, "xmax": XNUM,
    "hide_ytitle": HAS_AXES, "hide_xtitle": HAS_AXES, "hide_valtick": HAS_AXES,
    "hide_xtick": HAS_AXES, "hide_legend": HAS_LEGEND, "hide_spines": ALL_CH - {"pie", "heatmap"},
    "grid_mode": ALL_CH - {"pie", "heatmap"}, "legend_loc": HAS_LEGEND - {"matrix"},
    # tab Mũi tên
    "auto_outliers": ARROW_OUT, "auto_extremes": ARROW_EXT,
    "auto_arrow": ARROW_OUT | ARROW_EXT, "annot_fs": ARROW_OUT | ARROW_EXT,
    # tab Giao diện
    "hover_on": GROUP_CHARTS,
    "panel_mode": ALL_CH - {"matrix"}, "panel_cols": ALL_CH - {"matrix"},
    "panel_share": ALL_CH - {"matrix"},
    "panelvar": lambda a, ch: ch != "matrix" and a.panel_mode.get() == PANEL_VAR,
    # tab Dữ liệu
    "colorvar": {"scatter"}, "sizevar": {"scatter"}, "last_mode": GROUP_CHARTS,
}
ATTR_RULES = {"edge_color": GROUP_CHARTS | {"hist", "pareto", "pie"}, "out_color": {"box"}}
TAB_RULES = {2: HAS_STATLAB, 4: REF_TAB, 5: HAS_AXES}      # chỉ số tab -> loại biểu đồ cần hiện
DYNAMIC_VARS = ("chart_type", "panel_mode", "reg_line")


def _betacf(a, b, x, itmax=300, eps=3e-12):
    tiny = 1e-30
    qab, qap, qam = a + b, a + 1.0, a - 1.0
    c, d = 1.0, 1.0 - qab * x / qap
    d = 1.0 / (d if abs(d) > tiny else tiny)
    h = d
    for m in range(1, itmax + 1):
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        d = 1.0 / (d if abs(d) > tiny else tiny)
        c = 1.0 + aa / c
        c = c if abs(c) > tiny else tiny
        h *= d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        d = 1.0 / (d if abs(d) > tiny else tiny)
        c = 1.0 + aa / c
        c = c if abs(c) > tiny else tiny
        de = d * c
        h *= de
        if abs(de - 1.0) < eps:
            break
    return h


def betainc(a, b, x):
    """Hàm beta không đầy đủ chính quy I_x(a, b)."""
    if x <= 0.0:
        return 0.0
    if x >= 1.0:
        return 1.0
    bt = math.exp(math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b)
                  + a * math.log(x) + b * math.log(1.0 - x))
    if x < (a + 1.0) / (a + b + 2.0):
        return bt * _betacf(a, b, x) / a
    return 1.0 - bt * _betacf(b, a, 1.0 - x) / b


def t_cdf(t, df):
    tail = 0.5 * betainc(df / 2.0, 0.5, df / (df + t * t))
    return 1.0 - tail if t > 0 else tail


@lru_cache(maxsize=256)
def t_ppf(p, df):
    """Phân vị Student-t (nghịch đảo CDF) bằng chia đôi; không cần scipy."""
    lo, hi = -1e4, 1e4
    for _ in range(120):
        mid = (lo + hi) / 2
        if t_cdf(mid, df) < p:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def err_value(v, mode):
    """Nửa độ rộng thanh sai số: SD, SE hoặc CI 95% của trung bình."""
    n = len(v)
    if mode == "Không" or n < 2:
        return 0.0
    sd = float(np.std(v, ddof=1))
    if mode == "SD":
        return sd
    se = sd / math.sqrt(n)
    return se if mode == "SE" else t_ppf(0.975, n - 1) * se


def kde_curve(v, n=256):
    """Ước lượng mật độ Gaussian (băng thông Silverman). Trả về None nếu không tính được."""
    v = np.asarray(v, float)
    if len(v) < 2:
        return None
    sd = float(np.std(v, ddof=1))
    q75, q25 = np.percentile(v, [75, 25])
    spread = min(sd, (q75 - q25) / 1.34) if q75 > q25 else sd
    h = 0.9 * spread * len(v) ** -0.2
    if not np.isfinite(h) or h <= 0:
        return None
    xs = np.linspace(v.min() - 3 * h, v.max() + 3 * h, n)
    dens = np.zeros(n)
    for i in range(0, n, 64):
        chunk = xs[i:i + 64][:, None]
        dens[i:i + 64] = np.exp(-0.5 * ((chunk - v[None, :]) / h) ** 2).sum(axis=1)
    return xs, dens / (len(v) * h * math.sqrt(2 * math.pi))
NONE = "(không)"
ALL_BOXES = "Tất cả các hộp"
MODE_COLOR = "Tô màu + chú giải"
MODE_LABEL = "Ghi nhãn trên trục X (nhiều tầng)"

PALETTES = {
    "Pastel": ["#9ecae1", "#fdae6b", "#a1d99b", "#bcbddc", "#fc9272", "#c7e9c0", "#d9d9d9", "#ffeda0"],
    "Tươi": ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd", "#8c564b", "#e377c2", "#17becf"],
    "Xanh dương": ["#c6dbef", "#9ecae1", "#6baed6", "#4292c6", "#2171b5", "#08519c", "#08306b", "#deebf7"],
    "Xám": ["#f0f0f0", "#d9d9d9", "#bdbdbd", "#969696", "#737373", "#525252", "#252525", "#cccccc"],
    "Minitab": ["#ff9999", "#99ccff", "#99e699", "#ffd966", "#c3a6ff", "#ffb366", "#80dfff", "#d9d9d9"],
}

PALETTES["Mù màu (Okabe-Ito)"] = ["#E69F00", "#56B4E9", "#009E73", "#F0E442",
                                  "#0072B2", "#D55E00", "#CC79A7", "#999999"]
for _n in CMAP_NAMES:      # dải màu liên tục của matplotlib, tự chia theo số nhóm
    PALETTES[f"Dải màu: {_n}"] = ("cmap", _n)

MARKERS = {
    "Hình tròn (●)": "o", "Hình vuông (■)": "s", "Tam giác (▲)": "^",
    "Tam giác ngược (▼)": "v", "Kim cương (◆)": "D", "Dấu cộng (+)": "+",
    "Dấu nhân (×)": "x", "Ngôi sao (★)": "*", "Chấm nhỏ (·)": ".",
}

POS_RIGHT = "Bên phải hộp (ngang: phía trên)"
POS_LEFT = "Bên trái hộp (ngang: phía dưới)"
POS_CENTER = "Chính giữa hộp"

STAT_CHOICES = [
    ("Median (trung vị)", "median"), ("Mean (trung bình)", "mean"), ("Q1", "q1"),
    ("Q3", "q3"), ("Min", "min"), ("Max", "max"), ("Giá trị ngoại lai", "outliers"),
]

LINE_STYLES = {"Nét liền": "-", "Nét đứt": "--", "Chấm": ":", "Gạch-chấm": "-."}
LEG_LOCS = {
    "Tự động": "best", "Trên phải": "upper right", "Trên trái": "upper left",
    "Dưới phải": "lower right", "Dưới trái": "lower left", "Ngoài bên phải": "outside",
}
GRID_MODES = ["Không", "Trục giá trị", "Cả hai trục"]
Y_DECS = ["Tự động", "0", "1", "2", "3", "4"]


def sorted_list(items):
    """Sắp xếp các mức nhóm (số theo số, chữ theo chữ, tuple theo từng phần tử)."""
    items = list(items)
    try:
        return sorted(items)
    except TypeError:
        return sorted(
            items, key=lambda t: tuple(map(str, t)) if isinstance(t, tuple) else str(t)
        )


class ScrollFrame(ttk.Frame):
    """Khung có thanh cuộn dọc; đặt widget con vào self.body."""

    def __init__(self, parent, width=340):
        super().__init__(parent)
        self.canvas = tk.Canvas(self, width=width, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.body = ttk.Frame(self.canvas, padding=8)
        self._win = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.body.bind(
            "<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))


def _natural_key(s):
    try:
        return (0, float(s), "")
    except ValueError:
        return (1, 0.0, s.lower())


class OrderDialog(tk.Toplevel):
    """Hộp thoại sắp xếp thứ tự (và ẩn/hiện) các giá trị."""

    def __init__(self, parent, title, items, hidden=(), medians=None, allow_hide=True, on_ok=None):
        super().__init__(parent)
        self.title(title)
        self.transient(parent)
        self.items = list(items)
        self.hidden = set(hidden)
        self.medians = medians or {}
        self.allow_hide = allow_hide
        self.on_ok = on_ok

        body = ttk.Frame(self, padding=10)
        body.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            body, wraplength=380,
            text="Chọn một dòng rồi dùng các nút để di chuyển. Thứ tự từ trên xuống dưới "
                 "= từ trái sang phải trên trục (vẽ ngang: từ dưới lên trên).",
        ).pack(anchor="w")

        mid = ttk.Frame(body)
        mid.pack(fill=tk.BOTH, expand=True, pady=8)
        self.lb = tk.Listbox(mid, height=12, width=32, exportselection=False, activestyle="none")
        self.lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        col = ttk.Frame(mid)
        col.pack(side=tk.LEFT, padx=(8, 0), fill=tk.Y)
        for text, cmd in [
            ("▲ Lên", lambda: self._move(-1)),
            ("▼ Xuống", lambda: self._move(1)),
            ("⤒ Lên đầu", lambda: self._move_to(0)),
            ("⤓ Xuống cuối", lambda: self._move_to(len(self.items) - 1)),
        ]:
            ttk.Button(col, text=text, command=cmd).pack(fill=tk.X, pady=1)
        if allow_hide:
            ttk.Button(col, text="👁 Ẩn / hiện", command=self._toggle).pack(fill=tk.X, pady=(8, 1))

        sf = ttk.LabelFrame(body, text="Sắp xếp nhanh", padding=6)
        sf.pack(fill=tk.X)
        quick = [("A → Z", "az"), ("Z → A", "za"), ("Đảo ngược", "rev")]
        if self.medians:
            quick += [("Median tăng", "med_asc"), ("Median giảm", "med_desc")]
        for i, (text, kind) in enumerate(quick):
            ttk.Button(sf, text=text, command=lambda k=kind: self._sort(k)).grid(
                row=i // 3, column=i % 3, sticky="ew", padx=2, pady=2)

        bt = ttk.Frame(body)
        bt.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(bt, text="OK", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bt, text="Huỷ", command=self.destroy).pack(side=tk.RIGHT, padx=6)

        self._fill()
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass

    def _sel(self):
        s = self.lb.curselection()
        return s[0] if s else None

    def _fill(self, select=None):
        self.lb.delete(0, tk.END)
        for name in self.items:
            mark = ("✗  " if name in self.hidden else "✓  ") if self.allow_hide else ""
            extra = f"   (median {self.medians[name]:.4g})" if name in self.medians else ""
            self.lb.insert(tk.END, f"{mark}{name}{extra}")
        if select is not None:
            self.lb.selection_set(select)
            self.lb.see(select)

    def _move(self, delta):
        i = self._sel()
        if i is None:
            return
        j = i + delta
        if 0 <= j < len(self.items):
            self.items[i], self.items[j] = self.items[j], self.items[i]
            self._fill(select=j)

    def _move_to(self, j):
        i = self._sel()
        if i is None:
            return
        self.items.insert(j, self.items.pop(i))
        self._fill(select=j)

    def _toggle(self):
        i = self._sel()
        if i is None:
            return
        name = self.items[i]
        self.hidden.symmetric_difference_update({name})
        self._fill(select=i)

    def _sort(self, kind):
        inf = float("inf")

        def med(s):
            v = self.medians.get(s, inf)
            return inf if v != v else v

        if kind == "az":
            self.items.sort(key=_natural_key)
        elif kind == "za":
            self.items.sort(key=_natural_key, reverse=True)
        elif kind == "rev":
            self.items.reverse()
        elif kind == "med_asc":
            self.items.sort(key=med)
        elif kind == "med_desc":
            self.items.sort(key=med, reverse=True)
        self._fill()

    def _ok(self):
        if self.on_ok:
            self.on_ok(list(self.items), set(self.hidden))
        self.destroy()


class BoxplotApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Mini-Minitab – Biểu đồ thống kê")
        self.geometry("1400x820")

        self.df = None
        self.plotted = False          # đã vẽ ít nhất 1 lần -> tự vẽ lại khi đổi tuỳ chọn
        self.overrides = {}           # màu người dùng chọn riêng cho từng nhóm
        self.edge_color = "#000000"
        self.out_color = "#d62728"
        self.rl_color = "#e31a1c"     # màu của đường kẻ đang soạn
        self.an_color = "#0d47a1"     # màu của mũi tên chú thích đang soạn
        self.ref_lines = []           # danh sách đường kẻ tham chiếu
        self.group_orders = {}        # {tên cột: [các giá trị theo thứ tự người dùng đặt]}
        self.group_hidden = {}        # {tên cột: {các giá trị bị ẩn}}
        self.y_order = []             # thứ tự các biến Y khi vẽ nhiều biến
        self._loading = False         # True khi đang nạp profile (tạm tắt tự vẽ lại)
        self._pending_sel = None      # biến Y / nhóm của profile, áp dụng khi mở file
        self._tips = {}               # {trục: chú thích nổi khi di chuột}
        self._hover = {}              # {trục: dữ liệu hộp để hiện tooltip}
        self.annotations = []         # chú thích bằng mũi tên do người dùng thêm
        self._col_cmbs = []           # các ô chọn cột (cập nhật khi mở file)
        self._notes, self._infos = [], []
        self._rules = {}              # {widget: quy tắc hiển thị}
        self._order = {}              # {khung cha: [(widget con, thông số pack)]}
        self._frame_set = set()
        self._unit_by_var = {}
        self._tab_frames = []
        self._fonts = available_fonts()
        self._shown_keys = None
        self._auto_job = None
        self._sheet_job = None
        self._syncing_sheet = False
        self._sheet_dirty = False
        self._last_col_sig = None
        self._data_source = "Worksheet"
        self.swatches = {}
        self._attr_swatch = {}
        self.group_cmbs = []

        self._build_ui()
        self.bind_all("<MouseWheel>", self._on_wheel)
        self.bind_all("<Button-4>", self._on_wheel)
        self.bind_all("<Button-5>", self._on_wheel)
        self.bind("<Control-s>", lambda e: self._ui_save())
        self.bind("<Control-Shift-C>", lambda e: self.copy_image())
        self.bind("<Control-Shift-c>", lambda e: self.copy_image())
        self._startup_profile()

    # ------------------------------------------------------------ helpers
    def _on_wheel(self, e):
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except Exception:      # vd. KeyError 'popdown' khi con trỏ nằm trên danh sách thả xuống
            return
        up = getattr(e, "num", 0) == 4 or getattr(e, "delta", 0) > 0
        while w is not None:
            if isinstance(w, ScrollFrame):
                w.canvas.yview_scroll(-1 if up else 1, "units")
                return
            w = w.master

    def _var(self, kind, value):
        """Tạo biến tk, tự vẽ lại khi thay đổi."""
        v = kind(value=value)
        v.trace_add("write", self._auto)
        return v

    def _auto(self, *_):
        if self.plotted and not self._loading:
            if self._auto_job is not None:
                self.after_cancel(self._auto_job)
            self._auto_job = self.after(180, self._run_auto)

    def _run_auto(self):
        self._auto_job = None
        if self.plotted and not self._loading:
            self.draw(silent=True)

    @staticmethod
    def _row_id(r):
        try:
            return int(r)
        except (TypeError, ValueError):
            return None

    @staticmethod
    def _num(var):
        s = str(var.get()).strip().replace(",", ".")
        try:
            return float(s) if s else None
        except ValueError:
            return None

    def _simple_color_row(self, parent, text, attr):
        row = ttk.Frame(parent)
        row.pack(fill=tk.X, pady=2)
        sw = tk.Label(row, width=3, relief="solid", bd=1, bg=getattr(self, attr), cursor="hand2")
        sw.pack(side=tk.LEFT)
        self._attr_swatch[attr] = sw

        def pick(_e=None):
            c = colorchooser.askcolor(color=getattr(self, attr), parent=self)[1]
            if c:
                self._set_color_attr(attr, c)
                self._auto()

        sw.bind("<Button-1>", pick)
        ttk.Label(row, text=text).pack(side=tk.LEFT, padx=6)
        return row

    def _set_color_attr(self, attr, color):
        setattr(self, attr, color)
        if attr in self._attr_swatch:
            self._attr_swatch[attr].config(bg=color)

    def _row(self, parent, label):
        r = ttk.Frame(parent)
        r._is_row = True
        r.pack(fill=tk.X, pady=2)
        ttk.Label(r, text=label).pack(side=tk.LEFT)
        return r

    def _block(self, parent, **pack):
        """Khung gom nhãn + điều khiển để ẩn/hiện cùng nhau."""
        b = ttk.Frame(parent)
        b._is_row = True
        b.pack(fill=tk.X, **pack)
        return b

    def _reg(self, widget, rule):
        self._rules[widget] = rule

    # ------------------------------------------- Chỉ hiện tuỳ chọn liên quan
    def _eval_rule(self, rule, ch):
        return bool(rule(self, ch)) if callable(rule) else ch in rule

    def _setup_visibility(self):
        by_name = {}
        for name, rule in VAR_RULES.items():
            v = getattr(self, name, None)
            if v is not None:
                by_name[str(v)] = (name, rule)

        def walk(w):
            for child in w.winfo_children():
                walk(child)
                if isinstance(child, ttk.LabelFrame):
                    self._frame_set.add(child)
                for opt in ("variable", "textvariable"):
                    try:
                        nm = str(child.cget(opt))
                    except Exception:
                        continue
                    if nm in by_name:
                        name, rule = by_name[nm]
                        unit = child.master if getattr(child.master, "_is_row", False) else child
                        self._rules.setdefault(unit, rule)
                        self._unit_by_var[name] = unit

        walk(self._left)
        for attr, rule in ATTR_RULES.items():
            sw = self._attr_swatch.get(attr)
            if sw is not None:
                self._rules.setdefault(sw.master, rule)
                self._unit_by_var[attr] = sw.master
        parents = {w.master for w in list(self._rules) + list(self._frame_set)}
        for par in parents:
            self._order[par] = [(w, {k: v for k, v in w.pack_info().items() if k != "in"})
                                for w in par.pack_slaves()]
        for name in DYNAMIC_VARS:
            getattr(self, name).trace_add("write", lambda *a: self._apply_visibility())
        self._apply_visibility()

    def _child_visible(self, w, ch):
        if w in self._rules:
            return self._eval_rule(self._rules[w], ch)
        if w in self._frame_set and w in self._order:
            for child, _ in self._order[w]:
                if child in self._rules:
                    if self._eval_rule(self._rules[child], ch):
                        return True
                elif not getattr(child, "_decor", False):
                    return True
            return False
        return True

    def _apply_visibility(self):
        ch = CHARTS.get(self.chart_type.get(), "box")
        for par, kids in self._order.items():
            show = [self._child_visible(w, ch) for w, _ in kids]
            for w, _ in kids:
                w.pack_forget()
            for (w, info), vis in zip(kids, show):
                if vis:
                    w.pack(**info)
        for i, rule in TAB_RULES.items():
            if i < len(self._tab_frames):
                state = "normal" if ch in rule else "hidden"
                try:
                    self.nb.tab(self._tab_frames[i], state=state)
                    if state == "hidden" and str(self.nb.select()) == str(self._tab_frames[i]):
                        self.nb.select(self._tab_frames[0])
                except tk.TclError:
                    pass

    # ------------------------------------------------------------------ UI
    def _build_ui(self):
        left = ttk.Frame(self, padding=6)
        left.pack(side=tk.LEFT, fill=tk.Y)
        self._left = left

        self.profile_var = tk.StringVar(value="")
        self.auto_profile = tk.BooleanVar(value=False)
        pf = ttk.Frame(left)
        pf.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(pf, text="Profile:").pack(side=tk.LEFT)
        self.cmb_profile = ttk.Combobox(pf, textvariable=self.profile_var, values=[],
                                        state="readonly", width=16)
        self.cmb_profile.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        ttk.Button(pf, text="Nạp", width=5, command=self._ui_load).pack(side=tk.LEFT)
        mb = ttk.Menubutton(pf, text="⋯", width=3)
        mb.pack(side=tk.LEFT, padx=(2, 0))
        menu = tk.Menu(mb, tearoff=0)
        menu.add_command(label="💾 Lưu (ghi đè profile đang chọn)   Ctrl+S", command=self._ui_save)
        menu.add_command(label="➕ Lưu thành profile mới…", command=self._ui_save_as)
        menu.add_command(label="🗑 Xoá profile đang chọn", command=self._ui_delete)
        menu.add_separator()
        menu.add_command(label="📤 Xuất ra file…", command=self._ui_export)
        menu.add_command(label="📂 Nhập từ file…", command=self._ui_import)
        menu.add_separator()
        menu.add_checkbutton(label="Tự nạp profile này khi mở app", variable=self.auto_profile,
                             command=self._ui_auto_toggle)
        mb.config(menu=menu)
        self.profile_var.trace_add("write", self._sync_auto_checkbox)

        nb = ttk.Notebook(left)
        nb.pack(fill=tk.BOTH, expand=True)
        self.nb = nb
        tabs = []
        for title in ("Dữ liệu", "Kiểu", "Giá trị", "Trục", "Đường", "Mũi tên", "Giao diện"):
            sf = ScrollFrame(nb, width=410)
            nb.add(sf, text=title)
            self._tab_frames.append(sf)
            tabs.append(sf.body)
        self._build_data_tab(tabs[0])
        self._build_style_tab(tabs[1])
        self._build_label_tab(tabs[2])
        self._build_axis_tab(tabs[3])
        self._build_ref_tab(tabs[4])
        self._build_annot_tab(tabs[5])
        self._build_look_tab(tabs[6])
        self._setup_visibility()

        ttk.Button(left, text="📊 Vẽ biểu đồ", command=self.draw).pack(fill=tk.X, pady=(8, 3))
        btn_row = ttk.Frame(left)
        btn_row.pack(fill=tk.X)
        ttk.Button(btn_row, text="💾 Lưu ảnh", command=self.save_image).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        ttk.Button(btn_row, text="📋 Copy ảnh", command=self.copy_image).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0)
        )

        right = ttk.Frame(self, padding=8)
        right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        self.right_nb = ttk.Notebook(right)
        self.right_nb.pack(fill=tk.BOTH, expand=True)

        tab_chart = ttk.Frame(self.right_nb, padding=4)
        tab_sheet = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(tab_chart, text="📊 Biểu đồ & Thống kê")
        self.right_nb.add(tab_sheet, text="📋 Worksheet (Dữ liệu)")

        try:
            self.fig = Figure(figsize=(7, 4.5), dpi=100, layout="tight")
        except TypeError:      # matplotlib cũ
            self.fig = Figure(figsize=(7, 4.5), dpi=100)
        self.ax = self.fig.add_subplot(111)
        self.canvas = FigureCanvasTkAgg(self.fig, master=tab_chart)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        self.canvas.mpl_connect("motion_notify_event", self._on_hover)
        self.toolbar = NavigationToolbar2Tk(self.canvas, tab_chart)
        self.toolbar.update()

        cols = ("Nhóm", "N", "Mean", "StDev", "Min", "Q1", "Median", "Q3", "Max")
        self.tree = ttk.Treeview(tab_chart, columns=cols, show="headings", height=7)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=90 if c != "Nhóm" else 180, anchor="center")
        self.tree.pack(fill=tk.X, pady=(6, 0))

        self._build_worksheet_tab(tab_sheet)
        self.right_nb.bind("<<NotebookTabChanged>>", self._on_right_tab_changed)

        self.status = tk.StringVar(value="")
        self.lbl_status = ttk.Label(right, textvariable=self.status, foreground="gray")
        self.lbl_status.pack(anchor="w", pady=(4, 0))

    # ---- Tab 1: Dữ liệu
    def _build_data_tab(self, t):
        row_btn = ttk.Frame(t)
        row_btn.pack(fill=tk.X)
        ttk.Button(row_btn, text="📂 Mở file (CSV / Excel)", command=self.open_file).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        ttk.Button(row_btn, text="📋 Worksheet", width=12,
                   command=lambda: self.right_nb.select(1)).pack(side=tk.LEFT, padx=(4, 0))
        self.lbl_file = ttk.Label(t, text="Worksheet trống (nhập trực tiếp hoặc mở file)",
                                  wraplength=290, foreground="gray")
        self.lbl_file.pack(fill=tk.X, pady=(4, 10))

        ttk.Label(t, text="Loại biểu đồ:").pack(anchor="w")
        self.chart_type = self._var(tk.StringVar, "Boxplot")
        ttk.Combobox(t, textvariable=self.chart_type, state="readonly",
                     values=list(CHARTS)).pack(fill=tk.X)
        self.lbl_hint = ttk.Label(t, text=CHART_HINTS["box"], foreground="gray", wraplength=360)
        self.lbl_hint.pack(anchor="w", pady=(2, 10))
        self.chart_type.trace_add("write", self._update_hint)

        ttk.Label(t, text="Biến cần vẽ (Y) – Ctrl/Shift để chọn nhiều:").pack(anchor="w")
        self.lst_y = tk.Listbox(t, selectmode=tk.EXTENDED, height=8, exportselection=False)
        self.lst_y.pack(fill=tk.X)
        self.lst_y.bind("<<ListboxSelect>>", self._auto)
        self.btn_yorder = ttk.Button(t, text="↕ Thứ tự các biến Y (khi chọn nhiều)",
                                     command=self._open_y_order)
        self.btn_yorder.pack(fill=tk.X, pady=(4, 0))
        self._reg(self.btn_yorder, ALL_CH - {"pareto", "pie", "control"})

        self.merge_y_group = self._var(tk.BooleanVar, False)
        chk_merge_y = ttk.Checkbutton(
            t,
            text="Gộp nhiều biến Y thành nhóm X2 (vẽ chung 1 hình)",
            variable=self.merge_y_group,
        )
        chk_merge_y.pack(anchor="w", pady=(4, 0))
        self._reg(chk_merge_y, GROUP_CHARTS)

        self.x_block = self._block(t, pady=(8, 0))
        ttk.Label(self.x_block, text="Biến X – Ctrl/Shift để chọn nhiều:").pack(anchor="w")
        self.lst_x = tk.Listbox(self.x_block, selectmode=tk.EXTENDED, height=4, exportselection=False)
        self.lst_x.pack(fill=tk.X)
        self.lst_x.bind("<<ListboxSelect>>", self._auto)
        self._reg(self.x_block, XNUM)

        for label, attr in (("Tô màu điểm theo biến số:", "colorvar"),
                            ("Đổi cỡ điểm theo biến số:", "sizevar")):
            blk = self._block(t, pady=(8, 0))
            ttk.Label(blk, text=label).pack(anchor="w")
            v = self._var(tk.StringVar, NONE)
            setattr(self, attr, v)
            cmb = ttk.Combobox(blk, textvariable=v, state="readonly", values=[NONE])
            cmb.pack(fill=tk.X)
            self._col_cmbs.append(cmb)

        self.group_block = self._block(t, pady=(12, 0))
        row = ttk.Frame(self.group_block)
        row.pack(fill=tk.X)
        ttk.Label(row, text="Số biến nhóm:").pack(side=tk.LEFT)
        self.n_groups = tk.IntVar(value=2)
        ttk.Spinbox(
            row, from_=0, to=4, width=4, state="readonly",
            textvariable=self.n_groups, command=self._rebuild_groups,
        ).pack(side=tk.LEFT, padx=6)
        self.group_frame = ttk.Frame(self.group_block)
        self.group_frame.pack(fill=tk.X)
        self._rebuild_groups()
        self._reg(self.group_block, USES_GROUPS)

        blk = self._block(t, pady=(10, 0))
        ttk.Label(blk, text="Với từ 2 nhóm trở lên, nhóm cuối hiển thị bằng:").pack(anchor="w")
        self.last_mode = self._var(tk.StringVar, MODE_COLOR)
        ttk.Combobox(blk, textvariable=self.last_mode, state="readonly",
                     values=[MODE_COLOR, MODE_LABEL]).pack(fill=tk.X)

        ttk.Label(t, text="Tiêu đề (Enter để áp dụng):").pack(anchor="w", pady=(12, 0))
        self.ent_title = ttk.Entry(t)
        self.ent_title.pack(fill=tk.X)
        self.ent_title.bind("<Return>", self._auto)

    # ---- Tab 2: Kiểu dáng
    def _build_style_tab(self, t):
        f = ttk.LabelFrame(t, text="Màu hộp (bấm vào ô màu để đổi)", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Bảng màu:")
        self.palette_var = tk.StringVar(value="Pastel")
        ttk.Combobox(r, textvariable=self.palette_var, values=list(PALETTES),
                     state="readonly", width=24).pack(side=tk.LEFT, padx=6)
        self.palette_var.trace_add("write", self._on_palette)
        self.color_frame = ttk.Frame(f)
        self.color_frame._decor = True
        self.color_frame.pack(fill=tk.X, pady=(6, 0))

        f = ttk.LabelFrame(t, text="Viền & kích thước", padding=6)
        f.pack(fill=tk.X, pady=6)
        self._simple_color_row(f, "Màu viền / râu / median", "edge_color")
        r = self._row(f, "Độ dày viền:")
        self.lw_var = self._var(tk.DoubleVar, 1.0)
        ttk.Spinbox(r, from_=0.5, to=4, increment=0.5, width=5, state="readonly",
                    textvariable=self.lw_var).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Độ rộng hộp:")
        self.width_var = self._var(tk.DoubleVar, 0.7)
        ttk.Scale(r, from_=0.3, to=1.0, variable=self.width_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=6)

        f = ttk.LabelFrame(t, text="Giá trị ngoại lai", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Hình dạng:")
        self.out_shape = self._var(tk.StringVar, "Hình tròn (●)")
        ttk.Combobox(r, textvariable=self.out_shape, values=list(MARKERS),
                     state="readonly", width=18).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Kích thước:")
        self.out_size = self._var(tk.IntVar, 6)
        ttk.Spinbox(r, from_=2, to=20, width=5, state="readonly",
                    textvariable=self.out_size).pack(side=tk.LEFT, padx=6)
        self._simple_color_row(f, "Màu điểm ngoại lai", "out_color")

        f = ttk.LabelFrame(t, text="Khác", padding=6)
        f.pack(fill=tk.X, pady=6)
        self.var_mean = self._var(tk.BooleanVar, True)
        r = ttk.Frame(f)
        r.pack(fill=tk.X)
        ttk.Checkbutton(r, text="Hiện trung bình", variable=self.var_mean).pack(side=tk.LEFT)
        self.mean_shape = self._var(tk.StringVar, "Kim cương (◆)")
        ttk.Combobox(r, textvariable=self.mean_shape, values=list(MARKERS),
                     state="readonly", width=16).pack(side=tk.LEFT, padx=6)
        self.var_points = self._var(tk.BooleanVar, False)
        self.var_notch = self._var(tk.BooleanVar, False)
        self.var_horizontal = self._var(tk.BooleanVar, False)
        for text, var in [
            ("Hiện các điểm dữ liệu", self.var_points),
            ("Notch (khoảng tin cậy median)", self.var_notch),
            ("Vẽ nằm ngang", self.var_horizontal),
        ]:
            ttk.Checkbutton(f, text=text, variable=var).pack(anchor="w")

        f = ttk.LabelFrame(t, text="Lớp phủ & họa tiết", padding=6)
        f.pack(fill=tk.X)
        self.violin_on = self._var(tk.BooleanVar, False)
        self.show_n = self._var(tk.BooleanVar, False)
        self.label_rows = self._var(tk.BooleanVar, False)
        for text, var in [
            ("Nền violin (mật độ phân bố)", self.violin_on),
            ("Hiện N dưới mỗi hộp", self.show_n),
            ("Gắn nhãn ngoại lai bằng số dòng (như Excel)", self.label_rows),
        ]:
            ttk.Checkbutton(f, text=text, variable=var).pack(anchor="w")
        r = self._row(f, "Họa tiết hộp:")
        self.hatch_mode = self._var(tk.StringVar, HATCH_MODES[0])
        ttk.Combobox(r, textvariable=self.hatch_mode, state="readonly", width=22,
                     values=HATCH_MODES).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Đường nối các hộp:")
        self.connect_mode = self._var(tk.StringVar, CONNECT_MODES[0])
        ttk.Combobox(r, textvariable=self.connect_mode, state="readonly", width=16,
                     values=CONNECT_MODES).pack(side=tk.LEFT, padx=6)

        f = ttk.LabelFrame(t, text="Tuỳ chọn theo loại biểu đồ", padding=6)
        f.pack(fill=tk.X, pady=6)

        def combo(label, attr, values, default, width=16):
            r_ = self._row(f, label)
            v_ = self._var(tk.StringVar, default)
            setattr(self, attr, v_)
            ttk.Combobox(r_, textvariable=v_, state="readonly", width=width,
                         values=values).pack(side=tk.LEFT, padx=6)

        def spin(label, attr, lo, hi, inc, default, kind=tk.IntVar):
            r_ = self._row(f, label)
            v_ = self._var(kind, default)
            setattr(self, attr, v_)
            ttk.Spinbox(r_, from_=lo, to=hi, increment=inc, width=5, state="readonly",
                        textvariable=v_).pack(side=tk.LEFT, padx=6)

        def check(label, attr, default):
            v_ = self._var(tk.BooleanVar, default)
            setattr(self, attr, v_)
            ttk.Checkbutton(f, text=label, variable=v_).pack(anchor="w")

        combo("Bar – thống kê:", "bar_stat", list(BAR_STATS), "Trung bình")
        combo("Bar / Interval – sai số:", "err_mode", ERR_MODES, "CI 95%")
        check("Bar: hiện giá trị trên cột", "bar_labels", True)
        spin("Số cột / ô (Histogram, Hexbin; 0 = tự động):", "bins", 0, 200, 5, 0)
        combo("Histogram – hiển thị:", "hist_stat", HIST_STATS, HIST_STATS[0])
        check("Histogram: chồng đường phân phối chuẩn", "hist_norm", False)
        check("Mật độ (KDE): tô dưới đường", "kde_fill", True)
        check("Scatter: đường hồi quy", "reg_line", True)
        check("Scatter: khoảng tin cậy 95% của hồi quy", "reg_ci", True)
        check("Scatter: ghi phương trình & R²", "reg_eq", True)
        spin("Điểm – cỡ:", "pt_size", 2, 20, 1, 6)
        spin("Điểm – độ đậm:", "pt_alpha", 0.1, 1.0, 0.1, 0.7, tk.DoubleVar)
        combo("Dải màu (biến màu, hexbin):", "cmap_name", CMAP_NAMES, "viridis")
        check("Đường: hiện điểm đánh dấu", "line_markers", True)
        spin("Đường – làm mượt (cửa sổ, 0 = tắt):", "line_smooth", 0, 50, 1, 0)
        check("Control chart: tô vùng 1σ / 2σ / 3σ", "ctrl_zones", True)
        spin("Pareto – gộp 'Khác' khi quá N mục (0 = tắt):", "pareto_top", 0, 50, 1, 0)
        check("Tròn: dạng donut", "pie_donut", True)

    # ---- Tab 3: Giá trị
    def _build_label_tab(self, t):
        f = ttk.LabelFrame(t, text="Hiện giá trị của", padding=6)
        f.pack(fill=tk.X)
        self.stat_vars = {}
        for text, key in STAT_CHOICES:
            v = self._var(tk.BooleanVar, key == "median")
            self.stat_vars[key] = v
            ttk.Checkbutton(f, text=text, variable=v).pack(anchor="w")

        f = ttk.LabelFrame(t, text="Vị trí & định dạng", padding=6)
        f.pack(fill=tk.X, pady=8)
        ttk.Label(f, text="Đặt nhãn ở:").pack(anchor="w")
        self.pos_var = self._var(tk.StringVar, POS_RIGHT)
        ttk.Combobox(f, textvariable=self.pos_var, state="readonly",
                     values=[POS_RIGHT, POS_LEFT, POS_CENTER]).pack(fill=tk.X)
        r = self._row(f, "Số chữ số thập phân:")
        self.dec_var = self._var(tk.IntVar, 2)
        ttk.Spinbox(r, from_=0, to=6, width=4, state="readonly",
                    textvariable=self.dec_var).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Cỡ chữ:")
        self.fs_var = self._var(tk.IntVar, 9)
        ttk.Spinbox(r, from_=6, to=20, width=4, state="readonly",
                    textvariable=self.fs_var).pack(side=tk.LEFT, padx=6)
        self.prefix_var = self._var(tk.BooleanVar, False)
        ttk.Checkbutton(f, text="Kèm tên (Med=, Q1=, ...)", variable=self.prefix_var).pack(
            anchor="w", pady=(6, 0))

    # ---- Tab 4: Trục & hiển thị
    def _build_axis_tab(self, t):
        f = ttk.LabelFrame(t, text="Trục giá trị (Y)", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Min:")
        self.ymin = self._var(tk.StringVar, "")
        ttk.Entry(r, textvariable=self.ymin, width=8).pack(side=tk.LEFT, padx=(4, 10))
        ttk.Label(r, text="Max:").pack(side=tk.LEFT)
        self.ymax = self._var(tk.StringVar, "")
        ttk.Entry(r, textvariable=self.ymax, width=8).pack(side=tk.LEFT, padx=4)
        hint_lbl = ttk.Label(f, text="(để trống = tự động)", foreground="gray")
        hint_lbl._decor = True
        hint_lbl.pack(anchor="w")
        r = self._row(f, "Bước chia:")
        self.ystep = self._var(tk.StringVar, "")
        ttk.Entry(r, textvariable=self.ystep, width=8).pack(side=tk.LEFT, padx=4)
        r = self._row(f, "Thang:")
        self.yscale = self._var(tk.StringVar, "Tuyến tính")
        ttk.Combobox(r, textvariable=self.yscale, state="readonly", width=12,
                     values=["Tuyến tính", "Logarit"]).pack(side=tk.LEFT, padx=4)
        r = self._row(f, "Số thập phân:")
        self.ydec = self._var(tk.StringVar, "Tự động")
        ttk.Combobox(r, textvariable=self.ydec, state="readonly", width=8,
                     values=Y_DECS).pack(side=tk.LEFT, padx=4)
        blk = self._block(f)
        ttk.Label(blk, text="Tên trục (trống = tên biến):").pack(anchor="w")
        self.ytitle = self._var(tk.StringVar, "")
        ttk.Entry(blk, textvariable=self.ytitle).pack(fill=tk.X)
        self.minor_ticks = self._var(tk.BooleanVar, False)
        ttk.Checkbutton(f, text="Vạch chia nhỏ", variable=self.minor_ticks).pack(anchor="w", pady=(4, 0))

        f = ttk.LabelFrame(t, text="Trục nhóm (X)", padding=6)
        f.pack(fill=tk.X, pady=6)
        blk = self._block(f)
        ttk.Label(blk, text="Tên trục (trống = tên biến nhóm / biến X):").pack(anchor="w")
        self.xtitle = self._var(tk.StringVar, "")
        ttk.Entry(blk, textvariable=self.xtitle).pack(fill=tk.X)
        r = self._row(f, "Xoay nhãn nhóm (độ):")
        self.xrot = self._var(tk.IntVar, 0)
        ttk.Spinbox(r, from_=0, to=90, increment=15, width=5, state="readonly",
                    textvariable=self.xrot).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Trục X dạng số – Min:")
        self.xmin = self._var(tk.StringVar, "")
        ttk.Entry(r, textvariable=self.xmin, width=7).pack(side=tk.LEFT, padx=(4, 10))
        ttk.Label(r, text="Max:").pack(side=tk.LEFT)
        self.xmax = self._var(tk.StringVar, "")
        ttk.Entry(r, textvariable=self.xmax, width=7).pack(side=tk.LEFT, padx=4)

        f = ttk.LabelFrame(t, text="Cỡ chữ", padding=6)
        f.pack(fill=tk.X)
        for text, attr, val in [("Số trên trục:", "tick_fs", 10),
                                ("Tên trục:", "axis_fs", 11),
                                ("Tiêu đề:", "title_fs", 12)]:
            r = self._row(f, text)
            v = self._var(tk.IntVar, val)
            setattr(self, attr, v)
            ttk.Spinbox(r, from_=6, to=28, width=4, state="readonly",
                        textvariable=v).pack(side=tk.LEFT, padx=6)

        f = ttk.LabelFrame(t, text="Ẩn / hiện", padding=6)
        f.pack(fill=tk.X, pady=6)
        self.hide_title = self._var(tk.BooleanVar, False)
        self.hide_ytitle = self._var(tk.BooleanVar, False)
        self.hide_xtitle = self._var(tk.BooleanVar, False)
        self.hide_valtick = self._var(tk.BooleanVar, False)
        self.hide_xtick = self._var(tk.BooleanVar, False)
        self.hide_legend = self._var(tk.BooleanVar, False)
        self.hide_spines = self._var(tk.BooleanVar, False)
        for text, var in [
            ("Ẩn tiêu đề biểu đồ", self.hide_title),
            ("Ẩn tên trục giá trị (Y)", self.hide_ytitle),
            ("Ẩn tên trục nhóm (X)", self.hide_xtitle),
            ("Ẩn số trên trục giá trị", self.hide_valtick),
            ("Ẩn nhãn các nhóm trên trục X", self.hide_xtick),
            ("Ẩn chú giải", self.hide_legend),
            ("Ẩn khung trên & phải", self.hide_spines),
        ]:
            ttk.Checkbutton(f, text=text, variable=var).pack(anchor="w")

        f = ttk.LabelFrame(t, text="Lưới & chú giải", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Lưới:")
        self.grid_mode = self._var(tk.StringVar, "Cả hai trục")
        ttk.Combobox(r, textvariable=self.grid_mode, state="readonly", width=14,
                     values=GRID_MODES).pack(side=tk.LEFT, padx=4)
        r = self._row(f, "Vị trí chú giải:")
        self.legend_loc = self._var(tk.StringVar, "Tự động")
        ttk.Combobox(r, textvariable=self.legend_loc, state="readonly", width=14,
                     values=list(LEG_LOCS)).pack(side=tk.LEFT, padx=4)

    # ---- Tab 5: Đường kẻ tham chiếu
    # ---- Tab 6: Mũi tên chú thích
    def _build_annot_tab(self, t):
        f = ttk.LabelFrame(t, text="Tự động chú thích bằng mũi tên", padding=6)
        f.pack(fill=tk.X)
        self.auto_outliers = self._var(tk.BooleanVar, False)
        self.auto_extremes = self._var(tk.BooleanVar, False)
        ttk.Checkbutton(f, text="Trỏ vào điểm ngoại lai / điểm vi phạm control chart",
                        variable=self.auto_outliers).pack(anchor="w")
        ttk.Checkbutton(f, text="Trỏ vào giá trị lớn nhất & nhỏ nhất của mỗi nhóm / chuỗi",
                        variable=self.auto_extremes).pack(anchor="w")
        r = self._row(f, "Kiểu mũi tên:")
        self.auto_arrow = self._var(tk.StringVar, "Mũi tên thẳng")
        ttk.Combobox(r, textvariable=self.auto_arrow, state="readonly", width=22,
                     values=list(ARROW_STYLES)).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Cỡ chữ:")
        self.annot_fs = self._var(tk.IntVar, 9)
        ttk.Spinbox(r, from_=6, to=20, width=4, state="readonly",
                    textvariable=self.annot_fs).pack(side=tk.LEFT, padx=6)

        f = ttk.LabelFrame(t, text="Chú thích thủ công", padding=6)
        f.pack(fill=tk.X, pady=8)
        cols = ("Đích", "Nhãn", "Kiểu")
        self.an_tree = ttk.Treeview(f, columns=cols, show="headings", height=4, selectmode="browse")
        for col, w in zip(cols, (90, 130, 110)):
            self.an_tree.heading(col, text=col)
            self.an_tree.column(col, width=w, anchor="center")
        self.an_tree.pack(fill=tk.X)
        self.an_tree.bind("<<TreeviewSelect>>", self._an_select)

        r = self._row(f, "Trỏ vào:")
        self.an_kind = tk.StringVar(value=ANNOT_KINDS[0])
        ttk.Combobox(r, textvariable=self.an_kind, state="readonly", width=18,
                     values=ANNOT_KINDS).pack(side=tk.LEFT, padx=6)
        ttk.Label(f, text="Số dòng (như trong Excel) hoặc toạ độ \"x, y\":").pack(anchor="w", pady=(4, 0))
        self.an_target = tk.StringVar(value="")
        ttk.Entry(f, textvariable=self.an_target).pack(fill=tk.X)
        ttk.Label(f, text="Nội dung (trống = tự điền số dòng và giá trị):").pack(anchor="w", pady=(4, 0))
        self.an_label = tk.StringVar(value="")
        ttk.Entry(f, textvariable=self.an_label).pack(fill=tk.X)
        r = self._row(f, "Lệch (pt) – ngang:")
        self.an_dx = tk.DoubleVar(value=40.0)
        ttk.Spinbox(r, from_=-200, to=200, increment=10, width=6, textvariable=self.an_dx).pack(side=tk.LEFT, padx=(6, 10))
        ttk.Label(r, text="dọc:").pack(side=tk.LEFT)
        self.an_dy = tk.DoubleVar(value=40.0)
        ttk.Spinbox(r, from_=-200, to=200, increment=10, width=6, textvariable=self.an_dy).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Kiểu mũi tên:")
        self.an_style = tk.StringVar(value="Mũi tên thẳng")
        ttk.Combobox(r, textvariable=self.an_style, state="readonly", width=22,
                     values=list(ARROW_STYLES)).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Cỡ chữ:")
        self.an_size = tk.IntVar(value=9)
        ttk.Spinbox(r, from_=6, to=20, width=4, state="readonly", textvariable=self.an_size).pack(side=tk.LEFT, padx=6)
        self._simple_color_row(f, "Màu mũi tên & chữ", "an_color")
        b = ttk.Frame(f)
        b.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(b, text="➕ Thêm", command=self._an_add).pack(side=tk.LEFT, expand=True, fill=tk.X)
        ttk.Button(b, text="✏️ Cập nhật", command=self._an_update).pack(side=tk.LEFT, expand=True, fill=tk.X, padx=3)
        ttk.Button(b, text="🗑 Xoá", command=self._an_delete).pack(side=tk.LEFT, expand=True, fill=tk.X)
        ttk.Label(t, text="Số dòng áp dụng cho Boxplot / Violin / Strip / Scatter / Đường / Control / "
                          "Q–Q. Toạ độ x, y dùng được với mọi biểu đồ có trục số.",
                  foreground="gray", wraplength=370).pack(anchor="w")

    # ---- Tab 7: Giao diện & xuất ảnh
    def _build_look_tab(self, t):
        f = ttk.LabelFrame(t, text="Giao diện biểu đồ", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Kiểu biểu đồ:")
        self.style_name = self._var(tk.StringVar, STYLE_DEFAULT)
        ttk.Combobox(r, textvariable=self.style_name, state="readonly", width=24,
                     values=available_styles()).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Phông chữ:")
        self.font_name = self._var(tk.StringVar, FONT_DEFAULT)
        ttk.Combobox(r, textvariable=self.font_name, state="readonly", width=24,
                     values=self._fonts).pack(side=tk.LEFT, padx=6)
        ttk.Label(f, text="Kiểu biểu đồ đổi nền, lưới, màu chữ theo bộ kiểu có sẵn của matplotlib.",
                  foreground="gray", wraplength=320).pack(anchor="w", pady=(2, 0))
        self.hover_on = tk.BooleanVar(value=True)
        ttk.Checkbutton(f, text="Hiện thông tin khi di chuột vào hộp",
                        variable=self.hover_on).pack(anchor="w", pady=(6, 0))

        f = ttk.LabelFrame(t, text="Chia nhiều khung (small multiples)", padding=6)
        f.pack(fill=tk.X, pady=8)
        self.panel_mode = self._var(tk.StringVar, PANEL_NONE)
        ttk.Combobox(f, textvariable=self.panel_mode, state="readonly",
                     values=[PANEL_NONE, PANEL_VAR, PANEL_Y]).pack(fill=tk.X)
        blk = self._block(f, pady=(6, 0))
        ttk.Label(blk, text="Biến chia khung:").pack(anchor="w")
        self.panelvar = self._var(tk.StringVar, NONE)
        cmb = ttk.Combobox(blk, textvariable=self.panelvar, state="readonly", values=[NONE])
        cmb.pack(fill=tk.X)
        self._col_cmbs.append(cmb)
        r = self._row(f, "Số cột (0 = tự động):")
        self.panel_cols = self._var(tk.IntVar, 0)
        ttk.Spinbox(r, from_=0, to=8, width=4, state="readonly",
                    textvariable=self.panel_cols).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Dùng chung trục:")
        self.panel_share = self._var(tk.StringVar, SHARE_MODES[0])
        ttk.Combobox(r, textvariable=self.panel_share, state="readonly", width=10,
                     values=SHARE_MODES).pack(side=tk.LEFT, padx=6)

        f = ttk.LabelFrame(t, text="Xuất ảnh (nút 💾 Lưu ảnh)", padding=6)
        f.pack(fill=tk.X, pady=8)
        self.export_custom = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Dùng kích thước riêng khi lưu", variable=self.export_custom).pack(anchor="w")
        r = self._row(f, "Rộng (cm):")
        self.export_w = tk.DoubleVar(value=16.0)
        ttk.Spinbox(r, from_=4, to=60, increment=1, width=6, textvariable=self.export_w).pack(side=tk.LEFT, padx=(6, 12))
        ttk.Label(r, text="Cao (cm):").pack(side=tk.LEFT)
        self.export_h = tk.DoubleVar(value=10.0)
        ttk.Spinbox(r, from_=3, to=60, increment=1, width=6, textvariable=self.export_h).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Độ phân giải (DPI):")
        self.export_dpi = tk.IntVar(value=300)
        ttk.Spinbox(r, from_=72, to=1200, increment=50, width=6, textvariable=self.export_dpi).pack(side=tk.LEFT, padx=6)
        self.export_transp = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Nền trong suốt", variable=self.export_transp).pack(anchor="w")
        ttk.Label(f, text="Định dạng theo đuôi file: PNG, PDF, SVG, TIFF, JPG, EPS. "
                          "Tắt kích thước riêng = lưu đúng như đang xem.",
                  foreground="gray", wraplength=320).pack(anchor="w", pady=(4, 0))

    def _build_ref_tab(self, t):
        f = ttk.LabelFrame(t, text="Danh sách đường kẻ", padding=6)
        f.pack(fill=tk.X)
        cols = ("Giá trị", "Nhãn", "Kiểu")
        self.rl_tree = ttk.Treeview(f, columns=cols, show="headings", height=5,
                                    selectmode="browse")
        for c, w in zip(cols, (80, 120, 80)):
            self.rl_tree.heading(c, text=c)
            self.rl_tree.column(c, width=w, anchor="center")
        self.rl_tree.pack(fill=tk.X)
        self.rl_tree.bind("<<TreeviewSelect>>", self._rl_select)

        f = ttk.LabelFrame(t, text="Thông số đường kẻ", padding=6)
        f.pack(fill=tk.X, pady=6)
        ttk.Label(f, text="Giá trị (số, hoặc: mean / median của toàn bộ dữ liệu):").pack(anchor="w")
        self.rl_value = tk.StringVar(value="")
        ttk.Entry(f, textvariable=self.rl_value).pack(fill=tk.X)
        ttk.Label(f, text="Đến giá trị (tuỳ chọn – điền để tô cả vùng, vd LSL → USL):").pack(
            anchor="w", pady=(4, 0))
        self.rl_value2 = tk.StringVar(value="")
        ttk.Entry(f, textvariable=self.rl_value2).pack(fill=tk.X)
        ttk.Label(f, text="Nhãn (trống = không ghi nhãn):").pack(anchor="w", pady=(4, 0))
        self.rl_label = tk.StringVar(value="")
        ttk.Entry(f, textvariable=self.rl_label).pack(fill=tk.X)
        r = self._row(f, "Kiểu nét:")
        self.rl_style = tk.StringVar(value="Nét đứt")
        ttk.Combobox(r, textvariable=self.rl_style, state="readonly", width=12,
                     values=list(LINE_STYLES)).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Độ dày:")
        self.rl_width = tk.DoubleVar(value=1.5)
        ttk.Spinbox(r, from_=0.5, to=6, increment=0.5, width=5, state="readonly",
                    textvariable=self.rl_width).pack(side=tk.LEFT, padx=6)
        self._simple_color_row(f, "Màu đường", "rl_color")
        r = self._row(f, "Độ đậm vùng tô:")
        self.rl_alpha = tk.DoubleVar(value=0.2)
        ttk.Spinbox(r, from_=0.05, to=0.8, increment=0.05, width=5, state="readonly",
                    textvariable=self.rl_alpha).pack(side=tk.LEFT, padx=6)
        r = self._row(f, "Nhãn đặt ở:")
        self.rl_side = tk.StringVar(value="Bên phải")
        ttk.Combobox(r, textvariable=self.rl_side, state="readonly", width=12,
                     values=["Bên phải", "Bên trái"]).pack(side=tk.LEFT, padx=6)

        b = ttk.Frame(t)
        b.pack(fill=tk.X)
        ttk.Button(b, text="➕ Thêm", command=self._rl_add).pack(side=tk.LEFT, expand=True, fill=tk.X)
        ttk.Button(b, text="✏️ Cập nhật", command=self._rl_update).pack(side=tk.LEFT, expand=True, fill=tk.X, padx=3)
        ttk.Button(b, text="🗑 Xoá", command=self._rl_delete).pack(side=tk.LEFT, expand=True, fill=tk.X)
        ttk.Label(t, text="Chọn một dòng trong danh sách để sửa hoặc xoá.",
                  foreground="gray", wraplength=290).pack(anchor="w", pady=(6, 0))

    # -------------------------------------------------- Đường kẻ tham chiếu
    @staticmethod
    def _ref_value(text, allv):
        t = str(text).strip().lower().replace(",", ".")
        if t in ("mean", "tb", "trung bình", "trung binh"):
            return float(np.mean(allv))
        if t in ("median", "trung vị", "trung vi"):
            return float(np.median(allv))
        try:
            return float(t)
        except ValueError:
            return None

    def _rl_read(self):
        txt = self.rl_value.get().strip()
        txt2 = self.rl_value2.get().strip()
        if self._ref_value(txt, [0.0]) is None or (txt2 and self._ref_value(txt2, [0.0]) is None):
            messagebox.showwarning("Giá trị không hợp lệ",
                                   "Nhập một số, hoặc 'mean' / 'median'.")
            return None
        try:
            width = float(self.rl_width.get())
        except (tk.TclError, ValueError):
            width = 1.5
        try:
            alpha = float(self.rl_alpha.get())
        except (tk.TclError, ValueError):
            alpha = 0.2
        return dict(value=txt, value2=txt2, label=self.rl_label.get().strip(),
                    style=self.rl_style.get(), width=width, color=self.rl_color,
                    side=self.rl_side.get(), alpha=alpha)

    def _rl_selected(self):
        sel = self.rl_tree.selection()
        if not sel:
            return None
        try:
            return int(sel[0])
        except (TypeError, ValueError):
            return None

    def _rl_refresh(self, select=None):
        self.rl_tree.delete(*self.rl_tree.get_children())
        for i, d in enumerate(self.ref_lines):
            shown = f'{d["value"]} → {d["value2"]}' if d.get("value2") else d["value"]
            self.rl_tree.insert("", tk.END, iid=str(i), values=(shown, d["label"], d["style"]))
        if select is not None:
            self.rl_tree.selection_set(str(select))

    def _rl_add(self):
        d = self._rl_read()
        if d:
            self.ref_lines.append(d)
            self._rl_refresh(select=len(self.ref_lines) - 1)
            self._auto()

    def _rl_update(self):
        i = self._rl_selected()
        if i is None or i >= len(self.ref_lines):
            messagebox.showinfo("Chưa chọn", "Hãy chọn một đường trong danh sách trước.")
            return
        d = self._rl_read()
        if d:
            self.ref_lines[i] = d
            self._rl_refresh(select=i)
            self._auto()

    def _rl_delete(self):
        i = self._rl_selected()
        if i is None or i >= len(self.ref_lines):
            return
        del self.ref_lines[i]
        self._rl_refresh()
        self._auto()

    def _rl_select(self, *_):
        i = self._rl_selected()
        if i is None or i >= len(self.ref_lines):
            return
        d = self.ref_lines[i]
        self.rl_value.set(d["value"])
        self.rl_value2.set(d.get("value2", ""))
        self.rl_alpha.set(d.get("alpha", 0.2))
        self.rl_label.set(d["label"])
        self.rl_style.set(d["style"])
        self.rl_width.set(d["width"])
        self.rl_side.set(d["side"])
        self._set_color_attr("rl_color", d["color"])

    # ------------------------------------------------------ Mũi tên thủ công
    def _an_read(self):
        kind, target = self.an_kind.get(), self.an_target.get().strip()
        if not target:
            messagebox.showwarning("Thiếu đích", "Nhập số dòng (như trong Excel) hoặc toạ độ x, y.")
            return None
        try:
            if kind == ANNOT_KINDS[0]:
                int(float(target))
            else:
                parts = re.split(r"[;,\s]+", target)
                float(parts[0])
                float(parts[1])
        except (ValueError, IndexError):
            messagebox.showwarning("Đích không hợp lệ",
                                   "Số dòng phải là số nguyên; toạ độ viết dạng \"x, y\".")
            return None

        def num(var, default):
            try:
                return float(var.get())
            except (tk.TclError, ValueError):
                return default

        return dict(kind=kind, target=target, label=self.an_label.get().strip(),
                    dx=num(self.an_dx, 40.0), dy=num(self.an_dy, 40.0), style=self.an_style.get(),
                    color=self.an_color, size=int(num(self.an_size, 9)))

    def _an_selected(self):
        sel = self.an_tree.selection()
        try:
            return int(sel[0]) if sel else None
        except (TypeError, ValueError):
            return None

    def _an_refresh(self, select=None):
        self.an_tree.delete(*self.an_tree.get_children())
        for i, a in enumerate(self.annotations):
            self.an_tree.insert("", tk.END, iid=str(i), values=(a["target"], a["label"], a["style"]))
        if select is not None:
            self.an_tree.selection_set(str(select))

    def _an_add(self):
        a = self._an_read()
        if a:
            self.annotations.append(a)
            self._an_refresh(select=len(self.annotations) - 1)
            self._auto()

    def _an_update(self):
        i = self._an_selected()
        if i is None or i >= len(self.annotations):
            messagebox.showinfo("Chưa chọn", "Hãy chọn một mũi tên trong danh sách trước.")
            return
        a = self._an_read()
        if a:
            self.annotations[i] = a
            self._an_refresh(select=i)
            self._auto()

    def _an_delete(self):
        i = self._an_selected()
        if i is None or i >= len(self.annotations):
            return
        del self.annotations[i]
        self._an_refresh()
        self._auto()

    def _an_select(self, *_):
        i = self._an_selected()
        if i is None or i >= len(self.annotations):
            return
        a = self.annotations[i]
        self.an_kind.set(a["kind"])
        self.an_target.set(a["target"])
        self.an_label.set(a["label"])
        self.an_dx.set(a["dx"])
        self.an_dy.set(a["dy"])
        self.an_style.set(a["style"])
        self.an_size.set(a["size"])
        self._set_color_attr("an_color", a["color"])

    # ------------------------------------------------------ Biến nhóm động
    def _group_values(self):
        return [NONE] + (list(self.df.columns) if self.df is not None else [])

    def _rebuild_groups(self, *_):
        try:
            n = max(0, min(4, int(self.n_groups.get())))
        except (tk.TclError, ValueError):
            return
        old = [c.get() for c in self.group_cmbs]
        for w in self.group_frame.winfo_children():
            w.destroy()
        self.group_cmbs = []
        for i in range(n):
            if n == 1:
                title = "Nhóm 1 (trục X):"
            elif i < n - 1:
                title = f"Nhóm {i + 1} (trục X, tầng {i + 1}):"
            else:
                title = f"Nhóm {n} (tô màu hoặc nhãn – chọn bên dưới):"
            ttk.Label(self.group_frame, text=title).pack(anchor="w", pady=(6, 0))
            row = ttk.Frame(self.group_frame)
            row.pack(fill=tk.X)
            c = ttk.Combobox(row, state="readonly", values=self._group_values())
            c.set(old[i] if i < len(old) and old[i] else NONE)
            c.bind("<<ComboboxSelected>>", self._auto)
            c.pack(side=tk.LEFT, fill=tk.X, expand=True)
            ttk.Button(row, text="↕ Thứ tự", width=9,
                       command=lambda i=i: self._open_group_order(i)).pack(side=tk.LEFT, padx=(4, 0))
            self.group_cmbs.append(c)
        self._auto()

    # ----------------------------------------------- Thứ tự & ẩn/hiện giá trị
    def _set_status(self, text, error=False):
        self.status.set(text)
        self.lbl_status.config(foreground="#c0392b" if error else "gray")

    def _ranks(self, col, values):
        """Trả về {giá trị(str): thứ hạng} theo thứ tự người dùng đặt (mặc định: tăng dần)."""
        default = [str(v) for v in sorted_list(values)]
        stored = self.group_orders.get(col, [])
        order = [s for s in stored if s in default] + [s for s in default if s not in stored]
        return {s: i for i, s in enumerate(order)}

    def _open_group_order(self, idx):
        if self.df is None:
            messagebox.showinfo("Chưa có dữ liệu", "Hãy mở file dữ liệu trước.")
            return
        col = self.group_cmbs[idx].get()
        if col in ("", NONE):
            messagebox.showinfo("Chưa chọn biến", "Hãy chọn biến nhóm ở ô bên cạnh trước.")
            return
        series = self.df[col].dropna()
        ranks = self._ranks(col, series.unique())
        items = sorted(ranks, key=ranks.get)
        medians = None
        ys = [self.lst_y.get(i) for i in self.lst_y.curselection()]
        if ys:
            tmp = self.df[[ys[0], col]].dropna()
            medians = tmp.groupby(tmp[col].map(str))[ys[0]].median().to_dict()
        OrderDialog(
            self, f"Thứ tự nhóm: {col}", items, self.group_hidden.get(col, set()), medians, True,
            on_ok=lambda it, hid, col=col: self._store_order(col, it, hid),
        )

    def _store_order(self, col, items, hidden):
        self.group_orders[col] = items
        self.group_hidden[col] = set(hidden)
        self._auto()

    def _open_y_order(self):
        ys = [self.lst_y.get(i) for i in self.lst_y.curselection()]
        if len(ys) < 2:
            messagebox.showinfo("Chọn nhiều biến Y", "Hãy chọn ít nhất 2 biến Y để sắp thứ tự.")
            return
        items = [c for c in self.y_order if c in ys] + [c for c in ys if c not in self.y_order]
        OrderDialog(self, "Thứ tự các biến Y", items, allow_hide=False,
                    on_ok=lambda it, hid: (setattr(self, "y_order", it), self._auto()))

    # ------------------------------------------------------------- Profile
    def _selected_ys(self):
        return [self.lst_y.get(i) for i in self.lst_y.curselection()]

    @staticmethod
    def _profile_dir():
        d = APP_DIR / "profiles"
        d.mkdir(parents=True, exist_ok=True)
        return d

    def _profile_names(self):
        return sorted(p.stem for p in self._profile_dir().glob("*.json"))

    @staticmethod
    def _safe_name(name):
        return re.sub(r'[\\/:*?"<>|]+', "_", str(name)).strip(" .")[:60]

    def _read_settings(self):
        try:
            return json.loads((APP_DIR / "settings.json").read_text(encoding="utf-8"))
        except Exception:
            return {}

    def _write_settings(self, **kw):
        APP_DIR.mkdir(parents=True, exist_ok=True)
        data = self._read_settings()
        data.update(kw)
        (APP_DIR / "settings.json").write_text(
            json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    def profile_to_dict(self):
        return {
            "version": 1,
            "app": "mini-minitab-boxplot",
            "vars": {n: getattr(self, n).get() for n in PROFILE_VARS},
            "stats": {k: v.get() for k, v in self.stat_vars.items()},
            "colors": {a: getattr(self, a) for a in PROFILE_COLORS},
            "overrides": dict(self.overrides),
            "ref_lines": [dict(x) for x in self.ref_lines],
            "annotations": [dict(x) for x in self.annotations],
            "group_orders": {k: list(v) for k, v in self.group_orders.items()},
            "group_hidden": {k: sorted(v) for k, v in self.group_hidden.items()},
            "y_order": list(self.y_order),
            "title": self.ent_title.get(),
            "selection": {
                "ycols": self._selected_ys(),
                "n_groups": int(self.n_groups.get()),
                "groups": [c.get() for c in self.group_cmbs],
                "xcols": self._selected_xs(), "colorvar": self.colorvar.get(),
                "sizevar": self.sizevar.get(), "panelvar": self.panelvar.get(),
            },
        }

    def _apply_selection(self, sel):
        """Chọn lại biến Y và biến nhóm theo profile. Trả về danh sách cột không tìm thấy."""
        missing = []
        ycols = sel.get("ycols", [])
        names = [self.lst_y.get(i) for i in range(self.lst_y.size())]
        self.lst_y.selection_clear(0, tk.END)
        for i, n in enumerate(names):
            if n in ycols:
                self.lst_y.selection_set(i)
        missing += [c for c in ycols if c not in names]
        self.n_groups.set(int(sel.get("n_groups", 0)))
        self._rebuild_groups()
        cols = list(self.df.columns)
        groups = sel.get("groups", [])
        for i, c in enumerate(self.group_cmbs):
            name = groups[i] if i < len(groups) else NONE
            if name in cols:
                c.set(name)
            else:
                c.set(NONE)
                if name not in ("", NONE):
                    missing.append(name)
        xs = sel.get("xcols") or ([sel["xcol"]] if sel.get("xcol") not in (None, "", NONE) else [])
        xnames = [self.lst_x.get(i) for i in range(self.lst_x.size())]
        self.lst_x.selection_clear(0, tk.END)
        for i, n in enumerate(xnames):
            if n in xs:
                self.lst_x.selection_set(i)
        missing += [x for x in xs if x not in xnames]
        for key, var in (("colorvar", self.colorvar), ("sizevar", self.sizevar),
                         ("panelvar", self.panelvar)):
            name = sel.get(key, NONE)
            if name in cols:
                var.set(name)
            else:
                var.set(NONE)
                if name not in ("", NONE):
                    missing.append(name)
        return missing

    def apply_profile(self, d, name=None):
        self._loading = True
        missing = []
        try:
            for n in PROFILE_VARS:
                if n in d.get("vars", {}):
                    try:
                        getattr(self, n).set(d["vars"][n])
                    except Exception:
                        pass
            for k, val in d.get("stats", {}).items():
                if k in self.stat_vars:
                    self.stat_vars[k].set(bool(val))
            for a, c in d.get("colors", {}).items():
                if a in PROFILE_COLORS:
                    self._set_color_attr(a, c)
            self.overrides = dict(d.get("overrides", {}))
            self.ref_lines = [dict(x) for x in d.get("ref_lines", [])]
            self._rl_refresh()
            self.annotations = [dict(x) for x in d.get("annotations", [])]
            self._an_refresh()
            self.group_orders = {k: list(v) for k, v in d.get("group_orders", {}).items()}
            self.group_hidden = {k: set(v) for k, v in d.get("group_hidden", {}).items()}
            self.y_order = list(d.get("y_order", []))
            self.ent_title.delete(0, tk.END)
            self.ent_title.insert(0, d.get("title", ""))
            sel = d.get("selection", {})
            if self.df is not None:
                missing = self._apply_selection(sel)
                self._pending_sel = None
            else:
                self._pending_sel = sel
        finally:
            self._loading = False
        self._shown_keys = None
        label = f"“{name}”" if name else ""
        if self.df is None:
            self._set_status(f"✓ Đã nạp profile {label} – hãy mở file dữ liệu để vẽ".replace("  ", " "))
            return
        if self._selected_ys():
            self.draw(silent=True)
        if missing:
            self._set_status("⚠ Không thấy cột: " + ", ".join(missing), True)
        elif self._selected_ys():
            self._set_status(f"✓ Đã nạp profile {label}".replace("  ", " "))

    def _write_profile(self, name):
        path = self._profile_dir() / f"{name}.json"
        path.write_text(json.dumps(self.profile_to_dict(), ensure_ascii=False, indent=2),
                        encoding="utf-8")
        return path

    def _refresh_profiles(self, select=None):
        names = self._profile_names()
        self.cmb_profile.config(values=names)
        if select is not None:
            self.profile_var.set(select)
        elif self.profile_var.get() not in names:
            self.profile_var.set("")

    def _sync_auto_checkbox(self, *_):
        cur = self.profile_var.get()
        self.auto_profile.set(bool(cur) and self._read_settings().get("auto_profile", "") == cur)

    def _startup_profile(self):
        try:
            self._refresh_profiles()
            name = self._read_settings().get("auto_profile", "")
            path = self._profile_dir() / f"{name}.json"
            if name and path.exists():
                self.profile_var.set(name)
                self.apply_profile(json.loads(path.read_text(encoding="utf-8")), name)
        except Exception as e:
            self._set_status(f"⚠ Không tự nạp được profile: {e}", True)

    def _ui_save(self):
        name = self.profile_var.get()
        if not name:
            self._ui_save_as()
            return
        self._write_profile(name)
        self._set_status(f"✓ Đã lưu profile “{name}”")

    def _ui_save_as(self, suggest=""):
        raw = simpledialog.askstring("Lưu profile", "Tên profile:", parent=self, initialvalue=suggest)
        name = self._safe_name(raw) if raw else ""
        if not name:
            return
        if (self._profile_dir() / f"{name}.json").exists() and not messagebox.askyesno(
                "Ghi đè?", f"Profile “{name}” đã có. Ghi đè?"):
            return
        self._write_profile(name)
        self._refresh_profiles(select=name)
        self._set_status(f"✓ Đã lưu profile “{name}”")

    def _ui_load(self):
        name = self.profile_var.get()
        if not name:
            messagebox.showinfo("Chưa chọn", "Hãy chọn một profile trong danh sách.")
            return
        try:
            d = json.loads((self._profile_dir() / f"{name}.json").read_text(encoding="utf-8"))
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không đọc được profile:\n{e}")
            return
        self.apply_profile(d, name)

    def _ui_delete(self):
        name = self.profile_var.get()
        if not name:
            return
        if not messagebox.askyesno("Xoá profile", f"Xoá profile “{name}”?"):
            return
        try:
            (self._profile_dir() / f"{name}.json").unlink()
        except FileNotFoundError:
            pass
        if self._read_settings().get("auto_profile") == name:
            self._write_settings(auto_profile="")
        self._refresh_profiles()
        self._set_status(f"✓ Đã xoá profile “{name}”")

    def _ui_export(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".json", filetypes=[("Profile (JSON)", "*.json")],
            initialfile=(self.profile_var.get() or "profile") + ".json")
        if path:
            Path(path).write_text(json.dumps(self.profile_to_dict(), ensure_ascii=False, indent=2),
                                  encoding="utf-8")
            self._set_status("✓ Đã xuất profile ra file")

    def _ui_import(self):
        path = filedialog.askopenfilename(filetypes=[("Profile (JSON)", "*.json"), ("Tất cả", "*.*")])
        if not path:
            return
        try:
            d = json.loads(Path(path).read_text(encoding="utf-8"))
            if not isinstance(d, dict) or "vars" not in d:
                raise ValueError("không phải file profile của ứng dụng này")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không đọc được file:\n{e}")
            return
        self.apply_profile(d, os.path.splitext(os.path.basename(path))[0])
        if messagebox.askyesno("Lưu profile", "Lưu cài đặt vừa nhập thành một profile trong danh sách?"):
            self._ui_save_as(suggest=os.path.splitext(os.path.basename(path))[0])

    def _ui_auto_toggle(self):
        if self.auto_profile.get():
            name = self.profile_var.get()
            if not name:
                messagebox.showinfo("Chưa chọn", "Hãy chọn hoặc lưu một profile trước.")
                self.auto_profile.set(False)
                return
            self._write_settings(auto_profile=name)
            self._set_status(f"✓ Lần sau mở app sẽ tự nạp “{name}”")
        else:
            self._write_settings(auto_profile="")

    # ----------------------------------------------------------- Bảng màu
    def _on_palette(self, *_):
        if self._loading:
            return
        self.overrides.clear()
        self._update_swatches()
        self._auto()

    def _color_for(self, key):
        if key in self.overrides:
            return self.overrides[key]
        pal = PALETTES[self.palette_var.get()]
        keys = self._shown_keys or [key]
        idx = keys.index(key) if key in keys else 0
        if isinstance(pal, tuple):      # dải màu liên tục của matplotlib, chia theo số nhóm
            n = max(len(keys), 2)
            return to_hex(get_cmap(pal[1])(0.12 + 0.76 * idx / (n - 1)))
        return pal[idx % len(pal)]

    def _update_swatches(self):
        for k, sw in self.swatches.items():
            sw.config(bg=self._color_for(k))

    def _pick_color(self, key):
        c = colorchooser.askcolor(color=self._color_for(key), parent=self)[1]
        if c:
            self.overrides[key] = c
            self._update_swatches()
            self._auto()

    def _refresh_color_panel(self, keys):
        keys = list(keys)
        if keys != self._shown_keys:
            self._shown_keys = keys
            for w in self.color_frame.winfo_children():
                w.destroy()
            self.swatches = {}
            for k in keys[:10]:
                row = ttk.Frame(self.color_frame)
                row.pack(fill=tk.X, pady=1)
                sw = tk.Label(row, width=3, relief="solid", bd=1, cursor="hand2")
                sw.pack(side=tk.LEFT)
                sw.bind("<Button-1>", lambda e, k=k: self._pick_color(k))
                ttk.Label(row, text=str(k)).pack(side=tk.LEFT, padx=6)
                self.swatches[k] = sw
            if len(keys) > 10:
                ttk.Label(self.color_frame, text=f"… và {len(keys) - 10} nhóm khác (màu theo bảng)",
                          foreground="gray").pack(anchor="w")
        self._update_swatches()

    # --------------------------------------------------------- Worksheet
    def _build_worksheet_tab(self, parent):
        bar = ttk.Frame(parent)
        bar.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(bar, text="🆕 Bảng mới", command=self._new_worksheet).pack(side=tk.LEFT)
        ttk.Button(bar, text="+ 10 dòng", command=lambda: self._sheet_add_rows(10)).pack(
            side=tk.LEFT, padx=(4, 0)
        )
        ttk.Button(bar, text="+ 1 cột", command=lambda: self._sheet_add_cols(1)).pack(
            side=tk.LEFT, padx=(4, 0)
        )
        ttk.Button(bar, text="💾 Xuất CSV/Excel", command=self._export_worksheet).pack(
            side=tk.LEFT, padx=(4, 0)
        )
        ttk.Button(bar, text="📊 Áp dụng & Vẽ", command=self._apply_and_draw_sheet).pack(
            side=tk.RIGHT
        )

        self.sheet = Sheet(
            parent,
            data=[[""] * 8 for _ in range(30)],
            headers=[self._col_letter(i) for i in range(8)],
            show_row_index=True,
            row_index_width=50,
            default_column_width=105,
        )
        self.sheet.enable_bindings("all")
        self.sheet.highlight_rows(0, bg="#e8eef5", fg="#1a237e", redraw=False)
        self.sheet.extra_bindings("all_modified_events", self._on_sheet_modified)
        self.sheet.pack(fill=tk.BOTH, expand=True)

        self.lbl_sheet_info = ttk.Label(
            parent,
            text="Mẹo: Dòng 1 là tên cột (bỏ trống = dùng tên A, B, C...) • Nhập dữ liệu từ dòng 2 • Ctrl+C/V từ Excel",
            foreground="gray",
        )
        self.lbl_sheet_info.pack(anchor="w", pady=(4, 0))

    @staticmethod
    def _col_letter(idx):
        s = ""
        n = idx + 1
        while n > 0:
            n, rem = divmod(n - 1, 26)
            s = chr(65 + rem) + s
        return s

    def _new_worksheet(self):
        if self.df is not None and len(self.df) > 0:
            if not messagebox.askyesno("Bảng mới", "Xoá dữ liệu hiện tại trên worksheet và tạo bảng mới?"):
                return
        self._syncing_sheet = True
        try:
            self.sheet.headers([self._col_letter(i) for i in range(8)])
            self.sheet.set_sheet_data([[""] * 8 for _ in range(30)])
            self.sheet.highlight_rows(0, bg="#e8eef5", fg="#1a237e")
        finally:
            self._syncing_sheet = False
        self.df = None
        self.plotted = False
        self._data_source = "Worksheet"
        self.lbl_file.config(text="Worksheet trống (nhập trực tiếp hoặc mở file)", foreground="gray")
        if hasattr(self, "lbl_sheet_info"):
            self.lbl_sheet_info.config(
                text="Mẹo: Dòng 1 là tên cột (bỏ trống = dùng tên A, B, C...) • Nhập dữ liệu từ dòng 2 • Ctrl+C/V từ Excel",
                foreground="gray",
            )
        self._refresh_data_widgets(preserve_selection=False)

    def _sheet_add_rows(self, count=10):
        self._syncing_sheet = True
        try:
            self.sheet.insert_rows(rows=count, redraw=True)
        finally:
            self._syncing_sheet = False

    def _sheet_add_cols(self, count=1):
        self._syncing_sheet = True
        try:
            self.sheet.insert_columns(columns=count, redraw=True)
            total = self.sheet.total_columns()
            self.sheet.headers([self._col_letter(i) for i in range(total)])
            self.sheet.highlight_rows(0, bg="#e8eef5", fg="#1a237e")
        finally:
            self._syncing_sheet = False
        self._on_sheet_modified()

    def _export_worksheet(self):
        self._sync_sheet_to_df(redraw=False)
        if self.df is None or len(self.df.columns) == 0:
            messagebox.showinfo("Trống", "Chưa có dữ liệu trên worksheet để xuất.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv"), ("Excel", "*.xlsx")],
        )
        if not path:
            return
        try:
            if path.lower().endswith(".xlsx"):
                self.df.to_excel(path, index=False)
            else:
                self.df.to_csv(path, index=False, encoding="utf-8-sig")
            self._set_status(f"✓ Đã xuất dữ liệu: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không xuất được file:\n{e}")

    def _commit_sheet_editor(self):
        try:
            for comp in (self.sheet.MT, self.sheet.CH, self.sheet.RI):
                if getattr(comp.text_editor, "open", False):
                    tktxt = getattr(comp.text_editor, "tktext", None)
                    if tktxt is not None:
                        tktxt.focus_set()
            self.sheet.close_text_editor(set_data=True)
        except Exception:
            pass

    def _apply_and_draw_sheet(self):
        self._sync_sheet_to_df(redraw=False)
        if self.lst_y.size() > 0 and not self.lst_y.curselection():
            self.lst_y.selection_set(0)
        self.right_nb.select(0)
        self.draw()

    def _on_right_tab_changed(self, *_):
        if self.right_nb.index(self.right_nb.select()) == 0:
            if self._sheet_job is not None or self._sheet_dirty:
                self._sync_sheet_to_df(redraw=False)
                if self.plotted:
                    self._auto()

    def _df_to_sheet(self, df):
        self._syncing_sheet = True
        try:
            hdrs = [str(c) for c in df.columns]
            rows = [hdrs] + [
                ["" if pd.isna(v) else v for v in row]
                for row in df.itertuples(index=False, name=None)
            ]
            self.sheet.headers([self._col_letter(i) for i in range(len(hdrs))])
            self.sheet.set_sheet_data(rows)
            self.sheet.highlight_rows(0, bg="#e8eef5", fg="#1a237e")
            self._sheet_dirty = False
        finally:
            self._syncing_sheet = False

    def _on_sheet_modified(self, *_):
        if self._syncing_sheet:
            return
        self._sheet_dirty = True
        if self._sheet_job is not None:
            self.after_cancel(self._sheet_job)
        self._sheet_job = self.after(350, self._sync_sheet_to_df)

    def _sync_sheet_to_df(self, redraw=True):
        if self._sheet_job is not None:
            self.after_cancel(self._sheet_job)
            self._sheet_job = None
        if self._syncing_sheet:
            return
        self._sheet_dirty = False
        self._commit_sheet_editor()
        raw_rows = self.sheet.get_sheet_data()
        n_cols = max((len(r) for r in raw_rows), default=self.sheet.total_columns())
        if n_cols == 0 or not raw_rows:
            self.df = None
            self._refresh_data_widgets(preserve_selection=True)
            return

        # Giữ tiêu đề cột chữ A, B, C... trên thanh tiêu đề của sheet
        expected_letters = [self._col_letter(i) for i in range(n_cols)]
        if list(self.sheet.headers()) != expected_letters:
            self._syncing_sheet = True
            try:
                self.sheet.headers(expected_letters)
                self.sheet.highlight_rows(0, bg="#e8eef5", fg="#1a237e")
            finally:
                self._syncing_sheet = False

        # Dòng 1 (index 0) luôn là tên cột; bỏ trống -> dùng tên cột chữ (A, B, C...)
        row0 = list(raw_rows[0]) + [""] * max(0, n_cols - len(raw_rows[0]))
        cols, seen = [], {}
        for i in range(n_cols):
            raw_name = str(row0[i]).replace("\xa0", " ").strip()
            name = raw_name if raw_name else self._col_letter(i)
            if name in seen:
                seen[name] += 1
                name = f"{name}_{seen[name]}"
            else:
                seen[name] = 1
            cols.append(name)

        # Từ dòng 2 (index 1+) trở đi là dữ liệu; bỏ các dòng hoàn toàn trống
        clean_rows = []
        for r in raw_rows[1:]:
            padded = list(r[:n_cols]) + [""] * max(0, n_cols - len(r))
            normed = [str(v).replace("\xa0", " ").strip() if not isinstance(v, (int, float)) else v for v in padded]
            if any(str(v).strip() != "" for v in normed):
                clean_rows.append([np.nan if str(v).strip() == "" else v for v in normed])

        if not clean_rows:
            self.df = None
            self._data_source = "Worksheet"
            self.lbl_file.config(text="Worksheet chưa có dữ liệu (nhập từ dòng 2)", foreground="gray")
            if hasattr(self, "lbl_sheet_info"):
                has_hdr = any(str(v).strip() != "" for v in row0)
                msg = (
                    "Đã nhận tên cột ở dòng 1 — hãy nhập dữ liệu từ dòng 2 trở đi."
                    if has_hdr
                    else "Worksheet trống – dòng 1 là tên cột, nhập dữ liệu từ dòng 2"
                )
                self.lbl_sheet_info.config(text=msg, foreground="gray")
            self._refresh_data_widgets(preserve_selection=True)
            return

        df = pd.DataFrame(clean_rows, columns=cols)
        # Bỏ các cột hoàn toàn trống để không làm rối danh sách biến
        non_empty_cols = [c for c in df.columns if df[c].notna().any()]
        df = df[non_empty_cols] if non_empty_cols else df.iloc[:, 0:0]

        for c in df.columns:
            non_na = df[c].dropna()
            if len(non_na) > 0:
                num = pd.to_numeric(non_na, errors="coerce")
                if num.notna().all():
                    df[c] = pd.to_numeric(df[c], errors="coerce")
                else:
                    # Hỗ trợ nhập số thập phân dùng dấu phẩy (vd: 12,5)
                    comma_try = non_na.astype(str).str.strip().str.replace(",", ".", regex=False)
                    num_c = pd.to_numeric(comma_try, errors="coerce")
                    if num_c.notna().all():
                        s_norm = df[c].astype(str).str.strip().str.replace(",", ".", regex=False)
                        df[c] = pd.to_numeric(s_norm.where(df[c].notna(), np.nan), errors="coerce")

        self.df = df
        self._data_source = "Worksheet"
        self.lbl_file.config(
            text=f"Worksheet  ({len(self.df)} dòng × {len(self.df.columns)} cột)",
            foreground="black",
        )
        num_names = list(self.df.select_dtypes(include="number").columns)
        if hasattr(self, "lbl_sheet_info"):
            if num_names:
                y_txt = ", ".join(num_names)
                self.lbl_sheet_info.config(
                    text=f"✓ Đã nhận {len(self.df)} dòng × {len(self.df.columns)} cột  |  Cột số (Y): {y_txt}",
                    foreground="#1b5e20",
                )
            else:
                bad_sample = None
                for c in self.df.columns:
                    s = self.df[c].dropna()
                    if len(s) > 0:
                        bad = s[pd.to_numeric(s.astype(str).str.replace(",", ".", regex=False), errors="coerce").isna()]
                        if len(bad) > 0:
                            bad_sample = f"{c} có ô chữ '{bad.iloc[0]}'"
                            break
                hint = f" ({bad_sample})" if bad_sample else ""
                self.lbl_sheet_info.config(
                    text=f"⚠ Đã nhận {len(self.df)} dòng nhưng chưa có cột số{hint}. Nếu dòng 1 là tên cột, bấm '⬆ Dòng 1 làm tiêu đề'.",
                    foreground="#b71c1c",
                )
        self._refresh_data_widgets(preserve_selection=True)
        if redraw and self.plotted and self.right_nb.index(self.right_nb.select()) == 0:
            self._auto()

    def _refresh_data_widgets(self, preserve_selection=True):
        all_cols = list(self.df.columns) if self.df is not None else []
        num_cols = list(self.df.select_dtypes(include="number").columns) if self.df is not None else []
        sig = (tuple(all_cols), tuple(num_cols))
        if preserve_selection and sig == self._last_col_sig:
            return
        self._last_col_sig = sig

        sel_ys = self._selected_ys() if preserve_selection else []
        sel_xs = [self.lst_x.get(i) for i in self.lst_x.curselection()] if preserve_selection else []
        sel_groups = [c.get() for c in self.group_cmbs] if preserve_selection else []
        sel_color = self.colorvar.get() if preserve_selection else NONE
        sel_size = self.sizevar.get() if preserve_selection else NONE
        sel_panel = self.panelvar.get() if preserve_selection else NONE

        self.lst_y.delete(0, tk.END)
        num_cols = list(self.df.select_dtypes(include="number").columns) if self.df is not None else []
        for c in num_cols:
            self.lst_y.insert(tk.END, c)
        if preserve_selection:
            for i, c in enumerate(num_cols):
                if c in sel_ys:
                    self.lst_y.selection_set(i)

        self._refresh_col_cmbs()
        all_cols = list(self.df.columns) if self.df is not None else []
        if preserve_selection:
            for i, c in enumerate(all_cols):
                if c in sel_xs:
                    self.lst_x.selection_set(i)
            for i, cmb in enumerate(self.group_cmbs):
                val = sel_groups[i] if i < len(sel_groups) else NONE
                cmb.set(val if val in all_cols else NONE)
            for var, val in ((self.colorvar, sel_color), (self.sizevar, sel_size), (self.panelvar, sel_panel)):
                var.set(val if val in all_cols else NONE)
        else:
            for c in self.group_cmbs:
                c.set(NONE)
            self.lst_x.selection_clear(0, tk.END)
            for v in (self.colorvar, self.sizevar, self.panelvar):
                v.set(NONE)
            self._rebuild_groups()

    # ------------------------------------------------------------- Dữ liệu
    def open_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Dữ liệu", "*.csv *.xlsx *.xls"), ("Tất cả", "*.*")]
        )
        if not path:
            return
        try:
            if path.lower().endswith(".csv"):
                try:
                    self.df = pd.read_csv(path)
                except UnicodeDecodeError:
                    self.df = pd.read_csv(path, encoding="latin-1")
            else:
                self.df = pd.read_excel(path)
        except ImportError as e:
            messagebox.showerror("Thiếu thư viện",
                                 f"Cần cài thêm thư viện để đọc file này:\n{e}\n\nVí dụ: pip install openpyxl")
            return
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không đọc được file:\n{e}")
            return

        self._data_source = os.path.basename(path)
        self.lbl_file.config(
            text=f"{self._data_source}  ({len(self.df)} dòng)", foreground="black"
        )
        self._df_to_sheet(self.df)

        pending = self._pending_sel
        self.plotted = False
        if pending is None:
            self.group_orders.clear()
            self.group_hidden.clear()
            self.y_order = []
            self.overrides.clear()
        self._shown_keys = None
        self._refresh_data_widgets(preserve_selection=False)
        if pending is not None:       # profile đã nạp trước khi có dữ liệu
            self._pending_sel = None
            missing = self._apply_selection(pending)
            if self._selected_ys():
                self.draw(silent=True)
            if missing:
                self._set_status("⚠ Không thấy cột: " + ", ".join(missing), True)

    # ------------------------------------------------------------------ Vẽ
    def draw(self, *_args, silent=False):
        if not isinstance(silent, bool):   # được gọi từ sự kiện tk
            silent = True
        if self._sheet_job is not None or self._sheet_dirty:
            self._sync_sheet_to_df(redraw=False)
            if self.lst_y.size() > 0 and not self.lst_y.curselection():
                self.lst_y.selection_set(0)
        try:
            self._draw(silent)
        except Exception as e:
            if silent:
                self._set_status(f"⚠ Lỗi khi vẽ: {e}", True)
            else:
                messagebox.showerror("Lỗi khi vẽ", str(e))

    def _draw(self, silent):
        """Vẽ trong một rc_context: kiểu giao diện/phông chỉ áp dụng cho lần vẽ này."""
        style, font = self.style_name.get(), self.font_name.get()
        with matplotlib.rc_context():
            if style in matplotlib.style.available:
                matplotlib.style.use(style)
            if font != FONT_DEFAULT and font in self._fonts:
                matplotlib.rcParams["font.family"] = [font, "DejaVu Sans"]
            matplotlib.rcParams["hatch.linewidth"] = 0.8
            self.fig.set_facecolor(matplotlib.rcParams["figure.facecolor"])
            self._draw_impl(silent)

    # =====================================================================
    #                          ENGINE VẼ BIỂU ĐỒ
    # =====================================================================
    def _opt(self, var):
        v = var.get()
        return None if v in ("", NONE) else v

    def _note(self, msg):
        if msg not in self._notes:
            self._notes.append(msg)

    def _common(self):
        return dict(width=float(self.width_var.get()), lw=float(self.lw_var.get()),
                    ec=self.edge_color, tick_fs=int(self.tick_fs.get()),
                    axis_fs=int(self.axis_fs.get()), pt=int(self.pt_size.get()),
                    alpha=float(self.pt_alpha.get()), dec=int(self.dec_var.get()))

    def _val_vert(self, c):
        """True nếu trục giá trị là trục đứng."""
        ch = c["chart"]
        if ch in GROUP_CHARTS:
            return not self.var_horizontal.get()
        return ch not in ("hist", "kde", "ecdf")

    def _update_hint(self, *_):
        self.lbl_hint.config(text=CHART_HINTS.get(CHARTS.get(self.chart_type.get(), "box"), ""))

    def _refresh_col_cmbs(self):
        vals = self._group_values()
        for cmb in (*self._col_cmbs, *self.group_cmbs):
            cmb.config(values=vals)
        self.lst_x.delete(0, tk.END)
        for col in (self.df.columns if self.df is not None else []):
            self.lst_x.insert(tk.END, col)

    def _hatch_for(self, key, color_keys):
        hm = self.hatch_mode.get()
        if hm == HATCH_MODES[1]:
            return HATCHES[color_keys.index(key) % len(HATCHES)] if key in color_keys else HATCHES[0]
        return HATCHES[0] if hm == HATCH_MODES[2] else None

    # ------------------------------------------------------------ điều phối
    def _draw_impl(self, silent):
        c = self._context(silent)
        if c is None:
            return
        ch = c["chart"]
        panels = self._panels(c)
        ctx = {}
        if ch in GROUP_CHARTS:
            ctx["st"] = self._group_setup(c)
            color_keys = ctx["st"]["color_keys"]
        elif ch in ("pareto", "pie"):
            ctx["keys"] = self._series_keys(c)
            color_keys = [lab for lab, _ in ctx["keys"]]
        elif ch in ("heatmap", "hexbin", "control", "matrix"):
            ctx["keys"] = []
            color_keys = [ALL_BOXES]
        else:      # hist, kde, ecdf, qq, scatter, line
            ctx["keys"] = self._series_keys(c)
            color_keys = [lab for lab, _ in ctx["keys"]]
        self._refresh_color_panel(color_keys or [ALL_BOXES])

        self.fig.clf()           # trục mới mỗi lần vẽ -> đúng kiểu giao diện, không sót thiết lập cũ
        self.fig.set_facecolor(matplotlib.rcParams["figure.facecolor"])
        self._tips, self._hover = {}, {}
        results, stats = [], []

        if ch == "matrix":
            axes, stats = self._draw_matrix(c)
            self.ax = axes[0]
            units = None
        else:
            axes, lay = self._make_axes(c, len(panels))
            for ax, panel, ly in zip(axes, panels, lay):
                self.ax = ax
                info = self._render(ax, c, panel, ctx)
                if info.get("empty"):
                    ax.text(0.5, 0.5, "Không có dữ liệu", transform=ax.transAxes,
                            ha="center", va="center", color="gray")
                    ax.set_xticks([])
                    ax.set_yticks([])
                    continue
                self._finish_panel(ax, c, panel, info, ly)
                results.append((ax, info))
                pre = f"{panel['title']} | " if len(panels) > 1 and panel["title"] else ""
                stats += [(pre + lab, v) for lab, v in info.get("stats", [])]
            if not results:
                msg = "Không có dữ liệu hợp lệ để vẽ." + (" (" + "; ".join(self._notes) + ")" if self._notes else "")
                if silent:
                    self._set_status("⚠ " + msg, True)
                else:
                    messagebox.showwarning("Rỗng", msg)
                self.canvas.draw()
                return
            self.ax = axes[0]
            self._draw_legend(axes, self._legend_info(c, ctx), lay)
            self._set_titles(c, panels, axes)
            self._draw_annotations(results)
            units = len(panels)

        if getattr(self.fig, "get_layout_engine", lambda: None)() is None:
            self.fig.tight_layout()
        self.canvas.draw()
        self.toolbar.update()      # xoá lịch sử zoom của trục cũ
        self._fill_stats([lab for lab, _ in stats], [v for _, v in stats])

        if self._notes:
            self._set_status("⚠ " + "; ".join(self._notes), True)
        else:
            if ch == "box":
                msg = f"✓ Đã vẽ {len(stats)} hộp"
            else:
                msg = f"✓ Đã vẽ: {self.chart_type.get()}"
            if units and units > 1:
                msg += f" – {units} khung"
            if self._infos:
                msg += " – " + "; ".join(self._infos)
            self._set_status(msg)
        self.plotted = True

    def _selected_xs(self):
        return [self.lst_x.get(i) for i in self.lst_x.curselection()]

    def _context(self, silent):
        def warn(title, msg):
            if silent:
                self._set_status("⚠ " + msg, True)
            else:
                messagebox.showwarning(title, msg)

        self._notes, self._infos = [], []
        if self.df is None:
            warn("Thiếu dữ liệu", "Hãy mở file dữ liệu trước.")
            return None
        ch = CHARTS[self.chart_type.get()]
        ycols = [self.lst_y.get(i) for i in self.lst_y.curselection()]
        ycols = sorted(ycols, key=lambda y: self.y_order.index(y) if y in self.y_order else len(self.y_order))
        gs = [g.get() for g in self.group_cmbs if g.get() not in ("", NONE)]
        cols = set(self.df.columns)
        xs = [x for x in self._selected_xs() if x in cols]
        opts = {}
        for name, var in (("colorvar", self.colorvar), ("sizevar", self.sizevar),
                          ("panelvar", self.panelvar)):
            v = self._opt(var)
            if v is not None and v not in cols:
                self._note(f"Không thấy cột {v}")
                v = None
            opts[name] = v
        if len(set(gs)) != len(gs):
            warn("Trùng biến", "Các biến nhóm phải khác nhau.")
            return None
        if ch in ("pareto", "pie"):
            if not gs:
                warn("Thiếu biến nhóm", "Biểu đồ này cần chọn ít nhất một biến nhóm (phân loại).")
                return None
            ycols = ycols[:1]
        elif ch in ("heatmap", "matrix"):
            if len(ycols) < 2:
                warn("Chọn nhiều biến Y", "Biểu đồ này cần chọn ít nhất 2 biến Y.")
                return None
        else:
            if not ycols:
                warn("Thiếu biến", "Hãy chọn ít nhất một biến Y.")
                return None
            if gs:
                dup = [y for y in ycols if y in gs]
                if dup:
                    self._note("Bỏ biến Y trùng biến nhóm: " + ", ".join(dup))
                    ycols = [y for y in ycols if y not in gs]
                if not ycols:
                    warn("Trùng biến", "Biến Y đang trùng với biến nhóm.")
                    return None
        pairs = []
        if ch in ("scatter", "hexbin"):
            if not xs:
                warn("Thiếu biến X", "Hãy chọn ít nhất một biến X (tab Dữ liệu).")
                return None
            pairs = [(x, y) for x in xs for y in ycols if x != y]
            if not pairs:
                warn("Trùng biến", "Biến X đang trùng hết với biến Y – hãy chọn biến X khác.")
                return None
            if len(pairs) < len(xs) * len(ycols):
                self._note("Bỏ các cặp có X trùng Y")
        elif ch in ("line", "control") and len(xs) > 1:
            self._note("Chỉ dùng biến X đầu tiên: " + xs[0])
        if ch == "control":
            if len(ycols) != 1:
                warn("Chọn 1 biến Y", "Control chart cần đúng 1 biến Y.")
                return None
            if gs and self.panel_mode.get() != PANEL_VAR:
                self._note("Control chart bỏ qua biến nhóm (dùng 'Chia khung theo biến' để vẽ riêng từng nhóm)")
        # loại các giá trị đã ẩn (biến nhóm + biến chia khung)
        df = self.df
        for g in gs + ([opts["panelvar"]] if opts["panelvar"] else []):
            hid = self.group_hidden.get(g)
            if hid:
                df = df[~df[g].map(str).isin(hid)]
        y_var_col, y_var_ranks = None, {}
        if self.merge_y_group.get() and gs and len(ycols) > 1 and ch in GROUP_CHARTS:
            var_col = "Biến Y"
            while var_col in df.columns:
                var_col = f"_{var_col}"
            val_col = "Giá trị"
            while val_col in df.columns or val_col == var_col:
                val_col = f"_{val_col}"
            keep_cols = list(dict.fromkeys(gs + ([opts["panelvar"]] if opts["panelvar"] else [])))
            y_var_ranks = {str(y): i for i, y in enumerate(ycols)}
            df = df[keep_cols + ycols].melt(
                id_vars=keep_cols, value_vars=ycols, var_name=var_col, value_name=val_col
            )
            gs = gs + [var_col]
            ycols = [val_col]
            y_var_col = var_col
        multi_y = bool(gs) and len(ycols) > 1 and ch not in ("pareto", "pie", "heatmap", "matrix")
        return dict(chart=ch, ycols=ycols, gs=gs, df=df, xcol=xs[0] if xs else None,
                    xcols=xs, pairs=pairs, multi_y=multi_y,
                    y_var_col=y_var_col, y_var_ranks=y_var_ranks, **opts)

    def _panels(self, c):
        df, mode, ch = c["df"], self.panel_mode.get(), c["chart"]
        ycols = c["ycols"]
        if ch == "matrix":
            return [dict(title="", df=df, ycols=ycols, xcol=None)]
        # 1) khung cơ sở: mỗi cặp (X, Y) hoặc mỗi biến Y một khung khi cần
        if ch in ("scatter", "hexbin"):
            if len(c["pairs"]) > 1:
                base = [(f"{y} vs {x}", [y], x) for x, y in c["pairs"]]
            else:
                x, y = c["pairs"][0]
                base = [("", [y], x)]
        elif ch in ("heatmap", "pareto", "pie"):
            if mode == PANEL_Y:
                self._note("Chia khung theo Y không dùng cho Heatmap / Pareto / Tròn")
            base = [("", ycols, c["xcol"])]
        elif mode == PANEL_Y or c["multi_y"]:
            if len(ycols) > 1:
                base = [(y, [y], c["xcol"]) for y in ycols]
                if c["multi_y"] and mode != PANEL_Y:
                    self._infos.append("nhiều biến Y + nhóm → tự chia khung theo Y")
            else:
                self._note("Chia khung theo Y cần chọn từ 2 biến Y trở lên")
                base = [("", ycols, c["xcol"])]
        else:
            base = [("", ycols, c["xcol"])]
        # 2) chia thêm theo biến chia khung
        pv = None
        if mode == PANEL_VAR:
            pv = c["panelvar"]
            if not pv:
                self._note("Chưa chọn biến chia khung")
        if not pv:
            return [dict(title=t, df=df, ycols=yc, xcol=xc) for t, yc, xc in base]
        sub = df.dropna(subset=[pv])
        ranks = self._ranks(pv, self.df[pv].dropna().unique())
        present = set(sub[pv].map(str).unique())
        levels = sorted((lv for lv in ranks if lv in present), key=ranks.get)
        panels = []
        for t, yc, xc in base:
            for lv in levels:
                part = sub[sub[pv].map(str) == lv]
                title = f"{pv} = {lv}" if not t else f"{t} | {pv} = {lv}"
                panels.append(dict(title=title, df=part, ycols=yc, xcol=xc))
        if len(panels) > 30:
            self._note("Chỉ vẽ 30 khung đầu tiên")
            panels = panels[:30]
        return panels or [dict(title=t, df=df, ycols=yc, xcol=xc) for t, yc, xc in base]

    def _group_setup(self, c):
        gs, df = c["gs"], c["df"]
        rank = {
            g: (c["y_var_ranks"] if g == c.get("y_var_col") else self._ranks(g, self.df[g].dropna().unique()))
            for g in gs
        }
        label_mode = len(gs) >= 2 and self.last_mode.get() == MODE_LABEL
        if not gs:
            x_cols, c_col = [], None
        elif label_mode or len(gs) == 1:
            x_cols, c_col = list(gs), None
        else:
            x_cols, c_col = gs[:-1], gs[-1]
        c_levels = ([None] if not c_col else
                    sorted(df[c_col].dropna().unique(), key=lambda v: rank[c_col][str(v)]))
        if c_col:
            color_keys = [str(v) for v in c_levels]
        elif gs:
            color_keys = [ALL_BOXES]
        else:
            color_keys = list(c["ycols"])
        return dict(rank=rank, label_mode=label_mode, x_cols=x_cols, c_col=c_col,
                    c_levels=c_levels, color_keys=color_keys)

    def _series_keys(self, c):
        """[(nhãn, khoá)] toàn cục cho màu/chú giải: theo cột Y (không nhóm) hoặc tổ hợp biến nhóm."""
        gs, df = c["gs"], c["df"]
        if not gs:
            return [(y, None) for y in c["ycols"]]
        rank = {
            g: (c["y_var_ranks"] if g == c.get("y_var_col") else self._ranks(g, self.df[g].dropna().unique()))
            for g in gs
        }
        combos = sorted(df[gs].dropna().drop_duplicates().itertuples(index=False, name=None),
                        key=lambda k: tuple(rank[g][str(v)] for g, v in zip(gs, k)))
        return [(" / ".join(map(str, k)), k) for k in combos]

    def _series_in_panel(self, c, panel, keys):
        out, gs, df = [], c["gs"], panel["df"]
        for label, key in keys:
            if key is None:
                if label in panel["ycols"]:
                    out.append(dict(label=label, y=label, df=df))
            else:
                mask = np.ones(len(df), dtype=bool)
                for g, v in zip(gs, key):
                    mask &= (df[g] == v).to_numpy()
                sub = df[mask]
                if len(sub):
                    out.append(dict(label=label, y=panel["ycols"][0], df=sub))
        return out

    def _make_axes(self, c, n):
        ch = c["chart"]
        try:
            req = max(0, int(self.panel_cols.get()))
        except (tk.TclError, ValueError):
            req = 0
        cols = max(1, min(req if req > 0 else math.ceil(math.sqrt(n)), n))
        rows = math.ceil(n / cols)
        mode = self.panel_share.get()
        auto_share = (self.panel_mode.get() == PANEL_VAR and not c.get("multi_y")
                      and len(c.get("pairs", [])) <= 1)
        share = auto_share if mode == SHARE_MODES[0] else mode == SHARE_MODES[1]
        sx = sy = False
        if share and n > 1 and ch not in ("pareto", "pie", "heatmap"):
            if ch in GROUP_CHARTS:
                sy, sx = self._val_vert(c), not self._val_vert(c)
            else:
                sx = sy = True
        axs = self.fig.subplots(rows, cols, squeeze=False, sharex=sx, sharey=sy)
        flat = list(axs.flat)
        for extra in flat[n:]:
            extra.remove()
        lay = []
        for i in range(n):
            lay.append(dict(idx=i, n=n, cols=cols, share_x=sx, share_y=sy,
                            is_bottom=(i + cols >= n), is_first=(i % cols == 0)))
        return flat[:n], lay

    def _render(self, ax, c, panel, ctx):
        ch = c["chart"]
        if ch in GROUP_CHARTS:
            return self._panel_groups(ax, c, panel, ctx["st"])
        if ch in ("hist", "kde", "ecdf", "qq"):
            return self._panel_dist(ax, c, panel, ctx["keys"])
        if ch == "scatter":
            return self._panel_scatter(ax, c, panel, ctx["keys"])
        if ch == "hexbin":
            return self._panel_hexbin(ax, c, panel)
        if ch == "line":
            return self._panel_line(ax, c, panel, ctx["keys"])
        if ch == "control":
            return self._panel_control(ax, c, panel)
        if ch == "pareto":
            return self._panel_pareto(ax, c, panel, ctx["keys"])
        if ch == "pie":
            return self._panel_pie(ax, c, panel, ctx["keys"])
        return self._panel_heatmap(ax, c, panel)

    # --------------------------------------------------- nhóm: boxplot, violin...
    def _build_boxes(self, c, panel, st):
        gs, ycols, df = c["gs"], panel["ycols"], panel["df"]
        boxes, ticks = [], []
        multi_n, x_label = 0, ""
        y_label = ycols[0] if len(ycols) == 1 else "Giá trị"

        def pick(sub, cols, vals):
            mask = np.ones(len(sub), dtype=bool)
            for col, v in zip(cols, vals):
                mask &= (sub[col] == v).to_numpy()
            return mask

        def finite_pair(ser):
            arr = pd.to_numeric(ser, errors="coerce").to_numpy(float)
            ok = np.isfinite(arr)
            return arr[ok], ser.index.to_numpy()[ok]

        if not gs:
            for i, y in enumerate(ycols, start=1):
                vals, rows = finite_pair(df[y].dropna())
                if len(vals):
                    boxes.append(dict(vals=vals, rows=rows, label=y, pos=i, ckey=y))
                    ticks.append((i, y))
            return boxes, ticks, multi_n, x_label, y_label
        y = ycols[0]
        y_label = y
        sub = df[[y] + gs].dropna()
        rank = st["rank"]
        if st["label_mode"]:
            n = len(gs)
            x_label = " / ".join(gs)
            combos = sorted(sub[gs].drop_duplicates().itertuples(index=False, name=None),
                            key=lambda k: tuple(rank[g][str(v)] for g, v in zip(gs, k)))
            pos, prev = 1.0, None
            for key in combos:
                if prev is not None:
                    lvl = next(i for i in range(n) if key[i] != prev[i])
                    pos += 1 + (0 if lvl == n - 1 else 0.6 / (lvl + 1))
                vals, rows = finite_pair(sub.loc[pick(sub, gs, key), y])
                if len(vals):
                    boxes.append(dict(vals=vals, rows=rows,
                                      label=" / ".join(map(str, key)), pos=pos,
                                      ckey=ALL_BOXES, key=key))
                prev = key
            ticks = [(b["pos"], str(b["key"][-1])) for b in boxes]
            multi_n = n
            return boxes, ticks, multi_n, x_label, y_label
        x_cols, c_col, c_levels = st["x_cols"], st["c_col"], st["c_levels"]
        x_label = " / ".join(x_cols)
        x_keys = sorted(sub[x_cols].drop_duplicates().itertuples(index=False, name=None),
                        key=lambda k: tuple(rank[g][str(v)] for g, v in zip(x_cols, k)))
        k = len(c_levels)
        stride = k + 1 if k > 1 else 1
        for i, xk in enumerate(x_keys):
            base = i * stride
            for j, cl in enumerate(c_levels):
                cols = x_cols + ([c_col] if c_col else [])
                vk = list(xk) + ([cl] if c_col else [])
                vals, rows = finite_pair(sub.loc[pick(sub, cols, vk), y])
                if len(vals):
                    boxes.append(dict(vals=vals, rows=rows,
                                      label=" / ".join(map(str, vk)), pos=base + j + 1,
                                      ckey=str(cl) if c_col else ALL_BOXES))
            ticks.append((base + (k + 1) / 2, "\n".join(map(str, xk))))
        return boxes, ticks, multi_n, x_label, y_label

    def _panel_groups(self, ax, c, panel, st):
        ch = c["chart"]
        cm = self._common()
        width, lw, ec, tick_fs = cm["width"], cm["lw"], cm["ec"], cm["tick_fs"]
        boxes, ticks, multi_n, x_label, y_label = self._build_boxes(c, panel, st)
        if not boxes:
            return dict(empty=True)
        vert = not self.var_horizontal.get()
        positions = [b["pos"] for b in boxes]
        allv = np.concatenate([b["vals"] for b in boxes])
        orient = dict(orientation="vertical" if vert else "horizontal") if MPL_NEW else dict(vert=vert)
        color_keys = st["color_keys"]
        rng = np.random.default_rng(0)

        def sc(pos, val):                 # (vị trí nhóm, giá trị) -> (x, y) màn hình
            return (pos, val) if vert else (val, pos)

        def sc1(pos, val):
            x, y = sc(pos, val)
            return [x], [y]

        def violin_bodies(v, pos, w):
            if len(v) > 2 and np.ptp(v) > 0:
                try:
                    return ax.violinplot([v], positions=[pos], widths=w, showextrema=False, **orient)["bodies"]
                except Exception:
                    return []
            return []

        if self.violin_on.get() and ch in ("box", "strip"):      # nền violin phía sau
            for b in boxes:
                for body in violin_bodies(b["vals"], b["pos"], width * 1.15):
                    body.set_facecolor(self._color_for(b["ckey"]))
                    body.set_edgecolor(ec)
                    body.set_alpha(0.25)
                    body.set_linewidth(0.8)

        if ch == "box":
            bp = ax.boxplot(
                [b["vals"] for b in boxes], positions=positions, widths=width,
                notch=self.var_notch.get(), showmeans=self.var_mean.get(),
                patch_artist=True, manage_ticks=False, **orient,
                boxprops=dict(edgecolor=ec, linewidth=lw),
                whiskerprops=dict(color=ec, linewidth=lw),
                capprops=dict(color=ec, linewidth=lw),
                medianprops=dict(color=ec, linewidth=lw + 0.5),
                meanprops=dict(marker=MARKERS[self.mean_shape.get()], markerfacecolor="white",
                               markeredgecolor=ec, markersize=7),
                flierprops=dict(marker=MARKERS[self.out_shape.get()], markerfacecolor=self.out_color,
                                markeredgecolor=self.out_color, markersize=int(self.out_size.get()),
                                linestyle="none"),
            )
            for patch, b in zip(bp["boxes"], boxes):
                patch.set_facecolor(self._color_for(b["ckey"]))
                h = self._hatch_for(b["ckey"], color_keys)
                if h:
                    patch.set_hatch(h)
        elif ch == "violin":
            for b in boxes:
                v, pos, col = b["vals"], b["pos"], self._color_for(b["ckey"])
                bodies = violin_bodies(v, pos, width)
                for body in bodies:
                    body.set_facecolor(col)
                    body.set_edgecolor(ec)
                    body.set_alpha(0.75)
                    body.set_linewidth(lw)
                    h = self._hatch_for(b["ckey"], color_keys)
                    if h:
                        body.set_hatch(h)
                q1, med, q3 = np.percentile(v, [25, 50, 75])
                if bodies and len(v) > 1:
                    iqr = q3 - q1
                    lo_w, hi_w = max(v.min(), q1 - 1.5 * iqr), min(v.max(), q3 + 1.5 * iqr)
                    ax.plot(*sc([pos, pos], [lo_w, hi_w]), color=ec, lw=lw, zorder=3)
                    ax.plot(*sc([pos, pos], [q1, q3]), color=ec, lw=lw * 3.5,
                            solid_capstyle="round", zorder=3)
                elif not bodies:
                    ax.scatter(*sc(np.full(len(v), pos), v), s=cm["pt"] ** 2, color=col, zorder=3)
                ax.plot(*sc1(pos, med), marker="o", mfc="white", mec=ec, ms=5, ls="none", zorder=4)
                if self.var_mean.get():
                    ax.plot(*sc1(pos, float(np.mean(v))), marker=MARKERS[self.mean_shape.get()],
                            mfc="white", mec=ec, ms=7, ls="none", zorder=4)
        elif ch == "strip":
            for b in boxes:
                v, pos, col = b["vals"], b["pos"], self._color_for(b["ckey"])
                jit = np.clip(rng.normal(pos, 0.12 * width, size=len(v)), pos - width / 2, pos + width / 2)
                b["xy"] = (jit, v)
                ax.scatter(*sc(jit, v), s=cm["pt"] ** 2, color=col, alpha=cm["alpha"],
                           edgecolors=darker(col), linewidths=0.5, zorder=3)
                med = float(np.median(v))
                ax.plot(*sc([pos - width * 0.4, pos + width * 0.4], [med, med]),
                        color=ec, lw=lw * 1.6, zorder=4)
                if self.var_mean.get():
                    ax.plot(*sc1(pos, float(np.mean(v))), marker=MARKERS[self.mean_shape.get()],
                            mfc="white", mec=ec, ms=8, ls="none", zorder=5)
        elif ch == "interval":
            mode = self.err_mode.get()
            for b in boxes:
                v, col = b["vals"], self._color_for(b["ckey"])
                m, e = float(np.mean(v)), err_value(b["vals"], mode)
                kw = dict(fmt="o", color=darker(col), ecolor=darker(col), elinewidth=1.8, capsize=5,
                          markersize=7, markerfacecolor=col, markeredgecolor=darker(col), zorder=4)
                if vert:
                    ax.errorbar([b["pos"]], [m], yerr=[e] if e else None, **kw)
                else:
                    ax.errorbar([m], [b["pos"]], xerr=[e] if e else None, **kw)
        elif ch == "bar":
            stat = self.bar_stat.get()
            fn, mode = BAR_STATS[stat], self.err_mode.get()
            heights = [float(fn(b["vals"])) for b in boxes]
            for b, h_ in zip(boxes, heights):
                b["bar_h"] = h_
            errs = [err_value(b["vals"], mode) if stat == "Trung bình" else 0.0 for b in boxes]
            colors = [self._color_for(b["ckey"]) for b in boxes]
            ekw = dict(ecolor=ec, capsize=4, elinewidth=lw)
            if vert:
                cont = ax.bar(positions, heights, width=width, color=colors, edgecolor=ec, linewidth=lw,
                              yerr=errs if any(errs) else None, error_kw=ekw, zorder=2)
            else:
                cont = ax.barh(positions, heights, height=width, color=colors, edgecolor=ec, linewidth=lw,
                               xerr=errs if any(errs) else None, error_kw=ekw, zorder=2)
            for patch, b in zip(cont.patches, boxes):
                h = self._hatch_for(b["ckey"], color_keys)
                if h:
                    patch.set_hatch(h)
            if self.bar_labels.get():
                ax.bar_label(cont, labels=[f"{h_:.{cm['dec']}f}" for h_ in heights],
                             padding=3, fontsize=max(tick_fs - 1, 6))

        if self.var_points.get() and ch in ("box", "violin", "bar", "interval"):
            for b in boxes:
                jit = rng.normal(b["pos"], 0.06 * width, size=len(b["vals"]))
                ax.scatter(*sc(jit, b["vals"]), s=10, alpha=0.5, color="navy", zorder=3)

        # --- Đường nối trung bình / median giữa các hộp
        cmode = self.connect_mode.get()
        if cmode != CONNECT_MODES[0]:
            series = {}
            for b in boxes:
                stat_v = np.mean(b["vals"]) if cmode == CONNECT_MODES[1] else np.median(b["vals"])
                series.setdefault(b["ckey"], []).append((b["pos"], float(stat_v)))
            for key, pts in series.items():
                if len(pts) < 2:
                    continue
                pts.sort()
                xs, vs = zip(*pts)
                ax.plot(*sc(xs, vs), "-o", color=darker(self._color_for(key)),
                        linewidth=1.8, markersize=4, zorder=4)

        # --- N dưới mỗi hộp
        if self.show_n.get():
            nfs = max(tick_fs - 2, 6)
            for b in boxes:
                txt = f"n={len(b['vals'])}"
                if vert:
                    ax.text(b["pos"], 0.012, txt, transform=ax.get_xaxis_transform(),
                            ha="center", va="bottom", fontsize=nfs, color="dimgray", zorder=5)
                else:
                    ax.text(0.99, b["pos"], txt, transform=ax.get_yaxis_transform(),
                            ha="right", va="center", fontsize=nfs, color="dimgray", zorder=5)

        # --- Nhãn ngoại lai bằng số dòng
        if self.label_rows.get() and ch == "box":
            nfs = max(tick_fs - 2, 6)
            for b in boxes:
                v, rows = b["vals"], b["rows"]
                stt = boxplot_stats(v)[0]
                m = (v < stt["whislo"]) | (v > stt["whishi"])
                for val, r in zip(v[m], rows[m]):
                    try:
                        txt = f"#{int(r) + 2}"
                    except (TypeError, ValueError):
                        txt = f"#{r}"
                    if vert:
                        ax.text(b["pos"] + 0.09, val, txt, ha="left", va="center",
                                fontsize=nfs, color=self.out_color, zorder=6)
                    else:
                        ax.text(val, b["pos"] + 0.1, txt, ha="center", va="bottom",
                                fontsize=nfs, color=self.out_color, zorder=6)

        # --- Nhãn giá trị thống kê
        any_labels = any(v.get() for v in self.stat_vars.values()) and ch != "bar"   # Bar đã có nhãn giá trị riêng
        if any_labels:
            self._span = float(allv.max() - allv.min()) or 1.0
            for b in boxes:
                self._annotate(ax, b["pos"], b["vals"], width / 2, vert)

        # --- Trục nhóm
        pad = 1.5 if any_labels else 0.9
        lo, hi = min(positions) - pad, max(positions) + pad
        tp = [t[0] for t in ticks]
        tl = [t[1] for t in ticks]
        if self.hide_xtick.get():
            tl = [""] * len(tl)
        if vert:
            ax.set_xlim(lo, hi)
            ax.set_xticks(tp, tl)
        else:
            ax.set_ylim(lo, hi)
            ax.set_yticks(tp, tl)

        # --- Điểm để chú thích bằng mũi tên
        rowpts, special, extremes = {}, [], []
        if self.annotations:
            for b in boxes:
                xs_, ys_ = b.get("xy") or (np.full(len(b["vals"]), b["pos"], float), b["vals"])
                px, py = sc(xs_, ys_)
                for r, x, y in zip(b["rows"], px, py):
                    rid = self._row_id(r)
                    if rid is not None:
                        rowpts[rid] = (x, y)
        if self.auto_outliers.get() and ch in ("box", "strip", "violin"):
            for b in boxes:
                v, rows = b["vals"], b["rows"]
                stt = boxplot_stats(v)[0]
                m = (v < stt["whislo"]) | (v > stt["whishi"])
                for val, r in zip(v[m], rows[m]):
                    rid = self._row_id(r)
                    x, y = sc(b["pos"], float(val))
                    lbl = f"#{rid + 2}" if rid is not None else f"#{r}"
                    special.append((rid, x, y, f"{lbl}\n{val:.4g}"))
        if self.auto_extremes.get():
            for b in boxes:
                v, rows = b["vals"], b["rows"]
                for name, i in (("Max", int(np.argmax(v))), ("Min", int(np.argmin(v)))):
                    x, y = sc(b["pos"], float(v[i]))
                    extremes.append((self._row_id(rows[i]), x, y, f"{name} {v[i]:.4g}"))

        # --- Tooltip khi di chuột
        tip = ax.annotate(
            "", xy=(0, 0), xytext=(12, 12), textcoords="offset points", fontsize=8, zorder=20,
            annotation_clip=False,
            bbox=dict(boxstyle="round,pad=0.4", fc="lightyellow", ec="gray", alpha=0.95))
        tip.set_visible(False)
        tip.set_in_layout(False)
        self._tips[ax] = tip
        hover_items = []
        for b in boxes:
            v = b["vals"]
            if "bar_h" in b:
                lo_h, hi_h = min(0.0, b["bar_h"]), max(0.0, b["bar_h"])
            else:
                lo_h, hi_h = float(v.min()), float(v.max())
            hover_items.append(dict(pos=b["pos"], label=b["label"], vals=v, lo=lo_h, hi=hi_h))
        self._hover[ax] = dict(vert=vert, half=width / 2, items=hover_items)

        return dict(vert_val=vert, val_label=y_label, oth_label=x_label, allv=allv, rot=True,
                    group=dict(boxes=boxes, multi_n=multi_n), rowpts=rowpts, special=special,
                    extremes=extremes, stats=[(b["label"], b["vals"]) for b in boxes])

    # ------------------------------------------- phân phối: hist, kde, ecdf, qq
    def _panel_dist(self, ax, c, panel, keys):
        ch = c["chart"]
        cm = self._common()
        ec, lw = cm["ec"], cm["lw"]
        series = []
        for s in self._series_in_panel(c, panel, keys):
            ser = pd.to_numeric(s["df"][s["y"]], errors="coerce").dropna()
            vals = ser.to_numpy(float)
            ok = np.isfinite(vals)
            if ok.any():
                series.append(dict(label=s["label"], vals=vals[ok], rows=ser.index.to_numpy()[ok]))
        if not series:
            return dict(empty=True)
        allv = np.concatenate([s["vals"] for s in series])
        y_name = series[0]["label"] if (len(series) == 1 and not c["gs"]) else panel["ycols"][0] if c["gs"] else "Giá trị"
        info = dict(allv=allv, stats=[(s["label"], s["vals"]) for s in series], val_label=y_name,
                    vert_val=ch == "qq", rot=False, rowpts={}, special=[], extremes=[])

        if ch == "hist":
            nb = int(self.bins.get())
            edges = np.histogram_bin_edges(allv, bins=nb if nb > 0 else "auto")
            stat = self.hist_stat.get()
            bw = float(edges[1] - edges[0])
            for s in series:
                v, col = s["vals"], self._color_for(s["label"])
                kw = {}
                if stat == HIST_STATS[1]:
                    kw["weights"] = np.full(len(v), 100.0 / len(v))
                elif stat == HIST_STATS[2]:
                    kw["density"] = True
                ax.hist(v, bins=edges, color=col, edgecolor=ec, linewidth=0.8 * lw,
                        alpha=0.55 if len(series) > 1 else 0.85, zorder=2, **kw)
                if self.hist_norm.get() and len(v) > 2 and np.std(v, ddof=1) > 0:
                    mu, sd = float(np.mean(v)), float(np.std(v, ddof=1))
                    xs = np.linspace(min(allv.min(), mu - 3.5 * sd), max(allv.max(), mu + 3.5 * sd), 240)
                    pdf = np.exp(-0.5 * ((xs - mu) / sd) ** 2) / (sd * math.sqrt(2 * math.pi))
                    scale = {HIST_STATS[0]: len(v) * bw, HIST_STATS[1]: 100 * bw, HIST_STATS[2]: 1.0}[stat]
                    ax.plot(xs, pdf * scale, color=darker(col), lw=2, zorder=4)
            info["oth_label"] = {HIST_STATS[0]: "Tần suất", HIST_STATS[1]: "Phần trăm (%)",
                                 HIST_STATS[2]: "Mật độ"}[stat]
        elif ch == "kde":
            for s in series:
                res = kde_curve(s["vals"])
                if res is None:
                    self._note(f"Không ước lượng được mật độ cho '{s['label']}' (dữ liệu quá ít hoặc không đổi)")
                    continue
                xs, dens = res
                col = self._color_for(s["label"])
                ax.plot(xs, dens, color=darker(col), lw=2, zorder=3)
                if self.kde_fill.get():
                    ax.fill_between(xs, dens, color=col, alpha=0.35, zorder=2)
            info["oth_label"] = "Mật độ"
        elif ch == "ecdf":
            for s in series:
                xs = np.sort(s["vals"])
                ys = np.arange(1, len(xs) + 1) / len(xs)
                ax.step(xs, ys, where="post", color=self._color_for(s["label"]), lw=2, zorder=3)
            ax.set_ylim(-0.02, 1.02)
            info["oth_label"] = "Tỷ lệ tích luỹ"
        else:   # qq
            nd = NormalDist()
            for s in series:
                v, rows = s["vals"], s["rows"]
                n = len(v)
                order = np.argsort(v, kind="stable")
                ys = v[order]
                z = np.array([nd.inv_cdf((i - 0.5) / n) for i in range(1, n + 1)])
                col = self._color_for(s["label"])
                ax.scatter(z, ys, s=cm["pt"] ** 2, color=col, alpha=cm["alpha"],
                           edgecolors=darker(col), linewidths=0.5, zorder=3)
                if n >= 3 and np.ptp(ys) > 0:
                    b1, b0 = np.polyfit(z, ys, 1)
                    r = float(np.corrcoef(z, ys)[0, 1])
                    ax.plot([z[0], z[-1]], [b0 + b1 * z[0], b0 + b1 * z[-1]], color=darker(col), lw=1.6, zorder=4)
                    ax.text(0.02, 0.98 - 0.07 * series.index(s), f"{s['label']}: r = {r:.4f}  (n={n})",
                            transform=ax.transAxes, va="top", fontsize=max(cm["tick_fs"] - 1, 6),
                            color=darker(col))
                    resid = ys - (b0 + b1 * z)
                    sdr = float(resid.std())
                    if sdr > 0:       # điểm lệch quá 3 độ lệch chuẩn so với đường chuẩn
                        for i in np.where(np.abs(resid) > 3 * sdr)[0][:5]:
                            rid = self._row_id(rows[order][i])
                            lbl = f"#{rid + 2}" if rid is not None else f"#{rows[order][i]}"
                            info["special"].append((rid, float(z[i]), float(ys[i]), f"{lbl}\n{ys[i]:.4g}"))
                if self.annotations:
                    for rr, x, y in zip(rows[order], z, ys):
                        rid = self._row_id(rr)
                        if rid is not None:
                            info["rowpts"][rid] = (float(x), float(y))
            info["oth_label"] = "Phân vị lý thuyết (z)"
        return info

    # -------------------------------------------------------- scatter / hexbin
    def _xvalues(self, ser):
        if pd.api.types.is_datetime64_any_dtype(ser):
            return ser.to_numpy(), "date"
        num = pd.to_numeric(ser, errors="coerce")
        if num.notna().sum() > 0 and num.notna().sum() >= 0.8 * ser.notna().sum():
            return num.to_numpy(float), "num"
        return None, "cat"

    def _panel_scatter(self, ax, c, panel, keys):
        cm = self._common()
        xcol, cv, sv = panel.get("xcol") or c["xcol"], c["colorvar"], c["sizevar"]
        full = c["df"]
        zr = sr = None
        if cv:
            z = pd.to_numeric(full[cv], errors="coerce")
            z = z[np.isfinite(z)]
            zr = (float(z.min()), float(z.max())) if len(z) else None
        if sv:
            q = pd.to_numeric(full[sv], errors="coerce")
            q = q[np.isfinite(q)]
            sr = (float(q.min()), float(q.max())) if len(q) else None
        cmap = get_cmap(self.cmap_name.get())
        series = self._series_in_panel(c, panel, keys)
        ys_all, stats, eqs = [], [], []
        rowpts, extremes = {}, []
        last_sc = None
        for k, s in enumerate(series):
            y, col = s["y"], self._color_for(s["label"])
            need = list(dict.fromkeys([xcol, y] + [v for v in (cv, sv) if v]))
            d = s["df"][need].dropna(subset=[xcol, y])
            xv, kind = self._xvalues(d[xcol])
            if kind == "cat":
                self._note("Biến X phải là số hoặc ngày")
                continue
            yv = pd.to_numeric(d[y], errors="coerce").to_numpy(float)
            ok = np.isfinite(yv)
            if kind == "num":
                ok &= np.isfinite(xv)
            else:
                ok &= pd.notna(xv)
            if cv and zr:
                zz_all = pd.to_numeric(d[cv], errors="coerce").to_numpy(float)
                ok &= np.isfinite(zz_all)
            d, xv, yv = d[ok], xv[ok], yv[ok]
            if not len(yv):
                continue
            base = cm["pt"] ** 2
            sizes = base
            if sv and sr and sr[1] > sr[0]:
                sz = pd.to_numeric(d[sv], errors="coerce").to_numpy(float)
                lo_s, hi_s = (cm["pt"] * 0.5) ** 2, (cm["pt"] * 2.5) ** 2
                sizes = lo_s + (hi_s - lo_s) * (sz - sr[0]) / (sr[1] - sr[0])
                sizes = np.where(np.isfinite(sizes), sizes, base)
            marker = SCATTER_MARKERS[k % len(SCATTER_MARKERS)] if (cv and len(series) > 1) else "o"
            kw = dict(s=sizes, alpha=cm["alpha"], linewidths=0.5, zorder=3, marker=marker)
            if cv and zr:
                zz = pd.to_numeric(d[cv], errors="coerce").to_numpy(float)
                last_sc = ax.scatter(xv, yv, c=zz, cmap=cmap, vmin=zr[0], vmax=zr[1],
                                     edgecolors=cm["ec"], **kw)
            else:
                ax.scatter(xv, yv, color=col, edgecolors=darker(col), **kw)
            ys_all.append(yv)
            stats.append((s["label"], yv))
            rows = d.index.to_numpy()
            if self.annotations:
                for r, x, yy in zip(rows, xv, yv):
                    rid = self._row_id(r)
                    if rid is not None:
                        rowpts[rid] = (x, float(yy))
            if self.auto_extremes.get():
                for name, i in (("Max", int(np.argmax(yv))), ("Min", int(np.argmin(yv)))):
                    extremes.append((self._row_id(rows[i]), xv[i], float(yv[i]), f"{name} {yv[i]:.4g}"))
            n = len(xv)
            if self.reg_line.get() and kind == "num" and n >= 3 and np.ptp(xv) > 0:
                b1, b0 = np.polyfit(xv, yv, 1)
                xs = np.linspace(xv.min(), xv.max(), 100)
                fit = b0 + b1 * xs
                ax.plot(xs, fit, color=darker(col), lw=2, zorder=4)
                resid = yv - (b0 + b1 * xv)
                ss_res = float((resid ** 2).sum())
                ss_tot = float(((yv - yv.mean()) ** 2).sum())
                r2 = 1 - ss_res / ss_tot if ss_tot > 0 else float("nan")
                if self.reg_ci.get() and n > 2:
                    s_e = math.sqrt(ss_res / (n - 2))
                    sxx = float(((xv - xv.mean()) ** 2).sum())
                    se = s_e * np.sqrt(1.0 / n + (xs - xv.mean()) ** 2 / sxx)
                    tc = t_ppf(0.975, n - 2)
                    ax.fill_between(xs, fit - tc * se, fit + tc * se, color=col, alpha=0.15, zorder=1)
                sign = "+" if b1 >= 0 else "−"
                eqs.append((col, f"{s['label']}:  y = {b0:.4g} {sign} {abs(b1):.4g}·x    R² = {r2:.3f}"))
        if not ys_all:
            return dict(empty=True)
        if self.reg_eq.get():
            for i, (col, txt) in enumerate(eqs):
                ax.text(0.02, 0.98 - 0.075 * i, txt, transform=ax.transAxes, va="top",
                        fontsize=max(cm["tick_fs"] - 1, 6), color=darker(col), zorder=6,
                        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.75))
        if last_sc is not None:
            cb = self.fig.colorbar(last_sc, ax=ax, fraction=0.05, pad=0.02)
            cb.set_label(cv, fontsize=cm["axis_fs"])
            cb.ax.tick_params(labelsize=cm["tick_fs"])
        allv = np.concatenate(ys_all)
        y_name = panel["ycols"][0] if (c["gs"] or len(panel["ycols"]) == 1) else "Giá trị"
        return dict(vert_val=True, val_label=y_name, oth_label=xcol, allv=allv, rot=True,
                    oth_numeric=True, stats=stats, rowpts=rowpts, special=[], extremes=extremes)

    def _panel_hexbin(self, ax, c, panel):
        cm = self._common()
        xcol, y = panel.get("xcol") or c["xcol"], panel["ycols"][0]
        d = panel["df"][[xcol, y]].dropna()
        xv, kind = self._xvalues(d[xcol])
        if kind != "num":
            self._note("Hexbin cần biến X dạng số")
            return dict(empty=True)
        yv = pd.to_numeric(d[y], errors="coerce").to_numpy(float)
        ok = np.isfinite(yv) & np.isfinite(xv)
        d, xv, yv = d[ok], xv[ok], yv[ok]
        if len(yv) < 3:
            return dict(empty=True)
        if c["gs"]:
            self._note("Hexbin bỏ qua biến nhóm")
        nb = int(self.bins.get())
        hb = ax.hexbin(xv, yv, gridsize=nb if nb >= 5 else 25, cmap=get_cmap(self.cmap_name.get()),
                       mincnt=1, linewidths=0.2)
        cb = self.fig.colorbar(hb, ax=ax, fraction=0.05, pad=0.02)
        cb.set_label("Số điểm", fontsize=cm["axis_fs"])
        cb.ax.tick_params(labelsize=cm["tick_fs"])
        rowpts = ({int(r): (float(x), float(v)) for r, x, v in zip(d.index, xv, yv)}
                  if self.annotations else {})
        return dict(vert_val=True, val_label=y, oth_label=xcol, allv=yv, rot=True, oth_numeric=True,
                    stats=[(y, yv)], rowpts=rowpts, special=[], extremes=[])

    # ---------------------------------------------------------------- đường
    def _panel_line(self, ax, c, panel, keys):
        xcol = c["xcol"]
        series = self._series_in_panel(c, panel, keys)
        ys_all, stats, rowpts, extremes = [], [], {}, []
        cat_labels, kinds = None, set()
        win = int(self.line_smooth.get())
        for s in series:
            y, col = s["y"], self._color_for(s["label"])
            cols = list(dict.fromkeys(([xcol] if xcol else []) + [y]))
            d = s["df"][cols].dropna()
            yv_arr = pd.to_numeric(d[y], errors="coerce").to_numpy(float)
            ok = np.isfinite(yv_arr)
            d, yv = d[ok], yv_arr[ok]
            if not len(yv):
                continue
            rows = d.index.to_numpy()
            if xcol:
                xv, kind = self._xvalues(d[xcol])
                if kind == "cat":
                    codes, uniques = pd.factorize(d[xcol])
                    xv, cat_labels = codes.astype(float), list(uniques)
                else:
                    xok = np.isfinite(xv) if kind == "num" else pd.notna(xv)
                    xv, yv, rows = xv[xok], yv[xok], rows[xok]
                    if not len(yv):
                        continue
                    order = np.argsort(xv, kind="stable")
                    xv, yv, rows = xv[order], yv[order], rows[order]
            else:
                xv, kind = np.arange(1, len(yv) + 1), "num"
            kinds.add(kind)
            ax.plot(xv, yv, color=col, lw=1.5, marker="o" if self.line_markers.get() else None,
                    ms=4, alpha=0.45 if win > 1 else 1.0, zorder=3)
            if win > 1:
                sm = pd.Series(yv).rolling(win, center=True, min_periods=1).mean().to_numpy()
                ax.plot(xv, sm, color=darker(col), lw=2.8, zorder=4)
            ys_all.append(yv)
            stats.append((s["label"], yv))
            if self.annotations:
                for r, x, yy in zip(rows, xv, yv):
                    rid = self._row_id(r)
                    if rid is not None:
                        rowpts[rid] = (x, float(yy))
            if self.auto_extremes.get():
                for name, i in (("Max", int(np.argmax(yv))), ("Min", int(np.argmin(yv)))):
                    extremes.append((self._row_id(rows[i]), xv[i], float(yv[i]), f"{name} {yv[i]:.4g}"))
        if not ys_all:
            return dict(empty=True)
        if cat_labels:
            idx = np.unique(np.linspace(0, len(cat_labels) - 1, min(len(cat_labels), 25)).astype(int))
            ax.set_xticks(idx, [str(cat_labels[i]) for i in idx])
        y_name = panel["ycols"][0] if (c["gs"] or len(panel["ycols"]) == 1) else "Giá trị"
        return dict(vert_val=True, val_label=y_name, oth_label=xcol or "Số thứ tự",
                    allv=np.concatenate(ys_all), rot=True, oth_numeric=(kinds == {"num"}),
                    stats=stats, rowpts=rowpts, special=[], extremes=extremes)

    # ------------------------------------------------------- control chart (I)
    def _panel_control(self, ax, c, panel):
        cm = self._common()
        xcol, y = panel.get("xcol") or c["xcol"], panel["ycols"][0]
        cols = list(dict.fromkeys(([xcol] if xcol else []) + [y]))
        d = panel["df"][cols].dropna(subset=[y])
        yv = pd.to_numeric(d[y], errors="coerce").to_numpy(float)
        ok = np.isfinite(yv)
        d = d[ok]
        v = yv[ok]
        rows = d.index.to_numpy()
        if xcol:
            xv, kind = self._xvalues(d[xcol])
            if kind != "cat":
                order = np.argsort(xv, kind="stable")
                v, rows = v[order], rows[order]
                d = d.iloc[order]
        n = len(v)
        if n < 3:
            self._note("Control chart cần ít nhất 3 quan sát")
            return dict(empty=True)
        x = np.arange(1, n + 1)
        cl = float(v.mean())
        mrbar = float(np.abs(np.diff(v)).mean())
        sig = mrbar / 1.128
        ucl, lcl = cl + 3 * sig, cl - 3 * sig
        if sig > 0 and self.ctrl_zones.get():
            for lo_z, hi_z, colr in ((cl + 2 * sig, ucl, "#f8cbad"), (cl + sig, cl + 2 * sig, "#fff2cc"),
                                     (cl - sig, cl + sig, "#e2f0d9"), (cl - 2 * sig, cl - sig, "#fff2cc"),
                                     (lcl, cl - 2 * sig, "#f8cbad")):
                ax.axhspan(lo_z, hi_z, color=colr, alpha=0.55, zorder=0.5, linewidth=0)
        ax.axhline(cl, color="#2e7d32", lw=1.5, zorder=2)
        for lvl in (ucl, lcl):
            ax.axhline(lvl, color="#c62828", lw=1.5, ls="--", zorder=2)
        fs = max(cm["tick_fs"] - 1, 6)
        for lvl, name, colr in ((ucl, "UCL", "#c62828"), (cl, "CL", "#2e7d32"), (lcl, "LCL", "#c62828")):
            ax.text(1.005, lvl, f"{name}={lvl:.4g}", transform=ax.get_yaxis_transform(),
                    va="center", ha="left", fontsize=fs, color=colr, clip_on=False)
        ax.plot(x, v, "-o", color="#1f4e79", lw=1.2, ms=4, zorder=3)
        out = (v > ucl) | (v < lcl)
        if out.any():
            ax.scatter(x[out], v[out], s=55, color="#e31a1c", zorder=5, label="Vi phạm")
        side = np.sign(v - cl)
        run_pts = np.zeros(n, dtype=bool)
        start = 0
        for i in range(1, n + 1):
            if i == n or side[i] != side[start]:
                if side[start] != 0 and i - start >= 9:
                    run_pts[start + 8:i] = True
                start = i
        run_pts &= ~out
        if run_pts.any():
            ax.scatter(x[run_pts], v[run_pts], s=50, marker="D", color="#fb8c00", zorder=5)
        special = []
        for i in np.where(out)[0]:
            rid = self._row_id(rows[i])
            lbl = f"#{rid + 2}" if rid is not None else f"#{rows[i]}"
            special.append((rid, float(x[i]), float(v[i]), f"{lbl}\n{v[i]:.4g}"))
        parts = []
        if out.any():
            parts.append(f"{int(out.sum())} điểm vượt giới hạn")
        if run_pts.any():
            parts.append(f"{int(run_pts.sum())} điểm thuộc chuỗi ≥ 9 cùng phía")
        if parts:
            self._infos.append("Control chart: " + ", ".join(parts))
        rowpts = {}
        if self.annotations:
            for r, a, b in zip(rows, x, v):
                rid = self._row_id(r)
                if rid is not None:
                    rowpts[rid] = (float(a), float(b))
        extremes = []
        if self.auto_extremes.get():
            for name, i in (("Max", int(np.argmax(v))), ("Min", int(np.argmin(v)))):
                extremes.append((self._row_id(rows[i]), float(x[i]), float(v[i]), f"{name} {v[i]:.4g}"))
        if xcol and len(d) == n:
            idx = np.unique(np.linspace(0, n - 1, min(n, 20)).astype(int))
            ax.set_xticks(idx + 1, [str(d[xcol].iloc[i]) for i in idx])
        return dict(vert_val=True, val_label=y, oth_label=xcol or "Quan sát", allv=v, rot=True,
                    oth_numeric=not xcol, stats=[(y, v)], rowpts=rowpts, special=special,
                    extremes=extremes, refs=False)

    # ------------------------------------------------------------ pareto / tròn
    def _category_table(self, c, panel):
        gs = c["gs"]
        df = panel["df"].dropna(subset=gs)
        labels = df[gs[0]].astype(str) if len(gs) == 1 else df[gs].astype(str).agg(" / ".join, axis=1)
        ycol = c["ycols"][0] if c["ycols"] else None
        if ycol:
            tab = pd.to_numeric(df[ycol], errors="coerce").groupby(labels).sum()
        else:
            tab = labels.groupby(labels).size()
        return tab[tab > 0], ycol

    def _panel_pareto(self, ax, c, panel, keys):
        cm = self._common()
        tab, ycol = self._category_table(c, panel)
        if tab.empty:
            return dict(empty=True)
        tab = tab.sort_values(ascending=False)
        top = int(self.pareto_top.get())
        if top > 0 and len(tab) > top:
            others = tab.iloc[top:].sum()
            tab = tab.iloc[:top]
            tab["Khác"] = others
        total = float(tab.sum())
        cum = tab.cumsum() / total * 100
        x = np.arange(len(tab))
        col = self._color_for(keys[0][0]) if keys else "#9ecae1"
        bars = ax.bar(x, tab.values, width=min(0.9, cm["width"] + 0.15), color=col,
                      edgecolor=cm["ec"], linewidth=cm["lw"], zorder=2)
        h = self._hatch_for(keys[0][0], [k for k, _ in keys]) if keys else None
        if h:
            for p_ in bars.patches:
                p_.set_hatch(h)
        fmt = "{:.0f}" if float(tab.values.max()).is_integer() and not ycol else f"{{:.{cm['dec']}f}}"
        ax.bar_label(bars, labels=[fmt.format(v) for v in tab.values], padding=2,
                     fontsize=max(cm["tick_fs"] - 1, 6))
        ax.set_xticks(x, [str(i) for i in tab.index])
        ax.set_ylim(0, total * 1.05)
        ax2 = ax.twinx()
        ax2.plot(x, cum.values, "-o", color="#c62828", lw=2, ms=4, zorder=4)
        ax2.set_ylim(0, 105)
        ax2.yaxis.set_major_formatter(PercentFormatter())
        ax2.axhline(80, color="gray", ls="--", lw=1)
        ax2.tick_params(labelsize=cm["tick_fs"])
        ax2.grid(False)
        ax2.spines["top"].set_visible(not self.hide_spines.get())
        for xi, cv_ in zip(x, cum.values):
            ax2.text(xi, min(cv_ + 3, 103), f"{cv_:.0f}%", ha="center", fontsize=max(cm["tick_fs"] - 2, 6),
                     color="#c62828")
        extremes = []
        if self.auto_extremes.get():
            extremes.append((None, 0.0, float(tab.iloc[0]),
                             f"{tab.index[0]}: {tab.iloc[0] / total * 100:.0f}% tổng"))
        vlabel = "Số lượng" if not ycol else f"Tổng {ycol}"
        return dict(vert_val=True, val_label=vlabel, oth_label=" / ".join(c["gs"]), allv=tab.values.astype(float),
                    rot=True, refs=False, stats=[], rowpts={}, special=[], extremes=extremes)

    def _panel_pie(self, ax, c, panel, keys):
        cm = self._common()
        tab, ycol = self._category_table(c, panel)
        if tab.empty:
            return dict(empty=True)
        tab = tab.sort_values(ascending=False)
        colors = [self._color_for(lab) for lab in tab.index]
        wedge = dict(edgecolor=cm["ec"], linewidth=cm["lw"])
        if self.pie_donut.get():
            wedge["width"] = 0.45
        ax.pie(tab.values, labels=[str(i) for i in tab.index], colors=colors, startangle=90,
               counterclock=False, autopct=lambda p: f"{p:.1f}%", wedgeprops=wedge,
               textprops=dict(fontsize=cm["tick_fs"]), pctdistance=0.78 if self.pie_donut.get() else 0.6)
        ax.set_aspect("equal")
        if self.pie_donut.get():
            ax.text(0, 0, f"{tab.sum():.4g}", ha="center", va="center", fontsize=cm["axis_fs"] + 2,
                    fontweight="bold")
        return dict(plain=True, vert_val=True, stats=[], rowpts={}, special=[], extremes=[])

    # --------------------------------------------------------------- heatmap
    def _panel_heatmap(self, ax, c, panel):
        cm = self._common()
        cols = panel["ycols"]
        corr = panel["df"][cols].apply(pd.to_numeric, errors="coerce").corr()
        n = len(cols)
        im = ax.imshow(corr.values, cmap=get_cmap("coolwarm"), vmin=-1, vmax=1)
        ax.set_xticks(range(n), cols, rotation=45, ha="right")
        ax.set_yticks(range(n), cols)
        for i in range(n):
            for j in range(n):
                val = corr.values[i, j]
                if np.isfinite(val):
                    ax.text(j, i, f"{val:.2f}", ha="center", va="center", fontsize=cm["tick_fs"],
                            color="white" if abs(val) > 0.6 else "black")
        cb = self.fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
        cb.set_label("Hệ số tương quan Pearson", fontsize=cm["axis_fs"])
        cb.ax.tick_params(labelsize=cm["tick_fs"])
        ax.grid(False)
        stats = [(col, pd.to_numeric(panel["df"][col], errors="coerce").dropna().to_numpy(float))
                 for col in cols]
        return dict(plain=True, vert_val=True, stats=stats, rowpts={}, special=[], extremes=[])

    # ---------------------------------------------------------- ma trận scatter
    def _draw_matrix(self, c):
        cm = self._common()
        ec = cm["ec"]
        gs, df = c["gs"], c["df"]
        cols = c["ycols"][:6]
        if len(c["ycols"]) > 6:
            self._note("Ma trận chỉ vẽ 6 biến Y đầu tiên")
        n = len(cols)
        if gs:
            series = []
            for lab, key in self._series_keys(c):
                mask = np.ones(len(df), dtype=bool)
                for g, v in zip(gs, key):
                    mask &= (df[g] == v).to_numpy()
                series.append((lab, df[mask]))
        else:
            series = [(ALL_BOXES, df)]
        self._refresh_color_panel([lab for lab, _ in series])
        axs = self.fig.subplots(n, n, squeeze=False)
        gm = self.grid_mode.get()
        for i in range(n):
            col_vals = pd.to_numeric(df[cols[i]], errors="coerce").to_numpy(float)
            col_vals = col_vals[np.isfinite(col_vals)]
            edges = np.histogram_bin_edges(col_vals if len(col_vals) else np.array([0.0, 1.0]), bins="auto")
            for j in range(n):
                ax = axs[i][j]
                for lab, sub in series:
                    col = self._color_for(lab)
                    if i == j:
                        v = pd.to_numeric(sub[cols[i]], errors="coerce").to_numpy(float)
                        v = v[np.isfinite(v)]
                        if len(v):
                            ax.hist(v, bins=edges, color=col, edgecolor=ec, linewidth=0.6, alpha=0.6)
                    else:
                        d = sub[[cols[j], cols[i]]].apply(pd.to_numeric, errors="coerce").dropna()
                        if not len(d):
                            continue
                        ax.scatter(d[cols[j]], d[cols[i]], s=max(cm["pt"] ** 2 / 2, 6), color=col,
                                   alpha=cm["alpha"], edgecolors="none", zorder=3)
                        if self.reg_line.get() and len(d) >= 3 and np.ptp(d[cols[j]]) > 0:
                            b1, b0 = np.polyfit(d[cols[j]], d[cols[i]], 1)
                            xs = np.array([d[cols[j]].min(), d[cols[j]].max()])
                            ax.plot(xs, b0 + b1 * xs, color=darker(col), lw=1.4, zorder=4)
                ax.tick_params(labelsize=max(cm["tick_fs"] - 1, 6))
                ax.tick_params(axis="x", labelbottom=(i == n - 1))
                ax.tick_params(axis="y", labelleft=(j == 0))
                if i == n - 1:
                    ax.set_xlabel(cols[j], fontsize=cm["axis_fs"])
                if j == 0:
                    ax.set_ylabel(cols[i], fontsize=cm["axis_fs"])
                ax.set_axisbelow(True)
                ax.grid(gm != "Không", linestyle="--", alpha=0.4)
                ax.spines[["top", "right"]].set_visible(not self.hide_spines.get())
        if len(series) > 1 and not self.hide_legend.get():
            handles = [Patch(facecolor=self._color_for(lab), edgecolor=ec, label=lab) for lab, _ in series]
            axs[0][n - 1].legend(handles=handles, title=" / ".join(gs), loc="best",
                                 fontsize=max(cm["tick_fs"] - 1, 6))
        if not self.hide_title.get():
            self.fig.suptitle(self.ent_title.get().strip() or self._default_title(c),
                              fontsize=int(self.title_fs.get()))
        stats = [(col, pd.to_numeric(df[col], errors="coerce").dropna().to_numpy(float)) for col in cols]
        return list(axs.flat), stats

    # ------------------------------------------------------ hoàn thiện từng khung
    def _finish_panel(self, ax, c, panel, info, lay):
        cm = self._common()
        tick_fs, axis_fs = cm["tick_fs"], cm["axis_fs"]
        ax.tick_params(axis="both", labelsize=tick_fs)
        if info.get("plain"):
            ax.set_axisbelow(True)
            return
        vv = info["vert_val"]
        allv = info.get("allv")
        if allv is not None and len(allv) and info.get("refs", True):
            self._draw_refs(ax, vv, allv, tick_fs)
        self._apply_value_axis(ax, vv, allv)
        if info.get("oth_numeric"):
            lo, hi = self._num(self.xmin), self._num(self.xmax)
            for label, var in (("Min", self.xmin), ("Max", self.xmax)):
                if str(var.get()).strip() and self._num(var) is None:
                    self._note(f"Trục X: {label} không phải là số")
            if lo is not None and hi is not None and lo >= hi:
                self._note("Trục X: Min phải nhỏ hơn Max (đã bỏ qua)")
            elif lo is not None or hi is not None:
                (ax.set_xlim if vv else ax.set_ylim)(lo, hi)

        # hiện/ẩn số trên trục (tôn trọng việc dùng chung trục giữa các khung)
        show_val, show_oth = not self.hide_valtick.get(), not self.hide_xtick.get()
        sx, sy = lay["share_x"], lay["share_y"]
        lab_left = (show_val if vv else show_oth) and (not sy or lay["is_first"])
        lab_bottom = (show_oth if vv else show_val) and (not sx or lay["is_bottom"])
        ax.tick_params(axis="y", labelleft=lab_left)
        ax.tick_params(axis="x", labelbottom=lab_bottom)
        rot = int(self.xrot.get()) if info.get("rot") else 0
        ax.tick_params(axis="x", labelrotation=rot if vv else 0)
        ax.tick_params(axis="y", labelrotation=0 if vv else rot)
        if vv and 0 < rot < 90:
            for lab in ax.get_xticklabels():
                lab.set_ha("right")
                lab.set_rotation_mode("anchor")

        beyond = 0.0
        g = info.get("group")
        if g and g["multi_n"] >= 2 and not self.hide_xtick.get():
            beyond = self._draw_group_levels(ax, g["boxes"], g["multi_n"], vv, tick_fs, rot)

        val_text = self.ytitle.get().strip() or info.get("val_label", "")
        oth_text = self.xtitle.get().strip() or info.get("oth_label", "")
        if self.hide_ytitle.get():
            val_text = ""
        if self.hide_xtitle.get():
            oth_text = ""
        xl, yl = (oth_text, val_text) if vv else (val_text, oth_text)
        show_xl = not sx or lay["is_bottom"]
        show_yl = not sy or lay["is_first"]
        pad_pts = 4 + beyond
        ax.set_xlabel(xl if show_xl else "", fontsize=axis_fs, labelpad=pad_pts if vv else 4)
        ax.set_ylabel(yl if show_yl else "", fontsize=axis_fs, labelpad=4 if vv else pad_pts)

        gm = self.grid_mode.get()
        ax.set_axisbelow(True)
        if gm == "Không":
            ax.grid(False)
        elif gm == "Trục giá trị":
            ax.grid(False)
            ax.grid(True, axis="y" if vv else "x", linestyle="--", alpha=0.5)
        else:
            ax.grid(True, linestyle="--", alpha=0.5)
        ax.spines[["top", "right"]].set_visible(not self.hide_spines.get())

    def _apply_value_axis(self, ax, vv, allv):
        log = self.yscale.get() == "Logarit"
        if log:
            (ax.set_yscale if vv else ax.set_xscale)("log")
        vmin, vmax = self._num(self.ymin), self._num(self.ymax)
        for label, var in (("Min", self.ymin), ("Max", self.ymax), ("Bước chia", self.ystep)):
            if str(var.get()).strip() and self._num(var) is None:
                self._note(f"{label} không phải là số")
        if log:
            vmin = vmin if (vmin is not None and vmin > 0) else None
            vmax = vmax if (vmax is not None and vmax > 0) else None
            if allv is not None and len(allv) and (np.asarray(allv) <= 0).any():
                self._note("thang logarit không hiển thị được giá trị ≤ 0")
        if vmin is not None and vmax is not None and vmin >= vmax:
            self._note("Min phải nhỏ hơn Max (đã bỏ qua)")
            vmin = vmax = None
        if vmin is not None or vmax is not None:
            (ax.set_ylim if vv else ax.set_xlim)(vmin, vmax)
        axis = ax.yaxis if vv else ax.xaxis
        step = self._num(self.ystep)
        if step and step > 0 and not log:
            axis.set_major_locator(MultipleLocator(step))
        if self.ydec.get() != "Tự động":
            axis.set_major_formatter(FormatStrFormatter(f"%.{int(self.ydec.get())}f"))
        if self.minor_ticks.get() and not log:
            axis.set_minor_locator(AutoMinorLocator())
            ax.tick_params(axis="y" if vv else "x", which="minor", length=3)

    def _draw_refs(self, ax, vv, allv, tick_fs):
        """Đường kẻ / vùng tô tham chiếu trên trục giá trị."""
        for d in self.ref_lines:
            v = self._ref_value(d["value"], allv)
            if v is None:
                continue
            v2 = self._ref_value(d["value2"], allv) if str(d.get("value2", "")).strip() else None
            ls = LINE_STYLES.get(d["style"], "--")
            right = d["side"] == "Bên phải"
            band = v2 is not None
            if band:
                lo_b, hi_b = min(v, v2), max(v, v2)
                span_kw = dict(facecolor=to_rgba(d["color"], d.get("alpha", 0.2)),
                               edgecolor=d["color"], linewidth=d["width"], linestyle=ls, zorder=0.9)
                (ax.axhspan if vv else ax.axvspan)(lo_b, hi_b, **span_kw)
                lv = (lo_b + hi_b) / 2
            else:
                kw = dict(color=d["color"], linestyle=ls, linewidth=d["width"], zorder=2.5)
                (ax.axhline if vv else ax.axvline)(v, **kw)
                lv = v
            if d["label"]:
                box_kw = dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.7)
                if vv:
                    ax.text(0.995 if right else 0.005, lv, d["label"], transform=ax.get_yaxis_transform(),
                            ha="right" if right else "left", va="center" if band else "bottom",
                            color=d["color"], fontsize=tick_fs, zorder=6, bbox=box_kw)
                else:
                    ax.text(lv, 0.99 if right else 0.01, d["label"], transform=ax.get_xaxis_transform(),
                            ha="center" if band else "left", va="top" if right else "bottom",
                            color=d["color"], fontsize=tick_fs, zorder=6, bbox=box_kw)

    # ----------------------------------------------- chú giải, tiêu đề, mũi tên
    def _legend_info(self, c, ctx):
        ch = c["chart"]
        if ch in GROUP_CHARTS:
            st = ctx["st"]
            if not st["c_col"]:
                return None
            return st["c_col"], [(k, self._color_for(k), self._hatch_for(k, st["color_keys"]))
                                 for k in st["color_keys"]]
        if ch in ("hist", "kde", "ecdf", "qq", "scatter", "line"):
            keys = ctx["keys"]
            if len(keys) < 2 or (ch == "scatter" and (c["colorvar"] or (not c["gs"] and len(c["pairs"]) > 1))):
                return None
            return (" / ".join(c["gs"]) if c["gs"] else "Biến"), \
                [(lab, self._color_for(lab), None) for lab, _ in keys]
        return None

    def _draw_legend(self, axes, legend, lay):
        if not legend or self.hide_legend.get():
            return
        title, entries = legend
        handles = [Patch(facecolor=col, edgecolor=self.edge_color, hatch=h, label=lab)
                   for lab, col, h in entries]
        loc = LEG_LOCS[self.legend_loc.get()]
        if loc == "outside":
            ax = axes[min(len(axes) - 1, lay[0]["cols"] - 1)]
            ax.legend(handles=handles, title=title, loc="center left", bbox_to_anchor=(1.01, 0.5))
        else:
            axes[0].legend(handles=handles, title=title, loc=loc)

    def _default_title(self, c):
        ch, gs, ys = c["chart"], c["gs"], c["ycols"]
        y = ys[0] if len(ys) == 1 else ", ".join(ys[:3]) + ("…" if len(ys) > 3 else "")
        by = (" by " + " and ".join(gs)) if gs else ""
        cat = " / ".join(gs)
        pt = ""
        if ch in ("scatter", "hexbin") and c["pairs"]:
            pt = ", ".join(f"{b} vs {a}" for a, b in c["pairs"][:3]) + ("…" if len(c["pairs"]) > 3 else "")
        return {
            "box": f"Boxplot of {y}{by}", "violin": f"Violin plot of {y}{by}",
            "strip": f"Individual value plot of {y}{by}", "interval": f"Interval plot of {y}{by}",
            "bar": f"Chart of {self.bar_stat.get()} of {y}{by}", "hist": f"Histogram of {y}{by}",
            "kde": f"Density of {y}{by}", "ecdf": f"ECDF of {y}{by}",
            "qq": f"Probability plot of {y}{by}", "scatter": f"Scatterplot of {pt}{by}",
            "hexbin": f"Hexbin of {pt}", "line": f"Time series plot of {y}{by}",
            "control": f"I-Chart of {y}", "pareto": f"Pareto chart of {cat}",
            "pie": f"Pie chart of {cat}", "heatmap": "Correlation matrix",
            "matrix": f"Matrix plot of {y}",
        }[ch]

    def _set_titles(self, c, panels, axes):
        main = self.ent_title.get().strip() or self._default_title(c)
        tfs = int(self.title_fs.get())
        if len(axes) == 1:
            if not self.hide_title.get():
                axes[0].set_title(main, fontsize=tfs)
            return
        for ax, panel in zip(axes, panels):
            ax.set_title(panel["title"], fontsize=max(tfs - 3, 7))
        if not self.hide_title.get():
            self.fig.suptitle(main, fontsize=tfs)

    def _draw_annotations(self, results):
        """Mũi tên chú thích: thủ công (theo dòng / toạ độ) và tự động (ngoại lai, max/min)."""
        fs = int(self.annot_fs.get())

        def fmt(v):
            try:
                return f"{float(v):.4g}"
            except (TypeError, ValueError):
                return str(v)

        def place(ax, xy, text, offset, style, color, size):
            arrow, conn = ARROW_STYLES.get(style, ARROW_STYLES["Mũi tên thẳng"])
            ax.annotate(text, xy=xy, xytext=offset, textcoords="offset points", fontsize=size,
                        color=color, zorder=15, annotation_clip=False,
                        arrowprops=dict(arrowstyle=arrow, connectionstyle=conn, color=color,
                                        lw=1.3, shrinkA=2, shrinkB=5),
                        bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=color, alpha=0.92))

        for ax, info in results:
            rp = info.get("rowpts") or {}
            for a in self.annotations:
                off = (float(a.get("dx", 40)), float(a.get("dy", 40)))
                if a["kind"] == ANNOT_KINDS[0]:
                    try:
                        row = int(float(a["target"])) - 2
                    except ValueError:
                        continue
                    if row not in rp:
                        continue
                    x, y = rp[row]
                    txt = a["label"] or f"Dòng {row + 2}\n{fmt(y)}"
                    place(ax, (x, y), txt, off, a["style"], a["color"], a["size"])
                else:
                    parts = re.split(r"[;,\s]+", str(a["target"]).strip())
                    try:
                        x, y = float(parts[0]), float(parts[1])
                    except (ValueError, IndexError):
                        continue
                    place(ax, (x, y), a["label"] or f"({fmt(x)}, {fmt(y)})", off, a["style"], a["color"], a["size"])

            auto = []
            if self.auto_outliers.get():
                auto += info.get("special", [])[:15]
            if self.auto_extremes.get():
                auto += info.get("extremes", [])[:20]
            if not auto:
                continue
            vv = info.get("vert_val", True)
            allv = info.get("allv")
            center = float(np.mean(allv)) if allv is not None and len(allv) else 0.0
            for k, (_row, x, y, text) in enumerate(auto):
                try:
                    val = float(y if vv else x)
                except (TypeError, ValueError):
                    val = center
                sgn = 1 if val >= center else -1
                side = 1 if k % 2 == 0 else -1
                off = (28 * side, 38 * sgn) if vv else (42 * sgn, 26 * side)
                place(ax, (x, y), text, off, self.auto_arrow.get(), "#37474f", fs)

    # ----------------------------------------- Nhãn nhiều tầng trên trục nhóm
    def _draw_group_levels(self, ax, boxes, n, vert, fs, rot=0):
        """Vẽ các tầng nhóm phía trên (gs[0..n-2]) bên dưới/ bên trái trục. Trả về bề dày thêm (pt)."""
        tx = ax.get_xaxis_transform() if vert else ax.get_yaxis_transform()
        arrow = dict(arrowstyle="-", color="gray", lw=0.8, shrinkA=0, shrinkB=0)

        # độ dày từng hàng (pt). Hàng 0 = nhãn tick của nhóm cuối.
        if vert:
            a = math.radians(rot)
            longest = max(len(str(b["key"][n - 1])) for b in boxes)
            base = fs * 1.3 * math.cos(a) + fs * 0.62 * longest * math.sin(a) + 8
            sizes = [fs * 1.7] * n
        else:
            lens = [max(len(str(b["key"][lvl])) for b in boxes) for lvl in range(n)]
            a = math.radians(rot)
            base = lens[n - 1] * fs * 0.62 * math.cos(a) + fs * 1.3 * math.sin(a) + 10
            sizes = [lens[n - 1 - r] * fs * 0.62 + 14 for r in range(n)]
        start = {1: base}
        for r in range(1, n):
            start[r + 1] = start[r] + sizes[r]
        # hàng r (1..n-1) chiếm [start[r], start[r+1]]

        for lvl in range(n - 1):
            r = n - 1 - lvl
            runs = []
            for b in boxes:
                k = b["key"][:lvl + 1]
                if runs and runs[-1]["k"] == k:
                    runs[-1]["e"] = b["pos"]
                else:
                    runs.append(dict(k=k, s=b["pos"], e=b["pos"], t=str(b["key"][lvl])))
            for run in runs:
                c = (run["s"] + run["e"]) / 2
                if vert:
                    ax.annotate(run["t"], xy=(c, 0), xycoords=tx,
                                xytext=(0, -(start[r] + 2)), textcoords="offset points",
                                ha="center", va="top", fontsize=fs, annotation_clip=False)
                else:
                    ax.annotate(run["t"], xy=(0, c), xycoords=tx,
                                xytext=(-(start[r] + 2), 0), textcoords="offset points",
                                ha="right", va="center", fontsize=fs, annotation_clip=False)
            for a, b2 in zip(runs[:-1], runs[1:]):
                c = (a["e"] + b2["s"]) / 2
                length = start[r + 1] - 2
                if vert:
                    ax.annotate("", xy=(c, 0), xycoords=tx, xytext=(0, -length),
                                textcoords="offset points", arrowprops=arrow, annotation_clip=False)
                else:
                    ax.annotate("", xy=(0, c), xycoords=tx, xytext=(-length, 0),
                                textcoords="offset points", arrowprops=arrow, annotation_clip=False)
        return start[n] - base

    # ------------------------------------------------------ Nhãn giá trị
    def _annotate(self, ax, pos, vals, half, vert):
        st = boxplot_stats(vals)[0]
        sv = self.stat_vars
        items = []
        if sv["median"].get():
            items.append(("Med", st["med"]))
        if sv["mean"].get():
            items.append(("Mean", st["mean"]))
        if sv["q1"].get():
            items.append(("Q1", st["q1"]))
        if sv["q3"].get():
            items.append(("Q3", st["q3"]))
        if sv["min"].get():
            items.append(("Min", float(np.min(vals))))
        if sv["max"].get():
            items.append(("Max", float(np.max(vals))))
        if sv["outliers"].get():
            items += [("Out", float(f)) for f in st["fliers"]]

        dec, fs = int(self.dec_var.get()), int(self.fs_var.get())
        where = self.pos_var.get()
        off = half + 0.04
        span = getattr(self, "_span", 1.0)
        if vert:   # khoảng cách tối thiểu giữa 2 nhãn (nhãn ngang rộng hơn nhãn dọc)
            gap = span * 0.045 * fs / 9
        else:
            gap = span * (0.13 if self.prefix_var.get() else 0.07) * fs / 9
        items.sort(key=lambda t: t[1])
        last = None
        for name, v in items:
            ty = v
            if last is not None and ty - last < gap:
                ty = last + gap
            last = ty
            txt = f"{v:.{dec}f}"
            if self.prefix_var.get():
                txt = f"{name}={txt}"
            kw = dict(fontsize=fs, clip_on=False)
            if where == POS_CENTER:
                x, y = (pos, ty) if vert else (ty, pos)
                ax.text(x, y, txt, ha="center", va="center", zorder=5,
                        bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.75),
                        **kw)
            elif vert:
                if where == POS_RIGHT:
                    ax.text(pos + off, ty, txt, ha="left", va="center", **kw)
                else:
                    ax.text(pos - off, ty, txt, ha="right", va="center", **kw)
            else:
                if where == POS_RIGHT:
                    ax.text(ty, pos + off, txt, ha="center", va="bottom", **kw)
                else:
                    ax.text(ty, pos - off, txt, ha="center", va="top", **kw)

    def _on_hover(self, event):
        if not self.hover_on.get():
            changed = any(tp.get_visible() for tp in self._tips.values())
            for tp in self._tips.values():
                tp.set_visible(False)
            if changed:
                self.canvas.draw_idle()
            return
        if not self._hover:
            return
        ax = event.inaxes
        changed = False
        for a_, tp in self._tips.items():          # ẩn tooltip của các khung khác
            if a_ is not ax and tp.get_visible():
                tp.set_visible(False)
                changed = True
        h = self._hover.get(ax) if ax is not None else None
        tip = self._tips.get(ax) if ax is not None else None
        if h is None or tip is None or event.xdata is None or event.ydata is None:
            if changed:
                self.canvas.draw_idle()
            return
        g, val = (event.xdata, event.ydata) if h["vert"] else (event.ydata, event.xdata)
        v_lo, v_hi = ax.get_ylim() if h["vert"] else ax.get_xlim()
        min_pad = abs(v_hi - v_lo) * 0.02 or 1e-6
        hit = None
        for it in h["items"]:
            pad = max((it["hi"] - it["lo"]) * 0.03, min_pad)
            if abs(g - it["pos"]) <= h["half"] and it["lo"] - pad <= val <= it["hi"] + pad:
                hit = it
                break
        if hit is None:
            if tip.get_visible():
                tip.set_visible(False)
                changed = True
            if changed:
                self.canvas.draw_idle()
            return
        txt = hit.get("_tip_text")
        if txt is None:
            v = hit["vals"]
            q1, med, q3 = np.percentile(v, [25, 50, 75])
            sd = f"{np.std(v, ddof=1):.4g}" if len(v) > 1 else "–"
            txt = (
                f"{hit['label']}\nN = {len(v)}\nMean = {v.mean():.4g}   SD = {sd}\n"
                f"Median = {med:.4g}\nQ1 / Q3 = {q1:.4g} / {q3:.4g}\nMin / Max = {v.min():.4g} / {v.max():.4g}"
            )
            hit["_tip_text"] = txt
        right = event.x > ax.bbox.x0 + 0.6 * ax.bbox.width
        ha = "right" if right else "left"
        if tip.get_visible() and tip.get_text() == txt and tip.get_ha() == ha:
            last_xy = getattr(tip, "_last_px", None)
            if last_xy is not None and abs(event.x - last_xy[0]) < 8 and abs(event.y - last_xy[1]) < 8:
                return
        tip._last_px = (event.x, event.y)
        tip.set_text(txt)
        tip.xy = (event.xdata, event.ydata)
        tip.xyann = (-12 if right else 12, 12)
        tip.set_ha(ha)
        tip.set_visible(True)
        self.canvas.draw_idle()

    def _fill_stats(self, labels, data):
        self.tree.delete(*self.tree.get_children())
        for lab, v in zip(labels, data):
            q1, med, q3 = np.percentile(v, [25, 50, 75])
            sd = np.std(v, ddof=1) if len(v) > 1 else float("nan")
            nums = [v.mean(), sd, v.min(), q1, med, q3, v.max()]
            self.tree.insert("", tk.END, values=[lab, len(v)] + [f"{x:.4g}" for x in nums])

    # ----------------------------------------------------------------- Lưu
    def _export_figure(self, target, **extra_kw):
        """Render biểu đồ ra đường dẫn file hoặc buffer với tuỳ chọn kích thước/DPI hiện tại."""
        for tp in self._tips.values():
            tp.set_visible(False)              # không đưa chú thích di chuột vào ảnh
        try:
            dpi = max(50, int(self.export_dpi.get()))
        except (tk.TclError, ValueError):
            dpi = 300
        kw = dict(dpi=dpi, transparent=bool(self.export_transp.get()), **extra_kw)
        old = self.fig.get_size_inches().copy()
        try:
            if self.export_custom.get():
                w_cm, h_cm = float(self.export_w.get()), float(self.export_h.get())
                if w_cm <= 0 or h_cm <= 0:
                    raise ValueError("Kích thước phải lớn hơn 0")
                self.fig.set_size_inches(w_cm / 2.54, h_cm / 2.54, forward=False)
            else:
                kw["bbox_inches"] = "tight"
            self.fig.savefig(target, **kw)
        finally:
            self.fig.set_size_inches(*old, forward=False)
            self.canvas.draw_idle()

    def save_image(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".png",
            filetypes=[("PNG", "*.png"), ("PDF", "*.pdf"), ("SVG", "*.svg"),
                       ("TIFF", "*.tiff"), ("JPEG", "*.jpg"), ("EPS", "*.eps")],
        )
        if not path:
            return
        try:
            self._export_figure(path)
            self._set_status(f"✓ Đã lưu ảnh: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Không lưu được ảnh", str(e))

    def copy_image(self):
        """Copy ảnh biểu đồ hiện tại vào clipboard (Windows CF_DIB)."""
        if sys.platform != "win32":
            messagebox.showinfo("Chưa hỗ trợ", "Copy ảnh vào clipboard hiện chỉ hỗ trợ trên Windows.")
            return
        try:
            from PIL import Image
            png_buf = io.BytesIO()
            self._export_figure(png_buf, format="png")
            png_buf.seek(0)
            img = Image.open(png_buf)
            if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                bg = Image.new("RGB", img.size, (255, 255, 255))
                rgba = img.convert("RGBA")
                bg.paste(rgba, mask=rgba.split()[3])
                img = bg
            else:
                img = img.convert("RGB")
            bmp_buf = io.BytesIO()
            img.save(bmp_buf, "BMP")
            dib = bmp_buf.getvalue()[14:]      # bỏ 14 byte header BMP để lấy CF_DIB

            u32 = ctypes.windll.user32
            k32 = ctypes.windll.kernel32
            k32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
            k32.GlobalAlloc.restype = ctypes.c_void_p
            k32.GlobalLock.argtypes = [ctypes.c_void_p]
            k32.GlobalLock.restype = ctypes.c_void_p
            k32.GlobalUnlock.argtypes = [ctypes.c_void_p]
            u32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
            u32.SetClipboardData.restype = ctypes.c_void_p

            u32.OpenClipboard.argtypes = [ctypes.c_void_p]
            u32.OpenClipboard.restype = ctypes.c_bool
            if not u32.OpenClipboard(self.winfo_id()):
                raise RuntimeError("Không mở được clipboard (đang bị ứng dụng khác khoá).")
            try:
                u32.EmptyClipboard()
                h_mem = k32.GlobalAlloc(0x0042, len(dib))
                if not h_mem:
                    raise MemoryError("Không cấp phát được bộ nhớ clipboard.")
                ptr = k32.GlobalLock(h_mem)
                if not ptr:
                    raise RuntimeError("Không khoá được vùng nhớ clipboard.")
                try:
                    ctypes.memmove(ptr, dib, len(dib))
                finally:
                    k32.GlobalUnlock(h_mem)
                if not u32.SetClipboardData(8, h_mem):   # 8 = CF_DIB
                    raise RuntimeError("Không ghi được ảnh vào clipboard.")
            finally:
                u32.CloseClipboard()
            self._set_status("✓ Đã copy ảnh vào clipboard (Ctrl+V để dán)")
        except Exception as e:
            messagebox.showerror("Không copy được ảnh", str(e))


if __name__ == "__main__":
    BoxplotApp().mainloop()
