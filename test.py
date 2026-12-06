"""
Mini-Minitab: ứng dụng vẽ Boxplot bằng Python.

Cài thư viện:
    pip install pandas matplotlib openpyxl

Chạy:
    python boxplot_app.py
"""
import csv
import ctypes
import io
import json
import math
import os
import re
import sys
import tkinter as tk
import warnings
from pathlib import Path
from statistics import NormalDist
from tkinter import ttk, filedialog, messagebox, colorchooser, simpledialog

import matplotlib
import numpy as np
import pandas as pd
from matplotlib import font_manager
from matplotlib.colors import to_hex, to_rgb, to_rgba
from matplotlib.figure import Figure
from matplotlib.patches import Patch
from matplotlib.cbook import boxplot_stats
from matplotlib.ticker import MultipleLocator, FormatStrFormatter, AutoMinorLocator, PercentFormatter
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk

APP_DIR = Path.home() / ".mini_minitab_boxplot"   # nơi lưu profile + cài đặt app
PROFILE_VARS = [   # các biến giao diện được lưu trong profile
    "palette_var", "lw_var", "width_var", "out_shape", "out_size", "var_mean", "mean_shape",
    "var_points", "var_notch", "var_horizontal", "pos_var", "dec_var", "fs_var", "prefix_var",
    "ymin", "ymax", "ystep", "yscale", "ydec", "ytitle", "xtitle", "tick_fs", "axis_fs",
    "title_fs", "hide_title", "hide_ytitle", "hide_xtitle", "hide_valtick", "hide_xtick",
    "hide_legend", "hide_spines", "grid_mode", "legend_loc", "last_mode",
    "show_n", "label_rows", "connect_mode", "minor_ticks", "xrot", "yrot",
    "font_name", "hover_on", "uniform_color_on",
    "export_custom", "export_w", "export_h", "export_dpi", "export_transp", "fig_live_size",
    "chart_type", "bar_stat", "err_mode", "bar_labels", "bar_label_vert", "bins", "hist_stat", "hist_norm", "kde_fill",
    "reg_line", "reg_ci", "reg_eq", "pt_size", "pt_alpha", "cmap_name", "line_markers", "line_smooth",
    "ctrl_zones", "pareto_top", "pie_donut", "panel_mode", "panel_cols", "panel_share",
    "val_label_vert", "xmin", "xmax", "hide_caps",
]
PROFILE_COLORS = ("edge_color", "out_color", "rl_color", "uniform_color")
MPL_NEW = tuple(int(x) for x in matplotlib.__version__.split(".")[:2]) >= (3, 10)
FONT_DEFAULT = "Mặc định"
FONT_CANDIDATES = ["Arial", "Times New Roman", "Calibri", "Segoe UI", "Tahoma", "Verdana",
                   "Cambria", "Consolas", "Helvetica", "Liberation Sans", "Ubuntu"]
CONNECT_MODES = ["Không", "Nối trung bình", "Nối median"]
CMAP_NAMES = ["viridis", "plasma", "coolwarm", "Spectral", "Blues", "YlOrRd"]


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
HAS_STATLAB = {"box", "violin", "strip", "interval"}
VAR_RULES = {
    # tab Kiểu
    "palette_var": COLORED, "uniform_color_on": COLORED,
    "lw_var": GROUP_CHARTS | {"hist", "pareto", "pie"},
    "width_var": GROUP_CHARTS | {"pareto"},
    "out_shape": {"box"}, "out_size": {"box"},
    "var_mean": {"box", "violin", "strip"}, "mean_shape": {"box", "violin", "strip"},
    "var_points": {"box", "violin", "bar", "interval"},
    "var_notch": {"box"}, "hide_caps": {"box"}, "var_horizontal": GROUP_CHARTS,
    "show_n": GROUP_CHARTS, "label_rows": {"box"},
    "connect_mode": GROUP_CHARTS,
    "bar_stat": {"bar"}, "err_mode": {"interval", "bar"}, "bar_labels": {"bar"},
    "bar_label_vert": lambda a, ch: ch == "bar" and a.bar_labels.get(),
    "bins": {"hist", "hexbin"}, "hist_stat": {"hist"}, "hist_norm": {"hist"},
    "kde_fill": {"kde"},
    "reg_line": {"scatter", "matrix"},
    "reg_ci": lambda a, ch: ch == "scatter" and a.reg_line.get(),
    "reg_eq": lambda a, ch: ch == "scatter" and a.reg_line.get(),
    "pt_size": {"strip", "qq", "scatter", "matrix"}, "pt_alpha": {"strip", "qq", "scatter", "matrix"},
    "cmap_name": {"scatter", "hexbin"},
    "line_markers": {"line"}, "line_smooth": {"line"}, "ctrl_zones": {"control"},
    "pareto_top": {"pareto"}, "pie_donut": {"pie"},
    # tab Giá trị
    "val_label_vert": HAS_STATLAB,
    # tab Trục
    "ymin": HAS_AXES, "ymax": HAS_AXES, "ystep": HAS_AXES, "yscale": HAS_AXES,
    "ydec": HAS_AXES, "yrot": HAS_AXES, "ytitle": HAS_AXES, "minor_ticks": HAS_AXES, "xtitle": HAS_AXES,
    "xrot": ROT_CH, "xmin": XNUM, "xmax": XNUM,
    "hide_ytitle": HAS_AXES, "hide_xtitle": HAS_AXES, "hide_valtick": HAS_AXES,
    "hide_xtick": HAS_AXES, "hide_legend": HAS_LEGEND, "hide_spines": ALL_CH - {"pie", "heatmap"},
    "grid_mode": ALL_CH - {"pie", "heatmap"}, "legend_loc": HAS_LEGEND - {"matrix"},
    # tab Giao diện
    "hover_on": GROUP_CHARTS,
    "panel_mode": ALL_CH - {"matrix"}, "panel_cols": ALL_CH - {"matrix"},
    "panel_share": ALL_CH - {"matrix"},
    "panelvar": lambda a, ch: ch != "matrix" and a.panel_mode.get() == PANEL_VAR,
    # tab Dữ liệu
    "colorvar": {"scatter"}, "sizevar": {"scatter"}, "last_mode": GROUP_CHARTS,
}
ATTR_RULES = {"edge_color": GROUP_CHARTS | {"hist", "pareto", "pie"}, "out_color": {"box"}}
TAB_RULES = {2: HAS_STATLAB, 3: ALL_CH - {"pie", "heatmap"}, 4: REF_TAB}      # chỉ số tab -> loại biểu đồ cần hiện
DYNAMIC_VARS = ("chart_type", "panel_mode", "reg_line", "bar_labels")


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

MARKERS = {
    "Hình tròn (●)": "o",
    "Chấm nhỏ (·)": ".",
    "Kim cương (◆)": "D",
    "Dấu cộng (+)": "+",
    "Dấu nhân (×)": "x",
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


MAX_SHEET_ROWS = 30000
MAX_SHEET_COLS = 200
DATE_RE = re.compile(r"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}([ T]\d{1,2}:\d{2}(:\d{2})?)?$")


def parse_num(text):
    """Chuỗi -> số thực; hiểu dấu phẩy thập phân kiểu Việt Nam. Trả về None nếu không phải số."""
    t = str(text).strip().replace("\u00a0", "").replace(" ", "").replace("−", "-")
    if not t:
        return None
    if "," in t and "." in t:
        if t.rfind(",") > t.rfind("."):           # 1.234,5
            t = t.replace(".", "").replace(",", ".")
        else:                                      # 1,234.5
            t = t.replace(",", "")
    elif "," in t:
        parts = t.split(",")
        if len(parts) == 2:                        # 10,5
            t = parts[0] + "." + parts[1]
        elif all(len(x) == 3 for x in parts[1:]):  # 1,234,567
            t = "".join(parts)
        else:
            return None
    try:
        v = float(t)
    except ValueError:
        return None
    return None if math.isinf(v) else v


def _parse_dates(vals):
    """Ngày bắt đầu bằng năm (2026-01-02) đọc theo năm-tháng-ngày; dạng khác (02/01/2026) đọc ngày trước."""
    out = [pd.NaT] * len(vals)
    for year_first in (True, False):
        idx = [i for i, v in enumerate(vals) if v and bool(re.match(r"^\d{4}", v)) == year_first]
        if not idx:
            continue
        part = pd.Series([vals[i] for i in idx], dtype=object)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            try:
                parsed = pd.to_datetime(part, errors="coerce", dayfirst=not year_first, format="mixed")
            except (TypeError, ValueError):
                parsed = pd.to_datetime(part, errors="coerce", dayfirst=not year_first)
        for i, ts in zip(idx, parsed):
            out[i] = ts
    return pd.Series(out)


def infer_column(vals):
    """vals: danh sách chuỗi. Trả về (Series, kiểu) với kiểu ∈ num / date / text / empty."""
    vals = [str(v).strip() for v in vals]
    nonblank = [v for v in vals if v != ""]
    if not nonblank:      # cột còn trống hoàn toàn: để dạng chữ để không lọt vào danh sách biến Y
        return pd.Series([None] * len(vals), dtype=object), "empty"
    nums = [parse_num(v) for v in vals]
    ok = sum(1 for v, x in zip(vals, nums) if v != "" and x is not None)
    if ok >= 0.9 * len(nonblank):
        return pd.Series([np.nan if x is None else x for x in nums], dtype=float), "num"
    if sum(1 for v in nonblank if DATE_RE.match(v)) >= 0.9 * len(nonblank):
        dt = _parse_dates(vals)
        if dt.notna().sum() >= 0.9 * len(nonblank):
            return dt, "date"
    return pd.Series([v if v != "" else None for v in vals], dtype=object), "text"


def format_cell(v):
    """Giá trị của DataFrame -> chữ hiển thị trong worksheet."""
    try:
        if v is None or pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, (pd.Timestamp, np.datetime64)):
        ts = pd.Timestamp(v)
        return ts.strftime("%Y-%m-%d") if (ts.hour, ts.minute, ts.second) == (0, 0, 0) \
            else ts.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, (bool, np.bool_)):
        return str(bool(v))
    if isinstance(v, (int, np.integer)):
        return str(int(v))
    if isinstance(v, (float, np.floating)):
        v = float(v)
        return str(int(v)) if v.is_integer() and abs(v) < 1e15 else f"{v:.12g}"
    return str(v)


def parse_table_text(text):
    """Văn bản clipboard (Excel: cột cách nhau bằng Tab) -> danh sách dòng các ô."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = [ln for ln in text.split("\n") if ln.strip()]
    if not lines:
        return []
    if "\t" in text:
        delim = "\t"
    elif all(";" in ln for ln in lines):
        delim = ";"
    else:
        delim = "\t"       # một cột: không tách theo dấu phẩy để khỏi cắt nhầm số thập phân
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    while rows and all(c.strip() == "" for c in rows[-1]):
        rows.pop()
    return rows


def unique_name(name, taken, default):
    name = str(name).strip() or default
    base, k = name, 2
    while name in taken:
        name = f"{base}_{k}"
        k += 1
    return name


def read_table_file(path):
    """Đọc CSV / Excel thành DataFrame."""
    if path.lower().endswith(".csv"):
        try:
            return pd.read_csv(path)
        except UnicodeDecodeError:
            return pd.read_csv(path, encoding="latin-1")
    return pd.read_excel(path)


class SheetModel:
    """Dữ liệu worksheet: tên cột + các dòng chữ (như Excel). Không phụ thuộc giao diện."""

    def __init__(self, ncols=5, nrows=30):
        self.reset(ncols, nrows)

    def reset(self, ncols=5, nrows=30, keep_history=False):
        self.cols = [f"C{i + 1}" for i in range(ncols)]
        self.rows = [[""] * ncols for _ in range(nrows)]
        if not keep_history:
            self._undo, self._redo = [], []

    @property
    def nrows(self):
        return len(self.rows)

    @property
    def ncols(self):
        return len(self.cols)

    # ---- hoàn tác / làm lại
    def _state(self):
        return list(self.cols), [r[:] for r in self.rows]

    def snapshot(self):
        if self.nrows * self.ncols > 600000:     # bảng quá lớn: bỏ hoàn tác cho nhẹ
            return
        self._undo.append(self._state())
        del self._undo[:-60]
        self._redo.clear()

    def _drop_snapshot(self):
        if self._undo:
            self._undo.pop()

    def undo(self):
        if not self._undo:
            return False
        self._redo.append(self._state())
        self.cols, self.rows = self._undo.pop()
        return True

    def redo(self):
        if not self._redo:
            return False
        self._undo.append(self._state())
        self.cols, self.rows = self._redo.pop()
        return True

    # ---- kích thước
    def _new_name(self):
        i = self.ncols + 1
        while f"C{i}" in self.cols:
            i += 1
        return f"C{i}"

    def ensure(self, nrows=0, ncols=0):
        if ncols > MAX_SHEET_COLS or nrows > MAX_SHEET_ROWS:
            raise ValueError(f"Worksheet tối đa {MAX_SHEET_ROWS:,} dòng × {MAX_SHEET_COLS} cột")
        while self.ncols < ncols:
            self.cols.append(self._new_name())
        for row in self.rows:
            if len(row) < self.ncols:
                row.extend([""] * (self.ncols - len(row)))
        while self.nrows < nrows:
            self.rows.append([""] * self.ncols)

    def ensure_tail(self):
        """Luôn có một dòng trống ở cuối để nhập tiếp."""
        if not self.rows or any(v.strip() for v in self.rows[-1]):
            self.rows.append([""] * self.ncols)

    def data_rows(self):
        n = self.nrows
        while n > 0 and not any(v.strip() for v in self.rows[n - 1]):
            n -= 1
        return n

    # ---- chỉnh sửa
    def set_cell(self, r, c, text):
        text = "" if text is None else str(text)
        self.ensure(r + 1, c + 1)
        if self.rows[r][c] == text:
            return False
        self.snapshot()
        self.rows[r][c] = text
        return True

    def insert_rows(self, at, n=1):
        at = max(0, min(at, self.nrows))
        if self.nrows + n > MAX_SHEET_ROWS:
            raise ValueError(f"Worksheet tối đa {MAX_SHEET_ROWS:,} dòng × {MAX_SHEET_COLS} cột")
        self.snapshot()
        for _ in range(n):
            self.rows.insert(at, [""] * self.ncols)
        return at

    def delete_rows(self, idxs):
        idxs = sorted({i for i in idxs if 0 <= i < self.nrows}, reverse=True)
        if not idxs:
            return 0
        self.snapshot()
        for i in idxs:
            del self.rows[i]
        self.ensure_tail()
        return len(idxs)

    def insert_col(self, at, name=None):
        at = max(0, min(at, self.ncols))
        if self.ncols + 1 > MAX_SHEET_COLS:
            raise ValueError(f"Worksheet tối đa {MAX_SHEET_ROWS:,} dòng × {MAX_SHEET_COLS} cột")
        self.snapshot()
        name = unique_name(name or "", self.cols, self._new_name())
        self.cols.insert(at, name)
        for row in self.rows:
            row.insert(at, "")
        return name

    def delete_col(self, c):
        if self.ncols <= 1 or not 0 <= c < self.ncols:
            return False
        self.snapshot()
        del self.cols[c]
        for row in self.rows:
            del row[c]
        return True

    def rename_col(self, c, name):
        if not 0 <= c < self.ncols:
            return None
        others = [x for i, x in enumerate(self.cols) if i != c]
        new = unique_name(name, others, f"C{c + 1}")
        if new == self.cols[c]:
            return new
        self.snapshot()
        self.cols[c] = new
        return new

    def clear_cells(self, cells):
        cells = [(r, c) for r, c in cells if 0 <= r < self.nrows and 0 <= c < self.ncols
                 and self.rows[r][c] != ""]
        if not cells:
            return 0
        self.snapshot()
        for r, c in cells:
            self.rows[r][c] = ""
        return len(cells)

    def clear_all(self):
        self.snapshot()
        self.rows = [[""] * self.ncols for _ in range(30)]

    def paste(self, r0, c0, text):
        cells = parse_table_text(text)
        if not cells:
            return 0, 0
        width = max(len(r) for r in cells)
        self.snapshot()
        try:
            self.ensure(r0 + len(cells), c0 + width)
        except ValueError:
            self._drop_snapshot()
            raise
        for i, row in enumerate(cells):
            for j, v in enumerate(row):
                self.rows[r0 + i][c0 + j] = v
        return len(cells), width

    def copy_rows(self, rows):
        buf = io.StringIO()
        w = csv.writer(buf, delimiter="\t", lineterminator="\n")
        for r in rows:
            w.writerow(self.rows[r])
        return buf.getvalue().rstrip("\n")

    def sort_by(self, c, ascending=True):
        if not 0 <= c < self.ncols:
            return False
        self.snapshot()

        def key(row):
            v = row[c].strip()
            x = parse_num(v)
            return (0, x, "") if x is not None else (1, 0.0, v.lower())

        data = [r for r in self.rows if any(v.strip() for v in r)]
        blanks = [r for r in self.rows if not any(v.strip() for v in r)]
        has = [r for r in data if r[c].strip()]
        empty = [r for r in data if not r[c].strip()]
        has.sort(key=key, reverse=not ascending)
        self.rows = has + empty + blanks
        return True

    # ---- nạp / xuất
    def load_df(self, df):
        if len(df.columns) > MAX_SHEET_COLS or len(df) > MAX_SHEET_ROWS:
            raise ValueError(f"Worksheet tối đa {MAX_SHEET_ROWS:,} dòng × {MAX_SHEET_COLS} cột")
        names = []
        for j, col in enumerate(df.columns):
            names.append(unique_name(col, names, f"C{j + 1}"))
        cols_vals = [[format_cell(v) for v in df.iloc[:, j].tolist()] for j in range(len(names))]
        self.cols = names
        self.rows = [[cols_vals[j][i] for j in range(len(names))] for i in range(len(df))]
        self._undo, self._redo = [], []
        if not self.cols:
            self.reset()
        self.ensure_tail()

    def load_text_table(self, text, header=True):
        cells = parse_table_text(text)
        if not cells:
            return False
        width = max(len(r) for r in cells)
        if width > MAX_SHEET_COLS or len(cells) > MAX_SHEET_ROWS:
            raise ValueError(f"Worksheet tối đa {MAX_SHEET_ROWS:,} dòng × {MAX_SHEET_COLS} cột")
        cells = [r + [""] * (width - len(r)) for r in cells]
        self.snapshot()
        if header:
            names = []
            for j, v in enumerate(cells[0]):
                names.append(unique_name(v, names, f"C{j + 1}"))
            self.cols, self.rows = names, cells[1:]
        else:
            self.cols, self.rows = [f"C{j + 1}" for j in range(width)], cells
        self.ensure_tail()
        return True

    def to_dataframe(self):
        """Trả về (DataFrame có kiểu cột đã nhận dạng, thông tin từng cột)."""
        n = self.data_rows()
        data, info = {}, {}
        for j, name in enumerate(self.cols):
            vals = [self.rows[i][j].strip() for i in range(n)]
            ser, kind = infer_column(vals)
            bad = 0
            if kind == "num":
                bad = sum(1 for v, x in zip(vals, ser) if v != "" and np.isnan(x))
            data[name] = ser
            info[name] = dict(kind=kind, bad=bad)
        return pd.DataFrame(data, columns=list(self.cols)), info

    def save_csv(self, path, delimiter=","):
        n = self.data_rows()
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=delimiter, lineterminator="\r\n")
            w.writerow(self.cols)
            for i in range(n):
                w.writerow(self.rows[i])


class WorksheetWindow(tk.Toplevel):
    """Worksheet: gõ / dán dữ liệu trực tiếp; biểu đồ ở cửa sổ chính cập nhật theo."""

    ICONS = {"num": "🔢", "date": "📅", "text": "🔤", "empty": "▫"}

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.model = app.sheet
        self.title("Worksheet – nhập / sửa dữ liệu")
        self.geometry("940x600")
        self.cur = [0, 0]            # (dòng, cột) của ô hiện tại
        self.sel_col = None
        self._entry = self._edit_var = self._edit_cell = None
        self._after_id = None
        self._widths = {}
        self._build()
        app._sheet_info = self.model.to_dataframe()[1]
        self.refresh()
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.tree.focus_set()

    # ------------------------------------------------------------- dựng giao diện
    def _build(self):
        menubar = tk.Menu(self)
        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="Bảng trống mới", command=self.new_blank)
        m_file.add_command(label="Nhập từ file CSV / Excel…", command=self.app.open_file)
        m_file.add_command(label="Dán clipboard thành bảng mới…", command=self.paste_table)
        m_file.add_separator()
        m_file.add_command(label="Lưu CSV (dấu phẩy)…", command=lambda: self.save_csv(","))
        m_file.add_command(label="Lưu CSV (dấu chấm phẩy – Excel tiếng Việt)…", command=lambda: self.save_csv(";"))
        m_file.add_command(label="Lưu Excel (.xlsx)…", command=self.save_xlsx)
        m_file.add_separator()
        m_file.add_command(label="Đóng", command=self.close)
        menubar.add_cascade(label="Tệp", menu=m_file)
        m_edit = tk.Menu(menubar, tearoff=0)
        m_edit.add_command(label="Hoàn tác   Ctrl+Z", command=self.undo)
        m_edit.add_command(label="Làm lại   Ctrl+Y", command=self.redo)
        m_edit.add_separator()
        m_edit.add_command(label="Cắt   Ctrl+X", command=lambda: self.copy(cut=True))
        m_edit.add_command(label="Sao chép   Ctrl+C", command=self.copy)
        m_edit.add_command(label="Dán   Ctrl+V", command=self.paste)
        m_edit.add_command(label="Xoá nội dung   Delete", command=self.clear_selected)
        m_edit.add_command(label="Chọn tất cả dòng   Ctrl+A", command=self.select_all)
        menubar.add_cascade(label="Sửa", menu=m_edit)
        m_rc = tk.Menu(menubar, tearoff=0)
        self._menu_rc(m_rc)
        menubar.add_cascade(label="Dòng / Cột", menu=m_rc)
        self.config(menu=menubar)

        bar = ttk.Frame(self)
        bar.pack(fill=tk.X, padx=6, pady=(6, 2))
        for text, cmd in [("↶", self.undo), ("↷", self.redo), ("➕ Dòng", self.add_row),
                          ("➖ Dòng", self.del_rows), ("➕ Cột", self.add_col), ("➖ Cột", self.del_col),
                          ("✏️ Tên cột", self.rename_col), ("A→Z", lambda: self.sort(True)),
                          ("Z→A", lambda: self.sort(False)), ("📋 Dán", self.paste)]:
            ttk.Button(bar, text=text, command=cmd, width=8 if len(text) > 2 else 3).pack(side=tk.LEFT, padx=1)
        ttk.Button(bar, text="▶ Cập nhật ngay", command=self.push_now).pack(side=tk.RIGHT)
        ttk.Checkbutton(bar, text="Tự cập nhật biểu đồ", variable=self.app.sheet_auto).pack(side=tk.RIGHT, padx=8)

        body = ttk.Frame(self)
        body.pack(fill=tk.BOTH, expand=True, padx=6)
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(body, show="tree headings", selectmode="extended")
        vs = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(body, orient="horizontal", command=self.tree.xview)
        self.tree.configure(
            yscrollcommand=lambda a, b: (vs.set(a, b), self.after_idle(self._place_cursor)),
            xscrollcommand=lambda a, b: (hs.set(a, b), self.after_idle(self._place_cursor)))
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        self.lbl_info = ttk.Label(self, anchor="w", foreground="gray")
        self.lbl_info.pack(fill=tk.X, padx=8, pady=(2, 6))

        self._edges = [tk.Frame(self.tree, bg="#1a73e8") for _ in range(4)]    # khung ô hiện tại
        self._ctx = tk.Menu(self.tree, tearoff=0)
        self._menu_rc(self._ctx)

        t = self.tree
        t.bind("<Button-1>", self._on_click, add="+")
        t.bind("<Double-1>", self._on_double)
        t.bind("<Key>", self._on_key)
        t.bind("<Control-c>", lambda e: self.copy())
        t.bind("<Control-x>", lambda e: self.copy(cut=True))
        t.bind("<Control-v>", lambda e: self.paste())
        t.bind("<Control-z>", lambda e: self.undo())
        t.bind("<Control-y>", lambda e: self.redo())
        t.bind("<Control-a>", lambda e: self.select_all())
        t.bind("<Button-3>", self._on_right_click)
        t.bind("<Button-2>", self._on_right_click)
        t.bind("<Configure>", lambda e: self.after_idle(self._place_cursor))
        self.bind("<F5>", lambda e: (self.push_now(), self.app.draw()))

    def _menu_rc(self, menu):
        menu.add_command(label="Thêm dòng bên dưới", command=self.add_row)
        menu.add_command(label="Xoá dòng đã chọn", command=self.del_rows)
        menu.add_separator()
        menu.add_command(label="Thêm cột bên phải…", command=self.add_col)
        menu.add_command(label="Xoá cột hiện tại", command=self.del_col)
        menu.add_command(label="Đổi tên cột…", command=self.rename_col)
        menu.add_separator()
        menu.add_command(label="Sắp xếp theo cột này: tăng dần", command=lambda: self.sort(True))
        menu.add_command(label="Sắp xếp theo cột này: giảm dần", command=lambda: self.sort(False))
        menu.add_separator()
        menu.add_command(label="Xoá toàn bộ dữ liệu", command=self.clear_all)

    # ------------------------------------------------------------- hiển thị
    def _head_text(self, j):
        name = self.model.cols[j]
        kind = self.app._sheet_info.get(name, {}).get("kind", "")
        return f"{self.ICONS.get(kind, '')} {name}".strip()

    def refresh(self):
        m, tree = self.model, self.tree
        m.ensure_tail()
        self.cur[0] = max(0, min(self.cur[0], m.nrows - 1))
        self.cur[1] = max(0, min(self.cur[1], m.ncols - 1))
        try:
            old = tree.cget("columns")
            old = old.split() if isinstance(old, str) else list(old)
        except Exception:
            old = []
        for j, cid in enumerate(old):
            try:
                self._widths[j] = int(tree.column(cid, "width"))
            except (tk.TclError, ValueError):
                pass
        yv = tree.yview()
        top = yv[0] if yv else 0.0
        tree.delete(*tree.get_children())
        cols = [f"c{j}" for j in range(m.ncols)]
        tree.configure(columns=cols, displaycolumns="#all")
        tree.heading("#0", text="Dòng")
        tree.column("#0", width=56, minwidth=40, stretch=False, anchor="e")
        for j, cid in enumerate(cols):
            tree.heading(cid, text=self._head_text(j), command=lambda j=j: self._select_col(j))
            tree.column(cid, width=self._widths.get(j, min(220, max(90, 9 * len(m.cols[j]) + 36))),
                        minwidth=50, stretch=False, anchor="w")
        for i, row in enumerate(m.rows):
            tree.insert("", "end", iid=str(i), text=str(i + 2), values=row)
        tree.yview_moveto(top)
        self._select_row_only(self.cur[0])
        self._update_info()
        self.after_idle(self._place_cursor)

    def refresh_headings(self):
        for j in range(self.model.ncols):
            self.tree.heading(f"c{j}", text=self._head_text(j))

    def _update_info(self):
        info = self.app._sheet_info
        name = self.model.cols[self.cur[1]] if self.cur[1] < self.model.ncols else ""
        txt = (f"{self.model.data_rows()} dòng × {self.model.ncols} cột   |   ô hiện tại: dòng {self.cur[0] + 2}, "
               f"cột “{name}”   |   số ở cột trái = số dòng kiểu Excel (khớp nhãn #dòng trên biểu đồ)")
        bad = [f"{k}: {v['bad']} ô không phải số" for k, v in info.items() if v.get("bad")]
        if bad:
            txt += "   |   ⚠ " + "; ".join(bad[:3])
        self.lbl_info.config(text=txt)

    def _select_row_only(self, r):
        iid = str(r)
        if self.tree.exists(iid):
            self.tree.selection_set(iid)
            self.tree.focus(iid)

    def _cell_bbox(self, r, c):
        iid = str(r)
        if not self.tree.exists(iid):
            return None
        try:
            return self.tree.bbox(iid, f"#{c + 1}") or None
        except tk.TclError:
            return None

    def _hide_cursor(self):
        for fr in self._edges:
            fr.place_forget()

    def _place_cursor(self):
        try:       # có thể chạy sau khi cửa sổ vừa đóng → bỏ qua lỗi widget đã huỷ
            bb = None if self._entry is not None else self._cell_bbox(*self.cur)
            if not bb:
                self._hide_cursor()
                return
            x, y, w, h = bb
            t = 2
            for fr, (bx, by, bw, bh) in zip(self._edges, [(x, y, w, t), (x, y + h - t, w, t),
                                                          (x, y, t, h), (x + w - t, y, t, h)]):
                fr.place(x=bx, y=by, width=bw, height=bh)
                fr.tkraise()
        except tk.TclError:
            pass

    # ------------------------------------------------------------- đồng bộ với app
    def notify(self, immediate=False):
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None
        if immediate:
            self.push()
        else:
            self._after_id = self.after(450, self.push)

    def push(self):
        self._after_id = None
        if self.app.sheet_auto.get():
            self.app._sheet_changed()
        else:
            self.app._sheet_info = self.model.to_dataframe()[1]
        self.refresh_headings()
        self._update_info()

    def push_now(self):
        self.commit_edit()
        self.app._sheet_changed()
        self.refresh_headings()
        self._update_info()

    def close(self):
        self.commit_edit()
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None
        self.app._sheet_changed()
        self.app.sheet_win = None
        self.destroy()

    # ------------------------------------------------------------- chọn ô, di chuyển
    @staticmethod
    def _col_index(col):
        if not col or not col.startswith("#"):
            return None
        try:
            n = int(col[1:])
        except ValueError:
            return None
        return n - 1 if n >= 1 else None

    def selected_rows(self):
        return sorted(int(i) for i in self.tree.selection())

    def _select_col(self, j):
        self.sel_col = j
        self.cur[1] = j
        self._update_info()
        self.after_idle(self._place_cursor)

    def _on_click(self, event):
        self.commit_edit()
        region = self.tree.identify_region(event.x, event.y)
        j = self._col_index(self.tree.identify_column(event.x))
        if region == "heading":
            if j is not None:
                self._select_col(j)
            return None
        if region in ("cell", "tree"):
            iid = self.tree.identify_row(event.y)
            if iid:
                self.cur = [int(iid), self.cur[1] if j is None else j]
                self.sel_col = None
                self._update_info()
                self.after_idle(self._place_cursor)
        return None

    def _on_double(self, event):
        region = self.tree.identify_region(event.x, event.y)
        j = self._col_index(self.tree.identify_column(event.x))
        if region == "heading":
            if j is not None:
                self.rename_col(j)
        elif region == "cell":
            self.start_edit()
        return "break"

    def _on_right_click(self, event):
        self._on_click(event)
        try:
            self._ctx.tk_popup(event.x_root, event.y_root)
        finally:
            self._ctx.grab_release()

    def _on_key(self, event):
        if self._entry is not None or event.state & 0xC:
            return None
        k = event.keysym
        moves = {"Up": (-1, 0), "Down": (1, 0), "Left": (0, -1), "Right": (0, 1),
                 "Tab": (0, 1), "ISO_Left_Tab": (0, -1)}
        if k in moves:
            self.move(*moves[k])
            return "break"
        if k in ("Return", "KP_Enter", "F2"):
            self.start_edit()
            return "break"
        if k in ("Delete", "BackSpace"):
            self.clear_selected()
            return "break"
        if k == "Home":
            self.move_to(self.cur[0], 0)
            return "break"
        if k == "End":
            self.move_to(self.cur[0], self.model.ncols - 1)
            return "break"
        if event.char and event.char.isprintable():
            self.start_edit(initial=event.char)
            return "break"
        return None

    def move(self, dr, dc):
        r, c = self.cur
        r2 = max(0, r + dr)
        c2 = min(max(c + dc, 0), self.model.ncols - 1)
        if r2 >= self.model.nrows:
            try:
                self.model.ensure(r2 + 1, self.model.ncols)
            except ValueError as e:
                messagebox.showwarning("Quá lớn", str(e), parent=self)
                return
            self.refresh()
        self.move_to(r2, c2)

    def move_to(self, r, c):
        self.cur = [r, c]
        self.sel_col = None
        self._select_row_only(r)
        iid = str(r)
        if self.tree.exists(iid):
            self.tree.see(iid)
        self._update_info()
        self.after_idle(self._place_cursor)

    # ------------------------------------------------------------- sửa ô
    def start_edit(self, initial=None):
        self.commit_edit()
        r, c = self.cur
        iid = str(r)
        if not self.tree.exists(iid):
            return
        self.tree.see(iid)
        self.update_idletasks()
        bb = self.tree.bbox(iid, f"#{c + 1}")
        if not bb:
            return
        x, y, w, h = bb
        var = tk.StringVar(value=initial if initial is not None else self.model.rows[r][c])
        e = ttk.Entry(self.tree, textvariable=var)
        e.place(x=x, y=y, width=max(w, 70), height=h)
        e.focus_set()
        if initial is None:
            e.select_range(0, tk.END)
        e.icursor(tk.END)
        e.bind("<Return>", lambda ev: self.finish_edit(1, 0))
        e.bind("<KP_Enter>", lambda ev: self.finish_edit(1, 0))
        e.bind("<Tab>", lambda ev: self.finish_edit(0, 1))
        e.bind("<ISO_Left_Tab>", lambda ev: self.finish_edit(0, -1))
        e.bind("<Down>", lambda ev: self.finish_edit(1, 0))
        e.bind("<Up>", lambda ev: self.finish_edit(-1, 0))
        e.bind("<Escape>", lambda ev: self.cancel_edit())
        e.bind("<FocusOut>", lambda ev: self.commit_edit())
        self._entry, self._edit_var, self._edit_cell = e, var, (r, c)
        self._hide_cursor()

    def commit_edit(self):
        e = self._entry
        if e is None:
            return
        text = self._edit_var.get()
        r, c = self._edit_cell
        self._entry = None
        e.destroy()
        try:
            changed = self.model.set_cell(r, c, text)
        except ValueError as ex:
            messagebox.showwarning("Quá lớn", str(ex), parent=self)
            return
        if changed:
            self._cell_changed(r, c, text)
            self.notify()
        self.after_idle(self._place_cursor)

    def cancel_edit(self):
        e = self._entry
        self._entry = None
        if e is not None:
            e.destroy()
        self.tree.focus_set()
        self.after_idle(self._place_cursor)
        return "break"

    def finish_edit(self, dr, dc):
        self.commit_edit()
        self.tree.focus_set()
        self.move(dr, dc)
        return "break"

    def _cell_changed(self, r, c, text):
        iid = str(r)
        if self.tree.exists(iid):
            self.tree.set(iid, f"c{c}", text)
        if r == self.model.nrows - 1 and text.strip():     # nhập vào dòng cuối → thêm dòng trống
            self.model.ensure_tail()
            n = self.model.nrows - 1
            self.tree.insert("", "end", iid=str(n), text=str(n + 2), values=self.model.rows[n])

    # ------------------------------------------------------------- sao chép / dán / xoá
    def copy(self, cut=False):
        self.commit_edit()
        rows = self.selected_rows()
        if len(rows) > 1:
            text = self.model.copy_rows(rows)
        else:
            r, c = self.cur
            text = self.model.rows[r][c] if r < self.model.nrows and c < self.model.ncols else ""
        self.clipboard_clear()
        self.clipboard_append(text)
        if cut:
            self.clear_selected()
        return "break"

    def paste(self):
        self.commit_edit()
        try:
            text = self.clipboard_get()
        except tk.TclError:
            self.app._set_status("⚠ Clipboard đang trống", True)
            return "break"
        r, c = self.cur
        try:
            nr, nc = self.model.paste(r, c, text)
        except ValueError as e:
            messagebox.showwarning("Quá lớn", str(e), parent=self)
            return "break"
        if nr:
            self.model.ensure_tail()
            self.refresh()
            self.notify(immediate=True)
            self.app._set_status(f"✓ Đã dán {nr} dòng × {nc} cột vào worksheet")
        return "break"

    def clear_selected(self):
        self.commit_edit()
        rows = self.selected_rows()
        if len(rows) > 1:
            cells = [(r, c) for r in rows for c in range(self.model.ncols)]
        else:
            cells = [tuple(self.cur)]
        if self.model.clear_cells(cells):
            self.refresh()
            self.notify(immediate=True)

    def select_all(self):
        self.tree.selection_set(self.tree.get_children())
        return "break"

    # ------------------------------------------------------------- dòng / cột
    def _after_structure(self):
        self.model.ensure_tail()
        self.refresh()
        self.notify(immediate=True)
        self.tree.focus_set()          # để phím tắt dùng tiếp được sau khi bấm nút

    def add_row(self):
        self.commit_edit()
        try:
            at = self.model.insert_rows(self.cur[0] + 1)
        except ValueError as e:
            messagebox.showwarning("Quá lớn", str(e), parent=self)
            return
        self.cur[0] = at
        self._after_structure()

    def del_rows(self):
        self.commit_edit()
        rows = self.selected_rows() or [self.cur[0]]
        if self.model.delete_rows(rows):
            self.cur[0] = rows[0]
            self._after_structure()

    def _target_col(self):
        return self.sel_col if self.sel_col is not None else self.cur[1]

    def add_col(self):
        self.commit_edit()
        name = simpledialog.askstring("Thêm cột", "Tên cột mới (để trống = tự đặt):", parent=self)
        if name is None:
            return
        at = self._target_col() + 1
        try:
            self.model.insert_col(at, name)
        except ValueError as e:
            messagebox.showwarning("Quá lớn", str(e), parent=self)
            return
        self.cur[1], self.sel_col = at, None
        self._after_structure()

    def del_col(self):
        self.commit_edit()
        j = self._target_col()
        if self.model.ncols <= 1:
            messagebox.showinfo("Không xoá được", "Worksheet phải còn ít nhất một cột.", parent=self)
            return
        if not messagebox.askyesno("Xoá cột", f"Xoá cột “{self.model.cols[j]}”?", parent=self):
            return
        if self.model.delete_col(j):
            self.cur[1], self.sel_col = max(0, j - 1), None
            self._after_structure()

    def rename_col(self, j=None):
        self.commit_edit()
        j = self._target_col() if j is None else j
        new = simpledialog.askstring("Đổi tên cột", "Tên cột:", initialvalue=self.model.cols[j], parent=self)
        if new is None:
            return
        self.model.rename_col(j, new)
        self._after_structure()

    def sort(self, ascending):
        self.commit_edit()
        if self.model.sort_by(self._target_col(), ascending):
            self._after_structure()

    def clear_all(self):
        self.commit_edit()
        if messagebox.askyesno("Xoá dữ liệu", "Xoá toàn bộ dữ liệu trong worksheet? (có thể hoàn tác bằng Ctrl+Z)",
                               parent=self):
            self.model.clear_all()
            self.cur = [0, 0]
            self._after_structure()

    def new_blank(self):
        self.commit_edit()
        if messagebox.askyesno("Bảng trống mới",
                               "Tạo bảng trống mới? Dữ liệu hiện tại sẽ bị thay thế (có thể hoàn tác bằng Ctrl+Z).",
                               parent=self):
            self.model.snapshot()
            self.model.reset(keep_history=True)
            self.cur = [0, 0]
            self._after_structure()

    def paste_table(self):
        self.commit_edit()
        try:
            text = self.clipboard_get()
        except tk.TclError:
            self.app._set_status("⚠ Clipboard đang trống", True)
            return
        header = messagebox.askyesno("Dán thành bảng mới",
                                     "Dòng đầu tiên của dữ liệu đã dán là tên cột?", parent=self)
        try:
            done = self.model.load_text_table(text, header)
        except ValueError as e:
            messagebox.showwarning("Quá lớn", str(e), parent=self)
            return
        if done:
            self.cur = [0, 0]
            self._after_structure()

    def undo(self):
        self.commit_edit()
        if self.model.undo():
            self._after_structure()
        return "break"

    def redo(self):
        self.commit_edit()
        if self.model.redo():
            self._after_structure()
        return "break"

    # ------------------------------------------------------------- lưu
    def save_csv(self, delimiter):
        self.commit_edit()
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".csv",
                                            filetypes=[("CSV", "*.csv")])
        if path:
            self.model.save_csv(path, delimiter)
            self.app._set_status(f"✓ Đã lưu worksheet: {os.path.basename(path)}")

    def save_xlsx(self):
        self.commit_edit()
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            self.model.to_dataframe()[0].to_excel(path, index=False)
        except ImportError as e:
            messagebox.showerror("Thiếu thư viện", f"Cần cài openpyxl để lưu Excel:\n{e}\n\npip install openpyxl",
                                 parent=self)
            return
        self.app._set_status(f"✓ Đã lưu worksheet: {os.path.basename(path)}")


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
        self.geometry("1420x840")

        self.df = None
        self.plotted = False          # đã vẽ ít nhất 1 lần -> tự vẽ lại khi đổi tuỳ chọn
        self.overrides = {}           # màu người dùng chọn riêng cho từng nhóm
        self.edge_color = "#000000"
        self.out_color = "#d62728"
        self.rl_color = "#e31a1c"     # màu của đường kẻ đang soạn
        self.uniform_color = "#9ecae1"
        self.ref_lines = []           # danh sách đường kẻ tham chiếu
        self.group_orders = {}        # {tên cột: [các giá trị theo thứ tự người dùng đặt]}
        self.group_hidden = {}        # {tên cột: {các giá trị bị ẩn}}
        self.y_order = []             # thứ tự các biến Y khi vẽ nhiều biến
        self._loading = False         # True khi đang nạp profile (tạm tắt tự vẽ lại)
        self._pending_sel = None      # biến Y / nhóm của profile, áp dụng khi mở file
        self._tips = {}               # {trục: chú thích nổi khi di chuột}
        self._hover = {}              # {trục: dữ liệu hộp để hiện tooltip}
        self._col_cmbs = []           # các ô chọn cột (cập nhật khi mở file)
        self._notes, self._infos = [], []
        self._rules = {}              # {widget: quy tắc hiển thị}
        self._order = {}              # {khung cha: [(widget con, thông số pack)]}
        self._frame_set = set()
        self._unit_by_var = {}
        self._tab_frames = []
        self.sheet = SheetModel()       # dữ liệu worksheet (tồn tại suốt phiên làm việc)
        self.sheet_win = None
        self._sheet_df_ref = None       # DataFrame mà nội dung worksheet đang khớp
        self._sheet_info = {}
        self.sheet_auto = tk.BooleanVar(value=True)
        self._fonts = available_fonts()
        self._shown_keys = None
        self._auto_job = None
        self._fig_geom_cache = None
        self.swatches = {}
        self._attr_swatch = {}
        self.group_cmbs = []

        self._build_ui()
        self._default_profile = self.profile_to_dict()
        self.bind_all("<MouseWheel>", self._on_wheel)
        self.bind_all("<Button-4>", self._on_wheel)
        self.bind_all("<Button-5>", self._on_wheel)
        self.bind("<Control-s>", lambda e: self._ui_save())
        self.bind("<Control-S>", lambda e: self._ui_save())
        self.bind("<Control-o>", lambda e: self.open_file())
        self.bind("<Control-O>", lambda e: self.open_file())
        self.bind("<F5>", lambda e: self.draw())
        self.bind("<Control-Return>", lambda e: self.draw())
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
                if w.canvas.yview() != (0.0, 1.0):
                    w.canvas.yview_scroll(-1 if up else 1, "units")
                return
            if hasattr(self, "chart_view") and w is self.chart_view:
                if self.chart_view.yview() != (0.0, 1.0):
                    self.chart_view.yview_scroll(-1 if up else 1, "units")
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
            self._auto_job = self.after(160, self._run_auto)

    def _run_auto(self):
        self._auto_job = None
        if self.plotted and not self._loading:
            self.draw(silent=True)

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
        pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        pane.pack(fill=tk.BOTH, expand=True)
        self.main_pane = pane

        left = ttk.Frame(pane, padding=6)
        pane.add(left, weight=0)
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
        menu.add_separator()
        menu.add_command(label="↺ Khôi phục cài đặt mặc định", command=self._reset_defaults)
        mb.config(menu=menu)
        self.profile_var.trace_add("write", self._sync_auto_checkbox)

        nb = ttk.Notebook(left)
        nb.pack(fill=tk.BOTH, expand=True)
        self.nb = nb
        tabs = []
        for title in ("Dữ liệu", "Kiểu", "Giá trị", "Trục", "Đường", "Giao diện"):
            sf = ScrollFrame(nb, width=410)
            nb.add(sf, text=title)
            self._tab_frames.append(sf)
            tabs.append(sf.body)
        self._build_data_tab(tabs[0])
        self._build_style_tab(tabs[1])
        self._build_label_tab(tabs[2])
        self._build_axis_tab(tabs[3])
        self._build_ref_tab(tabs[4])
        self._build_look_tab(tabs[5])
        self._setup_visibility()

        self.btn_draw = ttk.Button(left, text="📊 Vẽ biểu đồ   (F5)", command=self.draw)
        self.btn_draw.pack(fill=tk.X, pady=(8, 4))
        btn_row = ttk.Frame(left)
        btn_row.pack(fill=tk.X)
        ttk.Button(btn_row, text="💾 Lưu ảnh", command=self.save_image).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        ttk.Button(btn_row, text="📋 Copy ảnh", command=self.copy_image).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0)
        )

        right = ttk.Frame(pane, padding=(4, 6, 8, 6))
        pane.add(right, weight=1)

        self.status = tk.StringVar(value="")
        self.lbl_status = ttk.Label(right, textvariable=self.status, foreground="gray")
        self.lbl_status.pack(side=tk.BOTTOM, anchor="w", fill=tk.X, pady=(4, 0))

        self.right_pane = ttk.PanedWindow(right, orient=tk.VERTICAL)
        self.right_pane.pack(fill=tk.BOTH, expand=True)

        chart_area = ttk.Frame(self.right_pane)
        self.right_pane.add(chart_area, weight=4)

        view_wrap = ttk.Frame(chart_area)
        view_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        view_wrap.rowconfigure(0, weight=1)
        view_wrap.columnconfigure(0, weight=1)
        self.chart_view = tk.Canvas(view_wrap, highlightthickness=0, bg="#e9ecef")
        self.chart_view.grid(row=0, column=0, sticky="nsew")
        self._chart_vsb = ttk.Scrollbar(view_wrap, orient="vertical", command=self.chart_view.yview)
        self._chart_hsb = ttk.Scrollbar(view_wrap, orient="horizontal", command=self.chart_view.xview)
        self.chart_view.configure(yscrollcommand=self._chart_vsb.set, xscrollcommand=self._chart_hsb.set)

        try:
            self.fig = Figure(figsize=(7, 4.5), dpi=100, layout="tight")
        except TypeError:      # matplotlib cũ
            self.fig = Figure(figsize=(7, 4.5), dpi=100)
        self.ax = self.fig.add_subplot(111)
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.chart_view)
        self._canvas_widget = self.canvas.get_tk_widget()
        self._canvas_win = self.chart_view.create_window(0, 0, window=self._canvas_widget, anchor="nw")
        self.chart_view.bind("<Configure>", lambda e: self._sync_fig_geometry())
        self.canvas.mpl_connect("motion_notify_event", self._on_hover)

        self._chart_menu = tk.Menu(self._canvas_widget, tearoff=0)
        self._chart_menu.add_command(label="📋 Copy ảnh   (Ctrl+Shift+C)", command=self.copy_image)
        self._chart_menu.add_command(label="💾 Lưu ảnh…", command=self.save_image)
        self._chart_menu.add_separator()
        self._chart_menu.add_command(
            label="📐 Tuỳ chỉnh kích thước hình…",
            command=lambda: self.nb.select(self._tab_frames[5]),
        )
        self._chart_menu.add_command(label="↺ Vẽ lại   (F5)", command=self.draw)
        self._canvas_widget.bind("<Button-3>", self._on_chart_right_click)

        self.toolbar = NavigationToolbar2Tk(self.canvas, chart_area)
        self.toolbar.update()

        stats_area = ttk.Frame(self.right_pane)
        self.right_pane.add(stats_area, weight=1)
        s_bar = ttk.Frame(stats_area)
        s_bar.pack(fill=tk.X, pady=(4, 2))
        ttk.Label(s_bar, text="Thống kê mô tả:").pack(side=tk.LEFT)
        self.lbl_stats_count = ttk.Label(s_bar, text="", foreground="gray")
        self.lbl_stats_count.pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(s_bar, text="📋 Copy bảng (Excel)", command=lambda: self.copy_stats(False)).pack(side=tk.RIGHT)

        tree_wrap = ttk.Frame(stats_area)
        tree_wrap.pack(fill=tk.BOTH, expand=True)
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)
        cols = ("Nhóm", "N", "Mean", "StDev", "Min", "Q1", "Median", "Q3", "Max")
        self.tree = ttk.Treeview(tree_wrap, columns=cols, show="headings", height=6)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=88 if c != "Nhóm" else 180, minwidth=55, anchor="center")
        tv_vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        tv_hsb = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=tv_vsb.set, xscrollcommand=tv_hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        tv_vsb.grid(row=0, column=1, sticky="ns")
        tv_hsb.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<Control-c>", lambda e: self.copy_stats(True))
        self.tree.bind("<Control-C>", lambda e: self.copy_stats(True))
        self._tree_menu = tk.Menu(self.tree, tearoff=0)
        self._tree_menu.add_command(label="📋 Copy toàn bộ bảng (Excel)", command=lambda: self.copy_stats(False))
        self._tree_menu.add_command(label="📋 Copy dòng đang chọn", command=lambda: self.copy_stats(True))
        self.tree.bind("<Button-3>", self._on_tree_right_click)
        self._sync_fig_geometry()

    # ---- Tab 1: Dữ liệu
    def _build_data_tab(self, t):
        bar = ttk.Frame(t)
        bar.pack(fill=tk.X)
        ttk.Button(bar, text="📂 Mở file", command=self.open_file).pack(side=tk.LEFT, expand=True, fill=tk.X)
        ttk.Button(bar, text="📝 Worksheet (nhập / sửa dữ liệu)", command=self.open_worksheet).pack(
            side=tk.LEFT, expand=True, fill=tk.X, padx=(4, 0))
        self.lbl_file = ttk.Label(t, text="Chưa có dữ liệu – mở file hoặc nhập vào Worksheet",
                                  wraplength=370, foreground="gray")
        self.lbl_file.pack(fill=tk.X, pady=(4, 10))

        ttk.Label(t, text="Loại biểu đồ:").pack(anchor="w")
        self.chart_type = self._var(tk.StringVar, "Boxplot")
        ttk.Combobox(t, textvariable=self.chart_type, state="readonly",
                     values=list(CHARTS)).pack(fill=tk.X)
        self.lbl_hint = ttk.Label(t, text=CHART_HINTS["box"], foreground="gray", wraplength=360)
        self.lbl_hint.pack(anchor="w", pady=(2, 10))
        self.chart_type.trace_add("write", self._update_hint)

        y_hdr = ttk.Frame(t)
        y_hdr.pack(fill=tk.X)
        ttk.Label(y_hdr, text="Biến cần vẽ (Y) – Ctrl/Shift để chọn nhiều:").pack(side=tk.LEFT)
        ttk.Button(y_hdr, text="Bỏ", width=4,
                   command=lambda: self._select_all_list(self.lst_y, False)).pack(side=tk.RIGHT)
        ttk.Button(y_hdr, text="Tất cả", width=6,
                   command=lambda: self._select_all_list(self.lst_y, True)).pack(side=tk.RIGHT, padx=(0, 2))
        self.lst_y = tk.Listbox(t, selectmode=tk.EXTENDED, height=8, exportselection=False)
        self.lst_y.pack(fill=tk.X)
        self.lst_y.bind("<<ListboxSelect>>", self._auto)
        self.btn_yorder = ttk.Button(t, text="↕ Thứ tự các biến Y (khi chọn nhiều)",
                                     command=self._open_y_order)
        self.btn_yorder.pack(fill=tk.X, pady=(4, 0))
        self._reg(self.btn_yorder, ALL_CH - {"pareto", "pie", "control"})

        self.x_block = self._block(t, pady=(8, 0))
        x_hdr = ttk.Frame(self.x_block)
        x_hdr.pack(fill=tk.X)
        ttk.Label(x_hdr, text="Biến X – Ctrl/Shift để chọn nhiều:").pack(side=tk.LEFT)
        ttk.Button(x_hdr, text="Bỏ", width=4,
                   command=lambda: self._select_all_list(self.lst_x, False)).pack(side=tk.RIGHT)
        ttk.Button(x_hdr, text="Tất cả", width=6,
                   command=lambda: self._select_all_list(self.lst_x, True)).pack(side=tk.RIGHT, padx=(0, 2))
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

        ttk.Label(t, text="Tiêu đề biểu đồ:").pack(anchor="w", pady=(12, 0))
        self.title_var = self._var(tk.StringVar, "")
        self.ent_title = ttk.Entry(t, textvariable=self.title_var)
        self.ent_title.pack(fill=tk.X)
        self.ent_title.bind("<Return>", lambda e: self.draw(silent=True))

    # ---- Tab 2: Kiểu dáng
    def _build_style_tab(self, t):
        f = ttk.LabelFrame(t, text="Màu hộp / nhóm (bấm ô màu để đổi)", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Bảng màu:")
        self.palette_var = tk.StringVar(value="Pastel")
        ttk.Combobox(r, textvariable=self.palette_var, values=list(PALETTES),
                     state="readonly", width=22).pack(side=tk.LEFT, padx=6)
        self.palette_var.trace_add("write", self._on_palette)

        r_uni = ttk.Frame(f)
        r_uni._is_row = True
        r_uni.pack(fill=tk.X, pady=(4, 0))
        self.uniform_color_on = tk.BooleanVar(value=False)
        self.uniform_color_on.trace_add("write", self._on_uniform_toggle)
        self.uniform_color = "#9ecae1"
        ttk.Checkbutton(
            r_uni, text="Dùng 1 màu cho tất cả:", variable=self.uniform_color_on
        ).pack(side=tk.LEFT)
        self.sw_uniform = tk.Label(
            r_uni, width=3, relief="solid", bd=1, bg=self.uniform_color, cursor="hand2"
        )
        self.sw_uniform.pack(side=tk.LEFT, padx=(6, 4))
        self.sw_uniform.bind("<Button-1>", self._pick_uniform_color)
        self._attr_swatch["uniform_color"] = self.sw_uniform
        ttk.Button(
            r_uni, text="↺ Theo bảng", width=11, command=self._reset_box_colors
        ).pack(side=tk.RIGHT)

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
        self.lbl_width_val = ttk.Label(r, text="0.70", width=4, foreground="gray")
        self.lbl_width_val.pack(side=tk.RIGHT)
        self.width_var.trace_add(
            "write",
            lambda *_: self.lbl_width_val.config(text=f"{self.width_var.get():.2f}"),
        )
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
        r._is_row = True          # để ẩn/hiện cả hàng (ô tick + hình đánh dấu trung bình)
        r.pack(fill=tk.X)
        ttk.Checkbutton(r, text="Hiện trung bình", variable=self.var_mean).pack(side=tk.LEFT)
        self.mean_shape = self._var(tk.StringVar, "Kim cương (◆)")
        ttk.Combobox(r, textvariable=self.mean_shape, values=list(MARKERS),
                     state="readonly", width=16).pack(side=tk.LEFT, padx=6)
        self.var_points = self._var(tk.BooleanVar, False)
        self.var_notch = self._var(tk.BooleanVar, False)
        self.hide_caps = self._var(tk.BooleanVar, False)
        self.var_horizontal = self._var(tk.BooleanVar, False)
        for text, var in [
            ("Hiện các điểm dữ liệu", self.var_points),
            ("Notch (khoảng tin cậy median)", self.var_notch),
            ("Ẩn nắp râu (whisker cap)", self.hide_caps),
            ("Vẽ nằm ngang", self.var_horizontal),
        ]:
            ttk.Checkbutton(f, text=text, variable=var).pack(anchor="w")

        f = ttk.LabelFrame(t, text="Nhãn & đường nối", padding=6)
        f.pack(fill=tk.X)
        self.show_n = self._var(tk.BooleanVar, False)
        self.label_rows = self._var(tk.BooleanVar, False)
        for text, var in [
            ("Hiện N dưới mỗi hộp", self.show_n),
            ("Gắn nhãn ngoại lai bằng số dòng (như Excel)", self.label_rows),
        ]:
            ttk.Checkbutton(f, text=text, variable=var).pack(anchor="w")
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
        check("Bar: hiển thị giá trị dọc (90°)", "bar_label_vert", False)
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
        self.val_label_vert = self._var(tk.BooleanVar, False)
        ttk.Checkbutton(f, text="Hiển thị giá trị dọc (xoay 90°)", variable=self.val_label_vert).pack(
            anchor="w", pady=(2, 0))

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
        ttk.Button(r, text="↺ Tự động", width=9, command=self._reset_y_range).pack(side=tk.RIGHT)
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
        r = self._row(f, "Xoay số trên trục (độ):")
        self.yrot = self._var(tk.IntVar, 0)
        ttk.Spinbox(r, from_=0, to=90, increment=15, width=5, state="readonly",
                    textvariable=self.yrot).pack(side=tk.LEFT, padx=6)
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
        ttk.Entry(r, textvariable=self.xmin, width=7).pack(side=tk.LEFT, padx=(4, 8))
        ttk.Label(r, text="Max:").pack(side=tk.LEFT)
        self.xmax = self._var(tk.StringVar, "")
        ttk.Entry(r, textvariable=self.xmax, width=7).pack(side=tk.LEFT, padx=4)
        ttk.Button(r, text="↺", width=3, command=self._reset_x_range).pack(side=tk.RIGHT)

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
    # ---- Tab 6: Giao diện & xuất ảnh
    def _build_look_tab(self, t):
        f = ttk.LabelFrame(t, text="Giao diện biểu đồ", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Phông chữ:")
        self.font_name = self._var(tk.StringVar, FONT_DEFAULT)
        ttk.Combobox(r, textvariable=self.font_name, state="readonly", width=24,
                     values=self._fonts).pack(side=tk.LEFT, padx=6)
        self.hover_on = tk.BooleanVar(value=True)
        self.hover_on.trace_add("write", lambda *_: self._clear_tips() if not self.hover_on.get() else None)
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

        f = ttk.LabelFrame(t, text="Kích thước hình vẽ", padding=6)
        f.pack(fill=tk.X, pady=8)
        self.export_custom = tk.BooleanVar(value=False)
        self.fig_live_size = tk.BooleanVar(value=True)
        self.export_custom.trace_add("write", self._on_fig_size_changed)
        self.fig_live_size.trace_add("write", self._on_fig_size_changed)
        ttk.Checkbutton(f, text="Dùng kích thước cố định (Rộng × Cao cm)",
                        variable=self.export_custom).pack(anchor="w")
        ttk.Checkbutton(f, text="Xem đúng kích thước trên màn hình",
                        variable=self.fig_live_size).pack(anchor="w")
        r = self._row(f, "Rộng (cm):")
        self.export_w = tk.DoubleVar(value=16.0)
        self.export_h = tk.DoubleVar(value=10.0)
        self.export_w.trace_add("write", self._on_fig_size_changed)
        self.export_h.trace_add("write", self._on_fig_size_changed)
        sp_w = ttk.Spinbox(r, from_=4, to=80, increment=1, width=6, textvariable=self.export_w)
        sp_w.pack(side=tk.LEFT, padx=(6, 10))
        ttk.Label(r, text="Cao (cm):").pack(side=tk.LEFT)
        sp_h = ttk.Spinbox(r, from_=3, to=80, increment=1, width=6, textvariable=self.export_h)
        sp_h.pack(side=tk.LEFT, padx=6)
        ttk.Button(r, text="⇄", width=3, command=self._swap_fig_size).pack(side=tk.LEFT, padx=(2, 0))
        for sp in (sp_w, sp_h):
            sp.bind("<Return>", lambda e: self._on_fig_size_changed())
            sp.bind("<FocusOut>", lambda e: self._on_fig_size_changed())

        pr = ttk.Frame(f)
        pr._decor = True
        pr.pack(fill=tk.X, pady=(4, 2))
        ttk.Label(pr, text="Nhanh:").pack(side=tk.LEFT)
        for pw, ph, label in ((12, 8, "12×8"), (16, 10, "16×10"), (20, 12, "20×12"), (12, 12, "12×12")):
            ttk.Button(pr, text=label, width=6,
                       command=lambda w=pw, h=ph: self._apply_fig_preset(w, h)).pack(side=tk.LEFT, padx=2)
        self.lbl_fig_size = ttk.Label(f, text="", foreground="gray", wraplength=340)
        self.lbl_fig_size._decor = True
        self.lbl_fig_size.pack(anchor="w", pady=(2, 0))

        f = ttk.LabelFrame(t, text="Xuất & Copy ảnh", padding=6)
        f.pack(fill=tk.X)
        r = self._row(f, "Độ phân giải (DPI):")
        self.export_dpi = tk.IntVar(value=300)
        self.export_dpi.trace_add("write", lambda *_: self._update_fig_size_label())
        ttk.Spinbox(r, from_=72, to=1200, increment=50, width=6, textvariable=self.export_dpi).pack(side=tk.LEFT, padx=6)
        self.export_transp = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Nền trong suốt", variable=self.export_transp).pack(anchor="w")
        ttk.Label(f, text="Lưu ra PNG, PDF, SVG, TIFF, JPG, EPS hoặc bấm Copy ảnh (Ctrl+Shift+C) để dán vào Word/PowerPoint.",
                  foreground="gray", wraplength=340).pack(anchor="w", pady=(4, 0))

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
        self._fig_geom_cache = None
        self._sync_fig_geometry()
        label = f"“{name}”" if name else ""
        if self.df is None:
            self._set_status(f"✓ Đã nạp profile {label} – hãy mở file dữ liệu để vẽ".replace("  ", " "))
            return
        ch = CHARTS.get(self.chart_type.get(), "box")
        if self._selected_ys() or (self.plotted and ch in ("pareto", "pie")):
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
        if self.uniform_color_on.get():
            self._loading = True
            try:
                self.uniform_color_on.set(False)
            finally:
                self._loading = False
        self._update_swatches()
        self._auto()

    def _on_uniform_toggle(self, *_):
        if self._loading:
            return
        self._update_swatches()
        self._auto()

    def _pick_uniform_color(self, _e=None):
        c = colorchooser.askcolor(color=self.uniform_color, parent=self)[1]
        if c:
            self._set_color_attr("uniform_color", c)
            if not self.uniform_color_on.get():
                self._loading = True
                try:
                    self.uniform_color_on.set(True)
                finally:
                    self._loading = False
            self._update_swatches()
            self._auto()

    def _reset_box_colors(self):
        self.overrides.clear()
        if self.uniform_color_on.get():
            self._loading = True
            try:
                self.uniform_color_on.set(False)
            finally:
                self._loading = False
        self._update_swatches()
        self._auto()

    def _color_for(self, key):
        if self.uniform_color_on.get():
            return self.uniform_color
        if key in self.overrides:
            return self.overrides[key]
        pal = PALETTES.get(self.palette_var.get(), PALETTES["Pastel"])
        keys = self._shown_keys or [key]
        idx = keys.index(key) if key in keys else 0
        return pal[idx % len(pal)]

    def _update_swatches(self):
        for k, sw in self.swatches.items():
            sw.config(bg=self._color_for(k))

    def _pick_color(self, key):
        c = colorchooser.askcolor(color=self._color_for(key), parent=self)[1]
        if c:
            if self.uniform_color_on.get():
                prev = self.uniform_color
                for k in (self._shown_keys or []):
                    if k != key:
                        self.overrides.setdefault(k, prev)
                self._loading = True
                try:
                    self.uniform_color_on.set(False)
                finally:
                    self._loading = False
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

    # ------------------------------------------------------------- Dữ liệu
    def open_file(self, path=None):
        if path is None:
            path = filedialog.askopenfilename(
                filetypes=[("Dữ liệu", "*.csv *.xlsx *.xls"), ("Tất cả", "*.*")]
            )
        if not path:
            return
        try:
            df = read_table_file(path)
        except ImportError as e:
            messagebox.showerror("Thiếu thư viện",
                                 f"Cần cài thêm thư viện để đọc file này:\n{e}\n\nVí dụ: pip install openpyxl")
            return
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không đọc được file:\n{e}")
            return
        self._adopt_df(df, f"{os.path.basename(path)}  ({len(df)} dòng)", reset=True)
        self._sheet_df_ref = None
        self._reload_sheet_from_df()

    @staticmethod
    def _schema(df):
        """Cấu trúc cột (tên + loại: số / ngày / chữ) – để biết khi nào phải làm mới danh sách biến."""
        if df is None:
            return None

        def kind(col):
            if pd.api.types.is_bool_dtype(col):
                return "t"
            if pd.api.types.is_numeric_dtype(col):
                return "n"
            return "d" if pd.api.types.is_datetime64_any_dtype(col) else "t"

        return tuple((str(c), kind(df[c])) for c in df.columns)

    def _adopt_df(self, df, label, reset=True):
        """Dùng df làm dữ liệu vẽ. reset=True: dữ liệu mới hoàn toàn; False: giữ lại biến đã chọn nếu cột còn."""
        sel = None if reset else self.profile_to_dict()["selection"]
        was_plotted = self.plotted
        pending = self._pending_sel if reset else None
        self.df = df
        self.lbl_file.config(text=label, foreground="black")
        self.lst_y.delete(0, tk.END)
        for col in df.select_dtypes(include="number").columns:
            self.lst_y.insert(tk.END, col)
        self.plotted = False
        if reset and pending is None:
            self.group_orders.clear()
            self.group_hidden.clear()
            self.y_order = []
            self.overrides.clear()
        self._shown_keys = None
        for cmb in self.group_cmbs:
            cmb.set(NONE)
        self._refresh_col_cmbs()
        self.lst_x.selection_clear(0, tk.END)
        for v in (self.colorvar, self.sizevar, self.panelvar):
            v.set(NONE)
        self._rebuild_groups()
        if pending is not None:       # profile đã nạp trước khi có dữ liệu
            self._pending_sel = None
            missing = self._apply_selection(pending)
            if self._selected_ys():
                self.draw(silent=True)
            if missing:
                self._set_status("⚠ Không thấy cột: " + ", ".join(missing), True)
        elif sel is not None:
            missing = self._apply_selection(sel)
            if was_plotted and self._selected_ys():
                self.draw(silent=True)
            if missing:
                self._set_status("⚠ Không còn cột: " + ", ".join(missing), True)

    # ------------------------------------------------------------- Worksheet
    def _sheet_alive(self):
        try:
            return self.sheet_win is not None and bool(self.sheet_win.winfo_exists())
        except tk.TclError:
            return False

    def open_worksheet(self):
        if self._sheet_alive():
            self.sheet_win.lift()
            self.sheet_win.focus_force()
            return
        if self.df is not None and self.df is not self._sheet_df_ref:
            try:
                self.sheet.load_df(self.df)
            except ValueError as e:
                messagebox.showinfo("Dữ liệu quá lớn để sửa trực tiếp", str(e))
                return
            self._sheet_df_ref = self.df
        self.sheet_win = WorksheetWindow(self)

    def _reload_sheet_from_df(self):
        """File mới được mở: nếu cửa sổ worksheet đang mở thì nạp lại nội dung."""
        if not self._sheet_alive():
            return
        try:
            self.sheet.load_df(self.df)
        except ValueError as e:
            messagebox.showinfo("Dữ liệu quá lớn để sửa trực tiếp", str(e))
            self.sheet_win.destroy()
            self.sheet_win = None
            return
        self._sheet_df_ref = self.df
        self.sheet_win.cur = [0, 0]
        self._sheet_info = self.sheet.to_dataframe()[1]
        self.sheet_win.refresh()

    def _sheet_changed(self):
        """Worksheet vừa được sửa: chuyển thành DataFrame và cập nhật biểu đồ."""
        df, info = self.sheet.to_dataframe()
        self._sheet_info = info
        self._apply_sheet_df(df)
        return info

    def _apply_sheet_df(self, df):
        label = f"📝 Worksheet – {len(df)} dòng × {len(df.columns)} cột"
        same = self.df is not None and self._schema(self.df) == self._schema(df)
        self._sheet_df_ref = df
        if same:                      # chỉ đổi giá trị: giữ nguyên mọi lựa chọn, vẽ lại nếu đang có biểu đồ
            self.df = df
            self.lbl_file.config(text=label, foreground="black")
            self._auto()
        else:
            self._adopt_df(df, label, reset=self.df is None)

    # ----------------------------------------------------- QoL & Kích thước hình
    def _select_all_list(self, lb, select=True):
        if select:
            lb.selection_set(0, tk.END)
        else:
            lb.selection_clear(0, tk.END)
        self._auto()

    def _reset_y_range(self):
        self._loading = True
        try:
            self.ymin.set("")
            self.ymax.set("")
            self.ystep.set("")
        finally:
            self._loading = False
        self._auto()

    def _reset_x_range(self):
        self._loading = True
        try:
            self.xmin.set("")
            self.xmax.set("")
        finally:
            self._loading = False
        self._auto()

    def _reset_defaults(self):
        if not messagebox.askyesno(
            "Khôi phục mặc định",
            "Đặt lại toàn bộ tuỳ chọn biểu đồ về mặc định? (Dữ liệu và biến đã chọn được giữ nguyên)",
        ):
            return
        d = json.loads(json.dumps(self._default_profile))
        d["selection"] = self.profile_to_dict()["selection"]
        self.apply_profile(d)
        self._set_status("✓ Đã khôi phục cài đặt mặc định")

    def _on_chart_right_click(self, event):
        try:
            self._chart_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self._chart_menu.grab_release()

    def _on_tree_right_click(self, event):
        try:
            self._tree_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self._tree_menu.grab_release()

    def copy_stats(self, selected_only=False):
        rows = self.tree.selection() if selected_only else ()
        if not rows:
            rows = self.tree.get_children()
        if not rows:
            self._set_status("⚠ Chưa có bảng thống kê để copy", True)
            return "break"
        cols = list(self.tree["columns"])
        lines = ["\t".join(cols)]
        for iid in rows:
            vals = self.tree.item(iid, "values")
            lines.append("\t".join(str(v) for v in vals))
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        self._set_status(f"✓ Đã copy {len(rows)} dòng thống kê (Ctrl+V vào Excel)")
        return "break"

    def _clear_tips(self):
        changed = False
        for tp in self._tips.values():
            if tp.get_visible():
                tp.set_visible(False)
                changed = True
        if changed:
            self.canvas.draw_idle()

    def _safe_dim(self, var, default, lo=2.0, hi=100.0):
        try:
            v = float(str(var.get()).replace(",", "."))
            if not math.isfinite(v) or v <= 0:
                return default
            return max(lo, min(hi, v))
        except (tk.TclError, ValueError):
            return default

    def _safe_dpi(self):
        try:
            return max(50, min(1200, int(self.export_dpi.get())))
        except (tk.TclError, ValueError):
            return 300

    def _apply_fig_preset(self, w_cm, h_cm):
        self._loading = True
        try:
            self.export_w.set(float(w_cm))
            self.export_h.set(float(h_cm))
            self.export_custom.set(True)
        finally:
            self._loading = False
        self._on_fig_size_changed()

    def _swap_fig_size(self):
        w_cm = self._safe_dim(self.export_w, 16.0)
        h_cm = self._safe_dim(self.export_h, 10.0)
        self._apply_fig_preset(h_cm, w_cm)

    def _update_fig_size_label(self):
        if not hasattr(self, "lbl_fig_size"):
            return
        w_cm = self._safe_dim(self.export_w, 16.0)
        h_cm = self._safe_dim(self.export_h, 10.0)
        dpi = self._safe_dpi()
        if not self.export_custom.get():
            self.lbl_fig_size.config(text="Đang dùng: Tự co giãn vừa khung cửa sổ")
        else:
            pw = int(round(w_cm / 2.54 * dpi))
            ph = int(round(h_cm / 2.54 * dpi))
            mode_txt = "Xem đúng tỷ lệ" if self.fig_live_size.get() else "Xem vừa khung"
            self.lbl_fig_size.config(text=f"{mode_txt}: {w_cm:g} × {h_cm:g} cm  |  Xuất @{dpi} DPI: {pw} × {ph} px")

    def _on_fig_size_changed(self, *_):
        self._update_fig_size_label()
        if not self._loading:
            self._sync_fig_geometry()
            if self.plotted:
                self._auto()

    def _sync_fig_geometry(self):
        if not hasattr(self, "chart_view"):
            return
        self._update_fig_size_label()
        vw = self.chart_view.winfo_width()
        vh = self.chart_view.winfo_height()
        if vw < 20 or vh < 20:
            return
        custom_live = bool(self.export_custom.get() and self.fig_live_size.get())
        if not custom_live:
            self._chart_hsb.grid_remove()
            self._chart_vsb.grid_remove()
            key = ("fit", vw, vh)
            if self._fig_geom_cache != key:
                self._fig_geom_cache = key
                self.chart_view.coords(self._canvas_win, 0, 0)
                self.chart_view.itemconfigure(self._canvas_win, width=vw, height=vh)
                self.chart_view.configure(scrollregion=(0, 0, vw, vh))
            return
        w_cm = self._safe_dim(self.export_w, 16.0)
        h_cm = self._safe_dim(self.export_h, 10.0)
        dpi = float(self.fig.get_dpi() or 100.0)
        w_px = max(120, int(round(w_cm / 2.54 * dpi)))
        h_px = max(100, int(round(h_cm / 2.54 * dpi)))
        if w_px > vw:
            self._chart_hsb.grid(row=1, column=0, sticky="ew")
        else:
            self._chart_hsb.grid_remove()
        if h_px > vh:
            self._chart_vsb.grid(row=0, column=1, sticky="ns")
        else:
            self._chart_vsb.grid_remove()
        x = max(0, (vw - w_px) // 2)
        y = max(0, (vh - h_px) // 2)
        key = ("fixed", vw, vh, w_px, h_px, x, y)
        if self._fig_geom_cache != key:
            self._fig_geom_cache = key
            self.chart_view.coords(self._canvas_win, x, y)
            self.chart_view.itemconfigure(self._canvas_win, width=w_px, height=h_px)
            self.chart_view.configure(scrollregion=(0, 0, max(vw, w_px), max(vh, h_px)))
            self.fig.set_size_inches(w_cm / 2.54, h_cm / 2.54, forward=False)
            self.canvas.draw_idle()

    # ------------------------------------------------------------------ Vẽ
    def draw(self, *_args, silent=False):
        if not isinstance(silent, bool):   # được gọi từ sự kiện tk
            silent = True
        if self._auto_job is not None:
            self.after_cancel(self._auto_job)
            self._auto_job = None
        ch = CHARTS.get(self.chart_type.get(), "box")
        if self.df is not None and not self._selected_ys() and ch not in ("pareto", "pie", "heatmap", "matrix"):
            if self.lst_y.size() == 1:
                self.lst_y.selection_set(0)
        try:
            self._draw(silent)
        except Exception as e:
            if silent:
                self._set_status(f"⚠ Lỗi khi vẽ: {e}", True)
            else:
                messagebox.showerror("Lỗi khi vẽ", str(e))

    def _draw(self, silent):
        """Vẽ trong một rc_context: phông chữ chỉ áp dụng cho lần vẽ này."""
        font = self.font_name.get()
        with matplotlib.rc_context():
            if font != FONT_DEFAULT and font in self._fonts:
                matplotlib.rcParams["font.family"] = [font, "DejaVu Sans"]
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
        name = self.chart_type.get()
        self.lbl_hint.config(text=CHART_HINTS.get(CHARTS.get(name, "box"), ""))
        if hasattr(self, "btn_draw"):
            self.btn_draw.config(text=f"📊 Vẽ {name}   (F5)")

    def _refresh_col_cmbs(self):
        vals = self._group_values()
        for cmb in (*self._col_cmbs, *self.group_cmbs):
            cmb.config(values=vals)
        self.lst_x.delete(0, tk.END)
        for col in (self.df.columns if self.df is not None else []):
            self.lst_x.insert(tk.END, col)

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
            units = len(panels)

        if self.export_custom.get() and self.fig_live_size.get():
            w_cm = self._safe_dim(self.export_w, 16.0)
            h_cm = self._safe_dim(self.export_h, 10.0)
            self.fig.set_size_inches(w_cm / 2.54, h_cm / 2.54, forward=False)
            self._sync_fig_geometry()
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
        multi_y = bool(gs) and len(ycols) > 1 and ch not in ("pareto", "pie", "heatmap", "matrix")
        return dict(chart=ch, ycols=ycols, gs=gs, df=df, xcol=xs[0] if xs else None,
                    xcols=xs, pairs=pairs, multi_y=multi_y, **opts)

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
        rank = {g: self._ranks(g, self.df[g].dropna().unique()) for g in gs}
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
        rank = {g: self._ranks(g, self.df[g].dropna().unique()) for g in gs}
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

        if not gs:
            for i, y in enumerate(ycols, start=1):
                ser = df[y].dropna()
                vals = ser.to_numpy()
                if len(vals):
                    boxes.append(dict(vals=vals, rows=ser.index.to_numpy(), label=y, pos=i, ckey=y))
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
                ser = sub.loc[pick(sub, gs, key), y]
                vals = ser.to_numpy()
                if len(vals):
                    boxes.append(dict(vals=vals, rows=ser.index.to_numpy(),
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
                ser = sub.loc[pick(sub, cols, vk), y]
                vals = ser.to_numpy()
                if len(vals):
                    boxes.append(dict(vals=vals, rows=ser.index.to_numpy(),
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

        if ch == "box":
            bp = ax.boxplot(
                [b["vals"] for b in boxes], positions=positions, widths=width,
                notch=self.var_notch.get(), showmeans=self.var_mean.get(),
                showcaps=not self.hide_caps.get(),
                patch_artist=True, manage_ticks=False, **orient,
                boxprops=dict(edgecolor=ec, linewidth=lw),
                whiskerprops=dict(color=ec, linewidth=lw),
                capprops=dict(color=ec, linewidth=lw),
                medianprops=dict(color=ec, linewidth=lw + 0.5),
                meanprops=dict(marker=MARKERS.get(self.mean_shape.get(), "D"), markerfacecolor="white",
                               markeredgecolor=ec, markersize=7),
                flierprops=dict(marker=MARKERS.get(self.out_shape.get(), "o"), markerfacecolor=self.out_color,
                                markeredgecolor=self.out_color, markersize=int(self.out_size.get()),
                                linestyle="none"),
            )
            for patch, b in zip(bp["boxes"], boxes):
                patch.set_facecolor(self._color_for(b["ckey"]))
        elif ch == "violin":
            for b in boxes:
                v, pos, col = b["vals"], b["pos"], self._color_for(b["ckey"])
                bodies = violin_bodies(v, pos, width)
                for body in bodies:
                    body.set_facecolor(col)
                    body.set_edgecolor(ec)
                    body.set_alpha(0.75)
                    body.set_linewidth(lw)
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
                    ax.plot(*sc1(pos, float(np.mean(v))), marker=MARKERS.get(self.mean_shape.get(), "D"),
                            mfc="white", mec=ec, ms=7, ls="none", zorder=4)
        elif ch == "strip":
            for b in boxes:
                v, pos, col = b["vals"], b["pos"], self._color_for(b["ckey"])
                jit = np.clip(rng.normal(pos, 0.12 * width, size=len(v)), pos - width / 2, pos + width / 2)
                ax.scatter(*sc(jit, v), s=cm["pt"] ** 2, color=col, alpha=cm["alpha"],
                           edgecolors=darker(col), linewidths=0.5, zorder=3)
                med = float(np.median(v))
                ax.plot(*sc([pos - width * 0.4, pos + width * 0.4], [med, med]),
                        color=ec, lw=lw * 1.6, zorder=4)
                if self.var_mean.get():
                    ax.plot(*sc1(pos, float(np.mean(v))), marker=MARKERS.get(self.mean_shape.get(), "D"),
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
            if self.bar_labels.get():
                bar_rot = 90 if self.bar_label_vert.get() else 0
                ax.bar_label(cont, labels=[f"{h_:.{cm['dec']}f}" for h_ in heights],
                             padding=4, fontsize=max(tick_fs - 1, 6), rotation=bar_rot, clip_on=False)
                if bar_rot == 90:
                    ax.margins(y=0.14) if vert else ax.margins(x=0.14)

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
                self._annotate(b["pos"], b["vals"], width / 2, vert)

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
                    group=dict(boxes=boxes, multi_n=multi_n), stats=[(b["label"], b["vals"]) for b in boxes])

    # ------------------------------------------- phân phối: hist, kde, ecdf, qq
    def _panel_dist(self, ax, c, panel, keys):
        ch = c["chart"]
        cm = self._common()
        ec, lw = cm["ec"], cm["lw"]
        series = []
        for s in self._series_in_panel(c, panel, keys):
            ser = pd.to_numeric(s["df"][s["y"]], errors="coerce").dropna()
            if len(ser):
                series.append(dict(label=s["label"], vals=ser.to_numpy(float), rows=ser.index.to_numpy()))
        if not series:
            return dict(empty=True)
        allv = np.concatenate([s["vals"] for s in series])
        y_name = series[0]["label"] if (len(series) == 1 and not c["gs"]) else panel["ycols"][0] if c["gs"] else "Giá trị"
        info = dict(allv=allv, stats=[(s["label"], s["vals"]) for s in series], val_label=y_name,
                    vert_val=ch == "qq", rot=False)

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
                v = s["vals"]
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
            zr = (float(z.min()), float(z.max())) if z.notna().any() else None
        if sv:
            q = pd.to_numeric(full[sv], errors="coerce")
            sr = (float(q.min()), float(q.max())) if q.notna().any() else None
        cmap = get_cmap(self.cmap_name.get())
        series = self._series_in_panel(c, panel, keys)
        ys_all, stats, eqs = [], [], []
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
                    oth_numeric=True, stats=stats)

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
        return dict(vert_val=True, val_label=y, oth_label=xcol, allv=yv, rot=True, oth_numeric=True,
                    stats=[(y, yv)])

    # ---------------------------------------------------------------- đường
    def _panel_line(self, ax, c, panel, keys):
        xcol = c["xcol"]
        series = self._series_in_panel(c, panel, keys)
        ys_all, stats = [], []
        cat_labels, kinds = None, set()
        win = int(self.line_smooth.get())
        for s in series:
            y, col = s["y"], self._color_for(s["label"])
            cols = list(dict.fromkeys(([xcol] if xcol else []) + [y]))
            d = s["df"][cols].dropna(subset=[y])
            yv = pd.to_numeric(d[y], errors="coerce")
            d = d[yv.notna()]
            yv = yv[yv.notna()].to_numpy(float)
            if not len(yv):
                continue
            rows = d.index.to_numpy()
            if xcol:
                xv, kind = self._xvalues(d[xcol])
                if kind == "cat":
                    codes, uniques = pd.factorize(d[xcol])
                    xv, cat_labels = codes.astype(float), list(uniques)
                else:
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
        if not ys_all:
            return dict(empty=True)
        if cat_labels:
            idx = np.unique(np.linspace(0, len(cat_labels) - 1, min(len(cat_labels), 25)).astype(int))
            ax.set_xticks(idx, [str(cat_labels[i]) for i in idx])
        y_name = panel["ycols"][0] if (c["gs"] or len(panel["ycols"]) == 1) else "Giá trị"
        return dict(vert_val=True, val_label=y_name, oth_label=xcol or "Số thứ tự",
                    allv=np.concatenate(ys_all), rot=True, oth_numeric=(kinds == {"num"}),
                    stats=stats)

    # ------------------------------------------------------- control chart (I)
    def _panel_control(self, ax, c, panel):
        cm = self._common()
        xcol, y = panel.get("xcol") or c["xcol"], panel["ycols"][0]
        cols = list(dict.fromkeys(([xcol] if xcol else []) + [y]))
        d = panel["df"][cols].dropna(subset=[y])
        yv = pd.to_numeric(d[y], errors="coerce")
        d = d[yv.notna()]
        v = yv[yv.notna()].to_numpy(float)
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
        parts = []
        if out.any():
            parts.append(f"{int(out.sum())} điểm vượt giới hạn")
        if run_pts.any():
            parts.append(f"{int(run_pts.sum())} điểm thuộc chuỗi ≥ 9 cùng phía")
        if parts:
            self._infos.append("Control chart: " + ", ".join(parts))
        if xcol and len(d) == n:
            idx = np.unique(np.linspace(0, n - 1, min(n, 20)).astype(int))
            ax.set_xticks(idx + 1, [str(d[xcol].iloc[i]) for i in idx])
        return dict(vert_val=True, val_label=y, oth_label=xcol or "Quan sát", allv=v, rot=True,
                    oth_numeric=not xcol, stats=[(y, v)], refs=False)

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
        for xi, cv_ in zip(x, cum.values):
            ax2.text(xi, min(cv_ + 3, 103), f"{cv_:.0f}%", ha="center", fontsize=max(cm["tick_fs"] - 2, 6),
                     color="#c62828")
        vlabel = "Số lượng" if not ycol else f"Tổng {ycol}"
        return dict(vert_val=True, val_label=vlabel, oth_label=" / ".join(c["gs"]), allv=tab.values.astype(float),
                    rot=True, refs=False, stats=[])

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
        return dict(plain=True, vert_val=True, stats=[])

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
        return dict(plain=True, vert_val=True, stats=stats)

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
            edges = np.histogram_bin_edges(pd.to_numeric(df[cols[i]], errors="coerce").dropna(), bins="auto")
            for j in range(n):
                ax = axs[i][j]
                for lab, sub in series:
                    col = self._color_for(lab)
                    if i == j:
                        v = pd.to_numeric(sub[cols[i]], errors="coerce").dropna().to_numpy(float)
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
        yrot = int(self.yrot.get())
        x_rot = rot if vv else yrot
        y_rot = yrot if vv else rot
        ax.tick_params(axis="x", labelrotation=x_rot)
        ax.tick_params(axis="y", labelrotation=y_rot)
        if 0 < x_rot < 90:
            for lab in ax.get_xticklabels():
                lab.set_ha("right")
                lab.set_rotation_mode("anchor")
        if 0 < y_rot <= 90:
            for lab in ax.get_yticklabels():
                lab.set_va("center")

        beyond = 0.0
        g = info.get("group")
        if g and g["multi_n"] >= 2 and not self.hide_xtick.get():
            beyond = self._draw_group_levels(g["boxes"], g["multi_n"], vv, tick_fs, rot)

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

    # ----------------------------------------------- chú giải, tiêu đề
    def _legend_info(self, c, ctx):
        ch = c["chart"]
        if ch in GROUP_CHARTS:
            st = ctx["st"]
            if not st["c_col"]:
                return None
            return st["c_col"], [(k, self._color_for(k)) for k in st["color_keys"]]
        if ch in ("hist", "kde", "ecdf", "qq", "scatter", "line"):
            keys = ctx["keys"]
            if len(keys) < 2 or (ch == "scatter" and (c["colorvar"] or (not c["gs"] and len(c["pairs"]) > 1))):
                return None
            return (" / ".join(c["gs"]) if c["gs"] else "Biến"), \
                [(lab, self._color_for(lab)) for lab, _ in keys]
        return None

    def _draw_legend(self, axes, legend, lay):
        if not legend or self.hide_legend.get():
            return
        title, entries = legend
        handles = [Patch(facecolor=col, edgecolor=self.edge_color, label=lab)
                   for lab, col in entries]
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

    # ----------------------------------------- Nhãn nhiều tầng trên trục nhóm
    def _draw_group_levels(self, boxes, n, vert, fs, rot=0):
        """Vẽ các tầng nhóm phía trên (gs[0..n-2]) bên dưới/ bên trái trục. Trả về bề dày thêm (pt)."""
        ax = self.ax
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
    def _annotate(self, pos, vals, half, vert):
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
        val_rot = self.val_label_vert.get()
        if vert != val_rot:   # khoảng cách tối thiểu giữa 2 nhãn theo chiều dòng chữ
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
            kw = dict(fontsize=fs, clip_on=False, rotation=90 if val_rot else 0)
            if where == POS_CENTER:
                x, y = (pos, ty) if vert else (ty, pos)
                self.ax.text(x, y, txt, ha="center", va="center", zorder=5,
                             bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.75),
                             **kw)
            elif vert:
                if where == POS_RIGHT:
                    self.ax.text(pos + off, ty, txt, ha="left", va="center", **kw)
                else:
                    self.ax.text(pos - off, ty, txt, ha="right", va="center", **kw)
            else:
                if where == POS_RIGHT:
                    self.ax.text(ty, pos + off, txt, ha="center", va="bottom", **kw)
                else:
                    self.ax.text(ty, pos - off, txt, ha="center", va="top", **kw)

    def _on_hover(self, event):
        if not self.hover_on.get():
            self._clear_tips()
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
        if hasattr(self, "lbl_stats_count"):
            self.lbl_stats_count.config(text=f"({len(labels)} nhóm)" if labels else "")

    # ----------------------------------------------------------------- Lưu & Copy
    def _export_figure(self, target, **extra_kw):
        """Render biểu đồ ra đường dẫn file hoặc buffer với kích thước/DPI hiện tại."""
        self._clear_tips()
        dpi = self._safe_dpi()
        kw = dict(dpi=dpi, transparent=bool(self.export_transp.get()), **extra_kw)
        old = self.fig.get_size_inches().copy()
        try:
            if self.export_custom.get():
                w_cm = float(str(self.export_w.get()).replace(",", "."))
                h_cm = float(str(self.export_h.get()).replace(",", "."))
                if w_cm <= 0 or h_cm <= 0:
                    raise ValueError("Kích thước phải lớn hơn 0")
                self.fig.set_size_inches(w_cm / 2.54, h_cm / 2.54, forward=False)
            else:
                kw["bbox_inches"] = "tight"
            self.fig.savefig(target, **kw)
        finally:
            self.fig.set_size_inches(*old, forward=False)
            self._fig_geom_cache = None
            self._sync_fig_geometry()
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
            dib = bmp_buf.getvalue()[14:]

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
