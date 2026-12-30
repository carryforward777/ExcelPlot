# -*- coding: utf-8 -*-
"""曲线工作簿 11 · 表格与平滑线散点图。离线运行，Python 3.9+。
运行依赖：PySide6、pyqtgraph、openpyxl、numpy、scipy。
运行 python ExcelPlot_V11.py [工作簿路径]，可直接把文件拖到窗口。
"""

import csv, zipfile, xml.etree.ElementTree as ET, json, gzip
from dataclasses import asdict
import math
import os
import re
import sys
import tempfile
from dataclasses import dataclass, replace, field
from pathlib import Path

import numpy as np
import openpyxl as xl
from openpyxl.utils import get_column_letter as letter, range_boundaries
from openpyxl.cell import WriteOnlyCell
from scipy.interpolate import PchipInterpolator
from PySide6 import QtCore as C, QtGui as G, QtWidgets as W
from PySide6.QtCore import Qt
from PySide6.QtSvg import QSvgRenderer
from pyqtgraph.functions import arrayToQPath

# 颜色成对定义，不混用系统的文字色和应用的背景色。
LIGHT = dict(
    bg="#ffffff",
    base="#f5f7f9",
    head="#edf1f4",
    fg="#182532",
    sub="#465b6b",
    line="#c5d0d8",
    grid="#dde4ea",
    muted="#697885",
    accent="#096b51",
    hover="#e6edf1",
    on="#d9f1e7",
    active="#04583f",
    primary="#08704f",
    primarytext="#ffffff",
    sel="#ffe5b8",
    selfg="#693000",
    danger="#aa3027",
    curve="#176bcc",
    hit="#c44c00",
    edge="#93a5b1",
)
DARK = dict(
    bg="#1c2026",
    base="#22282f",
    head="#2a313b",
    fg="#f1f5f9",
    sub="#c0cbd5",
    line="#495563",
    grid="#343e49",
    muted="#9fabb8",
    accent="#81e2bf",
    hover="#35414f",
    on="#184d40",
    active="#a2f4d4",
    primary="#8de5bf",
    primarytext="#092c21",
    sel="#604021",
    selfg="#ffebba",
    danger="#ffafa5",
    curve="#72b6ff",
    hit="#ffb344",
    edge="#738498",
)
T = LIGHT
ICONS = {
    "open": "M3 18V5h7l2 3h9v3M3 19h16l3-8H6z",
    "save": "M4 4h13l3 3v13H4z M8 4v6h8V4M8 20v-6h8v6",
    "undo": "M9 5L3 11l6 6 M4 11h10q7 0 7 8",
    "redo": "M15 5l6 6-6 6 M20 11H10q-7 0-7 8",
    "trash": "M3 6h18 M9 6V3h6v3 M6 6l1 15h10l1-15 M10 10v7 M14 10v7",
    "grid": "M3 4h18v16H3z M3 9h18M3 14h18 M9 4v16",
    "split": "M3 4h18v16H3z M11 4v16M3 9h8M3 14h8M13 14l3-5 3 3",
    "chart": "M3 3v17h18 M5 15C8 15 7 7 10 7S13 17 16 13l5-9",
    "light": "M17 12a5 5 0 1 1-10 0 5 5 0 1 1 10 0 M12 2v2M2 12h2M12 20v2M20 12h2M5 5l1.5 1.5M19 19l-1.5-1.5M5 19l1.5-1.5M19 5l-1.5 1.5",
    "dark": "M21 14A9 9 0 0 1 10 3a9 9 0 1 0 11 11z",
    "help": "M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0 M9 9a3 3 0 1 1 5 2.3Q12 12 12 14M12 17v.3",
    "search": "M17 10a7 7 0 1 1-14 0 7 7 0 1 1 14 0 M15 15l6 6",
    "prev": "M6 15l6-6 6 6",
    "next": "M6 9l6 6 6-6",
    "float": "M14 4h6v6 M20 4l-9 9 M10 5H4v15h15v-6",
    "settings": "M3 6h4m4 0h10M3 12h11m4 0h3M3 18h4m4 0h10M7 4h4v4H7zM14 10h4v4h-4zM7 16h4v4H7z",
    "pan": "M2 12h20M12 2v20 M5 9l-3 3 3 3 M19 9l3 3-3 3 M9 5l3-3 3 3 M9 19l3 3 3-3",
    "box": "M4 9V4h5m6 0h5v5m0 6v5h-5M9 20H4v-5 M2 17l8-7 4 4 8-8",
    "zoom": "M17 10a7 7 0 1 1-14 0 7 7 0 1 1 14 0 M15 15l6 6M7 10h6M10 7v6",
    "plus": "M5 12h14M12 5v14",
    "minus": "M5 12h14",
    "full": "M9 4H4v5M15 4h5v5M4 15v5h5M20 15v5h-5",
    "png": "M3 4h18v16H3zM3 17l6-6 5 5 3-3 4 4M17 8a1.4 1.4 0 1 1-2.8 0 1.4 1.4 0 1 1 2.8 0",
    "close": "M6 6l12 12M6 18L18 6",
}


def icon(name, color=None):
    data = (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
        '<path d="%s" stroke="%s" fill="none" stroke-width="1.8" '
        'stroke-linejoin="round" stroke-linecap="round"/></svg>'
        % (ICONS[name], color or T["fg"])
    )
    pix = G.QPixmap(48, 48)
    pix.fill(Qt.transparent)
    p = G.QPainter(pix)
    QSvgRenderer(data.encode()).render(p)
    p.end()
    return G.QIcon(pix)


def theme(dark):
    global T
    T = DARK if dark else LIGHT
    app = W.QApplication.instance()
    pal = G.QPalette()
    R = G.QPalette.ColorRole
    colors = dict(
        Window="base",
        WindowText="fg",
        Base="bg",
        AlternateBase="head",
        Text="fg",
        Button="base",
        ButtonText="fg",
        ToolTipBase="bg",
        ToolTipText="fg",
        Highlight="on",
        HighlightedText="active",
        PlaceholderText="muted",
        Light="base",
        Mid="line",
        Midlight="head",
        Dark="edge",
        Link="accent",
        BrightText="fg",
        Shadow="line",
    )
    for role, key in colors.items():
        pal.setColor(getattr(R, role), G.QColor(T[key]))
    for role in (R.WindowText, R.Text, R.ButtonText):
        pal.setColor(G.QPalette.Disabled, role, G.QColor(T["muted"]))
    app.setPalette(pal)
    app.setStyleSheet(
        """
    QWidget {color:%(fg)s; font-size:13px;}
    QMainWindow,QDialog,QWidget#strip,QWidget#footer,QWidget#plain {background:%(base)s;}
    QWidget#paper,QFrame#paper,QScrollArea,QAbstractItemView,QTextBrowser {background:%(bg)s;color:%(fg)s;}
    QWidget#top {background:%(bg)s; border-bottom:1px solid %(line)s;}
    QLabel {background:transparent;border:0;}
    QLabel#sub {color:%(sub)s;} QLabel#heading {font-size:16px;font-weight:600;}
    QLabel#big {font-size:23px;font-weight:600;} QLabel#bad {color:%(danger)s;}
    QLabel#count {color:%(active)s;background:%(on)s;padding:3px 7px;border-radius:4px;}
    QPushButton {color:%(fg)s;background:transparent;border:1px solid transparent;
          border-radius:5px;min-height:28px;padding:0 7px;}
    QPushButton:hover {background:%(hover)s;} QPushButton:pressed {background:%(on)s;}
    QPushButton:checked {background:%(on)s;color:%(active)s;font-weight:600;}
    QPushButton#border {background:%(bg)s;border-color:%(line)s;padding:0 11px;}
    QPushButton#border:hover {border-color:%(accent)s;}
    QPushButton#primary {background:%(primary)s;color:%(primarytext)s;padding:0 13px;font-weight:600;}
    QPushButton#primary:hover {border-color:%(fg)s;}
    QPushButton#remove {color:%(danger)s;} QPushButton:disabled,QPushButton#remove:disabled {color:%(muted)s;}
    QPushButton#small {padding:0 4px;}
    QPushButton:focus {border:1px solid %(accent)s;}
    QLineEdit,QComboBox,QSpinBox,QDoubleSpinBox,QTextBrowser {background:%(bg)s;color:%(fg)s;
       border:1px solid %(line)s;border-radius:4px;min-height:26px;padding:0 7px;
       selection-background-color:%(on)s;selection-color:%(active)s;}
    QLineEdit:focus,QComboBox:focus,QSpinBox:focus,QDoubleSpinBox:focus {border:1px solid %(accent)s;}
    QTableView {background:%(bg)s;color:%(fg)s;gridline-color:%(grid)s;border:0;
       selection-background-color:%(on)s;selection-color:%(active)s;}
    QTableView::item {padding:0 5px;} QTableView::item:selected {background:%(on)s;color:%(active)s;}
    QTableView::item:focus {border:1px solid %(accent)s;}
    QTableView QLineEdit {min-height:0;border-radius:0;}
    QHeaderView::section,QTableCornerButton::section {background:%(head)s;color:%(sub)s;border:0;
       border-bottom:1px solid %(line)s;border-right:1px solid %(line)s;padding:3px;}
    QHeaderView::section:checked {background:%(on)s;color:%(active)s;}
    QSplitter::handle {background:%(line)s;} QSplitter::handle:hover {background:%(accent)s;}
    QFrame#divider {background:%(line)s;border:none;}
    QTabWidget::pane {border:1px solid %(line)s;background:%(bg)s;}
    QTabBar::tab {background:%(base)s;color:%(sub)s;padding:7px 15px;border-bottom:2px solid transparent;}
    QTabBar::tab:selected {background:%(bg)s;color:%(active)s;border-bottom-color:%(accent)s;font-weight:600;}
    QToolTip,QMenu {background:%(bg)s;color:%(fg)s;border:1px solid %(line)s;padding:5px;}
    QMenu::item {padding:6px 18px;} QMenu::item:selected {background:%(on)s;color:%(active)s;}
    QCheckBox {min-height:26px;spacing:7px;} QCheckBox:disabled,QLineEdit:disabled {color:%(muted)s;}
    """
        % T
    )
    for w in app.allWidgets():
        if isinstance(w, W.QPushButton) and getattr(w, "glyph", ""):
            tint = T.get(
                {"primary": "primarytext", "remove": "danger"}.get(w.objectName(), "fg")
            )
            w.setIcon(icon(w.glyph, tint))


def button(text, fn, tip="", glyph="", kind=""):
    b = W.QPushButton(text)
    b.setAutoDefault(False)
    b.setObjectName(kind)
    b.setAccessibleName(text or tip)
    b.setToolTip(tip or text)
    b.glyph = glyph
    if glyph:
        b.setIcon(
            icon(
                glyph,
                T.get({"primary": "primarytext", "remove": "danger"}.get(kind, "fg")),
            )
        )
        b.setIconSize(C.QSize(17, 17))
    b.clicked.connect(lambda checked=False: fn())
    return b


def label(text, kind="", wrap=False):
    w = W.QLabel(str(text))
    w.setTextFormat(Qt.PlainText)
    w.setObjectName(kind)
    w.setWordWrap(wrap)
    return w


def layout(parent, vertical=False, margins=(0, 0, 0, 0), gap=0):
    h = (W.QVBoxLayout if vertical else W.QHBoxLayout)(parent)
    h.setContentsMargins(*margins)
    h.setSpacing(gap)
    return h


def strip(box, kind="strip", margins=(10, 5, 10, 5), gap=4):
    row = W.QWidget()
    row.setObjectName(kind)
    box.addWidget(row)
    return layout(row, False, margins, gap)


def divider(box, vertical=False):
    w = W.QFrame()
    w.setObjectName("divider")
    if vertical:
        w.setFixedSize(1, 20)
    else:
        w.setFixedHeight(1)
    box.addWidget(w)


def line(text="", hint=""):
    e = W.QLineEdit(text)
    e.setPlaceholderText(hint)
    return e


class VisibleCheck(W.QCheckBox):
    # 深色外观下也要看清未勾选的方框。
    def paintEvent(self, event):
        p = G.QPainter(self)
        p.setRenderHint(G.QPainter.Antialiasing)
        y = (self.height() - 16) // 2
        p.setPen(
            G.QPen(
                G.QColor(
                    T["accent"] if self.hasFocus() or self.isChecked() else T["edge"]
                ),
                1.5,
            )
        )
        p.setBrush(G.QColor(T["primary"] if self.isChecked() else T["bg"]))
        p.drawRoundedRect(C.QRectF(1, y, 15, 15), 3, 3)
        if self.isChecked():
            p.setPen(G.QPen(G.QColor(T["primarytext"]), 2))
            p.drawPolyline(
                G.QPolygonF(
                    [C.QPointF(4, y + 7), C.QPointF(7, y + 10.5), C.QPointF(13, y + 4)]
                )
            )
        p.setPen(G.QColor(T["fg"]))
        p.drawText(
            self.rect().adjusted(24, 0, 0, 0),
            Qt.AlignVCenter | Qt.AlignLeft,
            self.text(),
        )
        p.end()

    def sizeHint(self):
        sz = super().sizeHint()
        return C.QSize(
            max(sz.width(), self.fontMetrics().horizontalAdvance(self.text()) + 30),
            max(26, sz.height()),
        )


def check(text, value):
    b = VisibleCheck(text)
    b.setChecked(value)
    return b


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v)
    return str(v)


def num(v):
    try:
        x = float(v)
        return x if math.isfinite(x) else math.nan
    except (ValueError, TypeError, OverflowError):
        return math.nan


def get(row, c):
    return row[c] if 0 <= c < len(row) else None


def addr(c, r):
    return letter(c + 1) + str(r + 1)


def area(c, r, b, t):
    return addr(c, r) + ":" + addr(b, t)


def bounds(s, n, m):
    s = s.strip().upper().replace("$", "").replace("：", ":")
    try:
        if not re.fullmatch(r"[A-Z]{1,3}[0-9]+(:[A-Z]{1,3}[0-9]+)?", s):
            raise ValueError
        a, r, b, t = range_boundaries(s)
    except (ValueError, TypeError):
        raise ValueError("请输入单元格或矩形区域，例如 K2 或 B2:DR301。")
    if not (1 <= a <= b <= m and 1 <= r <= t <= n):
        raise ValueError("范围超出了当前工作表，或起点在终点之后。")
    return a - 1, r - 1, b - 1, t - 1


@dataclass
class Source:
    name: int
    xrow: int
    a: int
    r: int
    b: int
    t: int
    real: bool = True

    mode: int = 0  # 0 按行，1 按列，2 按标识分组
    stride: int = 1
    group: int = -1
    start: int = -1
    columns: tuple = ()

    def names(self):
        if self.name < 0:
            return ""
        return (
            area(self.a, self.name, self.b, self.name)
            if self.mode == 1
            else area(self.name, self.r, self.name, self.t)
        )

    def horiz(self):
        offset = (
            self.start if self.start >= 0 else (self.a if self.mode == 0 else self.r)
        )
        if self.mode == 0:
            return area(offset, self.xrow, offset + self.b - self.a, self.xrow)
        return area(self.xrow, offset, self.xrow, offset + self.t - self.r)

    def data(self):
        return area(self.a, self.r, self.b, self.t)


@dataclass
class Style:
    boxplot: bool = False
    boxmean: bool = False
    boxmedian: bool = True
    boxrule: int = 0
    boxwidth: int = 56
    boxorder: int = 0
    boxdigits: int = -1
    boxout: bool = True
    boxcount: bool = False
    title: str = "开合曲线"
    xlabel: str = "角度（°）"
    ylabel: str = "测量值"
    smooth: bool = True
    grid: bool = True
    legend: bool = True
    dots: bool = False
    showx: bool = True
    showy: bool = True
    width: float = 1.0
    color: str = ""
    xmin: str = ""
    xmax: str = ""
    ymin: str = ""
    ymax: str = ""

    xmajor: str = ""
    xminor: str = ""
    ymajor: str = ""
    yminor: str = ""
    xdigits: int = -1
    ydigits: int = -1
    minorgrid: bool = False
    xgrid: bool = True
    ygrid: bool = True
    lines: bool = True
    position: str = "下方"
    multicolor: bool = True
    exclude: str = ""
    labels: str = "关闭"
    marker: int = 4
    dash: int = 0
    low: str = ""
    high: str = ""
    hidden: tuple = ()
    names: dict = field(default_factory=dict)
    colors: dict = field(default_factory=dict)
    standards: dict = field(default_factory=dict)


COLORS = [
    "#2979ce",
    "#cf4747",
    "#138c71",
    "#9461ca",
    "#be7b16",
    "#1596ab",
    "#ce518e",
    "#6f8960",
    "#605dc6",
    "#a56746",
]


def id_col(row, default=-1):
    return next(
        (
            i
            for i, v in enumerate(row)
            if fmt(v).strip().upper()
            in (
                "SN",
                "S/N",
                "产品编号",
                "序列号",
                "编号",
                "ID",
                "样本编号",
                "样品编号",
                "SERIAL NUMBER",
            )
        ),
        default,
    )


def proposals(rows, m):
    if len(rows) < 2 or m < 1:
        return []
    result = []
    headers = []
    for i, row in enumerate(rows[:-1]):
        if not row or not any(isinstance(z, str) and z.strip() for z in row[:12]):
            continue
        labels = {fmt(v).strip(): j for j, v in enumerate(row) if v is not None}
        sn = id_col(row)
        if sn < 0 and i and (rows[i - 1] or len(labels) < max(2, m // 2)):
            continue
        if sn >= 0 and "测点序号" in labels and "测量值" in labels:
            g = labels.get("状态", -1)
            y = labels["测量值"]
            result.append(
                (
                    Source(
                        sn,
                        labels["测点序号"],
                        y,
                        i + 1,
                        y,
                        len(rows) - 1,
                        True,
                        2,
                        1,
                        g,
                    ),
                    Style(
                        title="按编号分组" + (" · 区分状态" if g >= 0 else ""),
                        xlabel="测点序号",
                        smooth=False,
                    ),
                )
            )
            if g >= 0:
                result.append(
                    (
                        replace(result[-1][0], real=False),
                        Style(title="各状态从零对齐", xlabel="组内序号", smooth=False),
                    )
                )
                result.append(
                    (
                        replace(result[-1][0], real=True, group=-1),
                        Style(title="按编号连续绘制", xlabel="测点序号", smooth=False),
                    )
                )
            continue
        if not any(math.isfinite(num(v)) for v in rows[i + 1]):
            continue
        if i and rows[i - 1] and sn < 0:
            continue
        end = i + 1
        while end + 1 < len(rows) and rows[end + 1] and id_col(rows[end + 1]) < 0:
            end += 1
        if not headers:
            headers.append((i, end, sn))
        runs = []
        st = None
        for j, v in enumerate(row + [None]):
            if math.isfinite(num(v)):
                if st is None:
                    st = j
            elif st is not None:
                if j - st >= 2:
                    runs.append((st, j - 1))
                st = None
        for a, b in sorted(runs, key=lambda t: t[0] - t[1])[:4]:
            if b - a >= 2 and num(row[a]) == num(row[a + 1]):
                seq = np.array([num(get(z, a)) for z in rows[i + 1 : end + 1]])
                if (
                    len(seq)
                    and (seq >= 1).all()
                    and (seq == np.floor(seq)).all()
                    and (np.diff(seq) > 0).all()
                ):
                    a += 1
            if not any(math.isfinite(num(v)) for v in rows[i + 1][a : b + 1]):
                continue
            turn = num(row[a]) == num(row[b])
            res = Source(sn if sn >= 0 else (0 if a else -1), i, a, i + 1, b, end)
            result.append(
                (
                    res,
                    Style(
                        title="折返曲线" if turn else "按行绘图",
                        xlabel="横坐标",
                        multicolor=False,
                    ),
                )
            )
            # 两个交错的测量通道共用同一组角度，保留原表采集顺序。
            if (
                (b - a + 1) % 2 == 0
                and b - a >= 5
                and all(row[j] == row[j + 1] for j in range(a, b, 2))
            ):
                for k in (0, 1):
                    title = fmt(get(rows[i - 1], a + k)) if i else ""
                    title = re.sub(r"^\d+(?:\.\d+)?", "", title) or f"通道 {k + 1}"
                    result.append(
                        (
                            replace(res, a=a + k, b=b - 1 + k, stride=2),
                            Style(
                                title=title + " · 隔列取值",
                                xlabel="横坐标",
                                multicolor=False,
                            ),
                        )
                    )
        if len(result) > 32:
            break
    if result:
        return result
    if headers:
        i, end, sn = headers[0]
        row = rows[i]
        seq = next(
            (
                j
                for j, v in enumerate(row)
                if fmt(v) in ("样本序号", "序号", "序列", "X", "x", "时间点")
            ),
            None,
        )
        start = max(sn + 1 if sn >= 0 else 0, 1 if seq == 0 else 0)
        numeric = [
            j
            for j in range(start, len(row))
            if row[j] is not None
            and not isinstance(get(rows[i + 1], j), bool)
            and math.isfinite(num(get(rows[i + 1], j)))
            and fmt(row[j]).lower() not in ("cycle", "源行号")
        ]
        if numeric:
            a = numeric[0]
            b = a
            while b + 1 in numeric:
                b += 1
            if seq is None and a == 0 and sn < 0 and b > 0:
                seq = 0
                a += 1
            result.append(
                (
                    Source(i, seq or 0, a, i + 1, b, end, seq is not None, 1),
                    Style(
                        title="按列绘图",
                        xlabel=fmt(row[seq]) if seq is not None else "记录序号",
                        smooth=False,
                    ),
                )
            )
    if (
        not result
        and rows[0]
        and len(rows) > 1
        and all(math.isfinite(num(c)) for c in rows[0])
    ):
        result.append(
            (
                Source(-1, 0, int(m > 1), 0, m - 1, len(rows) - 1, m > 1, 1),
                Style(title="按列绘图", xlabel="横坐标", smooth=False),
            )
        )
    return result


def detect(rows, m):
    presets = proposals(rows, m)
    return presets[0][0] if presets else None


@dataclass
class Sheet:
    rows: list
    past: list = field(default_factory=list)
    future: list = field(default_factory=list)

    def __post_init__(self):
        self.m = max(map(len, self.rows), default=0)
        self.charts = proposals(self.rows, self.m)
        self.freeze = (0, 0)
        self.hr = self.hc = ()
        self.original = 0
        self.groups = {}
        self.labels = {}
        self.activate(0)

    def activate(self, i):
        self.number = i
        self.src, self.style = (
            self.charts[i]
            if self.charts
            else (None, Style(title="新建图表", xlabel="横坐标"))
        )

    def sync(self):
        if self.charts:
            self.charts[self.number] = (self.src, self.style)

    def name(self, r):
        s = self.src
        return (
            fmt(get(self.rows[r], s.name if s and s.mode != 1 else 0))
            or f"第 {r + 1} 行"
        )

    def label(self, k):
        k = int(k)
        s = self.src
        if str(k) in self.style.names:
            return self.style.names[str(k)]
        if s.mode == 1:
            return (fmt(get(self.rows[s.name], k)) if s.name >= 0 else "") or letter(
                k + 1
            ) + " 列"
        return self.labels.get(k) or self.name(k)

    def color(self, k):
        k = int(k)
        s = self.src
        return (
            self.style.colors.get(str(k))
            or self.style.color
            or self.style.standards.get(str(k))
            or (
                COLORS[(k - (s.a if s.mode == 1 else s.r)) % len(COLORS)]
                if self.style.multicolor
                else T["curve"]
            )
        )


def read_charts(path, sheets):
    # 只读包内散点图的本地单元格引用，不计算公式或跟随外链。
    with zipfile.ZipFile(path) as z:
        files = [n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
        for filename in sorted(
            files, key=lambda s: int(re.search(r"(\d+)\.xml", s)[1])
        ):
            try:
                root = ET.fromstring(z.read(filename))
                for e in root.iter():
                    e.tag = e.tag.rsplit("}", 1)[-1]

                def val(e, p, d=""):
                    v = e.find(p)
                    return v.get("val", d) if v is not None else d

                def title(e):
                    return "".join(t.text or "" for t in e.findall("title//t"))

                def ref(v):
                    sheet, area_ = v.rsplit("!", 1)
                    sheet = sheet.strip("'").replace("''", "'")
                    sh = sheets[sheet]
                    return sheet, bounds(area_, len(sh.rows), sh.m)

                plot = root.find("chart/plotArea/scatterChart")
                if plot is None:
                    continue
                ser = plot.findall("ser")
                xs = [ref(e.findtext("xVal//f")) for e in ser]
                ys = [ref(e.findtext("yVal//f")) for e in ser]
                sn, (xa, xr, xb, xt) = xs[0]
                if any(x != xs[0] for x in xs) or any(y[0] != sn for y in ys):
                    continue
                sh = sheets[sn]
                row = xr == xt
                a, r, b, t = ys[0][1]
                if row:
                    if (
                        r != t
                        or b - a != xb - xa
                        or any(v != (a, r + i, b, r + i) for i, (_, v) in enumerate(ys))
                    ):
                        continue
                    t += len(ys) - 1
                    src = Source(
                        id_col(sh.rows[xr], 0 if a else -1),
                        xr,
                        a,
                        r,
                        b,
                        t,
                        True,
                        0,
                        start=xa,
                    )
                else:
                    if (
                        a != b
                        or xa != xb
                        or t - r != xt - xr
                        or any(v != (a + i, r, a + i, t) for i, (_, v) in enumerate(ys))
                    ):
                        continue
                    b += len(ys) - 1
                    src = Source(r - 1, xa, a, r, b, t, True, 1, start=xr)
                item = ser[0]
                marks = val(item, "marker/symbol", "none") != "none"
                lines = (
                    item.find("spPr/ln/noFill") is None
                    and val(plot, "scatterStyle") != "marker"
                )
                style = Style(
                    title=title(root.find("chart")) or f"散点图 {sh.original + 1}",
                    xlabel="横坐标",
                    dots=marks,
                    lines=lines,
                    smooth=val(item, "smooth") in ("1", "true"),
                    marker=int(val(item, "marker/size", "4")),
                    position={"r": "右侧", "t": "上方", "l": "左侧", "b": "下方"}.get(
                        val(root, "chart/legend/legendPos"), "下方"
                    ),
                )
                for i, entry in enumerate(ser):
                    idx = str(r + i if row else a + i)
                    name = entry.findtext("tx/v")
                    if name:
                        style.names[idx] = name
                    color = val(entry, "spPr/ln/solidFill/srgbClr")
                    if re.fullmatch("[0-9A-Fa-f]{6}", color):
                        style.standards[idx] = "#" + color
                for k, axis in zip("xy", root.findall("chart/plotArea/valAx")):
                    if title(axis):
                        setattr(style, k + "label", title(axis))
                    for key, tag in [
                        ("min", "scaling/min"),
                        ("max", "scaling/max"),
                        ("major", "majorUnit"),
                        ("minor", "minorUnit"),
                    ]:
                        v = val(axis, tag)
                        if math.isfinite(num(v)) and (
                            key in ("min", "max") or num(v) > 0
                        ):
                            setattr(style, k + key, v)
                sh.charts.insert(sh.original, (src, style))
                sh.original += 1
                sh.activate(0)
            except (
                ValueError,
                IndexError,
                TypeError,
                KeyError,
                AttributeError,
                ET.ParseError,
            ):
                continue


def save_project(path, sheets, current):
    fd, tmp = tempfile.mkstemp(dir=str(path.parent))
    os.close(fd)
    try:
        data = {}
        for name, sh in sheets.items():
            sh.sync()
            data[name] = dict(
                rows=sh.rows,
                table_width=sh.m,
                active=sh.number,
                imported=sh.original,
                frozen=sh.freeze,
                hiddenrows=sh.hr,
                hiddencols=sh.hc,
                charts=[[asdict(z), asdict(st)] for z, st in sh.charts],
            )
        with gzip.open(tmp, "wt", encoding="utf-8") as f:
            json.dump(
                dict(version=1, current=current, sheets=data),
                f,
                ensure_ascii=False,
                default=str,
                separators=(",", ":"),
            )
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def read_project(path):
    with gzip.open(path, "rt", encoding="utf-8") as f:
        data = json.load(f)
    if data["version"] != 1:
        raise ValueError("不支持的工程版本。")
    sheets = {}
    for name, obj in data["sheets"].items():
        sh = Sheet(obj["rows"])
        width = obj.get("table_width", sh.m)
        if type(width) == int and sh.m <= width <= 18278:
            sh.m = width
        sh.charts = []
        for spec, properties in obj["charts"]:
            src = Source(**spec)
            src.columns = tuple(src.columns)
            if src.columns and (
                src.mode != 1
                or any(type(c) != int or not 0 <= c < sh.m for c in src.columns)
            ):
                raise ValueError("工程列号无效")
            style = Style(**properties)
            if (
                src.mode not in (0, 1, 2)
                or src.stride < 1
                or style.position not in ["上方", "下方", "左侧", "右侧"]
                or style.dash not in range(3)
            ):
                raise ValueError("图表配置无效")
            if not (0 <= src.r <= src.t < len(sh.rows) and 0 <= src.a <= src.b < sh.m):
                raise ValueError("工程数据范围无效。")
            for k in "xy":
                for suffix in ("min", "max", "major", "minor"):
                    txt = getattr(style, k + suffix)
                    if txt and (
                        not math.isfinite(num(txt))
                        or suffix in ("major", "minor")
                        and num(txt) <= 0
                    ):
                        raise ValueError("工程刻度无效。")
            style.hidden = tuple(style.hidden)
            sh.charts.append((src, style))
        sh.original = obj["imported"]
        fr, fc = obj.get("frozen", [0, 0])
        sh.freeze = (fr if 0 <= fr < len(sh.rows) else 0, fc if 0 <= fc < sh.m else 0)
        sh.hr = tuple(
            sorted(set(i for i in obj.get("hiddenrows", []) if 0 <= i < len(sh.rows)))
        )
        sh.hc = tuple(
            sorted(set(i for i in obj.get("hiddencols", []) if 0 <= i < sh.m))
        )
        sh.activate(obj["active"])
        sh.first = name == data["current"]
        sheets[name] = sh
    if not sheets:
        raise ValueError("没有工作表。")
    return sheets


def read_file(path):
    if path.suffix.lower() == ".qplot":
        return read_project(path)
    if path.suffix.lower() == ".csv":
        for encoding in ("utf-8-sig", "gb18030"):
            try:
                with path.open("r", encoding=encoding, newline="") as f:
                    sample = f.read(8192)
                    f.seek(0)
                    try:
                        sep = csv.Sniffer().sniff(sample, delimiters=",;\t").delimiter
                    except csv.Error:
                        sep = ","
                    rows = list(csv.reader(f, delimiter=sep))
                return {"数据表": Sheet(rows)}
            except UnicodeDecodeError:
                pass
        raise ValueError("无法识别文本编码，请另存为 UTF-8 格式的 CSV 文件。")
    if path.suffix.lower() != ".xlsx":
        raise ValueError(
            "请打开 .xlsx 或 .csv 文件。旧版 .xls 可以先在 Excel 中另存为 .xlsx。"
        )
    book = xl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        sheets = {}
        for ws in book.worksheets:
            ws.reset_dimensions()
            rows = []
            for row in ws.values:
                vals = list(row)
                while vals and vals[-1] is None:
                    vals.pop()
                rows.append(vals)
            while rows and not rows[-1]:
                rows.pop()
            sheets[ws.title] = Sheet(rows)
        if not sheets:
            raise ValueError("找不到数据工作表。")
        read_charts(path, sheets)
        return sheets
    finally:
        book.close()


def write_file(path, sheets, current):
    # 先写入同目录临时副本，写入出错时保留已有文件。
    fd, tmp = tempfile.mkstemp(dir=str(path.parent), suffix=path.suffix)
    os.close(fd)
    try:
        if path.suffix.lower() == ".csv":
            with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows(sheets[current].rows)
        else:
            book = xl.Workbook(write_only=True)
            for name, sh in sheets.items():
                ws = book.create_sheet(name)

                def cell(v):
                    if isinstance(v, str) and v.startswith("="):
                        c = WriteOnlyCell(ws, value=v)
                        c.data_type = "s"
                        return c
                    return v

                for row in sh.rows:
                    ws.append([cell(v) for v in row])
            book.save(tmp)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


class Model(C.QAbstractTableModel):
    def __init__(self, sh, owner):
        super().__init__(owner)
        self.sh = sh
        self.owner = owner

    def rowCount(self, parent=C.QModelIndex()):
        return 0 if parent.isValid() else len(self.sh.rows)

    def columnCount(self, parent=C.QModelIndex()):
        return 0 if parent.isValid() else self.sh.m

    def headerData(self, i, o, role=Qt.DisplayRole):
        if role == Qt.DisplayRole:
            return letter(i + 1) if o == Qt.Horizontal else str(i + 1)

    def flags(self, i):
        return super().flags(i) | Qt.ItemIsEditable

    def data(self, i, role=Qt.DisplayRole):
        if not i.isValid():
            return None
        r, c = i.row(), i.column()
        v = get(self.sh.rows[r], c)
        if role in (Qt.DisplayRole, Qt.EditRole, Qt.ToolTipRole):
            return fmt(v)
        if role == Qt.TextAlignmentRole:
            return int(
                Qt.AlignVCenter
                | (Qt.AlignRight if r and c and math.isfinite(num(v)) else Qt.AlignLeft)
            )
        if role == Qt.BackgroundRole and r == 0:
            return G.QColor(T["head"])
        if role == Qt.ForegroundRole:
            return G.QColor(T["fg"])
        if role == Qt.FontRole and (r == 0 or c == 0):
            f = W.QApplication.font()
            f.setWeight(G.QFont.DemiBold)
            return f

    def setData(self, i, v, role=Qt.EditRole):
        if not i.isValid() or role != Qt.EditRole:
            return False
        return self.owner.edit(i.row(), i.column(), str(v))


def boxdata(sh):
    s, st = sh.src, sh.style
    sh.boxes = {}
    sh.groups = {}
    sh.labels = {}
    limit = float(st.exclude) if st.exclude else math.inf
    groups = {}
    for r in range(s.r, s.t + 1):
        row = sh.rows[r]
        if s.mode == 2:
            key = fmt(get(row, s.name)).strip()
            if not key:
                continue
            cols = (s.a,)
        else:
            cols = s.columns or range(s.a, s.b + 1)
        for col in cols:
            v = num(get(row, col))
            if not math.isfinite(v) or abs(v) >= limit:
                continue
            groups.setdefault(key if s.mode == 2 else col, []).append((r, v))
    if not groups:
        return None
    for key, items in groups.items():
        rows, values = zip(*items)
        k = rows[0] if s.mode == 2 else key
        if s.mode == 2:
            sh.groups[k] = list(rows)
            sh.labels[k] = key
        a = np.array(values)
        q, m, h = np.percentile(a, [25, 50, 75])
        gap = (h - q) * (3 if st.boxrule == 1 else 1.5)
        if st.boxrule == 3:
            low, high = np.percentile(a, [5, 95])
            mask = (a < low) | (a > high)
        else:
            mask = (
                (a < q - gap) | (a > h + gap)
                if st.boxrule != 2
                else np.zeros(len(a), dtype=bool)
            )
            body = a[~mask]
            low, high = body.min(), body.max()
        sh.boxes[k] = (
            len(a),
            low,
            q,
            m,
            h,
            high,
            a[mask],
            a.mean(),
            a.min(),
            a.max(),
        )
    if st.boxorder:
        sh.boxes = dict(
            sorted(
                sh.boxes.items(),
                key=lambda kv: kv[1][0 if st.boxorder == 3 else 3],
                reverse=st.boxorder != 1,
            )
        )
    ids = np.array(list(sh.boxes), dtype=int)
    return (
        np.arange(1, len(ids) + 1, dtype=float),
        np.array([item[-2:] for item in sh.boxes.values()]),
        ids,
        1,
    )


def box_summary(sh, k):
    n, lo, q, m, h, hi, out, avg, _, _ = sh.boxes[int(k)]
    return f"{sh.label(k)}   ·   {n} 个值   ·   中位数 {m:.6g}   ·   下四分位 {q:.6g}   ·   上四分位 {h:.6g}   ·   离群点 {len(out)}"


def series(sh):
    s = sh.src
    if s is None or s.t < s.r:
        return None
    if sh.style.boxplot:
        return boxdata(sh)
    sh.groups = {}
    sh.labels = {}
    if s.mode == 2:
        groups = {}
        for r in range(s.r, s.t + 1):
            row = sh.rows[r]
            key = (fmt(get(row, s.name)), fmt(get(row, s.group)))
            if not key[0]:
                continue
            groups.setdefault(key, []).append(r)
        if not groups:
            return None
        xv = None
        values = []
        for key, rr in groups.items():
            coords = (
                np.array([num(get(sh.rows[j], s.xrow)) for j in rr])
                if s.real
                else np.arange(len(rr), dtype=float)
            )
            if xv is None:
                xv = coords
            if not np.isfinite(coords).all():
                raise ValueError(
                    "各组的测点数量或横坐标顺序不同。请核对分组列、状态列或改为按列绘图。"
                )
            sh.groups[rr[0]] = rr
            sh.labels[rr[0]] = " · ".join(filter(None, key))
            values.append([num(get(sh.rows[j], s.a)) for j in rr])
        keys = [
            np.array([num(get(sh.rows[j], s.xrow)) for j in rr])
            if s.real
            else np.arange(len(rr))
            for rr in sh.groups.values()
        ]
        if all(np.array_equal(z, xv) for z in keys):
            x = xv
            y = np.array(values)
        else:
            if not all((np.diff(z) > 0).all() for z in keys):
                raise ValueError("分组的横坐标不同且存在折返。请改为按组内序号绘制。")
            x = np.unique(np.concatenate(keys))
            if len(x) * len(values) > 25000000:
                raise ValueError("各组测点差异过大。请改为按组内序号绘制。")
            y = np.full((len(values), len(x)), np.nan)
            for i, z in enumerate(keys):
                y[i, np.searchsorted(x, z)] = values[i]
        ids = np.array(list(sh.groups))
    else:
        cols = (
            np.asarray(s.columns)
            if s.columns
            else np.arange(s.a, s.b + 1, s.stride if s.mode == 0 else 1)
        )
        y = np.full((s.t - s.r + 1, len(cols)), np.nan)
        for i in range(len(y)):
            block = (
                [get(sh.rows[i + s.r], j) for j in s.columns]
                if s.columns
                else sh.rows[i + s.r][s.a : s.b + 1 : (s.stride if not s.mode else 1)]
            )
            try:
                y[i, : len(block)] = block
            except (TypeError, ValueError, OverflowError):
                y[i, : len(block)] = list(map(num, block))
        if s.mode == 1:
            ids = cols
            y = y.T
        else:
            ids = np.arange(s.r, s.t + 1)
        x = np.arange(y.shape[1], dtype=float)
        if s.real:
            a, r, b, t = bounds(s.horiz(), len(sh.rows), sh.m)
            x = np.array(
                [num(get(sh.rows[j], a)) for j in range(r, t + 1)]
                if s.mode
                else [num(get(sh.rows[r], j)) for j in range(a, b + 1, s.stride)]
            )
            if not np.isfinite(x).all():
                keep = np.isfinite(x) | np.isfinite(y).any(axis=0)
                x, y = x[keep], y[:, keep]
                if not len(x):
                    return None
            if not np.isfinite(x).all():
                raise ValueError("横坐标中含空值或非数字，请重新选择数据，或使用序号。")
    n = len(x)
    y[~np.isfinite(y)] = np.nan
    if sh.style.exclude:
        y[np.abs(y) >= float(sh.style.exclude)] = np.nan
    ok = np.isfinite(y).any(axis=1)
    if not ok.any():
        return None
    if not ok.all():
        ids, y = ids[ok], y[ok]
    step = 1
    if sh.style.smooth and sh.style.lines and n >= 3:
        step = 4
        ts = np.arange(n, dtype=float)
        out = np.arange((n - 1) * step + 1) / step
        # 用采集顺序作参数，横坐标可折返、重复，不排序。
        orig = x
        x = PchipInterpolator(ts, x)(out)
        x[::step] = orig
        yy = np.full((len(y), len(out)), np.nan)
        for i in range(0, len(y), 160):
            block = y[i : i + 160]
            dest = yy[i : i + 160]
            good = np.isfinite(block).all(axis=1)
            if good.any():
                dest[good] = PchipInterpolator(ts, block[good], axis=1)(out)
            for k in np.nonzero(~good)[0]:
                spans = np.flatnonzero(
                    np.diff(np.r_[False, np.isfinite(block[k]), False])
                )
                for a, b in spans.reshape(-1, 2):
                    if b - a >= 2:
                        dest[k, a * step : (b - 1) * step + 1] = PchipInterpolator(
                            ts[a:b], block[k, a:b]
                        )(out[a * step : (b - 1) * step + 1])
            dest[:, ::step] = block
        y = yy
    return x, y, ids, step


def intersection(x, y, x0, x1, y0, y1):
    """检测可见折线各段与闭矩形的交集，包含逆向和垂直线段。"""
    hit = np.zeros(len(y), bool)
    for i in np.flatnonzero((x >= x0) & (x <= x1)):
        hit |= (y[:, i] >= y0) & (y[:, i] <= y1)
    js = np.flatnonzero(
        (np.maximum(x[1:], x[:-1]) >= x0) & (np.minimum(x[1:], x[:-1]) <= x1)
    )
    for i in js:
        a, b = x[i : i + 2]
        u, v = y[:, i], y[:, i + 1]
        if b != a:
            p, q = sorted(((x0 - a) / (b - a), (x1 - a) / (b - a)))
            u, v = u + (v - u) * max(0, p), u + (v - u) * min(1, q)
        hit |= (np.minimum(u, v) <= y1) & (np.maximum(u, v) >= y0)
    return np.flatnonzero(hit)


def padded(lo, hi):
    d = (hi - lo) * 0.06 if hi > lo else max(1, abs(lo) * 0.1)
    return float(lo - d), float(hi + d)


def ticks(lo, hi, count):
    d = (hi - lo) / max(2, count)
    z = 10.0 ** math.floor(math.log10(d))
    step = min(v * z for v in (1, 2, 2.5, 5, 10, 20) if v * z >= d * (1 - 1e-9))
    for i in range(math.ceil(lo / step), math.floor(hi / step) + 1):
        yield i * step


def divisions(lo, hi, count, unit, origin):
    if not unit:
        return list(ticks(lo, hi, count))
    step = float(unit)
    # 放大或缩小时对过密的刻度按整数倍抽稀，避免生成无限多的刻度。
    if not math.isfinite((hi - lo) / step):
        return []
    step *= max(1, math.ceil((hi - lo) / step / 2500))
    start = math.ceil((lo - origin) / step - 1e-9)
    end = math.floor((hi - origin) / step + 1e-9)
    return [origin + i * step for i in range(start, min(start + 2501, end + 1))]


class Canvas(W.QWidget):
    def __init__(self, owner):
        super().__init__()
        self.win = owner
        self.style = Style()
        self.setMinimumSize(320, 160)
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.StrongFocus)
        self.mode = 0
        self.start = None
        self.cursorpoint = None
        self.rectpick = None
        self.view = (0.0, 1.0, 0.0, 1.0)
        self.allview = self.view
        self.idle = C.QTimer(self)
        self.idle.setSingleShot(True)
        self.idle.timeout.connect(self.redraw)
        self.setdata(None, self.style)
        self.setCursor(Qt.OpenHandCursor)

    def redraw(self):
        self.idle.stop()
        self.cache = None
        self.update()

    def motion(self):
        # 连续触控手势期间复用上一幅曲线图。停止后按新坐标绘制全量数据。
        if len(self.ids) > 100 and self.cache is not None:
            self.idle.start(115)
            self.update()
        else:
            self.redraw()

    def setdata(self, data, style, preserve=False):
        self.style = style
        self.setToolTip("")
        self.start = self.rectpick = self.cursorpoint = None
        self.selected = np.array([], dtype=int)
        if data is None:
            self.x = self.y = None
            self.ids = np.array([], dtype=int)
        else:
            self.x, self.y, self.ids, self.step = data
            x0, x1 = padded(self.x.min(), self.x.max())
            y0, y1 = padded(np.nanmin(self.y), np.nanmax(self.y))
            if style.boxplot:
                x0, x1 = 0.5, len(self.ids) + 0.5
            self.allview = (x0, x1, y0, y1)
            if not preserve:
                vs = (style.xmin, style.xmax, style.ymin, style.ymax)
                v = list(float(s) if s else t for s, t in zip(vs, self.allview))
                for i in (0, 2):
                    if v[i] >= v[i + 1]:
                        span = self.allview[i + 1] - self.allview[i]
                        if vs[i]:
                            v[i + 1] = v[i] + span
                        else:
                            v[i] = v[i + 1] - span
                self.view = tuple(v)
        self.redraw()

    def home(self):
        self.view = self.allview
        self.redraw()

    def setmode(self, i):
        self.mode = i
        self.start = self.rectpick = None
        self.setCursor(Qt.OpenHandCursor if i == 0 else Qt.CrossCursor)
        self.update()

    def box(self):
        l = (
            79
            if self.style.ylabel and self.style.showy
            else 59
            if self.style.showy
            else 14
        )
        bot = (
            55
            if self.style.xlabel and self.style.showx
            else 33
            if self.style.showx
            else 15
        )
        top = 36 if self.style.legend else 14
        return C.QRectF(
            l, top, max(1, self.width() - l - 22), max(1, self.height() - top - bot)
        )

    def todata(self, pos):
        a, b, c, d = self.view
        z = self.box()
        return (
            a + (pos.x() - z.left()) * (b - a) / z.width(),
            d - (pos.y() - z.top()) * (d - c) / z.height(),
        )

    def toscreen(self, x, y):
        a, b, c, d = self.view
        z = self.box()
        return (
            z.left() + (x - a) * (z.width() / (b - a)),
            z.top() + (d - y) * (z.height() / (d - c)),
        )

    def zoom(self, factor, pos=None):
        if not len(self.ids):
            return
        a, b, c, d = self.view
        x, y = self.todata(
            pos if pos is not None and self.box().contains(pos) else self.box().center()
        )
        v = (
            x + (a - x) * factor,
            x + (b - x) * factor,
            y + (c - y) * factor,
            y + (d - y) * factor,
        )
        if all(
            1e-6 <= (v[i + 1] - v[i]) / (self.allview[i + 1] - self.allview[i]) <= 1000
            for i in (0, 2)
        ):
            self.view = v
            self.motion()

    def pan(self, dx, dy, old):
        a, b, c, d = old
        x = dx * (b - a) / self.box().width()
        y = dy * (d - c) / self.box().height()
        self.view = (a - x, b - x, c + y, d + y)
        self.motion()

    def event(self, e):
        if (
            e.type() == C.QEvent.NativeGesture
            and e.gestureType() == Qt.NativeGestureType.ZoomNativeGesture
        ):
            self.zoom(math.exp(-e.value()), e.position())
            e.accept()
            return True
        return super().event(e)

    def wheelEvent(self, e):
        delta = e.pixelDelta()
        if not delta.isNull() and not e.modifiers() & (
            Qt.ControlModifier | Qt.MetaModifier
        ):
            self.pan(delta.x(), delta.y(), self.view)
        else:
            dy = delta.y() if not delta.isNull() else e.angleDelta().y()
            self.zoom(math.exp(max(-1, min(1, -dy / 460))), e.position())
        e.accept()

    def mousePressEvent(self, e):
        if (
            e.button() != Qt.LeftButton
            or not len(self.ids)
            or not self.box().contains(e.position())
        ):
            return
        self.start = e.position()
        self.old = self.view
        self.drag = (
            0
            if e.modifiers() & Qt.ShiftModifier
            else 2
            if e.modifiers() & Qt.AltModifier
            else self.mode
        )
        self.setCursor(Qt.ClosedHandCursor if self.drag == 0 else Qt.CrossCursor)

    def mouseMoveEvent(self, e):
        p = e.position()
        self.cursorpoint = p if self.box().contains(p) else None
        if (
            self.style.boxplot
            and self.cursorpoint
            and len(self.ids)
            and self.start is None
        ):
            j = round(self.todata(p)[0]) - 1
            self.setToolTip(
                box_summary(self.win.sh, self.ids[j])
                if 0 <= j < len(self.ids) and self.ids[j] not in self.style.hidden
                else ""
            )
        if self.start is not None:
            delta = p - self.start
            if self.drag == 0:
                self.pan(delta.x(), delta.y(), self.old)
            else:
                self.rectpick = (
                    C.QRectF(self.start, p).normalized().intersected(self.box())
                )
        self.update()

    def leaveEvent(self, e):
        self.cursorpoint = None
        self.update()

    def nearest(self, p):
        if self.style.boxplot:
            x0, y0 = self.todata(p + C.QPointF(-6, 6))
            x1, y1 = self.todata(p + C.QPointF(6, -6))
            return self.boxhits(x0, x1, y0, y1)[:1]
        # 按屏幕像素距离计算，只选最近的一条。重合的系列可用框选全部选中。
        X, _ = self.toscreen(self.x, 0)
        X = X - p.x()
        best = np.full(len(self.ids), np.inf)

        def dist(i):
            return self.toscreen(0, self.y[:, i])[1] - p.y()

        for i in np.flatnonzero(abs(X) <= 7):
            best = np.fmin(best, X[i] ** 2 + dist(i) ** 2)
        if not self.style.lines:
            best[[int(v) in self.style.hidden for v in self.ids]] = np.inf
        for i in (
            []
            if not self.style.lines
            else np.flatnonzero(
                (np.minimum(X[:-1], X[1:]) <= 7) & (np.maximum(X[:-1], X[1:]) >= -7)
            )
        ):
            dx = X[i + 1] - X[i]
            u = dist(i)
            dy = dist(i + 1) - u
            t = np.clip(
                -(X[i] * dx + u * dy) / np.maximum(1e-20, dx * dx + dy * dy), 0, 1
            )
            best = np.fmin(best, (X[i] + t * dx) ** 2 + (u + t * dy) ** 2)
        best[np.isin(self.ids, self.style.hidden)] = np.inf
        k = int(best.argmin())
        return [k] if best[k] <= 49 else []

    def mouseReleaseEvent(self, e):
        if self.start is None or e.button() != Qt.LeftButton:
            return
        a = self.start
        b = e.position()
        self.start = self.rectpick = None
        self.setCursor(Qt.OpenHandCursor if self.mode == 0 else Qt.CrossCursor)
        if (a - b).manhattanLength() < 5:
            if self.view != self.old:
                self.view = self.old
                self.redraw()
            if not getattr(self.win, "picker", None):
                self.win.select_series(self.nearest(b))
        elif self.drag:
            z = C.QRectF(a, b).normalized().intersected(self.box())
            x0, y0 = self.todata(z.bottomLeft())
            x1, y1 = self.todata(z.topRight())
            if self.drag == 1:
                if self.style.boxplot:
                    k = self.boxhits(x0, x1, y0, y1)
                elif self.style.lines:
                    k = intersection(self.x, self.y, x0, x1, y0, y1)
                else:
                    v = self.y[:, (self.x >= x0) & (self.x <= x1)]
                    k = np.flatnonzero(((v >= y0) & (v <= y1)).any(axis=1))
                self.win.select_series(k[~np.isin(self.ids[k], self.style.hidden)])
            elif (
                z.width() >= 3
                and z.height() >= 3
                and all(
                    (v - u) >= (self.allview[i + 1] - self.allview[i]) * 1e-6
                    for i, u, v in ((0, x0, x1), (2, y0, y1))
                )
            ):
                self.view = (x0, x1, y0, y1)
                self.redraw()
        self.update()

    def mouseDoubleClickEvent(self, e):
        self.start = self.rectpick = None
        if self.box().contains(e.position()):
            self.home()
        else:
            self.win.settings(1 if e.position().y() >= self.box().bottom() else 2)

    def boxhits(self, x0, x1, y0, y1):
        result = []
        half = self.style.boxwidth / 200
        hidden = set(self.style.hidden)
        for i in range(
            max(0, math.ceil(x0 - half) - 1), min(len(self.ids), math.floor(x1 + half))
        ):
            k = self.ids[i]
            if k in hidden:
                continue
            n, lo, q, m, h, hi, out, avg, _, _ = self.win.sh.boxes[k]
            dx = max(0, x0 - i - 1, i + 1 - x1)
            if (h >= y0 and q <= y1) or (
                dx <= half * 0.52
                and (
                    (
                        hi >= y0
                        and lo <= y1
                        and (dx == 0 or y0 <= lo <= y1 or y0 <= hi <= y1)
                    )
                    or (self.style.boxout and np.any((out >= y0) & (out <= y1)))
                )
            ):
                result.append(i)
        return np.array(result, dtype=int)

    def paint_boxes(self, p, indices, chosen):
        p.save()
        p.setClipRect(self.box())
        p.setRenderHint(G.QPainter.Antialiasing)
        width = self.box().width() / (self.view[1] - self.view[0])
        w = max(0.55, width * self.style.boxwidth / 200)
        for i in indices:
            if not self.view[0] - 0.3 <= i + 1 <= self.view[1] + 0.3:
                continue
            k = self.ids[i]
            n, lo, q, m, h, hi, out, avg, _, _ = self.win.sh.boxes[k]
            color = G.QColor(T["hit"] if chosen else self.win.sh.color(k))
            fill = G.QColor(color)
            fill.setAlpha(95 if chosen else 54)
            x = self.toscreen(i + 1, 0)[0]

            def y(v):
                return max(-30000, min(30000, self.toscreen(i + 1, v)[1]))

            p.setPen(G.QPen(color, 2.4 if chosen else max(1.35, self.style.width)))
            p.setBrush(fill)
            for a, b in [(lo, q), (hi, h)]:
                p.drawLine(C.QLineF(x, y(a), x, y(b)))
                p.drawLine(C.QLineF(x - w * 0.52, y(a), x + w * 0.52, y(a)))
            p.drawRect(C.QRectF(x - w, y(h), 2 * w, max(0.7, y(q) - y(h))))
            p.setPen(G.QPen(color, 3))
            p.drawLine(C.QLineF(x - w, y(m), x + w, y(m)))
            p.setPen(G.QPen(color, 1.5))
            p.setBrush(G.QColor(T["bg"]))
            for v in out if self.style.boxout else ():
                if self.view[2] <= v <= self.view[3]:
                    p.drawEllipse(C.QPointF(x, y(v)), 3.0, 3.0)
            if self.style.boxmean:
                p.setPen(G.QPen(G.QColor(T["fg"]), 1.6))
                for sign in (-1, 1):
                    p.drawLine(
                        C.QLineF(x - 4, y(avg) - 4 * sign, x + 4, y(avg) + 4 * sign)
                    )
            if self.style.boxmedian and width >= 57:
                p.setPen(G.QColor(T["fg"]))
                text = (
                    f"{m:.5g}"
                    if self.style.boxdigits < 0
                    else f"{m:.{self.style.boxdigits}f}"
                )
                rect = C.QRectF(x - w, y(m) - 21, 2 * w, 19)
                if p.fontMetrics().horizontalAdvance(text) > rect.width():
                    rect = C.QRectF(x - width * 0.49, y(m) - 21, width * 0.98, 19)
                p.fillRect(
                    C.QRectF(
                        x - p.fontMetrics().horizontalAdvance(text) / 2 - 3,
                        rect.top(),
                        p.fontMetrics().horizontalAdvance(text) + 6,
                        rect.height(),
                    ),
                    G.QColor(T["bg"]),
                )
                p.drawText(rect, Qt.AlignCenter, text)
        p.restore()

    def curves(self, p, chosen=False):
        indices = self.selected if chosen else np.arange(len(self.ids))
        if self.style.hidden:
            indices = indices[~np.isin(self.ids[indices], self.style.hidden)]
        if not len(indices):
            return
        if self.style.boxplot:
            return self.paint_boxes(p, indices, chosen)
        groups = {}
        for k in indices:
            color = (
                T["hit"]
                if chosen
                else self.win.sh.color(self.ids[k])
                if self.win is not None
                else T["curve"]
            )
            groups.setdefault(color, []).append(k)
        for color, keys in groups.items():
            self.paint_group(p, np.array(keys), color, chosen)

    def paint_group(self, p, indices, tint, chosen):
        p.save()
        p.setClipRect(self.box())
        aa = len(indices) < 45
        p.setRenderHint(G.QPainter.Antialiasing, aa)
        color = G.QColor(tint)
        color.setAlpha(
            255
            if chosen or len(indices) < 5
            else 135
            if len(indices) < 40
            else 42
            if len(indices) < 300
            else 22
        )
        width = max(2.0, self.style.width + 1) if chosen else self.style.width
        pen = G.QPen(color, width)
        pen.setJoinStyle(Qt.RoundJoin)
        pen.setStyle((Qt.SolidLine, Qt.DashLine, Qt.DotLine)[self.style.dash])
        p.setPen(pen)
        X, _ = self.toscreen(self.x, 0)
        # 分批生成路径，避免一次为所有曲线展开两份坐标。
        for i in range(0, len(indices), 96):
            rows = indices[i : i + 96]
            _, Y = self.toscreen(0, self.y[rows])
            yy = np.empty((len(rows), Y.shape[1] + 1))
            yy[:, :-1] = Y
            yy[:, -1] = np.nan
            xx = np.tile(np.r_[X, np.nan], len(rows))
            if self.style.lines:
                p.drawPath(arrayToQPath(xx, yy.ravel(), connect="finite"))
            if self.style.dots or len(X) == 1 or not np.isfinite(Y).all():
                raw = Y[:, :: self.step]
                valid = np.isfinite(raw)
                if not self.style.dots and len(X) > 1:
                    valid = (
                        valid
                        & ~np.pad(valid, [(0, 0), (1, 0)])[:, :-1]
                        & ~np.pad(valid, [(0, 0), (0, 1)])[:, 1:]
                    )
                r, c = np.where(valid)
                if len(r):
                    px = X[:: self.step][c]
                    py = raw[r, c]
                    # 短线配圆头画出原始采样点。
                    dot = G.QPen(color, self.style.marker + (2 if chosen else 0))
                    dot.setCapStyle(Qt.RoundCap)
                    p.setPen(dot)
                    p.drawPath(
                        arrayToQPath(
                            np.column_stack((px, px + 0.02)).ravel(),
                            np.repeat(py, 2),
                            connect="pairs",
                        )
                    )
                    p.setPen(pen)
        p.restore()

    def background(self, p):
        p.fillRect(self.rect(), G.QColor(T["bg"]))
        if self.x is None:
            p.setPen(G.QColor(T["sub"]))
            p.drawText(
                self.rect(),
                Qt.AlignCenter,
                "勾选数值列后，这里会显示箱线图。"
                if self.style.boxplot
                else "当前没有可绘制的曲线\n请点上方“选择数据”，检查测量值区域。",
            )
            return
        s = self.style
        z = self.box()
        a, b, c, d = self.view
        font = p.font()
        font.setPixelSize(12)
        p.setFont(font)
        if s.legend:
            p.setPen(G.QColor(T["sub"]))
            p.drawText(
                14,
                22,
                f"显示 {len(self.ids) - np.isin(self.ids, s.hidden).sum():,} / {len(self.ids):,}",
            )
        for k, lo, hi, size in [("x", a, b, z.width()), ("y", c, d, z.height())]:
            hor = k == "x"
            major = getattr(s, k + "major")
            minor = getattr(s, k + "minor")
            origin = float(getattr(s, k + "min") or 0)
            precision = getattr(s, k + "digits")
            values = divisions(lo, hi, size // (64 if hor else 38), major, origin)
            if not major and len(values) > 1:
                origin = values[0]
            if not minor and s.minorgrid and len(values) > 1:
                minor = str((values[1] - values[0]) / 5)

            def coord(v):
                return self.toscreen(v, 0)[0] if hor else self.toscreen(0, v)[1]

            def mark(v, small, text=""):
                pos = coord(v)
                if (s.minorgrid if small else s.grid) and getattr(s, k + "grid"):
                    p.setPen(
                        G.QPen(
                            G.QColor(T["grid"] if small or v else T["edge"]),
                            1,
                            Qt.DotLine if small else Qt.SolidLine,
                        )
                    )
                    p.drawLine(
                        C.QLineF(pos, z.top(), pos, z.bottom())
                        if hor
                        else C.QLineF(z.left(), pos, z.right(), pos)
                    )
                if not getattr(s, "show" + k):
                    return
                p.setPen(G.QColor(T["edge"]))
                tick = 3 if small else 6
                p.drawLine(
                    C.QLineF(pos, z.bottom(), pos, z.bottom() + tick)
                    if hor
                    else C.QLineF(z.left() - tick, pos, z.left(), pos)
                )
                if text:
                    p.setPen(G.QColor(T["sub"]))
                    if hor:
                        p.drawText(
                            C.QRectF(
                                min(max(0, pos - 46), self.width() - 92),
                                z.bottom() + 6,
                                92,
                                19,
                            ),
                            Qt.AlignCenter,
                            text,
                        )
                    else:
                        p.drawText(
                            C.QRectF(0, pos - 10, z.left() - 8, 20),
                            Qt.AlignRight | Qt.AlignVCenter,
                            text,
                        )

            if hor and s.boxplot:
                spacing = size / (hi - lo)
                stride = max(1, math.ceil(70 / spacing))
                for j in range(
                    max(1, math.ceil(lo)),
                    min(len(self.ids), math.floor(hi)) + 1,
                    stride,
                ):
                    txt = self.win.sh.label(self.ids[j - 1])
                    if s.boxcount:
                        n = self.win.sh.boxes[self.ids[j - 1]][0]
                        txt = (
                            p.fontMetrics().elidedText(
                                txt,
                                Qt.ElideRight,
                                max(
                                    10,
                                    min(90, int(spacing * stride) - 6)
                                    - p.fontMetrics().horizontalAdvance(f" ({n})"),
                                ),
                            )
                            + f" ({n})"
                        )
                    mark(
                        j,
                        False,
                        p.fontMetrics().elidedText(
                            txt,
                            Qt.ElideRight,
                            min(90, max(12, int(spacing * stride) - 6)),
                        ),
                    )
                continue
            if minor:
                for v in divisions(lo, hi, size, minor, origin):
                    mark(v, True)

            def ticktext(v):
                if abs(v) < 1e-13 * (hi - lo):
                    v = 0.0
                return f"{v:.7g}" if precision < 0 else f"{v:.{precision}f}"

            width = (
                max(
                    [
                        p.fontMetrics().horizontalAdvance(ticktext(v)) + 10
                        for v in values
                    ]
                    or [35]
                )
                if hor
                else 21
            )
            skip = (
                max(
                    1,
                    math.ceil(
                        width / max(0.0001, abs(coord(values[1]) - coord(values[0])))
                    ),
                )
                if len(values) > 1
                else 1
            )
            for i, v in enumerate(values):
                mark(v, False, ticktext(v) if i % skip == 0 else "")
        for value, title in ((s.high, "上限"), (s.low, "下限")):
            if value and c <= float(value) <= d:
                _, y = self.toscreen(0, float(value))
                p.setPen(G.QPen(G.QColor(T["danger"]), 1.4, Qt.DashLine))
                p.drawLine(C.QLineF(z.left(), y, z.right(), y))
                p.drawText(int(z.left() + 4), int(y - 4), title + " " + value)
        p.setPen(G.QColor(T["edge"]))
        if s.showx:
            p.drawLine(C.QLineF(z.bottomLeft(), z.bottomRight()))
        if s.showy:
            p.drawLine(C.QLineF(z.topLeft(), z.bottomLeft()))
        p.setPen(G.QColor(T["fg"]))
        if s.showx and s.xlabel:
            p.drawText(
                C.QRectF(z.left(), z.bottom() + 26, z.width(), 22),
                Qt.AlignCenter,
                s.xlabel,
            )
        if s.showy and s.ylabel:
            p.save()
            p.translate(15, z.center().y())
            p.rotate(-90)
            p.drawText(
                C.QRectF(-z.height() / 2, -11, z.height(), 22), Qt.AlignCenter, s.ylabel
            )
            p.restore()

    def paintEvent(self, e):
        dpr = self.devicePixelRatioF()
        if (
            self.cache is None
            or self.cache.size() != self.size() * dpr
            or self.cache.devicePixelRatio() != dpr
        ):
            self.cache = G.QPixmap(self.size() * dpr)
            self.cache.setDevicePixelRatio(dpr)
            self.cache.fill(Qt.transparent)
            self.cached_view = self.view
            if len(self.ids):
                bp = G.QPainter(self.cache)
                try:
                    self.curves(bp)
                finally:
                    bp.end()
        p = G.QPainter(self)
        try:
            self.background(p)
            if self.cached_view == self.view:
                p.drawPixmap(0, 0, self.cache)
            else:
                a, b, c, d = self.cached_view
                left, top = self.toscreen(a, d)
                right, bottom = self.toscreen(b, c)
                box = self.box()
                p.save()
                p.setClipRect(box)
                p.translate(left, top)
                p.scale((right - left) / box.width(), (bottom - top) / box.height())
                p.translate(-box.left(), -box.top())
                p.drawPixmap(0, 0, self.cache)
                p.restore()
            if len(self.selected):
                self.curves(p, True)
                if self.style.legend:
                    x = int(self.box().left()) + 137
                    p.setPen(G.QPen(G.QColor(T["hit"]), 2.5))
                    p.drawLine(x, 18, x + 20, 18)
                    p.setPen(G.QColor(T["fg"]))
                    txt = "选中 {:,} 条".format(len(self.selected))
                    if len(self.selected) == 1:
                        txt = p.fontMetrics().elidedText(
                            self.win.sh.label(int(self.ids[self.selected[0]])),
                            Qt.ElideRight,
                            max(
                                65,
                                self.width() - 450
                                if self.width() > 560
                                else self.width() - 260,
                            ),
                        )
                    p.drawText(x + 28, 23, txt)
            if not self.style.boxplot and self.style.labels != "关闭" and len(self.ids):
                p.save()
                p.setClipRect(self.box())
                p.setPen(G.QColor(T["fg"]))
                for idx in self.selected[:15]:
                    yy = self.y[idx, :: self.step]
                    xx = self.x[:: self.step]
                    good = np.flatnonzero(np.isfinite(yy))
                    if not len(good):
                        continue
                    pts = (
                        good[:60]
                        if self.style.labels == "采样值"
                        else [good[-1]]
                        if self.style.labels == "末端名称"
                        else [good[yy[good].argmin()], good[yy[good].argmax()]]
                    )
                    for j in pts:
                        x0, y0 = self.toscreen(xx[j], yy[j])
                        if not self.box().contains(C.QPointF(x0, y0)):
                            continue
                        msg = (
                            self.win.sh.label(int(self.ids[idx]))
                            if self.style.labels == "末端名称"
                            else f"{yy[j]:.5g}"
                        )
                        rect = C.QRectF(
                            min(
                                x0 + 3,
                                self.box().right()
                                - p.fontMetrics().horizontalAdvance(msg)
                                - 10,
                            ),
                            max(self.box().top(), y0 - 21),
                            p.fontMetrics().horizontalAdvance(msg) + 8,
                            19,
                        )
                        p.fillRect(rect, G.QColor(T["bg"]))
                        p.drawText(rect, Qt.AlignCenter, msg)
                p.restore()
            if self.rectpick:
                color = G.QColor(T["hit"] if self.drag == 1 else T["accent"])
                p.setPen(G.QPen(color, 1.4, Qt.DashLine))
                color.setAlpha(38)
                p.setBrush(color)
                p.drawRect(self.rectpick)
            elif self.cursorpoint and self.start is None and len(self.ids):
                x, y = self.todata(self.cursorpoint)
                p.setPen(G.QColor(T["sub"]))
                if self.style.legend and self.width() > 560 and not self.style.boxplot:
                    p.drawText(
                        C.QRectF(self.width() - 200, 6, 178, 23),
                        Qt.AlignRight | Qt.AlignVCenter,
                        f"X  {x:.2f}    Y  {y:.3f}",
                    )
        finally:
            p.end()


from decimal import Decimal, InvalidOperation


def numeric(v):
    try:
        d = Decimal(str(v).strip())
        if (
            d.is_finite()
            and abs(d) <= Decimal("1e100")
            and (not d or abs(d) >= Decimal("1e-100"))
        ):
            return d
    except (InvalidOperation, ValueError):
        pass
    raise ValueError("请输入有效数字。")


def scalar(d):
    return int(d) if d == d.to_integral_value() and abs(d) < 2**53 else float(d)


def progression(first, last, step, back, cap, preview=False):
    a, b, delta = numeric(first), numeric(last), abs(numeric(step))
    if not delta:
        raise ValueError("步长不能为零。")
    if b < a:
        delta = -delta
    intervals = (b - a) / delta
    if intervals * (2 if back else 1) + 1 > cap:
        raise ValueError("超出当前方向可填充范围，请缩小区间或增大步长。")
    if intervals != int(intervals):
        raise ValueError("按这个步长不能准确到达终点，请修改步长或终点。")
    if preview:
        turns = int(intervals)
        n = turns * (2 if back else 1) + 1

        def point(i):
            return scalar(a + delta * (i if i <= turns else 2 * turns - i))

        show = (
            [point(i) for i in range(n)]
            if n <= 7
            else [point(i) for i in range(3)]
            + ["…"]
            + [point(i) for i in range(n - 3, n)]
        )
        return n, show
    vals = [scalar(a + delta * i) for i in range(int(intervals) + 1)]
    return vals + vals[-2::-1] if back else vals


def inserted_chart(s, st, col, pos):
    def bump(i):
        return i + int(i >= pos)

    c = bump if col else lambda i: i
    r = bump if not col else lambda i: i
    name = r(s.name) if s.mode == 1 else c(s.name)
    xr = r(s.xrow) if s.mode == 0 or (s.mode == 2 and st.boxplot) else c(s.xrow)
    start = (c if s.mode == 0 else r)(s.start)
    z = replace(
        s,
        a=c(s.a),
        b=c(s.b),
        r=r(s.r),
        t=r(s.t),
        group=c(s.group),
        name=name,
        xrow=xr,
        start=start,
        columns=tuple(c(j) for j in s.columns),
    )
    # Series identifiers are source row or column numbers.
    key = c if s.mode == 1 else r

    def remap(d):
        return {str(key(int(k))): v for k, v in d.items()}

    st = replace(
        st,
        names=remap(st.names),
        hidden=tuple(map(key, st.hidden)),
        colors=remap(st.colors),
        standards=remap(st.standards),
    )
    return z, st


class GridGestures:
    gesture = None

    def grid_main(self):
        return getattr(self, "grid", self)

    def seed(self):
        if self.model() is None or self.state() == W.QAbstractItemView.EditingState:
            return
        sel = self.selectionModel().selection()
        if len(sel) != 1:
            return
        q = sel[0]
        if q.width() > 1 and q.height() > 1:
            return
        if not q.isValid():
            return
        sh = self.model().sh
        r, c = q.bottom(), q.right()
        if r >= len(sh.rows) or self.isColumnHidden(c) or self.isRowHidden(r):
            return
        p = self.visualRect(self.model().index(r, c))
        if not p.intersects(self.viewport().rect()):
            return
        try:
            a = numeric(get(sh.rows[q.top()], q.left()))
            b = numeric(get(sh.rows[r], c))
            step = (
                Decimal(1)
                if q.width() == q.height() == 1
                else (b - a) / (max(q.width(), q.height()) - 1)
            )
        except (ValueError, IndexError):
            return
        return (
            C.QRect(p.right() - 9, p.bottom() - 9, 10, 10),
            q.top(),
            q.left(),
            r,
            c,
            a,
            b,
            step,
        )

    def paintEvent(self, event):
        super().paintEvent(event)
        seed = self.seed()
        if seed:
            p = G.QPainter(self.viewport())
            p.fillRect(seed[0], G.QColor(T["bg"]))
            p.fillRect(seed[0].adjusted(1, 1, -1, -1), G.QColor(T["accent"]))
            p.end()

    def mousePressEvent(self, e):
        grid = self.grid_main()
        if e.button() == Qt.MiddleButton or (
            e.button() == Qt.LeftButton and e.modifiers() & Qt.AltModifier
        ):
            self.gesture = (
                "pan",
                e.globalPosition(),
                grid.horizontalScrollBar().value(),
                grid.verticalScrollBar().value(),
            )
            self.viewport().setCursor(Qt.ClosedHandCursor)
            e.accept()
            return
        seed = self.seed()
        if (
            seed
            and e.button() == Qt.LeftButton
            and seed[0].contains(e.position().toPoint())
        ):
            self.gesture = ("fill", seed)
            self.target = None
            self.band = W.QRubberBand(W.QRubberBand.Rectangle, self.viewport())
            self.tippos = e.globalPosition().toPoint()
            self.auto = C.QTimer(self)
            self.auto.timeout.connect(self.track)
            self.auto.start(65)
            self.viewport().setCursor(Qt.CrossCursor)
            e.accept()
            return
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        if self.gesture:
            if self.gesture[0] == "pan":
                _, p, h, v = self.gesture
                delta = e.globalPosition() - p
                grid = self.grid_main()
                grid.horizontalScrollBar().setValue(h - round(delta.x()))
                grid.verticalScrollBar().setValue(v - round(delta.y()))
            else:
                self.tippos = e.globalPosition().toPoint()
                self.track(False)
            e.accept()
            return
        if not e.buttons():
            seed = self.seed()
            if seed and seed[0].contains(e.position().toPoint()):
                self.viewport().setCursor(Qt.CrossCursor)
            else:
                self.viewport().unsetCursor()
        super().mouseMoveEvent(e)

    def track(self, scroll=True):
        if not self.gesture or self.gesture[0] != "fill":
            return
        grid = self.grid_main()
        _, r, c, t, b, a, last, step = self.gesture[1]
        pos = grid.viewport().mapFromGlobal(self.tippos)
        if scroll:
            for bar, v, m, speed in [
                (grid.horizontalScrollBar(), pos.x(), grid.viewport().width(), 62),
                (grid.verticalScrollBar(), pos.y(), grid.viewport().height(), 27),
            ]:
                if v < 8 or v >= m - 8:
                    bar.setValue(bar.value() + (-speed if v < 8 else speed))
        x, y = (
            max(0, min(grid.viewport().width() - 1, pos.x())),
            max(0, min(grid.viewport().height() - 1, pos.y())),
        )
        j, i = grid.columnAt(x), grid.rowAt(y)
        if grid.panes:
            if grid.locked[0] and y < grid.panes[0].height():
                i = grid.panes[0].rowAt(y)
            if grid.locked[1] and x < grid.panes[1].width():
                j = grid.panes[1].columnAt(x)
        if j < 0:
            j = grid.model().columnCount() - 1
        if i < 0:
            i = grid.model().rowCount() - 1
        vert = t > r or (b == c and abs(i - t) > abs(j - b))
        start, end, k = (r, t, i) if vert else (c, b, j)
        if start <= k <= end:
            self.target = None
            self.band.hide()
            W.QToolTip.hideText()
            return
        dest = scalar(a + (k - start) * step)
        self.target = (r, c, t, b, k, vert, a, step)
        first = self.visualRect(self.model().index(r, c))
        other = self.visualRect(self.model().index(k if vert else r, c if vert else k))
        self.band.setGeometry(first.united(other).intersected(self.viewport().rect()))
        self.band.show()
        loc = addr(c, k) if vert else addr(k, r)
        W.QToolTip.showText(
            self.tippos + C.QPoint(12, 8), f"填充到 {loc}    {dest}", self.viewport()
        )

    def mouseReleaseEvent(self, e):
        if not self.gesture:
            return super().mouseReleaseEvent(e)
        fill = self.gesture[0] == "fill"
        if fill:
            self.tippos = e.globalPosition().toPoint()
            self.track(False)
            self.band.hide()
            self.band.deleteLater()
            self.auto.stop()
            self.auto.deleteLater()
            W.QToolTip.hideText()
        self.gesture = None
        self.viewport().unsetCursor()
        e.accept()
        if fill and self.target:
            r, c, t, b, k, vert, a, step = self.target
            start, end = (r, t) if vert else (c, b)
            lo, hi = (k, start - 1) if k < start else (end + 1, k)
            vals = [scalar(a + (p - start) * step) for p in range(lo, hi + 1)]
            owner = self.grid_main().owner
            if owner.write_sequence(lo if vert else r, c if vert else lo, vert, vals):
                owner.mark_range(
                    min(c, k) if not vert else c,
                    min(r, k) if vert else r,
                    max(b, k) if not vert else b,
                    max(t, k) if vert else t,
                )


class Pane(GridGestures, W.QTableView):
    """Share the grid model and selection. Only the unfrozen axis scrolls."""

    def __init__(self, grid, axes):
        super().__init__(grid)
        self.setMouseTracking(True)
        self.grid = grid
        self.axes = axes
        self.setFrameShape(W.QFrame.NoFrame)
        self.setHorizontalScrollMode(W.QAbstractItemView.ScrollPerPixel)
        self.setVerticalScrollMode(W.QAbstractItemView.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setSelectionMode(W.QAbstractItemView.ExtendedSelection)
        self.setEditTriggers(grid.editTriggers())
        self.setWordWrap(False)
        self.horizontalHeader().setVisible(axes == "c")
        self.verticalHeader().setVisible(axes == "r")
        self.horizontalHeader().setMinimumSectionSize(38)
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(lambda p: grid.owner.menu(p, self))
        self.pressed.connect(lambda *_: grid.owner.search.clear())
        grid.headers(self)
        self.horizontalHeader().sectionResized.connect(
            lambda i, _, n: grid.relay(self, True, i, n)
        )
        self.verticalHeader().sectionResized.connect(
            lambda i, _, n: grid.relay(self, False, i, n)
        )
        self.hide()

    def scrollTo(self, idx, hint=W.QAbstractItemView.EnsureVisible):
        pass

    def wheelEvent(self, e):
        self.grid.wheelEvent(e)

    def keyPressEvent(self, e):
        self.grid.setFocus()
        self.grid.keyPressEvent(e)


class DataGrid(GridGestures, W.QTableView):
    def __init__(self, owner):
        super().__init__()
        self.owner = owner
        self.setMouseTracking(True)
        self.panes = []
        self.busy = False
        self.locked = (0, 0)
        self.hidden = [set(), set()]
        self.anchor = None
        self.ruleX = W.QFrame(self)
        self.ruleY = W.QFrame(self)
        for f in (self.ruleX, self.ruleY):
            f.setAttribute(Qt.WA_TransparentForMouseEvents)
            f.setStyleSheet("background:#168371")
            f.hide()
        self.headers(self)
        self.horizontalHeader().sectionResized.connect(
            lambda i, _, n: self.relay(self, True, i, n)
        )
        self.verticalHeader().sectionResized.connect(
            lambda i, _, n: self.relay(self, False, i, n)
        )
        for bar in (self.horizontalScrollBar(), self.verticalScrollBar()):
            bar.valueChanged.connect(self.link)
            bar.rangeChanged.connect(self.place)

    def headers(self, t):
        for horiz, h in [(True, t.horizontalHeader()), (False, t.verticalHeader())]:
            h.setContextMenuPolicy(Qt.CustomContextMenu)
            h.customContextMenuRequested.connect(
                lambda p, h=h, horiz=horiz: self.owner.header_menu(h, horiz, p)
            )

    def setModel(self, model):
        self.busy = True
        for pane in self.panes:
            pane.hide()
            pane.deleteLater()
        self.panes = []
        self.ruleX.hide()
        self.ruleY.hide()
        self.locked = (0, 0)
        self.anchor = None
        for r in self.hidden[0]:
            self.setRowHidden(r, False)
        for c in self.hidden[1]:
            self.setColumnHidden(c, False)
        self.hidden = [set(), set()]
        super().setModel(model)
        self.busy = False

    def relay(self, t, horizontal, i, n):
        if self.busy or n <= 0:
            return
        self.busy = True
        for other in [self] + self.panes:
            if other != t:
                (other.setColumnWidth if horizontal else other.setRowHeight)(i, n)
        self.busy = False
        self.place()

    def update_view(self, reset=False):
        if not self.model():
            return
        self.busy = True
        sh = self.model().sh
        self.locked = sh.freeze
        if any(self.locked) and not self.panes:
            self.panes = [Pane(self, axes) for axes in ("r", "c", "rc")]
            for p in self.panes:
                p.setModel(self.model())
                p.setSelectionModel(self.selectionModel())
                for h, k in [
                    (p.horizontalHeader(), self.horizontalHeader()),
                    (p.verticalHeader(), self.verticalHeader()),
                ]:
                    h.setDefaultSectionSize(k.defaultSectionSize())
                    h.restoreState(k.saveState())
            reset = True
        for axis, items in enumerate([set(sh.hr), set(sh.hc)]):
            old = self.hidden[axis]
            for t in [self] + self.panes:
                setter = t.setColumnHidden if axis else t.setRowHidden
                for i in old - items:
                    setter(i, False)
                for i in items if reset else items - old:
                    setter(i, True)
            self.hidden[axis] = items
        self.busy = False
        self.place()
        C.QTimer.singleShot(0, self.place)

    def link(self, *_):
        if self.busy or not self.panes:
            return
        for p in self.panes:
            if p.isHidden():
                continue
            p.verticalScrollBar().setValue(
                0 if "r" in p.axes else self.verticalScrollBar().value()
            )
            p.horizontalScrollBar().setValue(
                0 if "c" in p.axes else self.horizontalScrollBar().value()
            )

    def place(self, *_):
        if self.busy or not self.panes:
            return
        self.busy = True
        r, c = self.locked
        a = self.viewport().geometry()
        x, y = a.x(), a.y()
        width = max(
            0,
            min(self.horizontalHeader().sectionPosition(c) if c else 0, a.width() - 55),
        )
        height = max(
            0,
            min(self.verticalHeader().sectionPosition(r) if r else 0, a.height() - 36),
        )
        for p, geometry in zip(
            self.panes,
            [
                (0, y, x + a.width(), height),
                (x, 0, width, y + a.height()),
                (x, y, width, height),
            ],
        ):
            p.verticalHeader().setFixedWidth(x)
            p.horizontalHeader().setFixedHeight(y)
            p.setGeometry(*geometry)
            p.setVisible(geometry[2] > 0 and geometry[3] > 0)
            p.raise_()
        self.ruleX.setGeometry(x + width - 1, 0, 2, y + a.height())
        self.ruleY.setGeometry(0, y + height - 1, x + a.width(), 2)
        self.ruleX.setVisible(width > 0)
        self.ruleY.setVisible(height > 0)
        self.ruleX.raise_()
        self.ruleY.raise_()
        self.busy = False
        self.link()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if hasattr(self, "panes"):
            self.place()

    def scrollTo(self, i, hint=W.QAbstractItemView.EnsureVisible):
        if not i.isValid():
            return
        oldx, oldy = (
            self.horizontalScrollBar().value(),
            self.verticalScrollBar().value(),
        )
        super().scrollTo(i, hint)
        if not self.panes:
            return
        r, c = self.locked
        for bar, old, idx, fixed, pos, pane in [
            (
                self.verticalScrollBar(),
                oldy,
                i.row(),
                r,
                self.rowViewportPosition,
                self.panes[0],
            ),
            (
                self.horizontalScrollBar(),
                oldx,
                i.column(),
                c,
                self.columnViewportPosition,
                self.panes[1],
            ),
        ]:
            if idx < fixed:
                bar.setValue(old)
            elif fixed:
                edge = pane.height() if pane.axes == "r" else pane.width()
                if pos(idx) < edge:
                    bar.setValue(max(0, bar.value() + pos(idx) - edge))
        self.link()

    def mousePressEvent(self, e):
        self.anchor = None
        super().mousePressEvent(e)

    def keyPressEvent(self, e):
        dirs = {
            Qt.Key_Up: (-1, 0),
            Qt.Key_Down: (1, 0),
            Qt.Key_Left: (0, -1),
            Qt.Key_Right: (0, 1),
        }
        k = e.key()
        ctrl = e.modifiers() & (Qt.ControlModifier | Qt.MetaModifier)
        extend = e.modifiers() & Qt.ShiftModifier
        if (
            not self.model()
            or not ctrl
            or (k not in dirs and k not in (Qt.Key_End, Qt.Key_Home))
        ):
            if k not in (Qt.Key_Control, Qt.Key_Shift, Qt.Key_Meta, Qt.Key_Alt):
                self.anchor = None
            return super().keyPressEvent(e)
        sh = self.model().sh
        at = self.currentIndex()
        if not at.isValid():
            at = self.model().index(0, 0)
        r, c = at.row(), at.column()
        if self.anchor is None or self.anchor[1] != at or not extend:
            self.anchor = (at, at)
        if k in (Qt.Key_End, Qt.Key_Home):
            r, c = (len(sh.rows) - 1, sh.m - 1) if k == Qt.Key_End else (0, 0)
            step = -1 if k == Qt.Key_End else 1
            while r in self.hidden[0]:
                r += step
            while c in self.hidden[1]:
                c += step
        else:
            dr, dc = dirs[k]

            def full(a, b):
                v = get(sh.rows[a], b)
                return v is not None and v != ""

            prev = full(r, c)
            run = None
            a, b = r + dr, c + dc
            while 0 <= a < len(sh.rows) and 0 <= b < sh.m:
                if a not in self.hidden[0] and b not in self.hidden[1]:
                    used = full(a, b)
                    if run is None:
                        run = prev and used
                    if run and not used:
                        break
                    r, c = a, b
                    if not run and used:
                        break
                a += dr
                b += dc
        idx = self.model().index(r, c)
        if extend:
            start = self.anchor[0]
            self.anchor = (start, idx)
            sm = self.selectionModel()
            sm.setCurrentIndex(idx, C.QItemSelectionModel.NoUpdate)
            sm.select(
                C.QItemSelection(
                    self.model().index(min(r, start.row()), min(c, start.column())),
                    self.model().index(max(r, start.row()), max(c, start.column())),
                ),
                C.QItemSelectionModel.ClearAndSelect,
            )
        else:
            self.anchor = None
            self.setCurrentIndex(idx)
        self.scrollTo(idx)
        e.accept()


class RangeChecks(W.QListWidget):
    anchor = -1

    def clear(self):
        self.anchor = -1
        super().clear()

    def mousePressEvent(self, e):
        item = self.itemAt(e.position().toPoint())
        if item is not None and e.button() == Qt.LeftButton:
            i = self.row(item)
            if e.modifiers() & Qt.ShiftModifier and 0 <= self.anchor < self.count():
                lo, hi = sorted((self.anchor, i))
                state = self.item(self.anchor).checkState()
                self.batch(
                    [j for j in range(lo, hi + 1) if not self.item(j).isHidden()], state
                )
                e.accept()
                return
            self.anchor = i
            if not hasattr(self, "win"):
                self.setCurrentRow(i)
                self.batch(
                    [i], Qt.Unchecked if item.checkState() == Qt.Checked else Qt.Checked
                )
                e.accept()
                return
        super().mousePressEvent(e)

    def batch(self, rows, state):
        if hasattr(self, "win"):
            hidden = set(self.win.sh.style.hidden)
            keys = set(map(int, self.win.canvas.ids[rows]))
            self.win.visibility(hidden - keys if state == Qt.Checked else hidden | keys)
            return
        self.blockSignals(True)
        for j in rows:
            self.item(j).setCheckState(state)
        self.blockSignals(False)
        self.changed()

    def keyPressEvent(self, e):
        if (
            e.modifiers() & Qt.ShiftModifier
            and e.modifiers() & (Qt.ControlModifier | Qt.MetaModifier)
            and e.key() in (Qt.Key_Down, Qt.Key_Right, Qt.Key_Up, Qt.Key_Left)
        ):
            start = self.anchor if self.anchor >= 0 else self.currentRow()
            if 0 <= start < self.count():
                step = 1 if e.key() in (Qt.Key_Down, Qt.Key_Right) else -1
                rows = [
                    j
                    for j in range(start, self.count() if step == 1 else -1, step)
                    if not self.item(j).isHidden()
                ]
                if rows:
                    self.batch(rows, self.item(start).checkState())
                    self.scrollToItem(self.item(rows[-1]))
                e.accept()
                return
        if e.key() == Qt.Key_Space and self.currentRow() >= 0:
            self.anchor = self.currentRow()
        super().keyPressEvent(e)


class Legend(RangeChecks):
    def __init__(self, owner):
        super().__init__()
        self.win = owner
        self.setUniformItemSizes(True)
        self.setFrameShape(W.QFrame.NoFrame)
        self.setHorizontalScrollMode(W.QAbstractItemView.ScrollPerPixel)
        self.setVerticalScrollMode(W.QAbstractItemView.ScrollPerPixel)
        self.setSelectionMode(W.QAbstractItemView.ExtendedSelection)
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(self.menu)
        self.itemClicked.connect(self.clicked_row)
        self.itemDoubleClicked.connect(
            lambda item: self.win.custom_series(self.row(item))
        )
        self.itemChanged.connect(self.change)
        self.setStyleSheet(
            "QListWidget::item{padding:4px 5px;}QListWidget::item:selected{background:"
            + T["on"]
            + ";color:"
            + T["active"]
            + ";}"
        )

    def reload(self):
        w = self.win
        s = w.sh.style
        self.blockSignals(True)
        self.clear()
        self.setStyleSheet(
            "QListWidget::item{padding:4px 5px;}QListWidget::item:selected{background:"
            + T["on"]
            + ";color:"
            + T["active"]
            + ";}"
        )
        self.setVisible(s.legend and bool(len(w.canvas.ids)))
        if not s.legend or not len(w.canvas.ids):
            self.blockSignals(False)
            return
        sides = s.position in ("左侧", "右侧")
        self.setMaximumSize(16777215, 16777215)
        self.setMinimumSize(0, 0)
        if sides:
            self.setFixedWidth(150)
        else:
            self.setFixedHeight(50)
        self.setHorizontalScrollBarPolicy(
            Qt.ScrollBarAlwaysOff if sides else Qt.ScrollBarAsNeeded
        )
        self.setFlow(W.QListView.TopToBottom if sides else W.QListView.LeftToRight)
        self.setWrapping(False)
        self.setGridSize(C.QSize(124 if sides else 174, 30))
        w.grid6.removeWidget(self)
        w.grid6.addWidget(
            self,
            *{"上方": (1, 1), "下方": (3, 1), "左侧": (2, 0), "右侧": (2, 2)}[
                s.position
            ],
        )
        hidden = set(s.hidden)
        icons = {}
        for k in w.canvas.ids:
            color = w.sh.color(k)
            if color not in icons:
                icons[color] = icon("minus", color)
            txt = w.sh.label(k)
            if w.column_mode() and txt != letter(int(k) + 1) + " 列":
                txt = letter(int(k) + 1) + " · " + txt
            item = W.QListWidgetItem(icons[color], txt, self)
            item.setToolTip(
                txt
                + "   "
                + w.reference(k)
                + "\n单击定位，勾选显示，双击修改名称与颜色，右键可单独显示。"
            )
            item.setCheckState(Qt.Unchecked if k in hidden else Qt.Checked)
        self.blockSignals(False)

    def change(self, item):
        i = self.row(item)
        w = self.win
        if i < 0 or i >= len(w.canvas.ids):
            return
        hidden = set(w.sh.style.hidden)
        key = int(w.canvas.ids[i])
        (hidden.discard if item.checkState() == Qt.Checked else hidden.add)(key)
        w.visibility(hidden)

    def clicked_row(self, item):
        idx = [
            self.row(i) for i in self.selectedItems() if i.checkState() == Qt.Checked
        ]
        self.win.select_series(idx)

    def menu(self, pos):
        it = self.itemAt(pos)
        if not it:
            return
        i = self.row(it)
        w = self.win
        k = int(w.canvas.ids[i])
        menu = W.QMenu(self)
        menu.addAction(
            "仅显示此系列", lambda: w.visibility(set(map(int, w.canvas.ids)) - {k})
        )
        menu.addAction("恢复全部系列", lambda: w.visibility(set()))
        menu.addAction("设置系列名称和颜色", lambda: w.custom_series(i))
        menu.exec(self.viewport().mapToGlobal(pos))


class Popout(W.QDialog):
    def closeEvent(self, e):
        e.ignore()
        self.parent().dock()

    def reject(self):
        self.parent().dock()


class RoleButton(W.QPushButton):
    def __init__(self, variables, fn):
        super().__init__()
        self.variables = variables
        self.setObjectName("border")
        self.setAcceptDrops(True)
        self.setAutoDefault(False)
        self.clicked.connect(lambda: fn())
        self.setMinimumHeight(35)
        self.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Fixed)

    def dragEnterEvent(self, e):
        if e.source() == self.variables:
            e.acceptProposedAction()

    def dropEvent(self, e):
        if e.source() == self.variables:
            e.setDropAction(Qt.CopyAction)
            e.accept()
            self.click()


class Builder(W.QDialog):
    def __init__(self, w):
        super().__init__(w)
        self.w = w
        sh = w.sh
        self.setWindowTitle("图形生成器  ·  " + w.tabs.tabText(w.tabs.currentIndex()))
        self.resize(min(w.width(), 990), min(w.height(), 620))
        v = layout(self, True, (16, 14, 16, 12), 10)
        head = strip(v, "plain")
        head.addWidget(label("图形生成器", "big"))
        head.addStretch()

        def open_box():
            self.reject()
            C.QTimer.singleShot(0, w.box_dialog)

        head.addWidget(button("箱线图…", open_box, kind="border"))
        head.addWidget(
            button("每行一个产品？按行绘图…", self.horizontal, kind="border")
        )
        mid = W.QHBoxLayout()
        mid.setSpacing(18)
        v.addLayout(mid, 1)
        left = W.QWidget()
        left.setFixedWidth(255)
        mid.addWidget(left)
        l = layout(left, True, gap=7)
        s = sh.src
        start = s.r if s and s.mode else (1 if len(sh.rows) > 1 else 0)
        header = s.name + 1 if s and s.mode == 1 and s.name >= 0 else start
        self.spins = []
        for title, lo, val in [
            ("列名所在行", 0, header),
            ("数据起始行", 1, start + 1),
            ("数据结束行", 1, s.t + 1 if s and s.mode else len(sh.rows)),
        ]:
            h = strip(l, "plain", (0, 0, 0, 0))
            h.addWidget(label(title), 1)
            a = W.QSpinBox()
            a.setRange(lo, len(sh.rows))
            if lo == 0:
                a.setSpecialValueText("无表头")
            a.setValue(val)
            a.setMinimumWidth(105)
            h.addWidget(a)
            self.spins.append(a)
        self.filter = line("", "搜索列名或列号")
        l.addWidget(self.filter)
        self.vars = W.QListWidget()
        self.vars.setSelectionMode(W.QAbstractItemView.ExtendedSelection)
        self.vars.setDragEnabled(True)
        self.vars.setDefaultDropAction(Qt.CopyAction)
        self.vars.setUniformItemSizes(True)
        l.addWidget(self.vars, 1)
        l.addWidget(
            label(
                "按住 Shift 连选，按住 "
                + ("⌘" if sys.platform == "darwin" else "Ctrl")
                + " 多选。",
                "sub",
            )
        )
        right = W.QWidget()
        mid.addWidget(right, 1)
        r = layout(right, True, gap=6)
        r.addWidget(
            label(
                "从左侧拖入变量，或选好列后点击下方按钮。双击列名可添加到 Y。",
                "sub",
                True,
            )
        )
        self.roles = [[], [], []]
        self.buttons = []
        for i, n in enumerate(["横轴 X", "纵轴 Y", "分组"]):
            h = strip(r, "plain", (0, 0, 0, 0))
            a = label(n)
            a.setFixedWidth(56)
            h.addWidget(a)
            b = RoleButton(self.vars, lambda i=i: self.assign(i))
            h.addWidget(b, 1)
            self.buttons.append(b)
            h.addWidget(button("清空", lambda i=i: self.clear(i), kind="border"))
        h = strip(r, "plain", (0, 0, 0, 0))
        self.kind = W.QComboBox()
        self.kind.addItems(["散点图", "直线散点图", "平滑线散点图"])
        h.addWidget(self.kind)
        self.title = line("", "图表标题（可选）")
        h.addWidget(self.title, 1)
        self.cut = line("", "可选")
        self.cut.setToolTip(
            "仅过滤图上的测量值，例如输入 999 可隐藏绝对值大于等于 999 的点。"
        )
        self.cut.setMaximumWidth(82)
        h.addWidget(label("忽略 |Y| ≥", "sub"))
        h.addWidget(self.cut)
        self.preview = Canvas(self)
        self.preview.setAttribute(Qt.WA_TransparentForMouseEvents)
        r.addWidget(self.preview, 1)
        self.note = label("", "sub", True)
        r.addWidget(self.note)
        foot = strip(v, "plain", (0, 0, 0, 0))
        foot.addWidget(button("重置变量", self.reset, kind="border"))
        foot.addStretch()
        foot.addWidget(button("取消", self.reject, kind="border"))
        self.apply_button = button("添加到工作表", self.finish, kind="primary")
        foot.addWidget(self.apply_button)
        self.timer = C.QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self.refresh)
        self.filter.textChanged.connect(self.filter_list)
        self.vars.itemDoubleClicked.connect(lambda *_: self.assign(1))
        for a in self.spins:
            a.valueChanged.connect(self.reload)
        self.kind.currentIndexChanged.connect(self.queue)
        self.title.textChanged.connect(self.queue)
        self.cut.textChanged.connect(self.queue)
        self.reload()
        self.refresh()

    def horizontal(self):
        self.reject()
        C.QTimer.singleShot(0, lambda: self.w.source(create=True))

    def reload(self, *_):
        head, start, _ = [a.value() for a in self.spins]
        rows = self.w.sh.rows
        self.vars.clear()
        self.names = []
        for j in range(self.w.sh.m):
            name = (fmt(get(rows[head - 1], j)) if head else "") or letter(
                j + 1
            ) + " 列"
            self.names.append(name)
            sample = fmt(get(rows[start - 1], j))
            text = f"{letter(j + 1)}   {name}    ·    {sample}"
            item = W.QListWidgetItem(text, self.vars)
            item.setData(Qt.UserRole, j)
            item.setToolTip(text)
        self.filter_list()
        self.queue()

    def filter_list(self, *_):
        key = self.filter.text().strip().casefold()
        for j in range(self.vars.count()):
            a = self.vars.item(j)
            a.setHidden(key not in a.text().casefold())

    def reset(self):
        self.roles = [[], [], []]
        self.vars.clearSelection()
        self.queue()

    def clear(self, i):
        self.roles[i] = []
        self.queue()

    def assign(self, i):
        cols = sorted(
            a.data(Qt.UserRole) for a in self.vars.selectedItems() if not a.isHidden()
        )
        if not cols or (i != 1 and len(cols) > 1):
            self.refresh()
            self.note.setText("先在左侧选择一列。只有纵轴 Y 支持多选。")
            return
        self.roles[i] = list(dict.fromkeys(self.roles[i] + cols)) if i == 1 else cols
        self.queue()

    def queue(self, *_):
        self.apply_button.setEnabled(False)
        for i, b in enumerate(self.buttons):
            cols = self.roles[i]
            text = "、".join(
                (
                    self.names[c]
                    if self.names[c] == letter(c + 1) + " 列"
                    else letter(c + 1) + " " + self.names[c]
                )
                for c in cols
            )
            b.setToolTip(text)
            if len(cols) > 2:
                text = f"已选 {len(cols)} 列   ·   " + text
            b.setText(
                b.fontMetrics().elidedText(text, Qt.ElideRight, 300)
                if text
                else [
                    "按采集顺序编号",
                    "请选择一个或多个测量列",
                    "可选 · 按产品编号或类别拆分",
                ][i]
            )
        self.timer.start(180)

    def refresh(self):

        self.timer.stop()
        self.apply_button.setEnabled(False)
        x, y, g = self.roles
        head, start, end = [a.value() for a in self.spins]
        try:
            if start > end:
                raise ValueError("数据结束行应大于或等于起始行。")
            if not y:
                raise ValueError("选择纵轴 Y 后，这里会显示图表预览。")
            if len(set(x + y + g)) != len(x + y + g):
                raise ValueError("同一列不能同时用于多个角色。")
            if g and len(y) > 1:
                raise ValueError(
                    "按产品分组时请只选一列 Y。可清空分组来比较多个测量列。"
                )
            src = Source(
                g[0] if g else head - 1,
                x[0] if x else 0,
                min(y),
                start - 1,
                max(y),
                end - 1,
                bool(x),
                2 if g else 1,
                columns=tuple(y) if not g else (),
            )
            kind = self.kind.currentIndex()
            yn = self.names[y[0]] if len(y) == 1 else "测量值"
            xn = self.names[x[0]] if x else "采集序号（从 0 开始）"
            st = Style(
                title=self.title.text().strip() or yn + " 与 " + xn,
                xlabel=xn,
                ylabel=yn,
                smooth=kind == 2,
                lines=kind != 0,
                dots=kind == 0,
            )
            cut = self.cut.text().strip()
            if cut and not num(cut) > 0:
                raise ValueError("过滤阈值应为正数，或留空。")
            st.exclude = cut
            self.sh = object.__new__(Sheet)
            self.sh.rows = self.w.sh.rows
            self.sh.m = self.w.sh.m
            self.sh.src, self.sh.style = src, st
            data = series(self.sh)
            if data is None:
                raise ValueError("这里没有可绘制的数值，请检查数据范围和测量列。")
            self.preview.setdata(data, st)
            self.note.setText(
                f"预览   ·   {len(data[2]):,} 个系列   ·   第 {start} 至 {end} 行   ·   添加后可双击坐标轴调整刻度。"
            )
            self.apply_button.setEnabled(True)
        except (ValueError, OverflowError) as exc:
            self.preview.setdata(None, Style(title=""))
            self.note.setText(str(exc))

    def finish(self):
        if not self.apply_button.isEnabled():
            return
        w = self.w
        before = list(w.sh.charts)
        self.accept()
        w.commit(
            (
                "charts",
                before,
                before + [(self.sh.src, self.sh.style)],
                w.sh.number,
                len(before),
            )
        )
        w.display(1)
        w.controls()


class BoxDialog(W.QDialog):
    def __init__(self, w, edit=False):
        super().__init__(w)
        self.w = w
        self.edit = edit
        sh = w.sh
        rows = sh.rows
        n = len(rows)
        self.setWindowTitle("箱线图  ·  " + w.tabs.tabText(w.tabs.currentIndex()))
        self.resize(min(1040, w.width()), min(650, w.height()))
        v = layout(self, True, (16, 14, 16, 12), 10)
        v.addWidget(label("箱线图   /   比较测量值的分布", "big"))
        mid = W.QHBoxLayout()
        v.addLayout(mid, 1)
        left = W.QWidget()
        left.setFixedWidth(288)
        mid.addWidget(left)
        l = layout(left, True, (0, 0, 10, 0), 7)
        self.timer = C.QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self.refresh)
        src = sh.src
        head = next(
            (
                i + 1
                for i, row in enumerate(rows[:500])
                if sum(bool(fmt(x)) for x in row) >= 2
            ),
            1,
        )
        if src and src.mode and src.r > 0:
            head = src.r
        if src and src.mode == 1 and src.name >= 0:
            head = src.name + 1
        if head == 1 and all(math.isfinite(num(x)) for x in rows[0] if fmt(x)):
            head = 0
        start = min(n, head + 1)
        end = n
        cols = []
        group = -1
        if edit:
            head = src.name + 1 if src.mode == 1 else src.xrow + 1
            start, end = src.r + 1, src.t + 1
            cols = list(src.columns) or [src.a]
            if src.mode == 2:
                group = src.name
        else:
            rects = list(w.table.selectionModel().selection())
            if rects:
                cols = sorted(
                    {c for r in rects for c in range(r.left(), r.right() + 1)}
                )
                a, b = min(r.top() for r in rects), max(r.bottom() for r in rects)
                if b > a and (a or b < n - 1):
                    if not any(math.isfinite(num(get(rows[a], j))) for j in cols):
                        head = a + 1
                    start, end = (a + 2 if head == a + 1 else a + 1), b + 1
        l.addWidget(label("1   核对数据范围", "heading"))
        self.spins = []
        for caption, low, val in [
            ("列名所在行", 0, head),
            ("数据起始行", 1, start),
            ("数据结束行", 1, end),
        ]:
            h = strip(l, "plain", (0, 0, 0, 0))
            h.addWidget(label(caption), 1)
            a = W.QSpinBox()
            a.setRange(low, n)
            a.setMinimumWidth(108)
            if not low:
                a.setSpecialValueText("无表头")
            a.setValue(val)
            h.addWidget(a)
            self.spins.append(a)
        l.addWidget(label("2   勾选测量列", "heading"))
        self.find = line("", "搜索列名或列号")
        l.addWidget(label("按住 Shift 点末项，连续勾选或取消", "sub"))
        l.addWidget(self.find)
        self.list = RangeChecks()
        self.list.changed = self.queue
        self.list.setToolTip(
            "点击切换勾选，按住 Shift 点击末项，整段沿用首项的勾选状态。"
        )
        self.list.setUniformItemSizes(True)
        self.list.setMinimumHeight(85)
        l.addWidget(self.list, 1)
        l.addWidget(label("3   按哪一列分组？", "heading"))
        self.group = W.QComboBox()
        self.group.setSizeAdjustPolicy(
            W.QComboBox.AdjustToMinimumContentsLengthWithIcon
        )
        l.addWidget(self.group)
        l.addWidget(
            label(
                "多列对比时选“不分组”。按工位比较时，只勾一列测量值，再选择工位列。",
                "sub",
                True,
            )
        )
        self.right = W.QWidget()
        mid.addWidget(self.right, 1)
        r = layout(self.right, True, gap=6)
        bar = strip(r, "plain", (0, 0, 0, 0))
        self.mean = check("显示均值 ×", sh.style.boxmean if edit else False)
        self.med = check("标注中位数", sh.style.boxmedian if edit else True)
        for a in (self.mean, self.med):
            bar.addWidget(a)
            a.toggled.connect(self.queue)
        bar.addStretch()
        bar.addWidget(label("忽略 |值| ≥"))
        self.cut = line(sh.style.exclude if edit else "", "可选")
        self.cut.setFixedWidth(72)
        self.cut.textChanged.connect(self.queue)
        bar.addWidget(self.cut)
        current = sh.style if edit else Style()
        h = strip(r, "plain", (0, 0, 0, 0), 6)
        h.addWidget(label("须线"))
        self.whisk = W.QComboBox()
        self.whisk.addItems(
            ["1.5 倍四分位距", "3 倍四分位距", "最小值至最大值", "第 5 至 95 百分位"]
        )
        self.whisk.setCurrentIndex(current.boxrule)
        h.addWidget(self.whisk, 1)
        h.addWidget(label("箱宽"))
        self.widthbox = W.QSpinBox()
        self.widthbox.setRange(10, 90)
        self.widthbox.setSuffix("%")
        self.widthbox.setValue(current.boxwidth)
        self.widthbox.setMinimumWidth(72)
        h.addWidget(self.widthbox)
        h.addWidget(label("小数位"))
        self.digit = W.QSpinBox()
        self.digit.setRange(-1, 8)
        self.digit.setSpecialValueText("自动")
        self.digit.setValue(current.boxdigits)
        self.digit.setMinimumWidth(65)
        h.addWidget(self.digit)
        h = strip(r, "plain", (0, 0, 0, 0), 6)
        self.outliers = check("显示离群点", current.boxout)
        self.counts = check("显示样本量", current.boxcount)
        for b in (self.outliers, self.counts):
            h.addWidget(b)
            b.toggled.connect(self.queue)
        h.addStretch()
        h.addWidget(label("排序"))
        self.order = W.QComboBox()
        self.order.addItems(["数据原顺序", "中位数升序", "中位数降序", "样本量降序"])
        self.order.setCurrentIndex(current.boxorder)
        h.addWidget(self.order)
        self.order.currentIndexChanged.connect(self.queue)
        self.whisk.currentIndexChanged.connect(self.queue)
        self.widthbox.valueChanged.connect(self.queue)
        self.digit.valueChanged.connect(self.queue)
        self.preview = Canvas(self)
        self.preview.setAttribute(Qt.WA_TransparentForMouseEvents)
        r.addWidget(self.preview, 1)
        r.addWidget(
            label(
                "横线为中位数，箱体为中间 50%。隐藏离群点只改变显示，统计仍包含这些值。",
                "sub",
                True,
            )
        )
        self.stats = W.QTableWidget(0, 9)
        self.stats.setHorizontalHeaderLabels(
            [
                "组别",
                "数量",
                "下须",
                "下四分位",
                "中位数",
                "上四分位",
                "上须",
                "离群数",
                "均值",
            ]
        )
        self.stats.verticalHeader().hide()
        self.stats.horizontalHeader().setDefaultSectionSize(79)
        self.stats.setColumnWidth(0, 102)
        self.stats.horizontalHeader().setDefaultSectionSize(71)
        self.stats.setColumnWidth(1, 49)
        self.stats.setColumnWidth(7, 60)
        self.stats.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        self.stats.setMaximumHeight(140)
        self.stats.setMinimumHeight(84)
        r.addWidget(self.stats)
        h = strip(v, "plain", (0, 0, 0, 0))
        h.addWidget(button("清空勾选", self.clear, kind="border"))
        self.note = label("", "sub", True)
        h.addWidget(self.note, 1)
        h.addWidget(button("取消", self.reject, kind="border"))
        self.ok = button(
            "更新箱线图" if edit else "插入箱线图", self.finish, kind="primary"
        )
        h.addWidget(self.ok)
        self.find.textChanged.connect(self.search)
        self.list.itemChanged.connect(self.queue)
        self.group.currentIndexChanged.connect(self.queue)
        self.populate(set(cols), group, not edit and not cols)
        self.spins[0].valueChanged.connect(self.change_header)
        self.spins[1].valueChanged.connect(self.queue)
        self.spins[2].valueChanged.connect(self.queue)
        self.refresh()

    def change_header(self, i):
        self.spins[1].setValue(i + 1)
        self.populate(set(self.chosen()), self.group.currentIndex() - 1, False)
        self.queue()

    def populate(self, cols, group, auto):
        sh = self.w.sh
        self.list.blockSignals(True)
        self.group.blockSignals(True)
        self.list.clear()
        self.group.clear()
        self.group.addItem("不分组 · 每列一个箱子")
        head, start, end = [a.value() for a in self.spins]
        self.names = []
        preferred = []
        for c in range(sh.m):
            name = fmt(get(sh.rows[head - 1], c)) if head else ""
            title = letter(c + 1) + "   " + (name or "未命名")
            self.names.append(name or letter(c + 1) + " 列")
            self.group.addItem(title)
            item = W.QListWidgetItem(title, self.list)
            item.setToolTip(title)
            item.setCheckState(Qt.Checked if c in cols else Qt.Unchecked)
            if auto and any(
                math.isfinite(num(get(row, c)))
                for row in sh.rows[start - 1 : min(start + 15, end)]
            ):
                rank = (
                    0
                    if "测量值" in name
                    else 2
                    if not name
                    or any(
                        k in name.lower()
                        for k in ["序号", "编号", "时间", "行号", "cycle", "sn", "id"]
                    )
                    else 1
                )
                preferred.append((rank, c))
        if preferred:
            self.list.item(min(preferred)[1]).setCheckState(Qt.Checked)
        self.group.setCurrentIndex(group + 1)
        self.list.blockSignals(False)
        self.group.blockSignals(False)
        self.search()

    def search(self, *_):
        for i in range(self.list.count()):
            item = self.list.item(i)
            item.setHidden(
                self.find.text().strip().casefold() not in item.text().casefold()
            )

    def clear(self):
        self.list.anchor = -1
        self.list.batch(self.chosen(), Qt.Unchecked)
        self.find.clear()

    def chosen(self):
        return [
            i
            for i in range(self.list.count())
            if self.list.item(i).checkState() == Qt.Checked
        ]

    def queue(self, *_):
        self.ok.setEnabled(False)
        self.timer.start(140)

    def refresh(self):
        self.timer.stop()
        self.ok.setEnabled(False)
        self.stats.setRowCount(0)
        head, start, end = [a.value() for a in self.spins]
        cols = self.chosen()
        g = self.group.currentIndex() - 1
        sh = self.w.sh
        try:
            if not cols:
                raise ValueError("在左侧勾选一列测量值，例如扭矩。")
            if start > end or head >= start:
                raise ValueError("请确认表头在数据前，起始行不晚于结束行。")
            if g >= 0 and (len(cols) != 1 or g in cols):
                raise ValueError("分组时只勾一列测量值，分组列只在下拉框中选。")
            cut = self.cut.text().strip()
            if cut and not num(cut) > 0:
                raise ValueError("过滤值需为正数，留空可显示全部数据。")
            z = Source(
                g if g >= 0 else head - 1,
                head - 1,
                min(cols),
                start - 1,
                max(cols),
                end - 1,
                False,
                2 if g >= 0 else 1,
                columns=tuple(cols) if g < 0 else (),
            )
            name = self.names[cols[0]] if len(cols) == 1 else "测量值"
            st = Style(
                boxplot=True,
                title=name + "分布" + (" · 按" + self.names[g] if g >= 0 else ""),
                xlabel=self.names[g] if g >= 0 else "",
                ylabel=name,
                legend=False,
                smooth=False,
                lines=False,
            )
            if self.edit and z == sh.src:
                st = sh.style
            st = replace(
                st,
                boxmean=self.mean.isChecked(),
                boxmedian=self.med.isChecked(),
                boxrule=self.whisk.currentIndex(),
                boxwidth=self.widthbox.value(),
                boxorder=self.order.currentIndex(),
                boxdigits=self.digit.value(),
                boxout=self.outliers.isChecked(),
                boxcount=self.counts.isChecked(),
                exclude=cut,
            )
            self.sh = object.__new__(Sheet)
            self.sh.rows, self.sh.m, self.sh.src, self.sh.style = sh.rows, sh.m, z, st
            data = boxdata(self.sh)
            if data is None:
                raise ValueError("没有可用数字。请检查勾选的列、数据范围和过滤值。")
            self.preview.setdata(data, st)
            self.stats.setRowCount(len(data[2]))
            for i, k in enumerate(data[2]):
                n, lo, q, m, h, hi, out, *_ = self.sh.boxes[k]
                for j, v in enumerate(
                    [
                        self.sh.label(k),
                        str(n),
                        lo,
                        q,
                        m,
                        h,
                        hi,
                        str(len(out)),
                        self.sh.boxes[k][7],
                    ]
                ):
                    item = W.QTableWidgetItem(
                        v
                        if isinstance(v, str)
                        else (
                            f"{v:.6g}" if st.boxdigits < 0 else f"{v:.{st.boxdigits}f}"
                        )
                    )
                    item.setToolTip(item.text())
                    self.stats.setItem(i, j, item)
            count = sum(a[0] for a in self.sh.boxes.values())
            self.note.setText(
                f"{len(data[2])} 个箱子   ·   {count:,} 个有效值   ·   跳过 {(end - start + 1) * len(cols) - count:,} 个空白、无效或过滤值"
            )
            self.ok.setEnabled(True)
        except ValueError as exc:
            self.preview.setdata(None, Style(boxplot=True))
            self.note.setText(str(exc))

    def finish(self):
        if not self.ok.isEnabled():
            return
        w = self.w
        old = list(w.sh.charts)
        new = list(old)
        i = w.sh.number if self.edit else len(old)
        new[i : i + 1] = [(self.sh.src, self.sh.style)]
        self.accept()
        if old != new:
            w.commit(("charts", old, new, w.sh.number, i))
        w.display(1)
        w.controls()


import time
from contextlib import contextmanager


@contextmanager
def wide_rows(path, sheet=None, encoding="utf-8-sig", delimiter=None):
    if path.suffix.lower() == ".csv":
        with path.open(encoding=encoding, newline="") as f:
            if not delimiter:
                header = f.readline()
                f.seek(0)
                delimiter = max((",", ";", "\t"), key=header.count)
            yield csv.reader(f, delimiter=delimiter)
    else:
        book = xl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            ws = book[sheet] if sheet else book.worksheets[0]
            ws.reset_dimensions()
            yield ws.values
        finally:
            book.close()


class CurveStore:
    """Double precision data on local disk. Only one rendering block is decoded at a time."""

    def __init__(self):
        self.file = tempfile.TemporaryFile()
        self.names = []
        self.source_rows = []
        self.low = np.inf
        self.high = -np.inf
        self.skipped = 0
        self.missing = 0
        self.count = 0

    def close(self):
        self.file.close()

    def ingest(
        self,
        path,
        name,
        a,
        b,
        header=0,
        first=1,
        last=None,
        sheet=None,
        encoding="utf-8-sig",
        delimiter=None,
        progress=None,
        real=True,
    ):
        self.m = b - a + 1
        if (
            a < 0
            or self.m < 2
            or first < 0
            or (real and (header < 0 or header >= first))
            or (last is not None and last < first)
        ):
            raise ValueError(
                "请检查列范围和数据起止行。角度行应在数据上方，测量列至少两列。"
            )
        self.block = max(1, min(2048, 260000 // self.m))
        self.x = None if real else np.arange(self.m, dtype=float)
        buf = []
        nums = []
        titles = []

        def flush():
            if not buf:
                return
            try:
                arr = np.asarray(buf, dtype=np.float64)
            except (ValueError, TypeError, OverflowError):
                arr = np.array([[num(v) for v in z] for z in buf])
            valid = np.isfinite(arr)
            arr[~valid] = np.nan
            keep = valid.any(axis=1)
            self.skipped += len(arr) - int(keep.sum())
            if keep.any():
                if not keep.all():
                    arr = arr[keep]
                self.missing += int(np.isnan(arr).sum())
                self.low = min(self.low, float(np.nanmin(arr)))
                self.high = max(self.high, float(np.nanmax(arr)))
                self.file.write(arr.tobytes())
                self.names.extend(v for v, ok in zip(titles, keep) if ok)
                self.source_rows.extend(v for v, ok in zip(nums, keep) if ok)
                self.count += len(arr)
            if progress:
                progress(nums[-1], self.count)
            buf.clear()
            nums.clear()
            titles.clear()

        with wide_rows(path, sheet, encoding, delimiter) as records:
            for j, row in enumerate(records):
                if last is not None and j > last:
                    break
                if real and j == header:
                    self.x = np.array([num(v) for v in row[a : b + 1]])
                    if len(self.x) != self.m or not np.isfinite(self.x).all():
                        raise ValueError(
                            "横坐标行含空白或非数字。请缩小测量列范围，或取消真实 X。"
                        )
                if j < first:
                    continue
                part = row[a : b + 1]
                if len(part) < self.m:
                    part = list(part) + [None] * (self.m - len(part))
                buf.append(part)
                titles.append(fmt(get(row, name)) or f"第 {j + 1} 行")
                nums.append(j + 1)
                if len(buf) >= self.block:
                    flush()
            flush()
        if self.x is None or not self.count:
            raise ValueError("没有有效数据，请核对表头和测量列。")
        self.file.flush()

    def read(self, i, n):
        self.file.seek(i * self.m * 8)
        return np.frombuffer(self.file.read(n * self.m * 8), dtype=np.float64).reshape(
            -1, self.m
        )

    def get(self, indices):
        return np.vstack([self.read(int(i), 1) for i in indices])


def smoothblock(y):
    # Equally spaced PCHIP, using the acquisition index instead of a sorted X.
    n, m = y.shape
    if m < 3:
        return y
    out = np.full((n, 4 * m - 3), np.nan)
    out[:, ::4] = y
    good = np.isfinite(y).all(axis=1)
    if good.any():
        v = y if good.all() else y[good]
        d = np.diff(v, axis=1)
        slopes = np.zeros_like(v)
        left, right = d[:, :-1], d[:, 1:]
        np.divide(
            2 * left * right,
            left + right,
            out=slopes[:, 1:-1],
            where=(left * right > 0),
        )
        for pos, k in ((0, 1), (-1, -2)):
            u = d[:, pos]
            t = (3 * u - d[:, k]) * 0.5
            slopes[:, pos] = np.where(
                t * u <= 0, 0, np.sign(u) * np.minimum(np.abs(t), 3 * np.abs(u))
            )
        for j in (1, 2, 3):
            t = j / 4
            part = (
                v[:, :-1]
                + t * t * (3 - 2 * t) * d
                + t * (1 - t) * ((1 - t) * slopes[:, :-1] - t * slopes[:, 1:])
            )
            if good.all():
                out[:, j::4] = part
            else:
                out[good, j::4] = part
    for i in np.flatnonzero(~good):
        edges = np.flatnonzero(np.diff(np.r_[False, np.isfinite(y[i]), False]))
        for a, b in edges.reshape(-1, 2):
            if b - a >= 2:
                out[i, a * 4 : (b - 1) * 4 + 1] = PchipInterpolator(
                    np.arange(a, b), y[i, a:b]
                )(np.arange(a * 4, (b - 1) * 4 + 1) * 0.25)
    return out


def raster_block(p, x, y, shapecolor, chosen=False):
    # Separate adjacent curves with an explicit break. Do not connect gaps.
    width = 2 if chosen else 0
    p.setPen(G.QPen(shapecolor, width))
    size = len(x)
    for i in range(0, len(y), max(1, 95000 // size)):
        part = y[i : i + max(1, 95000 // size)]
        valid = np.isfinite(part)
        xx = np.tile(x, len(part))
        conn = np.ones(part.shape, dtype=np.int32)
        conn[:, -1] = 0
        if not valid.all():
            conn[:, :-1] = valid[:, :-1] & valid[:, 1:]
            isolated = (
                valid
                & ~np.pad(valid, [(0, 0), (1, 0)])[:, :-1]
                & ~np.pad(valid, [(0, 0), (0, 1)])[:, 1:]
            )
            rr, cc = np.where(isolated)
            if len(rr):
                px = x[cc]
                py = part[rr, cc]
                p.drawPath(
                    arrayToQPath(
                        np.column_stack((px, px + 1)).ravel(),
                        np.repeat(py, 2),
                        connect="pairs",
                    )
                )
            part = np.where(valid, part, 0)
        p.drawPath(
            arrayToQPath(xx, part.ravel(), connect=conn.ravel(), finiteCheck=False)
        )


def render_batch(image, rect, bounds, x, y, smooth=False, chosen=False):
    a, b, c, d = bounds
    xx = rect.left() + (x - a) * (rect.width() / (b - a))
    if smooth:
        y = smoothblock(y)
    yy = rect.top() + (d - y) * (rect.height() / (d - c))
    p = G.QPainter(image)
    try:
        p.setClipRect(rect)
        raster_block(p, xx, yy, G.QColor("#e06b12" if chosen else "#196bcc"), chosen)
    finally:
        p.end()


class DiskTable(C.QAbstractTableModel):
    def __init__(self, w):
        super().__init__(w)
        self.w = w
        self.rows = range(0)
        self.index0 = -1

    def reset(self, rows):
        self.beginResetModel()
        self.rows = rows
        self.index0 = -1
        self.endResetModel()

    def rowCount(self, parent=C.QModelIndex()):
        return 0 if parent.isValid() else len(self.rows)

    def columnCount(self, parent=C.QModelIndex()):
        return 0 if parent.isValid() or not self.w.store else self.w.store.m + 2

    def data(self, idx, role=Qt.DisplayRole):
        if role != Qt.DisplayRole or not idx.isValid():
            return
        store = self.w.store
        k = int(self.rows[idx.row()])
        j = idx.column()
        if j == 0:
            return str(store.source_rows[k])
        if j == 1:
            return store.names[k]
        if k != self.index0:
            self.line = store.read(k, 1)[0]
            self.index0 = k
        v = self.line[j - 2]
        return fmt(float(v)) if np.isfinite(v) else ""

    def headerData(self, j, o, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return
        if o == Qt.Vertical:
            return str(j + 1)
        return ["源行号", "产品编号"][j] if j < 2 else fmt(float(self.w.store.x[j - 2]))


class BatchCanvas(Canvas):
    def __init__(self, win):
        self.done = 0
        self.layer = None
        self.focusrow = None
        self.timer = C.QTimer(win)
        self.paused = False
        self.timer.setInterval(1)
        self.timer.timeout.connect(self.advance)
        super().__init__(win)
        self.style = Style(title="多曲线总览", xlabel="横坐标", legend=False)

    def load_store(self):
        s = self.win.store
        self.ids = range(s.count)
        self.view = self.allview = (
            *padded(s.x.min(), s.x.max()),
            *padded(s.low, s.high),
        )
        self.focusrow = None
        self.paused = False
        self.win.stop.setText("暂停")
        self.redraw()

    def redraw(self):
        self.idle.stop()
        self.timer.stop()
        self.done = 0
        s = self.win.store
        if not s:
            self.update()
            return
        self.smooth = self.win.smoothing.isChecked()
        self.x = smoothblock(s.x[None])[0] if self.smooth else s.x
        self.baseview = self.view
        self.layer = G.QImage(1200, 650, G.QImage.Format_ARGB32_Premultiplied)
        self.layer.fill(Qt.transparent)
        if not self.paused:
            self.timer.start()
        self.update()
        self.win.progress()

    def motion(self):
        self.timer.stop()
        self.idle.start(260)
        self.update()

    def advance(self):
        s = self.win.store
        if not s or self.done >= s.count:
            self.timer.stop()
            return
        try:
            data = s.read(self.done, min(s.block, s.count - self.done))
            if not len(data):
                raise IOError("临时数据读取失败")
            render_batch(
                self.layer,
                C.QRectF(0, 0, 1200, 650),
                self.baseview,
                self.x,
                data,
                self.smooth,
            )
            self.done += len(data)
            if self.done >= s.count:
                self.timer.stop()
            self.win.progress()
            self.update()
        except Exception as e:
            self.timer.stop()
            self.paused = True
            self.win.stop.setText("继续")
            self.win.status.setText("绘制中断  " + str(e))

    def paintEvent(self, event):
        p = G.QPainter(self)
        try:
            self.background(p)
            if self.layer is None:
                return
            z = self.box()
            p.setClipRect(z)
            a, b, c, d = self.baseview
            x1, y1 = self.toscreen(a, d)
            x2, y2 = self.toscreen(b, c)
            p.drawImage(C.QRectF(x1, y1, x2 - x1, y2 - y1), self.layer)
            if self.focusrow is not None:
                data = self.win.store.read(self.focusrow, 1)
                if self.smooth:
                    data = smoothblock(data)
                xx, yy = self.toscreen(self.x, data)
                raster_block(p, xx, yy, G.QColor(T["hit"]), True)
            if self.rectpick:
                p.setPen(G.QPen(G.QColor(T["hit"]), 1.5, Qt.DashLine))
                p.drawRect(self.rectpick)
        finally:
            p.end()

    def mouseReleaseEvent(self, e):
        if self.start is None:
            return
        if e.button() != Qt.LeftButton:
            return
        if (self.start - e.position()).manhattanLength() < 5 or self.drag == 1:
            a = self.start
            self.start = self.rectpick = None
            self.setCursor(Qt.OpenHandCursor if not self.mode else Qt.CrossCursor)
            pt = e.position()
            near = (a - pt).manhattanLength() < 5
            z = (
                C.QRectF(pt.x() - 5, pt.y() - 5, 10, 10)
                if near
                else C.QRectF(a, pt).normalized()
            )
            x0, y0 = self.todata(z.bottomLeft())
            x1, y1 = self.todata(z.topRight())
            self.win.match_box(x0, x1, y0, y1)
            self.update()
        else:
            super().mouseReleaseEvent(e)

    def mouseDoubleClickEvent(self, e):
        self.start = None
        self.home()


class LargeWindow(W.QDialog):
    def __init__(self, parent=None):
        super().__init__(parent, Qt.Window)
        self.store = None
        self.setWindowTitle("曲线工作簿 11   ·   海量曲线   /   只读")
        size = W.QApplication.primaryScreen().availableGeometry()
        self.resize(
            min(1180, int(size.width() * 0.96)), min(735, int(size.height() * 0.89))
        )
        v = layout(self, True, (12, 10, 12, 10), 7)
        h = strip(v, "plain")
        h.addWidget(label("海量曲线", "heading"))
        self.smoothing = check("平滑线", True)
        h.addWidget(self.smoothing)
        self.buttons = []
        for j, t in enumerate(["平移", "框选曲线", "局部放大"]):
            b = button(t, lambda j=j: self.mode(j), kind="border")
            b.setCheckable(True)
            h.addWidget(b)
            self.buttons.append(b)
        h.addWidget(button("恢复全图", lambda: self.canvas.home(), kind="border"))
        h.addStretch()
        self.stop = button("暂停", self.pause, kind="border")
        h.addWidget(self.stop)
        self.pngbtn = button("保存视图 PNG", self.png, kind="primary")
        h.addWidget(self.pngbtn)
        self.status = label("准备读取", "count")
        v.addWidget(self.status)
        self.bar = W.QProgressBar()
        self.bar.setTextVisible(False)
        self.bar.setFixedHeight(5)
        v.addWidget(self.bar)
        split = W.QSplitter(Qt.Vertical)
        v.addWidget(split, 1)
        self.canvas = BatchCanvas(self)
        split.addWidget(self.canvas)
        block = W.QWidget()
        bot = layout(block, True, gap=5)
        h = strip(bot, "plain")
        self.query = line("", "按编号搜索，回车筛选")
        self.query.returnPressed.connect(self.find)
        h.addWidget(self.query, 1)
        h.addWidget(button("查找", self.find, kind="border"))
        h.addWidget(button("全部记录", self.allrows, kind="border"))
        self.hint = label("", "sub")
        self.hint.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Preferred)
        h.addWidget(self.hint, 2)
        self.table = W.QTableView()
        self.model = DiskTable(self)
        self.table.setModel(self.model)
        self.table.verticalHeader().setDefaultSectionSize(26)
        self.table.setSelectionBehavior(W.QAbstractItemView.SelectRows)
        self.table.setSelectionMode(W.QAbstractItemView.SingleSelection)
        self.table.selectionModel().currentChanged.connect(self.locate)
        bot.addWidget(self.table, 1)
        split.addWidget(block)
        split.setSizes([490, 175])
        self.mode(0)
        self.smoothing.toggled.connect(self.canvas.redraw)
        v.addWidget(
            label(
                "所有有效行均参与绘制。单击或框选可筛选下表，点表格行高亮一条曲线。筛选不删除原始数据。",
                "sub",
                True,
            )
        )

    def mode(self, i):
        self.canvas.setmode(i)
        for j, b in enumerate(self.buttons):
            b.setChecked(j == i)

    def open_path(self, path, name, a, b, **kwargs):
        tmp = CurveStore()
        try:
            tmp.ingest(path, name, a, b, **kwargs)
        except BaseException:
            tmp.close()
            raise
        if self.store:
            self.store.close()
        self.store = tmp
        self.setWindowTitle(path.name + "   —   海量曲线 11  ·  只读")
        self.model.reset(range(tmp.count))
        self.table.setColumnWidth(1, 150)
        self.canvas.load_store()
        self.allrows()

    def locate(self, idx, *_):
        if not idx.isValid():
            return
        k = int(self.model.rows[idx.row()])
        self.canvas.focusrow = k
        self.hint.setText(
            f"匹配 {len(self.model.rows):,} 条   ·   源表第 {self.store.source_rows[k]:,} 行   ·   {self.store.names[k]}"
        )
        self.canvas.update()

    def progress(self):
        c = self.canvas
        s = self.store
        if not s:
            return
        self.status.setText(
            f"有效曲线 {s.count:,} 条    ·    每条 {s.m:,} 个位置    ·    已绘制 {c.done:,} / {s.count:,}    ·    跳过 {s.skipped:,} 行    ·    缺失 {s.missing:,} 点"
        )
        self.bar.setValue(int(100 * c.done / s.count))
        self.stop.setEnabled(c.done < s.count)
        self.pngbtn.setEnabled(c.done == s.count)

    def pause(self):
        c = self.canvas
        c.paused = not c.paused
        self.stop.setText("继续" if c.paused else "暂停")
        if c.paused:
            c.timer.stop()
        else:
            c.timer.start()

    def matches(self, ids):
        self.canvas.focusrow = None
        self.model.reset(ids)
        if len(ids):
            self.table.setCurrentIndex(self.model.index(0, 1))
        else:
            self.hint.setText("未找到匹配的曲线。")
        self.canvas.update()

    def allrows(self):
        self.query.clear()
        self.canvas.focusrow = None
        self.model.reset(range(self.store.count))
        self.hint.setText(f"共 {self.store.count:,} 条，点击行查看")
        self.canvas.update()

    def find(self):
        q = self.query.text().strip().casefold()
        if not q:
            return self.allrows()
        self.matches(
            np.fromiter(
                (i for i, n in enumerate(self.store.names) if q in n.casefold()),
                dtype=np.int64,
            )
        )

    def match_box(self, x0, x1, y0, y1):
        c = self.canvas
        s = self.store
        c.timer.stop()
        self.query.clear()
        dlg = W.QProgressDialog("按当前线型检查所有曲线…", "取消", 0, s.count, self)
        dlg.setWindowModality(Qt.WindowModal)
        dlg.setMinimumDuration(100)
        hit = np.zeros(s.count, dtype=bool)
        self.smoothing.setEnabled(False)
        try:
            for i in range(0, s.count, s.block):
                dlg.setValue(i)
                if dlg.wasCanceled():
                    return
                y = s.read(i, min(s.block, s.count - i))
                viable = (np.nanmin(y, axis=1) <= y1) & (np.nanmax(y, axis=1) >= y0)
                if not viable.any():
                    continue
                y = y[viable]
                if c.smooth:
                    y = smoothblock(y)
                found = intersection(c.x, y, x0, x1, y0, y1)
                hit[i + np.flatnonzero(viable)[found]] = True
            self.matches(np.flatnonzero(hit))
        finally:
            dlg.close()
            self.smoothing.setEnabled(True)
            if not c.paused and c.done < s.count:
                c.timer.start()

    def png(self):
        path, _ = W.QFileDialog.getSaveFileName(
            self, "保存当前图表", "多曲线.png", "图片 (*.png)"
        )
        if path and not self.canvas.grab().save(
            path if path.lower().endswith(".png") else path + ".png"
        ):
            W.QMessageBox.warning(self, "保存失败", "请检查文件路径和可用空间。")

    def done(self, result):
        self.canvas.timer.stop()
        self.canvas.idle.stop()
        if self.store:
            self.store.close()
        super().done(result)


class Window(W.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("曲线工作簿 11")
        self.setMinimumSize(850, 510)
        screen = W.QApplication.primaryScreen().availableGeometry()
        self.resize(
            min(1370, int(screen.width() * 0.93)), min(860, int(screen.height() * 0.9))
        )
        self.setAcceptDrops(True)
        self.sheets = {}
        self.sh = None
        self.source_window = self.picker = self.adjust_refs = None
        self.model = None
        self.path = None
        self.dirty = False
        self.sync = False
        self.pop = None
        self.findpos = None
        self.last_split = []
        self.visible_mode = 1
        self._keys = []
        root = W.QWidget()
        self.setCentralWidget(root)
        main = layout(root, True)
        top = strip(main, "top", (12, 8, 12, 8), 4)
        self.openbtn = button(
            "打开", self.openfile, "打开 Excel 或 CSV 文件", "open", "primary"
        )
        top.addWidget(self.openbtn)
        top.addWidget(
            button(
                "海量曲线",
                self.huge,
                "按行分批绘制，适合大型 CSV 和 Excel 数据",
                kind="border",
            )
        )
        self.savebtn = button(
            "保存", self.save, "保存绘图工程，首次保存时选择位置", "save"
        )
        top.addWidget(self.savebtn)
        self.buildbtn = button(
            "图形生成器",
            self.builder,
            "分配横轴、纵轴和分组变量，实时预览",
            "chart",
            "border",
        )
        top.addWidget(self.buildbtn)
        self.boxbtn = button(
            "箱线图",
            self.box_dialog,
            "选中数据列后点击，或在预览里勾选测量列",
            kind="border",
        )
        top.addWidget(self.boxbtn)
        divider(top, True)
        self.undo = button("撤销", self.back, "撤销编辑、删除或图表设置", "undo")
        self.redo = button("重做", self.forward, "恢复刚撤销的操作", "redo")
        self.remove = button(
            "删除行",
            self.delete,
            "核对所选行号和产品编号，再确认删除",
            "trash",
            "remove",
        )
        for b in (self.undo, self.redo, self.remove):
            top.addWidget(b)
        top.addStretch()
        self.modes = []
        for i, (text, ic, tip) in enumerate(
            [
                ("表格", "grid", "隐藏图表，显示完整表格"),
                ("并排", "split", "左边表格，右边图表。拖动分隔线调节宽度"),
                ("图表", "chart", "放大图表，保留当前选区"),
            ]
        ):
            b = button(text, lambda i=i: self.display(i), tip, ic)
            b.setCheckable(True)
            self.modes.append(b)
            top.addWidget(b)
        divider(top, True)
        self.themebtn = button("深色", self.flip, "切换深色或浅色外观", "dark")
        top.addWidget(self.themebtn)
        top.addWidget(button("帮助", self.help, "查看操作说明和快捷键", "help"))
        self.stack = W.QStackedWidget()
        main.addWidget(self.stack, 1)
        start = W.QWidget()
        start.setObjectName("paper")
        st = layout(start, True, (30, 22, 30, 22), 12)
        st.addStretch()
        logo = label("")
        self.logo = logo
        st.addWidget(logo, 0, Qt.AlignHCenter)
        for txt, k in [
            ("打开一份测量数据", "big"),
            ("把 Excel 或 CSV 文件拖到这里，或点下面的按钮选择文件。", "sub"),
        ]:
            st.addWidget(label(txt, k), 0, Qt.AlignHCenter)
        st.addSpacing(7)
        st.addWidget(
            button(
                "选择本地文件",
                self.openfile,
                "支持 .xlsx、.csv 和 .qplot",
                "open",
                "primary",
            ),
            0,
            Qt.AlignHCenter,
        )
        st.addWidget(
            button("从剪贴板新建", self.from_clip, kind="border"), 0, Qt.AlignHCenter
        )
        st.addWidget(
            button("跟着示例画箱线图", self.box_demo, kind="border"), 0, Qt.AlignHCenter
        )
        st.addSpacing(18)
        st.addWidget(
            label("读取已有散点图  ·  按行、按列或分组绘图  ·  仅在本机处理", "sub"),
            0,
            Qt.AlignHCenter,
        )
        st.addStretch()
        self.stack.addWidget(start)
        content = W.QWidget()
        self.stack.addWidget(content)
        v = layout(content, True)
        formula = strip(v, "strip", (12, 6, 12, 6), 7)
        self.location = line("", "定位")
        self.location.setToolTip("输入单元格地址后回车定位，例如 K25")
        self.location.setFixedWidth(83)
        self.location.returnPressed.connect(self.goto)
        formula.addWidget(self.location)
        formula.addWidget(label("内容", "sub"))
        self.value = line("", "单击表格查看内容，修改后按回车确认")
        self.value.returnPressed.connect(self.value_edit)
        self.value.editingFinished.connect(
            lambda: self.flush_edit() if self.value.isModified() else None
        )
        formula.addWidget(self.value, 1)
        self.panesbtn = button(
            "冻结 / 隐藏 ▾",
            self.view_menu,
            "按工作表设置冻结窗格和隐藏行列",
            kind="border",
        )
        formula.addWidget(self.panesbtn)
        self.insbtn = button(
            "插入 / 填充 ▾",
            self.insert_menu,
            "插入行列，或按起点、终点、步长生成数列",
            kind="border",
        )
        formula.addWidget(self.insbtn)
        divider(formula, True)
        self.search = line("", "查找产品编号")
        self.search.setMinimumWidth(148)
        self.search.setMaximumWidth(238)
        self.search.setToolTip(
            "支持部分编号。回车查下一项，按上、下箭头按钮切换同编号的测量记录。"
        )
        self.search.setClearButtonEnabled(True)
        self.search.returnPressed.connect(self.find)
        self.search.textChanged.connect(self.reset_find)
        formula.addWidget(self.search, 1)
        self.matches = label("", "sub")
        formula.addWidget(self.matches)
        formula.addWidget(
            button("", lambda: self.find(-1), "上一条匹配记录", "prev", "small")
        )
        formula.addWidget(button("", self.find, "下一条匹配记录", "next", "small"))
        divider(v)
        self.split = W.QSplitter(Qt.Horizontal)
        self.split.setChildrenCollapsible(False)
        self.split.setHandleWidth(5)
        self.split.setOpaqueResize(False)
        v.addWidget(self.split, 1)
        self.table = DataGrid(self)
        self.table.setMinimumWidth(210)
        self.table.setWordWrap(False)
        self.table.pressed.connect(lambda _: self.search.clear())
        self.table.setFrameShape(W.QFrame.NoFrame)
        self.table.setSelectionMode(W.QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(
            W.QAbstractItemView.DoubleClicked
            | W.QAbstractItemView.EditKeyPressed
            | W.QAbstractItemView.AnyKeyPressed
        )
        self.table.setHorizontalScrollMode(W.QAbstractItemView.ScrollPerPixel)
        self.table.setVerticalScrollMode(W.QAbstractItemView.ScrollPerPixel)
        self.table.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.table.horizontalHeader().setDefaultSectionSize(102)
        self.table.horizontalHeader().setMinimumSectionSize(38)
        self.table.horizontalHeader().setFixedHeight(28)
        self.table.verticalHeader().setDefaultAlignment(Qt.AlignCenter)
        self.table.verticalHeader().setDefaultSectionSize(28)
        self.table.verticalHeader().setMinimumWidth(43)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.menu)
        self.split.addWidget(self.table)
        self.panel = W.QWidget()
        self.panel.setObjectName("paper")
        panel = layout(self.panel, True)
        title = strip(panel, "paper", (13, 8, 9, 4), 4)
        self.title = label("开合曲线", "heading")
        self.title.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Preferred)
        title.addWidget(self.title, 1)
        self.sourcebtn = button(
            "选择数据", self.source, "设置编号、横坐标和测量值范围", "grid"
        )
        self.formatbtn = button(
            "图表设置", self.settings, "修改曲线、标题和坐标轴", "settings"
        )
        self.popbtn = button(
            "", self.float_toggle, "移到独立窗口，可拖动和调整大小", "float", "small"
        )
        for b in (
            self.sourcebtn,
            self.formatbtn,
            button("", self.png, "将当前图表导出为图片", "png", "small"),
            self.popbtn,
        ):
            title.addWidget(b)
        nav = strip(panel, "paper", (9, 3, 10, 5), 2)
        self.tools = []
        for i, (text, ic, tip) in enumerate(
            [
                ("平移", "pan", "拖动移动视野，单击选择最近一条曲线"),
                ("框选曲线", "box", "拖出矩形，选中所有经过该区域的曲线"),
                ("局部放大", "zoom", "拖出矩形放大，双击绘图区恢复全图"),
            ]
        ):
            b = button(text, lambda i=i: self.tool(i), tip, ic, "small")
            b.setCheckable(True)
            self.tools.append(b)
            nav.addWidget(b)
        nav.addStretch()
        nav.addWidget(
            button("", lambda: self.canvas.zoom(1.45), "缩小", "minus", "small")
        )
        nav.addWidget(
            button("", lambda: self.canvas.zoom(1 / 1.45), "放大", "plus", "small")
        )
        nav.addWidget(
            button(
                "全图", lambda: self.canvas.home(), "恢复完整数据范围", "full", "small"
            )
        )
        self.chooser = W.QComboBox()
        self.chooser.setSizeAdjustPolicy(
            W.QComboBox.AdjustToMinimumContentsLengthWithIcon
        )
        self.chooser.setMinimumContentsLength(5)
        self.chooser.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Fixed)
        self.chooser.setToolTip("切换工作表中的原图、识别结果或自建图表")
        self.chooser.currentIndexChanged.connect(self.pick_chart)
        title.removeWidget(self.title)
        self.title.hide()
        title.insertWidget(0, self.chooser, 1)
        title.insertWidget(
            1,
            button(
                "",
                lambda: self.source(create=True),
                "新建图表，保留现有图表",
                "plus",
                "small",
            ),
        )
        self.formatbtn.setText("图表元素")
        self.canvas = Canvas(self)
        self.stage = W.QWidget()
        self.stage.setObjectName("paper")
        self.grid6 = W.QGridLayout(self.stage)
        self.grid6.setSpacing(0)
        self.grid6.setContentsMargins(0, 0, 0, 0)
        self.grid6.addWidget(self.canvas, 2, 1)
        self.grid6.setColumnStretch(1, 1)
        self.grid6.setRowStretch(2, 1)
        self.legend = Legend(self)
        self.grid6.addWidget(self.legend, 3, 1)
        panel.addWidget(self.stage, 1)
        self.legbutton = button(
            "图例", self.legmenu, "选择图例位置、显示或隐藏系列", kind="border"
        )
        nav.insertWidget(3, self.legbutton)
        self.chart_title = label("", "heading")
        self.chart_title.setAlignment(Qt.AlignCenter)
        self.chart_title.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Preferred)
        self.grid6.addWidget(self.chart_title, 0, 0, 1, 3)
        divider(panel)
        foot = strip(panel, "paper", (12, 4, 10, 4), 5)
        self.hint = label("", "sub")
        self.hint.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Preferred)
        foot.addWidget(self.hint, 1)
        self.clearbtn = button(
            "清除选择",
            lambda: self.select_series([]),
            "取消当前高亮，不会删除数据",
            "close",
            "small",
        )
        foot.addWidget(self.clearbtn)
        self.panel.setMinimumWidth(460)
        self.split.addWidget(self.panel)
        self.split.setStretchFactor(0, 4)
        self.split.setStretchFactor(1, 6)
        self.tool(0)
        divider(v)
        foot = strip(v, "footer", (10, 3, 12, 3), 10)
        self.tabs = W.QTabBar()
        self.tabs.setExpanding(False)
        self.tabs.setDrawBase(False)
        self.tabs.setUsesScrollButtons(True)
        self.tabs.setMaximumWidth(550)
        self.tabs.currentChanged.connect(self.switch)
        foot.addWidget(self.tabs)
        self.summary = label("", "sub")
        foot.addWidget(self.summary)
        self.message = label("", "sub")
        self.message.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.message.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Preferred)
        foot.addWidget(self.message, 1)
        self.origin = None
        self.menus()
        self.configure_theme()
        self.controls()
        for key, fn in [
            ("Ctrl+Y", self.forward),
            ("Ctrl+=", lambda: self.canvas.zoom(0.7)),
            ("Ctrl+-", lambda: self.canvas.zoom(1.4)),
            ("Esc", self.escape),
        ]:
            sc = G.QShortcut(G.QKeySequence(key), self)
            sc.activated.connect(fn)
            self._keys.append(sc)

    def configure_theme(self):
        dark = T is DARK
        self.themebtn.glyph = "light" if dark else "dark"
        self.themebtn.setText("浅色" if dark else "深色")
        self.themebtn.setIcon(icon(self.themebtn.glyph))
        for action in self.search.actions():
            if action.objectName() == "glass":
                self.search.removeAction(action)
        self.search.addAction(
            icon("search", T["sub"]), W.QLineEdit.LeadingPosition
        ).setObjectName("glass")
        self.logo.setPixmap(icon("chart", T["accent"]).pixmap(52, 52))
        self.table.viewport().update()
        if self.sh:
            self.legend.reload()
        self.canvas.redraw()

    def flip(self):
        theme(T is LIGHT)
        C.QSettings().setValue("appearance", "dark" if T is DARK else "light")
        self.configure_theme()

    def controls(self):
        have = bool(self.sh)
        self.undo.setEnabled(have and bool(self.sh.past))
        self.redo.setEnabled(have and bool(self.sh.future))
        self.savebtn.setEnabled(have)
        self.buildbtn.setEnabled(have and not self.source_window)
        self.boxbtn.setEnabled(have and not self.source_window)
        self.panesbtn.setEnabled(have)
        self.insbtn.setEnabled(have)
        if have:
            self.panesbtn.setText(
                "冻结 / 隐藏 ●"
                if self.sh.hr or self.sh.hc or any(self.sh.freeze)
                else "冻结 / 隐藏 ▾"
            )
        if have:
            st = self.sh
            self.panesbtn.setToolTip(
                f"冻结 {st.freeze[0]} 行 {st.freeze[1]} 列，隐藏 {len(st.hr)} 行 {len(st.hc)} 列。仅影响表格显示。"
            )
        for a in self.doc_actions:
            a.setEnabled(have)
        self.remove.setEnabled(
            have
            and self.model is not None
            and not self.source_window
            and bool(self.rows_selected())
            and not self.column_mode()
        )
        self.clearbtn.setVisible(bool(len(self.canvas.selected)))
        for i, b in enumerate(self.modes):
            b.setEnabled(have)
            b.setChecked(have and i == self.visible_mode)
        fname = (
            self.path.name
            if self.path
            else ("未命名工作簿" if have else "曲线工作簿 11")
        )
        self.setWindowTitle(
            ("●  " if self.dirty else "")
            + fname
            + ("   —   曲线工作簿 11" if self.path else "")
        )

    def notice(self, text):
        self.message.setText(text)
        self.message.setToolTip(text)

    def warn(self, text):
        W.QMessageBox.warning(self, "操作提示", str(text))

    def confirm(self, title, text, yes):
        box = W.QMessageBox(self)
        box.setWindowTitle(title)
        box.setTextFormat(Qt.PlainText)
        box.setText(text)
        ok = box.addButton(yes, W.QMessageBox.AcceptRole)
        no = box.addButton("取消", W.QMessageBox.RejectRole)
        box.setDefaultButton(no)
        box.exec()
        self.activateWindow()
        return box.clickedButton() == ok

    def menus(self):
        self.doc_actions = []
        self.prefs = C.QSettings()

        def add(menu, name, fn, key="", doc=True):
            a = menu.addAction(name)
            a.triggered.connect(lambda checked=False: fn())
            if key:
                a.setShortcut(G.QKeySequence(key))
            if doc:
                self.doc_actions.append(a)
            return a

        bar = self.menuBar()
        f = bar.addMenu("文件")
        add(f, "新建空白表", self.new_book, "Ctrl+N", False)
        add(f, "从剪贴板新建", self.from_clip, "", False)
        add(f, "打开…", self.openfile, "Ctrl+O", False)
        add(f, "海量曲线 · 只读…", self.huge, "Ctrl+Shift+O", False)
        add(f, "曲线容量与当前用量", self.capacity, "", False)
        self.recent = f.addMenu("最近打开")
        self.remember()
        f.addSeparator()
        add(f, "保存", self.save, "Ctrl+S")
        add(f, "另存为…", self.save_as, "Ctrl+Shift+S")
        out = f.addMenu("导出")
        add(out, "Excel 数据 · 所有工作表…", lambda: self.export(".xlsx"))
        add(out, "CSV 数据 · 当前工作表…", lambda: self.export(".csv"))
        add(out, "当前图表图片…", self.png)
        f.addSeparator()
        add(f, "关闭工作簿", self.close_book, "Ctrl+W")
        add(f, "退出", self.close, "Ctrl+Q", False).setMenuRole(G.QAction.QuitRole)
        e = bar.addMenu("编辑")
        add(e, "撤销", self.back, "Ctrl+Z")
        add(e, "重做", self.forward, "Ctrl+Shift+Z")
        e.addSeparator()
        add(e, "填充数字序列…", self.numeric_dialog, "Ctrl+Shift+L")
        add(e, "在上方插入一行", lambda: self.insert_line(False))
        add(e, "在左侧插入一列", lambda: self.insert_line(True))
        add(e, "复制", self.copy, "Ctrl+C")
        add(e, "粘贴", self.paste, "Ctrl+V")
        add(e, "删除所选行…", self.delete)
        e.addSeparator()
        add(e, "查找", self.focus_search, "Ctrl+F")
        add(e, "定位", self.focus_location, "Ctrl+G")
        g = bar.addMenu("图形")
        add(g, "箱线图…", self.box_dialog, "Ctrl+Shift+K")
        add(g, "跟着示例画箱线图", self.box_demo, "", False)
        add(g, "图形生成器…", self.builder, "Ctrl+Shift+B")
        add(g, "按行或区域新建图表…", lambda: self.source(create=True))
        add(g, "修改数据区域…", self.source)
        add(g, "图表元素…", self.settings)
        add(
            g,
            "复制图表为图片",
            lambda: W.QApplication.clipboard().setPixmap(self.canvas.grab()),
        )
        v = bar.addMenu("视图")
        submenu = v.addMenu("冻结窗格与隐藏行列")
        self.view_actions(submenu)
        self.doc_actions.append(submenu.menuAction())
        for i, n in enumerate(["数据表", "表格与图表并排", "仅图表"]):
            add(v, n, lambda i=i: self.display(i))
        add(v, "恢复全图", self.canvas.home, "Ctrl+0")
        add(v, "切换深浅色", self.flip, "", False)
        add(bar.addMenu("帮助"), "使用说明", self.help, "F1", False)

    def remember(self, path=None):
        files = self.prefs.value("recent7", [], type=list) or []
        if path:
            p = str(path.absolute())
            files = [p] + [x for x in files if x != p][:9]
            self.prefs.setValue("recent7", files)
            self.prefs.setValue("folder7", str(path.absolute().parent))
        self.recent.clear()
        for j, p in enumerate(files):
            a = self.recent.addAction(
                f"{j + 1}    {Path(p).name}    —    {Path(p).parent.name}"
            )
            a.setToolTip(p)
            a.triggered.connect(lambda checked=False, p=p: self.load(Path(p)))
        if files:
            self.recent.addSeparator()

            def clear():
                self.prefs.remove("recent7")
                self.remember()

            self.recent.addAction("清空列表").triggered.connect(clear)
        else:
            self.recent.addAction("暂无最近文件").setEnabled(False)

    def close_book(self):
        if not self.can_leave():
            return
        if self.pop:
            self.dock()
        self.sync = True
        while self.tabs.count():
            self.tabs.removeTab(0)
        self.table.setModel(None)
        if self.model:
            self.model.deleteLater()
        self.sh = self.model = self.path = self.origin = None
        self.sheets = {}
        self.canvas.setdata(None, Style())
        self.stack.setCurrentIndex(0)
        self.sync = self.dirty = self.fmt_dirty = False
        self.controls()

    def new_book(self, rows=None):
        if not self.can_leave():
            return
        sheet = Sheet(rows if rows else [[None] * 26 for _ in range(100)])
        self.install_book({"工作表1": sheet}, None)
        self.table.setCurrentIndex(self.model.index(0, 0))
        self.table.setFocus()

    def clipboard_rows(self):
        import io

        text = W.QApplication.clipboard().text()
        if not text:
            return []
        return [row or [""] for row in csv.reader(io.StringIO(text), delimiter="\t")]

    def from_clip(self):
        rows = self.clipboard_rows()
        if rows:
            self.new_book(rows)
        else:
            self.warn("请先在 Excel 复制含表头的数据。")

    def mark_range(self, a, r, b, t):
        sm = self.table.selectionModel()
        i = self.model.index(r, a)
        end = self.model.index(t, b)
        sm.setCurrentIndex(i, C.QItemSelectionModel.NoUpdate)
        sm.select(C.QItemSelection(i, end), C.QItemSelectionModel.ClearAndSelect)
        self.table.scrollTo(i)
        self.table.setFocus()

    def write_sequence(self, r, c, vertical, values):
        if not values:
            return False
        sh = self.sh
        end = r + (len(values) if vertical else 1)
        width = c + (1 if vertical else len(values))
        if width > 18278 or end > 1048576:
            self.warn("序列超出可用行列范围。")
            return False
        old = []
        occupied = 0
        for j, v in enumerate(values):
            i, k = (r + j, c) if vertical else (r, c + j)
            before = get(sh.rows[i], k) if i < len(sh.rows) else None
            if before not in (None, "") and before != v:
                occupied += 1
            old.append(before)
        if occupied and not self.confirm(
            "填充数字",
            f"将改写 {occupied:,} 个已有值（包含范围内的隐藏单元格）。可以撤销。",
            "继续填充",
        ):
            return False
        if old != values:
            self.commit(
                (
                    "numbers",
                    r,
                    c,
                    vertical,
                    old,
                    values,
                    len(sh.rows),
                    sh.m,
                    [len(row) for row in sh.rows[r:end]],
                )
            )
        self.mark_range(c, r, width - 1, end - 1)
        return True

    def insert_line(self, col, at=None, values=None, offset=0):
        sh = self.sh
        if not sh:
            return False
        if at is None:
            i = self.table.currentIndex()
            at = max(0, i.column() if col else i.row())
        if (col and sh.m >= 18278) or (not col and len(sh.rows) >= 1048576):
            self.warn("无法继续增加行或列。")
            return False
        sh.sync()
        old = list(sh.charts)
        new = [inserted_chart(s, st, col, at) for s, st in old]
        fr, fc = sh.freeze

        def move(i):
            return i + int(i >= at)

        view = (
            (fr + int(not col and at < fr), fc + int(col and at < fc)),
            sh.hr if col else tuple(map(move, sh.hr)),
            tuple(map(move, sh.hc)) if col else sh.hc,
        )
        i = self.table.currentIndex()
        focus = (at, max(0, i.row())) if col else (max(0, i.column()), at)
        self.commit(
            (
                "insert",
                col,
                at,
                old,
                new,
                self.view_state(),
                view,
                sh.number,
                values,
                offset,
                focus,
                [len(row) for row in sh.rows] if col else [],
            )
        )
        return True

    def change_grid(self, op, redo):
        sh = self.sh
        self.sync = True
        self.table.anchor = None
        self.model.beginResetModel()
        if op[0] == "insert":
            (
                _,
                col,
                at,
                before,
                after,
                view,
                newview,
                number,
                vals,
                offset,
                focus,
                lengths,
            ) = op
            if col:
                for j, row in enumerate(sh.rows):
                    if redo:
                        v = (
                            vals[j - offset]
                            if vals and offset <= j < offset + len(vals)
                            else None
                        )
                        if v is not None and len(row) < at:
                            row.extend([None] * (at - len(row)))
                        if len(row) >= at:
                            row.insert(at, v)
                    elif len(row) > at:
                        row.pop(at)
                        del row[lengths[j] :]
                sh.m += 1 if redo else -1
            elif redo:
                row = [None] * sh.m
                if vals:
                    row[offset : offset + len(vals)] = vals
                sh.rows.insert(at, row)
            else:
                sh.rows.pop(at)
            sh.freeze, sh.hr, sh.hc = newview if redo else view
            sh.charts = list(after if redo else before)
            sh.activate(number)
            if self.adjust_refs:
                self.adjust_refs(col, at, redo)
            c, r = focus
        else:
            _, r, c, vert, old, vals, n, m, lengths = op
            records = vals if redo else old
            end = r + (len(vals) if vert else 1)
            width = c + (1 if vert else len(vals))
            if redo:
                sh.m = max(m, width)
                sh.rows.extend([] for _ in range(max(0, end - n)))
            for j, v in enumerate(records):
                i, k = (r + j, c) if vert else (r, c + j)
                row = sh.rows[i]
                if k >= len(row):
                    row.extend([None] * (k + 1 - len(row)))
                row[k] = v
            if not redo:
                del sh.rows[n:]
                sh.m = m
                for i, length in enumerate(lengths, r):
                    del sh.rows[i][length:]
        self.model.endResetModel()
        self.table.update_view(True)
        self.sync = False
        self.dirty = True
        self.reset_find()
        self.redraw()
        self.mark_range(c, r, c, r)
        self.controls()

    def numeric_dialog(self, axis=None):
        if not self.sh or not self.flush_edit():
            return
        i = self.table.currentIndex()
        if axis is None and not i.isValid():
            self.warn("先单击第一个要填数字的单元格。")
            return
        r, c = i.row(), i.column()
        count = 0
        if axis is not None:
            vertical, a, first, b, last = axis
            count = last - first + 1 if vertical else b - a + 1
            r, c = (first, 0) if vertical else (0, a)
        else:
            rects = self.table.selectionModel().selection()
            vertical = False
            if len(rects) == 1:
                q = rects[0]
                if q.width() == 1 or q.height() == 1:
                    r, c = q.top(), q.left()
                    vertical = q.height() > 1
                    count = max(q.height(), q.width())
        d = W.QDialog(self.source_window or self)
        d.setWindowTitle("生成横坐标" if axis else "填充数字序列")
        d.resize(465, 310)
        v = layout(d, True, (18, 15, 18, 15), 10)
        v.addWidget(
            label(
                "自动插入一列横坐标"
                if axis and vertical
                else "自动插入一行横坐标"
                if axis
                else "起始单元格   " + addr(c, r),
                "heading",
            )
        )
        v.addWidget(
            label(
                ("新增在最左侧，" if vertical else "新增在最上方，")
                + f"需要 {count} 个数字。原数据会自动移位。取消绘图仍保留新增数据，可撤销。"
                if axis
                else "终点小于起点时自动倒序。区域不够时自动扩展，已有值会提示确认。",
                "sub",
                True,
            )
        )
        direction = W.QComboBox()
        direction.addItems(["向右填充一行", "向下填充一列"])
        direction.setCurrentIndex(int(vertical))
        if axis is None:
            v.addWidget(direction)
        h = strip(v, "plain", (0, 0, 0, 0), 8)
        fields = []
        seed = 0 if axis else num(get(self.sh.rows[r], c))
        if not math.isfinite(seed):
            seed = 0
        for title, default in [
            ("起点", seed),
            ("终点", seed + (count - 1 if count > 1 else 10)),
            ("步长", 1),
        ]:
            h.addWidget(label(title))
            field = line(f"{default:g}")
            field.setMinimumWidth(62)
            fields.append(field)
            h.addWidget(field, 1)
        turn = check("到终点后原路折返，转折点只写一次", False)
        v.addWidget(turn)
        h = strip(v, "plain", (0, 0, 0, 0), 6)

        def preset():
            fields[0].setText("0")
            fields[1].setText("178")
            fields[2].setText("1")
            turn.setChecked(True)

        h.addWidget(button("常用角度   0 → 178 → 0", preset, kind="border"))
        h.addStretch()
        msg = label("", "count", True)
        v.addWidget(msg)
        h = strip(v, "plain", (0, 0, 0, 0), 6)
        h.addStretch()
        h.addWidget(button("取消", d.reject, kind="border"))
        ok = button("生成并引用" if axis else "填充", d.accept, kind="primary")
        h.addWidget(ok)

        def numbers(preview=False):
            return progression(
                *(e.text() for e in fields),
                turn.isChecked(),
                1048576 - r if direction.currentIndex() else 18278 - c,
                preview,
            )

        def update(*_):
            try:
                n, preview = numbers(True)
                if axis and n != count:
                    raise ValueError(
                        f"当前有 {n} 个数字，测量区域需要 {count} 个。请调整终点或步长。"
                    )
                end = (
                    addr(c, r + n - 1)
                    if direction.currentIndex()
                    else addr(c + n - 1, r)
                )

                msg.setText(
                    f"{addr(c, r)}:{end}    ·    {n:,} 个数字\n"
                    + "、".join(map(str, preview))
                )
                ok.setEnabled(True)
            except ValueError as e:
                ok.setEnabled(False)
                msg.setText(str(e))

        for field in fields:
            field.textChanged.connect(update)
        turn.toggled.connect(update)
        direction.currentIndexChanged.connect(update)
        update()
        if not d.exec():
            return
        vals = numbers()
        if axis:
            if self.insert_line(vertical, 0, vals, r if vertical else c):
                return area(c, r, c if vertical else b, last if vertical else r)
        else:
            self.write_sequence(r, c, bool(direction.currentIndex()), vals)

    def insert_menu(self):
        m = W.QMenu(self)
        self.more_cells(m)
        m.exec(self.insbtn.mapToGlobal(C.QPoint(0, self.insbtn.height())))

    def more_cells(self, m):
        m.addAction("填充数字序列…", self.numeric_dialog)
        m.addSeparator()
        for title, col, delta in [
            ("在上方插入一行", False, 0),
            ("在下方插入一行", False, 1),
            ("在左侧插入一列", True, 0),
            ("在右侧插入一列", True, 1),
        ]:

            def insert(checked=False, col=col, delta=delta):
                i = self.table.currentIndex()
                self.insert_line(col, max(0, i.column() if col else i.row()) + delta)

            m.addAction(title).triggered.connect(insert)

    def paste(self):
        if not self.sh:
            return
        rows = self.clipboard_rows()
        if not rows:
            return
        at = self.table.currentIndex()
        r, c = max(0, at.row()), max(0, at.column())
        sh = self.sh
        end = r + len(rows)
        m = max(sh.m, c + max(map(len, rows)))
        if m > 18278:
            self.warn("粘贴范围超过可显示的列数。")
            return
        before = sh.rows[r:end]
        after = []
        for j, vals in enumerate(rows):
            row = list(before[j]) if j < len(before) else []
            row.extend([None] * max(0, c + len(vals) - len(row)))
            row[c : c + len(vals)] = [x or None for x in vals]
            after.append(row)
        if before != after:
            self.commit(("paste", r, before, after, sh.m, m))

    def can_leave(self):
        if self.source_window:
            self.warn("请先完成或取消当前的数据区域选择。")
            return False
        if not self.flush_edit():
            return False
        if not self.dirty:
            return True
        box = W.QMessageBox(self)
        box.setWindowTitle("保存更改")
        box.setText(
            "要保存对“"
            + (self.path.name if self.path else "未命名工作簿")
            + "”的更改吗？"
        )
        box.setInformativeText(
            "保存为可继续编辑的绘图工程，原始 Excel 和 CSV 保持不变。"
        )
        yes = box.addButton("保存", W.QMessageBox.AcceptRole)
        no = box.addButton("不保存", W.QMessageBox.DestructiveRole)
        cancel = box.addButton("取消", W.QMessageBox.RejectRole)
        box.setDefaultButton(yes)
        box.setEscapeButton(cancel)
        box.exec()
        return box.clickedButton() == no or (box.clickedButton() == yes and self.save())

    def save(self):
        if not self.flush_edit():
            return False
        if not self.sh:
            return False
        if not self.path or self.path.suffix.lower() != ".qplot":
            return self.save_as()
        return self.write_project(self.path)

    def target(self, ext, title):
        base = (
            self.path or Path(self.prefs.value("folder7", str(Path.home()))) / "未命名"
        )
        name = base.stem + ("_副本" if base.suffix.lower() == ext else "") + ext
        p, _ = W.QFileDialog.getSaveFileName(
            self, title, str(base.with_name(name)), "文件 (*" + ext + ")"
        )
        if not p:
            return None
        if not p.lower().endswith(ext):
            p += ext
            if Path(p).exists() and not self.confirm(
                "替换文件", p + " 已存在。确定替换吗？", "替换"
            ):
                return None
        return Path(p)

    def save_as(self):
        if not self.flush_edit():
            return False
        if not self.sh:
            return False
        path = self.target(".qplot", "另存为绘图工程 · 数据和图表设置")
        return bool(path and self.write_project(path))

    def write_project(self, path):
        try:
            save_project(path, self.sheets, self.tabs.tabText(self.tabs.currentIndex()))
        except Exception as e:
            self.warn("无法保存工程，请检查文件夹权限或另存到其他位置。\n" + str(e))
            return False
        self.path = path
        self.dirty = self.fmt_dirty = False
        self.remember(path)
        self.controls()
        self.notice("已保存  " + path.name)
        return True

    def export(self, ext):
        if not self.flush_edit():
            return
        scope = "全部工作表" if ext == ".xlsx" else "当前工作表"
        path = self.target(ext, "导出" + scope + "的数值与文本")
        if not path:
            return
        if self.origin and (
            path.resolve() == self.origin.resolve()
            or (path.exists() and self.origin.exists() and path.samefile(self.origin))
        ):
            self.warn("请选择新文件名，避免覆盖源文件。")
            return
        if not self.confirm(
            "导出数据",
            scope
            + "只导出数值和文本。公式仅保留缓存结果，未缓存的值会留空。格式和图表不会导出。",
            "导出",
        ):
            return
        try:
            write_file(path, self.sheets, self.tabs.tabText(self.tabs.currentIndex()))
        except Exception as e:
            self.warn("导出失败。\n" + str(e))
            return
        self.notice("已导出  " + path.name)

    def flush_edit(self):
        if not self.sh:
            return True
        if self.table.state() == W.QAbstractItemView.EditingState:
            self.table.setFocus()
        i = self.table.currentIndex()
        if i.isValid() and self.value.isModified():
            self.value.setModified(False)
            if not self.edit(i.row(), i.column(), self.value.text()):
                return False
        return True

    def box_demo(self):
        if not self.can_leave():
            return
        rows = [["工位", "扭矩（示例值）"]]
        for j, values in enumerate(
            [
                [12, 13, 14, 14, 14, 15, 16, 16, 17, 22],
                [16, 17, 17, 18, 18, 19, 20, 20, 21, 22],
                [11, 13, 13, 14, 16, 17, 18, 20, 20, 21],
            ]
        ):
            rows.extend([[f"{j + 1} 号工位", v] for v in values])
        demo = Sheet(rows)
        demo.charts = [
            (
                Source(0, 0, 1, 1, 1, 30, False, 2),
                Style(
                    boxplot=True,
                    title="三个工位的扭矩分布 · 模拟数据",
                    xlabel="工位",
                    ylabel="扭矩",
                    legend=False,
                ),
            )
        ]
        demo.activate(0)
        self.install_book({"模拟数据": demo}, None)
        self.dirty = False
        self.controls()
        self.box_dialog(True)

    def box_dialog(self, edit=False):
        if self.source_window:
            return
        if not self.sh or not self.sh.m:
            return
        if self.pop:
            self.dock()
        d = BoxDialog(self, edit)
        d.exec()
        d.deleteLater()
        self.activateWindow()

    def builder(self):
        if self.source_window:
            return
        if self.sh and self.sh.m:
            if self.pop:
                self.dock()
            d = Builder(self)
            d.exec()
            self.activateWindow()
            d.deleteLater()

    def closeEvent(self, e):
        if self.can_leave():
            if self.pop:
                self.dock()
            e.accept()
        else:
            e.ignore()

    def dragEnterEvent(self, e):
        urls = e.mimeData().urls()
        if (
            urls
            and urls[0].isLocalFile()
            and Path(urls[0].toLocalFile()).suffix.lower()
            in (".xlsx", ".csv", ".qplot")
        ):
            e.acceptProposedAction()

    def dropEvent(self, e):
        self.load(Path(e.mimeData().urls()[0].toLocalFile()))
        e.acceptProposedAction()

    def capacity(self):
        d = W.QDialog(self)
        d.setWindowTitle("曲线容量与当前用量")
        d.resize(580, 420)
        v = layout(d, True, (16, 14, 16, 12), 12)
        n = len(self.canvas.ids)
        raw = 0 if not n else len(self.canvas.x[:: self.canvas.step])
        v.addWidget(label(f"普通模式  ·  当前 {n:,} 个有效系列", "heading"))
        if n and not self.sh.style.boxplot:
            v.addWidget(
                label(
                    f"每条 {raw:,} 个采样位置，绘图矩阵约 {self.canvas.y.nbytes / 1048576:,.1f} MiB（不含表格、图例及其他缓存）。",
                    "count",
                    True,
                )
            )
        text = W.QTextBrowser()
        text.setHtml("""<h3>同为 357 个测点的折返曲线</h3>
        <p>普通模式与海量模式均通过 100,000 条完整界面测试。V11 海量模式另完成 1,000,000 条独立引擎绘制（未含完整交互界面）。以上是实测规模，非硬上限。</p><p>同一批模拟 CSV 数据，V10 普通模式峰值内存约 3,315 MiB，V11 海量模式约 195 MiB。环境为 Linux 离屏 Qt。</p>
        <p>海量模式按批读入每行一条的曲线，保留全部有效样本，逐批绘到同一张图。表格数据只读，支持按编号筛选、框选、缩放和保存图片。</p>
        <p>容量随内存、临时磁盘、表格尺寸及等待时间变化。每 10 万条、每条 357 点需要约 272 MiB 的临时文件，编号和行号仍占用内存。无效值按缺失处理。退出海量窗口将关闭临时文件。</p>
        <p>长表分组且不同组的 X 不一致时，普通模式仍有 2,500 万个对齐位置的保护。海量模式需要整理成每行一条、共用一行 X 的宽表。</p>""")
        v.addWidget(text)
        v.addWidget(button("关闭", d.accept, kind="primary"), 0, Qt.AlignRight)
        d.exec()

    def huge(self, path=None):
        if self.source_window:
            return
        if not path:
            p, _ = W.QFileDialog.getOpenFileName(
                self, "海量曲线 · 每行一个系列", "", "数据 (*.csv *.xlsx *.CSV *.XLSX)"
            )
            if not p:
                return
            path = Path(p)
        path = Path(path)
        dialog = W.QDialog(self)
        dialog.setWindowTitle("海量曲线   ·   " + path.name)
        dialog.resize(630, 465)
        v = layout(dialog, True, (18, 14, 18, 14), 10)
        v.addWidget(label("每一行绘制一条曲线", "big"))
        v.addWidget(
            label(
                "只读模式，所有系列共用横坐标。读取时可取消，绘制时可暂停。",
                "sub",
                True,
            )
        )
        h = strip(v, "plain")
        csvfile = path.suffix.lower() == ".csv"
        sheet = W.QComboBox()
        if csvfile:
            sheet.addItems(["UTF-8", "中文 GB18030"])
        else:
            try:
                book = xl.load_workbook(path, read_only=True, keep_links=False)
                sheet.addItems(book.sheetnames)
                book.close()
            except Exception:
                self.warn("无法打开工作簿。")
                return
        h.addWidget(label("编码" if csvfile else "工作表"))
        h.addWidget(sheet, 1)
        delim = W.QComboBox()
        delim.addItems(["自动分隔", "逗号", "分号", "制表符"])
        if csvfile:
            h.addWidget(delim)
        actual = check("使用真实 X 值", True)
        h.addWidget(actual)
        boxes = []
        for desc, defaults in [
            (["表头行", "数据起始行", "结束行"], ["1", "2", ""]),
            (["编号列", "测量首列", "测量末列"], ["A", "B", ""]),
        ]:
            h = strip(v, "plain")
            for name, default in zip(desc, defaults):
                h.addWidget(label(name))
                e = line(default)
                h.addWidget(e, 1)
                boxes.append(e)
        header, start, end, name, left, right = boxes
        end.setPlaceholderText("至末行")
        name.setPlaceholderText("可空")
        estimate = label("", "count", True)
        v.addWidget(estimate)

        def estimate_size(*_):
            import shutil
            from openpyxl.utils import column_index_from_string

            try:
                m = (
                    column_index_from_string(right.text().strip().upper())
                    - column_index_from_string(left.text().strip().upper())
                    + 1
                )
                free = shutil.disk_usage(tempfile.gettempdir()).free / 2**30
                if m < 2:
                    raise ValueError
                if end.text().strip():
                    n = int(end.text()) - int(start.text()) + 1
                    if n < 1:
                        raise ValueError
                    estimate.setText(
                        f"选取 {n:,} 行 × {m:,} 点   ·   数值缓存最多约 {m * n * 8 / 2**20:,.1f} MiB   ·   磁盘可用 {free:,.1f} GiB"
                    )
                else:
                    estimate.setText(
                        f"每条 {m:,} 点   ·   每 10 万条约 {m * 8 * 100000 / 2**20:,.1f} MiB 临时磁盘   ·   可用 {free:,.1f} GiB"
                    )
            except (OSError, ValueError, OverflowError):
                estimate.setText("请核对测量列和起止行。")

        for e in (left, right, start, end):
            e.textChanged.connect(estimate_size)
        v.addWidget(label("预览前 6 行和前 15 列。可直接修改上方列字母。", "sub"))
        tab = W.QTableWidget()
        tab.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        v.addWidget(tab, 1)
        error = label("", "bad", True)
        v.addWidget(error)

        def opts():
            return dict(
                sheet=None if csvfile else sheet.currentText(),
                encoding=["utf-8-sig", "gb18030"][
                    sheet.currentIndex() if csvfile else 0
                ],
                delimiter=[None, ",", ";", "\t"][delim.currentIndex()],
            )

        def preview(*_):
            import itertools

            try:
                with wide_rows(path, **opts()) as rows:
                    sample = [list(z) for z in itertools.islice(rows, 25)]
                if not sample:
                    raise ValueError()
                m = max(map(len, sample))
                tab.setRowCount(min(6, len(sample)))
                tab.setColumnCount(min(m, 15))
                tab.clear()
                tab.setHorizontalHeaderLabels(
                    [letter(i + 1) for i in range(tab.columnCount())]
                )
                for i, row in enumerate(sample[:6]):
                    for j, x in enumerate(row[:15]):
                        tab.setItem(i, j, W.QTableWidgetItem(fmt(x)))
                src = next(
                    (s for s, _ in proposals(sample, m) if s.mode == 0 and s.real), None
                )
                if src:
                    header.setText(str(src.xrow + 1))
                    start.setText(str(src.r + 1))
                    name.setText(letter(src.name + 1) if src.name >= 0 else "")
                    left.setText(letter(src.a + 1))
                    right.setText(letter(src.b + 1))
                    actual.setChecked(True)
                else:
                    left.setText("B")
                    right.setText(letter(max(m, 1)))
                    header.setText("1")
                    start.setText("2")
                    actual.setChecked(False)
                error.clear()
            except Exception:
                error.setText("不能自动识别范围。请核对编码、分隔符或手动填写行列。")

        sheet.currentIndexChanged.connect(preview)
        delim.currentIndexChanged.connect(preview)
        preview()
        args = {}

        def accept():
            from openpyxl.utils import column_index_from_string

            def col(e):
                return column_index_from_string(e.text().upper().strip()) - 1

            try:
                args.update(
                    name=col(name) if name.text().strip() else -1,
                    a=col(left),
                    b=col(right),
                    header=int(header.text()) - 1 if actual.isChecked() else 0,
                    first=int(start.text()) - 1,
                    last=int(end.text()) - 1 if end.text().strip() else None,
                    real=actual.isChecked(),
                    **opts(),
                )
                if args["a"] <= args["name"] <= args["b"]:
                    error.setText("请把编号列排除在测量范围之外。")
                    return
            except Exception:
                error.setText("行号请输入整数，列请输入列字母。")
                return
            dialog.accept()

        h = strip(v, "plain")
        h.addWidget(button("重新识别", preview, kind="border"))
        h.addStretch()
        h.addWidget(button("取消", dialog.reject, kind="border"))
        h.addWidget(button("开始分批读取", accept, kind="primary"))
        if not dialog.exec():
            return
        w = LargeWindow(self)
        progress = W.QProgressDialog("正在读取…", "取消", 0, 0, self)
        progress.setWindowModality(Qt.WindowModal)
        progress.show()

        def report(row, count):
            progress.setLabelText(
                f"已扫描到第 {row:,} 行    ·    有效曲线 {count:,} 条"
            )
            W.QApplication.processEvents()
            if progress.wasCanceled():
                raise InterruptedError

        try:
            w.open_path(path, progress=report, **args)
        except InterruptedError:
            w.deleteLater()
            return
        except Exception as e:
            progress.close()
            w.deleteLater()
            self.warn("读取失败，请核对列范围、编码和临时磁盘空间。\n" + str(e))
            return
        finally:
            progress.close()
        w.setAttribute(Qt.WA_DeleteOnClose)
        w.show()

    def openfile(self):
        path, _ = W.QFileDialog.getOpenFileName(
            self,
            "打开工作簿",
            self.prefs.value("folder7", ""),
            "表格与绘图工程 (*.xlsx *.csv *.qplot *.XLSX *.CSV)",
        )
        if path:
            self.load(Path(path))

    def load(self, path):
        if not self.can_leave():
            return
        path = Path(path)
        if (
            path.is_file()
            and path.suffix.lower() in (".xlsx", ".csv")
            and path.stat().st_size >= 48 * 1024**2
        ):
            box = W.QMessageBox(self)
            box.setText("文件较大。每行一条曲线的宽表可以使用海量模式，减少内存占用。")
            a = box.addButton("海量曲线 · 只读", W.QMessageBox.AcceptRole)
            b = box.addButton("普通编辑", W.QMessageBox.ActionRole)
            box.addButton("取消", W.QMessageBox.RejectRole)
            box.exec()
            if box.clickedButton() == a:
                return self.huge(path)
            if box.clickedButton() != b:
                return
        dlg = W.QProgressDialog("正在读取 " + path.name + " …", None, 0, 0, self)
        dlg.setWindowTitle("打开工作簿")
        dlg.setWindowModality(Qt.WindowModal)
        dlg.setMinimumDuration(0)
        dlg.show()
        W.QApplication.processEvents(C.QEventLoop.ExcludeUserInputEvents)
        try:
            sheets = read_file(path)
        except Exception as exc:
            dlg.close()
            self.warn(
                str(exc)
                if isinstance(exc, ValueError)
                else "无法读取文件。请确认文件未加密、可正常打开且扩展名正确。"
            )
            return
        finally:
            dlg.close()
        if self.pop:
            self.dock()
        self.install_book(sheets, path)

    def install_book(self, sheets, path):
        if self.pop:
            self.dock()
        self.sheets = sheets
        self.origin = path
        self.path = path
        if path:
            self.remember(path)
        self.dirty = path is None and any(
            any(v is not None for v in row) for sh in sheets.values() for row in sh.rows
        )
        self.fmt_dirty = False
        self.tabs.blockSignals(True)
        while self.tabs.count():
            self.tabs.removeTab(0)
        for name in sheets:
            self.tabs.addTab(name)
        initial = next(
            (i for i, sh in enumerate(sheets.values()) if getattr(sh, "first", False)),
            next((i for i, sh in enumerate(sheets.values()) if sh.original), 0),
        )
        self.tabs.setCurrentIndex(initial)
        self.tabs.blockSignals(False)
        self.stack.setCurrentIndex(1)
        self.switch(initial)
        self.last_split = []
        self.display(1 if len(self.canvas.ids) else 0)
        self.activateWindow()

    def view_state(self):
        return self.sh.freeze, self.sh.hr, self.sh.hc

    def set_view(self, state):
        if self.sh and self.view_state() != state:
            self.commit(("layout", self.view_state(), state))

    def freeze(self, kind):
        if not self.sh:
            return
        i = self.table.currentIndex()
        if kind == "cell":
            if not i.isValid() or (i.row() == 0 and i.column() == 0):
                self.warn(
                    "请先单击冻结区右下方的第一个可滚动单元格。例如选中 B2，可同时固定第 1 行和 A 列。"
                )
                return
            r, c = i.row(), i.column()
        else:
            r, c = kind
        if (
            r >= len(self.sh.rows)
            or c >= self.sh.m
            or sum(i >= r for i in self.sh.hr) >= len(self.sh.rows) - r
            or sum(i >= c for i in self.sh.hc) >= self.sh.m - c
        ):
            self.warn("请至少保留一行和一列可滚动的数据。")
            return
        if (
            r
            and self.table.verticalHeader().sectionPosition(r)
            > self.table.viewport().height() - 36
        ) or (
            c
            and self.table.horizontalHeader().sectionPosition(c)
            > self.table.viewport().width() - 55
        ):
            self.warn(
                "冻结区域超出当前表格，请先切换到“表格”扩大视野，或选择更靠左上方的单元格。"
            )
            return
        self.set_view(((r, c), self.sh.hr, self.sh.hc))

    def hide_axis(self, col, indices=None, show=False):
        if not self.sh:
            return
        fr, hr, hc = self.view_state()
        if indices is None:
            rects = self.table.selectionModel().selection()
            indices = {
                j
                for q in rects
                for j in (
                    range(q.left(), q.right() + 1)
                    if col
                    else range(q.top(), q.bottom() + 1)
                )
            }
        if not indices:
            self.notice("请先选中要操作的行或列。")
            return
        arr = set(hc if col else hr)
        if show:
            arr.difference_update(indices)
        else:
            arr.update(indices)
        fixed = fr[int(col)]
        total = self.sh.m if col else len(self.sh.rows)
        if sum(i >= fixed for i in arr) >= total - fixed:
            self.warn("请至少保留一条可滚动的行或列。可先取消冻结窗格。")
            return
        new = tuple(sorted(arr))
        self.set_view((fr, hr if col else new, new if col else hc))

    def header_menu(self, header, col, pos):
        if not self.sh:
            return
        index = header.logicalIndexAt(pos)
        if index < 0:
            return
        rects = self.table.selectionModel().selection()
        indices = {
            j
            for q in rects
            for j in (
                range(q.left(), q.right() + 1)
                if col
                else range(q.top(), q.bottom() + 1)
            )
        }
        if index not in indices:
            indices = {index}
            (self.table.selectColumn if col else self.table.selectRow)(index)
        name = "列" if col else "行"
        m = W.QMenu(self)
        m.addAction(
            "在左侧插入一列" if col else "在上方插入一行",
            lambda: self.insert_line(col, index),
        )
        m.addAction(
            "在右侧插入一列" if col else "在下方插入一行",
            lambda: self.insert_line(col, index + 1),
        )
        m.addSeparator()
        m.addAction(
            f"隐藏选中的 {len(indices)} {name}", lambda: self.hide_axis(col, indices)
        )
        m.addAction(
            "取消隐藏选区内的" + name,
            lambda: self.hide_axis(col, range(min(indices), max(indices) + 1), True),
        )
        m.addAction(
            "显示全部" + name,
            lambda: self.hide_axis(col, self.sh.hc if col else self.sh.hr, True),
        )
        if col:
            m.addAction("用选区画箱线图", self.box_dialog)
        m.exec(header.mapToGlobal(pos))

    def view_actions(self, menu):
        def action(text, fn):
            menu.addAction(text).triggered.connect(lambda checked=False: fn())

        action("冻结至当前单元格左侧和上方", lambda: self.freeze("cell"))
        action("冻结首行", lambda: self.freeze((1, 0)))
        action("冻结首列", lambda: self.freeze((0, 1)))
        action("冻结首行和首列", lambda: self.freeze((1, 1)))
        action("取消冻结窗格", lambda: self.freeze((0, 0)))
        menu.addSeparator()
        action("隐藏选中行", lambda: self.hide_axis(False))
        action("隐藏选中列", lambda: self.hide_axis(True))
        action("显示全部行", lambda: self.set_view((self.sh.freeze, (), self.sh.hc)))
        action("显示全部列", lambda: self.set_view((self.sh.freeze, self.sh.hr, ())))
        action("显示全部行和列", lambda: self.set_view((self.sh.freeze, (), ())))

    def view_menu(self):
        if not self.sh:
            return
        menu = W.QMenu(self)
        self.view_actions(menu)
        menu.exec(self.panesbtn.mapToGlobal(C.QPoint(0, self.panesbtn.height())))

    def switch(self, i):
        if i < 0:
            return
        self.sh = self.sheets[self.tabs.tabText(i)]
        self.sync = True
        old = self.model
        self.model = Model(self.sh, self)
        self.table.setModel(self.model)
        if old:
            old.deleteLater()
        for c in range(min(10, self.sh.m)):
            self.table.setColumnWidth(
                c,
                max(
                    126 if c == 0 else 78,
                    min(
                        185,
                        self.table.fontMetrics().horizontalAdvance(
                            fmt(get(self.sh.rows[0], c))
                        )
                        + 25,
                    ),
                ),
            )
        self.table.update_view(True)
        sm = self.table.selectionModel()
        sm.selectionChanged.connect(self.on_selection)
        sm.currentChanged.connect(self.current)
        self.table.scrollToTop()
        self.table.horizontalScrollBar().setValue(0)
        self.location.clear()
        self.value.clear()
        self.search.clear()
        self.reset_find()
        self.sync = False
        self.redraw()
        self.scroll_source()
        self.controls()

    def display(self, i):
        if not self.sh:
            return
        if self.pop:
            self.dock()
        if self.visible_mode == 1 and i != 1 and all(self.split.sizes()):
            self.last_split = self.split.sizes()
        self.visible_mode = i
        self.table.setVisible(i != 2)
        self.panel.setVisible(i != 0)
        if i == 1:
            self.split.setSizes(self.last_split or [390, 670])
        self.controls()

    def float_toggle(self):
        if self.pop:
            self.dock()
            return
        if self.visible_mode == 1:
            self.last_split = self.split.sizes()
        self.table.show()
        self.visible_mode = 0
        self.pop = Popout(
            self,
            Qt.Window
            | Qt.WindowTitleHint
            | Qt.WindowCloseButtonHint
            | Qt.WindowMinMaxButtonsHint,
        )
        self.pop.setWindowTitle("曲线图  ·  关闭窗口可回到并排视图")
        self.popbtn.setText("嵌回")
        self.popbtn.setToolTip("嵌回工作簿")
        layout(self.pop, True).addWidget(self.panel)
        self.panel.show()
        geo = self.screen().availableGeometry()
        self.pop.resize(
            min(920, int(geo.width() * 0.78)), min(650, int(geo.height() * 0.8))
        )
        self.pop.move(geo.center() - self.pop.rect().center())
        self.pop.show()
        self.controls()

    def dock(self):
        if not self.pop:
            return
        win, self.pop = self.pop, None
        win.hide()
        self.split.addWidget(self.panel)
        self.popbtn.setText("")
        self.popbtn.setToolTip("移到独立窗口，可拖动和调整大小")
        win.deleteLater()
        self.activateWindow()
        self.table.setFocus()
        self.display(1)

    def tool(self, i):
        self.canvas.setmode(i)
        for j, b in enumerate(self.tools):
            b.setChecked(i == j)
        self.status()

    def status(self):
        idx = self.canvas.selected
        if len(idx):
            r = int(self.canvas.ids[idx[0]])
            mark = self.reference(r)
            msg = (
                f"{self.sh.label(r)}   ·   {mark}"
                if len(idx) == 1
                else f"已选 {len(idx):,} 个系列"
            )
            if self.column_mode():
                msg += "   ·   按列选中，仅隐藏，不删除数据行"
        else:
            msg = [
                "单击曲线定位产品，拖动平移，滚轮或捏合缩放",
                "拖框选中所有相交曲线，按住 Shift 拖动可临时平移",
                "拖框放大局部，双击绘图区恢复全图",
            ][self.canvas.mode]
        if self.canvas.style.boxplot:
            if len(idx) == 1:
                msg = box_summary(self.sh, self.canvas.ids[idx[0]])
            elif not len(idx):
                msg = "点击箱子定位数据，悬停查看统计。点“选择数据”更改分组。"
        self.hint.setText(msg)
        self.hint.setToolTip(msg)
        self.clearbtn.setVisible(bool(len(idx)))

    def redraw(self, preserve=False):
        try:
            data = series(self.sh)
            err = ""
        except ValueError as exc:
            data = None
            err = str(exc)
        isbox = self.sh.style.boxplot
        self.tools[1].setText("框选箱子" if isbox else "框选曲线")
        self.tools[1].setToolTip(
            "框选箱子或离群点对应的组" if isbox else "框选经过区域的曲线"
        )
        self.canvas.setdata(data, self.sh.style, preserve)
        self.sh.sync()
        self.chooser.blockSignals(True)
        self.chooser.clear()
        for i, (src, fmt_) in enumerate(self.sh.charts):
            typ = "原图" if i < self.sh.original else "图表"
            txt = f"{typ} {i + 1}  ·  " + (fmt_.title or src.data())
            self.chooser.addItem(txt)
            self.chooser.setItemData(i, txt, Qt.ToolTipRole)
        if not self.sh.charts:
            self.chooser.addItem("请新建图表")
        self.chooser.setCurrentIndex(self.sh.number)
        self.chooser.blockSignals(False)
        self.chooser.view().setMinimumWidth(
            min(
                550,
                max(
                    270,
                    self.chooser.minimumSizeHint().width(),
                    max(
                        [
                            self.fontMetrics().horizontalAdvance(
                                self.chooser.itemText(i)
                            )
                            + 44
                            for i in range(self.chooser.count())
                        ]
                    ),
                ),
            )
        )
        self.chart_title.setText(self.sh.style.title)
        self.chart_title.setVisible(bool(self.sh.style.title))
        self.chart_title.setToolTip(self.sh.style.title)
        self.legend.reload()
        self.search.setPlaceholderText(
            "查找系列名称" if self.column_mode() else "查找产品编号"
        )
        self.title.setText(self.sh.style.title)
        self.title.setToolTip(self.sh.style.title)
        self.summary.setText(f"{len(self.sh.rows):,} 行 × {self.sh.m:,} 列")
        if data:
            s = self.sh.src
            typ = ["按行", "按列", "分组"][s.mode]
            extra = (
                "  ·  已过滤 |值| ≥ " + self.sh.style.exclude
                if self.sh.style.exclude
                else ""
            )
            self.notice(
                (
                    f"箱线图   ·   {len(self.canvas.ids)} 组   ·   {sum(v[0] for v in self.sh.boxes.values())} 个测量值"
                    if self.sh.style.boxplot
                    else f"{typ}   ·   {s.data()}    ·    {len(self.canvas.ids):,} 个系列    ·    {'真实横坐标' if s.real else '按顺序'}"
                )
                + extra
            )
        else:
            self.notice(err or "未找到有效测量数据，可在“并排 → 选择数据”中手动设置。")
        self.on_selection()

    def current(self, i, *_):
        if i.isValid():
            self.location.setText(addr(i.column(), i.row()))
            self.value.setText(i.data() or "")
        else:
            self.location.clear()
            self.value.clear()

    def rows_selected(self):
        if not self.model:
            return []
        ranges = self.table.selectionModel().selection()
        return sorted(
            {i for rect in ranges for i in range(rect.top(), rect.bottom() + 1)}
        )

    def on_selection(self, *_):
        if self.sync or not self.sh:
            return
        s = self.sh.src
        if self.column_mode():
            sel = self.table.selectionModel().selection()
            ids = {j for q in sel for j in range(q.left(), q.right() + 1)}
        else:
            ids = set(self.rows_selected())
            if s and s.mode == 2:
                ids = {k for k, v in self.sh.groups.items() if ids.intersection(v)}
        ids.difference_update(self.sh.style.hidden)
        self.canvas.selected = np.flatnonzero(np.isin(self.canvas.ids, list(ids)))
        self.canvas.update()
        self.legend.blockSignals(True)
        self.legend.clearSelection()
        if self.legend.count():
            for i in self.canvas.selected:
                if i < self.legend.count():
                    self.legend.item(int(i)).setSelected(True)
            if (
                len(self.canvas.selected)
                and self.canvas.selected[0] < self.legend.count()
            ):
                self.legend.scrollToItem(self.legend.item(int(self.canvas.selected[0])))
        self.legend.blockSignals(False)
        self.status()
        self.controls()

    def column_mode(self):
        return bool(self.sh and self.sh.src and self.sh.src.mode == 1)

    def reference(self, k):
        s = self.sh.src
        if s.mode == 1:
            return area(int(k), s.r, int(k), s.t)
        if s.mode == 2:
            return f"第 {k + 1} 行起 · {len(self.sh.groups.get(k, []))} 行"
        return f"第 {k + 1} 行"

    def is_x(self, s, r, c):
        a, i, b, j = bounds(s.horiz(), len(self.sh.rows), self.sh.m)
        return a <= c <= b and i <= r <= j

    def select_series(self, k, clear=True):
        if clear:
            self.search.clear()
        s = self.sh.src
        ids = sorted(map(int, self.canvas.ids[np.asarray(k, dtype=int)]))
        if not ids:
            self.set_rows([])
            return
        if s.mode == 0:
            self.set_rows(ids)
            return
        if s.mode == 2:
            self.set_rows(sorted(j for i in ids for j in self.sh.groups[i]))
            return
        self.sync = True
        sm = self.table.selectionModel()
        sel = C.QItemSelection()
        for col in ids:
            sel.select(self.model.index(s.r, col), self.model.index(s.t, col))
        idx = self.model.index(s.r, ids[0])
        sm.setCurrentIndex(idx, C.QItemSelectionModel.NoUpdate)
        sm.select(sel, C.QItemSelectionModel.ClearAndSelect)
        self.table.scrollTo(idx, W.QAbstractItemView.PositionAtCenter)
        self.sync = False
        self.on_selection()

    def pick_chart(self, i):
        if i < 0 or not self.sh or i >= len(self.sh.charts):
            return
        self.sh.sync()
        self.sh.activate(i)
        self.table.clearSelection()
        self.reset_find()
        self.redraw()
        self.scroll_source()

    def scroll_source(self):
        s = self.sh.src
        if not s:
            return
        r = s.r - 1 if s.r else 0
        col = (
            s.a
            if self.sh.style.boxplot and s.mode == 1
            else max(0, s.name if s.mode != 1 else s.xrow)
        )
        self.table.setColumnWidth(col, max(128, self.table.columnWidth(col)))
        self.table.scrollTo(self.model.index(r, col), W.QAbstractItemView.PositionAtTop)

    def visibility(self, hidden):
        new = tuple(sorted(map(int, hidden)))
        if new != self.sh.style.hidden:
            self.commit(("visible", self.sh.style.hidden, new, self.sh.number))

    def set_visibility(self, hidden):
        self.fmt_dirty = self.dirty = True
        self.sh.style = replace(self.sh.style, hidden=tuple(sorted(map(int, hidden))))
        self.sh.sync()
        self.canvas.style = self.sh.style
        self.legend.blockSignals(True)
        for i, k in enumerate(self.canvas.ids):
            if i < self.legend.count():
                self.legend.item(i).setCheckState(
                    Qt.Unchecked if k in hidden else Qt.Checked
                )
        self.legend.blockSignals(False)
        self.canvas.redraw()
        self.on_selection()

    def legmenu(self):
        menu = W.QMenu(self)
        st = self.sh.style
        menu.addAction("显示全部系列", lambda: self.visibility(set()))
        if len(self.canvas.selected):
            keys = set(map(int, self.canvas.ids[self.canvas.selected]))
            menu.addAction(
                "只看选中的系列",
                lambda: self.visibility(set(map(int, self.canvas.ids)) - keys),
            )
            menu.addAction(
                "隐藏选中的系列", lambda: self.visibility(set(st.hidden) | keys)
            )
            menu.addAction(
                "编辑首个选中系列",
                lambda: self.custom_series(int(self.canvas.selected[0])),
            )
        menu.addSeparator()
        for pos in ("上方", "下方", "左侧", "右侧", "不显示"):
            a = menu.addAction("图例 · " + pos)
            a.setCheckable(True)
            a.setChecked(pos == (st.position if st.legend else "不显示"))
            a.triggered.connect(
                lambda _, pos=pos: self.commit(
                    (
                        "style",
                        st,
                        replace(
                            st,
                            legend=pos != "不显示",
                            position=st.position if pos == "不显示" else pos,
                        ),
                    )
                )
            )
        menu.exec(self.legbutton.mapToGlobal(C.QPoint(0, self.legbutton.height())))

    def custom_series(self, i):
        k = int(self.canvas.ids[i])
        s = self.sh.style
        d = W.QDialog(self.pop or self)
        d.setWindowTitle("设置数据系列")
        f = W.QFormLayout(d)
        name = line(self.sh.label(k))
        f.addRow("图例文字", name)
        f.addRow("测量数据", label(self.reference(k)))
        color = line(self.sh.color(k))
        f.addRow("颜色代码", color)

        def choose():
            c = W.QColorDialog.getColor(G.QColor(color.text()), d, "选择颜色")
            if c.isValid():
                color.setText(c.name())

        f.addRow(button("选择颜色", choose, kind="border"))
        f.addRow(label("修改图例文字不会改动表格。留空恢复原标签。", "sub"))

        def ok():
            if not G.QColor(color.text()).isValid():
                self.warn("请选择有效颜色。")
                return
            n = dict(s.names)
            c = dict(s.colors)
            if name.text():
                n[str(k)] = name.text()
            else:
                n.pop(str(k), None)
            c[str(k)] = color.text()
            d.accept()
            self.commit(("style", s, replace(s, names=n, colors=c)))

        f.addRow(
            button("取消", d.reject, kind="border"), button("应用", ok, kind="primary")
        )
        d.exec()

    def set_rows(self, rows, col=None):
        if col is None:
            col = max(0, self.sh.src.name if self.sh.src else 0)
        self.sync = True
        sm = self.table.selectionModel()
        sel = C.QItemSelection()
        if len(rows):
            a = b = int(rows[0])
            for i in rows[1:]:
                if i != b + 1:
                    sel.select(
                        self.model.index(a, 0), self.model.index(b, self.sh.m - 1)
                    )
                    a = int(i)
                b = int(i)
            sel.select(self.model.index(a, 0), self.model.index(b, self.sh.m - 1))
            idx = self.model.index(int(rows[0]), col)
            sm.setCurrentIndex(idx, C.QItemSelectionModel.NoUpdate)
            self.table.scrollTo(idx, W.QAbstractItemView.PositionAtCenter)
        else:
            sm.clearCurrentIndex()
        sm.select(sel, C.QItemSelectionModel.ClearAndSelect)
        self.sync = False
        self.on_selection()

    def escape(self):
        if not self.sh:
            return
        if self.picker:
            self.picker.reject()
            return
        if self.canvas.start is not None:
            self.tool(0)
        else:
            self.set_rows([])
        self.table.setFocus()

    def focus_search(self):
        if self.sh:
            self.search.setFocus()
            self.search.selectAll()

    def focus_location(self):
        if self.sh:
            self.location.setFocus()
            self.location.selectAll()

    def goto(self):
        try:
            a, r, b, t = bounds(self.location.text(), len(self.sh.rows), self.sh.m)
        except ValueError as exc:
            self.warn(exc)
            return
        if self.visible_mode == 2:
            self.display(1)
        sm = self.table.selectionModel()
        i = self.model.index(r, a)
        sm.setCurrentIndex(i, C.QItemSelectionModel.NoUpdate)
        sm.select(
            C.QItemSelection(i, self.model.index(t, b)),
            C.QItemSelectionModel.ClearAndSelect,
        )
        self.table.scrollTo(i, W.QAbstractItemView.PositionAtCenter)
        self.table.setFocus()

    def reset_find(self, *_):
        self.findpos = None
        self.matches.clear()

    def find(self, delta=1):
        if not self.sh:
            return
        q = self.search.text().strip().casefold()
        if not q:
            return
        s = self.sh.src
        if s and (s.mode or s.name < 0):
            keys = [
                i
                for i, v in enumerate(self.canvas.ids)
                if q in self.sh.label(v).casefold()
            ]
            if not keys:
                self.matches.setText("没找到")
                self.set_rows([])
                return
            self.findpos = (
                (self.findpos + delta)
                if self.findpos is not None
                else (0 if delta > 0 else -1)
            ) % len(keys)
            self.matches.setText(f"{self.findpos + 1} / {len(keys)}")
            self.select_series([keys[self.findpos]], False)
            return
        c = max(0, s.name if s else 0)
        matches = [
            i
            for i, row in enumerate(self.sh.rows)
            if i and q in fmt(get(row, c)).casefold()
        ]
        if not matches:
            self.matches.setText("没找到")
            self.set_rows([])
            return
        self.findpos = (
            (self.findpos + delta)
            if self.findpos is not None
            else (0 if delta > 0 else -1)
        ) % len(matches)
        self.matches.setText(f"{self.findpos + 1} / {len(matches)}")
        r = matches[self.findpos]
        if self.visible_mode == 0 and not self.pop and r in self.canvas.ids:
            self.display(1)
        self.set_rows([r], c)
        if r not in self.canvas.ids:
            self.notice(f"第 {r + 1} 行不在绘图范围内。")

    def menu(self, pos, target=None):
        target = target or self.table
        i = target.indexAt(pos)
        if i.isValid() and not self.table.selectionModel().isSelected(i):
            self.table.setCurrentIndex(i)
        menu = W.QMenu(self)
        self.more_cells(menu)
        menu.addSeparator()
        for txt, fn in [
            ("复制", self.copy),
            ("用选区画箱线图", self.box_dialog),
            ("用选区绘图", self.plot_selection),
            ("选择数据源", self.source),
            ("隐藏选中行", lambda: self.hide_axis(False)),
            ("隐藏选中列", lambda: self.hide_axis(True)),
            ("冻结至当前单元格", lambda: self.freeze("cell")),
            ("删除选中行…", self.delete),
            ("撤销", self.back),
            ("重做", self.forward),
        ]:
            menu.addAction(txt).triggered.connect(lambda _, fn=fn: fn())
        menu.exec(target.viewport().mapToGlobal(pos))

    def copy(self):
        if not self.sh:
            return
        focus = W.QApplication.focusWidget()
        if isinstance(focus, W.QLineEdit):
            focus.copy()
            return
        parts = []
        for rect in self.table.selectionModel().selection():
            for r in range(rect.top(), rect.bottom() + 1):
                parts.append(
                    "\t".join(
                        fmt(get(self.sh.rows[r], c))
                        for c in range(rect.left(), rect.right() + 1)
                    )
                )
        W.QApplication.clipboard().setText("\n".join(parts))

    def value_edit(self):
        i = self.table.currentIndex()
        if i.isValid():
            self.edit(i.row(), i.column(), self.value.text())
            self.table.setFocus()

    def edit(self, r, c, text):
        old = get(self.sh.rows[r], c)
        if fmt(old) == text:
            return True
        s = self.sh.src
        if s and s.real and not math.isfinite(num(text)) and self.is_x(s, r, c):
            self.warn("这个单元格用作真实横坐标，请输入一个数字。")
            self.value.setText(fmt(old))
            return False
        new = text if text else None
        if (
            (not s or (r if s.mode == 1 else c) != s.name)
            and not isinstance(old, str)
            and math.isfinite(num(text))
        ):
            new = num(text)
        self.commit(("edit", r, c, old, new))
        return True

    def delete(self):
        if self.source_window:
            self.warn("请先完成或关闭数据源窗口，再删除整行。")
            return
        if not self.sh:
            return
        if self.column_mode():
            self.warn("一个系列对应一列测量项目。请在图例中隐藏系列，避免误删整行。")
            return
        protected = {0}
        for src, _ in self.sh.charts:
            if src.mode == 1:
                protected.add(src.name)
            elif src.mode == 0 and src.real:
                protected.add(src.xrow)
            if src.r > 0:
                protected.add(src.r - 1)
        rows = [
            r
            for r in self.rows_selected()
            if r not in protected and not self.table.isRowHidden(r)
        ]
        if not rows:
            self.warn("请先选择产品行。表头和横坐标行不会被删除。")
            return
        text = "将从当前工作表删除 %d 整行数据。\n\n" % len(rows)
        text += "\n".join("第 %d 行    %s" % (r + 1, self.sh.name(r)) for r in rows[:5])
        if len(rows) > 5:
            text += f"\n另有 {len(rows) - 5} 行"
        text += "\n\n可用“撤销”恢复。原始文件不会改变。"
        if not self.confirm("确认删除产品数据", text, "删除 %d 行" % len(rows)):
            return
        before = list(self.sh.charts)
        after = []

        def move(i):
            return i - sum(r < i for r in rows)

        for z, st in before:
            r, t = move(z.r), move(z.t + 1) - 1
            if t < r:
                continue
            if z.mode == 1:
                zz = replace(z, r=r, t=t, name=move(z.name), start=move(z.start))
            else:
                zz = replace(
                    z,
                    r=r,
                    t=t,
                    xrow=move(z.xrow) if not z.mode or st.boxplot else z.xrow,
                )

                def shift(d):
                    return {
                        str(move(int(k))): v for k, v in d.items() if int(k) not in rows
                    }

                st = replace(
                    st,
                    hidden=tuple(move(k) for k in st.hidden if k not in rows),
                    names=shift(st.names),
                    colors=shift(st.colors),
                    standards=shift(st.standards),
                )
            after.append((zz, st))
        self.table.setFocus()
        self.commit(
            (
                "delete",
                [(r, self.sh.rows[r]) for r in rows],
                before,
                after,
                self.sh.number,
            )
        )

    def commit(self, op):
        if op[0] in ("style", "charts"):
            self.fmt_dirty = self.dirty = True
        if op[0] == "delete":
            rows = [i for i, _ in op[1]]
            import bisect

            def moved(i):
                return i - bisect.bisect_left(rows, i)

            fr, fc = self.sh.freeze
            hr = tuple(moved(i) for i in self.sh.hr if i not in rows)
            left = len(self.sh.rows) - len(rows)
            if fr >= left or sum(i >= fr for i in hr) >= left - fr:
                fr = 0
            if len(hr) >= left:
                hr = ()
            op = (*op, self.view_state(), ((moved(fr), fc), hr, self.sh.hc))
        if op[0] == "style":
            op = (*op, self.sh.number)
        self.sh.past.append(op)
        self.sh.future.clear()
        self.apply(op, True)

    def back(self):
        if self.sh and self.sh.past:
            op = self.sh.past.pop()
            self.sh.future.append(op)
            self.apply(op, False)

    def forward(self):
        if self.sh and self.sh.future:
            op = self.sh.future.pop()
            self.sh.past.append(op)
            self.apply(op, True)

    def apply(self, op, redo):
        sh = self.sh
        preserve = True
        if op[0] in ("insert", "numbers"):
            self.change_grid(op, redo)
            return
        if op[0] == "visible":
            if sh.number != op[3]:
                sh.activate(op[3])
                self.redraw()
            self.set_visibility(set(op[2 if redo else 1]))
            self.controls()
            return
        if op[0] == "layout":
            sh.freeze, sh.hr, sh.hc = op[2 if redo else 1]
            self.table.update_view()
            self.table.clearSelection()
            self.table.anchor = None
            current = self.table.currentIndex()
            if current.isValid() and (
                self.table.isRowHidden(current.row())
                or self.table.isColumnHidden(current.column())
            ):
                self.table.selectionModel().clearCurrentIndex()
            self.dirty = True
            self.controls()
            r, c = sh.freeze
            self.notice(
                f"冻结 {r} 行 {c} 列   ·   隐藏 {len(sh.hr)} 行 {len(sh.hc)} 列   ·   图表数据不变"
            )
            return
        if op[0] == "paste":
            _, r, old, new, m, n = op
            self.sync = True
            self.model.beginResetModel()
            sh.rows[r : r + len(old if redo else new)] = new if redo else old
            sh.m = n if redo else m
            self.model.endResetModel()
            self.table.update_view(True)
            self.sync = False
            self.dirty = True
            preserve = False
            self.table.setCurrentIndex(self.model.index(r, 0))
        elif op[0] == "edit":
            _, r, c, old, new = op
            row = sh.rows[r]
            row.extend([None] * max(0, c - len(row) + 1))
            row[c] = new if redo else old
            idx = self.model.index(r, c)
            self.model.dataChanged.emit(idx, idx)
            self.current(self.table.currentIndex())
            if sh.src and sh.src.real and sh.src.xrow == r:
                preserve = False
        elif op[0] == "delete":
            _, items, before, after, number, old_view, new_view = op
            sh.freeze, sh.hr, sh.hc = new_view if redo else old_view
            self.sync = True
            self.model.beginResetModel()
            if redo:
                for i, _ in reversed(items):
                    del sh.rows[i]
            else:
                for i, row in items:
                    sh.rows.insert(i, row)
            sh.charts = list(after if redo else before)
            sh.activate(max(0, min(number, len(sh.charts) - 1)))
            self.model.endResetModel()
            self.table.update_view(True)
            self.sync = False
            self.current(C.QModelIndex())
        else:
            if op[0] == "charts":
                self.dirty = self.fmt_dirty = True
                sh.charts = list(op[2] if redo else op[1])
                sh.activate(op[4] if redo else op[3])
                self.table.clearSelection()
                self.reset_find()
                self.redraw()
                self.scroll_source()
                return
            if len(op) == 4:
                sh.activate(op[3])
            before, after = op[1:3]
            if op[0] == "style":
                sh.style = after if redo else before
                preserve = all(
                    getattr(before, k) == getattr(after, k)
                    for k in ("xmin", "xmax", "ymin", "ymax", "exclude")
                )
        if op[0] == "style":
            self.dirty = self.fmt_dirty = True
        if op[0] in ("edit", "delete"):
            self.dirty = True
        self.reset_find()
        self.redraw(preserve and not (sh.style.boxplot and op[0] in ("edit", "delete")))
        if op[0] == "delete" and not redo:
            self.set_rows([i for i, _ in op[1]])
        self.controls()

    def png(self):
        path, _ = W.QFileDialog.getSaveFileName(
            self, "导出当前图表", "曲线图.png", "图片 (*.png)"
        )
        if not path:
            return
        if not path.lower().endswith(".png"):
            path += ".png"
        if self.canvas.idle.isActive():
            self.canvas.redraw()
        if not self.stage.grab().save(path):
            self.warn("无法保存图片，请检查文件夹权限。")
        else:
            self.notice("已导出当前视野的图片  " + Path(path).name)

    def plot_selection(self):
        rects = self.table.selectionModel().selection()
        if len(rects) != 1:
            self.warn("在表格中拖选一块连续的测量值区域，然后再试。")
            return
        z = rects[0]
        self.source((z.left(), z.top(), z.right(), z.bottom()))

    def source(self, selected=None, create=False):
        if self.source_window:
            (self.picker or self.source_window).raise_()
            return
        sh = self.sh
        if sh and sh.style.boxplot and not create and selected is None:
            return self.box_dialog(True)
        if not sh or not sh.m:
            return
        if self.pop:
            self.dock()
        d = W.QDialog(self, Qt.Tool | Qt.WindowTitleHint | Qt.WindowCloseButtonHint)
        self.source_window = d
        self.tabs.setEnabled(False)
        self.openbtn.setEnabled(False)
        self.chooser.setEnabled(False)
        self.popbtn.setEnabled(False)
        previous_mode = self.canvas.mode
        self.tool(0)
        self.controls()
        d.setWindowTitle("新建图表" if create else "选择数据源")
        d.resize(565, 447)
        v = layout(d, True, (18, 15, 18, 14), 9)

        def combo(items):
            b = W.QComboBox()
            b.addItems(items)
            return b

        h = strip(v, "plain", (0, 0, 0, 0), 8)
        mode = combo(
            ["按行 · 每行一条曲线", "按列 · 每列一个项目", "长表 · 按编号分组"]
        )
        v.addWidget(
            label(
                "可拖动此窗口，直接平移或缩放后方的图。点“从表格选”可收起窗口。",
                "sub",
                True,
            )
        )
        h.addWidget(label("系列方向"))
        h.addWidget(mode, 1)
        real = check("使用真实 X 值", True)
        h.addWidget(real)
        tip = label("", "sub", True)
        v.addWidget(tip)
        edits = []
        labels = []
        buttons = []

        def pick(i):
            d.hide()
            d.setWindowModality(Qt.NonModal)
            old = self.visible_mode
            self.display(1 if len(self.canvas.ids) else 0)
            self.table.clearSelection()
            parent = self
            tool = W.QDialog(
                parent, Qt.Tool | Qt.WindowTitleHint | Qt.WindowCloseButtonHint
            )
            self.picker = tool
            tool.setWindowTitle(
                "在表格中选择" + labels[i].text() + "   ·   可拖动此窗口"
            )
            box = layout(tool, False, (10, 7, 10, 7), 6)
            live = label("请拖选一块连续区域")
            live.setMinimumWidth(155)
            box.addWidget(label("按住 Option 拖表格，直接拖动图表", "sub"))
            box.addWidget(live)

            def update(*args):
                rects = self.table.selectionModel().selection()
                if len(rects) == 1:
                    z = rects[0]
                    live.setText(area(z.left(), z.top(), z.right(), z.bottom()))
                else:
                    live.setText("请拖选一块连续区域")

            def accept():
                if ":" in live.text():
                    edits[i].setText(live.text())
                    tool.accept()

            box.addWidget(button("使用选区", accept, kind="primary"))
            box.addWidget(button("取消", tool.reject, kind="border"))
            sm = self.table.selectionModel()
            sm.selectionChanged.connect(update)
            loop = C.QEventLoop()
            tool.finished.connect(loop.quit)
            tool.move(self.mapToGlobal(C.QPoint(65, 5)))
            tool.show()
            self.table.setFocus()
            self.openbtn.setEnabled(False)
            self.tabs.setEnabled(False)
            loop.exec()
            sm.selectionChanged.disconnect(update)
            self.picker = None
            tool.deleteLater()
            self.display(old)
            d.setWindowModality(Qt.NonModal)
            d.show()
            d.raise_()
            d.activateWindow()

        for i, txt in enumerate(("测量值 Y", "横坐标 X", "系列名称", "分组条件")):
            h = strip(v, "plain", (0, 0, 0, 0), 6)
            lab = label(txt)
            lab.setFixedWidth(93)
            e = line()
            e.setClearButtonEnabled(True)
            btn = button(
                "从表格选",
                lambda i=i: pick(i),
                "拖选工作表中的一块区域",
                "grid",
                "border",
            )
            h.addWidget(lab)
            h.addWidget(e, 1)
            h.addWidget(btn)
            labels.append(lab)
            edits.append(e)
            buttons.append(btn)
        y, x, n, g = edits
        n.setPlaceholderText("可留空，以行号或列号命名")
        g.setPlaceholderText("可留空，如有不同测试状态可再选一列")
        stride = W.QSpinBox()
        stride.setRange(1, 1024)
        h = strip(v, "plain", (0, 0, 0, 0), 7)
        step = label("取列步长")
        h.addWidget(step)
        h.addWidget(stride)
        st = label("1 表示逐列，2 表示从起始列每隔一列取值。", "sub")
        h.addWidget(st)
        h.addStretch()
        preview = label("", "count", True)
        v.addWidget(preview)
        err = label("", "bad", True)
        v.addWidget(err)

        def rg(e):
            return bounds(e.text(), len(sh.rows), sh.m)

        def parse():
            a, r, b, t = rg(y)
            m = mode.currentIndex()
            name = group = start = -1
            xr = 0
            if n.text().strip():
                u, i, z, j = rg(n)
                if m == 1:
                    if i != j or z - u != b - a or (u, z) != (a, b) or r <= i <= t:
                        raise ValueError(
                            "按列绘图时，系列名称应是与 Y 区域各列对应的单行表头。"
                        )
                    name = i
                else:
                    if u != z or (i, j) != (r, t) or a <= u <= b:
                        raise ValueError("编号应单独选一列，起止行与测量值相同。")
                    name = u
            if m == 2:
                if name < 0 or a != b:
                    raise ValueError("长表必须选一列编号和一列测量值。")
                if g.text().strip():
                    u, i, z, j = rg(g)
                    if u != z or (i, j) != (r, t):
                        raise ValueError("分组条件应为相同起止行的单列。")
                    group = u
            if real.isChecked():
                u, i, z, j = rg(x)
                if m == 0:
                    if i != j or z - u != b - a:
                        raise ValueError("横坐标请选一行，长度与 Y 的列数相同。")
                    xr, start = i, u
                else:
                    if u != z or j - i != t - r or (m == 2 and i != r):
                        raise ValueError("横坐标请选一列，长度与 Y 的行数相同。")
                    xr, start = u, i
            return Source(
                name,
                xr,
                a,
                r,
                b,
                t,
                real.isChecked(),
                m,
                stride.value() if not m else 1,
                group,
                start,
                sh.src.columns
                if not create
                and sh.src
                and m == sh.src.mode == 1
                and (a, b) == (sh.src.a, sh.src.b)
                else (),
            )

        def refresh(*args):
            m = mode.currentIndex()
            for w in (stride, step, st):
                w.setVisible(m == 0)
            for w in (g, labels[3], buttons[3]):
                w.setVisible(m == 2)
            labels[2].setText(["产品编号", "系列名称", "分组编号"][m])
            x.setEnabled(real.isChecked())
            buttons[1].setEnabled(real.isChecked())
            tip.setText(
                [
                    "选择一块测量值，横坐标用一行，产品编号用一列。可保留重复和折返的角度。",
                    "选择一块测量值，横坐标用一列，图例名称用一行。适合各测量项目随样本变化的图。",
                    "按同一编号合并多行。可再按状态拆分；若各组测点不一致，取消真实 X 可按组内顺序对齐。",
                ][m]
            )
            try:
                z = parse()
                preview.setText(
                    "按编号分组，保留每组原始顺序"
                    if m == 2
                    else f"预计 {(len(z.columns) or z.b - z.a + 1) if m else z.t - z.r + 1} 个系列，每个系列 {z.t - z.r + 1 if m else (z.b - z.a) // z.stride + 1} 点"
                )
                err.clear()
            except ValueError as ex:
                preview.setText("请检查范围")
                err.setText(str(ex))

        def fill(s):
            if not s:
                return
            mode.blockSignals(True)
            mode.setCurrentIndex(s.mode)
            mode.blockSignals(False)
            y.setText(s.data())
            x.setText(s.horiz() if s.real else "")
            n.setText(s.names())
            g.setText(area(s.group, s.r, s.group, s.t) if s.group >= 0 else "")
            real.setChecked(s.real)
            stride.setValue(s.stride)
            refresh()

        def auto(*args):
            try:
                a, r, b, t = rg(y)
            except ValueError:
                return refresh()
            m = mode.currentIndex()
            if m == 1:
                n.setText(area(a, r - 1, b, r - 1) if r else "")
                x.setText(area(a - 1, r, a - 1, t) if a else "")
                real.setChecked(a > 0 and math.isfinite(num(get(sh.rows[r], a - 1))))
            elif not m:
                n.setText(area(0, r, 0, t) if a else "")
                x.setText(area(a, r - 1, b, r - 1) if r else "")
                real.setChecked(r > 0 and math.isfinite(num(get(sh.rows[r - 1], a))))
            else:
                n.clear()
                x.clear()
            refresh()

        mode.currentIndexChanged.connect(auto)
        for e in edits:
            e.textChanged.connect(refresh)
        real.toggled.connect(refresh)
        stride.valueChanged.connect(refresh)

        def accept():
            try:
                z = parse()
                style = (
                    Style(title="测量曲线", xlabel="横坐标", multicolor=z.mode != 0)
                    if create or not sh.src or sh.style.boxplot
                    else sh.style
                )
                if not create and sh.src and z != sh.src:
                    style = replace(style, hidden=(), names={}, standards={}, colors={})
                tmp = object.__new__(Sheet)
                tmp.rows = sh.rows
                tmp.src = z
                tmp.m = sh.m
                tmp.style = style
                if series(tmp) is None:
                    raise ValueError("未找到有效的数字。请检查 Y 值及显示过滤条件。")
            except ValueError as ex:
                err.setText(str(ex))
                return
            d.accept()
            before = list(sh.charts)
            after = list(before)
            index = sh.number
            if create or not before:
                index = len(after)
                after.append((z, style))
            else:
                after[index] = (z, style)
            if after != before:
                self.commit(("charts", before, after, sh.number, index))
            if self.visible_mode == 0 and not self.pop:
                self.display(1)

        row = strip(v, "plain", (0, 0, 0, 0), 6)
        row.addWidget(
            button("自动识别", lambda: fill(detect(sh.rows, sh.m)), kind="border")
        )
        row.addStretch()

        def make_x():
            try:
                rect = rg(y)
            except ValueError:
                err.setText("先选择测量值 Y 的范围，再生成横坐标。")
                return
            if mode.currentIndex() == 2:
                err.setText(
                    "按编号分组时请选择已有的横坐标列，或取消真实 X 按组内顺序绘制。"
                )
                return
            ref = self.numeric_dialog((mode.currentIndex() == 1, *rect))
            if ref:
                x.setText(ref)
                real.setChecked(True)
                refresh()

        row.addWidget(button("生成横坐标…", make_x, kind="border"))
        row.addWidget(button("取消", d.reject, kind="border"))
        row.addWidget(button("确定并绘图", accept, kind="primary"))
        if selected:
            y.setText(area(*selected))
            auto()
        elif sh.src:
            fill(sh.src)
        else:
            refresh()

        def adjust(col, at, redo):
            for f in edits:
                if not f.text():
                    continue
                try:
                    a, r, b, t = bounds(f.text(), 1048577, 18278)
                except ValueError:
                    continue
                low, high = (a, b) if col else (r, t)
                if not redo and low == high == at:
                    f.clear()
                    continue
                if redo:
                    low += int(low >= at)
                    high += int(high >= at)
                else:
                    low -= int(low > at)
                    high -= int(high >= at)
                f.setText(area(low, r, high, t) if col else area(a, low, b, high))
            refresh()

        self.adjust_refs = adjust
        d.setWindowModality(Qt.NonModal)
        outer = C.QEventLoop()
        d.finished.connect(outer.quit)
        d.show()
        outer.exec()
        self.adjust_refs = self.source_window = None
        self.openbtn.setEnabled(True)
        self.tabs.setEnabled(True)
        self.chooser.setEnabled(True)
        self.popbtn.setEnabled(True)
        self.tool(previous_mode)
        self.controls()
        d.deleteLater()
        self.activateWindow()

    def settings(self, page=0):
        s = self.sh.style
        d = W.QDialog(self.pop or self)
        d.setWindowTitle("设置图表元素")
        d.resize(633, min(525, self.screen().availableGeometry().height() - 50))
        v = layout(d, True, (14, 12, 14, 12), 9)
        tabs = W.QTabWidget()
        v.addWidget(tabs, 1)
        fields = {}

        def section(name):
            w = W.QWidget()
            w.setObjectName("paper")
            tabs.addTab(w, name)
            return layout(w, True, (15, 13, 15, 13), 9)

        def row(box, txt=""):
            h = strip(box, "paper", (0, 0, 0, 0), 7)
            if txt:
                w = label(txt)
                w.setFixedWidth(85)
                h.addWidget(w)
            return h

        def edit(h, k, hint="自动"):
            e = line(str(getattr(s, k)), hint)
            fields[k] = e
            h.addWidget(e, 1)
            return e

        def cb(h, k, txt):
            w = check(txt, getattr(s, k))
            fields[k] = w
            h.addWidget(w)
            return w

        def choices(h, k, values, cur=None):
            w = W.QComboBox()
            for txt, value in values:
                w.addItem(txt, value)
            w.setCurrentIndex(max(0, w.findData(getattr(s, k) if cur is None else cur)))
            fields[k] = w
            h.addWidget(w, 1)
            return w

        def options(h, k, lst):
            return choices(h, k, [(z, z) for z in lst])

        b = section("图表与系列")
        edit(row(b, "图表标题"), "title", "留空隐藏标题")
        choices(
            row(b, "图表类型"),
            "lines",
            [
                (txt, i)
                for i, txt in enumerate(
                    [
                        "散点图 · 仅标记",
                        "直线散点图",
                        "带标记的直线散点图",
                        "平滑线散点图",
                        "带标记的平滑线散点图",
                    ]
                )
            ],
            (3 if s.smooth else 1) + int(s.dots) if s.lines else 0,
        )
        h = row(b, "曲线样式")
        choices(h, "width", [(f"{i / 2:g} 像素", i / 2) for i in range(1, 13)])
        choices(h, "dash", [("实线", 0), ("虚线", 1), ("点线", 2)])
        choices(h, "marker", [(f"标记 {i} 像素", i) for i in range(2, 13)])
        h = row(b, "系列配色")
        colors = [("按系列区分", "auto"), ("统一随主题", "")] + list(
            zip(("蓝", "红", "绿", "紫", "褐", "青"), COLORS)
        )
        choices(h, "color", colors, "auto" if s.multicolor else s.color)
        if s.boxplot:
            fields["lines"].clear()
            fields["lines"].addItem("箱线图", 0)
            fields["lines"].setEnabled(False)
            for key in ("dash", "marker"):
                fields[key].hide()
            h = row(b, "统计标记")
            cb(h, "boxmean", "均值 ×")
            cb(h, "boxmedian", "中位数")
        else:
            options(
                row(b, "数据标签"), "labels", ["关闭", "末端名称", "极值", "采样值"]
            )
        b.addWidget(
            label(
                "在“选择数据”里调整须线规则、箱宽、排序、小数位和离群点。"
                if s.boxplot
                else "标签只标注选中的前 15 个系列，每条最多显示 60 个采样值。双击图例可单独改名和改色。",
                "sub",
                True,
            )
        )
        b.addStretch()
        for k, name in [("x", "横坐标 X"), ("y", "纵坐标 Y")]:
            b = section(name)
            h = row(b)
            cb(h, "show" + k, "显示坐标轴")
            cb(h, k + "grid", "此方向显示网格线")
            h.addStretch()
            edit(row(b, "轴标题"), k + "label", "留空隐藏轴标题")
            if s.boxplot and k == "x":
                b.addWidget(
                    label(
                        "横轴按组名排列。点击“选择数据”可更改分组列。纵轴刻度在“纵坐标 Y”中设置。",
                        "sub",
                        True,
                    )
                )
                for key in ("min", "max", "major", "minor", "digits"):
                    a = W.QLineEdit(str(getattr(s, "x" + key)))
                    fields["x" + key] = a
                b.addStretch()
                continue
            for left, right, txt1, txt2 in [
                ("min", "max", "最小值", "最大值"),
                ("major", "minor", "主要单位", "次要单位"),
            ]:
                h = row(b, txt1)
                edit(h, k + left)
                h.addWidget(label(txt2))
                edit(h, k + right)
            choices(
                row(b, "数字格式"),
                k + "digits",
                [("自动", -1)] + [(f"保留 {i} 位小数", i) for i in range(9)],
            )
            b.addWidget(
                label(
                    "主要单位控制带数字的大刻度，次要单位控制小刻度。例如主单位 10、次单位 2，每两条大刻度之间有 4 条小刻度。留空自动。刻度过密时会减少文字显示。",
                    "sub",
                    True,
                )
            )
            h = row(b)
            h.addWidget(
                button(
                    "重置范围与单位",
                    lambda k=k: [
                        fields[k + j].clear() for j in ("min", "max", "major", "minor")
                    ],
                    kind="border",
                )
            )
            h.addStretch()
            b.addStretch()
        b = section("图例与网格")
        h = row(b)
        cb(h, "legend", "显示图例")
        options(h, "position", ["上方", "下方", "左侧", "右侧"])
        b.addWidget(
            label(
                "勾选图例可切换系列显隐。单击定位来源，双击编辑图例名称和颜色，右键单独显示。系列多时可滚动查看。",
                "sub",
                True,
            )
        )
        h = row(b)
        cb(h, "grid", "主要网格线")
        cb(h, "minorgrid", "次要网格线")
        h.addStretch()
        b.addWidget(
            label(
                "两个方向可在各自坐标轴选项卡中单独开关。次要单位留空时，次网格线按主间隔的五分之一绘制。",
                "sub",
                True,
            )
        )
        b.addStretch()
        b = section("参考线与过滤")
        edit(row(b, "上限参考线"), "high", "例如 1.5")
        edit(row(b, "下限参考线"), "low", "例如 -1.5")
        edit(row(b, "忽略绝对值 ≥"), "exclude", "留空保留全部数据")
        b.addWidget(
            label(
                "输入 999 可将 999、999.9、−999 等标记值作为缺失点，断开连线并重新计算坐标范围。此过滤只影响当前图表，不修改工作表。请先确认数据中确实用该数值表示无效测量。",
                "sub",
                True,
            )
        )
        b.addStretch()
        tabs.setCurrentIndex(page)
        err = label("", "bad", True)
        v.addWidget(err)

        def apply():
            vals = {
                k: w.text().strip()
                if isinstance(w, W.QLineEdit)
                else w.isChecked()
                if isinstance(w, W.QCheckBox)
                else w.currentData()
                for k, w in fields.items()
            }
            for i, k in enumerate("xy", 1):
                lo, hi, major, minor = [
                    vals[k + j] for j in ("min", "max", "major", "minor")
                ]
                if any(
                    t and (not math.isfinite(num(t)) or abs(num(t)) > 1e50)
                    for t in (lo, hi, major, minor)
                ) or (lo and hi and num(lo) >= num(hi)):
                    tabs.setCurrentIndex(i)
                    err.setText("请输入有效数字，最大值必须大于最小值。")
                    return
                if any(t and num(t) < 1e-30 for t in (major, minor)) or (
                    major and minor and num(minor) > num(major)
                ):
                    tabs.setCurrentIndex(i)
                    err.setText("单位应为正数，次要单位不能大于主要单位。")
                    return
            if (
                any(
                    vals[k] and not math.isfinite(num(vals[k]))
                    for k in ("exclude", "high", "low")
                )
                or (vals["exclude"] and num(vals["exclude"]) <= 0)
                or (
                    vals["high"]
                    and vals["low"]
                    and num(vals["low"]) >= num(vals["high"])
                )
            ):
                tabs.setCurrentIndex(4)
                err.setText("请输入数字，过滤值需大于零，上限需高于下限。")
                return
            if s.boxplot:
                vals["xdigits"] = s.xdigits
            idx = vals["lines"]
            vals.update(lines=bool(idx), smooth=idx >= 3, dots=idx in (0, 2, 4))
            vals["multicolor"] = vals["color"] == "auto"
            if vals["multicolor"]:
                vals["color"] = ""
            if vals["color"] != s.color or vals["multicolor"] != s.multicolor:
                vals.update(standards={}, colors={})
            new = replace(s, **vals)
            d.accept()
            if new != s:
                self.commit(("style", s, new))
            else:
                self.redraw()

        h = strip(v, "plain", (0, 0, 0, 0), 8)
        h.addStretch()
        h.addWidget(button("取消", d.reject, kind="border"))
        h.addWidget(button("应用设置", apply, kind="primary"))
        d.exec()
        (self.pop or self).activateWindow()

    def help(self):
        d = W.QDialog(self)
        d.setWindowTitle("使用帮助")
        d.resize(610, 506)
        v = layout(d, True, (14, 14, 14, 14), 10)
        text = W.QTextBrowser()
        key = "⌘" if sys.platform == "darwin" else "Ctrl"
        text.setHtml(
            """<h2>开始使用</h2><p>打开文件，或在 Excel 复制带表头的区域，点“文件 → 从剪贴板新建”。在表格选中起点后按 KEY+V 粘贴，按 KEY+Z 可撤销整次粘贴。</p>
        <p><b>海量曲线</b>　大文件请点顶部“海量曲线”，指定横坐标行、产品编号列和测量起止列。分批读取和绘制，进度到 100% 后保存图片。也可以在“文件 → 曲线容量与当前用量”中查看内存与容量说明。</p>
        <p><b>查找区域</b>　打开“选择数据”后，窗口可移动，后方图表仍可拖动、双指平移和缩放。点“从表格选”缩成小窗口。按住 Option / Alt 拖动表格可平移而不改选区。拖选时靠近边缘可滚动。也可以用左上地址栏输入 B2:DR301 后回车。</p>
        <p><b>插入和填充</b>　右击单元格，或点“插入 / 填充”。先输入 0 再拖右下角绿块可得到 0、1、2…；输入 10、8 并选中两格后往下拖，可得到 6、4… 。长序列建议直接填起点、终点和步长。选择数据中点“生成横坐标”可以新增表头，例如 0 → 178 → 0 共 357 点，端点不重复。插入与填充在工作副本生效，取消图表设置不会撤销表格操作，按 KEY+Z 可撤销。</p>
        <p><b>连续选择</b>　先勾测量列，再按住 Shift 点末项。先取消首项可连续取消。图例请点击复选框。表格按 Ctrl 或 ⌘ 加 Shift 和方向键，选到连续区域边界，遇到空白可再按一次跳到下一段。Ctrl 或 ⌘ 加 Shift 和 End 选到表格右下角。</p>
        <p><b>冻结与隐藏</b>　选中 B2 后点“冻结 / 隐藏”，冻结上方和左侧即可固定首行首列。右键行号或列标隐藏。隐藏和冻结只改变显示，绘图和数据导出仍包含隐藏项。删除行会跳过隐藏行。工程会按工作表保存显示设置。</p>
        <p><b>箱线图参数</b>　点“选择数据”编辑。默认须线延伸到距上下四分位 1.5 倍四分位距之内的最远观测值，可改为 3 倍、最小和最大值、线性插值的第 5 与 95 百分位。小数位仅影响标注与统计表。组名后括号内为样本量。</p>
        <p><b>第一次画箱线图</b>　点“图形 → 跟着示例画箱线图”查看模拟数据。使用自己的表格时，点击顶部“箱线图”。核对列名行和数据起止行。比较多个测量列时，分别勾选这些列，保持不分组。比较工位时，只勾一列测量值，在下方选择工位列。核对预览和样本数，点击“插入箱线图”。点图上方“选择数据”可修改。四分位数用线性插值，离群点仍参与统计。按组绘图时，空白组名会跳过。</p>
        <p><b>图形生成器</b>　确认列名行、首末数据行。把时间或角度拖到 X，双击测量列添加到 Y。多列并排时可以添加不相邻的 Y 列。若同一产品分多行记录，将产品编号拖到分组，只放一个 Y。检查预览后点“添加到工作表”。每行一个产品时，点右上角“按行绘图”。</p>
        <p><b>保存</b>　KEY+S 首次选择工程位置，之后更新同一工程。KEY+Shift+S 另存为新工程。KEY+W 关闭工作簿。文件 → 导出可单独输出数据或图片。</p><h2>图表和数据</h2><p><b>选择数据</b>　按行用于每行一个产品，按列用于每列一个测量项目，长表可按编号及状态分组。点击“从表格选”直接拉选区域。原图表示读取 Excel 区域后重新绘制，并非原生对象。</p>
        <p><b>图例</b>　点击文字定位系列，勾选显示或隐藏，双击重命名或改色。点击“图例”按钮筛选和更改位置。按列时请隐藏系列，删除整行会影响所有项目。</p>
        <p><b>设置坐标轴</b>　双击轴外侧，或打开图表元素，选择横坐标或纵坐标。最小、最大值控制边界，主要和次要单位控制大、小刻度。可单独设置小数位数，网格线在图例与网格中开关。</p>
        <p><b>打开工作簿</b>　拖入 .xlsx、.csv 或 .qplot 文件。优先打开含可识别散点图的工作表。图上方下拉框切换同一工作表的原图与识别方案，点加号可新建。点“表格”看全部数据，点“并排”同时核对曲线。拖动中间的分隔线调整宽度。</p>
        <p><b>查找产品</b>　按 KEY+F 输入完整或部分编号。回车查找下一条，编号重复时看搜索框旁的匹配序号和图下方的行号。按 KEY+G 输入 K25 跳到单元格，也可以输入 B2:DR301 选中整块数据。</p>
        <p><b>选中曲线</b>　单击曲线选最近一条。点“框选曲线”，按住并拖出矩形，所有穿过矩形的线都会选中，即使采样点在矩形外面。橙色曲线对应左边选中的行。按 Esc 清除选择。</p>
        <p><b>查看细节</b>　点“局部放大”拖框，或按住 Option / Alt 拖框。双指滑动平移，捏合或滚轮缩放。按住 Shift 拖动可临时平移。双击绘图区恢复全图，双击轴外侧设置范围。图表右上角的箭头可弹出独立窗口，关闭后自动嵌回。</p>
        <p><b>修改与恢复</b>　双击单元格编辑，或修改顶部“内容”后按回车。“删除行”会删除选区涉及的整行，先核对提示中的行号和编号。用 KEY+Z 撤销，KEY+Shift+Z 重做。各工作表分别记录历史，关闭文件后不会保留。</p>
        <h3>横坐标和产品编号如何设置</h3>
        <p>点“选择数据”检查范围。以 demo.csv 的模拟数据为例，产品编号为 A2:A301，横坐标为 B1:DR1，测量值为 B2:DR301。勾选真实横坐标会按 0 → 60 → 0 的顺序折返。也可以在表格拖选测量值，右键点“用选区绘图”。</p>
        <p><b>另存为</b>　保存为绘图工程可在本工具重新打开数据、系列与坐标轴设置。工程只保存单元格值，日期时间以文字保存。Excel 副本写出全部工作表的值，CSV 只写当前表。公式只读取已缓存的结果，不保留原格式、公式和图表。图表右上角的图片按钮可以单独保存当前视野。</p>""".replace(
                "KEY", key
            )
        )
        v.addWidget(text, 1)
        v.addWidget(button("关闭", d.accept, kind="primary"), 0, Qt.AlignRight)
        d.exec()
        (self.pop or self).activateWindow()


def application():
    app = W.QApplication.instance() or W.QApplication(sys.argv)
    app.setOrganizationName("CurveWorkbook")
    app.setApplicationName("曲线工作簿")
    mode = C.QSettings().value("appearance", "auto")
    dark = mode == "dark" or (
        mode == "auto" and app.palette().color(G.QPalette.Window).lightness() < 128
    )
    app.setStyle("Fusion")
    f = app.font()
    f.setPixelSize(13)
    if (
        sys.platform.startswith("linux")
        and "Noto Sans CJK SC" in G.QFontDatabase.families()
    ):
        f.setFamily("Noto Sans CJK SC")
    app.setFont(f)
    app.zh = C.QTranslator(app)
    if app.zh.load(
        "qtbase_zh_CN", C.QLibraryInfo.path(C.QLibraryInfo.TranslationsPath)
    ):
        app.installTranslator(app.zh)
    theme(dark)
    return app


if __name__ == "__main__":
    app = application()
    main = Window()
    main.show()
    if len(sys.argv) > 1 and Path(sys.argv[1]).is_file():
        C.QTimer.singleShot(0, lambda: main.load(sys.argv[1]))
    sys.exit(app.exec())
