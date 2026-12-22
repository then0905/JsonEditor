"""HLO 圖表 UI（唯讀）：一個不擋編輯器的視窗，五頁——成長曲線、掉落總覽、強化曲線、抽卡機率、技能範圍。

圖是自己用 QPainter 畫的（折線、橫條、俯視形狀），只用主程式本來就帶的 Qt 模組，打包版不用多帶東西。
樣式沿用主程式（APP_QSS、_C、_mk_btn）：主程式以腳本執行時模組名是 __main__，所以從 editor 的類別所在模組取。
"""
from __future__ import annotations

import math
import os
import sys
from dataclasses import dataclass

from PySide6.QtCore import QPointF, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QDialog, QFrame, QHBoxLayout, QHeaderView, QLabel,
                               QLineEdit, QListWidget, QListWidgetItem, QScrollArea, QTableWidget,
                               QTableWidgetItem, QTextBrowser, QToolTip, QVBoxLayout, QWidget)

from . import charts_calc as calc
from . import charts_data as data_mod

ACCENT = "#818CF8"                                   # 全視窗唯一的主色（選取、形狀、第一條線）
PALETTE = [ACCENT, "#34D399", "#FBBF24", "#F87171", "#38BDF8", "#C084FC", "#FB923C", "#A3E635"]
AMBER = "#FBBF24"
BG, CARD, INSET = "#0F0F1A", "#17172A", "#12121F"    # 備用：實際值在視窗建立時換成主程式的 _C
TXT, TXT2, TXT3 = "#F0F0F5", "#8B8BA3", "#5A5A72"
PAGES = [("growth", "成長曲線"), ("drop", "掉落總覽"), ("forge", "強化曲線"), ("card", "抽卡機率"), ("shape", "技能範圍")]
SHAPE_COLS = ("Type", "Distance", "Width", "Height", "CircleDistance")
PITY_KEYS = [(2, "DrawPity_LV2"), (3, "DrawPity_LV3"), (4, "DrawPity_LV4"), (5, "DrawPity_LV5")]


def _host(editor):
    return sys.modules[type(editor).__module__]


def fnum(v) -> str:
    """給人看的數字：整數加千分位，小數最多兩位、去掉尾巴的 0。"""
    if v is None:
        return ""
    f = float(v)
    if f.is_integer():
        return f"{int(f):,}"
    return f"{f:,.2f}".rstrip("0").rstrip(".")


def pct(v) -> str:
    return fnum(v) + "%"


def short(v: float) -> str:
    """座標軸刻度用的短寫法。"""
    a = abs(v)
    if a >= 1e8:
        return f"{v / 1e8:.1f}".rstrip("0").rstrip(".") + "億"
    if a >= 1e4:
        return f"{v / 1e4:.1f}".rstrip("0").rstrip(".") + "萬"
    return fnum(v)


def _nice_max(v: float) -> float:
    if v <= 0:
        return 1.0
    mag = 10 ** math.floor(math.log10(v))
    for m in (1, 2, 2.5, 5, 10):
        if v <= m * mag:
            return m * mag
    return 10 * mag


# ══ 圖元件 ════════════════════════════════════════════════════════════════════
@dataclass
class Series:
    name: str
    color: str
    points: list                      # [(x, y)]


class LineChart(QWidget):
    """折線圖：多條線、可用對數刻度、滑鼠移上去顯示那一格的數字。"""

    PAD = (58, 18, 40, 30)            # 左、右、上、下

    def __init__(self, parent=None):
        super().__init__(parent)
        self.series: list[Series] = []
        self._log, self._suffix, self._x_title, self._y_max = False, "", "", None
        self._hover = None
        self.setMinimumHeight(190)
        self.setMouseTracking(True)

    def set_series(self, series, log=False, suffix="", x_title="", y_max=None):
        self.series = [s for s in series if s.points]
        self._log, self._suffix, self._x_title, self._y_max = log, suffix, x_title, y_max
        self._hover = None
        self.update()

    # ── 座標 ──
    def _ranges(self):
        xs = [x for s in self.series for x, _ in s.points]
        ys = [y for s in self.series for _, y in s.points]
        x0, x1 = min(xs), max(xs)
        if x0 == x1:
            x0, x1 = x0 - 1, x1 + 1
        if self._log:
            pos = [y for y in ys if y > 0] or [1]
            y0, y1 = math.floor(math.log10(min(pos))), math.ceil(math.log10(max(pos)))
            if y0 == y1:
                y1 += 1
        else:
            y0, y1 = 0.0, (self._y_max if self._y_max else _nice_max(max(ys)))
        return x0, x1, y0, y1

    def _plot(self) -> QRectF:
        l, r, t, b = self.PAD
        return QRectF(l, t, max(10, self.width() - l - r), max(10, self.height() - t - b))

    def _map(self, x, y, rng, plot) -> QPointF:
        x0, x1, y0, y1 = rng
        fy = (math.log10(y) if y > 0 else y0) if self._log else y
        return QPointF(plot.left() + (x - x0) / (x1 - x0) * plot.width(),
                       plot.bottom() - (fy - y0) / (y1 - y0) * plot.height())

    def paintEvent(self, _ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        f = QFont(self.font()); f.setPixelSize(11); p.setFont(f)
        if not self.series:
            p.setPen(QColor(TXT3))
            p.drawText(self.rect(), Qt.AlignCenter, "沒有資料")
            return
        rng, plot = self._ranges(), self._plot()
        x0, x1, y0, y1 = rng
        # 圖例
        lx = plot.left()
        for s in self.series:
            p.setPen(Qt.NoPen); p.setBrush(QColor(s.color))
            p.drawEllipse(QPointF(lx + 4, 16), 4, 4)
            p.setPen(QColor(TXT2))
            w = p.fontMetrics().horizontalAdvance(s.name)
            p.drawText(QRectF(lx + 13, 6, w + 4, 20), Qt.AlignVCenter | Qt.AlignLeft, s.name)
            lx += w + 34
        # 橫線與 Y 刻度
        ticks = ([10 ** e for e in range(int(y0), int(y1) + 1)] if self._log
                 else [y0 + (y1 - y0) * i / 4 for i in range(5)])
        for tv in ticks:
            y = self._map(x0, tv, rng, plot).y()
            p.setPen(QPen(QColor(255, 255, 255, 14), 1))
            p.drawLine(QPointF(plot.left(), y), QPointF(plot.right(), y))
            p.setPen(QColor(TXT3))
            p.drawText(QRectF(0, y - 9, plot.left() - 8, 18), Qt.AlignRight | Qt.AlignVCenter, short(tv) + self._suffix)
        # X 刻度
        span = int(x1 - x0)
        step = max(1, math.ceil(span / 10))
        for xv in range(int(math.ceil(x0)), int(x1) + 1):
            if (xv - int(math.ceil(x0))) % step:
                continue
            x = self._map(xv, y0 if not self._log else 10 ** y0, rng, plot).x()
            p.setPen(QColor(TXT3))
            p.drawText(QRectF(x - 24, plot.bottom() + 6, 48, 16), Qt.AlignCenter, str(xv))
        if self._x_title:
            p.drawText(QRectF(plot.right() - 120, 6, 120, 20), Qt.AlignRight | Qt.AlignVCenter, self._x_title)
        # 線
        for s in self.series:
            pts = [self._map(x, y, rng, plot) for x, y in s.points if not (self._log and y <= 0)]
            if not pts:
                continue
            path = QPainterPath(pts[0])
            for q in pts[1:]:
                path.lineTo(q)
            p.setBrush(Qt.NoBrush)
            p.setPen(QPen(QColor(s.color), 2, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
            p.drawPath(path)
            if len(pts) <= 30:
                p.setPen(Qt.NoPen); p.setBrush(QColor(s.color))
                for q in pts:
                    p.drawEllipse(q, 3, 3)
        if self._hover is not None:
            x = self._map(self._hover, 10 ** y0 if self._log else y0, rng, plot).x()
            p.setPen(QPen(QColor(255, 255, 255, 50), 1))
            p.drawLine(QPointF(x, plot.top()), QPointF(x, plot.bottom()))

    def mouseMoveEvent(self, ev):
        if not self.series:
            return
        rng, plot = self._ranges(), self._plot()
        xs = sorted({x for s in self.series for x, _ in s.points})
        mx = ev.position().x()
        near = min(xs, key=lambda x: abs(self._map(x, 1, rng, plot).x() - mx))
        self._hover = near
        lines = [f"{self._x_title or 'X'} {fnum(near)}"]
        for s in self.series:
            for x, y in s.points:
                if x == near:
                    lines.append(f"{s.name}：{fnum(y)}{self._suffix}")
        QToolTip.showText(ev.globalPosition().toPoint(), "\n".join(lines), self)
        self.update()

    def leaveEvent(self, _ev):
        self._hover = None
        self.update()


@dataclass
class Bar:
    label: str
    value: float
    text: str
    color: str = ACCENT
    key: object = None


class BarList(QWidget):
    """橫條清單：左邊名稱、中間長條、右邊文字；可以點選一列。"""

    picked = Signal(object)
    ROW = 30

    def __init__(self, parent=None):
        super().__init__(parent)
        self.rows: list[Bar] = []
        self.selected = None
        self.setMouseTracking(True)
        self._hot = -1

    def set_rows(self, rows):
        self.rows = list(rows)
        if self.selected not in [r.key for r in self.rows]:
            self.selected = None
        self.setMinimumHeight(self.ROW * len(self.rows) + 8)
        self.updateGeometry()
        self.update()

    def pick_at(self, i: int):
        if 0 <= i < len(self.rows):
            self.selected = self.rows[i].key
            self.update()
            self.picked.emit(self.selected)

    def mousePressEvent(self, ev):
        self.pick_at(int(ev.position().y() // self.ROW))

    def mouseMoveEvent(self, ev):
        self._hot = int(ev.position().y() // self.ROW)
        self.update()

    def leaveEvent(self, _ev):
        self._hot = -1
        self.update()

    def paintEvent(self, _ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        f = QFont(self.font()); f.setPixelSize(12); p.setFont(f)
        if not self.rows:
            p.setPen(QColor(TXT3))
            p.drawText(self.rect(), Qt.AlignCenter, "沒有資料")
            return
        fm = p.fontMetrics()
        lw = min(240, max(fm.horizontalAdvance(r.label) for r in self.rows) + 14)
        tw = min(300, max(fm.horizontalAdvance(r.text) for r in self.rows) + 12)
        bar_w = max(40, self.width() - lw - tw - 16)
        top = max((r.value for r in self.rows), default=0) or 1
        for i, r in enumerate(self.rows):
            y = i * self.ROW
            if r.key is not None and r.key == self.selected:
                p.setPen(Qt.NoPen); p.setBrush(QColor(129, 140, 248, 38))
                p.drawRoundedRect(QRectF(0, y + 2, self.width(), self.ROW - 4), 6, 6)
            elif i == self._hot:
                p.setPen(Qt.NoPen); p.setBrush(QColor(255, 255, 255, 10))
                p.drawRoundedRect(QRectF(0, y + 2, self.width(), self.ROW - 4), 6, 6)
            p.setPen(QColor(TXT))
            p.drawText(QRectF(8, y, lw - 8, self.ROW), Qt.AlignVCenter | Qt.AlignLeft,
                       fm.elidedText(r.label, Qt.ElideRight, lw - 12))
            p.setPen(Qt.NoPen); p.setBrush(QColor(255, 255, 255, 12))
            p.drawRoundedRect(QRectF(lw, y + 11, bar_w, 8), 4, 4)
            if r.value > 0:
                p.setBrush(QColor(r.color))
                p.drawRoundedRect(QRectF(lw, y + 11, max(4, bar_w * r.value / top), 8), 4, 4)
            p.setPen(QColor(TXT2))
            p.drawText(QRectF(lw + bar_w + 8, y, tw, self.ROW), Qt.AlignVCenter | Qt.AlignLeft, r.text)


class ShapeView(QWidget):
    """技能範圍俯視圖：下面是施放者，往上是面向的方向。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.shape = calc.Shape("none")
        self.setMinimumSize(280, 280)

    def set_shape(self, shape):
        self.shape = shape
        self.update()

    def _bbox(self):
        s = self.shape
        if s.kind == "circle_self":
            r = max(s.radius, 1)
            return -r, r, -r, r
        if s.kind == "circle_target":
            return -max(s.radius, 1), max(s.radius, 1), min(0, s.cast_range - s.radius), s.cast_range + s.radius
        if s.kind == "box":
            return -max(s.width / 2, 1), max(s.width / 2, 1), 0, max(s.length, 1)
        if s.kind == "cone":
            r = max(s.radius, 1)
            half = math.radians(min(s.angle, 360) / 2)
            xr = r if half >= math.pi / 2 else max(r * math.sin(half), 1)
            return -xr, xr, min(0, r * math.cos(half)), r
        if s.kind == "single":
            return -1, 1, 0, max(s.cast_range, 1)
        return -1, 1, -1, 1

    def paintEvent(self, _ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        f = QFont(self.font()); f.setPixelSize(11); p.setFont(f)
        s = self.shape
        x0, x1, y0, y1 = self._bbox()
        pad = 0.18 * max(x1 - x0, y1 - y0)
        x0, x1, y0, y1 = x0 - pad, x1 + pad, y0 - pad, y1 + pad
        scale = min(self.width() / (x1 - x0), self.height() / (y1 - y0))
        cx = self.width() / 2 - (x0 + x1) / 2 * scale
        cy = self.height() / 2 + (y0 + y1) / 2 * scale

        def pt(x, y):
            return QPointF(cx + x * scale, cy - y * scale)

        # 格線
        step = _nice_max(max(x1 - x0, y1 - y0) / 8)
        p.setPen(QPen(QColor(255, 255, 255, 12), 1))
        wx0, wx1 = -cx / scale, (self.width() - cx) / scale          # 整個畫面看得到的範圍（格線鋪滿）
        wy0, wy1 = (cy - self.height()) / scale, cy / scale
        gx = math.floor(wx0 / step) * step
        while gx <= wx1:
            p.drawLine(pt(gx, wy0), pt(gx, wy1)); gx += step
        gy = math.floor(wy0 / step) * step
        while gy <= wy1:
            p.drawLine(pt(wx0, gy), pt(wx1, gy)); gy += step
        p.setPen(QColor(TXT3))
        p.drawText(QRectF(8, 4, 200, 16), Qt.AlignLeft | Qt.AlignVCenter, f"每格 {fnum(step)}")

        fill, line = QColor(129, 140, 248, 60), QPen(QColor(ACCENT), 2)
        ring = QPen(QColor(TXT3), 1, Qt.DashLine)
        if s.kind in ("circle_target", "single") and s.cast_range > 0:
            p.setPen(ring); p.setBrush(Qt.NoBrush)
            p.drawEllipse(pt(0, 0), s.cast_range * scale, s.cast_range * scale)
        if s.kind == "circle_self" and s.radius > 0:
            p.setPen(line); p.setBrush(fill)
            p.drawEllipse(pt(0, 0), s.radius * scale, s.radius * scale)
        elif s.kind == "circle_target":
            p.setPen(line); p.setBrush(fill)
            p.drawEllipse(pt(0, s.cast_range), s.radius * scale, s.radius * scale)
        elif s.kind == "box" and s.length > 0 and s.width > 0:
            a, b = pt(-s.width / 2, s.length), pt(s.width / 2, 0)
            p.setPen(line); p.setBrush(fill)
            p.drawRoundedRect(QRectF(a, b), 3, 3)
        elif s.kind == "cone" and s.radius > 0 and s.angle > 0:
            r, ang = s.radius * scale, min(s.angle, 360)
            rect = QRectF(cx - r, cy - r, 2 * r, 2 * r)
            path = QPainterPath(pt(0, 0))
            path.arcTo(rect, 90 - ang / 2, ang)
            path.closeSubpath()
            p.setPen(line); p.setBrush(fill)
            if ang >= 360:
                p.drawEllipse(pt(0, 0), r, r)
            else:
                p.drawPath(path)
        elif s.kind == "single":
            p.setPen(Qt.NoPen); p.setBrush(QColor(ACCENT))
            p.drawEllipse(pt(0, s.cast_range), 6, 6)
        # 施放者
        p.setPen(QPen(QColor(BG), 2)); p.setBrush(QColor(TXT))
        p.drawEllipse(pt(0, 0), 5, 5)
        if s.kind != "none":
            p.setPen(QColor(TXT2))
            p.drawText(QRectF(pt(0, 0).x() + 9, pt(0, 0).y() - 9, 80, 18), Qt.AlignLeft | Qt.AlignVCenter, "施放者")


def shape_sentence(s) -> str:
    """一句白話說明這個範圍。"""
    if s.kind == "circle_self":
        return f"以自己為中心的圓，半徑 {fnum(s.radius)}"
    if s.kind == "circle_target":
        return f"以目標（落點）為中心的圓，半徑 {fnum(s.radius)}；最遠可以放到 {fnum(s.cast_range)}"
    if s.kind == "box":
        return f"從自己往前的長方形，長 {fnum(s.length)}、寬 {fnum(s.width)}"
    if s.kind == "cone":
        return f"從自己往前的扇形，半徑 {fnum(s.radius)}、張開 {fnum(s.angle)} 度"
    if s.kind == "single":
        return f"單一目標，最遠 {fnum(s.cast_range)}"
    return "這一招沒有範圍（被動、純增益，或類型是 False）"


# ══ 小零件 ════════════════════════════════════════════════════════════════════
def _card() -> tuple[QFrame, QVBoxLayout]:
    fr = QFrame()
    fr.setObjectName("chart-card")
    fr.setStyleSheet(f"QFrame#chart-card{{background:{CARD}; border:none; border-radius:12px;}}")
    lo = QVBoxLayout(fr)
    lo.setContentsMargins(16, 14, 16, 14)
    lo.setSpacing(8)
    return fr, lo


def _label(text="", color=None, size=12, bold=False) -> QLabel:
    lb = QLabel(text)
    lb.setWordWrap(True)
    lb.setStyleSheet(f"color:{color or TXT2}; font-size:{size}px; background:transparent;"
                     f"{' font-weight:600;' if bold else ''}")
    return lb


def _notice() -> QLabel:
    lb = QLabel("")
    lb.setWordWrap(True)
    lb.setStyleSheet(f"color:{AMBER}; font-size:12px; background:rgba(251,191,36,0.10);"
                     f" border-radius:8px; padding:8px 12px;")
    lb.hide()
    return lb


def _missing_text(names) -> str:
    return "找不到 " + "、".join(n + ".json" for n in names) + "（要和目前開的檔案放在同一個資料夾）"


def _list() -> QListWidget:
    lw = QListWidget()
    lw.setStyleSheet(f"QListWidget{{background:transparent; border:none; outline:none; font-size:12px;}}"
                     f"QListWidget::item{{padding:6px 10px; border-radius:6px; color:{TXT2};}}"
                     f"QListWidget::item:hover{{background:rgba(255,255,255,0.04);}}"
                     f"QListWidget::item:selected{{background:rgba(129,140,248,0.16); color:{TXT};}}")
    lw.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
    lw.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    lw.setTextElideMode(Qt.ElideRight)
    return lw


def _table(headers) -> QTableWidget:
    tb = QTableWidget(0, len(headers))
    tb.setHorizontalHeaderLabels(headers)
    tb.setEditTriggers(QTableWidget.NoEditTriggers)
    tb.setSelectionMode(QAbstractItemView.NoSelection)
    tb.setFocusPolicy(Qt.NoFocus)
    tb.setShowGrid(False)
    tb.verticalHeader().hide()
    tb.verticalHeader().setDefaultSectionSize(26)
    tb.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
    tb.horizontalHeader().setStretchLastSection(True)
    tb.setStyleSheet(f"QTableWidget{{background:transparent; border:none;}}"
                     f"QHeaderView::section{{background:transparent; color:{TXT3}; border:none;"
                     f" border-bottom:1px solid rgba(255,255,255,0.06); padding:4px 10px; font-size:11px;}}")
    return tb


def _set_row(tb: QTableWidget, r: int, cells, dim=()):
    for c, text in enumerate(cells):
        it = QTableWidgetItem(str(text))
        it.setForeground(QBrush(QColor(TXT3 if c in dim else TXT)))
        it.setToolTip(str(text))
        tb.setItem(r, c, it)


class _PickPage(QWidget):
    """左邊一個可搜尋的清單、右邊內容的頁面骨架。"""

    def __init__(self, hint: str):
        super().__init__()
        self.notice = _notice()
        self.search = QLineEdit(); self.search.setPlaceholderText(hint)
        self.pick_list = _list()
        self.current = None
        self._muted = False
        self.search.textChanged.connect(self._filter)
        self.pick_list.currentItemChanged.connect(self._on_pick)
        root = QVBoxLayout(self); root.setContentsMargins(0, 0, 0, 0); root.setSpacing(10)
        root.addWidget(self.notice)
        body = QHBoxLayout(); body.setSpacing(10)
        left, ll = _card()
        left.setFixedWidth(250)
        self.left_top = QVBoxLayout(); self.left_top.setSpacing(8)
        ll.addLayout(self.left_top)
        ll.addWidget(self.search); ll.addWidget(self.pick_list, 1)
        body.addWidget(left)
        self.right = QVBoxLayout(); self.right.setSpacing(10)
        body.addLayout(self.right, 1)
        root.addLayout(body, 1)

    def fill_list(self, entries):
        """entries：[(顯示文字, key)]。盡量留在原本選的那一個。"""
        keep = self.current
        self._muted = True
        self.pick_list.clear()
        for text, key in entries:
            it = QListWidgetItem(text)
            it.setData(Qt.UserRole, key)
            it.setToolTip(text)
            self.pick_list.addItem(it)
        self._muted = False
        self._filter(self.search.text())
        keys = [k for _, k in entries]
        self.current = None
        if keys:
            self.select(keep if keep in keys else keys[0])
        else:
            self.show_item(None)

    def _filter(self, text):
        t = text.strip().lower()
        for i in range(self.pick_list.count()):
            it = self.pick_list.item(i)
            it.setHidden(bool(t) and t not in it.text().lower())

    def _on_pick(self, cur, _prev):
        if self._muted or cur is None:
            return
        self.current = cur.data(Qt.UserRole)
        self.show_item(self.current)

    def select(self, key):
        for i in range(self.pick_list.count()):
            it = self.pick_list.item(i)
            if it.data(Qt.UserRole) == key:
                self._muted = True
                self.pick_list.setCurrentItem(it)
                self._muted = False
                self.current = key
                self.show_item(key)
                return True
        return False

    def show_item(self, key):                   # 子類別實作
        raise NotImplementedError


# ══ 五頁 ══════════════════════════════════════════════════════════════════════
class GrowthPage(QWidget):
    def __init__(self):
        super().__init__()
        self.notice = _notice()
        self.summary = _label(color=TXT, size=13)
        self.exp_chart, self.monster_chart = LineChart(), LineChart()
        self.table = _table(["等級", "升下一級要的經驗", "練到這級累計", "同等級的怪要打幾隻（一個人打、沒有加成）"])
        root = QVBoxLayout(self); root.setContentsMargins(0, 0, 0, 0); root.setSpacing(10)
        root.addWidget(self.notice)
        root.addWidget(self.summary)
        charts = QHBoxLayout(); charts.setSpacing(10)
        for title, ch in (("每一級升級要的經驗（對數刻度）", self.exp_chart),
                          ("怪物強度（同等級取平均，對數刻度）", self.monster_chart)):
            card, lo = _card()
            lo.addWidget(_label(title, TXT, 12, True)); lo.addWidget(ch, 1)
            charts.addWidget(card, 1)
        root.addLayout(charts, 1)
        card, lo = _card()
        lo.addWidget(self.table)
        root.addWidget(card, 1)

    def set_data(self, d):
        miss = d.missing_of("LvAndExp", "Monster")
        self.notice.setText(_missing_text(miss)); self.notice.setVisible(bool(miss))
        rows = calc.growth(d.table("LvAndExp"), d.table("Monster"))
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            kills = "　".join(f"{d.name(k.monster)} ×{fnum(k.kills)}" if k.kills else f"{d.name(k.monster)}（不給經驗）"
                             for k in r.kills)
            _set_row(self.table, i, [r.lv, fnum(r.need) if r.need else "滿級", fnum(r.total),
                                     kills or ("" if r.need is None else "沒有同等級的怪")],
                     dim=(3,) if not r.kills else ())
        self.exp_chart.set_series([Series("升級要的經驗", PALETTE[0], [(r.lv, r.need) for r in rows if r.need])],
                                  log=True, x_title="等級")
        by_lv: dict[int, list] = {}
        for m in d.table("Monster"):
            by_lv.setdefault(int(calc.num(m.get("Lv"))), []).append(m)

        def avg(col):
            return [(lv, calc._tidy(round(sum(calc.num(m.get(col)) for m in ms) / len(ms), 1)))
                    for lv, ms in sorted(by_lv.items())]
        self.monster_chart.set_series([Series("經驗", PALETTE[0], avg("EXP")), Series("血量", PALETTE[1], avg("MaxHP")),
                                       Series("攻擊", PALETTE[2], avg("ATK"))], log=True, x_title="怪物等級")
        if rows:
            top = rows[-1]
            self.summary.setText(f"共 {len(rows)} 級；從 1 級練到 {top.lv} 級累計要 {fnum(top.total)} 經驗。"
                                 f"　怪物 {len(d.table('Monster'))} 隻，等級 "
                                 f"{min(by_lv) if by_lv else '—'}～{max(by_lv) if by_lv else '—'}。")
        else:
            self.summary.setText("")


class DropPage(_PickPage):
    MODES = [("monster", "看一隻怪掉什麼"), ("item", "查一件東西哪裡掉"), ("never", "沒有怪會掉的")]

    def __init__(self, H):
        super().__init__("搜尋…")
        self.mode = "monster"
        self._d = None
        self._mode_btns = {}
        for key, text in self.MODES:
            b = H._mk_btn(text, "ghost")
            b.setCheckable(True); b.setFixedHeight(28); b.setAutoDefault(False)
            b.setStyleSheet(_pill_qss())
            b.clicked.connect(lambda _=False, k=key: self.set_mode(k))
            self._mode_btns[key] = b
            self.left_top.addWidget(b)
        self.title = _label(color=TXT, size=15, bold=True)
        self.summary = _label()
        self.bars = BarList()
        self.never = QTextBrowser()
        self.never.setStyleSheet(f"QTextBrowser{{background:transparent; border:none; color:{TXT}; font-size:12px;}}")
        card, lo = _card()
        lo.addWidget(self.title); lo.addWidget(self.summary)
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setFrameShape(QFrame.NoFrame)
        sc.setStyleSheet("QScrollArea{background:transparent;} QScrollArea > QWidget > QWidget{background:transparent;}")
        sc.setWidget(self.bars)
        self._scroll = sc
        lo.addWidget(sc, 1); lo.addWidget(self.never, 1)
        self.right.addWidget(card, 1)

    def set_data(self, d):
        self._d = d
        miss = d.missing_of("DropItem")
        unknown = calc.unknown_drops(d.table("DropItem"), d.known_ids()) if not d.missing_of("Item", "Weapon", "Armor") else []
        msgs = ([_missing_text(miss)] if miss else []) + \
               ([f"掉落表有 {len(unknown)} 個 ID 對不到道具／武器／防具（遊戲會跳過不掉）："
                 + "、".join(f"{m} 的 {i}" for m, i in unknown[:6]) + ("…" if len(unknown) > 6 else "")] if unknown else [])
        self.notice.setText("\n".join(msgs)); self.notice.setVisible(bool(msgs))
        self._table = {m.monster: m for m in calc.drop_table(d.table("DropItem"))}
        self._sources = calc.drop_sources(d.table("DropItem"))
        self.set_mode(self.mode)

    def set_mode(self, mode):
        self.mode = mode
        for k, b in self._mode_btns.items():
            b.setChecked(k == mode)
        never = mode == "never"
        self.search.setVisible(not never)          # 清單留著（空的）：三個切換鈕才會一直待在上面
        self._scroll.setVisible(not never); self.never.setVisible(never)
        d = self._d
        if d is None:
            return
        if mode == "monster":
            self.fill_list([(d.label(m), m) for m in self._table])
        elif mode == "item":
            self.fill_list(sorted(((d.label(i), i) for i in self._sources), key=lambda e: e[0]))
        else:
            self.fill_list([])

    def never_text(self) -> str:
        d = self._d
        nd = calc.never_dropped(d.table("DropItem"), d.catalog())
        return "\n".join(f"{cat}　{len(ids)} 個\n" + ("、".join(d.label(i) for i in ids) or "（都有怪會掉）") + "\n"
                         for cat, ids in nd.items())

    def show_item(self, key):
        d = self._d
        if self.mode == "never":
            self.title.setText("沒有任何怪會掉的東西")
            self.summary.setText("機率是 0 的也算不會掉。")
            nd = calc.never_dropped(d.table("DropItem"), d.catalog())
            self.never.setHtml("".join(
                f"<p style='margin:0 0 4px 0;'><b>{cat}</b>　<span style='color:{TXT2}'>{len(ids)} 個</span></p>"
                f"<p style='margin:0 0 18px 0; line-height:150%; color:{TXT2}'>"
                + ("、".join(d.label(i) for i in ids) or "都有怪會掉") + "</p>" for cat, ids in nd.items()))
            return
        if key is None:
            self.title.setText(""); self.summary.setText(""); self.bars.set_rows([])
            return
        if self.mode == "monster":
            m = self._table[key]
            rows = sorted(m.rows, key=lambda r: -r.expected)
            self.title.setText(d.label(key))
            self.summary.setText(f"每隻平均掉 {fnum(m.coin)} 金幣　·　掉落物 {len(rows)} 種。長條＝每打一隻平均拿到幾個。")
            self.bars.set_rows([Bar(d.label(r.item), r.expected, _drop_text(r), PALETTE[1], r.item) for r in rows])
        else:
            src = self._sources.get(key, [])
            self.title.setText(d.label(key))
            self.summary.setText(f"{len(src)} 隻怪會掉。長條＝每打一隻平均拿到幾個。")
            self.bars.set_rows([Bar(d.label(s.monster), s.expected, _drop_text(s), PALETTE[1], s.monster) for s in src])


def _drop_text(r) -> str:
    count = fnum(r.low) if r.low == r.high else f"{fnum(r.low)}～{fnum(r.high)}"
    return f"平均 {fnum(r.expected)} 個／隻　·　{pct(r.chance)} 掉 {count} 個"


class ForgePage(_PickPage):
    def __init__(self):
        super().__init__("搜尋裝備…")
        self._d, self._equip = None, {}
        self.title = _label(color=TXT, size=15, bold=True)
        self.summary = _label()
        self.rate_chart, self.stat_chart = LineChart(), LineChart()
        self.table = _table(["強化到", "一般強化石成功率", "高純度強化石成功率", "失敗後損毀率",
                             "每按一次壞掉（一般）", "每按一次壞掉（高純度）"])
        head, hl = _card()
        hl.addWidget(self.title); hl.addWidget(self.summary)
        self.right.addWidget(head)
        charts = QHBoxLayout(); charts.setSpacing(10)
        for title, ch in (("成功率與損毀率", self.rate_chart), ("強化後的屬性（裝備本身＋強化值）", self.stat_chart)):
            card, lo = _card()
            lo.addWidget(_label(title, TXT, 12, True)); lo.addWidget(ch, 1)
            charts.addWidget(card, 1)
        self.right.addLayout(charts, 1)
        card, lo = _card()
        lo.addWidget(self.table)
        self.right.addWidget(card, 1)

    def set_data(self, d):
        self._d = d
        miss = d.missing_of("Weapon", "Armor")
        self.notice.setText(_missing_text(miss)); self.notice.setVisible(bool(miss))
        self._equip = {str(e.get("CodeID", "")): e for e in d.table("Weapon") + d.table("Armor")}
        self.fill_list([(d.label(k), k) for k in self._equip])

    def show_item(self, key):
        eq = self._equip.get(key)
        if eq is None:
            self.title.setText(""); self.summary.setText("")
            self.rate_chart.set_series([]); self.stat_chart.set_series([]); self.table.setRowCount(0)
            return
        f = calc.forge_curve(eq)
        self.title.setText(self._d.label(key))
        self.summary.setText(f"最高強化 +{f.rows[-1].lv if f.rows else 0}。強化時看的是「要升到的那一級」的機率；"
                             f"先擲成功，失敗才擲損毀。")
        self.rate_chart.set_series([Series("一般強化石成功率", PALETTE[1], [(r.lv, r.success) for r in f.rows]),
                                    Series("高純度強化石成功率", PALETTE[4], [(r.lv, r.superior) for r in f.rows]),
                                    Series("失敗後損毀率", PALETTE[3], [(r.lv, r.destroy) for r in f.rows])],
                                   suffix="%", x_title="強化等級", y_max=100)
        self.stat_chart.set_series(
            [Series(col, PALETTE[i % len(PALETTE)],
                    [(0, f.base.get(col, 0))] + [(r.lv, calc._tidy(f.base.get(col, 0) + r.bonus[col])) for r in f.rows])
             for i, col in enumerate(f.stats)], x_title="強化等級")
        self.table.setRowCount(len(f.rows))
        for i, r in enumerate(f.rows):
            _set_row(self.table, i, [f"+{r.lv}", pct(r.success), pct(r.superior), pct(r.destroy),
                                     pct(r.destroy_per_try), pct(r.destroy_per_try_superior)])


class CardPage(QWidget):
    def __init__(self):
        super().__init__()
        self._d, self._bonus = None, {}
        self.notice = _notice()
        self.summary = _label(color=TXT, size=13)
        self.pity = _label()
        self.bars = BarList()
        self.rank_title = _label(color=TXT, size=15, bold=True)
        self.rank = _label(color=TXT, size=13)
        self.bars.picked.connect(self.select)
        root = QVBoxLayout(self); root.setContentsMargins(0, 0, 0, 0); root.setSpacing(10)
        root.addWidget(self.notice)
        body = QHBoxLayout(); body.setSpacing(10)
        card, lo = _card()
        lo.addWidget(_label("每一抽抽到這張卡的機率（沒算保底）", TXT, 12, True))
        lo.addWidget(self.summary); lo.addWidget(self.pity)
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setFrameShape(QFrame.NoFrame)
        sc.setStyleSheet("QScrollArea{background:transparent;} QScrollArea > QWidget > QWidget{background:transparent;}")
        sc.setWidget(self.bars)
        lo.addWidget(sc, 1)
        body.addWidget(card, 3)
        side, sl = _card()
        sl.addWidget(_label("升階要幾張（點左邊的卡）", TXT, 12, True))
        sl.addWidget(self.rank_title); sl.addWidget(self.rank); sl.addStretch(1)
        body.addWidget(side, 2)
        root.addLayout(body, 1)

    def set_data(self, d):
        self._d = d
        miss = d.missing_of("CardDraw", "CardBonus")
        self.notice.setText(_missing_text(miss)); self.notice.setVisible(bool(miss))
        self._bonus = {str(b.get("CardID", "")): b for b in d.table("CardBonus")}
        odds = sorted(calc.card_odds(d.table("CardDraw")), key=lambda c: -c.chance)
        self.bars.set_rows([Bar(d.label(c.card), c.chance, f"{pct(c.chance)}　·　{c.lv} 階　·　權重 {calc._tidy(c.weight)}",
                                PALETTE[(c.lv - 1) % len(PALETTE)], c.card) for c in odds])
        self.summary.setTextFormat(Qt.RichText)
        self.summary.setText("　".join(f"<span style='color:{PALETTE[(lv - 1) % len(PALETTE)]}'>●</span> {lv} 階 {pct(ch)}"
                                      for lv, ch in calc.level_odds(d.table("CardDraw")).items()))
        pity = [(lv, d.setting(key)) for lv, key in PITY_KEYS]
        pity = [f"{lv} 階以上 {fnum(v)} 抽" for lv, v in pity if v]
        self.pity.setText("保底門檻：" + "、".join(pity) + "。圖上的機率是沒觸發保底時的。" if pity else "")
        self.rank_title.setText(""); self.rank.setText("")
        if odds:
            self.bars.pick_at(0)

    def select(self, card):
        self.bars.selected = card
        self.bars.update()
        self.rank_title.setText(self._d.label(card))
        b = self._bonus.get(card)
        if b is None:
            self.rank.setText("CardBonus 裡沒有這張卡的升階資料。")
            return
        r = calc.rank_needs(b)
        steps = "\n".join(f"{lv} 階 → {lv + 1} 階：{fnum(n)} 張" for lv, n in r.steps if n > 0)
        self.rank.setText(f"{steps}\n\n升到滿階（{r.max_rank} 階）總共要交出 {fnum(r.total)} 張。")


class ShapePage(_PickPage):
    def __init__(self):
        super().__init__("搜尋技能…")
        self._skills = {}
        self.follow = QCheckBox("跟著編輯器選到的技能")
        self.follow.setChecked(True)
        self.left_top.addWidget(self.follow)
        self.title = _label(color=TXT, size=15, bold=True)
        self.info = _label(color=TXT, size=13)
        self.warn = _label(color=AMBER, size=12)
        self.view = ShapeView()
        card, lo = _card()
        lo.addWidget(self.title); lo.addWidget(self.info); lo.addWidget(self.warn)
        lo.addWidget(self.view, 1)
        lo.addWidget(_label("俯視圖：往上是面向的方向；虛線圈是施放距離。數字不含強化加成。", TXT3, 11))
        self.right.addWidget(card, 1)

    def set_skills(self, skills: dict, names, missing):
        """skills：{技能 ID: 那一列資料}；names(id) 回顯示文字。"""
        self.notice.setText(_missing_text(missing)); self.notice.setVisible(bool(missing))
        self._skills = skills
        self.fill_list([(names(k), k) for k in skills])

    def refresh(self, skills: dict):
        """只更新數值（清單不重建）：編輯器裡改了還沒存的值也看得到。"""
        self._skills = skills
        if self.current is not None:
            self.show_item(self.current)

    def show_item(self, key):
        sk = self._skills.get(key)
        if sk is None:
            self.title.setText(""); self.info.setText(""); self.warn.setText("")
            self.view.set_shape(calc.Shape("none"))
            return
        s = calc.skill_shape(sk)
        it = self.pick_list.currentItem()
        self.title.setText(it.text() if it is not None else str(key))
        self.info.setText(f"類型 {sk.get('Type', '')}　·　{shape_sentence(s)}")
        self.warn.setText("⚠ " + "；".join(s.problems) if s.problems else "")
        self.view.set_shape(s)


def _pill_qss() -> str:
    return (f"QPushButton{{background:transparent; color:{TXT2}; border:none; border-radius:8px; padding:0 14px;"
            f" font-size:12px; text-align:center;}}"
            f"QPushButton:hover{{background:rgba(255,255,255,0.05); color:{TXT};}}"
            f"QPushButton:checked{{background:rgba(129,140,248,0.18); color:{TXT}; font-weight:600;}}")


# ══ 視窗 ══════════════════════════════════════════════════════════════════════
class ChartsWindow(QDialog):
    def __init__(self, editor):
        super().__init__(editor)
        global BG, CARD, INSET, TXT, TXT2, TXT3
        H = _host(editor)
        C = H._C
        BG, CARD, INSET, TXT, TXT2, TXT3 = C["bg"], C["panel"], C["code"], C["txt"], C["txt2"], C["txt3"]
        self.editor = editor
        self.setWindowTitle("HLO 資料圖表")
        self.setWindowFlags(self.windowFlags() | Qt.WindowMinMaxButtonsHint)
        self.setStyleSheet(H.APP_QSS + f"\nQDialog{{background:{BG};}}")
        self.resize(1180, 760)
        root = QVBoxLayout(self); root.setContentsMargins(16, 14, 16, 14); root.setSpacing(12)
        top = QHBoxLayout(); top.setSpacing(4)
        self.nav = {}
        for key, text in PAGES:
            b = H._mk_btn(text, "ghost")
            b.setCheckable(True); b.setFixedHeight(32); b.setAutoDefault(False)
            b.setStyleSheet(_pill_qss())
            b.clicked.connect(lambda _=False, k=key: self.show_page(k))
            self.nav[key] = b
            top.addWidget(b)
        top.addStretch(1)
        self.source = _label(size=11, color=TXT3)
        self.source.setWordWrap(False)
        top.addWidget(self.source)
        rb = H._mk_btn("重新讀取", "ghost"); rb.setFixedHeight(30); rb.setAutoDefault(False)
        rb.setToolTip("重新讀資料夾裡已存檔的內容")
        rb.clicked.connect(self.reload)
        top.addWidget(rb)
        root.addLayout(top)
        self.pages = {"growth": GrowthPage(), "drop": DropPage(H), "forge": ForgePage(), "card": CardPage(),
                      "shape": ShapePage()}
        for p in self.pages.values():
            root.addWidget(p, 1)
        self.current_page = ""
        self.data = None
        self._timer = QTimer(self)
        self._timer.setInterval(400)
        self._timer.timeout.connect(self.sync_from_editor)
        self.reload()
        self.show_page(data_mod.page_for(editor.table_name))
        self.sync_from_editor()

    # ── 資料 ──
    def _folder(self) -> str:
        return os.path.dirname(self.editor.manager.json_path or "")

    def _live_skills(self):
        """技能資料：編輯器正開著技能表就用記憶體裡的（含還沒存的修改），否則用資料夾裡的檔。→（dict, 來源缺檔清單）"""
        ed = self.editor
        df = ed.manager.tables.get(ed.table_name)
        if data_mod.page_for(ed.table_name) == "shape" and df is not None and all(c in df.columns for c in SHAPE_COLS):
            pk = ed.pk_key
            return {str(r[pk]): r for r in df.to_dict("records")}, []
        return ({str(r.get("SkillID", "")): r for r in self.data.table("SkillData")},
                self.data.missing_of("SkillData"))

    def reload(self):
        self.data = data_mod.load(self._folder())
        d = self.data
        self.source.setText(f"讀的是已存檔的內容：{d.folder}")
        for key in ("growth", "drop", "forge", "card"):
            self.pages[key].set_data(d)
        skills, missing = self._live_skills()
        self.pages["shape"].set_skills(skills, d.label, missing)

    def show_page(self, key):
        self.current_page = key
        for k, p in self.pages.items():
            p.setVisible(k == key)
        for k, b in self.nav.items():
            b.setChecked(k == key)

    def sync_from_editor(self):
        """技能範圍頁：更新成編輯器裡現在的值；有勾「跟著」就切到編輯器選到的那一招。"""
        page = self.pages["shape"]
        skills, _ = self._live_skills()
        ed = self.editor
        pk = getattr(ed, "current_master_pk", None)
        if page.follow.isChecked() and data_mod.page_for(ed.table_name) == "shape" and pk and str(pk) in skills \
                and str(pk) != page.current:
            page._skills = skills
            page.select(str(pk))
        else:
            page.refresh(skills)

    def showEvent(self, ev):
        super().showEvent(ev)
        self._timer.start()

    def hideEvent(self, ev):
        self._timer.stop()
        super().hideEvent(ev)


def open_charts(editor) -> ChartsWindow:
    """開（或叫回）圖表視窗；每個編輯器一個，非模態，開著也能繼續編輯。"""
    win = getattr(editor, "_hlo_charts", None)
    if win is None:
        win = ChartsWindow(editor)
        editor._hlo_charts = win              # 保住參照，非模態視窗才不會被回收
    else:
        win.reload()
        win.show_page(data_mod.page_for(editor.table_name))
        win.sync_from_editor()
    return win
