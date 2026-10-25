# -*- coding: utf-8 -*-
"""界面组件：步骤指示器、Toast、指标块、空状态等（全部走 theme 的设计变量）。"""
from __future__ import annotations

import math

from PySide6.QtCore import (QEasingCurve, QPoint, QPropertyAnimation, QRect, QRectF,
                            Qt, QTimer, QVariantAnimation)
from PySide6.QtGui import (QColor, QFont, QFontMetrics, QPainter, QPainterPath, QPen)
from PySide6.QtWidgets import (QFrame, QGraphicsDropShadowEffect, QGraphicsOpacityEffect,
                               QHBoxLayout, QLabel,
                               QProgressBar, QSizePolicy, QVBoxLayout, QWidget)

from . import animations
from .theme import TOKENS, make_font


# ---------------------------------------------------------------- 步骤指示器
class StepIndicator(QWidget):
    """导入 → 校验 → 预览 → 导出；当前段用滑块过渡，完成段画勾。"""

    STEPS = ["导入线表", "校验转换", "预览审核", "导出 MBOM"]

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedHeight(38)
        self.setMinimumWidth(360)
        self._current = 0
        self._pos = 0.0            # 动画中的位置（可为小数）
        self._anim: QVariantAnimation | None = None

    def set_current(self, index: int, animate: bool = True) -> None:
        index = max(0, min(index, len(self.STEPS) - 1))
        if not animate or not animations.animations_enabled():
            self._pos = float(index)
            self._current = index
            self.update()
            return
        anim = QVariantAnimation(self)
        anim.setDuration(TOKENS.t_emphasis)
        anim.setStartValue(float(self._pos))
        anim.setEndValue(float(index))
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.valueChanged.connect(self._on_move)
        self._anim = anim
        self._current = index
        anim.start()

    def _on_move(self, v) -> None:
        self._pos = float(v)
        self.update()

    def reset(self) -> None:
        self._current, self._pos = 0, 0.0
        self.update()

    def paintEvent(self, _event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        t = TOKENS
        n = len(self.STEPS)
        radius = 9
        cy = self.height() / 2
        fm_small = QFontMetrics(make_font(t.fs_small, QFont.Weight.Medium))
        pad = 8

        # 先算每段“圆 + 文字”的宽度，再均匀分布；最后一段右对齐，避免文字出界
        text_ws = [fm_small.horizontalAdvance(name) for name in self.STEPS]
        pair_w = [radius * 2 + 8 + text_ws[i] for i in range(n)]
        total = sum(pair_w)
        gap = (self.width() - pad * 2 - total) / max(n - 1, 1)
        gap = max(18.0, gap)

        xs = []
        x = pad
        for i in range(n):
            xs.append(x)
            x += pair_w[i] + (gap if i < n - 1 else 0)

        # 连接线：从上一段文字末尾到下一段圆的左缘
        for i in range(n - 1):
            x1 = xs[i] + radius * 2 + 8 + 4
            x2 = xs[i + 1] - 6
            done = self._pos >= i + 0.5
            pen = QPen(QColor(t.success if done else t.border))
            pen.setWidth(2)
            p.setPen(pen)
            p.drawLine(int(x1), int(cy), int(x2), int(cy))

        for i, name in enumerate(self.STEPS):
            cx = xs[i] + radius
            done = self._pos >= i + 0.5
            active = abs(self._pos - i) < 0.5
            if done:
                fill, fg, border = QColor(t.success), QColor("#FFFFFF"), QColor(t.success)
            elif active:
                fill, fg, border = QColor(t.primary), QColor("#FFFFFF"), QColor(t.primary)
            else:
                fill, fg, border = QColor(t.surface_alt), QColor(t.text_tertiary), QColor(t.border)
            p.setBrush(fill)
            p.setPen(QPen(border, 1))
            p.drawEllipse(QRectF(cx - radius, cy - radius, radius * 2, radius * 2))
            p.setPen(QPen(fg))
            p.setFont(make_font(t.fs_micro, QFont.Weight.Bold))
            if done:
                p.drawText(QRectF(cx - radius, cy - radius, radius * 2, radius * 2),
                           Qt.AlignmentFlag.AlignCenter, "✓")
            else:
                p.drawText(QRectF(cx - radius, cy - radius, radius * 2, radius * 2),
                           Qt.AlignmentFlag.AlignCenter, str(i + 1))

            p.setFont(make_font(t.fs_small, QFont.Weight.Medium))
            p.setPen(QPen(QColor(t.text if (done or active) else t.text_tertiary)))
            tx = cx + radius + 8
            p.drawText(QRectF(tx, cy - 10, max(10, self.width() - tx), 20),
                       Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, name)
        p.end()


# ---------------------------------------------------------------- Toast
class Toast(QWidget):
    """轻量提示：右下角滑入，自动消失；同一时间只保留一条。

    结构：外层负责透明度动画，内层 QFrame 负责背景 + 阴影（Qt 一个控件只能挂一个图形效果）。
    """

    _current: "Toast | None" = None

    def __init__(self, host: QWidget, text: str, kind: str = "info", msec: int = 2600):
        super().__init__(host)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self._kind = kind
        self._host = host

        outer = QHBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        frame = QFrame(self)
        frame.setObjectName("ToastSurface")
        frame.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        frame.setStyleSheet(
            "#ToastSurface{background:%s;border:1px solid %s;border-radius:%dpx;}"
            % (TOKENS.surface, TOKENS.border_strong, TOKENS.radius + 2))
        outer.addWidget(frame)

        lay = QHBoxLayout(frame)
        lay.setContentsMargins(14, 10, 18, 10)
        lay.setSpacing(10)
        dot = QLabel(frame)
        color = {"ok": TOKENS.success, "error": TOKENS.danger,
                 "warn": TOKENS.accent, "info": TOKENS.info}.get(kind, TOKENS.info)
        dot.setStyleSheet("background:%s;border-radius:4px;" % color)
        dot.setFixedSize(8, 8)
        lay.addWidget(dot)
        lab = QLabel(text, frame)
        lab.setFont(make_font(TOKENS.fs_small))
        lab.setStyleSheet("color:%s;" % TOKENS.text)
        lay.addWidget(lab)

        shadow = QGraphicsDropShadowEffect(frame)
        shadow.setBlurRadius(30)
        shadow.setOffset(0, 10)
        shadow.setColor(QColor(15, 26, 38, 110))
        frame.setGraphicsEffect(shadow)

        self.adjustSize()
        self._place()
        self.show()
        self.raise_()

        eff = QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(eff)
        eff.setOpacity(0.0)
        self._eff = eff
        self._fade = QPropertyAnimation(eff, b"opacity", self)
        self._fade.setDuration(TOKENS.t_normal)
        self._fade.setStartValue(0.0)
        self._fade.setEndValue(1.0)
        self._fade.start()
        QTimer.singleShot(msec, self._close)

    def _place(self) -> None:
        host = self._host
        margin = TOKENS.s5
        x = max(0, host.width() - self.width() - margin)
        y = max(0, host.height() - self.height() - margin - 34)
        self.move(x, y + 10)

    def _close(self) -> None:
        fade = QPropertyAnimation(self._eff, b"opacity", self)
        fade.setDuration(TOKENS.t_normal)
        fade.setStartValue(1.0)
        fade.setEndValue(0.0)
        fade.finished.connect(self.deleteLater)
        fade.start()
        self._close_anim = fade

    @classmethod
    def show_toast(cls, host: QWidget, text: str, kind: str = "info") -> None:
        if cls._current is not None:
            try:
                cls._current.deleteLater()
            except Exception:
                pass
        cls._current = Toast(host, text, kind)


# ---------------------------------------------------------------- 进度条
class AnimatedProgress(QProgressBar):
    """平滑推进的进度条（值变了不跳变）。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setRange(0, 100)
        self.setTextVisible(False)
        self.setFixedHeight(6)
        self._anim: QVariantAnimation | None = None
        self._value = 0

    def set_target(self, value: int, duration: int = TOKENS.t_normal) -> None:
        value = max(0, min(100, int(value)))
        if not animations.animations_enabled() or duration <= 0:
            self.setValue(value)
            self._value = value
            return
        anim = QVariantAnimation(self)
        anim.setDuration(duration)
        anim.setStartValue(self._value)
        anim.setEndValue(value)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.valueChanged.connect(lambda v: self.setValue(int(v)))
        anim.finished.connect(lambda: setattr(self, "_value", value))
        self._value = value
        self._anim = anim
        anim.start()


# ---------------------------------------------------------------- 指标块
class CountLabel(QLabel):
    """数字滚动的数值标签（完成反馈）。"""

    def __init__(self, text: str = "0", parent=None):
        super().__init__(text, parent)
        self._value = 0

    def set_count(self, value: int, animate: bool = True) -> None:
        start, self._value = self._value, int(value)
        if animate:
            animations.count_to(self, start, int(value))
        else:
            self.setText("%d" % int(value))


class MetricTile(QFrame):
    """深色侧栏里的一个小指标：名称 + 数值。"""

    def __init__(self, name: str, value: str = "--", parent=None):
        super().__init__(parent)
        self.setObjectName("MetricTile")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 8, 10, 8)
        lay.setSpacing(2)
        self.lbl_name = QLabel(name, self)
        self.lbl_name.setObjectName("MetricName")
        self.lbl_value = CountLabel(value, self)
        self.lbl_value.setObjectName("MetricValue")
        lay.addWidget(self.lbl_name)
        lay.addWidget(self.lbl_value)

    def set_value(self, value: int | str, animate: bool = True) -> None:
        if isinstance(value, int) and self.lbl_value.text().lstrip("-").isdigit():
            self.lbl_value.set_count(value, animate)
        else:
            self.lbl_value.setText(str(value))


# ---------------------------------------------------------------- 文本辅助
class ElidedLabel(QLabel):
    """超长路径省略中间，保留文件名的可读入口（悬停看全文）。"""

    def __init__(self, text: str = "", parent=None):
        super().__init__(parent)
        self._full = ""
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.set_full_text(text)

    def set_full_text(self, text: str) -> None:
        self._full = text or ""
        self.setToolTip(self._full)
        self._apply()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._apply()

    def _apply(self) -> None:
        fm = QFontMetrics(self.font())
        self.setText(fm.elidedText(self._full, Qt.TextElideMode.ElideMiddle,
                                   max(20, self.width() - 2)))


class EmptyState(QWidget):
    """空状态：告诉用户下一步做什么，而不是只显示空白表格。"""

    def __init__(self, title: str, hint: str, glyph: str = "⌁", parent=None):
        super().__init__(parent)
        self.setObjectName("EmptyState")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 24, 24, 24)
        lay.setSpacing(8)
        lay.addStretch(1)
        g = QLabel(glyph, self)
        g.setAlignment(Qt.AlignmentFlag.AlignCenter)
        g.setStyleSheet("color:%s;font-size:34px;" % TOKENS.border_strong)
        lay.addWidget(g)
        t = QLabel(title, self)
        t.setObjectName("EmptyTitle")
        t.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(t)
        h = QLabel(hint, self)
        h.setObjectName("EmptyHint")
        h.setAlignment(Qt.AlignmentFlag.AlignCenter)
        h.setWordWrap(True)
        lay.addWidget(h)
        lay.addStretch(1)


def hline(parent=None) -> QFrame:
    f = QFrame(parent)
    f.setFrameShape(QFrame.Shape.HLine)
    f.setStyleSheet("color:%s;" % TOKENS.border)
    f.setFixedHeight(1)
    return f


def vsep(parent=None) -> QFrame:
    f = QFrame(parent)
    f.setFrameShape(QFrame.Shape.VLine)
    f.setStyleSheet("color:%s;" % TOKENS.border)
    return f


def section_label(text: str, parent=None) -> QLabel:
    lab = QLabel(text, parent)
    lab.setObjectName("SideSection")
    return lab
