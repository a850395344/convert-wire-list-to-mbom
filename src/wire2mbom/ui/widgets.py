# -*- coding: utf-8 -*-
"""界面组件：图标、卡片、列表行、步骤条、拖拽区、空状态、Toast。

设计语言（白色协作工作台）：
- 一切信息都放进 12px 圆角白卡片，卡片之间有 12–16px 呼吸；
- 图标统一走内置 SVG（同一线宽、同一圆角），不为每个地方找符号；
- 动效只服务三件事：进出场、状态变化、结果反馈。
"""
from __future__ import annotations

from PySide6.QtCore import (QByteArray, QEasingCurve, QPoint, QPropertyAnimation, QRectF, QSize,
                            Qt, QTimer, QVariantAnimation, Signal)
from PySide6.QtGui import (QColor, QFont, QFontMetrics, QIcon, QLinearGradient, QPainter, QPen, QPixmap)
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (QFrame, QGraphicsDropShadowEffect, QGraphicsOpacityEffect,
                               QHBoxLayout, QLabel, QMenu, QProgressBar, QSizePolicy, QTabBar,
                               QToolButton, QVBoxLayout, QWidget, QPushButton,
)

from . import animations
from .theme import TOKENS, make_font

# ---------------------------------------------------------------- 图标（SVG）
_SVG = {
    "home": '<path d="M3 10.8 12 3l9 7.8"/><path d="M5.5 9.5V21h13V9.5"/>',
    "folder": '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
    "clock": '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>',
    "list": '<path d="M8 6h13M8 12h13M8 18h13"/><path d="M3.5 6h.01M3.5 12h.01M3.5 18h.01"/>',
    "grid": ('<rect x="3.5" y="3.5" width="7" height="7" rx="1.5"/>'
             '<rect x="13.5" y="3.5" width="7" height="7" rx="1.5"/>'
             '<rect x="3.5" y="13.5" width="7" height="7" rx="1.5"/>'
             '<rect x="13.5" y="13.5" width="7" height="7" rx="1.5"/>'),
    "settings": ('<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .34 1.87l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06'
                 'a1.7 1.7 0 0 0-1.87-.34 1.7 1.7 0 0 0-1.03 1.56V21a2 2 0 1 1-4 0v-.09a1.7 1.7 0 0 0-1.1-1.56'
                 'a1.7 1.7 0 0 0-1.87.34l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.7 1.7 0 0 0 .34-1.87'
                 'a1.7 1.7 0 0 0-1.56-1.03H3a2 2 0 1 1 0-4h.09a1.7 1.7 0 0 0 1.56-1.1a1.7 1.7 0 0 0-.34-1.87'
                 'l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.7 1.7 0 0 0 1.87.34H9a1.7 1.7 0 0 0 1-1.56V3a2 2 0 1 1 4 0v.09'
                 'a1.7 1.7 0 0 0 1.03 1.56a1.7 1.7 0 0 0 1.87-.34l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06'
                 'a1.7 1.7 0 0 0-.34 1.87V9a1.7 1.7 0 0 0 1.56 1H21a2 2 0 1 1 0 4h-.09a1.7 1.7 0 0 0-1.51 1z"/>'),
    "help": '<circle cx="12" cy="12" r="8.5"/><path d="M9.6 9.2a2.5 2.5 0 1 1 3.4 2.4c-.7.3-1 .9-1 1.6v.3"/><path d="M12 17h.01"/>',
    "download": '<path d="M12 3v11"/><path d="m7.5 10 4.5 4.5L16.5 10"/><path d="M4 17.5V19a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-1.5"/>',
    "file": ('<path d="M13.5 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8.5z"/>'
             '<path d="M13.5 3v5.5H19"/>'),
    "sheet": ('<rect x="3.5" y="4" width="17" height="16" rx="2"/>'
              '<path d="M3.5 9.5h17M9.5 9.5V20M15 9.5V20"/>'),
    "upload": ('<path d="M12 16V4"/><path d="m7.5 8.5 4.5-4.5 4.5 4.5"/>'
               '<path d="M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/>'),
    "refresh": ('<path d="M20 11a8 8 0 0 0-13.7-5.3L3 9"/><path d="M3 4v5h5"/>'
                '<path d="M4 13a8 8 0 0 0 13.7 5.3L21 15"/><path d="M21 20v-5h-5"/>'),
    "check": '<path d="m5 12.5 4.5 4.5L19 7"/>',
    "alert": '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V13"/><path d="M12 16.5h.01"/>',
    "info": '<circle cx="12" cy="12" r="8.5"/><path d="M12 11v5.5"/><path d="M12 7.5h.01"/>',
    "chevron": '<path d="m9 5 7 7-7 7"/>',
    "close": '<path d="M6 6l12 12M18 6 6 18"/>',
    "external": '<path d="M14 4h6v6"/><path d="M20 4 10.5 13.5"/><path d="M18 14v5a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h5"/>',
    "doc": '<path d="M7 3h7l5 5v13a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z"/><path d="M14 3v5h5M9 13h6M9 17h6"/>',
    "pin": ('<path d="M12 21s7-6.3 7-11a7 7 0 1 0-14 0c0 4.7 7 11 7 11z"/>'
            '<circle cx="12" cy="10" r="2.5"/>'),
}


def svg_icon(name: str, color: str = TOKENS.text_secondary, size: int = 20) -> QIcon:
    body = _SVG.get(name, _SVG["info"])
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" '
           'fill="none" stroke="%s" stroke-width="1.7" stroke-linecap="round" '
           'stroke-linejoin="round">%s</svg>') % (color, body)
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    dpr = 2
    pm = QPixmap(size * dpr, size * dpr)
    pm.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pm)
    renderer.render(painter)
    painter.end()
    pm.setDevicePixelRatio(dpr)
    return QIcon(pm)


def icon_label(name: str, color: str = TOKENS.text_secondary, size: int = 20,
               parent=None) -> QLabel:
    lab = QLabel(parent)
    lab.setPixmap(svg_icon(name, color, size).pixmap(size, size))
    lab.setFixedSize(size, size)
    lab.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
    return lab


# ---------------------------------------------------------------- 卡片
class Card(QFrame):
    """白卡片：1px 浅描边 + 柔和环境阴影；hoverable 只改边框。"""

    def __init__(self, parent=None, hoverable: bool = False,
                 margins: tuple[int, int, int, int] = (16, 14, 16, 14), spacing: int = 10):
        super().__init__(parent)
        self.setObjectName("Card")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self._hoverable = hoverable
        # 柔和环境阴影：只做一层，避免多层阴影和动画造成绘制问题
        self._shadow = QGraphicsDropShadowEffect(self)
        self._shadow.setBlurRadius(28)
        self._shadow.setOffset(0, 8)
        self._shadow.setColor(QColor(15, 23, 42, 24))
        # 复杂子控件（自绘骨架/表格）在 QGraphicsEffect 下容易触发 QPainter 冲突；
        # 用 1px 边框 + 内层留白保持层次，不再给整卡片挂 effect。
        self._base_pos = self.pos()
        self._lift_anim: QPropertyAnimation | None = None

        self.vbox = QVBoxLayout(self)
        self.vbox.setContentsMargins(*margins)
        self.vbox.setSpacing(spacing)

    def _lift_to(self, dy: int) -> None:
        if not self._hoverable:
            return
        if not animations.animations_enabled():
            self.move(self._base_pos + QPoint(0, dy))
            return
        anim = QPropertyAnimation(self, b"pos", self)
        anim.setDuration(TOKENS.t_fast)
        anim.setStartValue(self.pos())
        anim.setEndValue(self._base_pos + QPoint(0, dy))
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._lift_anim = anim
        anim.start()

    def enterEvent(self, event) -> None:
        self._base_pos = self.pos()
        self._lift_to(-1)
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._lift_to(0)
        super().leaveEvent(event)


class TemplatePicker(QWidget):
    """模板选择：自绘按钮 + 浅色 QMenu，彻底避开原生 QComboBox 的黑色焦点框。"""

    changed = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self.btn = QPushButton(self)
        self.btn.setObjectName("TemplateButton")
        self.btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn.setMinimumHeight(34)
        self.btn.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn.clicked.connect(self._show_menu)
        lay.addWidget(self.btn)
        self.menu = QMenu(self)
        self.menu.setObjectName("TemplateMenu")
        self._items: list[tuple[str, object, str]] = []
        self._current = -1

    def clear(self) -> None:
        self._items.clear()
        self._current = -1
        self.btn.setText("")
        self.btn.setToolTip("")

    def addItem(self, text: str, data=None) -> None:  # noqa: N802 - Qt 兼容 API
        self._items.append((str(text), data, ""))
        if self._current < 0:
            self._current = 0
            self._refresh()

    def setItemData(self, index: int, value, role=None) -> None:  # noqa: N802
        if 0 <= index < len(self._items):
            text, data, tip = self._items[index]
            self._items[index] = (text, data, str(value))

    def itemData(self, index: int, role=None):  # noqa: N802
        if 0 <= index < len(self._items):
            return self._items[index][2] or self._items[index][0]
        return None

    def currentIndex(self) -> int:  # noqa: N802
        return self._current

    def currentText(self) -> str:  # noqa: N802
        return self._items[self._current][0] if 0 <= self._current < len(self._items) else ""

    def currentData(self):  # noqa: N802
        return self._items[self._current][1] if 0 <= self._current < len(self._items) else None

    def count(self) -> int:
        return len(self._items)

    def setEnabled(self, enabled: bool) -> None:  # noqa: N802
        super().setEnabled(enabled)
        self.btn.setEnabled(enabled)

    def _refresh(self) -> None:
        label = self.currentText()
        self.btn.setText(label + ("    ▾" if label else ""))
        self.btn.setToolTip(self._items[self._current][2] if 0 <= self._current < len(self._items) else "")

    def _show_menu(self) -> None:
        self.menu.clear()
        for i, (text, _data, tip) in enumerate(self._items):
            action = self.menu.addAction(text)
            action.setToolTip(tip)
            action.triggered.connect(lambda _checked=False, idx=i: self._choose(idx))
        self.menu.setMinimumWidth(max(220, self.btn.width()))
        self.menu.exec(self.btn.mapToGlobal(QPoint(0, self.btn.height() + 4)))

    def _choose(self, index: int) -> None:
        self._current = index
        self._refresh()
        self.changed.emit(self.currentText())


class SoftButton(QPushButton):
    """主按钮的轻悬浮：hover 加一层柔和阴影，按下由 QSS 负责色彩反馈。"""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._shadow = QGraphicsDropShadowEffect(self)
        self._shadow.setBlurRadius(16)
        self._shadow.setOffset(0, 4)
        self._shadow.setColor(QColor(15, 23, 42, 28))
        # 按钮不再挂 QGraphicsEffect；复杂自绘/窗口效果下容易引发 QPainter 冲突。
        self._hover: QVariantAnimation | None = None
        self._base_pos = self.pos()
        self._lift_anim: QPropertyAnimation | None = None

    def _lift_to(self, dy: int) -> None:
        if not animations.animations_enabled():
            self.move(self._base_pos + QPoint(0, dy))
            return
        anim = QPropertyAnimation(self, b"pos", self)
        anim.setDuration(TOKENS.t_fast)
        anim.setStartValue(self.pos())
        anim.setEndValue(self._base_pos + QPoint(0, dy))
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._lift_anim = anim
        anim.start()

    def _shadow_to(self, blur: int, dy: int, alpha: int) -> None:
        if not animations.animations_enabled():
            self._shadow.setBlurRadius(blur)
            self._shadow.setOffset(0, dy)
            self._shadow.setColor(QColor(15, 23, 42, alpha))
            return
        anim = QVariantAnimation(self)
        anim.setDuration(TOKENS.t_fast)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        b0, d0 = self._shadow.blurRadius(), self._shadow.offset().y()
        a0 = self._shadow.color().alpha()

        def step(k: float) -> None:
            self._shadow.setBlurRadius(b0 + (blur - b0) * k)
            self._shadow.setOffset(0, d0 + (dy - d0) * k)
            self._shadow.setColor(QColor(15, 23, 42, int(a0 + (alpha - a0) * k)))

        anim.valueChanged.connect(step)
        self._hover = anim
        anim.start()

    def enterEvent(self, event) -> None:
        self._base_pos = self.pos()
        self._lift_to(-1)
        self._shadow_to(30, 7, 55)
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._lift_to(0)
        self._shadow_to(16, 4, 34)
        super().leaveEvent(event)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._lift_to(1)
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._lift_to(-1 if self.underMouse() else 0)
        super().mouseReleaseEvent(event)


class CardTitle(QWidget):
    """卡片标题行：左标题（可选小徽标），右侧一个操作位。"""

    def __init__(self, title: str, parent=None, trailing: QWidget | None = None):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        self.label = QLabel(title, self)
        self.label.setObjectName("CardTitle")
        lay.addWidget(self.label)
        self.badge = QLabel("", self)
        self.badge.setObjectName("Badge")
        self.badge.hide()
        lay.addWidget(self.badge)
        lay.addStretch(1)
        if trailing is not None:
            lay.addWidget(trailing)


# ---------------------------------------------------------------- 图标栏按钮
class RailButton(QToolButton):
    def __init__(self, icon_name: str, tooltip: str, parent=None, checkable: bool = False):
        super().__init__(parent)
        self._icon_name = icon_name
        self.setObjectName("RailBtn")
        self.setFixedSize(40, 40)
        self.setIconSize(QSize(21, 21))
        self.setCheckable(checkable)
        self.setToolTip(tooltip)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._refresh()
        if checkable:
            self.toggled.connect(self._refresh)

    def _refresh(self) -> None:
        active = self.isChecked()
        color = TOKENS.primary if active else TOKENS.text_secondary
        self.setIcon(svg_icon(self._icon_name, color, 21))


class Avatar(QLabel):
    def __init__(self, text: str = "W", parent=None, size: int = 32):
        super().__init__(text, parent)
        self.setObjectName("Avatar")
        self.setFixedSize(size, size)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setFont(make_font(13, QFont.Weight.Bold))


# ---------------------------------------------------------------- 指标
class CountLabel(QLabel):
    """数字滚动的数值标签。"""

    def __init__(self, text: str = "0", parent=None):
        super().__init__(text, parent)
        self._value = 0

    def set_count(self, value: int, animate: bool = True) -> None:
        start, self._value = self._value, int(value)
        if animate:
            animations.count_to(self, start, int(value))
        else:
            self.setText("%d" % int(value))


class StatTile(QFrame):
    """右栏指标块：灰色小标题 + 大数字。"""

    def __init__(self, name: str, value: str = "--", parent=None, suffix: str = ""):
        super().__init__(parent)
        self.setObjectName("StatTile")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(2)
        self.lbl_name = QLabel(name, self)
        self.lbl_name.setObjectName("StatName")
        self.lbl_value = CountLabel(value, self)
        self.lbl_value.setObjectName("StatValue")
        self._suffix = suffix
        lay.addWidget(self.lbl_name)
        lay.addWidget(self.lbl_value)

    def set_value(self, value: int | str, animate: bool = True) -> None:
        if isinstance(value, int):
            self.lbl_value.set_count(value, animate)
            if self._suffix:
                self.lbl_value.setText("%d%s" % (value, self._suffix))
        else:
            self.lbl_value.setText(str(value))

    def set_kind(self, kind: str) -> None:
        self.lbl_value.setProperty("kind", kind)
        self.lbl_value.style().unpolish(self.lbl_value)
        self.lbl_value.style().polish(self.lbl_value)


# ---------------------------------------------------------------- 列表行
class ListRow(QFrame):
    """可点击的列表行：图标/圆点 + 标题 + 副标题 + 右侧附加信息。"""

    clicked = Signal()

    def __init__(self, icon: str = "", title: str = "", subtitle: str = "",
                 trailing: str = "", parent=None, color: str = TOKENS.text_secondary):
        super().__init__(parent)
        self.setObjectName("ListRow")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 7, 10, 7)
        lay.setSpacing(10)
        if icon:
            lay.addWidget(icon_label(icon, color, 18, self))
        text_box = QVBoxLayout()
        text_box.setContentsMargins(0, 0, 0, 0)
        text_box.setSpacing(1)
        self.lbl_title = QLabel(title, self)
        self.lbl_title.setFont(make_font(TOKENS.fs_body, QFont.Weight.Medium))
        text_box.addWidget(self.lbl_title)
        self.lbl_sub = QLabel(subtitle, self)
        self.lbl_sub.setStyleSheet("color:%s;font-size:%dpx;" % (TOKENS.text_tertiary,
                                                                 TOKENS.fs_micro))
        self.lbl_sub.setVisible(bool(subtitle))
        text_box.addWidget(self.lbl_sub)
        lay.addLayout(text_box, 1)
        self.lbl_trailing = QLabel(trailing, self)
        self.lbl_trailing.setStyleSheet("color:%s;font-size:%dpx;" % (TOKENS.text_tertiary,
                                                                      TOKENS.fs_micro))
        lay.addWidget(self.lbl_trailing)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mouseReleaseEvent(event)

    def set_selected(self, on: bool) -> None:
        self.setProperty("selected", "true" if on else "false")
        self.style().unpolish(self)
        self.style().polish(self)


# ---------------------------------------------------------------- 步骤条
class StepTrail(QWidget):
    """导入 → 校验 → 预览 → 导出：细线 + 小圆点；窄宽度自动切紧凑模式，绝不压字。"""

    STEPS = ["导入线表", "校验转换", "预览审核", "导出 MBOM"]

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedHeight(32)
        self.setMinimumWidth(0)
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self._current = 0
        self._pos = 0.0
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

    def _dot_rows(self, compact: bool):
        t = TOKENS
        n = len(self.STEPS)
        fm = QFontMetrics(make_font(t.fs_micro, QFont.Weight.Medium))
        radius = 6 if compact else 7
        pad = 2
        text_ws = [fm.horizontalAdvance(s) for s in self.STEPS]
        pair_w = [radius * 2 + 7 + text_ws[i] for i in range(n)]
        total = sum(pair_w)
        need = total + 20 * (n - 1)
        x = pad
        xs = []
        cy = self.height() / 2
        if compact:
            step = (self.width() - pad * 2 - radius * 2) / max(n - 1, 1)
            for i in range(n):
                xs.append(pad + i * step)
        else:
            gap = max(20.0, (self.width() - pad * 2 - total) / max(n - 1, 1))
            for i in range(n):
                xs.append(x)
                x += pair_w[i] + (gap if i < n - 1 else 0)
        return xs, radius, cy, text_ws, pair_w

    def paintEvent(self, _event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        t = TOKENS
        n = len(self.STEPS)
        fm = QFontMetrics(make_font(t.fs_micro, QFont.Weight.Medium))
        text_ws = [fm.horizontalAdvance(s) for s in self.STEPS]
        need = sum(2 * 7 + 7 + text_ws[i] for i in range(n)) + 20 * (n - 1)
        compact = self.width() < need
        xs, radius, cy, text_ws, pair_w = self._dot_rows(compact)

        for i in range(n - 1):
            if compact:
                x1 = xs[i] + radius + 4
                x2 = xs[i + 1] - radius - 4
            else:
                x1 = xs[i] + radius * 2 + 7 + text_ws[i] + 4
                x2 = xs[i + 1] - 5
            done = self._pos >= i + 0.5
            pen = QPen(QColor(t.primary if done else t.border))
            pen.setWidthF(1.4)
            p.setPen(pen)
            p.drawLine(int(x1), int(cy), int(x2), int(cy))

        for i, name in enumerate(self.STEPS):
            cx = xs[i] + radius
            done = self._pos >= i + 0.5
            active = abs(self._pos - i) < 0.5
            if done:
                p.setBrush(QColor(t.primary))
                p.setPen(QPen(QColor(t.primary), 1))
            elif active:
                p.setBrush(QColor(t.surface))
                p.setPen(QPen(QColor(t.accent), 2))
            else:
                p.setBrush(QColor(t.surface))
                p.setPen(QPen(QColor(t.border_strong), 1.2))
            p.drawEllipse(QRectF(cx - radius, cy - radius, radius * 2, radius * 2))
            if done:
                p.setPen(QPen(QColor("#FFFFFF"), 1.4))
                p.setFont(make_font(9, QFont.Weight.Bold))
                p.drawText(QRectF(cx - radius, cy - radius, radius * 2, radius * 2),
                           Qt.AlignmentFlag.AlignCenter, "✓")
            if not compact:
                p.setFont(make_font(t.fs_micro, QFont.Weight.Medium))
                p.setPen(QPen(QColor(t.text if (done or active) else t.text_tertiary)))
                tx = cx + radius + 7
                p.drawText(QRectF(tx, cy - 9, max(10, text_ws[i] + 2), 18),
                           Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, name)
        p.end()


# ---------------------------------------------------------------- 拖拽区
class DropZone(QFrame):
    clicked = Signal()
    fileDropped = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setMinimumHeight(196)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAcceptDrops(True)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 20, 24, 20)
        lay.setSpacing(8)
        self.lbl_eyebrow = QLabel("01  /  IMPORT", self)
        self.lbl_eyebrow.setObjectName("Eyebrow")
        self.lbl_eyebrow.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(self.lbl_eyebrow)
        lay.addStretch(1)
        self._icon = icon_label("upload", TOKENS.primary, 26, self)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(self._icon)
        row.addStretch(1)
        lay.addLayout(row)
        self.lbl_title = QLabel("把回路表拖到这里，或点击选择文件", self)
        self.lbl_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_title.setFont(make_font(TOKENS.fs_subtitle, QFont.Weight.Medium))
        lay.addWidget(self.lbl_title)
        self.lbl_hint = QLabel("支持 .xls / .xlsx / .xlsm", self)
        self.lbl_hint.setObjectName("CardHint")
        self.lbl_hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(self.lbl_hint)
        # 明确的“选择线表文件”按钮：不依赖点击区域命中，必有一处可点
        self.btn_pick = SoftButton("选择线表文件", self)
        self.btn_pick.setObjectName("Primary")
        self.btn_pick.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_pick.setMinimumHeight(36)
        self.btn_pick.setMinimumWidth(168)
        self.btn_pick.clicked.connect(self.clicked.emit)
        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        btn_row.addWidget(self.btn_pick)
        btn_row.addStretch(1)
        lay.addLayout(btn_row)
        lay.addStretch(1)
        # 子控件不接收鼠标事件，点击统一落到 DropZone
        for w in (self._icon, self.lbl_title, self.lbl_hint, self.lbl_eyebrow):
            w.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        # 制图角标：四个 L 形短线，给导入区一点“图纸/工作台”的仪式感
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        pen = QPen(QColor(TOKENS.accent))
        pen.setWidthF(1.2)
        p.setPen(pen)
        r = self.rect().adjusted(10, 10, -10, -10)
        ln = 11
        for x, y, dx, dy in (
            (r.left(), r.top(), 1, 1),
            (r.right(), r.top(), -1, 1),
            (r.left(), r.bottom(), 1, -1),
            (r.right(), r.bottom(), -1, -1),
        ):
            p.drawLine(x, y, x + dx * ln, y)
            p.drawLine(x, y, x, y + dy * ln)
        p.end()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(event)

    # ---- 拖拽：落在中间区域也能导入（之前只有主窗口接收）
    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.set_drag(True)

    def dragMoveEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dragLeaveEvent(self, event) -> None:
        self.set_drag(False)

    def dropEvent(self, event) -> None:
        self.set_drag(False)
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith((".xls", ".xlsx", ".xlsm")):
                self.fileDropped.emit(path)
                event.acceptProposedAction()
                return

    def set_drag(self, on: bool) -> None:
        self.setProperty("drag", "true" if on else "false")
        self.style().unpolish(self)
        self.style().polish(self)


# ---------------------------------------------------------------- ToggleSwitch
class ToggleSwitch(QWidget):
    """36×20 圆角开关：开=绿轨道+白滑块，关=灰轨道，滑块 160ms 滑动。"""

    toggled = Signal(bool)

    def __init__(self, parent=None, checked: bool = False):
        super().__init__(parent)
        self.setFixedSize(38, 22)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._checked = bool(checked)
        self._offset = 1.0 if checked else 0.0

    def isChecked(self) -> bool:
        return self._checked

    def setChecked(self, value: bool) -> None:
        self._checked = bool(value)
        end = 1.0 if self._checked else 0.0
        anim = QVariantAnimation(self)
        anim.setDuration(TOKENS.t_fast)
        anim.setStartValue(self._offset)
        anim.setEndValue(end)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.valueChanged.connect(lambda v: (setattr(self, "_offset", float(v)), self.update()))
        anim.start()
        self._anim = anim

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.setChecked(not self._checked)
            self.toggled.emit(self._checked)
        super().mousePressEvent(event)

    def paintEvent(self, _event) -> None:
        from PySide6.QtGui import QColor, QPainter
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setPen(Qt.PenStyle.NoPen)
        track = QColor(TOKENS.primary) if self._checked else QColor("#D3D8E0")
        p.setBrush(track)
        p.drawRoundedRect(1, 3, 36, 16, 8, 8)
        x = 4 + self._offset * 18
        p.setBrush(QColor("#FFFFFF"))
        p.drawEllipse(x, 4, 14, 14)
        p.end()


# ---------------------------------------------------------------- Toast
class Toast(QWidget):
    """轻量提示：右下角滑入，自动消失；同一时间只保留一条。"""

    _current: "Toast | None" = None

    def __init__(self, host: QWidget, text: str, kind: str = "info", msec: int = 2200):
        super().__init__(host)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self._host = host
        outer = QHBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)

        frame = QFrame(self)
        frame.setObjectName("ToastSurface")
        frame.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        frame.setStyleSheet(
            "#ToastSurface{background:%s;border:1px solid %s;border-radius:%dpx;}"
            % (TOKENS.surface, TOKENS.border, TOKENS.radius_sm))
        outer.addWidget(frame)

        lay = QHBoxLayout(frame)
        lay.setContentsMargins(14, 10, 18, 10)
        lay.setSpacing(10)
        color = {"ok": TOKENS.success, "error": TOKENS.danger,
                 "warn": TOKENS.accent, "info": TOKENS.info}.get(kind, TOKENS.info)
        if kind in ("ok", "error", "warn", "info"):
            lay.addWidget(icon_label("check" if kind == "ok" else
                                     "alert" if kind in ("error", "warn") else "info", color, 16))
        lab = QLabel(text, frame)
        lab.setFont(make_font(TOKENS.fs_small))
        lab.setStyleSheet("color:%s;" % TOKENS.text)
        lay.addWidget(lab)

        shadow = QGraphicsDropShadowEffect(frame)
        shadow.setBlurRadius(26)
        shadow.setOffset(0, 8)
        shadow.setColor(QColor(31, 35, 41, 46))
        frame.setGraphicsEffect(shadow)

        self.adjustSize()
        self._place()
        end_pos = self.pos()
        self.move(end_pos.x() + 24, end_pos.y())
        self.show()
        self.raise_()
        eff = QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(eff)
        eff.setOpacity(0.0)
        self._eff = eff
        fade = QPropertyAnimation(eff, b"opacity", self)
        fade.setDuration(TOKENS.t_normal)
        fade.setStartValue(0.0)
        fade.setEndValue(1.0)
        fade.start()
        slide = QPropertyAnimation(self, b"pos", self)
        slide.setDuration(TOKENS.t_normal)
        slide.setStartValue(self.pos())
        slide.setEndValue(end_pos)
        slide.setEasingCurve(QEasingCurve.Type.OutCubic)
        slide.start()
        self._slide = slide
        QTimer.singleShot(msec, self._close)

    def _place(self) -> None:
        host = self._host
        margin = TOKENS.s5
        offset = getattr(host, "toast_right_offset", 0)
        x = max(0, host.width() - self.width() - margin - offset)
        y = 86  # 顶栏下方，避免覆盖表格数据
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
    def dismiss(cls) -> None:
        if cls._current is not None:
            try:
                cls._current.deleteLater()
            except Exception:
                pass
            cls._current = None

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


# ---------------------------------------------------------------- 文本 / 杂项
class ElidedLabel(QLabel):
    def __init__(self, text: str = "", parent=None):
        super().__init__(parent)
        self._full = ""
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.set_full_text(text)

    def setText(self, text: str) -> None:  # noqa: N802 - Qt API
        # 让已有 setText 调用也走省略号逻辑，而不是绕开 _full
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
        QLabel.setText(self, fm.elidedText(self._full, Qt.TextElideMode.ElideMiddle,
                                           max(20, self.width() - 2)))


class Spinner(QWidget):
    """细环形加载：只转，不跳；所有状态由外部 progress 决定。"""

    def __init__(self, parent=None, size: int = 44):
        super().__init__(parent)
        self._angle = 0
        self.setFixedSize(size, size)
        self._timer = QTimer(self)
        self._timer.setInterval(32)
        self._timer.timeout.connect(self._tick)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if animations.animations_enabled():
            self._timer.start()

    def hideEvent(self, event) -> None:
        self._timer.stop()
        super().hideEvent(event)

    def _tick(self) -> None:
        self._angle = (self._angle + 9) % 360
        self.update()

    def paintEvent(self, _event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        r = self.rect().adjusted(5, 5, -5, -5)
        pen = QPen(QColor("#E2E8F0"), 3)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        p.setPen(pen)
        p.drawEllipse(r)
        pen = QPen(QColor(TOKENS.accent), 3)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        p.setPen(pen)
        p.drawArc(r, -self._angle * 16, -100 * 16)
        p.end()


class SkeletonBar(QWidget):
    def __init__(self, width_ratio: float = 1.0, parent=None):
        super().__init__(parent)
        self._ratio = width_ratio
        self._phase = 0.0
        self.setMinimumHeight(9)
        self.setMaximumHeight(9)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

    def set_phase(self, v: float) -> None:
        self._phase = v
        self.update()

    def paintEvent(self, _event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        w = max(20, int(self.width() * self._ratio))
        r = QRectF(0, 0, w, 9)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#EDF2F7"))
        p.drawRoundedRect(r, 4, 4)
        # 一条非常淡的高光带，缓慢扫过；不做多层动画
        band = max(18, w // 4)
        x = -band + int((w + band * 2) * self._phase)
        p.setBrush(QColor(255, 255, 255, 120))
        p.drawRoundedRect(QRectF(max(0, x), 0, band, 9), 4, 4)
        p.end()


class TableSkeleton(QWidget):
    """43 列 MBOM 表格骨架：表头 + 数据行 + 缓慢扫光。"""

    def __init__(self, parent=None, rows: int = 10):
        super().__init__(parent)
        self.rows = rows
        self._phase = 0.0
        self.setMinimumHeight(168)
        self.setMaximumHeight(190)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._timer = QTimer(self)
        self._timer.setInterval(40)
        self._timer.timeout.connect(self._tick)

    def _tick(self) -> None:
        self._phase = (self._phase + 0.012) % 1.0
        self.update()

    def showEvent(self, event) -> None:
        if animations.animations_enabled():
            self._timer.start()
        super().showEvent(event)

    def hideEvent(self, event) -> None:
        self._timer.stop()
        super().hideEvent(event)

    def paintEvent(self, _event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        t = TOKENS
        w, h = self.width(), self.height()
        header_h = 28
        row_h = max(12, (h - header_h) // max(1, self.rows))
        cols = 43
        col_w = max(22, int((w - 24) / 18))
        x0 = 12
        p.fillRect(self.rect(), QColor(t.surface))
        p.fillRect(QRectF(0, 0, w, header_h), QColor(t.surface_alt))
        p.setPen(QPen(QColor(t.border), 1))
        for c in range(cols):
            x = x0 + c * col_w
            if x > w:
                break
            p.drawLine(int(x), 0, int(x), h)
            p.setBrush(QColor(t.border))
            p.setPen(Qt.PenStyle.NoPen)
            p.drawRoundedRect(QRectF(x + 7, 9, max(12, col_w - 14), 6), 3, 3)
            p.setPen(QPen(QColor(t.border), 1))
        for r in range(self.rows + 1):
            y = header_h + r * row_h
            p.drawLine(0, y, w, y)
        for r in range(self.rows):
            y = header_h + r * row_h
            for c in range(cols):
                x = x0 + c * col_w
                if x > w:
                    break
                p.setBrush(QColor("#EEF2F7"))
                p.setPen(Qt.PenStyle.NoPen)
                bw = max(10, int((col_w - 14) * (0.55 + ((r * 7 + c * 3) % 5) * 0.09)))
                p.drawRoundedRect(QRectF(x + 7, y + row_h / 2 - 3, bw, 6), 3, 3)
        # 一道很淡的扫光
        band = max(80, w // 4)
        x = -band + int((w + band * 2) * self._phase)
        grad = QLinearGradient(x, 0, x + band, 0)
        grad.setColorAt(0.0, QColor(255, 255, 255, 0))
        grad.setColorAt(0.5, QColor(255, 255, 255, 125))
        grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        p.setBrush(grad)
        p.setPen(Qt.PenStyle.NoPen)
        p.drawRect(QRectF(max(0, x), 0, band, h))


class LoadingState(QWidget):
    """转换中：环形进度 + 百分比 + 骨架屏。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("EmptyState")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 24, 24, 24)
        lay.setSpacing(10)
        lay.addStretch(1)
        self.spinner = Spinner(self)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(self.spinner)
        row.addStretch(1)
        lay.addLayout(row)
        t = QLabel("正在生成 MBOM", self)
        t.setObjectName("EmptyTitle")
        t.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(t)
        hint = QLabel("读取线表 · 分组 · 生成看板号", self)
        hint.setObjectName("EmptyHint")
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(hint)
        self.lbl_pct = QLabel("0%", self)
        self.lbl_pct.setObjectName("StatValue")
        self.lbl_pct.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(self.lbl_pct)
        self.skeleton = TableSkeleton(self, rows=9)
        sk_row = QHBoxLayout()
        sk_row.setContentsMargins(36, 0, 36, 0)
        sk_row.addWidget(self.skeleton, 1)
        lay.addLayout(sk_row)
        self.lbl_log = QLabel("> 正在读取线表…", self)
        self.lbl_log.setObjectName("LoadLog")
        lay.addWidget(self.lbl_log, 0, Qt.AlignmentFlag.AlignHCenter)
        lay.addStretch(1)
        self._phase = 0.0
        self._pct = 0
        self._pct_anim: QVariantAnimation | None = None
        self._timer = QTimer(self)
        self._timer.setInterval(40)
        self._timer.timeout.connect(self._tick)

    def set_progress(self, pct: int) -> None:
        target = max(0, min(100, int(pct)))
        if hasattr(self, "lbl_log"):
            if target < 20:
                self.lbl_log.setText("> 正在读取线表…")
            elif target < 55:
                self.lbl_log.setText("> 正在按压接点 + 绞合线分组…")
            elif target < 85:
                self.lbl_log.setText("> 正在生成看板号…")
            else:
                self.lbl_log.setText("> 正在写入 MBOM 预览…")
        if not animations.animations_enabled():
            self._pct = target
            self.lbl_pct.setText("%d%%" % target)
            return
        start = self._pct
        anim = QVariantAnimation(self)
        anim.setDuration(TOKENS.t_normal)
        anim.setStartValue(float(start))
        anim.setEndValue(float(target))
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        def step(v) -> None:
            self._pct = int(v)
            self.lbl_pct.setText("%d%%" % self._pct)

        anim.valueChanged.connect(step)
        self._pct_anim = anim
        anim.start()

    def _tick(self) -> None:
        self._phase = (self._phase + 0.012) % 1.0

    def hideEvent(self, event) -> None:
        self._timer.stop()
        super().hideEvent(event)

    def showEvent(self, event) -> None:
        if animations.animations_enabled():
            self._timer.start()
        super().showEvent(event)


class SlidingTabBar(QTabBar):
    """Tab 下划线滑动，不靠 CSS 假边框。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setDrawBase(False)
        self.setExpanding(False)
        self._x = 0.0
        self._w = 0.0
        self._anim: QVariantAnimation | None = None
        self.currentChanged.connect(self._on_current)

    def _target(self):
        r = self.tabRect(self.currentIndex())
        if not r.isValid():
            return 0.0, 0.0
        return float(r.x() + 8), float(max(18, r.width() - 16))

    def _on_current(self, _index: int) -> None:
        tx, tw = self._target()
        if not animations.animations_enabled():
            self._x, self._w = tx, tw
            self.update()
            return
        anim = QVariantAnimation(self)
        anim.setDuration(TOKENS.t_normal)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        x0, w0 = self._x, self._w

        def step(k: float) -> None:
            self._x = x0 + (tx - x0) * k
            self._w = w0 + (tw - w0) * k
            self.update()

        anim.valueChanged.connect(step)
        self._anim = anim
        anim.start()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._x, self._w = self._target()

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if self._w <= 0:
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(TOKENS.accent))
        p.drawRoundedRect(QRectF(self._x, self.height() - 3, self._w, 2), 1, 1)
        p.end()


class EmptyState(QWidget):
    """空状态：图标圆底 + 一句标题 + 一句下一步。"""

    def __init__(self, title: str, hint: str, glyph: str = "", parent=None,
                 icon: str = "sheet"):
        super().__init__(parent)
        self.setObjectName("EmptyState")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 24, 24, 24)
        lay.setSpacing(10)
        lay.addStretch(1)
        chip = QFrame(self)
        chip.setFixedSize(56, 56)
        chip.setStyleSheet("background:%s;border-radius:28px;" % TOKENS.surface_alt)
        chip_lay = QHBoxLayout(chip)
        chip_lay.setContentsMargins(0, 0, 0, 0)
        chip_lay.addStretch(1)
        chip_lay.addWidget(icon_label(icon, TOKENS.text_tertiary, 24, chip))
        chip_lay.addStretch(1)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(chip)
        row.addStretch(1)
        lay.addLayout(row)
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
    f.setStyleSheet("color:%s;border:none;border-top:1px solid %s;" % (TOKENS.border, TOKENS.border))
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


def pill(text: str, kind: str = "") -> QLabel:
    lab = QLabel(text)
    lab.setObjectName("StatusPill")
    lab.setProperty("kind", kind)
    return lab
