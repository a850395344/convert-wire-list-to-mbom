# -*- coding: utf-8 -*-
"""动效工具：三处基本动效都在这里，时长/缓动来自 theme.Tokens。

1. 主操作反馈：进度条平滑推进 + 完成后数字滚动 / 状态胶囊变色
2. 状态切换的来路：标签页切换淡入、步骤指示器滑到新位置
3. 首次进入：侧栏与工作区按阅读顺序依次淡入（只播一次）

全部动效受「界面动效」开关控制（设置里关掉后直接到位，内容一样不少）。
"""
from __future__ import annotations

from PySide6.QtCore import QEasingCurve, QPropertyAnimation, QTimer, QVariantAnimation
from PySide6.QtWidgets import QGraphicsOpacityEffect, QLabel, QWidget

from .theme import TOKENS

_enabled = True


def animations_enabled() -> bool:
    return _enabled


def set_animations_enabled(v: bool) -> None:
    global _enabled
    _enabled = bool(v)


def _duration(ms: int) -> int:
    return ms if _enabled else 0


def fade_in(widget: QWidget, duration: int = TOKENS.t_enter, delay: int = 0) -> None:
    """透明度出场（不改变布局）。"""
    if not _enabled or duration <= 0:
        widget.setGraphicsEffect(None)
        widget.show()
        return
    eff = widget.graphicsEffect()
    if not isinstance(eff, QGraphicsOpacityEffect):
        eff = QGraphicsOpacityEffect(widget)
        widget.setGraphicsEffect(eff)
    eff.setOpacity(0.0)

    def start() -> None:
        anim = QPropertyAnimation(eff, b"opacity", widget)
        anim.setDuration(duration)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.finished.connect(lambda: widget.setGraphicsEffect(None))
        widget._fade_anim = anim  # 防 GC
        anim.start()

    widget.show()
    if delay > 0 and _enabled:
        QTimer.singleShot(delay, start)
    else:
        start()


def stagger_fade(widgets: list[QWidget], gap: int = 50) -> None:
    """首次进入：按阅读顺序依次出场（总长 < 600ms）。"""
    for i, w in enumerate(widgets):
        fade_in(w, duration=TOKENS.t_enter, delay=i * gap)


def slide_position(widget: QWidget, start_pos, end_pos, duration: int = TOKENS.t_normal,
                   curve=QEasingCurve.Type.OutCubic) -> None:
    """手动定位的浮层（如 Toast）滑入。"""
    if not _enabled:
        widget.move(end_pos)
        return
    anim = QPropertyAnimation(widget, b"pos", widget)
    anim.setDuration(duration)
    anim.setStartValue(start_pos)
    anim.setEndValue(end_pos)
    anim.setEasingCurve(curve)
    widget._slide_anim = anim
    anim.start()


def count_to(label: QLabel, start: int, end: int, duration: int = TOKENS.t_emphasis + 120,
             suffix: str = "") -> None:
    """数字滚动到新值（完成反馈）。"""
    if not _enabled or duration <= 0 or start == end:
        label.setText("%s%s" % (end, suffix))
        return
    anim = QVariantAnimation(label)
    anim.setDuration(duration)
    anim.setStartValue(int(start))
    anim.setEndValue(int(end))
    anim.setEasingCurve(QEasingCurve.Type.OutCubic)
    anim.valueChanged.connect(lambda v: label.setText("%s%s" % (int(v), suffix)))
    label._count_anim = anim
    anim.start()


def tab_fade(widget: QWidget) -> None:
    """切换页面时让新页面淡入（方向一致的来路）。"""
    if not _enabled:
        return
    eff = QGraphicsOpacityEffect(widget)
    widget.setGraphicsEffect(eff)
    eff.setOpacity(0.0)
    anim = QPropertyAnimation(eff, b"opacity", widget)
    anim.setDuration(TOKENS.t_normal)
    anim.setStartValue(0.0)
    anim.setEndValue(1.0)
    anim.setEasingCurve(QEasingCurve.Type.OutCubic)
    anim.finished.connect(lambda: widget.setGraphicsEffect(None))
    widget._tab_anim = anim
    anim.start()
