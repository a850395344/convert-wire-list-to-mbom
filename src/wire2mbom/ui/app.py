# -*- coding: utf-8 -*-
"""GUI 入口：python run_gui.py 或打包后的 wire2mbom.exe。"""
from __future__ import annotations

import logging
import sys


def main() -> int:
    from ..config import loader
    from ..storage.logging_setup import setup_logging

    loader.ensure_user_config()
    setup_logging(logging.INFO)

    from PySide6.QtCore import QPropertyAnimation, Qt
    from PySide6.QtWidgets import QApplication

    from .main_window import MainWindow
    from .theme import TOKENS, apply_theme

    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)
    app.setApplicationName("wire2mbom")
    app.setApplicationDisplayName("线表转 MBOM")
    app.setStyle("Fusion")
    apply_theme(app, TOKENS)

    win = MainWindow()
    win.setWindowOpacity(0.0)
    win.show()

    # 窗口整体淡入（首次进入的主角出场；动效开关关闭时直接显示）
    from . import animations
    if animations.animations_enabled():
        anim = QPropertyAnimation(win, b"windowOpacity", win)
        anim.setDuration(TOKENS.t_enter)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.start()
        win._window_fade = anim
    else:
        win.setWindowOpacity(1.0)
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
