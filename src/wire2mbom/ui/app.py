# -*- coding: utf-8 -*-
"""GUI 入口：python run_gui.py 或打包后的 wire2mbom.exe。"""
from __future__ import annotations

import logging
import sys


def _splash_text(text: str) -> None:
    """onefile 启动闪屏（PyInstaller --splash）显示进度文字；没有闪屏时静默忽略。"""
    try:
        import pyi_splash  # type: ignore

        pyi_splash.update_text(text)
    except Exception:
        pass


def _splash_close() -> None:
    try:
        import pyi_splash  # type: ignore

        pyi_splash.close()
    except Exception:
        pass


def main() -> int:
    from ..config import loader
    from ..storage.logging_setup import setup_logging

    loader.ensure_user_config()
    setup_logging(logging.INFO)

    from PySide6.QtCore import QPropertyAnimation, QTimer, Qt
    from PySide6.QtGui import QIcon
    from PySide6.QtWidgets import QApplication

    from .theme import TOKENS, apply_theme

    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)
    app.setApplicationName("wire2mbom")
    app.setApplicationDisplayName("线表转 MBOM")
    app.setStyle("Fusion")
    apply_theme(app, TOKENS)
    # 应用图标：任务栏/标题栏统一用软件图标（不是 Python/Qt 默认图标）
    try:
        from ..respath import asset_path

        icon_file = asset_path("app.ico")
        if icon_file:
            app.setWindowIcon(QIcon(str(icon_file)))
    except Exception:
        pass

    _splash_text("正在加载界面…")
    from .main_window import MainWindow  # 延迟导入：让闪屏先出现

    _splash_text("正在初始化工作台…")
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

    # 主窗口出来后再关闪屏，避免“黑屏一下”
    QTimer.singleShot(180, _splash_close)
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
