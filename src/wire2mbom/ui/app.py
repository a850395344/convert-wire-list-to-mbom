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

    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication

    from .main_window import MainWindow

    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)
    app.setApplicationName("wire2mbom")
    app.setApplicationDisplayName("线表转 MBOM")
    app.setStyle("Fusion")
    win = MainWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
