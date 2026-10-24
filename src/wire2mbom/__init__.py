# -*- coding: utf-8 -*-
"""线表转 MBOM —— 核心包。

架构约定：
    core/     纯业务逻辑（不 import PySide6，可 pytest 单独测）
    storage/  SQLite / 日志
    ui/       PySide6 界面（只调用 core/storage）
    updater/  Gitee 在线更新（独立 Updater.exe 入口）
"""
from .version import APP_NAME, APP_TITLE, __version__

__all__ = ["APP_NAME", "APP_TITLE", "__version__"]
