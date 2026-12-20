# -*- coding: utf-8 -*-
"""线表转 MBOM —— 核心包。

架构约定：
    自 v1.6.9 / 表格宏 v1.0.9（2026-12-20）起，桌面 .exe 客户端（ui/updater/packaging）已停用移除，
    项目仅保留并维护纯 VBA 表格宏版（macro/）；Python core/ 与 cli 仅作黄金规则对照与自动化校验。
"""
from .version import APP_NAME, APP_TITLE, __version__, __macro_version__

__all__ = ["APP_NAME", "APP_TITLE", "__version__", "__macro_version__"]
