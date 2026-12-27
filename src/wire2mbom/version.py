# -*- coding: utf-8 -*-
"""版本信息（核心与表格宏对齐基线；版本号逢 10 进 1，如 v1.0.9 → v1.1.0，v1.1.9 → v1.2.0，v1.9.9 → v2.0.0）。"""

APP_NAME = "wire2mbom"
APP_TITLE = "线表转 MBOM"
__version__ = "1.7.3"
__macro_version__ = "1.1.3"


def bump_version_decimal(ver: str) -> str:
    """十进制进位递增版本号：末位到 10 向左进 1（如 1.0.9 -> 1.1.0，1.0.10 -> 1.1.0，1.9.9 -> 2.0.0）。"""
    parts = [int(p) for p in ver.lstrip("vV").split(".")]
    if len(parts) != 3:
        raise ValueError(f"Unsupported version format: {ver}")
    major, minor, patch = parts
    if patch >= 9:
        patch = 0
        minor += 1
        if minor >= 10:
            minor = 0
            major += 1
    else:
        patch += 1
    return f"{major}.{minor}.{patch}"
