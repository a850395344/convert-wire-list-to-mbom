# -*- coding: utf-8 -*-
"""资源路径：开发环境与 PyInstaller（onedir / onefile）下都能找到打包资源。"""
from __future__ import annotations

import sys
from pathlib import Path


def asset_path(name: str) -> Path | None:
    """查找 assets/<name>（app.ico 等）；找不到返回 None。"""
    candidates: list[Path] = []
    # onefile / onedir 解压目录
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "assets" / name)
    # onedir：exe 同级 / _internal
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        candidates += [exe_dir / "assets" / name,
                       exe_dir / "_internal" / "assets" / name]
    # 开发环境：仓库根目录
    repo = Path(__file__).resolve().parents[2]
    candidates += [repo / "assets" / name,
                   repo / "packaging" / "installer" / "assets" / name]
    for p in candidates:
        if p.exists():
            return p
    return None
