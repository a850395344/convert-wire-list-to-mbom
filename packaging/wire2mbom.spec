# -*- coding: utf-8 -*-
# PyInstaller 打包配置（主程序，onedir）
# 用法：pyinstaller packaging/wire2mbom.spec --noconfirm --clean
import os
import sys
from pathlib import Path

HERE = Path(SPECPATH).resolve()                  # packaging/
PROJ = HERE.parent                               # 项目根（wire2mbom/）

a = Analysis(
    [str(PROJ / "run_gui.py")],
    pathex=[str(PROJ / "src")],
    binaries=[],
    datas=[(str(PROJ / "config"), "config"),
           (str(PROJ / "CHANGELOG.md"), "."),
           (str(PROJ / "CHANGELOG_USER.md"), "."),
           (str(PROJ / "packaging" / "installer" / "assets" / "app.ico"), "assets")],
    hiddenimports=[
        "wire2mbom.ui.app", "wire2mbom.ui.main_window", "wire2mbom.ui.settings_dialog",
        "wire2mbom.ui.worker", "wire2mbom.updater.gitee", "wire2mbom.updater.main",
        "xlrd", "openpyxl", "PySide6",
    ],
    hookspath=[],
    runtime_hooks=[],
    excludes=["matplotlib", "scipy", "tkinter", "pandas", "numpy", "PIL", "lxml",
              "tzdata", "dateutil", "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="wire2mbom",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    icon=str(PROJ / "packaging" / "installer" / "assets" / "app.ico"),
    manifest=str(PROJ / "packaging" / "windows.manifest"),
    version=str(PROJ / "packaging" / "version_info.txt"),
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="wire2mbom",
)
