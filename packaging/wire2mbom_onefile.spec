# -*- mode: python ; coding: utf-8 -*-
"""单文件版（onefile）：一个 wire2mbom.exe，双击即用。

构建：python -m PyInstaller packaging/wire2mbom_onefile.spec --noconfirm --clean
产物：dist/wire2mbom.exe（约 100–130MB）
"""
from pathlib import Path

HERE = Path(SPECPATH).resolve()          # packaging/
PROJ = HERE.parent                       # wire2mbom/
ASSETS = PROJ / "packaging" / "installer" / "assets"

a = Analysis(
    [str(PROJ / "run_gui.py")],
    pathex=[str(PROJ / "src")],
    binaries=[],
    datas=[
        (str(PROJ / "config"), "config"),
        (str(PROJ / "CHANGELOG.md"), "."),
           (str(PROJ / "CHANGELOG_USER.md"), "."),
        (str(ASSETS / "app.ico"), "assets"),
    ],
    # .xls / .xlsx 读取库显式带上，避免嵌套 import 漏收
    hiddenimports=["xlrd", "openpyxl", "et_xmlfile", "tkinter"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib", "scipy", "pandas", "numpy", "PIL", "lxml",
              "tzdata", "dateutil"],
    noarchive=False,
)
pyz = PYZ(a.pure)

# 启动闪屏：onefile 解压期间就显示（Tk 由 PyInstaller 自带模板绘制）
splash = Splash(
    str(ASSETS / "splash.png"),
    binaries=a.binaries,
    datas=a.datas,
)

exe = EXE(
    pyz,
    a.scripts,
    splash,
    splash.binaries,
    a.binaries,
    a.datas,
    [],
    name="wire2mbom",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ASSETS / "app.ico"),
    manifest=str(PROJ / "packaging" / "windows.manifest"),
    version=str(PROJ / "packaging" / "version_info.txt"),
)
