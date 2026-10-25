# -*- coding: utf-8 -*-
# PyInstaller 打包配置（独立 Updater.exe）
# 用法：pyinstaller packaging/updater.spec --noconfirm --clean
from pathlib import Path

HERE = Path(SPECPATH).resolve()          # packaging/
PROJ = HERE.parent                        # wire2mbom/

a = Analysis(
    [str(HERE / "run_updater.py")],
    pathex=[str(PROJ / "src")],
    binaries=[],
    datas=[(str(PROJ / "config"), "config"),
           (str(PROJ / "CHANGELOG.md"), ".")],
    hiddenimports=["wire2mbom.updater.main", "wire2mbom.updater.gitee", "wire2mbom.config.loader"],
    hookspath=[],
    runtime_hooks=[],
    excludes=["PySide6", "openpyxl", "xlrd", "pandas", "matplotlib", "numpy", "scipy"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="Updater",
    debug=False,
    strip=False,
    upx=True,
    console=True,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="Updater",
)
