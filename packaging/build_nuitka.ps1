# Nuitka 打包（备选方案）
# 用法：powershell -ExecutionPolicy Bypass -File packaging\build_nuitka.ps1
$ErrorActionPreference = "Stop"
$Proj = Resolve-Path (Join-Path $PSScriptRoot "..")
Set-Location $Proj

python -m pip install -r requirements.txt
python -m pip install nuitka

# 主程序：onedir（--standalone 即 onedir 模式）
python -m nuitka run_gui.py --standalone --assume-yes-for-downloads `
    --enable-plugin=pyside6 --windows-console-mode=disable `
    --include-data-dir=config=config --output-dir=dist_nuitka `
    --output-filename=wire2mbom.exe

# Updater（独立 exe）
python -m nuitka packaging\run_updater.py --standalone --assume-yes-for-downloads `
    --windows-console-mode=force --output-dir=dist_nuitka `
    --output-filename=Updater.exe

Remove-Item -Force -ErrorAction SilentlyContinue dist_nuitka\run_gui.dist\config\updater.local.json
Copy-Item -Recurse -Force dist_nuitka\run_updater.dist\Updater.exe dist_nuitka\run_gui.dist\Updater.exe
Write-Host "完成：dist_nuitka\run_gui.dist\wire2mbom.exe（整目录即为 onedir 发布包）"
