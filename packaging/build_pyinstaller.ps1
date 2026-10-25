# 打包主程序 + Updater（onedir）+ 生成发布 zip
# 用法：powershell -ExecutionPolicy Bypass -File packaging\build_pyinstaller.ps1
$ErrorActionPreference = "Stop"
$Proj = Resolve-Path (Join-Path $PSScriptRoot "..")
Set-Location $Proj

Write-Host "== 1/4 安装依赖 =="
python -m pip install -r requirements.txt
python -m pip install pyinstaller

Write-Host "== 2/4 打包主程序（onedir） =="
python -m PyInstaller packaging\wire2mbom.spec --noconfirm --clean
if ($LASTEXITCODE -ne 0) { throw "主程序打包失败" }

Write-Host "== 3/4 打包 Updater =="
python -m PyInstaller packaging\updater.spec --noconfirm --clean
if ($LASTEXITCODE -ne 0) { throw "Updater 打包失败" }

Write-Host "== 4/4 组装发布包 =="
Remove-Item -Force -ErrorAction SilentlyContinue dist\wire2mbom\config\updater.local.json
Remove-Item -Force -ErrorAction SilentlyContinue dist\wire2mbom\_internal\config\updater.local.json
Copy-Item -Recurse -Force dist\Updater\Updater.exe dist\wire2mbom\Updater.exe
$line = Select-String -Path src\wire2mbom\version.py -Pattern '__version__ = "([0-9.]+)"'
$ver = $line.Matches[0].Groups[1].Value
New-Item -ItemType Directory -Force -Path packaging\release | Out-Null
$zip = "packaging\release\wire2mbom-$ver.zip"
if (Test-Path $zip) { Remove-Item $zip }
Compress-Archive -Path dist\wire2mbom\* -DestinationPath $zip
Write-Host "完成：$zip"
Write-Host "发布到 Gitee Release：tag v$ver，上传 $zip，资产名 wire2mbom-$ver.zip"
