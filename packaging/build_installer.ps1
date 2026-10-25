# 一键打包：主程序（onedir）+ Updater + 自动更新 zip + Inno Setup 安装包（需管理员权限）
# 用法：powershell -ExecutionPolicy Bypass -File packaging\build_installer.ps1
$ErrorActionPreference = "Stop"
$Proj = Resolve-Path (Join-Path $PSScriptRoot "..")
Set-Location $Proj

$verLine = Select-String -Path src\wire2mbom\version.py -Pattern '__version__ = "([0-9.]+)"'
$ver = $verLine.Matches[0].Groups[1].Value
Write-Host "== 版本 v$ver =="

Write-Host "== 1/5 安装依赖 =="
python -m pip install -r requirements.txt
python -m pip install pyinstaller

Write-Host "== 2/5 打包主程序（onedir） =="
python -m PyInstaller packaging\wire2mbom.spec --noconfirm --clean
if ($LASTEXITCODE -ne 0) { throw "主程序打包失败" }
# 令牌绝不进发布物
Remove-Item -Force -ErrorAction SilentlyContinue dist\wire2mbom\config\updater.local.json
Remove-Item -Force -ErrorAction SilentlyContinue dist\wire2mbom\_internal\config\updater.local.json

Write-Host "== 2b/5 打包单文件版（onefile + 闪屏） =="
python -m PyInstaller packaging\wire2mbom_onefile.spec --noconfirm --clean
if ($LASTEXITCODE -ne 0) { throw "单文件打包失败" }
Copy-Item -Force dist\wire2mbom.exe "packaging\release\wire2mbom-$ver.exe"
Write-Host "   packaging\release\wire2mbom-$ver.exe"

Write-Host "== 3/5 打包 Updater =="
python -m PyInstaller packaging\updater.spec --noconfirm --clean
if ($LASTEXITCODE -ne 0) { throw "Updater 打包失败" }
Copy-Item -Recurse -Force dist\Updater\Updater.exe dist\wire2mbom\Updater.exe
# Updater 目录不再需要
Remove-Item -Recurse -Force dist\Updater -ErrorAction SilentlyContinue

Write-Host "== 4/5 生成自动更新 zip（Gitee Release 资产） =="
New-Item -ItemType Directory -Force -Path packaging\release | Out-Null
$zip = "packaging\release\wire2mbom-$ver.zip"
if (Test-Path $zip) { Remove-Item $zip }
Compress-Archive -Path dist\wire2mbom\* -DestinationPath $zip
Write-Host "   $zip"

Write-Host "== 5/5 生成安装包（管理员权限安装） =="
$iscc = $env:ISCC_PATH
if (-not $iscc) {
    $candidates = @(
        "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
        "C:\Program Files\Inno Setup 6\ISCC.exe"
    )
    $iscc = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (-not $iscc) {
    Write-Host "!! 未找到 Inno Setup 6（ISCC.exe）。请安装后重跑，或设置环境变量 ISCC_PATH。"
    Write-Host "   下载：https://jrsoftware.org/isdl.php"
    exit 1
}
# 把 iss 里的版本号替换成当前版本（不依赖手工改文件），两个安装包都编
foreach ($iss in @("packaging\installer\wire2mbom.iss", "packaging\installer\wire2mbom_user.iss")) {
    $issText = Get-Content $iss -Raw -Encoding UTF8
    $issText = $issText -replace '#define MyAppVersion "[0-9.]+"', "#define MyAppVersion `"$ver`""
    # Inno Setup 6.2 需要 UTF-8 BOM 才能正确读中文
    [System.IO.File]::WriteAllText((Resolve-Path $iss), $issText, (New-Object System.Text.UTF8Encoding($true)))
    & $iscc $iss
    if ($LASTEXITCODE -ne 0) { throw "安装包编译失败：$iss" }
}

Write-Host ""
Write-Host "完成："
Write-Host "  便携版目录  dist\wire2mbom\wire2mbom.exe（含 Updater.exe）"
Write-Host "  自动更新包  $zip"
Write-Host "  安装包A     packaging\release\wire2mbom-setup-$ver.exe（管理员权限，装到 Program Files）"
Write-Host "  安装包B     packaging\release\wire2mbom-setup-$ver-user.exe（当前用户，不弹 UAC）"
Write-Host "  单文件版    packaging\release\wire2mbom-$ver.exe（含启动闪屏，在线更新用它）"
Write-Host ""
Write-Host "发布：Gitee Release tag v$ver，上传 $zip；安装包可放同一 Release 或公司共享盘。"
