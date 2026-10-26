@echo off
chcp 65001 >nul
setlocal
rem PyInstaller onefile 在中文路径下会报 Could not create temporary directory
rem 这个启动器先把 exe 复制到纯英文路径，再启动，避免该问题。
set "SRC=%~dp0wire2mbom.exe"
if not exist "%SRC%" (
    echo 未找到 wire2mbom.exe，请把本 bat 和 wire2mbom.exe 放在同一目录。
    pause
    exit /b 1
)
set "DSTDIR=%LOCALAPPDATA%\wire2mbom"
if not exist "%DSTDIR%" mkdir "%DSTDIR%"
copy /Y "%SRC%" "%DSTDIR%\wire2mbom.exe" >nul
start "" "%DSTDIR%\wire2mbom.exe" %*
