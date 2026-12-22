@echo off
setlocal
title 合同文件整理工具 - 启动
cd /d "%~dp0"

set "PYW=%~dp0运行环境\python\pythonw.exe"
if not exist "%PYW%" (
    echo [错误] 找不到运行环境：
    echo        %PYW%
    echo.
    echo 请确认「运行环境」文件夹没被删掉、没和本文件拆开。
    pause
    exit /b 1
)

start "" "%PYW%" "%~dp0app.py" --no-browser
timeout /t 4 >nul
start "" "http://127.0.0.1:8765"
exit /b 0
