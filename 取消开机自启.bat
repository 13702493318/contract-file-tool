@echo off
setlocal
title 合同文件整理工具 - 取消开机自启
set "TARGET=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\合同文件整理工具.bat"
if exist "%TARGET%" (
    del "%TARGET%" >nul 2>&1
    if exist "%TARGET%" (
        echo [失败] 删不掉，可能被占用或没权限。
    ) else (
        echo [完成] 已取消开机自启。
    )
) else (
    echo [提示] 当前没有设置开机自启。
)
echo.
echo 提示：这只是不自动启动，正在跑的服务不会停。
echo       要停服务，去任务管理器结束 pythonw.exe。
pause >nul
exit /b 0
