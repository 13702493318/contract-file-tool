@echo off
setlocal
title 合同文件整理工具 - 安装并启动
cd /d "%~dp0"

echo ==================================================
echo     合同文件整理工具  ·  安装并启动
echo     整理 / 合并 / 拆分 / 格式填写
echo ==================================================
echo.

set "PY=%~dp0运行环境\python\python.exe"
set "PYW=%~dp0运行环境\python\pythonw.exe"

if not exist "%PY%" goto :no_runtime
if not exist "%~dp0app.py" goto :no_runtime

echo [1/3] 自检运行环境（不用联网，稍等几秒）...
"%PY%" -X utf8 -c "import pymupdf, PIL, cv2, msoffcrypto, olefile, numpy, openpyxl" >nul 2>&1
if errorlevel 1 goto :bad_runtime
echo       运行环境正常

echo [2/3] 设置开机自启...
set "TARGET=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\合同文件整理工具.bat"
> "%TARGET%" echo @echo off
>> "%TARGET%" echo rem 合同文件整理工具 - 开机自启（后台静默，不弹浏览器）
>> "%TARGET%" echo rem 本机访问 http://127.0.0.1:8765
>> "%TARGET%" echo start "" "%PYW%" "%~dp0app.py" --no-browser
if exist "%TARGET%" (
    echo       已写入：%TARGET%
) else (
    echo       [提示] 自启没写成功（可能被杀毒软件拦了），不影响使用。
)

echo [3/3] 启动服务...
start "" "%PYW%" "%~dp0app.py" --no-browser
timeout /t 5 >nul
powershell -NoProfile -Command "try { $r = Invoke-WebRequest -Uri 'http://127.0.0.1:8765/status' -UseBasicParsing -TimeoutSec 10; Write-Host '      [自检] 服务已启动' } catch { Write-Host '      [自检] 没起来，把上面的窗口或报错发出来' }"

start "" "http://127.0.0.1:8765"
echo.
echo --------------------------------------------------
echo  以后日常使用：双击「启动工具.bat」
echo  地址：http://127.0.0.1:8765
echo  结果输出到：本文件夹\整理输出\
echo.
echo  注意：以后别把本文件夹挪走，挪了要重新双击一次本文件。
echo --------------------------------------------------
echo.
pause
exit /b 0

:no_runtime
echo [错误] 这个文件夹不完整 —— 缺「运行环境」或 app.py。
echo        请把整个文件夹一起复制，不要只挑几个文件。
echo.
pause
exit /b 1

:bad_runtime
echo [错误] 运行环境自检没通过。
echo        可能被杀毒软件删了文件，或者复制过程被中断。
echo        建议重新解压一次压缩包。
echo.
pause
exit /b 1
