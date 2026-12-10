@echo off
chcp 65001 >nul
setlocal EnableExtensions

cd /d "%~dp0"

rem ============================================================
rem Playwright 录制脚本
rem   1. 先读取当前用户的 Chrome 用户数据目录（复用已登录状态）
rem   2. 再打开目标网址进入 codegen 录制
rem
rem 用法：
rem   record.bat                          使用默认网址录制
rem   record.bat https://xxx.com          指定网址录制
rem 可用环境变量 CHROME_USER_DATA 覆盖 Chrome 数据目录
rem ============================================================

set "TARGET_URL=%~1"
if "%TARGET_URL%"=="" set "TARGET_URL=https://pmp.swireproperties.com.cn"

set "OUT_FILE=scripts\record_demo.py"

rem ---------- 1. 读取用户目录 ----------
if "%CHROME_USER_DATA%"=="" set "CHROME_USER_DATA=%LOCALAPPDATA%\Google\Chrome\User Data"

echo 当前用户目录：%USERPROFILE%
echo Chrome 用户数据目录：%CHROME_USER_DATA%

if not exist "%CHROME_USER_DATA%" (
    echo.
    echo [错误] 未读取到 Chrome 用户数据目录：
    echo        %CHROME_USER_DATA%
    echo        请确认本机已安装 Chrome 且至少登录使用过一次；
    echo        或先设置环境变量 CHROME_USER_DATA 指向实际目录。
    pause
    exit /b 1
)

rem ---------- 2. 检查录制环境 ----------
if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
) else (
    set "PY=python"
)

"%PY%" -m playwright --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo [错误] 未安装 Playwright，请先执行：
    echo        %PY% -m pip install playwright
    echo        %PY% -m playwright install chromium
    pause
    exit /b 1
)

if not exist "scripts" mkdir "scripts"

rem 用户数据目录被正在运行的 Chrome 占用时无法复用，必须完全关闭 Chrome
:check_chrome
tasklist /fi "imagename eq chrome.exe" 2>nul | find /i "chrome.exe" >nul
if errorlevel 1 goto record
echo.
echo [提示] 检测到 Chrome 正在运行，会占用上述用户数据目录导致录制失败。
echo        请先关闭所有 Chrome 窗口，然后按任意键继续（Ctrl+C 取消）。
pause >nul
goto check_chrome

:record
echo.
echo 开始录制网址：%TARGET_URL%
echo 录制代码输出：%OUT_FILE%
echo 关闭浏览器窗口即结束录制。
echo.
"%PY%" -m playwright codegen --channel=chrome --user-data-dir="%CHROME_USER_DATA%" --target python -o "%OUT_FILE%" "%TARGET_URL%"
set "EXITCODE=%ERRORLEVEL%"

echo.
if "%EXITCODE%"=="0" (
    echo 录制完成，已生成：%OUT_FILE%
) else (
    echo 录制结束，退出码：%EXITCODE%
)
pause
exit /b %EXITCODE%