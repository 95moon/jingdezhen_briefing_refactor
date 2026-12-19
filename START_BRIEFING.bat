@echo off
REM [BEGINNER-GUIDE] 文件用途：使用已经准备好的 .venv Python 直接打开日常主菜单。
REM 阅读顺序：先确认 PY 指向哪个 Python，再看最后用 python -m 启动 jingdezhen_air.workflows.launcher menu。
setlocal EnableExtensions
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"

set "PY=.venv\Scripts\python.exe"

if not exist "%PY%" (
    echo Python environment is not ready. Please run START_HERE.bat first.
    pause
    exit /b 2
)

"%PY%" -m jingdezhen_air.workflows.launcher menu
exit /b %errorlevel%
