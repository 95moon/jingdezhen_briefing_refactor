@echo off
REM [BEGINNER-GUIDE] 文件用途：首次安装或修复项目运行环境，然后打开主菜单。
REM 阅读顺序：先看虚拟环境创建和依赖安装，再看末尾如何用 python -m 运行 jingdezhen_air.workflows.launcher menu。
setlocal
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================================
echo  景德镇环境业务自动化 - 安装与环境修复
echo ============================================================
echo.

if exist ".venv\Scripts\python.exe" goto install

echo [1/4] 正在创建项目专用 Python 环境...
where py >nul 2>&1
if not errorlevel 1 (
    py -3 -m venv .venv
) else (
    where python >nul 2>&1
    if errorlevel 1 goto no_python
    python -m venv .venv
)
if errorlevel 1 goto failed

:install
echo [2/4] 正在安装 Python、Jupyter 和验证码识别依赖...
".venv\Scripts\python.exe" -m pip install -r requirements-jupyter.txt
if errorlevel 1 goto failed

echo [3/4] 正在检查 Chromium 浏览器组件...
".venv\Scripts\python.exe" -m playwright install chromium
if errorlevel 1 goto failed

echo [4/4] 安装完成，正在打开日常主菜单...
echo Jupyter 调试入口已集中到 tools\MAINTENANCE.bat 的功能7。
echo.
set "PYTHONUTF8=1"
".venv\Scripts\python.exe" -m jingdezhen_air.workflows.launcher menu
exit /b %errorlevel%

:no_python
echo.
echo 没有检测到 Windows Python。
echo 请先安装 Python 3.12，并在安装界面勾选 Add Python to PATH。
echo 安装后重新双击 START_HERE.bat。
pause
exit /b 2

:failed
echo.
echo 安装或启动没有完成。请不要反复尝试，把本窗口最后的报错截图发给 Codex。
pause
exit /b 1
