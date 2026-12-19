@echo off
REM [BEGINNER-GUIDE] 文件用途：集中提供维护、测试和调试入口，不属于日常业务菜单。
REM 阅读顺序：先看菜单编号，再沿对应标签查看它启动了哪个脚本。
setlocal EnableExtensions
chcp 65001 >nul
set "PYTHONUTF8=1"
cd /d "%~dp0.."
if errorlevel 1 exit /b 2
set "PY=%cd%\.venv\Scripts\python.exe"
if not defined JDZ_PYTHON goto python_ready
if exist "%JDZ_PYTHON%" set "PY=%JDZ_PYTHON%"
:python_ready
if /i "%~1"=="--check" goto check
if not exist "%PY%" goto no_python

:menu
echo.
echo ============================================================
echo  项目维护工具
echo ============================================================
echo [1] 刷新空气平台登录
echo [2] 统一数据下载中心
echo [3] 噪声日报菜单
echo [4] 指定日期调试预览
echo [5] 前一日17时预测
echo [6] 导入历史数据后重新训练模型
echo [7] 打开 Jupyter 调试笔记本
echo [8] 打包精简版 EXE（需要 PyInstaller）
echo [9] 运行离线回归测试
echo [0] 退出
choice /c 1234567890 /n /m "请选择功能："
set "ACTION=%errorlevel%"
if "%ACTION%"=="10" exit /b 0
if "%ACTION%"=="1" goto login
if "%ACTION%"=="2" goto download
if "%ACTION%"=="3" goto noise
if "%ACTION%"=="4" goto preview
if "%ACTION%"=="5" goto forecast
if "%ACTION%"=="6" goto retrain
if "%ACTION%"=="7" goto jupyter
if "%ACTION%"=="8" goto package
if "%ACTION%"=="9" goto tests
exit /b 1

:login
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%cd%\run_login.ps1"
goto completed
:download
"%PY%" -X utf8 -m jingdezhen_air.workflows.download_center
goto completed
:noise
"%PY%" -X utf8 noise_briefing\noise_menu.py
goto completed
:preview
"%PY%" -m jingdezhen_air.workflows.launcher preview
goto completed
:forecast
if not exist "private\forecast_settings.json" goto no_forecast
if not exist "private\storage_state.json" goto no_session
"%PY%" -m jingdezhen_forecast.system evening
goto completed
:retrain
echo 请先将逐年下载的 .xls 放入 forecast_data\manual_import。
echo 本操作会下载所需气象数据并重新训练模型。
choice /c YN /n /m "是否开始重新训练？[Y/N] "
if errorlevel 2 goto menu
if not exist "forecast_data\manual_import" mkdir "forecast_data\manual_import"
"%PY%" -m jingdezhen_forecast.system retrain
goto completed
:jupyter
"%PY%" -m jupyter lab jupyter_debug.ipynb
goto completed
:package
"%PY%" -m PyInstaller --noconfirm --clean --onefile --console --name "每日简报图表精简版" daily_briefing_lite.py
if errorlevel 1 goto completed
copy /y "dist\每日简报图表精简版.exe" "每日简报图表精简版.exe" >nul
goto completed
:tests
"%PY%" -m unittest discover -s tests -t . -p "test_*.py"
goto completed

:completed
set "RESULT=%errorlevel%"
echo.
if "%RESULT%"=="0" (echo 操作完成。) else (echo 操作失败，返回代码 %RESULT%，请查看上方错误。)
pause
goto menu
:no_python
echo 尚未安装项目环境，请先运行根目录 START_HERE.bat。
pause
exit /b 2
:no_forecast
echo 请先从主菜单功能7配置预测；从源码部署时还需准备模型和历史数据。
pause
goto menu
:no_session
echo 请先从主菜单功能6或本工具功能1登录空气平台。
pause
goto menu

:check
if not exist "%PY%" exit /b 2
for %%F in (jingdezhen_air\workflows\launcher.py jingdezhen_air\workflows\download_center.py noise_briefing\noise_menu.py jingdezhen_forecast\system.py run_login.ps1 jupyter_debug.ipynb daily_briefing_lite.py tests\__init__.py) do if not exist "%%F" exit /b 3
echo Maintenance entry paths OK.
exit /b 0
