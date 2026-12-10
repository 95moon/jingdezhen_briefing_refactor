# 技术栈和运行环境

## 语言和运行时

- 主要语言：Python（源码使用类型注解、`pathlib`、`dataclasses`、`argparse` 等现代标准库特性）。项目没有固定 Python 小版本声明，具体版本无法从当前代码确认。
- 前端/桌面框架：没有独立 Web 前端或后端框架；浏览器自动化由 Playwright 驱动，交互界面是命令行菜单和外部浏览器窗口。
- Node.js：`chart_runtime/*.mjs` 使用 ES modules 和 `@oai/artifact-tool`；Node 版本和顶层 `package.json` 无法从当前项目确认。`chart_runtime/node_modules` 已存在运行依赖。
- PowerShell/Windows Excel：`chart_runtime/update_excel_native.ps1`、`update_weekly_excel_native.ps1` 和 `noise_briefing/update_noise_template.ps1` 使用 PowerShell/Excel 原生自动化与屏幕截图；需要 Windows 本机安装可调用的 Excel，具体 Office 版本无法确认。

## Python 依赖

`requirements.txt` 是当前项目的直接依赖声明：

- `playwright>=1.52,<2`：浏览器自动化和平台导出。
- `ddddocr==1.6.1`：本地验证码识别。
- `xlrd==2.0.2`：读取旧式 `.xls` 文件。
- `requests>=2.31,<3`：HTTP API。
- `openpyxl>=3.1,<4`：Excel 读取、写入、样式和图表。
- `python-docx>=1.1,<2`：Word 模板处理。
- `lxml>=5,<7`：Word OOXML/XML 操作。
- `Pillow>=12,<13`：图片读取、截图后处理和裁剪。

`requirements-jupyter.txt` 供 Jupyter 调试环境使用；其具体内容应以该文件为准。项目源码还直接导入 `numpy` 等训练/统计库，但它们是否由间接依赖或环境预装提供，无法从当前 `requirements.txt` 完全确认。

## 外部平台和服务

- 空气质量监测平台：`http://111.75.227.199:18081/`，登录与城市/区县报表路径由 `login_portal.py`、`generate_briefing.py`、`generate_daily_charts.py` 定义。
- 省噪声平台：`http://111.75.227.199:8185/`，见 `noise_briefing/noise_login.py` 和 `noise_download.py`。
- 声源识别平台：`http://59.63.22.221:8883/`，见 `source_noise_login.py` 和 `source_noise_download.py`。
- Weather.com 景德镇页面及 15 日日夜湿度接口：见 `forecast_system.py` 的 `WEATHER_URL`、`WEATHER_DAILY_API_URL`。
- Open-Meteo Archive API：`forecast_system.download_era5` 使用，保存 ERA5 日数据。
- 百炼视觉：`forecast_system.vision_weather` 通过 `test_bailian_vision.call_vision` 使用；凭据/基础 URL 从 CSV 配置读取，具体生产服务地址无法从当前代码确认。

外部服务的账号、接口权限、数据发布时间和服务器端查询实现不属于本项目源码，不能仅凭本地代码保证可用。

## 数据和文档格式

- Excel：`.xls`/`.xlsx`，由 `xlrd`、`openpyxl`、模板运行时和 PowerShell Excel 处理。
- Word：`.docx`，由 `python-docx`、`lxml` 和 `forecast_system.generate_docx` 处理。
- 图片：PNG，来源于浏览器/Excel 截图或 Pillow 裁剪。
- 中间数据：CSV、JSON、TXT。
- 未发现数据库连接或数据库迁移文件；持久化依赖文件系统归档。

## 配置和秘密

- 环境变量可提供平台/声源账号密码以及百炼配置；空气登录配置由 `login_portal.load_config` 读取 `JDZ_PORTAL_LOGIN_URL`、`JDZ_PORTAL_CHECK_URL` 等变量。
- 可跨运行会话文件：`private/storage_state.json`、`noise_briefing/private/noise_storage_state.json`。遗留 `noise_briefing/private/source_storage_state.json` 不作为正式凭据；声源平台使用DPAPI账号按任务登录一次，并只在单次BrowserContext生命周期内复用。
- 预测设置：`private/forecast_settings.json`。
- Windows DPAPI 加密账号文件由 `noise_briefing/noise_menu.py` 维护；不应写进文档或提交仓库。

## 启动方式

正常使用优先双击：`START_BRIEFING.bat`、`START_BRIEFING.bat（主菜单功能2）`、`tools/MAINTENANCE.bat（功能2）`、`START_BRIEFING.bat（主菜单功能6）`。批处理会切换到项目目录并优先使用 `.venv\Scripts\python.exe`。命令行也可直接运行 `python briefing_launcher.py menu` 或对应模块的 `argparse` 子命令，但实际 Python 解释器路径以本机环境为准。

## 测试

测试统一存放在 `tests/`。从项目根目录运行 `.venv\Scripts\python.exe -m unittest discover -s tests -t . -p "test_*.py"`，或从维护工具选择功能9。测试运行器使用 Python 标准库 unittest。
