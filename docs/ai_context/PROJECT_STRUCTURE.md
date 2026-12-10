# 项目结构说明

以下说明基于当前项目根目录的实际文件和目录。日期归档目录可能随运行继续增加，下面只描述其类别，不把其中单个文件当作源码。

## 根目录入口和编排

- `START_HERE.bat`：安装/修复项目环境及 Chromium，完成后打开统一主菜单。
- `START_BRIEFING.bat`：日常唯一启动入口，执行 `briefing_launcher.py menu`。
- `briefing_launcher.py`：主菜单包括空气、噪声、每周图、每日/周报全套、登录中心和高级功能；噪声和下载直接调用相应 Python 模块，不依赖额外 BAT。
- `run_login.ps1`：空气平台登录实现，由菜单或维护工具调用。
- `tools/MAINTENANCE.bat`：集中登录、下载、噪声、预览、预测、重训、Jupyter、打包和测试。
- `tools/legacy/SETUP_FORECAST.bat.txt`：含个人绝对路径的历史初始化脚本文本，不作为可运行入口。
- `tests/`：16个自动化测试模块。
- `docs/README.md`：文档导航；`docs/CHANGELOG.md`：开发修改日志。
- `docs/guides/`：当前说明；`docs/ai_context/`：维护上下文；`docs/history/`：阶段审计、旧测试和迁移记录；`docs/presentations/`：介绍PPT及预览。
- 根目录 `requirements*.txt` 为依赖安装清单；`提示词模板/` 为预测程序实际读取的资源，保留原位置。

## 空气质量源码

- `generate_briefing.py`：平台城市/区县下载、Excel 读取、`Observation`/`CitySummary`/`CountySummary` 汇总和简报中间文件。
- `generate_daily_charts.py`：每日数据周期、平台查询导出、Excel 解析、年/月累计、小时数据、排名 payload、模板更新和 PNG 裁剪。
- `generate_weekly_charts.py`：完整自然周计算、城市/站点周数据、区县累计、日历 payload、噪声周查询以及 Excel/PNG 生成。
- `pollutant_source_policy.py`：唯一共享的污染物审核/原始时间段拆分实现。
- `download_center.py`：把上述程序的下载命令组合为串行/并行任务，不负责业务计算。

## 预测源码

- `forecast_system.py`：预测模型数据导入、特征构造、加权ridge训练、天气截图/视觉识别、AQI反算、evening/preview/release永久issue、验证台账和AI输入输出；Word只用于独立调试预览，SMS是独立文字短报入口。
- `forecast_backtest.py`：按evening/release区分的正式预测评价、release相对base改善统计、Weather.com留证重演、Open-Meteo历史预报代理回测及Excel/JSON汇总。
- `forecast_2345_replay.py`：从 2345 历史天气实况做模型回放，不等价于严格的历史预报发布时间验证。
- `build_advice_library.py`：建议库构建脚本。
- `test_bailian_vision.py`：百炼视觉调用和 JSON 提取辅助函数；`forecast_system.py` 直接导入 `call_vision`、`extract_json_text`、`load_bailian_csv`。

## 噪声源码

- `noise_briefing/noise_menu.py`：噪声菜单、归档目录、账号凭据、下载/生成流程和平台失败时的空归因标记。
- `noise_briefing/noise_download.py`：省噪声平台查询、站点日报/功能区年报/周查询导出及导出矩阵规范化。
- `noise_briefing/noise_generate.py`：读取日报和年报，合并最近原始与更早审核，形成图 1/图 2/图 3 payload 并调用模板更新。
- `noise_briefing/noise_login.py`：省噪声平台会话登录和验证码。
- `noise_briefing/source_noise_login.py`：声源识别平台登录和验证码。
- `noise_briefing/source_noise_download.py`：声源导出、源记录解析、`声源类型统计.txt`、JSON 台账。
- `noise_briefing/update_noise_template.ps1`：噪声 Excel 原生更新/截图。
- `chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`：独立读取已有噪声日报混合口径文件和噪声2图载荷，生成2026年8月可编辑日历Excel、日/周/月/年展示及两级核查明细，保留7月回归页；当前不是菜单入口。

## 模板和运行组件

- `templates/briefing_template.docx`：简报 Word 模板。
- `templates/空气质量模板-hbk.xlsx`：每日/周图共用的正式空气质量模板；`templates/周图日历模板-hbk.xlsx`：每周第1张日历图正式模板。
- `templates/噪声模板-hbk.xlsx`：噪声日报模板；`templates/噪声日历图模板-hbk.xlsx`：全年噪声日历正式模板；`templates/未来两天气象详细小时模板.xlsx`：预测小时表模板。
- `templates/停用模板/`：正式程序不再读取的旧版、试验版模板；`templates/备份模板/`：正式模板的历史备份。独立全年噪声日历以正式模板为版式真值源，旧噪声日历试验模板不再参与运行。
- `chart_runtime/build_daily_charts.mjs`：按 payload 创建/更新每日工作簿。
- `chart_runtime/update_original_template.mjs`：审计或更新原始空气质量模板。
- `chart_runtime/update_excel_native.ps1`、`update_weekly_excel_native.ps1`：调用本机Microsoft Excel/WPS和PowerShell进行模板更新和截图。
- `chart_runtime/native_chart_export.ps1`：每日/每周运行时共享的正式ChartObject导出能力；当前周图第3、4、6张使用WPS/KET从最终XLSX原生导出。
- `chart_runtime/node_modules/`：Node 运行时依赖/产物，不是 Python 业务代码。

## 预测数据和设置

- `forecast_data/jingdezhen_city_daily.csv`：景德镇城市日均历史。
- `forecast_data/era5_daily.csv`：ERA5/Open-Meteo 日气象历史。
- `forecast_data/advice_library.json`：历史建议库。
- `forecast_data/manual_import_audit.json`：手动导入审计信息。
- `forecast_data/2345_history_*.json`：2345 回放数据。
- `forecast_data/issue_archive/<D>/`：不可覆盖的 `evening_base/daily_release/daily_preview` issue JSON；`forecast_data/运行记录/<D>/<issue_type>/<stamp>/`：污染输入、天气原始证据和时间批次；`forecast_data/ledgers/`：预测验证与天气历史长期CSV。`forecast_data/旧版归档/` 仅保存整理前兼容副本。
- `forecast_models/city_forecast_model*.json`：训练后模型及候选模型。
- `private/forecast_settings.json`：预测设置（存在时由菜单检查）。

## 安全和会话目录

- `private/`：空气平台会话、加密凭据、预测设置；不应提交或复制给其他人。
- `noise_briefing/private/`：噪声/声源平台会话、加密凭据、声源台账。

## 运行产物目录

`每日简报归档`、`每日图表归档`、`每周图表归档`、`噪声每日图表归档`、`噪声日历图归档`、`调试预览`、`forecast_outputs`、`历史归档`、`开发测试归档`、`运行日志` 和 `噪声达标率口径抽查` 都属于结果、证据、测试或历史资料。每日简报日期目录的预测相关日常入口只有 `前一日17时预测/`、`当日正式预测/`；其他预测技术证据位于上述 `forecast_data/` 子目录。它们可包含 Excel、PNG、JSON、TXT 和原始导出文件，不是程序入口，也不应作为修改点。

## 调用关系概览

`START_BRIEFING.bat` -> 菜单脚本 -> 业务 Python 模块 -> 平台导出/本地解析 -> payload/台账 -> Node/PowerShell 模板运行时 -> 归档输出。测试文件 `tests/test_*.py` 覆盖解析、统计、预测和噪声流程；使用标准库 unittest，从根目录运行 `python -m unittest discover -s tests -t .`。
