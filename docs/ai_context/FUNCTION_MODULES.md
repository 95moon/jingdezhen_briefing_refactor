# 功能模块说明

## 功能：主菜单和任务编排

功能作用：提供日常使用入口，把交互转换成子进程命令；同时提供一键每日全套和一键周报全套的顶层串行编排。

输入：菜单选择、汇报日期、可选路径和是否显示浏览器。

处理过程：`briefing_launcher.main_menu` 保留 `daily`、`evening_forecast`、`daily_charts`、`weekly_charts`、`weekly_charts_from_existing`、`noise_briefing` 等独立入口，并新增 `[13] daily_full_suite`、`[14] weekly_full_suite`。`run_full_suite` 把同一 `report_date` 传给四个现有业务CLI，按项目收集返回码和实际归档；`run_python` 和 `run_batch` 负责进程启动。

输出：子任务返回码及相应归档。

涉及文件：`briefing_launcher.py`、`START_BRIEFING.bat`、`START_BRIEFING.bat（主菜单功能2）`、`tools/MAINTENANCE.bat（功能2）`。

核心函数：`main_menu`、`daily_full_suite`、`weekly_full_suite`、`run_full_suite`、`generate_short_report_for_date`、`generate_daily_charts_for_date`、`generate_noise_briefing_for_date`、`generate_weekly_charts_for_date`、`_execute_suite_task`、`daily`、`evening_forecast`、`generate_recap_and_sms`、`daily_charts`、`weekly_charts`、`weekly_charts_from_existing`、`run_python`、`run_batch`。

调用关系：批处理 -> `briefing_launcher.main_menu` -> 独立业务脚本；一键每日全套 -> 文字短报（昨日回顾数据 + SMS，不生成完整Word简报）-> 每日五图 -> 噪声功能3；一键周报全套 -> 每日全套全部成功 -> 周图准备/本地生成。噪声独立菜单仍由 `noise_briefing/noise_menu.py` 接管。

修改时关注：菜单选项和子进程返回码会影响所有用户流程。一键分支必须显式传入汇报日期、保留部分成功结果，并只抑制子进程弹窗；不得把业务计算搬入编排层或删除独立入口。

## 功能：最终图表结果目录自动打开

功能作用：统一为最终图表生成链路提供“成功后打开本次实际结果目录”的完成交互，打开失败不改变出图成功状态。

输入：每日/每周/噪声生成器已经完成并验证的 `run_dir` 或 `output_dir`。

处理过程：`output_directory.open_output_directory` 先检查一键子进程环境变量，再确认目录存在；正常独立运行时Windows优先调用 `os.startfile`，必要时后备调用 `explorer.exe`，异常被转换为包含手工路径的单行提示。独立噪声日历 MJS 通过 `output_directory.py` CLI 复用同一实现。

输出：打开资源管理器中的本次时间戳归档目录；失败时输出“图表已生成，但自动打开目录失败，请手动打开：xxx”，生成器仍按成功返回。

涉及文件：`output_directory.py`、`generate_daily_charts.py`、`generate_weekly_charts.py`、`noise_briefing/noise_generate.py`、`noise_briefing/noise_menu.py`、`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`。

核心函数：`open_output_directory`、`generate_daily_charts.main`、`generate_weekly_charts.main`、`noise_generate.main`、日历 MJS 的 `openOutputDirectory`/`main`。

调用关系：每日五图最终成功 -> 打开 `每日图表归档/<日期>/<时间>/`；周图阶段 2 或功能 11 最终成功 -> 打开 `每周图表归档/<日期>/<时间>/`；噪声日报三图最终成功 -> 打开 `噪声每日图表归档/<日期>/<时间>/`；噪声日历可编辑工作簿和统计JSON最终成功 -> 打开 `噪声日历图归档/<日期>/<时间>/`。一键全套中上述子任务暂不打开，顶层最终最多打开一个最后成功图表目录。

修改时关注：纯下载/准备、模板中间更新、诊断目录和失败分支不得调用；不要把资源管理器失败并入下载/模板重试。

## 功能：空气质量昨日回顾和简报数据

功能作用：从空气质量平台导出城市/区县日均，计算昨日、年累计、优良率、排名和文字所需结构。

输入：空气平台会话 `private/storage_state.json`；城市和区县平台 Excel；可选审核基线 Excel。

处理过程：`download_city_daily_data`、`download_county_daily_data` 查询导出；`read_city_records`、`read_baseline_records`、`merge_reviewed_baseline` 解析/合并；`current_year_source_periods` 和 `calculate_summaries` 计算汇总；`make_sentence`、`make_county_section`、`write_results` 生成文本及 JSON/CSV。

输出：`briefing_sentence.txt`、`briefing_full_text.txt`、CSV、`calculation_details.json` 和简报归档中的数据。

涉及文件：`generate_briefing.py`、`pollutant_source_policy.py`、`templates/briefing_template.docx`（Word 由预测模块生成）。

核心类/函数：`Observation`、`CitySummary`、`CountySummary`、`calculate_summaries`、`rank_eq`、`round_pm25_mean`、`write_results`。

调用关系：`briefing_launcher.generate_recap_and_sms` -> `generate_briefing.py`；随后 `forecast_system.py sms` 可生成短报。

修改时关注：字段名、日期分母、审核基线合并和排名方向；这些会同时影响简报文字和年累计。

## 功能：每日五图

功能作用：生成每日空气质量 Excel、年/月累计图、小时热力图和 PM2.5/O3 排名图。

输入：城市日均审核/原始导出、新标准剔沙报表、四国控站小时原始导出、`templates/空气质量模板-hbk.xlsx`。

处理过程：`current_year_daily_periods` 依据日期和 `split_reviewed_and_raw_periods` 定义数据段；`parse_dust_accumulation`、`parse_city_daily`、`parse_hourly`、`parse_partial_hourly` 解析；`build_accumulation_rows_from_daily`、`build_daily_rows` 和 `build_live_payload` 组装 payload；`run_builder` 调用 Node，必要时 `run_native_excel_update` 调用 PowerShell/Excel。原生排名表由 `Write-RankingResult` 更新，其中PM2.5可见标题使用模板 `O2:AB2` 公式、O3可见标题使用 `O4:AB4`；当前正式五图均由 `Export-RangePicture` 通过 `Range.CopyPicture -> 临时Chart -> Chart.Export` 导出，再由 `crop_ranking_pngs`、`crop_rendered_pngs` 完成截图裁剪。每日运行时加载共享 `native_chart_export.ps1`，但当前五图没有单独导出ChartObject的调用点。

输出：`空气质量模板更新_YYYY-MM-DD.xlsx`、五类 PNG、`出图数据.json`、`数据口径与文件清单.json`、景德镇/赣州 PM2.5 差值 TXT。

涉及文件：`generate_daily_charts.py`、`chart_runtime/build_daily_charts.mjs`、`chart_runtime/update_original_template.mjs`、`chart_runtime/update_excel_native.ps1`、`chart_runtime/native_chart_export.ps1`。

调用关系：菜单功能 7 -> `generate_daily_charts.py --manual-screenshot`；Python payload -> Node/PowerShell -> Excel/PNG。

修改时关注：模板工作表/命名、payload 字段、排名标题真实单元格、截图裁剪和原始/审核分段；任一处变化可能使图表数值和视觉模板不一致。

## 功能：每周七图

功能作用：统计最近完整自然周并生成空气质量、区县、日历和噪声图。

输入：城市日均原始/审核、四站周日均、区县累计同比原始报表、噪声三段数据和周模板。

处理过程：阶段 1 中 `download_payload` 自动下载/复用，区县累计同比第 4 项通过 `download_text_report` 直达 `/Page/DistrictPollutantAnChange_Copy_1`；`weekly_preparation_status` 校验并归档材料状态。阶段 2 仅以 `--existing-run-dir` 重读本地材料：`last_completed_sunday` 求周区间；`parse_station_daily`、`city_week_payload` 生成城市/站点周值；`calendar_values` 生成日历；`parse_county_comparison` 读取区县报表；`parse_noise_query_rows`、`merge_noise_records`、`calculate_noise_rates` 统计噪声；`generate_weekly_outputs` 更新复制后的正式模板。第1图使用覆盖2026年8月至12月的 `templates/周图日历模板-hbk.xlsx`；`Get-CalendarLayout` 动态识别四块日历，`Write-CalendarPanel` 对目标月PM2.5求算术平均、对O3调用 `Get-PercentileInc` 求P90，`Set-CalendarTitleCell` 保留正式模板加粗和污染物上下标字体。空气质量模板完成数据写入后先由Microsoft Excel保存并关闭；第2、5图由 `Export-AirWeeklyRangePictures` 按模板区域截图，第3、4、6图由 `Export-AirWeeklyNativeCharts` 调用共享 `Export-NativeChartsFromFinalWorkbook`，使用WPS/KET重新打开最终XLSX并直接导出正式ChartObject。第1、7图保持原链路。

输出：`每周图表归档/<汇报日>/<时间>/` 中的 Excel、七张 PNG、原始数据和失败/手动补数说明。

涉及文件：`generate_weekly_charts.py`、共享平台下载逻辑 `generate_daily_charts.py`、每日/周图共用正式空气模板 `templates/空气质量模板-hbk.xlsx`、`templates/周图日历模板-hbk.xlsx`、`chart_runtime/update_weekly_excel_native.ps1`、`chart_runtime/native_chart_export.ps1`。旧周图副本位于 `templates/停用模板/周空气质量模板-hbk.xlsx`，功能10/11不读取。

调用关系：菜单功能 10 -> 阶段 1 `--download-only` -> 材料状态检查 -> 用户选择 -> 阶段 2 `--existing-run-dir`；功能 11 -> 用户选择历史/手动补数归档 -> 同一 `--existing-run-dir` 离线生成。两种阶段 2 均不得访问平台。

修改时关注：准备/生成阶段边界、归档复用和材料标记、完整周定义、周数据源、区县报表直达路由/四日期控件、区县报表的直接抄取和噪声合并规则。正式模板中的图表对象、series、位置、尺寸、PlotArea、字体、图例、坐标轴、链接数字格式、点格式和 `InvertIfNegative/invertSolidFillFmt` 是视觉真值源；禁止通过临时放大ChartObject获得“伪高清”PNG。区县标题动态年份不得整串覆盖富文本；图3源单元格保持模板General格式；图4源数据高到低写入、最终画面低到高，特殊点格式按城市名称同步移动。空气质量第2至第6图必须从已保存、关闭并重新打开的本次最终XLSX导出，不能在后续仍会修改或保存的内存工作簿中抢先截图；第3、4、6图固定走共享WPS/KET原生导出，不能退回会丢失负值反转色的Microsoft Excel Chart.Export。

## 功能：噪声日报

功能作用：按“刷新客观达标状态—人工确认声源—读取台账正式出图”两阶段处理噪声日报。旧声源平台类型统计收纳为独立专项工具，不参与正式日报。

输入：噪声平台会话、站点日报原始/审核 Excel、功能区年报、固定确认周表、全年历史台账、`templates/噪声模板-hbk.xlsx`。

处理过程：功能1由 `noise_download.py` 查询并规范化导出，再通过 `prepare_status_records` 刷新周表/年台账客观状态但不出图；人工填写周表并保存关闭后，功能2读取固定台账声源，由 `noise_generate.py` 的 `merge_current_station_rows`、`merge_assessment_station_rows`、`week_payload`、`annual_payload`、`assessment_payload` 生成各图 payload，`noise_menu.generate_three_images` 调用模板脚本。`run_excel_updater` 对Excel PowerShell实行5分钟总上限，并在正式XLSX和三张PNG齐全后给COM收尾30秒宽限；超时只按本次令牌/PID清理本次Excel和PowerShell，再由 `validate_final_artifacts` 重新打开XLSX并解析三张PNG决定成功或失败。

输出：正式噪声 Excel、三张 PNG、持续周表、全年台账和月日历。专项旧版工具另行输出 `声源识别结果.json`、`声源类型统计.txt` 和平台诊断文件。

涉及文件：`noise_briefing/noise_menu.py`、`noise_briefing/noise_download.py`、`noise_briefing/noise_generate.py`、`noise_briefing/source_noise_download.py`、`noise_briefing/update_noise_template.ps1`。

调用关系：`START_BRIEFING.bat（主菜单功能2）` -> `noise_menu.main` -> 功能1刷新状态 -> 人工确认声源 -> 功能2正式出图；`[A]` 仅进入隔离的专项声源统计。

修改时关注：原始/审核拼接、Ln 限值、自然日分母和声源空值显示；Excel收尾不得使用无界 `subprocess.run/communicate` 或按进程名批量清理，任务启动前已有Excel必须保持不受影响。

## 功能：噪声日历Excel（2026 年 8 月正式页，保留7月回归页）

功能作用：使用既有噪声日报归档生成可编辑的 2026 年 8 月二维日历Excel，并保留7月回归页；列为周一至周日及周统计，行按每个自然周重复日期、达标率、超标站点、有效站点和主要噪声源。该功能同时给出月统计、年累计、日统计、站点级追溯和验证记录，独立于现有噪声日报和周图。

输入：某汇报日噪声日报归档中的 `站点日报_混合口径_本年截至昨日_*.xlsx` 和同次 `噪声每日图表数据.json`；读取 2026 年 7 月 1 日至 8 月 31 日范围，可选读取历史原始归档核对 Ln=0 后续审核变化。主要噪声源不从平台文件推断，由用户生成后在 `日统计明细` 黄色G列填写。

处理过程：`findLatestSourceArchive` 选取同日最新完整归档；`readStationWorkbook` 读取已生成的混合口径站点日字段；`classifyStationRow` 按平台状态优先规则判定；`buildDailyRows` 聚合单日指标；`buildWeekSummaries`、`buildMonthSummary` 形成周/月显示值；`loadAnnualRateFromNoise2Payload` 复用噪声2图年累计；`buildValidationRows`、`assertData` 和 `assertSavedCalendarValues` 做导出前后三层一致性核验；`buildCalendarLayout`、`fillCalendarFormulas`、`fillMonthlyAndAnnualSummary` 生成工作簿。人工填写G列后，每日格、周主要声源和月主要声源通过Excel公式自动更新并去重。

输出：`噪声日历图归档/<年份>/` 下的全年噪声日历工作簿和统计JSON；正式结果目录不含PNG。程序从 `templates/噪声日历图模板-hbk.xlsx` 更新工作簿，旧噪声日历试验模板已归档到 `templates/停用模板/`，内部QA预览位于开发测试归档。

涉及文件：`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`、`templates/噪声日历图模板-hbk.xlsx`。

调用关系：当前没有菜单调用；直接执行 Node 脚本并传入 `--report-date`。脚本只读噪声日报归档，不访问平台，也不调用 `noise_generate.py`。

修改时关注：功能范围固定为 2026 年 7 月和 8 月、每周 5 行/9 列交叉表结构、平台状态/Ln 有效性、周/月统计公式、噪声2图年累计复用、G列人工入口、跨表联动和未到日期占位规则。正式结果是Excel而非PNG；QA预览不能当成正式交付。不要把本日历公式误写成现有噪声日报或周图统一口径。

## 功能：版本化预测、发布数据与验证

功能作用：用历史/当日污染状态、ERA5/Weather.com天气和固定模型预测PM2.5、O3，再反算AQI；保存 `evening_base/daily_preview/daily_release`，次日核验并生成供人工简报使用的数据和AI输入。正式Word不由预测daily生成。

输入：`forecast_data/*.csv/json`、`forecast_models/*.json`、空气平台最近 30 天城市日均和四国控站小时、Weather.com 截图/湿度、`private/forecast_settings.json`。

处理过程：`prepare_evening_pollution_context` 按运行模式下载截至指定小时的污染临时状态；`capture_weather`、`vision_weather` 获取天气，并按目标日生成未来三日展开详情图和未来七日折叠概览图；`build_feature`、`predict_days`、`predict_days_from_evening_observations`/`predict_days_from_daily_observations` 复用同一模型链；`apply_pollutant_linked_aqi`反算AQI。`save_immutable_issue`永久保存版本，`update/refresh_forecast_verification_ledger`只回填实况和验证字段，`write_daily_release_report`输出发布校核结果，`write_briefing_ai_prompt`输出固定人工编辑提示词。`generate_docx`仅由独立调试预览使用，`compose_sms`仍是独立文字短报入口。

输出：`每日简报归档/<D>/前一日17时预测/` 提供17时结果/汇总/AI提示词，`当日正式预测/` 提供复核发布结果、昨日核验、汇总、AI提示词及三日/七日天气图。永久issue、原始Weather.com/污染输入批次和CSV台账分别位于 `forecast_data/issue_archive/`、`forecast_data/运行记录/`、`forecast_data/ledgers/`。daily_preview仅留内部运行记录，不能替代正式daily_release。

调用关系：菜单功能1 -> `forecast_system.py evening`；菜单功能2 -> `forecast_system.py daily`；功能12 -> `run_preview`。功能13/14的文字短报链不调用预测daily。

修改时关注：`FEATURES`、`excluded_features`、模型 JSON 的 `feature_selection`、AQI 断点和正式/临时数据边界。

## 功能：平台登录和统一下载

功能作用：保存并检查可跨运行的Playwright会话，并为声源任务建立单次认证Context，组合各业务下载任务。

输入：环境变量或 Windows DPAPI 加密凭据、验证码图片、平台 URL。

核心文件/函数：`login_portal.py` 的 `perform_login`、`verify_saved_state`、`LocalCaptchaSolver`；`noise_login.py` 的 `verify_state`、`recognize_captcha`；`source_noise_login.py` 的 `login`、`authenticated_source_context`；`briefing_launcher.login_center`；`download_center.py` 的 `commands`、`run_parallel`。

输出：空气平台和省噪声平台的storage state、声源任务单次认证Context、下载归档、失败截图/日志。`source_storage_state.json`不是正式登录凭据。

修改时关注：选择器、验证码策略、会话路径和子进程并发返回码。声源平台不能跨Python进程复用已验证的storage state/persistent profile；统一登录不提前登录声源，一次正式声源任务只调用一次账号验证码登录。
