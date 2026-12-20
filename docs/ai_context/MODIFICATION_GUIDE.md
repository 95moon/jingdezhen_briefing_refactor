# 修改导航

## 每次开发后的记录约定

完成代码、目录结构或使用方式修改并经用户验收后，同步 [工程进度](../../PROJECT_PROGRESS.md) 与相关 Git 提交。记录实际日期、修改内容、测试结果、未验证范围和兼容影响；个人学习单独更新 [学习进度](../../LEARNING_PROGRESS.md)，不另建重复开发日志。

仅记录已发生的变更，不把计划写成已完成，不把静态检查写成真实业务运行；提交前不编造提交号。涉及目录迁移时保留新旧路径对照，并同步README、项目结构和用户可见提示。历史记录保留原文，旧路径不按现状批量改写。

阶段整理可另附详细说明，但在开发修改日志中保留摘要和链接，避免出现多份互不关联的日志。

下面按用户最常见的需求给出优先检查顺序。路径和函数均来自当前项目。

## 功能：修改一键每日全套/周报全套编排

功能说明：主菜单 `[13]` 一键每日材料依次执行文字短报、每日五图、噪声客观状态准备，不生成完整Word简报，也不越过人工声源确认直接生成噪声三图；`[14]` 在这些材料准备成功后继续执行每周七图。两个入口只询问一次汇报日期，噪声正式出图仍需人工确认后运行噪声功能2。

优先检查文件：`briefing_launcher.py`；日期CLI边界另看 `generate_daily_charts.py` 和 `noise_briefing/noise_menu.py`，目录弹窗边界看 `output_directory.py`。

核心函数：`run_full_suite`、`daily_full_suite`、`weekly_full_suite`、四个 `generate_*_for_date`、`_execute_suite_task`、`run_python`；噪声复用 `run_download_and_prepare`/`--download-only`，周图复用 `--download-only/--existing-run-dir`。

日期契约：`report_date` 是统一发布日期/归档参考日；文字短报所需回顾和每日五图数据统计日为 `report_date-1`，短报、每日五图归档、噪声日报及每周七图显式接收 `report_date`。一键分支不检查前一日17时预测文件，也不调用完整简报生成。禁止在一键分支内重新调用日期输入或用 `date.today()` 覆盖传入值。

失败边界：每日三项互相独立并逐项执行；任一失败不删除其他结果。周报模式只有每日三项全部成功才进入每周七图。最终汇总必须区分成功、失败和未执行，并保留实际归档路径。

注意事项：一键子进程通过 `JINGDEZHEN_SUPPRESS_AUTO_OPEN=1` 禁止逐个弹窗，顶层结束后最多打开最后一个成功图表目录；单独运行原功能不得设置该变量。不要在编排层复制业务下载、计算、模板或截图代码。

## 功能：修改最终图表生成后的目录打开行为

功能说明：每日五图、每周七图、噪声日报和独立噪声日历样图成功出图后，自动打开本次实际 `run_dir/output_dir`；打开失败仅提示手工路径。

优先检查文件：`output_directory.py`，再检查 `generate_daily_charts.py`、`generate_weekly_charts.py`、`noise_briefing/noise_generate.py` 和 `chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs` 的成功退出位置。

核心函数：`open_output_directory`、各生成器 `main`、日历脚本 `openOutputDirectory`。

调用边界：只能在最终 Excel/PNG 已生成并完成必要校验后调用。每日/周图 `--download-only`、功能 10 阶段 1、功能 10 仅保存、噪声仅下载、诊断和失败分支均不得调用；功能 10 阶段 2 与功能 11 的 `--existing-run-dir` 成功分支应调用。

注意事项：打开资源管理器是非阻断交互，异常不能向生成流程重新抛出，不能改变成功返回码，也不能触发重新下载或重新出图。调用时传本次时间戳目录，不要传每日/每周/噪声总归档根目录。一键全套只能在子进程环境中设置 `JINGDEZHEN_SUPPRESS_AUTO_OPEN`，结束时由顶层统一调用一次；不能改变独立入口的默认行为。

## 功能：修改污染物审核/原始口径

功能说明：决定某个日期区间读取审核数据还是原始数据。

优先检查文件：
- `pollutant_source_policy.py`
- `generate_briefing.py`
- `generate_daily_charts.py`
- `generate_weekly_charts.py`

核心函数：`split_reviewed_and_raw_periods`、`current_year_source_periods`、`current_year_daily_periods`、`calendar_values`、`calculate_summaries`。

关联文件：各次归档中的 `数据口径与文件清单.json`、`calculation_details.json`。

数据流：日期截止日 -> 审核/原始区间 -> 对应 Excel 导出 -> 汇总/payload -> 图表或简报。

可能影响：每日五图年/月累计、简报年累计、周日历图和相关排名。

常见修改场景：跨月切换日、最新原始天数、审核基线覆盖范围。

注意事项：先检查共享策略和三个调用方是否仍保持同一口径，再改模板或文字。

## 功能：修改简报统计或排名

优先检查文件：`generate_briefing.py`。

核心函数：`read_city_records`、`read_county_summaries`、`merge_reviewed_baseline`、`calculate_summaries`、`rank_eq`、`make_sentence`、`make_county_section`、`write_results`。

关联文件：`pollutant_source_policy.py`、平台导出 Excel、`forecast_system.py` 的 `generate_docx`/`compose_sms`。

数据流：城市/区县 Excel -> `Observation`/`CountySummary` -> `CitySummary` -> 文本/CSV/JSON -> Word 或 SMS。

可能影响：年累计、优良率、排名、昨日回顾、区县文字段落和预测历史导入。

常见修改场景：修改优良率分母、PM2.5 修约、首要污染物显示、同值排名。

注意事项：不要只改生成的 Word 或归档 Excel；必须同时检查 `calculation_details.json` 和测试。

## 功能：修改每日图表数值

优先检查文件：`generate_daily_charts.py`。

核心函数：`parse_dust_accumulation`、`parse_city_daily`、`build_accumulation_rows_from_daily`、`build_daily_rows`、`build_live_payload`。

关联文件：`pollutant_source_policy.py`、`chart_runtime/build_daily_charts.mjs`、`chart_runtime/update_original_template.mjs`、`chart_runtime/update_excel_native.ps1`。

数据流：多份平台 Excel -> 解析记录 -> payload -> 模板工作表/图表 -> PNG。

可能影响：年/月累计、小时热力图、全省 PM2.5/O3 排名、景德镇/赣州差值 TXT。

常见修改场景：增加字段、调整排名范围、改变修约、修改小时窗口。

注意事项：payload 字段名和模板工作表/图表引用是隐式契约；先查看 `出图数据.json` 和 Node 脚本，再改 Excel。

## 功能：修改每日图表版式、字体或截图范围

优先检查文件：`chart_runtime/build_daily_charts.mjs`、`chart_runtime/update_excel_native.ps1`、`generate_daily_charts.py`。

核心函数/脚本：MJS 中的工作表写入和图表创建函数；PowerShell 的 `Write-RankingResult`、`Export-RangePicture`；Python 的 `crop_ranking_pngs`、`crop_rendered_pngs`、`run_builder`。

可能影响：模板样式、图表标题、行高、景德镇名称换行、PNG 边界和 Excel 原生图表。

注意事项：必须同时核对复制模板、生成工作簿、Excel导出原图和最终PNG，不能用单张截图推断 Excel 单元格样式。当前PM2.5排名可见标题在 `O2:AB2`，O3排名可见标题在 `O4:AB4`；两图虽共用 `O1:AD27` 导出地址，却不能共用 `O4` 作为标题单元格。排名图自动收边会把导出区域内任何非白单元格/对象计入内容边界，新增辅助文字前必须核对其是否落入导出范围。

## 功能：修改周图统计或日历图

优先检查文件：`generate_weekly_charts.py`、共享平台下载逻辑 `generate_daily_charts.py`、每日/周图共用正式空气模板 `templates/图表模板/空气质量模板-hbk.xlsx`、正式日历模板 `templates/图表模板/周图日历模板-hbk.xlsx`、`chart_runtime/update_weekly_excel_native.ps1`、`chart_runtime/native_chart_export.ps1`。当前正式日历模板内容来自保留不动的 `templates/备份模板/周图日历模板-2026年8月至12月-空白版.xlsx`，覆盖2026年8月至12月；旧周图副本已归档到 `templates/停用模板/周空气质量模板-hbk.xlsx`，正式入口不读取。

核心函数：`briefing_launcher.weekly_charts`、`latest_prepared_weekly_run`、`last_completed_sunday`、`city_week_payload`、`build_station_week_payload`、`calendar_values`、`parse_county_comparison`、`download_payload`、`weekly_preparation_status`、`write_weekly_preparation_status`、`generate_weekly_outputs`、`download_text_report`、`_click_comparison_report_tab`、`_find_report_scope`、`main`；日历写入还要检查 `Get-PercentileInc`、`Set-CalendarTitleCell`、`Write-CalendarPanel`、`Get-CalendarLayout`、`Write-CalendarWorkbook`。

数据流：阶段 1 在线下载/同日归档复用 -> 本地材料检查 -> 用户确认 -> 阶段 2 本地解析/计算/payload -> 复制正式模板并由Microsoft Excel写入、保存最终XLSX -> 第1张按正式日历模板动态区域截图，第2、5张按最终工作簿区域截图 -> WPS/KET重开同一最终XLSX并通过共享函数导出第3、4、6张正式ChartObject；噪声第7图保持原链路。

可能影响：周均值、周排名、日历跨月口径、区县累计排名、手动补数和归档复用。

常见修改场景：周一至周日边界、缺一天数据、区县累计字段或手动归档复用。

注意事项：功能 10 阶段 1 必须使用 `--download-only`，阶段 2 和功能 11 必须使用 `--existing-run-dir`；后者不访问平台。阶段 1 失败不得调用 `generate_weekly_outputs`，也不得删除已经成功的文件。`_reuse_previous_file` 可能从同日其他时间目录复用文件，修改文件名模式会改变行为。周日历目标月PM2.5汇总为算术平均，O3“平均值”格实际写入 `PERCENTILE.INC(values,0.9)` 口径P90；跨月领先日期不得进入汇总。日历标题必须保留模板16磅加粗、中文方正小标宋简体、污染物Times New Roman和数字下标，不能在动态改年份时统一覆盖。8月至12月布局由标题扫描和日期计算动态定位，替换模板时必须逐月核对四组标题、汇总格、合并单元格与截图范围。区县累计标题只允许替换动态年份字符，不得整串覆盖模板富文本。图3数据标签链接源单元格格式，不能把模板的General源格式强制改为一位小数。图4横向条形图源行按浓度高到低写入，画面才会自上而下低到高；模板点格式必须按城市名称随排序移动。区县累计同比当前稳定契约为页签 `span.tab-item[key="DistrictPollutantAnChange_Copy_1"]`、子页 `/Page/DistrictPollutantAnChange_Copy_1`、本期 `#sdtDate/#edtDate`、同期 `#sdtCompareDate/#edtCompareDate` 和 `#btnSearch/#btnExportExcel`；平台变化时应同时核对路由与控件，不能只延长等待或跳过页面确认。第3、4、6图必须由共享 `Export-NativeChartsFromFinalWorkbook` 使用WPS/KET从保存后的最终空气质量工作簿直接导出既有ChartObject；不能退回Microsoft Excel原生导出，因为该渲染器会把模板 `invertSolidFillFmt` 负值色变为白色，也不能按数值硬编码颜色、修改Left/Top/Width/Height、删除图表、重建series或重设PlotArea/字体。第2、5图仍是最终工作簿中的模板单元格区域截图，第1、7图保持各自原截图链路。排查XLSX/PNG不一致时必须使用同一run对照，并同时记录Workbook、Worksheet、ChartObject、series Fill、InvertIfNegative、InvertColor和逐点值，不能混用不同时间目录。

## 功能：修改噪声日报或周达标率

优先检查文件：`noise_briefing/noise_download.py`、`noise_briefing/noise_generate.py`、`noise_briefing/update_noise_template.ps1`、`generate_weekly_charts.py`。

核心函数：`download_recent_station_days`、`download_assessment_ranges`、`normalize_noise_query_export`、`merge_current_station_rows`、`merge_assessment_station_rows`、`week_payload`、`annual_payload`、`run_excel_updater`、`validate_final_artifacts`、`calculate_noise_rates`；PowerShell重点看 `Write-Phase`、`Export-RangePicture` 和主流程 `finally`。

关联文件：`noise_briefing/source_noise_download.py`、`noise_briefing/update_noise_template.ps1`、`templates/图表模板/噪声模板-hbk.xlsx`。

数据流：原始/审核噪声 Excel -> 站点日记录 -> 状态/达标率 -> 图表 payload/模板 -> XLSX/PNG -> 产物复核；Excel更新同时记录本次PowerShell/Excel PID、随机令牌和收尾阶段，仅用于异常收尾，不进入业务统计。

可能影响：图 1/图 2/图 3、周噪声达标率、声源空值和年累计。

注意事项：Ln 限值、自然日分母和最近两日原始规则在代码中分散；修改时要同时检查日报和周报路径。噪声日报Excel子进程总上限为5分钟，正式XLSX和三张可解析PNG齐全后给COM收尾30秒宽限；只有重新打开XLSX及PNG解析全部通过，才允许把收尾超时恢复为成功。清理必须同时匹配本次随机令牌、PowerShell PID和Excel PID，并保护任务启动前已有Excel；禁止按进程名批量结束Excel/WPS。PowerShell输出使用临时日志文件承接，不能退回依赖stdout EOF的无界 `communicate()`。

## 功能：修改噪声日历Excel（8月正式页、7月回归页）

功能说明：这是独立链路，生成2026年8月大字4:3可编辑二维日历Excel并保留7月回归页；包含日/周/月统计、噪声2图年累计、人工主要声源联动和站点级核查数据，当前未接入菜单。

优先检查文件：`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`。

核心函数：`findLatestSourceArchive`、`readStationWorkbook`、`classifyStationRow`、`buildDailyRows`、`buildWeekSummaries`、`buildMonthSummary`、`loadAnnualRateFromNoise2Payload`、`joinedUniqueTextExpression`、`buildValidationRows`、`assertData`、`assertSavedCalendarValues`、`buildCalendarLayout`、`fillCalendarFormulas`、`fillMonthlyAndAnnualSummary`、`colorCalendarDays`、`main`。

关联文件：正式模板为 `templates/图表模板/噪声日历图模板-hbk.xlsx`；输入归档位于 `噪声每日图表归档/<汇报日>/<时间>/`；输出位于 `噪声日历图归档/<年份>/`。构建程序从正式模板更新数据和公式；旧试验模板统一保存在 `templates/停用模板/`。

数据流：混合口径站点日报 + 同次噪声2图JSON -> 站点状态判定 -> 单日/周/月客观统计 + 年累计复用 -> 六工作表可编辑Excel + 统计JSON；用户在 `日统计明细` 黄色G列填写主要声源 -> Excel公式更新日格并按周/月去重汇总。正式结果目录不生成PNG，QA预览只写开发测试归档。

如果修改这里，可能影响：日历显示、日统计和站点级追溯三层一致性、混合口径文件契约、周/月汇总、噪声2图年累计复用、G列人工入口、未到日期显示和独立模板；不会自动影响正式噪声日报/周图，除非另行改动其代码。

常见修改场景：调整4:3宽版的行高/列宽/字体、周统计列或每周5行结构；改变8月截止日；核对某站点横线/Ln=0；调整人工声源填报或去重公式；扩展其他月份。

注意事项：跨月日期只用于星期定位，不应进入该月周/月统计；混合口径文件由噪声日报链生成，日历不要再次拼接审核/原始段；年累计必须与同次噪声2图载荷一致；空白声源必须显式返回空文本，避免Excel `INDEX` 空值变为0；不要把QA PNG重新作为正式结果。统计规则如需推广到日报或周图，必须单独核对其既有公式，不能只改此脚本。

## 功能：修改人工声源归因或专项声源统计

优先检查文件：`noise_briefing/source_noise_login.py`、`noise_briefing/source_noise_download.py`、`noise_briefing/noise_menu.py`、`noise_briefing/noise_generate.py`。

核心函数：正式日报归因看 `load_persistent_source_map`、`week_payload`、`generate_three_images`；专项旧版统计看 `run_legacy_source_statistics`、`authenticated_source_context`、`download_source_excel`、`summarize_source`、`write_source_statistics`。

可能影响：固定周表/全年台账中的人工声源、图1文本；或独立专项归档中的 `声源类型统计.txt`。

注意事项：正式日报只接受固定周表和全年台账的人工声源，不得重新接入 `声源识别结果.json` 自动覆盖。声源平台只能从 `[A] 专项统计 / 旧版工具` 调用，其归档与正式日报隔离。一次专项声源任务应通过 `authenticated_source_context` 登录一次，后续网页/音频函数接收同一 context/page，不得内部重复登录。

## 功能：修改预测模型或预测口径

优先检查文件：`forecast_system.py`，其次是 `forecast_models/city_forecast_model.json` 和 `forecast_data/`。

核心函数：`build_feature`、`prepare_matrix`、`train_model`、`model_predict`、`interval_for`、`predict_days`、`predict_days_from_evening_observations`、`predict_days_from_daily_observations`、`run_evening`、`run_daily_release`、`update_forecast_verification_ledger`、`refresh_forecast_verification_ledger`、`aqi_from_pollutants`、`apply_pollutant_linked_aqi`。

关联文件：`forecast_backtest.py`、`forecast_2345_replay.py`、`test_forecast_system.py`、`private/forecast_settings.json`。

数据流：D-1完整日均+D-1截至17时状态+当时天气 -> `evening_base`；D上午最新小时状态+最新天气 -> 同一特征/模型重新运行 -> `daily_preview`或唯一`daily_release`；D+1完整日均只补验证字段。人读结果只写入 `每日简报归档/<D>/前一日17时预测/`、`当日正式预测/`；不可覆盖issue、时间运行证据和长期CSV分别写入 `forecast_data/issue_archive/`、`运行记录/`、`ledgers/`。正式daily不生成Word或短信。

可能影响：17时基准预测、次日上午发布数据、观测截止、issue追溯、发布材料和回测结果。07时前preview不作为正式准确率样本；补建base默认排除正常17时回测。base→release只用于当天发布校核，不能当作模型准确率；正式准确率必须等完整日实况形成。不要用实况回写历史预测字段，也不要让正式daily重新生成或覆盖用户人工编辑的Word。

注意事项：修改特征后必须重新训练/验证；AQI 应继续从最终 PM2.5/O3 反算；模型 JSON 的 `feature_selection` 是实际启用特征的证据。

## 功能：修改天气识别、湿度或云量估算

优先检查文件：`forecast_system.py`、`test_bailian_vision.py`。

核心函数：`capture_weather`、`_stack_png_cards`、`vision_weather`、`weather_rows_with_audit_from_vision_raw`、`fetch_weather_daypart_humidity`、`merge_weather_humidity`、`estimate_cloud_cover`、`estimate_daily_solar`。

可能影响：未来三日天气字段、O3 特征、太阳候选选择、证据文件、三日展开/七日折叠发布图片和预测范围。

注意事项：页面截图识别与 Weather.com 湿度接口是两条输入；缺失字段可能触发回退，必须检查归档中的识别 JSON 和湿度 JSON。发布图片固定使用公制页面；页面同时出现“今天晚上”和明确日期时必须按日期去重并优先明确日期行，不能让三日/七日图片重复目标日。

## 功能：修改登录、验证码或平台选择器

优先检查文件：`login_portal.py`、`noise_briefing/noise_login.py`、`noise_briefing/source_noise_login.py`、对应下载脚本。

核心函数：`perform_login`、`verify_saved_state`、`LocalCaptchaSolver`、`recognize_captcha`、`manual_captcha`、`authenticated_source_context`、`select_target_stations`、`choose_jdz_seven_sites`。

会话边界：空气平台和省噪声平台使用各自持久 storage state；声源平台只保留DPAPI账号，实际任务按需登录一次并在单次BrowserContext内复用。“登录可跨运行复用的平台”不得提前登录声源；单独声源测试入口可以保留。

可能影响：所有依赖平台下载的日报、周报、图表和预测历史刷新。

注意事项：优先保存失败截图和页面诊断；不要在代码或文档中写入账号密码；外部页面选择器改变时应先确认实际 DOM。

## 高风险修改区域

- `pollutant_source_policy.py`：被多个统计入口共享，日期规则变化会同时改变简报、每日图和周日历。
- `forecast_system.py`：从数据导入、模型、AQI、Word 到 SMS 集中在一个大型模块，修改特征或字段容易影响全链路。
- 模板运行时与 PowerShell：工作表名称、payload 字段和 Excel 图表引用构成隐式契约。
- 归档文件复用逻辑：文件名匹配和同日多次运行的选择会影响“重跑”输入。
- 登录选择器和验证码：平台页面微小变化即可阻断下载，且失败可能被误认为统计错误。
