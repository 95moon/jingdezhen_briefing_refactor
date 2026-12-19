# 数据流

本文只描述当前代码能够确认的实际流程。平台内部数据库、导出接口的服务器实现和某些 Excel 模板内部公式无法从本地代码确认。

## 0. 顶层每日/周报全套编排

1. `briefing_launcher.ask_suite_report_date` 只读取一次 `report_date`。
2. 每日全套按顺序调用：`generate_briefing.py --date report_date-1` -> `forecast_system.py sms --reference-date report_date`（只生成文字短报，不运行完整简报）-> `generate_daily_charts.py --date report_date-1 --report-date report_date --manual-screenshot` -> `noise_menu.py --download-only --report-date report_date`。噪声阶段只刷新客观达标状态；人工确认声源后必须另运行噪声功能2才生成正式三图。三项底层数据和归档仍彼此独立；全套入口不要求前一日17时预测文件。
3. 周报全套先执行同一个每日全套；三项均成功后再调用 `generate_weekly_charts.py --report-date report_date --download-only`，取得本次 `数据准备完成.txt` 归档后用 `--existing-run-dir` 本地生成七图。每日任一项失败则周图标记未执行。
4. 每个子进程返回码和新建的实际归档目录进入 `SuiteTaskResult`；失败不删除先前成果。顶层最终逐项输出成功、失败或未执行。
5. 一键子进程设置 `JINGDEZHEN_SUPPRESS_AUTO_OPEN=1`，各业务生成器仍完成原有成果校验但不逐个打开资源管理器；顶层结束后最多打开最后一个成功图表目录。独立入口不设置该变量。

这一层不解析平台数据、不计算指标、不写模板，也不改变下述各业务数据流。

## 1. 空气质量昨日简报

### 原始输入

- 会话：`private/storage_state.json`。
- 平台：`generate_briefing.py` 中的 `ROOT_URL`（`111.75.227.199:18081`），城市日均页 `DAILY_URL`、区县页 `COUNTY_URL`。
- 导出：城市日均 Excel；景德镇十五五国控/省控区县日均 Excel；可选 `--baseline-xlsx` 审核基线。

### 读取和转换

1. `download_city_daily_data` 和 `download_county_daily_data` 用 Playwright 选择日期/站点，监听平台导出 URL 后下载 Excel。
2. `read_city_records` 将城市表行转成 `Observation`（日期、城市、PM2.5、O3、AQI 等字段）；`read_county_summaries` 转成 `CountySummary`。
3. `read_baseline_records` 读取可选审核基线；`merge_reviewed_baseline` 按站点和日期覆盖相应区间。
4. `current_year_source_periods` 或共享的 `split_reviewed_and_raw_periods` 给出审核段和原始段。函数的返回结构是 `(reviewed_period_or_none, raw_period)`。

### 业务计算和输出结构

- `calculate_summaries` 生成 `CitySummary` 和区县摘要；年 PM2.5 是有效日均值列表的算术平均，优良率的分母是区间自然天数。
- `rank_eq` 模拟 Excel `RANK.EQ`，并使用稳定排序展示同值。
- `write_results` 写出文本、CSV 和 `calculation_details.json`。JSON 包含统计日期、源文件路径、审核基线是否使用及计算明细。

## 2. 每日五图

### 原始输入

- 新标准剔沙审核报表（上年同期/上年同月）。
- 本年城市日均审核数据和本月/最近日期城市日均原始数据。
- 景德镇四国控站小时原始数据。
- `templates/图表模板/空气质量模板-hbk.xlsx`。

### 解析/转换

- `parse_dust_accumulation`：把剔沙报表行转成污染物日/累计字段。
- `parse_city_daily`：识别表头并将城市日均 Excel 转为记录字典。
- `parse_hourly`：按站点和时间读取小时矩阵；`parse_partial_hourly` 处理当天 01 时到实际最新小时的临时窗口。
- `build_accumulation_rows_from_daily`：按日期聚合年/月累计和排名输入，并按模板要求修约 PM2.5。
- `build_jingdezhen_ganzhou_pm25_difference`：从城市日均累计数据生成景德镇与赣州 PM2.5 差值。

### 图表生成

`build_live_payload` 形成 JSON payload，包含年/月累计、小时热力、排名和来源清单。`run_builder` 设置 `CHART_PAYLOAD`/`CHART_OUTPUT_DIR` 调用 `chart_runtime/build_daily_charts.mjs`；若使用 Excel 原生更新，`run_native_excel_update` 调用 `update_excel_native.ps1`。Node/PowerShell 读取 payload，更新复制后的模板并生成 PNG；`crop_ranking_pngs`、`crop_rendered_pngs` 只裁剪输出图片。

## 3. 每周七图

### 空气质量流

1. `last_completed_sunday(report_date)` 返回最近完整自然周的周日，周一至周日为统计区间。
2. 功能 10 阶段 1 调用 `--download-only`。`download_payload` 自动准备城市日均、上年同月审核、四站周数据、区县累计和两段噪声；`_reuse_previous_file` 先从当前/同日其他归档复制通过现有校验的文件，只访问缺失项。第 4 项区县累计同比报表直达 `/Page/DistrictPollutantAnChange_Copy_1`，并在导出前确认本期/同期四个日期控件及查询、导出控件均位于该子页。
3. `weekly_preparation_status` 只读本次 `原始数据`，按现有语义校验器输出材料 `[√]/[×]`。失败时成功文件和诊断均保留，写 `数据准备失败.txt`，不进入模板更新；成功时写 `数据准备完成.txt` 并等待用户选择生成、仅保存或返回。
4. 功能 10 阶段 2 固定用当前归档调用 `--existing-run-dir`；功能 11 也使用该入口。两者均不访问平台，只从本地文件重新解析、计算并写 payload。
5. `parse_station_daily` -> `build_station_week_payload` 生成四站周值；`city_week_payload` 生成城市周均/排名；`calendar_values` 生成日历格数据；`parse_county_comparison` 直接读取区县累计数据。`generate_weekly_outputs` 再把本地 payload 交给模板更新器生成 Excel/PNG。空气质量第2至第6图与每日图共用正式 `templates/图表模板/空气质量模板-hbk.xlsx`；第1张复制正式 `templates/图表模板/周图日历模板-hbk.xlsx`（当前内容为2026年8月至12月空白版），按月份标题动态定位四块日历。`Write-CalendarPanel` 展示跨月领先日期，但目标月汇总仅纳入目标年月，PM2.5算术平均、O3按 `PERCENTILE.INC` 等价算法取P90。模板更新器复制正式模板并只写数据/必要公式；空气质量工作簿先由Microsoft Excel保存并关闭。第2、5张继续从重新打开的最终工作簿按既有单元格区域截图；第3、4、6张通过共享 `native_chart_export.ps1` 由WPS/KET重新打开同一个最终XLSX，直接按正式ChartObject原生尺寸导出，保留模板的数据标签格式、点格式和 `InvertIfNegative/invertSolidFillFmt`，不临时放大、重建、复制或改色。第1张日历图和第7张噪声图保持各自既有保存/截图链路。

### 噪声流

`run_noise_download` 调用噪声查询；`parse_noise_query_rows` 统一字段，`merge_noise_records` 合并最近两个数据日原始和更早审核，`calculate_noise_rates` 计算分区和城市达标率。其结果进入周图 payload；失败时写入诊断/手动补数说明。

### 输出结构

`generate_weekly_charts.py` 的 `main` 写入周归档目录中的原始数据、材料状态、JSON/payload、Excel 和七张 PNG。`--download-only` 只完成材料准备和检查；`--existing-run-dir` 只读现有归档并生成，不访问平台。

## 4. 噪声日报

### 下载

`noise_download.py` 通过 `noise_storage_state.json` 打开省噪声平台，导出：最近两个数据日原始站点日报、更早审核站点日报、全省功能区审核年报、上年后续审核和周查询所需数据。导出矩阵经 `normalize_noise_query_export` 规范化。

### 解析和合并

`noise_generate.py` 的 `read_xlsx_rows`/`read_xlsx_matrix` 读取 Excel；`merge_current_station_rows` 合并最近原始站点记录，`merge_assessment_station_rows` 合并审核记录；同日/同站点的当前归档记录优先。`load_source_map` 读取本次归档的 `声源识别结果.json`，没有本次归因时返回空映射。

### 输出

- `week_payload`：图 1 一周站点夜间达标状态和声源。
- `annual_payload`：图 3 本年站点不达标天数/考核余量。
- `assessment_payload`：图 2 全省功能区审核年报夜间达标率。
- `noise_menu.generate_three_images` 调用 `update_noise_template.ps1` 生成 Excel/PNG。
- `source_noise_download.summarize_source` 输出 `声源识别结果.json` 和 `声源类型统计.txt`。

## 5. 噪声日历Excel（2026 年 8 月正式页，保留7月回归页）

### 输入和读取

`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs` 的 `findLatestSourceArchive(reportDate)` 在 `噪声每日图表归档/<汇报日>/` 下寻找最新且同时具备 `站点日报_混合口径_本年截至昨日_*.xlsx` 和 `噪声每日图表数据.json` 的时间目录。`readStationWorkbook` 直接读取混合口径文件，将 2026 年 7 月和 8 月行转换为包含日期、站点、功能区类型、Ln、平台状态和源文件名的对象；日历不再自行拼接审核段与原始段。

### 判定、混合和聚合

`classifyStationRow` 输出 `valid`、`passed`、`judgmentSource`、`consistency`：平台状态为横线或 Ln 为横线/缺失时无效；平台状态为达标/不达标且 Ln 有效时采用平台状态；仅状态缺失且 Ln 有效时按 45/50/55/55 dB 限值重算。`buildDailyRows` 输出 7 月和 8 月共 62 行日对象，截止日后 `processed=false`；`buildWeekSummaries` 和 `buildMonthSummary` 只聚合当前月份内已处理日期，输出日达标率平均、超标站点合计和有效站点平均。`loadAnnualRateFromNoise2Payload` 直接读取同次噪声2图载荷中景德镇市的 `annual.rows[].night_rate`，不在日历链重复计算年累计。

### 模板和输出

`createTemplate` 用 `@oai/artifact-tool` 建立独立模板，8月页排在首位，工作表还包括 `7月二维日历`、`日统计明细`、`站点级明细`、`验证记录` 和 `口径说明`。每个月历为 9 列：指标、周一至周日、周统计；每个自然周固定占 5 行。日历公式读取日统计明细，跨月和未到日期显示占位符但不进入统计。`日统计明细`黄色G列是唯一人工主要声源入口：每日格直接引用，周/月公式按首次出现顺序去重汇总，空值显式保持空文本。底部展示月统计、月主要声源和与噪声2图一致的年累计达标率。

正式结果目录 `噪声日历图归档/<汇报日>/<时间>/` 只输出 `2026年8月景德镇市噪声日历图.xlsx` 和统计JSON，不再输出正式PNG。脚本仍将日历和明细PNG写入 `开发测试归档/噪声二维日历_QA_*` 作为内部版式/公式复核证据；该QA目录不是交付结果。8月页使用46磅标题、19至22磅主体字体和约4:3横向宽版。

该流程只读既有归档，不下载平台数据，不进入 `noise_menu.py`，也不改变噪声日报三张图片或周噪声 payload。噪声日历人工填写发生在生成后的Excel中；噪声日报图1的手填声源则通过功能2重新导出图片。

## 6. 预测流

### 历史和天气输入

- `load_pollution` 读取 `forecast_data/jingdezhen_city_daily.csv`。
- `download_era5` 从 Open-Meteo Archive API 下载日字段并保存到 `era5_daily.csv`；`load_weather_history` 返回按日期索引的字典。
- `capture_weather` 用 Playwright 截取 Weather.com 景德镇 15 日页面，保存截图和日夜湿度证据；`fetch_weather_daypart_humidity` 是湿度接口补充。
- `vision_weather` 调用 `test_bailian_vision.call_vision`，将截图识别为 `WeatherDay` 行，解析日期、天气、温度、降水概率、风向/风速。

### 特征、模型和预测

- `build_feature(day, history, weather)` 输出固定特征向量，包含污染物滞后/滚动统计、温度、温差、降水、风速、风向正余弦、季节、趋势、湿度代理和太阳透过率候选。
- `prepare_matrix` 丢弃缺天气或必需字段缺失的样本；`train_model` 使用加权 ridge，保存目标/特征/系数/残差分位数/`feature_selection` 到模型 JSON。
- `predict_days` 生成三日预测；`interval_for` 使用 PM2.5 q15-q85、O3 q10-q90 残差区间。
- `aqi_from_pollutants`/`pollutant_iaqi` 按污染物断点反算正式 AQI；`synchronize_pollutant_linked_aqi` 在污染物区间最终确定后同步 AQI。

### 正式运行和回顾

`run_evening` 用D-2以前完整日均、D-1日01—17时临时状态和当时天气预测D至D+2，保存不可覆盖 `evening_base`。`run_daily_release` 先用D-1完整日均刷新既有issue的验证字段，再读取D对应base，获取D日最新完整小时状态和最新天气并重新运行同一模型；07时前保存可重复的 `daily_preview`，07时后保存唯一 `daily_release`。同日状态只进入本次特征，不写训练历史；正式Word和短信不由该链生成。人读材料分别集中到 `每日简报归档/<D>/前一日17时预测/` 与 `当日正式预测/`；不可覆盖issue写入 `forecast_data/issue_archive/<D>/`，Weather.com/污染输入等批次证据写入 `forecast_data/运行记录/<D>/<issue_type>/<stamp>/`，验证与天气CSV写入 `forecast_data/ledgers/`。base→release比较只用于当天发布校核，D+1完整实况核验才进入正式准确率评价；实况只更新验证字段，预测点值/区间不回写。旧日期根层JSON、`预测版本`及旧时间目录仍可兼容读取。`forecast_backtest.py` 分组评价base/release并默认排除preview和补建base。

草稿补充：`run_evening` 在简报预览内容和管控材料生成后会同步调用同一草稿写入函数；简报预览是预测内容，不是空气质量回顾。若 `briefing_outputs/(D-1)/briefing_full_text.txt` 已存在则填入回顾，否则在Word中写入待补占位并保留说明，草稿仍可生成。独立 `forecast_system.py draft --reference-date D` 同样先读取前一日17时预测材料和简报预览，回顾TXT存在时自动补入；两条路径均调用 `templates/简报模板/briefing_template.docx`，输出到 `每日简报归档/D/简报草稿/`，自动写入发布日期、年度期号和总期号；草稿必须人工核对，不替代正式发布件。

## 6. 登录和统一下载流

`login_portal.perform_login` -> `private/storage_state.json`；`noise_login` -> `noise_briefing/private/noise_storage_state.json`。这两类会话可跨运行验证/复用。声源平台已退出正式日报流，只能从噪声菜单 `[A] 专项统计 / 旧版工具` 调用；`source_noise_download.py` 通过 `authenticated_source_context` 建立 Browser -> Context -> Page，在同一Context内完成专项Excel导出和类型统计，结果单独进入 `噪声声源专项统计归档`。`download_center.commands` 生成子任务命令，`run_parallel` 让空气质量三项串行、噪声任务与空气队列并行。
