# 全项目生产函数完整索引（AST 自动生成）

> **统计基线**：**37 个生产模块 / 766 个函数**（695 个顶层函数 + 30 个类方法 + 41 个嵌套函数/闭包）。
>
> **生成方式**：`python tools/generate_function_map.py --index-out docs/FUNCTION_INDEX.md`（严格只读，零启发式猜测；文档说明列仅展示源码真实 docstring 首行，无 docstring 时标 `—`）。
>
> **早期架构与调用分析**：见根目录 [FUNCTION_MAP.md](../FUNCTION_MAP.md)。

## `bailian_vision.py`（5 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L22 | `load_bailian_csv` | 顶层 | `(path) -> tuple[str, str]` | 读取百炼导出的键值型 CSV，返回 (api_key, openai_base_url)。 |
| L49 | `parse_json_response` | 顶层 | `(text) -> object` | 兼容模型偶尔附加 Markdown 代码围栏的情况。 |
| L63 | `build_image_data_url` | 顶层 | `(path) -> str` | — |
| L69 | `extract_weather_forecast_from_image` | 顶层 | `(*, api_key, base_url, model, image_path, timeout) -> tuple[object, dict]` | — |
| L141 | `main` | 顶层 | `() -> int` | — |

## `briefing_launcher.py`（43 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L44 | `SuiteTaskResult.succeeded` | 方法 | `() -> bool` | — |
| L48 | `SuiteTaskResult.skipped` | 方法 | `() -> bool` | — |
| L53 | `pause` | 顶层 | `() -> None` | — |
| L57 | `run_python` | 顶层 | `(*arguments, suppress_auto_open) -> int` | — |
| L67 | `run_air_login` | 顶层 | `() -> int` | — |
| L79 | `check_air_session` | 顶层 | `() -> int` | Check the reusable air-platform session without opening a login prompt. |
| L84 | `ensure_air_session` | 顶层 | `() -> int` | Verify and, only when needed, refresh the air-platform session in place. |
| L92 | `require` | 顶层 | `(path, message) -> bool` | — |
| L101 | `login_center` | 顶层 | `() -> int` | — |
| L142 | `configure_forecast_api` | 顶层 | `() -> int` | Configure only the machine-local API key while preserving the bundled model. |
| L208 | `previous_month_same_day` | 顶层 | `(value) -> date` | — |
| L214 | `evening_forecast` | 顶层 | `() -> int` | — |
| L243 | `preview_air_quality_forecast` | 顶层 | `() -> int` | — |
| L289 | `run_morning_forecast_review` | 顶层 | `() -> int` | — |
| L304 | `generate_hourly_weather_workbook` | 顶层 | `() -> int` | Generate the standalone three-day hourly weather workbook for PPT use. |
| L341 | `generate_recap_and_sms` | 顶层 | `(report_date, *, suppress_auto_open) -> int` | 获取昨日数据，生成回顾、区县排名和可独立发布的文字短报。 |
| L366 | `edit_provincial_guidance` | 顶层 | `() -> int` | — |
| L383 | `run_recap_and_sms` | 顶层 | `() -> int` | — |
| L395 | `generate_briefing_draft` | 顶层 | `() -> int` | Generate a Word draft from the existing recap TXT and forecast materials. |
| L421 | `generate_daily_charts` | 顶层 | `() -> int` | — |
| L439 | `find_latest_prepared_weekly_run` | 顶层 | `(report_date) -> Path \| None` | Return the latest successful data-preparation archive for the day. |
| L456 | `prepare_weekly_data_and_offer_generation` | 顶层 | `() -> int` | — |
| L518 | `generate_weekly_charts_from_existing_files` | 顶层 | `() -> int` | — |
| L557 | `download_center` | 顶层 | `() -> int` | — |
| L561 | `noise_briefing` | 顶层 | `() -> int` | — |
| L566 | `ask_suite_report_date` | 顶层 | `() -> date` | Ask once for the business reference date shared by the whole suite. |
| L581 | `_run_directories` | 顶层 | `(root, report_date) -> set[Path]` | — |
| L588 | `_newest_new_run` | 顶层 | `(root, report_date, before) -> Path \| None` | — |
| L598 | `generate_short_report_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Fetch the recap data and generate only the standalone text report. |
| L615 | `generate_daily_charts_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Run the existing five-chart CLI with an explicit publication date. |
| L639 | `prepare_noise_status_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Prepare noise compliance status; formal images wait for manual source review. |
| L657 | `generate_weekly_charts_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Run the existing weekly preparation and local generation stages without prompts. |
| L690 | `_execute_suite_task` | 顶层 | `(index, total, label, runner, *, creates_graphs) -> SuiteTaskResult` | — |
| L711 | `_collect_suite_task` | 顶层 | `(label, runner, *, creates_graphs) -> SuiteTaskResult` | Execute one suite task without adding another numbered console section. |
| L736 | `_print_suite_task_status` | 顶层 | `(result, *, indent) -> None` | — |
| L745 | `run_full_suite` | 顶层 | `(report_date, *, include_weekly) -> int` | Run the daily or weekly top-level suite using only existing formal CLIs. |
| L887 | `daily_full_suite` | 顶层 | `() -> int` | — |
| L894 | `weekly_full_suite` | 顶层 | `() -> int` | — |
| L902 | `air_briefing_menu` | 顶层 | `() -> int` | — |
| L926 | `air_briefing_more_menu` | 顶层 | `() -> int` | 放置日常预测以外的补生成和单独更新入口。 |
| L951 | `advanced_menu` | 顶层 | `() -> int` | — |
| L984 | `main_menu` | 顶层 | `() -> int` | — |
| L1022 | `main` | 顶层 | `() -> int` | — |

## `build_advice_library.py`（8 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L26 | `_read_docx_paragraphs` | 顶层 | `(path) -> list[str]` | — |
| L30 | `_find_paragraph_by_prefix` | 顶层 | `(brief_paragraphs, prefix) -> int \| None` | — |
| L37 | `_slice_until` | 顶层 | `(lines, start, stop_prefixes) -> list[str]` | — |
| L50 | `_extract_scenario_tags` | 顶层 | `(text) -> list[str]` | — |
| L64 | `_extract_control_action_tags` | 顶层 | `(text) -> list[str]` | — |
| L80 | `parse_brief` | 顶层 | `(path) -> dict \| None` | — |
| L115 | `build_library` | 顶层 | `(source, output) -> dict` | — |
| L167 | `main` | 顶层 | `() -> int` | — |

## `chart_runtime/noise_calendar_builder/download_noise_rate_samples.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L43 | `download_functional_daily_range` | 顶层 | `(page, start, end, archive) -> Path` | — |
| L59 | `main` | 顶层 | `() -> int` | — |

## `chart_runtime/noise_calendar_builder/refresh_noise_session_manual.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L18 | `main` | 顶层 | `() -> int` | — |

## `city_daily_ledger.py`（17 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L45 | `new_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L55 | `load_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L66 | `save_ledger` | 顶层 | `(path, ledger) -> None` | Atomically replace the ledger after a successful source merge. |
| L73 | `_normalized_values` | 顶层 | `(record) -> dict[str, float \| None]` | — |
| L80 | `merge_city_daily_source` | 顶层 | `(ledger, daily, *, source_kind, source_file, missing_only) -> dict[str, object]` | Merge one raw/reviewed platform export and retain changed-value history. |
| L151 | `find_missing_city_daily_dates` | 顶层 | `(ledger, *, cities, start_date, end_date, source_kind) -> list[date]` | — |
| L176 | `_next_month_review_due` | 顶层 | `(month_start) -> date` | — |
| L182 | `record_pending_monthly_review` | 顶层 | `(ledger, *, month_start, latest_raw_date, source_file) -> dict[str, object]` | Ensure a raw month has an explicit pending-review flag in the ledger. |
| L215 | `has_completed_monthly_review` | 顶层 | `(ledger, *, month_start) -> bool` | — |
| L224 | `monthly_review_refresh_required` | 顶层 | `(ledger, *, month_start, as_of_date) -> bool` | Read the explicit ledger flag; never infer review state from data rows. |
| L241 | `record_completed_monthly_review` | 顶层 | `(ledger, *, month_start, month_end, source_file, city_count, record_origin) -> dict[str, object]` | Write an explicit review completion record after completeness checks. |
| L273 | `sync_city_daily_ledger` | 顶层 | `(path, *, target_date, policy_date, cities, raw_pollutants, download, read...) -> CityDailySyncResult` | — |
| L335 | `materialize_city_daily` | 顶层 | `(ledger, *, cities, start_date, end_date, raw_start) -> dict[str, dict[date, dict[str, float \| None]]]` | Build the effective series using reviewed history and raw recent data. |
| L367 | `apply_manual_corrections` | 顶层 | `(daily, *, target_date, corrections_path, start_date) -> list[dict[str, object]]` | 应用已经由小时原始值核实的人工质控修正，并严格核对原值。 |
| L438 | `import_excel_manual_overrides` | 顶层 | `(*, project_dir, ledger_path, corrections_path, overrides_path, year, work...) -> dict[str, object]` | Read user edits from the annual ledger workbook before source refresh. |
| L499 | `apply_excel_manual_overrides` | 顶层 | `(daily, *, overrides_path, target_date, start_date) -> list[dict[str, object]]` | Apply Excel-managed effective values with the highest priority. |
| L536 | `export_excel_view` | 顶层 | `(*, project_dir, ledger_path, corrections_path, year) -> Path` | Export the persistent JSON ledger as a human-readable annual workbook. |

## `county_daily_ledger.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L14 | `load_county_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L24 | `update_county_ledger` | 顶层 | `(path, *, observation_date, values, source_file) -> dict[str, object]` | Merge raw county PM2.5 values for one day into the ledger atomically. |

## `daily_briefing_lite.py`（11 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L27 | `pause` | 顶层 | `() -> None` | — |
| L31 | `check_project_files_and_runtime` | 顶层 | `() -> bool` | — |
| L45 | `check_saved_air_session_file` | 顶层 | `() -> bool` | — |
| L52 | `run_python` | 顶层 | `(*arguments, suppress_auto_open) -> int` | — |
| L62 | `run_air_login` | 顶层 | `() -> int` | — |
| L79 | `ask_report_date` | 顶层 | `() -> date \| None` | — |
| L91 | `generate_text_brief` | 顶层 | `(report_date, *, suppress_auto_open) -> int` | — |
| L111 | `generate_daily_charts` | 顶层 | `(report_date, *, suppress_auto_open) -> int` | — |
| L122 | `print_result` | 顶层 | `(label, result, output_dir) -> None` | — |
| L129 | `run_daily_suite` | 顶层 | `(report_date) -> int` | — |
| L182 | `main_menu` | 顶层 | `() -> int` | — |

## `daily_ledger_only.py`（4 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L36 | `DailyLedgerOnlyError.__init__` | 方法 | `(problems) -> 未标注` | — |
| L43 | `city_ledger_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L52 | `build_dust_reference_query` | 顶层 | `(*, report_type, start_date, end_date) -> dict[str, object]` | — |
| L68 | `load_ledger_only_materials` | 顶层 | `(*, target_date, year_start, raw_start, prior_year_start, prior_month_star...) -> dict[str, object]` | Load every required local input and report all failures together. |

## `daily_official_validators.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L29 | `validate_province_hourly_qc_export` | 顶层 | `(path, *, target_date, expected_station_names) -> dict[str, object]` | Require every station for the natural-day 01:00--next-day 00:00 window. |
| L110 | `validate_dust_reference_export` | 顶层 | `(path, *, start_date, end_date, structure_parser) -> dict[str, object]` | Validate the exact period and business structure of a cumulative report. |

## `data_paths.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L24 | `system_ledger_root` | 顶层 | `(project_dir) -> Path` | 按传入的 project_dir 解析系统台账目录，供外部项目根目录调用。 |

## `download_center.py`（12 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L49 | `ask_report_date` | 顶层 | `() -> date` | — |
| L60 | `build_subprocess_env` | 顶层 | `() -> dict[str, str]` | — |
| L66 | `build_commands` | 顶层 | `(report_date) -> dict[str, list[str]]` | — |
| L117 | `run_visible` | 顶层 | `(label, command) -> int` | — |
| L131 | `_run_logged` | 顶层 | `(label, command, *, log_dir) -> int` | — |
| L155 | `_run_first_round_parallel` | 顶层 | `(command_map, *, log_dir) -> dict[str, int]` | — |
| L193 | `_retry_failed_tasks` | 顶层 | `(command_map, first_results) -> dict[str, int]` | — |
| L220 | `_print_final_summary` | 顶层 | `(*, first_results, final_results, log_dir) -> None` | — |
| L239 | `run_parallel` | 顶层 | `(report_date) -> int` | Run every business downloader in parallel, then retry failures serially. |
| L267 | `show_menu` | 顶层 | `() -> None` | — |
| L286 | `_dispatch_menu_choice` | 顶层 | `(choice, report_date) -> int` | — |
| L294 | `main` | 顶层 | `() -> int` | — |

## `excel_helpers.py`（5 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L12 | `read_xls_matrix` | 顶层 | `(path) -> list[list[object]]` | 读出首张 BIFF8 工作表，再释放原文件。 |
| L22 | `normalize_official_header` | 顶层 | `(value) -> str` | — |
| L31 | `find_excel_header_row` | 顶层 | `(matrix, required, *, normalize, error_type) -> tuple[int, list[str]]` | 在前 20 行中找首个包含全部必需字段的表头。 |
| L46 | `find_excel_column_index` | 顶层 | `(headers, keys, *, error_type) -> int` | 沿原表头从左到右取首个包含任一候选词的列。 |
| L59 | `parse_hourly_time` | 顶层 | `(value) -> datetime \| None` | 按平台报表的年月日时解析小时，保持分钟、秒不参与统计。 |

## `forecast_2345_replay.py`（6 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L47 | `estimate_wind_from_level` | 顶层 | `(raw) -> tuple[str, float]` | — |
| L56 | `calculate_signed_error` | 顶层 | `(predicted, actual) -> float` | — |
| L61 | `build_weather_replay_rows` | 顶层 | `(model, actuals, weather_payload) -> list[dict]` | — |
| L113 | `summarize` | 顶层 | `(rows, kind) -> dict` | — |
| L133 | `write_workbook` | 顶层 | `(path, summaries, rows, notes) -> None` | — |
| L167 | `main` | 顶层 | `() -> Path` | — |

## `forecast_backtest.py`（22 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L78 | `_error` | 顶层 | `(predicted, actual) -> float \| None` | — |
| L86 | `wmo_condition` | 顶层 | `(code, precipitation) -> str` | — |
| L117 | `wind_direction` | 顶层 | `(value) -> str` | — |
| L122 | `load_actual_snapshot` | 顶层 | `(reference, output_dir) -> tuple[list[dict], Path, str]` | — |
| L133 | `load_template_baseline` | 顶层 | `(path) -> dict[date, dict]` | — |
| L163 | `build_history_baseline` | 顶层 | `(actuals, target_days) -> dict[date, dict]` | — |
| L175 | `build_history_baseline → average` | 嵌套 | `(rows, key) -> float \| None` | — |
| L189 | `build_baselines` | 顶层 | `(actuals, target_days, template_path) -> tuple[dict[date, dict], list[dict]]` | — |
| L203 | `apply_baselines` | 顶层 | `(rows, baseline_by_day) -> None` | — |
| L226 | `restore_weather_day_from_archive` | 顶层 | `(row) -> WeatherDay` | — |
| L240 | `detail_row` | 顶层 | `(group, publication, lead, prediction, actual, weather_source, issue_id, i...) -> dict` | — |
| L306 | `replay_archived_weather` | 顶层 | `(actuals, model) -> list[dict]` | — |
| L334 | `compare_published_forecasts` | 顶层 | `(actuals) -> list[dict]` | — |
| L381 | `release_improvement_summaries` | 顶层 | `(rows) -> list[dict]` | — |
| L430 | `fetch_historical_forecast` | 顶层 | `(start, end) -> tuple[dict[date, WeatherDay], dict]` | — |
| L496 | `replay_recent_weather_proxy` | 顶层 | `(actuals, model, weather_by_day, start, end) -> list[dict]` | — |
| L524 | `summarize` | 顶层 | `(rows) -> list[dict]` | — |
| L558 | `_write_sheet` | 顶层 | `(workbook, title, rows, fields) -> None` | — |
| L580 | `write_workbook` | 顶层 | `(path, summaries, published, archived, proxy, baselines, notes) -> None` | — |
| L610 | `_summary_text` | 顶层 | `(summaries, group, lead) -> str` | — |
| L625 | `run` | 顶层 | `(reference, start, baseline_xlsx) -> Path` | — |
| L718 | `build_argument_parser` | 顶层 | `() -> argparse.ArgumentParser` | — |

## `forecast_system.py`（203 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L201 | `WeatherDay.temp_mean` | 方法 | `() -> float` | — |
| L205 | `WeatherDay.humidity_mean` | 方法 | `() -> float \| None` | — |
| L213 | `WeatherDay.estimated_cloud_cover` | 方法 | `() -> float` | — |
| L219 | `WeatherDay.estimated_solar` | 方法 | `() -> float` | — |
| L223 | `WeatherDay.solar_for_model` | 方法 | `() -> float` | — |
| L343 | `estimate_cloud_cover` | 顶层 | `(condition, precipitation_probability, humidity_mean) -> float` | 用可获得的日预报字段稳定估算平均云覆盖率，返回0—100%。 |
| L352 | `estimate_cloud_cover → condition_cloud` | 嵌套 | `(part) -> float` | — |
| L374 | `estimate_daily_solar` | 顶层 | `(day, cloud_cover) -> float` | 按FAO-56天文辐射与估算云量换算日短波辐射（MJ/m²）。 |
| L399 | `solar_transmittance` | 顶层 | `(day, solar_mj_m2) -> float` | 将日辐射归一为晴空可达辐射比例，避免与温度、季节特征重复计入。 |
| L410 | `write_json` | 顶层 | `(path, value) -> None` | — |
| L415 | `read_json` | 顶层 | `(path) -> object` | — |
| L421 | `_write_forecast_file_atomically` | 顶层 | `(path, *, encoding, newline, overwrite) -> 未标注` | — |
| L442 | `forecast_ledger_path` | 顶层 | `(filename) -> Path` | 内部台账写入forecast_data；首次使用时兼容迁移旧总根目录台账。 |
| L452 | `project_archive_path` | 顶层 | `(path) -> str` | 归档元数据优先保存项目相对路径，项目外路径才保存绝对路径。 |
| L461 | `forecast_run_directory` | 顶层 | `(publication, issue_type, stamp) -> Path` | — |
| L465 | `load_settings` | 顶层 | `(path) -> dict` | — |
| L472 | `make_issue_id` | 顶层 | `(issue_type, issue_time) -> str` | — |
| L476 | `annotate_issue_predictions` | 顶层 | `(predictions, *, issue_id, issue_type, issue_time, source_issue_id, observ...) -> None` | — |
| L505 | `issue_directories` | 顶层 | `(output_dir) -> list[Path]` | 返回新内部台账和旧日级台账目录；新记录只写前者。 |
| L517 | `save_immutable_issue` | 顶层 | `(output_dir, payload) -> Path` | — |
| L535 | `load_evening_base_issue` | 顶层 | `(reference) -> tuple[dict, Path]` | — |
| L577 | `find_issues` | 顶层 | `(output_dir, issue_type) -> list[tuple[Path, dict]]` | — |
| L600 | `daily_release_result_path` | 顶层 | `(publication, archive_root, run_root) -> Path` | 返回新运行记录中的正式结果，兼容整理前的两种快捷文件。 |
| L626 | `weather_snapshot_id` | 顶层 | `(weather) -> str` | — |
| L632 | `_forecast_actual_map` | 顶层 | `(pollution) -> dict[str, dict]` | — |
| L636 | `_verification_value` | 顶层 | `(value, digits) -> float \| str` | — |
| L641 | `verification_interval_hit` | 顶层 | `(actual, low, high) -> str` | — |
| L648 | `_verification_error` | 顶层 | `(predicted, actual) -> float \| str` | — |
| L655 | `_verification_improvement` | 顶层 | `(release_error, base_error) -> str` | — |
| L665 | `_normalize_primary_pollutants` | 顶层 | `(value) -> set[str]` | — |
| L670 | `_category_verification_hit` | 顶层 | `(predicted, actual) -> str` | — |
| L678 | `_primary_verification_hit` | 顶层 | `(predicted, actual) -> str` | — |
| L686 | `_actual_classification` | 顶层 | `(actual, target) -> tuple[str, str]` | — |
| L698 | `_forecast_ledger_row` | 顶层 | `(*, reference, generated_at, revision, predicted, actual, issue_id, issue_...) -> dict[str, object]` | — |
| L791 | `_write_forecast_csv` | 顶层 | `(path, rows) -> None` | — |
| L802 | `archive_weather_forecast` | 顶层 | `(*, reference, generated_at, revision, weather, evidence_dir) -> tuple[Path, Path]` | 保存正式运行时实际使用的天气文字与数值气象输入。 |
| L888 | `_refresh_verification_rows` | 顶层 | `(rows, pollution) -> list[dict[str, object]]` | 只更新实况、误差与比较字段，历史预测字段保持原值。 |
| L945 | `refresh_forecast_verification_ledger` | 顶层 | `(pollution, ledger_path) -> tuple[list[dict[str, object]], Path]` | 取得新实况后核验既有预测；没有实况的目标日保持空白。 |
| L960 | `update_forecast_verification_ledger` | 顶层 | `(*, reference, generated_at, predictions, pollution, issue_id, issue_type,...) -> tuple[int, list[dict[str, object]], Path]` | 追加不可变预测字段，并用已形成城市日均回填验证字段。 |
| L1017 | `_stable_residual_correction` | 顶层 | `(values, *, minimum_samples, window, cap) -> dict[str, object]` | 判断「实测-校正前预测」是否形成稳定偏差。 |
| L1087 | `estimate_operational_bias_corrections` | 顶层 | `(*, reference, pollution, model, ledger_path, leads, minimum_samples, window) -> dict[str, object]` | 仅使用预测起点之前已可获得的正式预报残差计算运行期校正。 |
| L1166 | `parse_excel_date` | 顶层 | `(value, epoch) -> date \| None` | — |
| L1182 | `parse_finite_number` | 顶层 | `(value) -> float \| None` | — |
| L1190 | `import_pollution_xlsx` | 顶层 | `(source, output) -> list[dict]` | 从历史总表导入景德镇城市日均；按城市代码定位，避免乱码表头影响。 |
| L1224 | `load_pollution` | 顶层 | `(path) -> list[dict]` | — |
| L1238 | `save_pollution` | 顶层 | `(rows, path) -> None` | — |
| L1247 | `read_portal_city_daily_rows` | 顶层 | `(path) -> list[dict]` | 读取城市日均平台导出中的景德镇行。 |
| L1278 | `append_latest_portal_days` | 顶层 | `(reference, history_path) -> list[dict]` | 把昨日回顾下载的新城市日均追加到模型历史；既有基线日期绝不覆盖。 |
| L1297 | `briefing_city_daily_candidates` | 顶层 | `(folder) -> list[Path]` | 在新“下载数据”目录或旧版外层目录中定位城市日均实况文件。 |
| L1312 | `prepare_evening_pollution_context` | 顶层 | `(*, run_day, output_dir, state_path, show_browser, history_path, cutoff_ho...) -> tuple[list[dict], dict, dict]` | 刷新近期完整日均，并形成运行日截至指定小时的临近代理值。 |
| L1477 | `import_platform_exports` | 顶层 | `(folder, output) -> list[dict]` | 合并平台逐年导出的城市日均 .xls/.xlsx，并进行日期完整性审计。 |
| L1488 | `import_platform_exports → accept` | 嵌套 | `(values, epoch, source, compact) -> None` | — |
| L1581 | `download_era5` | 顶层 | `(start, end, output) -> list[dict]` | 经 Open-Meteo Archive API 获取 ERA5 日数据，无需 CDS 账号。 |
| L1640 | `load_weather_history` | 顶层 | `(path) -> dict[str, dict]` | — |
| L1650 | `circular_direction` | 顶层 | `(value) -> tuple[float, float]` | — |
| L1658 | `_legacy_model_wind_bearing` | 顶层 | `(text) -> float \| None` | — |
| L1670 | `build_feature` | 顶层 | `(day, history, weather) -> list[float]` | — |
| L1673 | `build_feature → lag` | 嵌套 | `(key, n) -> float` | — |
| L1676 | `build_feature → rolling` | 嵌套 | `(key, n) -> float` | — |
| L1715 | `weighted_ridge` | 顶层 | `(x, y, weights, alpha) -> np.ndarray` | — |
| L1724 | `prepare_matrix` | 顶层 | `(pollution, weather_by_date) -> 未标注` | — |
| L1745 | `train_model` | 顶层 | `(pollution_path, weather_path, model_path) -> dict` | — |
| L1869 | `train_model → mean_tail` | 嵌套 | `(n) -> float` | — |
| L1914 | `kz_filter` | 顶层 | `(values, window, iterations) -> np.ndarray` | 边缘采用有效样本归一化的 KZ(m,k) 反复移动平均。 |
| L1927 | `trend_analysis` | 顶层 | `(pollution_path, weather_path, output_dir) -> dict` | — |
| L2082 | `initialize_forecast_data_and_model` | 顶层 | `(args) -> None` | — |
| L2121 | `local_chromium_executable` | 顶层 | `() -> Path \| None` | — |
| L2133 | `launch_chromium` | 顶层 | `(playwright, *, headless, args) -> 未标注` | — |
| L2143 | `_dismiss_weather_overlays` | 顶层 | `(page) -> None` | — |
| L2161 | `_stack_png_cards` | 顶层 | `(cards, target) -> Path \| None` | — |
| L2185 | `capture_weather` | 顶层 | `(output, show_browser, forecast_reference) -> Path` | — |
| L2352 | `extract_humidity_from_weather_detail` | 顶层 | `(text) -> tuple[float \| None, float \| None]` | 从Weather.com单日展开文本中读取白天、夜间相对湿度。 |
| L2365 | `extract_wind_speed_range_from_weather_detail` | 顶层 | `(text) -> tuple[float \| None, float \| None]` | 读取Weather.com详情文字中的持续风速范围（km/h）。 |
| L2382 | `build_daypart_humidity_records` | 顶层 | `(payload, reference) -> list[dict]` | 把Weather.com 15日预报的日夜字段整理为逐日湿度记录。 |
| L2448 | `fetch_weather_daypart_humidity` | 顶层 | `(reference) -> tuple[list[dict], dict]` | — |
| L2465 | `combine_humidity_records` | 顶层 | `(primary, fallback) -> list[dict]` | 页面展开结果优先，接口仅补页面缺少的日期或日夜字段。 |
| L2484 | `merge_weather_humidity` | 顶层 | `(rows, humidity_path) -> dict[str, object]` | 按规范化日期把页面展开区湿度并入视觉识别的逐日天气。 |
| L2543 | `copy_weather_humidity_evidence` | 顶层 | `(source_dir, destination_dir) -> None` | — |
| L2561 | `parse_weather_date` | 顶层 | `(label, reference) -> date` | — |
| L2573 | `weather_rows_with_audit_from_vision_raw` | 顶层 | `(raw, reference) -> tuple[list[WeatherDay], dict]` | — |
| L2650 | `weather_rows_from_vision_raw` | 顶层 | `(raw, reference) -> list[WeatherDay]` | — |
| L2655 | `extract_weather_days_and_audit_from_image` | 顶层 | `(image, api_csv, model, reference) -> tuple[list[WeatherDay], dict]` | — |
| L2668 | `serialize_weather_days` | 顶层 | `(weather) -> list[dict]` | — |
| L2689 | `restore_weather_days_from_rows` | 顶层 | `(rows) -> list[WeatherDay]` | — |
| L2708 | `capture_weather_com_hourly_screenshot` | 顶层 | `(output, show_browser) -> Path` | — |
| L2748 | `_round_int_or_none` | 顶层 | `(value) -> int \| None` | — |
| L2759 | `_parse_weather_com_time` | 顶层 | `(value) -> datetime \| None` | — |
| L2774 | `_empty_hourly_grid` | 顶层 | `(start, days) -> dict[date, dict[int, HourlyWeatherPoint]]` | — |
| L2784 | `fetch_weather_com_hourly_points` | 顶层 | `(start, days, evidence_dir) -> dict[date, dict[int, HourlyWeatherPoint]]` | — |
| L2830 | `accuweather_cardinal_to_chinese` | 顶层 | `(value) -> str` | — |
| L2842 | `wind_direction_degrees` | 顶层 | `(value) -> float \| None` | Convert Chinese or AccuWeather compass text to a north-based bearing. |
| L2851 | `_accuweather_hour_label_to_hour` | 顶层 | `(label) -> int \| None` | — |
| L2861 | `parse_accuweather_hourly_winds` | 顶层 | `(text) -> dict[int, str]` | — |
| L2885 | `_accuweather_day_index` | 顶层 | `(target, today) -> int` | — |
| L2893 | `fetch_accuweather_hourly_winds` | 顶层 | `(target, evidence_dir, show_browser) -> dict[int, str]` | — |
| L2951 | `collect_hourly_weather` | 顶层 | `(start, evidence_dir, days, show_browser) -> list[HourlyWeatherPoint]` | — |
| L3012 | `collect_two_day_hourly_weather` | 顶层 | `(start, evidence_dir, show_browser) -> list[HourlyWeatherPoint]` | Compatibility wrapper for callers that explicitly need only two days. |
| L3022 | `_circular_wind_span_degrees` | 顶层 | `(bearings) -> float \| None` | Return the smallest arc containing all bearings, so north crossing is handled. |
| L3037 | `hourly_wind_calibration` | 顶层 | `(points) -> dict[str, object]` | Confirm Weather.com's daytime candidate with daytime hourly evidence. |
| L3094 | `apply_hourly_wind_calibration` | 顶层 | `(weather_days, reference, hourly_points) -> dict[str, object]` | Apply the three-day hourly calibration only to Weather.com candidate days. |
| L3136 | `_cell_value_or_blank` | 顶层 | `(value) -> object` | — |
| L3140 | `_hourly_weather_day_layouts` | 顶层 | `(sheet) -> list[dict[str, object]]` | Find day blocks from the template instead of relying on fixed row numbers. |
| L3163 | `_append_hourly_weather_day_block` | 顶层 | `(sheet, layouts) -> dict[str, object]` | Clone the last detected day block so a two-day template becomes three-day. |
| L3222 | `write_hourly_weather_workbook` | 顶层 | `(template, output, points, start, days) -> Path` | — |
| L3285 | `hourly_weather_markdown` | 顶层 | `(points, start) -> str` | — |
| L3336 | `generate_hourly_weather_material` | 顶层 | `(start, output_dir, *, show_browser, template) -> tuple[list[HourlyWeatherPoint], Path, Path]` | Create the PPT hourly workbook and the evidence kept beside it. |
| L3368 | `hourly_weather_material_date` | 顶层 | `(now) -> date` | Return the report-material date using the 10:00 local operational cutoff. |
| L3381 | `run_hourly_weather` | 顶层 | `(args) -> Path` | — |
| L3404 | `model_predict` | 顶层 | `(model, feature) -> dict[str, float]` | — |
| L3441 | `interval_for` | 顶层 | `(model, key, center) -> tuple[int, int]` | — |
| L3464 | `pollutant_iaqi` | 顶层 | `(concentration, pollutant, forecast_day) -> int` | 按预报日期适用的HJ 633分段线性插值，并依标准向上进位取整。 |
| L3494 | `aqi_from_pollutants` | 顶层 | `(pm25, o3, forecast_day) -> tuple[int, str]` | — |
| L3506 | `display_primary_pollutant` | 顶层 | `(value) -> str` | 简报首要污染物栏使用中文“臭氧”，内部仍保留O3便于规则判断。 |
| L3511 | `display_air_quality_category` | 顶层 | `(value) -> str` | 空气质量跨等级使用减号；数字区间仍使用范围号。 |
| L3516 | `apply_pollutant_linked_aqi` | 顶层 | `(row) -> None` | — |
| L3532 | `synchronize_pollutant_linked_aqi` | 顶层 | `(rows) -> None` | Recalculate AQI fields after pollutant intervals reach their final form. |
| L3538 | `similar_forecast_weather` | 顶层 | `(left, right) -> bool` | — |
| L3553 | `smooth_similar_day_ranges` | 顶层 | `(rows) -> None` | 相邻日气象和模型中心都接近时，共用一个稳健区间，避免无意义的小幅跳动。 |
| L3575 | `predict_days` | 顶层 | `(model, pollution, weather_days, count, operational_corrections, replace_l...) -> list[dict]` | — |
| L3655 | `build_same_day_proxy` | 顶层 | `(run_day, partial, *, period_label) -> dict` | — |
| L3673 | `predict_days_from_daily_observations` | 顶层 | `(*, model, pollution, weather_days, run_day, partial, count, operational_c...) -> tuple[list[dict], dict]` | 以D-1完整日均加D日上午最新小时状态，重新预测D、D+1、D+2。 |
| L3715 | `predict_days_from_evening_observations` | 顶层 | `(*, model, pollution, weather_days, run_day, partial, count, operational_c...) -> tuple[list[dict], dict]` | 以前一日完整日均加当日17时临时值预测次日起三天。 |
| L3759 | `weather_cn` | 顶层 | `(condition) -> str` | — |
| L3780 | `variable_light_wind` | 顶层 | `(row) -> bool` | “微风且风向多变”仅在前三天逐小时校核确认后写入。 |
| L3786 | `diffusion_text` | 顶层 | `(row) -> str` | — |
| L3798 | `wind_direction_text` | 顶层 | `(value, *, allow_variable) -> str` | — |
| L3811 | `wind_force_text` | 顶层 | `(wind_kmh) -> str` | 把 Weather.com 的持续风速转换成简报常用的风力等级范围。 |
| L3831 | `format_forecast_sentence` | 顶层 | `(row) -> str` | — |
| L3858 | `meteorological_outlook` | 顶层 | `(weather_days, *, suppress_overview) -> str` | 把7天逐日数据合并为“总述＋连续天气过程”的业务会商表述。 |
| L3866 | `meteorological_outlook → regime` | 嵌套 | `(item) -> str` | — |
| L3874 | `meteorological_outlook → range_text` | 嵌套 | `(start, end) -> str` | — |
| L3935 | `previous_weather_is_similar` | 顶层 | `(publication, current) -> bool` | 比较前一日正式归档的重叠预报；高度相似时避免连续两天重复同一总述。 |
| L3960 | `scenario_tags` | 顶层 | `(predictions, weather_days) -> set[str]` | — |
| L3979 | `weather_kind` | 顶层 | `(text) -> str` | — |
| L3994 | `temperature_band` | 顶层 | `(high_c) -> str \| None` | — |
| L4008 | `wind_quadrant` | 顶层 | `(text) -> str \| None` | — |
| L4023 | `wind_strength_band_from_kmh` | 顶层 | `(wind_kmh) -> str` | — |
| L4031 | `historical_wind_strength` | 顶层 | `(text) -> str \| None` | — |
| L4043 | `diffusion_class` | 顶层 | `(text) -> str \| None` | — |
| L4054 | `normalize_advice_diffusion` | 顶层 | `(text, expected_level) -> tuple[str, bool]` | 强制管控建议沿用逐日预报的扩散等级。 |
| L4065 | `current_weather_signature` | 顶层 | `(predictions, weather_days) -> dict` | — |
| L4091 | `historical_weather_signature` | 顶层 | `(record) -> dict` | — |
| L4110 | `weather_similarity` | 顶层 | `(current, historical) -> tuple[float, dict]` | — |
| L4130 | `match_historical_advice` | 顶层 | `(publication, predictions, weather_days, library_path) -> tuple[set[str], list[dict]]` | — |
| L4180 | `_call_bailian_chat` | 顶层 | `(api_key, base_url, payload, *, timeout, label) -> 未标注` | — |
| L4193 | `_bailian_content` | 顶层 | `(body) -> str` | — |
| L4200 | `call_advice_llm` | 顶层 | `(api_csv, model, publication, predictions, weather_days, tags, matches, fa...) -> tuple[str, dict]` | — |
| L4315 | `load_provincial_guidance` | 顶层 | `(publication, path) -> tuple[str \| None, dict]` | — |
| L4340 | `generate_control_advice` | 顶层 | `(publication, predictions, weather_days, *, api_key_csv, llm_model, provin...) -> tuple[str, str, dict]` | — |
| L4457 | `calculate_issue_numbers` | 顶层 | `(publication) -> tuple[int, int]` | — |
| L4465 | `publication_metadata` | 顶层 | `(publication) -> dict[str, int \| str]` | Return the single authoritative publication date and issue calculation. |
| L4476 | `estimate_daily_cost` | 顶层 | `(usage, model, advice_usage, advice_model) -> dict` | — |
| L4514 | `xml_paragraph_text` | 顶层 | `(paragraph) -> str` | — |
| L4518 | `ensure_xml_western_font` | 顶层 | `(text_node) -> None` | — |
| L4534 | `new_xml_text_run` | 顶层 | `(template_run, text, *, degree_celsius, subscript, bold) -> 未标注` | — |
| L4575 | `rich_text_segments` | 顶层 | `(text, *, bold_conclusion) -> list[tuple[str, dict]]` | — |
| L4604 | `set_xml_paragraph_text` | 顶层 | `(paragraph, text, *, bold_conclusion) -> None` | — |
| L4623 | `set_xml_table_range_text` | 顶层 | `(paragraph, text) -> None` | 填充表格数值范围，并显式沿用模板的Times西文字体。 |
| L4630 | `replace_xml_numeric_tokens` | 顶层 | `(paragraph, values) -> None` | — |
| L4662 | `xml_paragraphs_after_heading` | 顶层 | `(paragraphs, heading, count) -> list` | — |
| L4672 | `keep_heading_with_next` | 顶层 | `(paragraphs, heading) -> None` | 避免业务标题孤立在页尾；不改变字体、段距或元素顺序。 |
| L4692 | `start_heading_on_new_page` | 顶层 | `(paragraphs, heading) -> None` | 模板第二部分固定从新页开始，避免标题孤立在第一页页尾。 |
| L4712 | `generate_docx` | 顶层 | `(template, output, predictions, weather_days, publication, advice_intro, a...) -> Path` | — |
| L4795 | `compose_sms` | 顶层 | `(publication, full_text) -> str` | — |
| L4833 | `write_sms_from_existing_recap` | 顶层 | `(publication, *, project_dir, archive_root) -> Path` | 只读取已有回顾结果并生成文字短报，不访问平台、天气网站或大模型。 |
| L4895 | `copy_daily_recap_outputs` | 顶层 | `(recap_dir, destination) -> list[str]` | 把简报计算结果放在每日简报归档外层，和原始下载件分开。 |
| L4908 | `copy_daily_downloads` | 顶层 | `(recap_dir, destination) -> list[str]` | 只归档平台下载件；兼容新旧两种briefing_outputs目录结构。 |
| L4932 | `degrees_to_wind_direction` | 顶层 | `(value) -> str` | — |
| L4939 | `apply_open_meteo_prediction_weather` | 顶层 | `(rows, reference, evidence_dir, days) -> dict` | 写入模型专用气象量；绝不覆盖Weather.com简报字段。 |
| L4991 | `apply_open_meteo_prediction_weather → values` | 嵌套 | `(key) -> list[float]` | — |
| L5078 | `archived_weather_for_preview` | 顶层 | `(target, source_date) -> tuple[list[WeatherDay], str, Path, Path] \| None` | — |
| L5135 | `era5_weather_for_preview` | 顶层 | `(target) -> tuple[list[WeatherDay], str, None, None]` | — |
| L5171 | `load_preview_weather` | 顶层 | `(target, source_date) -> tuple[list[WeatherDay], str, Path \| None, Pat...` | — |
| L5183 | `preview_comparison` | 顶层 | `(predictions, pollution) -> list[dict]` | — |
| L5202 | `run_preview` | 顶层 | `(args) -> Path` | — |
| L5359 | `write_readable_forecast_summary` | 顶层 | `(output_dir, *, reference, generated_at, revision, rows) -> tuple[Path, Path]` | — |
| L5394 | `write_evening_pollution_result` | 顶层 | `(output_dir, *, reference, predictions, generated_at) -> Path` | 输出供业务人员查看的真正预测结果；不混入气象文字或内部模型字段。 |
| L5422 | `prepare_forecast_weather` | 顶层 | `(run_dir, reference, settings, *, weather_image, show_browser) -> tuple[list[WeatherDay], dict, str]` | — |
| L5447 | `run_evening` | 顶层 | `(args) -> Path` | — |
| L5802 | `forecast_comparison_interval` | 顶层 | `(value) -> tuple[float, float] \| None` | — |
| L5809 | `compare_release_to_base` | 顶层 | `(base_rows, release_rows) -> dict` | — |
| L5898 | `verification_text_for_target` | 顶层 | `(rows, target) -> str` | — |
| L5923 | `_human_number` | 顶层 | `(value) -> str` | — |
| L5932 | `_human_range` | 顶层 | `(value) -> str` | — |
| L5938 | `release_comparison_lines` | 顶层 | `(comparison) -> list[str]` | — |
| L5957 | `release_revision_recommendation` | 顶层 | `(comparison) -> str` | — |
| L5985 | `write_briefing_ai_prompt` | 顶层 | `(output_dir, predictions, weather_days) -> Path` | — |
| L6166 | `generate_briefing_preview_with_llm` | 顶层 | `(*, prompt_path, three_day_image, seven_day_image, output_dir, api_key_csv...) -> tuple[Path, dict]` | 用完整提示词和两张天气图生成可直接粘贴的简报预览TXT。 |
| L6372 | `generate_historical_control_advice_with_llm` | 顶层 | `(*, preview_path, match_record_path, output_dir, api_key_csv, model) -> tuple[Path, Path, dict]` | 用基本预览和历史匹配记录，单独生成供人工审核的具体管控部分。 |
| L6543 | `copy_weather_publication_images` | 顶层 | `(source_dir, output_dir) -> list[Path]` | — |
| L6557 | `write_daily_release_report` | 顶层 | `(output_dir, *, reference, predictions, comparison, observation_cutoff, ve...) -> Path` | — |
| L6610 | `_write_daily_release_materials` | 顶层 | `(issue_path, payload, run_dir, result_dir, forecast_text) -> Path` | — |
| L6652 | `_recover_daily_release` | 顶层 | `(reference, output_dir, issue_path, payload) -> Path` | — |
| L6690 | `run_daily_release` | 顶层 | `(args, reference) -> Path` | — |
| L6722 | `_generate_daily_forecast` | 顶层 | `(args, reference, output_dir, now, issue_type, cutoff_hour) -> Path` | — |
| L6889 | `run_daily` | 顶层 | `(args) -> Path` | — |
| L6894 | `run_sms` | 顶层 | `(args) -> Path` | — |
| L6905 | `_draft_recap_source` | 顶层 | `(publication) -> Path` | Find the generated recap TXT without downloading or recalculating data. |
| L6921 | `_draft_advice_material` | 顶层 | `(publication, evening, *, material_dir) -> tuple[str, str]` | Read the already-reviewed evening advice materials for the Word draft. |
| L6955 | `write_briefing_draft` | 顶层 | `(publication, evening, evening_path, *, recap_text, recap_source, advice_i...) -> Path` | Write a Word draft from prepared text and prediction materials without side effects. |
| L7026 | `run_draft` | 顶层 | `(args) -> Path` | Generate a human-reviewable Word draft from existing TXT and evening materials. |
| L7058 | `build_argument_parser` | 顶层 | `() -> argparse.ArgumentParser` | — |
| L7113 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_briefing.py`（27 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L127 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L172 | `parse_number` | 顶层 | `(value) -> float \| None` | — |
| L185 | `parse_exported_date` | 顶层 | `(value) -> date \| None` | — |
| L195 | `rank_eq` | 顶层 | `(value, peers, *, ascending) -> int` | 实现 Excel RANK.EQ；并列值排名相同，后续名次留空档。 |
| L202 | `round_pm25_mean` | 顶层 | `(values) -> float` | 按原 Excel 模板的“五成双”规则把 PM2.5 均值修约到一位。 |
| L211 | `round_excel_one` | 顶层 | `(value) -> float` | 复现 Excel ROUND(value, 1)，用于优良率等普通一位小数。 |
| L216 | `aqi_category` | 顶层 | `(aqi) -> str` | — |
| L231 | `validate_portal_page` | 顶层 | `(page, response, page_name, expected_selector) -> None` | Reject login redirects and the portal's HTTP-200 Page500 error immediately. |
| L250 | `validate_export_url` | 顶层 | `(export_url, *, start_date, end_date, national_codes, verity_state, ns_type) -> None` | — |
| L278 | `download_city_daily_data` | 顶层 | `(*, state_path, output_dir, start_date, end_date, expected_stations, show_...) -> tuple[Path, list[dict[str, str]]]` | — |
| L421 | `validate_county_export_url` | 顶层 | `(export_url, *, target_date, station_codes) -> None` | — |
| L445 | `download_county_daily_data` | 顶层 | `(*, state_path, output_dir, target_date, show_browser) -> tuple[Path, list[dict[str, str]]]` | 下载景德镇四区县日均浓度；站点范围为十五五国控＋省控。 |
| L663 | `read_city_records` | 顶层 | `(workbook_path, *, start_date, end_date) -> dict[str, list[Observation]]` | — |
| L687 | `read_baseline_records` | 顶层 | `(workbook_path, *, start_date, end_date) -> dict[str, list[Observation]]` | 读取“数据源各地市”工作表；按固定城市代码与列位置读取，绕开旧文件乱码表头。 |
| L727 | `read_briefing_city_daily` | 顶层 | `(workbook_path, *, start_date, end_date) -> dict[str, dict[date, dict[str, float \| None]]]` | 校验同一报表的重复城市日值。未读取的 O₃ 由台账合并时保留。 |
| L746 | `ledger_daily_to_city_records` | 顶层 | `(daily) -> dict[str, list[Observation]]` | — |
| L758 | `merge_reviewed_baseline` | 顶层 | `(portal, baseline, *, replace_through) -> tuple[dict[str, list[Observation]], date \| None]` | 审核段可采用人工维护总表，原始段始终保留平台新值。 |
| L783 | `current_year_source_periods` | 顶层 | `(end_date, *, policy_date) -> tuple[tuple[date, date] \| None, tuple[date, d...` | 返回简报累计值的审核段和原始段。 |
| L799 | `read_county_summaries` | 顶层 | `(workbook_path) -> list[CountySummary]` | — |
| L827 | `calculate_summaries` | 顶层 | `(records, *, start_date, end_date) -> list[CitySummary]` | — |
| L907 | `format_concentration` | 顶层 | `(value) -> str` | — |
| L911 | `format_city_recap_sentence` | 顶层 | `(target) -> str` | — |
| L922 | `make_county_section` | 顶层 | `(counties) -> str` | — |
| L931 | `build_recap_and_county_text` | 顶层 | `(sentence, counties) -> str` | — |
| L935 | `write_results` | 顶层 | `(*, output_dir, start_date, end_date, stations, summaries, county_stations...) -> None` | — |
| L1024 | `run` | 顶层 | `(args) -> tuple[str, Path]` | — |
| L1218 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_daily_charts.py`（65 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L185 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L261 | `previous_year_date` | 顶层 | `(value) -> date` | 映射到上年同日；闰年2月29日按上年2月28日处理。 |
| L269 | `current_year_daily_periods` | 顶层 | `(target_date, *, policy_date) -> tuple[date \| None, date]` | 计算本年城市日均审核段的截止日和原始段的起始日。 |
| L285 | `new_run_directory` | 顶层 | `(output_root, output_date) -> Path` | — |
| L297 | `daily_download_directory` | 顶层 | `(run_dir) -> Path` | 返回统一下载目录，并兼容单次旧归档的“原始下载”命名。 |
| L308 | `normalize_text` | 顶层 | `(value) -> str` | — |
| L326 | `parse_flagged_number` | 顶层 | `(value) -> float \| None` | — |
| L337 | `parse_hourly_heatmap_number` | 顶层 | `(value) -> float \| None` | 只接受平台小时报表中的纯数值，任何带标值均按无效处理。 |
| L353 | `_filled_parent_headers` | 顶层 | `(row) -> list[str]` | — |
| L369 | `_visible_locator` | 顶层 | `(scope, text) -> 未标注` | — |
| L382 | `_click_with_force_fallback` | 顶层 | `(locator, *, timeout) -> None` | — |
| L390 | `_click_first_text` | 顶层 | `(page, labels) -> str` | — |
| L415 | `_report_scopes` | 顶层 | `(page) -> list[Page \| Frame]` | — |
| L419 | `_find_report_scope` | 顶层 | `(page, preferred_url_fragment, require_compare_dates, timeout_seconds) -> Page \| Frame` | — |
| L461 | `_click_comparison_report_tab` | 顶层 | `(page, labels) -> Page \| Frame` | Click the exact county comparison tab and verify its four date fields. |
| L563 | `_select_hourly_tab` | 顶层 | `(page) -> None` | 精确切换到小时值 iframe，避免误用仍留在页面中的五分钟值 iframe。 |
| L584 | `_select_daily_tab` | 顶层 | `(page) -> None` | Switch the station query page to the daily-value report. |
| L609 | `_set_hidden` | 顶层 | `(scope, name, value) -> None` | — |
| L621 | `_wait_for_report_idle` | 顶层 | `(page, scope) -> None` | — |
| L654 | `_set_station_fields` | 顶层 | `(scope, station_codes, station_names) -> None` | — |
| L675 | `_query_and_export` | 顶层 | `(*, page, scope, output_path, start_date, end_date, verity_state, station_...) -> Path` | — |
| L865 | `_open_authenticated_context` | 顶层 | `(state_path, show_browser) -> 未标注` | — |
| L875 | `download_text_report` | 顶层 | `(*, state_path, output_path, parent_labels, report_labels, intermediate_la...) -> Path` | — |
| L903 | `download_text_report → open_report_from_navigation` | 嵌套 | `() -> Page \| Frame` | — |
| L993 | `select_target_stations` | 顶层 | `(national_stations) -> tuple[list[str], list[str]]` | — |
| L1010 | `select_all_national_stations` | 顶层 | `(national_stations) -> tuple[list[str], list[str]]` | 返回全省国控站清单，并阻止重复代码或重复站名进入小时质控。 |
| L1030 | `parse_dust_accumulation` | 顶层 | `(path) -> list[dict[str, float \| int \| str]]` | 解析剔沙同比报表中的 PM2.5 和优良率基础值/对比值。 |
| L1053 | `parse_dust_accumulation → find_column` | 嵌套 | `(parent_key, child_key) -> int` | — |
| L1103 | `parse_city_daily` | 顶层 | `(paths) -> dict[str, dict[date, dict[str, float \| None]]]` | 合并城市日均导出；后出现的文件覆盖同一城市同一天。 |
| L1157 | `apply_city_daily_quality_corrections` | 顶层 | `(daily, *, target_date, corrections_path, start_date) -> list[dict[str, object]]` | 应用已经由小时原始值核实的人工质控修正，并严格核对原值。 |
| L1178 | `target_daily_is_complete` | 顶层 | `(daily, *, target_date) -> bool` | — |
| L1192 | `replace_target_daily_with_reviewed` | 顶层 | `(daily, reviewed_target, *, target_date) -> None` | — |
| L1204 | `assess_city_daily_quality` | 顶层 | `(daily, *, target_date) -> dict[str, object]` | 用近期稳健基线筛查统计日城市日值的异常抬升。 |
| L1295 | `write_city_daily_quality_control` | 顶层 | `(run_dir, report) -> tuple[Path, Path]` | 同时保存机器可读记录和便于业务人员查看的中文摘要。 |
| L1361 | `parse_hourly` | 顶层 | `(path, *, start_date, end_date) -> dict[str, object]` | — |
| L1437 | `parse_partial_hourly_for_forecast` | 顶层 | `(path, *, observation_date, cutoff_hour, minimum_valid_stations, minimum_v...) -> dict[str, object]` | 计算预测使用的当日临时污染物状态代理值。 |
| L1626 | `_station_hourly_qc_spike` | 顶层 | `(value, *, peer_values, neighbor_values) -> tuple[bool, list[str], float \| None, float \| ...` | 识别需复核的孤立数值尖峰，不把结果直接当作无效数据。 |
| L1639 | `_station_hourly_qc_spike → exceeds` | 嵌套 | `(reference) -> bool` | — |
| L1664 | `assess_city_daily_with_station_hours` | 顶层 | `(daily, hourly_path, *, target_date, expected_station_names) -> dict[str, object]` | 用全省国控站自然日01时至次日00时PM2.5交叉核对城市日值。 |
| L1997 | `write_station_hourly_daily_quality_control` | 顶层 | `(run_dir, report) -> tuple[Path, Path]` | 保存站点小时值交叉质控的明细和中文摘要。 |
| L2043 | `apply_pollution_days` | 顶层 | `(rows, daily, *, start_date, end_date) -> None` | — |
| L2069 | `apply_prior_good_rates_from_dust` | 顶层 | `(rows, prior_new_standard_rows) -> None` | 把新标准剔沙累计报表的本期优良率写入上年同期列。 |
| L2092 | `_round_one_half_up` | 顶层 | `(value) -> float` | 模拟 Excel ROUND(..., 1) 的五入规则。 |
| L2097 | `_round_pm25_mean` | 顶层 | `(value) -> float` | 复现原模板 PM2.5 均值的“五成双”修约公式。 |
| L2102 | `_percentage_change_one` | 顶层 | `(current, prior) -> float` | 使用已显示的一位小数计算同比，并按 Excel 规则保留1位。 |
| L2112 | `_difference_one` | 顶层 | `(current, prior) -> float` | 计算两项一位小数指标的差值，并按 Excel 规则保留1位。 |
| L2117 | `build_accumulation_rows_from_daily` | 顶层 | `(daily, prior_new_standard_rows, *, start_date, end_date) -> list[dict[str, float \| int \| str]]` | 复现原 Excel 的累计表计算链。 |
| L2243 | `build_jingdezhen_ganzhou_pm25_difference` | 顶层 | `(daily, *, start_date, end_date) -> dict[str, object]` | 复现模板 Q4：景德镇年累计 PM2.5 总量减赣州累计总量。 |
| L2268 | `build_jingdezhen_ganzhou_pm25_difference → number` | 嵌套 | `(value) -> int \| float` | — |
| L2283 | `write_jingdezhen_ganzhou_pm25_difference` | 顶层 | `(run_dir, payload) -> Path \| None` | — |
| L2342 | `build_daily_rows` | 顶层 | `(daily, *, target_date) -> list[dict[str, float \| str]]` | — |
| L2369 | `load_sample_payload_and_write_note` | 顶层 | `(run_dir) -> tuple[dict[str, object], date]` | — |
| L2380 | `build_payload_from_prepared_daily_data` | 顶层 | `(*, target_date, run_dir, decision_date, reviewed_end, raw_start, daily, h...) -> dict[str, object]` | Build one payload from already prepared data for both online and offline modes. |
| L2540 | `build_live_payload` | 顶层 | `(*, target_date, run_dir, state_path, show_browser, allow_daily_qc_alerts,...) -> dict[str, object]` | — |
| L2652 | `build_live_payload → download_city_update` | 嵌套 | `(**request) -> 未标注` | — |
| L2907 | `build_ledger_only_payload` | 顶层 | `(*, target_date, run_dir, policy_date, allow_daily_qc_alerts) -> dict[str, object]` | Build the daily payload strictly from long-term local data and caches. |
| L3011 | `node_executable` | 顶层 | `() -> str` | — |
| L3018 | `run_daily_chart_builder` | 顶层 | `(payload_path, output_dir, *, output_date, manual_screenshot) -> None` | — |
| L3057 | `run_native_excel_update` | 顶层 | `(payload_path, output_dir, *, output_date) -> tuple[Path, str]` | 用桌面版 Microsoft Excel 更新原模板、重算并原生导出5张图片。 |
| L3134 | `_crop_ranking_content` | 顶层 | `(source) -> Image.Image` | 按实际图表内容收紧排名截图，同时保留少量白色安全边距。 |
| L3177 | `crop_ranking_pngs` | 顶层 | `(output_dir, output_date) -> None` | 收紧正式 Excel 导出的两张排名图，不改变图表纵横比例。 |
| L3191 | `crop_rendered_pngs` | 顶层 | `(output_dir, output_date) -> None` | 裁掉 Excel 表头，并收紧两张排名图的外围空白。 |
| L3217 | `write_manifest` | 顶层 | `(run_dir, payload, sample) -> None` | — |
| L3271 | `run` | 顶层 | `(args) -> Path` | — |
| L3330 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_weekly_charts.py`（69 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L171 | `_CitySnapshotError.__init__` | 方法 | `(path, reason) -> None` | — |
| L195 | `progress` | 顶层 | `(message, *, flush) -> None` | Write optional diagnostic progress without cluttering the launcher UI. |
| L201 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L237 | `resolve_existing_run_dir` | 顶层 | `(path) -> Path` | Normalize the folder used by the manual/offline recovery workflow. |
| L250 | `get_last_completed_sunday` | 顶层 | `(report_date) -> date` | Return the most recent Sunday that finished before the report date. |
| L258 | `previous_year_date` | 顶层 | `(value) -> date` | — |
| L265 | `_calculate_weekly_material_dates` | 顶层 | `(report_date) -> _WeeklyDates` | — |
| L295 | `build_required_weekly_report_filenames` | 顶层 | `(report_date) -> list[tuple[str, str]]` | 按汇报日返回每份周图官方报表的中文用途和文件名，供补数说明和材料检查共用。 |
| L337 | `write_weekly_manual_input_guide` | 顶层 | `(run_dir, report_date) -> None` | — |
| L364 | `_has_valid_download_file_format` | 顶层 | `(candidate_path) -> bool` | Only reuse complete files from an earlier run for the same report date. |
| L386 | `_find_or_reuse_same_day_file` | 顶层 | `(run_dir, filename, read_candidate_data) -> tuple[Path, _Material \| None] \| None` | Return the local path and any data produced while checking the selected file. |
| L394 | `_find_or_reuse_same_day_file → read_candidate` | 嵌套 | `(path) -> tuple[Path, _Material \| None] \| None` | — |
| L439 | `_download_with_retry` | 顶层 | `(label, action) -> 未标注` | Retry only the failed item once; completed items remain on disk. |
| L459 | `require_local_weekly_file` | 顶层 | `(run_dir, filename, validate) -> Path` | — |
| L472 | `_locate_official_report_and_record_source` | 顶层 | `(run_dir, filename) -> _MaterialResult[Path]` | — |
| L485 | `validate_city_daily_range` | 顶层 | `(daily, *, start_date, end_date) -> None` | — |
| L506 | `prepare_city_daily_from_ledger` | 顶层 | `(*, ledger_path, raw_dir, reviewed_period, raw_period, downloader) -> tuple[dict[str, dict[date, dict[str, float \| ...` | Use weekly raw/reviewed source layers without daily manual/effective rules. |
| L618 | `apply_weekly_city_effective_values` | 顶层 | `(daily, *, raw_dir, start_date, target_date, reviewed_period, raw_period, ...) -> tuple[Path, dict[str, object]]` | Apply the same Python correction/Excel priority used by daily charts. |
| L687 | `reuse_historical_national_stations` | 顶层 | `(raw_dir) -> list[dict[str, str]]` | Copy the newest validated national-station selector log into this run. |
| L713 | `_read_local_city_snapshot` | 顶层 | `(raw_dir, *, reviewed_period, raw_period, week_start) -> tuple[Path, dict[str, dict[date, dict[str, fl...` | — |
| L790 | `_load_current_city_daily` | 顶层 | `(*, calendar_raw, calendar_reviewed, run_dir, week_start) -> _MaterialResult[_CityDaily]` | — |
| L797 | `_load_current_city_daily → valid_city_week_cache` | 嵌套 | `(path) -> bool` | The city file must really cover every city/day of the target week. |
| L849 | `_prepare_current_city_daily` | 顶层 | `(*, calendar_raw, calendar_reviewed, calendar_start, cutoff, raw, show_bro...) -> tuple[_MaterialResult[_CityDaily], list[dict[...` | — |
| L871 | `_prepare_current_city_daily → download_missing_city_range` | 嵌套 | `(source_kind, range_start, range_end) -> tuple[Path, list[dict[str, str]]]` | — |
| L927 | `calculate_city_daily_ranks_and_weekly_means` | 顶层 | `(daily, week_start) -> tuple[list[dict[str, Any]], list[dict[str, An...` | — |
| L966 | `build_prior_city_month_cache_query` | 顶层 | `(start_date, end_date) -> dict[str, object]` | — |
| L981 | `_prepare_prior_city_month` | 顶层 | `(*, prior_month_end, prior_month_start, raw, show_browser, state) -> _MaterialResult[Path]` | — |
| L995 | `_prepare_prior_city_month → validate_prior_city_month` | 嵌套 | `(path) -> None` | — |
| L1000 | `_prepare_prior_city_month → download_prior_city_month` | 嵌套 | `(_destination) -> Path` | — |
| L1036 | `extract_calendar_pollutant_values` | 顶层 | `(daily, *, year, month, pollutant, include_leading_days) -> dict[str, float]` | — |
| L1059 | `parse_station_daily` | 顶层 | `(path) -> dict[str, dict[date, float \| None]]` | — |
| L1090 | `validate_station_week_file` | 顶层 | `(path, week_start) -> bool` | Verify a station export before it can be cached or used downstream. |
| L1097 | `validate_station_daily_range` | 顶层 | `(path, *, start_date, end_date) -> dict[str, dict[date, float \| None]]` | Require one official row per station/date, while allowing a real blank value. |
| L1121 | `prepare_station_daily_from_ledger` | 顶层 | `(*, ledger_path, raw_dir, start_date, end_date, downloader, project_dir, e...) -> tuple[dict[str, dict[date, float \| None]], di...` | Use official station daily records locally first and download missing dates only. |
| L1270 | `read_station_daily_run_snapshot` | 顶层 | `(path, *, start_date, end_date) -> dict[str, dict[date, float \| None]] \| None` | — |
| L1313 | `_load_weekly_station_daily` | 顶层 | `(*, cutoff, run_dir, week_start) -> _MaterialResult[_StationDaily]` | — |
| L1349 | `_prepare_weekly_station_daily` | 顶层 | `(*, cutoff, national_stations, raw, show_browser, state, week_start) -> _MaterialResult[_StationDaily]` | — |
| L1363 | `_prepare_weekly_station_daily → download_missing_station_range` | 嵌套 | `(range_start, range_end, destination) -> Path` | — |
| L1372 | `_prepare_weekly_station_daily.<locals>.download_missing_station_range → perform_download` | 嵌套 | `() -> Path` | — |
| L1418 | `build_station_week_payload` | 顶层 | `(rows, week_start) -> tuple[list[dict[str, Any]], list[dict[str, st...` | Build seven station-day rows while preserving legitimate station gaps. |
| L1450 | `load_county_comparison_stations` | 顶层 | `(*, state_path, output_dir, show_browser) -> list[dict[str, str]]` | 读取全省县区同比报表所需的十五五国控＋省控站点。 |
| L1543 | `build_county_comparison_cache_query` | 顶层 | `(start_date, end_date) -> dict[str, object]` | Exact current query identity for the existing county cumulative export. |
| L1563 | `parse_county_comparison` | 顶层 | `(path) -> list[dict[str, Any]]` | Parse the province-wide county comparison export used by the weekly table. |
| L1669 | `_prepare_county_comparison` | 顶层 | `(*, cutoff, raw, show_browser, state) -> _MaterialResult[Path]` | — |
| L1677 | `_prepare_county_comparison → download_county_comparison` | 嵌套 | `(destination) -> Path` | — |
| L1722 | `parse_noise_query_rows` | 顶层 | `(path, source) -> list[dict[str, Any]]` | Parse station-report or noise-query exports into the template A:W schema. |
| L1787 | `parse_noise_query_rows → find_index` | 嵌套 | `(options) -> int \| None` | — |
| L1802 | `parse_noise_query_rows → serialized` | 嵌套 | `(value) -> Any` | — |
| L1816 | `parse_noise_query_rows → station_type_code` | 嵌套 | `(value) -> int \| None` | — |
| L1852 | `merge_noise_records` | 顶层 | `(reviewed_current, raw_current) -> list[dict[str, Any]]` | Merge source segments; raw data wins if an overlap ever occurs. |
| L1868 | `validate_noise_coverage` | 顶层 | `(rows, *, start, end) -> dict[date, list[str]]` | Allow one disconnected site per day; reject broader data loss. |
| L1907 | `noise_file_has_coverage` | 顶层 | `(path, start, end) -> bool` | Return whether a cached weekly noise segment is safe to reuse. |
| L1917 | `calculate_noise_rates` | 顶层 | `(rows, *, cutoff) -> tuple[dict[str, float], dict[str, dict[str, A...` | — |
| L1986 | `run_noise_download` | 顶层 | `(cutoff, run_dir) -> tuple[list[Path], Path]` | — |
| L2059 | `_reuse_weekly_noise` | 顶层 | `(cutoff, run_dir) -> tuple[list[dict[str, Any]], list[str]]` | — |
| L2066 | `_reuse_weekly_noise → read_segment` | 嵌套 | `(path) -> list[dict[str, Any]]` | — |
| L2085 | `_prepare_weekly_noise` | 顶层 | `(cutoff, run_dir) -> _NoiseResult` | — |
| L2107 | `_load_weekly_noise` | 顶层 | `(cutoff, run_dir) -> _NoiseResult` | — |
| L2121 | `build_weekly_sample_payload` | 顶层 | `(report_date) -> dict[str, Any]` | — |
| L2271 | `_assemble_weekly_payload` | 顶层 | `(*, dates, city, prior_month, stations, county, noise) -> dict[str, Any]` | — |
| L2384 | `prepare_weekly_materials_and_build_payload` | 顶层 | `(report_date, run_dir, state, show_browser) -> dict[str, Any]` | — |
| L2437 | `load_weekly_materials_and_build_payload` | 顶层 | `(report_date, run_dir) -> dict[str, Any]` | — |
| L2482 | `check_weekly_materials` | 顶层 | `(report_date, run_dir) -> list[tuple[str, bool, Path]]` | Check the local materials required by the offline chart phase. |
| L2499 | `check_weekly_materials → friendly_label` | 嵌套 | `(filename) -> str` | — |
| L2516 | `check_weekly_materials → is_valid` | 嵌套 | `(path) -> bool` | — |
| L2587 | `check_and_write_weekly_material_status` | 顶层 | `(report_date, run_dir) -> bool` | Print and archive the boundary between preparation and generation. |
| L2610 | `wps_export_powershell_executable` | 顶层 | `() -> str` | 定位仅供 WPS 图像导出使用的 PowerShell 7。 |
| L2636 | `generate_weekly_outputs` | 顶层 | `(run_dir, payload_path) -> None` | Generate XLSX/PNG from the local payload using the mixed renderer. |
| L2714 | `main` | 顶层 | `(argv) -> int` | — |

## `local_file_io.py`（4 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L16 | `write_json_atomically` | 顶层 | `(path, payload) -> None` | 只在完整写好同目录临时文件后才替换正式文件。 |
| L34 | `ledger_write_lock` | 顶层 | `(path) -> Iterator[None]` | 锁定台账的读改写事务，进程退出后系统自动释放。 |
| L46 | `ledger_write_lock → try_lock` | 嵌套 | `() -> 未标注` | — |
| L52 | `ledger_write_lock → try_lock` | 嵌套 | `() -> 未标注` | — |

## `login_portal.py`（30 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L83 | `CaptchaPrediction.auto_submit_threshold` | 方法 | `(disagreement_confidence) -> float` | — |
| L88 | `CaptchaPrediction.can_auto_submit` | 方法 | `(disagreement_confidence) -> bool` | — |
| L96 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L147 | `validate_runtime_options` | 顶层 | `(args) -> None` | — |
| L156 | `load_config` | 顶层 | `(args) -> PortalConfig` | — |
| L175 | `require_credentials` | 顶层 | `(config) -> tuple[str, str]` | — |
| L184 | `is_login_url` | 顶层 | `(url) -> bool` | — |
| L188 | `same_origin` | 顶层 | `(left, right) -> bool` | — |
| L203 | `launch_browser` | 顶层 | `(playwright, *, headless) -> Browser` | — |
| L207 | `create_browser_context` | 顶层 | `(browser, config, *, reuse_state) -> BrowserContext` | — |
| L222 | `page_is_authenticated` | 顶层 | `(page, config) -> bool` | 访问受保护首页；只有可信同源的非登录页才认为会话有效。 |
| L245 | `verify_saved_state` | 顶层 | `(browser, config) -> bool` | — |
| L262 | `validate_login_page` | 顶层 | `(page) -> None` | — |
| L275 | `wait_for_login_javascript` | 顶层 | `(page, timeout_ms) -> None` | — |
| L292 | `_flatten_probability_row` | 顶层 | `(step) -> list[float] \| None` | — |
| L308 | `decode_ctc_probabilities` | 顶层 | `(result) -> tuple[str, tuple[float, ...]]` | 从 ddddocr 1.6.1 的时间步概率中提取字符及逐字符置信度。 |
| L347 | `evaluate_ocr_result` | 顶层 | `(result, *, expected_length, allowed_chars) -> CaptchaPrediction` | — |
| L376 | `combine_captcha_predictions` | 顶层 | `(predictions) -> CaptchaPrediction` | 合并两个本地模型；不一致时采用置信度更高的合格结果。 |
| L422 | `LocalCaptchaSolver.__init__` | 方法 | `(allowed_chars) -> None` | — |
| L441 | `LocalCaptchaSolver.solve` | 方法 | `(image_bytes) -> CaptchaPrediction` | — |
| L458 | `capture_current_captcha` | 顶层 | `(page, timeout_ms) -> CapturedCaptcha` | — |
| L473 | `read_captcha_from_user` | 顶层 | `() -> str` | — |
| L491 | `choose_captcha_value` | 顶层 | `(page, *, mode, minimum_confidence, timeout_ms, manual_callback, solver) -> tuple[str, bool]` | 选择当前验证码；返回验证码和是否由 OCR 自动给出。 |
| L552 | `probe_captcha` | 顶层 | `(browser, config) -> CaptchaPrediction` | 只识别当前验证码，不填写凭据、不触发 POST 登录。 |
| L576 | `read_login_error_text` | 顶层 | `(page) -> str` | — |
| L583 | `is_captcha_error` | 顶层 | `(message) -> bool` | — |
| L588 | `save_state_atomically` | 顶层 | `(context, state_path) -> None` | — |
| L598 | `clear_login_fields_and_save_screenshot` | 顶层 | `(page, state_path) -> Path` | 先清空可见登录字段，再保存本地诊断截图。 |
| L622 | `perform_login` | 顶层 | `(browser, config, *, captcha_mode, captcha_confidence, diagnostic_screenshot) -> None` | — |
| L714 | `main` | 顶层 | `(argv) -> int` | — |

## `noise_briefing/noise_download.py`（37 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L69 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L108 | `make_archive` | 顶层 | `(report_date, output_dir) -> Path` | — |
| L120 | `require_session` | 顶层 | `() -> None` | — |
| L125 | `visible_top_menu_item` | 顶层 | `(page, name) -> 未标注` | 兼容平台样式/ARIA未完整加载时仍可见的顶栏LI。 |
| L143 | `open_authenticated_noise_page` | 顶层 | `(context, archive) -> Page` | — |
| L173 | `save_diagnostics` | 顶层 | `(page, archive, label) -> None` | 失败时只保存页面结构和截图，不保存请求头、Cookie 或登录字段。 |
| L195 | `open_menu_item` | 顶层 | `(page, parent_name, item_name, archive) -> None` | 打开顶栏 hover 子菜单中的指定页面。 |
| L240 | `open_report` | 顶层 | `(page, report_name, archive) -> None` | 进入“数据报表”下的指定报表。 |
| L245 | `open_query` | 顶层 | `(page, query_name, archive) -> None` | 进入“数据查询”下的指定查询页面。 |
| L250 | `click_exact` | 顶层 | `(page, text, archive, label) -> None` | — |
| L262 | `click_tab` | 顶层 | `(page, text, archive, label) -> None` | 点击可见报表页签，避免同名隐藏面板干扰。 |
| L273 | `select_radio` | 顶层 | `(page, group_id, value, archive, label) -> None` | 选择指定 Ant Design 单选按钮。 |
| L289 | `set_visible_date_inputs` | 顶层 | `(page, start, end, archive, label) -> None` | 通过真实日历交互设置日期范围，并核对组件最终值。 |
| L292 | `set_visible_date_inputs → click_day` | 嵌套 | `(target) -> None` | — |
| L309 | `set_visible_date_inputs.<locals>.click_day → month_index` | 嵌套 | `(panel) -> int` | — |
| L353 | `set_year` | 顶层 | `(page, year, archive) -> None` | 设置功能区年报的年份选择器。 |
| L375 | `choose_jdz_seven_sites` | 顶层 | `(page, archive) -> None` | 选择景德镇全部 7 个功能区点；名称取自用户提供的日报截图。 |
| L416 | `choose_all_province_cities` | 顶层 | `(page, archive) -> None` | 在功能区年报的城市树中选择江西省全部11个设区市。 |
| L444 | `export_excel` | 顶层 | `(page, archive, filename) -> Path` | — |
| L446 | `export_excel → visible_button` | 嵌套 | `(text) -> 未标注` | — |
| L453 | `export_excel → wait_until_export_enabled` | 嵌套 | `(seconds) -> bool` | — |
| L514 | `read_export_matrix` | 顶层 | `(path) -> list[tuple[Any, ...]]` | Read platform exports by signature because some .xlsx files are BIFF8/OLE. |
| L534 | `find_missing_station_days` | 顶层 | `(path, *, start, end) -> dict[date, list[str]]` | Return missing Jingdezhen site/day keys from one official export. |
| L584 | `validate_station_range_coverage` | 顶层 | `(path, *, start, end, allow_single_missing_per_day) -> dict[date, list[str]]` | — |
| L603 | `normalize_noise_query_export` | 顶层 | `(source, target) -> Path` | Convert the live noise-query export to the station-report schema. |
| L631 | `normalize_noise_query_export → column` | 嵌套 | `(options) -> int \| None` | — |
| L652 | `normalize_noise_query_export → value_at` | 嵌套 | `(row, name) -> Any` | — |
| L667 | `normalize_noise_query_export → level_and_status` | 嵌套 | `(name, limit) -> tuple[Any, str]` | — |
| L708 | `download_noise_daily_query_range` | 顶层 | `(page, start, end, archive, filename, *, data_type) -> Path` | 从“数据查询→噪声数据查询→日均值”下载景德镇7站数据。 |
| L732 | `download_station_range` | 顶层 | `(page, start, end, archive, filename, *, data_type) -> Path` | — |
| L803 | `download_recent_station_days` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L823 | `download_weekly_compliance_ranges` | 顶层 | `(page, cutoff, archive) -> list[Path]` | 下载周表达标率所需的本年审核段和原始段。 |
| L851 | `download_assessment_ranges` | 顶层 | `(page, report_date, archive) -> list[Path]` | — |
| L859 | `download_assessment_current` | 顶层 | `(page, report_date, archive) -> list[Path]` | — |
| L883 | `download_assessment_previous` | 顶层 | `(page, report_date, archive) -> Path \| None` | — |
| L901 | `download_functional_year` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L915 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/noise_generate.py`（29 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L98 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L117 | `find_one` | 顶层 | `(folder, pattern) -> Path` | — |
| L124 | `read_xlsx_rows` | 顶层 | `(path) -> list[dict[str, Any]]` | — |
| L156 | `read_xlsx_matrix` | 顶层 | `(path) -> list[tuple[Any, ...]]` | — |
| L163 | `write_rows_workbook` | 顶层 | `(rows, path) -> None` | 保存程序实际采用的混合口径明细，便于在 Excel 中人工复核。 |
| L180 | `parse_day` | 顶层 | `(value) -> date` | — |
| L194 | `normalize_status` | 顶层 | `(value) -> str` | — |
| L204 | `merge_current_station_rows` | 顶层 | `(reviewed_rows, raw_recent_rows, cutoff) -> list[dict[str, Any]]` | 合并本年站点日报：最近两日原始，更早日期审核。 |
| L248 | `merge_assessment_station_rows` | 顶层 | `(reviewed_rows, raw_recent_rows, cutoff) -> list[dict[str, Any]]` | 图1与图3共用最近两日原始、更早审核的统一结果。 |
| L258 | `_confirmed_source` | 顶层 | `(value) -> str` | — |
| L265 | `_read_persistent_source_sheet` | 顶层 | `(workbook_path, sheet_name, *, header_row, first_data_row) -> dict[str, str]` | — |
| L309 | `load_persistent_source_map` | 顶层 | `(report_date, ledger_dir) -> dict[str, str]` | 读取全年主台账，再用当前周表的显式填写覆盖同日同站记录。 |
| L332 | `load_source_map` | 顶层 | `(folder, current_day) -> dict[str, str]` | 合并历史台账与当夜结果；本次未取得的当日归因不使用台账顶替。 |
| L365 | `build_weekly_noise_status_payload` | 顶层 | `(station_rows, report_date, source_map) -> dict[str, Any]` | — |
| L412 | `build_annual_noise_ranking_payload` | 顶层 | `(matrix) -> dict[str, Any]` | — |
| L442 | `build_noise_assessment_payload` | 顶层 | `(current_rows, previous_rows, cutoff) -> dict[str, Any]` | — |
| L508 | `_windows_process_ids_by_name` | 顶层 | `(image_name) -> frozenset[int]` | — |
| L546 | `_runtime_state` | 顶层 | `(path, token, powershell_pid) -> dict[str, Any] \| None` | — |
| L564 | `_windows_process_image_name` | 顶层 | `(pid) -> str` | — |
| L597 | `_terminate_exact_excel_process` | 顶层 | `(pid, protected_excel_pids) -> tuple[bool, str]` | 只终止 PowerShell 状态文件明确登记的单个 EXCEL.EXE。 |
| L645 | `_wait_for_process_exit` | 顶层 | `(pid, timeout_seconds) -> bool` | — |
| L654 | `_stop_owned_excel_and_powershell` | 顶层 | `(process, runtime_state_path, runtime_token, protected_excel_pids) -> tuple[str, ...]` | — |
| L685 | `_png_is_complete` | 顶层 | `(path) -> bool` | — |
| L699 | `_artifacts_ready_for_shutdown` | 顶层 | `(workbook_path, image_paths) -> bool` | — |
| L707 | `validate_final_artifacts` | 顶层 | `(workbook_path, image_paths) -> list[str]` | — |
| L731 | `run_excel_updater` | 顶层 | `(command, *, workbook_path, image_paths, runtime_state_path, runtime_token...) -> ExcelUpdateResult` | — |
| L817 | `_matching_noise_workbooks` | 顶层 | `(folder, pattern) -> list[Path]` | — |
| L825 | `find_noise_assessment_files` | 顶层 | `(input_dir, cutoff) -> tuple[Path, Path, Path \| None, Path \| None]` | — |
| L857 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/noise_login.py`（11 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L45 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L53 | `is_logged_in` | 顶层 | `(page) -> bool` | — |
| L74 | `verify_state` | 顶层 | `(browser) -> bool` | — |
| L91 | `read_credentials` | 顶层 | `() -> tuple[str, str]` | — |
| L100 | `find_captcha_image` | 顶层 | `(page) -> 未标注` | Return the image nearest the CAPTCHA input, with safe fallbacks. |
| L119 | `parse_captcha_text` | 顶层 | `(raw) -> tuple[str \| None, str]` | Parse OCR text as an arithmetic expression or four-character code. |
| L170 | `recognize_captcha` | 顶层 | `(page) -> tuple[str \| None, str]` | Recognize either an arithmetic expression or a four-character code. |
| L191 | `refresh_captcha` | 顶层 | `(page) -> None` | — |
| L201 | `focus_console` | 顶层 | `() -> None` | 人工输入前把黑色终端窗口带回前台，避免用户看不到提示。 |
| L212 | `prompt_for_captcha` | 顶层 | `(page) -> str` | — |
| L237 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/noise_menu.py`（31 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L59 | `_blob` | 顶层 | `(data) -> tuple[DataBlob, ctypes.Array]` | — |
| L65 | `protect_text` | 顶层 | `(text) -> str` | 使用 Windows DPAPI，仅允许当前 Windows 用户解密。 |
| L87 | `unprotect_text` | 顶层 | `(encoded) -> str` | — |
| L102 | `load_credentials` | 顶层 | `(path, label) -> tuple[str, str] \| None` | — |
| L113 | `save_credentials` | 顶层 | `(path, username, password) -> None` | — |
| L123 | `load_credentials_or_prompt` | 顶层 | `(path, label) -> tuple[str, str, bool]` | — |
| L138 | `forget_credentials` | 顶层 | `() -> int` | — |
| L146 | `run_stream` | 顶层 | `(arguments, *, environment) -> tuple[int, list[str]]` | 实时显示子程序中文输出，同时保留关键路径供菜单继续使用。 |
| L174 | `node_executable` | 顶层 | `() -> str` | — |
| L181 | `make_run_folder` | 顶层 | `(report_date) -> Path` | 为一次下载和后续出图创建共用目录。 |
| L194 | `ask_report_date` | 顶层 | `() -> date` | — |
| L210 | `run_audit_login` | 顶层 | `(*, force) -> int` | — |
| L228 | `check_audit_session` | 顶层 | `() -> int` | — |
| L237 | `ensure_audit_session` | 顶层 | `() -> int` | — |
| L245 | `download_audit_data` | 顶层 | `(report_date, archive) -> int` | — |
| L269 | `prepare_status_records` | 顶层 | `(report_date, input_dir) -> int` | 生成混合口径数据并刷新客观达标状态；不提前生成正式三图。 |
| L296 | `run_download_and_prepare` | 顶层 | `(report_date) -> int` | 下载或复用省平台数据，只刷新客观状态，不提前生成正式三图。 |
| L328 | `run_download_and_prepare_status` | 顶层 | `() -> int` | — |
| L333 | `find_latest_generated_archive` | 顶层 | `(report_date) -> Path \| None` | 查找已经生成混合口径年表和噪声图表载荷的最近归档。 |
| L347 | `update_persistent_noise_records` | 顶层 | `(report_date, input_dir) -> int` | 刷新全年主台账、固定7日确认周表及全年月日历，并保留人工声源。 |
| L419 | `run_update_persistent_noise_records` | 顶层 | `() -> int` | — |
| L426 | `validate_reusable_noise_archive` | 顶层 | `(archive, cutoff) -> None` | — |
| L445 | `find_latest_complete_archive` | 顶层 | `(report_date, *, exclude, verify_contents) -> Path \| None` | — |
| L468 | `generate_three_images` | 顶层 | `(report_date, input_dir) -> int` | 读取固定台账中的人工声源，生成正式Excel和三张图。 |
| L508 | `regenerate_images_from_latest_archive` | 顶层 | `() -> int` | — |
| L520 | `run_legacy_source_login` | 顶层 | `() -> int` | 旧声源平台仅供专项统计，不参与正式日报图表。 |
| L545 | `run_legacy_source_statistics` | 顶层 | `() -> int` | 单独下载声源识别数据并生成旧版声源类型统计。 |
| L587 | `legacy_tools_menu` | 顶层 | `() -> int` | 收纳不参与正式日报数据流的旧声源平台能力。 |
| L614 | `show_menu` | 顶层 | `() -> None` | — |
| L630 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L661 | `main` | 顶层 | `(argv) -> int` | — |

## `noise_briefing/report_rules.py`（4 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L8 | `previous_noise_cutoff` | 顶层 | `(cutoff) -> date` | — |
| L15 | `previous_noise_assessment_range` | 顶层 | `(cutoff) -> tuple[date, date] \| None` | — |
| L22 | `parse_noise_level` | 顶层 | `(value) -> float \| None` | — |
| L39 | `find_station_daily_header` | 顶层 | `(rows) -> tuple[int, list[str]] \| None` | — |

## `noise_briefing/source_noise_download.py`（11 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L53 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L61 | `click_visible_text` | 顶层 | `(page, text) -> None` | — |
| L69 | `save_diagnostics` | 顶层 | `(page, output_dir) -> None` | — |
| L76 | `download_source_excel` | 顶层 | `(page, report_date, output_dir) -> Path` | — |
| L120 | `download_source_excel → capture_response` | 嵌套 | `(response) -> None` | — |
| L197 | `normalize_source_text` | 顶层 | `(value) -> str` | — |
| L201 | `parse_datetime` | 顶层 | `(value) -> datetime` | — |
| L212 | `_sort_source_counts` | 顶层 | `(counter) -> list[tuple[str, int]]` | — |
| L217 | `write_source_statistics` | 顶层 | `(records, output_dir) -> Path` | Write an auditable daily summary of every recognized source type. |
| L297 | `summarize_source` | 顶层 | `(path, output_dir) -> Path` | — |
| L387 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/source_noise_login.py`（13 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L44 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L51 | `read_credentials` | 顶层 | `() -> tuple[str, str]` | — |
| L60 | `captcha_image_state` | 顶层 | `(page) -> dict[str, Any]` | — |
| L76 | `ensure_captcha_image_loaded` | 顶层 | `(page, response_statuses, *, timeout_ms) -> None` | — |
| L108 | `recognize_captcha` | 顶层 | `(page) -> tuple[str \| None, str]` | — |
| L126 | `refresh_captcha` | 顶层 | `(page) -> None` | — |
| L133 | `focus_console` | 顶层 | `() -> None` | — |
| L143 | `prompt_for_captcha` | 顶层 | `(page) -> str` | — |
| L168 | `login` | 顶层 | `(page, username, password) -> None` | — |
| L171 | `login → capture_captcha_response` | 嵌套 | `(response) -> None` | — |
| L224 | `authenticated_source_context` | 顶层 | `(username, password, *, headed, accept_downloads) -> Iterator[tuple[BrowserContext, Page]]` | 建立一次声源登录，并在同一任务内复用其 Context 和首页。 |
| L257 | `save_probe` | 顶层 | `(page) -> None` | — |
| L338 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/weekly_periods.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L6 | `build_weekly_noise_report_segments` | 顶层 | `(cutoff) -> list[tuple[str, str, date, date]]` | — |

## `official_report_cache.py`（14 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L35 | `is_official_xls` | 顶层 | `(path) -> bool` | — |
| L47 | `file_sha256` | 顶层 | `(path) -> str` | — |
| L57 | `_new_index` | 顶层 | `() -> dict[str, object]` | — |
| L62 | `load_report_cache_index` | 顶层 | `(path) -> dict[str, object]` | — |
| L81 | `save_report_cache_index` | 顶层 | `(path, payload) -> None` | — |
| L87 | `report_request_key` | 顶层 | `(category, query) -> str` | — |
| L94 | `_validate_official_file` | 顶层 | `(path, validator) -> None` | — |
| L105 | `_copy_verified_file` | 顶层 | `(source_path, target_path, *, expected_digest) -> None` | — |
| L133 | `register_official_report` | 顶层 | `(*, index_path, cache_root, category, query, source_path, validator, origin) -> dict[str, object]` | Validate and register one untouched official XLS for an exact request. |
| L196 | `_cached_entry` | 顶层 | `(*, index_path, category, query, validator) -> dict[str, object] \| None` | — |
| L219 | `get_cached_official_report` | 顶层 | `(*, index_path, category, query, validator) -> tuple[Path, dict[str, object]]` | Read one exact validated cache entry without copying, scanning or downloading. |
| L249 | `_find_historical_candidates` | 顶层 | `(roots, filename, destination) -> list[Path]` | — |
| L276 | `_build_acquisition_audit` | 顶层 | `(status, *, request_key, entry, downloaded, historical_source) -> dict[str, object]` | — |
| L297 | `acquire_official_report` | 顶层 | `(*, index_path, cache_root, category, query, destination, validator, downl...) -> tuple[Path, dict[str, object]]` | Use manual/cache/history first, otherwise download, while always archiving. |

## `organize_daily_archives.py`（22 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L35 | `sha256` | 顶层 | `(path) -> str` | — |
| L43 | `is_download_material` | 顶层 | `(path) -> bool` | — |
| L66 | `ArchiveOrganizer.record` | 方法 | `(action) -> None` | — |
| L69 | `ArchiveOrganizer.record_file_conflict` | 方法 | `(source, target) -> None` | — |
| L72 | `ArchiveOrganizer.ensure_directory` | 方法 | `(path) -> None` | — |
| L76 | `ArchiveOrganizer.files_equal` | 方法 | `(source, target) -> bool` | — |
| L80 | `ArchiveOrganizer.remove_identical_duplicate` | 方法 | `(source, target) -> bool` | — |
| L90 | `ArchiveOrganizer.move_file` | 方法 | `(source, target, *, stat_key) -> bool` | — |
| L100 | `ArchiveOrganizer.copy_file` | 方法 | `(source, target, *, stat_key) -> bool` | — |
| L113 | `ArchiveOrganizer.find_chart_run_directories` | 方法 | `() -> list[Path]` | — |
| L122 | `ArchiveOrganizer.organize_daily_charts` | 方法 | `() -> None` | — |
| L144 | `ArchiveOrganizer.find_recap_directories` | 方法 | `() -> list[Path]` | — |
| L150 | `ArchiveOrganizer.organize_recap_outputs` | 方法 | `() -> None` | — |
| L164 | `ArchiveOrganizer.recap_download_sources` | 方法 | `(recap_dir) -> list[Path]` | — |
| L179 | `ArchiveOrganizer.copy_recap_output` | 方法 | `(recap_dir, brief_dir, name) -> None` | — |
| L209 | `ArchiveOrganizer.write_brief_manifest` | 方法 | `(brief_dir, publication, recap_dir, download_names) -> None` | — |
| L239 | `ArchiveOrganizer.organize_daily_briefs` | 方法 | `() -> None` | — |
| L271 | `ArchiveOrganizer.run` | 方法 | `() -> None` | — |
| L276 | `ArchiveOrganizer.report` | 方法 | `() -> dict[str, object]` | — |
| L290 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L297 | `write_report` | 顶层 | `(project, payload) -> Path` | — |
| L318 | `main` | 顶层 | `() -> int` | — |

## `output_directory.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L18 | `open_output_directory` | 顶层 | `(path) -> bool` | Open *path* in Explorer; report failure without raising it to the caller. |
| L48 | `main` | 顶层 | `(argv) -> int` | — |

## `platform_access_lock.py`（10 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L36 | `_lock_root` | 顶层 | `() -> Path` | — |
| L41 | `_try_lock` | 顶层 | `(handle) -> bool` | — |
| L61 | `_unlock` | 顶层 | `(handle) -> None` | — |
| L74 | `_depths` | 顶层 | `() -> dict[str, int]` | — |
| L82 | `_acquire_file_lock` | 顶层 | `(platform, *, label, timeout_seconds, poll_seconds) -> 未标注` | Open the platform lock file and wait until the OS lock is acquired. |
| L120 | `platform_access` | 顶层 | `(platform, *, timeout_seconds, poll_seconds) -> Iterator[None]` | Serialize real access to one platform across threads and Python processes. |
| L168 | `platform_lock_is_held` | 顶层 | `(platform) -> bool` | Return whether the current thread is inside the named platform section. |
| L174 | `platform_locked` | 顶层 | `(platform) -> Callable[[Callable[..., _Result]], Callable[....` | Decorate one complete browser/login operation with a platform mutex. |
| L177 | `platform_locked → decorate` | 嵌套 | `(function) -> Callable[..., _Result]` | — |
| L179 | `platform_locked.<locals>.decorate → wrapped` | 嵌套 | `(*args, **kwargs) -> 未标注` | — |

## `pollutant_source_policy.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L14 | `split_reviewed_and_raw_periods` | 顶层 | `(start_date, cutoff, *, policy_date) -> tuple[Period \| None, Period]` | Split a range into reviewed history followed by raw recent data. |

## `runtime_tools.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L9 | `find_node_executable` | 顶层 | `() -> str \| None` | 优先使用显式配置，其次使用工作环境附带的 Node，再查询 PATH。 |

## `station_daily_ledger.py`（10 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L26 | `new_station_daily_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L35 | `load_station_daily_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L45 | `save_station_daily_ledger` | 顶层 | `(path, ledger) -> None` | — |
| L51 | `merge_station_daily_source` | 顶层 | `(ledger, rows, *, source_file, query_start, query_end, source_kind, downlo...) -> dict[str, object]` | Merge one official daily export by station/date and retain changed values. |
| L117 | `find_missing_station_daily_dates` | 顶层 | `(ledger, *, stations, start_date, end_date) -> list[date]` | Return dates for which at least one required station record is absent. |
| L138 | `contiguous_date_ranges` | 顶层 | `(days) -> list[tuple[date, date]]` | — |
| L153 | `materialize_station_daily` | 顶层 | `(ledger, *, stations, start_date, end_date) -> dict[str, dict[date, float \| None]]` | — |
| L182 | `station_daily_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L191 | `_find_node_executable` | 顶层 | `() -> str` | — |
| L198 | `export_station_daily_workbook` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path) -> Path` | Export a read-only review workbook; JSON remains the machine source. |

## `station_hourly_ledger.py`（30 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L40 | `_new_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L51 | `load_hourly_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L67 | `save_hourly_ledger` | 顶层 | `(path, ledger) -> None` | — |
| L87 | `_plain_number` | 顶层 | `(value) -> float \| None` | — |
| L103 | `_reported_number` | 顶层 | `(value) -> float \| None` | — |
| L114 | `_pollutant_cell` | 顶层 | `(value) -> dict[str, object]` | — |
| L143 | `parse_four_station_official_export` | 顶层 | `(path, *, expected_stations) -> list[dict[str, object]]` | Parse an untouched official XLS and preserve raw text/quality markers. |
| L204 | `_sha256` | 顶层 | `(path) -> str` | — |
| L212 | `merge_hourly_records` | 顶层 | `(ledger, records, *, export_id, imported_at) -> dict[str, int]` | Merge by station+actual hour; newer imports win and changes are audited. |
| L281 | `import_four_station_official_export` | 顶层 | `(*, ledger_path, cache_root, source_path, expected_stations, origin) -> dict[str, object]` | Parse, cache and merge one official export without altering the source. |
| L356 | `_normalize_manual_action` | 顶层 | `(value) -> str` | — |
| L367 | `_finite_manual_number` | 顶层 | `(value) -> float \| None` | — |
| L376 | `effective_hourly_value` | 顶层 | `(cell) -> float \| None` | Compute the sole effective value; renderers never re-apply audit actions. |
| L390 | `_normalize_ledger_cell` | 顶层 | `(cell) -> None` | Backfill Stage-3 fields without altering the preserved platform raw fields. |
| L400 | `_raw_cell_snapshot` | 顶层 | `(cell) -> dict[str, object]` | — |
| L415 | `apply_manual_quality_actions` | 顶层 | `(ledger, actions, *, source_workbook, imported_at) -> dict[str, object]` | Apply only manual columns to existing raw cells and preserve an audit trail. |
| L501 | `station_hourly_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L510 | `_find_node_executable` | 顶层 | `() -> str` | — |
| L517 | `import_excel_manual_quality_actions` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path) -> dict[str, object]` | Read only the three manual columns, then let Python form effective values. |
| L587 | `export_station_hourly_manual_workbook` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path, preview_path) -> Path` | Export raw/manual/effective columns; the workbook contains no business formulas. |
| L635 | `build_expected_window_hours` | 顶层 | `(start_date, end_date) -> list[datetime]` | — |
| L645 | `query_hourly_records` | 顶层 | `(ledger, *, stations, start_time, end_time) -> dict[str, dict[datetime, dict[str, object]]]` | Future-facing API: return full ledger records for an arbitrary range. |
| L664 | `check_hourly_window_coverage` | 顶层 | `(ledger, *, stations, start_date, end_date, require_source_files) -> dict[str, object]` | — |
| L716 | `build_hourly_payload_from_ledger` | 顶层 | `(ledger, *, stations, start_date, end_date, require_source_files) -> dict[str, object]` | — |
| L741 | `_assemble_hourly_chart_payload` | 顶层 | `(ledger, stations, start_date, end_date) -> dict[str, object]` | — |
| L774 | `get_hourly_payload_offline` | 顶层 | `(*, ledger_path, stations, start_date, end_date) -> tuple[dict[str, object], dict[str, object]]` | Read a complete window from ledger records only; never imports or downloads. |
| L813 | `bootstrap_hourly_ledger_from_archives` | 顶层 | `(*, ledger_path, cache_root, archive_roots, expected_stations) -> dict[str, object]` | — |
| L844 | `import_manual_hourly_exports` | 顶层 | `(*, ledger_path, cache_root, manual_directory, expected_stations) -> list[dict[str, object]]` | — |
| L867 | `_copy_window_sources` | 顶层 | `(ledger, *, status, stations, start_date, end_date, destination) -> list[Path]` | — |
| L911 | `acquire_four_station_hourly_window` | 顶层 | `(*, ledger_path, cache_root, archive_roots, manual_directory, destination,...) -> tuple[Path, dict[str, object] \| None, dict[st...` | Reuse a complete ledger window; otherwise safely download the full window. |
