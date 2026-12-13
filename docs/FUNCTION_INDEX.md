# 全项目生产函数完整索引（AST 自动生成）

> **统计基线**：**33 个生产模块 / 760 个函数**（692 个顶层函数 + 30 个类方法 + 38 个嵌套函数/闭包）。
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
| L42 | `SuiteTaskResult.succeeded` | 方法 | `() -> bool` | — |
| L46 | `SuiteTaskResult.skipped` | 方法 | `() -> bool` | — |
| L51 | `pause` | 顶层 | `() -> None` | — |
| L55 | `run_python` | 顶层 | `(*arguments, suppress_auto_open) -> int` | — |
| L65 | `run_air_login` | 顶层 | `() -> int` | — |
| L77 | `check_air_session` | 顶层 | `() -> int` | Check the reusable air-platform session without opening a login prompt. |
| L82 | `ensure_air_session` | 顶层 | `() -> int` | Verify and, only when needed, refresh the air-platform session in place. |
| L90 | `require` | 顶层 | `(path, message) -> bool` | — |
| L99 | `login_center` | 顶层 | `() -> int` | — |
| L140 | `configure_forecast_api` | 顶层 | `() -> int` | Configure only the machine-local API key while preserving the bundled model. |
| L194 | `previous_month_same_day` | 顶层 | `(value) -> date` | — |
| L200 | `evening_forecast` | 顶层 | `() -> int` | — |
| L229 | `preview_air_quality_forecast` | 顶层 | `() -> int` | — |
| L275 | `run_morning_forecast_review` | 顶层 | `() -> int` | — |
| L290 | `generate_hourly_weather_workbook` | 顶层 | `() -> int` | Generate the standalone three-day hourly weather workbook for PPT use. |
| L327 | `generate_recap_and_sms` | 顶层 | `(report_date, *, suppress_auto_open) -> int` | 获取昨日数据，生成回顾、区县排名和可独立发布的文字短报。 |
| L352 | `edit_provincial_guidance` | 顶层 | `() -> int` | — |
| L369 | `run_recap_and_sms` | 顶层 | `() -> int` | — |
| L381 | `generate_briefing_draft` | 顶层 | `() -> int` | Generate a Word draft from the existing recap TXT and forecast materials. |
| L407 | `generate_daily_charts` | 顶层 | `() -> int` | — |
| L425 | `find_latest_prepared_weekly_run` | 顶层 | `(report_date) -> Path \| None` | Return the latest successful data-preparation archive for the day. |
| L442 | `prepare_weekly_data_and_offer_generation` | 顶层 | `() -> int` | — |
| L504 | `generate_weekly_charts_from_existing_files` | 顶层 | `() -> int` | — |
| L543 | `download_center` | 顶层 | `() -> int` | — |
| L547 | `noise_briefing` | 顶层 | `() -> int` | — |
| L552 | `ask_suite_report_date` | 顶层 | `() -> date` | Ask once for the business reference date shared by the whole suite. |
| L567 | `_run_directories` | 顶层 | `(root, report_date) -> set[Path]` | — |
| L574 | `_newest_new_run` | 顶层 | `(root, report_date, before) -> Path \| None` | — |
| L584 | `generate_short_report_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Fetch the recap data and generate only the standalone text report. |
| L601 | `generate_daily_charts_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Run the existing five-chart CLI with an explicit publication date. |
| L625 | `prepare_noise_status_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Prepare noise compliance status; formal images wait for manual source review. |
| L643 | `generate_weekly_charts_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Run the existing weekly preparation and local generation stages without prompts. |
| L676 | `_execute_suite_task` | 顶层 | `(index, total, label, runner, *, creates_graphs) -> SuiteTaskResult` | — |
| L713 | `_collect_suite_task` | 顶层 | `(label, runner, *, creates_graphs) -> SuiteTaskResult` | Execute one suite task without adding another numbered console section. |
| L738 | `_print_suite_task_status` | 顶层 | `(result, *, indent) -> None` | — |
| L747 | `run_full_suite` | 顶层 | `(report_date, *, include_weekly) -> int` | Run the daily or weekly top-level suite using only existing formal CLIs. |
| L904 | `daily_full_suite` | 顶层 | `() -> int` | — |
| L911 | `weekly_full_suite` | 顶层 | `() -> int` | — |
| L919 | `air_briefing_menu` | 顶层 | `() -> int` | — |
| L943 | `air_briefing_more_menu` | 顶层 | `() -> int` | 放置日常预测以外的补生成和单独更新入口。 |
| L968 | `advanced_menu` | 顶层 | `() -> int` | — |
| L1001 | `main_menu` | 顶层 | `() -> int` | — |
| L1039 | `main` | 顶层 | `() -> int` | — |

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

## `city_daily_ledger.py`（16 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L32 | `new_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L42 | `load_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L53 | `save_ledger` | 顶层 | `(path, ledger) -> None` | Atomically replace the ledger after a successful source merge. |
| L65 | `_normalized_values` | 顶层 | `(record) -> dict[str, float \| None]` | — |
| L72 | `merge_city_daily_source` | 顶层 | `(ledger, daily, *, source_kind, source_file) -> dict[str, object]` | Merge one raw/reviewed platform export and retain changed-value history. |
| L138 | `find_missing_city_daily_dates` | 顶层 | `(ledger, *, cities, start_date, end_date, source_kind) -> list[date]` | — |
| L163 | `_next_month_review_due` | 顶层 | `(month_start) -> date` | — |
| L169 | `record_pending_monthly_review` | 顶层 | `(ledger, *, month_start, latest_raw_date, source_file) -> dict[str, object]` | Ensure a raw month has an explicit pending-review flag in the ledger. |
| L199 | `has_completed_monthly_review` | 顶层 | `(ledger, *, month_start) -> bool` | — |
| L208 | `monthly_review_refresh_required` | 顶层 | `(ledger, *, month_start, as_of_date) -> bool` | Read the explicit ledger flag; never infer review state from data rows. |
| L225 | `record_completed_monthly_review` | 顶层 | `(ledger, *, month_start, month_end, source_file, city_count, record_origin) -> dict[str, object]` | Write an explicit review completion record after completeness checks. |
| L257 | `materialize_city_daily` | 顶层 | `(ledger, *, cities, start_date, end_date, raw_start) -> dict[str, dict[date, dict[str, float \| None]]]` | Build the effective series using reviewed history and raw recent data. |
| L289 | `apply_manual_corrections` | 顶层 | `(daily, *, corrections_path, target_date) -> list[dict[str, object]]` | Apply explicitly approved corrections after raw/reviewed source selection. |
| L332 | `import_excel_manual_overrides` | 顶层 | `(*, project_dir, ledger_path, corrections_path, overrides_path, year, work...) -> dict[str, object]` | Read user edits from the annual ledger workbook before source refresh. |
| L401 | `apply_excel_manual_overrides` | 顶层 | `(daily, *, overrides_path, target_date, start_date) -> list[dict[str, object]]` | Apply Excel-managed effective values with the highest priority. |
| L438 | `export_excel_view` | 顶层 | `(*, project_dir, ledger_path, corrections_path, year) -> Path` | Export the persistent JSON ledger as a human-readable annual workbook. |

## `county_daily_ledger.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L13 | `load_county_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L23 | `update_county_ledger` | 顶层 | `(path, *, observation_date, values, source_file) -> dict[str, object]` | Merge raw county PM2.5 values for one day into the ledger atomically. |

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

## `daily_official_validators.py`（7 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L25 | `_normalize` | 顶层 | `(value) -> str` | — |
| L41 | `_read_xls_matrix` | 顶层 | `(path) -> list[list[object]]` | — |
| L50 | `_find_header` | 顶层 | `(matrix, required) -> tuple[int, list[str]]` | — |
| L62 | `_find_column_index` | 顶层 | `(headers, key) -> int` | — |
| L69 | `_parse_hour` | 顶层 | `(value) -> datetime \| None` | — |
| L80 | `validate_province_hourly_qc_export` | 顶层 | `(path, *, target_date, expected_station_names) -> dict[str, object]` | Require every station for the natural-day 01:00--next-day 00:00 window. |
| L161 | `validate_dust_reference_export` | 顶层 | `(path, *, start_date, end_date, structure_parser) -> dict[str, object]` | Validate the exact period and business structure of a cumulative report. |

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

## `forecast_2345_replay.py`（7 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L45 | `estimate_wind_from_level` | 顶层 | `(raw) -> tuple[str, float]` | — |
| L54 | `calculate_signed_error` | 顶层 | `(predicted, actual) -> float` | — |
| L58 | `format_interval_hit` | 顶层 | `(actual, interval) -> str` | — |
| L63 | `build_weather_replay_rows` | 顶层 | `(model, actuals, weather_payload) -> list[dict]` | — |
| L115 | `summarize` | 顶层 | `(rows, kind) -> dict` | — |
| L130 | `write_workbook` | 顶层 | `(path, summaries, rows, notes) -> None` | — |
| L164 | `main` | 顶层 | `() -> Path` | — |

## `forecast_backtest.py`（24 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L72 | `_number` | 顶层 | `(value) -> float \| None` | — |
| L80 | `_yes_no_hit` | 顶层 | `(value, low, high) -> str` | — |
| L87 | `_error` | 顶层 | `(predicted, actual) -> float \| None` | — |
| L94 | `wmo_condition` | 顶层 | `(code, precipitation) -> str` | — |
| L119 | `wind_direction` | 顶层 | `(value) -> str` | — |
| L126 | `load_actual_snapshot` | 顶层 | `(reference, output_dir) -> tuple[list[dict], Path, str]` | — |
| L137 | `load_template_baseline` | 顶层 | `(path) -> dict[date, dict]` | — |
| L167 | `build_history_baseline` | 顶层 | `(actuals, target_days) -> dict[date, dict]` | — |
| L179 | `build_history_baseline → average` | 嵌套 | `(rows, key) -> float \| None` | — |
| L193 | `build_baselines` | 顶层 | `(actuals, target_days, template_path) -> tuple[dict[date, dict], list[dict]]` | — |
| L207 | `apply_baselines` | 顶层 | `(rows, baseline_by_day) -> None` | — |
| L230 | `restore_weather_day_from_archive` | 顶层 | `(row) -> WeatherDay` | — |
| L244 | `detail_row` | 顶层 | `(group, publication, lead, prediction, actual, weather_source, issue_id, i...) -> dict` | — |
| L305 | `replay_archived_weather` | 顶层 | `(actuals, model) -> list[dict]` | — |
| L333 | `compare_published_forecasts` | 顶层 | `(actuals) -> list[dict]` | — |
| L378 | `release_improvement_summaries` | 顶层 | `(rows) -> list[dict]` | — |
| L412 | `fetch_historical_forecast` | 顶层 | `(start, end) -> tuple[dict[date, WeatherDay], dict]` | — |
| L459 | `replay_recent_weather_proxy` | 顶层 | `(actuals, model, weather_by_day, start, end) -> list[dict]` | — |
| L487 | `summarize` | 顶层 | `(rows) -> list[dict]` | — |
| L510 | `_write_sheet` | 顶层 | `(workbook, title, rows, fields) -> None` | — |
| L532 | `write_workbook` | 顶层 | `(path, summaries, published, archived, proxy, baselines, notes) -> None` | — |
| L562 | `_summary_text` | 顶层 | `(summaries, group, lead) -> str` | — |
| L575 | `run` | 顶层 | `(reference, start, baseline_xlsx) -> Path` | — |
| L654 | `build_argument_parser` | 顶层 | `() -> argparse.ArgumentParser` | — |

## `forecast_system.py`（199 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L201 | `WeatherDay.temp_mean` | 方法 | `() -> float` | — |
| L205 | `WeatherDay.humidity_mean` | 方法 | `() -> float \| None` | — |
| L213 | `WeatherDay.estimated_cloud_cover` | 方法 | `() -> float` | — |
| L219 | `WeatherDay.estimated_solar` | 方法 | `() -> float` | — |
| L228 | `WeatherDay.solar_for_model` | 方法 | `() -> float` | — |
| L348 | `estimate_cloud_cover` | 顶层 | `(condition, precipitation_probability, humidity_mean) -> float` | 用可获得的日预报字段稳定估算平均云覆盖率，返回0—100%。 |
| L357 | `estimate_cloud_cover → condition_cloud` | 嵌套 | `(part) -> float` | — |
| L379 | `estimate_daily_solar` | 顶层 | `(day, cloud_cover, precipitation_probability, humidity_mean) -> float` | 按FAO-56天文辐射与估算云量换算日短波辐射（MJ/m²）。 |
| L406 | `solar_transmittance` | 顶层 | `(day, solar_mj_m2) -> float` | 将日辐射归一为晴空可达辐射比例，避免与温度、季节特征重复计入。 |
| L417 | `write_json` | 顶层 | `(path, value) -> None` | — |
| L422 | `read_json` | 顶层 | `(path) -> object` | — |
| L428 | `_write_forecast_file_atomically` | 顶层 | `(path, *, encoding, newline, overwrite) -> 未标注` | — |
| L449 | `forecast_ledger_path` | 顶层 | `(filename) -> Path` | 内部台账写入forecast_data；首次使用时兼容迁移旧总根目录台账。 |
| L459 | `project_archive_path` | 顶层 | `(path) -> str` | 归档元数据优先保存项目相对路径，项目外路径才保存绝对路径。 |
| L468 | `forecast_run_directory` | 顶层 | `(publication, issue_type, stamp) -> Path` | — |
| L472 | `load_settings` | 顶层 | `(path) -> dict` | — |
| L479 | `make_issue_id` | 顶层 | `(issue_type, issue_time) -> str` | — |
| L483 | `annotate_issue_predictions` | 顶层 | `(predictions, *, issue_id, issue_type, issue_time, source_issue_id, observ...) -> None` | — |
| L512 | `issue_directories` | 顶层 | `(output_dir) -> list[Path]` | 返回新内部台账和旧日级台账目录；新记录只写前者。 |
| L524 | `save_immutable_issue` | 顶层 | `(output_dir, payload) -> Path` | — |
| L542 | `load_evening_base_issue` | 顶层 | `(reference) -> tuple[dict, Path]` | — |
| L584 | `find_issues` | 顶层 | `(output_dir, issue_type) -> list[tuple[Path, dict]]` | — |
| L607 | `daily_release_result_path` | 顶层 | `(publication, archive_root, run_root) -> Path` | 返回新运行记录中的正式结果，兼容整理前的两种快捷文件。 |
| L633 | `weather_snapshot_id` | 顶层 | `(weather) -> str` | — |
| L639 | `_forecast_actual_map` | 顶层 | `(pollution) -> dict[str, dict]` | — |
| L643 | `_verification_value` | 顶层 | `(value, digits) -> float \| str` | — |
| L648 | `_verification_hit` | 顶层 | `(actual, low, high) -> str` | — |
| L655 | `_verification_error` | 顶层 | `(predicted, actual) -> float \| str` | — |
| L662 | `_verification_improvement` | 顶层 | `(release_error, base_error) -> str` | — |
| L672 | `_normalize_primary_pollutants` | 顶层 | `(value) -> set[str]` | — |
| L677 | `_category_verification_hit` | 顶层 | `(predicted, actual) -> str` | — |
| L685 | `_primary_verification_hit` | 顶层 | `(predicted, actual) -> str` | — |
| L693 | `_actual_classification` | 顶层 | `(actual, target) -> tuple[str, str]` | — |
| L705 | `_forecast_ledger_row` | 顶层 | `(*, reference, generated_at, revision, predicted, actual, issue_id, issue_...) -> dict[str, object]` | — |
| L798 | `_write_forecast_csv` | 顶层 | `(path, rows) -> None` | — |
| L809 | `archive_weather_forecast` | 顶层 | `(*, reference, generated_at, revision, weather, evidence_dir) -> tuple[Path, Path]` | 保存正式运行时实际使用的天气文字与数值气象输入。 |
| L895 | `_refresh_verification_rows` | 顶层 | `(rows, pollution) -> list[dict[str, object]]` | 只更新实况、误差与比较字段，历史预测字段保持原值。 |
| L952 | `refresh_forecast_verification_ledger` | 顶层 | `(pollution, ledger_path) -> tuple[list[dict[str, object]], Path]` | 取得新实况后核验既有预测；没有实况的目标日保持空白。 |
| L967 | `update_forecast_verification_ledger` | 顶层 | `(*, reference, generated_at, predictions, pollution, issue_id, issue_type,...) -> tuple[int, list[dict[str, object]], Path]` | 追加不可变预测字段，并用已形成城市日均回填验证字段。 |
| L1024 | `_stable_residual_correction` | 顶层 | `(values, *, minimum_samples, window, cap) -> dict[str, object]` | 判断「实测-校正前预测」是否形成稳定偏差。 |
| L1091 | `estimate_operational_bias_corrections` | 顶层 | `(*, reference, pollution, model, ledger_path, leads, minimum_samples, window) -> dict[str, object]` | 仅使用预测起点之前已可获得的正式预报残差计算运行期校正。 |
| L1170 | `parse_excel_date` | 顶层 | `(value, epoch) -> date \| None` | — |
| L1186 | `parse_finite_number` | 顶层 | `(value) -> float \| None` | — |
| L1194 | `import_pollution_xlsx` | 顶层 | `(source, output) -> list[dict]` | 从历史总表导入景德镇城市日均；按城市代码定位，避免乱码表头影响。 |
| L1228 | `load_pollution` | 顶层 | `(path) -> list[dict]` | — |
| L1242 | `save_pollution` | 顶层 | `(rows, path) -> None` | — |
| L1251 | `read_portal_city_daily_rows` | 顶层 | `(path) -> list[dict]` | 读取城市日均平台导出中的景德镇行。 |
| L1289 | `append_latest_portal_days` | 顶层 | `(reference, history_path) -> list[dict]` | 把昨日回顾下载的新城市日均追加到模型历史；既有基线日期绝不覆盖。 |
| L1308 | `briefing_city_daily_candidates` | 顶层 | `(folder) -> list[Path]` | 在新“下载数据”目录或旧版外层目录中定位城市日均实况文件。 |
| L1323 | `prepare_evening_pollution_context` | 顶层 | `(*, run_day, output_dir, state_path, show_browser, history_path, cutoff_ho...) -> tuple[list[dict], dict, dict]` | 刷新近期完整日均，并形成运行日截至指定小时的临近代理值。 |
| L1488 | `import_platform_exports` | 顶层 | `(folder, output) -> list[dict]` | 合并平台逐年导出的城市日均 .xls/.xlsx，并进行日期完整性审计。 |
| L1499 | `import_platform_exports → accept` | 嵌套 | `(values, epoch, source, compact) -> None` | — |
| L1592 | `download_era5` | 顶层 | `(start, end, output) -> list[dict]` | 经 Open-Meteo Archive API 获取 ERA5 日数据，无需 CDS 账号。 |
| L1651 | `load_weather_history` | 顶层 | `(path) -> dict[str, dict]` | — |
| L1660 | `circular_direction` | 顶层 | `(value) -> tuple[float, float]` | — |
| L1665 | `direction_degrees` | 顶层 | `(text) -> float` | — |
| L1676 | `build_feature` | 顶层 | `(day, history, weather) -> list[float]` | — |
| L1679 | `build_feature → lag` | 嵌套 | `(key, n) -> float` | — |
| L1682 | `build_feature → rolling` | 嵌套 | `(key, n) -> float` | — |
| L1710 | `weighted_ridge` | 顶层 | `(x, y, weights, alpha) -> np.ndarray` | — |
| L1718 | `prepare_matrix` | 顶层 | `(pollution, weather_by_date) -> 未标注` | — |
| L1734 | `train_model` | 顶层 | `(pollution_path, weather_path, model_path) -> dict` | — |
| L1808 | `train_model → predict_matrix` | 嵌套 | `(values) -> np.ndarray` | — |
| L1835 | `train_model → mean_tail` | 嵌套 | `(n) -> float` | — |
| L1874 | `kz_filter` | 顶层 | `(values, window, iterations) -> np.ndarray` | 边缘采用有效样本归一化的 KZ(m,k) 反复移动平均。 |
| L1887 | `trend_analysis` | 顶层 | `(pollution_path, weather_path, output_dir) -> dict` | — |
| L2042 | `initialize_forecast_data_and_model` | 顶层 | `(args) -> None` | — |
| L2081 | `local_chromium_executable` | 顶层 | `() -> Path \| None` | — |
| L2093 | `launch_chromium` | 顶层 | `(playwright, *, headless, args) -> 未标注` | — |
| L2103 | `_dismiss_weather_overlays` | 顶层 | `(page) -> None` | — |
| L2121 | `_stack_png_cards` | 顶层 | `(cards, target) -> Path \| None` | — |
| L2145 | `capture_weather` | 顶层 | `(output, show_browser, forecast_reference) -> Path` | — |
| L2323 | `extract_humidity_from_weather_detail` | 顶层 | `(text) -> tuple[float \| None, float \| None]` | 从Weather.com单日展开文本中读取白天、夜间相对湿度。 |
| L2343 | `extract_wind_speed_range_from_weather_detail` | 顶层 | `(text) -> tuple[float \| None, float \| None]` | 读取Weather.com详情文字中的持续风速范围（km/h）。 |
| L2360 | `build_daypart_humidity_records` | 顶层 | `(payload, reference) -> list[dict]` | 把Weather.com 15日预报的日夜字段整理为逐日湿度记录。 |
| L2426 | `fetch_weather_daypart_humidity` | 顶层 | `(reference) -> tuple[list[dict], dict]` | — |
| L2443 | `combine_humidity_records` | 顶层 | `(primary, fallback) -> list[dict]` | 页面展开结果优先，接口仅补页面缺少的日期或日夜字段。 |
| L2462 | `merge_weather_humidity` | 顶层 | `(rows, humidity_path) -> dict[str, object]` | 按规范化日期把页面展开区湿度并入视觉识别的逐日天气。 |
| L2521 | `copy_weather_humidity_evidence` | 顶层 | `(source_dir, destination_dir) -> None` | — |
| L2539 | `parse_weather_date` | 顶层 | `(label, reference) -> date` | — |
| L2551 | `weather_rows_with_audit_from_vision_raw` | 顶层 | `(raw, reference) -> tuple[list[WeatherDay], dict]` | — |
| L2628 | `weather_rows_from_vision_raw` | 顶层 | `(raw, reference) -> list[WeatherDay]` | — |
| L2633 | `extract_weather_days_and_audit_from_image` | 顶层 | `(image, api_csv, model, reference) -> tuple[list[WeatherDay], dict]` | — |
| L2646 | `serialize_weather_days` | 顶层 | `(weather) -> list[dict]` | — |
| L2667 | `restore_weather_days_from_rows` | 顶层 | `(rows) -> list[WeatherDay]` | — |
| L2686 | `capture_weather_com_hourly_screenshot` | 顶层 | `(output, show_browser) -> Path` | — |
| L2726 | `_round_int_or_none` | 顶层 | `(value) -> int \| None` | — |
| L2737 | `_parse_weather_com_time` | 顶层 | `(value) -> datetime \| None` | — |
| L2752 | `_empty_hourly_grid` | 顶层 | `(start, days) -> dict[date, dict[int, HourlyWeatherPoint]]` | — |
| L2762 | `fetch_weather_com_hourly_points` | 顶层 | `(start, days, evidence_dir) -> dict[date, dict[int, HourlyWeatherPoint]]` | — |
| L2808 | `accuweather_cardinal_to_chinese` | 顶层 | `(value) -> str` | — |
| L2820 | `wind_direction_degrees` | 顶层 | `(value) -> float \| None` | Convert Chinese or AccuWeather compass text to a north-based bearing. |
| L2829 | `_accuweather_hour_label_to_hour` | 顶层 | `(label) -> int \| None` | — |
| L2839 | `parse_accuweather_hourly_winds` | 顶层 | `(text) -> dict[int, str]` | — |
| L2863 | `_accuweather_day_index` | 顶层 | `(target, today) -> int` | — |
| L2871 | `fetch_accuweather_hourly_winds` | 顶层 | `(target, evidence_dir, show_browser) -> dict[int, str]` | — |
| L2929 | `collect_hourly_weather` | 顶层 | `(start, evidence_dir, days, show_browser) -> list[HourlyWeatherPoint]` | — |
| L2990 | `collect_two_day_hourly_weather` | 顶层 | `(start, evidence_dir, show_browser) -> list[HourlyWeatherPoint]` | Compatibility wrapper for callers that explicitly need only two days. |
| L3000 | `_circular_wind_span_degrees` | 顶层 | `(bearings) -> float \| None` | Return the smallest arc containing all bearings, so north crossing is handled. |
| L3015 | `hourly_wind_calibration` | 顶层 | `(points) -> dict[str, object]` | Confirm Weather.com's daytime candidate with daytime hourly evidence. |
| L3072 | `apply_hourly_wind_calibration` | 顶层 | `(weather_days, reference, hourly_points) -> dict[str, object]` | Apply the three-day hourly calibration only to Weather.com candidate days. |
| L3114 | `_cell_value_or_blank` | 顶层 | `(value) -> object` | — |
| L3118 | `_hourly_weather_day_layouts` | 顶层 | `(sheet) -> list[dict[str, object]]` | Find day blocks from the template instead of relying on fixed row numbers. |
| L3141 | `_append_hourly_weather_day_block` | 顶层 | `(sheet, layouts) -> dict[str, object]` | Clone the last detected day block so a two-day template becomes three-day. |
| L3200 | `write_hourly_weather_workbook` | 顶层 | `(template, output, points, start, days) -> Path` | — |
| L3263 | `hourly_weather_markdown` | 顶层 | `(points, start) -> str` | — |
| L3314 | `generate_hourly_weather_material` | 顶层 | `(start, output_dir, *, show_browser, template) -> tuple[list[HourlyWeatherPoint], Path, Path]` | Create the PPT hourly workbook and the evidence kept beside it. |
| L3346 | `hourly_weather_material_date` | 顶层 | `(now) -> date` | Return the report-material date using the 10:00 local operational cutoff. |
| L3359 | `run_hourly_weather` | 顶层 | `(args) -> Path` | — |
| L3381 | `model_predict` | 顶层 | `(model, feature) -> dict[str, float]` | — |
| L3400 | `interval_for` | 顶层 | `(model, key, center) -> tuple[int, int]` | — |
| L3415 | `pollutant_iaqi` | 顶层 | `(concentration, pollutant, forecast_day) -> int` | 按预报日期适用的HJ 633分段线性插值，并依标准向上进位取整。 |
| L3445 | `aqi_from_pollutants` | 顶层 | `(pm25, o3, forecast_day) -> tuple[int, str]` | — |
| L3457 | `display_primary_pollutant` | 顶层 | `(value) -> str` | 简报首要污染物栏使用中文“臭氧”，内部仍保留O3便于规则判断。 |
| L3462 | `display_air_quality_category` | 顶层 | `(value) -> str` | 空气质量跨等级使用减号；数字区间仍使用范围号。 |
| L3467 | `apply_pollutant_linked_aqi` | 顶层 | `(row) -> None` | — |
| L3483 | `synchronize_pollutant_linked_aqi` | 顶层 | `(rows) -> None` | Recalculate AQI fields after pollutant intervals reach their final form. |
| L3489 | `similar_forecast_weather` | 顶层 | `(left, right) -> bool` | — |
| L3504 | `smooth_similar_day_ranges` | 顶层 | `(rows) -> None` | 相邻日气象和模型中心都接近时，共用一个稳健区间，避免无意义的小幅跳动。 |
| L3528 | `predict_days` | 顶层 | `(model, pollution, weather_days, count, operational_corrections, replace_l...) -> list[dict]` | — |
| L3609 | `build_same_day_proxy` | 顶层 | `(run_day, partial, *, period_label) -> dict` | — |
| L3627 | `predict_days_from_daily_observations` | 顶层 | `(*, model, pollution, weather_days, run_day, partial, count, operational_c...) -> tuple[list[dict], dict]` | 以D-1完整日均加D日上午最新小时状态，重新预测D、D+1、D+2。 |
| L3669 | `predict_days_from_evening_observations` | 顶层 | `(*, model, pollution, weather_days, run_day, partial, count, operational_c...) -> tuple[list[dict], dict]` | 以前一日完整日均加当日17时临时值预测次日起三天。 |
| L3713 | `weather_cn` | 顶层 | `(condition) -> str` | — |
| L3734 | `variable_light_wind` | 顶层 | `(row) -> bool` | “微风且风向多变”仅在前三天逐小时校核确认后写入。 |
| L3740 | `diffusion_text` | 顶层 | `(row) -> str` | — |
| L3752 | `wind_direction_text` | 顶层 | `(value, *, allow_variable) -> str` | — |
| L3765 | `wind_force_text` | 顶层 | `(wind_kmh) -> str` | 把 Weather.com 的持续风速转换成简报常用的风力等级范围。 |
| L3785 | `format_forecast_sentence` | 顶层 | `(row) -> str` | — |
| L3812 | `meteorological_outlook` | 顶层 | `(weather_days, *, suppress_overview) -> str` | 把7天逐日数据合并为“总述＋连续天气过程”的业务会商表述。 |
| L3820 | `meteorological_outlook → regime` | 嵌套 | `(item) -> str` | — |
| L3828 | `meteorological_outlook → range_text` | 嵌套 | `(start, end) -> str` | — |
| L3878 | `previous_weather_is_similar` | 顶层 | `(publication, current) -> bool` | 比较前一日正式归档的重叠预报；高度相似时避免连续两天重复同一总述。 |
| L3903 | `scenario_tags` | 顶层 | `(predictions, weather_days) -> set[str]` | — |
| L3922 | `weather_kind` | 顶层 | `(text) -> str` | — |
| L3937 | `temperature_band` | 顶层 | `(high_c) -> str \| None` | — |
| L3951 | `wind_quadrant` | 顶层 | `(text) -> str \| None` | — |
| L3966 | `wind_strength_band_from_kmh` | 顶层 | `(wind_kmh) -> str` | — |
| L3974 | `historical_wind_strength` | 顶层 | `(text) -> str \| None` | — |
| L3986 | `diffusion_class` | 顶层 | `(text) -> str \| None` | — |
| L3997 | `normalize_advice_diffusion` | 顶层 | `(text, expected_level) -> tuple[str, bool]` | 强制管控建议沿用逐日预报的扩散等级。 |
| L4008 | `current_weather_signature` | 顶层 | `(predictions, weather_days) -> dict` | — |
| L4034 | `historical_weather_signature` | 顶层 | `(record) -> dict` | — |
| L4053 | `weather_similarity` | 顶层 | `(current, historical) -> tuple[float, dict]` | — |
| L4073 | `match_historical_advice` | 顶层 | `(publication, predictions, weather_days, library_path) -> tuple[set[str], list[dict]]` | — |
| L4122 | `call_advice_llm` | 顶层 | `(api_csv, model, publication, predictions, weather_days, tags, matches, fa...) -> tuple[str, dict]` | — |
| L4246 | `load_provincial_guidance` | 顶层 | `(publication, path) -> tuple[str \| None, dict]` | — |
| L4271 | `generate_control_advice` | 顶层 | `(publication, predictions, weather_days, *, api_key_csv, llm_model, provin...) -> tuple[str, str, dict]` | — |
| L4388 | `calculate_issue_numbers` | 顶层 | `(publication) -> tuple[int, int]` | — |
| L4396 | `publication_metadata` | 顶层 | `(publication) -> dict[str, int \| str]` | Return the single authoritative publication date and issue calculation. |
| L4407 | `estimate_daily_cost` | 顶层 | `(usage, model, advice_usage, advice_model) -> dict` | — |
| L4445 | `xml_paragraph_text` | 顶层 | `(paragraph) -> str` | — |
| L4449 | `ensure_xml_western_font` | 顶层 | `(text_node) -> None` | — |
| L4465 | `new_xml_text_run` | 顶层 | `(template_run, text, *, degree_celsius, subscript, bold) -> 未标注` | — |
| L4506 | `rich_text_segments` | 顶层 | `(text, *, bold_conclusion) -> list[tuple[str, dict]]` | — |
| L4535 | `set_xml_paragraph_text` | 顶层 | `(paragraph, text, *, bold_conclusion) -> None` | — |
| L4554 | `set_xml_table_range_text` | 顶层 | `(paragraph, text) -> None` | 填充表格数值范围，并显式沿用模板的Times西文字体。 |
| L4561 | `replace_xml_numeric_tokens` | 顶层 | `(paragraph, values) -> None` | — |
| L4593 | `xml_paragraphs_after_heading` | 顶层 | `(paragraphs, heading, count) -> list` | — |
| L4603 | `keep_heading_with_next` | 顶层 | `(paragraphs, heading) -> None` | 避免业务标题孤立在页尾；不改变字体、段距或元素顺序。 |
| L4623 | `start_heading_on_new_page` | 顶层 | `(paragraphs, heading) -> None` | 模板第二部分固定从新页开始，避免标题孤立在第一页页尾。 |
| L4643 | `generate_docx` | 顶层 | `(template, output, predictions, weather_days, publication, advice_intro, a...) -> Path` | — |
| L4726 | `compose_sms` | 顶层 | `(publication, full_text) -> str` | — |
| L4764 | `write_sms_from_existing_recap` | 顶层 | `(publication, *, project_dir, archive_root) -> Path` | 只读取已有回顾结果并生成文字短报，不访问平台、天气网站或大模型。 |
| L4826 | `copy_daily_recap_outputs` | 顶层 | `(recap_dir, destination) -> list[str]` | 把简报计算结果放在每日简报归档外层，和原始下载件分开。 |
| L4839 | `copy_daily_downloads` | 顶层 | `(recap_dir, destination) -> list[str]` | 只归档平台下载件；兼容新旧两种briefing_outputs目录结构。 |
| L4862 | `degrees_to_wind_direction` | 顶层 | `(value) -> str` | — |
| L4867 | `apply_open_meteo_prediction_weather` | 顶层 | `(rows, reference, evidence_dir, days) -> dict` | 写入模型专用气象量；绝不覆盖Weather.com简报字段。 |
| L4992 | `archived_weather_for_preview` | 顶层 | `(target, source_date) -> tuple[list[WeatherDay], str, Path, Path] \| None` | — |
| L5048 | `era5_weather_for_preview` | 顶层 | `(target) -> tuple[list[WeatherDay], str, None, None]` | — |
| L5091 | `load_preview_weather` | 顶层 | `(target, source_date) -> tuple[list[WeatherDay], str, Path \| None, Pat...` | — |
| L5103 | `preview_comparison` | 顶层 | `(predictions, pollution) -> list[dict]` | — |
| L5122 | `run_preview` | 顶层 | `(args) -> Path` | — |
| L5279 | `write_readable_forecast_summary` | 顶层 | `(output_dir, *, reference, generated_at, revision, rows) -> tuple[Path, Path]` | — |
| L5314 | `write_evening_pollution_result` | 顶层 | `(output_dir, *, reference, predictions, generated_at) -> Path` | 输出供业务人员查看的真正预测结果；不混入气象文字或内部模型字段。 |
| L5342 | `run_evening` | 顶层 | `(args) -> Path` | — |
| L5712 | `compare_release_to_base` | 顶层 | `(base_rows, release_rows) -> dict` | — |
| L5782 | `verification_text_for_target` | 顶层 | `(rows, target) -> str` | — |
| L5807 | `_human_number` | 顶层 | `(value) -> str` | — |
| L5816 | `_human_range` | 顶层 | `(value) -> str` | — |
| L5822 | `release_comparison_lines` | 顶层 | `(comparison) -> list[str]` | — |
| L5841 | `release_revision_recommendation` | 顶层 | `(comparison) -> str` | — |
| L5867 | `write_briefing_ai_prompt` | 顶层 | `(output_dir, predictions, weather_days) -> Path` | — |
| L6048 | `generate_briefing_preview_with_llm` | 顶层 | `(*, prompt_path, three_day_image, seven_day_image, output_dir, api_key_csv...) -> tuple[Path, dict]` | 用完整提示词和两张天气图生成可直接粘贴的简报预览TXT。 |
| L6265 | `generate_historical_control_advice_with_llm` | 顶层 | `(*, preview_path, match_record_path, output_dir, api_key_csv, model) -> tuple[Path, Path, dict]` | 用基本预览和历史匹配记录，单独生成供人工审核的具体管控部分。 |
| L6443 | `copy_weather_publication_images` | 顶层 | `(source_dir, output_dir) -> list[Path]` | — |
| L6457 | `write_daily_release_report` | 顶层 | `(output_dir, *, reference, predictions, comparison, observation_cutoff, ve...) -> Path` | — |
| L6510 | `_write_daily_release_materials` | 顶层 | `(issue_path, payload, run_dir, result_dir, forecast_text) -> Path` | — |
| L6552 | `_recover_daily_release` | 顶层 | `(reference, output_dir, issue_path, payload) -> Path` | — |
| L6590 | `run_daily_release` | 顶层 | `(args, reference) -> Path` | — |
| L6622 | `_generate_daily_forecast` | 顶层 | `(args, reference, output_dir, now, issue_type, cutoff_hour) -> Path` | — |
| L6802 | `run_daily` | 顶层 | `(args) -> Path` | — |
| L6807 | `run_sms` | 顶层 | `(args) -> Path` | — |
| L6818 | `_draft_recap_source` | 顶层 | `(publication) -> Path` | Find the generated recap TXT without downloading or recalculating data. |
| L6834 | `_draft_advice_material` | 顶层 | `(publication, evening, *, material_dir) -> tuple[str, str]` | Read the already-reviewed evening advice materials for the Word draft. |
| L6868 | `write_briefing_draft` | 顶层 | `(publication, evening, evening_path, *, recap_text, recap_source, advice_i...) -> Path` | Write a Word draft from prepared text and prediction materials without side effects. |
| L6939 | `run_draft` | 顶层 | `(args) -> Path` | Generate a human-reviewable Word draft from existing TXT and evening materials. |
| L6971 | `build_argument_parser` | 顶层 | `() -> argparse.ArgumentParser` | — |
| L7026 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_briefing.py`（27 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L125 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L170 | `parse_number` | 顶层 | `(value) -> float \| None` | — |
| L183 | `parse_exported_date` | 顶层 | `(value) -> date \| None` | — |
| L193 | `rank_eq` | 顶层 | `(value, peers, *, ascending) -> int` | 实现 Excel RANK.EQ；并列值排名相同，后续名次留空档。 |
| L200 | `round_pm25_mean` | 顶层 | `(values) -> float` | 按原 Excel 模板的“五成双”规则把 PM2.5 均值修约到一位。 |
| L209 | `round_excel_one` | 顶层 | `(value) -> float` | 复现 Excel ROUND(value, 1)，用于优良率等普通一位小数。 |
| L214 | `aqi_category` | 顶层 | `(aqi) -> str` | — |
| L229 | `validate_portal_page` | 顶层 | `(page, response, page_name, expected_selector) -> None` | Reject login redirects and the portal's HTTP-200 Page500 error immediately. |
| L248 | `validate_export_url` | 顶层 | `(export_url, *, start_date, end_date, national_codes, verity_state, ns_type) -> None` | — |
| L276 | `download_city_daily_data` | 顶层 | `(*, state_path, output_dir, start_date, end_date, expected_stations, show_...) -> tuple[Path, list[dict[str, str]]]` | — |
| L419 | `validate_county_export_url` | 顶层 | `(export_url, *, target_date, station_codes) -> None` | — |
| L443 | `download_county_daily_data` | 顶层 | `(*, state_path, output_dir, target_date, show_browser) -> tuple[Path, list[dict[str, str]]]` | 下载景德镇四区县日均浓度；站点范围为十五五国控＋省控。 |
| L661 | `read_city_records` | 顶层 | `(workbook_path, *, start_date, end_date) -> dict[str, list[Observation]]` | — |
| L689 | `read_baseline_records` | 顶层 | `(workbook_path, *, start_date, end_date) -> dict[str, list[Observation]]` | 读取“数据源各地市”工作表；按固定城市代码与列位置读取，绕开旧文件乱码表头。 |
| L728 | `city_records_to_ledger_daily` | 顶层 | `(records, ledger, *, source_kind) -> dict[str, dict[date, dict[str, float \| None]]]` | Convert briefing observations without discarding an O3 value already stored. |
| L755 | `ledger_daily_to_city_records` | 顶层 | `(daily) -> dict[str, list[Observation]]` | — |
| L767 | `merge_reviewed_baseline` | 顶层 | `(portal, baseline, *, replace_through) -> tuple[dict[str, list[Observation]], date \| None]` | 审核段可采用人工维护总表，原始段始终保留平台新值。 |
| L792 | `current_year_source_periods` | 顶层 | `(end_date, *, policy_date) -> tuple[tuple[date, date] \| None, tuple[date, d...` | 返回简报累计值的审核段和原始段。 |
| L822 | `read_county_summaries` | 顶层 | `(workbook_path) -> list[CountySummary]` | — |
| L854 | `calculate_summaries` | 顶层 | `(records, *, start_date, end_date) -> list[CitySummary]` | — |
| L935 | `format_concentration` | 顶层 | `(value) -> str` | — |
| L939 | `format_city_recap_sentence` | 顶层 | `(target) -> str` | — |
| L954 | `make_county_section` | 顶层 | `(counties) -> str` | — |
| L963 | `build_recap_and_county_text` | 顶层 | `(sentence, counties) -> str` | — |
| L967 | `write_results` | 顶层 | `(*, output_dir, start_date, end_date, stations, summaries, county_stations...) -> None` | — |
| L1056 | `run` | 顶层 | `(args) -> tuple[str, Path]` | — |
| L1293 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_daily_charts.py`（67 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L183 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L259 | `previous_year_date` | 顶层 | `(value) -> date` | 映射到上年同日；闰年2月29日按上年2月28日处理。 |
| L267 | `current_year_daily_periods` | 顶层 | `(target_date, *, policy_date) -> tuple[date \| None, date]` | 计算本年城市日均审核段的截止日和原始段的起始日。 |
| L293 | `new_run_directory` | 顶层 | `(output_root, output_date) -> Path` | — |
| L305 | `daily_download_directory` | 顶层 | `(run_dir) -> Path` | 返回统一下载目录，并兼容单次旧归档的“原始下载”命名。 |
| L316 | `normalize_text` | 顶层 | `(value) -> str` | — |
| L334 | `parse_flagged_number` | 顶层 | `(value) -> float \| None` | — |
| L345 | `parse_hourly_heatmap_number` | 顶层 | `(value) -> float \| None` | 只接受平台小时报表中的纯数值，任何带标值均按无效处理。 |
| L354 | `read_xls_matrix` | 顶层 | `(path) -> list[list[object]]` | — |
| L363 | `_filled_parent_headers` | 顶层 | `(row) -> list[str]` | — |
| L374 | `_find_header_row` | 顶层 | `(matrix, required) -> tuple[int, list[str]]` | — |
| L384 | `_column_index` | 顶层 | `(headers, keys) -> int` | — |
| L396 | `_visible_locator` | 顶层 | `(scope, text) -> 未标注` | — |
| L408 | `_click_first_text` | 顶层 | `(page, labels) -> str` | — |
| L439 | `_report_scopes` | 顶层 | `(page) -> list[Page \| Frame]` | — |
| L443 | `_find_report_scope` | 顶层 | `(page, preferred_url_fragment, require_compare_dates, timeout_seconds) -> Page \| Frame` | — |
| L485 | `_click_comparison_report_tab` | 顶层 | `(page, labels) -> Page \| Frame` | Click the exact county comparison tab and verify its four date fields. |
| L590 | `_select_hourly_tab` | 顶层 | `(page) -> None` | 精确切换到小时值 iframe，避免误用仍留在页面中的五分钟值 iframe。 |
| L611 | `_select_daily_tab` | 顶层 | `(page) -> None` | Switch the station query page to the daily-value report. |
| L636 | `_set_hidden` | 顶层 | `(scope, name, value) -> None` | — |
| L648 | `_wait_for_report_idle` | 顶层 | `(page, scope) -> None` | — |
| L676 | `_set_station_fields` | 顶层 | `(scope, station_codes, station_names) -> None` | — |
| L697 | `_query_and_export` | 顶层 | `(*, page, scope, output_path, start_date, end_date, verity_state, station_...) -> Path` | — |
| L892 | `_open_authenticated_context` | 顶层 | `(state_path, show_browser) -> 未标注` | — |
| L902 | `download_text_report` | 顶层 | `(*, state_path, output_path, parent_labels, report_labels, intermediate_la...) -> Path` | — |
| L930 | `download_text_report → open_report_from_navigation` | 嵌套 | `() -> Page \| Frame` | — |
| L1020 | `select_target_stations` | 顶层 | `(national_stations) -> tuple[list[str], list[str]]` | — |
| L1037 | `select_all_national_stations` | 顶层 | `(national_stations) -> tuple[list[str], list[str]]` | 返回全省国控站清单，并阻止重复代码或重复站名进入小时质控。 |
| L1057 | `parse_dust_accumulation` | 顶层 | `(path) -> list[dict[str, float \| int \| str]]` | 解析剔沙同比报表中的 PM2.5 和优良率基础值/对比值。 |
| L1080 | `parse_dust_accumulation → find_column` | 嵌套 | `(parent_key, child_key) -> int` | — |
| L1130 | `parse_city_daily` | 顶层 | `(paths) -> dict[str, dict[date, dict[str, float \| None]]]` | 合并城市日均导出；后出现的文件覆盖同一城市同一天。 |
| L1177 | `apply_city_daily_quality_corrections` | 顶层 | `(daily, *, target_date, corrections_path, start_date) -> list[dict[str, object]]` | 应用已经由小时原始值核实的人工质控修正，并严格核对原值。 |
| L1246 | `target_daily_is_complete` | 顶层 | `(daily, *, target_date) -> bool` | — |
| L1260 | `replace_target_daily_with_reviewed` | 顶层 | `(daily, reviewed_target, *, target_date) -> None` | — |
| L1272 | `assess_city_daily_quality` | 顶层 | `(daily, *, target_date) -> dict[str, object]` | 用近期稳健基线筛查统计日城市日值的异常抬升。 |
| L1363 | `write_city_daily_quality_control` | 顶层 | `(run_dir, report) -> tuple[Path, Path]` | 同时保存机器可读记录和便于业务人员查看的中文摘要。 |
| L1427 | `parse_hourly_time` | 顶层 | `(value) -> datetime \| None` | — |
| L1437 | `parse_hourly` | 顶层 | `(path, *, start_date, end_date) -> dict[str, object]` | — |
| L1513 | `parse_partial_hourly_for_forecast` | 顶层 | `(path, *, observation_date, cutoff_hour, minimum_valid_stations, minimum_v...) -> dict[str, object]` | 计算预测使用的当日临时污染物状态代理值。 |
| L1702 | `_station_hourly_qc_spike` | 顶层 | `(value, *, peer_values, neighbor_values) -> tuple[bool, list[str], float \| None, float \| ...` | 识别需复核的孤立数值尖峰，不把结果直接当作无效数据。 |
| L1715 | `_station_hourly_qc_spike → exceeds` | 嵌套 | `(reference) -> bool` | — |
| L1740 | `assess_city_daily_with_station_hours` | 顶层 | `(daily, hourly_path, *, target_date, expected_station_names) -> dict[str, object]` | 用全省国控站自然日01时至次日00时PM2.5交叉核对城市日值。 |
| L2073 | `write_station_hourly_daily_quality_control` | 顶层 | `(run_dir, report) -> tuple[Path, Path]` | 保存站点小时值交叉质控的明细和中文摘要。 |
| L2119 | `apply_pollution_days` | 顶层 | `(rows, daily, *, start_date, end_date) -> None` | — |
| L2145 | `apply_prior_good_rates_from_dust` | 顶层 | `(rows, prior_new_standard_rows) -> None` | 把新标准剔沙累计报表的本期优良率写入上年同期列。 |
| L2168 | `_round_one_half_up` | 顶层 | `(value) -> float` | 模拟 Excel ROUND(..., 1) 的五入规则。 |
| L2173 | `_round_pm25_mean` | 顶层 | `(value) -> float` | 复现原模板 PM2.5 均值的“五成双”修约公式。 |
| L2178 | `_percentage_change_one` | 顶层 | `(current, prior) -> float` | 使用已显示的一位小数计算同比，并按 Excel 规则保留1位。 |
| L2188 | `_difference_one` | 顶层 | `(current, prior) -> float` | 计算两项一位小数指标的差值，并按 Excel 规则保留1位。 |
| L2193 | `build_accumulation_rows_from_daily` | 顶层 | `(daily, prior_new_standard_rows, *, start_date, end_date) -> list[dict[str, float \| int \| str]]` | 复现原 Excel 的累计表计算链。 |
| L2319 | `build_jingdezhen_ganzhou_pm25_difference` | 顶层 | `(daily, *, start_date, end_date) -> dict[str, object]` | 复现模板 Q4：景德镇年累计 PM2.5 总量减赣州累计总量。 |
| L2344 | `build_jingdezhen_ganzhou_pm25_difference → number` | 嵌套 | `(value) -> int \| float` | — |
| L2359 | `write_jingdezhen_ganzhou_pm25_difference` | 顶层 | `(run_dir, payload) -> Path \| None` | — |
| L2418 | `build_daily_rows` | 顶层 | `(daily, *, target_date) -> list[dict[str, float \| str]]` | — |
| L2445 | `load_sample_payload_and_write_note` | 顶层 | `(run_dir) -> tuple[dict[str, object], date]` | — |
| L2456 | `build_payload_from_prepared_daily_data` | 顶层 | `(*, target_date, run_dir, decision_date, reviewed_end, raw_start, daily, h...) -> dict[str, object]` | Build one payload from already prepared data for both online and offline modes. |
| L2616 | `build_live_payload` | 顶层 | `(*, target_date, run_dir, state_path, show_browser, allow_daily_qc_alerts,...) -> dict[str, object]` | — |
| L3050 | `build_ledger_only_payload` | 顶层 | `(*, target_date, run_dir, policy_date, allow_daily_qc_alerts) -> dict[str, object]` | Build the daily payload strictly from long-term local data and caches. |
| L3154 | `node_executable` | 顶层 | `() -> str` | — |
| L3173 | `run_daily_chart_builder` | 顶层 | `(payload_path, output_dir, *, output_date, manual_screenshot) -> None` | — |
| L3212 | `run_native_excel_update` | 顶层 | `(payload_path, output_dir, *, output_date) -> tuple[Path, str]` | 用桌面版 Microsoft Excel 更新原模板、重算并原生导出5张图片。 |
| L3289 | `_crop_ranking_content` | 顶层 | `(source) -> Image.Image` | 按实际图表内容收紧排名截图，同时保留少量白色安全边距。 |
| L3332 | `crop_ranking_pngs` | 顶层 | `(output_dir, output_date) -> None` | 收紧正式 Excel 导出的两张排名图，不改变图表纵横比例。 |
| L3346 | `crop_rendered_pngs` | 顶层 | `(output_dir, output_date) -> None` | 裁掉 Excel 表头，并收紧两张排名图的外围空白。 |
| L3372 | `write_manifest` | 顶层 | `(run_dir, payload, sample) -> None` | — |
| L3426 | `run` | 顶层 | `(args) -> Path` | — |
| L3485 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_weekly_charts.py`（70 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L169 | `_CitySnapshotError.__init__` | 方法 | `(path, reason) -> None` | — |
| L193 | `progress` | 顶层 | `(message, *, flush) -> None` | Write optional diagnostic progress without cluttering the launcher UI. |
| L199 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L235 | `resolve_existing_run_dir` | 顶层 | `(path) -> Path` | Normalize the folder used by the manual/offline recovery workflow. |
| L248 | `get_last_completed_sunday` | 顶层 | `(report_date) -> date` | Return the most recent Sunday that finished before the report date. |
| L256 | `previous_year_date` | 顶层 | `(value) -> date` | — |
| L263 | `_calculate_weekly_material_dates` | 顶层 | `(report_date) -> _WeeklyDates` | — |
| L293 | `build_required_weekly_report_filenames` | 顶层 | `(report_date) -> list[tuple[str, str]]` | 按汇报日返回每份周图官方报表的中文用途和文件名，供补数说明和材料检查共用。 |
| L335 | `write_weekly_manual_input_guide` | 顶层 | `(run_dir, report_date) -> None` | — |
| L362 | `_has_valid_download_file_format` | 顶层 | `(candidate_path) -> bool` | Only reuse complete files from an earlier run for the same report date. |
| L384 | `_find_or_reuse_same_day_file` | 顶层 | `(run_dir, filename, read_candidate_data) -> tuple[Path, _Material \| None] \| None` | Return the local path and any data produced while checking the selected file. |
| L392 | `_find_or_reuse_same_day_file → read_candidate` | 嵌套 | `(path) -> tuple[Path, _Material \| None] \| None` | — |
| L437 | `_download_with_retry` | 顶层 | `(label, action) -> 未标注` | Retry only the failed item once; completed items remain on disk. |
| L457 | `require_local_weekly_file` | 顶层 | `(run_dir, filename, validate) -> Path` | — |
| L470 | `_locate_official_report_and_record_source` | 顶层 | `(run_dir, filename) -> _MaterialResult[Path]` | — |
| L483 | `validate_city_daily_range` | 顶层 | `(daily, *, start_date, end_date) -> None` | — |
| L504 | `prepare_city_daily_from_ledger` | 顶层 | `(*, ledger_path, raw_dir, reviewed_period, raw_period, downloader) -> tuple[dict[str, dict[date, dict[str, float \| ...` | Use weekly raw/reviewed source layers without daily manual/effective rules. |
| L612 | `apply_weekly_city_effective_values` | 顶层 | `(daily, *, raw_dir, start_date, target_date, reviewed_period, raw_period, ...) -> tuple[Path, dict[str, object]]` | Apply the same Python correction/Excel priority used by daily charts. |
| L681 | `reuse_historical_national_stations` | 顶层 | `(raw_dir) -> list[dict[str, str]]` | Copy the newest validated national-station selector log into this run. |
| L707 | `_read_local_city_snapshot` | 顶层 | `(raw_dir, *, reviewed_period, raw_period, week_start) -> tuple[Path, dict[str, dict[date, dict[str, fl...` | — |
| L784 | `_load_current_city_daily` | 顶层 | `(*, calendar_raw, calendar_reviewed, run_dir, week_start) -> _MaterialResult[_CityDaily]` | — |
| L791 | `_load_current_city_daily → valid_city_week_cache` | 嵌套 | `(path) -> bool` | The city file must really cover every city/day of the target week. |
| L843 | `_prepare_current_city_daily` | 顶层 | `(*, calendar_raw, calendar_reviewed, calendar_start, cutoff, raw, show_bro...) -> tuple[_MaterialResult[_CityDaily], list[dict[...` | — |
| L865 | `_prepare_current_city_daily → download_missing_city_range` | 嵌套 | `(source_kind, range_start, range_end) -> tuple[Path, list[dict[str, str]]]` | — |
| L921 | `rank_eq` | 顶层 | `(value, values, *, ascending) -> int` | — |
| L927 | `calculate_city_daily_ranks_and_weekly_means` | 顶层 | `(daily, week_start) -> tuple[list[dict[str, Any]], list[dict[str, An...` | — |
| L966 | `build_prior_city_month_cache_query` | 顶层 | `(start_date, end_date) -> dict[str, object]` | — |
| L981 | `_prepare_prior_city_month` | 顶层 | `(*, prior_month_end, prior_month_start, raw, show_browser, state) -> _MaterialResult[Path]` | — |
| L995 | `_prepare_prior_city_month → validate_prior_city_month` | 嵌套 | `(path) -> None` | — |
| L1000 | `_prepare_prior_city_month → download_prior_city_month` | 嵌套 | `(_destination) -> Path` | — |
| L1036 | `extract_calendar_pollutant_values` | 顶层 | `(daily, *, year, month, pollutant, include_leading_days) -> dict[str, float]` | — |
| L1059 | `parse_station_daily` | 顶层 | `(path) -> dict[str, dict[date, float \| None]]` | — |
| L1088 | `validate_station_week_file` | 顶层 | `(path, week_start) -> bool` | Verify a station export before it can be cached or used downstream. |
| L1095 | `validate_station_daily_range` | 顶层 | `(path, *, start_date, end_date) -> dict[str, dict[date, float \| None]]` | Require one official row per station/date, while allowing a real blank value. |
| L1119 | `prepare_station_daily_from_ledger` | 顶层 | `(*, ledger_path, raw_dir, start_date, end_date, downloader, project_dir, e...) -> tuple[dict[str, dict[date, float \| None]], di...` | Use official station daily records locally first and download missing dates only. |
| L1262 | `read_station_daily_run_snapshot` | 顶层 | `(path, *, start_date, end_date) -> dict[str, dict[date, float \| None]] \| None` | — |
| L1297 | `_load_weekly_station_daily` | 顶层 | `(*, cutoff, run_dir, week_start) -> _MaterialResult[_StationDaily]` | — |
| L1333 | `_prepare_weekly_station_daily` | 顶层 | `(*, cutoff, national_stations, raw, show_browser, state, week_start) -> _MaterialResult[_StationDaily]` | — |
| L1347 | `_prepare_weekly_station_daily → download_missing_station_range` | 嵌套 | `(range_start, range_end, destination) -> Path` | — |
| L1356 | `_prepare_weekly_station_daily.<locals>.download_missing_station_range → perform_download` | 嵌套 | `() -> Path` | — |
| L1402 | `build_station_week_payload` | 顶层 | `(rows, week_start) -> tuple[list[dict[str, Any]], list[dict[str, st...` | Build seven station-day rows while preserving legitimate station gaps. |
| L1434 | `load_county_comparison_stations` | 顶层 | `(*, state_path, output_dir, show_browser) -> list[dict[str, str]]` | 读取全省县区同比报表所需的十五五国控＋省控站点。 |
| L1527 | `build_county_comparison_cache_query` | 顶层 | `(start_date, end_date) -> dict[str, object]` | Exact current query identity for the existing county cumulative export. |
| L1547 | `parse_county_comparison` | 顶层 | `(path) -> list[dict[str, Any]]` | Parse the province-wide county comparison export used by the weekly table. |
| L1653 | `_prepare_county_comparison` | 顶层 | `(*, cutoff, raw, show_browser, state) -> _MaterialResult[Path]` | — |
| L1661 | `_prepare_county_comparison → download_county_comparison` | 嵌套 | `(destination) -> Path` | — |
| L1706 | `parse_noise_query_rows` | 顶层 | `(path, source) -> list[dict[str, Any]]` | Parse station-report or noise-query exports into the template A:W schema. |
| L1770 | `parse_noise_query_rows → find_index` | 嵌套 | `(options) -> int \| None` | — |
| L1785 | `parse_noise_query_rows → serialized` | 嵌套 | `(value) -> Any` | — |
| L1799 | `parse_noise_query_rows → station_type_code` | 嵌套 | `(value) -> int \| None` | — |
| L1835 | `merge_noise_records` | 顶层 | `(reviewed_current, raw_current) -> list[dict[str, Any]]` | Merge source segments; raw data wins if an overlap ever occurs. |
| L1851 | `validate_noise_coverage` | 顶层 | `(rows, *, start, end) -> dict[date, list[str]]` | Allow one disconnected site per day; reject broader data loss. |
| L1890 | `noise_file_has_coverage` | 顶层 | `(path, start, end) -> bool` | Return whether a cached weekly noise segment is safe to reuse. |
| L1900 | `calculate_noise_rates` | 顶层 | `(rows, *, cutoff) -> tuple[dict[str, float], dict[str, dict[str, A...` | — |
| L1969 | `run_noise_download` | 顶层 | `(cutoff, run_dir) -> tuple[list[Path], Path]` | — |
| L2042 | `_reuse_weekly_noise` | 顶层 | `(cutoff, run_dir) -> tuple[list[dict[str, Any]], list[str]]` | — |
| L2049 | `_reuse_weekly_noise → read_segment` | 嵌套 | `(path) -> list[dict[str, Any]]` | — |
| L2068 | `_prepare_weekly_noise` | 顶层 | `(cutoff, run_dir) -> _NoiseResult` | — |
| L2090 | `_load_weekly_noise` | 顶层 | `(cutoff, run_dir) -> _NoiseResult` | — |
| L2104 | `build_weekly_sample_payload` | 顶层 | `(report_date) -> dict[str, Any]` | — |
| L2254 | `_assemble_weekly_payload` | 顶层 | `(*, dates, city, prior_month, stations, county, noise) -> dict[str, Any]` | — |
| L2367 | `prepare_weekly_materials_and_build_payload` | 顶层 | `(report_date, run_dir, state, show_browser) -> dict[str, Any]` | — |
| L2420 | `load_weekly_materials_and_build_payload` | 顶层 | `(report_date, run_dir) -> dict[str, Any]` | — |
| L2465 | `check_weekly_materials` | 顶层 | `(report_date, run_dir) -> list[tuple[str, bool, Path]]` | Check the local materials required by the offline chart phase. |
| L2482 | `check_weekly_materials → friendly_label` | 嵌套 | `(filename) -> str` | — |
| L2499 | `check_weekly_materials → is_valid` | 嵌套 | `(path) -> bool` | — |
| L2570 | `check_and_write_weekly_material_status` | 顶层 | `(report_date, run_dir) -> bool` | Print and archive the boundary between preparation and generation. |
| L2593 | `wps_export_powershell_executable` | 顶层 | `() -> str` | 定位仅供 WPS 图像导出使用的 PowerShell 7。 |
| L2619 | `generate_weekly_outputs` | 顶层 | `(run_dir, payload_path) -> None` | Generate XLSX/PNG from the local payload using the mixed renderer. |
| L2697 | `main` | 顶层 | `(argv) -> int` | — |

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
| L68 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L107 | `make_archive` | 顶层 | `(report_date, output_dir) -> Path` | — |
| L119 | `require_session` | 顶层 | `() -> None` | — |
| L124 | `visible_top_menu_item` | 顶层 | `(page, name) -> 未标注` | 兼容平台样式/ARIA未完整加载时仍可见的顶栏LI。 |
| L142 | `open_authenticated_noise_page` | 顶层 | `(context, archive) -> Page` | — |
| L172 | `save_diagnostics` | 顶层 | `(page, archive, label) -> None` | 失败时只保存页面结构和截图，不保存请求头、Cookie 或登录字段。 |
| L194 | `open_menu_item` | 顶层 | `(page, parent_name, item_name, archive) -> None` | 打开顶栏 hover 子菜单中的指定页面。 |
| L239 | `open_report` | 顶层 | `(page, report_name, archive) -> None` | 进入“数据报表”下的指定报表。 |
| L244 | `open_query` | 顶层 | `(page, query_name, archive) -> None` | 进入“数据查询”下的指定查询页面。 |
| L249 | `click_exact` | 顶层 | `(page, text, archive, label) -> None` | — |
| L261 | `click_tab` | 顶层 | `(page, text, archive, label) -> None` | 点击可见报表页签，避免同名隐藏面板干扰。 |
| L272 | `select_radio` | 顶层 | `(page, group_id, value, archive, label) -> None` | 选择指定 Ant Design 单选按钮。 |
| L288 | `set_visible_date_inputs` | 顶层 | `(page, start, end, archive, label) -> None` | 通过真实日历交互设置日期范围，并核对组件最终值。 |
| L291 | `set_visible_date_inputs → click_day` | 嵌套 | `(target) -> None` | — |
| L308 | `set_visible_date_inputs.<locals>.click_day → month_index` | 嵌套 | `(panel) -> int` | — |
| L352 | `set_year` | 顶层 | `(page, year, archive) -> None` | 设置功能区年报的年份选择器。 |
| L374 | `choose_jdz_seven_sites` | 顶层 | `(page, archive) -> None` | 选择景德镇全部 7 个功能区点；名称取自用户提供的日报截图。 |
| L415 | `choose_all_province_cities` | 顶层 | `(page, archive) -> None` | 在功能区年报的城市树中选择江西省全部11个设区市。 |
| L443 | `export_excel` | 顶层 | `(page, archive, filename) -> Path` | — |
| L445 | `export_excel → visible_button` | 嵌套 | `(text) -> 未标注` | — |
| L452 | `export_excel → wait_until_export_enabled` | 嵌套 | `(seconds) -> bool` | — |
| L513 | `read_export_matrix` | 顶层 | `(path) -> list[tuple[Any, ...]]` | Read platform exports by signature because some .xlsx files are BIFF8/OLE. |
| L532 | `find_missing_station_days` | 顶层 | `(path, *, start, end) -> dict[date, list[str]]` | Return missing Jingdezhen site/day keys from one official export. |
| L602 | `validate_station_range_coverage` | 顶层 | `(path, *, start, end, allow_single_missing_per_day) -> dict[date, list[str]]` | — |
| L621 | `normalize_noise_query_export` | 顶层 | `(source, target) -> Path` | Convert the live noise-query export to the station-report schema. |
| L649 | `normalize_noise_query_export → column` | 嵌套 | `(options) -> int \| None` | — |
| L670 | `normalize_noise_query_export → value_at` | 嵌套 | `(row, name) -> Any` | — |
| L685 | `normalize_noise_query_export → level_and_status` | 嵌套 | `(name, limit) -> tuple[Any, str]` | — |
| L727 | `download_noise_daily_query_range` | 顶层 | `(page, start, end, archive, filename, *, data_type) -> Path` | 从“数据查询→噪声数据查询→日均值”下载景德镇7站数据。 |
| L751 | `download_station_range` | 顶层 | `(page, start, end, archive, filename, *, data_type) -> Path` | — |
| L822 | `download_recent_station_days` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L842 | `download_weekly_compliance_ranges` | 顶层 | `(page, cutoff, archive) -> list[Path]` | 下载周表达标率所需的本年审核段和原始段。 |
| L870 | `download_assessment_ranges` | 顶层 | `(page, report_date, archive) -> list[Path]` | — |
| L918 | `download_assessment_current` | 顶层 | `(page, report_date, archive) -> list[Path]` | — |
| L952 | `download_assessment_previous` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L973 | `download_functional_year` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L987 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/noise_generate.py`（27 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L94 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L113 | `find_one` | 顶层 | `(folder, pattern) -> Path` | — |
| L120 | `read_xlsx_rows` | 顶层 | `(path) -> list[dict[str, Any]]` | — |
| L153 | `read_xlsx_matrix` | 顶层 | `(path) -> list[tuple[Any, ...]]` | — |
| L161 | `write_rows_workbook` | 顶层 | `(rows, path) -> None` | 保存程序实际采用的混合口径明细，便于在 Excel 中人工复核。 |
| L178 | `parse_day` | 顶层 | `(value) -> date` | — |
| L192 | `normalize_status` | 顶层 | `(value) -> str` | — |
| L202 | `merge_current_station_rows` | 顶层 | `(reviewed_rows, raw_recent_rows, cutoff) -> list[dict[str, Any]]` | 合并本年站点日报：最近两日原始，更早日期审核。 |
| L246 | `merge_assessment_station_rows` | 顶层 | `(reviewed_rows, raw_recent_rows, cutoff) -> list[dict[str, Any]]` | 图1与图3共用最近两日原始、更早审核的统一结果。 |
| L256 | `_confirmed_source` | 顶层 | `(value) -> str` | — |
| L263 | `_read_persistent_source_sheet` | 顶层 | `(workbook_path, sheet_name, *, header_row, first_data_row) -> dict[str, str]` | — |
| L307 | `load_persistent_source_map` | 顶层 | `(report_date, ledger_dir) -> dict[str, str]` | 读取全年主台账，再用当前周表的显式填写覆盖同日同站记录。 |
| L330 | `load_source_map` | 顶层 | `(folder, current_day) -> dict[str, str]` | 合并历史台账与当夜结果；本次未取得的当日归因不使用台账顶替。 |
| L363 | `build_weekly_noise_status_payload` | 顶层 | `(station_rows, report_date, source_map) -> dict[str, Any]` | — |
| L410 | `build_annual_noise_ranking_payload` | 顶层 | `(matrix) -> dict[str, Any]` | — |
| L435 | `build_noise_assessment_payload` | 顶层 | `(current_rows, previous_rows, cutoff) -> dict[str, Any]` | — |
| L504 | `_windows_process_ids_by_name` | 顶层 | `(image_name) -> frozenset[int]` | — |
| L542 | `_runtime_state` | 顶层 | `(path, token, powershell_pid) -> dict[str, Any] \| None` | — |
| L560 | `_windows_process_image_name` | 顶层 | `(pid) -> str` | — |
| L593 | `_terminate_exact_excel_process` | 顶层 | `(pid, protected_excel_pids) -> tuple[bool, str]` | 只终止 PowerShell 状态文件明确登记的单个 EXCEL.EXE。 |
| L641 | `_wait_for_process_exit` | 顶层 | `(pid, timeout_seconds) -> bool` | — |
| L650 | `_stop_owned_excel_and_powershell` | 顶层 | `(process, runtime_state_path, runtime_token, protected_excel_pids) -> tuple[str, ...]` | — |
| L681 | `_png_is_complete` | 顶层 | `(path) -> bool` | — |
| L695 | `_artifacts_ready_for_shutdown` | 顶层 | `(workbook_path, image_paths) -> bool` | — |
| L703 | `validate_final_artifacts` | 顶层 | `(workbook_path, image_paths) -> list[str]` | — |
| L727 | `run_excel_updater` | 顶层 | `(command, *, workbook_path, image_paths, runtime_state_path, runtime_token...) -> ExcelUpdateResult` | — |
| L812 | `main` | 顶层 | `() -> int` | — |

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

## `noise_briefing/noise_menu.py`（30 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L45 | `_blob` | 顶层 | `(data) -> tuple[DataBlob, ctypes.Array]` | — |
| L51 | `protect_text` | 顶层 | `(text) -> str` | 使用 Windows DPAPI，仅允许当前 Windows 用户解密。 |
| L73 | `unprotect_text` | 顶层 | `(encoded) -> str` | — |
| L88 | `load_credentials` | 顶层 | `(path, label) -> tuple[str, str] \| None` | — |
| L99 | `save_credentials` | 顶层 | `(path, username, password) -> None` | — |
| L109 | `load_credentials_or_prompt` | 顶层 | `(path, label) -> tuple[str, str, bool]` | — |
| L124 | `forget_credentials` | 顶层 | `() -> int` | — |
| L132 | `run_stream` | 顶层 | `(arguments, *, environment) -> tuple[int, list[str]]` | 实时显示子程序中文输出，同时保留关键路径供菜单继续使用。 |
| L160 | `node_executable` | 顶层 | `() -> str` | — |
| L179 | `make_run_folder` | 顶层 | `(report_date) -> Path` | 为一次下载和后续出图创建共用目录。 |
| L192 | `ask_report_date` | 顶层 | `() -> date` | — |
| L208 | `run_audit_login` | 顶层 | `(*, force) -> int` | — |
| L226 | `check_audit_session` | 顶层 | `() -> int` | — |
| L235 | `ensure_audit_session` | 顶层 | `() -> int` | — |
| L243 | `download_audit_data` | 顶层 | `(report_date, archive) -> int` | — |
| L267 | `prepare_status_records` | 顶层 | `(report_date, input_dir) -> int` | 生成混合口径数据并刷新客观达标状态；不提前生成正式三图。 |
| L294 | `run_download_and_prepare` | 顶层 | `(report_date) -> int` | 下载或复用省平台数据，只刷新客观状态，不提前生成正式三图。 |
| L335 | `run_download_and_prepare_status` | 顶层 | `() -> int` | — |
| L340 | `find_latest_generated_archive` | 顶层 | `(report_date) -> Path \| None` | 查找已经生成混合口径年表和噪声图表载荷的最近归档。 |
| L354 | `update_persistent_noise_records` | 顶层 | `(report_date, input_dir) -> int` | 刷新全年主台账、固定7日确认周表及全年月日历，并保留人工声源。 |
| L426 | `run_update_persistent_noise_records` | 顶层 | `() -> int` | — |
| L432 | `find_latest_complete_archive` | 顶层 | `(report_date) -> Path \| None` | — |
| L459 | `generate_three_images` | 顶层 | `(report_date, input_dir) -> int` | 读取固定台账中的人工声源，生成正式Excel和三张图。 |
| L499 | `regenerate_images_from_latest_archive` | 顶层 | `() -> int` | — |
| L511 | `run_legacy_source_login` | 顶层 | `() -> int` | 旧声源平台仅供专项统计，不参与正式日报图表。 |
| L536 | `run_legacy_source_statistics` | 顶层 | `() -> int` | 单独下载声源识别数据并生成旧版声源类型统计。 |
| L578 | `legacy_tools_menu` | 顶层 | `() -> int` | 收纳不参与正式日报数据流的旧声源平台能力。 |
| L605 | `show_menu` | 顶层 | `() -> None` | — |
| L621 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L652 | `main` | 顶层 | `(argv) -> int` | — |

## `noise_briefing/source_noise_download.py`（11 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L48 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L56 | `click_visible_text` | 顶层 | `(page, text) -> None` | — |
| L64 | `save_diagnostics` | 顶层 | `(page, output_dir) -> None` | — |
| L71 | `download_source_excel` | 顶层 | `(page, report_date, output_dir) -> Path` | — |
| L115 | `download_source_excel → capture_response` | 嵌套 | `(response) -> None` | — |
| L192 | `normalize_source_text` | 顶层 | `(value) -> str` | — |
| L196 | `parse_datetime` | 顶层 | `(value) -> datetime` | — |
| L207 | `_sort_source_counts` | 顶层 | `(counter) -> list[tuple[str, int]]` | — |
| L212 | `write_source_statistics` | 顶层 | `(records, output_dir) -> Path` | Write an auditable daily summary of every recognized source type. |
| L292 | `summarize_source` | 顶层 | `(path, output_dir) -> Path` | — |
| L392 | `main` | 顶层 | `() -> int` | — |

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
| L32 | `is_official_xls` | 顶层 | `(path) -> bool` | — |
| L44 | `file_sha256` | 顶层 | `(path) -> str` | — |
| L54 | `_new_index` | 顶层 | `() -> dict[str, object]` | — |
| L59 | `load_report_cache_index` | 顶层 | `(path) -> dict[str, object]` | — |
| L70 | `save_report_cache_index` | 顶层 | `(path, payload) -> None` | — |
| L81 | `report_request_key` | 顶层 | `(category, query) -> str` | — |
| L88 | `_validate_official_file` | 顶层 | `(path, validator) -> None` | — |
| L99 | `_copy_verified_file` | 顶层 | `(source_path, target_path, *, expected_digest) -> None` | — |
| L122 | `register_official_report` | 顶层 | `(*, index_path, cache_root, category, query, source_path, validator, origin) -> dict[str, object]` | Validate and register one untouched official XLS for an exact request. |
| L181 | `_cached_entry` | 顶层 | `(*, index_path, category, query, validator) -> dict[str, object] \| None` | — |
| L201 | `get_cached_official_report` | 顶层 | `(*, index_path, category, query, validator) -> tuple[Path, dict[str, object]]` | Read one exact validated cache entry without copying, scanning or downloading. |
| L231 | `_find_historical_candidates` | 顶层 | `(roots, filename, destination) -> list[Path]` | — |
| L258 | `_build_acquisition_audit` | 顶层 | `(status, *, request_key, entry, downloaded, historical_source) -> dict[str, object]` | — |
| L279 | `acquire_official_report` | 顶层 | `(*, index_path, cache_root, category, query, destination, validator, downl...) -> tuple[Path, dict[str, object]]` | Use manual/cache/history first, otherwise download, while always archiving. |

## `organize_daily_archives.py`（23 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L35 | `sha256` | 顶层 | `(path) -> str` | — |
| L43 | `is_download_material` | 顶层 | `(path) -> bool` | — |
| L50 | `legacy_excel_values_equal` | 顶层 | `(source, target) -> bool` | 比较旧版 xls 的表名、范围、单元格类型和值，忽略容器元数据。 |
| L102 | `ArchiveOrganizer.record` | 方法 | `(action) -> None` | — |
| L105 | `ArchiveOrganizer.record_file_conflict` | 方法 | `(source, target) -> None` | — |
| L108 | `ArchiveOrganizer.ensure_directory` | 方法 | `(path) -> None` | — |
| L112 | `ArchiveOrganizer.files_equal` | 方法 | `(source, target) -> bool` | — |
| L120 | `ArchiveOrganizer.remove_identical_duplicate` | 方法 | `(source, target) -> bool` | — |
| L130 | `ArchiveOrganizer.move_file` | 方法 | `(source, target, *, stat_key) -> bool` | — |
| L140 | `ArchiveOrganizer.copy_file` | 方法 | `(source, target, *, stat_key) -> bool` | — |
| L153 | `ArchiveOrganizer.find_chart_run_directories` | 方法 | `() -> list[Path]` | — |
| L162 | `ArchiveOrganizer.organize_daily_charts` | 方法 | `() -> None` | — |
| L184 | `ArchiveOrganizer.find_recap_directories` | 方法 | `() -> list[Path]` | — |
| L190 | `ArchiveOrganizer.organize_recap_outputs` | 方法 | `() -> None` | — |
| L204 | `ArchiveOrganizer.recap_download_sources` | 方法 | `(recap_dir) -> list[Path]` | — |
| L219 | `ArchiveOrganizer.copy_recap_output` | 方法 | `(recap_dir, brief_dir, name) -> None` | — |
| L249 | `ArchiveOrganizer.write_brief_manifest` | 方法 | `(brief_dir, publication, recap_dir, download_names) -> None` | — |
| L279 | `ArchiveOrganizer.organize_daily_briefs` | 方法 | `() -> None` | — |
| L311 | `ArchiveOrganizer.run` | 方法 | `() -> None` | — |
| L316 | `ArchiveOrganizer.report` | 方法 | `() -> dict[str, object]` | — |
| L330 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L337 | `write_report` | 顶层 | `(project, payload) -> Path` | — |
| L358 | `main` | 顶层 | `() -> int` | — |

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
| L14 | `split_reviewed_and_raw_periods` | 顶层 | `(start_date, cutoff) -> tuple[Period \| None, Period]` | Split a range into reviewed history followed by raw recent data. |

## `station_daily_ledger.py`（10 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L23 | `new_station_daily_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L32 | `load_station_daily_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L42 | `save_station_daily_ledger` | 顶层 | `(path, ledger) -> None` | — |
| L53 | `merge_station_daily_source` | 顶层 | `(ledger, rows, *, source_file, query_start, query_end, source_kind, downlo...) -> dict[str, object]` | Merge one official daily export by station/date and retain changed values. |
| L119 | `find_missing_station_daily_dates` | 顶层 | `(ledger, *, stations, start_date, end_date) -> list[date]` | Return dates for which at least one required station record is absent. |
| L140 | `contiguous_date_ranges` | 顶层 | `(days) -> list[tuple[date, date]]` | — |
| L155 | `materialize_station_daily` | 顶层 | `(ledger, *, stations, start_date, end_date) -> dict[str, dict[date, float \| None]]` | — |
| L184 | `station_daily_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L193 | `_find_node_executable` | 顶层 | `() -> str` | — |
| L210 | `export_station_daily_workbook` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path) -> Path` | Export a read-only review workbook; JSON remains the machine source. |

## `station_hourly_ledger.py`（34 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L35 | `_new_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L46 | `load_hourly_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L62 | `save_hourly_ledger` | 顶层 | `(path, ledger) -> None` | — |
| L73 | `_normalize` | 顶层 | `(value) -> str` | — |
| L89 | `_read_xls_matrix` | 顶层 | `(path) -> list[list[object]]` | — |
| L98 | `_find_header` | 顶层 | `(matrix) -> tuple[int, list[str]]` | — |
| L107 | `_column` | 顶层 | `(headers, *keys) -> int` | — |
| L118 | `_parse_hour` | 顶层 | `(value) -> datetime \| None` | — |
| L128 | `_plain_number` | 顶层 | `(value) -> float \| None` | — |
| L144 | `_reported_number` | 顶层 | `(value) -> float \| None` | — |
| L155 | `_pollutant_cell` | 顶层 | `(value) -> dict[str, object]` | — |
| L184 | `parse_four_station_official_export` | 顶层 | `(path, *, expected_stations) -> list[dict[str, object]]` | Parse an untouched official XLS and preserve raw text/quality markers. |
| L245 | `_sha256` | 顶层 | `(path) -> str` | — |
| L253 | `merge_hourly_records` | 顶层 | `(ledger, records, *, export_id, imported_at) -> dict[str, int]` | Merge by station+actual hour; newer imports win and changes are audited. |
| L322 | `import_four_station_official_export` | 顶层 | `(*, ledger_path, cache_root, source_path, expected_stations, origin) -> dict[str, object]` | Parse, cache and merge one official export without altering the source. |
| L394 | `_normalize_manual_action` | 顶层 | `(value) -> str` | — |
| L405 | `_finite_manual_number` | 顶层 | `(value) -> float \| None` | — |
| L414 | `effective_hourly_value` | 顶层 | `(cell) -> float \| None` | Compute the sole effective value; renderers never re-apply audit actions. |
| L428 | `_normalize_ledger_cell` | 顶层 | `(cell) -> None` | Backfill Stage-3 fields without altering the preserved platform raw fields. |
| L438 | `_raw_cell_snapshot` | 顶层 | `(cell) -> dict[str, object]` | — |
| L453 | `apply_manual_quality_actions` | 顶层 | `(ledger, actions, *, source_workbook, imported_at) -> dict[str, object]` | Apply only manual columns to existing raw cells and preserve an audit trail. |
| L539 | `station_hourly_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L548 | `_find_node_executable` | 顶层 | `() -> str` | — |
| L565 | `import_excel_manual_quality_actions` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path) -> dict[str, object]` | Read only the three manual columns, then let Python form effective values. |
| L633 | `export_station_hourly_manual_workbook` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path, preview_path) -> Path` | Export raw/manual/effective columns; the workbook contains no business formulas. |
| L681 | `build_expected_window_hours` | 顶层 | `(start_date, end_date) -> list[datetime]` | — |
| L691 | `query_hourly_records` | 顶层 | `(ledger, *, stations, start_time, end_time) -> dict[str, dict[datetime, dict[str, object]]]` | Future-facing API: return full ledger records for an arbitrary range. |
| L710 | `check_hourly_window_coverage` | 顶层 | `(ledger, *, stations, start_date, end_date, require_source_files) -> dict[str, object]` | — |
| L757 | `build_hourly_payload_from_ledger` | 顶层 | `(ledger, *, stations, start_date, end_date, require_source_files) -> dict[str, object]` | — |
| L806 | `get_hourly_payload_offline` | 顶层 | `(*, ledger_path, stations, start_date, end_date) -> tuple[dict[str, object], dict[str, object]]` | Read a complete window from ledger records only; never imports or downloads. |
| L851 | `bootstrap_hourly_ledger_from_archives` | 顶层 | `(*, ledger_path, cache_root, archive_roots, expected_stations) -> dict[str, object]` | — |
| L882 | `import_manual_hourly_exports` | 顶层 | `(*, ledger_path, cache_root, manual_directory, expected_stations) -> list[dict[str, object]]` | — |
| L905 | `_copy_window_sources` | 顶层 | `(ledger, *, status, stations, start_date, end_date, destination) -> list[Path]` | — |
| L949 | `acquire_four_station_hourly_window` | 顶层 | `(*, ledger_path, cache_root, archive_roots, manual_directory, destination,...) -> tuple[Path, dict[str, object], dict[str, obje...` | Reuse a complete ledger window; otherwise safely download the full window. |
