# 全项目生产函数完整索引（AST 自动生成）

> **统计基线**：**32 个生产模块 / 752 个函数**（675 个顶层函数 + 29 个类方法 + 48 个嵌套函数/闭包）。  
> **生成方式**：`python tools/generate_function_map.py --index-out docs/FUNCTION_INDEX.md`（严格只读，零启发式猜测；文档说明列仅展示源码真实 docstring 首行，无 docstring 时标 `—`）。  
> **架构总图与核心调用关系**：请返回阅读根目录 [FUNCTION_MAP.md](../FUNCTION_MAP.md)。

## `briefing_launcher.py`（43 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L41 | `SuiteTaskResult.succeeded` | 方法 | `() -> bool` | — |
| L45 | `SuiteTaskResult.skipped` | 方法 | `() -> bool` | — |
| L49 | `pause` | 顶层 | `() -> None` | — |
| L53 | `run_python` | 顶层 | `(*arguments, suppress_auto_open) -> int` | — |
| L63 | `run_air_login` | 顶层 | `() -> int` | — |
| L75 | `check_air_session` | 顶层 | `() -> int` | Check the reusable air-platform session without opening a login prompt. |
| L80 | `ensure_air_session` | 顶层 | `() -> int` | Verify and, only when needed, refresh the air-platform session in place. |
| L88 | `require` | 顶层 | `(path, message) -> bool` | — |
| L96 | `login_center` | 顶层 | `() -> int` | — |
| L137 | `previous_month_same_day` | 顶层 | `(value) -> date` | — |
| L143 | `evening_forecast` | 顶层 | `() -> int` | — |
| L172 | `preview` | 顶层 | `() -> int` | — |
| L217 | `daily` | 顶层 | `() -> int` | — |
| L232 | `hourly_weather_table` | 顶层 | `() -> int` | Generate the standalone three-day hourly weather workbook for PPT use. |
| L269 | `generate_recap_and_sms` | 顶层 | `(report_date, *, suppress_auto_open) -> int` | 获取昨日数据，生成回顾、区县排名和可独立发布的文字短报。 |
| L294 | `edit_provincial_guidance` | 顶层 | `() -> int` | — |
| L309 | `configure_forecast_api` | 顶层 | `() -> int` | Configure only the machine-local API key while preserving the bundled model. |
| L362 | `sms_only` | 顶层 | `() -> int` | — |
| L374 | `briefing_draft` | 顶层 | `() -> int` | Generate a Word draft from the existing recap TXT and forecast materials. |
| L400 | `daily_charts` | 顶层 | `() -> int` | — |
| L418 | `latest_prepared_weekly_run` | 顶层 | `(report_date) -> Path \| None` | Return the latest successful data-preparation archive for the day. |
| L435 | `weekly_charts` | 顶层 | `() -> int` | — |
| L497 | `weekly_charts_from_existing` | 顶层 | `() -> int` | — |
| L535 | `download_center` | 顶层 | `() -> int` | — |
| L539 | `noise_briefing` | 顶层 | `() -> int` | — |
| L543 | `ask_suite_report_date` | 顶层 | `() -> date` | Ask once for the business reference date shared by the whole suite. |
| L558 | `_run_directories` | 顶层 | `(root, report_date) -> set[Path]` | — |
| L565 | `_newest_new_run` | 顶层 | `(root, report_date, before) -> Path \| None` | — |
| L575 | `generate_short_report_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Fetch the recap data and generate only the standalone text report. |
| L592 | `generate_daily_charts_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Run the existing five-chart CLI with an explicit publication date. |
| L615 | `generate_noise_briefing_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Prepare noise compliance status; formal images wait for manual source review. |
| L633 | `generate_weekly_charts_for_date` | 顶层 | `(report_date, *, suppress_auto_open) -> tuple[int, Path \| None]` | Run the existing weekly preparation and local generation stages without prompts. |
| L665 | `_execute_suite_task` | 顶层 | `(index, total, label, runner, *, creates_graphs) -> SuiteTaskResult` | — |
| L702 | `_collect_suite_task` | 顶层 | `(label, runner, *, creates_graphs) -> SuiteTaskResult` | Execute one suite task without adding another numbered console section. |
| L727 | `_print_suite_task_status` | 顶层 | `(result, *, indent) -> None` | — |
| L736 | `run_full_suite` | 顶层 | `(report_date, *, include_weekly) -> int` | Run the daily or weekly top-level suite using only existing formal CLIs. |
| L893 | `daily_full_suite` | 顶层 | `() -> int` | — |
| L900 | `weekly_full_suite` | 顶层 | `() -> int` | — |
| L907 | `air_briefing_menu` | 顶层 | `() -> int` | — |
| L931 | `air_briefing_more_menu` | 顶层 | `() -> int` | 放置日常预测以外的补生成和单独更新入口。 |
| L956 | `advanced_menu` | 顶层 | `() -> int` | — |
| L989 | `main_menu` | 顶层 | `() -> int` | — |
| L1027 | `main` | 顶层 | `() -> int` | — |

## `build_advice_library.py`（8 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L24 | `_paragraphs` | 顶层 | `(path) -> list[str]` | — |
| L28 | `_find` | 顶层 | `(lines, prefix) -> int \| None` | — |
| L35 | `_slice_until` | 顶层 | `(lines, start, stop_prefixes) -> list[str]` | — |
| L47 | `_tags` | 顶层 | `(text) -> list[str]` | — |
| L61 | `_actions` | 顶层 | `(text) -> list[str]` | — |
| L76 | `parse_brief` | 顶层 | `(path) -> dict \| None` | — |
| L111 | `build_library` | 顶层 | `(source, output) -> dict` | — |
| L163 | `main` | 顶层 | `() -> int` | — |

## `chart_runtime/noise_calendar_builder/download_noise_rate_samples.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L41 | `download_functional_daily_range` | 顶层 | `(page, start, end, archive) -> Path` | — |
| L58 | `main` | 顶层 | `() -> int` | — |

## `chart_runtime/noise_calendar_builder/refresh_noise_session_manual.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L16 | `main` | 顶层 | `() -> int` | — |

## `city_daily_ledger.py`（16 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L30 | `new_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L40 | `load_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L51 | `save_ledger` | 顶层 | `(path, ledger) -> None` | Atomically replace the ledger after a successful source merge. |
| L62 | `_normalized_values` | 顶层 | `(record) -> dict[str, float \| None]` | — |
| L70 | `_next_month_review_due` | 顶层 | `(month_start) -> date` | — |
| L76 | `record_pending_monthly_review` | 顶层 | `(ledger, *, month_start, latest_raw_date, source_file) -> dict[str, object]` | Ensure a raw month has an explicit pending-review flag in the ledger. |
| L106 | `merge_source` | 顶层 | `(ledger, daily, *, source_kind, source_file) -> dict[str, object]` | Merge one raw/reviewed platform export and retain changed-value history. |
| L172 | `missing_dates` | 顶层 | `(ledger, *, cities, start_date, end_date, source_kind) -> list[date]` | — |
| L194 | `has_completed_monthly_review` | 顶层 | `(ledger, *, month_start) -> bool` | — |
| L203 | `monthly_review_refresh_required` | 顶层 | `(ledger, *, month_start, as_of_date) -> bool` | Read the explicit ledger flag; never infer review state from data rows. |
| L220 | `record_completed_monthly_review` | 顶层 | `(ledger, *, month_start, month_end, source_file, city_count, record_origin) -> dict[str, object]` | Write an explicit review completion record after completeness checks. |
| L251 | `materialize` | 顶层 | `(ledger, *, cities, start_date, end_date, raw_start) -> dict[str, dict[date, dict[str, float \| None]]]` | Build the effective series using reviewed history and raw recent data. |
| L283 | `apply_manual_corrections` | 顶层 | `(daily, *, corrections_path, target_date) -> list[dict[str, object]]` | Apply explicitly approved corrections after raw/reviewed source selection. |
| L325 | `import_excel_manual_overrides` | 顶层 | `(*, project_dir, ledger_path, corrections_path, overrides_path, year, work...) -> dict[str, object]` | Read user edits from the annual ledger workbook before source refresh. |
| L394 | `apply_excel_manual_overrides` | 顶层 | `(daily, *, overrides_path, target_date, start_date) -> list[dict[str, object]]` | Apply Excel-managed effective values with the highest priority. |
| L431 | `export_excel_view` | 顶层 | `(*, project_dir, ledger_path, corrections_path, year) -> Path` | Export the persistent JSON ledger as a human-readable annual workbook. |

## `county_daily_ledger.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L11 | `load_county_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L21 | `update_county_ledger` | 顶层 | `(path, *, observation_date, values, source_file) -> dict[str, object]` | Merge raw county PM2.5 values for one day into the ledger atomically. |

## `daily_briefing_lite.py`（11 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L25 | `pause` | 顶层 | `() -> None` | — |
| L29 | `require_project` | 顶层 | `() -> bool` | — |
| L43 | `require_session` | 顶层 | `() -> bool` | — |
| L50 | `run_python` | 顶层 | `(*arguments, suppress_auto_open) -> int` | — |
| L60 | `run_air_login` | 顶层 | `() -> int` | — |
| L76 | `ask_report_date` | 顶层 | `() -> date \| None` | — |
| L88 | `generate_text_brief` | 顶层 | `(report_date, *, suppress_auto_open) -> int` | — |
| L108 | `generate_daily_charts` | 顶层 | `(report_date, *, suppress_auto_open) -> int` | — |
| L119 | `print_result` | 顶层 | `(label, result, output_dir) -> None` | — |
| L126 | `run_daily_suite` | 顶层 | `(report_date) -> int` | — |
| L178 | `main_menu` | 顶层 | `() -> int` | — |

## `daily_ledger_only.py`（4 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L35 | `DailyLedgerOnlyError.__init__` | 方法 | `(problems) -> 未标注` | — |
| L41 | `city_ledger_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L50 | `dust_reference_query` | 顶层 | `(*, report_type, start_date, end_date) -> dict[str, object]` | — |
| L65 | `load_ledger_only_materials` | 顶层 | `(*, target_date, year_start, raw_start, prior_year_start, prior_month_star...) -> dict[str, object]` | Load every required local input and report all failures together. |

## `daily_official_validators.py`（7 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L23 | `_normalize` | 顶层 | `(value) -> str` | — |
| L39 | `_read_xls_matrix` | 顶层 | `(path) -> list[list[object]]` | — |
| L48 | `_find_header` | 顶层 | `(matrix, required) -> tuple[int, list[str]]` | — |
| L60 | `_column` | 顶层 | `(headers, key) -> int` | — |
| L67 | `_parse_hour` | 顶层 | `(value) -> datetime \| None` | — |
| L77 | `validate_province_hourly_qc_export` | 顶层 | `(path, *, target_date, expected_station_names) -> dict[str, object]` | Require every station for the natural-day 01:00--next-day 00:00 window. |
| L158 | `validate_dust_reference_export` | 顶层 | `(path, *, start_date, end_date, structure_parser) -> dict[str, object]` | Validate the exact period and business structure of a cumulative report. |

## `data_paths.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L22 | `system_ledger_root` | 顶层 | `(project_dir) -> Path` | 按传入的 project_dir 解析系统台账目录，供外部项目根目录调用。 |

## `download_center.py`（12 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L47 | `ask_report_date` | 顶层 | `() -> date` | — |
| L58 | `build_subprocess_env` | 顶层 | `() -> dict[str, str]` | — |
| L64 | `build_commands` | 顶层 | `(report_date) -> dict[str, list[str]]` | — |
| L114 | `run_visible` | 顶层 | `(label, command) -> int` | — |
| L124 | `_run_logged` | 顶层 | `(label, command, *, log_dir) -> int` | — |
| L146 | `_run_first_round_parallel` | 顶层 | `(command_map, *, log_dir) -> dict[str, int]` | — |
| L184 | `_retry_failed_tasks` | 顶层 | `(command_map, first_results) -> dict[str, int]` | — |
| L211 | `_print_final_summary` | 顶层 | `(*, first_results, final_results, log_dir) -> None` | — |
| L230 | `run_parallel` | 顶层 | `(report_date) -> int` | Run every business downloader in parallel, then retry failures serially. |
| L257 | `show_menu` | 顶层 | `() -> None` | — |
| L276 | `_dispatch_menu_choice` | 顶层 | `(choice, report_date) -> int` | — |
| L284 | `main` | 顶层 | `() -> int` | — |

## `forecast_2345_replay.py`（7 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L44 | `wind_proxy` | 顶层 | `(raw) -> tuple[str, float]` | — |
| L53 | `error` | 顶层 | `(predicted, actual) -> float` | — |
| L57 | `hit` | 顶层 | `(actual, interval) -> str` | — |
| L61 | `replay_rows` | 顶层 | `(model, actuals, weather_payload) -> list[dict]` | — |
| L113 | `summarize` | 顶层 | `(rows, kind) -> dict` | — |
| L128 | `write_workbook` | 顶层 | `(path, summaries, rows, notes) -> None` | — |
| L162 | `main` | 顶层 | `() -> Path` | — |

## `forecast_backtest.py`（24 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L71 | `_number` | 顶层 | `(value) -> float \| None` | — |
| L79 | `_yes_no_hit` | 顶层 | `(value, low, high) -> str` | — |
| L86 | `_error` | 顶层 | `(predicted, actual) -> float \| None` | — |
| L93 | `wmo_condition` | 顶层 | `(code, precipitation) -> str` | — |
| L118 | `wind_direction` | 顶层 | `(value) -> str` | — |
| L124 | `load_actual_snapshot` | 顶层 | `(reference, output_dir) -> tuple[list[dict], Path, str]` | — |
| L135 | `load_template_baseline` | 顶层 | `(path) -> dict[date, dict]` | — |
| L165 | `history_baseline` | 顶层 | `(actuals, target_days) -> dict[date, dict]` | — |
| L177 | `history_baseline → average` | 嵌套 | `(rows, key) -> float \| None` | — |
| L191 | `build_baselines` | 顶层 | `(actuals, target_days, template_path) -> tuple[dict[date, dict], list[dict]]` | — |
| L205 | `apply_baselines` | 顶层 | `(rows, baseline_by_day) -> None` | — |
| L227 | `fetch_historical_forecast` | 顶层 | `(start, end) -> tuple[dict[date, WeatherDay], dict]` | — |
| L274 | `weather_from_archive` | 顶层 | `(row) -> WeatherDay` | — |
| L288 | `detail_row` | 顶层 | `(group, publication, lead, prediction, actual, weather_source, issue_id, i...) -> dict` | — |
| L349 | `archived_weather_replay` | 顶层 | `(actuals, model) -> list[dict]` | — |
| L376 | `published_forecast_comparison` | 顶层 | `(actuals) -> list[dict]` | — |
| L421 | `release_improvement_summaries` | 顶层 | `(rows) -> list[dict]` | — |
| L454 | `near_month_proxy_replay` | 顶层 | `(actuals, model, weather_by_day, start, end) -> list[dict]` | — |
| L481 | `summarize` | 顶层 | `(rows) -> list[dict]` | — |
| L504 | `_write_sheet` | 顶层 | `(workbook, title, rows, fields) -> None` | — |
| L526 | `write_workbook` | 顶层 | `(path, summaries, published, archived, proxy, baselines, notes) -> None` | — |
| L556 | `_summary_text` | 顶层 | `(summaries, group, lead) -> str` | — |
| L568 | `run` | 顶层 | `(reference, start, baseline_xlsx) -> Path` | — |
| L647 | `parser` | 顶层 | `() -> argparse.ArgumentParser` | — |

## `forecast_system.py`（195 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L179 | `WeatherDay.temp_mean` | 方法 | `() -> float` | — |
| L183 | `WeatherDay.humidity_mean` | 方法 | `() -> float \| None` | — |
| L191 | `WeatherDay.estimated_cloud_cover` | 方法 | `() -> float` | — |
| L197 | `WeatherDay.estimated_solar` | 方法 | `() -> float` | — |
| L206 | `WeatherDay.solar_for_model` | 方法 | `() -> float` | — |
| L223 | `estimate_cloud_cover` | 顶层 | `(condition, precipitation_probability, humidity_mean) -> float` | 用可获得的日预报字段稳定估算平均云覆盖率，返回0—100%。 |
| L232 | `estimate_cloud_cover → condition_cloud` | 嵌套 | `(part) -> float` | — |
| L254 | `estimate_daily_solar` | 顶层 | `(day, cloud_cover, precipitation_probability, humidity_mean) -> float` | 按FAO-56天文辐射与估算云量换算日短波辐射（MJ/m²）。 |
| L281 | `solar_transmittance` | 顶层 | `(day, solar_mj_m2) -> float` | 将日辐射归一为晴空可达辐射比例，避免与温度、季节特征重复计入。 |
| L291 | `write_json` | 顶层 | `(path, value) -> None` | — |
| L296 | `read_json` | 顶层 | `(path) -> object` | — |
| L300 | `forecast_ledger_path` | 顶层 | `(filename) -> Path` | 内部台账写入forecast_data；首次使用时兼容迁移旧总根目录台账。 |
| L310 | `project_archive_path` | 顶层 | `(path) -> str` | 归档元数据优先保存项目相对路径，项目外路径才保存绝对路径。 |
| L319 | `forecast_run_directory` | 顶层 | `(publication, issue_type, stamp) -> Path` | — |
| L323 | `make_issue_id` | 顶层 | `(issue_type, issue_time) -> str` | — |
| L327 | `annotate_issue_predictions` | 顶层 | `(predictions, *, issue_id, issue_type, issue_time, source_issue_id, observ...) -> None` | — |
| L356 | `issue_directories` | 顶层 | `(output_dir) -> list[Path]` | 返回新内部台账和旧日级台账目录；新记录只写前者。 |
| L367 | `save_immutable_issue` | 顶层 | `(output_dir, payload) -> Path` | — |
| L381 | `load_evening_base_issue` | 顶层 | `(reference) -> tuple[dict, Path]` | — |
| L422 | `find_issues` | 顶层 | `(output_dir, issue_type) -> list[tuple[Path, dict]]` | — |
| L440 | `daily_release_result_path` | 顶层 | `(publication, archive_root, run_root) -> Path` | 返回新运行记录中的正式结果，兼容整理前的两种快捷文件。 |
| L466 | `weather_snapshot_id` | 顶层 | `(weather) -> str` | — |
| L501 | `_forecast_actual_map` | 顶层 | `(pollution) -> dict[str, dict]` | — |
| L505 | `_verification_value` | 顶层 | `(value, digits) -> float \| str` | — |
| L510 | `_verification_hit` | 顶层 | `(actual, low, high) -> str` | — |
| L517 | `_verification_error` | 顶层 | `(predicted, actual) -> float \| str` | — |
| L524 | `_verification_improvement` | 顶层 | `(release_error, base_error) -> str` | — |
| L534 | `_normalize_primary_pollutants` | 顶层 | `(value) -> set[str]` | — |
| L539 | `_category_verification_hit` | 顶层 | `(predicted, actual) -> str` | — |
| L547 | `_primary_verification_hit` | 顶层 | `(predicted, actual) -> str` | — |
| L555 | `_actual_classification` | 顶层 | `(actual, target) -> tuple[str, str]` | — |
| L567 | `_forecast_ledger_row` | 顶层 | `(*, reference, generated_at, revision, predicted, actual, issue_id, issue_...) -> dict[str, object]` | — |
| L660 | `_write_forecast_csv` | 顶层 | `(path, rows) -> None` | — |
| L670 | `archive_weather_forecast` | 顶层 | `(*, reference, generated_at, revision, weather, evidence_dir) -> tuple[Path, Path]` | 保存正式运行时实际使用的天气文字与数值气象输入。 |
| L756 | `_refresh_verification_rows` | 顶层 | `(rows, pollution) -> list[dict[str, object]]` | 只更新实况、误差与比较字段，历史预测字段保持原值。 |
| L813 | `refresh_forecast_verification_ledger` | 顶层 | `(pollution, ledger_path) -> tuple[list[dict[str, object]], Path]` | 取得新实况后核验既有预测；没有实况的目标日保持空白。 |
| L828 | `update_forecast_verification_ledger` | 顶层 | `(*, reference, generated_at, predictions, pollution, issue_id, issue_type,...) -> tuple[int, list[dict[str, object]], Path]` | 追加不可变预测字段，并用已形成城市日均回填验证字段。 |
| L884 | `_stable_residual_correction` | 顶层 | `(values, *, minimum_samples, window, cap) -> dict[str, object]` | 判断「实测-校正前预测」是否形成稳定偏差。 |
| L951 | `estimate_operational_bias_corrections` | 顶层 | `(*, reference, pollution, model, ledger_path, leads, minimum_samples, window) -> dict[str, object]` | 仅使用预测起点之前已可获得的正式预报残差计算运行期校正。 |
| L1029 | `write_readable_forecast_summary` | 顶层 | `(output_dir, *, reference, generated_at, revision, rows) -> tuple[Path, Path]` | — |
| L1064 | `write_evening_pollution_result` | 顶层 | `(output_dir, *, reference, predictions, generated_at) -> Path` | 输出供业务人员查看的真正预测结果；不混入气象文字或内部模型字段。 |
| L1091 | `parse_excel_date` | 顶层 | `(value, epoch) -> date \| None` | — |
| L1107 | `number` | 顶层 | `(value) -> float \| None` | — |
| L1115 | `import_pollution_xlsx` | 顶层 | `(source, output) -> list[dict]` | 从历史总表导入景德镇城市日均；按城市代码定位，避免乱码表头影响。 |
| L1149 | `load_pollution` | 顶层 | `(path) -> list[dict]` | — |
| L1162 | `save_pollution` | 顶层 | `(rows, path) -> None` | — |
| L1172 | `read_portal_city_daily_rows` | 顶层 | `(path) -> list[dict]` | 读取城市日均平台导出中的景德镇行。 |
| L1210 | `append_latest_portal_days` | 顶层 | `(reference, history_path) -> list[dict]` | 把昨日回顾下载的新城市日均追加到模型历史；既有基线日期绝不覆盖。 |
| L1229 | `briefing_city_daily_candidates` | 顶层 | `(folder) -> list[Path]` | 在新“下载数据”目录或旧版外层目录中定位城市日均实况文件。 |
| L1244 | `prepare_evening_pollution_context` | 顶层 | `(*, run_day, output_dir, state_path, show_browser, history_path, cutoff_ho...) -> tuple[list[dict], dict, dict]` | 刷新近期完整日均，并形成运行日截至指定小时的临近代理值。 |
| L1408 | `import_platform_exports` | 顶层 | `(folder, output) -> list[dict]` | 合并平台逐年导出的城市日均 .xls/.xlsx，并进行日期完整性审计。 |
| L1419 | `import_platform_exports → accept` | 嵌套 | `(values, epoch, source, compact) -> None` | — |
| L1499 | `download_era5` | 顶层 | `(start, end, output) -> list[dict]` | 经 Open-Meteo Archive API 获取 ERA5 日数据，无需 CDS 账号。 |
| L1539 | `load_weather_history` | 顶层 | `(path) -> dict[str, dict]` | — |
| L1548 | `circular_direction` | 顶层 | `(value) -> tuple[float, float]` | — |
| L1553 | `direction_degrees` | 顶层 | `(text) -> float` | — |
| L1564 | `build_feature` | 顶层 | `(day, history, weather) -> list[float]` | — |
| L1567 | `build_feature → lag` | 嵌套 | `(key, n) -> float` | — |
| L1570 | `build_feature → rolling` | 嵌套 | `(key, n) -> float` | — |
| L1598 | `weighted_ridge` | 顶层 | `(x, y, weights, alpha) -> np.ndarray` | — |
| L1606 | `prepare_matrix` | 顶层 | `(pollution, weather_by_date) -> 未标注` | — |
| L1622 | `train_model` | 顶层 | `(pollution_path, weather_path, model_path) -> dict` | — |
| L1696 | `train_model → predict_matrix` | 嵌套 | `(values) -> np.ndarray` | — |
| L1723 | `train_model → mean_tail` | 嵌套 | `(n) -> float` | — |
| L1762 | `kz_filter` | 顶层 | `(values, window, iterations) -> np.ndarray` | 边缘采用有效样本归一化的 KZ(m,k) 反复移动平均。 |
| L1775 | `trend_analysis` | 顶层 | `(pollution_path, weather_path, output_dir) -> dict` | — |
| L1929 | `extract_humidity_from_weather_detail` | 顶层 | `(text) -> tuple[float \| None, float \| None]` | 从Weather.com单日展开文本中读取白天、夜间相对湿度。 |
| L1949 | `extract_wind_speed_range_from_weather_detail` | 顶层 | `(text) -> tuple[float \| None, float \| None]` | 读取Weather.com详情文字中的持续风速范围（km/h）。 |
| L1966 | `weather_daypart_humidity_records` | 顶层 | `(payload, reference) -> list[dict]` | 把Weather.com 15日预报的日夜字段整理为逐日湿度记录。 |
| L2032 | `fetch_weather_daypart_humidity` | 顶层 | `(reference) -> tuple[list[dict], dict]` | — |
| L2049 | `combine_humidity_records` | 顶层 | `(primary, fallback) -> list[dict]` | 页面展开结果优先，接口仅补页面缺少的日期或日夜字段。 |
| L2068 | `merge_weather_humidity` | 顶层 | `(rows, humidity_path) -> dict[str, object]` | 按规范化日期把页面展开区湿度并入视觉识别的逐日天气。 |
| L2127 | `copy_weather_humidity_evidence` | 顶层 | `(source_dir, destination_dir) -> None` | — |
| L2144 | `_stack_png_cards` | 顶层 | `(cards, target) -> Path \| None` | — |
| L2168 | `local_chromium_executable` | 顶层 | `() -> Path \| None` | — |
| L2180 | `launch_chromium` | 顶层 | `(playwright, *, headless, args) -> 未标注` | — |
| L2190 | `capture_weather` | 顶层 | `(output, show_browser, forecast_reference) -> Path` | — |
| L2367 | `_dismiss_weather_overlays` | 顶层 | `(page) -> None` | — |
| L2385 | `capture_weather_com_hourly_screenshot` | 顶层 | `(output, show_browser) -> Path` | — |
| L2425 | `_round_int_or_none` | 顶层 | `(value) -> int \| None` | — |
| L2436 | `_parse_weather_com_time` | 顶层 | `(value) -> datetime \| None` | — |
| L2451 | `_empty_hourly_grid` | 顶层 | `(start, days) -> dict[date, dict[int, HourlyWeatherPoint]]` | — |
| L2461 | `fetch_weather_com_hourly_points` | 顶层 | `(start, days, evidence_dir) -> dict[date, dict[int, HourlyWeatherPoint]]` | — |
| L2532 | `accuweather_cardinal_to_chinese` | 顶层 | `(value) -> str` | — |
| L2564 | `wind_direction_degrees` | 顶层 | `(value) -> float \| None` | Convert Chinese or AccuWeather compass text to a north-based bearing. |
| L2573 | `_accuweather_hour_label_to_hour` | 顶层 | `(label) -> int \| None` | — |
| L2583 | `parse_accuweather_hourly_winds` | 顶层 | `(text) -> dict[int, str]` | — |
| L2607 | `_accuweather_day_index` | 顶层 | `(target, today) -> int` | — |
| L2615 | `fetch_accuweather_hourly_winds` | 顶层 | `(target, evidence_dir, show_browser) -> dict[int, str]` | — |
| L2673 | `collect_hourly_weather` | 顶层 | `(start, evidence_dir, days, show_browser) -> list[HourlyWeatherPoint]` | — |
| L2734 | `collect_two_day_hourly_weather` | 顶层 | `(start, evidence_dir, show_browser) -> list[HourlyWeatherPoint]` | Compatibility wrapper for callers that explicitly need only two days. |
| L2743 | `_circular_wind_span_degrees` | 顶层 | `(bearings) -> float \| None` | Return the smallest arc containing all bearings, so north crossing is handled. |
| L2758 | `hourly_wind_calibration` | 顶层 | `(points) -> dict[str, object]` | Confirm Weather.com's daytime candidate with daytime hourly evidence. |
| L2815 | `apply_hourly_wind_calibration` | 顶层 | `(weather_days, reference, hourly_points) -> dict[str, object]` | Apply the three-day hourly calibration only to Weather.com candidate days. |
| L2856 | `_cell_value_or_blank` | 顶层 | `(value) -> object` | — |
| L2860 | `_hourly_weather_day_layouts` | 顶层 | `(sheet) -> list[dict[str, object]]` | Find day blocks from the template instead of relying on fixed row numbers. |
| L2883 | `_append_hourly_weather_day_block` | 顶层 | `(sheet, layouts) -> dict[str, object]` | Clone the last detected day block so a two-day template becomes three-day. |
| L2942 | `write_hourly_weather_workbook` | 顶层 | `(template, output, points, start, days) -> Path` | — |
| L3005 | `hourly_weather_markdown` | 顶层 | `(points, start) -> str` | — |
| L3056 | `generate_hourly_weather_material` | 顶层 | `(start, output_dir, *, show_browser, template) -> tuple[list[HourlyWeatherPoint], Path, Path]` | Create the PPT hourly workbook and the evidence kept beside it. |
| L3088 | `run_hourly_weather` | 顶层 | `(args) -> Path` | — |
| L3109 | `hourly_weather_material_date` | 顶层 | `(now) -> date` | Return the report-material date using the 10:00 local operational cutoff. |
| L3122 | `parse_weather_date` | 顶层 | `(label, reference) -> date` | — |
| L3134 | `weather_rows_with_audit_from_vision_raw` | 顶层 | `(raw, reference) -> tuple[list[WeatherDay], dict]` | — |
| L3221 | `weather_rows_from_vision_raw` | 顶层 | `(raw, reference) -> list[WeatherDay]` | — |
| L3226 | `vision_weather` | 顶层 | `(image, api_csv, model, reference) -> tuple[list[WeatherDay], dict]` | — |
| L3239 | `model_predict` | 顶层 | `(model, feature) -> dict[str, float]` | — |
| L3258 | `interval_for` | 顶层 | `(model, key, center) -> tuple[int, int]` | — |
| L3273 | `pollutant_iaqi` | 顶层 | `(concentration, pollutant, forecast_day) -> int` | 按预报日期适用的HJ 633分段线性插值，并依标准向上进位取整。 |
| L3303 | `aqi_from_pollutants` | 顶层 | `(pm25, o3, forecast_day) -> tuple[int, str]` | — |
| L3315 | `display_primary_pollutant` | 顶层 | `(value) -> str` | 简报首要污染物栏使用中文“臭氧”，内部仍保留O3便于规则判断。 |
| L3320 | `display_air_quality_category` | 顶层 | `(value) -> str` | 空气质量跨等级使用减号；数字区间仍使用范围号。 |
| L3325 | `apply_pollutant_linked_aqi` | 顶层 | `(row) -> None` | — |
| L3341 | `synchronize_pollutant_linked_aqi` | 顶层 | `(rows) -> None` | Recalculate AQI fields after pollutant intervals reach their final form. |
| L3347 | `similar_forecast_weather` | 顶层 | `(left, right) -> bool` | — |
| L3362 | `smooth_similar_day_ranges` | 顶层 | `(rows) -> None` | 相邻日气象和模型中心都接近时，共用一个稳健区间，避免无意义的小幅跳动。 |
| L3386 | `predict_days` | 顶层 | `(model, pollution, weather_days, count, operational_corrections, replace_l...) -> list[dict]` | — |
| L3465 | `build_evening_same_day_proxy` | 顶层 | `(run_day, partial) -> dict` | — |
| L3480 | `predict_days_from_daily_observations` | 顶层 | `(*, model, pollution, weather_days, run_day, partial, count, operational_c...) -> tuple[list[dict], dict]` | 以D-1完整日均加D日上午最新小时状态，重新预测D、D+1、D+2。 |
| L3522 | `predict_days_from_evening_observations` | 顶层 | `(*, model, pollution, weather_days, run_day, partial, count, operational_c...) -> tuple[list[dict], dict]` | 以前一日完整日均加当日17时临时值预测次日起三天。 |
| L3564 | `weather_cn` | 顶层 | `(condition) -> str` | — |
| L3585 | `variable_light_wind` | 顶层 | `(row) -> bool` | “微风且风向多变”仅在前三天逐小时校核确认后写入。 |
| L3591 | `diffusion_text` | 顶层 | `(row) -> str` | — |
| L3603 | `wind_direction_text` | 顶层 | `(value, *, allow_variable) -> str` | — |
| L3616 | `wind_force_text` | 顶层 | `(wind_kmh) -> str` | 把 Weather.com 的持续风速转换成简报常用的风力等级范围。 |
| L3636 | `forecast_sentence` | 顶层 | `(row) -> str` | — |
| L3663 | `meteorological_outlook` | 顶层 | `(weather_days, *, suppress_overview) -> str` | 把7天逐日数据合并为“总述＋连续天气过程”的业务会商表述。 |
| L3671 | `meteorological_outlook → regime` | 嵌套 | `(item) -> str` | — |
| L3679 | `meteorological_outlook → range_text` | 嵌套 | `(start, end) -> str` | — |
| L3728 | `previous_weather_is_similar` | 顶层 | `(publication, current) -> bool` | 比较前一日正式归档的重叠预报；高度相似时避免连续两天重复同一总述。 |
| L3753 | `scenario_tags` | 顶层 | `(predictions, weather_days) -> set[str]` | — |
| L3772 | `weather_kind` | 顶层 | `(text) -> str` | — |
| L3787 | `temperature_band` | 顶层 | `(high_c) -> str \| None` | — |
| L3801 | `wind_quadrant` | 顶层 | `(text) -> str \| None` | — |
| L3816 | `wind_strength_band_from_kmh` | 顶层 | `(wind_kmh) -> str` | — |
| L3824 | `historical_wind_strength` | 顶层 | `(text) -> str \| None` | — |
| L3836 | `diffusion_class` | 顶层 | `(text) -> str \| None` | — |
| L3847 | `normalize_advice_diffusion` | 顶层 | `(text, expected_level) -> tuple[str, bool]` | 强制管控建议沿用逐日预报的扩散等级。 |
| L3858 | `current_weather_signature` | 顶层 | `(predictions, weather_days) -> dict` | — |
| L3884 | `historical_weather_signature` | 顶层 | `(record) -> dict` | — |
| L3903 | `weather_similarity` | 顶层 | `(current, historical) -> tuple[float, dict]` | — |
| L3923 | `match_historical_advice` | 顶层 | `(publication, predictions, weather_days, library_path) -> tuple[set[str], list[dict]]` | — |
| L3985 | `call_advice_llm` | 顶层 | `(api_csv, model, publication, predictions, weather_days, tags, matches, fa...) -> tuple[str, dict]` | — |
| L4109 | `load_provincial_guidance` | 顶层 | `(publication, path) -> tuple[str \| None, dict]` | — |
| L4134 | `generate_control_advice` | 顶层 | `(publication, predictions, weather_days, *, api_key_csv, llm_model, provin...) -> tuple[str, str, dict]` | — |
| L4250 | `issue_numbers` | 顶层 | `(publication) -> tuple[int, int]` | — |
| L4258 | `publication_metadata` | 顶层 | `(publication) -> dict[str, int \| str]` | Return the single authoritative publication date and issue calculation. |
| L4269 | `estimate_daily_cost` | 顶层 | `(usage, model, advice_usage, advice_model) -> dict` | — |
| L4311 | `xml_paragraph_text` | 顶层 | `(paragraph) -> str` | — |
| L4315 | `ensure_xml_western_font` | 顶层 | `(text_node) -> None` | — |
| L4331 | `new_xml_text_run` | 顶层 | `(template_run, text, *, degree_celsius, subscript, bold) -> 未标注` | — |
| L4372 | `rich_text_segments` | 顶层 | `(text, *, bold_conclusion) -> list[tuple[str, dict]]` | — |
| L4401 | `set_xml_paragraph_text` | 顶层 | `(paragraph, text, *, bold_conclusion) -> None` | — |
| L4420 | `set_xml_table_range_text` | 顶层 | `(paragraph, text) -> None` | 填充表格数值范围，并显式沿用模板的Times西文字体。 |
| L4427 | `replace_xml_numeric_tokens` | 顶层 | `(paragraph, values) -> None` | — |
| L4459 | `xml_paragraphs_after_heading` | 顶层 | `(paragraphs, heading, count) -> list` | — |
| L4469 | `keep_heading_with_next` | 顶层 | `(paragraphs, heading) -> None` | 避免业务标题孤立在页尾；不改变字体、段距或元素顺序。 |
| L4489 | `start_heading_on_new_page` | 顶层 | `(paragraphs, heading) -> None` | 模板第二部分固定从新页开始，避免标题孤立在第一页页尾。 |
| L4509 | `generate_docx` | 顶层 | `(template, output, predictions, weather_days, publication, advice_intro, a...) -> Path` | — |
| L4591 | `compose_sms` | 顶层 | `(publication, full_text) -> str` | — |
| L4629 | `write_sms_from_existing_recap` | 顶层 | `(publication, *, project_dir, archive_root) -> Path` | 只读取已有回顾结果并生成文字短报，不访问平台、天气网站或大模型。 |
| L4700 | `copy_daily_recap_outputs` | 顶层 | `(recap_dir, destination) -> list[str]` | 把简报计算结果放在每日简报归档外层，和原始下载件分开。 |
| L4713 | `copy_daily_downloads` | 顶层 | `(recap_dir, destination) -> list[str]` | 只归档平台下载件；兼容新旧两种briefing_outputs目录结构。 |
| L4735 | `load_settings` | 顶层 | `(path) -> dict` | — |
| L4741 | `degrees_to_wind_direction` | 顶层 | `(value) -> str` | — |
| L4746 | `apply_open_meteo_prediction_weather` | 顶层 | `(rows, reference, evidence_dir, days) -> dict` | 写入模型专用气象量；绝不覆盖Weather.com简报字段。 |
| L4871 | `archived_weather_for_preview` | 顶层 | `(target, source_date) -> tuple[list[WeatherDay], str, Path, Path] \| None` | — |
| L4927 | `era5_weather_for_preview` | 顶层 | `(target) -> tuple[list[WeatherDay], str, None, None]` | — |
| L4970 | `load_preview_weather` | 顶层 | `(target, source_date) -> tuple[list[WeatherDay], str, Path \| None, Pat...` | — |
| L4982 | `preview_comparison` | 顶层 | `(predictions, pollution) -> list[dict]` | — |
| L5001 | `run_preview` | 顶层 | `(args) -> Path` | — |
| L5157 | `bootstrap` | 顶层 | `(args) -> None` | — |
| L5195 | `weather_rows` | 顶层 | `(weather) -> list[dict]` | — |
| L5216 | `weather_days_from_rows` | 顶层 | `(rows) -> list[WeatherDay]` | — |
| L5234 | `run_evening` | 顶层 | `(args) -> Path` | — |
| L5598 | `compare_release_to_base` | 顶层 | `(base_rows, release_rows) -> dict` | — |
| L5668 | `verification_text_for_target` | 顶层 | `(rows, target) -> str` | — |
| L5693 | `_human_number` | 顶层 | `(value) -> str` | — |
| L5702 | `_human_range` | 顶层 | `(value) -> str` | — |
| L5708 | `release_comparison_lines` | 顶层 | `(comparison) -> list[str]` | — |
| L5727 | `release_revision_recommendation` | 顶层 | `(comparison) -> str` | — |
| L5752 | `write_briefing_ai_prompt` | 顶层 | `(output_dir, predictions, weather_days) -> Path` | — |
| L5932 | `generate_briefing_preview_with_llm` | 顶层 | `(*, prompt_path, three_day_image, seven_day_image, output_dir, api_key_csv...) -> tuple[Path, dict]` | 用完整提示词和两张天气图生成可直接粘贴的简报预览TXT。 |
| L6125 | `generate_historical_control_advice_with_llm` | 顶层 | `(*, preview_path, match_record_path, output_dir, api_key_csv, model) -> tuple[Path, Path, dict]` | 用基本预览和历史匹配记录，单独生成供人工审核的具体管控部分。 |
| L6303 | `copy_weather_publication_images` | 顶层 | `(source_dir, output_dir) -> list[Path]` | — |
| L6316 | `write_daily_release_report` | 顶层 | `(output_dir, *, reference, predictions, comparison, observation_cutoff, ve...) -> Path` | — |
| L6367 | `run_daily_release` | 顶层 | `(args, reference) -> Path` | — |
| L6585 | `run_daily` | 顶层 | `(args) -> Path` | — |
| L6590 | `run_sms` | 顶层 | `(args) -> Path` | — |
| L6600 | `_draft_recap_source` | 顶层 | `(publication) -> Path` | Find the generated recap TXT without downloading or recalculating data. |
| L6615 | `_draft_advice_material` | 顶层 | `(publication, evening, *, material_dir) -> tuple[str, str]` | Read the already-reviewed evening advice materials for the Word draft. |
| L6644 | `write_briefing_draft` | 顶层 | `(publication, evening, evening_path, *, recap_text, recap_source, advice_i...) -> Path` | Write a Word draft from prepared text and prediction materials without side effects. |
| L6715 | `run_draft` | 顶层 | `(args) -> Path` | Generate a human-reviewable Word draft from existing TXT and evening materials. |
| L6746 | `parser` | 顶层 | `() -> argparse.ArgumentParser` | — |
| L6800 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_briefing.py`（27 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L69 | `validate_portal_page` | 顶层 | `(page, response, page_name, expected_selector) -> None` | Reject login redirects and the portal's HTTP-200 Page500 error immediately. |
| L140 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L185 | `parse_number` | 顶层 | `(value) -> float \| None` | — |
| L198 | `parse_exported_date` | 顶层 | `(value) -> date \| None` | — |
| L208 | `rank_eq` | 顶层 | `(value, peers, *, ascending) -> int` | 实现 Excel RANK.EQ；并列值排名相同，后续名次留空档。 |
| L215 | `round_pm25_mean` | 顶层 | `(values) -> float` | 按原 Excel 模板的“五成双”规则把 PM2.5 均值修约到一位。 |
| L224 | `round_excel_one` | 顶层 | `(value) -> float` | 复现 Excel ROUND(value, 1)，用于优良率等普通一位小数。 |
| L229 | `aqi_category` | 顶层 | `(aqi) -> str` | — |
| L243 | `validate_export_url` | 顶层 | `(export_url, *, start_date, end_date, national_codes, verity_state, ns_type) -> None` | — |
| L270 | `validate_county_export_url` | 顶层 | `(export_url, *, target_date, station_codes) -> None` | — |
| L294 | `download_city_daily_data` | 顶层 | `(*, state_path, output_dir, start_date, end_date, expected_stations, show_...) -> tuple[Path, list[dict[str, str]]]` | — |
| L437 | `download_county_daily_data` | 顶层 | `(*, state_path, output_dir, target_date, show_browser) -> tuple[Path, list[dict[str, str]]]` | 下载景德镇四区县日均浓度；站点范围为十五五国控＋省控。 |
| L654 | `read_city_records` | 顶层 | `(workbook_path, *, start_date, end_date) -> dict[str, list[Observation]]` | — |
| L682 | `read_baseline_records` | 顶层 | `(workbook_path, *, start_date, end_date) -> dict[str, list[Observation]]` | 读取“数据源各地市”工作表；按固定城市代码与列位置读取，绕开旧文件乱码表头。 |
| L721 | `city_records_to_ledger_daily` | 顶层 | `(records, ledger, *, source_kind) -> dict[str, dict[date, dict[str, float \| None]]]` | Convert briefing observations without discarding an O3 value already stored. |
| L748 | `ledger_daily_to_city_records` | 顶层 | `(daily) -> dict[str, list[Observation]]` | — |
| L760 | `merge_reviewed_baseline` | 顶层 | `(portal, baseline, *, replace_through) -> tuple[dict[str, list[Observation]], date \| None]` | 审核段可采用人工维护总表，原始段始终保留平台新值。 |
| L785 | `read_county_summaries` | 顶层 | `(workbook_path) -> list[CountySummary]` | — |
| L817 | `current_year_source_periods` | 顶层 | `(end_date, *, policy_date) -> tuple[tuple[date, date] \| None, tuple[date, d...` | 返回简报累计值的审核段和原始段。 |
| L846 | `calculate_summaries` | 顶层 | `(records, *, start_date, end_date) -> list[CitySummary]` | — |
| L926 | `make_sentence` | 顶层 | `(target) -> str` | — |
| L941 | `format_concentration` | 顶层 | `(value) -> str` | — |
| L945 | `make_county_section` | 顶层 | `(counties) -> str` | — |
| L954 | `make_full_text` | 顶层 | `(sentence, counties) -> str` | — |
| L958 | `write_results` | 顶层 | `(*, output_dir, start_date, end_date, stations, summaries, county_stations...) -> None` | — |
| L1046 | `run` | 顶层 | `(args) -> tuple[str, Path]` | — |
| L1283 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_daily_charts.py`（78 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L169 | `previous_year_date` | 顶层 | `(value) -> date` | 映射到上年同日；闰年2月29日按上年2月28日处理。 |
| L177 | `current_year_daily_periods` | 顶层 | `(target_date, *, policy_date) -> tuple[date \| None, date]` | 计算本年城市日均审核段的截止日和原始段的起始日。 |
| L203 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L279 | `normalize_text` | 顶层 | `(value) -> str` | — |
| L297 | `parse_flagged_number` | 顶层 | `(value) -> float \| None` | — |
| L308 | `parse_hourly_heatmap_number` | 顶层 | `(value) -> float \| None` | 只接受平台小时报表中的纯数值，任何带标值均按无效处理。 |
| L317 | `read_xls_matrix` | 顶层 | `(path) -> list[list[object]]` | — |
| L326 | `_filled_parent_headers` | 顶层 | `(row) -> list[str]` | — |
| L337 | `parse_dust_accumulation` | 顶层 | `(path) -> list[dict[str, float \| int \| str]]` | 解析剔沙同比报表中的 PM2.5 和优良率基础值/对比值。 |
| L360 | `parse_dust_accumulation → find_column` | 嵌套 | `(parent_key, child_key) -> int` | — |
| L410 | `_find_header_row` | 顶层 | `(matrix, required) -> tuple[int, list[str]]` | — |
| L420 | `_column_index` | 顶层 | `(headers, keys) -> int` | — |
| L431 | `parse_city_daily` | 顶层 | `(paths) -> dict[str, dict[date, dict[str, float \| None]]]` | 合并城市日均导出；后出现的文件覆盖同一城市同一天。 |
| L478 | `apply_city_daily_quality_corrections` | 顶层 | `(daily, *, target_date, corrections_path, start_date) -> list[dict[str, object]]` | 应用已经由小时原始值核实的人工质控修正，并严格核对原值。 |
| L547 | `assess_city_daily_quality` | 顶层 | `(daily, *, target_date) -> dict[str, object]` | 用近期稳健基线筛查统计日城市日值的异常抬升。 |
| L638 | `write_city_daily_quality_control` | 顶层 | `(run_dir, report) -> tuple[Path, Path]` | 同时保存机器可读记录和便于业务人员查看的中文摘要。 |
| L701 | `apply_pollution_days` | 顶层 | `(rows, daily, *, start_date, end_date) -> None` | — |
| L727 | `apply_prior_good_rates_from_dust` | 顶层 | `(rows, prior_new_standard_rows) -> None` | 把新标准剔沙累计报表的本期优良率写入上年同期列。 |
| L750 | `_round_one_half_up` | 顶层 | `(value) -> float` | 模拟 Excel ROUND(..., 1) 的五入规则。 |
| L755 | `_round_pm25_mean` | 顶层 | `(value) -> float` | 复现原模板 PM2.5 均值的“五成双”修约公式。 |
| L760 | `_percentage_change_one` | 顶层 | `(current, prior) -> float` | 使用已显示的一位小数计算同比，并按 Excel 规则保留1位。 |
| L770 | `_difference_one` | 顶层 | `(current, prior) -> float` | 计算两项一位小数指标的差值，并按 Excel 规则保留1位。 |
| L775 | `build_accumulation_rows_from_daily` | 顶层 | `(daily, prior_new_standard_rows, *, start_date, end_date) -> list[dict[str, float \| int \| str]]` | 复现原 Excel 的累计表计算链。 |
| L901 | `build_jingdezhen_ganzhou_pm25_difference` | 顶层 | `(daily, *, start_date, end_date) -> dict[str, object]` | 复现模板 Q4：景德镇年累计 PM2.5 总量减赣州累计总量。 |
| L926 | `build_jingdezhen_ganzhou_pm25_difference → number` | 嵌套 | `(value) -> int \| float` | — |
| L941 | `write_jingdezhen_ganzhou_pm25_difference` | 顶层 | `(run_dir, payload) -> Path \| None` | — |
| L1000 | `build_daily_rows` | 顶层 | `(daily, *, target_date) -> list[dict[str, float \| str]]` | — |
| L1026 | `parse_hourly_time` | 顶层 | `(value) -> datetime \| None` | — |
| L1036 | `parse_hourly` | 顶层 | `(path, *, start_date, end_date) -> dict[str, object]` | — |
| L1112 | `parse_partial_hourly` | 顶层 | `(path, *, observation_date, cutoff_hour, minimum_valid_stations, minimum_v...) -> dict[str, object]` | 计算预测使用的当日临时污染物状态代理值。 |
| L1301 | `_visible_locator` | 顶层 | `(scope, text) -> 未标注` | — |
| L1313 | `_click_first_text` | 顶层 | `(page, labels) -> str` | — |
| L1344 | `_report_scopes` | 顶层 | `(page) -> list[Page \| Frame]` | — |
| L1348 | `_find_report_scope` | 顶层 | `(page, preferred_url_fragment, require_compare_dates, timeout_seconds) -> Page \| Frame` | — |
| L1390 | `_click_comparison_report_tab` | 顶层 | `(page, labels) -> Page \| Frame` | Click the exact county comparison tab and verify its four date fields. |
| L1495 | `_select_hourly_tab` | 顶层 | `(page) -> None` | 精确切换到小时值 iframe，避免误用仍留在页面中的五分钟值 iframe。 |
| L1516 | `_select_daily_tab` | 顶层 | `(page) -> None` | Switch the station query page to the daily-value report. |
| L1541 | `_set_hidden` | 顶层 | `(scope, name, value) -> None` | — |
| L1553 | `_fill_if_present` | 顶层 | `(scope, selector, value) -> None` | — |
| L1559 | `_wait_for_report_idle` | 顶层 | `(page, scope) -> None` | — |
| L1587 | `_set_station_fields` | 顶层 | `(scope, station_codes, station_names) -> None` | — |
| L1608 | `_query_and_export` | 顶层 | `(*, page, scope, output_path, start_date, end_date, verity_state, station_...) -> Path` | — |
| L1803 | `_open_authenticated_context` | 顶层 | `(state_path, show_browser) -> 未标注` | — |
| L1813 | `download_text_report` | 顶层 | `(*, state_path, output_path, parent_labels, report_labels, intermediate_la...) -> Path` | — |
| L1841 | `download_text_report → open_report_from_navigation` | 嵌套 | `() -> Page \| Frame` | — |
| L1930 | `select_target_stations` | 顶层 | `(national_stations) -> tuple[list[str], list[str]]` | — |
| L1947 | `select_all_national_stations` | 顶层 | `(national_stations) -> tuple[list[str], list[str]]` | 返回全省国控站清单，并阻止重复代码或重复站名进入小时质控。 |
| L1966 | `_station_hourly_qc_spike` | 顶层 | `(value, *, peer_values, neighbor_values) -> tuple[bool, list[str], float \| None, float \| ...` | 识别需复核的孤立数值尖峰，不把结果直接当作无效数据。 |
| L1979 | `_station_hourly_qc_spike → exceeds` | 嵌套 | `(reference) -> bool` | — |
| L2004 | `assess_city_daily_with_station_hours` | 顶层 | `(daily, hourly_path, *, target_date, expected_station_names) -> dict[str, object]` | 用全省国控站自然日01时至次日00时PM2.5交叉核对城市日值。 |
| L2337 | `target_daily_is_complete` | 顶层 | `(daily, *, target_date) -> bool` | — |
| L2351 | `replace_target_daily_with_reviewed` | 顶层 | `(daily, reviewed_target, *, target_date) -> None` | — |
| L2363 | `write_station_hourly_daily_quality_control` | 顶层 | `(run_dir, report) -> tuple[Path, Path]` | 保存站点小时值交叉质控的明细和中文摘要。 |
| L2408 | `new_run_directory` | 顶层 | `(output_root, target_date) -> Path` | — |
| L2420 | `daily_download_directory` | 顶层 | `(run_dir) -> Path` | 返回统一下载目录，并兼容单次旧归档的“原始下载”命名。 |
| L2430 | `node_executable` | 顶层 | `() -> str` | — |
| L2449 | `run_builder` | 顶层 | `(payload_path, output_dir, *, output_date, manual_screenshot) -> None` | — |
| L2488 | `run_native_excel_update` | 顶层 | `(payload_path, output_dir, *, output_date) -> tuple[Path, str]` | 用桌面版 Microsoft Excel 更新原模板、重算并原生导出5张图片。 |
| L2565 | `_set_xml_cell` | 顶层 | `(row, column, value) -> None` | 写入单元格值但保留原单元格样式。 |
| L2584 | `_direct_template_output` | 顶层 | `(payload_path, output_dir) -> Path` | 复制原始模板，只修改第一张表的结果单元格，保留其余 OOXML 对象。 |
| L2593 | `_direct_template_output → period_title` | 嵌套 | `(section) -> str` | — |
| L2594 | `_direct_template_output.<locals>.period_title → cn` | 嵌套 | `(value) -> str` | — |
| L2599 | `_direct_template_output → write_section` | 嵌套 | `(root, section, start_row, highlight_row) -> None` | — |
| L2608 | `_direct_template_output.<locals>.write_section → rank` | 嵌套 | `(rows, field, value, descending) -> int` | — |
| L2664 | `_direct_template_output → sheet_rows` | 嵌套 | `(sheet_root) -> dict[int, ET.Element]` | — |
| L2667 | `_direct_template_output → excel_serial` | 嵌套 | `(value) -> float` | — |
| L2670 | `_direct_template_output → patch_hourly` | 嵌套 | `() -> None` | — |
| L2688 | `_direct_template_output → patch_ranking` | 嵌套 | `(sheet_file, pollutant, first_row, title_cell, helper_row) -> None` | — |
| L2737 | `_crop_ranking_content` | 顶层 | `(source) -> Image.Image` | 按实际图表内容收紧排名截图，同时保留少量白色安全边距。 |
| L2780 | `crop_ranking_pngs` | 顶层 | `(output_dir, output_date) -> None` | 收紧正式 Excel 导出的两张排名图，不改变图表纵横比例。 |
| L2794 | `crop_rendered_pngs` | 顶层 | `(output_dir, target_date) -> None` | 裁掉 Excel 表头，并收紧两张排名图的外围空白。 |
| L2820 | `payload_from_sample` | 顶层 | `(run_dir) -> tuple[dict[str, object], date]` | — |
| L2831 | `build_payload_from_prepared_daily_data` | 顶层 | `(*, target_date, run_dir, decision_date, reviewed_end, raw_start, daily, h...) -> dict[str, object]` | Build one payload from already prepared data for both online and offline modes. |
| L2991 | `build_live_payload` | 顶层 | `(*, target_date, run_dir, state_path, show_browser, allow_daily_qc_alerts,...) -> dict[str, object]` | — |
| L3425 | `build_ledger_only_payload` | 顶层 | `(*, target_date, run_dir, policy_date, allow_daily_qc_alerts) -> dict[str, object]` | Build the daily payload strictly from long-term local data and caches. |
| L3528 | `write_manifest` | 顶层 | `(run_dir, payload, sample) -> None` | — |
| L3581 | `run` | 顶层 | `(args) -> Path` | — |
| L3640 | `main` | 顶层 | `(argv) -> int` | — |

## `generate_weekly_charts.py`（58 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L100 | `progress` | 顶层 | `(message, *, flush) -> None` | Write optional diagnostic progress without cluttering the launcher UI. |
| L106 | `wps_export_powershell_executable` | 顶层 | `() -> str` | 定位仅供 WPS 图像导出使用的 PowerShell 7。 |
| L147 | `_valid_cached_download` | 顶层 | `(path) -> bool` | Only reuse complete files from an earlier run for the same report date. |
| L168 | `_reuse_previous_file` | 顶层 | `(run_dir, filename, semantic_validator) -> Path \| None` | Copy a completed, content-valid download from an earlier same-day run. |
| L175 | `_reuse_previous_file → accepted` | 嵌套 | `(path) -> bool` | — |
| L218 | `_download_with_retry` | 顶层 | `(label, action) -> 未标注` | Retry only the failed item once; completed items remain on disk. |
| L237 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L273 | `previous_year` | 顶层 | `(value) -> date` | — |
| L280 | `resolve_existing_run_dir` | 顶层 | `(path) -> Path` | Normalize the folder used by the manual/offline recovery workflow. |
| L292 | `weekly_manual_filenames` | 顶层 | `(report_date) -> list[tuple[str, str]]` | Return the exact filenames accepted by the no-download recovery mode. |
| L356 | `write_manual_input_guide` | 顶层 | `(run_dir, report_date) -> None` | — |
| L383 | `load_county_comparison_stations` | 顶层 | `(*, state_path, output_dir, show_browser) -> list[dict[str, str]]` | 读取全省县区同比报表所需的十五五国控＋省控站点。 |
| L476 | `last_completed_sunday` | 顶层 | `(report_date) -> date` | Return the most recent Sunday that finished before the report date. |
| L484 | `rank_eq` | 顶层 | `(value, values, *, ascending) -> int` | — |
| L490 | `parse_station_daily` | 顶层 | `(path) -> dict[str, dict[date, float \| None]]` | — |
| L519 | `build_station_week_payload` | 顶层 | `(rows, week_start) -> tuple[list[dict[str, Any]], list[dict[str, st...` | Build seven station-day rows while preserving legitimate station gaps. |
| L549 | `validate_station_week_file` | 顶层 | `(path, week_start) -> bool` | Verify a station export before it can be cached or used downstream. |
| L556 | `validate_station_daily_range` | 顶层 | `(path, *, start_date, end_date) -> dict[str, dict[date, float \| None]]` | Require one official row per station/date, while allowing a real blank value. |
| L580 | `prepare_station_daily_from_ledger` | 顶层 | `(*, ledger_path, raw_dir, start_date, end_date, downloader, project_dir, e...) -> tuple[dict[str, dict[date, float \| None]], di...` | Use official station daily records locally first and download missing dates only. |
| L714 | `city_week_payload` | 顶层 | `(daily, week_start, cutoff) -> tuple[list[dict[str, Any]], list[dict[str, An...` | — |
| L753 | `calendar_values` | 顶层 | `(daily, *, year, month, pollutant, include_leading_days) -> dict[str, float]` | — |
| L775 | `parse_county_comparison` | 顶层 | `(path) -> list[dict[str, Any]]` | Parse the province-wide county comparison export used by the weekly table. |
| L880 | `parse_noise_query_rows` | 顶层 | `(path, source) -> list[dict[str, Any]]` | Parse station-report or noise-query exports into the template A:W schema. |
| L944 | `parse_noise_query_rows → find_index` | 嵌套 | `(options) -> int \| None` | — |
| L959 | `parse_noise_query_rows → serialized` | 嵌套 | `(value) -> Any` | — |
| L973 | `parse_noise_query_rows → station_type_code` | 嵌套 | `(value) -> int \| None` | — |
| L1018 | `merge_noise_records` | 顶层 | `(reviewed_current, raw_current) -> list[dict[str, Any]]` | Merge source segments; raw data wins if an overlap ever occurs. |
| L1034 | `validate_noise_coverage` | 顶层 | `(rows, *, start, end) -> dict[date, list[str]]` | Allow one disconnected site per day; reject broader data loss. |
| L1073 | `noise_file_has_coverage` | 顶层 | `(path, start, end) -> bool` | Return whether a cached weekly noise segment is safe to reuse. |
| L1083 | `calculate_noise_rates` | 顶层 | `(rows, *, cutoff) -> tuple[dict[str, float], dict[str, dict[str, A...` | — |
| L1152 | `run_noise_download` | 顶层 | `(cutoff, run_dir) -> tuple[list[Path], Path]` | — |
| L1224 | `build_sample` | 顶层 | `(report_date) -> dict[str, Any]` | — |
| L1374 | `validate_city_daily_range` | 顶层 | `(daily, *, start_date, end_date) -> None` | — |
| L1395 | `prepare_city_daily_from_ledger` | 顶层 | `(*, ledger_path, raw_dir, reviewed_period, raw_period, downloader) -> tuple[dict[str, dict[date, dict[str, float \| ...` | Use weekly raw/reviewed source layers without daily manual/effective rules. |
| L1499 | `apply_weekly_city_effective_values` | 顶层 | `(daily, *, raw_dir, start_date, target_date, reviewed_period, raw_period, ...) -> tuple[Path, dict[str, object]]` | Apply the same Python correction/Excel priority used by daily charts. |
| L1568 | `reuse_historical_national_stations` | 顶层 | `(raw_dir) -> list[dict[str, str]]` | Copy the newest validated national-station selector log into this run. |
| L1592 | `prior_city_month_cache_query` | 顶层 | `(start_date, end_date) -> dict[str, object]` | — |
| L1606 | `county_comparison_cache_query` | 顶层 | `(start_date, end_date) -> dict[str, object]` | Exact current query identity for the existing county cumulative export. |
| L1626 | `read_city_daily_run_snapshot` | 顶层 | `(path, *, reviewed_period, raw_period) -> dict[str, dict[date, dict[str, float \| None]]]` | — |
| L1658 | `read_city_daily_effective_run_snapshot` | 顶层 | `(path, *, reviewed_period, raw_period) -> dict[str, dict[date, dict[str, float \| None]]]` | Read the final city values captured by a Stage4 effective weekly run. |
| L1691 | `read_station_daily_run_snapshot` | 顶层 | `(path, *, start_date, end_date) -> dict[str, dict[date, float \| None]]` | — |
| L1712 | `download_payload` | 顶层 | `(report_date, run_dir, state, show_browser, *, existing_only) -> dict[str, Any]` | — |
| L1738 | `download_payload → require_manual_file` | 嵌套 | `(path, filename) -> Path` | — |
| L1747 | `download_payload → valid_city_week_cache` | 嵌套 | `(path) -> bool` | The city file must really cover every city/day of the target week. |
| L1753 | `download_payload → valid_station_week_cache` | 嵌套 | `(path) -> bool` | The station file must really contain usable rows for all seven days. |
| L1838 | `download_payload → download_missing_city_range` | 嵌套 | `(source_kind, range_start, range_end) -> tuple[Path, list[dict[str, str]]]` | — |
| L1904 | `download_payload → validate_prior_city_month` | 嵌套 | `(path) -> bool` | — |
| L1911 | `download_payload → download_prior_city_month` | 嵌套 | `(destination) -> Path` | — |
| L1975 | `download_payload → download_missing_station_range` | 嵌套 | `(range_start, range_end, destination) -> Path` | — |
| L1984 | `download_payload.<locals>.download_missing_station_range → perform_download` | 嵌套 | `() -> Path` | — |
| L2042 | `download_payload → validate_county_comparison_export` | 嵌套 | `(path) -> bool` | — |
| L2046 | `download_payload → download_county_comparison` | 嵌套 | `(destination) -> Path` | — |
| L2251 | `weekly_preparation_status` | 顶层 | `(report_date, run_dir) -> list[tuple[str, bool, Path]]` | Check the local materials required by the offline chart phase. |
| L2266 | `weekly_preparation_status → friendly_label` | 嵌套 | `(filename) -> str` | — |
| L2283 | `weekly_preparation_status → is_valid` | 嵌套 | `(path) -> bool` | — |
| L2361 | `write_weekly_preparation_status` | 顶层 | `(report_date, run_dir) -> bool` | Print and archive the boundary between preparation and generation. |
| L2383 | `generate_weekly_outputs` | 顶层 | `(run_dir, payload_path) -> None` | Generate XLSX/PNG from the local payload using the mixed renderer. |
| L2461 | `main` | 顶层 | `(argv) -> int` | — |

## `login_portal.py`（31 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L82 | `CaptchaPrediction.auto_submit_threshold` | 方法 | `(disagreement_confidence) -> float` | — |
| L87 | `CaptchaPrediction.can_auto_submit` | 方法 | `(disagreement_confidence) -> bool` | — |
| L94 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L145 | `validate_runtime_options` | 顶层 | `(args) -> None` | — |
| L154 | `load_config` | 顶层 | `(args) -> PortalConfig` | — |
| L173 | `require_credentials` | 顶层 | `(config) -> tuple[str, str]` | — |
| L182 | `is_login_url` | 顶层 | `(url) -> bool` | — |
| L186 | `same_origin` | 顶层 | `(left, right) -> bool` | — |
| L200 | `launch_browser` | 顶层 | `(playwright, *, headless) -> Browser` | — |
| L204 | `new_context` | 顶层 | `(browser, config, *, reuse_state) -> BrowserContext` | — |
| L219 | `page_is_authenticated` | 顶层 | `(page, config) -> bool` | 访问受保护首页；只有可信同源的非登录页才认为会话有效。 |
| L242 | `verify_saved_state` | 顶层 | `(browser, config) -> bool` | — |
| L259 | `validate_login_page` | 顶层 | `(page) -> None` | — |
| L272 | `wait_for_login_javascript` | 顶层 | `(page, timeout_ms) -> None` | — |
| L288 | `_flatten_probability_row` | 顶层 | `(step) -> list[float] \| None` | — |
| L304 | `decode_ctc_probabilities` | 顶层 | `(result) -> tuple[str, tuple[float, ...]]` | 从 ddddocr 1.6.1 的时间步概率中提取字符及逐字符置信度。 |
| L343 | `evaluate_ocr_result` | 顶层 | `(result, *, expected_length, allowed_chars) -> CaptchaPrediction` | — |
| L372 | `combine_captcha_predictions` | 顶层 | `(predictions) -> CaptchaPrediction` | 合并两个本地模型；不一致时采用置信度更高的合格结果。 |
| L418 | `LocalCaptchaSolver.__init__` | 方法 | `(allowed_chars) -> None` | — |
| L437 | `LocalCaptchaSolver.solve` | 方法 | `(image_bytes) -> CaptchaPrediction` | — |
| L454 | `capture_current_captcha` | 顶层 | `(page, timeout_ms) -> CapturedCaptcha` | — |
| L469 | `read_captcha_from_user` | 顶层 | `() -> str` | — |
| L487 | `choose_captcha_value` | 顶层 | `(page, *, mode, minimum_confidence, timeout_ms, manual_callback, solver) -> tuple[str, bool]` | 选择当前验证码；返回验证码和是否由 OCR 自动给出。 |
| L548 | `probe_captcha` | 顶层 | `(browser, config) -> CaptchaPrediction` | 只识别当前验证码，不填写凭据、不触发 POST 登录。 |
| L571 | `login_error_is_present` | 顶层 | `(page) -> bool` | — |
| L579 | `login_error_text` | 顶层 | `(page) -> str` | — |
| L586 | `is_captcha_error` | 顶层 | `(message) -> bool` | — |
| L591 | `save_state_atomically` | 顶层 | `(context, state_path) -> None` | — |
| L601 | `safe_failure_screenshot` | 顶层 | `(page, state_path) -> Path` | 先清空可见登录字段，再保存本地诊断截图。 |
| L624 | `perform_login` | 顶层 | `(browser, config, *, captcha_mode, captcha_confidence, diagnostic_screenshot) -> None` | — |
| L717 | `main` | 顶层 | `(argv) -> int` | — |

## `noise_briefing/noise_download.py`（37 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L65 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L104 | `make_archive` | 顶层 | `(report_date, output_dir) -> Path` | — |
| L116 | `require_session` | 顶层 | `() -> None` | — |
| L121 | `visible_top_menu_item` | 顶层 | `(page, name) -> 未标注` | 兼容平台样式/ARIA未完整加载时仍可见的顶栏LI。 |
| L139 | `authenticated` | 顶层 | `(context, archive) -> Page` | — |
| L169 | `save_diagnostics` | 顶层 | `(page, archive, label) -> None` | 失败时只保存页面结构和截图，不保存请求头、Cookie 或登录字段。 |
| L190 | `open_menu_item` | 顶层 | `(page, parent_name, item_name, archive) -> None` | 打开顶栏 hover 子菜单中的指定页面。 |
| L235 | `open_report` | 顶层 | `(page, report_name, archive) -> None` | 进入“数据报表”下的指定报表。 |
| L240 | `open_query` | 顶层 | `(page, query_name, archive) -> None` | 进入“数据查询”下的指定查询页面。 |
| L245 | `click_exact` | 顶层 | `(page, text, archive, label) -> None` | — |
| L257 | `click_tab` | 顶层 | `(page, text, archive, label) -> None` | 点击可见报表页签，避免同名隐藏面板干扰。 |
| L268 | `select_radio` | 顶层 | `(page, group_id, value, archive, label) -> None` | 选择指定 Ant Design 单选按钮。 |
| L284 | `set_visible_date_inputs` | 顶层 | `(page, start, end, archive, label) -> None` | 通过真实日历交互设置日期范围，并核对组件最终值。 |
| L287 | `set_visible_date_inputs → click_day` | 嵌套 | `(target) -> None` | — |
| L304 | `set_visible_date_inputs.<locals>.click_day → month_index` | 嵌套 | `(panel) -> int` | — |
| L348 | `set_year` | 顶层 | `(page, year, archive) -> None` | 设置功能区年报的年份选择器。 |
| L370 | `choose_jdz_seven_sites` | 顶层 | `(page, archive) -> None` | 选择景德镇全部 7 个功能区点；名称取自用户提供的日报截图。 |
| L411 | `choose_all_province_cities` | 顶层 | `(page, archive) -> None` | 在功能区年报的城市树中选择江西省全部11个设区市。 |
| L439 | `export_excel` | 顶层 | `(page, archive, filename) -> Path` | — |
| L441 | `export_excel → visible_button` | 嵌套 | `(text) -> 未标注` | — |
| L448 | `export_excel → wait_until_export_enabled` | 嵌套 | `(seconds) -> bool` | — |
| L508 | `read_export_matrix` | 顶层 | `(path) -> list[tuple[Any, ...]]` | Read platform exports by signature because some .xlsx files are BIFF8/OLE. |
| L527 | `station_range_missing_records` | 顶层 | `(path, *, start, end) -> dict[date, list[str]]` | Return missing Jingdezhen site/day keys from one official export. |
| L597 | `validate_station_range_coverage` | 顶层 | `(path, *, start, end, allow_single_missing_per_day) -> dict[date, list[str]]` | — |
| L616 | `normalize_noise_query_export` | 顶层 | `(source, target) -> Path` | Convert the live noise-query export to the station-report schema. |
| L644 | `normalize_noise_query_export → column` | 嵌套 | `(options) -> int \| None` | — |
| L665 | `normalize_noise_query_export → value_at` | 嵌套 | `(row, name) -> Any` | — |
| L680 | `normalize_noise_query_export → level_and_status` | 嵌套 | `(name, limit) -> tuple[Any, str]` | — |
| L721 | `download_station_range` | 顶层 | `(page, start, end, archive, filename, *, data_type) -> Path` | — |
| L792 | `download_recent_station_days` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L811 | `download_noise_daily_query_range` | 顶层 | `(page, start, end, archive, filename, *, data_type) -> Path` | 从“数据查询→噪声数据查询→日均值”下载景德镇7站数据。 |
| L835 | `download_weekly_compliance_ranges` | 顶层 | `(page, cutoff, archive) -> list[Path]` | 下载周表达标率所需的本年审核段和原始段。 |
| L881 | `download_assessment_ranges` | 顶层 | `(page, report_date, archive) -> list[Path]` | — |
| L929 | `download_assessment_current` | 顶层 | `(page, report_date, archive) -> list[Path]` | — |
| L963 | `download_assessment_previous` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L984 | `download_functional_year` | 顶层 | `(page, report_date, archive) -> Path` | — |
| L998 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/noise_generate.py`（27 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L92 | `_windows_process_ids_by_name` | 顶层 | `(image_name) -> frozenset[int]` | — |
| L130 | `_runtime_state` | 顶层 | `(path, token, powershell_pid) -> dict[str, Any] \| None` | — |
| L148 | `_windows_process_image_name` | 顶层 | `(pid) -> str` | — |
| L181 | `_terminate_exact_excel_process` | 顶层 | `(pid, protected_excel_pids) -> tuple[bool, str]` | 只终止 PowerShell 状态文件明确登记的单个 EXCEL.EXE。 |
| L229 | `_wait_for_process_exit` | 顶层 | `(pid, timeout_seconds) -> bool` | — |
| L238 | `_stop_owned_excel_and_powershell` | 顶层 | `(process, runtime_state_path, runtime_token, protected_excel_pids) -> tuple[str, ...]` | — |
| L269 | `_png_is_complete` | 顶层 | `(path) -> bool` | — |
| L283 | `_artifacts_ready_for_shutdown` | 顶层 | `(workbook_path, image_paths) -> bool` | — |
| L291 | `validate_final_artifacts` | 顶层 | `(workbook_path, image_paths) -> list[str]` | — |
| L314 | `run_excel_updater` | 顶层 | `(command, *, workbook_path, image_paths, runtime_state_path, runtime_token...) -> ExcelUpdateResult` | — |
| L399 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L418 | `find_one` | 顶层 | `(folder, pattern) -> Path` | — |
| L425 | `read_xlsx_rows` | 顶层 | `(path) -> list[dict[str, Any]]` | — |
| L458 | `read_xlsx_matrix` | 顶层 | `(path) -> list[tuple[Any, ...]]` | — |
| L466 | `write_rows_workbook` | 顶层 | `(rows, path) -> None` | 保存程序实际采用的混合口径明细，便于在 Excel 中人工复核。 |
| L483 | `parse_day` | 顶层 | `(value) -> date` | — |
| L497 | `normalize_status` | 顶层 | `(value) -> str` | — |
| L506 | `_confirmed_source` | 顶层 | `(value) -> str` | — |
| L513 | `_read_persistent_source_sheet` | 顶层 | `(workbook_path, sheet_name, *, header_row, first_data_row) -> dict[str, str]` | — |
| L557 | `load_persistent_source_map` | 顶层 | `(report_date, ledger_dir) -> dict[str, str]` | 读取全年主台账，再用当前周表的显式填写覆盖同日同站记录。 |
| L580 | `merge_current_station_rows` | 顶层 | `(reviewed_rows, raw_recent_rows, cutoff) -> list[dict[str, Any]]` | 合并本年站点日报：最近两日原始，更早日期审核。 |
| L624 | `merge_assessment_station_rows` | 顶层 | `(reviewed_rows, raw_recent_rows, cutoff) -> list[dict[str, Any]]` | 图1与图3共用最近两日原始、更早审核的统一结果。 |
| L633 | `load_source_map` | 顶层 | `(folder, current_day) -> dict[str, str]` | 合并历史台账与当夜结果；本次未取得的当日归因不使用台账顶替。 |
| L665 | `week_payload` | 顶层 | `(station_rows, report_date, source_map) -> dict[str, Any]` | — |
| L712 | `annual_payload` | 顶层 | `(matrix) -> dict[str, Any]` | — |
| L737 | `assessment_payload` | 顶层 | `(current_rows, previous_rows, cutoff) -> dict[str, Any]` | — |
| L805 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/noise_login.py`（11 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L43 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L51 | `is_logged_in` | 顶层 | `(page) -> bool` | — |
| L72 | `verify_state` | 顶层 | `(browser) -> bool` | — |
| L89 | `read_credentials` | 顶层 | `() -> tuple[str, str]` | — |
| L97 | `focus_console` | 顶层 | `() -> None` | 人工输入前把黑色终端窗口带回前台，避免用户看不到提示。 |
| L108 | `manual_captcha` | 顶层 | `(page) -> str` | — |
| L132 | `find_captcha_image` | 顶层 | `(page) -> 未标注` | Return the image nearest the CAPTCHA input, with safe fallbacks. |
| L151 | `parse_captcha_text` | 顶层 | `(raw) -> tuple[str \| None, str]` | Parse OCR text as an arithmetic expression or four-character code. |
| L202 | `recognize_captcha` | 顶层 | `(page) -> tuple[str \| None, str]` | Recognize either an arithmetic expression or a four-character code. |
| L223 | `refresh_captcha` | 顶层 | `(page) -> None` | — |
| L234 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/noise_menu.py`（30 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L42 | `_blob` | 顶层 | `(data) -> tuple[DataBlob, ctypes.Array]` | — |
| L48 | `protect_text` | 顶层 | `(text) -> str` | 使用 Windows DPAPI，仅允许当前 Windows 用户解密。 |
| L70 | `unprotect_text` | 顶层 | `(encoded) -> str` | — |
| L85 | `load_credentials` | 顶层 | `(path, label) -> tuple[str, str] \| None` | — |
| L96 | `save_credentials` | 顶层 | `(path, username, password) -> None` | — |
| L106 | `credentials_or_prompt` | 顶层 | `(path, label) -> tuple[str, str, bool]` | — |
| L121 | `run_stream` | 顶层 | `(arguments, *, environment) -> tuple[int, list[str]]` | 实时显示子程序中文输出，同时保留关键路径供菜单继续使用。 |
| L149 | `node_executable` | 顶层 | `() -> str` | — |
| L168 | `make_run_folder` | 顶层 | `(report_date) -> Path` | 为一次下载和后续出图创建共用目录。 |
| L181 | `ask_report_date` | 顶层 | `() -> date` | — |
| L196 | `run_audit_login` | 顶层 | `(*, force) -> int` | — |
| L214 | `check_audit_session` | 顶层 | `() -> int` | — |
| L223 | `ensure_audit_session` | 顶层 | `() -> int` | — |
| L230 | `run_legacy_source_login` | 顶层 | `() -> int` | 旧声源平台仅供专项统计，不参与正式日报图表。 |
| L255 | `run_legacy_source_statistics` | 顶层 | `() -> int` | 单独下载声源识别数据并生成旧版声源类型统计。 |
| L297 | `download_audit_data` | 顶层 | `(report_date, archive) -> int` | — |
| L321 | `generate_three_images` | 顶层 | `(report_date, input_dir) -> int` | 读取固定台账中的人工声源，生成正式Excel和三张图。 |
| L361 | `prepare_status_records` | 顶层 | `(report_date, input_dir) -> int` | 生成混合口径数据并刷新客观达标状态；不提前生成正式三图。 |
| L388 | `latest_generated_archive` | 顶层 | `(report_date) -> Path \| None` | 查找已经生成混合口径年表和噪声图表载荷的最近归档。 |
| L402 | `update_persistent_noise_records` | 顶层 | `(report_date, input_dir) -> int` | 刷新全年主台账、固定7日确认周表及全年月日历，并保留人工声源。 |
| L474 | `run_update_persistent_noise_records` | 顶层 | `() -> int` | — |
| L479 | `run_download_and_prepare` | 顶层 | `(report_date) -> int` | 下载或复用省平台数据，只刷新客观状态，不提前生成正式三图。 |
| L520 | `run_download_only` | 顶层 | `() -> int` | — |
| L524 | `latest_complete_archive` | 顶层 | `(report_date) -> Path \| None` | — |
| L551 | `regenerate_latest` | 顶层 | `() -> int` | — |
| L562 | `forget_credentials` | 顶层 | `() -> int` | — |
| L569 | `legacy_tools_menu` | 顶层 | `() -> int` | 收纳不参与正式日报数据流的旧声源平台能力。 |
| L595 | `show_menu` | 顶层 | `() -> None` | — |
| L611 | `parse_args` | 顶层 | `(argv) -> argparse.Namespace` | — |
| L642 | `main` | 顶层 | `(argv) -> int` | — |

## `noise_briefing/source_noise_download.py`（11 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L46 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L54 | `click_visible_text` | 顶层 | `(page, text) -> None` | — |
| L62 | `save_diagnostics` | 顶层 | `(page, output_dir) -> None` | — |
| L69 | `download_source_excel` | 顶层 | `(page, report_date, output_dir) -> Path` | — |
| L113 | `download_source_excel → capture_response` | 嵌套 | `(response) -> None` | — |
| L189 | `text` | 顶层 | `(value) -> str` | — |
| L193 | `parse_datetime` | 顶层 | `(value) -> datetime` | — |
| L204 | `_sorted_counts` | 顶层 | `(counter) -> list[tuple[str, int]]` | — |
| L208 | `write_source_statistics` | 顶层 | `(records, output_dir) -> Path` | Write an auditable daily summary of every recognized source type. |
| L288 | `summarize_source` | 顶层 | `(path, output_dir) -> Path` | — |
| L388 | `main` | 顶层 | `() -> int` | — |

## `noise_briefing/source_noise_login.py`（13 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L42 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L49 | `read_credentials` | 顶层 | `() -> tuple[str, str]` | — |
| L57 | `captcha_image_state` | 顶层 | `(page) -> dict[str, Any]` | — |
| L73 | `ensure_captcha_image_loaded` | 顶层 | `(page, response_statuses, *, timeout_ms) -> None` | — |
| L105 | `recognize_captcha` | 顶层 | `(page) -> tuple[str \| None, str]` | — |
| L123 | `refresh_captcha` | 顶层 | `(page) -> None` | — |
| L130 | `focus_console` | 顶层 | `() -> None` | — |
| L140 | `manual_captcha` | 顶层 | `(page) -> str` | — |
| L164 | `login` | 顶层 | `(page, username, password) -> None` | — |
| L167 | `login → capture_captcha_response` | 嵌套 | `(response) -> None` | — |
| L220 | `authenticated_source_context` | 顶层 | `(username, password, *, headed, accept_downloads) -> Iterator[tuple[BrowserContext, Page]]` | 建立一次声源登录，并在同一任务内复用其 Context 和首页。 |
| L253 | `save_probe` | 顶层 | `(page) -> None` | — |
| L334 | `main` | 顶层 | `() -> int` | — |

## `official_report_cache.py`（12 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L24 | `is_official_xls` | 顶层 | `(path) -> bool` | — |
| L31 | `file_sha256` | 顶层 | `(path) -> str` | — |
| L39 | `_new_index` | 顶层 | `() -> dict[str, object]` | — |
| L43 | `load_report_cache_index` | 顶层 | `(path) -> dict[str, object]` | — |
| L53 | `save_report_cache_index` | 顶层 | `(path, payload) -> None` | — |
| L63 | `report_request_key` | 顶层 | `(category, query) -> str` | — |
| L68 | `_validate_official_file` | 顶层 | `(path, validator) -> None` | — |
| L78 | `register_official_report` | 顶层 | `(*, index_path, cache_root, category, query, source_path, validator, origin) -> dict[str, object]` | Validate and register one untouched official XLS for an exact request. |
| L131 | `_cached_entry` | 顶层 | `(*, index_path, category, query, validator) -> dict[str, object] \| None` | — |
| L150 | `get_cached_official_report` | 顶层 | `(*, index_path, category, query, validator) -> tuple[Path, dict[str, object]]` | Read one exact validated cache entry without copying, scanning or downloading. |
| L179 | `_historical_candidates` | 顶层 | `(roots, filename, destination) -> list[Path]` | — |
| L200 | `acquire_official_report` | 顶层 | `(*, index_path, cache_root, category, query, destination, validator, downl...) -> tuple[Path, dict[str, object]]` | Use manual/cache/history first, otherwise download, while always archiving. |

## `organize_daily_archives.py`（23 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L33 | `sha256` | 顶层 | `(path) -> str` | — |
| L41 | `is_download_material` | 顶层 | `(path) -> bool` | — |
| L48 | `legacy_excel_values_equal` | 顶层 | `(source, target) -> bool` | 比较旧版 xls 的表名、范围、单元格类型和值，忽略容器元数据。 |
| L100 | `ArchiveOrganizer.record` | 方法 | `(action) -> None` | — |
| L103 | `ArchiveOrganizer.conflict` | 方法 | `(source, target) -> None` | — |
| L106 | `ArchiveOrganizer.ensure_directory` | 方法 | `(path) -> None` | — |
| L110 | `ArchiveOrganizer.files_equal` | 方法 | `(source, target) -> bool` | — |
| L118 | `ArchiveOrganizer.remove_identical_duplicate` | 方法 | `(source, target) -> bool` | — |
| L128 | `ArchiveOrganizer.move_file` | 方法 | `(source, target, *, stat_key) -> bool` | — |
| L138 | `ArchiveOrganizer.copy_file` | 方法 | `(source, target, *, stat_key) -> bool` | — |
| L151 | `ArchiveOrganizer.chart_run_directories` | 方法 | `() -> list[Path]` | — |
| L160 | `ArchiveOrganizer.organize_daily_charts` | 方法 | `() -> None` | — |
| L182 | `ArchiveOrganizer.recap_directories` | 方法 | `() -> list[Path]` | — |
| L188 | `ArchiveOrganizer.organize_recap_outputs` | 方法 | `() -> None` | — |
| L202 | `ArchiveOrganizer.recap_download_sources` | 方法 | `(recap_dir) -> list[Path]` | — |
| L217 | `ArchiveOrganizer.copy_recap_output` | 方法 | `(recap_dir, brief_dir, name) -> None` | — |
| L247 | `ArchiveOrganizer.write_brief_manifest` | 方法 | `(brief_dir, publication, recap_dir, download_names) -> None` | — |
| L277 | `ArchiveOrganizer.organize_daily_briefs` | 方法 | `() -> None` | — |
| L309 | `ArchiveOrganizer.run` | 方法 | `() -> None` | — |
| L314 | `ArchiveOrganizer.report` | 方法 | `() -> dict[str, object]` | — |
| L327 | `parse_args` | 顶层 | `() -> argparse.Namespace` | — |
| L334 | `write_report` | 顶层 | `(project, payload) -> Path` | — |
| L355 | `main` | 顶层 | `() -> int` | — |

## `output_directory.py`（2 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L16 | `open_output_directory` | 顶层 | `(path) -> bool` | Open *path* in Explorer; report failure without raising it to the caller. |
| L46 | `main` | 顶层 | `(argv) -> int` | — |

## `platform_access_lock.py`（9 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L34 | `_lock_root` | 顶层 | `() -> Path` | — |
| L39 | `_try_lock` | 顶层 | `(handle) -> bool` | — |
| L59 | `_unlock` | 顶层 | `(handle) -> None` | — |
| L72 | `_depths` | 顶层 | `() -> dict[str, int]` | — |
| L81 | `platform_access` | 顶层 | `(platform, *, timeout_seconds, poll_seconds) -> Iterator[None]` | Serialize real access to one platform across threads and Python processes. |
| L153 | `platform_lock_is_held` | 顶层 | `(platform) -> bool` | Return whether the current thread is inside the named platform section. |
| L159 | `platform_locked` | 顶层 | `(platform) -> Callable[[Callable[..., _Result]], Callable[....` | Decorate one complete browser/login operation with a platform mutex. |
| L162 | `platform_locked → decorate` | 嵌套 | `(function) -> Callable[..., _Result]` | — |
| L164 | `platform_locked.<locals>.decorate → wrapped` | 嵌套 | `(*args, **kwargs) -> 未标注` | — |

## `pollutant_source_policy.py`（1 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L12 | `split_reviewed_and_raw_periods` | 顶层 | `(start_date, cutoff) -> tuple[Period \| None, Period]` | Split a range into reviewed history followed by raw recent data. |

## `station_daily_ledger.py`（10 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L21 | `new_station_daily_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L30 | `load_station_daily_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L40 | `save_station_daily_ledger` | 顶层 | `(path, ledger) -> None` | — |
| L50 | `station_daily_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L59 | `merge_station_daily_source` | 顶层 | `(ledger, rows, *, source_file, query_start, query_end, source_kind, downlo...) -> dict[str, object]` | Merge one official daily export by station/date and retain changed values. |
| L125 | `missing_station_daily_dates` | 顶层 | `(ledger, *, stations, start_date, end_date) -> list[date]` | Return dates for which at least one required station record is absent. |
| L146 | `contiguous_date_ranges` | 顶层 | `(days) -> list[tuple[date, date]]` | — |
| L161 | `materialize_station_daily` | 顶层 | `(ledger, *, stations, start_date, end_date) -> dict[str, dict[date, float \| None]]` | — |
| L189 | `_node_executable` | 顶层 | `() -> str` | — |
| L206 | `export_station_daily_workbook` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path) -> Path` | Export a read-only review workbook; JSON remains the machine source. |

## `station_hourly_ledger.py`（34 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L33 | `_new_ledger` | 顶层 | `() -> dict[str, object]` | — |
| L44 | `load_hourly_ledger` | 顶层 | `(path) -> dict[str, object]` | — |
| L60 | `save_hourly_ledger` | 顶层 | `(path, ledger) -> None` | — |
| L70 | `station_hourly_workbook_path` | 顶层 | `(project_dir, year) -> Path` | — |
| L79 | `_bundled_node` | 顶层 | `() -> str` | — |
| L96 | `import_excel_manual_quality_actions` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path) -> dict[str, object]` | Read only the three manual columns, then let Python form effective values. |
| L164 | `export_station_hourly_manual_workbook` | 顶层 | `(*, project_dir, ledger_path, year, workbook_path, preview_path) -> Path` | Export raw/manual/effective columns; the workbook contains no business formulas. |
| L211 | `_normalize` | 顶层 | `(value) -> str` | — |
| L227 | `_read_xls_matrix` | 顶层 | `(path) -> list[list[object]]` | — |
| L236 | `_find_header` | 顶层 | `(matrix) -> tuple[int, list[str]]` | — |
| L245 | `_column` | 顶层 | `(headers, *keys) -> int` | — |
| L256 | `_parse_hour` | 顶层 | `(value) -> datetime \| None` | — |
| L266 | `_plain_number` | 顶层 | `(value) -> float \| None` | — |
| L282 | `_reported_number` | 顶层 | `(value) -> float \| None` | — |
| L293 | `_pollutant_cell` | 顶层 | `(value) -> dict[str, object]` | — |
| L321 | `_normalize_manual_action` | 顶层 | `(value) -> str` | — |
| L332 | `_finite_manual_number` | 顶层 | `(value) -> float \| None` | — |
| L341 | `effective_hourly_value` | 顶层 | `(cell) -> float \| None` | Compute the sole effective value; renderers never re-apply audit actions. |
| L355 | `_normalize_ledger_cell` | 顶层 | `(cell) -> None` | Backfill Stage-3 fields without altering the preserved platform raw fields. |
| L365 | `_raw_cell_snapshot` | 顶层 | `(cell) -> dict[str, object]` | — |
| L380 | `apply_manual_quality_actions` | 顶层 | `(ledger, actions, *, source_workbook, imported_at) -> dict[str, object]` | Apply only manual columns to existing raw cells and preserve an audit trail. |
| L465 | `parse_four_station_official_export` | 顶层 | `(path, *, expected_stations) -> list[dict[str, object]]` | Parse an untouched official XLS and preserve raw text/quality markers. |
| L526 | `_sha256` | 顶层 | `(path) -> str` | — |
| L534 | `merge_hourly_records` | 顶层 | `(ledger, records, *, export_id, imported_at) -> dict[str, int]` | Merge by station+actual hour; newer imports win and changes are audited. |
| L603 | `import_four_station_official_export` | 顶层 | `(*, ledger_path, cache_root, source_path, expected_stations, origin) -> dict[str, object]` | Parse, cache and merge one official export without altering the source. |
| L674 | `expected_window_hours` | 顶层 | `(start_date, end_date) -> list[datetime]` | — |
| L684 | `query_hourly_records` | 顶层 | `(ledger, *, stations, start_time, end_time) -> dict[str, dict[datetime, dict[str, object]]]` | Future-facing API: return full ledger records for an arbitrary range. |
| L703 | `hourly_window_status` | 顶层 | `(ledger, *, stations, start_date, end_date, require_source_files) -> dict[str, object]` | — |
| L750 | `build_hourly_payload_from_ledger` | 顶层 | `(ledger, *, stations, start_date, end_date, require_source_files) -> dict[str, object]` | — |
| L799 | `get_hourly_payload_offline` | 顶层 | `(*, ledger_path, stations, start_date, end_date) -> tuple[dict[str, object], dict[str, object]]` | Read a complete window from ledger records only; never imports or downloads. |
| L843 | `bootstrap_hourly_ledger_from_archives` | 顶层 | `(*, ledger_path, cache_root, archive_roots, expected_stations) -> dict[str, object]` | — |
| L874 | `import_manual_hourly_exports` | 顶层 | `(*, ledger_path, cache_root, manual_directory, expected_stations) -> list[dict[str, object]]` | — |
| L897 | `_copy_window_sources` | 顶层 | `(ledger, *, status, stations, start_date, end_date, destination) -> list[Path]` | — |
| L941 | `acquire_four_station_hourly_window` | 顶层 | `(*, ledger_path, cache_root, archive_roots, manual_directory, destination,...) -> tuple[Path, dict[str, object], dict[str, obje...` | Reuse a complete ledger window; otherwise safely download the full window. |

## `test_bailian_vision.py`（5 个函数）

| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |
| :---: | :--- | :---: | :--- | :--- |
| L20 | `load_bailian_csv` | 顶层 | `(path) -> tuple[str, str]` | 读取百炼导出的键值型 CSV，返回 (api_key, openai_base_url)。 |
| L46 | `image_data_url` | 顶层 | `(path) -> str` | — |
| L52 | `extract_json_text` | 顶层 | `(text) -> object` | 兼容模型偶尔附加 Markdown 代码围栏的情况。 |
| L65 | `call_vision` | 顶层 | `(*, api_key, base_url, model, image_path, timeout) -> tuple[object, dict]` | — |
| L137 | `main` | 顶层 | `() -> int` | — |
