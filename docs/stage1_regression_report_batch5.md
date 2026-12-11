# 阶段 1：全项目阶段性回归验证报告（基准：`699ea53` / `download-center-batch5`）

> **验证日期**：2026-12-11  
> **代码基准**：`main` @ `699ea53`（tag: `download-center-batch5`），业务源码与测试代码零未提交改动  
> **执行命令**：`.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -p "test_*.py" -v`  
> **执行约束**：纯只读离线测试验证，未修复代码，未执行真实下载，未提交 Git。

---

## 一、总体结果与基线对照

| 指标 | 初始化基线（`a930701`） | 当前结果（`699ea53`） | 变化与结论 |
| :--- | :---: | :---: | :--- |
| 运行测试总数 | 290 | **300** | **+10**（全部来自 `tests/test_download_center.py`） |
| 全部通过的测试文件 | 13 / 16 | **13 / 16** | 一致 |
| 显示通过方法数 | 256（255 真实 + 1 假通过） | **266（265 真实 + 1 假通过）** | **+10 真实通过** |
| 未通过方法数 | 34 | **34** | **0 新增失败，0 恢复通过** |
| 异常记录条数（含 subTest） | 35（4 FAIL + 31 ERROR） | **35（4 FAIL + 31 ERROR）** | 一致 |
| 退出码 / 耗时 | `1` / 14.073s | `1` / 15.888s | 一致 |

> **历史基线比较限制说明**：  
> `REFACTORING_LOG.md`（`a930701`）仅记录了初始化基线时的**文件级聚合统计**（3 个失败文件的失败方法数、FAIL/ERROR 数）及 2 个具名用例（`test_reference_with_wrong_requested_period_is_rejected`、`test_control_advice_keeps_local_key_industries`），**缺少初始化基线全部 34 个失败用例的逐项名称列表**（且 `REFACTORING_LOG.md` 将 `test_daily_local_reuse.py` 的 24 ERROR 笔误写作 23 ERROR，但总数 26 条与全仓 31 ERROR 准确）。  
> 因此无法做“初始化逐名 ↔ 当前逐名”的直接文本 diff；但结合：① `git diff a930701..699ea53 -- tests/` 证实除 `test_download_center.py` 新增 10 项与 `test_platform_download_scheduling.py` 1 处 Mock 改名外，其余 14 个测试文件无任何逻辑变更；② 3 个失败文件的数量分布完全一致（25 / 8 / 1）；③ 下文全部 34 个失败用例的报错已逐条核实为缺失未迁入业务数据/样本，**可确认本轮 Batch 1–5 重构未引入任何新增回归失败**。  
> **本次已固化全部 34 个失败用例逐项清单**，后续阶段可实现真正的逐用例精确比对。

---

## 二、五类测试结果分类明细

### 1. 新增测试（+10，全部真实通过）
均位于 `tests/test_download_center.py`（`DownloadCenterCommandTests`）：
1. `test_build_commands_pass_statistical_and_report_dates`（日期传参修复 + Batch 1）
2. `test_build_subprocess_env_sets_utf8_without_mutating_os_environ`（Batch 2）
3. `test_main_returns_env_not_ready_when_python_missing`（Batch 2）
4. `test_task_label_constants_match_commands_and_menu`（Batch 2）
5. `test_run_logged_returns_subprocess_exit_code_and_writes_log`（Batch 3）
6. `test_run_logged_returns_failed_exit_code_on_launch_error`（Batch 3）
7. `test_retry_failed_tasks_skips_visible_when_all_succeeded`（Batch 4）
8. `test_retry_failed_tasks_retries_only_failures_without_mutating_input`（Batch 4）
9. `test_dispatch_menu_choice_calls_build_commands_once_for_parallel`（Batch 5）
10. `test_dispatch_menu_choice_runs_visible_for_single_task`（Batch 5）

### 2. 新增失败 / 已恢复通过
- **新增失败**：**0 项**。
- **已恢复通过**：**0 项**（13 个原本全绿的测试文件继续保持 100% 通过）。

### 3. 已知假通过（1 项，与基线一致）
- `tests.test_daily_local_reuse.DustReferenceCacheTests.test_reference_with_wrong_requested_period_is_rejected`：仍输出 `ok`，但因隔离工作区缺少 `REAL_REFERENCE` 文件，`is_official_xls()` 先抛 `DailyOfficialValidationError` 意外命中 `assertRaises`，未真正测到区间校验逻辑。

### 4. 既有失败与错误逐项清单（34 个方法 / 35 条记录，100% 归因于缺失未迁入业务数据）

#### A. `tests/test_daily_local_reuse.py`（25 个方法 / 26 条记录：2 FAIL + 24 ERROR）
> **根因**：全部因隔离重构工作区未迁入 `每日图表归档/`、`历史归档/`、`空气质量数据台账/`（含 `所有地市日数据更新台账_2026.xlsx`、`系统台账/*.json`）及 `national_stations.json`，**与运行环境和 Batch 1–5 重构无关**。

| 序号 | 类型 | 测试类与方法 | 实测错误摘要 |
| :---: | :---: | :--- | :--- |
| 1 | ERROR | `DailyFlowLocalReuseIntegrationTests.test_repeated_daily_build_reuses_three_sources_and_keeps_run_archives` | `FileNotFoundError`（缺少归档路径） |
| 2 | ERROR | `DailyLedgerOnlyMaterialTests.test_august_26_ganzhou_correction_is_effective_and_audited_once` | 台账缺失 2,640 项（未迁入生产台账） |
| 3 | ERROR | `DailyLedgerOnlyMaterialTests.test_excel_edit_changes_offline_payload_and_restore_restores` | 缺少 `所有地市日数据更新台账_2026.xlsx` |
| 4 | ERROR | `DailyLedgerOnlyMaterialTests.test_ledger_only_builder_uses_shared_payload_calculation` | 台账缺失 2,629 项（未迁入生产台账） |
| 5 | ERROR (×2 subTest) | `DustReferenceCacheTests.test_both_reference_types_validate_exact_period_and_structure` | 缺少 `01-01_2025-08-27.xls` 与 `08-01_2025-08-27.xls`（产生 2 条 ERROR 记录） |
| 6 | ERROR | `DustReferenceCacheTests.test_each_reference_type_is_reused_by_exact_request` | `FileNotFoundError`（缺少参考样本路径） |
| 7 | ERROR | `DustReferenceCacheTests.test_new_cutoff_downloads_once_then_reuses` | `FileNotFoundError`（缺少参考样本路径） |
| 8 | ERROR | `FourStationHourlyLedgerTests.test_annual_excel_manual_action_changes_offline_payload_and_restores` | `FileNotFoundError`（缺少四站小时样本/台账） |
| 9 | ERROR | `FourStationHourlyLedgerTests.test_complete_window_is_reused_and_partial_window_uses_safe_fallback` | `FileNotFoundError`（缺少小时归档路径） |
| 10 | ERROR | `FourStationHourlyLedgerTests.test_manual_normal_exclude_replace_preserve_raw_and_restore` | `FileNotFoundError`（缺少四站小时样本） |
| 11 | ERROR | `FourStationHourlyLedgerTests.test_manual_official_hourly_export_enters_same_ledger` | `FileNotFoundError`（缺少小时导出路径） |
| 12 | ERROR | `FourStationHourlyLedgerTests.test_missing_manual_excel_uses_raw_without_error` | `FileNotFoundError`（缺少四站小时样本） |
| 13 | ERROR | `FourStationHourlyLedgerTests.test_offline_hourly_reader_needs_records_but_not_original_export` | `FileNotFoundError`（缺少四站小时样本） |
| 14 | ERROR | `FourStationHourlyLedgerTests.test_offline_hourly_reader_reports_missing_records` | `FileNotFoundError`（缺少四站小时样本） |
| 15 | ERROR | `FourStationHourlyLedgerTests.test_online_acquisition_and_ledger_only_use_same_effective_payload` | `FileNotFoundError`（缺少小时归档路径） |
| 16 | ERROR | `FourStationHourlyLedgerTests.test_overlapping_windows_are_deduplicated` | `FileNotFoundError`（缺少四站小时样本） |
| 17 | ERROR | `OfficialReportCacheTests.test_new_request_downloads_once_and_is_then_reused` | `FileNotFoundError`（缺少官方报表样本路径） |
| 18 | ERROR | `OfficialReportCacheTests.test_strict_offline_cache_reader_requires_exact_query` | `FileNotFoundError`（缺少官方报表样本路径） |
| 19 | ERROR | `OfficialReportCacheTests.test_valid_manual_official_export_uses_same_cache_path` | `FileNotFoundError`（缺少官方报表样本路径） |
| 20 | ERROR | `ProvinceHourlyQcCacheTests.test_legacy_zero_to_23_export_is_rejected` | 缺少 `20260829_092459\下载数据\national_stations.json` |
| 21 | ERROR | `ProvinceHourlyQcCacheTests.test_real_export_is_complete_for_exact_day_and_scope` | 缺少 `20260829_092459\下载数据\national_stations.json` |
| 22 | ERROR | `ProvinceHourlyQcCacheTests.test_same_day_and_scope_reuses_full_raw_export` | `FileNotFoundError`（缺少质控导出路径） |
| 23 | ERROR | `ProvinceHourlyQcCacheTests.test_wrong_date_or_station_scope_is_rejected` | 缺少 `20260829_092459\下载数据\national_stations.json` |
| 24 | FAIL | `FourStationHourlyLedgerTests.test_first_import_matches_legacy_payload_and_preserves_markers` | `AssertionError: False is not true`（`REAL_HOURLY_0828.is_file()` 缺失） |
| 25 | FAIL | `OfficialReportCacheTests.test_existing_archive_then_long_term_cache_avoids_download` | `AssertionError: False is not true`（`REAL_REFERENCE.is_file()` 缺失） |

#### B. `tests/test_weekly_charts.py`（8 个方法 / 8 条记录：1 FAIL + 7 ERROR）
> **根因**：全部因隔离工作区未迁入 `每周图表归档/2026-08-24/20260824_080039/原始数据/` 样本，**与运行环境和本轮重构无关**。

| 序号 | 类型 | 测试类与方法 | 实测错误摘要 |
| :---: | :---: | :--- | :--- |
| 1 | ERROR | `WeeklyChartTests.test_city_source_ledger_matches_real_week_and_only_refills_missing_day` | 缺少 `每周图表归档/.../原始数据/national_stations.json` |
| 2 | ERROR | `WeeklyChartTests.test_county_cumulative_official_export_uses_exact_cache` | `FileNotFoundError`（缺少周图原始样本） |
| 3 | ERROR | `WeeklyChartTests.test_existing_run_dir_reads_stage4_snapshots_without_network` | 缺少周图原始 `.xls` 样本 |
| 4 | ERROR | `WeeklyChartTests.test_prior_city_full_month_exact_cache_reuses_official_archive` | `FileNotFoundError`（缺少周图原始样本） |
| 5 | ERROR | `WeeklyChartTests.test_stage4_next_week_only_requests_new_city_and_station_dates` | `FileNotFoundError`（缺少周图原始样本） |
| 6 | ERROR | `WeeklyChartTests.test_stage4_normal_local_first_matches_real_week_and_repeat_avoids_air_downloads` | 缺少周图原始 `.xls` 样本 |
| 7 | ERROR | `WeeklyChartTests.test_station_daily_ledger_imports_existing_official_archive_before_download` | 缺少四站周图 `.xls` 样本 |
| 8 | FAIL | `WeeklyChartTests.test_station_daily_ledger_reuses_full_week_and_only_refills_missing_day` | `AssertionError: 真实四站官方日均归档缺失` |

#### C. `tests/test_forecast_system.py`（1 个方法 / 1 条记录：1 FAIL）
> **根因**：未迁入衍生业务库 `forecast_data/advice_library.json`，**与运行环境和本轮重构无关**。

| 序号 | 类型 | 测试类与方法 | 实测错误摘要 |
| :---: | :---: | :--- | :--- |
| 1 | FAIL | `ForecastSystemTests.test_control_advice_keeps_local_key_industries` | `AssertionError: [] is not true`（`audit["matched_history"]` 为空） |

---

## 三、阶段 1 验收结论

1. **零新增回归**：Batch 1–5 全部 10 个新增测试通过，其余 15 个测试文件行为与初始化基线完全一致。
2. **失败归因明确**：全部 34 个未通过用例与 1 个假通过用例均源自隔离环境未迁入生产归档/台账/建议库数据，不存在 Python/Node 环境故障或本轮重构引入的缺陷。
3. **新基线已固化**：即日起以 **`300 tests（265 真实通过 + 1 假通过 + 34 既有缺数据失败/错误，35 条记录）`** 作为 `download-center-batch5` 的逐用例全项目回归基线，可供进入**阶段 2：防御性设计与代码简化专项**使用。
