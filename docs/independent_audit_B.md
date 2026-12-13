# 全项目代码可读性、简洁性与设计合理性独立审查报告（审查员 B）

- **审查基准**：Git Commit `a44936e`（标签 `p1-fixes-batch`，工作区干净）
- **审查范围**：全项目全部 32 个生产 `.py` 文件（共 25,258 行，753 个函数），结合对应测试及上下游调用链
- **独立性声明**：本报告完全基于源码、测试、本地 `PROJECT_PROGRESS.md`、`LEARNING_PROGRESS.md` 与独立 AST 静态分析形成，**未阅读此前全项目审查报告、独立复核报告或审查员 A 的本轮成果**。
- **审查视角**：面向兼具 Python 数据分析/科学计算与环境业务经验、正在系统学习软件开发的项目所有者，聚焦**表达自然度、认知负担、防御性代码必要性、数据结构与抽象收益、长期可维护性**，并对近期已验收重构模块（`download_center.py` 及 P1 批次）重新审视。

---

## 一、审查方法与全项目 32 模块覆盖情况

### 1.1 静态基线信号（`a44936e` 实测）
- **规模**：32 个生产模块、25,258 行代码、753 个函数（含顶层函数、类方法及嵌套函数）。
- **防御与异常分布**：`731` 次 `.get()`、`215` 个 `try/except` 处理器（其中 `89` 个宽泛 `except Exception` / `except BaseException`，不含 1 处 `requests.RequestException`）、`79` 次 `isinstance()`、`7` 次 `deepcopy()`、`6` 次 `getattr()`。
- **结构极值**：
  - 最长函数：`generate_weekly_charts.py::download_payload`（537 行）、`generate_daily_charts.py::build_live_payload`（432 行）、`forecast_system.py::run_evening`（362 行）、`generate_daily_charts.py::assess_city_daily_with_station_hours`（331 行）、`noise_briefing/noise_generate.py::main`（247 行）。
  - 最多参数：`download_text_report`（18 参）、`load_ledger_only_materials`（17 参）、`build_payload_from_prepared_daily_data`（16 参）、`write_results`（13 参）、`_forecast_ledger_row`（13 参）、`_query_and_export`（12 参）。
  - 最深嵌套：`noise_menu.py::main`（9 层）、`forecast_system.py::main`（9 层）、`briefing_launcher.py::main_menu`（9 层）、`generate_weekly_charts.py::weekly_preparation_status`（8 层）、`generate_daily_charts.py::_click_comparison_report_tab`（7 层）。

### 1.2 全项目 32 模块覆盖清单

| # | 模块路径 | 行数 | 函数数 | 阅读深度 | 覆盖说明 |
|---:|---|---:|---:|---|---|
| 01 | `briefing_launcher.py` | 1,035 | 43 | 100% 通读 | L1–1035 全量通读 |
| 02 | `build_advice_library.py` | 178 | 8 | 100% 通读 | L1–178 全量通读 |
| 03 | `chart_runtime/noise_calendar_builder/download_noise_rate_samples.py` | 95 | 2 | 100% 通读 | L1–95 全量通读 |
| 04 | `chart_runtime/noise_calendar_builder/refresh_noise_session_manual.py` | 41 | 1 | 100% 通读 | L1–41 全量通读 |
| 05 | `city_daily_ledger.py` | 521 | 16 | 100% 通读 | L1–521 全量通读（含 P1 复审） |
| 06 | `county_daily_ledger.py` | 74 | 2 | 100% 通读 | L1–74 全量通读 |
| 07 | `daily_briefing_lite.py` | 223 | 11 | 100% 通读 | L1–223 全量通读 |
| 08 | `daily_ledger_only.py` | 211 | 4 | 100% 通读 | L1–211 全量通读 |
| 09 | `daily_official_validators.py` | 187 | 7 | 100% 通读 | L1–187 全量通读 |
| 10 | `data_paths.py` | 24 | 1 | 100% 通读 | L1–24 全量通读 |
| 11 | `download_center.py` | 308 | 12 | 100% 通读 | L1–308 全量通读（含阶段 2 复审） |
| 12 | `forecast_2345_replay.py` | 213 | 7 | 100% 通读 | L1–213 全量通读 |
| 13 | `forecast_backtest.py` | 657 | 24 | 100% 通读 | L1–657 全量通读 |
| 14 | `forecast_system.py` | 6,836 | 195 | 全结构映射 + 核心 7 子系统精读 | AST 全量扫描全部 174 顶层函数/3 类 + 全量异常清单；直接通读 L1–230、L490–670、L1090–1410、L1540–1930、L2185–2585、L3980–4255、L4505–4735、L5230–5600、L5930–6305、L6365–6836（约 2,520 行），覆盖全部核心业务链；其余纯辅助/格式化段未逐行通读 |
| 15 | `generate_briefing.py` | 1,308 | 27 | 100% 通读 | L1–1308 全量通读 |
| 16 | `generate_daily_charts.py` | 3,670 | 78 | 100% 通读 | L1–3670 全量通读（含 P1 复审） |
| 17 | `generate_weekly_charts.py` | 2,603 | 58 | 100% 通读 | L1–2603 全量通读 |
| 18 | `login_portal.py` | 785 | 31 | 100% 通读 | L1–785 全量通读（含 P1 复审） |
| 19 | `noise_briefing/noise_download.py` | 1,047 | 37 | 100% 通读 | L1–1047 全量通读（含 P1 复审） |
| 20 | `noise_briefing/noise_generate.py` | 1,059 | 27 | 100% 通读 | L1–1059 全量通读 |
| 21 | `noise_briefing/noise_login.py` | 310 | 11 | 100% 通读 | L1–310 全量通读（含 P1 复审） |
| 22 | `noise_briefing/noise_menu.py` | 689 | 30 | 100% 通读 | L1–689 全量通读 |
| 23 | `noise_briefing/source_noise_download.py` | 417 | 11 | 100% 通读 | L1–417 全量通读 |
| 24 | `noise_briefing/source_noise_login.py` | 351 | 13 | 100% 通读 | L1–351 全量通读 |
| 25 | `official_report_cache.py` | 300 | 12 | 100% 通读 | L1–300 全量通读（含 P1 复审） |
| 26 | `organize_daily_archives.py` | 382 | 23 | 100% 通读 | L1–382 全量通读 |
| 27 | `output_directory.py` | 56 | 2 | 100% 通读 | L1–56 全量通读 |
| 28 | `platform_access_lock.py` | 182 | 10 | 100% 通读 | L1–182 全量通读（含 P1 复审） |
| 29 | `pollutant_source_policy.py` | 36 | 1 | 100% 通读 | L1–36 全量通读 |
| 30 | `station_daily_ledger.py` | 247 | 10 | 100% 通读 | L1–247 全量通读 |
| 31 | `station_hourly_ledger.py` | 1,024 | 34 | 100% 通读 | L1–1024 全量通读 |
| 32 | `test_bailian_vision.py` | 189 | 5 | 100% 通读 | L1–189 全量通读 |

---

## 二、重点问题详细审查

> 以下按问题性质分组，精选 22 项高信噪比发现（`B-01` ~ `B-22`），逐项区分**代码缺陷 / 设计问题 / 阅读障碍 / 过度防御或过度抽象 / 风格偏好 / 合理工程取舍**。

### 第一部分：真实缺陷与契约隐患（`B-01` ~ `B-07`）

#### B-01：噪声考核区间下载遇闰年 2 月 29 日直接崩溃，且与拆分函数整段重复
- **源码位置**：`noise_briefing/noise_download.py::download_assessment_ranges`（L881–926，缺陷点 L886），对照紧邻函数 `download_assessment_current`（L929–960）与 `download_assessment_previous`（L963–981）
- **原始代码片段**：
```python
# noise_briefing/noise_download.py:881-887
def download_assessment_ranges(page: Page, report_date: date, archive: Path) -> list[Path]:
    cutoff = report_date - timedelta(days=1)
    current_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    raw_start = max(current_start, cutoff - timedelta(days=1))
    previous_start = date(cutoff.year - 1, cutoff.month, cutoff.day) + timedelta(days=1)
    previous_end = date(cutoff.year - 1, 12, 31)
```
```python
# noise_briefing/noise_download.py:963-970（紧邻下方 80 行处已有正确写法）
def download_assessment_previous(page: Page, report_date: date, archive: Path) -> Path:
    cutoff = report_date - timedelta(days=1)
    try:
        previous_cutoff = date(cutoff.year - 1, cutoff.month, cutoff.day)
    except ValueError:
        previous_cutoff = date(cutoff.year - 1, 2, 28)
    previous_start = previous_cutoff + timedelta(days=1)
    previous_end = date(cutoff.year - 1, 12, 31)
```
- **实际业务用途及上下游关系**：下载噪声考核余量（图 3）所需的本年审核段、本年末两日原始段及上年后续审核段。`noise_download.py::main()` 在默认全量下载分支和 `--only` 分支中分别调用 `download_assessment_ranges` 或 `download_assessment_current` + `download_assessment_previous`。
- **问题分析与判断依据**：**【代码缺陷 + 重复实现】**
  1. 当 `report_date = 2028-03-01`（`cutoff = 2028-02-29`）时，`download_assessment_ranges` L886 执行 `date(2027, 2, 29)` 立即抛出未捕获 `ValueError`，导致噪声下载崩溃；
  2. 紧邻其下的 `download_assessment_current` + `download_assessment_previous` 已经把完全相同的三段下载拆成两个函数，并修好了闰年保护，却把旧的 45 行 `download_assessment_ranges` 整段留在上面，形成“修了一边漏了另一边”的典型重复事故。
- **建议修改方案及示例代码**：直接让 `download_assessment_ranges` 复用下方两个已修好的函数，消除 40 行重复与闰年缺陷：
```python
def download_assessment_ranges(page: Page, report_date: date, archive: Path) -> list[Path]:
    current_files = download_assessment_current(page, report_date, archive)
    previous_file = download_assessment_previous(page, report_date, archive)
    return [*current_files, previous_file]
```
- **收益、风险与验证方式**：
  - 收益：立即消除闰年崩溃并删除 40 行重复业务代码，以后修改日期分段只需改一处。
  - 风险：极低（下载顺序和文件名完全一致）。
  - 验证：在 `tests/test_noise_pipeline.py` 增加 `report_date=date(2028, 3, 1)`（mock `download_station_range`）单测，断言 `previous_start == date(2027, 3, 1)` 且返回 3 个路径。
- **优先级与置信度**：**优先级：高**｜**置信度：高**

---

#### B-02：每日/每周同比报表导出用字符串拼接上年日期，闰年生成非法日期 `YYYY-02-29`
- **源码位置**：`generate_daily_charts.py::_query_and_export`（L1639–1644），对照同文件 L169–174 的 `previous_year_date()`
- **原始代码片段**：
```python
# generate_daily_charts.py:1638-1645
    date_values = [("#sdtDate", start_value), ("#edtDate", end_value)]
    compare_start = (
        f"{start_date.year - 1:04d}-{start_date.month:02d}-{start_date.day:02d}"
    )
    compare_end = (
        f"{end_date.year - 1:04d}-{end_date.month:02d}-{end_date.day:02d}"
    )
```
- **实际业务用途及上下游关系**：`_query_and_export` 是 `download_text_report` 的核心查询导出函数，同时被 `generate_daily_charts.py`（剔沙同比报表、小时质控、四站小时）和 `generate_weekly_charts.py`（区县累计同比报表、四站日均）调用。当报表页面含 `#sdtCompareDate`/`#edtCompareDate` 时填入同期起止日期。
- **问题分析与判断依据**：**【代码缺陷】** 同文件顶部 L169 已写好处理 2 月 29 日的 `previous_year_date(value: date) -> date`，但 L1639–1644 绕过它手动做字符串拼接，遇到 2028-02-29 时会向平台提交非法字符串 `"2027-02-29"`，触发平台拒绝或 L1685–1692 校验失败。
- **建议修改方案及示例代码**：
```python
    compare_start = previous_year_date(start_date).isoformat()
    compare_end = previous_year_date(end_date).isoformat()
```
- **收益、风险与验证方式**：
  - 收益：2 行代码消除闰年非法日期缺陷，并与 `previous_year_date` 语义一致。
  - 风险：极低（非闰日输出完全一致）。
  - 验证：在 `tests/test_daily_charts.py` 中对 `_query_and_export` 传入 `end_date=date(2028, 2, 29)`（mock Playwright `scope`/`page`），断言写入 `#edtCompareDate` 的值为 `"2027-02-28"`。
- **优先级与置信度**：**优先级：高**｜**置信度：高**

---

#### B-03：在线台账复用模式下 `reviewed_start` 误判为 `None`，导致累计差值 TXT 错报“审核数据段：无”
- **源码位置**：`generate_daily_charts.py::build_live_payload`（L3420），对照 `build_ledger_only_payload`（L3523）及下游消费方 `write_jingdezhen_ganzhou_pm25_difference`（L951–955）
- **原始代码片段**：
```python
# generate_daily_charts.py:3419-3422（在线模式）
        data_mode="online_local_first",
        reviewed_start=year_start if reviewed_path is not None else None,
        allow_daily_qc_alerts=allow_daily_qc_alerts,
    )
```
```python
# generate_daily_charts.py:3522-3525（离线模式，正确写法）
        data_mode="ledger_only_offline",
        reviewed_start=year_start if reviewed_end is not None else None,
        allow_daily_qc_alerts=allow_daily_qc_alerts,
    )
```
```python
# generate_daily_charts.py:951-955（下游 TXT 报告输出）
    reviewed = (
        f"{periods.get('reviewed_start')}至{periods.get('reviewed_end')}"
        if periods.get("reviewed_start") and periods.get("reviewed_end")
        else "无"
    )
```
- **实际业务用途及上下游关系**：`build_live_payload` 生成每日五图 `出图数据.json`，随后 `run()` 调用 `write_jingdezhen_ganzhou_pm25_difference()` 输出给业务人员查看的 `景德镇与赣州PM2.5累计差值_<日期>.txt`，其中向审核人员交代本次累计值所用的“审核数据段”与“原始数据段”。
- **问题分析与判断依据**：**【代码缺陷】** 引入长期台账后，绝大多数运行日（非每月 10 日切换当天）都不会重新下载审核文件，因此 `reviewed_path` 是 `None`，但实际计算**依然使用了长期台账中 `year_start` 至 `reviewed_end` 的审核段**（L3229–3235）。L3420 错把判断条件写成了历史残留变量 `reviewed_path is not None` 而不是 `reviewed_end is not None`，导致 `reviewed_start=None` 而 `reviewed_end="2026-03-31"` 的自相矛盾 JSON，并让下游 TXT 报告错误宣称“审核数据段：无”，误导业务复核。
- **建议修改方案及示例代码**：将 L3420 与 L3523 对齐：
```python
        reviewed_start=year_start if reviewed_end is not None else None,
```
- **收益、风险与验证方式**：
  - 收益：修正对外业务说明文档的事实错误，消除在线/离线模式元数据分叉。
  - 风险：极低（只修正元信息字段，不改变任何数值计算）。
  - 验证：在 `tests/test_daily_local_reuse.py` 中构造台账已有审核段且当日未触发月度下载的在线用例，断言 `payload["current_year_daily_periods"]["reviewed_start"] == f"{year}-01-01"` 且生成的差值 TXT 含真实审核起止日期。
- **优先级与置信度**：**优先级：高**｜**置信度：高**

---

#### B-04：`run_evening` 中管控建议大模型提前失败时，无条件 `shutil.copy2` 抛 `FileNotFoundError` 击穿兜底保护
- **源码位置**：`forecast_system.py::run_evening`（L5408–5440 与 L5479–5499），关联 `generate_historical_control_advice_with_llm`（L6130–6214）
- **原始代码片段**：
```python
# forecast_system.py:5416-5433
    except ForecastError as exc:
        # 管控举措第二段属于人工审核材料。模型调用或文字验收失败时保留诊断，
        # 但不能否定此前已经完成的污染物预测和简报预览。
        control_advice_warning = str(exc)
        ...
        control_prompt_path = archive_dir / HISTORICAL_CONTROL_ADVICE_PROMPT_FILE
```
```python
# forecast_system.py:5490-5499
    control_prompt_path = generation_evidence_dir / HISTORICAL_CONTROL_ADVICE_PROMPT_FILE
    for path in (
        preview_path,
        generation_evidence_dir / BRIEFING_PREVIEW_AUDIT_FILE,
        control_advice_path,
        control_prompt_path,
        generation_evidence_dir / HISTORICAL_CONTROL_ADVICE_AUDIT_FILE,
        generation_evidence_dir / CONTROL_ADVICE_REFERENCE_FILE,
    ):
        shutil.copy2(path, run_dir / path.name)
```
- **实际业务用途及上下游关系**：前一日 17 时预测（`forecast_system.py evening`）的核心主流程。注释明确约定：管控建议大模型失败只记警告、不中断预测落盘与永久版本保存（L5575–5576 `save_immutable_issue`）。
- **问题分析与判断依据**：**【代码缺陷】** 在 `generate_historical_control_advice_with_llm` 中，`prompt_path` 直到 L6214 才写入磁盘。如果此前因输入文件缺失（L6132）或提示词模板缺占位符（L6196）抛出 `ForecastError`，磁盘上根本不存在 `HISTORICAL_CONTROL_ADVICE_PROMPT_FILE`。然而 L5490 硬指向该路径，L5499 又没有检查 `if path.is_file():`，会直接抛出 `FileNotFoundError`，导致整个 `run_evening` 崩溃在 L5576 `save_immutable_issue` 之前——把前面已完成的预测结果和永久归档全毁掉。
- **建议修改方案及示例代码**：复制可选留证文件时区分必需文件与可选文件（或在归档拷贝循环里跳过尚未生成的可选提示词/参考文件，仅在成功路径保证存在）：
```python
    for path in (
        preview_path,
        generation_evidence_dir / BRIEFING_PREVIEW_AUDIT_FILE,
        control_advice_path,
        control_prompt_path,
        generation_evidence_dir / HISTORICAL_CONTROL_ADVICE_AUDIT_FILE,
        generation_evidence_dir / CONTROL_ADVICE_REFERENCE_FILE,
    ):
        if path.is_file():
            shutil.copy2(path, run_dir / path.name)
```
- **收益、风险与验证方式**：
  - 收益：让 L5417–5418 承诺的“管控建议失败不否定核心预测”真正兑现，避免次日简报缺少 `evening_base` 永久版本。
  - 风险：极低；若担心静默漏拷必需件，可仅对 `control_prompt_path` / `CONTROL_ADVICE_REFERENCE_FILE` 做存在判断，其余必需件保持强校验。
  - 验证：在 `tests/test_forecast_system.py` 中模拟 `generate_historical_control_advice_with_llm` 在写提示词前抛 `ForecastError`，断言 `run_evening` 仍正常落盘 `EVENING_RESULT_FILE` 与 `save_immutable_issue`。
- **优先级与置信度**：**优先级：高**｜**置信度：高**

---

#### B-05：`forecast_system.py` 的 `--disable-llm-advice` 参数在 `daily`/`evening` 子命令中静默失效
- **源码位置**：`forecast_system.py::parser`（L6762、L6768），对照全局引用（仅 L5084 `run_preview` 与 L5186 `bootstrap` 读取）
- **原始代码片段**：
```python
# forecast_system.py:6756-6769
    daily = subs.add_parser("daily", help="核验昨日预测并生成今日daily_release与AI输入材料")
    ...
    daily.add_argument("--disable-llm-advice", action="store_true")
    evening = subs.add_parser("evening", help="前一日17时生成未来三日evening_base基准预测")
    ...
    evening.add_argument("--disable-llm-advice", action="store_true")
```
- **实际业务用途及上下游关系**：供调试或 API 不可用时关闭大模型管控建议调用的命令行开关。跨仓检索确认：`disable_llm_advice` 仅在 `forecast_system.py:5084`（`run_preview`）和 `L5186`（`bootstrap`）两处被读取，`run_evening()`（L5397–5415）与 `run_daily_release()`（L6367–6582）完全未读取该字段。
- **问题分析与判断依据**：**【代码缺陷（接口契约失效）】** 用户或脚本向 `evening` 传入 `--disable-llm-advice` 时，argparse 正常接受不报错，但程序仍然照常调用百炼大模型并产生费用/网络依赖；`daily` 子命令本身已不再调用建议大模型，保留该选项同样制造虚假契约。
- **建议修改方案及示例代码**：
  1. 在 `run_evening()` 中按 `args.disable_llm_advice` 跳过 `generate_historical_control_advice_with_llm()` 并写入明确的跳过状态（或若该流程已强制依赖 LLM，则从 `evening`/`daily` 的 parser 中移除该参数，避免误导）；
  2. `daily` 子命令已不涉及建议 LLM，应直接移除无意义的 `--disable-llm-advice`。
- **收益、风险与验证方式**：
  - 收益：消除“传了开关却偷偷调付费 API”的契约背离。
  - 风险：需先核对是否有外部 `.bat` 或测试向 `daily`/`evening` 传递 `--disable-llm-advice`（跨仓 `.py` 已确认无其他调用）。
  - 验证：单测验证 `parser().parse_args(["evening", "--disable-llm-advice"])` 的行为与文档/预期完全一致。
- **优先级与置信度**：**优先级：中**｜**置信度：高**

---

#### B-06：`generate_briefing_preview_with_llm` 未校验 `high_temp_c`，模型异常值直接跳过 3 次重试崩溃
- **源码位置**：`forecast_system.py::generate_briefing_preview_with_llm`（L5996–6003 校验区，L6085 消费点）
- **原始代码片段**：
```python
# forecast_system.py:5996-6003（验收循环内只处理了 weather，未检查 high_temp_c）
    for item in forecast_items:
        if not isinstance(item, dict):
            continue
        weather_text = str(item.get("weather") or "").strip().removesuffix("天气")
        ...
        item["weather"] = weather_text
```
```python
# forecast_system.py:6083-6086（3 次重试逻辑之后直接强转）
        forecast_lines.append(
            f"{day.month}月{day.day}日，{str(item.get('weather') or '').removesuffix('天气')}，"
            f"最高气温{round(float(item.get('high_temp_c')))}℃，{wind_text}大气扩散条件{diffusion}，"
            f"预计空气质量为{display_air_quality_category(prediction['category'])}，{primary}。"
        )
```
- **实际业务用途及上下游关系**：`run_evening` 调用多模态大模型生成简报预览文字，内置最多 3 次自动验收纠错重试（L6043–6059），保障返回 JSON 的字段可直接排版。
- **问题分析与判断依据**：**【代码缺陷（防御错位）】** L5996–6043 写了 48 行详尽的验收规则，却漏检了两个最基础的结构前提：(1) `forecast_items` 里若混入非 `dict` 元素，L5997 `continue` 跳过后 L6084 会抛 `AttributeError`；(2) 若模型把 `high_temp_c` 返回成 `None` 或 `"31℃"`，L6085 `float(item.get('high_temp_c'))` 会在重试循环**之外**直接抛出 `TypeError`/`ValueError` 炸毁整个 `run_evening`，浪费了本来设计好的 3 次纠错机会。
- **建议修改方案及示例代码**：在 L5996 验收循环内补上 5 行前置校验，把非 `dict` 和非数值 `high_temp_c` 纳入 `errors`（顺便复用已有 `number()` 函数）：
```python
    for index, item in enumerate(forecast_items, start=1):
        if not isinstance(item, dict):
            errors.append(f"forecast第{index}项不是JSON对象")
            continue
        if number(item.get("high_temp_c")) is None:
            errors.append(f"forecast第{index}项缺少有效数值high_temp_c")
```
- **收益、风险与验证方式**：
  - 收益：把模型偶发格式抖动收口进已有的 3 次自动纠错机制，避免半路崩溃。
  - 风险：极低（只把原本必然崩溃的输入提前拦截并触发纠错重试）。
  - 验证：单测模拟第 1 次模型返回 `high_temp_c: "31℃"`、第 2 次返回 `31`，断言第 2 次重试通过且不抛异常。
- **优先级与置信度**：**优先级：中**｜**置信度：高**

---

#### B-07：归档整理器错用统计键名，且 `legacy_excel_values_equal` 宽泛捕获掩盖依赖缺失
- **源码位置**：`organize_daily_archives.py::organize_daily_charts`（L174–178）与 `legacy_excel_values_equal`（L48–82）
- **原始代码片段**：
```python
# organize_daily_archives.py:172-178
            for source in sorted(path for path in legacy.rglob("*") if path.is_file()):
                relative = source.relative_to(legacy)
                self.move_file(
                    source,
                    destination / relative,
                    stat_key="recap_downloads_moved",
                )
```
```python
# organize_daily_archives.py:48-82（节选）
def legacy_excel_values_equal(source: Path, target: Path) -> bool:
    if source.suffix.lower() != ".xls" or target.suffix.lower() != ".xls":
        return False
    try:
        import xlrd
        ...
    except Exception:
        return False
```
- **实际业务用途及上下游关系**：历史归档目录整理工具，负责把旧版 `每日图表归档/*/原始下载` 与 `briefing_outputs/*` 中的下载件迁移到统一 `下载数据/` 目录，并在 `--apply` 前先做只读冲突预检。
- **问题分析与判断依据**：**【代码缺陷 + 过度防御】**
  1. `organize_daily_charts` 迁移的是**每日图表**下载件，却复用了 `organize_recap_outputs`（L199）的统计键 `"recap_downloads_moved"`，导致整理报告中把图表文件误统计到“简报回顾下载件”名下；
  2. `legacy_excel_values_equal` 用 `except Exception: return False` 捕获所有异常——如果运行环境缺失 `xlrd`（`ImportError`）或磁盘读取失败（`OSError`），不会报错而是静默返回 `False`，上游 `remove_identical_duplicate` 就会把本可去重的相同 `.xls` 全部误报成“数据内容冲突”。
- **建议修改方案及示例代码**：
  1. 在 `ArchiveOrganizer.stats` 新增 `"chart_downloads_moved": 0` 并在 L177 使用；
  2. 将 `import xlrd` 移到模块顶部（或仅捕获 `(xlrd.XLRDError, OSError)`），让 `ImportError` 等环境缺陷显式暴露。
- **收益、风险与验证方式**：
  - 收益：归档报告统计口径准确；不再把缺包/读盘错误伪装成业务内容冲突。
  - 风险：极低（若测试断言 `stats` 字典键集合，需同步更新对应断言）。
  - 验证：在对应归档整理单测中分别断言 `chart_downloads_moved` 计数，以及文件损坏 vs 缺包时的异常行为。
- **优先级与置信度**：**优先级：中**｜**置信度：高**

---

### 第二部分：过度防御、虚假防御与异常处理失衡（`B-08` ~ `B-10`）

#### B-08：`briefing_launcher.py` 套娃式双重 `except Exception` 与执行封装重复
- **源码位置**：`briefing_launcher.py::_execute_suite_task`（L665–699）、`_collect_suite_task`（L702–724）与 `run_full_suite`（L782–803）
- **原始代码片段**：
```python
# briefing_launcher.py:702-724
def _collect_suite_task(
    label: str,
    runner: Callable[[], tuple[int, Path | None]],
    *,
    creates_graphs: bool,
) -> SuiteTaskResult:
    try:
        code, output_dir = runner()
    except Exception as exc:
        return SuiteTaskResult(
            label, 1, creates_graphs=creates_graphs,
            reason=f"{type(exc).__name__}: {exc}",
        )
    return SuiteTaskResult(
        label, code, output_dir, creates_graphs,
        "" if code == 0 else f"返回代码 {code}",
    )
```
```python
# briefing_launcher.py:791-803（下游对永不抛 Exception 的 _collect_suite_task 再次套娃捕获）
        for future in as_completed(future_to_task):
            label, creates_graphs = future_to_task[future]
            try:
                result = future.result()
            except Exception as exc:
                result = SuiteTaskResult(
                    label, 1, creates_graphs=creates_graphs,
                    reason=f"{type(exc).__name__}: {exc}",
                )
            result_by_label[label] = result
            _print_suite_task_status(result)
```
- **实际业务用途及上下游关系**：主菜单 `[4] 一键生成每日材料` 与 `[5] 一键生成周报材料` 的两阶段并发调度器，第一阶段通过 `ThreadPoolExecutor` 并发执行 3 个子任务，收集 `SuiteTaskResult`，失败项进入第二阶段排队重试。
- **问题分析与判断依据**：**【过度防御 / 重复代码】**
  1. `_collect_suite_task` 已经在工作线程内捕获所有 `Exception` 并一定返回 `SuiteTaskResult`，因此 `future.result()` 不可能再抛出 `Exception`（除非被外部 `cancel()`，此处也无取消逻辑），L793–801 属于典型的**上下游重复兜底**；
  2. `_execute_suite_task`（L665–699）与 `_collect_suite_task`（L702–724）复制了完全相同的 15 行 `try/except -> SuiteTaskResult` 构造逻辑，仅多了一段控制台打印，完全可以让 `_execute_suite_task` 直接调用 `_collect_suite_task` 后再打印结果；
  3. 同一函数内还存在未使用的死变量 `total = 4 if include_weekly else 3`（L739）。
- **建议修改方案及示例代码**：保留单点异常捕获在 `_collect_suite_task`，删除 L793–801 套娃捕获并让 `_execute_suite_task` 复用它：
```python
def _execute_suite_task(
    index: int, total: int, label: str,
    runner: Callable[[], tuple[int, Path | None]],
    *, creates_graphs: bool,
) -> SuiteTaskResult:
    print(f"\n[{index}/{total}] {label}")
    result = _collect_suite_task(label, runner, creates_graphs=creates_graphs)
    _print_suite_task_status(result, indent="      ")
    return result

# run_full_suite 内直接消费契约：
        for future in as_completed(future_to_task):
            label, _ = future_to_task[future]
            result = future.result()
            result_by_label[label] = result
            _print_suite_task_status(result)
```
- **收益、风险与验证方式**：
  - 收益：净删约 30 行重复与虚假防御代码，消除“究竟哪一层负责吞异常”的阅读困惑。
  - 风险：极低（注意若需保留 `√`/`×` 打印符号，可将状态打印留在 `_execute_suite_task` 内）。
  - 验证：运行 `tests/` 中与 `briefing_launcher` 相关的套件调度单测（含某子任务抛异常时进入第二阶段重试的用例）。
- **优先级与置信度**：**优先级：中**｜**置信度：高**

---

#### B-09：冗余异常元组、文件重复校验读取与错误日志丢失堆栈（Traceback）
- **源码位置**：`generate_weekly_charts.py::main`（L2575）、`generate_weekly_charts.py::_reuse_previous_file`（L200–215）、`forecast_system.py::main`（L6826–6832）
- **原始代码片段**：
```python
# generate_weekly_charts.py:2575（WeeklyChartError / DailyChartError 均为 Exception 子类）
    except (WeeklyChartError, DailyChartError, Exception) as error:
```
```python
# generate_weekly_charts.py:200-206（同一候选文件连读两遍磁盘字节）
    for previous_run in previous_runs:
        candidate = previous_run / "原始数据" / filename
        if not _valid_cached_download(candidate):
            continue
        if not accepted(candidate):  # accepted() 第 1 行又调了 _valid_cached_download(candidate)
```
```python
# forecast_system.py:6826-6832（只记录一行消息，完全丢弃 traceback）
    except Exception as exc:
        PRIVATE_DIR.mkdir(parents=True, exist_ok=True)
        (PRIVATE_DIR / "last_forecast_error.txt").write_text(
            f"{type(exc).__name__}: {exc}\n", encoding="utf-8"
        )
        print(f"预测失败：{exc}", file=sys.stderr)
        return 1
```
- **实际业务用途及上下游关系**：三处均为 CLI 入口或缓存复用的基础错误处理路径。对照 `generate_briefing.py:1290–1299` 与 `generate_daily_charts.py:3646–3661`，那两个入口都将预期业务异常与未知异常分开处理，并写入完整 `traceback.format_exc()`。
- **问题分析与判断依据**：**【过度防御 / 异常处理失衡】**
  1. `except (WeeklyChartError, DailyChartError, Exception)` 暴露出“先按预期异常写，后来为了省事直接追加 `Exception`”的补丁痕迹——语法上等价于 `except Exception`，并让阅读者误以为三类异常有不同语义；
  2. `_reuse_previous_file` L202 与 L204 对同一文件连续两次调用 `_valid_cached_download()`，每次都 `path.read_bytes()` 整文件读入内存；
  3. `forecast_system.py` 是全项目最复杂的 6,836 行核心模块，却在顶层 `except Exception` 中**只写一行 `TypeError: ...` 而不写 traceback**！一旦运行期出现真正的编程 Bug（如 `KeyError`/`AttributeError`），`last_forecast_error.txt` 完全看不出是 6,836 行里哪一行报错，极大增加排障成本。
- **建议修改方案及示例代码**：
  1. `generate_weekly_charts.py:2575` 改为 `except (WeeklyChartError, DailyChartError) as error:`（打印友好提示）加独立 `except Exception as error:`（同时写入 `traceback.format_exc()` 到 `生成失败.txt`）；
  2. `_reuse_previous_file` 在检查完 `_valid_cached_download(candidate)` 后，直接只运行 `semantic_validator`；
  3. `forecast_system.py:6826` 区分 `except ForecastError`（写简明错误）与 `except Exception`（写入 `traceback.format_exc()`）。
- **收益、风险与验证方式**：
  - 收益：意外 Bug 排障从“大海捞针”变成直接定位到行号；消除无意义的异常元组与重复磁盘读取。
  - 风险：极低（返回码仍保持原约定 `3` / `1`）。
  - 验证：单测模拟 `forecast_system.main` 触发 `KeyError`，断言 `last_forecast_error.txt` 包含 `Traceback` 与具体函数名。
- **优先级与置信度**：**优先级：中**｜**置信度：高**

---

#### B-10：多层 `except Exception` 掩盖状态校验与 Playwright 交互中的无区分吞错
- **源码位置**：`generate_weekly_charts.py::weekly_preparation_status`（L2283–2348，8 层嵌套 + 4 处 `except Exception`）、`generate_daily_charts.py` Playwright 交互区（L1308–1922 共 14 处 `except Exception`）
- **原始代码片段**：
```python
# generate_weekly_charts.py:2322-2347（用嵌套 try/except Exception 充当文件存在检查）
    city_snapshot = city_effective_snapshot
    try:
        read_city_daily_effective_run_snapshot(
            city_effective_snapshot,
            reviewed_period=city_periods[0],
            raw_period=city_periods[1],
        )
        city_snapshot_valid = True
    except Exception:
        city_snapshot = city_source_snapshot
        try:
            read_city_daily_run_snapshot(
                city_source_snapshot,
                reviewed_period=city_periods[0],
                raw_period=city_periods[1],
            )
            city_snapshot_valid = True
        except Exception:
            city_snapshot_valid = False
```
```python
# generate_daily_charts.py:1710-1713（同模式在 L1328/1336/1460/1743 反复出现）
    try:
        search.first.click(timeout=5_000)
    except Exception:
        search.first.click(force=True)
```
- **实际业务用途及上下游关系**：
  - `weekly_preparation_status` 在周图 `--download-only` 后校验本地材料完备性并输出 `[√]/[×]` 清单；
  - `generate_daily_charts.py` 的 `_click_first_text`、`_click_comparison_report_tab`、`_wait_for_report_idle`、`_query_and_export` 负责操作老旧内网 ASP.NET iframe 报表页。
- **问题分析与判断依据**：**【过度防御与合理取舍混杂（需精确区分）】**
  - **应清理的部分**：
    1. `weekly_preparation_status` L2323–2347 不先判 `is_file()`，直接把 `FileNotFoundError`、JSON 解析错、`WeeklyChartError` 和代码 Bug 统统丢进三层嵌套 `except Exception`，把正常分支逻辑写成了异常控制流；
    2. `generate_daily_charts.py` 中 5 处 `try: click(timeout=...) except Exception: click(force=True)` 完全相同，应当收窄为 `PlaywrightError` 并提成一个 5 行辅助 `_click_with_force_fallback(locator, timeout=4_000)`；
    3. （同类旁证：`noise_briefing/noise_download.py` 中 8 个 UI 函数重复粘贴同一套 6 行 `try/except Exception -> save_diagnostics -> re-raise DownloadError` 样板；`source_noise_download.py:361` 读台账 JSON 时用 `except Exception: existing = []`，JSON 损坏时会静默清空历史台账。）
  - **应保留的部分**：`_visible_locator`（L1308）、`_wait_for_report_idle`（L1578）在跨 iframe 轮询时可能遭遇 DOM 节点瞬时卸载，以及 L1921 失败诊断截图的尽力而为保护，属于 Playwright 真实世界必要容错（只需把 `Exception` 收窄为 `PlaywrightError` / `OSError`）。
- **建议修改方案及示例代码**：
```python
# generate_weekly_charts.py：用显式顺序遍历替代嵌套 try/except
def _resolve_valid_city_snapshot(raw_dir: Path, city_periods) -> tuple[bool, Path]:
    candidates = (
        (raw_dir / "本年城市日值有效值台账快照.json", read_city_daily_effective_run_snapshot),
        (raw_dir / "本年城市日值来源层台账快照.json", read_city_daily_run_snapshot),
    )
    for snapshot_path, reader in candidates:
        if not snapshot_path.is_file():
            continue
        try:
            reader(snapshot_path, reviewed_period=city_periods[0], raw_period=city_periods[1])
            return True, snapshot_path
        except (OSError, ValueError, WeeklyChartError):
            continue
    return False, candidates[0][0]
```
- **收益、风险与验证方式**：
  - 收益：把 `weekly_preparation_status` 嵌套深度从 8 层降至 3–4 层；区分“文件不存在/格式无效”与真正的代码 Bug。
  - 风险：极低（保持原有降级顺序与返回三元组不变）。
  - 验证：运行 `tests/` 中周图离线材料检查相关单测，验证有效快照/损坏快照/无快照三种场景输出一致。
- **优先级与置信度**：**优先级：中**｜**置信度：高**

---

### 第三部分：跨模块重复、规则分叉与隐式耦合（`B-11` ~ `B-15`）

#### B-11：`codex-primary-runtime` 本机缓存路径在 6 个生产文件硬编码复制 7 次
- **源码位置**：
  - Node.js 查找（6 处完全一致）：`city_daily_ledger.py:352–364`（`import_excel_manual_overrides`）、`city_daily_ledger.py:448–460`（`export_excel_view`）、`station_daily_ledger.py:189–203`（`_node_executable`）、`station_hourly_ledger.py:79–93`（`_bundled_node`）、`generate_daily_charts.py:2430–2446`（`node_executable`）、`noise_briefing/noise_menu.py:149–165`（`node_executable`）
  - PowerShell 7 查找（1 处同源路径）：`generate_weekly_charts.py:116–125`（`wps_export_powershell_executable`）
- **原始代码片段**：
```python
# station_hourly_ledger.py:79-93（其余 5 处近乎逐字复制）
def _bundled_node() -> str:
    bundled = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    node = str(bundled) if bundled.is_file() else shutil.which("node")
    if not node:
        raise StationHourlyLedgerError("没有找到Node.js，无法读写四站小时人工Excel台账。")
    return node
```
- **实际业务用途及上下游关系**：用于在 Windows 工作机上定位 `node.exe`（驱动 `.mjs` 读写年度 Excel 台账和模板）与 `pwsh.exe`（驱动 WPS 导出周日历图）。
- **问题分析与判断依据**：**【重复代码 + 环境耦合】**
  1. 同一段 13 行路径探针被复制 6 份，且连函数名都不统一（`node_executable` / `_node_executable` / `_bundled_node` / 内联变量 `bundled_node`）；
  2. 把开发机特定目录 `~/.cache/codex-runtimes/codex-primary-runtime/...` 散落在 6 个核心生产文件里，一旦换机器、打包迁移或升级 Codex 运行时目录结构，需要同时改 7 处（外加 2 处测试 `tests/test_daily_local_reuse.py:472, 1632`）；
  3. 优先级也值得反思：当前先查 `~/.cache/codex-runtimes/...` 再查 `shutil.which("node")`，并未提供环境变量覆盖（如 `JDZ_NODE`）。
- **建议修改方案及示例代码**：在轻量公共模块（如 `runtime_tools.py` 或合并入极小的 `data_paths.py` 旁）只保留 1 个极简定位函数，各调用方只负责在 `None` 时抛出自己的业务异常：
```python
# runtime_tools.py（约 20 行）
def find_node_executable() -> str | None:
    env_node = os.environ.get("JDZ_NODE")
    if env_node and Path(env_node).is_file():
        return env_node
    bundled = (
        Path.home() / ".cache" / "codex-runtimes" / "codex-primary-runtime"
        / "dependencies" / "node" / "bin" / "node.exe"
    )
    if bundled.is_file():
        return str(bundled)
    return shutil.which("node")
```
- **收益、风险与验证方式**：
  - 收益：6 处缩成 1 处（净删 ~75 行重复代码），部署到其他电脑时可通过 `JDZ_NODE` 或系统 `PATH` 一键切换。
  - 风险：极低（需注意 `tests/test_daily_local_reuse.py` 若 monkeypatch 了局部函数名，需同步更新 patch 目标）。
  - 验证：单测验证 `JDZ_NODE` 优先 -> bundled 回退 -> `shutil.which("node")` -> 缺失抛对应领域异常。
- **优先级与置信度**：**优先级：高（低风险高整洁收益）**｜**置信度：高**

---

#### B-12：“每月 10 日审核切换”核心业务规则已抽出公共模块，却被两个主模块导入后绕过重写
- **源码位置**：`pollutant_source_policy.py::split_reviewed_and_raw_periods`（L12–36），对照 `generate_briefing.py`（L29 未使用导入 + L817–843 `current_year_source_periods`）与 `generate_daily_charts.py`（L44 未使用导入 + L177–200 `current_year_daily_periods`）
- **原始代码片段**：
```python
# pollutant_source_policy.py:12-30（缺少 policy_date 参数）
def split_reviewed_and_raw_periods(
    start_date: date,
    cutoff: date,
) -> tuple[Period | None, Period]:
    ...
    month_start = cutoff.replace(day=1)
    if cutoff.day <= PREVIOUS_MONTH_RAW_THROUGH_DAY:
        raw_boundary = (month_start - timedelta(days=1)).replace(day=1)
    else:
        raw_boundary = month_start
```
```python
# generate_briefing.py:29（导入了却从未调用！）+ L817-838（本地重写一份）
from pollutant_source_policy import split_reviewed_and_raw_periods
...
def current_year_source_periods(
    end_date: date, *, policy_date: date | None = None,
) -> tuple[tuple[date, date] | None, tuple[date, date]]:
    start_date = date(end_date.year, 1, 1)
    decision_date = policy_date or end_date
    month_start = end_date.replace(day=1)
    if (
        decision_date.year == end_date.year
        and decision_date.month == end_date.month
        and decision_date.day > 9
    ):
        raw_start = month_start
    else:
        raw_start = (month_start - timedelta(days=1)).replace(day=1)
```
- **实际业务用途及上下游关系**：“本月用原始，每月 1—9 日上月也用原始，10 日起上月及更早改用审核”是整个空气质量项目的**第一核心业务口径**，同时支配简报、每日五图、每周七图三个主流程。
- **问题分析与判断依据**：**【设计问题（规则三处分叉）】**
  1. 跨仓检索实证：`pollutant_source_policy.split_reviewed_and_raw_periods` 被 `generate_briefing.py:29` 和 `generate_daily_charts.py:44` 同时 `import`，但**两处都从未调用**！
  2. **根因非常清晰**：简报和每日五图在 4 月 10 日（汇报日 `policy_date`）计算 4 月 9 日（统计日 `target_date`/`end_date`）数据时，需按 `policy_date`（10 日）而不是 `cutoff`（9 日）决定是否切审核；因为 `pollutant_source_policy.py` 没有接受可选的 `policy_date` 参数，两个调用方只好各写了一遍几乎完全相同的代码——而且 `generate_briefing.py:833` 甚至硬编码了魔法数字 `9` 而非 `PREVIOUS_MONTH_RAW_THROUGH_DAY`，`generate_daily_charts.py:177` 返回 `(reviewed_end, raw_start)` 而 `generate_briefing.py:817` 返回 `((start, reviewed_end), (raw_start, end))`，口径维护风险极高。
- **建议修改方案及示例代码**：给 `pollutant_source_policy.split_reviewed_and_raw_periods` 增加可选关键字参数 `policy_date: date | None = None`，然后让简报、每日图、周图**全部真正复用同一个唯一真相源**：
```python
def split_reviewed_and_raw_periods(
    start_date: date,
    cutoff: date,
    *,
    policy_date: date | None = None,
) -> tuple[Period | None, Period]:
    if cutoff < start_date:
        raise ValueError("统计截止日不能早于统计起始日。")
    decision_date = policy_date or cutoff
    month_start = cutoff.replace(day=1)
    if (
        decision_date.year == cutoff.year
        and decision_date.month == cutoff.month
        and decision_date.day > PREVIOUS_MONTH_RAW_THROUGH_DAY
    ):
        raw_boundary = month_start
    else:
        raw_boundary = (month_start - timedelta(days=1)).replace(day=1)
    raw_start = max(start_date, raw_boundary)
    reviewed_end = raw_start - timedelta(days=1)
    reviewed = (start_date, reviewed_end) if reviewed_end >= start_date else None
    return reviewed, (raw_start, cutoff)
```
- **收益、风险与验证方式**：
  - 收益：全项目第一核心统计口径真正收口到 36 行的唯一真相源，彻底消除 3 处漂移风险与 2 个死导入。
  - 风险：需特别核对跨月边界（例如 4 月 1 日生成 3 月 31 日数据时 `decision_date.month != cutoff.month`，与原 `else` 分支完全一致，且当 `policy_date is None` 时与原 `generate_weekly_charts.py` 行为 100% 等价）。
  - 验证：用覆盖 1 月 1 日、3 月 31 日（次日 4 月 1 日）、4 月 9 日（次日 4 月 10 日）、4 月 10 日（次日 4 月 11 日）的边界单测交叉验证三模块输出一致。
- **优先级与置信度**：**优先级：高**｜**置信度：高**

---

#### B-13：`generate_weekly_charts.py` 跨模块依赖私有函数、重复基础工具且快照读取复制 95%
- **源码位置**：`generate_weekly_charts.py` L50–51（私有导入）、L273–277（`previous_year`）、L484–487（`rank_eq`）、L717（未使用参数 `cutoff`）、L1626–1688（两个快照读取函数）
- **原始代码片段**：
```python
# generate_weekly_charts.py:44-59
from generate_daily_charts import (
    ...
    _column_index,
    _find_header_row,
    ...
)
```
```python
# generate_weekly_charts.py:1626-1688（两个 30 行函数仅差 2 个字面量）
def read_city_daily_run_snapshot(path, *, reviewed_period, raw_period):
    ...
    if (payload.get("data_type") != "weekly_city_daily_raw_reviewed_source_layers"
        ... or payload.get("effective_or_manual_values_applied") is not False):
        raise WeeklyChartError("本年城市日值来源层台账快照与本次周图口径不匹配。")
    ...

def read_city_daily_effective_run_snapshot(path, *, reviewed_period, raw_period):
    ...
    if (payload.get("data_type") != "weekly_city_daily_effective"
        ... or payload.get("effective_or_manual_values_applied") is not True):
        raise WeeklyChartError("本年城市日值有效值台账快照与本次周图口径不匹配。")
    ...
```
- **实际业务用途及上下游关系**：`generate_weekly_charts.py` 解析平台 Excel 导出并生成每周 7 图，强依赖 `generate_daily_charts.py`（3,670 行）和 `generate_briefing.py`（1,308 行）里的多个基础解析函数。
- **问题分析与判断依据**：**【设计问题（跨模块私有耦合 + 重复实现）】**
  1. `generate_weekly_charts.py` 直接 `import` 了 `generate_daily_charts.py` 的两个下划线私有函数 `_column_index`、`_find_header_row`（而 `station_hourly_ledger.py:211–253` 与 `daily_official_validators.py` 又各自复制了第 3、第 4 套几乎相同的 `_read_xls_matrix` / `_find_header` / `_column`）；
  2. `generate_weekly_charts.py` 第 36 行已经 `from generate_briefing import ...`，却在第 484 行重新写了完全一样的 `rank_eq`；第 273 行重写了与 `generate_daily_charts.py:169` 完全一样的 `previous_year`；
  3. `read_city_daily_run_snapshot` 与 `read_city_daily_effective_run_snapshot` 连续 62 行代码 95% 逐字重复；
  4. `city_week_payload(daily, week_start, cutoff)`（L714）接收了从未使用的参数 `cutoff`，且第 1007 行的常量 `JDZ_NOISE_SITES` 被定义在引用它的函数 `parse_noise_query_rows`（L987）下方，违背自顶向下的阅读习惯。
- **建议修改方案及示例代码**：
  1. 把轻量通用的 XLS 表格读取与日期/排名小工具（`read_xls_matrix`、`find_header_row`、`find_column_index`、`previous_year_date`、`rank_eq`）公开命名或放入极简共享工具模块（无需大重构，先去下划线+消重即可）；
  2. 将两个 30 行快照读取函数合并为一个内部 `_read_city_daily_snapshot(..., expected_data_type, expected_effective)`，外部两个函数保留 3 行薄转发维持调用兼容；
  3. 将 `JDZ_NOISE_SITES` 挪至文件顶部常量区。
- **收益、风险与验证方式**：
  - 收益：消除全项目唯一的跨模块私有函数导入，避免修改 `generate_daily_charts.py` 内部实现时悄悄打断周图。
  - 风险：低（保留对外函数签名兼容测试）。
  - 验证：运行周图与每日图单元测试，AST 扫描确认跨模块私有导入清零。
- **优先级与置信度**：**优先级：中**｜**置信度：高**

---

#### B-14：原子写 JSON 5 处重复，且“城市日值台账更新 + 10 日审核切换”在两主流程大段复制
- **源码位置**：
  - 原子写 JSON（5 处）：`city_daily_ledger.py:51–59`、`county_daily_ledger.py:61–66`、`station_daily_ledger.py:40–47`、`official_report_cache.py:57–64`、`station_hourly_ledger.py:60–67`
  - 城市日值台账同步流程（2 处 ~140 行高度相似）：`generate_briefing.py:1058–1196` vs `generate_daily_charts.py:3106–3254`
- **原始代码片段**：
```python
# station_hourly_ledger.py:60-67（在 5 个台账/缓存模块中完全一致）
def save_hourly_ledger(path: Path, ledger: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)
```
- **实际业务用途及上下游关系**：
  - 5 个持久化台账/缓存文件均需防中途写坏 JSON；
  - `generate_briefing.py::run()` 与 `generate_daily_charts.py::build_live_payload()` 每天都会独立执行一套几乎一模一样的“下载当日城市原始值 → 合并入 `CITY_DAILY_LEDGER_PATH` → 判断 `monthly_review_refresh_required` → 若需切换则下载上月审核段并校验完整 → `record_completed_monthly_review` → `save_ledger` → 缺日检查 → `materialize` → 写台账审计 JSON”流程。
- **问题分析与判断依据**：**【设计问题（核心业务编排重复 + 细微行为漂移）】**
  1. 原子写 JSON 重复 5 遍问题不大（每处仅 7 行），但已经出现了细微差异（`forecast_system.py::write_json` 反而不原子；`city_daily_ledger.py` 等没在 `finally` 里清理残留 `.tmp`，对比 `login_portal.py:591` 用了 `try/finally: temporary.unlink(missing_ok=True)`）；
  2. **真正高风险的重复是两套 ~140 行的城市台账同步编排**：仔细对照可见两者已经开始出现语义漂移——例如 `generate_daily_charts.py:3121` 校验 `target_daily_is_complete` 后才写入台账，而 `generate_briefing.py:1070–1080` 未做此校验就直接合并；`generate_daily_charts.py:3244` 硬编码 `"reviewed_switch_day": 10`，且两处分别维护 `所有地市日数据更新台账记录.json` 的不同 schema。修改一次台账业务规则必须记住同时改两个 1,300+ / 3,600+ 行的大文件。
- **建议修改方案及示例代码**：
  1. 在 `city_daily_ledger.py` 侧提供一个高内聚的协调函数（如 `sync_city_daily_ledger(...)`），把“当日入账 + 10 日月度审核切换 + 缺日校验 + 物化”收口为一处，下载动作通过回调注入，简报与每日图各自只需写 ~15 行组装调用；
  2. 原子写 JSON 可抽一个 10 行 `write_json_atomically(path, payload)`（带 `try/finally` 清理 `.tmp`），不强行封装复杂存储类。
- **收益、风险与验证方式**：
  - 收益：消除简报与每日图约 130 行最容易产生数据口径分叉的核心重复代码；以后调整 10 日审核切换规则只需改一处。
  - 风险：中（注意简报侧通过 `city_records_to_ledger_daily` 保留既有 `o3` 字段不丢弃，抽取时须明确保留该逻辑）。
  - 验证：复用 `tests/test_daily_local_reuse.py` 与简报台账测试，覆盖 9 日/10 日切换与 O3 保留用例。
- **优先级与置信度**：**优先级：高（第二阶段优先）**｜**置信度：高**

---

#### B-15：`forecast_system.py` 内部分叉风向解析、3 处重复 LLM 请求，以及全仓散落的过期菜单编号
- **源码位置**：
  - 风向角分叉：`forecast_system.py::direction_degrees`（L1553–1561）vs `wind_direction_degrees`（L2564–2570）
  - 重复百炼 LLM HTTP 请求：`forecast_system.py::call_advice_llm`（L4058–4080）、`generate_briefing_preview_with_llm`（L5945–5986，另 L6052 暴露 `_attempt`/`_correction` 尾递归重试）、`generate_historical_control_advice_with_llm`（L6216–6233）
  - 过期菜单编号提示：`briefing_launcher.py:413/450/451/489/516`、`generate_briefing.py:73/78`（写“功能3”）vs `L311/446`（写“功能6”）、`generate_weekly_charts.py:393`（写“功能3”）与 `L1166`（写“function 10”）
- **原始代码片段**：
```python
# forecast_system.py:1553-1561（8 方位，丢弃“偏”，无法识别时静默返回 0.0=正北！）
def direction_degrees(text: str) -> float:
    normalized = text.replace("偏", "")
    for key, degrees in (
        ("东北", 45), ("东南", 135), ("西南", 225), ("西北", 315),
        ("北", 0), ("东", 90), ("南", 180), ("西", 270),
    ):
        if key in normalized:
            return float(degrees)
    return 0.0
```
```python
# forecast_system.py:2564-2570（同文件下方：16 方位精确表，支持英文罗盘，无法识别返回 None）
def wind_direction_degrees(value: str | None) -> float | None:
    text = str(value or "").strip().removesuffix("风")
    if text in WIND_DIRECTION_DEGREES:
        return WIND_DIRECTION_DEGREES[text]
    chinese = accuweather_cardinal_to_chinese(text)
    return WIND_DIRECTION_DEGREES.get(chinese)
```
```python
# generate_briefing.py:72-74（原始 \uXXXX 转义且指向旧菜单“功能3”，同文件 L311 又写“功能6”）
        raise BriefingError(
            "\u767b\u5f55\u4f1a\u8bdd\u5df2\u5931\u6548\u3002\u8bf7\u5148\u5728\u4e3b\u83dc\u5355\u9009\u62e9\u529f\u80fd3\u91cd\u65b0\u767b\u5f55\u3002"
        )
```
- **实际业务用途及上下游关系**：
  - `direction_degrees` 被 `build_feature`（L1575）和 `apply_open_meteo_prediction_weather`（L4814/4818）调用，`wind_direction_degrees` 被 `hourly_wind_calibration`（L2772）调用；
  - 3 个百炼聊天补全函数分别在预报预览、历史管控建议与旧版管控建议中发起 `requests.post(f"{base_url}/chat/completions", ...)`；
  - 错误提示文案直接面向非开发业务人员，指导遇到会话失效或缺少前置文件时该在 `START_BRIEFING.bat` 点哪个菜单项。
- **问题分析与判断依据**：**【设计问题 + 阅读障碍】**
  1. 同一个文件里维护两套风向角函数：特征工程把 `"东北偏北"`（22.5°）删掉 `"偏"` 粗糙折叠成 `45°`，把无法识别的风向静默当成正北 `0.0°`（`sin=0, cos=1`）；完全应以更准确的 16 方位 `wind_direction_degrees` 统一（仅在特征工程侧对 `None` 显式决定默认角度）；
  2. 3 处百炼 LLM 调用重复拼装 `headers`、`requests.post(..., allow_redirects=False)`、密钥脱敏 `<redacted>` 和 `choices[0].message.content` 解包；而且 `generate_briefing_preview_with_llm` 把 `_attempt: int = 1, _correction: str = ""` 暴露在公开函数签名里做递归重试，比普通的 `for attempt in range(1, 4):` 晦涩得多；另外 `call_advice_llm` L4084 用 `for number, chinese in ...` 遮蔽了同模块顶层函数 `number`；
  3. 底层业务模块（`generate_briefing.py`、`generate_daily_charts.py`、`generate_weekly_charts.py`、`forecast_system.py`）硬编码了上层菜单编号（`功能3`/`功能6`/`功能7`/`功能10`/`功能11`），一旦主菜单改版，底层提示立刻全部过时，甚至同一个文件里前后矛盾（`generate_briefing.py` L73 说功能 3、L311 说功能 6），且 L72–83 混用 `\uXXXX` 转义极难阅读。
- **建议修改方案及示例代码**：
  1. 底层错误提示**不要写菜单数字**，统一改成稳定的功能名称（如“请先在主菜单进入‘登录数据平台’完成登录”），并将 `generate_briefing.py:72–83` 还原为中文明文；
  2. `forecast_system.py` 内抽一个 20 行 `_call_bailian_chat(api_csv, model, messages, *, temperature, max_tokens, timeout)`（同时保持 `allow_redirects=False` 与 `api_key` 脱敏），并把 `generate_briefing_preview_with_llm` 的 `_attempt`/`_correction` 递归改为显式 `for attempt in range(1, 4):` 循环；
  3. 让 `direction_degrees` 委托给 `wind_direction_degrees`（保留模型特征兼容性，确认是否影响既有模型特征值后再切换 16 方位细节）。
- **收益、风险与验证方式**：
  - 收益：业务人员不再被错误菜单编号带偏；LLM 调用安全边界（脱敏、禁重定向）集中于一处；重试流程变直白。
  - 风险：`direction_degrees` 从 8 方位改 16 方位可能微量影响预测特征（建议仅在下次重训模型时切换，当下先统一解析表并加注释说明）。
  - 验证：对 `_call_bailian_chat` 和 3 次循环重试补 mock 单测；全文检索 `功能\d+` 确认底层模块不再硬编码旧编号。
- **优先级与置信度**：**优先级：中（菜单提示与循环重试优先；风向特征切换待重训期）**｜**置信度：高**

---

### 第四部分：巨型函数、参数膨胀与阅读认知负担（`B-16` ~ `B-18`）

#### B-16：`generate_weekly_charts.py::download_payload` 达 537 行且 5 次交错在线/离线分支，外加无意义包装
- **源码位置**：`generate_weekly_charts.py::download_payload`（L1712–2248，537 行、7 个嵌套闭包），以及全局可变状态 `QUIET_OUTPUT`（L97、L2462–2464）
- **原始代码片段**：
```python
# generate_weekly_charts.py:1738-1745 & L1800-1803（同类冗余写法出现 5 次：L1801/1813/1897/1967/2035）
    def require_manual_file(path: Path | None, filename: str) -> Path:
        if path is not None:
            return path
        raise WeeklyChartError(
            "手动补数目录缺少文件："
            + filename
            + "。请查看“原始数据\\手动补数说明.txt”。"
        )
    ...
                reviewed_path = _reuse_previous_file(run_dir, reviewed_name)
                if reviewed_path is None:
                    require_manual_file(reviewed_path, reviewed_name)
                current_paths.append(reviewed_path)
```
- **实际业务用途及上下游关系**：每周七图核心数据准备函数，依次处理 5 项数据（本年城市日均、上年同月城市日均、四站上周日均、全省区县累计同比、噪声三段日均），支持在线台账/缓存复用和 `--existing-run-dir` 纯离线恢复两种模式。
- **问题分析与判断依据**：**【阅读障碍 + 设计问题】**
  1. **537 行全靠脑内记忆追踪局部变量**：函数内嵌套了 7 个局部闭包（`require_manual_file`、`valid_city_week_cache`、`valid_station_week_cache`、`download_missing_city_range`、`validate_prior_city_month`、`download_prior_city_month`、`download_missing_station_range`/`perform_download`、`validate_county_comparison_export`、`download_county_comparison`），且 5 项数据每一项都夹杂着 `if existing_only: ... else: ...` 分支。读者想看清“周图到底要哪 5 份数据”，必须上下翻滚 500 多行、穿透 10 多个嵌套函数；
  2. `require_manual_file` 本身已经写了 `if path is not None: return path` 并返回 `Path`，但全部 5 处调用方都画蛇添足写成 `if p is None: require_manual_file(p, name)` 并丢弃返回值（直接写成 `reviewed_path = require_manual_file(_reuse_previous_file(...), reviewed_name)` 即可省掉 5 个 `if`）；
  3. 结尾 L2176–2187 构造并打印 `noise_missing_records` 的 12 行逻辑与 `build_sample()` L1320–1331 完全重复；
  4. 文件顶部用模块级可变全局变量 `QUIET_OUTPUT = False`（L97）并在 `main()` 里 `global QUIET_OUTPUT` 改写，虽然无并发冲突，但不利于测试隔离。
- **建议修改方案及示例代码**：无需引入复杂类层次，只需按业务天然的 5 份数据拆成 5 个清晰直白的辅助函数（`_prepare_weekly_city_daily`、`_prepare_prior_city_month`、`_prepare_weekly_station_daily`、`_prepare_county_comparison`、`_prepare_weekly_noise`），让 `download_payload` 变成一份 60 行左右、一眼看清 5 步业务清单的主干流程：
```python
def download_payload(...) -> dict[str, Any]:
    window = _weekly_date_window(report_date)
    current_daily, national_stations, city_reuse = _prepare_weekly_city_daily(...)
    prior_path, prior_cache = _prepare_prior_city_month(...)
    station_records, station_reuse = _prepare_weekly_station_daily(...)
    county_path, county_cache = _prepare_county_comparison(...)
    noise_paths, noise_archive = _prepare_weekly_noise(...)
    return _assemble_weekly_payload(...)
```
- **收益、风险与验证方式**：
  - 收益：阅读周图数据来源从“翻 537 行嵌套闭包”降为“1 屏读懂 5 步主流程”；每项数据准备可独立编写单元测试。
  - 风险：中低（纯内部结构整理，对外 payload 字典结构保持 100% 不变）。
  - 验证：对比重构前后 `--sample` 与离线 `--existing-run-dir` 生成的 `每周图表数据台账.json` 字段与值完全一致。
- **优先级与置信度**：**优先级：中（高阅读收益）**｜**置信度：高**

---

#### B-17：`generate_daily_charts.py` 参数膨胀（16–18 参数）与 432 行 `build_live_payload` 中的无效重复计算
- **源码位置**：`generate_daily_charts.py::download_text_report`（L1813，18 参）、`_query_and_export`（L1608，12 参）、`build_payload_from_prepared_daily_data`（L2831，16 参）、`build_live_payload`（L2991–3422，432 行，重点 L3322–3371）；以及 `daily_ledger_only.py::load_ledger_only_materials`（17 参）
- **原始代码片段**：
```python
# generate_daily_charts.py:3322-3371（L3322 刚建完 hourly，40 行后直接覆盖丢弃！）
        hourly_path, hourly, local_data_reuse["four_station_hourly"] = (
            acquire_four_station_hourly_window(
                ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
                ...
            )
        )
    ...
    try:
        hourly_manual_import = import_excel_manual_quality_actions(...)
        hourly_manual_workbook = export_station_hourly_manual_workbook(...)
        hourly = build_hourly_payload_from_ledger(
            load_hourly_ledger(FOUR_STATION_HOURLY_LEDGER_PATH),
            stations=station_names,
            start_date=target_date,
            end_date=hourly_end,
        )
```
- **实际业务用途及上下游关系**：`download_text_report` 是每日五图、每周七图、预测模块共用的 Playwright 报表导出入口；`build_live_payload` 与 `build_ledger_only_payload` 共享 `build_payload_from_prepared_daily_data` 组装最终 `出图数据.json`。
- **问题分析与判断依据**：**【设计问题 + 阅读障碍】**
  1. **参数列表过长导致调用点长达 15–20 行**：`download_text_report` 的 18 个参数实际上可以自然归并为 3 组稳定概念（浏览器会话、报表导航路由、查询区间与站点过滤），但全部平铺在顶层后，调用方（如 L3292–3310、L3333–3349、周图 L1985–1999/L2057–2071）每次都要填写十几行关键字参数，还出现了互斥布尔开关 `select_hourly: bool` + `select_daily: bool`（不得不在 L1834 额外校验不能同时为 `True`，直接用一个 `query_granularity: Literal["default", "hourly", "daily"]` 就从类型层面消除了非法组合）；
  2. **无效重复构建**：在 `build_live_payload` 中，L3322 `acquire_four_station_hourly_window` 刚刚全量扫描归档、导入并构建出完整的 `hourly` 载荷，紧接着 L3356–3371 又导入一次人工 Excel 动作、重读一次整份小时台账 JSON，重新算一遍 `hourly` 直接把 L3322 的 `hourly` 覆盖丢弃！
  3. **循环计时器口径不一致**：同文件里 `_wait_for_report_idle`（L1563）和 `_query_and_export`（L1745）正确使用单调时钟 `time_module.monotonic()`，而 `_click_first_text`（L1314）、`_find_report_scope`（L1354）、`_click_comparison_report_tab`（L1401）、`_select_hourly_tab`（L1497）、`_select_daily_tab`（L1518）仍用受系统校时影响的 `datetime.now().timestamp()`。
- **建议修改方案及示例代码**：
  - **克制原则**：不要为 5–6 个参数的函数建数据类；仅对 **≥10 参数且字段成组传递** 的核心边界引入轻量 `@dataclass(frozen=True)`：
```python
@dataclass(frozen=True)
class PreparedDailyInputs:
    target_date: date
    decision_date: date
    reviewed_end: date | None
    raw_start: date
    daily: dict[str, dict[date, dict[str, float | None]]]
    hourly: dict[str, object]
    prior_year_dust_path: Path
    prior_month_dust_path: Path
    station_hourly_qc: dict[str, object]
    excel_manual_import: dict[str, object]
    source_files: dict[str, object]
    local_data_reuse: dict[str, object]
    data_mode: str
```
  - 并将 `select_hourly`/`select_daily` 两个互斥布尔简化为 `tab_mode: Literal["default", "hourly", "daily"] = "default"`；将 5 处超时循环统一改为 `time_module.monotonic()`。
- **收益、风险与验证方式**：
  - 收益：大幅降低长函数阅读跳转与漏传参数风险（例如 B-03 的 `reviewed_start` 误传正是在 16 个平铺参数的尾部发生的！）。
  - 风险：中（`download_text_report` 被 3 个模块及多个测试调用，改动签名需同步更新或保留过渡包装）。
  - 验证：全量运行 `tests/test_daily_charts.py`、`tests/test_daily_local_reuse.py` 与周图/预测相关 mock 测试。
- **优先级与置信度**：**优先级：中（远期结构改善，按需推进）**｜**置信度：高**

---

#### B-18：`forecast_system.py`（6,836 行单文件巨石）中 `run_evening` 与 `run_daily_release` 编排大段重复及局部风格噪音
- **源码位置**：`forecast_system.py` 整体结构（6,836 行、195 函数、7 大子系统），重点 `run_evening`（L5234–5595，362 行）vs `run_daily_release`（L6367–6582，216 行）、`read_portal_city_daily_rows`（L1185–1192）、`trend_analysis` 等处分号压缩语句（L1145、L1890、L1900、L1903、L1915）
- **原始代码片段**：
```python
# forecast_system.py:1185-1193（L1185 parse_excel_date 内部已执行完全相同的 re.findall(r"\d+")！）
            day = parse_excel_date(values[3], datetime(1899, 12, 30))
            if day is None:
                day_parts = re.findall(r"\d+", str(values[3]))
                if len(day_parts) >= 3:
                    try:
                        day = date(int(day_parts[0]), int(day_parts[1]), int(day_parts[2]))
                    except ValueError:
                        day = None
```
```python
# forecast_system.py:1889-1890（同类分号拼行多见于本文件）
    for cell in annual_sheet[3]:
        cell.font = Font(bold=True); cell.fill = header_fill; cell.alignment = Alignment(horizontal="center")
```
- **实际业务用途及上下游关系**：`forecast_system.py` 承担景德镇空气质量预测全链路，单文件体积占整个项目生产代码（25,258 行）的 **27.1%**，囊括：(1) 不可变预测版本与核验 CSV 台账、(2) 污染物/ERA5 加载与加权岭回归/KZ 趋势、(3) Weather.com/AccuWeather/Open-Meteo 气象采集与逐小时风况校核、(4) 百炼视觉与 HJ 633 预测引擎、(5) 中文预报话术/历史管控检索/大模型预览、(6) Word `.docx` XML 编辑与短信、(7) 7 个 CLI 子命令。
- **问题分析与判断依据**：**【设计问题 + 阅读障碍 + 局部风格噪音】**
  1. **6,836 行单文件是当前项目最大的维护天花板**：想修改“Word 简报排版”或“Weather.com 截图”，必须在近 7,000 行中搜索定位；同一概念（例如日期解析、风向角、截图弹窗关闭 `capture_weather:2205` vs `_dismiss_weather_overlays:2367`）往往因为上下文太远而在文件不同位置被重新写一遍；
  2. `run_evening`（L5261–5380）与 `run_daily_release`（L6409–6487）复制了 ~95 行近乎一致的“获取天气截图 → `vision_weather` → `apply_open_meteo_prediction_weather` → `estimate_operational_bias_corrections` → 预测 → `forecast_sentence` → `meteorological_outlook` → 写成本 → 写核验台账与天气台账 → 写可读摘要”主链；`run_evening`（L5445–5469）与 `run_draft`（L6722–6743）也重复了完全相同的草稿回顾文本加载逻辑；
  3. 局部存在明显冗余与风格噪音：`read_portal_city_daily_rows` L1186–1192 重复了 `parse_excel_date` L1098–1103 已做过的正则；`capture_weather` 中 4 处重复调用 `date.today()`（L2230/2284/2331/2345）而不是统一复用 `capture_reference`；多处用 `;` 把 2–3 条语句挤在一行影响逐行阅读和断点调试。
- **建议修改方案及示例代码**：
  - **重要克制建议（避免盲目大拆）**：由于 `forecast_system.py` 已被 `forecast_backtest.py`、`forecast_2345_replay.py` 和大量测试按单模块名导入，**不要一次性把 6,836 行炸碎成十几个文件**。更稳妥的渐进路线是：
    1. 短期先在文件内清理局部明显重复（如抽 `_prepare_weather_and_model_inputs()` 供 `run_evening`/`run_daily_release` 共用；让 `capture_weather` 调用现成的 `_dismiss_weather_overlays`；删去 L1186–1192 死回退；展开分号行）；
    2. 中期仅在确实需要改某子系统（如 Word 导出、天气爬取或小时气象表）时，采用**门面兼容拆分法**：把最独立的整块子系统（例如 L4311–4688 的 Word/SMS 或 L1929–3119 的气象采集与小时表）迁入 `forecast/` 子模块，并在 `forecast_system.py` 顶部 `from forecast.docx_export import ...` 保持原有导入路径 100% 兼容。
- **收益、风险与验证方式**：
  - 收益：渐进降低单文件认知负荷，同时不破坏现有全部测试与脚本的 `import forecast_system`。
  - 风险：低（只要在原文件保留重导出，对外 API 零破坏）。
  - 验证：运行 `tests/test_forecast_system.py` 及预测回测/重放单测全通过。
- **优先级与置信度**：**优先级：中（短期做局部消重，中期按需渐进拆分）**｜**置信度：高**

---

### 第五部分：死代码、测试锚定遗产与命名语义偏差（`B-19` ~ `B-20`）

#### B-19：约 200+ 行零引用死代码与“测试锚定遗产函数”滞留在生产模块中
- **源码位置**（均经全仓 `.py` 正则实证）：
  - **纯零引用死代码（生产 + 测试均 0 调用）**：
    1. `generate_daily_charts.py::_set_xml_cell` + `_direct_template_output`（L2565–2734，**170 行**）
    2. `generate_daily_charts.py::_fill_if_present`（L1553–1556）
    3. `generate_daily_charts.py::build_payload_from_prepared_daily_data` 中 `blocks_output` 死分支（L2879–2891，`blocks_output` 在 L2309/L3485 恒为 `False`）及 `crop_rendered_pngs` 中 `target_ratio` 死分支（L2810–2814，全部 spec 恒为 `None`）
    4. `login_portal.py::login_error_is_present`（L571–576）
    5. `generate_briefing.py::DEFAULT_BRIEFING_SETTINGS`（L61）
    6. `forecast_backtest.py:33, 128`（未使用导入 `load_pollution` + 死局部变量 `latest = rows[-1]["date"]`）与 `forecast_2345_replay.py:21`（未使用导入 `load_pollution`）
  - **测试锚定遗产函数（生产 0 调用，仅旧单元测试引用）**：
    1. `generate_daily_charts.py`：`apply_pollution_days`（L701）、`apply_prior_good_rates_from_dust`（L727）、`replace_target_daily_with_reviewed`（L2351）、`parse_hourly`（L1036）
    2. `noise_briefing/noise_generate.py`：`load_source_map`（L633，含怪异的单元素循环 `for path in (SOURCE_LEDGER,):`）与 `merge_assessment_station_rows`（L624，仅 1 行透传给 `merge_current_station_rows`）
- **原始代码片段**：
```python
# generate_daily_charts.py:2584-2603（170 行零引用死代码，且仍使用普通 round() 而非 Decimal 修约！）
def _direct_template_output(payload_path: Path, output_dir: Path) -> Path:
    """复制原始模板，只修改第一张表的结果单元格，保留其余 OOXML 对象。"""
    ...
        for item in base_cities:
            item["pm25_growth"] = round((float(item["pm25_current"]) - float(item["pm25_prior"])) / float(item["pm25_prior"]) * 100, 1)
            item["good_change"] = round(float(item["good_current"]) - float(item["good_prior"]), 1)
```
```python
# noise_briefing/noise_generate.py:624-637（仅旧测试调用的透传别名与已停用归因读取器）
def merge_assessment_station_rows(reviewed_rows, raw_recent_rows, cutoff):
    return merge_current_station_rows(reviewed_rows, raw_recent_rows, cutoff)

def load_source_map(folder: Path, current_day: date | None = None) -> dict[str, str]:
    result: dict[str, str] = {}
    for path in (SOURCE_LEDGER,):
```
- **实际业务用途及上下游关系**：这些函数多是项目早期迭代遗留（例如在引入 Node.js `update_original_template.mjs` 和桌面 Excel 原生更新之前的手写 OOXML 方案、在噪声人工确认台账之前的前代自动声源归因方案）。
- **问题分析与判断依据**：**【阅读障碍 + 维护陷阱】**
  1. **纯死代码不仅占行数，还会误导口径认知**：`_direct_template_output` 足足占了 170 行，里面还用 Python 浮点 `round()`（违背项目正式采用的 `Decimal` 五成双/五入规则）和硬编码行号 `37/41/101/105`，新人或项目所有者半年后回看 `generate_daily_charts.py` 很容易以为它仍在生产运行；
  2. **区分“纯死代码”与“测试锚定遗产”非常关键**：前者可以直接安全删除（Git 历史随时可找回），后者如果草率删除会立刻让旧单元测试变红——必须先确认对应旧业务口径是否已彻底废弃，再连同过时测试一起退场（或明确标记历史兼容）。
- **建议修改方案及示例代码**：
  1. 立即删除全部 6 项**纯零引用死代码**（单 `_direct_template_output` + `_set_xml_cell` 就为 `generate_daily_charts.py` 减负 170 行）；
  2. 对 6 个**测试锚定遗产函数**，逐项请项目所有者确认是否已彻底不再需要兼容（例如 `noise_generate.py` 已明确 `source_authority: "persistent_ledger"`），确认后再同步清理函数与对应历史测试。
- **收益、风险与验证方式**：
  - 收益：核心大文件立刻瘦身 200+ 行，源码地图与函数检索信噪比大幅提升。
  - 风险：第一类（纯零引用）风险近乎为零；第二类须先确认业务不再回退旧模式。
  - 验证：删完第一类后运行全套单元测试，零失败即通过。
- **优先级与置信度**：**优先级：高（清理纯死代码投入产出比极高）**｜**置信度：高**

---

#### B-20：误导性模块/函数命名、隐蔽副作用与局部冗余接口
- **源码位置**：
  - `test_bailian_vision.py`（全模块名 + L52 `extract_json_text`）
  - `briefing_launcher.py::sms_only`（L362）与 `generate_noise_briefing_for_date`（L615）
  - `station_hourly_ledger.py::expected_window_hours`（L674–681）与 `get_hourly_payload_offline`（L810–833）
  - `noise_briefing/noise_generate.py::annual_payload`（L724）与 `main`（L868–869）
  - `forecast_2345_replay.py`（L28–30 硬编码路径/日期 + L113 `summarize` 空列表除零 + `main() -> Path`）
- **原始代码片段**：
```python
# forecast_system.py:39-41（生产核心模块从 test_* 文件导入视觉客户端）
from test_bailian_vision import (
    call_vision, extract_json_text, image_data_url, load_bailian_csv,
)
```
```python
# station_hourly_ledger.py:674-681（接受 end_date 却硬编码 range(31) 再反过来校验 end_date）
def expected_window_hours(start_date: date, end_date: date) -> list[datetime]:
    hours = [
        datetime.combine(start_date, time(hour=1)) + timedelta(hours=index)
        for index in range(31)
    ]
    if hours[-1] != datetime.combine(end_date, time(hour=7)):
        raise StationHourlyLedgerError("四站小时窗口必须为统计日01时至次日07时。")
    return hours
```
```python
# noise_briefing/noise_generate.py:720-725（遇“—”或空白直接抛未捕获 ValueError）
        normalized.append(
            {
                "region": region,
                "values": ["" if value is None else value for value in values[:22]],
                "night_rate": float(values[20]),
            }
        )
```
- **实际业务用途及上下游关系**：上述各点分别涉及百炼视觉 API 客户端、菜单入口命名、四站小时台账窗口校验、噪声年报解析与离线回放脚本。
- **问题分析与判断依据**：**【命名/语义偏差 + 轻度缺陷】**
  1. **`test_bailian_vision.py`** 是全项目视觉识别与百炼 API 安全边界（域名白名单、密钥脱敏、禁止重定向）的**核心生产库**，却以 `test_` 开头，既会让 `pytest`/`unittest discover` 默认误扫描，也会让读者误以为是临时测试脚本；其内部的 `extract_json_text()` 实际返回的是 `json.loads()` 解析后的 `object`（dict/list），而不是字符串文本；
  2. `briefing_launcher.py` 中 `sms_only()` 实际执行完整回顾+区县排名+短报，`generate_noise_briefing_for_date()` 实际只执行 `--download-only`，且 `noise_menu.py::run_download_only()` 是 `run_download_and_prepare()` 的 1 行透传别名；`source_noise_download.py::summarize_source()` 名字像纯计算，实则写 2 个文件并修改全局台账；`daily_ledger_only.py::load_ledger_only_materials()` 名字像只读加载，实则触发 Node.js 导入导出写盘；
  3. `station_hourly_ledger.py` 中 `get_hourly_payload_offline`（L810 & L827）与 `acquire_four_station_hourly_window`（L967 & L979）都在检查完 `hourly_window_status()` 后紧接着调用 `build_hourly_payload_from_ledger()`，后者又把 `hourly_window_status()` 重算一遍；
  4. `noise_generate.py:724` `float(values[20])` 未捕获 `ValueError`/`TypeError`（而 `main()` 只捕获 `GenerateError`），一旦某地市功能区年报该格为 `"—"` 会直接裸奔崩溃；同文件 L868–869 `current_rows = unified_rows; assessment_rows = unified_rows` 为同一列表起两个多余别名；
  5. `forecast_2345_replay.py` 是单次实验脚本（硬编码 `REFERENCE_DATE = date(2026, 8, 6)` 和固定路径，且与 `forecast_backtest.py` 复制了大量指标与 Excel 样式代码，同时把顶层函数命名为过于宽泛的 `error()` / `hit()`）。
- **建议修改方案及示例代码**：
  - 将 `test_bailian_vision.py` 重命名为 `bailian_vision.py`（若需过渡兼容，可留极短别名或同步更新 `forecast_system.py` 与测试导入），`extract_json_text` 改为 `parse_json_response`；
  - `noise_generate.py:724` 解析 `values[20]` 时捕获 `(TypeError, ValueError)` 并抛出明确的 `GenerateError(f"功能区年报中 {region} 的夜间达标率不是有效数值：{values[20]}")`；
  - 将 `forecast_2345_replay.py` 移至 `tools/` 或明确标注为一次性历史实验脚本，不与正式生产模块混排。
- **收益、风险与验证方式**：
  - 收益：消除“看文件名/函数名猜错用途”的最大心理摩擦，避免测试框架误发现生产库，修补 `annual_payload` 潜在未捕获崩溃。
  - 风险：重命名 `test_bailian_vision.py` 需同步更新 `forecast_system.py`、测试及 `tools/` 引用（经查引用面极小、非常干净）。
  - 验证：全局搜索确认无残留旧模块引用，跑完对应单测。
- **优先级与置信度**：**优先级：中（`annual_payload` 守护优先，模块重命名择机执行）**｜**置信度：高**

---

### 第六部分：对近期已重构模块的独立复审（`B-21` ~ `B-22`）

#### B-21：`download_center.py`（阶段 2 重构成果）独立复审：肯定主方向，指出嵌套 `try` 误归因与轻度过度常量化
- **源码位置**：`download_center.py` 常量定义区（L26–44）、`_run_logged`（L128–148）与 `show_menu`（L262–278）
- **原始代码片段**：
```python
# download_center.py:26-44（为 4 个菜单任务定义了 9 个顶层常量，而下方 show_menu 仍硬编码 [1]..[5]/[0]）
BRIEFING_TASK_LABEL = "简报"
DAILY_CHART_TASK_LABEL = "每日图表"
WEEKLY_CHART_TASK_LABEL = "每周图表"
NOISE_TASK_LABEL = "噪声"

AIR_TASK_LABELS = (
    BRIEFING_TASK_LABEL,
    DAILY_CHART_TASK_LABEL,
    WEEKLY_CHART_TASK_LABEL,
)
ALL_TASK_LABELS = (*AIR_TASK_LABELS, NOISE_TASK_LABEL)
MENU_TASK_LABELS = {
    "1": BRIEFING_TASK_LABEL,
    "2": DAILY_CHART_TASK_LABEL,
    "3": WEEKLY_CHART_TASK_LABEL,
    "4": NOISE_TASK_LABEL,
}
MENU_EXIT_CHOICE = "0"
MENU_PARALLEL_CHOICE = "5"
```
```python
# download_center.py:128-148（双层嵌套 try/except OSError 导致写日志失败被误报为“打开失败”）
def _run_logged(label: str, command: list[str], *, log_dir: Path) -> int:
    log_path = log_dir / f"第一轮_{label}.log"
    try:
        with log_path.open("w", encoding="utf-8") as handle:
            try:
                return subprocess.run(
                    command, cwd=PROJECT, env=build_subprocess_env(),
                    stdout=handle, stderr=subprocess.STDOUT,
                    text=True, encoding="utf-8", check=False,
                ).returncode
            except OSError as error:
                handle.write(f"{label}下载器启动失败：{error}\n")
                return EXIT_TASK_FAILED
    except OSError as error:
        print(f"{label}日志文件打开失败：{error}")
        return EXIT_TASK_FAILED
```
- **实际业务用途及上下游关系**：独立数据下载中心 CLI（由 `briefing_launcher.py` 高级菜单调用，也是前期专项规范化与防御简化试点的核心模块）。
- **问题分析与判断依据**：**【代码缺陷（轻微）+ 过度抽象/风格倾向提醒】**
  - **客观肯定**：与旧版相比，`download_center.py` 的可读性提升非常明显——删除 5 处虚假 `.get(label, EXIT_TASK_FAILED)`、统一两端 `OSError` 契约、将 `run_parallel` 拆成“第一轮并行 → 串行重试 → 打印汇总”三步直白流程，都是高质量改进，**值得保留**。
  - **独立指出的两处瑕疵**：
    1. **双层嵌套 `try/except OSError` 的误归因**：在 `_run_logged()` 中，如果 `subprocess.run` 抛出 `OSError` 且内层 `handle.write(...)` 因磁盘满也抛出 `OSError`（或 `with` 退出 flush 失败），外层 `except OSError` 会打印 `"{label}日志文件打开失败"`——其实文件早就打开成功了，真正失败的是写入或落盘；把 `open` 单独放在一个极短 `try` 里，既消除了嵌套 `try`，也修正了报错信息；
    2. **轻度过度常量化信号（值得全项目警惕）**：为了 4 个中文标签，文件顶部一口气堆了 9 个全大写常量（4 个单字符串常量 + 2 个元组 + 1 个字典 + `MENU_EXIT_CHOICE`/`MENU_PARALLEL_CHOICE`），但 `show_menu()`（L267–272）依然写死了 `[1]..[5]/[0]`，结果既没有做到“菜单编号单一真相源”，反而让读者在 `main()` 看到 `if choice == MENU_EXIT_CHOICE:`、`if choice != MENU_PARALLEL_CHOICE` 时不得不再跳回文件顶部确认 `"0"` 和 `"5"`。对数据分析背景的维护者而言，保留 `AIR_TASK_LABELS`、`NOISE_TASK_LABEL`、`ALL_TASK_LABELS`、`MENU_TASK_LABELS` 就足够直观，`choice == "0"` / `choice == "5"` 直接写字面量反而比跳 250 行查常量更好读！
- **建议修改方案及示例代码**：修正 `_run_logged` 的嵌套 `try`（常量部分属于风格建议，不建议为了改而改，只需在后续模块重构中引以为戒）：
```python
def _run_logged(label: str, command: list[str], *, log_dir: Path) -> int:
    log_path = log_dir / f"第一轮_{label}.log"
    try:
        handle = log_path.open("w", encoding="utf-8")
    except OSError as error:
        print(f"{label}日志文件打开失败：{error}")
        return EXIT_TASK_FAILED
    with handle:
        try:
            return subprocess.run(
                command, cwd=PROJECT, env=build_subprocess_env(),
                stdout=handle, stderr=subprocess.STDOUT,
                text=True, encoding="utf-8", check=False,
            ).returncode
        except OSError as error:
            handle.write(f"{label}下载器启动失败：{error}\n")
            return EXIT_TASK_FAILED
```
- **收益、风险与验证方式**：
  - 收益：消除嵌套 `try` 与错误归因偏差；更重要的是校准项目后续重构的“度”——避免把追求规范变成“批量制造单次使用的全大写常量”。
  - 风险：极低（若 `handle.write` 或 `close` 失败，文件确实存在磁盘故障，直接暴露异常比假报“打开失败”更真实）。
  - 验证：现有 `tests/test_download_center.py` 全部通过即可。
- **优先级与置信度**：**优先级：低（`download_center.py` 当前已够好，不必急着再动；重点吸收设计教训）**｜**置信度：高**

---

#### B-22：P1 批次已重构模块独立复审（`official_report_cache.py`、`login_portal.py`、`city_daily_ledger.py`、`platform_access_lock.py`）
- **源码位置**：
  - `official_report_cache.py:24–25`（`_CACHE_VALIDATION_ERRORS`）及 L236–299（4 次重复复制与返回字典）
  - `login_portal.py:638–656`（`perform_login` 3 次重试内重复初始化 `LocalCaptchaSolver`）
  - `city_daily_ledger.py:191, 275`（`fromordinal(toordinal() + 1)`）与 L468–495（自制 `.lock` 循环 + 隐式读取县区台账）
  - `platform_access_lock.py:80–113`（`_acquire_file_lock`）
- **原始代码片段**：
```python
# official_report_cache.py:24-25
# 含 OfficialReportCacheError / DailyChartError / WeeklyChartError（均继承 RuntimeError）
_CACHE_VALIDATION_ERRORS = (OSError, ValueError, RuntimeError)
```
```python
# login_portal.py:638-656（每次重试都重新创建并加载两套 ddddocr ONNX 模型）
        for attempt in range(1, DEFAULT_CAPTCHA_ATTEMPTS + 1):
            ...
            captcha, automatic = choose_captcha_value(
                page, mode=captcha_mode,
                minimum_confidence=captcha_confidence,
                timeout_ms=config.timeout_ms,
            )
```
- **实际业务用途及上下游关系**：这四个模块是 P1 修复批次（commit `a44936e`）的直接产物，承担全项目最关键的并发锁、缓存回退、台账安全和空气平台登录。
- **问题分析与判断依据**：**【合理工程取舍 + 若干残余打磨点】**
  1. **`platform_access_lock.py`（优秀，无需改动）**：P1-3 提取的 `_acquire_file_lock()` 与 L111 `except BaseException: handle.close()` 简洁且严谨，属于高质量工程实践；仅次要细节是 `_try_lock`/`_unlock` 缺类型标注。
  2. **`official_report_cache.py`（务实有效，但有细微边界隐患）**：
     - P1-2 引入 `_CACHE_VALIDATION_ERRORS = (OSError, ValueError, RuntimeError)` 确实解决了 `DailyChartError`/`WeeklyChartError` 触发崩溃而非回退重下的真问题，在不强行引入统一异常基类的前提下属于**可接受的务实取舍**；
     - 但需清醒看到副作用：如果未来某个 `validator` 抛出非校验类的 `RuntimeError`（例如缺少依赖或内部逻辑错），L149/L272 会静默吞掉它并触发无效重下；更长远可考虑让各校验器只抛一个公共校验异常（或 `OfficialReportCacheError`）。
     - 另外 `acquire_official_report`（L236–299）重复了 4 次几乎完全相同的 `shutil.copy2(...) + return destination, {"status": ..., "downloaded": ..., "request_key": report_request_key(category, query), "cached_file": entry["cached_file"]}`，且 `report_request_key(category, query)` 在同一函数里被重复哈希计算多遍。
  3. **`login_portal.py`（P1-3 移锁正确，残余一个真实性能/体验浪费）**：
     - `perform_login()` 在 3 次验证码重试循环里调用 `choose_captcha_value(...)` 时没有在循环外实例化并传入 `solver=LocalCaptchaSolver()`，导致只要第 1 次验证码识别失误，第 2、3 次重试都会重新从磁盘加载两套 `ddddocr` ONNX 模型，白白拖慢登录数秒。
  4. **`city_daily_ledger.py`（P1-1 `tuple(cities)` 修得好，残余可读性/一致性小问题）**：
     - P1-1 用 `city_list = tuple(cities)` 彻底消除了生成器耗尽隐患（简洁到位！）；
     - 但同文件 L191、L275 用晦涩的 `day = day.fromordinal(day.toordinal() + 1)` 推进日期（对比同仓 `station_daily_ledger.py:142, 185` 朴素的 `day += timedelta(days=1)`）；
     - `export_excel_view`（L468–484）手写了一套 `os.O_CREAT | os.O_EXCL` `.lock` 轮询锁（含 900 秒死锁清理），并隐式通过 `system_ledger_root(project_dir)` 读取 `景德镇县区日值更新台账.json`（与显式传参的 `ledger_path`/`corrections_path` 风格不一致）。
- **建议修改方案及示例代码**：
  - `login_portal.py::perform_login`：在 `for attempt` 循环外惰性创建一次 `solver = LocalCaptchaSolver() if captcha_mode != "manual" else None` 并透传给 `choose_captcha_value`；
  - `city_daily_ledger.py:191, 275`：改为直白的 `day += timedelta(days=1)`；
  - `official_report_cache.py`：在 `acquire_official_report` 开头算一次 `req_key = report_request_key(category, query)` 并用一个 8 行内部小辅助组装返回字典；`_CACHE_VALIDATION_ERRORS` 现状可先保留并在争议节记录。
- **收益、风险与验证方式**：
  - 收益：登录重试提速明显、代码表达更朴素一致，同时避免过度推翻刚验收的 P1 修复。
  - 风险：极低。
  - 验证：运行 `tests/test_platform_access_lock.py`、`tests/test_daily_local_reuse.py` 与登录相关单测。
- **优先级与置信度**：**优先级：低–中（属打磨优化，非紧急缺陷）**｜**置信度：高**

---

## 三、具有代表性的 6 大共性问题

跳出单点缺陷，全项目 32 个模块、25,258 行源码反复呈现出以下 6 类系统性模式：

1. **防御性代码“该宽的地方窄、该窄的地方宽”（731 次 `.get()` + 89 个宽泛 `except`）**
   - 面对外部不确定性（Playwright 老旧 iframe、第三方天气网站、大模型 JSON），容错是合理的；但大量模块把同样的容错习惯带进了**模块内部可信数据交接**（如 `briefing_launcher.py` 两层套娃 `except Exception`、`generate_weekly_charts.py::weekly_preparation_status` 用三层嵌套 `try/except Exception` 代替 `is_file()` 检查、`organize_daily_archives.py:81` 用 `except Exception` 把缺少 `xlrd` 伪装成数据冲突），同时真正需要堆栈排障的 `forecast_system.py:6826` 却丢失了 traceback。
2. **基础设施与核心规则的“复制粘贴演进”（跨模块同步漂移的根源）**
   - `codex-primary-runtime` 路径复制 7 次、原子写 JSON 复制 5 次、日期交互输入复制 9 次、XLS 表头定位复制 4 次、“10 日审核切换”重写 3 次（其中两处还留着未调用的 `split_reviewed_and_raw_periods` 导入）、城市日值台账更新编排在简报与每日图各自维护 ~140 行、噪声考核下载在同文件相邻 80 行重复一遍并漏掉闰年保护。绝大多数真实 Bug（B-01、B-02、B-03、B-12、B-14）本质上都是复制粘贴后只修了一边导致的。
3. **无类型约束的嵌套大字典满天飞，叠加 12–18 参数的平铺函数签名**
   - 每日/每周/预测主链路中，核心对象几乎都是 3–5 层深的 `dict[str, Any]`（如 `payload`、`ledger`、`audit`、`record`），阅读者不翻完整条生产链根本不知道里面有哪些键、哪些键必然存在，于是下游被迫疯狂写 `.get(k, {})` 与 `isinstance(..., dict)`（全仓 731 次 `.get()` 的深层诱因）；与此同时，关键组装函数参数膨胀到 12–18 个（如 `download_text_report` 18 参、`load_ledger_only_materials` 17 参、`build_payload_from_prepared_daily_data` 16 参），极易漏传或传错（如 B-03）。
4. **单文件与单函数持续膨胀，业务主干被细节淹没**
   - 项目 32 个文件中，前 4 大文件（`forecast_system.py` 6,836 行、`generate_daily_charts.py` 3,670 行、`generate_weekly_charts.py` 2,603 行、`generate_briefing.py` 1,308 行）合计占全仓 **57.1%** 的代码量；`download_payload`（537 行）、`build_live_payload`（432 行）、`run_evening`（362 行）、`assess_city_daily_with_station_hours`（331 行）等巨型函数把下载、重试、校验、台账、计算、审计写盘全部混在一起，读局部代码必须频繁上下跳转。
5. **新旧迭代方案并存，零引用死代码与“测试锚定遗产”未及时退场**
   - 项目经历了多轮高质量功能演进（手写 OOXML → Node.js/原生 Excel、自动声源归因 → 人工台账、单次导出 → 长期台账 + 精确缓存），但旧代码大量留在生产文件里（如 170 行 `_direct_template_output`、`login_error_is_present`、`load_source_map`、`merge_assessment_station_rows`、过期菜单编号提示），造成强烈的“到底哪条路径在真正运行？”阅读焦虑。
6. **底层业务模块与上层交互/环境耦合**
   - 底层计算与下载模块直接硬编码交互菜单编号（“功能3 / 功能6 / 功能7 / 功能10 / 功能11”）、直接 `print()` 进度或直接依赖开发机 `~/.cache/codex-runtimes/` 路径，导致菜单一调整，6 个模块的报错文案立刻集体失真。

---

## 四、建议明确保留的必要复杂设计（反过度简化清单）

本轮审查高度警惕“为了代码看起来短而删掉真正保命的工程保护”。以下 10 项复杂设计经过源码核实，**每一项都解决真实生产痛点，建议明确保留、不得盲目简化**：

1. **`platform_access_lock.py`（L80–165）的线程可重入 + 跨进程 OS 文件锁 + `except BaseException: handle.close()`**
   - 省环境平台并发登录/查询会互相挤掉会话或返回错页；`RLock` + 线程深度计数 + `msvcrt.locking`/`fcntl.flock` 配合 `BaseException` 清理句柄是严谨且克制的并发保护。
2. **`noise_briefing/noise_generate.py`（L77–396）的 Windows 精准进程清理机制**
   - 桌面版 Excel COM 自动化在生成 PNG 后经常挂死不退出，粗暴 `taskkill /im EXCEL.EXE` 会误杀业务人员自己正在编辑的工作簿。启动前用 `CreateToolhelp32Snapshot` 拍下 `protected_excel_pids`，再结合 `runtime_token` + `powershell_pid` + `QueryFullProcessImageNameW` 核验后**只终止本次自建的单个 `EXCEL.EXE`**，是极为扎实的 Windows 工程设计（仅需把 3 处重复的 `kernel32` `argtypes` 声明收拢，**切勿削弱安全核验逻辑**）。
3. **`forecast_system.py` 严格的建模数据隔离（L175–176、L1388–1397、L1662–1692、L6379–6381）**
   - 叙述天气（Weather.com）与数值模型输入（Open-Meteo）分命名空间存放；当日临时小时代理绝不写入持久化训练 CSV；`train_model` 引入留出集 MAE/RMSE 门控筛选特征；`save_immutable_issue` 与 `daily_release` 不可覆盖守卫保障预报评估不被事后篡改。这些是科学计算与业务可审计性的基石。
4. **`station_hourly_ledger.py`（L293–462、L568–577）的原始层/人工质控层分离与审计轨迹**
   - 保留平台原始文本与质控标记（如 `526(H)`），只通过 `normal/exclude/replace` 生成 `effective_value`，并在重新导入官方原始导出时保留既有人工决策且记录 `change_history`，非常干净地解决了“数据修正后被平台重导覆盖”的顽疾。
5. **`generate_daily_charts.py` & `generate_briefing.py` 的 `Decimal` 精确修约与业务口径注释**
   - 分别严格区分 PM2.5 的 `ROUND_HALF_EVEN`（五成双）与优良率的 `ROUND_HALF_UP`（Excel `ROUND`），以及 `generate_daily_charts.py::assess_city_daily_quality`（L547–635）“只报警不自动删数”的 MAD 稳健质控原则——这是本项目专业度的核心体现。
6. **`login_portal.py` 的安全登录链路**
   - 双模型 `LocalCaptchaSolver` 共识识别 + 提交前验证码 SHA-256 指纹校验 + `repr=False` 密码脱敏 + `load_config` 从 `os.environ.pop` 清除明文环境变量 + `save_state_atomically` 原子保存会话。
7. **`test_bailian_vision.py` 的外网 API 安全护栏**
   - 强制 HTTPS + `.aliyuncs.com` 主机白名单 + `allow_redirects=False` 防凭据泄漏 + 报错文本 API Key 脱敏（仅建议模块去 `test_` 前缀，安全逻辑 100% 保留）。
8. **`noise_briefing/noise_menu.py` 的 Windows DPAPI 凭据加密**
   - 调用系统 `CryptProtectData`/`CryptUnprotectData` 加密本机保存的平台账号密码，避免明文落盘。
9. **`organize_daily_archives.py` 的 dry-run 默认模式 + 冲突预检 + `.xls` 单元格级比对**
   - 涉及历史业务归档文件移动/去重时，默认只演练、先全扫冲突再 `--apply`、对仅容器元数据不同的 BIFF8 `.xls` 做单元格级比对，是极稳妥的数据资产保护。
10. **按文件魔数（BIFF8 `D0CF11E0A1B11AE1` / OOXML `PK`）而非扩展名识别导出文件，以及 `daily_ledger_only.py` 聚合全部缺失材料后一次性报错**
    - 两个政务平台均真实存在“文件名 `.xlsx` 实际内容是旧版 BIFF8”的怪癖；离线重生成一次性列出所有缺漏材料也极大节省业务人员反复试错的时间。

---

## 五、对项目整体代码风格与当前重构方向的独立评价

### 5.1 对项目整体代码风格的评价
站在软件工程师视角，这是一份**“业务严谨度远高于代码结构整洁度”**的真实生产代码：
- **最突出的优点**：
  - **极强的环境监测领域严谨性与防错意识**：你把业务里最容易踩坑的地方（10 日审核切换、五成双修约、BIFF8 魔数、带标小时值不剥壳伪装、预测防数据泄漏、Excel 进程防误杀、质控只提示不擅自改原始值）全都用代码和清晰中文注释钉死了，这是很多纯软件背景开发者都做不到的。
  - **中文业务注释质量极高**：大量关键注释写的不是“翻译代码做了什么”，而是“**为什么**必须这么做”（例如解释为什么必须在提交查询前核验表单、为什么只等一次 iframe 导航不重复点击、为什么单站断网缺测剔除分母而缺两站报错），阅读价值很高。
  - **测试资产丰富**：项目已经积累了大量高价值的离线/mock 单元测试（覆盖锁、台账、本地复用、噪声流水线、预测引擎），为安全重构提供了可靠底座。
- **当前最大的阅读与维护痛点**：
  - 并非缺少“高大上的设计模式”，而是**“高频迭代累加出来的三座大山”**：(1) 巨型文件/巨型函数导致的上下文过载；(2) 复制粘贴导致的规则分叉与隐蔽 Bug；(3) 历史废弃代码未清理导致看不清哪条是现役主路径。

### 5.2 对当前重构方向本身的独立反思（给项目所有者的坦诚建议）
重新审视近期已完成的 `download_center.py` 重构与 P1 批次后，我认为当前重构有**做得非常对的地方**，也有**需要警惕偏航的苗头**：

- **做得非常对的方向（应坚持）**：
  1. **P1 批次“直击真实隐患、小步验证”非常成功**：`city_daily_ledger.py::missing_dates` 的 `tuple(cities)` 修复、`platform_access_lock.py` 的锁抽离与错挂修正、`official_report_cache.py` 的回退修补，都是低改动量、高防错价值的典范。
  2. **克制不乱拆现有可运行逻辑**：没有为了“面向对象”去硬造一堆 `BaseDownloader`/`AbstractStrategy` 类，非常契合你的科学计算习惯。
- **需要警惕的偏航风险（建议立即校准）**：
  1. **不要把重构重心放在“小文件的精细打磨与形式规范”上**：`download_center.py` 只有 308 行且仅由高级菜单入口调用，却投入了 5 个 Batch + 阶段 2 防御专项，最后甚至出现了为 4 个菜单项建 9 个全大写常量的轻度过度常量化（B-21）；而真正每天出活、承载 80% 维护痛苦的 `generate_daily_charts.py`（3,670 行）、`generate_weekly_charts.py`（2,603 行）、`forecast_system.py`（6,836 行）里的 170 行死代码、闰年崩溃和三处重复 10 日切换规则反而还躺在原地。
  2. **不要把“函数命名统一”当成主要目标**：对你来说，能够**一眼看清数据从哪来、经过哪几步算出来、写到哪去**，远比把每个函数名从 `parse_` 改成 `read_` 重要十倍。机械改名只制造大面积 Diff 和测试修改成本，却不降低阅读复杂度。
  3. **把每一次重构绑定到一个清晰的软件工程学习主题**：例如修 B-01/B-02/B-12 学“单一真相源（Single Source of Truth）”，删 B-19 学“识别死代码与区分测试锚定遗产”，改 B-08/B-09 学“异常分层边界与 traceback 保留”，拆 B-16 学“主流程与步骤函数的读写分离”。这样既能立刻让项目变好用，又能真正把工程能力长在自己身上。

---

## 六、后续重构路线建议与待核实/设计争议事项

### 6.1 后续重构路线建议（按“最小改动 × 最大可靠性与可读性收益”分三步）

#### 第一步：低风险“止血 + 清淤”小批次（强烈推荐优先做，预计风险极低）
目标：修掉本轮实证的真实 Bug 与纯零引用死代码，让项目立刻更安全、更干净。
1. **修补 6 个确定缺陷**：B-01（`noise_download.py:886` 闰年崩溃并复用下方两函数）、B-02（`generate_daily_charts.py:1639` 改用 `previous_year_date`）、B-03（`build_live_payload:3420` 改用 `reviewed_end is not None`）、B-04（`run_evening:5499` 复制前检查文件存在）、B-06（`generate_briefing_preview_with_llm` 校验 `high_temp_c` 纳入重试）、B-07（`organize_daily_archives.py:177` 统计键 + 收窄 `xlrd` 异常）以及 B-20 中的 `noise_generate.py:724` `annual_payload` 数值解析兜底。
2. **清理零引用死代码**：删除 B-19 中的 6 项纯死代码（光 `_direct_template_output` + `_set_xml_cell` 就能立刻砍掉 170 行隐患代码），同步修掉 `forecast_system.py:6826` 错误日志丢 traceback（B-09）与 `forecast_system.py:6762/6768` 失效的 `--disable-llm-advice`（B-05）。
3. **清理过时菜单数字提示**：把 6 个生产模块里写死的“功能3 / 功能7 / 功能10 / 功能11”统一改成稳定的菜单功能名，并把 `generate_briefing.py:72–83` 还原为中文明文。

#### 第二步：高回报“单一真相源”消重（中等改动，极大降低未来改需求的出错率）
目标：把最容易“改一处漏五处”的跨模块重复收口，但保持**极简函数式工具模块**，不做重框架抽象。
1. **统一 10 日审核切换规则（B-12）**：给 `pollutant_source_policy.split_reviewed_and_raw_periods` 补上 `policy_date` 参数，让 `generate_briefing.py`、`generate_daily_charts.py`、`generate_weekly_charts.py` 三者真正共用唯一实现。
2. **统一 `node.exe` 查找与原子写 JSON（B-11、B-14）**：收口 6 处 `codex-primary-runtime` 硬编码和 5 处原子 JSON 写盘；消除 `generate_weekly_charts.py` 对 `generate_daily_charts` 私有函数 `_column_index`/`_find_header_row` 的跨模块依赖（B-13）。
3. **收口简报与每日图的“城市日值台账更新 + 月度审核切换”重复编排（B-14）**，并清理 `briefing_launcher.py` 套娃异常（B-08）和 `login_portal.py` 重试重载 ONNX 模型（B-22）。

#### 第三步：按需渐进式降噪（**不要一次性全盘大改**，只在实际要改业务时顺手做）
1. **拆顺 2 个最难读的巨型编排函数**：`generate_weekly_charts.py::download_payload`（537 行 → 5 个按数据项划分的清晰函数，B-16）与 `generate_weekly_charts.py::weekly_preparation_status`（8 层嵌套 → 3 层，B-10）。
2. **对 ≥12 参数的高膨胀边界按需引入轻量 `@dataclass(frozen=True)`**（B-17），并将 `test_bailian_vision.py` 重命名为 `bailian_vision.py`（B-20）。
3. **`forecast_system.py`（6,836 行）采用“门面兼容、按子系统渐进抽离”**（B-18）：只有当需要改造 Word 排版、气象采集或大模型预览其中某一块时，才把该块迁入独立子模块并在 `forecast_system.py` 保留 `import` 重导出，避免无业务驱动的大拆引发测试震荡。

---

### 6.2 尚需进一步核实或存在设计争议的问题（供交叉复核与项目所有者拍板）

1. **`official_report_cache.py:25` 的 `_CACHE_VALIDATION_ERRORS = (OSError, ValueError, RuntimeError)` 应保留现状还是引入统一校验基类？**
   - **争议点**：保留现状改动量为 0 且已解决 P1 崩溃；但捕获宽泛 `RuntimeError` 在极端情况下会吞掉非校验类运行错误（如缺 `node.exe`）。若引入极简公共异常基类（如 `OfficialValidationError(RuntimeError)`）让各校验器继承，边界更干净，但需要跨 3–4 个模块调整异常继承树。建议交叉复核后由项目所有者在“极简零改动”与“精确异常边界”之间拍板。
2. **6 个“测试锚定遗产函数”的去留（B-19）**
   - `generate_daily_charts.py` 的 `apply_pollution_days` / `apply_prior_good_rates_from_dust` / `replace_target_daily_with_reviewed` / `parse_hourly`，以及 `noise_generate.py` 的 `load_source_map` / `merge_assessment_station_rows`，生产路径均已 0 调用，仅靠旧单元测试维系。需由项目所有者确认对应旧手工流程是否已彻底退役，再决定“连函数带旧测试一起清理”还是“保留兼容”。
3. **跨语言 `.mjs` / `.ps1` 脚本的 JSON 字段契约尚未全量盘点**
   - 本轮已核实 `export_station_hourly_manual_ledger.mjs` 仍消费 `heatmap_value` 与 `raw_numeric`（因此 `station_hourly_ledger.py` 中的 `heatmap_value` 双键**不可直接删除**），但其余 `.mjs`/`.ps1`（如 `update_original_template.mjs`、`update_weekly_excel_native.ps1`、`update_noise_template.ps1`）对各台账/载荷 JSON 键的完整依赖清单尚未全量盘点。**硬约束**：未来凡是改动输出给 `.mjs`/`.ps1` 的 JSON 字段名，必须先跨 JS/PS1 全量核查后再改。
4. **`forecast_system.py::direction_degrees`（8 方位）与 `wind_direction_degrees`（16 方位）的合并时机（B-15）**
   - 合并解析逻辑显然更干净，但若把特征工程从 8 方位直接改成 16 方位且不重训现有 `city_forecast_model.json`，会造成训练/推理特征口径轻微漂移。建议核实当前模型对 `wind_sin`/`wind_cos` 权重敏感度，仅在下次重训模型时统一切换至 16 方位。
5. **`forecast_system.py`（6,836 行）是否需要在本次重构周期内拆分为子包？**
   - **两派观点**：从长期软件工程看，6,836 行单文件终究会成为瓶颈；但站在“先暂停重构、聚焦业务稳定与个人学习节奏”的现实约束下，现在强拆 6,836 行投入大、收益慢且易引入测试重构噪音。审查员 B 倾向于**本周期不强拆大包，只先修 B-04/B-05/B-06/B-09/B-15 等高信噪比问题**，待真正要大改预测子功能时再按门面模式渐进拆离。
6. **`forecast_system.py` 未逐行通读的辅助工具片段**
   - 本轮已对 `forecast_system.py` 全部 195 个函数做了 AST 全量扫描与异常全清点，并直接精读了 7 大核心业务子系统（约 2,520 行）；其余约 4,300 行（主要是云量/辐射经验公式、部分 HTML/表格样式拼装、小时表格单元格布局、中文话术拼接与回放辅助）未逐行通读，若后续进入预测模块专项整治，可针对对应区块做补充逐行审查。
