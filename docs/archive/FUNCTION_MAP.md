# `jingdezhen_briefing_refactor` 源码导航地图（架构总图与核心调用索引）

> 下方模块图、函数名和行号保留早期分析时的源码快照。现行函数名、签名和行号查 [函数索引](docs/FUNCTION_INDEX.md)。从普通文本编辑器阅读时，可先打开 [每周七图](generate_weekly_charts.py)、[每日五图](generate_daily_charts.py) 或 [预测系统](forecast_system.py) 顶部的业务目录，再搜正文中的方括号标记，例如 `[W04]`。

> **定位**：面向日常开发阅读的精简源码导航总图，帮助开发者在 30 秒内定位核心模块的**所属层次、上游入口、下游去向、数据交接、副作用与改动影响面**。  
> **全量 752 函数机械索引**：已拆分至独立生成文件 [docs/FUNCTION_INDEX.md](docs/FUNCTION_INDEX.md)（由 [tools/generate_function_map.py](tools/generate_function_map.py) 通过只读 AST 自动生成，运行 `python tools/generate_function_map.py --index-out docs/FUNCTION_INDEX.md` 即可刷新）。  
> **统计基线**：**32 个生产 `.py` 模块 / 752 个函数**（675 个顶层函数 + 29 个类方法 + 48 个嵌套函数/闭包），排除 `tests/`、`tools/`、`.venv/`。

---

## 一、项目整体结构地图

### 1. 程序入口与分层职责模型

| 层次 | 职责 | 核心文件 / 入口 | 现实边界说明 |
| :--- | :--- | :--- | :--- |
| **L1 交互与脚本入口层** | 批处理启动、交互式菜单、CLI 参数解析、退出码返回 | `START_BRIEFING.bat`、`START_HERE.bat`、`tools/MAINTENANCE.bat`、`briefing_launcher.py`、`download_center.py`、`daily_briefing_lite.py`、`noise_briefing/noise_menu.py`、各模块 `main()` | 仅负责交互/参数解析，不应承载跨进程锁 |
| **L2 流程编排层** | 多任务并发与兜底重试、按日/周/晚间编排全套流水线、目录归档 | `briefing_launcher.py::run_full_suite`、`download_center.py::run_parallel`、`generate_briefing.py::run`、`generate_daily_charts.py::run`、`generate_weekly_charts.py::main`、`forecast_system.py::run_evening`/`run_daily_release`、`noise_briefing/noise_generate.py::main`、`organize_daily_archives.py` | 预测子域（`forecast_*`）与噪声子域（`noise_briefing/`）各自形成相对独立的端到端流水线 |
| **L3 业务计算、策略与校验层** | 污染物口径拆分、汇总排名、质量控制、预报回测复盘、官方报表校验、管控建议库 | `pollutant_source_policy.py`、`daily_official_validators.py`、`build_advice_library.py`、`forecast_backtest.py`、`forecast_2345_replay.py`、各模块 `calculate_*`/`assess_*`/`validate_*` | 原则上保持纯函数或只读校验 |
| **L4 台账与本地缓存层** | JSON 长期台账原子读写、手工覆盖导入、官方报表本地缓存索引 | `city_daily_ledger.py`、`county_daily_ledger.py`、`station_daily_ledger.py`、`station_hourly_ledger.py`、`official_report_cache.py`、`daily_ledger_only.py` | **现实边界**：台账层会通过 `subprocess.run` 调用 Node `.mjs` 导入/导出 Excel 视图，`station_hourly_ledger.py::acquire_*` 也接收在线下载回调；噪声子域无 Python L4 台账层（由 `noise_menu.py` 调 `.mjs` 或 `source_noise_download.py` 直写） |
| **L5 外部交互与基础设施层** | 平台登录与会话复用、跨进程平台锁、路径、目录打开、视觉/LLM API、外部脚本 | `login_portal.py`、`noise_briefing/noise_login.py`、`noise_briefing/source_noise_login.py`、`platform_access_lock.py`、`data_paths.py`、`output_directory.py`、`test_bailian_vision.py`、`chart_runtime/noise_calendar_builder/*.py`、`chart_runtime/*.mjs`/`*.ps1`、`noise_briefing/update_noise_template.ps1` | 不反向依赖业务编排层 |

### 2. 全项目 32 模块依赖关系总图（源码导入 + 子进程调度）

> **图例说明**：实线 `-->` 表示 Python `import` 直接依赖；虚线 `-.->` 表示通过 `subprocess` 启动外部 `.py` / `.ps1` / `.mjs` 子进程。本图覆盖全部 **32 个生产 `.py` 模块**。

```mermaid
flowchart LR
    subgraph L1["L1 启动与菜单入口"]
        BAT["START_BRIEFING.bat / MAINTENANCE.bat"]
        BL["briefing_launcher.py"]
        DC["download_center.py"]
        LITE["daily_briefing_lite.py"]
        NM["noise_briefing/noise_menu.py"]
    end

    subgraph L2["L2 核心业务流水线与归档"]
        GB["generate_briefing.py"]
        GDC["generate_daily_charts.py"]
        GWC["generate_weekly_charts.py"]
        FS["forecast_system.py"]
        ND["noise_briefing/noise_download.py"]
        NG["noise_briefing/noise_generate.py"]
        SND["noise_briefing/source_noise_download.py"]
        ODA["organize_daily_archives.py"]
    end

    subgraph L3["L3 业务策略、校验与离线评估"]
        PSP["pollutant_source_policy.py"]
        DOV["daily_official_validators.py"]
        BAL["build_advice_library.py"]
        FB["forecast_backtest.py"]
        FR["forecast_2345_replay.py"]
    end

    subgraph L4["L4 台账与本地缓存"]
        CDL["city_daily_ledger.py"]
        CNTY["county_daily_ledger.py"]
        SDL["station_daily_ledger.py"]
        SHL["station_hourly_ledger.py"]
        ORC["official_report_cache.py"]
        DLO["daily_ledger_only.py"]
    end

    subgraph L5["L5 登录、锁、基础设施与专项采集"]
        LP["login_portal.py"]
        NL["noise_briefing/noise_login.py"]
        SNL["noise_briefing/source_noise_login.py"]
        PAL["platform_access_lock.py"]
        DP["data_paths.py"]
        OD["output_directory.py"]
        TBV["test_bailian_vision.py"]
        NRS["chart_runtime/.../download_noise_rate_samples.py"]
        RNM["chart_runtime/.../refresh_noise_session_manual.py"]
    end

    BAT -.-> BL
    BAT -.-> DC
    BAT -.-> NM
    BL -.-> DC
    BL -.-> GB
    BL -.-> GDC
    BL -.-> GWC
    BL -.-> FS
    BL -.-> NM
    BL -.-> LP
    BL --> OD

    DC -.-> GB
    DC -.-> GDC
    DC -.-> GWC
    DC -.-> NM

    LITE -.-> GB
    LITE -.-> GDC
    LITE -.-> FS
    LITE --> OD

    NM -.-> NL
    NM -.-> ND
    NM -.-> NG
    NM -.-> SNL
    NM -.-> SND

    GB --> CDL
    GB --> CNTY
    GB --> PSP
    GB --> PAL
    GB --> DP

    GDC --> GB
    GDC --> CDL
    GDC --> SHL
    GDC --> ORC
    GDC --> DOV
    GDC --> DLO
    GDC --> PSP
    GDC --> PAL
    GDC --> DP
    GDC --> OD

    GWC --> GB
    GWC --> GDC
    GWC --> CDL
    GWC --> SDL
    GWC --> ORC
    GWC --> PSP
    GWC --> PAL
    GWC --> DP
    GWC --> OD

    FS --> GB
    FS --> GDC
    FS --> TBV
    FB --> FS
    FR --> FS

    DLO --> CDL
    DLO --> SHL
    DLO --> ORC
    DLO --> DOV
    SHL --> ORC
    DOV --> ORC
    CDL --> DP

    LP --> PAL
    NL --> PAL
    ND --> PAL
    NG --> OD
    SND --> SNL
    SNL --> PAL
    NRS --> ND
    NRS --> PAL
    RNM --> NM
```

### 3. 数据持久化与外部平台交互位置速查

| 交互类型 | 负责模块与关键函数 | 实际落盘目录 / 外部系统 |
| :--- | :--- | :--- |
| **空气质量平台登录与会话** | `login_portal.py::perform_login` / `save_state_atomically` | `private/storage_state.json`（Playwright 会话） |
| **省噪声平台登录与会话** | `noise_briefing/noise_login.py::main` | `noise_briefing/private/noise_storage_state.json` |
| **跨进程平台访问锁** | `platform_access_lock.py::platform_access` / `platform_locked` | `private/platform_access_locks/*.lock`（保证空气三任务底层串行、噪声并行） |
| **空气质量长期台账（JSON + Excel 视图）** | `city_daily_ledger.py`、`county_daily_ledger.py`、`station_daily_ledger.py`、`station_hourly_ledger.py` | `空气质量数据台账/系统台账/*.json` + `chart_runtime/ledger_export_runtime/*.mjs` 导出的年度 `.xlsx` |
| **官方报表本地缓存索引** | `official_report_cache.py::acquire_official_report` / `save_report_cache_index` | `长期数据缓存/每日五图/`、`长期数据缓存/每周七图/` |
| **每日/每周/噪声出图与模板渲染** | `generate_daily_charts.py::run_builder` / `run_native_excel_update`、`noise_generate.py::run_excel_updater` | `每日图表归档/`、`每周图表归档/`、`噪声每日图表归档/`（调用 `.mjs` / `.ps1` / Excel/WPS） |
| **气象抓取与百炼 VLM/LLM 预报** | `forecast_system.py::capture_weather`、`fetch_*`、`test_bailian_vision.py::call_vision` | `forecast_data/`、Weather.com / AccuWeather / Open-Meteo / 阿里云百炼 API |

---

## 二、典型业务流程调用图（源码核实）

> 以下 5 条核心链路中，实线均经源码核实，虚线标明子进程、线程回调或跨语言脚本边界。

### 1. 统一下载中心并行与串行兜底流程（`download_center.py`）

```mermaid
flowchart TD
    EXT["briefing_launcher.py:535 / MAINTENANCE.bat:49"] -.->|"subprocess: python -X utf8 download_center.py"| MAIN["download_center.py::main (L284)"]
    MAIN --> MENU["show_menu (L257)"]
    MAIN --> ASK["ask_report_date (L47) -> report_date"]
    MAIN --> DISP["_dispatch_menu_choice(choice, report_date) (L276)"]
    DISP -->|"单选 1~4"| CMD1["build_commands(report_date) (L64)"]
    DISP -->|"单选 1~4"| VIS1["run_visible (L114)"]
    DISP -->|"选 5"| PAR["run_parallel(report_date) (L230)"]
    PAR --> CMD2["build_commands(report_date) (L64)"]
    PAR --> R1["_run_first_round_parallel (L146)"]
    PAR --> R2["_retry_failed_tasks (L184)"]
    PAR --> PF["_print_final_summary (L211)"]
    R1 -.->|"ThreadPoolExecutor(3)"| LOGGED["_run_logged (L124)"]
    R1 -->|"主线程前台"| VIS2["run_visible('噪声数据', ...) (L114)"]
    R2 -->|"失败项串行重试"| VIS3["run_visible('{label}串行重试', ...) (L114)"]
    LOGGED --> ENV1["build_subprocess_env (L58)"]
    VIS1 --> ENV2["build_subprocess_env (L58)"]
    LOGGED -.->|"subprocess.run (--download-only)"| SUB_AIR["generate_briefing.py / generate_daily_charts.py / generate_weekly_charts.py"]
    VIS2 -.->|"subprocess.run (--download-only)"| SUB_NOISE["noise_briefing/noise_menu.py"]
```

### 2. 每日五图端到端数据与台账流（`generate_daily_charts.py`）

```mermaid
flowchart TD
    CLI["generate_daily_charts.py::main (L3640)"] --> PARSE["parse_args (L203)"]
    CLI --> RUN["run(args) (L3581)"]
    RUN --> DIR["new_run_directory(output_root, output_date) (L2408)"]
    RUN -->|"默认在线模式"| LIVE["build_live_payload (L2991)"]
    RUN -->|"--ledger-only 离线模式"| LEDGER_ONLY["build_ledger_only_payload (L3425)"]

    LIVE --> CDL_LOAD["city_daily_ledger::load_ledger / missing_dates / merge_source / materialize / save_ledger"]
    LIVE --> DL_CITY["generate_briefing::download_city_daily_data (L294)"]
    LIVE --> DL_RPT["download_text_report (L1813, @platform_locked)"]
    LIVE --> SHL_ACQ["station_hourly_ledger::acquire_four_station_hourly_window (L941)"]
    LIVE --> ORC_ACQ["official_report_cache::acquire_official_report (L200)"]
    LIVE --> PAYLOAD["build_payload_from_prepared_daily_data (L2831)"]

    LEDGER_ONLY --> DLO["daily_ledger_only::load_ledger_only_materials (L65)"]
    DLO --> CDL_LOAD2["city_daily_ledger::load_ledger / import_excel_manual_overrides / materialize"]
    DLO --> SHL_OFF["station_hourly_ledger::get_hourly_payload_offline (L799)"]
    DLO --> ORC_GET["official_report_cache::get_cached_official_report (L150)"]
    LEDGER_ONLY --> PAYLOAD

    RUN --> DIFF["write_jingdezhen_ganzhou_pm25_difference (L941)"]
    RUN --> MANI["write_manifest (L3528)"]
    RUN -->|"--download-only (L3617) 提前返回"| DL_DONE["写 仅下载完成.txt 并返回 run_dir"]
    RUN -->|"常规模式"| BUILDER["run_builder (L2449)"]
    RUN -->|"--manual-screenshot"| NATIVE["run_native_excel_update (L2488)"]
    BUILDER -.->|"Node 子进程"| MJS["chart_runtime/build_daily_charts.mjs"]
    NATIVE -.->|"PowerShell 子进程"| PS1["chart_runtime/update_excel_native.ps1"]
    RUN --> CROP["crop_rendered_pngs / crop_ranking_pngs (L2794/L2780)"]
    CLI --> OPEN["output_directory::open_output_directory (L16)"]
```

### 3. 空气质量简报主流程（`generate_briefing.py`）

```mermaid
flowchart TD
    MAIN["generate_briefing.py::main (L1283)"] --> PARSE["parse_args (L140)"]
    MAIN --> RUN["run(args) (L1046)"]
    RUN --> PERIOD["current_year_source_periods (L817) -> pollutant_source_policy::split_reviewed_and_raw_periods"]
    RUN --> LOAD["city_daily_ledger::load_ledger / missing_dates / monthly_review_refresh_required"]
    RUN -->|"台账缺失时"| DLC["download_city_daily_data (L294, @platform_locked)"]
    RUN --> MERGE["city_daily_ledger::merge_source / save_ledger / export_excel_view"]
    RUN --> MAT["city_daily_ledger::materialize / apply_manual_corrections"]
    RUN --> DL_CNTY["download_county_daily_data (L437, @platform_locked)"]
    RUN --> CNTY_UPD["county_daily_ledger::update_county_ledger (L21)"]
    RUN --> CALC["calculate_summaries (L846) -> list[CitySummary]"]
    RUN --> TEXT["make_sentence / make_county_section / make_full_text (L926-954)"]
    RUN --> WRITE["write_results (L958)"]
```

### 4. 省噪声日报流水线（`noise_briefing/`）

```mermaid
flowchart TD
    NM["noise_menu.py::main (L642)"] -->|"--download-only / 菜单[1]"| PREP["run_download_and_prepare (L479)"]
    PREP --> DL_WRAP["download_audit_data (L297)"]
    DL_WRAP -.->|"subprocess: noise_download.py"| ND["noise_download.py::main (L998, @platform_locked)"]
    ND --> AUTH["authenticated (L139)"]
    ND --> DL_TASKS["download_recent_station_days / download_weekly_compliance_ranges / download_assessment_* / download_functional_year"]
    PREP --> STAT_WRAP["prepare_status_records (L361)"]
    STAT_WRAP -.->|"subprocess: noise_generate.py --status-only"| NG["noise_generate.py::main (L805)"]
    PREP --> SYNC["update_persistent_noise_records (L402)"]
    SYNC -.->|"Node 子进程"| SYNC_MJS["chart_runtime/noise_calendar_builder/*.mjs"]
    NM -->|"菜单[2] 生成三图"| GEN_WRAP["generate_three_images (L321)"]
    GEN_WRAP -.->|"subprocess: noise_generate.py"| NG
    NG --> PAY["week_payload / annual_payload / assessment_payload (L665-737)"]
    NG --> EXL["run_excel_updater (L314)"]
    EXL -.->|"PowerShell 子进程"| PS["noise_briefing/update_noise_template.ps1"]
    NG --> VAL["validate_final_artifacts (L291)"]
    NG --> OPEN["output_directory::open_output_directory (L16)"]
```

### 5. 空气质量预测晚间基准流程（`forecast_system.py`）

```mermaid
flowchart TD
    MAIN["forecast_system.py::main (L6800)"] --> PARSER["parser (L6746)"]
    MAIN -->|"subcommand=evening"| EVE["run_evening(args) (L5234)"]
    EVE --> CTX["prepare_evening_pollution_context (L1244)"]
    CTX --> DL_CITY["generate_briefing::download_city_daily_data (L294)"]
    CTX --> DL_HR["generate_daily_charts::download_text_report (L1813)"]
    EVE --> CAP["capture_weather (L2190)"]
    EVE --> VIS["vision_weather (L3226) -> test_bailian_vision::call_vision / extract_json_text"]
    EVE --> OM["apply_open_meteo_prediction_weather (L5279，数值气象源分离)"]
    EVE --> HR_MAT["generate_hourly_weather_material (L5305)"]
    EVE --> PRED["predict_days_from_evening_observations (L3522) -> build_evening_same_day_proxy"]
    EVE --> SAVE["save_immutable_issue (L367) & write_evening_pollution_result (L1064)"]
    EVE --> PROMPT["write_briefing_ai_prompt (L5752) & generate_briefing_preview_with_llm (L5932)"]
```

---

## 三、重要函数详细调用关系（34 个核心枢纽与重点关注对象）

| 函数（位置） | 层次 | 直接 Callers（源码核实） | 直接 Callees / 子进程目标 | 上下游数据交接与副作用 | 测试引用 & 改动关注点 |
| :--- | :---: | :--- | :--- | :--- | :--- |
| **`briefing_launcher.py::main_menu`** ([L989](briefing_launcher.py#L989)) | L1 | `briefing_launcher::main` | `air_briefing_menu`, `noise_briefing`, `weekly_charts`, `daily_full_suite`, `weekly_full_suite`, `login_center`, `advanced_menu` | 接收交互选项，返回退出码；含 `os.system("cls")` 与控制台 I/O | `test_briefing.py`；低风险入口 |
| **`briefing_launcher.py::run_full_suite`** ([L736](briefing_launcher.py#L736)) | L2 | `daily_full_suite`, `weekly_full_suite` | `ensure_air_session`, `generate_*_for_date` (4), `_collect_suite_task` (并发回调), `_execute_suite_task`, `open_output_directory` | 入 `report_date, include_weekly` → 并发跑简报/五图/噪声，按需跑周图 → 返回 `0/3` | `test_briefing.py`, `test_platform_download_scheduling.py`；高影响核心编排 |
| **`briefing_launcher.py::generate_noise_briefing_for_date`** ([L615](briefing_launcher.py#L615)) | L2 | `run_full_suite` | `run_python` → 子进程 `noise_briefing/noise_menu.py --download-only` | 入 `report_date` → 返回 `(returncode, newest_dir)`；名实不符（仅下载刷新） | `test_briefing.py` (5处), `test_platform_download_scheduling.py` (2处)；改名需同步改 7 处 Mock |
| **`download_center.py::main`** ([L284](download_center.py#L284)) | L1 | 外部子进程（`briefing_launcher:536`, `MAINTENANCE.bat:49`） | `show_menu`, `ask_report_date`, `_dispatch_menu_choice` | 交互循环与选项分发；控制台 I/O | 生产 0 处 `import`；`test_download_center.py` |
| **`download_center.py::build_commands`** ([L64](download_center.py#L64)) | L3 | `download_center::_dispatch_menu_choice`, `download_center::run_parallel` | 无直接 Python 调用；拼装 4 个子进程 CLI 列表（`--date cutoff` + `--report-date report_date`） | 纯函数，入 `report_date: date` → 出 `dict[str, list[str]]` | `test_download_center.py`, `test_platform_download_scheduling.py:153`（Mock） |
| **`download_center.py::run_parallel`** ([L230](download_center.py#L230)) | L2 | `download_center::_dispatch_menu_choice` | `build_commands`, `_run_first_round_parallel`, `_retry_failed_tasks`, `_print_final_summary` | 主线编排（建日志目录、3阶段接力、返回 `EXIT_OK`/`EXIT_TASK_FAILED`） | `test_download_center.py`, `test_platform_download_scheduling.py` |
| **`download_center.py::run_visible`** ([L114](download_center.py#L114)) | L5 | `download_center::_dispatch_menu_choice`, `_run_first_round_parallel`, `_retry_failed_tasks` | `build_subprocess_env`, `subprocess.run` | 前台执行命令并返回退出码；子进程 + 控制台输出 | 两处测试文件共 Mock 4 次；建议保留名称 |
| **`daily_briefing_lite.py::generate_daily_charts`** ([L108](daily_briefing_lite.py#L108)) | L2 | `daily_briefing_lite::main_menu`, `run_daily_suite` | `run_python` → 子进程 `generate_daily_charts.py --report-date ...` | 已传 `--report-date`，下游默认推导 `target_date = publication_date - 1`（**非功能缺陷**，仅显式传参风格差异） | 仅本模块内部 |
| **`generate_briefing.py::run`** ([L1046](generate_briefing.py#L1046)) | L2 | `generate_briefing::main` | `city_daily_ledger.*` (9), `county_daily_ledger::update_county_ledger`, `download_city_daily_data`, `download_county_daily_data`, `calculate_summaries`, `write_results` | 入 `args` → 返回 `(full_text, output_dir)`；写台账、下载、写报告 | `test_briefing.py`；核心主干 |
| **`generate_briefing.py::download_city_daily_data`** ([L294](generate_briefing.py#L294)) | L5 | **跨模块 3 处**：`generate_briefing::run`, `generate_daily_charts::build_live_payload`, `forecast_system::prepare_evening_pollution_context` | `validate_portal_page`, `validate_export_url`, Playwright 下载；装饰器 `@platform_locked(AIR_PLATFORM)` | 入日期区间与会话路径 → 返回 `(xls_path, stations)`；网络+锁+文件 | `test_briefing.py`, `test_daily_local_reuse.py`, `test_weekly_charts.py` |
| **`generate_briefing.py::calculate_summaries`** ([L846](generate_briefing.py#L846)) | L3 | `generate_briefing::run` | `round_pm25_mean`, `round_excel_one`, `rank_eq` | 纯函数，入 `dict[str, list[Observation]]` → 出 `list[CitySummary]` | `test_briefing.py`；正面典范 |
| **`generate_daily_charts.py::run`** ([L3581](generate_daily_charts.py#L3581)) | L2 | `generate_daily_charts::main` | `new_run_directory`, `build_live_payload` / `build_ledger_only_payload` / `payload_from_sample`, `write_manifest`, `run_builder` / `run_native_excel_update`, `crop_rendered_pngs` | 把 `--report-date` 映射为 `output_date`/`policy_date`，`--date` 映射为 `target_date`；`--download-only` 提前返回 `run_dir` | `test_daily_charts.py`, `test_daily_local_reuse.py` |
| **`generate_daily_charts.py::build_live_payload`** ([L2991](generate_daily_charts.py#L2991)) | L2 | `generate_daily_charts::run` | 29 个函数（`city_daily_ledger.*`, `station_hourly_ledger::acquire_*`, `official_report_cache::acquire_*`, `download_city_daily_data`, `download_text_report`, `build_payload_from_prepared_daily_data`） | 432 行编排，回调传 `parse_dust_accumulation` → 返回 `出图数据.json` 载荷 dict | `test_daily_charts.py`, `test_daily_local_reuse.py` |
| **`generate_daily_charts.py::download_text_report`** ([L1813](generate_daily_charts.py#L1813)) | L5 | **跨模块**：`generate_daily_charts::build_live_payload`, `forecast_system::prepare_evening_pollution_context`（及 `generate_weekly_charts` 导入） | `_open_authenticated_context`, `_find_report_scope`, `_query_and_export`；`@platform_locked(AIR_PLATFORM)` | 18 个关键字参数，下载 `.xls` 报表 → 返回 `Path` | 14 处引用；建议保留名称 |
| **`generate_daily_charts.py::crop_rendered_pngs`** ([L2794](generate_daily_charts.py#L2794)) | L3/L5 | `generate_daily_charts::run` (L3636 传入 `output_date`) | `crop_ranking_pngs` | 裁剪 PNG；参数名 `target_date` 与实际传入 `output_date` 不一致（同文件 `new_run_directory` L2408 同理） | `test_daily_charts.py` (位置传参)；**第一梯队低风险命名修正** |
| **`generate_weekly_charts.py::download_payload`** ([L1712](generate_weekly_charts.py#L1712)) | L2 | `generate_weekly_charts::main` | 32 个函数 + 7 个控制流内嵌套下载/校验闭包 | 537 行编排，含 `existing_only=True` 离线分支；返回周图 payload dict | `test_weekly_charts.py` |
| **`generate_weekly_charts.py::validate_station_week_file`** ([L549](generate_weekly_charts.py#L549)) | L3 | 2 个嵌套校验闭包（`valid_station_week_cache`, `is_valid`） | `parse_station_daily`, `build_station_week_payload` | 标注 `-> bool` 但只返 `True` 或抛异常 | `test_weekly_charts.py` (3处) |
| **`city_daily_ledger.py::load_ledger`** ([L40](city_daily_ledger.py#L40)) | L4 | **跨模块 4 处**：`daily_ledger_only`, `generate_briefing`, `generate_daily_charts`, `generate_weekly_charts` | `new_ledger` | 读 JSON 台账并补默认字段；文件读 | `test_data_ledgers.py`, `test_daily_local_reuse.py`, `test_weekly_charts.py` |
| **`city_daily_ledger.py::merge_source`** ([L106](city_daily_ledger.py#L106)) | L4 | **跨模块 3 处**：`generate_briefing`, `generate_daily_charts`, `generate_weekly_charts` | `_normalized_values`, `record_pending_monthly_review` | **原地修改 `ledger`** 并记录 `change_history`，返回统计 dict | `test_data_ledgers.py`, `test_weekly_charts.py` |
| **`city_daily_ledger.py::missing_dates`** ([L172](city_daily_ledger.py#L172)) | L4 | **跨模块 3 处**：`generate_briefing`, `generate_daily_charts`, `generate_weekly_charts`（共 13 处引用） | 无 | 纯查询，返回缺失 `list[date]`；**已确认隐患**：`cities: Iterable[str]` 在日期循环中重复遍历会耗尽生成器 | **第一梯队高防错修复对象**（保留名称，改 `Sequence[str]` + `tuple(cities)`） |
| **`city_daily_ledger.py::materialize`** ([L251](city_daily_ledger.py#L251)) | L4 | **跨模块 4 处**：`daily_ledger_only`, `generate_briefing`, `generate_daily_charts`, `generate_weekly_charts` | 无 | 纯物化：`day >= raw_start` 用 `raw`，之前用 `reviewed`，返回深拷贝 | `test_data_ledgers.py`, `test_daily_local_reuse.py`；保留名称 |
| **`daily_ledger_only.py::load_ledger_only_materials`** ([L65](daily_ledger_only.py#L65)) | L4 | `generate_daily_charts::build_ledger_only_payload` | `city_daily_ledger.*` (3), `station_hourly_ledger.*` (3), `official_report_cache::get_cached_official_report`, `daily_official_validators::validate_dust_reference_export` | 17 关键字参数；内含调 Node 导入手工表副作用；返回 8 键 dict | `test_daily_local_reuse.py` |
| **`station_hourly_ledger.py::acquire_four_station_hourly_window`** ([L941](station_hourly_ledger.py#L941)) | L4 | `generate_daily_charts::build_live_payload` | `load_hourly_ledger`, `bootstrap_hourly_ledger_from_archives`, `import_manual_hourly_exports`, `hourly_window_status`, `import_four_station_official_export`, `build_hourly_payload_from_ledger` | 先扫描历史与手工目录并更新台账，缺失时调用 `downloader` 回调 → 返回 3 元组 `(Path, payload, meta)` | `test_daily_local_reuse.py` |
| **`official_report_cache.py::acquire_official_report`** ([L200](official_report_cache.py#L200)) & **`_cached_entry`** ([L131](official_report_cache.py#L131)) | L4 | **跨模块 2 处**：`generate_daily_charts::build_live_payload`, `generate_weekly_charts::download_payload` | `report_request_key`, `_cached_entry`, `_historical_candidates`, `register_official_report` + 动态回调 `validator`/`downloader` | **已确认潜在运行缺陷**：L145/L268 仅捕获 `(OSError, OfficialReportCacheError, ValueError)`，未捕获周图/日图校验器抛出的 `WeeklyChartError`/`DailyChartError`（`RuntimeError` 子类），缓存损坏时会崩溃而非回退重下 | `test_daily_local_reuse.py`, `test_weekly_charts.py`；**第一梯队高防错修复对象** |
| **`pollutant_source_policy.py::split_reviewed_and_raw_periods`** ([L12](pollutant_source_policy.py#L12)) | L3 | **跨模块**：`generate_weekly_charts` (3处)、`generate_briefing`、`generate_daily_charts` | 无（纯函数） | 按“每月 10 日切换上月为审核值”拆分 `(reviewed_period, raw_period)` | 核心口径单一事实来源，正面典范 |
| **`platform_access_lock.py::platform_access`** ([L81](platform_access_lock.py#L81)) | L5 | `source_noise_login::authenticated_source_context`, `platform_locked` 装饰器闭包（被 8 个模块使用） | `_depths`, `_lock_root`, `_try_lock`, `_unlock` | 跨线程可重入 + 跨进程 OS 文件锁；向 `stdout` 打印等待日志 | `test_platform_access_lock.py`, `test_platform_download_scheduling.py` |
| **`output_directory.py::open_output_directory`** ([L16](output_directory.py#L16)) | L5 | **跨模块 5 处**：`briefing_launcher`, `daily_briefing_lite`, `generate_daily_charts`, `generate_weekly_charts`, `noise_generate` | 无（`os.startfile` / `explorer.exe`） | 响应 `SUPPRESS_AUTO_OPEN_ENV`，永不抛异常，返回 `bool` | 6 个测试文件引用；全仓复用度最高 |
| **`login_portal.py::main`** ([L717](login_portal.py#L717)) | L1/L5 | 子进程（`run_login.ps1`, `briefing_launcher::check_air_session`） | `parse_args`, `load_config`, `launch_browser`, `verify_saved_state`, `perform_login`, `probe_captcha`；`@platform_locked(AIR_PLATFORM)` | **第一梯队**：`@platform_locked` 挂在 `main()` 导致 `--help` 也抢锁（同类项：`noise_download.py:997`、`noise_login.py:233`、`download_noise_rate_samples.py:57`） | 下沉锁至参数校验后 |
| **`noise_briefing/noise_menu.py::run_download_and_prepare`** ([L479](noise_briefing/noise_menu.py#L479)) | L2 | `noise_menu::main`, `noise_menu::run_download_only` | `ask_report_date`, `make_run_folder`, `download_audit_data`（子进程）, `prepare_status_records`（子进程）, `update_persistent_noise_records`（Node 子进程） | 串起噪声下载 + 状态准备 + Node 持久化台账同步 | `test_noise_pipeline.py` |
| **`noise_briefing/noise_download.py::main`** ([L998](noise_briefing/noise_download.py#L998)) | L1/L2 | 子进程（`noise_menu::download_audit_data`） | `parse_args`, `require_session`, `make_archive`, `authenticated`, 6 个 `download_*`；`@platform_locked(PROVINCIAL_NOISE_PLATFORM)` | 登录复用并下载 6 类省噪声原始表（同样把 `@platform_locked` 挂在 `main()`） | `test_noise_pipeline.py` |
| **`noise_briefing/noise_generate.py::main`** ([L805](noise_briefing/noise_generate.py#L805)) | L1/L2 | 子进程（`noise_menu::generate_three_images` / `prepare_status_records`） | `parse_args`, `load_persistent_source_map`, `merge_current_station_rows`, `*_payload` (3), `run_excel_updater`, `validate_final_artifacts`, `open_output_directory` | 247 行，生成噪声三图与达标台账 | `test_noise_pipeline.py` |
| **`forecast_system.py::run_evening`** ([L5234](forecast_system.py#L5234)) | L2 | `forecast_system::main` | 34 个函数（`prepare_evening_pollution_context`, `capture_weather`, `vision_weather`, `apply_open_meteo_prediction_weather`, `generate_hourly_weather_material`, `predict_days_from_evening_observations`, `save_immutable_issue` 等） | 362 行晚间基准预测主流程；返回产出目录 `Path` | `test_forecast_system.py`, `test_forecast_exports.py` |
| **`forecast_system.py::run_daily_release`** ([L6367](forecast_system.py#L6367)) | L2 | `forecast_system::run_daily` | 32 个函数（`prepare_evening_pollution_context`, `capture_weather`, `compare_release_to_base`, `write_daily_release_report` 等） | 216 行次日发布预测与偏差复核主流程；返回产出目录 `Path` | `test_forecast_system.py` |
| **`test_bailian_vision.py::extract_json_text`** ([L52](test_bailian_vision.py#L52)) | L3 | **跨模块**：`forecast_system::call_advice_llm`, `generate_briefing_preview_with_llm`, `test_bailian_vision::call_vision` | 无（纯解析 `json.loads`） | 名字含 `_text` 但返回解析后的 Python `object`；所在模块以 `test_` 命名却为生产库 | 第二梯队（需同步改 `forecast_system` 导入） |

---

## 四、静态分析边界与无法确认的调用关系清单

为避免将静态扫描误当成完整运行时调用图，以下严格区分三类关系：

1. **静态直接确认的关系**：同一模块内直接函数调用、`self.method()` 调用、以及跨模块 `from mod import fn` / `import mod; mod.fn()` 调用（已覆盖全部 32 模块、752 个函数，核心链路经源码核实）。
2. **动态、回调、装饰器与子进程关系（已标明）**：
   - 跨进程 Python/Node/PowerShell 调度（见图 1.2 及第 2 节各虚线边）；
   - 线程与并发回调（`download_center::run_parallel`、`briefing_launcher::run_full_suite`、`daily_briefing_lite::run_daily_suite`）；
   - 高阶回调注入（`official_report_cache::acquire_official_report`、`station_hourly_ledger::acquire_four_station_hourly_window`、`daily_official_validators` 的 `structure_parser`）；
   - `@platform_locked(...)` 装饰器包裹（共 8 个函数，其中 4 个位于 `main()` 入口）。
3. **当前仍无法静态确认的事项清单**：
   - 本机外部批处理、桌面快捷方式或 Windows 计划任务对脚本的直接调用；
   - 跨语言 `.mjs` / `.ps1` / Excel VBA 宏对 JSON 键名（如 `出图数据.json`、`heatmap_value`/`quality_flag`、`verity_state`）的反向消费；
   - `getattr(...)` 与 `argparse.Namespace` 运行时动态属性；
   - `tests/` 中 `patch.object(module, "func_name", ...)` 形成的隐式测试拦截点；
   - 未逐行通读的 3 个超大模块内部辅助段的动态可达性。

---

## 五、全量函数索引入口

全部 **32 个模块、752 个函数**（675 顶层 + 29 类方法 + 48 嵌套）的完整行号、签名与源码 Docstring 索引，请查阅独立生成文件：

- 👉 [docs/FUNCTION_INDEX.md](docs/FUNCTION_INDEX.md)
