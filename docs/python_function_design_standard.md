# `jingdezhen_briefing_refactor` Python 函数命名、接口设计与源码导航规范（v2.1 审查修订版）

> **版本说明**：本版基于全部 32 个生产模块（748 个函数）的源码审查以及 [INDEPENDENT_REVIEW.md](../INDEPENDENT_REVIEW.md) 的独立复核意见修订定稿，正式存放于项目工作区 `docs/`。  
> **配套文档**：全项目审查报告与改进清单见 [docs/full_project_function_audit.md](full_project_function_audit.md)；架构总图与调用关系见 [FUNCTION_MAP.md](../FUNCTION_MAP.md)；全量 748 函数索引见 [docs/FUNCTION_INDEX.md](FUNCTION_INDEX.md)。

---

## 一、规范分级：官方要求 vs 业界惯例 vs 本项目约定

1. **Python 官方规范（PEP 8 / PEP 257 / PEP 484 / PEP 585 / PEP 604 / PEP 3102）**：
   - **PEP 8**：函数与参数统一 `snake_case`；模块内部非公开函数以单下划线 `_helper` 开头。
   - **PEP 257**：公开模块与核心函数建议写 docstring（说明“做什么”）；考虑到本项目为中文/双语业务代码，**允许使用清晰的中文陈述句或英文祈使句**，不机械套用英文祈使句格式。
   - **PEP 484 / 585 / 604**：使用现代内置泛型与联合类型 `dict[str, list[str]]`、`Path | None`。
   - **PEP 3102**：仅定义 `*` 仅限关键字参数语法；何时强制使用 `*` 属于下述“本项目工程约定”，而非官方语法强制要求。
2. **业界广泛惯例（Google Python Style Guide 及主流工程实践）**：
   - 动词开头表达动作，避免无意义缩写与可变默认参数。
   - 命令-查询分离意识：有外部 I/O、网络或原地修改的函数应从名称与文档中一眼可见。
   - 超长函数与超宽参数列表作为“思考是否拆分或分组”的信号，而非机械红线。
   - **显式优于隐式（PEP 20）**：通过参数传依赖、通过返回值交接数据，避免闭包隐式修改外层字典。
3. **本项目专属约定（结合 32 模块真实痛点制定）**：
   - **按真实业务口径区分日期参数**，禁止把不同业务语义的日期强行合并为一个名字。
   - **CLI 入口与锁位置规范**：`parse_args(argv=None)` + `main(argv=None) -> int`；`@platform_locked` 仅包裹实际访问外部平台的步骤，不挂在 `main()` 入口。
   - **新模块优先对齐台账与前缀词典**，存量稳定模块遵循“童子军原则”，不为了整齐做无收益的批量改名。

---

## 二、项目级函数命名词典

### 1. 推荐动词前缀表（适用于新增代码与重构区域）

| 推荐前缀 | 精确语义 | 典型副作用 | 本项目正面示例 | 应避免的反例 |
| :--- | :--- | :--- | :--- | :--- |
| `load_` | 从磁盘读取并反序列化为业务台账/配置/对象 | 文件读 | `load_ledger()`、`load_config()`、`load_settings()` | 不要在 `load_*` 内隐藏写盘/Node 导入或清除环境变量（如 `daily_ledger_only.py:65`、`login_portal.py:154`） |
| `read_` | 读取原始文本、Excel 矩阵、原始行或用户输入 | 文件/控制台读 | `read_xls_matrix()`、`read_json()` | 存量 `generate_briefing.read_*` 返回 dataclass 属于历史合理写法，**不强行改名**；新模块再参考 `load_`/`read_` 区分 |
| `save_` | 将持久化业务状态/台账/会话存回磁盘（通常含原子替换） | 文件写（原子） | `save_ledger()`、`save_state_atomically()` | 需在 docstring 注明是否更新 `updated_at` |
| `write_` | 写出具体产物文件（日志、清单、报告、Prompt、草稿） | 文件写 | `write_manifest()`、`write_results()` | — |
| `parse_` | **纯解析**：原始文本/Excel/CLI 参数 → 结构化数据 | **无**（纯函数） | `parse_args()`、`parse_city_daily()` | 不应在 `parse_*` 中悄悄写质控 JSON（见 `generate_daily_charts.py:1112`） |
| `build_` | **纯内存组装**：拼装命令、环境变量、Parser、Payload | **无**（纯函数） | `build_parser()`、`build_live_payload()` | 收敛新代码中的纯名词构造（如 `commands`/`parser`/`week_payload`） |
| `create_` | **外部实体/目录创建**：新建运行目录或外部资源 | 文件/资源创建 | `create_run_directory()` | 新代码优先用 `create_`，收敛 `new_`/`make_` |
| `generate_` | 端到端产出面向用户的业务交付物（简报、图表、文档） | 综合 I/O | `generate_short_report_for_date()` | 仅执行 `--download-only` 时不要叫 `generate_*`（见 `briefing_launcher.py:615`） |
| `download_` / `fetch_` | `download_`：拉取远程数据落盘；`fetch_`：拉取远程接口返内存数据 | 网络（+写盘） | `download_city_daily_data()`、`fetch_weather_com_hourly_points()` | 含离线读取与全量组装的流程不宜叫 `download_payload` |
| `acquire_` | **缓存优先 + 在线兜底获取**（先查本地台账/缓存，缺失再下载） | 只读或网络+写 | `acquire_official_report()`、`acquire_four_station_hourly_window()` | 与纯离线 `get_cached_*` / `get_*_offline` 成对使用 |
| `find_` / `get_` | `find_`：搜索检索，可能不存在（返 `None`/空）；`get_`：确定位置或离线读取 | 无或只读 | `find_issues()`、`get_cached_official_report()` | — |
| `validate_` | **规则校验（失败抛异常）** | 无或只读 | `validate_export_url()`、`validate_city_daily_range()` | **禁止**标注 `-> bool` 却永远只返 `True` 或抛异常（见 `generate_weekly_charts.py:549`） |
| `verify_` / `check_` | `verify_`：外部/会话核验返 `bool`；`check_`：检查外部状态返退出码 | 轻度外部只读 | `verify_saved_state() -> bool`、`check_air_session() -> int` | — |
| `is_` / `has_` / `needs_` | **纯布尔谓词**（无副作用，返回 `bool`） | **无** | `is_login_url()`、`has_completed_monthly_review()` | 新代码避免 `*_is_*` 后置写法与无前缀布尔名 |
| `calculate_` / `assess_` / `summarize_` | 纯数值计算 / 综合质量评估 / 聚合统计 | **无**（纯函数） | `calculate_summaries()`、`calculate_noise_rates()` | `summarize_*` 不应悄悄写盘并改全局台账（见 `source_noise_download.py:288`） |
| `merge_` / `apply_` / `record_` / `update_` | 明确提示**状态变更/原地修改** | 内存变更/写盘 | `merge_source()`、`apply_manual_corrections()` | 必须在 docstring 说明“原地修改哪个对象” |
| `run_` | 运行子进程、命令、工作流或 CLI 子命令（统一替代 `execute_`） | 进程/综合副作用 | `run_parallel()`、`run_visible()`、`run_evening()` | — |
| `ensure_` / `ask_` / `show_` | 幂等前置保障 / 控制台询问 / 控制台展示 | 按需/控制台 I/O | `ensure_air_session()`、`ask_report_date()`、`show_menu()` | — |

### 2. 允许保留的合理例外
- 标准入口与协议：`main()`、`run(args)`、`test_*`、上下文管理器、`@property`（如 `SuiteTaskResult.succeeded`、`WeatherDay.temp_mean`）。
- 领域凝练术语：`materialize()`、`pause()`、`kz_filter()`。
- 已有广泛调用且语义清晰的老接口（`run_visible`、`missing_dates`、`download_text_report`、旧菜单入口）：保持稳定，不盲目改名。

---

## 三、函数接口设计规范

### 1. 日期参数业务口径词表（按真实业务语义严格区分，禁止强行合并）

经全仓源码核实，本项目至少存在 **7 类独立业务日期口径**，各自承担不同业务含义，**必须保留独立命名，禁止机械合并为 `target_date`**：

| 标准参数名 | 真实业务含义（源码实证） | 典型使用场景 | 严禁混淆的对象 |
| :--- | :--- | :--- | :--- |
| `report_date: date` | **汇报/发布日期**（日报抬头日、默认归档基准日） | `download_center.py`、`briefing_launcher.py`、`generate_weekly_charts.py`、`noise_briefing/*` | 不等于周截断日或统计日 |
| `target_date: date` | **日度统计截止日**（常规日报场景下为 `report_date - 1天`） | `generate_daily_charts.py`、`city_daily_ledger.py`、`daily_official_validators.py` | **不可**替代周报 `cutoff` 或预测 `run_day` |
| `cutoff` / `cutoff_date: date` | **周报统计截断日**（由 `last_completed_sunday(report_date)` 计算的上周日，周一运行时早 1 天，周二~周日运行时可早 2~7 天） | `generate_weekly_charts.py:476,1720`、`noise_download.py:837` | **不可**等同于 `report_date - 1天` |
| `run_day: date` | **预测当日实时小时采集日**（晚间 17 时预报时 `run_day = reference - 1`，次晨发布预报时 `run_day = reference` 本身） | `forecast_system.py:1244,5239,6390` | **不可**归入 `target_date`（否则会弄反次晨输入日） |
| `output_date: date` | **每日五图归档与图表抬头日**（常规模式=`report_date`，`--sample` 模式下刻意=`target_date`） | `generate_daily_charts.py:2453,2780,3584` | 与 `target_date` 明确区分（如 `crop_rendered_pngs` 形参应对齐为 `output_date`） |
| `policy_date: date` | **审核值/原始值月度切换判断基准日**（每月 10 日切换上月为审核值） | `generate_daily_charts.py:177,2991`、`generate_briefing.py:817` | 仅当与 `report_date` 可能解耦时显式传入 |
| `start_date`, `end_date`, `observation_date`, `as_of_date` | 区间起止日 / 单条观测所属日 / 历史回溯审核基准日 | 各台账、校验与区间下载函数 | 新代码中避免裸 `start`/`end`/`target`/`day` |

> **特别警示**：`forecast_system.py` 内 CLI 参数 `--reference-date` 在 `evening`/`daily`/`draft` 中表示简报发布日，唯独在 `hourly-weather` ([L6788](../forecast_system.py#L6788)) 表示逐小时气象表起始第一天；后续维护该子命令时必须在 help 文案与 docstring 中明确标注，切勿误用。

### 2. 参数、类型注解与反过度设计边界

- **仅限关键字参数（项目约定）**：同类型参数 ≥ 2 个（尤其是多个 `date` 或 `Path`）或总参数 ≥ 4 个时，使用 `*` 强制关键字传参。
- **防迭代器耗尽红线**：凡在循环内被多次遍历的集合参数（如 `cities`、`stations`），必须声明为 `Sequence[str]` 并在入口防御性转 `tuple(...)`，禁止用 `Iterable[str]` 后在嵌套循环里直接遍历。
- **反过度设计边界**：
  - 不强行把已全部使用 `*` 关键字传参的稳定内部函数（如 `daily_ledger_only.py:65`）拆成 15+ 字段的配置 dataclass，避免增加跳转成本；仅在**多处重复传递同一组参数**时再聚合为 `@dataclass(frozen=True)`。
  - 动态键映射（如 `{任务名: 命令列表}`）与直接面向 `json.dumps` / `.mjs` 的载荷字典继续使用 `dict`；仅固定字段的内部业务结果（3~8 字段，跨函数读取）优先用 `@dataclass(frozen=True)`。
- **校验器异常契约**：凡接收外部 `validator` 回调的缓存/复用组件（如 `official_report_cache.py`），必须在 docstring 中明确约定“校验失败应抛哪些异常类”，并确保捕获范围覆盖业务自定义异常（或统一校验异常基类），防止缓存损坏时直接崩溃而非回退重下。

### 3. CLI 入口与平台锁规范
- 新 CLI 模块统一提供 `build_parser()` + `parse_args(argv=None)` + `main(argv=None) -> int`。
- `@platform_locked(...)` 严禁挂在 `main()` 入口，必须下沉到参数解析校验之后的实际平台访问函数或上下文块内。
- 浏览器会话生命周期优先使用 `@contextmanager`（参考 `source_noise_login.py:219`）。

---

## 四、源码导航规范（实用指南，非强制格式）

1. **查阅顺序**：先看根目录 [FUNCTION_MAP.md](../FUNCTION_MAP.md) 的模块总图与 5 条核心流程图定位层次与上下游，再按需在 [docs/FUNCTION_INDEX.md](FUNCTION_INDEX.md) 中 `Ctrl+F` 查具体行号。
2. **新模块推荐结构**：模块 docstring（说明职责与上下游）→ 常量/异常/模型 → 底层私有辅助 → 核心业务/台账函数 → 流程编排 → CLI 入口（对已有稳定大模块不强行重排）。
3. **跨模块边界纪律**：禁止跨模块导入 `_` 开头的私有函数（如 `generate_weekly_charts.py:50-51`）；禁止用 `test_` 命名被生产代码导入的库模块（如 `test_bailian_vision.py`）。
