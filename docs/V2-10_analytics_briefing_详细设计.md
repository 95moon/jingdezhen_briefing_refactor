# V2-10 详细设计：简报纯计算迁入 `jingdezhen_air/analytics/briefing_metrics.py`

## 一、基线与阶段边界

- 仓库：`jingdezhen_briefing_refactor/`；分支 `v2-project`；HEAD `3185262`（只读执行 `git branch --show-current`、`git rev-parse --short HEAD` 核对）。
- 本阶段只做只读摸底与设计稿，不修改任何业务源码、`tests/`，不执行任何 Git 写操作；唯一新增文件为本设计稿。

| 目标文件 | 当前行数 | SHA-256 | 前缀核对 |
| :--- | :---: | :--- | :---: |
| `jingdezhen_air/workflows/briefing.py` | 664 | `78556fd4c57f0cc41036077718dd1f490a4060fd552dfe59afed040aa934e124` | 78556FD4，一致 |

- 目标：新建纯计算子包 `jingdezhen_air/analytics/`（`__init__.py` + `briefing_metrics.py`），把 `briefing.py` 中的统计计算与文案拼装共 11 个符号迁入 `briefing_metrics.py`；`briefing.py` 从新模块重新导入全部迁出符号，保留旧模块属性与根入口转发行为。
- 边界：不动 `workflows/weekly_charts.py`、`daily_charts.py`、`portal/*`、`storage/*`、`config/*`、根目录兼容入口（`generate_briefing.py` 6 行转发入口自动取到重导出名称）。

## 二、搬迁符号精确行号与依赖处理

### 2.1 符号清单（`workflows/briefing.py`，用户给出的行号与实际相差 1～4 行，以下为实测）

| 符号 | 改前行号 | 行数 | 说明 |
| :--- | :--- | :---: | :--- |
| `@dataclass CitySummary` | L107–L130 | 24 | 城市简报统计结果数据类，15 个字段与默认值保持原样 |
| `rank_eq` | L180–L184 | 5 | Excel RANK.EQ 并列同名次、后续留空档 |
| `round_pm25_mean` | L187–L193 | 7 | `Decimal` + `ROUND_HALF_EVEN` 五成双修约到 1 位 |
| `round_excel_one` | L196–L198 | 3 | `Decimal` + `ROUND_HALF_UP` 复现 Excel ROUND |
| `aqi_category` | L201–L213 | 13 | AQI→空气等级（50/100/150/200/300 分档） |
| `current_year_source_periods` | L299–L311 | 13 | 调用 `split_reviewed_and_raw_periods` 返回（审核段, 原始段） |
| `calculate_summaries` | L315–L389 | 75 | 核对 11 个设区市覆盖与重复日期，计算指标后做省内排名 |
| `format_concentration` | L393–L395 | 3 | 整数浓度去小数、否则 `:g` 格式 |
| `format_city_recap_sentence` | L398–L407 | 10 | 拼装“一、空气质量回顾”中的城市整句 |
| `make_county_section` | L410–L417 | 8 | 拼装“二、昨日PM2.5县（市、区）排名”段 |
| `build_recap_and_county_text` | L420–L422 | 3 | 合并城市回顾句与区县段 |

- 搬迁时按规范补齐中文 docstring（参数/返回/真实样本）、`# ── X/N ... ──` 步骤标记与行内注释前 2 空格；不改字段名、默认值、异常类型与提示文案、计算口径与修约方式。

### 2.2 依赖处理表

| 依赖 | 来源 | 使用方 | 处理方式 |
| :--- | :--- | :--- | :--- |
| `CITY_NAMES` | `portal/parsers.py` | `calculate_summaries` | 新模块从 `jingdezhen_air.portal.parsers` 导入 |
| `BriefingError` | `portal/parsers.py` L30 | `calculate_summaries` | 同上；仍是同一异常类对象 |
| `Observation` | `portal/parsers.py` | `calculate_summaries` 类型标注与字段读取 | 同上（仅作类型与纯数据对象） |
| `CountySummary` | `portal/parsers.py` | `make_county_section`、`build_recap_and_county_text` | 同上 |
| `split_reviewed_and_raw_periods` | `config/policy.py` L11 | `current_year_source_periods` | 新模块从 `jingdezhen_air.config.policy` 导入；`briefing.py` 迁移后不再使用，可删此导入 |
| 标准库 `collections.defaultdict`、`dataclasses.dataclass`、`datetime.date`、`decimal.Decimal/ROUND_HALF_EVEN/ROUND_HALF_UP`、`typing.Iterable` | 标准库 | 各搬迁函数 | 由新模块自行导入；`briefing.py` 中 `Decimal*`、`Iterable` 仅被搬迁代码使用，迁移后删除；`dataclass` 仅用于 `CitySummary`，保留 `asdict` 用于 `write_results` |
| `CITY_SET`、`COUNTY_TIE_ORDER`、`raw_cutoff_date` | 不参与 | 搬迁代码实际均未使用 | 不导入；`raw_cutoff_date` 在简报中不存在；`COUNTY_TIE_ORDER` 是 `briefing.py` L47 的遗留未用导入 |

### 2.3 `briefing.py` 改后导入清单

```python
from jingdezhen_air.analytics.briefing_metrics import (
    CitySummary, aqi_category, build_recap_and_county_text, calculate_summaries,
    current_year_source_periods, format_city_recap_sentence, format_concentration,
    make_county_section, rank_eq, round_excel_one, round_pm25_mean,
)
```

- 11 个符号全部重新导入，即使 `briefing.py` 自身只直接用到 5 个（`CitySummary`、`calculate_summaries`、`current_year_source_periods`、`format_city_recap_sentence`、`build_recap_and_county_text`），也保留 `aqi_category`、`rank_eq` 等属性以兼容下游与测试。
- `briefing.py` `__all__` 仍为 `["main", "run", "parse_args"]`，不增删。

## 三、依赖方向与 `analytics/__init__.py` 导出清单

改前：
```text
workflows/briefing.py（定义 CitySummary、rank_eq、aqi_category、calculate_summaries 等）
  → config.policy / portal.parsers / portal.downloads / storage.* / common.excel_io / Playwright
下游：weekly_charts.py、forecast_system.py、tests/test_briefing.py → generate_briefing（转发到 briefing）
```

改后：
```text
analytics/briefing_metrics.py → 标准库 + jingdezhen_air.config.policy + jingdezhen_air.portal.parsers
analytics/__init__.py         → analytics.briefing_metrics（重导出 11 个符号）
workflows/briefing.py         → analytics.briefing_metrics（重导出 11 个符号）+ portal.* / config.paths / storage.*
```

- `analytics/` 绝不导入：`jingdezhen_air.workflows.*`、`jingdezhen_air.storage.*`、`portal.downloads`、`portal.access_lock`、Playwright、根目录 `generate_*` 或根目录旧脚本；注释与 docstring 中也不写 `workflows`、`generate_briefing`、`generate_daily_charts` 字样，避免 grep 误命中。
- `analytics/__init__.py` 导出清单（docstring 一句话说明“简报纯计算子包”，并 `from .briefing_metrics import ...` + `__all__` 列出）：`CitySummary`、`aqi_category`、`build_recap_and_county_text`、`calculate_summaries`、`current_year_source_periods`、`format_city_recap_sentence`、`format_concentration`、`make_county_section`、`rank_eq`、`round_excel_one`、`round_pm25_mean`。
- 预期行数：`analytics/briefing_metrics.py` 约 190～220 行；`analytics/__init__.py` 约 18～22 行；`workflows/briefing.py` 664 → 约 525～540 行。
- 附带清理（待确认）：`briefing.py` L28 `from jingdezhen_air.portal.access_lock import AIR_PLATFORM, platform_locked` 在 V2-09 搬迁下载函数后已无任何引用（全仓仅 `briefing.py` 本行出现，测试也未 patch 这两个名称），可顺手删除。

## 四、跨模块与测试影响核查

| 位置 | 当前引用 | 迁移后结果 |
| :--- | :--- | :--- |
| `tests/test_briefing.py` L15–L32 | `from generate_briefing import CitySummary, aqi_category, calculate_summaries, make_county_section, format_city_recap_sentence, rank_eq, current_year_source_periods` | 根入口 `generate_briefing.py` 是 `sys.modules[__name__] = briefing` 转发，`briefing.py` 重导出后名称与对象都在，全部兼容 |
| `tests/test_batch6_shared_rules.py` L33 | `briefing.current_year_source_periods(...)`（`briefing` 即 `generate_briefing`） | 通过重导出属性访问，兼容 |
| `forecast_system.py` L59 | `from generate_briefing import aqi_category` | 兼容，对象仍是同一函数 |
| `jingdezhen_air/workflows/weekly_charts.py` L57–L65 | 从 `workflows.briefing` 导入 `rank_eq` | 兼容；本批建议不改 weekly_charts |
| `jingdezhen_air/workflows/daily_charts.py` L119–L125 | 从 `workflows.briefing` 导入 `CITY_NAMES`、`EXPECTED_NATIONAL_STATION_COUNT`、`BriefingError`、`parse_exported_date`、`parse_number` | 这些符号不搬迁，原样保留，不受影响 |
| `tests/test_v2_portal.py` L20–L53 | patch `generate_briefing.download_city_daily_data` / `download_county_daily_data` | 属 V2-09 桥接范围，与本次无关 |
| 全部 `tests/*.py` 的 `patch` | 扫描 `patch.object` / `patch("...")` 上下文，未发现任何针对上述 11 个符号的 patch | 无需新增桥接；`_PortalPatchBridge` 只转发下载函数，不涉及计算函数 |
| `tests/test_daily_charts.py` D05-2 | 只审计 `daily_charts.py` 源码 docstring | 与新模块无关；但新模块仍按中文文档规范编写 |
| `CitySummary.__module__` | 全测试无 `__module__` 断言 | 变为 `jingdezhen_air.analytics.briefing_metrics` 不影响任何断言 |

- 无循环导入风险：`analytics → config.policy / portal.parsers →（仅标准库）`，`workflows.briefing → analytics` 单向。
- `briefing.py` 中的 `TARGET_COUNTIES`（L48）与 `COUNTY_TIE_ORDER`（L47）在 V2-08 后已无引用（全仓仅 `portal/parsers.py` 内部使用），建议连同 `AIR_PLATFORM/platform_locked` 一起清理，保留与否见第六节决策点。

## 五、验收方案

1. 开工核对：分支 `v2-project`、HEAD `3185262`、`briefing.py` 664 行且 SHA-256 与第一节一致；不一致立即停止。
2. 反向依赖 grep（均须无输出，退出码 1）：
   - `git grep -n "from jingdezhen_air.workflows\|jingdezhen_air.workflows\|generate_briefing\|generate_daily_charts" jingdezhen_air/analytics/`
   - `git grep -n "import workflows\|from jingdezhen_air.workflows" jingdezhen_air/analytics/`
   - `git grep -n "playwright\|storage\|downloads\|access_lock\|generate_" jingdezhen_air/analytics/`
   - `git grep -n "workflows\|generate_" jingdezhen_air/analytics/briefing_metrics.py jingdezhen_air/analytics/__init__.py`
3. 排版检查：`git diff --check jingdezhen_air` 退出码 `0`。
4. 主验收测试（显式 `set PYTHONHASHSEED=0`，`.venv/Scripts/python.exe -m unittest ...`）：
   `tests.test_v2_config tests.test_v2_portal tests.test_v2_storage tests.test_v2_workflows tests.test_data_ledgers tests.test_batch6_shared_rules tests.test_briefing tests.test_daily_charts tests.test_batch8_reliability tests.test_platform_access_lock`
   若确认新增 `tests/test_v2_analytics.py`，一并加入命令。
5. 补充回归：`tests.test_weekly_charts tests.test_daily_local_reuse`（当前基线存在本机缺 `每周图表归档` 样本与旧兼容入口源码断言的既有失败，回执逐项对比失败清单，不得新增本次相关失败）。
6. 身份与导入冒烟：验证 `briefing.CitySummary is analytics.briefing_metrics.CitySummary`、`generate_briefing.calculate_summaries is analytics.briefing_metrics.calculate_summaries`、`from jingdezhen_air.analytics import briefing_metrics` 不触发任何 workflows 模块加载；`briefing.py` 中已无未使用导入名（`AIR_PLATFORM`、`platform_locked`、`COUNTY_TIE_ORDER`、`TARGET_COUNTIES`、`Decimal`、`Iterable`、`split_reviewed_and_raw_periods`、`dataclass`）。
7. 新增单测规划（`tests/test_v2_analytics.py`，建议本批新增约 5 项）：
   - `analytics.briefing_metrics` 导入仅依赖标准库 + config.policy + portal.parsers（可断言 `sys.modules` 或静默导入）；
   - `briefing` 与 `generate_briefing` 的 11 个符号与 `analytics.briefing_metrics` 同名对象 `assertIs` 一致；
   - `CitySummary` 字段顺序/默认值与原定义一致（`dataclasses.fields` + `asdict` 样本）；
   - `rank_eq`、`round_pm25_mean`、`round_excel_one`、`aqi_category` 边界样本（沿用真实数值，如 50/51/100/101、并列排名）；
   - 新模块全部函数/类中文 docstring 且不含省略号与旧禁用词（与 D05-2 同规则）。
8. 停止条件：基线不符、任一反向依赖 grep 有命中、`git diff --check` 非 0、主验收任何非既有失败、`briefing.py` 旧属性丢失或出现循环导入。

## 六、需要用户确认的决策点

1. **是否新增 `tests/test_v2_analytics.py`**：推荐新增（约 5 个用例，覆盖包隔离、同名对象、边界数值与文档规范）；如希望本批完全不碰 `tests/`，则改为仅跑既有测试 + 冒烟脚本。
2. **`analytics/__init__.py` 导出方式**：推荐在 `__init__.py` 直接重导出 11 个符号并写 `__all__`，方便 `from jingdezhen_air.analytics import rank_eq`；也可只保留包 docstring 让调用方都从 `briefing_metrics` 导入。
3. **`briefing.py` 无用导入清理范围**：除搬迁后必然失效的 `decimal`、`typing.Iterable`、`config.policy` 与 `dataclass`（只留 `asdict`）外，是否同意顺手删除已无引用的 `AIR_PLATFORM, platform_locked`（L28）以及 V2-08 遗留未用的 `COUNTY_TIE_ORDER`、`TARGET_COUNTIES`（L47–L48）？推荐全部删除。
4. **`weekly_charts.py` 的 `rank_eq` 导入**：推荐本批不改（继续 `from jingdezhen_air.workflows.briefing import rank_eq` 走重导出），把改动面限制在 `analytics/` 与 `briefing.py`；如希望彻底去掉中转，可在下一批单独改 weekly_charts 的导入行。
5. **搬迁后的函数/类所在模块名变化**：`CitySummary.__module__` 将变为 `jingdezhen_air.analytics.briefing_metrics`（已核对无测试断言该属性）；确认接受。
