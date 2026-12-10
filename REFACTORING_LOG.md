# 重构实践日志（Refactoring Log）

## 一、环境初始化基线（Phase 0 完成）

- **完成日期**：2026-12-10
- **源项目锚点**：`jingdezhen_briefing_login`（`main@45e32cb`，只读迁移，未作任何修改）
- **Git 基线**：
  - `b9b5431`（tag: `v0-baseline`）：初始软件本体迁入（136 个文件 + `.gitignore`，含现行业务源码、启动器、运行模板、`chart_runtime` 脚本、`docs/` 软件工程文档及 `tests/`）
  - `cf221fb`：补迁运行期规则模板 `提示词模板/`（3 个 `.txt` 文件：`基础简报提示词模板.txt`、`历史匹配管控建议提示词模板.txt`、`README.txt`）
- **独立运行环境**：
  - Python：独立 `.venv`（Python 3.12.14 / pip 25.0.1），采用 P3 方案复制 `site-packages`（保留新环境 `Scripts/` 与 `pyvenv.cfg`），9 个项目第三方库导入正常且完全隔离。
  - Node.js：采用 N2 方案独立复制 `chart_runtime/node_modules/`（7,908 个文件 / 305.83 MB），`@oai/artifact-tool` 等模块从本工作区正常解析，0 条回指原项目路径引用。
  - 隔离边界：未迁入 `private/`、`noise_briefing/private/`、真实历史归档、生产台账及 `forecast_data/advice_library.json`。

---

## 二、最终初始化全量测试基线

- **执行命令**：
  ```powershell
  .\.venv\Scripts\python.exe -m unittest discover -s tests -t . -p "test_*.py" -v
  ```
- **执行结果**：`Ran 290 tests in 14.073s` / `FAILED (failures=4, errors=31)`，退出码 `1`
- **通过情况**：
  - **13 / 16 个测试文件全部通过**（`test_forecast_exports.py` 补迁 `提示词模板/` 后已恢复 **21/21 通过**）。
  - 共 **256 个**测试方法显示通过（其中 **255 个真实通过**，1 个为下述假通过）。
  - 共 **34 个**测试方法未通过（含 1 个双 `subTest` 用例，共产生 **35 条**异常记录：`4 FAIL + 31 ERROR`）。

---

## 三、后续待研究事项（Initialization Backlog）

以下问题在本阶段仅记录，留待后续独立专题处理：

1. **`test_daily_local_reuse.py`（25 个方法未通过 + 1 个假通过）**：
   - 未通过的 25 个方法（`23 ERROR + 2 FAIL`，26 条异常记录）依赖未迁入的 `每日图表归档/`、`历史归档/`、`空气质量数据台账/` 与 `每日图表人工质控修正.json`。
   - **假通过问题**：`DustReferenceCacheTests.test_reference_with_wrong_requested_period_is_rejected` 在缺少 `REAL_REFERENCE` 文件时，因 `is_official_xls()` 先行抛出 `DailyOfficialValidationError` 而恰好命中 `assertRaises`，属于因缺文件导致的假通过（false positive），并未真正测到“区间不符校验”。
2. **`test_weekly_charts.py`（8 个方法未通过）**：
   - 8 个方法（`7 ERROR + 1 FAIL`）依赖未迁入的 `每周图表归档/2026-08-24/20260824_080039/原始数据/` 样本。
3. **`test_forecast_system.py`（1 个方法未通过）**：
   - `ForecastSystemTests.test_control_advice_keeps_local_key_industries` 失败（`AssertionError: [] is not true`），因未迁入衍生业务库 `forecast_data/advice_library.json`（业务代码本身支持安全降级，但该用例隐式依赖默认路径非空）。
4. **已知工程债务（本阶段只记不改）**：
   - `forecast_system.py` 内置兜底提示词（写“四块……不要增加第五部分”）已与外部权威模板 `提示词模板/基础简报提示词模板.txt`（“最终只输出五部分”）发生漂移；
   - `requirements.txt` 缺少显式声明直接导入的 `numpy`；
   - `chart_runtime/` 缺少 `package.json` 且依赖私有包 `@oai/artifact-tool`，Node 依赖暂无法通过包管理器从零重建。
