# 景德镇简报系统全项目综合修改计划（基于 A / B / C / 收口稿）

> **编制依据**：
> - A 版：`docs/independent_audit_A.md`（Codex 6.3 Astra，A01–A52）
> - B 版：`docs/independent_audit_B.md`（Agy Neon，B-01–B-22 + 10 项保留清单）
> - C 版：`docs/cross_audit_coverage.md`（DS 交叉覆盖矩阵）
> - 综合收口稿：`docs/cross_audit_final.md`（GPT 6.2 收口裁决与双主线路线）
> - 进度原件：`PROJECT_PROGRESS.md`（`20261212-02`）、`LEARNING_PROGRESS.md`（`20261212-01`）
>
> **基线提交**：`main` @ `a44936ef62420d898929182f5bb746b4585a812a`（tag: `p1-fixes-batch`）  
> **当前状态**：本文件为待审阅修改计划，**尚未改动任何业务源码或测试**；P1（含 `platform_access_lock.py` 平台锁与三层装饰器）学习与验收已确认完成，本计划从 **Batch 0 状态同步 → Batch 1（A08）** 正式接续。

---

## 一、总体原则与防偏航红线

1. **双主线交替推进，不把所有结构改进压到全部修完缺陷之后**：
   - **可靠性线**：缓存完整性、防止拒收/空响应/补数覆盖已有历史数据、预测科学特征与异常恢复。
   - **设计与可读性线**：名实相符命名与纯死代码清淤、巨型函数按业务数据流拆解、核心口径单一事实来源（SSOT）。
2. **每批小步闭环，不跨十几个文件大改**：
   - 每个 Batch 聚焦 1 个模块或 1 条明确业务边界，对应 1 个清晰的学习主题。
   - **进入每批实施前必须现场重读该批真实源码与测试**（不把报告里的静态判断直接当已核实）。
3. **跨语言契约硬门禁**：
   - 凡改动任何台账 JSON 或中间载荷字段（`city_daily_ledger.json`、`station_hourly_ledger.json`、`出图数据.json`、`每周图表数据台账.json` 等），**修改前必须先全仓检索 `chart_runtime/*.mjs`、`chart_runtime/*.ps1`、`noise_briefing/*.ps1` 及全部测试**，确认字段名与兼容键（如 `heatmap_value` / `raw_numeric`）不被破坏。
4. **反过度简化与形式主义红线**：
   - **禁止**把机械改名（如批量把 `parse_` 改成 `read_`）或单次使用的全大写常量堆砌（`B-21` 教训）当作目标。
   - **必须保留以下 10+2 项必要复杂设计与业务裁决**，不得为“代码更短”而削弱：
     1. `platform_access_lock.py` 的本地 `RLock` + 跨进程 OS 文件锁 + `except BaseException: handle.close()`（`A01` 锁深度暂保留现状，不主动重动刚验收的 P1 模块）。
     2. `noise_briefing/noise_generate.py` 的 Windows 精确 Excel 进程清理（`protected_excel_pids` + `runtime_token` + `powershell_pid` + `QueryFullProcessImageNameW`）。
     3. `forecast_system.py` 的建模数据隔离（Weather.com 叙事与 Open-Meteo 数值分命名空间、当日代理不入训练 CSV、留出集门控、不可覆盖 `save_immutable_issue`）。
     4. `station_hourly_ledger.py` 的原始层/人工质控层分离与 `change_history` 审计轨迹。
     5. `generate_daily_charts.py` / `generate_briefing.py` 的 `Decimal` 差异化修约（**`A34` 明确保留**：`ROUND_HALF_UP` vs `ROUND_HALF_EVEN` 不得合并）与 MAD“只提示不自动删数”质控。
     6. `login_portal.py` 的双模型验证码共识、提交前 SHA-256 校验、密码脱敏与会话原子保存。
     7. 视觉/大模型 API 安全护栏（HTTPS 白名单、`allow_redirects=False`、API Key 脱敏）。
     8. `noise_briefing/noise_menu.py` 的 Windows DPAPI 凭据加密。
     9. `organize_daily_archives.py` 的默认 dry-run + 冲突预检。
     10. 导出文件魔数识别（BIFF8 `D0CF11E0A1B11AE1` / OOXML `PK`）与 `daily_ledger_only.py` 一次性汇总全部缺项。
     11. `download_center.py` 保持当前 `EXIT_TASK_FAILED` 返回契约与 `first_results` 副本（`B-21` 仅在日后顺手时细化错误文案，不重开重构）。

---

## 二、每批标准协作与学习节拍

结合 `LEARNING_PROGRESS.md`（已有基础：SRP、常量、闭包、基础 `OSError`、平台锁与装饰器；**待补强重点：独立编写边界测试与 Mock、依赖注入、SSOT 抽离、大函数步骤拆分**），每批严格按 5 步走：

1. **批前核对**：读取 `PROJECT_PROGRESS.md` 与 `LEARNING_PROGRESS.md`，复核目标文件当前 Git 源码。
2. **设计讲解（先于写代码 · 3 列表定位 + 分点详讲）**：用 `| 文件与精确行号 | 改前 | 改后 |` 三列表格定位；在表格外分点讲透**业务线、角色（定义/导入/调用）与用途、为什么改及新手配套白话讲解**；仅当函数内部逻辑有实质变化时，加 5 行步骤骨架抽象 + 关键几行代码块对照（纯改名/改导入不重复抄未变代码）。严禁直接甩 `OOXML`/`AST`/`SSOT` 等黑话。
3. **小步实施与验证**：按 TDD / 行为断言优先（`A23` 原则）补齐单测，跑通关联测试集（必要时跑全量回归）。**代码修改时必须在函数内部的关键分支（`if/for/except`）和关键步骤旁补齐中文注释**，不能只在函数头写一行。
4. **源码对照学习**：对照修改前后真实源码与测试，把该批对应的 1 个核心工程知识点讲透（从直觉到代码再到真实调用方对照），确认真正理解。
5. **验收与双记录同步**：你确认验收后，再同步 `PROJECT_PROGRESS.md`、`LEARNING_PROGRESS.md` 与 Git 提交。

---

## 三、分批执行路线总览（Batch 0 ~ Batch 8）

| 批次 | 主线 | 核心内容 | 覆盖编号 | 对应学习主题 |
| :--- | :---: | :--- | :--- | :--- |
| **Batch 0** | 治理同步 | 独立审查阶段正式收口并同步进度文档（不改业务代码） | 收口前条件 | 文档基线与证据边界 |
| **Batch 1** | 可靠性 | 官方报表缓存完整性修复（热身小批） | `A08`、`A19`(文件头)、`B-22`(缓存去重) | 文件哈希完整性、依赖注入与边界测试编写 |
| **Batch 2** | 设计与可读性 | “名实相符”正名 + 纯零引用死代码清淤 + 伪状态删除 | `A29`、`A32`、`B-19`(纯死代码)、`B-20`(命名)、`B-15`(菜单文案)、`A27`(口径说明) | 识别真死代码 vs 测试锚定遗产、消除误导命名 |
| **Batch 3** | 设计与可读性 | **首个主结构专项**：每周图表数据准备流程与快照边界统一 | `B-16`、`A49`、`A02`、`A48`、`A51`、`B-10`(周图)、`B-13`(周图部分)、`B-09`(周图)、`A16`(周图参数) | 巨型函数按业务数据流拆解、单一选择契约 |
| **Batch 4** | 可靠性 | 预测输入校验、写入前拦截、崩溃兜底与错误堆栈保留 | `A41`、`A42`、`A40`、`A38`、`B-04`、`B-06`、`B-09`(预测堆栈) | 原子发布（先验后写）、不击穿兜底与可观测性 |
| **Batch 5** | 可靠性 | 预测科学特征、风向/湿度解析与模型边界修复 | `A43`、`A03`、`A44`、`A45`、`A14`、`B-15`(风向表) | 缺测语义 vs 真实零值、特征契约与重训评估 |
| **Batch 6A** | 设计+可靠性 | 10 日审核切换规则与城市日值台账同步收口（SSOT） | `A24`、`B-12`、`B-14`、`A07`、`A50`、`A06`、`A10` | 单一事实来源（SSOT）、跨进程读-改-写锁边界 |
| **Batch 6B** | 设计与可读性 | 公共底层小工具抽离与调度器去重 | `B-11`、`A25`、`A11`、`B-13`(跨模块解耦)、`A19`(释放资源)、`B-08`、`A17`、`B-22`(其余) | 跨模块去重与契约边界（不破坏优先级与异常语义） |
| **Batch 7** | 可靠性+设计 | 预测输出比较、回测统计口径、LLM 重试与开关清理 | `A04`、`A13`、`A37`、`A46`、`A47`、`A52`、`A15`、`A16`(其余)、`A33`、`B-05`、`B-15`(LLM)、`B-18`(局部) | 统计分母与样本边界、渐进式门面重构 |
| **Batch 8A** | 可靠性+设计 | 每日图表与人工覆盖边界修复 | `B-02`、`B-03`、`A39`、`B-10`(Playwright)、`A05`、`A30`、`A31`、`B-17` | 跨语言导出回读边界、结构化参数组 |
| **Batch 8B** | 可靠性 | 噪声流水线、归档整理与跨年日历健壮性 | `B-01`、`A35`、`A36`、`A20`、`A12`、`A21`、`A22`、`B-07`、`B-10`(声源)、`B-20`(年报) | 日期边界保护、分阶段暂存发布、精确异常分类 |
| **Batch 8C** | 按需/保留 | 低优打磨、测试锚定遗产退役与暂保留项 | `A09`、`A18`、`A23`、`A26`(遗产)、`A28`、`B-19`(遗产)、`B-20`(小时双查)、`B-21`、`A01`、`A34` | 按真实需求驱动，避免无业务价值返工 |

---

## 四、各批次详细修改方案

### Batch 0：独立审查阶段收口与记录同步（不改源码）
- **目标**：同步本轮 A/B/C/GPT 6.2 四份成果状态，确认“P1 锁与基础学习已完结”，正式解锁后续路线。
- **操作**：
  1. 更新 `PROJECT_PROGRESS.md`（从 `20261212-02` 更新为审查阶段收口、P2 调整为“双主线分批路线”，确认 P1 验收归档不受影响）。
  2. 核对 `LEARNING_PROGRESS.md`（`20261212-01`），将“依赖注入”“独立编写测试与 Mock”标为接下来 Batch 1 的直接实战目标。

---

### Batch 1：官方报表缓存完整性修复（可靠性线 · 热身小批）
- **覆盖编号**：`A08`（核心）、`A19`（`is_official_xls` 仅读 8 字节）、`B-22` 缓存部分（消除 `acquire_official_report` 内重复 `report_request_key` 与 4 段重复字典组装）。
- **涉及文件**：
  - 修改：`official_report_cache.py`
  - 测试：`tests/test_daily_local_reuse.py`（L1705 附近扩展）
- **现状问题（已逐行核对 `official_report_cache.py` L1–300）**：
  1. `register_official_report()`（L99–100）只检查 `if not cached_path.is_file():`，当缓存文件在磁盘上被截断/损坏后，用同一份内容与文件名不变的有效源文件重新注册时，直接跳过复制，导致索引继续指向损坏副本，进而污染人工文件分支（L236）、缓存复用分支（L251）、历史归档分支（L274）及离线读取（L173）。
  2. `is_official_xls()`（L30）使用 `path.read_bytes()[:8]` 把整份文件读入内存后再截前 8 字节。
  3. `acquire_official_report()`（L224–300）在 4 个返回分支重复计算 `report_request_key(category, query)` 并重复拼接 `{"status": ..., "downloaded": ..., "request_key": ..., "cached_file": ...}`；同时暂保留 `_CACHE_VALIDATION_ERRORS = (OSError, ValueError, RuntimeError)`，不强行跨模块重构异常类树（按 `cross_audit_final.md` §3 裁决）。
- **具体修改点**：
  1. 将 `is_official_xls()` 改为 `with path.open("rb") as stream: return stream.read(8) == OFFICIAL_XLS_SIGNATURE`。
  2. 在 `register_official_report()` 中增加目标完整性校验与原子替换：若 `not cached_path.is_file() or file_sha256(cached_path) != digest`，且 `source_path != cached_path.resolve()`，先复制到同目录唯一临时文件，校验临时文件 `file_sha256` 等于 `digest` 后再用 `replace` 落盘；失败时清理临时文件。
  3. 在 `acquire_official_report()` 顶部计算一次 `request_key = report_request_key(category, query)`，提取 `_build_acquire_metadata(...)` 消重 4 处返回字典（保留全部原有键名与状态字面量）。
- **验收测试（用户参与设计断言）**：
  - 损坏已缓存文件 → 用同内容有效源重新注册（覆盖自动下载、人工文件、历史归档三条路径）→ 离线 `get_cached_official_report()` 必须通过且返回完整内容。
  - 模拟 `source_path == cached_path` 同路径注册不误删原件。
  - 验证新下载、缓存命中、人工文件、历史归档 4 种返回的元数据字段与旧契约一致。
- **学习主题**：文件 SHA-256 完整性与同目录原子替换；通过 `validator` / `downloader` 回调函数直观理解**依赖注入与独立编写边界测试**。

---

### Batch 2（扩大版）：“名实相符”正名 + 纯零引用死代码清淤（设计与可读性线 · 轻量高收益）
- **覆盖编号**：`A29`、`A32`、`B-19`（仅限**经全仓实证零引用的纯死代码**）、`B-20`（模块/核心函数误导命名）、`B-15`（底层过期菜单编号）、`A27`（脚本文案说明/或改名），并纳入 Codex 6.3 盘点成果（`Batch2_08a526a_只读设计/`，6 个明确改名 + 45 项阅读防坑清单）。
- **批前核对结论（已由 Codex 6.3 实证，纠正旧清单误判）**：
  - **`B-19` 保护对象（本批不删）**：`_set_xml_cell` 在 `_direct_template_output` 内仍有 20 个调用式（需先删外层 `_direct_template_output` 后再复核）；`blocks_output`、`target_ratio` 存在真实读写/断言；`forecast_backtest.py::latest` 右侧仍可能抛错；6 个**测试锚定遗产函数**均仍有真实测试调用，全部保留。
  - **45 个缺动词/副作用函数清单**：仅作为**阅读防坑提示**及随后续所属批次（如 `forecast_ledger_path` / `vision_weather` / `trend_analysis` 归预测批、`weekly_preparation_status` 归 Batch 3）顺手处理，不在 Batch 2 一次全仓扫荡改名。
- **具体修改点（按 4 个小步依次确认实施）**：
  1. **小步 2.1（已完成示例）**：`official_report_cache.py::_historical_candidates` → `_find_historical_candidates`（并补内部 `if/for` 分支注释）。
  2. **小步 2.2（`A29` + `A32`）**：
     - `A29`（`forecast_system.py::weather_rows_with_audit_from_vision_raw`）：删除无意义的 `(item, item, assigned_day)` / `left_item` / `right_item` 伪双份拆包与冗余 `min(7, len(parsed))`，保留错位拒绝条件、首行检查、单位换算与审计字段，保持错误提示原文不变。
     - `A32`（`forecast_system.py::build_evening_same_day_proxy` → `build_same_day_proxy`）：将“17时 / 当日上午”时次文案交由调用方传入，同时保住两类测试断言的原状态文案。
  3. **小步 2.3（`B-19` 实证零引用删除）**：
     - `generate_daily_charts.py`：`_direct_template_output`（150+ 行，删除后再复核 `_set_xml_cell`）、`_fill_if_present`。
     - `login_portal.py`：`login_error_is_present`。
     - `generate_briefing.py`：未使用的 `DEFAULT_BRIEFING_SETTINGS`。
     - `forecast_backtest.py` / `forecast_2345_replay.py`：仅删未使用的 `load_pollution` 导入，保留 `latest`。
  4. **小步 2.4（`B-20` + `B-15` + `A27` 正名与菜单文案）**：
     - `test_bailian_vision.py` → `bailian_vision.py`，`extract_json_text()` → `parse_json_response()`，同步更新 `forecast_system.py` 与测试导入。
     - `briefing_launcher.py`：`daily` → `run_morning_forecast_review`、`sms_only` → `run_recap_and_sms`、`generate_noise_briefing_for_date` → `prepare_noise_status_for_date`（同步更新相关测试）。
     - `B-15` + `A27`：还原 `generate_briefing.py` L72–83 `\uXXXX` 转义，将 5 个指定业务模块内过期菜单数字提示改为稳定功能名，并澄清 `build_july_august_cross_table.mjs` 日历脚本指向。
- **学习主题**：区分“真死代码 vs 测试锚定遗产”；理解为什么“名实相符 + 动作动词”比同义词机械改名更能降低阅读认知负担。

---

### Batch 3：每周图表数据准备流程重构（设计与可读性线 · 首个主结构专项）
- **覆盖编号**：`B-16`、`A49`、`A02`、`A48`、`A51`、`B-10`（周图状态校验）、`B-13`（周图快照重复与常量顺序）、`B-09`（周图重复读与异常元组）、`A16`（`city_week_payload` 的 `cutoff`）。
- **涉及文件**：`generate_weekly_charts.py`、`station_daily_ledger.py`、`tests/test_weekly_charts.py`。
- **批前必确认的业务语义（设计讲解阶段向用户确认）**：
  1. `A49`：当“本年城市日值有效值快照”存在但**已损坏**时，检查与生成应统一直接阻断报错，还是统一降级退回来源层快照？
  2. `A48`：历史归档补缺（如缺 1 月 2 日）时，是否严格**只填缺口** `(station, day) in missing_keys`、保护已保存站日值，拒绝静默覆盖？
  3. `A51`：多段下载城市日值时，若第 2 段国控站清单不一致，应**全批验证通过后才统一写入台账**，还是明确记录已接受段并中断？站点顺序差异是否算不一致？
  4. `A16`：`city_week_payload()` 若业务恒定取 `week_start` 起 7 天，是删去未用 `cutoff` 形参还是校验 `cutoff == week_start + 6 天`？
- **三步实施顺序（严格按 `cross_audit_final.md` §5）**：
  1. **画业务材料选择图 & 统一选择契约（`A49` + `B-10`）**：
     - 抽出单一选择函数 `_resolve_valid_city_snapshot(...)`，显式返回“选中层、路径、校验结果、失败原因”，消除 `weekly_preparation_status` 的 8 层嵌套 `try/except Exception`，让 `--download-only` 检查与正式生成共享同一套选择与阻断逻辑。
  2. **修复周图数据可靠性边界（`A02` + `A48` + `A51` + `B-09`）**：
     - `A02`：`parse_noise_query_rows` 写回规范化 `record["站点"] = site` 与 `record["时间"] = day.isoformat()`，将 `JDZ_NOISE_SITES` 移至顶部常量区（`B-13`）。
     - `A48`：将“填缺”与“刷新”分离，按 `(station, day)` 缺失集合过滤历史补数。
     - `A51`：分段下载先全部校验国控站清单一致，再保存 `CITY_DAILY_LEDGER_PATH`。
     - `B-09`：`_reuse_previous_file` 避免对同一文件连读两次字节；`main` 分开捕获 `(WeeklyChartError, DailyChartError)` 与 `Exception`（写入 traceback）。
  3. **拆解 537 行 `download_payload` 与快照去重（`B-16` + `B-13`）**：
     - 将 `download_payload`（537 行、7 个闭包）按真实业务数据项拆为 5 个顶层步骤函数：`_prepare_weekly_city_daily`、`_prepare_prior_city_month`、`_prepare_weekly_station_daily`、`_prepare_county_comparison`、`_prepare_weekly_noise`，主函数保留 ~60 行主干视图。
     - 简化 5 处 `if p is None: require_manual_file(p, ...)`；合并 `noise_missing_records` 与 `build_sample` 重复输出；消除 `QUIET_OUTPUT` 全局可变状态；合并 `read_city_daily_run_snapshot` 与 `read_city_daily_effective_run_snapshot` 为 1 个 `_read_city_daily_snapshot`。
- **验证**：用离线 `--existing-run-dir` 与 `--sample` 对比重构前后生成的 `每周图表数据台账.json` 字段与数值 100% 一致；补齐 `A02` 尾空格、`A48` 不覆旧值、`A49` 检查与生成一致性、`A51` 清单冲突拦截单测。
- **学习主题**：巨型编排函数拆解（一屏看懂 5 步业务流）、主流程与步骤函数职责边界。

---

### Batch 4：预测输入校验、写入前拦截与流程兜底（可靠性线）
- **覆盖编号**：`A41`、`A42`、`A40`（并发 + 单进程恢复）、`A38`、`B-04`、`B-06`、`B-09`（`forecast_system.py` traceback）。
- **涉及文件**：`forecast_system.py`、`tests/test_forecast_system.py`、`tests/test_forecast_exports.py`。
- **具体修改点**：
  1. **`A41`（年度污染历史导入）**：先计算 `accepted = len(missing) <= max(...)` 与缺日检查，拒绝时只保留失败证据并立即抛错，**原历史 CSV 逐字节不动**；通过后写同目录临时文件并原子替换。
  2. **`A42`（ERA5 下载）**：先校验非空 `rows`、日期唯一、请求范围与必要列可用性，再写同目录临时文件并原子替换（空响应/缺日期绝不截断旧气象文件）。
  3. **`B-04`（`run_evening` 兜底拷贝）**：归档拷贝循环对可选提示词/参考文件增加 `if path.is_file():` 检查，确保大模型预览/管控建议失败时 `evening_base` 与 `save_immutable_issue` 仍能正常保存。
  4. **`B-06`（`generate_briefing_preview_with_llm` 入参验收）**：将非 `dict` 元素与 `number(item.get("high_temp_c")) is None` 纳入 3 次纠错重试循环的 `errors`，防止循环外 `float(None)` 崩溃。
  5. **`A40`（`save_immutable_issue`）**：使用独占创建 `target.open("x", encoding="utf-8")` 消除并发 TOCTOU 覆盖窗口；同时提供从“已保存正式期次”补齐后续报告/文案的恢复入口（或明确状态检查），防止报告写盘失败后卡死无法续跑。
  6. **`A38`（`_draft_advice_material`）**：空字符串 `publication_material_directory` 不得构造成 `Path("")`（当前工作目录），严格回退到 `DAILY_ARCHIVE_ROOT`。
  7. **`B-09`（`forecast_system.py::main`）**：区分 `except ForecastError` 与 `except Exception`，未知异常写入完整 `traceback.format_exc()` 到 `last_forecast_error.txt`。
- **学习主题**：先校验后落盘（发布前事务边界）、独占写防竞争与异常可观测性。

---

### Batch 5：预测科学特征、气象解析与缺测语义（可靠性线）
- **覆盖编号**：`A43`、`A03`、`A44`、`A45`、`A14`、`B-15`（风向解析表）。
- **涉及文件**：`forecast_system.py`、`forecast_backtest.py`、`tests/test_forecast_system.py`、`tests/test_forecast_backtest.py`。
- **批前必核对**：冻结现役模型，用历史/合成样本对比修复特征（尤其 `A43` 缺辐射策略、`A03` 零度温差、`B-15` 8 方位 vs 16 方位风向）前后的数值差异，**确认是否需要版本化或重训模型**（不在未评估影响前暗中漂移线上模型特征）。
- **具体修改点**：
  1. **`A43`（太阳辐射缺测导致全目标 NaN）**：分目标训练与验证严格共用同一组选列；写模型 JSON 前执行有限数校验与 `json.dumps(payload, allow_nan=False)` 预检；按确认的业务策略处理 O3 缺辐射样本（不得擅自补零掩盖）。
  2. **`A03`（`build_feature` 温差零度误判）**：`temp_mean` / `high` / `low` 改用 `if value is not None` 判定，修复 `0℃` 被 `or` 替换成均温的缺陷。
  3. **`A44`（风速风向错小时配对）**：在同一小时索引上建立 `(speed, direction)` 有效样本对再算向量平均，单独算风速均值时仍可用全部有效风速；无交集时明确返回缺测。
  4. **`A45`（日夜湿度串段）**：先按 `"白天"` / `"夜间"` 时段标题切分文本再各自提取湿度，禁止白天正则跨过 `"夜间"` 捕获夜间值。
  5. **`A14` + `B-15`（天气码与风向缺测/解析）**：`forecast_backtest.py` 的 `wmo_condition` 与 `wind_direction` 遇 `None` 返回 `"未知"` 而非 `"晴"` / `"北"`；`forecast_system.py::direction_degrees` 委托统一的 16 方位 `wind_direction_degrees`（并在特征端对 `None` 显式决定默认策略，仅在确认重训窗口切换 16 方位）。
- **学习主题**：科学计算中的“缺测（None/NaN） vs 真实零值”、样本对齐与训练/推理特征契约一致性。

---

### Batch 6：核心规则单一事实来源（SSOT）与公共底层工具（设计与可读性线）
拆为两个紧凑子批执行：

#### Batch 6A：10 日审核切换规则与城市日值台账同步收口
- **覆盖编号**：`A24`、`B-12`、`B-14`、`A07`、`A50`、`A06`、`A10`。
- **涉及文件**：`pollutant_source_policy.py`、`city_daily_ledger.py`、`generate_briefing.py`、`generate_daily_charts.py`、`generate_weekly_charts.py`、`chart_runtime/ledger_export_runtime/export_city_daily_ledger.mjs`、关联测试。
- **批前确认**：
  - `A24`：核实并写明简报（统计日次日）、日图（`policy_date or target_date + 1`）、周图（`cutoff`）三处的 `policy_date` 语义。
  - `A06`：确认文字简报、五图、七图对“人工修正 JSON / Excel 人工覆盖 / 月审基线”的权威优先级是否一致。
  - 跨语言核对全部 `.mjs` / `.ps1` 对 `CITY_DAILY_LEDGER_PATH` 及导出列的使用。
- **具体修改点**：
  1. `A24` / `B-12`：`pollutant_source_policy.split_reviewed_and_raw_periods` 新增可选 `policy_date: date | None = None`，让简报、日图、周图三处彻底共用唯一规则，清除死导入与硬编码数字 `9`、`10`。
  2. `A50`：写台账前在同来源转换为日期字典时，检查 `if item.observation_date in result[city]`，发现冲突行立即报告城市/日期/来源行号并拒绝写入。
  3. `B-14` + `A07`：抽公共 `write_json_atomically(path, payload)`（含 `finally` 清理 `.tmp`）；在 `city_daily_ledger.py` 抽高内聚 `sync_city_daily_ledger(...)` 收口简报与日图 ~140 行重复编排，并在跨进程台账写锁内执行“重读最新台账 → 合并增量（保留已有 O3 与月审） → 原子保存”（下载与解析留在锁外）。
  4. `A10`：`export_city_daily_ledger.mjs` 来源列写入实际采用的 `actual` 层而非期望 `sourceKind`。
- **学习主题**：单一事实来源（SSOT）与并发读-改-写原子性边界。

#### Batch 6B：底层基础工具抽离与调度去重
- **覆盖编号**：`B-11`、`A25`、`A11`、`B-13`（跨模块私有解耦）、`A19`（`try/finally` 释放 `xlrd` 资源）、`B-08`、`A17`、`B-22`（`login_portal` / `city_daily_ledger` 小项）。
- **具体修改点**：
  1. `B-11` + `A25` + `A11` + `B-13` + `A19`：新建极简无业务依赖小工具（如 `runtime_tools.py` / `excel_helpers.py`）：
     - `find_node_executable()`（合并 6 处 `codex-primary-runtime` 硬编码，支持 `JDZ_NODE` 环境变量，各调用方保留自身领域异常）。
     - `read_first_xls_sheet()`（8 字节魔数 + `try/finally: release_resources()`）、`find_header_row()`、`find_column_index()`（**本步严格保持现有首个包含匹配顺序**，消去 `generate_weekly_charts.py` 对 `generate_daily_charts` 私有函数 `_column_index`/`_find_header_row` 的跨模块依赖；是否改为精确优先另行测试验证）。
     - `parse_hour_key()`（合并 3 处重复 `_parse_hour`）。
  2. `B-08` + `A17`：`briefing_launcher.py` 让 `_execute_suite_task` 复用 `_collect_suite_task`（同一任务返回码只解释一次），删除 `run_full_suite` 中冗余的 `future.result()` 外层 `except Exception` 与死变量 `total`。
  3. `B-22` 其余打磨：`login_portal.py::perform_login` 将 `LocalCaptchaSolver()` 提到 3 次重试循环外惰性创建一次；`city_daily_ledger.py` L191/L275 的 `fromordinal(toordinal() + 1)` 改为 `day += timedelta(days=1)`。
- **学习主题**：零框架依赖的小型工具抽离、消除跨模块私有耦合与任务结果契约。

---

### Batch 7：预测比较、回测评价与大模型调用整治（可靠性 + 设计）
- **覆盖编号**：`A04`、`A13`、`A37`（含 `#176` 校正理由）、`A46`、`A47`、`A52`、`A15`、`A16`（`estimate_daily_solar` 与 CLI 参数）、`A33`、`B-05`、`B-15`（LLM 请求与循环重试）、`B-18`（仅做局部消重，按需门面拆离）。
- **涉及文件**：`forecast_system.py`、`forecast_backtest.py`、`forecast_2345_replay.py`、关联测试。
- **具体修改点**：
  1. `A04` + `A13`：`compare_release_to_base` 无重叠目标日返回 `"unavailable"`，不再报告 `"一致"`，并统一 `"校核结论："`/`"校验结论："` 前缀；`forecast_backtest.py::release_improvement_summaries` 拒绝空 `来源预测批次ID` / `目标日` 互相配对，并显式报告重复键与未配对数。
  2. `A37`：`forecast_backtest.py::summarize` 增加每指标 `误差有效数` 与 `区间可判数`（保留原 `样本数` 字段兼容），修复 `"None%"` 文本；`forecast_system.py` #176 修复残差校正理由顺序（先判断样本数不足）。
  3. `A46` + `A47`：`meteorological_outlook` 单组（如整周降雨）不输出“后期逐步转好”，多组末段转雨避免矛盾转折；区间比较先校验数值合法并将 `list`/`tuple` 统一转为 `tuple` 再比较。
  4. `A52` + `A15`：`forecast_backtest.py` 明确标记并拆分 `target_day <= training_end` 的训练期内诊断与期外评价（同步核对 `A15` 与 `A37`）；`forecast_2345_replay.py` 处理空分组并从模型 `training_period` 动态生成日期说明。
  5. `B-05` + `A16` + `B-15` + `A33`：`run_evening` 按 `--disable-llm-advice` 生效（或移除 `daily`/`evening` 无效开关）；清理 `estimate_daily_solar` 未使用参数（确认测试调用后）；抽 `_call_bailian_chat()` 合并 3 处百炼请求并改用 `for attempt in range(1, 4):` 循环替代 `_attempt`/`_correction` 尾递归；`predict_days` 保留末尾统一 `synchronize_pollutant_linked_aqi(results)`（`A33`，确认无外部依赖中间刷新）。
  6. `B-18`（克制边界）：只抽取 `run_evening` 与 `run_daily_release` 之间共同的气象输入准备段及局部重复（`capture_weather` 调用 `_dismiss_weather_overlays`、`read_portal_city_daily_rows` 删死回退、展开单行分号语句）；**不强行将 6,836 行一次性拆碎**，仅当未来大改 Word 或天气采集时按门面兼容模式迁出子模块。
- **学习主题**：统计分母与样本隔离边界、递归重试改清晰循环、超大单文件的克制演进策略。

---

### Batch 8：每日图表、噪声归档与按需收尾（分三组独立推进）

#### Batch 8A：每日图表与人工覆盖边界
- **覆盖编号**：`B-02`、`B-03`、`A39`、`B-10`（Playwright）、`A05`、`A30`、`A31`、`B-17`。
- **跨语言核对**：修改 `A05` 前先核对 `import_city_daily_manual_overrides.mjs` 与 `export_city_daily_ledger.mjs` 消费契约，并确认“空白单元格是否代表显式撤销人工覆盖”。
- **修改点**：
  - `B-02`：`_query_and_export` 改用 `previous_year_date(...)` 消除闰年 `"YYYY-02-29"` 非法字符串。
  - `B-03`：`build_live_payload` 修正 `reviewed_start=year_start if reviewed_end is not None else None`。
  - `A39` + `B-10`：`_wait_for_report_idle` 探测全失败时在超时内重试并保留最终异常，不再当作 `busy=False`；5 处 `click(force=True)` 抽成 `_click_with_force_fallback` 并收窄为 `PlaywrightError`。
  - `A05`：`import_city_daily_manual_overrides.mjs` 先整表校验、只更新本次有效键，保留未涉及年份和未改动的已有覆盖。
  - `A30` + `A31`：`generate_briefing.py` 去除重复非空检查（有限数前提下）并复用 `format_concentration`。
  - `B-17`：消除 `build_live_payload` L3322 刚建 `hourly` 又在 L3356 覆盖丢弃的无效重复计算，5 处超时循环统一改 `time_module.monotonic()`；`download_text_report` / `build_payload_from_prepared_daily_data` 仅在确实调整接口时再引入轻量 `@dataclass(frozen=True)` 参数组。

#### Batch 8B：噪声流水线、归档整理与跨年日历健壮性
- **覆盖编号**：`B-01`、`A35`、`A36`、`A20`、`A12`、`A21`、`A22`、`B-07`、`B-10`（声源）、`B-20`（`noise_generate.py::annual_payload`）。
- **修改点**：
  - `B-01` + `A35`：`noise_download.py::download_assessment_ranges` 直接复用 `download_assessment_current` + `download_assessment_previous`，消除 40 行重复与闰日崩溃；同时对齐“1 月 1 日汇报上年后续段为空”在 `noise_generate.py` 与 `noise_menu.py` 中的完整性语义。
  - `A36` + `B-10`：`source_noise_download.py::summarize_source` 读坏 `SOURCE_LEDGER` 时报错停写，不再清空为空表。
  - `A20`：噪声下载失败复用同日归档时，先在独立暂存目录集齐并校验全部必需件，再落盘进入准备阶段。
  - `A12`：统一 `noise_download.py` 与 `generate_weekly_charts.py` 对带标噪声值（如 `56(R)`）的允许标记集合与状态判定（先核对真实报表标记口径）。
  - `A21`：`build_july_august_cross_table.mjs` 区分“旧版缺少可选存档表”与“已有工作表解析失败”，并先回读验收再替换多份正式工作簿。
  - `A22` + `B-07`：`organize_daily_archives.py` 修正 `"chart_downloads_moved"` 统计键，把 `import xlrd` 移到顶部或仅捕获 `(xlrd.XLRDError, OSError)` 让缺包显式报错；把“逐字节相同”与“仅单元格数值相同”拆开（确认官方留证是否禁止按值删件）。
  - `B-20`：`noise_generate.py::annual_payload` 对 `values[20]` 非数值（如 `"—"`）抛出明确的 `GenerateError`，并清理 `current_rows`/`assessment_rows` 多余别名。

#### Batch 8C：按需收尾、测试锚定遗产退役与明确保留项
- **按需执行（有明确需求或触及相关模块时顺手做）**：
  - `A09` + `B-20`（`station_hourly_ledger.py`）：`hourly_window_status` 区分“缺记录 / 无来源编号 / 缺来源文件”；消除 `get_hourly_payload_offline` 与 `acquire_four_station_hourly_window` 连续两次重算状态。
  - `A18`：简化 `station_hourly_ledger.py` `.get("manual_note") or ""` 重复默认值，**严格保留 `heatmap_value` 双键兼容**。
  - `A23`：随测试修改逐步把检查源码字符串/注释的脆测试改为接口调用与结果断言。
  - `A26` + `B-19`（6 个**测试锚定遗产函数**）：由你逐项确认旧流程不再使用后，连同对应旧单元测试一并退役。
  - `A28`：`briefing_launcher.py::_newest_new_run` 仅在需要多窗口并发出图时改为子进程显式回报目录。
  - `A16` 补充（`briefing_launcher.py` 重设配置重置选项）：按实际需要保留自定义字段。
  - `B-20`（`forecast_2345_replay.py`）：归档移入 `tools/` 或明确标注历史实验脚本。
- **明确保留 / 不单独立项**：
  - `A01` / `B-22` 平台锁：保留现有 `_depths`（已学习且验收），仅当未来重构锁时列为可选集合简化并补三层重入+异常+跨线程/进程测试。
  - `A34`：保留两个不同业务修约函数，不合并。
  - `B-21`：保留 `download_center.py` 现状与返回值契约，不重开整轮打磨。

---

## 五、全量编号追踪矩阵（74/74 完整映射，零遗漏）

| 原编号 | 归属批次 | 原编号 | 归属批次 | 原编号 | 归属批次 | 原编号 | 归属批次 |
|---|---|---|---|---|---|---|---|
| **A01** | Batch 8C（暂保留） | **A20** | Batch 8B | **A39** | Batch 8A | **B-06** | Batch 4 |
| **A02** | Batch 3 | **A21** | Batch 8B | **A40** | Batch 4 | **B-07** | Batch 8B |
| **A03** | Batch 5 | **A22** | Batch 8B | **A41** | Batch 4 | **B-08** | Batch 6B |
| **A04** | Batch 7 | **A23** | Batch 8C（贯穿全批测试） | **A42** | Batch 4 | **B-09** | Batch 3 / Batch 4 |
| **A05** | Batch 8A | **A24** | Batch 6A | **A43** | Batch 5 | **B-10** | Batch 3 / Batch 8A / Batch 8B |
| **A06** | Batch 6A | **A25** | Batch 6B | **A44** | Batch 5 | **B-11** | Batch 6B |
| **A07** | Batch 6A | **A26** | Batch 2（死代码）+ Batch 8C（遗产） | **A45** | Batch 5 | **B-12** | Batch 6A |
| **A08** | **Batch 1（首战）** | **A27** | Batch 2 | **A46** | Batch 7 | **B-13** | Batch 3 + Batch 6B |
| **A09** | Batch 8C | **A28** | Batch 8C | **A47** | Batch 7 | **B-14** | Batch 6A |
| **A10** | Batch 6A | **A29** | Batch 2 | **A48** | Batch 3 | **B-15** | Batch 2 / Batch 5 / Batch 7 |
| **A11** | Batch 6B | **A30** | Batch 8A | **A49** | Batch 3 | **B-16** | **Batch 3（首个主结构专项）** |
| **A12** | Batch 8B | **A31** | Batch 8A | **A50** | Batch 6A | **B-17** | Batch 8A |
| **A13** | Batch 7 | **A32** | Batch 2 | **A51** | Batch 3 | **B-18** | Batch 7（克制局部清理） |
| **A14** | Batch 5 | **A33** | Batch 7 | **A52** | Batch 7 | **B-19** | Batch 2（纯死）+ Batch 8C（遗产） |
| **A15** | Batch 7 | **A34** | **明确保留（不合并）** | **B-01** | Batch 8B | **B-20** | Batch 2 / Batch 7 / Batch 8B / Batch 8C |
| **A16** | Batch 2 / 3 / 7 / 8C | **A35** | Batch 8B | **B-02** | Batch 8A | **B-21** | Batch 8C（保留现状） |
| **A17** | Batch 6B | **A36** | Batch 8B | **B-03** | Batch 8A | **B-22** | Batch 1 / Batch 6B / Batch 8C（锁保留） |
| **A18** | Batch 8C | **A37** | Batch 7 | **B-04** | Batch 4 | | |
| **A19** | Batch 1 + Batch 6B | **A38** | Batch 4 | **B-05** | Batch 7 | | |

---

## 六、下一步启动指令

当你准备开始执行时，按以下两步推进：
1. 执行 **Batch 0**：同步 `PROJECT_PROGRESS.md` 的审查收口记录。
2. 进入 **Batch 1（A08）**：先从 `official_report_cache.py` 业务流程图与缓存损坏复现用例开始讲解，你确认后我再改代码、写边界测试并对照源码验收。
