# Batch 3｜每周七图设计审计与源码验收说明

**审计结论：主体结构拆分完成，但 A49 尚未真正闭环，暂不通过整批验收。** 本说明供项目所有者对照实际源码审阅；不是工程或学习验收完成的声明。

- 修改前：main @ 431a4a7（Batch 2 结束）；修改后：main @ c2cc171。
- 提交范围：generate_weekly_charts.py、tests/test_weekly_charts.py；新增 401 行、删除 122 行。
- 依据：全项目修改计划、Batch 3.1 任务书、两版实际 Git diff、相关台账实现；下文行号默认指 c2cc171。
- 本次审计只新增本说明、执行隔离测试，不改业务源码、测试和正式进度，不提交 Git，不启动 Batch 4。

## 1. 每周七图的数据准备流程（B-16）

### 1.1 先理解业务

主菜单的每周七图先准备材料，用户确认后再从归档离线生成 Excel 和图片。准备材料并不等于全部重新下载：还要读取台账、补缺、复用文件、保留人工修正的有效值。

以汇报日 2026-08-24 为例，周图截止日为 8 月 23 日、周起始日为 8 月 17 日。月日历从 7 月 27 日的跨月领先日期开始展示。五类材料的作用不同：

| 材料 | 用于什么 | 上例时间范围 |
|---|---|---|
| 本年城市日均 | 城市周均、排名、本月 PM2.5/O3 日历 | 7 月 27 日至 8 月 23 日，审核/原始分段 |
| 上年同月城市日均 | 上年同月 PM2.5/O3 日历 | 2025 年 8 月完整月份 |
| 四国控站上周日均 | 四站周图 | 8 月 17 日至 23 日 |
| 全省区县累计同比 | 区县累计浓度、排名及变化 | 1 月 1 日至 8 月 23 日 |
| 噪声日均 | 噪声周表达标率 | 本年截至末两日前的审核段、最近两日原始段 |

噪声步骤仍显示“三段日均”，实际复用检查主要针对上述本年两段，年初允许只有原始段。不能仅凭进度文案认定代码实际消费三段数据。

### 1.2 修改前：537 行集中在同一函数

旧版 download_payload() 位于 L1713–2249。原来已经有五类资料的处理顺序，并不是此次才设计出五步业务流程。问题是日期计算、五类材料的准备、内部回调、统计及最终字典组装全部在同一作用域中。

旧版流程骨架（根据源码归纳，非完整可执行代码）：

~~~
download_payload
    计算周、月日历和上年同月日期
    定义内部补数/校验函数
    准备本年城市日均
    准备上年同月城市日均
    准备四国控站周日均
    准备区县累计同比
    准备噪声日均
    计算周均、日历、达标率等
    return 周图数据字典
~~~

例如，城市数据处理完成后，current_daily、national_stations、city_reuse 仍留在这个大函数中；读者还要记住它们后面会被哪些语句使用。

### 1.3 修改后：按业务材料拆分

新主流程的骨架（保留真实变量、函数名，省略参数）：

~~~python
current_daily, national_stations, city_reuse = _prepare_current_city_daily(...)
prior_path, prior_cache = _prepare_prior_city_month(...)
station_records, station_reuse = _prepare_weekly_station_daily(...)
county_path, county_cache = _prepare_county_comparison(...)
noise_paths, noise_archive = _prepare_weekly_noise(...)
return _assemble_weekly_payload(...)
~~~

| 文件与精确行号（generate_weekly_charts.py） | 改前 | 改后 |
|---|---|---|
| [L1731–1883](../generate_weekly_charts.py#L1731) 本年城市 | 主函数内读快照、补台账、应用人工值 | _prepare_current_city_daily()；返回 current_daily、national_stations、city_reuse |
| [L1886–1950](../generate_weekly_charts.py#L1886) 上年同月 | 主函数内复用/下载上年审核报表 | _prepare_prior_city_month()；返回 prior_path、prior_cache |
| [L1953–2053](../generate_weekly_charts.py#L1953) 四站 | 主函数内读四站快照或补台账 | _prepare_weekly_station_daily()；返回 station_records、station_reuse |
| [L2056–2117](../generate_weekly_charts.py#L2056) 区县 | 主函数内准备区县同比报表 | _prepare_county_comparison()；返回 county_path、county_cache |
| [L2120–2177](../generate_weekly_charts.py#L2120) 噪声 | 主函数内准备噪声报表 | _prepare_weekly_noise()；返回 noise_paths、noise_archive |
| [L2180–2304](../generate_weekly_charts.py#L2180) 组装 | 主函数尾部统计、组装字典 | _assemble_weekly_payload() |
| [L2307–2400](../generate_weekly_charts.py#L2307) 总入口 | 537 行 | 94 行，计算日期并安排五步和组装 |

**真正的设计变化是数据交接。** 以第一步为例，真实调用代码：

~~~python
current_daily, national_stations, city_reuse = _prepare_current_city_daily(
    calendar_raw=calendar_raw,
    calendar_reviewed=calendar_reviewed,
    calendar_start=calendar_start,
    cutoff=cutoff,
    existing_only=existing_only,
    raw=raw,
    run_dir=run_dir,
    show_browser=show_browser,
    state=state,
    week_start=week_start,
)
~~~

准备函数的最后一行：

~~~python
return current_daily, national_stations, city_reuse
~~~

current_daily 是整理好的城市逐日污染物数值，供周均及日历计算；national_stations 是国控站清单，后续四站准备需要它；city_reuse 是材料来源及复用情况，最终写入周图数据字典。原来三个变量在同一大函数内一直保留，现在它们是步骤之间明确交接的结果。

### 1.4 设计评价

- 按真实业务材料拆分，方向正确。五个步骤的返回值明确；download_payload 的外部签名保持不变。
- 主入口实际为 94 行，未达到原计划约 60 行；参数显式传递占相当篇幅，不应单纯追求行数。
- 复杂度没有全部消失：城市准备函数 153 行、10 个参数，组装函数 125 行、16 个参数。新增准备和组装函数缺少完整类型标注与充分的入口导读。暂不为了减少参数再引入一层大对象。
- AST 实测旧主函数有 10 个内部 def（原计划写 7 个），新主函数为 0 个，但五个准备函数内仍合计 9 个。合理的校验/下载回调无需强行移除。
- 两版最终返回字典的 22 个顶层字段及顺序相同。这是静态接口证据，不是实际生成的 JSON 数值一致性证据。

建议阅读顺序：主入口 → 一类材料的准备函数 → 该步骤返回值进入最终组装。先掌握职责与数据交接，不需要记住全部 16 个组装参数。

## 2. A49｜检查与离线生成必须采用同一份城市材料

**业务场景：** 有效值快照包含人工确认后的数据。如果它损坏，不允许程序改用未修正材料并提示检查通过。

| 文件与精确行号 | 改前 | 改后 |
|---|---|---|
| [L735–738](../generate_weekly_charts.py#L735) | 检查和生成分别决定选哪份快照 | select_city_run_snapshot() 共用选择规则 |
| [L1754–1783](../generate_weekly_charts.py#L1754) | 生成侧直接用 is_file() 判断有效值 | 按共同函数选择并读取 |
| [L2474–2485](../generate_weekly_charts.py#L2474) | 有效值读取失败再尝试来源层 | 读取所选快照失败后标为 False |

旧检查代码的关键行为：有效值读取异常后将 city_snapshot 改成 city_source_snapshot，重新读取并可能设置 city_snapshot_valid=True。

新增选择函数（真实源码，省略内部注释）：

~~~python
def select_city_run_snapshot(raw_dir: Path) -> Path:
    effective = raw_dir / "本年城市日值有效值台账快照.json"
    return effective if effective.exists() else raw_dir / "本年城市日值来源层台账快照.json"
~~~

它只选择路径，不负责读取、检查。存在有效值时必须选它，而不是选一份能读的文件。

### 审计发现：另一条回退路径还存在

新检查函数 L2494–2502 的真实源码：

~~~python
statuses: list[tuple[str, bool, Path]] = []
for _, filename in weekly_manual_filenames(report_date):
    if "current_calendar_" in filename and city_snapshot_valid:
        statuses.append((friendly_label(filename), True, city_snapshot))
    elif filename.startswith("四国控站日均原始_") and station_snapshot_valid:
        statuses.append((friendly_label(filename), True, station_snapshot))
    else:
        path = raw_dir / filename
        statuses.append((friendly_label(filename), is_valid(path), path))
~~~

有效值快照损坏时，city_snapshot_valid=False，城市材料会落入最后的 else。只要原始/审核 Excel 可读，检查仍能显示通过；离线生成则仍读取损坏的有效值 JSON 而失败。

本轮用临时目录、损坏 JSON、模拟有效报表校验，直接运行两个真实业务函数。实际输出：

~~~
selected_effective: True
all_statuses_valid: True
city_status: True city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls
city_status: True city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls
generation_city_step: JSONDecodeError Expecting value: line 1 column 1 (char 0)
~~~

**验收不通过。** A49 消除了来源层快照回退，却没有消除原始报表回退。原新增测试只检查路径选择及读取异常，未调用 weekly_preparation_status()，所以四项测试都通过仍不能证明 A49 完成。

建议最小修复：明确区分没有快照和所选快照存在但损坏。只有没有快照才允许回退 Excel；选中快照损坏时，城市材料标记不可用并指向该文件。补测试覆盖损坏有效值且来源层/Excel 有效、仅有效来源层、无快照时合法 Excel 回退。检查与生成必须作一致判断。本轮尚未实施。

## 3. A48｜旧归档只填缺失的站日记录

| 文件与精确行号 | 改前 | 改后 |
|---|---|---|
| [L633–655](../generate_weekly_charts.py#L633) prepare_station_daily_from_ledger | 校验后直接将 parsed 整段合并 | 合并前过滤台账已经存在的站点/日期键 |

新增真实代码：

~~~python
parsed = {
    station: {
        day: value
        for day, value in rows.items()
        if day.isoformat() not in ledger.get("records", {}).get(station, {})
    }
    for station, rows in parsed.items()
}
~~~

例如台账已有 1 月 1 日 32，缺 1 月 2 日，旧报表两日分别为 17、18。旧逻辑可能覆盖 32；新逻辑只补 18。station_daily_ledger.py L126–143 的 missing_station_daily_dates() 同样以日期键是否存在判断缺口，已有空值记录也不擅自改写。

**核心规则通过。** 限定历史归档补缺；后续在线下载的合并仍保留刷新行为，不应宣称任何更新都绝不会覆盖。过滤范围可能包含旧归档中当前请求日期外的缺失键，是否限定请求区间另行确认。

## 4. A51｜先核对所有下载段的站点清单，再保存台账

| 文件与精确行号 | 改前 | 改后 |
|---|---|---|
| [L1447–1468](../generate_weekly_charts.py#L1447) prepare_city_daily_from_ledger | 每段合并后立即保存，再比较清单 | 循环内合并及检查，全部完成后统一保存 |

旧版关键顺序：

~~~python
save_city_daily_ledger(ledger_path, ledger)
downloaded_files.append(str(downloaded.resolve()))
if national_stations and national_stations != stations:
    raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
national_stations = stations
~~~

新版真实节选（注释省略）：

~~~python
            downloaded_files.append(str(downloaded.resolve()))
            if national_stations and national_stations != stations:
                raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
            national_stations = stations
    if updates:
        save_city_daily_ledger(ledger_path, ledger)
~~~

审核段站点清单与原始段不一致时，旧版可能已经写入长期台账，新版在保存前报错。新测试比较文件原字节，证明冲突场景保持原件不变。

**核心场景通过。** 下载文件与内存合并不等于正式长期台账落盘；整个周图任务不是事务，跨进程更新和后续产物失败仍须另行处理。

## 5. A02 与 B-13｜噪声站名及常量

| 文件与精确行号 | 改前 | 改后 |
|---|---|---|
| [L1018–1028](../generate_weekly_charts.py#L1018) parse_noise_query_rows | site 去空格后用于校验，原 record 站名未更新 | 增加 record["站点"] = site |
| [L101–108](../generate_weekly_charts.py#L101) | JDZ_NOISE_SITES 位于解析函数后方 | 七站名单内容不变，移到顶部 |

真实源码：

~~~python
record["站点"] = site
record["时间"] = day.isoformat()
record["站点类型"] = station_type
~~~

只有第一行是本批新增。时间、类型规范化原本已经存在。这样后续按精确站名计算达标率时，不会因为名称尾部空格漏算。新增测试通过。

## 6. A16、B-13、B-09｜接口与重复代码整理

| 文件与精确行号 | 改前 | 改后 |
|---|---|---|
| [L741–776](../generate_weekly_charts.py#L741) city_week_payload | city_week_payload(daily, week_start, cutoff) | city_week_payload(daily, week_start) |
| [L1649–1695](../generate_weekly_charts.py#L1649) 城市快照读取 | 两个函数各自读 JSON、校验、整理 | 两个原入口共用 _read_city_daily_snapshot(..., effective=...) |
| [L181–226](../generate_weekly_charts.py#L181) _reuse_previous_file | 先 _valid_cached_download(candidate)，accepted() 内再次校验 | 直接 accepted(candidate) |
| [L2720–2752](../generate_weekly_charts.py#L2720) main | except (WeeklyChartError, DailyChartError, Exception) | 业务异常与未知异常分开，失败收尾统一 |
| [L1721–1728](../generate_weekly_charts.py#L1721) require_manual_file | download_payload 内部函数 | 顶层辅助函数 |

**A16：** 原本按 week_start 连续取七天，cutoff 未参与计算；仓库 Python 调用点已经同步。

**B-13：** 共享读取动作，不混淆来源层和有效值两类业务规则。仍分别核对 data_type 和 effective_or_manual_values_applied。不过共享读取函数的错误信息统一写成“来源层台账快照”，有效值出错时也会这么说，建议修正。

**B-09：** accepted() 已负责文件有效性检查，外部不必再检查一次；语义校验本身仍可能读取文件，不能宣称文件只读一次。未知错误保留 traceback，正常业务错误保留简要原因。

新版 main() 真实异常分支：

~~~python
except (WeeklyChartError, DailyChartError) as error:
    error_detail = f"{type(error).__name__}: {error}"
    error_summary = str(error)
except Exception as error:
    traceback.print_exc()
    error_detail = traceback.format_exc()
    error_summary = str(error)
~~~

本轮未独立运行该异常路径的定向测试。修改方向成立，具体诊断文案与行为覆盖待核对。

## 7. 测试验证与验收边界

项目根目录实际执行：

~~~powershell
.\.venv\Scripts\python.exe -B -m unittest tests.test_weekly_charts.SnapshotSelectionTests -v
git diff --check 431a4a7 c2cc171
~~~

实际结果：Ran 4 tests in 0.088s / OK；git diff --check 无输出。

| 测试（tests/test_weekly_charts.py） | 实际断言 | 审计判断 |
|---|---|---|
| [L1381](../tests/test_weekly_charts.py#L1381) test_corrupt_effective_snapshot_is_never_replaced_by_source | 选中坏快照、读取报错 | 通过，但未覆盖检查侧绕过 |
| [L1395](../tests/test_weekly_charts.py#L1395) test_parse_noise_query_rows_normalizes_trailing_space_for_rates | 七站名规范化、达标率 | 通过 |
| [L1411](../tests/test_weekly_charts.py#L1411) test_prepare_station_daily_only_fills_missing_days_without_overwriting_existing | 原值32保留、缺日补18 | 通过 |
| [L1457](../tests/test_weekly_charts.py#L1457) test_prepare_city_daily_does_not_save_ledger_when_station_lists_conflict | 清单冲突报错，台账字节不变 | 通过 |

新增测试类位于原 unittest.main() 入口后方；模块发现方式能运行，但直接执行该测试文件时四项新增测试不会被发现。建议将入口移至末尾，并收紧过宽的 assertRaises(Exception)。

此前 Agy 报告完整周图测试 42 项（34 通过、1 失败、7 报错），称失败与旧基线相同且源于缺历史归档。本轮未重新跑该全套及旧基线，不把此说法当作独立验证结论。

原计划要求有效输入下前后 JSON 一致。本次只静态核实 22 个顶层字段名与顺序。后续应比较相同离线材料下的字段结构及数值，明确排除时间戳、路径等环境差异；对 A49/A48/A51/A02 故意修正的行为则按新业务规则验收，不能要求错误结果也一致。真实归档缺失时应报告限制。

### A49 复现脚本

以下脚本使用真实检查和生成准备函数，报表有效性及解析由 Mock 模拟；只使用临时目录，不下载或改真实台账。可在项目根目录虚拟环境执行。

~~~python
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
import generate_weekly_charts as w

r = date(2026, 8, 24)
c = w.last_completed_sunday(r)
s = c - timedelta(days=6)
m = c.replace(day=1)
cs = m - timedelta(days=m.weekday())
rev, rawp = w.split_reviewed_and_raw_periods(cs, c)
daily = {
    city: {
        s + timedelta(days=i): {"pm25": 20.0, "o3": 80.0, "aqi": 40.0}
        for i in range(7)
    }
    for city in w.CITY_ORDER
}
with TemporaryDirectory() as folder:
    run = Path(folder) / "run"
    raw = run / "原始数据"
    raw.mkdir(parents=True)
    effective = raw / "本年城市日值有效值台账快照.json"
    effective.write_text("broken", encoding="utf-8")
    for _, filename in w.weekly_manual_filenames(r):
        (raw / filename).write_bytes(b"stub")
    with (
        patch.object(w, "_valid_cached_download", side_effect=lambda p: p.is_file()),
        patch.object(w, "parse_city_daily", return_value=daily),
        patch.object(w, "validate_station_week_file", return_value=True),
        patch.object(w, "parse_county_comparison", return_value=[]),
        patch.object(w, "noise_file_has_coverage", return_value=True),
    ):
        statuses = w.weekly_preparation_status(r, run)
        print("selected_effective:", w.select_city_run_snapshot(raw) == effective)
        print("all_statuses_valid:", bool(statuses) and all(x[1] for x in statuses))
        for label, valid, path in statuses:
            if "current_calendar_" in path.name:
                print("city_status:", valid, path.name)
        try:
            w._prepare_current_city_daily(
                calendar_raw=rawp, calendar_reviewed=rev, calendar_start=cs,
                cutoff=c, existing_only=True, raw=raw, run_dir=run,
                show_browser=False, state=run / "unused.json", week_start=s,
            )
        except Exception as e:
            print("generation_city_step:", type(e).__name__, str(e))
        else:
            print("generation_city_step: unexpected success")
~~~

## 8. 对照原计划的设计审计清单

| 计划项 | 实际结果 | 后续处理 |
|---|---|---|
| B-16 五步拆分 | 主体完成 | 保留结构，学习步骤数据交接 |
| A49 / B-10 选择与阻断一致 | 部分完成；残留问题已复现 | 验收前修复并补行为测试 |
| A48 历史补数保护已有站日 | 核心规则通过 | 保留历史补缺边界 |
| A51 清单一致后保存 | 核心测试通过 | 并发事务留后续专项 |
| A02 噪声站名写回 | 测试通过 | 不把既有时间规范化当作新改动 |
| A16 未使用 cutoff | 已完成 | 调用点同步 |
| B-09 缓存去重及异常分层 | 已实施 | 补诊断路径验证 |
| B-13 快照读取去重、常量移位 | 已实施 | 修正有效值错误提示 |
| B-16 简化 if p is None: require_manual_file(p, ...) | 未完成 | 例见 L1793–1807，评估收益 |
| B-16 合并 build_sample 与正式组装的 noise_missing_records | 未完成 | 两处仍存在，考虑明确延期 |
| B-16 消除 QUIET_OUTPUT 全局可变状态 | 未完成 | L110、115、2607–2609 仍有使用，考虑明确延期 |
| 新函数入口导读、类型标注及步骤注释 | 部分完成 | 按阅读需要完善，不堆砌注释 |
| 有效输入下 JSON 等价及完整周图回归 | 未独立验证 | 补证据，记录缺数据限制 |

**建议：不撤销 c2cc171，不推倒五步结构。** 优先修复 A49 并补测试，明确其他未完成清理项的处置，再完成可执行的离线输出比较。用户仍需对照修改前后源码和相关测试开展学习，之后确认是否验收。正式记录与实际 Git 进度尚不一致，待验收时如实更新，不能将提交等同于验收。当前不启动 Batch 4。

## 9. 本说明自检

基准与改动范围来自 Git；行号与统计来自真实源码及 AST；骨架注明省略参数；没有把先前 Agy 报告中的描述当作已验证事实。每项修改可定位到代码，可靠性缺口有可复现实验，未完成事项单列。本说明不证明全套测试无新增失败，也不证明真实业务产物一致，不代表用户已掌握相关知识。
