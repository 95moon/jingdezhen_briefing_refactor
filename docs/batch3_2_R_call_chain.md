# Batch 3.2-R 每周七图调用链与设计简洁性研究

源码基准为 `main@c2cc171`，研究以 Batch 3.1-R 的只读设计稿为前序。本文各节的“修改前”取自该基准，带行号的摘录保留原文。拟稿用于确认设计，示例中明确写出的省略处保留原有业务规则。优先看第 1、2、8 节即可判断是否认可整体组织方式。

这次建议把**材料的取得、材料的解释、出图**放在三个连续的业务边界。准备阶段负责取得材料并保留来源，检查和离线生成共用解释材料的规则，出图继续只消费既有 JSON。项目所有者读到“本年城市日值”时，可以在一处看到选哪份、什么时候停止、什么时候才读 Excel。

| 直接取消 | 简化并保留 | 保留现有职责 |
| --- | --- | --- |
| 城市快照只转发的两个入口、选择后再次比较路径、城市快照有效布尔值、离线读取全国站单、四站单行转发、区县单行验证适配、16 参数组装层、噪声失败时按文件头再猜缺项 | 离线与检查共用读材料的五项顺序、旧档查找与复制、按段补台账、噪声分段与来源、月历及排名的数据组装 | 两段运行与失败标记、有效值损坏阻断、人工值覆盖顺序、台账保存边界、报表精确缓存键、缺测口径、PowerShell/WPS 输出边界 |

## 1. 从菜单顺着读到 Excel 和图片

用户选周图菜单，等待材料准备，发现缺文件时可以补材料，再对同一目录出图。另有指定旧目录直接出图和每日全套自动运行。三条入口都需要理解材料，但写权限不同。

~~~text
现有
briefing_launcher.weekly_charts（437–496）
  → run_python（54–61）→ 周图 main（2606–2752，--download-only）
    → download_payload → 五项准备 → _assemble_weekly_payload → 写每周图表数据台账.json
    → write_weekly_preparation_status → weekly_preparation_status → 写完成标记
  → latest_prepared_weekly_run（420–434，按日期和完成标记选目录）
  → run_python → 周图 main（--existing-run-dir）
    → download_payload（existing_only=True）→ 同五项准备 → _assemble_weekly_payload
    → generate_weekly_outputs（2528–2603）
      → chart_runtime/update_weekly_excel_native.ps1
      → 按清单调用 WPS 导图并核对输出

其他入口
briefing_launcher.weekly_charts_from_existing（499–534）→ --existing-run-dir
briefing_launcher.run_full_suite（739–893）
  → generate_weekly_charts_for_date（636–665）→ 周图默认模式（准备并出图）
--sample → build_sample（1244–1391）→ 共用后端
~~~

~~~text
建议顺序
准备     → 算本期范围 → 按缺项下载或补台账 → 保留当前期次的材料与来源 → 记完成标记
材料检查 → 算同一期范围 → 依业务顺序打开并核对材料 → 报告这一期哪几样需要补
离线生成 → 按检查阶段的规则读取选定材料 → 算七图数据 → 写 JSON → 更新 Excel、导出图片
默认直跑 → 准备后继续用本次选定的数据和审计记录出图
~~~

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
| --- | --- | --- |
| `generate_weekly_charts.py` `download_payload` L2307–2400、`main` L2606–2752 | 见下方模式参数和五项调用节选 | 模式在 `main` 分流一次，准备完成后可继续走既有默认出图路径。见拟稿 |

**download_payload 模式参数 L2307–2314**

```python
def download_payload(
    report_date: date,
    run_dir: Path,
    state: Path,
    show_browser: bool,
    *,
    existing_only: bool = False,
) -> dict[str, Any]:
```

**download_payload 跨材料传递模式 L2331–2356**

```python
    action_word = "核对" if existing_only else "下载"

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
    prior_path, prior_cache = _prepare_prior_city_month(
        action_word=action_word,
        existing_only=existing_only,
        prior_month_end=prior_month_end,
        prior_month_start=prior_month_start,
        raw=raw,
        run_dir=run_dir,
        show_browser=show_browser,
        state=state,
    )
    station_records, station_reuse = _prepare_weekly_station_daily(
        action_word=action_word,
```


```python
# 拟稿。期间计算继续使用现有自然周与审核规则。
if options.sample:
    payload = build_sample(report_date)
elif options.existing_run_dir:
    # 只解释指定期次目录的材料，用与检查阶段相同的规则。
    payload = load_prepared_week(report_date, run_dir)
else:
    # 下载、补台账、应用人工值。保留本次新增的来源及更新记录。
    state = options.state.expanduser().resolve()
    payload = download_payload(report_date, run_dir, state, options.show_browser)

# 此后保留现有的 JSON、检查清单和阶段标记。
# --download-only 在材料检查通过后退出，其他模式调用出图。
```

`existing_only` 目前由入口传到五项准备，读者进入每个函数才知道它会下载还是读本地。拟稿第一层就能看见权限边界。在线五项继续按原业务顺序处理，保留 `national_stations` 的在线传递和审计。离线每项只取得该图所需的数据。完整离线路径另起一处顺序可见的调用，在线端仅保留各有业务职责的准备函数。具体实现先做城市案例，证明检查与离线的读取契约，再拆剩余四项。原有准备阶段仍生成完整 JSON 并实际检查材料，避免提前写完成标记。

准备时的 JSON 记录本次补缺、人工规则和取材来源。离线档案可能有新增人工补数、或来自缺少 JSON 的旧期次，因此继续重新解释指定期次。源档选择和数据变换的共用层必须保留来源字段，按两种运行模式分别比较 JSON。还应保留两个完成标记和独立失败标记。当前 launcher 在已有同日并行运行时可能捡到另一个完成目录，本轮暂保留其行为，确切回传目录需要单独验证调用协议。

## 2. 本年城市日值：把优先级和阻断条件写在一起

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
| --- | --- | --- |
| 周图 `select_city_run_snapshot` L735–738，`_read_city_daily_snapshot`、两个公开读取入口 L1649–1697，`_prepare_current_city_daily` L1744–1818，`weekly_preparation_status` L2435–2503 | 见选路径、转发、检查三个原块 | 共用 `_read_local_city`，路径存在、读失败、路径缺失三个结果在一处处理 |

**完整相关调用链**

~~~text
离线：download_payload → _prepare_current_city_daily
  → select_city_run_snapshot
  → read_city_daily_effective_run_snapshot 或 read_city_daily_run_snapshot
    → _read_city_daily_snapshot → validate_city_daily_range
  → 无快照时 _reuse_previous_file → parse_city_daily → city_week_payload（原始表验证）
  → _assemble_weekly_payload → city_week_payload（周排名）及 calendar_values

检查：write_weekly_preparation_status → weekly_preparation_status
  → select_city_run_snapshot → 同一对转发入口 → _read_city_daily_snapshot
    → validate_city_daily_range
  → 遇到任意错误 city_snapshot_valid=False → is_valid 再独立试 Excel
~~~

**选择器 L735–738**

```python
def select_city_run_snapshot(raw_dir: Path) -> Path:
    effective = raw_dir / "本年城市日值有效值台账快照.json"
    # 只要有效值快照文件存在，就必须走有效值分支，防止损坏后静默回退丢失人工确认
    return effective if effective.exists() else raw_dir / "本年城市日值来源层台账快照.json"
```

**读取与转发入口 L1649–1697**

```python
def _read_city_daily_snapshot(
    path: Path,
    *,
    effective: bool,
    reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
) -> dict[str, dict[date, dict[str, float | None]]]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    expected_reviewed = (
        [reviewed_period[0].isoformat(), reviewed_period[1].isoformat()]
        if reviewed_period is not None
        else None
    )
    if (
        payload.get("data_type") != ("weekly_city_daily_effective" if effective else "weekly_city_daily_raw_reviewed_source_layers")
        or payload.get("reviewed_period") != expected_reviewed
        or payload.get("raw_period")
        != [raw_period[0].isoformat(), raw_period[1].isoformat()]
        or payload.get("effective_or_manual_values_applied") is not effective
    ):
        raise WeeklyChartError("本年城市日值来源层台账快照与本次周图口径不匹配。")
    daily = {
        city: {
            date.fromisoformat(day): dict(values)
            for day, values in city_rows.items()
        }
        for city, city_rows in payload.get("records", {}).items()
    }
    start_date = reviewed_period[0] if reviewed_period is not None else raw_period[0]
    validate_city_daily_range(daily, start_date=start_date, end_date=raw_period[1])
    return daily


def read_city_daily_run_snapshot(
    path: Path, *, reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
) -> dict[str, dict[date, dict[str, float | None]]]:
    return _read_city_daily_snapshot(
        path, effective=False, reviewed_period=reviewed_period, raw_period=raw_period
    )


def read_city_daily_effective_run_snapshot(
    path: Path, *, reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
) -> dict[str, dict[date, dict[str, float | None]]]:
    return _read_city_daily_snapshot(
        path, effective=True, reviewed_period=reviewed_period, raw_period=raw_period
    )
```

**检查侧失败后改查 Excel L2475–2503**

```python
    city_snapshot = select_city_run_snapshot(raw_dir)
    try:
        reader = (
            read_city_daily_effective_run_snapshot
            if city_snapshot == city_effective_snapshot
            else read_city_daily_run_snapshot
        )
        reader(city_snapshot, reviewed_period=city_periods[0], raw_period=city_periods[1])
        city_snapshot_valid = True
    except Exception:
        city_snapshot_valid = False
    try:
        read_station_daily_run_snapshot(
            station_snapshot, start_date=week_start, end_date=cutoff
        )
        station_snapshot_valid = True
    except Exception:
        station_snapshot_valid = False

    statuses: list[tuple[str, bool, Path]] = []
    for _, filename in weekly_manual_filenames(report_date):
        if "current_calendar_" in filename and city_snapshot_valid:
            statuses.append((friendly_label(filename), True, city_snapshot))
        elif filename.startswith("四国控站日均原始_") and station_snapshot_valid:
            statuses.append((friendly_label(filename), True, station_snapshot))
        else:
            path = raw_dir / filename
            statuses.append((friendly_label(filename), is_valid(path), path))
    return statuses
```

```python
def _read_local_city(raw, reviewed_period, raw_period, read_official_excel):
    # 只有选中的快照本身不存在，才能继续尝试下一层。
    for filename, effective, data_type in (
        ("本年城市日值有效值台账快照.json", True, "weekly_city_daily_effective"),
        ("本年城市日值来源层台账快照.json", False, "weekly_city_daily_raw_reviewed_source_layers"),
    ):
        path = raw / filename
        try:
            path.lstat()
        except FileNotFoundError:
            continue
        except OSError as error:
            raise WeeklyChartError(f"无法检查城市日值快照：{path}：{error}") from error

        try:
            snapshot = json.loads(path.read_text(encoding="utf-8"))
            reviewed = [day.isoformat() for day in reviewed_period] if reviewed_period else None
            if (
                snapshot["data_type"] != data_type
                or snapshot["reviewed_period"] != reviewed
                or snapshot["raw_period"] != [day.isoformat() for day in raw_period]
                or snapshot["effective_or_manual_values_applied"] is not effective
            ):
                raise WeeklyChartError("快照的来源层或日期与本期口径不符。")
            records = snapshot["records"]
            if not isinstance(records, dict):
                raise WeeklyChartError("快照的 records 必须是对象。")
            daily = {}
            for city, rows in records.items():
                if not isinstance(rows, dict):
                    raise WeeklyChartError(f"{city} 的日值必须是对象。")
                daily[city] = {}
                for day, values in rows.items():
                    if not isinstance(values, dict):
                        raise WeeklyChartError(f"{city} {day} 的指标必须是对象。")
                    daily[city][date.fromisoformat(day)] = values
            start = reviewed_period[0] if reviewed_period else raw_period[0]
            validate_city_daily_range(daily, start_date=start, end_date=raw_period[1])
        except (OSError, ValueError, KeyError, TypeError, WeeklyChartError) as error:
            raise WeeklyChartError(f"城市日值快照不可用：{path}：{error}") from error
        return path, daily, {
            "status": "existing_run_effective_snapshot" if effective else "existing_run_local_snapshot",
            "effective_snapshot_file" if effective else "snapshot_file": str(path.resolve()),
            "uses_excel_manual_effective": effective,
            "uses_json_manual_corrections": effective,
        }

    # 两份快照均不存在时才合并审核和原始 Excel，审核在前、原始在后。
    return read_official_excel()
```

拟稿中的 `read_official_excel` 表示现有 Excel 分支整体。实施时应将该分支直接接在这段下面，共用少量明确的路径参数，取消示意回调，避免用新跳转替代旧跳转。Excel 回退的返回路径应按审核和原始分别列出，快照分支用同一份路径对应原有两条清单标签。检查与生成都用选中数据验证七天 11 市 PM2.5。可复用由此计算出的周排名，避免离线同一进程算两遍。日历范围与周排名是两个业务契约：日期覆盖完整仍可能缺 PM2.5，日历还允许其他指标留空。

`lstat()` 让“文件在、目标断链”进入阻断。JSON 结构检查留在外部输入边界。由 `city_snapshot_valid` 追踪失败后发生什么，改成在快照读取失败处立刻说明路径。选中有效快照后即使来源快照和 Excel 都齐全也停止。按同一条规则，已存在但损坏的来源快照也报告并停止。旧代码对异常目录等边界的处理有差异，这一行为收紧要有用例。两份都缺时，核对旧期次同日复用是否可见与是否复制，见第 6 节。离线严禁重新导入最新人工修正。在线仍是来源层 → 已确认 JSON → Excel 人工有效值 → 有效快照，保留修正证据和日历、周排名共用口径。

从选材料到数据范围检查，离线现状依次需要打开准备函数、选择器、入口、共用读取、范围校验，共 5 个定义，拟稿是城市读取和范围校验共 2 个。检查现状从 `weekly_preparation_status` 算起同为 5 个，改后 3 个。计数仅覆盖有效快照成功分支，皆止于同一个日期校验，周排名与外层遍历另计。测齐全、两种损坏、两者缺失、坏格式、权限、日期不符、日期齐全但周 PM2.5 缺失。每个用例同时走检查与离线生成入口，断言选中材料或阻断原因一致。测试消费现有两个读取入口的位置需随替换迁移到业务入口。

**现状验证。** 实验使用了临时目录。放入不能解析的有效值 JSON，并让替代的 Excel 读取通过，经原源码的城市检查分支得到 `True`，经原源码离线城市分支则得到 `JSONDecodeError`。实验只验证发生分歧的条件，Excel 读取与范围校验使用替代数据，未运行七图。对照时看两处即可：检查从异常进入 `city_snapshot_valid = False` 并继续试 Excel，生成调用读取函数后让异常向上传播。拟稿把“读坏了”和“根本不存在”分在不同分支，就能让两个入口遵守同一条业务规则。

## 3. 同年城市和四站台账：保留两种写入时点

业务场景是历史已经有一部分，运行只补缺。城市写入以本轮全部段为边界；站点历史补缺按来源留证，已有日期保持。两种数据支持不同的报表和来源，适合维持两个准备函数。

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
| --- | --- | --- |
| 周图 `prepare_city_daily_from_ledger` L1415–1519，下面截 L1435–1468 | 城市每段先合并进内存，再判断站单，最后统一保存 | 先核对站单、再合并。首段用 `None` 明示“未见站单” |
| 周图 `prepare_station_daily_from_ledger` L591–731，下面截 L611–667 | 缺日期同时用 list 和 set，过滤已有记录用两层推导和三层取值 | 复用一个缺日列表，记录字典用加载器契约，明确保留已有 `None` |

~~~text
在线城市：download_payload → _prepare_current_city_daily
  → import_excel_manual_overrides
  → prepare_city_daily_from_ledger → load_city_daily_ledger
    → missing_city_daily_dates → contiguous_date_ranges
    → download_missing_city_range → _download_with_retry → download_city_daily_data
    → parse_city_daily → validate_city_daily_range → merge_city_daily_source
    → save_city_daily_ledger → 物化来源层 → 写本次快照
  → apply_weekly_city_effective_values → 写有效值快照
  → export_city_daily_excel_view；必要时查旧全国站单

在线四站：download_payload → _prepare_weekly_station_daily
  → prepare_station_daily_from_ledger → load_station_daily_ledger
    → missing_station_daily_dates → 按日期筛历史归档
    → validate_station_daily_range → parse_station_daily → read_xls_matrix
    → merge_station_daily_source → save_station_daily_ledger
    → contiguous_date_ranges → download_missing_station_range
      → select_target_stations → _download_with_retry → perform_download
      → download_text_report → validate_station_daily_range
    → 再校验新文件 → merge → save → materialize_station_daily
    → 写期次快照、导长期 Excel；组装时 build_station_week_payload
~~~

**城市原块 L1435–1467**

```python
    national_stations: list[dict[str, str]] = []
    for source_kind, period in periods:
        if period is None:
            continue
        missing = missing_city_daily_dates(
            ledger,
            cities=CITY_ORDER,
            start_date=period[0],
            end_date=period[1],
            source_kind=source_kind,
        )
        missing_by_kind[source_kind] = missing
        for range_start, range_end in contiguous_date_ranges(missing):
            downloaded, stations = downloader(source_kind, range_start, range_end)
            parsed = parse_city_daily([downloaded])
            validate_city_daily_range(
                parsed, start_date=range_start, end_date=range_end
            )
            updates.append(
                merge_city_daily_source(
                    ledger,
                    parsed,
                    source_kind=source_kind,
                    source_file=downloaded,
                )
            )
            downloaded_files.append(str(downloaded.resolve()))
            # A51：先核对全部下载段的国控站清单是否一致，不一致则抛错阻断
            if national_stations and national_stations != stations:
                raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
            national_stations = stations
    # 全部段均校验通过后再统一写盘，防止半截脏数据落入正式台账
    if updates:
        save_city_daily_ledger(ledger_path, ledger)
```

**在原循环中的拟稿**

```python
national_stations = None
for source_kind, period in periods:
    if period is None:
        continue
    start, end = period
    missing = missing_city_daily_dates(
        ledger, cities=CITY_ORDER, start_date=start, end_date=end, source_kind=source_kind
    )
    missing_by_kind[source_kind] = missing
    for range_start, range_end in contiguous_date_ranges(missing):
        downloaded, stations = downloader(source_kind, range_start, range_end)
        parsed = parse_city_daily([downloaded])
        validate_city_daily_range(parsed, start_date=range_start, end_date=range_end)
        # 清单不一致时，当前段还未进入内存台账。
        if national_stations is not None and national_stations != stations:
            raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
        if national_stations is None:
            national_stations = stations
        updates.append(merge_city_daily_source(
            ledger, parsed, source_kind=source_kind, source_file=downloaded
        ))
        downloaded_files.append(str(downloaded.resolve()))
# 所有分段通过后，才写正式长期台账。
if updates:
    save_city_daily_ledger(ledger_path, ledger)
# 保留原快照和审计的后续步骤，返回时用 national_stations or []。
```

站单比较提前主要帮助读者知道数据何时进入内存，现有一轮最后保存的 A51 边界已经正确。平台成功下载应提供站单，空列表与未下载应在边界分开。保留列表原有的比较顺序。无下载时保留原接口的空列表，旧站单仅对需要实际请求四站平台数据的在线路径有价值。把历史站单查找延迟到真正下载可评估，但当前从历史复制出的 `national_stations.json` 可能被人工用于查证，先保留在线证据。离线分支读了它却没有调用需要选站的下载回调，可以直接取消。

**站点原块 L620–666**

```python
    historical_imports: list[str] = []
    missing_set = set(missing)
    historical_candidates: list[Path] = []
    for root in historical_roots:
        if root.is_dir():
            historical_candidates.extend(root.glob("**/四国控站日均原始_*.xls"))
    historical_candidates.sort(
        key=lambda item: (item.stat().st_mtime_ns, str(item)), reverse=True
    )
    for candidate in historical_candidates:
        if not missing_set:
            break
        matched = re.fullmatch(
            r"四国控站日均原始_(\d{4}-\d{2}-\d{2})_(\d{4}-\d{2}-\d{2})\.xls",
            candidate.name,
        )
        if not matched:
            continue
        candidate_start = date.fromisoformat(matched.group(1))
        candidate_end = date.fromisoformat(matched.group(2))
        if not any(candidate_start <= day <= candidate_end for day in missing_set):
            continue
        try:
            parsed = validate_station_daily_range(
                candidate, start_date=candidate_start, end_date=candidate_end
            )
        except Exception:
            continue
        # A48：旧归档仅用于补填缺失日期，台账里已存在的 (站点, 日期) 必须保持原值不被覆盖
        parsed = {
            station: {
                day: value
                for day, value in rows.items()
                if day.isoformat() not in ledger.get("records", {}).get(station, {})
            }
            for station, rows in parsed.items()
        }
        merge_station_daily_source(
            ledger,
            parsed,
            source_file=candidate,
            query_start=candidate_start,
            query_end=candidate_end,
        )
        save_station_daily_ledger(ledger_path, ledger)
        historical_imports.append(str(candidate.resolve()))
        missing = missing_station_daily_dates(
            ledger,
            stations=TARGET_STATIONS,
            start_date=start_date,
            end_date=end_date,
        )
        missing_set = set(missing)
    missing_ranges = contiguous_date_ranges(missing)
    updates: list[dict[str, object]] = []
    downloaded_files: list[str] = []
    for range_start, range_end in missing_ranges:
```

**拟稿，放回原历史候选迭代中**

```python
historical_candidates = []
# 没有缺日期时，跳过归档目录扫描。
if missing:
    for root in historical_roots:
        if root.is_dir():
            historical_candidates.extend(root.glob("**/四国控站日均原始_*.xls"))
    historical_candidates.sort(
        key=lambda item: (item.stat().st_mtime_ns, str(item)), reverse=True
    )
for candidate in historical_candidates:
    if not missing:
        break
    # 文件名给出候选覆盖的区间，只有碰到缺日期才实际打开报表。
    matched = re.fullmatch(
        r"四国控站日均原始_(\d{4}-\d{2}-\d{2})_(\d{4}-\d{2}-\d{2})\.xls",
        candidate.name,
    )
    if not matched:
        continue
    candidate_start, candidate_end = map(date.fromisoformat, matched.groups())
    if not any(candidate_start <= day <= candidate_end for day in missing):
        continue
    try:
        parsed = validate_station_daily_range(
            candidate, start_date=candidate_start, end_date=candidate_end
        )
    except Exception:
        # 保持现行旧档失败时试下一份的行为，收窄异常另单独验证。
        continue
    records = ledger["records"]  # load_station_daily_ledger 已保证 records 是字典。
    additions = {}
    for station, rows in parsed.items():
        known_days = records.get(station, {})
        additions[station] = {}
        for day, value in rows.items():
            # 日期键存在即保留，包括官方缺测 None。只有新键才导入。
            if day.isoformat() not in known_days:
                additions[station][day] = value
    merge_station_daily_source(
        ledger, additions, source_file=candidate,
        query_start=candidate_start, query_end=candidate_end,
    )
    save_station_daily_ledger(ledger_path, ledger)
    historical_imports.append(str(candidate.resolve()))
    missing = missing_station_daily_dates(
        ledger, stations=TARGET_STATIONS, start_date=start_date, end_date=end_date,
    )
```

实施时将归档枚举、排序也置于 `if missing` 下，仅包住现有扫描，不把整块抽去另一层。导入有效候选的所有新日期是现有规则，即便有的日期在本周之外。不额外限定只进入 `missing`，以免退化历史填充。保留站点来源、变更和分段保存。旧档解析异常意味着尝试下一候选，范围可以收至经过实测的文件/解析错误族。真实文件下载处的范围校验还处于重试段，直接删除它会改变重试。台账再次校验虽重复，却验证了回调交回的文件。若未来统一为一次，应让持有下载目标路径的调用者在重试内返回已解析数据与来源路径，并维持清理仅限本次拥有的错误文件。此轮建议先留下这两处。

验证已有数值、已有 `None` 都不被旧档覆盖，历史区间多余日仍照原规则导入；完整台账可跳过历史扫描且无新增记录；城市第二个段站单不一致时原文件字节不变，先前下载文件保留；成功多段只保存一次且来源和有效快照保留。站点日键齐全可以有缺测值，但出图每天至少有一个站有效。这个统计级判断保留在 `build_station_week_payload`。

## 4. 上年同期与区县：保留精确缓存，拿掉转发壳

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
| --- | --- | --- |
| 周图 `_prepare_prior_city_month` L1886–1950、`_prepare_county_comparison` L2056–2117，缓存 `_validate_official_file` L85–92 | 两项混合有网与本地，区县校验只是调用解析器再返回 True | 在线分别保留报表参数，区县直接传解析器。上年继续显式核验完整月份 |

~~~text
在线上年：_prepare_prior_city_month → prior_city_month_cache_query
  → acquire_official_report → 索引命中 / 历史候选 / downloader
  → _validate_official_file → validate_prior_city_month
  → parse_city_daily → validate_city_daily_range
  → 保存来源 → _assemble_weekly_payload → parse_city_daily → calendar_values
在线区县：_prepare_county_comparison → county_comparison_cache_query
  → acquire_official_report → _validate_official_file
  → validate_county_comparison_export → parse_county_comparison
  → 缓存未中时分别重试选站与导出 → _assemble_weekly_payload → parse_county_comparison
离线：各 _prepare → _reuse_previous_file → require_manual_file
  → _assemble_weekly_payload 解析
检查：weekly_preparation_status.is_valid → 上年检查目标城市非空，区县解析
~~~

```python
        def validate_prior_city_month(path: Path) -> bool:
            parsed = parse_city_daily([path])
            validate_city_daily_range(
                parsed, start_date=prior_month_start, end_date=prior_month_end
            )
            return True
```

```python
        def validate_county_comparison_export(path: Path) -> bool:
            parse_county_comparison(path)
            return True
```

```python
def _validate_official_file(
    path: Path, validator: Callable[[Path], object]
) -> None:
    if not is_official_xls(path):
        raise OfficialReportCacheError(f"不是平台官方导出的BIFF8 Excel：{path}")
    result = validator(path)
    if result is False:
        raise OfficialReportCacheError(f"官方Excel内容校验未通过：{path}")
```

```python
# 区县在线缓存调用。parse_county_comparison 负责工作表和目标区县的数据契约。
county_path, county_cache = acquire_official_report(
    index_path=WEEKLY_OFFICIAL_CACHE_INDEX_PATH,
    cache_root=WEEKLY_LOCAL_CACHE_ROOT,
    category="weekly_county_cumulative_comparison",
    query=county_comparison_cache_query(county_start, cutoff),
    destination=raw / county_name,
    validator=parse_county_comparison,
    downloader=download_county_comparison,
    historical_roots=[OUTPUT_ROOT],
)
```

官方缓存仅把 `result is False` 当失败，解析器返回区县列表并对资料不符抛错，所以可直接传递。上年验证器还检查整个日期范围，有独立工作。旧的宽松离线检查只看目标城市，不能在拆分时不经确认就强制所有老归档通过新缓存口径。先维持两种范围契约，展示差异给项目所有者并测试老期次。两种查询键保留，因为整月审核与年初累计原始报表有不同的业务身份。官方缓存的格式、内容、摘要、复制、索引与历史记录留在共享模块。没有必要增设一个泛用“什么报表都下载”函数。

上年下载回调接受的 `destination` 由接口提供，但下载器先写自己的命名文件，缓存层再归档，改成 `_destination` 即可表达未使用。缓存注册、历史候选说明和输出 JSON 的来源路径都保留。一轮内重复解析仅在可证明选中的是同一已核验内容、并保证复制证据一致时才合并。跨两个独立进程重读有实际价值。测试同范围两种报表不会混用缓存，错误缓存拒绝，旧上年仅有目标城市的快照行为单列，区县缺目标数据仍失败。

## 5. 噪声：按区间直接识别材料，错误报告沿同一次读取产生

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
| --- | --- | --- |
| 周图 `_prepare_weekly_noise` L2120–2177，`run_noise_download` L1172–1241，`_assemble_weekly_payload` L2213–2245 | 准备按命名查找并计数，失败再按文件头检查，组装重新按名称片段分流 | 同一个具体期间清单贯穿指南、读取和按需下载。每一段只记一种角色 |

~~~text
准备/离线：_prepare_weekly_noise → _reuse_previous_file
  → accepted → _valid_cached_download → noise_file_has_coverage
  → parse_noise_query_rows → validate_noise_coverage
缺段在线：_download_with_retry → run_noise_download
  → 按需登录进程 → 噪声下载进程 → ARCHIVE 中寻找材料并复制
缺段离线：weekly_manual_filenames → 再用 _valid_cached_download 猜缺什么
组装：_assemble_weekly_payload → 按文件名分类 → parse_noise_query_rows
  → merge_noise_records → calculate_noise_rates → 缺测记录
检查：weekly_preparation_status.is_valid → noise_file_has_coverage → 同覆盖检查
~~~

```python
        if item is not None
    ]
    # 一月1—2日可能没有可下载的“末两日前审核段”。其余日期需要两段齐全。
    required_noise_count = 1 if reviewed_end < date(cutoff.year, 1, 1) else 2
    if len(cached_noise) == required_noise_count:
        noise_paths, noise_archive = cached_noise, raw
    else:
        if existing_only:
            missing_noise = [
                filename
                for _, filename in weekly_manual_filenames(report_date)
                if filename.startswith("噪声")
                and not _valid_cached_download(raw / filename)
            ]
            raise WeeklyChartError(
                "手动补数目录缺少文件或文件内日期/站点不完整："
                + "、".join(missing_noise)
                + "。请查看“原始数据\\手动补数说明.txt”。"
            )
        noise_paths, noise_archive = _download_with_retry(
            "噪声周表达标率数据",
            lambda: run_noise_download(cutoff, run_dir),
        )

    return noise_paths, noise_archive
```

```python
    reviewed_current = []
    raw_current = []
    for noise_path in noise_paths:
        if "_审核_本年截至末两日前_" in noise_path.name:
            reviewed_current.extend(
                parse_noise_query_rows(noise_path, "本年审核（截止日前两日以前）")
            )
        elif "_原始_本年末两日_" in noise_path.name:
            raw_current.extend(
                parse_noise_query_rows(noise_path, "本年原始（截止日最近两日）")
            )
    noise_records = merge_noise_records(
        reviewed_current,
        raw_current,
    )
    noise_rates, noise_site_checks = calculate_noise_rates(
        noise_records,
        cutoff=cutoff,
    )
    noise_missing_records = [
        {"date": day, "site": site, "handling": "空白且不计入该站点分母"}
        for site, check in noise_site_checks.items()
        for day in check.get("缺测日期", [])
    ]
    if noise_missing_records:
        print(
            "  提示：噪声站点数据存在单站断网缺测，已保留空白并从该站点分母剔除："
            + "、".join(
                f"{item['date']} {item['site']}" for item in noise_missing_records
            )
        )
    county_rows = parse_county_comparison(county_path)

```

```python
# 拟稿中的本年噪声区间。下载归档中的其他资料继续留在各自归档。
year_start = date(cutoff.year, 1, 1)
reviewed_end = cutoff - timedelta(days=2)
raw_start = max(year_start, cutoff - timedelta(days=1))
segments = []
if reviewed_end >= year_start:
    segments.append((
        "本年审核（截止日前两日以前）", year_start, reviewed_end,
        f"噪声日均值_审核_本年截至末两日前_{year_start}至{reviewed_end}.xlsx",
    ))
segments.append((
    "本年原始（截止日最近两日）", raw_start, cutoff,
    f"噪声日均值_原始_本年末两日_{raw_start}至{cutoff}.xlsx",
))
rows_by_segment = []
for source_label, start, end, filename in segments:
    path, rows = read_noise_material(filename, source_label, start, end)
    # 每段读取失败时由调用者展示真正的路径和错误，由外层决定是否下载。
    rows_by_segment.append(rows)
reviewed_rows = rows_by_segment[0] if len(segments) == 2 else []
noise_records = merge_noise_records(reviewed_rows, rows_by_segment[-1])
```

拟稿的 `read_noise_material` 契约很小：按本节分段和第 6 节候选顺序打开文件，解析并检查站日覆盖，返回选定路径及同一次解析结果。路径用于检查和来源审计。离线生成遇错时可直接报告首个有内容的失败，清单应尽量列出各段失败。在线缺段时用既有子进程取得归档后，将它放回同一分段解释流程。替换归档通配前，须核对下载器正式名称与历史样本，对名字准确却内容错误的文件也要阻断。保留归档路径与日志。在现稿中，文件头正常但覆盖失败可导致缺项为空，消除第二轮猜测即可解决。取消 `report_date` 在本函数中的纯转发、必需段数与过滤 `None`。区间先生成，读取自然按审核再原始进行。

保留单日一站缺测剔除该站分母、两站及以上阻断、原始段覆盖重复审核记录、按站先算再按片区聚合、站名规范化。文件覆盖检查保护候选，统计保护最终数据，分别有意义。只有证明使用的是相同已检查内容时才省解析或覆盖检查。正式与样例的缺测记录可以直接索引 `check["缺测日期"]`，因为该字典由 `calculate_noise_rates` 内部生成。样例仅当测试锁定全部样例天数和站点齐全后，才可把不可达提示去掉。测试年初仅原始段、普通两段、重叠、大小和文件头正确但日期错误、单站与双站缺测，核对来源字符串和统计分母。

## 6. 旧档复用、四站快照和检查清单

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
| --- | --- | --- |
| 周图 `_reuse_previous_file` L181–226，`require_manual_file` L1721–1728，`_prepare_weekly_station_daily` L1953–2053 | 候选的查找、合法性判断、复制在一起。检查只看当前，生成可复制旧材料。部分调用重复判断空值 | 让候选读取共用一条顺序，检查不改目录，离线生成才复制。通用缺文件提示保留一次 |
| 周图 `weekly_manual_filenames` L303–364、`weekly_preparation_status` L2403–2503 | 日期数据先变文件名，再按子串分支找解析器和标签 | 清单顺着五项材料读取，日期、行动和中文标签放在同一处或同一业务段 |

```python
def _reuse_previous_file(
    run_dir: Path,
    filename: str,
    semantic_validator: Callable[[Path], bool] | None = None,
) -> Path | None:
    """Copy a completed, content-valid download from an earlier same-day run."""

    def accepted(path: Path) -> bool:
        if not _valid_cached_download(path):
            return False
        if semantic_validator is None:
            return True
        try:
            return bool(semantic_validator(path))
        except Exception:
            return False

    target = run_dir / "原始数据" / filename
    if accepted(target):
        return target
    day_dir = run_dir.parent
    if not day_dir.is_dir():
        return None
    previous_runs = sorted(
        (
            item
            for item in day_dir.iterdir()
            if item.is_dir() and item.resolve() != run_dir.resolve()
        ),
        key=lambda item: item.name,
        reverse=True,
    )
    for previous_run in previous_runs:
        candidate = previous_run / "原始数据" / filename
        if not accepted(candidate):
            progress(
                "      已跳过内容日期或站点范围不符的旧缓存："
                f"{previous_run.name}\\{filename}",
                flush=True,
            )
            continue
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(candidate, target)
        progress(f"      已复用当天先前成功下载：{filename}", flush=True)
        return target
    return None
```

```python
        else:
            station_path = _reuse_previous_file(
                run_dir,
                station_name,
                valid_station_week_cache,
            )
            if station_path is None:
                require_manual_file(station_path, station_name)
            station_records = parse_station_daily(station_path)
            station_reuse = {
                "status": "existing_run_official_file",
                "source_file": str(station_path.resolve()),
            }
```

```python
# 如保留原站点位置，先消除调用前和调用内重复的 None 判断。
station_path = require_manual_file(
    _reuse_previous_file(
        run_dir, station_name,
        lambda path: validate_station_week_file(path, week_start),
    ),
    station_name,
)
```

下一步把同日候选搜索和复制拆开。可让 `_find_previous_file` 在相同目录顺序下返回首个可用路径，并报告当前和旧文件的拒绝原因；调用者需要复制时才写盘。另一个更连续的办法是沿用一个函数加关键字 `copy_to_run=False`，在唯一成功位置决定是否复制。倾向前者，因为旧文件查找本身可用作无副作用的检查，复制与写审计留在外层。复制到当前目录的路径仍是原输出字段，检查可以显示选中的旧路径。若项目要求“当前目录独立齐全才算准备完成”，准备阶段保留这个严格检查，离线取材仍可按单独注明的兼容策略复用。**实施须先确认完成清单是否容许依赖同日旧目录**，最终完成标记应仍能用当前期次文件独立复核。当前代码允许旧回退，不能当作已经具有同一契约。

四站在生成侧已有快照时失败会抛错，检查侧则把失败转成布尔值并再试旧格式。将 `read_station_daily_run_snapshot` 放在共用材料读取中的同一位置，保留自然周与站点规则。建议检查也明确报告存在的坏快照。它没有城市人工有效值的覆盖风险，若业务允许原始官方四站报表救援，应做成明确恢复动作，并在两端共同使用策略。检查侧可继续列出其余四项，以便一次补齐材料。

**检查组织拟稿**

```python
def inspect_weekly_materials(report_date, run_dir, inspect):
    # 同一份期间计算与顺序。inspect 为清单登记失败，或为生成直接抛错。
    periods = weekly_periods(report_date)
    city = inspect("本年城市日均", lambda: read_local_city(run_dir, periods))
    prior = inspect("上年同月审核", lambda: read_local_prior_city(run_dir, periods))
    stations = inspect("四国控站日均", lambda: read_local_stations(run_dir, periods))
    county = inspect("区县累计同比", lambda: read_local_county(run_dir, periods))
    noise = inspect("噪声周表", lambda: read_local_noise(run_dir, periods))
    return city, prior, stations, county, noise
```

这是五项顺序的接口拟稿。若采用，`weekly_periods` 只做汇报日到业务区间的纯计算，可用具名局部值或返回元组，业务入口应明确解包。现有清单的审核、原始两个标签及先后顺序用于指导手补，分组可在输出内部展开，不能随示例中一个组标签丢失。五项读者只有城市和噪声需要较多流程。上年及区县若只是用共用候选读取，直接写在对应行，避免为上面示意函数名再造薄包装。可用一个局部小函数补一项检查异常，避免各项各写 `try/except`。工程错误继续交顶层堆栈报告；只捕获已经辨识的文件、格式、材料范围错误。人工指南继续负责告诉人补哪个日期、哪种 Excel，与检查共用日期/文件名，并不需要共用打印。

验证同日目录排序、当前有效优先、当前坏而旧有效、坏旧档跳过、全无、检查零写入、复制后路径和来源一致、坏快照优先规则、各候选被拒原因，以及检查未通过仍保留其它已取得材料。现有 `_valid_cached_download` 与正式缓存的严格 BIFF8 合同不同。兼容旧 BIFF 或 ZIP 签名的校验保留到读材料边界，确认格式子集后才能合并。泛捕获放宽了旧文件跳过范围，收窄前先构造解析厂商格式失败的样本。

## 7. 五项材料变成 JSON：缩短传递，保留业务变换

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
| --- | --- | --- |
| 周图 `download_payload` L2307–2400、`_assemble_weekly_payload` L2180–2304 | 16 项参数由唯一调用者把材料、统计日期和审计交给组装层 | 同一个结果位置直接使用已命名局部值。开头周期字段、各材料统计、来源一起读得见 |

```python
    return _assemble_weekly_payload(
        calendar_raw=calendar_raw,
        calendar_reviewed=calendar_reviewed,
        city_reuse=city_reuse,
        county_cache=county_cache,
        county_path=county_path,
        current_daily=current_daily,
        cutoff=cutoff,
        noise_archive=noise_archive,
        noise_paths=noise_paths,
        prior_cache=prior_cache,
        prior_cutoff=prior_cutoff,
        prior_path=prior_path,
        report_date=report_date,
        station_records=station_records,
        station_reuse=station_reuse,
        week_start=week_start,
    )
```

```python
# 五项材料都已准备好。保持出错先后，再按 JSON 结构摆放结果。
prior_daily = parse_city_daily([prior_path])
city_days, city_means = city_week_payload(current_daily, week_start)
station_days, station_missing = build_station_week_payload(station_records, week_start)
# 保留站点缺测提醒。按上节已明确分段的记录计算噪声。
noise_rates, noise_site_checks = calculate_noise_rates(noise_records, cutoff=cutoff)
county_rows = parse_county_comparison(county_path)

return {
    "report_date": report_date.isoformat(),
    "cutoff": cutoff.isoformat(),
    "week_start": week_start.isoformat(),
    # 其余原字段原样列在这里，特别是月历、来源、缓存和人工修正。
    "city_days": city_days,
    "city_means": city_means,
    "city_daily_local_reuse": city_reuse,
    "station_days": station_days,
    "station_missing_records": station_missing,
    "station_daily_local_reuse": station_reuse,
    "county_rows": county_rows,
}
```

第一步可直接把返回字典和处理移回原唯一调用者。模式拆开后两端仍要共用业务统计，最终只让各材料读者返回自身需要的少量字段，再按原字段分区构造 JSON。示例只演示连续阅读位置，实际保留 L2249–2304 的全部字段，验证字段无冲突与类型一致，避免用大字典盲目合并或把 16 个参数装进一个 opaque 对象。暂不把统计提前到每次下载后，当前是五项都取得后再算，改次序会影响失败时已保留的材料。

`city_week_payload`、`calendar_values`、`build_station_week_payload`、`calculate_noise_rates` 都把业务数据转成不同图表口径，适合留作明确的统计单元。上年和本年的月历共 4 个序列，前置日规则不同。场景中需比较完整 JSON（城市名、日期、排名、空值、站点、噪声百分比、月历前置日期、县区排序、审计来源）；同一用例的临时根路径应按确定规则统一后比较。对已经以往真实归档补数得到的结果，本轮只有静态证据，须在隔离副本中补验。

## 8. 设计确认顺序与阅读验收

1. 先确认两个原则。快照一旦选中，损坏时明确停止。手补清单仍能指出本目录必须放哪些文件，同日历史仅作为可见的兼容取材。第一项直接消除 3.1-R 中虽共用选择器但仍可绕过的缺陷。第二项涉及对归档自足性的理解，推荐正式准备完成时以本期次自足为准，离线手补保留同日复用。
2. 先只实施城市 A49 端到端路径，锁定 JSON 和指向快照或 Excel 的错误。把旧测试中只调用选择器的部分换成真实检查与生成路线的交叉矩阵。随后移除两个城市转发器。
3. 模式分流后，逐项缩减站点、上年、区县和噪声的离线透传。调整台账前后做写入断言与审计比较。去掉组装参数层应独立于更改数据含义，便于对照。
4. 最后从菜单再读一次。读者先看到“准备”，再看到“检查”和“生成”；在城市一步内能判定读哪份以及何时停止；在台账补缺一步能区分内存、正式台账和导出。在拟稿采用时，`existing_only` 由五项入参缩为 CLI 上的单次分流，两个快照布尔旗标及 16 项编排透传可去除，两个缓存查询键和所有来源数据仍有明确落点。这些数字是拟稿影响范围，实施后还应按相同路径复数跳转。

应跑关联周图及缓存/台账测试，再用临时目录和合成资料调用检查及离线出图的业务入口，外部脚本和平台只用隔离替身。对比有效输入的基准 JSON 全树；测试必要的拒绝场景、状态标记和写盘次数。若缺历史真实档案，记录其对应的边界并保留测试限制。本轮完成源码、调用引用核对和第 2 节的隔离分支实验。真实归档、完整测试、Excel/WPS/图片及正式 JSON 等价性留到实施后验证。

相对 3.1-R，这里保留其有效修复和防御分析，进一步把 B-16 的拆函数改成在运行入口拆权限与数据流。B-13 的公共读取继续承载共用规则，同时消除两个只固定布尔值的转发器；B-10 的异常收窄以“材料错误还是程序错误”区分，查找候选时可按规则跳过，选中的快照在坏时必须报错。与 `docs/independent_audit_B.md` L439、L631、L765 及 `docs/batch3_design_audit_and_checklist.md` L244、L347–357 对照。

这一轮不优先改 `QUIET_OUTPUT`。launcher 确实传 `--quiet`，`progress` L113–116 与 `main` L2606–2609 组成容易追踪的一对；现在给五项传入 `quiet` 或 logger 会新增透传。仍有需要显示的缺测提示、失败原因、WPS 相关诊断。保留模板检查、权限与格式防御、官方缓存的原子复制、台账保存边界。噪声站名处理、月历及排名没有足以抵消扰动的更改理由。

## 附录：周图函数存在必要性逐项表

行号指 `generate_weekly_charts.py`。上文覆盖主要业务路径，本表也列出外围的 CLI、样例及出图函数，方便按名字找到原定义。

| 函数 | 起止行 | 为什么定义及研究判定 |
| --- | --- | --- |
| `progress` | 113–116 | 打印可选进度，保留单一开关 |
| `wps_export_powershell_executable` | 119–142 | 定位 WPS 所需 PowerShell 7，保留环境边界 |
| `_valid_cached_download` | 160–178 | 旧材料格式与文件可用性，保留轻量初筛 |
| `_reuse_previous_file` | 181–226 | 给当前和同日旧材料选优并复制，拆读取与物化责任 |
| `_reuse_previous_file.accepted` | 188–196 | 候选文件头与业务内容校验，随选择机制合并 |
| `_download_with_retry` | 229–245 | 仅对可重试的请求重试，保留并维持失败信号 |
| `parse_args` | 248–281 | CLI 参数解析，保留 |
| `previous_year` | 284–288 | 上年日期映射兼容闰日，保留 |
| `resolve_existing_run_dir` | 291–300 | 接受期次目录或原始数据子目录，保留 |
| `weekly_manual_filenames` | 303–364 | 手补指南业务菜单，保留并共用期间，不靠子串反解 |
| `write_manual_input_guide` | 367–390 | 归档可供人使用的说明，保留 |
| `load_county_comparison_stations` | 394–484 | 区县平台选站，保留在平台边界 |
| `last_completed_sunday` | 487–492 | 自然周起算，保留 |
| `rank_eq` | 495–498 | 并列排名规则多处共用，保留 |
| `parse_station_daily` | 501–527 | 站点外部 Excel 转内存记录，保留 |
| `build_station_week_payload` | 530–557 | 生成四站周数据与缺测列表，保留 |
| `validate_station_week_file` | 560–564 | 旧文件可出图校验，保留；同一选中文件可回用解析数据 |
| `validate_station_daily_range` | 567–588 | 四站下载区间完整性，保留；与出图缺测验证不同 |
| `prepare_station_daily_from_ledger` | 591–731 | 按历史、下载、保存、物化组织，保留并简化 |
| `select_city_run_snapshot` | 735–738 | 只选路径，合入共同读取 |
| `city_week_payload` | 741–776 | 计算周排名和周均，保留；周 PM2.5 值先决条件明确 |
| `calendar_values` | 779–798 | 月历各指标、前置日期与留空规则，保留 |
| `parse_county_comparison` | 801–903 | 解析区县范围并计算排名，保留 |
| `parse_noise_query_rows` | 906–1032 | 噪声读取、站名与外部格式转换，保留 |
| `parse_noise_query_rows.find_index` | 970–975 | 查表头列，下沉在解析器内保持局部 |
| `parse_noise_query_rows.serialized` | 985–990 | 行值转成可序列化值，保持与表格读取相邻 |
| `parse_noise_query_rows.station_type_code` | 999–1004 | 区分站类型和告警值来源，保留局部 |
| `merge_noise_records` | 1038–1051 | 按站和日合并，原始优先且顺序稳定，保留 |
| `validate_noise_coverage` | 1054–1090 | 判断每天是否缺站并阻断，保留 |
| `noise_file_has_coverage` | 1093–1100 | 缓存布尔适配，解析结果共用后可取消 |
| `calculate_noise_rates` | 1103–1169 | 按站和片区统计，保留 |
| `run_noise_download` | 1172–1241 | 会话、平台子进程、日志、归档，保留 |
| `build_sample` | 1244–1391 | 样例隔离入口，保留并共用生成契约 |
| `validate_city_daily_range` | 1394–1412 | 校验城市/date 键，保留 |
| `prepare_city_daily_from_ledger` | 1415–1519 | 来源分层补全和统一保存，保留 |
| `apply_weekly_city_effective_values` | 1522–1588 | 在线人工确认流程及快照审计，保留 |
| `reuse_historical_national_stations` | 1591–1612 | 在线历史站单来源，评估按需调用；离线取消读取 |
| `prior_city_month_cache_query` | 1615–1626 | 上年精确缓存键，保留 |
| `county_comparison_cache_query` | 1629–1646 | 区县精确缓存键，保留 |
| `_read_city_daily_snapshot` | 1649–1679 | 读取契约合入共用优先级逻辑 |
| `read_city_daily_run_snapshot` | 1682–1688 | 固定传 effective=False 的转发，业务入口覆盖后删除 |
| `read_city_daily_effective_run_snapshot` | 1691–1697 | 固定传 effective=True 的转发，业务入口覆盖后删除 |
| `read_station_daily_run_snapshot` | 1700–1718 | 真实的日期、内容解析和快照契约，保留 |
| `require_manual_file` | 1721–1728 | 给人可行动的缺文件提示，保留一次输入判断 |
| `_prepare_current_city_daily` | 1731–1883 | 在线城市准备有独立职责，剥除离线部分 |
| `_prepare_current_city_daily.valid_city_week_cache` | 1744–1748 | 原始表可出图检查，迁入共用离线读取 |
| `_prepare_prior_city_month` | 1886–1950 | 在线完整月份缓存/下载职责，离线提取可直接见于材料清单 |
| `_prepare_weekly_station_daily` | 1953–2053 | 在线四站回调与台账，剥除离线部分 |
| `_prepare_weekly_station_daily.valid_station_week_cache` | 1965–1967 | 直接转发，合至调用行或同一次解析 |
| `_prepare_county_comparison` | 2056–2117 | 在线县区站单、报表和缓存，剥除离线部分 |
| `_prepare_weekly_noise` | 2120–2177 | 在线只在缺段时取平台数据，正确的区间检查放共用读取位置 |
| `_assemble_weekly_payload` | 2180–2304 | 唯一一次的 16 项全量转发，取消独立层 |
| `download_payload` | 2307–2400 | 保留为在线准备顺序，模式分流一次 |
| `weekly_preparation_status` | 2403–2503 | 用户需要整份检查结果，保留展示边界 |
| `weekly_preparation_status.friendly_label` | 2418–2433 | 从名称猜标签，同业务材料声明后可取消 |
| `weekly_preparation_status.is_valid` | 2435–2463 | 重复分发，换成真正的材料读取 |
| `write_weekly_preparation_status` | 2506–2525 | 打印与归档真值，保留 |
| `generate_weekly_outputs` | 2528–2603 | 模板、PowerShell、WPS 与导出验收边界，保留 |
| `main` | 2606–2752 | 入口统一出错与运行标记，保留 |
| `download_missing_city_range` | 1831–1847 | 在线城市台账按分段下载，封装日期、审核标记和重试有独立意义 |
| `validate_prior_city_month` | 1911–1916 | 用同一期间做正式缓存内容校验，包含实际业务条件 |
| `download_prior_city_month` | 1918–1933 | 官方缓存未命中才获上年资料，保留参数契约 |
| `download_missing_station_range` / `perform_download` | 2001–2040 / 2010–2035 | 第一个选择站点并交给重试，后者保证异常响应可清理并触发重试，留待试验合规并层 |
| `validate_county_comparison_export` | 2072–2074 | 只有解析和恒真返回，删除并直接传解析器 |
| `download_county_comparison` | 2076–2102 | 先获得平台站列表再导报表，保留这条独立平台操作 |

生产依赖按边界阅读。 `briefing_launcher.py` 负责用户选择及两次启动。 `official_report_cache.py` 负责精确键、缓存保存及候选选择。 `city_daily_ledger.py`、`station_daily_ledger.py` 负责长期台账加载、更新和保存。 `generate_daily_charts.py` L318、L432、L1808 提供 Excel 读入、城市日值解析、平台导出。 `generate_briefing.py` L296 是城市下载，`pollutant_source_policy.py` 提供对审核与原始的分段。 `noise_briefing/noise_download.py` 提供平台归档，`chart_runtime/update_weekly_excel_native.ps1` 和 WPS 脚本消费周图输出。现有引用核对表明两种完成标记有兼容用途，城市转发入口至少有测试锚定，旧站点验证也有 Mock。拟取消函数都应在实施前再执行全仓搜索并迁移相应测试。
