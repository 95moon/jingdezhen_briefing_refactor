"""下载声源识别平台的本周夜间记录，并汇总到周表可用的 JSON。"""

from __future__ import annotations

import argparse
import json
import sys
import warnings
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

try:
    from .source_noise_login import (
        SourceLoginError,
        authenticated_source_context,
        read_credentials,
    )
except ImportError:
    from source_noise_login import (
        SourceLoginError,
        authenticated_source_context,
        read_credentials,
    )


warnings.filterwarnings(
    "ignore",
    message="Workbook contains no default style",
    module="openpyxl.styles.stylesheet",
)


PROJECT = Path(__file__).resolve().parent
SOURCE_LEDGER = PROJECT / "private" / "source_noise_ledger.json"


# [BEGINNER-GUIDE] 类 SourceDownloadError
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class SourceDownloadError(RuntimeError):
    pass


# [BEGINNER-GUIDE] 函数 parse_args()
# 用途：登记并解析当前脚本支持的命令行选项。
# 内部流程：主要使用 ArgumentParser()、add_argument()、parse_args()、today()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：parse_args() 的结果。
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="下载本周夜间声源识别数据")
    parser.add_argument("--report-date", type=date.fromisoformat, default=date.today())
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--headed", action="store_true")
    return parser.parse_args()


# [BEGINNER-GUIDE] 函数 click_visible_text()
# 内部流程：主要使用 all()、next()、click()、SourceDownloadError()、get_by_text()、is_visible()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def click_visible_text(page, text: str) -> None:
    matches = page.get_by_text(text, exact=True).all()
    target = next((item for item in matches if item.is_visible()), None)
    if target is None:
        raise SourceDownloadError(f"页面中未找到“{text}”。")
    target.click()


# [BEGINNER-GUIDE] 函数 save_diagnostics()
# 用途：把当前数据持久保存，供后续运行继续使用。
# 关键输入：output_dir：output_dir 对应的目录位置。
# 内部流程：主要使用 screenshot()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def save_diagnostics(page, output_dir: Path) -> None:
    try:
        page.screenshot(path=str(output_dir / "声源平台失败诊断.png"), full_page=True)
    except Exception:
        pass


# [BEGINNER-GUIDE] 函数 download_source_excel()
# 用途：从业务平台下载需要的报表或监测数据。
# 关键输入：report_date：report_date 对应的业务日期；output_dir：output_dir 对应的目录位置。
# 内部流程：主要使用 combine()、click_visible_text()、wait_for_timeout()、fill()、press()、on()、write_text()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 target、None。
def download_source_excel(
    page,
    report_date: date,
    output_dir: Path,
) -> Path:
    cutoff = report_date - timedelta(days=1)
    start_dt = datetime.combine(cutoff, time(22, 0))
    end_dt = datetime.combine(report_date, time(7, 0))

    click_visible_text(page, "监测数据")
    click_visible_text(page, "声源识别数据")
    page.wait_for_timeout(1_000)

    start_input = page.get_by_placeholder("开始日期").first
    end_input = page.get_by_placeholder("结束日期").first
    start_input.fill(start_dt.strftime("%Y-%m-%d %H:%M:%S"))
    start_input.press("Tab")
    end_input.fill(end_dt.strftime("%Y-%m-%d %H:%M:%S"))
    end_input.press("Tab")

    # 日期已精确限定为每天夜间22:00至次日07:00，不再依赖页面的
    # “昼间/夜间”下拉标签，避免平台下拉选项偶发加载失败。
    click_visible_text(page, "搜索")
    page.wait_for_timeout(2_000)

    export_texts = [
        item for item in page.get_by_text("导出", exact=True).all() if item.is_visible()
    ]
    if not export_texts:
        raise SourceDownloadError("声源识别页面没有可见的导出按钮。")
    export_button = export_texts[0]
    if export_button.evaluate("element => element.tagName") != "BUTTON":
        export_button = export_button.locator("xpath=ancestor::button[1]")
    filename_stem = (
        f"声源识别_夜间_{cutoff.isoformat()}_22时至"
        f"{report_date.isoformat()}_07时"
    )

    # 该站点部分版本通过 XHR 返回 Excel 二进制流，浏览器不会产生标准的
    # download 事件。因此同时监听响应；若没有 download 事件，就直接保存
    # 后台返回的工作簿，避免“页面明明导出了、脚本却一直等待”的假超时。
    binary_responses: list[tuple[str, bytes, dict[str, str]]] = []
    response_log: list[dict[str, Any]] = []

    # [BEGINNER-GUIDE] 函数 capture_response()
    # 内部流程：主要使用 lower()、append()、body()、hex()、items()、get()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：None。
    def capture_response(response) -> None:
        headers = {key.lower(): value for key, value in response.headers.items()}
        content_type = headers.get("content-type", "").lower()
        disposition = headers.get("content-disposition", "").lower()
        url = response.url
        is_candidate = (
            "excel" in content_type
            or "spreadsheet" in content_type
            or "octet-stream" in content_type
            or "attachment" in disposition
            or "export" in url.lower()
        )
        if not is_candidate:
            return
        entry: dict[str, Any] = {
            "url": url,
            "status": response.status,
            "content_type": content_type,
            "content_disposition": disposition,
        }
        try:
            body = response.body()
        except Exception as error:
            entry["body_error"] = str(error)
        else:
            entry["body_length"] = len(body)
            entry["signature"] = body[:16].hex()
            if body:
                binary_responses.append((url, body, headers))
        response_log.append(entry)

    page.on("response", capture_response)
    download = None
    try:
        export_button.click(timeout=30_000)
        confirm_dialog = page.locator(".el-message-box:visible")
        confirm_dialog.wait_for(state="visible", timeout=10_000)
        confirm_export = confirm_dialog.get_by_role("button", name="导出", exact=True)
        if confirm_export.count() != 1:
            raise SourceDownloadError("保密提示框中的“导出”按钮未能唯一定位。")
        with page.expect_download(timeout=60_000) as info:
            confirm_export.click(timeout=30_000)
        download = info.value
    except PlaywrightTimeoutError:
        page.wait_for_timeout(3_000)
    finally:
        page.remove_listener("response", capture_response)

    (output_dir / "声源平台导出响应.json").write_text(
        json.dumps(response_log, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    if download is not None:
        suggested = download.suggested_filename.lower()
        suffix = ".xls" if suggested.endswith(".xls") else ".xlsx"
        target = output_dir / f"{filename_stem}{suffix}"
        download.save_as(str(target))
        return target

    for _, body, _ in reversed(binary_responses):
        if body.startswith(b"PK"):
            target = output_dir / f"{filename_stem}.xlsx"
        elif body.startswith(b"\xd0\xcf\x11\xe0"):
            target = output_dir / f"{filename_stem}.xls"
        else:
            continue
        target.write_bytes(body)
        return target

    raise SourceDownloadError(
        "点击导出后平台既未触发下载，也未返回可识别的 Excel 数据；"
        "诊断已保存为“声源平台导出响应.json”。"
    )


# [BEGINNER-GUIDE] 函数 text()
# 内部流程：主要使用 strip()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：strip() 的结果。
def text(value: Any) -> str:
    return str(value or "").strip()


# [BEGINNER-GUIDE] 函数 parse_datetime()
# 用途：把原始文件或文本转换成程序可计算的数据结构。
# 内部流程：主要使用 SourceDownloadError()、strptime()、text()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 value、strptime() 的结果。
def parse_datetime(value: Any) -> datetime:
    if isinstance(value, datetime):
        return value
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(text(value), pattern)
        except ValueError:
            continue
    raise SourceDownloadError(f"无法识别声源时间：{value}")


# [BEGINNER-GUIDE] 函数 _sorted_counts()
# 内部流程：主要使用 items()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：sorted() 的结果。
def _sorted_counts(counter: Counter[str]) -> list[tuple[str, int]]:
    return sorted(counter.items(), key=lambda item: (-item[1], item[0]))


# [BEGINNER-GUIDE] 函数 write_source_statistics()
# 用途：Write an auditable daily summary of every recognized source type.。
# 关键输入：output_dir：output_dir 对应的目录位置。
# 内部流程：主要使用 defaultdict()、write_text()、strip()、Counter()、extend()、_sorted_counts()、append()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 output。
def write_source_statistics(
    records: list[dict[str, Any]], output_dir: Path
) -> Path:
    """Write an auditable daily summary of every recognized source type."""
    by_day: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        day = str(record.get("date", "")).strip()
        if day:
            by_day[day].append(record)

    lines = [
        "声源识别类型统计",
        "统计说明：统计平台在每日22:00至次日07:00识别到的全部记录。",
        "图表规则：仅在站点夜间不达标时，显示该站点出现次数最多的小类别。",
    ]
    for day in sorted(by_day):
        next_day = date.fromisoformat(day) + timedelta(days=1)
        small_total: Counter[str] = Counter()
        large_total: Counter[str] = Counter()
        for record in by_day[day]:
            small_total.update(
                {
                    str(name): int(count)
                    for name, count in dict(record.get("all_sources", {})).items()
                }
            )
            large_total.update(
                {
                    str(name): int(count)
                    for name, count in dict(
                        record.get("all_large_sources", {})
                    ).items()
                }
            )
        total = sum(small_total.values())
        lines.extend(
            [
                "",
                "=" * 64,
                f"{day}夜间（{day} 22:00至{next_day.isoformat()} 07:00）",
                f"有效识别记录：{total}条",
                "",
                "一、全市声源大类别",
            ]
        )
        if large_total:
            for name, count in _sorted_counts(large_total):
                percentage = count / total * 100 if total else 0.0
                lines.append(f"{name}：{count}条（{percentage:.1f}%）")
        else:
            lines.append("平台导出未提供大类别统计。")

        lines.extend(["", "二、全市声源小类别"])
        for name, count in _sorted_counts(small_total):
            percentage = count / total * 100 if total else 0.0
            lines.append(f"{name}：{count}条（{percentage:.1f}%）")

        lines.extend(["", "三、各站点声源小类别"])
        for record in sorted(by_day[day], key=lambda item: str(item.get("site", ""))):
            site = str(record.get("site", "")).strip()
            source = str(record.get("source", "")).strip()
            counts = Counter(
                {
                    str(name): int(count)
                    for name, count in dict(record.get("all_sources", {})).items()
                }
            )
            station_total = sum(counts.values())
            dominant_count = int(record.get("count", 0))
            lines.append(
                f"{site}：共{station_total}条；主导声源={source}（{dominant_count}条）"
            )
            for name, count in _sorted_counts(counts):
                lines.append(f"  {name}：{count}条")

    output = output_dir / "声源类型统计.txt"
    output.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return output


# [BEGINNER-GUIDE] 函数 summarize_source()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置；output_dir：output_dir 对应的目录位置。
# 内部流程：主要使用 load_workbook()、next()、any()、defaultdict()、write_text()、write_source_statistics()、is_file()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 output。
def summarize_source(path: Path, output_dir: Path) -> Path:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.worksheets[0]
        values = list(sheet.iter_rows(values_only=True))
    finally:
        workbook.close()
    if not values:
        raise SourceDownloadError("声源识别导出文件为空。")

    header_index = next(
        (
            index
            for index, row in enumerate(values)
            if "录音开始时间" in {text(value) for value in row}
        ),
        None,
    )
    if header_index is None:
        raise SourceDownloadError("声源识别导出文件缺少“录音开始时间”表头。")
    headers = [text(value) for value in values[header_index]]
    required = ("录音开始时间", "站点名称")
    if any(name not in headers for name in required):
        raise SourceDownloadError("声源识别导出文件字段不完整。")

    counters: dict[tuple[str, str], Counter[str]] = defaultdict(Counter)
    large_counters: dict[tuple[str, str], Counter[str]] = defaultdict(Counter)
    for raw in values[header_index + 1 :]:
        row = {headers[index]: raw[index] for index in range(min(len(headers), len(raw)))}
        if not text(row.get("站点名称")):
            continue
        started = parse_datetime(row.get("录音开始时间"))
        if 7 <= started.hour < 22:
            continue
        logical_day = (
            started.date() - timedelta(days=1)
            if started.hour < 7
            else started.date()
        )
        site = text(row.get("站点名称"))
        source = text(row.get("声源小类别")) or text(row.get("声源大类别"))
        if not source:
            continue
        key = (logical_day.isoformat(), site)
        counters[key][source] += 1
        large_source = text(row.get("声源大类别")) or "未分类"
        large_counters[key][large_source] += 1

    records = []
    for (day, site), counter in sorted(counters.items()):
        source, count = counter.most_common(1)[0]
        records.append(
            {
                "date": day,
                "site": site,
                "source": source,
                "count": count,
                "all_sources": dict(counter),
                "all_large_sources": dict(large_counters[(day, site)]),
            }
        )
    output = output_dir / "声源识别结果.json"
    output.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    write_source_statistics(records, output_dir)

    # 每天只下载前一夜；将结果合并进本机台账，周表需要的前几天声源可
    # 直接复用，不必反复下载整周。
    existing: list[dict[str, Any]] = []
    if SOURCE_LEDGER.is_file():
        try:
            loaded = json.loads(SOURCE_LEDGER.read_text(encoding="utf-8"))
            if isinstance(loaded, list):
                existing = [item for item in loaded if isinstance(item, dict)]
        except Exception:
            existing = []
    merged = {
        f"{str(item.get('date', '')).strip()}|{str(item.get('site', '')).strip()}": item
        for item in existing
        if str(item.get("date", "")).strip() and str(item.get("site", "")).strip()
    }
    for item in records:
        merged[f"{item['date']}|{item['site']}"] = item
    SOURCE_LEDGER.parent.mkdir(parents=True, exist_ok=True)
    SOURCE_LEDGER.write_text(
        json.dumps(
            sorted(
                merged.values(),
                key=lambda item: (
                    str(item.get("date", "")),
                    str(item.get("site", "")),
                ),
            ),
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return output


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 内部流程：主要使用 parse_args()、resolve()、mkdir()、read_credentials()、summarize_source()、authenticated_source_context()、download_source_excel()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def main() -> int:
    options = parse_args()
    output_dir = options.output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    username, password = read_credentials()
    with authenticated_source_context(
        username,
        password,
        headed=options.headed,
        accept_downloads=True,
    ) as (_, page):
        try:
            excel_path = download_source_excel(page, options.report_date, output_dir)
        except Exception:
            save_diagnostics(page, output_dir)
            raise

    result = summarize_source(excel_path, output_dir)
    print(f"声源识别数据下载完成：{excel_path}")
    print(f"声源汇总完成：{result}")
    print(f"声源类型统计完成：{output_dir / '声源类型统计.txt'}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (SourceLoginError, SourceDownloadError, PlaywrightTimeoutError) as error:
        print(f"声源数据获取失败：{error}", file=sys.stderr)
        raise SystemExit(3)
