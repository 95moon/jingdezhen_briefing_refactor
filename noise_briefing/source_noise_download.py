# 导读：声源识别平台下载与汇总模块，采集本周夜间声源记录并更新持久化声源台账 JSON。
"""下载声源识别平台的本周夜间记录，并汇总到周表可用的 JSON。

夜间声源来自单独的平台。先取得指定期间的识别记录，再由 summarize_source() 汇总，写入统计结果供噪声简报使用。
"""

from __future__ import annotations

# 标准库
import argparse
import json
import sys
import warnings
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any

# 第三方库
from openpyxl import load_workbook
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

PROJECT = Path(__file__).resolve().parent
if str(PROJECT.parent) not in sys.path:
    sys.path.insert(0, str(PROJECT.parent))

# common/file_io.py 防止多个任务同时改写同一文件。
from jingdezhen_air.common.file_io import ledger_write_lock, write_json_atomically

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
    message="Workbook contains no default style", module="openpyxl.styles.stylesheet")


SOURCE_LEDGER = PROJECT / "private" / "source_noise_ledger.json"


class SourceDownloadError(RuntimeError):
    """查询或下载夜间声源记录失败时，向调用方说明原因。"""

    pass


# ── 页面交互、诊断与报表下载 ──
def parse_args() -> argparse.Namespace:
    """解析声源下载和输出选项。"""
    parser = argparse.ArgumentParser(description="下载本周夜间声源识别数据")
    parser.add_argument("--report-date", type=date.fromisoformat, default=date.today())
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--headed", action="store_true")
    return parser.parse_args()


def click_visible_text(page, text: str) -> None:
    """点击文字匹配的可见控件。"""
    matches = page.get_by_text(text, exact=True).all()
    target = next((item for item in matches if item.is_visible()), None)
    if target is None:
        raise SourceDownloadError(f"页面中未找到“{text}”。")
    target.click()


def save_diagnostics(page, output_dir: Path) -> None:
    """保存声源查询失败截图。"""
    try:
        page.screenshot(path=str(output_dir / "声源平台失败诊断.png"), full_page=True)
    except Exception:
        pass


def download_source_excel(page, report_date: date, output_dir: Path) -> Path:
    """按时段查询并捕获导出响应，保存声源表格。"""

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

    def capture_response(response) -> None:
        """页面收到响应时才执行此监听器，仅把符合导出条件的内容留给外层。"""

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
        response_metadata: dict[str, Any] = {
            "url": url,
            "status": response.status,
            "content_type": content_type,
            "content_disposition": disposition,
        }
        try:
            response_bytes = response.body()
        except Exception as error:
            response_metadata["body_error"] = str(error)
        else:
            response_metadata["body_length"] = len(response_bytes)
            response_metadata["signature"] = response_bytes[:16].hex()
            if response_bytes:
                binary_responses.append((url, response_bytes, headers))
        response_log.append(response_metadata)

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
        encoding="utf-8")

    if download is not None:
        suggested = download.suggested_filename.lower()
        suffix = ".xls" if suggested.endswith(".xls") else ".xlsx"
        source_report_path = output_dir / f"{filename_stem}{suffix}"
        download.save_as(str(source_report_path))
        return source_report_path

    for _, body, _ in reversed(binary_responses):
        if body.startswith(b"PK"):
            source_report_path = output_dir / f"{filename_stem}.xlsx"
        elif body.startswith(b"\xd0\xcf\x11\xe0"):
            source_report_path = output_dir / f"{filename_stem}.xls"
        else:
            continue
        source_report_path.write_bytes(body)
        return source_report_path

    raise SourceDownloadError(
        "点击导出后平台既未触发下载，也未返回可识别的 Excel 数据；"
        "诊断已保存为“声源平台导出响应.json”。"
    )


# ── 文本清理、时间解析和次数排序 ──
def normalize_source_text(value: Any) -> str:
    """统一声源类别文本供分组计数。"""
    return str(value or "").strip()


def parse_datetime(value: Any) -> datetime:
    """按支持的格式解析时间，失败时报错。"""
    if isinstance(value, datetime):
        return value
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(normalize_source_text(value), pattern)
        except ValueError:
            continue
    raise SourceDownloadError(f"无法识别声源时间：{value}")


def _sort_source_counts(counter: Counter[str]) -> list[tuple[str, int]]:
    """排列声源类别及次数。"""
    return sorted(counter.items(), key=lambda item: (-item[1], item[0]))


# ── 声源统计、结果写出与入口 ──
def write_source_statistics(records: list[dict[str, Any]], output_dir: Path) -> Path:
    """汇总各站声源次数并保存统计文件。"""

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
    # 同一日期内汇总声源类别与次数，逐日明细和跨日累计分别输出。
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
            for name, count in _sort_source_counts(large_total):
                percentage = count / total * 100 if total else 0.0
                lines.append(f"{name}：{count}条（{percentage:.1f}%）")
        else:
            lines.append("平台导出未提供大类别统计。")

        lines.extend(["", "二、全市声源小类别"])
        for name, count in _sort_source_counts(small_total):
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
            lines.append(f"{site}：共{station_total}条；主导声源={source}（{dominant_count}条）")
            for name, count in _sort_source_counts(counts):
                lines.append(f"  {name}：{count}条")

    output = output_dir / "声源类型统计.txt"
    output.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return output


def summarize_source(path: Path, output_dir: Path) -> Path:
    """读表按夜间时段归类，写入统计结果和台账。"""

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
            if "录音开始时间" in {normalize_source_text(value) for value in row}
        ),
        None,
    )
    if header_index is None:
        raise SourceDownloadError("声源识别导出文件缺少“录音开始时间”表头。")
    headers = [normalize_source_text(value) for value in values[header_index]]
    required = ("录音开始时间", "站点名称")
    if any(name not in headers for name in required):
        raise SourceDownloadError("声源识别导出文件字段不完整。")

    counters: dict[tuple[str, str], Counter[str]] = defaultdict(Counter)
    large_counters: dict[tuple[str, str], Counter[str]] = defaultdict(Counter)
    for raw in values[header_index + 1 :]:
        row = {headers[index]: raw[index] for index in range(min(len(headers), len(raw)))}
        if not normalize_source_text(row.get("站点名称")):
            continue
        started = parse_datetime(row.get("录音开始时间"))
        if 7 <= started.hour < 22:
            continue
        logical_day = (
            started.date() - timedelta(days=1)
            if started.hour < 7
            else started.date()
        )
        site = normalize_source_text(row.get("站点名称"))
        source = normalize_source_text(row.get("声源小类别")) or normalize_source_text(row.get("声源大类别"))
        if not source:
            continue
        key = (logical_day.isoformat(), site)
        counters[key][source] += 1
        large_source = normalize_source_text(row.get("声源大类别")) or "未分类"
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
    # 合并前读取并核对旧台账。任何解析错误都会中止，不以空表覆盖原证据。
    with ledger_write_lock(SOURCE_LEDGER):
        try:
            existing = json.loads(SOURCE_LEDGER.read_text(encoding="utf-8"))
        except FileNotFoundError:
            existing = []
        except (OSError, ValueError) as exc:
            raise SourceDownloadError(f"无法读取已有声源台账，已保留原文件：{SOURCE_LEDGER}") from exc
        if not isinstance(existing, list):
            raise SourceDownloadError(f"已有声源台账应为记录列表：{SOURCE_LEDGER}")
        merged = {}
        for item in existing:
            if not isinstance(item, dict) or not all(
                isinstance(item.get(field), str) and item[field].strip() for field in ("date", "site")):
                raise SourceDownloadError(f"已有声源台账含无日期或站点的记录：{SOURCE_LEDGER}")
            key = (item["date"], item["site"])
            if key in merged:
                raise SourceDownloadError(f"已有声源台账重复登记：{key}")
            merged[key] = item
        for item in records:
            merged[(item["date"], item["site"])] = item
        write_json_atomically(SOURCE_LEDGER, [merged[key] for key in sorted(merged)])
    output = output_dir / "声源识别结果.json"
    write_json_atomically(output, records)
    write_source_statistics(records, output_dir)
    return output


def main() -> int:
    """在认证上下文中下载并汇总声源记录。"""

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
