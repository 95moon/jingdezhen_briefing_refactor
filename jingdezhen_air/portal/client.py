"""空气质量平台门户客户端：封装登录会话并转发报表下载调用。"""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Sequence


class PortalClient:
    """保存登录会话与输出目录，按需延迟导入老模块调用平台下载函数。

    用法示例：
        client = PortalClient(login_state_path=Path("登录会话.json"), output_dir=Path("下载数据"))
        client.download_county_daily(target_date=date(2026, 8, 27))
    """

    def __init__(
        self,
        *,
        login_state_path: Path,
        output_dir: Path | None = None,
        show_browser: bool = False,
    ) -> None:
        """保存登录会话路径、默认输出目录与是否显示浏览器开关。"""
        self.login_state_path = login_state_path
        self.output_dir = output_dir
        self.show_browser = show_browser

    def download_text_report(
        self,
        *,
        output_path: Path,
        parent_labels: Sequence[str],
        report_labels: Sequence[str],
        start_date: date,
        end_date: date,
        verity_state: str,
        intermediate_labels: Sequence[str] | None = None,
        station_codes: Sequence[str] | None = None,
        station_names: Sequence[str] | None = None,
        ns_type: str | None = None,
        select_hourly: bool = False,
        select_daily: bool = False,
        hourly_window: bool = False,
        hourly_start_hour: int = 1,
        hourly_end_hour: int = 7,
        direct_report_path: str | None = None,
    ) -> Path:
        """延迟导入 generate_daily_charts，自动注入登录会话与浏览器开关后下载文本报表。"""
        import generate_daily_charts

        return generate_daily_charts.download_text_report(
            state_path=self.login_state_path,
            output_path=output_path,
            parent_labels=parent_labels,
            report_labels=report_labels,
            intermediate_labels=intermediate_labels,
            start_date=start_date,
            end_date=end_date,
            verity_state=verity_state,
            show_browser=self.show_browser,
            station_codes=station_codes,
            station_names=station_names,
            ns_type=ns_type,
            select_hourly=select_hourly,
            select_daily=select_daily,
            hourly_window=hourly_window,
            hourly_start_hour=hourly_start_hour,
            hourly_end_hour=hourly_end_hour,
            direct_report_path=direct_report_path,
        )

    def download_city_daily(
        self,
        *,
        start_date: date,
        end_date: date,
        expected_stations: int,
        verity_state: str,
        file_tag: str,
        ns_type: str = "2",
        output_dir: Path | None = None,
    ) -> tuple[Path, list[dict[str, str]]]:
        """延迟导入 generate_briefing，解析输出目录后下载城市日值工作簿。"""
        resolved_output_dir = self._resolve_output_dir(output_dir)
        import generate_briefing

        return generate_briefing.download_city_daily_data(
            state_path=self.login_state_path,
            output_dir=resolved_output_dir,
            start_date=start_date,
            end_date=end_date,
            expected_stations=expected_stations,
            show_browser=self.show_browser,
            verity_state=verity_state,
            file_tag=file_tag,
            ns_type=ns_type,
        )

    def download_county_daily(
        self,
        *,
        target_date: date,
        output_dir: Path | None = None,
    ) -> tuple[Path, list[dict[str, str]]]:
        """延迟导入 generate_briefing，解析输出目录后下载区县日均工作簿。"""
        resolved_output_dir = self._resolve_output_dir(output_dir)
        import generate_briefing

        return generate_briefing.download_county_daily_data(
            state_path=self.login_state_path,
            output_dir=resolved_output_dir,
            target_date=target_date,
            show_browser=self.show_browser,
        )

    def _resolve_output_dir(self, output_dir: Path | None) -> Path:
        """优先使用本次传入的 output_dir，其次用实例默认目录，两者皆空则报错。"""
        resolved = output_dir if output_dir is not None else self.output_dir
        if resolved is None:
            raise ValueError("必须提供 output_dir。")
        return resolved
