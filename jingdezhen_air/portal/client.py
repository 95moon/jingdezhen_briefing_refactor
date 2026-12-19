"""空气质量平台客户端：统一保存登录会话与常用参数，转发各类报表下载。"""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Sequence


class PortalClient:
    """空气质量平台下载客户端：把登录会话、默认下载目录、是否弹出浏览器窗口存进 self，避免每次重复传参。

    用法示例：
        client = PortalClient(login_state_path=Path("private/storage_state.json"), output_dir=Path("下载数据"))
        client.download_county_daily(target_date=date(2026, 8, 27))
    """

    def __init__(
        self,
        *,
        login_state_path: Path,
        output_dir: Path | None = None,
        show_browser: bool = False,
    ) -> None:
        """初始化客户端并记住 3 个常用参数。

        参数说明：
        - login_state_path：登录会话文件路径（如 private/storage_state.json）。
        - output_dir：默认下载保存目录；建客户端时没传的话，调用下载方法时必须单独传。
        - show_browser：True 表示弹出浏览器窗口看着它点，False 表示藏在后台悄悄运行。
        """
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
        """下载平台各类统计报表（内部自动填上登录会话和是否弹出浏览器窗口）。

        关键平台参数说明：
        - output_path：下载后保存的 .xls 文件完整路径。
        - parent_labels / intermediate_labels / report_labels：左侧菜单的一级/二级/报表名称，用于从首页点进去。
        - start_date / end_date：查询的起止日期。
        - verity_state：数据审核状态（"0"=原始数据，"1"=审核数据）。
        - station_codes / station_names：要勾选的站点编码与名称清单。
        - ns_type：平台站点口径代号（例如 "2" 代表国控站）。
        - select_hourly / select_daily：是否勾选“小时值”或“日均值”。
        - hourly_window / hourly_start_hour / hourly_end_hour：按小时区间查询时的起止整点（如 1 时到 7 时）。
        - direct_report_path：报表直达网址路径；优先直达，遇 500 报错时自动改走左侧菜单。
        """
        # 用到时才导入（延迟导入），避免和老模块互相导入卡死
        import generate_daily_charts

        return generate_daily_charts.download_text_report(
            # 1. 客户端公共配置（直接从 self 取）
            state_path=self.login_state_path,
            show_browser=self.show_browser,
            # 2. 本次报表必填条件
            output_path=output_path,
            parent_labels=parent_labels,
            report_labels=report_labels,
            start_date=start_date,
            end_date=end_date,
            verity_state=verity_state,
            # 3. 本次可选筛选条件
            intermediate_labels=intermediate_labels,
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
        """下载全省 11 个设区市日均值工作簿（自动填上登录会话、输出目录和是否弹出浏览器窗口）。

        关键参数说明：
        - start_date / end_date：查询的起止日期。
        - expected_stations：期望勾中的全省国控站总数（通常为 49）。
        - verity_state："0"=原始数据，"1"=审核数据。
        - file_tag：保存文件名里的标签（如 "raw" 或 "reviewed"）。
        - ns_type：站点口径代号（默认 "2"）。
        - output_dir：本次下载保存目录；不传则用建客户端时存的默认目录。
        """
        resolved_output_dir = self._resolve_output_dir(output_dir)
        import generate_briefing

        return generate_briefing.download_city_daily_data(
            # 1. 客户端公共配置（直接从 self 取）o
            state_path=self.login_state_path,
            show_browser=self.show_browser,
            output_dir=resolved_output_dir,
            # 2. 本次下载条件
            start_date=start_date,
            end_date=end_date,
            expected_stations=expected_stations,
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
        """下载景德镇四区县单日 PM2.5 工作簿（自动填上登录会话、输出目录和是否弹出浏览器窗口）。

        参数说明：
        - target_date：要下载的统计日期（如 date(2026, 8, 27)）。
        - output_dir：本次下载保存目录；不传则用建客户端时存的默认目录。
        """
        resolved_output_dir = self._resolve_output_dir(output_dir)
        import generate_briefing

        return generate_briefing.download_county_daily_data(
            # 1. 客户端公共配置（直接从 self 取）
            state_path=self.login_state_path,
            show_browser=self.show_browser,
            output_dir=resolved_output_dir,
            # 2. 本次下载条件
            target_date=target_date,
        )

    def _resolve_output_dir(self, output_dir: Path | None) -> Path:
        """类内部小帮手：优先用本次传入的 output_dir，没传则用 self.output_dir，两者都空就报错。"""
        resolved = output_dir if output_dir is not None else self.output_dir
        if resolved is None:
            raise ValueError("必须提供 output_dir。")
        return resolved
