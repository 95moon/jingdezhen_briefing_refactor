"""V2-02 验收：门户客户端转发行为与解析函数重新导出。"""

import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

import generate_briefing
import generate_daily_charts
from jingdezhen_air.portal import parsers
from jingdezhen_air.portal.client import PortalClient


class V2PortalTest(unittest.TestCase):
    def test_download_text_report_injects_state_and_browser(self):
        client = PortalClient(
            login_state_path=Path("登录会话.json"),
            output_dir=Path("下载数据"),
            show_browser=False,
        )
        with patch.object(
            generate_daily_charts, "download_text_report", return_value=Path("out.xls")
        ) as mocked:
            result = client.download_text_report(
                output_path=Path("out.xls"),
                parent_labels=["环境空气质量"],
                report_labels=["城市日报"],
                start_date=date(2026, 8, 1),
                end_date=date(2026, 8, 27),
                verity_state="1",
                select_daily=True,
            )
        self.assertEqual(result, Path("out.xls"))
        kwargs = mocked.call_args.kwargs
        self.assertEqual(kwargs["state_path"], Path("登录会话.json"))
        self.assertIs(kwargs["show_browser"], False)
        self.assertEqual(kwargs["output_path"], Path("out.xls"))
        self.assertEqual(kwargs["start_date"], date(2026, 8, 1))
        self.assertIs(kwargs["select_daily"], True)
        self.assertIs(kwargs["select_hourly"], False)

    def test_download_city_daily_uses_default_output_dir(self):
        client = PortalClient(
            login_state_path=Path("登录会话.json"),
            output_dir=Path("默认输出"),
            show_browser=True,
        )
        with patch.object(
            generate_briefing,
            "download_city_daily_data",
            return_value=(Path("city.xls"), [{"code": "360100"}]),
        ) as mocked:
            path, stations = client.download_city_daily(
                start_date=date(2026, 8, 1),
                end_date=date(2026, 8, 27),
                expected_stations=4,
                verity_state="1",
                file_tag="批次",
            )
        self.assertEqual(path, Path("city.xls"))
        self.assertEqual(stations, [{"code": "360100"}])
        kwargs = mocked.call_args.kwargs
        self.assertEqual(kwargs["state_path"], Path("登录会话.json"))
        self.assertEqual(kwargs["output_dir"], Path("默认输出"))
        self.assertIs(kwargs["show_browser"], True)
        self.assertEqual(kwargs["ns_type"], "2")

    def test_download_county_daily_requires_output_dir(self):
        client = PortalClient(login_state_path=Path("登录会话.json"))
        with patch.object(generate_briefing, "download_county_daily_data") as mocked:
            with self.assertRaises(ValueError):
                client.download_county_daily(target_date=date(2026, 8, 27))
            mocked.assert_not_called()

            mocked.return_value = (Path("county.xls"), [])
            result = client.download_county_daily(
                target_date=date(2026, 8, 27), output_dir=Path("临时输出")
            )
        self.assertEqual(result, (Path("county.xls"), []))
        kwargs = mocked.call_args.kwargs
        self.assertEqual(kwargs["state_path"], Path("登录会话.json"))
        self.assertEqual(kwargs["output_dir"], Path("临时输出"))
        self.assertEqual(kwargs["target_date"], date(2026, 8, 27))
        self.assertIs(kwargs["show_browser"], False)

    def test_parsers_reexport_all_four_functions(self):
        expected = {
            "parse_city_daily": generate_daily_charts.parse_city_daily,
            "read_county_summaries": generate_briefing.read_county_summaries,
            "read_baseline_records": generate_briefing.read_baseline_records,
            "parse_dust_accumulation": generate_daily_charts.parse_dust_accumulation,
        }
        for name, func in expected.items():
            self.assertTrue(callable(func), name)
            self.assertIs(getattr(parsers, name), func, name)
            self.assertIn(name, parsers.__all__)


if __name__ == "__main__":
    unittest.main()
