import json
import tempfile
import unittest
from pathlib import Path

from organize_daily_archives import ArchiveOrganizer


# [BEGINNER-GUIDE] 类 HistoricalArchiveOrganizerTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class HistoricalArchiveOrganizerTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 make_project()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 mkdir()、write_bytes()、write_text()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：字典数据。
    def make_project(self, root: Path) -> dict[str, Path]:
        chart_run = root / "每日图表归档" / "2026-08-15" / "20260815_170000"
        old_downloads = chart_run / "原始下载"
        old_downloads.mkdir(parents=True)
        (old_downloads / "城市日均.xls").write_bytes(b"chart-download")
        (chart_run / "每日图.png").write_bytes(b"chart-output")

        recap = root / "briefing_outputs" / "2026-08-14"
        recap.mkdir(parents=True)
        (recap / "城市日均审核.xls").write_bytes(b"brief-download")
        (recap / "national_stations.json").write_text("{}", encoding="utf-8")
        (recap / "briefing_sentence.txt").write_text("回顾句", encoding="utf-8")
        (recap / "calculation_details.json").write_text("{}", encoding="utf-8")

        brief = root / "每日简报归档" / "2026-08-15"
        misplaced = brief / "下载数据"
        misplaced.mkdir(parents=True)
        (misplaced / "calculation_details.json").write_text("{}", encoding="utf-8")
        prediction = brief / "前一日17时预测"
        prediction.mkdir()
        (prediction / "预测.txt").write_text("保留", encoding="utf-8")
        return {"chart_run": chart_run, "recap": recap, "brief": brief}

    # [BEGINNER-GUIDE] 函数 test_dry_run_does_not_modify_files()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、make_project()、ArchiveOrganizer()、run()、assertFalse()、assertTrue()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_dry_run_does_not_modify_files(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            paths = self.make_project(root)
            organizer = ArchiveOrganizer(root, apply=False)
            organizer.run()

            self.assertFalse(organizer.conflicts)
            self.assertTrue((paths["chart_run"] / "原始下载").is_dir())
            self.assertFalse((paths["chart_run"] / "下载数据").exists())
            self.assertTrue((paths["recap"] / "城市日均审核.xls").is_file())
            self.assertFalse((paths["brief"] / "briefing_sentence.txt").exists())

    # [BEGINNER-GUIDE] 函数 test_apply_classifies_downloads_and_outputs()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、make_project()、ArchiveOrganizer()、run()、assertFalse()、assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_apply_classifies_downloads_and_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            paths = self.make_project(root)
            organizer = ArchiveOrganizer(root, apply=True)
            organizer.run()

            self.assertFalse(organizer.conflicts)
            self.assertFalse((paths["chart_run"] / "原始下载").exists())
            self.assertEqual(
                (paths["chart_run"] / "下载数据" / "城市日均.xls").read_bytes(),
                b"chart-download",
            )
            self.assertTrue((paths["chart_run"] / "每日图.png").is_file())

            self.assertFalse((paths["recap"] / "城市日均审核.xls").exists())
            self.assertTrue((paths["recap"] / "下载数据" / "城市日均审核.xls").is_file())
            self.assertTrue((paths["recap"] / "briefing_sentence.txt").is_file())

            brief_downloads = paths["brief"] / "下载数据"
            self.assertTrue((brief_downloads / "城市日均审核.xls").is_file())
            self.assertTrue((brief_downloads / "national_stations.json").is_file())
            self.assertFalse((brief_downloads / "calculation_details.json").exists())
            self.assertTrue((paths["brief"] / "calculation_details.json").is_file())
            self.assertTrue((paths["brief"] / "briefing_sentence.txt").is_file())
            self.assertEqual(
                (paths["brief"] / "前一日17时预测" / "预测.txt").read_text(encoding="utf-8"),
                "保留",
            )
            manifest = json.loads(
                (paths["brief"] / "下载数据清单.json").read_text(encoding="utf-8")
            )
            self.assertEqual(manifest["recap_date"], "2026-08-14")
            self.assertEqual(
                manifest["files"],
                ["national_stations.json", "城市日均审核.xls"],
            )

    # [BEGINNER-GUIDE] 函数 test_conflicting_output_is_never_overwritten()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、make_project()、write_text()、ArchiveOrganizer()、run()、assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_conflicting_output_is_never_overwritten(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            paths = self.make_project(root)
            target = paths["brief"] / "briefing_sentence.txt"
            target.write_text("人工修订内容", encoding="utf-8")
            organizer = ArchiveOrganizer(root, apply=False)
            organizer.run()

            self.assertEqual(len(organizer.conflicts), 1)
            self.assertEqual(target.read_text(encoding="utf-8"), "人工修订内容")


if __name__ == "__main__":
    unittest.main()
