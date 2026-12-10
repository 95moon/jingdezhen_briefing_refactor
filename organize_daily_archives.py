"""整理历史每日归档：下载材料进子目录，生成成果留在外层。

默认只预演；传入 ``--apply`` 才会修改文件。所有同名文件均先比较
SHA-256；旧版 ``.xls`` 下载报表还会逐单元格核对。数据不同会记录为
冲突并停止执行，绝不覆盖。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import sys
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path


PROJECT = Path(__file__).resolve().parent
DOWNLOAD_DIRECTORY = "下载数据"
LEGACY_CHART_DOWNLOAD_DIRECTORY = "原始下载"
DOWNLOAD_METADATA_FILES = {"national_stations.json", "county_stations.json"}
RECAP_OUTPUT_FILES = (
    "briefing_sentence.txt",
    "briefing_full_text.txt",
    "calculation_details.json",
    "city_summary.csv",
    "county_summary.csv",
)


# [BEGINNER-GUIDE] 函数 sha256()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


# [BEGINNER-GUIDE] 函数 is_download_material()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
def is_download_material(path: Path) -> bool:
    return path.is_file() and (
        path.suffix.lower() in {".xls", ".xlsx"}
        or path.name in DOWNLOAD_METADATA_FILES
    )


# [BEGINNER-GUIDE] 函数 legacy_excel_values_equal()
def legacy_excel_values_equal(source: Path, target: Path) -> bool:
    """比较旧版 xls 的表名、范围、单元格类型和值，忽略容器元数据。"""
    if source.suffix.lower() != ".xls" or target.suffix.lower() != ".xls":
        return False
    try:
        import xlrd

        source_book = xlrd.open_workbook(source, on_demand=True)
        target_book = xlrd.open_workbook(target, on_demand=True)
        try:
            if source_book.sheet_names() != target_book.sheet_names():
                return False
            for name in source_book.sheet_names():
                source_sheet = source_book.sheet_by_name(name)
                target_sheet = target_book.sheet_by_name(name)
                if (source_sheet.nrows, source_sheet.ncols) != (
                    target_sheet.nrows,
                    target_sheet.ncols,
                ):
                    return False
                for row in range(source_sheet.nrows):
                    for column in range(source_sheet.ncols):
                        source_cell = source_sheet.cell(row, column)
                        target_cell = target_sheet.cell(row, column)
                        if (
                            source_cell.ctype != target_cell.ctype
                            or source_cell.value != target_cell.value
                        ):
                            return False
            return True
        finally:
            source_book.release_resources()
            target_book.release_resources()
    except Exception:
        return False


# [BEGINNER-GUIDE] 类 ArchiveOrganizer
@dataclass
class ArchiveOrganizer:
    project: Path
    apply: bool = False
    actions: list[str] = field(default_factory=list)
    conflicts: list[str] = field(default_factory=list)
    stats: dict[str, int] = field(default_factory=lambda: {
        "chart_directories_renamed": 0,
        "recap_downloads_moved": 0,
        "brief_downloads_copied": 0,
        "brief_outputs_copied_or_moved": 0,
        "duplicates_removed": 0,
        "brief_manifests_updated": 0,
    })

    # [BEGINNER-GUIDE] 函数 record()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def record(self, action: str) -> None:
        self.actions.append(action)

    # [BEGINNER-GUIDE] 函数 conflict()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def conflict(self, source: Path, target: Path) -> None:
        self.conflicts.append(f"内容冲突：{source} -> {target}")

    # [BEGINNER-GUIDE] 函数 ensure_directory()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法；path：当前函数要读取、检查或写入的文件/目录位置。
    def ensure_directory(self, path: Path) -> None:
        if self.apply:
            path.mkdir(parents=True, exist_ok=True)

    # [BEGINNER-GUIDE] 函数 files_equal()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def files_equal(self, source: Path, target: Path) -> bool:
        if (
            source.stat().st_size == target.stat().st_size
            and sha256(source) == sha256(target)
        ):
            return True
        return legacy_excel_values_equal(source, target)

    # [BEGINNER-GUIDE] 函数 remove_identical_duplicate()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def remove_identical_duplicate(self, source: Path, target: Path) -> bool:
        if not self.files_equal(source, target):
            self.conflict(source, target)
            return False
        self.record(f"删除同内容重复件：{source}（保留 {target}）")
        if self.apply:
            source.unlink()
        self.stats["duplicates_removed"] += 1
        return True

    # [BEGINNER-GUIDE] 函数 move_file()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def move_file(self, source: Path, target: Path, *, stat_key: str) -> bool:
        if target.exists():
            return self.remove_identical_duplicate(source, target)
        self.record(f"移动：{source} -> {target}")
        if self.apply:
            target.parent.mkdir(parents=True, exist_ok=True)
            source.replace(target)
        self.stats[stat_key] += 1
        return True

    # [BEGINNER-GUIDE] 函数 copy_file()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def copy_file(self, source: Path, target: Path, *, stat_key: str) -> bool:
        if target.exists():
            if not self.files_equal(source, target):
                self.conflict(source, target)
                return False
            return True
        self.record(f"复制：{source} -> {target}")
        if self.apply:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)
        self.stats[stat_key] += 1
        return True

    # [BEGINNER-GUIDE] 函数 chart_run_directories()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def chart_run_directories(self) -> list[Path]:
        root = self.project / "每日图表归档"
        if not root.is_dir():
            return []
        runs: list[Path] = []
        for day_dir in sorted(path for path in root.iterdir() if path.is_dir()):
            runs.extend(sorted(path for path in day_dir.iterdir() if path.is_dir()))
        return runs

    # [BEGINNER-GUIDE] 函数 organize_daily_charts()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def organize_daily_charts(self) -> None:
        for run_dir in self.chart_run_directories():
            legacy = run_dir / LEGACY_CHART_DOWNLOAD_DIRECTORY
            destination = run_dir / DOWNLOAD_DIRECTORY
            if not legacy.is_dir():
                continue
            if not destination.exists():
                self.record(f"重命名目录：{legacy} -> {destination}")
                if self.apply:
                    legacy.rename(destination)
                self.stats["chart_directories_renamed"] += 1
                continue
            for source in sorted(path for path in legacy.rglob("*") if path.is_file()):
                relative = source.relative_to(legacy)
                self.move_file(
                    source,
                    destination / relative,
                    stat_key="recap_downloads_moved",
                )
            if self.apply and legacy.is_dir() and not any(legacy.rglob("*")):
                legacy.rmdir()

    # [BEGINNER-GUIDE] 函数 recap_directories()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def recap_directories(self) -> list[Path]:
        root = self.project / "briefing_outputs"
        if not root.is_dir():
            return []
        return sorted(path for path in root.iterdir() if path.is_dir())

    # [BEGINNER-GUIDE] 函数 organize_recap_outputs()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def organize_recap_outputs(self) -> None:
        for recap_dir in self.recap_directories():
            downloads = [path for path in recap_dir.iterdir() if is_download_material(path)]
            if not downloads:
                continue
            destination = recap_dir / DOWNLOAD_DIRECTORY
            self.ensure_directory(destination)
            for source in sorted(downloads):
                self.move_file(
                    source,
                    destination / source.name,
                    stat_key="recap_downloads_moved",
                )

    # [BEGINNER-GUIDE] 函数 recap_download_sources()
    def recap_download_sources(self, recap_dir: Path) -> list[Path]:
        found: dict[str, Path] = {}
        for source_dir in (recap_dir / DOWNLOAD_DIRECTORY, recap_dir):
            if not source_dir.is_dir():
                continue
            for path in sorted(source_dir.iterdir()):
                if not is_download_material(path):
                    continue
                previous = found.get(path.name)
                if previous is not None and not self.files_equal(previous, path):
                    self.conflict(path, previous)
                    continue
                found[path.name] = previous or path
        return [found[name] for name in sorted(found)]

    # [BEGINNER-GUIDE] 函数 copy_recap_output()
    def copy_recap_output(self, recap_dir: Path, brief_dir: Path, name: str) -> None:
        source = recap_dir / name
        misplaced = brief_dir / DOWNLOAD_DIRECTORY / name
        target = brief_dir / name

        if source.is_file() and misplaced.is_file() and not self.files_equal(source, misplaced):
            self.conflict(misplaced, source)
            return
        if source.is_file() and target.is_file() and not self.files_equal(source, target):
            self.conflict(source, target)
            return

        if target.is_file():
            if misplaced.is_file():
                self.remove_identical_duplicate(misplaced, target)
            return
        if misplaced.is_file():
            self.move_file(
                misplaced,
                target,
                stat_key="brief_outputs_copied_or_moved",
            )
            return
        if source.is_file():
            self.copy_file(
                source,
                target,
                stat_key="brief_outputs_copied_or_moved",
            )

    # [BEGINNER-GUIDE] 函数 write_brief_manifest()
    def write_brief_manifest(
        self,
        brief_dir: Path,
        publication: date,
        recap_dir: Path,
        download_names: list[str],
    ) -> None:
        output_names = [
            name for name in RECAP_OUTPUT_FILES
            if (brief_dir / name).is_file()
            or (recap_dir / name).is_file()
            or (brief_dir / DOWNLOAD_DIRECTORY / name).is_file()
        ]
        payload = {
            "publication_date": publication.isoformat(),
            "recap_date": (publication - timedelta(days=1)).isoformat(),
            "source_directory": str(recap_dir),
            "download_directory": DOWNLOAD_DIRECTORY,
            "files": sorted(download_names),
            "output_files": output_names,
        }
        target = brief_dir / "下载数据清单.json"
        serialized = json.dumps(payload, ensure_ascii=False, indent=2) + "\n"
        if target.is_file() and target.read_text(encoding="utf-8") == serialized:
            return
        self.record(f"更新清单：{target}")
        if self.apply:
            target.write_text(serialized, encoding="utf-8")
        self.stats["brief_manifests_updated"] += 1

    # [BEGINNER-GUIDE] 函数 organize_daily_briefs()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def organize_daily_briefs(self) -> None:
        root = self.project / "每日简报归档"
        recap_root = self.project / "briefing_outputs"
        if not root.is_dir() or not recap_root.is_dir():
            return
        for brief_dir in sorted(path for path in root.iterdir() if path.is_dir()):
            try:
                publication = date.fromisoformat(brief_dir.name)
            except ValueError:
                continue
            recap_dir = recap_root / (publication - timedelta(days=1)).isoformat()
            if not recap_dir.is_dir():
                continue
            sources = self.recap_download_sources(recap_dir)
            if sources:
                destination = brief_dir / DOWNLOAD_DIRECTORY
                self.ensure_directory(destination)
                for source in sources:
                    self.copy_file(
                        source,
                        destination / source.name,
                        stat_key="brief_downloads_copied",
                    )
            for name in RECAP_OUTPUT_FILES:
                self.copy_recap_output(recap_dir, brief_dir, name)
            self.write_brief_manifest(
                brief_dir,
                publication,
                recap_dir,
                [path.name for path in sources],
            )

    # [BEGINNER-GUIDE] 函数 run()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def run(self) -> None:
        self.organize_daily_charts()
        self.organize_recap_outputs()
        self.organize_daily_briefs()

    # [BEGINNER-GUIDE] 函数 report()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def report(self) -> dict[str, object]:
        return {
            "mode": "apply" if self.apply else "dry-run",
            "project": str(self.project),
            "generated_at": datetime.now().astimezone().isoformat(),
            "stats": self.stats,
            "conflict_count": len(self.conflicts),
            "conflicts": self.conflicts,
            "action_count": len(self.actions),
            "actions": self.actions,
        }


# [BEGINNER-GUIDE] 函数 parse_args()
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="整理历史每日图表和简报归档。")
    parser.add_argument("--apply", action="store_true", help="实际执行；默认只预演。")
    parser.add_argument("--project", type=Path, default=PROJECT, help="项目目录。")
    return parser.parse_args()


# [BEGINNER-GUIDE] 函数 write_report()
# 关键输入：payload：已经整理好的出图业务数据。
def write_report(project: Path, payload: dict[str, object]) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_dir = project / "开发测试归档" / f"历史每日归档整理_{stamp}"
    report_dir.mkdir(parents=True, exist_ok=False)
    target = report_dir / "整理报告.json"
    target.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    lines = [
        f"模式：{payload['mode']}",
        f"冲突：{payload['conflict_count']}",
        f"操作：{payload['action_count']}",
        "",
        "统计：",
        *[f"{key}：{value}" for key, value in payload["stats"].items()],
    ]
    (report_dir / "整理结果.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    return report_dir


# [BEGINNER-GUIDE] 函数 main()
def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = parse_args()
    project = args.project.expanduser().resolve()
    if args.apply:
        preflight = ArchiveOrganizer(project=project, apply=False)
        preflight.run()
        if preflight.conflicts:
            payload = preflight.report()
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            print("\n预检发现内容冲突，正式整理尚未开始。", file=sys.stderr)
            return 2
    organizer = ArchiveOrganizer(project=project, apply=args.apply)
    organizer.run()
    payload = organizer.report()
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    if organizer.conflicts:
        print("\n发现内容冲突，未执行覆盖。", file=sys.stderr)
        return 2
    if args.apply:
        report_dir = write_report(project, payload)
        print(f"\n整理报告：{report_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
