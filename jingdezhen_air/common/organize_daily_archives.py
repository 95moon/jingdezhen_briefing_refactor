# 导读：历史每日归档整理工具，默认只预演冲突并按 SHA-256 识别字节重复件，传入 --apply 才移动或删重。
"""整理历史每日归档：下载材料进子目录，生成成果留在外层。

默认只预演；传入 ``--apply`` 才会修改文件。所有同名文件均先比较
SHA-256。即使两份报表的单元格值相同，文件内容不同仍视为冲突，
以保护报表样式、公式及其他留证。

功能区目录（1/3 到 3/3 对应下方同名分段注释）：
- 1/3 文件识别与内容指纹：sha256()、is_download_material()
- 2/3 归档整理类 ArchiveOrganizer：日图、回顾、每日简报三阶段整理及清单登记
- 3/3 参数解析、报告写入与程序入口：parse_args()、write_report()、main()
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

from jingdezhen_air.config.paths import PROJECT_ROOT


PROJECT = PROJECT_ROOT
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


# ── 1/3 文件识别与内容指纹 ──
def sha256(path: Path) -> str:
    """计算文件内容指纹。"""
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def is_download_material(path: Path) -> bool:
    """判断文件是否属于下载原件。"""
    return path.is_file() and (
        path.suffix.lower() in {".xls", ".xlsx"}
        or path.name in DOWNLOAD_METADATA_FILES
    )


# ── 2/3 ArchiveOrganizer 归档整理类（预演与 --apply 共用同一套判定） ──
@dataclass
class ArchiveOrganizer:
    """按项目根目录整理历史归档；apply=False 只登记计划与冲突，apply=True 才改磁盘文件。

    示例：ArchiveOrganizer(project=Path("D:/项目"), apply=False).run() 只记录待整理项与冲突，不移动文件。
    """

    project: Path
    apply: bool = False
    actions: list[str] = field(default_factory=list)
    conflicts: list[str] = field(default_factory=list)
    stats: dict[str, int] = field(default_factory=lambda: {
        "chart_directories_renamed": 0,
        "chart_downloads_moved": 0,
        "recap_downloads_moved": 0,
        "brief_downloads_copied": 0,
        "brief_outputs_copied_or_moved": 0,
        "duplicates_removed": 0,
        "brief_manifests_updated": 0,
    })

    def record(self, action: str) -> None:
        """登记本次整理操作。"""
        self.actions.append(action)

    def record_file_conflict(self, source: Path, target: Path) -> None:
        """记录同名冲突并保留双方路径。"""
        self.conflicts.append(f"内容冲突：{source} -> {target}")

    def ensure_directory(self, path: Path) -> None:
        """根据执行模式决定是否创建目录。"""
        if self.apply:
            path.mkdir(parents=True, exist_ok=True)

    def files_equal(self, source: Path, target: Path) -> bool:
        # 只允许删除逐字节相同的副本，Excel 数值相同仍可能是不同证据。
        """先比较大小再核对内容指纹。"""
        return source.stat().st_size == target.stat().st_size and sha256(source) == sha256(target)

    def remove_identical_duplicate(self, source: Path, target: Path) -> bool:
        """核实内容一致后才允许清理副本。"""
        if not self.files_equal(source, target):
            self.record_file_conflict(source, target)
            return False
        self.record(f"删除同内容重复件：{source}（保留 {target}）")
        if self.apply:
            source.unlink()
        self.stats["duplicates_removed"] += 1
        return True

    def move_file(self, source: Path, target: Path, *, stat_key: str) -> bool:
        """按模式移动文件，目标已存在时先核验重复或冲突。"""
        if target.exists():
            return self.remove_identical_duplicate(source, target)
        self.record(f"移动：{source} -> {target}")
        if self.apply:
            target.parent.mkdir(parents=True, exist_ok=True)
            source.replace(target)
        self.stats[stat_key] += 1
        return True

    def copy_file(self, source: Path, target: Path, *, stat_key: str) -> bool:
        """按模式复制文件，避免覆盖不同内容。"""
        if target.exists():
            if not self.files_equal(source, target):
                self.record_file_conflict(source, target)
                return False
            return True
        self.record(f"复制：{source} -> {target}")
        if self.apply:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)
        self.stats[stat_key] += 1
        return True

    def find_chart_run_directories(self) -> list[Path]:
        """枚举每日图表运行目录。"""
        daily_chart_archive_root = self.project / "每日图表归档"
        if not daily_chart_archive_root.is_dir():
            return []
        runs: list[Path] = []
        for day_dir in sorted(path for path in daily_chart_archive_root.iterdir() if path.is_dir()):
            runs.extend(sorted(path for path in day_dir.iterdir() if path.is_dir()))
        return runs

    def organize_daily_charts(self) -> None:
        """逐项整理日图归档的旧下载材料。"""
        for run_dir in self.find_chart_run_directories():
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
                    stat_key="chart_downloads_moved",
                )
            if self.apply and legacy.is_dir() and not any(legacy.rglob("*")):
                legacy.rmdir()

    def find_recap_directories(self) -> list[Path]:
        """枚举回顾数据目录。"""
        recap_archive_root = self.project / "briefing_outputs"
        if not recap_archive_root.is_dir():
            return []
        return sorted(path for path in recap_archive_root.iterdir() if path.is_dir())

    def organize_recap_outputs(self) -> None:
        """按回顾目录整理原件和输出。"""
        for recap_dir in self.find_recap_directories():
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

    def recap_download_sources(self, recap_dir: Path) -> list[Path]:
        """筛选可供简报复用的下载文件。"""
        found: dict[str, Path] = {}
        for source_dir in (recap_dir / DOWNLOAD_DIRECTORY, recap_dir):
            if not source_dir.is_dir():
                continue
            for path in sorted(source_dir.iterdir()):
                if not is_download_material(path):
                    continue
                previous = found.get(path.name)
                if previous is not None and not self.files_equal(previous, path):
                    self.record_file_conflict(path, previous)
                    continue
                found[path.name] = previous or path
        return [found[name] for name in sorted(found)]

    def copy_recap_output(self, recap_dir: Path, brief_dir: Path, name: str) -> None:
        """根据已存在的文件和错放副本确定回顾输出。"""
        source = recap_dir / name
        misplaced = brief_dir / DOWNLOAD_DIRECTORY / name
        target = brief_dir / name

        if source.is_file() and misplaced.is_file() and not self.files_equal(source, misplaced):
            self.record_file_conflict(misplaced, source)
            return
        if source.is_file() and target.is_file() and not self.files_equal(source, target):
            self.record_file_conflict(source, target)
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

    def write_brief_manifest(
        self,
        brief_dir: Path,
        publication: date,
        recap_dir: Path,
        download_names: list[str],
    ) -> None:
        """按发布日期和统计日期登记材料清单。"""
        output_names = [
            name for name in RECAP_OUTPUT_FILES
            if (brief_dir / name).is_file()
            or (recap_dir / name).is_file()
            or (brief_dir / DOWNLOAD_DIRECTORY / name).is_file()
        ]
        download_manifest = {
            "publication_date": publication.isoformat(),
            "recap_date": (publication - timedelta(days=1)).isoformat(),
            "source_directory": str(recap_dir),
            "download_directory": DOWNLOAD_DIRECTORY,
            "files": sorted(download_names),
            "output_files": output_names,
        }
        manifest_json_path = brief_dir / "下载数据清单.json"
        serialized = json.dumps(download_manifest, ensure_ascii=False, indent=2) + "\n"
        if manifest_json_path.is_file() and manifest_json_path.read_text(encoding="utf-8") == serialized:
            return
        self.record(f"更新清单：{manifest_json_path}")
        if self.apply:
            manifest_json_path.write_text(serialized, encoding="utf-8")
        self.stats["brief_manifests_updated"] += 1

    def organize_daily_briefs(self) -> None:
        """补齐每日简报的回顾资料并维护清单。"""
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

    def run(self) -> None:
        """依次整理日图、回顾及简报归档。"""
        self.organize_daily_charts()
        self.organize_recap_outputs()
        self.organize_daily_briefs()

    def report(self) -> dict[str, object]:
        """汇总操作和冲突供外层保存报告。"""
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


# ── 3/3 参数解析、报告写入与程序入口 ──
def parse_args() -> argparse.Namespace:
    """解析项目位置和实际执行开关。"""
    parser = argparse.ArgumentParser(description="整理历史每日图表和简报归档。")
    parser.add_argument("--apply", action="store_true", help="实际执行；默认只预演。")
    parser.add_argument("--project", type=Path, default=PROJECT, help="项目目录。")
    return parser.parse_args()


def write_report(project: Path, payload: dict[str, object]) -> Path:
    """将本次报告写入带时间标识的文件。"""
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


def main() -> int:
    """按选项预演或执行归档整理并输出报告。"""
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
