# 导读：从历期 Word 简报提取并构建管控建议匹配库，供预测模块按相似天气与污染条件检索参考。
"""从历期 Word 简报生成可审计的管控建议匹配库。

一份历史简报可以包含天气描述和多条管控建议。parse_brief() 处理单份文档，build_library() 汇总历期结果，供生成新建议时查找相似案例。

历史文档只在建库时读取。每日运行按当天气象、扩散条件、预测浓度、首要污染物
和季节匹配相似记录，再由 ``forecast_system.py`` 调用受约束的大语言模型改写；
模型不可用时自动退回本地措施模板，不会直接复制历史段落。
"""

from __future__ import annotations

# 标准库
import argparse
import json
import re
from collections import Counter
from datetime import date
from pathlib import Path

# 第三方库
from docx import Document

# 项目内部模块
from jingdezhen_air.config.paths import PROJECT_ROOT


PROJECT_DIR = PROJECT_ROOT
DEFAULT_OUTPUT = PROJECT_DIR / "forecast_data" / "advice_library.json"


# ── 从 Word 段落定位简报章节 ──
def _read_docx_paragraphs(path: Path) -> list[str]:
    """按顺序读取 Word 段落并去掉首尾空白。"""
    return [paragraph.text.strip() for paragraph in Document(path).paragraphs]


def _find_paragraph_by_prefix(brief_paragraphs: list[str], prefix: str) -> int | None:
    """定位首个指定前缀的段落，无匹配时返回 None。"""
    for index, line in enumerate(brief_paragraphs):
        if line.startswith(prefix):
            return index
    return None


def _slice_until(lines: list[str], start: int | None, stop_prefixes: tuple[str, ...]) -> list[str]:
    """从起点截取到下一节标题，缺起点时返回空列表。"""
    if start is None:
        return []
    values: list[str] = []
    for line in lines[start + 1 :]:
        if any(line.startswith(prefix) for prefix in stop_prefixes):
            break
        if line:
            values.append(line)
    return values


# ── 分别提取天气污染情景和管控措施标签 ──
def _extract_scenario_tags(text: str) -> list[str]:
    """按关键词标记气象与污染情景。"""
    rules = {
        "rain": ("雨", "降水", "雨洗", "湿沉降"),
        "hot": ("高温", "晴热", "气温回升"),
        "stagnant": ("静稳", "逆温", "扩散条件较差", "扩散条件一般"),
        "windy": ("大风", "风力加大", "风速较大", "偏北风"),
        "transport": ("传输", "污染团", "沙尘", "上风向"),
        "ozone": ("臭氧", "O3", "VOCs", "挥发性有机物"),
        "pm25": ("PM2.5", "细颗粒物"),
        "good_air": ("空气质量优", "空气质量优良", "整体处于优良"),
    }
    return [name for name, words in rules.items() if any(word in text for word in words)]


def _extract_control_action_tags(text: str) -> list[str]:
    """按关键词归类管控措施。"""
    rules = {
        "industrial": ("工业企业", "涉气企业", "陶瓷", "化工", "花纸", "焦化"),
        "vocs": ("VOCs", "挥发性有机物", "活性炭", "涉挥发性"),
        "dust": ("扬尘", "施工工地", "渣土", "物料覆盖"),
        "road_cleaning": ("道路保洁", "清扫", "冲洗", "洒水"),
        "catering": ("餐饮油烟", "露天烧烤", "油烟净化"),
        "mobile": ("移动源", "柴油车", "交通高峰", "车辆"),
        "burning": ("露天焚烧", "秸秆焚烧", "烟花爆竹"),
        "monitoring": ("数据", "监测", "巡查", "督导"),
        "transport_response": ("区域传输", "污染传输", "沙尘传输", "上风向"),
    }
    return [name for name, words in rules.items() if any(word in text for word in words)]


# ── 单篇解析、汇总建库与入口 ──
def parse_brief(path: Path) -> dict | None:
    """从简报提取日期、段落及标签，无法识别时跳过。"""

    match = re.search(r"（(?P<year>\d{4})-(?P<issue>\d+)）(?P<date>\d{4}\.\d{1,2}\.\d{1,2})", path.name)
    if not match:
        return None
    year, month, day = (int(part) for part in match.group("date").split("."))
    publication = date(year, month, day)
    brief_paragraphs = _read_docx_paragraphs(path)
    issue_line = next((line for line in brief_paragraphs if "年第" in line and "期" in line), "")
    total_match = re.search(r"总(?:第)?\s*(\d+)期", issue_line)
    forecast_start = _find_paragraph_by_prefix(brief_paragraphs, "空气质量预报")
    forecast = _slice_until(brief_paragraphs, forecast_start, ("未来三天", "气象形势预报"))
    weather_start = _find_paragraph_by_prefix(brief_paragraphs, "气象形势预报")
    weather = _slice_until(brief_paragraphs, weather_start, ("备注", "大气管控建议"))
    advice_start = _find_paragraph_by_prefix(brief_paragraphs, "大气管控建议")
    advice = _slice_until(brief_paragraphs, advice_start, ("会商及编写人员",))
    recap_start = _find_paragraph_by_prefix(brief_paragraphs, "空气质量回顾")
    recap = _slice_until(brief_paragraphs, recap_start, ("备注", "空气质量预报"))
    combined = "\n".join(forecast + weather + advice)
    return {
        "source_file": path.name,
        "publication_date": publication.isoformat(),
        "annual_issue": int(match.group("issue")),
        "total_issue": int(total_match.group(1)) if total_match else None,
        "recap": recap[0] if recap else "",
        "forecast": forecast,
        "meteorological_outlook": weather,
        "advice": advice,
        "tags": _extract_scenario_tags(combined),
        "actions": _extract_control_action_tags("\n".join(advice)),
    }


def build_library(source: Path, output: Path = DEFAULT_OUTPUT) -> dict:
    """扫描历史简报，写出建议库并返回汇总。"""

    parsed = []
    failures = []
    for path in sorted(source.rglob("*.docx")):
        # Word打开文档时生成的~$锁定文件不是有效DOCX，不属于历史样本。
        if path.name.startswith("~$"):
            continue
        try:
            record = parse_brief(path)
            if record:
                # 保留相对路径，避免月份子目录中出现同名文件时无法追溯。
                record["source_file"] = str(path.relative_to(source))
                parsed.append(record)
        except Exception as error:
            failures.append({
                "source_file": str(path.relative_to(source)),
                "error": f"{type(error).__name__}: {error}",
            })
    if not parsed:
        raise RuntimeError(f"没有在 {source} 找到可解析的逐日简报。")
    # 同一天若同时存在“副本”和正式文件，优先保留正式文件。
    by_day: dict[str, dict] = {}
    for record in sorted(parsed, key=lambda row: ("副本" in row["source_file"], row["source_file"])):
        by_day.setdefault(record["publication_date"], record)
    sorted_advice_records = sorted(by_day.values(), key=lambda row: row["publication_date"])

    offsets = [
        row["total_issue"] - row["annual_issue"]
        for row in sorted_advice_records
        if row["total_issue"] is not None
    ]
    common_offset = Counter(offsets).most_common(1)[0][0] if offsets else 58
    payload = {
        "schema_version": 1,
        "source": source.name,
        "source_document_count": len(parsed),
        "record_count": len(sorted_advice_records),
        "parse_failures": failures,
        "first_publication": sorted_advice_records[0]["publication_date"],
        "last_publication": sorted_advice_records[-1]["publication_date"],
        "issue_policy": {
            "annual": "2026年逐日连续编号，与当年日序一致",
            "total_offset": common_offset,
        },
        "rewrite_policy": "运行时按当天气象和污染情景检索相似记录，历史建议片段交由受约束模型改写；失败时退回本地规则。",
        "records": sorted_advice_records,
    }
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload


def main() -> int:
    """解析输入输出位置并启动建库。"""
    parser = argparse.ArgumentParser(description="从历期 Word 简报建立管控建议匹配库")
    parser.add_argument("source", type=Path, help="已安全解压的历期简报目录")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    payload = build_library(args.source.resolve(), args.output.resolve())
    print(
        f"历史建议库完成：{payload['record_count']} 份，"
        f"{payload['first_publication']} 至 {payload['last_publication']}，"
        f"总期号偏移 {payload['issue_policy']['total_offset']}。"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
