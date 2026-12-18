"""每周七图业务入口：重新导出 generate_weekly_charts 的入口函数、材料类与异常。"""

from generate_weekly_charts import WeeklyChartError, WeeklyMaterials, main, parse_args

__all__ = ["main", "parse_args", "WeeklyMaterials", "WeeklyChartError"]

if __name__ == "__main__":
    raise SystemExit(main())
