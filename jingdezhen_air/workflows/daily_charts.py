"""每日五图业务入口：重新导出 generate_daily_charts 的入口函数与材料类。"""

from generate_daily_charts import DailyMaterials, main, parse_args, run

__all__ = ["main", "run", "parse_args", "DailyMaterials"]

if __name__ == "__main__":
    raise SystemExit(main())
