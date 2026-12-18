"""空气质量文字短报业务入口：重新导出 generate_briefing 的入口函数。"""

from generate_briefing import main, parse_args, run

__all__ = ["main", "run", "parse_args"]

if __name__ == "__main__":
    raise SystemExit(main())
