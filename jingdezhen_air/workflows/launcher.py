"""控制台总入口：重新导出 briefing_launcher 的主函数与公开菜单入口。"""

from briefing_launcher import (
    advanced_menu,
    air_briefing_menu,
    air_briefing_more_menu,
    daily_full_suite,
    download_center,
    login_center,
    main,
    main_menu,
    noise_briefing,
    weekly_full_suite,
)

__all__ = [
    "main",
    "main_menu",
    "air_briefing_menu",
    "air_briefing_more_menu",
    "advanced_menu",
    "login_center",
    "download_center",
    "noise_briefing",
    "daily_full_suite",
    "weekly_full_suite",
]

if __name__ == "__main__":
    raise SystemExit(main())
