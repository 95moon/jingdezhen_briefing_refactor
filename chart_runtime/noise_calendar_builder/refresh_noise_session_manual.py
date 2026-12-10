from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
NOISE = ROOT / "noise_briefing"
sys.path.insert(0, str(NOISE))

from noise_menu import AUDIT_CREDENTIAL_FILE, load_credentials  # noqa: E402


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 内部流程：主要使用 load_credentials()、copy()、call()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：call() 的结果、计算结果。
def main() -> int:
    credentials = load_credentials(AUDIT_CREDENTIAL_FILE, "省噪声监测平台")
    if credentials is None:
        print("本机没有可用的加密账号密码，请从噪声菜单功能4登录。")
        return 3

    username, password = credentials
    environment = os.environ.copy()
    environment["NOISE_PORTAL_USERNAME"] = username
    environment["NOISE_PORTAL_PASSWORD"] = password
    environment["PYTHONUTF8"] = "1"
    environment["PYTHONUNBUFFERED"] = "1"
    arguments = [
        sys.executable,
        "-X",
        "utf8",
        str(NOISE / "noise_login.py"),
        "--force-login",
        "--captcha-mode",
        "manual",
    ]
    return subprocess.call(arguments, env=environment)


if __name__ == "__main__":
    raise SystemExit(main())
