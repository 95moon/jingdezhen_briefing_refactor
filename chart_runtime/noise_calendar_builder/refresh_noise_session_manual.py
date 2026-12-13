# 导读：噪声平台手工刷新会话的轻量入口，通过子进程透传退出码协助更新登录态。
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
NOISE = ROOT / "noise_briefing"
sys.path.insert(0, str(NOISE))

from noise_menu import AUDIT_CREDENTIAL_FILE, load_credentials  # noqa: E402


# ── 单一交互入口。提示人工操作完成后何时保存会话 ──
def main() -> int:
    credentials = load_credentials(AUDIT_CREDENTIAL_FILE, "省噪声监测平台")
    if credentials is None:
        print("本机没有可用的加密账号密码，请从噪声菜单功能4登录。")
        return 3

    username, password = credentials
    login_process_env = os.environ.copy()
    login_process_env["NOISE_PORTAL_USERNAME"] = username
    login_process_env["NOISE_PORTAL_PASSWORD"] = password
    login_process_env["PYTHONUTF8"] = "1"
    login_process_env["PYTHONUNBUFFERED"] = "1"
    arguments = [
        sys.executable,
        "-X",
        "utf8",
        str(NOISE / "noise_login.py"),
        "--force-login",
        "--captcha-mode",
        "manual",
    ]
    return subprocess.call(arguments, env=login_process_env)


if __name__ == "__main__":
    raise SystemExit(main())
