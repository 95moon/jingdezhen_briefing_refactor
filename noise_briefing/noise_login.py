"""Noise platform login with a saved session and dual-mode CAPTCHA OCR.

Passwords are passed only through process environment variables by the PowerShell
launcher. They are never written to this Python file or printed to the terminal.
"""

from __future__ import annotations

import argparse
import ctypes
import os
import re
import sys
from pathlib import Path

from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


PROJECT = Path(__file__).resolve().parent
PROJECT_ROOT = PROJECT.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from platform_access_lock import (  # noqa: E402
    PROVINCIAL_NOISE_PLATFORM,
    platform_locked,
)

LOGIN_URL = "http://111.75.227.199:8185/#/user/login"
HOME_URL = "http://111.75.227.199:8185/#/noise/home/HomeTianMap"
STATE_FILE = PROJECT / "private" / "noise_storage_state.json"
ACCOUNT_PLACEHOLDER = "\u8bf7\u8f93\u5165\u8d26\u53f7"
PASSWORD_PLACEHOLDER = "\u8bf7\u8f93\u5165\u5bc6\u7801"
CAPTCHA_PLACEHOLDER = "\u8f93\u5165\u9a8c\u8bc1\u7801"
PLATFORM_NAME = "\u6c5f\u897f\u7701\u58f0\u73af\u5883\u8d28\u91cf\u76d1\u6d4b\u7ba1\u7406\u5e73\u53f0"


# [BEGINNER-GUIDE] 类 LoginError
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class LoginError(RuntimeError):
    pass


# [BEGINNER-GUIDE] 函数 parse_args()
# 用途：登记并解析当前脚本支持的命令行选项。
# 内部流程：主要使用 ArgumentParser()、add_argument()、parse_args()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：parse_args() 的结果。
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Noise platform login")
    parser.add_argument("--verify", action="store_true")
    parser.add_argument("--force-login", action="store_true")
    parser.add_argument("--captcha-mode", choices=("auto", "manual"), default="auto")
    return parser.parse_args()


# [BEGINNER-GUIDE] 函数 is_logged_in()
# 内部流程：主要使用 lower()、count()、get_by_text()、get_by_placeholder()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def is_logged_in(page) -> bool:
    current_url = page.url.lower()
    if "/user/login" in current_url:
        return False
    # The portal currently lands on the platform-selection screen after a
    # successful login.  This is an authenticated page even though the user
    # has not entered the noise subsystem yet.
    if "/platform/platformselection" in current_url:
        return True
    if "/noise/home/" in current_url:
        return True
    try:
        if page.get_by_text(PLATFORM_NAME, exact=False).count() >= 1:
            return True
        if page.get_by_text("退出", exact=True).count() >= 1:
            return True
        return page.get_by_placeholder(ACCOUNT_PLACEHOLDER).count() == 0
    except Exception:
        return False


# [BEGINNER-GUIDE] 函数 verify_state()
# 内部流程：主要使用 new_context()、is_file()、new_page()、goto()、wait_for_timeout()、is_logged_in()、close()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果、is_logged_in() 的结果。
def verify_state(browser) -> bool:
    if not STATE_FILE.is_file():
        return False
    context = browser.new_context(storage_state=str(STATE_FILE), locale="zh-CN")
    try:
        page = context.new_page()
        page.goto(HOME_URL, wait_until="domcontentloaded", timeout=45_000)
        # 单页应用会先停留在首页路由，再异步跳回登录页。等待跳转稳定，
        # 避免把已经失效的 Cookie 误判为有效会话。
        page.wait_for_timeout(3_000)
        return is_logged_in(page)
    except Exception:
        return False
    finally:
        context.close()


# [BEGINNER-GUIDE] 函数 read_credentials()
# 内部流程：主要使用 pop()、LoginError()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def read_credentials() -> tuple[str, str]:
    username = os.environ.pop("NOISE_PORTAL_USERNAME", "")
    password = os.environ.pop("NOISE_PORTAL_PASSWORD", "")
    if not username or not password:
        raise LoginError("没有收到账号密码，请从 START_BRIEFING.bat 的主菜单功能2启动。")
    return username, password


# [BEGINNER-GUIDE] 函数 focus_console()
# 用途：人工输入前把黑色终端窗口带回前台，避免用户看不到提示。
# 内部流程：主要使用 GetConsoleWindow()、ShowWindow()、SetForegroundWindow()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def focus_console() -> None:
    """人工输入前把黑色终端窗口带回前台，避免用户看不到提示。"""
    try:
        window = ctypes.windll.kernel32.GetConsoleWindow()
        if window:
            ctypes.windll.user32.ShowWindow(window, 9)
            ctypes.windll.user32.SetForegroundWindow(window)
    except Exception:
        pass


# [BEGINNER-GUIDE] 函数 manual_captcha()
# 内部流程：主要使用 focus_console()、strip()、lower()、LoginError()、refresh_captcha()、input()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 answer。
def manual_captcha(page) -> str:
    focus_console()
    print("\a", end="", flush=True)
    print()
    print("=" * 58)
    print("需要人工输入省噪声平台验证码")
    print("请查看已经打开的浏览器登录页，再回到本窗口输入。")
    print("如果网页显示算式，请输入计算结果；也可能是4位字母或数字。")
    print("输入 q：取消登录；输入 r：刷新验证码。")
    print("=" * 58)
    while True:
        print("现在请输入网页中显示的验证码［q取消／r刷新］，然后按回车：", flush=True)
        answer = input().strip()
        if answer.lower() == "q":
            raise LoginError("已取消登录。")
        if answer.lower() == "r":
            refresh_captcha(page)
            print("验证码已刷新，请查看网页中的新验证码。")
            continue
        if answer:
            return answer
        print("验证码不能为空。", file=sys.stderr)


# [BEGINNER-GUIDE] 函数 find_captcha_image()
# 用途：Return the image nearest the CAPTCHA input, with safe fallbacks.。
# 内部流程：主要使用 get_by_placeholder()、locator()、count()、is_visible()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def find_captcha_image(page):
    """Return the image nearest the CAPTCHA input, with safe fallbacks."""
    captcha_input = page.get_by_placeholder(CAPTCHA_PLACEHOLDER)
    candidates = [
        captcha_input.locator("xpath=following::img[1]"),
        captcha_input.locator("xpath=preceding::img[1]"),
        page.locator("img[src*='captcha' i]"),
        page.locator("img[src*='verify' i]"),
        page.locator("img").last,
    ]
    for candidate in candidates:
        try:
            if candidate.count() and candidate.first.is_visible():
                return candidate.first
        except Exception:
            continue
    return None


# [BEGINNER-GUIDE] 函数 parse_captcha_text()
# 用途：Parse OCR text as an arithmetic expression or four-character code.。
# 内部流程：主要使用 replace()、fullmatch()、join()、groups()、findall()、divmod()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def parse_captcha_text(raw: str) -> tuple[str | None, str]:
    """Parse OCR text as an arithmetic expression or four-character code."""
    normalized = (
        raw.replace("\u00d7", "*")
        .replace("乘", "*")
        .replace("除以", "/")
        .replace("除", "/")
        .replace("÷", "/")
        .replace("／", "/")
        .replace("∕", "/")
        .replace("＋", "+")
        .replace("﹢", "+")
        .replace("加", "+")
        .replace("－", "-")
        .replace("−", "-")
        .replace("—", "-")
        .replace("减", "-")
        .replace("x", "*")
        .replace("X", "*")
        .replace("=", "")
        .replace("＝", "")
        .replace("?", "")
        .replace("？", "")
        .replace(" ", "")
    )
    # Arithmetic mode must match the whole OCR result.  A mixed-code CAPTCHA
    # such as "2x1A" must never be mistaken for the expression "2x1".
    match = re.fullmatch(r"(\d{1,3})([+\-*/])(\d{1,3})", normalized)
    if match:
        left, operator, right = match.groups()
        a, b = int(left), int(right)
        if operator == "+":
            return str(a + b), f"算式识别结果：{raw!r}"
        if operator == "-":
            return str(a - b), f"算式识别结果：{raw!r}"
        if operator == "*":
            return str(a * b), f"算式识别结果：{raw!r}"
        if operator == "/":
            if b == 0:
                return None, f"除法算式的除数为0：{raw!r}"
            quotient, remainder = divmod(a, b)
            if remainder:
                return None, f"除法算式结果不是整数：{raw!r}"
            return str(quotient), f"算式识别结果：{raw!r}"

    code = "".join(re.findall(r"[A-Za-z0-9]", raw))
    if len(code) == 4:
        return code, f"四位验证码识别结果：{raw!r}"
    return None, f"识别结果不可靠：{raw!r}"


# [BEGINNER-GUIDE] 函数 recognize_captcha()
# 用途：Recognize either an arithmetic expression or a four-character code.。
# 内部流程：主要使用 parse_captcha_text()、find_captcha_image()、classification()、screenshot()、DdddOcr()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：parse_captcha_text() 的结果、多个值组成的元组。
def recognize_captcha(page) -> tuple[str | None, str]:
    """Recognize either an arithmetic expression or a four-character code.

    The provincial platform may switch between two CAPTCHA styles:
    ``6+9=?`` and a four-character alphanumeric code. Arithmetic expressions
    are evaluated; four-character codes are submitted as recognized.
    """
    try:
        import ddddocr

        image = find_captcha_image(page)
        if image is None:
            return None, "未找到验证码图片"
        raw = ddddocr.DdddOcr(show_ad=False).classification(
            image.screenshot(type="png")
        )
    except Exception:
        return None, "OCR识别失败"
    return parse_captcha_text(raw)


# [BEGINNER-GUIDE] 函数 refresh_captcha()
# 内部流程：主要使用 find_captcha_image()、wait_for_timeout()、click()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def refresh_captcha(page) -> None:
    try:
        image = find_captcha_image(page)
        if image is not None:
            image.click(timeout=3_000)
        page.wait_for_timeout(1_200)
    except Exception:
        page.wait_for_timeout(1_200)


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 内部流程：主要使用 platform_locked()、parse_args()、sync_playwright()、launch()、read_credentials()、new_context()、new_page()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
@platform_locked(PROVINCIAL_NOISE_PLATFORM)
def main() -> int:
    options = parse_args()
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=False)
        try:
            if not options.force_login and verify_state(browser):
                print("已保存的噪声平台登录会话仍然有效。")
                return 0
            if options.verify:
                print(
                    "没有有效的登录会话，请从主菜单功能2进入噪声菜单，再选择功能4重新登录。",
                    file=sys.stderr,
                )
                return 3

            username, password = read_credentials()
            context = browser.new_context(locale="zh-CN", timezone_id="Asia/Shanghai")
            page = context.new_page()
            page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=45_000)
            page.get_by_placeholder(ACCOUNT_PLACEHOLDER).fill(username)
            page.get_by_placeholder(PASSWORD_PLACEHOLDER).fill(password)
            print("登录网页已打开，账号密码已填写，正在识别验证码……", flush=True)

            automatic_attempt_available = options.captcha_mode == "auto"
            for attempt in range(1, 5):
                answer = None
                if automatic_attempt_available:
                    answer, detail = recognize_captcha(page)
                    if answer is not None:
                        print(
                            f"验证码已自动识别（{detail}），"
                            f"正在进行第 {attempt}/4 次登录。"
                        )
                if answer is None:
                    print("验证码未能可靠识别，请人工输入。")
                    answer = manual_captcha(page)

                page.get_by_placeholder(CAPTCHA_PLACEHOLDER).fill(answer)
                page.get_by_role("button", name=re.compile(r"\u767b\s*\u5f55")).click()
                # The SPA may take several seconds to replace the login route
                # with platformSelection.  Wait for either authenticated route
                # instead of sampling the URL once after a fixed short delay.
                try:
                    page.wait_for_url(
                        re.compile(r"/(?:platform/platformSelection|noise/home/)", re.I),
                        timeout=8_000,
                    )
                except PlaywrightTimeoutError:
                    page.wait_for_timeout(500)
                if is_logged_in(page):
                    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
                    context.storage_state(path=str(STATE_FILE))
                    print(f"登录成功，会话已保存：{STATE_FILE}")
                    page.wait_for_timeout(5_000)
                    return 0
                if attempt < 4:
                    # After one rejected automatic submission, stop guessing.
                    # All subsequent attempts are entered by the user.
                    automatic_attempt_available = False
                    print(
                        "登录未通过，正在刷新验证码；随后会立即提示人工输入。",
                        file=sys.stderr,
                        flush=True,
                    )
                    refresh_captcha(page)
                    page.get_by_placeholder(CAPTCHA_PLACEHOLDER).fill("")

            print("连续4次登录未通过。", file=sys.stderr)
            return 3
        except (LoginError, PlaywrightTimeoutError) as error:
            print(f"登录失败：{error}", file=sys.stderr)
            return 3
        finally:
            browser.close()


if __name__ == "__main__":
    raise SystemExit(main())
