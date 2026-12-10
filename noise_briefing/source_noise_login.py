"""登录夜间声源识别平台。

该平台的四位验证码先自动识别；识别失败或登录被拒绝时，立即改为人工输入。
账号密码仅从进程环境变量读取，不写入源码，也不输出到终端。
"""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import re
import sys
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import BrowserContext, Page
from playwright.sync_api import sync_playwright


PROJECT = Path(__file__).resolve().parent
PROJECT_ROOT = PROJECT.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from platform_access_lock import (  # noqa: E402
    SOURCE_NOISE_PLATFORM,
    platform_access,
)

LOGIN_URL = "http://59.63.22.221:8883/login/#/login"
PROBE_DIR = PROJECT / "private" / "source_probe"


# [BEGINNER-GUIDE] 类 SourceLoginError
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class SourceLoginError(RuntimeError):
    pass


# [BEGINNER-GUIDE] 函数 parse_args()
# 用途：登记并解析当前脚本支持的命令行选项。
# 内部流程：主要使用 ArgumentParser()、add_argument()、parse_args()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：parse_args() 的结果。
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="登录夜间声源识别平台")
    parser.add_argument("--probe", action="store_true", help="登录后保存页面诊断文件")
    parser.add_argument("--headed", action="store_true", help="显示浏览器")
    return parser.parse_args()


# [BEGINNER-GUIDE] 函数 read_credentials()
# 内部流程：主要使用 pop()、SourceLoginError()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def read_credentials() -> tuple[str, str]:
    username = os.environ.pop("SOURCE_NOISE_USERNAME", "")
    password = os.environ.pop("SOURCE_NOISE_PASSWORD", "")
    if not username or not password:
        raise SourceLoginError("没有收到声源平台账号密码。")
    return username, password


# [BEGINNER-GUIDE] 函数 captcha_image_state()
# 内部流程：主要使用 locator()、evaluate()、count()、get_by_role()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：evaluate() 的结果、字典数据。
def captcha_image_state(page) -> dict[str, Any]:
    image = page.locator("img.authCodeBox:visible")
    if image.count() != 1:
        image = page.get_by_role("img", name="点击重新加载")
    if image.count() != 1:
        return {"found": False, "src": "", "natural_width": 0, "complete": False}
    return image.evaluate(
        """element => ({
            found: true,
            src: element.getAttribute('src') || element.currentSrc || '',
            natural_width: Number(element.naturalWidth || 0),
            complete: Boolean(element.complete)
        })"""
    )


# [BEGINNER-GUIDE] 函数 ensure_captcha_image_loaded()
# 内部流程：主要使用 SourceLoginError()、evaluate()、captcha_image_state()、wait_for_timeout()、get()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：None。
def ensure_captcha_image_loaded(
    page,
    response_statuses: list[tuple[int, str]],
    *,
    timeout_ms: int = 8_000,
) -> None:
    deadline = page.evaluate("Date.now()") + timeout_ms
    state: dict[str, Any] = {}
    while page.evaluate("Date.now()") < deadline:
        state = captcha_image_state(page)
        if state.get("src") and int(state.get("natural_width", 0)) > 0:
            return
        page.wait_for_timeout(250)

    latest_status = response_statuses[-1][0] if response_statuses else None
    if latest_status == 502:
        raise SourceLoginError(
            "声源平台验证码接口返回 HTTP 502，验证码图片未加载；"
            "这是平台服务异常，请稍后重试。"
        )
    if latest_status is not None:
        raise SourceLoginError(
            f"声源平台验证码接口返回 HTTP {latest_status}，验证码图片未加载；"
            "请稍后重试。"
        )
    if not state.get("found"):
        raise SourceLoginError("声源平台登录页没有验证码图片，请稍后重试。")
    raise SourceLoginError(
        "声源平台验证码图片为空（src为空、naturalWidth=0），请稍后重试。"
    )


# [BEGINNER-GUIDE] 函数 recognize_captcha()
# 内部流程：主要使用 join()、locator()、classification()、findall()、count()、get_by_role()、screenshot()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def recognize_captcha(page) -> tuple[str | None, str]:
    try:
        import ddddocr

        image = page.locator("img.authCodeBox:visible")
        if image.count() != 1:
            image = page.get_by_role("img", name="点击重新加载")
        raw = ddddocr.DdddOcr(show_ad=False).classification(
            image.screenshot(type="png")
        )
    except Exception:
        return None, "OCR读取失败"
    code = "".join(re.findall(r"[A-Za-z0-9]", raw))
    if len(code) == 4:
        return code, f"识别为 {code}"
    return None, f"识别结果不可靠：{raw!r}"


# [BEGINNER-GUIDE] 函数 refresh_captcha()
# 内部流程：主要使用 locator()、count()、wait_for_timeout()、click()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def refresh_captcha(page) -> None:
    image = page.locator("img.authCodeBox:visible")
    if image.count():
        image.click()
    page.wait_for_timeout(1_000)


# [BEGINNER-GUIDE] 函数 focus_console()
# 内部流程：主要使用 GetConsoleWindow()、ShowWindow()、SetForegroundWindow()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def focus_console() -> None:
    try:
        window = ctypes.windll.kernel32.GetConsoleWindow()
        if window:
            ctypes.windll.user32.ShowWindow(window, 9)
            ctypes.windll.user32.SetForegroundWindow(window)
    except Exception:
        pass


# [BEGINNER-GUIDE] 函数 manual_captcha()
# 内部流程：主要使用 focus_console()、strip()、fullmatch()、lower()、SourceLoginError()、refresh_captcha()、input()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 answer。
def manual_captcha(page) -> str:
    focus_console()
    print("\a", end="", flush=True)
    print()
    print("=" * 58)
    print("需要人工输入声源识别平台验证码")
    print("请查看已经打开的浏览器登录页，再回到本窗口输入。")
    print("验证码为4位字母或数字。")
    print("输入 q：取消登录；输入 r：刷新验证码。")
    print("=" * 58)
    while True:
        print("现在请输入网页中的4位验证码［q取消／r刷新］，然后按回车：", flush=True)
        answer = input().strip()
        if answer.lower() == "q":
            raise SourceLoginError("已取消声源平台登录。")
        if answer.lower() == "r":
            refresh_captcha(page)
            print("验证码已刷新，请查看网页中的新验证码。")
            continue
        if re.fullmatch(r"[A-Za-z0-9]{4}", answer):
            return answer
        print("验证码应为四位字母或数字。", file=sys.stderr)


# [BEGINNER-GUIDE] 函数 login()
# 内部流程：主要使用 on()、goto()、fill()、ensure_captcha_image_loaded()、SourceLoginError()、click()、append()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：None。
def login(page, username: str, password: str) -> None:
    captcha_responses: list[tuple[int, str]] = []

    # [BEGINNER-GUIDE] 函数 capture_captcha_response()
    # 内部流程：主要使用 append()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def capture_captcha_response(response) -> None:
        if "/validata/code/" in response.url:
            captcha_responses.append((response.status, response.url))

    page.on("response", capture_captcha_response)
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=45_000)
    page.get_by_placeholder("用户名").fill(username)
    page.get_by_placeholder("密码").fill(password)
    ensure_captcha_image_loaded(page, captcha_responses)

    auto_allowed = True
    for attempt in range(1, 5):
        answer = None
        if auto_allowed:
            for ocr_attempt in range(1, 6):
                answer, detail = recognize_captcha(page)
                if answer:
                    print(f"声源平台验证码已自动识别（{detail}）。")
                    break
                if ocr_attempt < 5:
                    image = page.locator("img.authCodeBox:visible")
                    if image.count():
                        image.click()
                    page.wait_for_timeout(1_000)
        if not answer:
            print(f"声源平台验证码转为人工输入（{detail}）。")
            answer = manual_captcha(page)

        page.get_by_placeholder("验证码").fill(answer)
        page.get_by_role("button", name="登录", exact=True).click()
        try:
            page.wait_for_url(re.compile(r"/noise/"), timeout=12_000)
        except PlaywrightTimeoutError:
            pass
        if "/noise/" in page.url and "/login/" not in page.url:
            page.wait_for_timeout(12_000)
            return

        if attempt < 4:
            if attempt >= 3:
                auto_allowed = False
                message = "登录未通过，刷新后将立即提示人工输入。"
            else:
                message = "验证码未通过，正在刷新并再次自动识别。"
            print(message, file=sys.stderr, flush=True)
            refresh_captcha(page)
            ensure_captcha_image_loaded(page, captcha_responses)
            page.get_by_placeholder("验证码").fill("")

    raise SourceLoginError("连续4次登录未通过。")


# [BEGINNER-GUIDE] 函数 authenticated_source_context()
# 用途：建立一次声源登录，并在同一任务内复用其 Context 和首页。
# 内部流程：主要使用 platform_access()、sync_playwright()、launch()、new_context()、close()、new_page()、login()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
@contextmanager
def authenticated_source_context(
    username: str,
    password: str,
    *,
    headed: bool = False,
    accept_downloads: bool = False,
) -> Iterator[tuple[BrowserContext, Page]]:
    """建立一次声源登录，并在同一任务内复用其 Context 和首页。

    该平台已确认不能通过 storage_state 或 persistent profile 跨 Python
    进程恢复完整业务 Session，因此这里有意不读取或写入
    source_storage_state.json。后续网页记录或音频诊断应接收这里产出的
    context/page，不得在同一次任务内再次调用 login()。
    """
    with platform_access(SOURCE_NOISE_PLATFORM):
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=not headed)
            try:
                context = browser.new_context(
                    locale="zh-CN",
                    timezone_id="Asia/Shanghai",
                    accept_downloads=accept_downloads,
                )
                try:
                    page = context.new_page()
                    login(page, username, password)
                    yield context, page
                finally:
                    context.close()
            finally:
                browser.close()


# [BEGINNER-GUIDE] 函数 save_probe()
# 用途：把当前数据持久保存，供后续运行继续使用。
# 内部流程：主要使用 mkdir()、screenshot()、write_text()、evaluate_all()、inner_text()、dumps()、click()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def save_probe(page) -> None:
    PROBE_DIR.mkdir(parents=True, exist_ok=True)
    page.screenshot(path=str(PROBE_DIR / "after_login.png"), full_page=True)
    (PROBE_DIR / "page_text.txt").write_text(
        page.locator("body").inner_text(), encoding="utf-8"
    )
    controls = page.locator(
        "a, button, input, [role=menuitem], [role=tab], .el-menu-item"
    ).evaluate_all(
        """els => els.map(e => ({
            tag: e.tagName,
            text: (e.innerText || e.textContent || '').trim(),
            placeholder: e.placeholder || '',
            type: e.type || ''
        }))"""
    )
    (PROBE_DIR / "controls.json").write_text(
        json.dumps(controls, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    try:
        page.get_by_text("监测数据", exact=True).click()
        page.wait_for_timeout(1_000)
        page.screenshot(path=str(PROBE_DIR / "monitor_menu.png"), full_page=True)
        (PROBE_DIR / "monitor_menu_text.txt").write_text(
            page.locator("body").inner_text(), encoding="utf-8"
        )
        monitor_controls = page.locator(
            "a, button, input, [role=menuitem], [role=tab], .el-menu-item"
        ).evaluate_all(
            """els => els.map(e => ({
                tag: e.tagName,
                text: (e.innerText || e.textContent || '').trim(),
                placeholder: e.placeholder || '',
                type: e.type || ''
            }))"""
        )
        (PROBE_DIR / "monitor_menu_controls.json").write_text(
            json.dumps(monitor_controls, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        page.get_by_text("声源识别数据", exact=True).click()
        page.wait_for_timeout(1_500)
        page.screenshot(path=str(PROBE_DIR / "source_page.png"), full_page=True)
        (PROBE_DIR / "source_page_text.txt").write_text(
            page.locator("body").inner_text(), encoding="utf-8"
        )
        source_controls = page.locator(
            "a, button, input, [role=menuitem], [role=tab], .el-menu-item"
        ).evaluate_all(
            """els => els.map(e => ({
                tag: e.tagName,
                text: (e.innerText || e.textContent || '').trim(),
                placeholder: e.placeholder || '',
                type: e.type || ''
            }))"""
        )
        (PROBE_DIR / "source_page_controls.json").write_text(
            json.dumps(source_controls, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        source_inputs = page.locator("input").evaluate_all(
            """els => els.map(e => ({
                outerHTML: e.outerHTML,
                value: e.value,
                parentClass: e.parentElement ? e.parentElement.className : ''
            }))"""
        )
        (PROBE_DIR / "source_page_inputs.json").write_text(
            json.dumps(source_inputs, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        page.get_by_placeholder("请选择时间段").click()
        page.wait_for_timeout(500)
        (PROBE_DIR / "source_period_text.txt").write_text(
            page.locator("body").inner_text(), encoding="utf-8"
        )
    except Exception:
        pass
    print(f"声源平台页面诊断已保存：{PROBE_DIR}")


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 内部流程：主要使用 parse_args()、read_credentials()、authenticated_source_context()、save_probe()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def main() -> int:
    options = parse_args()
    username, password = read_credentials()
    with authenticated_source_context(
        username, password, headed=options.headed
    ) as (_, page):
        print("声源平台登录成功。")
        if options.probe:
            save_probe(page)
        return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (SourceLoginError, PlaywrightTimeoutError) as error:
        print(f"声源平台登录失败：{error}", file=sys.stderr)
        raise SystemExit(3)
