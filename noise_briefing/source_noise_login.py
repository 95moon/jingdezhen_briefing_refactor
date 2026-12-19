# 导读：夜间声源识别平台登录模块，自动识别四位验证码（失败转人工）并在同会话内复用。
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

from jingdezhen_air.portal.access_lock import (  # noqa: E402
    SOURCE_NOISE_PLATFORM,
    platform_access,
)

LOGIN_URL = "http://59.63.22.221:8883/login/#/login"
PROBE_DIR = PROJECT / "private" / "source_probe"


class SourceLoginError(RuntimeError):
    pass


# ── 参数与账户来源 ──
def parse_args() -> argparse.Namespace:
    """解析声源登录及检查选项。"""
    parser = argparse.ArgumentParser(description="登录夜间声源识别平台")
    parser.add_argument("--probe", action="store_true", help="登录后保存页面诊断文件")
    parser.add_argument("--headed", action="store_true", help="显示浏览器")
    return parser.parse_args()


def read_credentials() -> tuple[str, str]:
    """读取并检查本次进程的登录信息。"""
    username = os.environ.pop("SOURCE_NOISE_USERNAME", "")
    password = os.environ.pop("SOURCE_NOISE_PASSWORD", "")
    if not username or not password:
        raise SourceLoginError("没有收到声源平台账号密码。")
    return username, password


# ── 图像就绪、识别刷新与人工接续 ──
def captcha_image_state(page) -> dict[str, Any]:
    """取得页面图片加载状态。"""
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


def ensure_captcha_image_loaded(
    page,
    response_statuses: list[tuple[int, str]],
    *,
    timeout_ms: int = 8_000,
) -> None:
    """等待验证码图片加载，异常时报告错误。"""
    deadline = page.evaluate("Date.now()") + timeout_ms
    captcha_image_info: dict[str, Any] = {}
    while page.evaluate("Date.now()") < deadline:
        captcha_image_info = captcha_image_state(page)
        if captcha_image_info.get("src") and int(captcha_image_info.get("natural_width", 0)) > 0:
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
    if not captcha_image_info.get("found"):
        raise SourceLoginError("声源平台登录页没有验证码图片，请稍后重试。")
    raise SourceLoginError(
        "声源平台验证码图片为空（src为空、naturalWidth=0），请稍后重试。"
    )


def recognize_captcha(page) -> tuple[str | None, str]:
    """识别当前图片中的验证码。"""
    try:
        import ddddocr

        image = page.locator("img.authCodeBox:visible")
        if image.count() != 1:
            image = page.get_by_role("img", name="点击重新加载")
        ocr_text = ddddocr.DdddOcr(show_ad=False).classification(
            image.screenshot(type="png")
        )
    except Exception:
        return None, "OCR读取失败"
    code = "".join(re.findall(r"[A-Za-z0-9]", ocr_text))
    if len(code) == 4:
        return code, f"识别为 {code}"
    return None, f"识别结果不可靠：{ocr_text!r}"


def refresh_captcha(page) -> None:
    """触发更换图片并等待刷新。"""
    image = page.locator("img.authCodeBox:visible")
    if image.count():
        image.click()
    page.wait_for_timeout(1_000)


def focus_console() -> None:
    """尝试将焦点切回控制台。"""
    try:
        window = ctypes.windll.kernel32.GetConsoleWindow()
        if window:
            ctypes.windll.user32.ShowWindow(window, 9)
            ctypes.windll.user32.SetForegroundWindow(window)
    except Exception:
        pass


def prompt_for_captcha(page) -> str:
    """接收人工答案或刷新指令。"""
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


# ── 登录、会话上下文和诊断 ──
def login(page, username: str, password: str) -> None:
    """监听图片响应并提交登录表单，核验认证结果。"""
    captcha_responses: list[tuple[int, str]] = []

    def capture_captcha_response(response) -> None:
        """注册给页面的监听器在收到验证码响应时更新外层记录。"""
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
            answer = prompt_for_captcha(page)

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


def save_probe(page) -> None:
    """将检查截图保存到诊断目录。"""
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
    # 页面检查仅用于留存诊断，采集失败时由下方异常分支处理。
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


def main() -> int:
    """读取选项并通过登录上下文检查声源平台。"""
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
