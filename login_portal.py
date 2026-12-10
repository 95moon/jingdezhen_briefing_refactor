"""登录景德镇空气质量业务网站并保存可复用的浏览器会话。

账号和密码只从环境变量读取：
    JDZ_PORTAL_USERNAME
    JDZ_PORTAL_PASSWORD

网站使用会话绑定的图片验证码和浏览器端 RSA 加密，因此这里使用
Playwright 驱动真实浏览器。验证码从当前页面元素截图，本地离线 OCR
仅在结果满足严格校验时自动提交；否则转为人工输入。
"""

from __future__ import annotations

import argparse
import hashlib
import os
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Mapping, Sequence
from urllib.parse import urlparse
from uuid import uuid4

from playwright.sync_api import (
    Browser,
    BrowserContext,
    Page,
    Playwright,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

from platform_access_lock import AIR_PLATFORM, platform_locked


DEFAULT_LOGIN_URL = "http://111.75.227.199:18081/Home/LogOn"
DEFAULT_CHECK_URL = "http://111.75.227.199:18081/Page/AirCityDaily"
DEFAULT_STATE_PATH = Path(__file__).resolve().parent / "private" / "storage_state.json"
DEFAULT_CAPTCHA_CHARSET = "0123456789"
DEFAULT_CAPTCHA_LENGTH = 4
DEFAULT_CAPTCHA_CONFIDENCE = 0.90
DEFAULT_CAPTCHA_CONSENSUS_CONFIDENCE = 0.80
DEFAULT_CAPTCHA_ATTEMPTS = 3
DEFAULT_CAPTCHA_RETRY_DELAY_SECONDS = 5


# [BEGINNER-GUIDE] 类 LoginError
class LoginError(RuntimeError):
    """登录未成功，但错误信息不包含账号、密码或 Cookie。"""


# [BEGINNER-GUIDE] 类 CaptchaOcrError
class CaptchaOcrError(LoginError):
    """本地验证码识别不可用或返回了无法校验的结果。"""


# [BEGINNER-GUIDE] 类 PortalConfig
@dataclass(frozen=True)
class PortalConfig:
    login_url: str
    check_url: str
    username: str | None = field(repr=False)
    password: str | None = field(repr=False)
    state_path: Path
    timeout_ms: int


# [BEGINNER-GUIDE] 类 CapturedCaptcha
@dataclass(frozen=True)
class CapturedCaptcha:
    image_bytes: bytes = field(repr=False)
    fingerprint: str


# [BEGINNER-GUIDE] 类 CaptchaPrediction
@dataclass(frozen=True)
class CaptchaPrediction:
    text: str
    confidence: float
    char_confidences: tuple[float, ...]
    valid: bool
    reason: str
    consensus: bool = False

    # [BEGINNER-GUIDE] 函数 auto_submit_threshold()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def auto_submit_threshold(self, disagreement_confidence: float) -> float:
        if self.consensus:
            return DEFAULT_CAPTCHA_CONSENSUS_CONFIDENCE
        return disagreement_confidence

    # [BEGINNER-GUIDE] 函数 can_auto_submit()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def can_auto_submit(self, disagreement_confidence: float) -> bool:
        return (
            self.valid
            and self.confidence >= self.auto_submit_threshold(disagreement_confidence)
        )


# [BEGINNER-GUIDE] 函数 parse_args()
# 关键输入：argv：启动参数列表；None 表示读取程序实际命令行。
def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="登录空气质量业务网站，并保存后续数据抓取可复用的会话。"
    )
    parser.add_argument(
        "--verify",
        action="store_true",
        help="只验证已保存的会话，不重新登录。",
    )
    parser.add_argument(
        "--force-login",
        action="store_true",
        help="忽略现有会话，强制重新登录。",
    )
    parser.add_argument(
        "--probe-captcha",
        action="store_true",
        help="只测试本地验证码识别，不填写凭据、不提交登录。",
    )
    parser.add_argument(
        "--captcha-mode",
        choices=("auto", "manual"),
        default="auto",
        help="验证码模式：高置信度自动识别并提交，或始终人工输入（默认：auto）。",
    )
    parser.add_argument(
        "--captcha-confidence",
        type=float,
        default=DEFAULT_CAPTCHA_CONFIDENCE,
        help="验证码自动提交的最低字符置信度，范围 0~1（默认：0.90）。",
    )
    parser.add_argument(
        "--state",
        type=Path,
        default=DEFAULT_STATE_PATH,
        help=f"会话文件路径（默认：{DEFAULT_STATE_PATH}）。",
    )
    parser.add_argument(
        "--timeout-ms",
        type=int,
        default=30_000,
        help="页面操作超时毫秒数（默认：30000）。",
    )
    parser.add_argument(
        "--diagnostic-screenshot",
        action="store_true",
        help="失败时在 private/failures 中保存已清空登录字段的截图。",
    )
    return parser.parse_args(argv)


# [BEGINNER-GUIDE] 函数 validate_runtime_options()
# 关键输入：args：parse_args() 返回的运行选项对象。
def validate_runtime_options(args: argparse.Namespace) -> None:
    if args.timeout_ms < 1_000:
        raise LoginError("--timeout-ms 不能小于 1000。")
    if not 0.0 <= args.captcha_confidence <= 1.0:
        raise LoginError("--captcha-confidence 必须在 0 和 1 之间。")
    if args.verify and args.probe_captcha:
        raise LoginError("--verify 与 --probe-captcha 不能同时使用。")


# [BEGINNER-GUIDE] 函数 load_config()
# 关键输入：args：parse_args() 返回的运行选项对象。
def load_config(args: argparse.Namespace) -> PortalConfig:
    validate_runtime_options(args)
    username = os.environ.get("JDZ_PORTAL_USERNAME")
    password = os.environ.get("JDZ_PORTAL_PASSWORD")

    # 浏览器及其子进程不需要凭据；读取后立即从当前进程环境中移除。
    os.environ.pop("JDZ_PORTAL_USERNAME", None)
    os.environ.pop("JDZ_PORTAL_PASSWORD", None)

    return PortalConfig(
        login_url=os.environ.get("JDZ_PORTAL_LOGIN_URL", DEFAULT_LOGIN_URL),
        check_url=os.environ.get("JDZ_PORTAL_CHECK_URL", DEFAULT_CHECK_URL),
        username=username,
        password=password,
        state_path=args.state.expanduser().resolve(),
        timeout_ms=args.timeout_ms,
    )


# [BEGINNER-GUIDE] 函数 require_credentials()
def require_credentials(config: PortalConfig) -> tuple[str, str]:
    if not config.username or not config.password:
        raise LoginError(
            "缺少登录凭据。请设置 JDZ_PORTAL_USERNAME 和 "
            "JDZ_PORTAL_PASSWORD，或使用 run_login.ps1 启动。"
        )
    return config.username, config.password


# [BEGINNER-GUIDE] 函数 is_login_url()
def is_login_url(url: str) -> bool:
    return bool(re.search(r"/Home/LogOn(?:[/?#]|$)", url, flags=re.IGNORECASE))


# [BEGINNER-GUIDE] 函数 same_origin()
def same_origin(left: str, right: str) -> bool:
    left_url = urlparse(left)
    right_url = urlparse(right)
    return (
        left_url.scheme.lower(),
        left_url.hostname,
        left_url.port,
    ) == (
        right_url.scheme.lower(),
        right_url.hostname,
        right_url.port,
    )


# [BEGINNER-GUIDE] 函数 launch_browser()
def launch_browser(playwright: Playwright, *, headless: bool) -> Browser:
    return playwright.chromium.launch(headless=headless)


# [BEGINNER-GUIDE] 函数 new_context()
def new_context(
    browser: Browser,
    config: PortalConfig,
    *,
    reuse_state: bool,
) -> BrowserContext:
    kwargs: dict[str, object] = {
        "locale": "zh-CN",
        "timezone_id": "Asia/Shanghai",
    }
    if reuse_state and config.state_path.is_file():
        kwargs["storage_state"] = str(config.state_path)
    return browser.new_context(**kwargs)


# [BEGINNER-GUIDE] 函数 page_is_authenticated()
def page_is_authenticated(page: Page, config: PortalConfig) -> bool:
    """访问受保护首页；只有可信同源的非登录页才认为会话有效。"""
    response = page.goto(
        config.check_url,
        wait_until="domcontentloaded",
        timeout=config.timeout_ms,
    )
    if response is None or not (200 <= response.status < 300):
        return False
    if (
        not same_origin(page.url, config.check_url)
        or is_login_url(page.url)
        or "/Home/Page500" in page.url
    ):
        return False

    if page.locator("#btnSearch").count() != 1:
        return False

    login_controls = page.locator("#pwd, #vdcodeshow, form[action='/Home/LogOn']")
    return login_controls.count() == 0


# [BEGINNER-GUIDE] 函数 verify_saved_state()
def verify_saved_state(browser: Browser, config: PortalConfig) -> bool:
    if not config.state_path.is_file():
        return False

    context: BrowserContext | None = None
    try:
        context = new_context(browser, config, reuse_state=True)
        page = context.new_page()
        return page_is_authenticated(page, config)
    except Exception:
        # 损坏、过期或版本不兼容的会话都按失效处理。
        return False
    finally:
        if context is not None:
            context.close()


# [BEGINNER-GUIDE] 函数 validate_login_page()
def validate_login_page(page: Page) -> None:
    expected = {
        "账号输入框": "#uName",
        "密码输入框": "#pwd",
        "验证码输入框": "#VcCode",
        "验证码图片": "#vdcodeshow",
        "登录按钮": "#login-submit",
    }
    broken = [label for label, selector in expected.items() if page.locator(selector).count() != 1]
    if broken:
        raise LoginError("登录页结构发生变化，未找到：" + "、".join(broken))


# [BEGINNER-GUIDE] 函数 wait_for_login_javascript()
def wait_for_login_javascript(page: Page, timeout_ms: int) -> None:
    page.locator("#vdcodeshow").wait_for(state="visible", timeout=timeout_ms)
    page.wait_for_function(
        """() => {
            const image = document.querySelector('#vdcodeshow');
            return image && image.complete && image.naturalWidth > 0;
        }""",
        timeout=timeout_ms,
    )
    page.wait_for_function(
        "() => typeof window.JSEncrypt === 'function' "
        "&& typeof window.convertpwd === 'function'",
        timeout=timeout_ms,
    )


# [BEGINNER-GUIDE] 函数 _flatten_probability_row()
def _flatten_probability_row(step: Any) -> list[float] | None:
    row = step
    while (
        isinstance(row, list)
        and len(row) == 1
        and isinstance(row[0], list)
    ):
        row = row[0]
    if not isinstance(row, list) or not row:
        return None
    try:
        return [float(value) for value in row]
    except (TypeError, ValueError):
        return None


# [BEGINNER-GUIDE] 函数 decode_ctc_probabilities()
def decode_ctc_probabilities(result: Mapping[str, Any]) -> tuple[str, tuple[float, ...]]:
    """从 ddddocr 1.6.1 的时间步概率中提取字符及逐字符置信度。"""
    charset = result.get("charset")
    probabilities = result.get("probabilities")
    if not isinstance(charset, list) or not isinstance(probabilities, list):
        return "", ()

    # 常见形状为 [time, batch=1, charset]；也兼容 [batch=1, time, charset]。
    steps: Any = probabilities
    if (
        len(probabilities) == 1
        and probabilities
        and isinstance(probabilities[0], list)
        and probabilities[0]
        and isinstance(probabilities[0][0], list)
    ):
        steps = probabilities[0]

    decoded_chars: list[str] = []
    decoded_confidences: list[float] = []
    previous_index: int | None = None
    for step in steps:
        row = _flatten_probability_row(step)
        if row is None:
            return "", ()
        index = max(range(len(row)), key=row.__getitem__)
        if index >= len(charset):
            return "", ()
        if index != previous_index and index != 0:
            character = charset[index]
            if not isinstance(character, str):
                return "", ()
            decoded_chars.append(character)
            decoded_confidences.append(row[index])
        previous_index = index

    return "".join(decoded_chars), tuple(decoded_confidences)


# [BEGINNER-GUIDE] 函数 evaluate_ocr_result()
def evaluate_ocr_result(
    result: Mapping[str, Any],
    *,
    expected_length: int = DEFAULT_CAPTCHA_LENGTH,
    allowed_chars: str = DEFAULT_CAPTCHA_CHARSET,
) -> CaptchaPrediction:
    raw_text = result.get("text")
    if not isinstance(raw_text, str):
        return CaptchaPrediction("", 0.0, (), False, "OCR 未返回文本")

    text = raw_text.strip()
    decoded_text, char_confidences = decode_ctc_probabilities(result)
    score = min(char_confidences, default=0.0)
    allowed = frozenset(allowed_chars)

    if raw_text != text or any(character.isspace() for character in text):
        reason = "OCR 结果含空白字符"
    elif len(text) != expected_length:
        reason = f"OCR 结果不是 {expected_length} 位"
    elif any(character not in allowed for character in text):
        reason = "OCR 结果含站点规则之外的字符"
    elif decoded_text != text or len(char_confidences) != expected_length:
        reason = "OCR 文本与逐字符概率不一致"
    else:
        return CaptchaPrediction(text, score, char_confidences, True, "")

    return CaptchaPrediction(text, score, char_confidences, False, reason)


# [BEGINNER-GUIDE] 函数 combine_captcha_predictions()
def combine_captcha_predictions(
    predictions: Sequence[CaptchaPrediction],
) -> CaptchaPrediction:
    """合并两个本地模型；不一致时采用置信度更高的合格结果。

    是否达到自动提交阈值仍由 ``can_auto_submit`` 决定。验证码错误时，
    登录流程会等待 5 秒后刷新并有限重试。
    """
    if not predictions:
        return CaptchaPrediction("", 0.0, (), False, "没有可用的 OCR 结果")

    first = predictions[0]
    valid_predictions = [prediction for prediction in predictions if prediction.valid]
    if not valid_predictions:
        reason = next(
            (prediction.reason for prediction in predictions if prediction.reason),
            "OCR 结果均未通过格式校验",
        )
        return CaptchaPrediction(first.text, 0.0, (), False, reason)

    if len(valid_predictions) != len(predictions) or any(
        prediction.text != valid_predictions[0].text
        for prediction in valid_predictions[1:]
    ):
        return max(valid_predictions, key=lambda prediction: prediction.confidence)

    combined_char_confidences = tuple(
        min(values)
        for values in zip(
            *(prediction.char_confidences for prediction in valid_predictions),
            strict=True,
        )
    )
    return CaptchaPrediction(
        valid_predictions[0].text,
        min(combined_char_confidences, default=0.0),
        combined_char_confidences,
        True,
        "",
        True,
    )


# [BEGINNER-GUIDE] 类 LocalCaptchaSolver
class LocalCaptchaSolver:
    """单次加载两个 ddddocr 模型，并合并本机离线识别结果。"""

    # [BEGINNER-GUIDE] 函数 __init__()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def __init__(self, allowed_chars: str = DEFAULT_CAPTCHA_CHARSET) -> None:
        try:
            import ddddocr
        except ImportError as exc:
            raise CaptchaOcrError(
                "未安装 ddddocr；请执行 pip install -r requirements.txt。"
            ) from exc

        try:
            self._allowed_chars = allowed_chars
            self._engines = (
                ddddocr.DdddOcr(show_ad=False, beta=False),
                ddddocr.DdddOcr(show_ad=False, beta=True),
            )
            for engine in self._engines:
                engine.set_ranges(allowed_chars)
        except Exception as exc:
            raise CaptchaOcrError("本地验证码模型初始化失败。") from exc

    # [BEGINNER-GUIDE] 函数 solve()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    def solve(self, image_bytes: bytes) -> CaptchaPrediction:
        try:
            results = [
                engine.classification(image_bytes, probability=True)
                for engine in self._engines
            ]
        except Exception as exc:
            raise CaptchaOcrError("本地验证码识别失败。") from exc
        if any(not isinstance(result, Mapping) for result in results):
            raise CaptchaOcrError("本地验证码模型返回了未知格式。")
        predictions = [
            evaluate_ocr_result(result, allowed_chars=self._allowed_chars)
            for result in results
        ]
        return combine_captcha_predictions(predictions)


# [BEGINNER-GUIDE] 函数 capture_current_captcha()
def capture_current_captcha(page: Page, timeout_ms: int) -> CapturedCaptcha:
    locator = page.locator("#vdcodeshow")
    locator.wait_for(state="visible", timeout=timeout_ms)
    image_bytes = locator.screenshot(
        type="png",
        animations="disabled",
        scale="css",
        timeout=timeout_ms,
    )
    return CapturedCaptcha(
        image_bytes=image_bytes,
        fingerprint=hashlib.sha256(image_bytes).hexdigest(),
    )


# [BEGINNER-GUIDE] 函数 read_captcha_from_user()
def read_captcha_from_user() -> str:
    while True:
        try:
            value = input(
                "请查看浏览器中的验证码并输入（仅限4位数字；输入 q 取消）："
            ).strip()
        except EOFError as exc:
            raise LoginError(
                "当前运行环境不能接收人工验证码；请在 PowerShell/PyCharm Terminal "
                "中运行 run_login.ps1。"
            ) from exc
        if value.lower() == "q":
            raise LoginError("用户取消了登录。")
        if len(value) == DEFAULT_CAPTCHA_LENGTH and value.isascii() and value.isdigit():
            return value
        print("验证码必须是4位数字，请重新输入。", file=sys.stderr)


# [BEGINNER-GUIDE] 函数 choose_captcha_value()
def choose_captcha_value(
    page: Page,
    *,
    mode: str,
    minimum_confidence: float,
    timeout_ms: int,
    manual_callback: Callable[[], str] = read_captcha_from_user,
    solver: LocalCaptchaSolver | None = None,
) -> tuple[str, bool]:
    """选择当前验证码；返回验证码和是否由 OCR 自动给出。

    提交前会重新截图校验指纹。若用户在此期间刷新图片，旧结果立即作废；
    最多重新读取一次，但本函数本身不向服务器提交任何登录请求。
    """
    if mode not in {"auto", "manual"}:
        raise LoginError("未知的验证码模式。")

    active_solver = solver
    ocr_unavailable_reported = False
    for image_attempt in range(2):
        captured = capture_current_captcha(page, timeout_ms)
        value: str | None = None
        automatic = False

        if mode == "auto":
            try:
                active_solver = active_solver or LocalCaptchaSolver()
                prediction = active_solver.solve(captured.image_bytes)
                threshold = prediction.auto_submit_threshold(minimum_confidence)
                if prediction.can_auto_submit(minimum_confidence):
                    value = prediction.text
                    automatic = True
                    model_result = "双模型一致" if prediction.consensus else "采用较高置信度模型"
                    print(
                        f"验证码离线识别通过（{model_result}，最低字符置信度 "
                        f"{prediction.confidence:.1%}，门槛 {threshold:.1%}）。"
                    )
                else:
                    detail = prediction.reason or (
                        f"最低字符置信度 {prediction.confidence:.1%}，"
                        f"低于阈值 {threshold:.1%}"
                    )
                    print(f"验证码不满足自动提交条件：{detail}，转人工输入。")
            except CaptchaOcrError as exc:
                if not ocr_unavailable_reported:
                    print(f"{exc} 将转为人工输入。", file=sys.stderr)
                    ocr_unavailable_reported = True

        if value is None:
            value = manual_callback()

        latest = capture_current_captcha(page, timeout_ms)
        if latest.fingerprint == captured.fingerprint:
            return value, automatic

        if image_attempt == 0:
            print("验证码图片已刷新，旧识别结果已作废；重新读取当前图片。")

    raise LoginError("验证码图片连续变化，为避免误提交，本次登录已停止。")


# [BEGINNER-GUIDE] 函数 probe_captcha()
def probe_captcha(browser: Browser, config: PortalConfig) -> CaptchaPrediction:
    """只识别当前验证码，不填写凭据、不触发 POST 登录。"""
    context = new_context(browser, config, reuse_state=False)
    try:
        page = context.new_page()
        response = page.goto(
            config.login_url,
            wait_until="domcontentloaded",
            timeout=config.timeout_ms,
        )
        if response is None or not (200 <= response.status < 300):
            raise LoginError("验证码测试无法加载登录页。")
        validate_login_page(page)
        wait_for_login_javascript(page, config.timeout_ms)
        captured = capture_current_captcha(page, config.timeout_ms)
        prediction = LocalCaptchaSolver().solve(captured.image_bytes)
        if not prediction.valid:
            raise CaptchaOcrError(f"OCR 格式校验未通过：{prediction.reason}。")
        return prediction
    finally:
        context.close()


# [BEGINNER-GUIDE] 函数 login_error_is_present()
def login_error_is_present(page: Page) -> bool:
    marker = page.locator("#errorMsg")
    if marker.count() != 1:
        return False
    text = (marker.text_content() or "").strip()
    return bool(text)


# [BEGINNER-GUIDE] 函数 login_error_text()
def login_error_text(page: Page) -> str:
    marker = page.locator("#errorMsg")
    if marker.count() != 1:
        return ""
    return (marker.text_content() or "").strip()


# [BEGINNER-GUIDE] 函数 is_captcha_error()
# 关键输入：message：检查失败时显示给用户的提示文字。
def is_captcha_error(message: str) -> bool:
    normalized = re.sub(r"\s+", "", message)
    return "验证码" in normalized or "校验码" in normalized


# [BEGINNER-GUIDE] 函数 save_state_atomically()
# 关键输入：state_path：空气质量平台登录会话文件，在线下载时用它恢复登录状态。
def save_state_atomically(context: BrowserContext, state_path: Path) -> None:
    state_path.parent.mkdir(parents=True, exist_ok=True)
    temporary = state_path.with_name(f".{state_path.name}.{uuid4().hex}.tmp")
    try:
        context.storage_state(path=str(temporary))
        os.replace(temporary, state_path)
    finally:
        temporary.unlink(missing_ok=True)


# [BEGINNER-GUIDE] 函数 safe_failure_screenshot()
# 关键输入：state_path：空气质量平台登录会话文件，在线下载时用它恢复登录状态。
def safe_failure_screenshot(page: Page, state_path: Path) -> Path:
    """先清空可见登录字段，再保存本地诊断截图。"""
    for selector in ("#pwd", "input[type='password']", "#uName", "#VcCode"):
        locator = page.locator(selector)
        if locator.count() == 1:
            try:
                # 登录脚本可能已禁用输入框；直接清除 DOM value 后再截图。
                locator.evaluate(
                    "element => { element.value = ''; element.removeAttribute('value'); }"
                )
            except Exception:
                try:
                    locator.fill("")
                except Exception:
                    pass

    failure_dir = state_path.parent / "failures"
    failure_dir.mkdir(parents=True, exist_ok=True)
    screenshot = failure_dir / "login_failure.png"
    page.screenshot(path=str(screenshot), full_page=True)
    return screenshot


# [BEGINNER-GUIDE] 函数 perform_login()
def perform_login(
    browser: Browser,
    config: PortalConfig,
    *,
    captcha_mode: str,
    captcha_confidence: float,
    diagnostic_screenshot: bool,
) -> None:
    username, password = require_credentials(config)
    context = new_context(browser, config, reuse_state=False)
    page = context.new_page()
    screenshot_path: Path | None = None

    try:
        for attempt in range(1, DEFAULT_CAPTCHA_ATTEMPTS + 1):
            response = page.goto(
                config.login_url,
                wait_until="domcontentloaded",
                timeout=config.timeout_ms,
            )
            if response is None or not (200 <= response.status < 300):
                raise LoginError("登录页加载失败。")
            validate_login_page(page)
            wait_for_login_javascript(page, config.timeout_ms)

            page.locator("#uName").fill(username)
            page.locator("#pwd").fill(password)
            captcha, automatic = choose_captcha_value(
                page,
                mode=captcha_mode,
                minimum_confidence=captcha_confidence,
                timeout_ms=config.timeout_ms,
            )
            page.locator("#VcCode").fill(captcha)

            try:
                with page.expect_response(
                    lambda response: (
                        response.request.method == "POST"
                        and urlparse(response.url).path.lower() == "/home/logon"
                    ),
                    timeout=config.timeout_ms,
                ):
                    page.locator("#login-submit").click(timeout=config.timeout_ms)
                page.wait_for_load_state("domcontentloaded", timeout=config.timeout_ms)
            except PlaywrightTimeoutError as exc:
                raise LoginError(
                    "未观察到完整的登录结果；为避免重复提交，本次不会自动重试。"
                ) from exc

            error_message = login_error_text(page)
            if not error_message:
                break

            source = "自动识别" if automatic else "人工输入"
            if is_captcha_error(error_message) and attempt < DEFAULT_CAPTCHA_ATTEMPTS:
                print(
                    f"网站提示验证码错误（{source}）。等待 "
                    f"{DEFAULT_CAPTCHA_RETRY_DELAY_SECONDS} 秒后进行第 {attempt + 1} 次尝试。"
                )
                time.sleep(DEFAULT_CAPTCHA_RETRY_DELAY_SECONDS)
                continue

            if is_captcha_error(error_message):
                raise LoginError(
                    f"验证码连续 {DEFAULT_CAPTCHA_ATTEMPTS} 次未通过，已停止登录。"
                )
            raise LoginError(
                "网站拒绝了登录，但提示并非验证码错误；为避免账号被锁定，不会自动重试。"
            )

        if not page_is_authenticated(page, config):
            raise LoginError(
                "登录未通过受保护页面验证；为避免锁号，本次不会自动重试。"
            )

        save_state_atomically(context, config.state_path)
        print("登录成功，会话已保存。")
        print(f"会话文件：{config.state_path}")
    except Exception:
        if diagnostic_screenshot:
            try:
                screenshot_path = safe_failure_screenshot(page, config.state_path)
            except Exception:
                screenshot_path = None
        if screenshot_path:
            print(f"诊断截图：{screenshot_path}", file=sys.stderr)
        raise
    finally:
        context.close()


# [BEGINNER-GUIDE] 函数 main()
# 关键输入：argv：启动参数列表；None 表示读取程序实际命令行。
@platform_locked(AIR_PLATFORM)
def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv)
    operation = "验证码测试" if args.probe_captcha else "登录"
    try:
        config = load_config(args)
        with sync_playwright() as playwright:
            browser = launch_browser(
                playwright,
                headless=args.verify or args.probe_captcha,
            )
            try:
                if args.probe_captcha:
                    prediction = probe_captcha(browser, config)
                    threshold = prediction.auto_submit_threshold(
                        args.captcha_confidence
                    )
                    if prediction.can_auto_submit(args.captcha_confidence):
                        decision = (
                            f"满足当前自动提交条件（门槛 {threshold:.1%}）"
                        )
                    else:
                        decision = (
                            f"低于阈值 {threshold:.1%}，"
                            "正式运行时将转人工输入"
                        )
                    print(
                        "验证码格式识别通过："
                        f"{prediction.text}（最低字符置信度 "
                        f"{prediction.confidence:.1%}，{decision}）；未提交登录。"
                    )
                    return 0

                if args.verify:
                    if verify_saved_state(browser, config):
                        print("已保存的登录会话仍然有效。")
                        return 0
                    print("没有可用的登录会话，需要重新登录。", file=sys.stderr)
                    return 3

                if not args.force_login and verify_saved_state(browser, config):
                    print("现有登录会话仍然有效，无需重复登录。")
                    return 0

                perform_login(
                    browser,
                    config,
                    captcha_mode=args.captcha_mode,
                    captcha_confidence=args.captcha_confidence,
                    diagnostic_screenshot=args.diagnostic_screenshot,
                )
                return 0
            finally:
                browser.close()
    except LoginError as exc:
        print(f"{operation}失败：{exc}", file=sys.stderr)
        return 3
    except PlaywrightTimeoutError:
        print(f"{operation}失败：网页连接或操作超时。", file=sys.stderr)
        return 4
    except KeyboardInterrupt:
        print("登录已取消。", file=sys.stderr)
        return 130
    except Exception as exc:
        # 不输出页面 HTML、Cookie、请求正文或环境变量。
        print(f"{operation}失败：{type(exc).__name__}。", file=sys.stderr)
        return 4


if __name__ == "__main__":
    raise SystemExit(main())
