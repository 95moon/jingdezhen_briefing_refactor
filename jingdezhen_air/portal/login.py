# 导读：空气质量业务平台登录模块，通过环境变量读取凭据并结合双模型验证码识别保存可复用会话。
"""登录景德镇空气质量业务网站并保存可复用的浏览器会话。

登录成功后保存的浏览器状态供下载任务复用。排查跳回登录页时，先看 perform_login() 如何确认已登录，再看状态保存位置。

账号和密码只从环境变量读取：
    JDZ_PORTAL_USERNAME
    JDZ_PORTAL_PASSWORD

网站使用会话绑定的图片验证码和浏览器端 RSA 加密，因此这里使用
Playwright 驱动真实浏览器。验证码从当前页面元素截图，本地离线 OCR
仅在结果满足严格校验时自动提交；否则转为人工输入。

功能区目录（1/5 到 5/5 对应下方同名分段注释）：
- 1/5 参数、配置、凭据要求和地址边界：parse_args()、load_config()、网址与来源判断
- 2/5 浏览器会话与页面状态核验：启动浏览器、建上下文、判断登录状态、校验登录页控件
- 3/5 验证码识别、人工输入及诊断：双模型解码合并、LocalCaptchaSolver、capture_current_captcha()
- 4/5 登录提示、状态保存与失败诊断：错误提示识别、原子保存会话、清空字段后截图
- 5/5 登录流程与启动：perform_login()、main()
"""

from __future__ import annotations

# 标准库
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

# 第三方库
from playwright.sync_api import (
    Browser,
    BrowserContext,
    Page,
    Playwright,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

# config/paths.py 让多个任务找到同一份台账和缓存。
from jingdezhen_air.config.paths import PROJECT_ROOT
# portal/access_lock.py 让使用同一平台的任务依次操作网页。
from jingdezhen_air.portal.access_lock import AIR_PLATFORM, platform_access


DEFAULT_LOGIN_URL = "http://111.75.227.199:18081/Home/LogOn"
DEFAULT_CHECK_URL = "http://111.75.227.199:18081/Page/AirCityDaily"
DEFAULT_STATE_PATH = PROJECT_ROOT / "private" / "storage_state.json"
DEFAULT_CAPTCHA_CHARSET = "0123456789"
DEFAULT_CAPTCHA_LENGTH = 4
DEFAULT_CAPTCHA_CONFIDENCE = 0.90
DEFAULT_CAPTCHA_CONSENSUS_CONFIDENCE = 0.80
DEFAULT_CAPTCHA_ATTEMPTS = 3
DEFAULT_CAPTCHA_RETRY_DELAY_SECONDS = 5


class LoginError(RuntimeError):
    """登录未成功，但错误信息不包含账号、密码或 Cookie。"""


class CaptchaOcrError(LoginError):
    """本地验证码识别不可用或返回了无法校验的结果。"""


@dataclass(frozen=True)
class PortalConfig:
    """保存登录页和登录后用于验证会话的地址。login_url 用于登录，check_url 用于确认能否访问业务页。"""

    login_url: str
    check_url: str
    username: str | None = field(repr=False)
    password: str | None = field(repr=False)
    state_path: Path
    timeout_ms: int


@dataclass(frozen=True)
class CapturedCaptcha:
    """保存本次验证码图片及其指纹。image_bytes 交给识别程序，fingerprint 用来比较两次取得的图片。"""

    image_bytes: bytes = field(repr=False)
    fingerprint: str


@dataclass(frozen=True)
class CaptchaPrediction:
    """保存验证码识别文字、整体可信度和逐个字符的可信度，供程序判断是否需要人工确认。"""

    text: str
    confidence: float
    char_confidences: tuple[float, ...]
    valid: bool
    reason: str
    consensus: bool = False

    def auto_submit_threshold(self, disagreement_confidence: float) -> float:
        """取得自动提交的置信阈值。"""
        if self.consensus:
            return DEFAULT_CAPTCHA_CONSENSUS_CONFIDENCE
        return disagreement_confidence

    def can_auto_submit(self, disagreement_confidence: float) -> bool:
        """检查识别结果是否满足自动提交条件。"""
        return (
            self.valid
            and self.confidence >= self.auto_submit_threshold(disagreement_confidence)
        )


# ── 1/5 参数、配置、凭据要求和地址边界 ──
def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """解析登录和验证选项。"""

    parser = argparse.ArgumentParser(description="登录空气质量业务网站，并保存后续数据抓取可复用的会话。")
    parser.add_argument("--verify", action="store_true", help="只验证已保存的会话，不重新登录。")
    parser.add_argument("--force-login", action="store_true", help="忽略现有会话，强制重新登录。")
    parser.add_argument(
        "--manual-login",
        action="store_true", help="打开可见浏览器由人工完整登录（含发送与输入手机验证码），成功后自动保存会话。")
    parser.add_argument("--probe-captcha", action="store_true", help="只测试本地验证码识别，不填写凭据、不提交登录。")
    parser.add_argument(
        "--captcha-mode",
        choices=("auto", "manual"), default="auto",
        help="验证码模式：高置信度自动识别并提交，或始终人工输入（默认：auto）。")
    parser.add_argument(
        "--captcha-confidence",
        type=float, default=DEFAULT_CAPTCHA_CONFIDENCE, help="验证码自动提交的最低字符置信度，范围 0~1（默认：0.90）。")
    parser.add_argument(
        "--state",
        type=Path, default=DEFAULT_STATE_PATH, help=f"会话文件路径（默认：{DEFAULT_STATE_PATH}）。")
    parser.add_argument("--timeout-ms", type=int, default=30_000, help="页面操作超时毫秒数（默认：30000）。")
    parser.add_argument(
        "--diagnostic-screenshot",
        action="store_true", help="失败时在 private/failures 中保存已清空登录字段的截图。")
    return parser.parse_args(argv)


def validate_runtime_options(args: argparse.Namespace) -> None:
    """检查运行参数范围。"""
    if args.timeout_ms < 1_000:
        raise LoginError("--timeout-ms 不能小于 1000。")
    if not 0.0 <= args.captcha_confidence <= 1.0:
        raise LoginError("--captcha-confidence 必须在 0 和 1 之间。")
    if args.verify and args.probe_captcha:
        raise LoginError("--verify 与 --probe-captcha 不能同时使用。")


def load_config(args: argparse.Namespace) -> PortalConfig:
    """从命令行和进程环境构造登录配置。"""
    validate_runtime_options(args)
    username = os.environ.get("JDZ_PORTAL_USERNAME")
    password = os.environ.get("JDZ_PORTAL_PASSWORD")

    # 浏览器及其子进程不需要凭据；读取后立即从当前进程环境中移除。
    os.environ.pop("JDZ_PORTAL_USERNAME", None)
    os.environ.pop("JDZ_PORTAL_PASSWORD", None)

    return PortalConfig(
        login_url=os.environ.get("JDZ_PORTAL_LOGIN_URL", DEFAULT_LOGIN_URL),
        check_url=os.environ.get("JDZ_PORTAL_CHECK_URL", DEFAULT_CHECK_URL), username=username,
        password=password, state_path=args.state.expanduser().resolve(),
        timeout_ms=args.timeout_ms)


def require_credentials(config: PortalConfig) -> tuple[str, str]:
    """核对登录必需的账号信息。"""
    if not config.username or not config.password:
        raise LoginError(
            "缺少登录凭据。请设置 JDZ_PORTAL_USERNAME 和 "
            "JDZ_PORTAL_PASSWORD，或使用 run_login.ps1 启动。"
        )
    return config.username, config.password


def is_login_url(url: str) -> bool:
    """根据网址识别登录入口。"""
    return bool(re.search(r"/Home/LogOn(?:[/?#]|$)", url, flags=re.IGNORECASE))


def same_origin(left: str, right: str) -> bool:
    """比较两个地址是否同源。"""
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


# ── 2/5 浏览器会话与页面状态核验 ──
def launch_browser(playwright: Playwright, *, headless: bool) -> Browser:
    """按显示设置启动浏览器。"""
    return playwright.chromium.launch(headless=headless)


def create_browser_context(browser: Browser, config: PortalConfig, *, reuse_state: bool) -> BrowserContext:
    """按需加载已有会话并创建独立上下文。"""
    kwargs: dict[str, object] = {
        "locale": "zh-CN",
        "timezone_id": "Asia/Shanghai",
    }
    if reuse_state and config.state_path.is_file():
        kwargs["storage_state"] = str(config.state_path)
    return browser.new_context(**kwargs)


def page_is_authenticated(page: Page, config: PortalConfig) -> bool:
    """访问受保护首页；只有可信同源的非登录页才认为会话有效。"""

    response = page.goto(config.check_url, wait_until="domcontentloaded", timeout=config.timeout_ms)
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


def verify_saved_state(browser: Browser, config: PortalConfig) -> bool:
    """用保存的状态试开页面，检查会话是否仍然有效。"""
    if not config.state_path.is_file():
        return False

    verification_context: BrowserContext | None = None
    try:
        verification_context = create_browser_context(browser, config, reuse_state=True)
        session_check_page = verification_context.new_page()
        return page_is_authenticated(session_check_page, config)
    except Exception:
        # 损坏、过期或版本不兼容的会话都按失效处理。
        return False
    finally:
        if verification_context is not None:
            verification_context.close()


def validate_login_page(page: Page) -> None:
    """检查登录控件是否齐全。"""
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


def wait_for_login_javascript(page: Page, timeout_ms: int) -> None:
    """等待页面脚本和验证码区域就绪。"""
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


# ── 3/5 验证码识别、人工输入及诊断（识别类方法留在类内） ──
def _flatten_probability_row(step: Any) -> list[float] | None:
    """将识别概率行整理成一维序列。"""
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


def evaluate_ocr_result(
    result: Mapping[str, Any], *,
    expected_length: int = DEFAULT_CAPTCHA_LENGTH, allowed_chars: str = DEFAULT_CAPTCHA_CHARSET) -> CaptchaPrediction:
    """把引擎输出整理成提交判断使用的候选。"""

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


def combine_captcha_predictions(predictions: Sequence[CaptchaPrediction]) -> CaptchaPrediction:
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
            "OCR 结果均未通过格式校验")
        return CaptchaPrediction(first.text, 0.0, (), False, reason)

    if len(valid_predictions) != len(predictions) or any(
        prediction.text != valid_predictions[0].text
        for prediction in valid_predictions[1:]
    ):
        return max(valid_predictions, key=lambda prediction: prediction.confidence)

    combined_char_confidences = tuple(
        min(values)
        for values in zip(*(prediction.char_confidences for prediction in valid_predictions), strict=True)
    )
    return CaptchaPrediction(
        valid_predictions[0].text,
        min(combined_char_confidences, default=0.0),
        combined_char_confidences, True, "",
        True)


class LocalCaptchaSolver:
    """单次加载两个 ddddocr 模型，并合并本机离线识别结果。"""

    def __init__(self, allowed_chars: str = DEFAULT_CAPTCHA_CHARSET) -> None:
        """配置识别引擎与可选字符。"""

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

    def solve(self, image_bytes: bytes) -> CaptchaPrediction:
        """识别图片并合并候选结果。"""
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


def capture_current_captcha(page: Page, timeout_ms: int) -> CapturedCaptcha:
    """等待验证码可见后截取当前图片。"""
    locator = page.locator("#vdcodeshow")
    locator.wait_for(state="visible", timeout=timeout_ms)
    image_bytes = locator.screenshot(type="png", animations="disabled", scale="css", timeout=timeout_ms)
    return CapturedCaptcha(image_bytes=image_bytes, fingerprint=hashlib.sha256(image_bytes).hexdigest())


def read_captcha_from_user() -> str:
    """读取人工答案或刷新指令。"""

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


def choose_captcha_value(
    page: Page, *, mode: str,
    minimum_confidence: float, timeout_ms: int,
    manual_callback: Callable[[], str] = read_captcha_from_user,
    solver: LocalCaptchaSolver | None = None) -> tuple[str, bool]:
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
        # 用户输入或识别期间图片可能已刷新，提交前核对当前图片与候选是否匹配。
        if latest.fingerprint == captured.fingerprint:
            return value, automatic

        if image_attempt == 0:
            print("验证码图片已刷新，旧识别结果已作废；重新读取当前图片。")

    raise LoginError("验证码图片连续变化，为避免误提交，本次登录已停止。")


def probe_captcha(browser: Browser, config: PortalConfig) -> CaptchaPrediction:
    """只识别当前验证码，不填写凭据、不触发 POST 登录。"""

    context = create_browser_context(browser, config, reuse_state=False)
    try:
        page = context.new_page()
        response = page.goto(config.login_url, wait_until="domcontentloaded", timeout=config.timeout_ms)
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


# ── 4/5 登录提示、状态保存与失败诊断 ──
def read_login_error_text(page: Page) -> str:
    """从页面提示提取失败原因。"""
    marker = page.locator("#errorMsg")
    if marker.count() != 1:
        return ""
    return (marker.text_content() or "").strip()


def is_captcha_error(message: str) -> bool:
    """判断提示是否属于验证码错误。"""
    normalized = re.sub(r"\s+", "", message)
    return "验证码" in normalized or "校验码" in normalized


def save_state_atomically(context: BrowserContext, state_path: Path) -> None:
    """先写临时文件再替换会话记录。"""
    state_path.parent.mkdir(parents=True, exist_ok=True)
    temporary = state_path.with_name(f".{state_path.name}.{uuid4().hex}.tmp")
    try:
        context.storage_state(path=str(temporary))
        os.replace(temporary, state_path)
    finally:
        temporary.unlink(missing_ok=True)


def clear_login_fields_and_save_screenshot(page: Page, state_path: Path) -> Path:
    """先清空可见登录字段，再保存本地诊断截图。"""

    for selector in ("#pwd", "input[type='password']", "#uName", "#VcCode"):
        locator = page.locator(selector)
        if locator.count() == 1:
            try:
                # 登录脚本可能已禁用输入框；直接清除 DOM value 后再截图。
                locator.evaluate("element => { element.value = ''; element.removeAttribute('value'); }")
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


# ── 5/5 登录流程与启动 ──
def perform_login(
    browser: Browser, config: PortalConfig, *,
    captcha_mode: str, captcha_confidence: float, diagnostic_screenshot: bool) -> None:
    """提交登录表单，验证成功后保存会话。"""

    username, password = require_credentials(config)
    context = create_browser_context(browser, config, reuse_state=False)
    page = context.new_page()
    screenshot_path: Path | None = None

    try:
        for attempt in range(1, DEFAULT_CAPTCHA_ATTEMPTS + 1):
            response = page.goto(config.login_url, wait_until="domcontentloaded", timeout=config.timeout_ms)
            if response is None or not (200 <= response.status < 300):
                raise LoginError("登录页加载失败。")
            validate_login_page(page)
            wait_for_login_javascript(page, config.timeout_ms)

            page.locator("#uName").fill(username)
            page.locator("#pwd").fill(password)
            captcha, automatic = choose_captcha_value(
                page,
                mode=captcha_mode, minimum_confidence=captcha_confidence,
                timeout_ms=config.timeout_ms)
            page.locator("#VcCode").fill(captcha)
            # 平台同页新增手机短信验证：由 Playwright 直接点击“发送验证码”，再在终端接收并填入短信码，
            # 避免用 input() 阻塞同步 Playwright 事件循环导致浏览器按钮无法点击。
            sms_input = page.get_by_placeholder("短信验证码")
            send_sms_button = page.get_by_text("发送验证码", exact=True)
            if sms_input.count() > 0 and sms_input.first.is_visible():
                if not (sys.stdin is not None and sys.stdin.isatty()):
                    raise LoginError("当前页面需要手机验证码，请在交互式终端窗口运行登录。")
                if send_sms_button.count() > 0 and send_sms_button.first.is_visible():
                    send_sms_button.first.click(timeout=config.timeout_ms)
                    print("\n已自动点击浏览器中的“发送验证码”按钮，请查收手机短信。")
                sms_code = input("请输入收到的手机验证码：").strip()
                if not sms_code:
                    raise LoginError("未输入手机验证码，已取消登录。")
                sms_input.first.fill(sms_code, timeout=config.timeout_ms)
                print("已填入手机验证码，正在提交登录……", flush=True)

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
                print("已收到登录响应，正在核验登录状态……", flush=True)
            except PlaywrightTimeoutError as exc:
                raise LoginError(
                    "未观察到完整的登录结果；为避免重复提交，本次不会自动重试。"
                ) from exc

            error_message = read_login_error_text(page)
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
                raise LoginError(f"验证码连续 {DEFAULT_CAPTCHA_ATTEMPTS} 次未通过，已停止登录。")
            raise LoginError("网站拒绝了登录，但提示并非验证码错误；为避免账号被锁定，不会自动重试。")

        # 登录响应成功后仍需验证实际页面；若停在手机验证码/二次验证页，交互模式下等待人工完成后再验证。
        if not page_is_authenticated(page, config):
            if sys.stdin is not None and sys.stdin.isatty():
                print("\n检测到未直接进入系统（可能需要输入手机验证码或完成二次验证）。")
                print(
                    "请在已打开的浏览器窗口中输入手机验证码并完成登录，"
                    "完成后回到本窗口按回车继续验证……"
                )
                input()
                page.wait_for_load_state("domcontentloaded", timeout=config.timeout_ms)
            if not page_is_authenticated(page, config):
                raise LoginError("登录未通过受保护页面验证；为避免锁号，本次不会自动重试。")

        save_state_atomically(context, config.state_path)
        print("登录成功，会话已保存。")
        print(f"会话文件：{config.state_path}")
    except Exception:
        if diagnostic_screenshot:
            try:
                screenshot_path = clear_login_fields_and_save_screenshot(page, config.state_path)
            except Exception:
                screenshot_path = None
        if screenshot_path:
            print(f"诊断截图：{screenshot_path}", file=sys.stderr)
        raise
    finally:
        context.close()


def perform_manual_login(browser: Browser, config: PortalConfig, *, wait_seconds: int = 300) -> None:
    """打开可见浏览器由人工完成登录；用轮询等待而非 input()，确保浏览器始终可点击。"""

    context = create_browser_context(browser, config, reuse_state=False)
    page = context.new_page()
    try:
        page.goto(config.login_url, wait_until="domcontentloaded", timeout=config.timeout_ms)
        print("已打开浏览器登录页，请在浏览器中自行完成账号、密码、图形验证码及手机验证码登录。")
        print(f"最多等待 {wait_seconds} 秒；检测到进入系统后会自动保存会话并关闭浏览器……", flush=True)
        deadline = time.monotonic() + wait_seconds
        while time.monotonic() < deadline:
            if page.is_closed():
                raise LoginError("浏览器窗口已关闭，未保存登录会话。")
            if not is_login_url(page.url) and same_origin(page.url, config.login_url):
                if page_is_authenticated(page, config):
                    save_state_atomically(context, config.state_path)
                    print("登录成功，会话已自动保存。")
                    print(f"会话文件：{config.state_path}")
                    return
            page.wait_for_timeout(500)
        raise LoginError(f"等待人工登录超过 {wait_seconds} 秒，已取消。")
    finally:
        context.close()


def main(argv: Sequence[str] | None = None) -> int:
    """按选项在平台锁内执行检查或登录。"""

    args = parse_args(argv)
    operation = "验证码测试" if args.probe_captcha else "登录"
    try:
        config = load_config(args)
        with platform_access(AIR_PLATFORM), sync_playwright() as playwright:
            browser = launch_browser(playwright, headless=args.verify or args.probe_captcha)
            try:
                if args.manual_login:
                    perform_manual_login(browser, config)
                    return 0
                if args.probe_captcha:
                    prediction = probe_captcha(browser, config)
                    threshold = prediction.auto_submit_threshold(args.captcha_confidence)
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
                    browser, config,
                    captcha_mode=args.captcha_mode, captcha_confidence=args.captcha_confidence,
                    diagnostic_screenshot=args.diagnostic_screenshot)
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
