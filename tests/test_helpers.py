import argparse
import os
import unittest
from pathlib import Path
from unittest.mock import patch

from login_portal import (
    CaptchaPrediction,
    CapturedCaptcha,
    LoginError,
    choose_captcha_value,
    combine_captcha_predictions,
    evaluate_ocr_result,
    is_captcha_error,
    is_login_url,
    load_config,
    page_is_authenticated,
    read_captcha_from_user,
    require_credentials,
    same_origin,
)


# [BEGINNER-GUIDE] 类 FakeResponse
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class FakeResponse:
    # [BEGINNER-GUIDE] 函数 __init__()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def __init__(self, status):
        self.status = status


# [BEGINNER-GUIDE] 类 FakeLocator
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class FakeLocator:
    # [BEGINNER-GUIDE] 函数 __init__()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def __init__(self, count):
        self._count = count

    # [BEGINNER-GUIDE] 函数 count()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 返回结果：可能返回：计算结果。
    def count(self):
        return self._count


# [BEGINNER-GUIDE] 类 FakePage
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class FakePage:
    # [BEGINNER-GUIDE] 函数 __init__()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 FakeResponse()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def __init__(self, final_url, status=200, login_controls=0):
        self.url = final_url
        self._response = FakeResponse(status)
        self._login_controls = login_controls

    # [BEGINNER-GUIDE] 函数 goto()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 返回结果：可能返回：计算结果。
    def goto(self, *_args, **_kwargs):
        return self._response

    # [BEGINNER-GUIDE] 函数 locator()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 FakeLocator()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：FakeLocator() 的结果。
    def locator(self, _selector):
        if _selector == "#btnSearch":
            return FakeLocator(0 if self._login_controls else 1)
        return FakeLocator(self._login_controls)


# [BEGINNER-GUIDE] 类 LoginHelperTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class LoginHelperTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 make_args()
    # 内部流程：主要使用 Namespace()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：Namespace() 的结果。
    @staticmethod
    def make_args():
        return argparse.Namespace(
            state=Path("private/state.json"),
            timeout_ms=30_000,
            captcha_confidence=0.90,
            verify=False,
            probe_captcha=False,
        )

    # [BEGINNER-GUIDE] 函数 make_config()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 load_config()、make_args()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：load_config() 的结果。
    def make_config(self):
        with patch.dict(os.environ, {}, clear=True):
            return load_config(self.make_args())

    # [BEGINNER-GUIDE] 函数 make_ocr_result()
    # 内部流程：主要使用 append()、row_for()、index()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：字典数据、列表数据。
    @staticmethod
    def make_ocr_result(text, confidences):
        charset = [""] + list(
            "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
        )
        probabilities = []

        # [BEGINNER-GUIDE] 函数 row_for()
        # 返回结果：可能返回：列表数据。
        def row_for(index, confidence):
            row = [0.000001] * len(charset)
            row[index] = confidence
            return [row]

        probabilities.append(row_for(0, 0.999))
        for character, confidence in zip(text, confidences, strict=True):
            probabilities.append(row_for(charset.index(character), confidence))
            probabilities.append(row_for(0, 0.999))
        return {
            "text": text,
            "probabilities": probabilities,
            "charset": charset,
            "confidence": 0.99,
        }

    # [BEGINNER-GUIDE] 函数 test_login_url_detection()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertTrue()、assertFalse()、is_login_url()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_login_url_detection(self):
        self.assertTrue(is_login_url("http://host/Home/LogOn"))
        self.assertTrue(is_login_url("http://host/Home/LogOn?ReturnUrl=%2f"))
        self.assertFalse(is_login_url("http://host/Home/Index"))

    # [BEGINNER-GUIDE] 函数 test_only_explicit_captcha_errors_are_retryable()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertTrue()、assertFalse()、is_captcha_error()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_only_explicit_captcha_errors_are_retryable(self):
        self.assertTrue(is_captcha_error("验证码输入错误"))
        self.assertTrue(is_captcha_error("校验码 不正确"))
        self.assertFalse(is_captcha_error("用户名或密码错误"))

    # [BEGINNER-GUIDE] 函数 test_origin_check_rejects_foreign_redirects()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertTrue()、assertFalse()、same_origin()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_origin_check_rejects_foreign_redirects(self):
        self.assertTrue(same_origin("http://host:18081/Home", "http://host:18081/"))
        self.assertFalse(same_origin("http://other:18081/", "http://host:18081/"))
        self.assertFalse(same_origin("https://host:18081/", "http://host:18081/"))

    # [BEGINNER-GUIDE] 函数 test_authenticated_page_requires_2xx_trusted_non_login_page()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 make_config()、assertTrue()、assertFalse()、page_is_authenticated()、FakePage()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_authenticated_page_requires_2xx_trusted_non_login_page(self):
        config = self.make_config()
        self.assertTrue(
            page_is_authenticated(
                FakePage("http://111.75.227.199:18081/Home/Index"),
                config,
            )
        )
        self.assertFalse(
            page_is_authenticated(
                FakePage("http://111.75.227.199:18081/Home/Index", status=500),
                config,
            )
        )
        self.assertFalse(
            page_is_authenticated(
                FakePage("http://attacker.invalid/Home/Index"),
                config,
            )
        )
        self.assertFalse(
            page_is_authenticated(
                FakePage("http://111.75.227.199:18081/Home/LogOn?ReturnUrl=%2f"),
                config,
            )
        )
        self.assertFalse(
            page_is_authenticated(
                FakePage(
                    "http://111.75.227.199:18081/Home/Index",
                    login_controls=1,
                ),
                config,
            )
        )

    # [BEGINNER-GUIDE] 函数 test_credentials_are_required()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 load_config()、make_args()、assertRaises()、require_credentials()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_credentials_are_required(self):
        with patch.dict(os.environ, {}, clear=True):
            config = load_config(self.make_args())
            with self.assertRaises(LoginError):
                require_credentials(config)

    # [BEGINNER-GUIDE] 函数 test_credentials_come_from_environment()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 load_config()、assertEqual()、assertNotIn()、make_args()、require_credentials()、values()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_credentials_come_from_environment(self):
        values = {
            "JDZ_PORTAL_USERNAME": "example-user",
            "JDZ_PORTAL_PASSWORD": "example-password",
        }
        with patch.dict(os.environ, values, clear=True):
            config = load_config(self.make_args())
            self.assertEqual(require_credentials(config), tuple(values.values()))
            self.assertNotIn("JDZ_PORTAL_USERNAME", os.environ)
            self.assertNotIn("JDZ_PORTAL_PASSWORD", os.environ)

    # [BEGINNER-GUIDE] 函数 test_ocr_requires_valid_four_digit_consensus()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 make_ocr_result()、evaluate_ocr_result()、assertTrue()、assertEqual()、assertAlmostEqual()、assertFalse()、can_auto_submit()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ocr_requires_valid_four_digit_consensus(self):
        result = self.make_ocr_result("6330", (0.99, 0.98, 0.97, 0.96))
        prediction = evaluate_ocr_result(result)
        self.assertTrue(prediction.valid)
        self.assertEqual(prediction.text, "6330")
        self.assertAlmostEqual(prediction.confidence, 0.96)
        self.assertTrue(prediction.can_auto_submit(0.95))
        self.assertFalse(prediction.can_auto_submit(0.97))

    # [BEGINNER-GUIDE] 函数 test_ocr_rejects_letters_and_wrong_length()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 evaluate_ocr_result()、assertFalse()、make_ocr_result()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ocr_rejects_letters_and_wrong_length(self):
        letter = evaluate_ocr_result(
            self.make_ocr_result("A330", (0.99, 0.99, 0.99, 0.99))
        )
        short = evaluate_ocr_result(
            self.make_ocr_result("330", (0.99, 0.99, 0.99))
        )
        self.assertFalse(letter.valid)
        self.assertFalse(short.valid)

    # [BEGINNER-GUIDE] 函数 test_ocr_rejects_mixed_case_alphanumeric_captcha()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 evaluate_ocr_result()、assertFalse()、assertEqual()、make_ocr_result()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ocr_rejects_mixed_case_alphanumeric_captcha(self):
        prediction = evaluate_ocr_result(
            self.make_ocr_result("6Zo9", (0.99, 0.98, 0.97, 0.96))
        )
        self.assertFalse(prediction.valid)
        self.assertEqual(prediction.text, "6Zo9")

    # [BEGINNER-GUIDE] 函数 test_manual_captcha_rejects_letters_then_accepts_digits()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 patch()、assertEqual()、read_captcha_from_user()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_manual_captcha_rejects_letters_then_accepts_digits(self):
        with patch("builtins.input", side_effect=["A330", "6330"]):
            self.assertEqual(read_captcha_from_user(), "6330")

    # [BEGINNER-GUIDE] 函数 test_ocr_rejects_text_probability_disagreement()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 make_ocr_result()、evaluate_ocr_result()、assertFalse()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ocr_rejects_text_probability_disagreement(self):
        result = self.make_ocr_result("6330", (0.99, 0.99, 0.99, 0.99))
        result["text"] = "6331"
        prediction = evaluate_ocr_result(result)
        self.assertFalse(prediction.valid)

    # [BEGINNER-GUIDE] 函数 test_ocr_disagreement_uses_higher_confidence_valid_result()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 CaptchaPrediction()、combine_captcha_predictions()、assertTrue()、assertEqual()、assertFalse()、can_auto_submit()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ocr_disagreement_uses_higher_confidence_valid_result(self):
        left = CaptchaPrediction(
            "6330", 0.98, (0.99, 0.98, 0.99, 0.99), True, ""
        )
        right = CaptchaPrediction(
            "6331", 0.97, (0.99, 0.97, 0.99, 0.99), True, ""
        )
        disagreement = combine_captcha_predictions((left, right))
        agreement = combine_captcha_predictions((left, left))
        self.assertTrue(disagreement.valid)
        self.assertEqual(disagreement.text, "6330")
        self.assertFalse(disagreement.consensus)
        self.assertFalse(disagreement.can_auto_submit(0.99))
        self.assertTrue(agreement.valid)
        self.assertEqual(agreement.text, "6330")
        self.assertTrue(agreement.consensus)
        self.assertTrue(agreement.can_auto_submit(0.99))

    # [BEGINNER-GUIDE] 函数 test_consensus_and_disagreement_use_different_thresholds()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 CaptchaPrediction()、assertFalse()、assertTrue()、can_auto_submit()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_consensus_and_disagreement_use_different_thresholds(self):
        consensus = CaptchaPrediction(
            "6330", 0.68, (0.70, 0.69, 0.68, 0.72), True, "", True
        )
        disagreement = CaptchaPrediction(
            "6330", 0.68, (0.70, 0.69, 0.68, 0.72), True, "", False
        )
        self.assertFalse(consensus.can_auto_submit(0.90))
        self.assertFalse(disagreement.can_auto_submit(0.90))
        strong_consensus = CaptchaPrediction(
            "6330", 0.82, (0.85, 0.84, 0.82, 0.86), True, "", True
        )
        self.assertTrue(strong_consensus.can_auto_submit(0.90))

    # [BEGINNER-GUIDE] 函数 test_high_confidence_captcha_submits_without_manual_prompt()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 CapturedCaptcha()、assertEqual()、assertTrue()、patch()、choose_captcha_value()、CaptchaPrediction()、object()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：CaptchaPrediction() 的结果。
    def test_high_confidence_captcha_submits_without_manual_prompt(self):
        shot = CapturedCaptcha(b"png", "same")

        # [BEGINNER-GUIDE] 类 Solver
        # 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
        class Solver:
            # [BEGINNER-GUIDE] 函数 solve()
            # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
            # 内部流程：主要使用 CaptchaPrediction()；真实执行顺序由下面的条件分支和提前返回决定。
            # 返回结果：可能返回：CaptchaPrediction() 的结果。
            def solve(self, _image_bytes):
                return CaptchaPrediction(
                    "6330",
                    0.98,
                    (0.99, 0.99, 0.98, 0.98),
                    True,
                    "",
                )

        with patch("login_portal.capture_current_captcha", side_effect=[shot, shot]):
            value, automatic = choose_captcha_value(
                object(),
                mode="auto",
                minimum_confidence=0.90,
                timeout_ms=30_000,
                manual_callback=lambda: self.fail("不应调用人工输入"),
                solver=Solver(),
            )
        self.assertEqual(value, "6330")
        self.assertTrue(automatic)

    # [BEGINNER-GUIDE] 函数 test_low_confidence_captcha_falls_back_to_manual()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 CapturedCaptcha()、assertEqual()、assertFalse()、patch()、choose_captcha_value()、CaptchaPrediction()、object()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：CaptchaPrediction() 的结果。
    def test_low_confidence_captcha_falls_back_to_manual(self):
        shot = CapturedCaptcha(b"png", "same")

        # [BEGINNER-GUIDE] 类 Solver
        # 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
        class Solver:
            # [BEGINNER-GUIDE] 函数 solve()
            # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
            # 内部流程：主要使用 CaptchaPrediction()；真实执行顺序由下面的条件分支和提前返回决定。
            # 返回结果：可能返回：CaptchaPrediction() 的结果。
            def solve(self, _image_bytes):
                return CaptchaPrediction(
                    "6330",
                    0.70,
                    (0.99, 0.99, 0.70, 0.98),
                    True,
                    "",
                )

        with patch("login_portal.capture_current_captcha", side_effect=[shot, shot]):
            value, automatic = choose_captcha_value(
                object(),
                mode="auto",
                minimum_confidence=0.90,
                timeout_ms=30_000,
                manual_callback=lambda: "1234",
                solver=Solver(),
            )
        self.assertEqual(value, "1234")
        self.assertFalse(automatic)

    # [BEGINNER-GUIDE] 函数 test_noninteractive_manual_captcha_has_clear_error()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 patch()、assertRaisesRegex()、read_captcha_from_user()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noninteractive_manual_captcha_has_clear_error(self):
        with patch("builtins.input", side_effect=EOFError):
            with self.assertRaisesRegex(LoginError, "PowerShell/PyCharm Terminal"):
                read_captcha_from_user()


if __name__ == "__main__":
    unittest.main()
