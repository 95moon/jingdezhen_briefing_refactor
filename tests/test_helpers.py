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


class FakeResponse:
    def __init__(self, status):
        self.status = status


class FakeLocator:
    def __init__(self, count):
        self._count = count

    def count(self):
        return self._count


class FakePage:
    def __init__(self, final_url, status=200, login_controls=0):
        self.url = final_url
        self._response = FakeResponse(status)
        self._login_controls = login_controls

    def goto(self, *_args, **_kwargs):
        return self._response

    def locator(self, _selector):
        if _selector == "#btnSearch":
            return FakeLocator(0 if self._login_controls else 1)
        return FakeLocator(self._login_controls)


class LoginHelperTests(unittest.TestCase):
    @staticmethod
    def make_args():
        return argparse.Namespace(
            state=Path("private/state.json"),
            timeout_ms=30_000,
            captcha_confidence=0.90,
            verify=False,
            probe_captcha=False,
        )

    def make_config(self):
        with patch.dict(os.environ, {}, clear=True):
            return load_config(self.make_args())

    @staticmethod
    def make_ocr_result(text, confidences):
        charset = [""] + list(
            "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
        )
        probabilities = []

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

    def test_login_url_detection(self):
        self.assertTrue(is_login_url("http://host/Home/LogOn"))
        self.assertTrue(is_login_url("http://host/Home/LogOn?ReturnUrl=%2f"))
        self.assertFalse(is_login_url("http://host/Home/Index"))

    def test_only_explicit_captcha_errors_are_retryable(self):
        self.assertTrue(is_captcha_error("验证码输入错误"))
        self.assertTrue(is_captcha_error("校验码 不正确"))
        self.assertFalse(is_captcha_error("用户名或密码错误"))

    def test_origin_check_rejects_foreign_redirects(self):
        self.assertTrue(same_origin("http://host:18081/Home", "http://host:18081/"))
        self.assertFalse(same_origin("http://other:18081/", "http://host:18081/"))
        self.assertFalse(same_origin("https://host:18081/", "http://host:18081/"))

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

    def test_credentials_are_required(self):
        with patch.dict(os.environ, {}, clear=True):
            config = load_config(self.make_args())
            with self.assertRaises(LoginError):
                require_credentials(config)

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

    def test_ocr_requires_valid_four_digit_consensus(self):
        result = self.make_ocr_result("6330", (0.99, 0.98, 0.97, 0.96))
        prediction = evaluate_ocr_result(result)
        self.assertTrue(prediction.valid)
        self.assertEqual(prediction.text, "6330")
        self.assertAlmostEqual(prediction.confidence, 0.96)
        self.assertTrue(prediction.can_auto_submit(0.95))
        self.assertFalse(prediction.can_auto_submit(0.97))

    def test_ocr_rejects_letters_and_wrong_length(self):
        letter = evaluate_ocr_result(
            self.make_ocr_result("A330", (0.99, 0.99, 0.99, 0.99))
        )
        short = evaluate_ocr_result(
            self.make_ocr_result("330", (0.99, 0.99, 0.99))
        )
        self.assertFalse(letter.valid)
        self.assertFalse(short.valid)

    def test_ocr_rejects_mixed_case_alphanumeric_captcha(self):
        prediction = evaluate_ocr_result(
            self.make_ocr_result("6Zo9", (0.99, 0.98, 0.97, 0.96))
        )
        self.assertFalse(prediction.valid)
        self.assertEqual(prediction.text, "6Zo9")

    def test_manual_captcha_rejects_letters_then_accepts_digits(self):
        with patch("builtins.input", side_effect=["A330", "6330"]):
            self.assertEqual(read_captcha_from_user(), "6330")

    def test_ocr_rejects_text_probability_disagreement(self):
        result = self.make_ocr_result("6330", (0.99, 0.99, 0.99, 0.99))
        result["text"] = "6331"
        prediction = evaluate_ocr_result(result)
        self.assertFalse(prediction.valid)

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

    def test_high_confidence_captcha_submits_without_manual_prompt(self):
        shot = CapturedCaptcha(b"png", "same")

        class Solver:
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

    def test_low_confidence_captcha_falls_back_to_manual(self):
        shot = CapturedCaptcha(b"png", "same")

        class Solver:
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

    def test_noninteractive_manual_captcha_has_clear_error(self):
        with patch("builtins.input", side_effect=EOFError):
            with self.assertRaisesRegex(LoginError, "PowerShell/PyCharm Terminal"):
                read_captcha_from_user()


if __name__ == "__main__":
    unittest.main()
